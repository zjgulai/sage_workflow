#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467601145636 独立站/APP 新实验分流规则配置。"""
import json, os, re, sys, zipfile, math, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from statistics import NormalDist
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037467601145636"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
CONFIG_DATE = date(2026, 12, 15)
EXP_START = date(2027, 1, 5)
BUCKET_SPACE = 10000
ALPHA = 0.05
POWER = 0.80
Z_ALPHA = NormalDist().inv_cdf(1 - ALPHA / 2)
Z_POWER = NormalDist().inv_cdf(POWER)
SRM_MIN_PER_ARM = 500
SRM_P_THRESHOLD = 0.001
HASH_SALT = "bloombaby-exp-2027q1"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def dec2(x): return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

# 版面流量与护栏基线：surface, 名称, 端侧, 日均可分流用户/设备, 护栏最大相对恶化
SURFACES = {
 "WEB_HOME": ("独立站首页", "独立站", 42000, 0.030),
 "WEB_DETAIL": ("独立站商详页", "独立站", 36000, 0.030),
 "WEB_CHECKOUT": ("独立站结算页", "独立站", 18500, 0.025),
 "WEB_SEARCH_SORT": ("独立站搜索排序页", "独立站", 24000, 0.025),
 "WEB_SEARCH_QUERY": ("独立站搜索Query页", "独立站", 16000, 0.025),
 "APP_HOME": ("APP首页", "APP", 51000, 0.030),
 "APP_DETAIL": ("APP商详页", "APP", 44000, 0.025),
 "APP_MEMBER": ("APP会员中心", "APP", 12000, 0.020),
 "APP_PUSH": ("APP推送着陆页", "APP", 9500, 0.035),
 "BOTH_CHECKOUT": ("双端结账链路", "双端", 28000, 0.020),
}

# 在跑实验：id, 名称, 端侧, 层级, 版面, 互斥组, bucket起点, bucket终点
RUNNING_ROWS = [
 ("R01","独立站首页利益点实验","独立站","L1","WEB_HOME","MG-HOME-COPY",0,2000),
 ("R02","商详页推荐策略实验","独立站","L1","WEB_DETAIL","MG-RECO",2000,3500),
 ("R03","APP新手任务实验","APP","L1","APP_HOME","MG-ONBOARDING",0,1500),
 ("R04","APP商详视频实验","APP","L2","APP_DETAIL","MG-VIDEO",1000,2500),
 ("R05","双端结账简化实验","双端","L2","BOTH_CHECKOUT","MG-CHECKOUT",3000,4500),
 ("R06","独立站结算运费实验","独立站","L2","WEB_CHECKOUT","MG-CHECKOUT",4500,6000),
 ("R07","APP会员权益实验","APP","L3","APP_MEMBER","MG-MEMBER",0,1000),
 ("R08","独立站搜索排序实验","独立站","L3","WEB_SEARCH_SORT","MG-SEARCH",1000,2200),
]
RUNNING = [dict(id=r[0],name=r[1],scope=r[2],layer=r[3],surface=r[4],group=r[5],start=r[6],end=r[7],type="在跑") for r in RUNNING_ROWS]

# 新实验申请。bucket终点为开区间；control/treatment 为入组后分组比例。
EXPERIMENT_ROWS = [
 ("N01","独立站首页会员权益文案实验","实验平台运营","WEB_HOME","独立站","L1","用户ID","登录态","MG-HOME-COPY",0.12,0.08,0.20,0.50,0.50,6000,8000,date(2027,1,5),date(2027,1,25),["R01"],0.05,0.50,1.00,0.020,24),
 ("N02","APP首页新手任务引导实验","实验平台运营","APP_HOME","APP","L1","设备ID","预登录","MG-ONBOARDING",0.18,0.06,0.15,0.50,0.50,1500,3000,date(2027,1,5),date(2027,1,25),["R03"],0.05,0.50,1.00,0.020,24),
 ("N03","双端结账按钮精简实验","增长产品经理","BOTH_CHECKOUT","双端","L2","用户ID","登录态","MG-CHECKOUT",0.22,0.05,0.10,0.50,0.50,3000,4000,date(2027,1,5),date(2027,1,25),["R05","R06"],0.05,0.50,1.00,0.015,24),
 ("N04","独立站商详页推荐模块实验","数据分析师","WEB_DETAIL","独立站","L1","用户ID","登录态","MG-RECO",0.09,0.08,0.15,0.50,0.50,2000,3500,date(2027,1,5),date(2027,1,25),[],0.05,0.50,1.00,0.020,24),
 ("N05","APP商详页视频导购实验","增长产品经理","APP_DETAIL","APP","L2","用户ID","登录态","MG-VIDEO",0.14,0.07,0.20,0.50,0.50,2500,4500,date(2027,1,5),date(2027,1,25),["R04"],0.05,0.50,1.00,0.020,24),
 ("N06","独立站结算页免邮提示实验","独立站运营","WEB_CHECKOUT","独立站","L2","用户ID","登录态","MG-CHECKOUT",0.07,0.06,0.10,0.50,0.50,4500,5500,date(2027,1,5),date(2027,1,25),["R05","R06"],0.05,0.50,1.00,0.020,24),
 ("N07","APP会员中心权益外露实验","电商运营经理","APP_MEMBER","APP","L3","用户ID","登录态","MG-MEMBER",0.31,0.05,0.125,0.50,0.50,0,1250,date(2027,1,5),date(2027,1,25),[],0.05,0.50,1.00,0.015,24),
 ("N08","双端复购券触达实验","增长产品经理","BOTH_CHECKOUT","双端","L2","设备ID","登录态","MG-CHECKOUT",0.16,0.06,0.15,0.50,0.50,5000,6500,date(2027,1,5),date(2027,1,25),["R05","R06"],0.05,0.50,1.00,0.015,24),
 ("N09","独立站搜索排序实验","数据分析师","WEB_SEARCH_SORT","独立站","L3","用户ID","登录态","MG-SEARCH",0.11,0.08,0.15,0.40,0.60,2200,3200,date(2027,1,5),date(2027,1,25),["R08"],0.05,0.50,1.00,0.020,24),
 ("N10","独立站搜索Query重写实验","数据分析师","WEB_SEARCH_QUERY","独立站","L3","用户ID","登录态","MG-SEARCH",0.05,0.08,0.10,0.50,0.50,3200,4200,date(2027,1,5),date(2027,2,1),["R08"],0.05,0.50,1.00,0.020,24),
 ("N11","APP推送新手券承接实验","电商运营经理","APP_PUSH","APP","L1","设备ID","预登录","MG-ONBOARDING",0.20,0.07,0.15,0.50,0.50,7000,8500,date(2027,1,5),date(2027,1,25),["R03"],0.05,0.50,1.00,0.025,24),
 ("N12","独立站商详页比价透明化实验","独立站运营","WEB_DETAIL","独立站","L1","用户ID","登录态","MG-RECO",0.26,0.05,0.15,0.50,0.50,8000,9500,date(2027,1,5),date(2027,1,25),["R02"],0.25,0.50,1.00,0.050,24),
]

def resources_for(scope, layer):
    return [(p, layer) for p in (("独立站", "APP") if scope == "双端" else (scope,))]
def interval_overlap(a, b, c, d): return a < d and c < b
def platform_overlap(a, b): return a == b or a == "双端" or b == "双端"
def required_unit(scope, login_state):
    return "用户ID" if scope in ("独立站", "双端") or login_state == "登录态" else "设备ID"

RUN_OCC = defaultdict(list)
for r in RUNNING:
    for key in resources_for(r["scope"], r["layer"]): RUN_OCC[key].append((r["start"], r["end"], r["id"]))

def conflicts_against(occ, scope, layer, start, end):
    seen, out = set(), []
    for key in resources_for(scope, layer):
        for a, b, oid in occ.get(key, []):
            if oid not in seen and interval_overlap(start, end, a, b):
                seen.add(oid); out.append((oid, a, b))
    return out

def first_free(occ, scope, layer, width):
    for start in range(0, BUCKET_SPACE - width + 1):
        if not conflicts_against(occ, scope, layer, start, start + width): return start
    return None

EXPERIMENTS = []
ALLOC_OCC = defaultdict(list)
for key, rows in RUN_OCC.items(): ALLOC_OCC[key] = list(rows)
for row in EXPERIMENT_ROWS:
    (eid,name,owner,surface,scope,layer,unit,login_state,group,p0,mde,exposure,control,treatment,
     req_start,req_end,start,end,declared,stage1,stage2,stage3,rollback,hold) = row
    surface_name, surface_scope, daily_traffic, guardrail = SURFACES[surface]
    expected_width = int(round(exposure * BUCKET_SPACE))
    requested_width = req_end - req_start
    width_match = requested_width == expected_width
    req_running_conflicts = conflicts_against(RUN_OCC, scope, layer, req_start, req_end)
    allocation_conflicts = conflicts_against(ALLOC_OCC, scope, layer, req_start, req_end)
    if not allocation_conflicts and width_match:
        final_start, final_end = req_start, req_end
    else:
        free_start = first_free(ALLOC_OCC, scope, layer, expected_width)
        assert free_start is not None, eid
        final_start, final_end = free_start, free_start + expected_width
    for key in resources_for(scope, layer): ALLOC_OCC[key].append((final_start, final_end, eid))
    required_mutex = sorted(r["id"] for r in RUNNING if r["group"] == group and platform_overlap(scope, r["scope"]))
    missing_mutex = sorted(set(required_mutex) - set(declared))
    req_unit = required_unit(scope, login_state)
    unit_ok = unit == req_unit
    split_ok = abs(control + treatment - 1.0) < 1e-9
    p1 = p0 * (1 + mde)
    delta = p1 - p0
    required_raw = ((Z_ALPHA + Z_POWER) ** 2) * (p0 * (1 - p0) / control + p1 * (1 - p1) / treatment) / (delta * delta)
    required_total = math.ceil(required_raw)
    daily_enrolled = daily_traffic * exposure
    required_days = math.ceil(required_total / daily_enrolled)
    window_days = (end - start).days + 1
    sample_ok = required_days <= window_days
    min_exposure_for_window = required_total / (daily_traffic * window_days)
    exposure_gap = max(min_exposure_for_window - exposure, 0.0)
    srm_first_day = math.ceil(SRM_MIN_PER_ARM / (daily_enrolled * min(control, treatment)))
    gray_ok = (stage1 <= 0.10 and stage1 < stage2 < stage3 and stage3 == 1.0 and rollback <= guardrail and hold >= 24)
    final_changed = (final_start, final_end) != (req_start, req_end)
    cascade_remap = final_changed and not req_running_conflicts and width_match
    issues = []
    if req_running_conflicts: issues.append("bucket冲突")
    if not width_match: issues.append("桶宽不匹配")
    if cascade_remap: issues.append("级联重映射")
    if missing_mutex: issues.append("互斥遗漏")
    if not sample_ok: issues.append("达标超窗")
    if not gray_ok: issues.append("灰度回滚不合规")
    if not unit_ok: issues.append("分流单元错误")
    if not unit_ok or not split_ok:
        status = "暂缓配置"
    elif not sample_ok:
        status = "重估后配置"
    elif req_running_conflicts or not width_match or final_changed or missing_mutex or not gray_ok:
        status = "修正后配置"
    else:
        status = "直接配置"
    action = {
        "直接配置": "按最终bucket写入，开启5%灰度与SRM/护栏监控",
        "修正后配置": "修正bucket/互斥/灰度后发布配置",
        "重估后配置": "调整MDE、流量或窗口后重新估算",
        "暂缓配置": "退回申请，先修正分流单元或分组比例",
    }[status]
    e = dict(id=eid,name=name,owner=owner,surface=surface,surface_name=surface_name,surface_scope=surface_scope,
             scope=scope,layer=layer,unit=unit,login_state=login_state,group=group,p0=p0,mde=mde,exposure=exposure,
             control=control,treatment=treatment,req_start=req_start,req_end=req_end,requested_width=requested_width,
             expected_width=expected_width,width_match=width_match,final_start=final_start,final_end=final_end,
             final_width=final_end-final_start,final_changed=final_changed,cascade_remap=cascade_remap,
             requested_conflict_ids=[x[0] for x in req_running_conflicts],requested_conflict_count=len(req_running_conflicts),
             required_mutex=required_mutex,missing_mutex=missing_mutex,declared=declared,
             required_unit=req_unit,unit_ok=unit_ok,split_ok=split_ok,p1=p1,delta=delta,
             required_raw=required_raw,required_total=required_total,daily_traffic=daily_traffic,daily_enrolled=daily_enrolled,
             required_days=required_days,window_days=window_days,start=start,end=end,
             sample_ok=sample_ok,min_exposure_for_window=min_exposure_for_window,exposure_gap=exposure_gap,
             srm_first_day=srm_first_day,stage1=stage1,stage2=stage2,stage3=stage3,rollback=rollback,hold=hold,
             guardrail=guardrail,gray_ok=gray_ok,status=status,action=action,issues=issues,
             resource_count=len(resources_for(scope,layer)),hash_key=("SHA256(user_id+salt) mod 10000" if req_unit=="用户ID" else "SHA256(device_id+salt) mod 10000"))
    EXPERIMENTS.append(e)

# 最终占用冲突复算：所有在跑与新实验两两组合。
ALL_FINAL = []
for r in RUNNING:
    ALL_FINAL.append(dict(id=r["id"],scope=r["scope"],layer=r["layer"],start=r["start"],end=r["end"],type="在跑",name=r["name"]))
for e in EXPERIMENTS:
    ALL_FINAL.append(dict(id=e["id"],scope=e["scope"],layer=e["layer"],start=e["final_start"],end=e["final_end"],type="新建",name=e["name"]))
FINAL_PAIRS = []
for i, a in enumerate(ALL_FINAL):
    for b in ALL_FINAL[i+1:]:
        shared = len(set(resources_for(a["scope"],a["layer"])) & set(resources_for(b["scope"],b["layer"])))
        ov = int(shared > 0 and interval_overlap(a["start"],a["end"],b["start"],b["end"]))
        FINAL_PAIRS.append(dict(a=a["id"],b=b["id"],shared=shared,a_start=a["start"],a_end=a["end"],b_start=b["start"],b_end=b["end"],overlap=ov))
FINAL_OVERLAP_BY_ID = Counter()
for p in FINAL_PAIRS:
    if p["overlap"]:
        FINAL_OVERLAP_BY_ID[p["a"]] += 1; FINAL_OVERLAP_BY_ID[p["b"]] += 1
for e in EXPERIMENTS: e["final_overlap_count"] = FINAL_OVERLAP_BY_ID[e["id"]]

REQUESTED_PAIRS = []
for e in EXPERIMENTS:
    for r in RUNNING:
        shared = len(set(resources_for(e["scope"],e["layer"])) & set(resources_for(r["scope"],r["layer"])))
        ov = int(shared > 0 and interval_overlap(e["req_start"],e["req_end"],r["start"],r["end"]))
        REQUESTED_PAIRS.append(dict(new=e["id"],running=r["id"],shared=shared,new_start=e["req_start"],new_end=e["req_end"],run_start=r["start"],run_end=r["end"],overlap=ov))

MUTEX_PAIRS = []
for e in EXPERIMENTS:
    for r in RUNNING:
        same_group = int(e["group"] == r["group"])
        pop = int(platform_overlap(e["scope"], r["scope"]))
        required = int(same_group and pop)
        declared = int(r["id"] in e["declared"])
        missing = int(required and not declared)
        MUTEX_PAIRS.append(dict(new=e["id"],running=r["id"],new_group=e["group"],run_group=r["group"],new_scope=e["scope"],run_scope=r["scope"],same_group=same_group,platform_overlap=pop,required=required,declared=declared,missing=missing))

STATUS_CNT = Counter(e["status"] for e in EXPERIMENTS)
REQ_CONFLICT_IDS = [e["id"] for e in EXPERIMENTS if e["requested_conflict_count"] > 0]
CASCADE_IDS = [e["id"] for e in EXPERIMENTS if e["cascade_remap"]]
WIDTH_MISMATCH_IDS = [e["id"] for e in EXPERIMENTS if not e["width_match"]]
MISSING_MUTEX_IDS = [e["id"] for e in EXPERIMENTS if e["missing_mutex"]]
SAMPLE_FAIL_IDS = [e["id"] for e in EXPERIMENTS if not e["sample_ok"]]
GRAY_FAIL_IDS = [e["id"] for e in EXPERIMENTS if not e["gray_ok"]]
UNIT_FAIL_IDS = [e["id"] for e in EXPERIMENTS if not e["unit_ok"]]
SPLIT_FAIL_IDS = [e["id"] for e in EXPERIMENTS if not e["split_ok"]]
REMAPPED_IDS = [e["id"] for e in EXPERIMENTS if e["final_changed"]]
REQUIRED_MUTEX_TOTAL = sum(p["required"] for p in MUTEX_PAIRS)
DECLARED_REQUIRED_TOTAL = sum(p["declared"] for p in MUTEX_PAIRS if p["required"])
MISSING_MUTEX_TOTAL = sum(p["missing"] for p in MUTEX_PAIRS)
REQUESTED_OVERLAP_PAIR_TOTAL = sum(p["overlap"] for p in REQUESTED_PAIRS)
FINAL_OVERLAP_TOTAL = sum(p["overlap"] for p in FINAL_PAIRS)
REQUIRED_PARTICIPANT_TOTAL = sum(e["required_total"] for e in EXPERIMENTS)
REQUIRED_DAYS_TOTAL = sum(e["required_days"] for e in EXPERIMENTS)
REQUIRED_DAYS_AVG = REQUIRED_DAYS_TOTAL / len(EXPERIMENTS)
SAMPLE_PASS = len(EXPERIMENTS) - len(SAMPLE_FAIL_IDS)
GRAY_PASS = len(EXPERIMENTS) - len(GRAY_FAIL_IDS)
UNIT_PASS = len(EXPERIMENTS) - len(UNIT_FAIL_IDS)
SPLIT_PASS = len(EXPERIMENTS) - len(SPLIT_FAIL_IDS)
WIDTH_PASS = len(EXPERIMENTS) - len(WIDTH_MISMATCH_IDS)
assert len(EXPERIMENTS) == 12 and len(RUNNING) == 8
assert STATUS_CNT == Counter({"修正后配置":6,"直接配置":3,"重估后配置":2,"暂缓配置":1})
assert REQ_CONFLICT_IDS == ["N03","N04","N05","N06","N07","N08"]
assert CASCADE_IDS == ["N10"] and WIDTH_MISMATCH_IDS == ["N09"]
assert MISSING_MUTEX_IDS == ["N04","N07"] and MISSING_MUTEX_TOTAL == 2
assert SAMPLE_FAIL_IDS == ["N06","N10"] and GRAY_FAIL_IDS == ["N12"] and UNIT_FAIL_IDS == ["N08"]
assert (REQUIRED_MUTEX_TOTAL,DECLARED_REQUIRED_TOTAL,FINAL_OVERLAP_TOTAL) == (15,13,0)
assert REQUIRED_PARTICIPANT_TOTAL == 611100 and REQUIRED_DAYS_TOTAL == 238

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, PCT6, INT = '0.00', '0.0000', '0.000000%', '#,##0'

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
def xl_roundup(value,ndigits):
    scale = 10 ** int(ndigits)
    return math.ceil(float(value) * scale - 1e-12) / scale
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
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S').replace('^','**')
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,'ROUNDUP':xl_roundup,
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
sheet_table(wb,"配置任务书",f"{ENTITY} · 独立站/APP新实验分流配置任务书",["项目","内容"],[
 ["配置主体",f"{COMPANY}（品牌：{ENTITY}）"],["配置时点",CONFIG_DATE.isoformat()],["实验窗口","2027-01-05至2027-02-01；各实验按申请窗口核验"],
 ["对象","12个新实验申请；8个在跑实验占用bucket"],["资源","独立站/APP各3个实验层，每层10000个bucket，区间为左闭右开"],["输出","实验分流规则配置方案.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"分流规则",f"{ENTITY} · 分流机制与硬性规则",["规则","口径","违例处置"],[
 ["分流单元","双端与独立站实验必须用户ID；仅APP预登录实验允许设备ID","分流单元错误则暂缓"],
 ["hash机制",f"SHA256(分流单元+salt) mod {BUCKET_SPACE}；salt={HASH_SALT}","同一层同一端侧确定映射"],
 ["bucket区间","0-9999，左闭右开；目标曝光比例×10000必须等于申请桶宽","宽度不符需重映射"],
 ["互斥规则","同一互斥组且端侧重叠的在跑实验必须显式声明互斥","遗漏需补齐"],
 ["样本量","双侧alpha=0.05、power=0.80；按对照/实验组占比复算所需总样本","达标天数超窗需重估"],
 ["灰度上线","首阶段不超过目标流量10%，阶段递增且终态100%，回滚阈值不得宽于护栏","不合规需修正"],
 ["SRM","每组至少500样本后启动SRM检查，p值阈值0.001","触发即暂停扩量"]],[18,92,34])
sheet_table(wb,"判定优先级",f"{ENTITY} · 配置判定优先级",["优先级","判定","含义"],[
 [1,"暂缓配置","分流单元或分组比例不合法，必须退回申请"],[2,"重估后配置","样本达标天数超过申请窗口，需调整MDE、流量或窗口"],
 [3,"修正后配置","bucket、互斥或灰度存在可修正缺口"],[4,"直接配置","全部核验通过，可按最终bucket写入"]],[12,22,104])
wb.save(os.path.join(ATT,"附件01_分流配置任务书与规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
app_headers=["实验ID","实验名称","主责岗位","版面编码","版面名称","端侧范围","实验层","申请分流单元","登录场景","互斥组","基线转化率","相对MDE","目标曝光比例","对照组占比","实验组占比","申请桶起点","申请桶终点","开始日","结束日","已声明互斥","首阶段占目标流量","第二阶段","终态阶段","回滚阈值","单阶段最少小时"]
app_rows=[]
for e in EXPERIMENTS:
    app_rows.append([e["id"],e["name"],e["owner"],e["surface"],e["surface_name"],e["scope"],e["layer"],e["unit"],e["login_state"],e["group"],e["p0"],e["mde"],e["exposure"],e["control"],e["treatment"],e["req_start"],e["req_end"],e["start"],e["end"],"、".join(e["declared"]) or "无",e["stage1"],e["stage2"],e["stage3"],e["rollback"],e["hold"]])
sheet_table(wb,"新实验申请单",f"{ENTITY} · 12个新实验分流配置申请",app_headers,app_rows,
 [10,28,16,18,20,12,10,14,12,18,12,12,14,12,12,12,12,14,14,20,16,12,12,12,14],
 {11:PCT6,12:PCT6,13:PCT6,14:PCT6,15:PCT6,16:INT,17:INT,18:"yyyy-mm-dd",19:"yyyy-mm-dd",21:PCT6,22:PCT6,23:PCT6,24:PCT6,25:INT},
 ["申请单只含原始配置输入，不含本报告最终判定；bucket终点为开区间。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 申请单字段口径",["字段","说明"],[
 ["目标曝光比例","在对应版面日均可分流对象中进入本实验的比例"],["对照/实验组占比","进入实验后的组内分流比例，合计必须为100%"],["互斥声明","申请方已声明的在跑实验ID；是否完整由本报告复算"],["首阶段占目标流量","灰度第一阶段相对目标曝光的比例，不是版面绝对流量"],["登录场景","登录态或预登录；决定分流单元合法性的输入之一"]],[24,106])
wb.save(os.path.join(ATT,"附件02_新实验配置申请单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"在跑实验占用",f"{ENTITY} · 在跑实验与bucket占用台账",["实验ID","实验名称","端侧范围","实验层","版面编码","版面名称","互斥组","bucket起点","bucket终点","状态"],
 [[r["id"],r["name"],r["scope"],r["layer"],r["surface"],SURFACES[r["surface"]][0],r["group"],r["start"],r["end"],"运行中"] for r in RUNNING],
 [10,28,12,10,18,20,18,12,12,12],{8:INT,9:INT},
 ["在跑占用是bucket冲突核验的基准；终点为开区间。"])
sheet_table(wb,"资源空间说明",f"{ENTITY} · bucket资源空间说明",["资源空间","容量","占用口径"],[
 ["独立站|L1",BUCKET_SPACE,"独立站L1实验独占；双端L1实验同时占用"],["APP|L1",BUCKET_SPACE,"APP L1实验独占；双端L1实验同时占用"],
 ["独立站|L2",BUCKET_SPACE,"独立站L2实验独占；双端L2实验同时占用"],["APP|L2",BUCKET_SPACE,"APP L2实验独占；双端L2实验同时占用"],
 ["独立站|L3",BUCKET_SPACE,"独立站L3实验独占；双端L3实验同时占用"],["APP|L3",BUCKET_SPACE,"APP L3实验独占；双端L3实验同时占用"]],[22,12,88])
wb.save(os.path.join(ATT,"附件03_在跑实验与bucket占用台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"流量基线",f"{ENTITY} · 版面日均可分流对象与护栏基线",["版面编码","版面名称","端侧","日均可分流对象","护栏最大相对恶化"],
 [[code,name,scope,daily,guard] for code,(name,scope,daily,guard) in SURFACES.items()],
 [20,24,12,18,20],{4:INT,5:PCT6},
 ["日均可分流对象为近28天剔除机器人与内部账号后的均值。"])
sheet_table(wb,"统计参数",f"{ENTITY} · 样本量与SRM参数",["参数","取值","说明"],[
 ["alpha",ALPHA,"双侧检验"],["power",POWER,"统计功效"],["z_alpha_half",Z_ALPHA,"由alpha/2反查标准正态分位"],["z_power",Z_POWER,"由power反查标准正态分位"],
 ["SRM最小每组样本",SRM_MIN_PER_ARM,"达到后才启动SRM检查"],["SRM p值阈值",SRM_P_THRESHOLD,"低于阈值触发暂停扩量"]],[24,18,74],{2:'0.000000000000'})
wb.save(os.path.join(ATT,"附件04_流量基线与统计参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
mutex_rows=[]
for group in sorted({r["group"] for r in RUNNING} | {e["group"] for e in EXPERIMENTS}):
    rids=[r["id"] for r in RUNNING if r["group"]==group]
    nids=[e["id"] for e in EXPERIMENTS if e["group"]==group]
    mutex_rows.append([group,"、".join(rids),"、".join(nids),"同互斥组且端侧重叠时必须声明互斥；bucket仍需不相交"])
sheet_table(wb,"互斥组矩阵",f"{ENTITY} · 在跑实验互斥组矩阵",["互斥组","在跑实验","本批新实验","规则"],mutex_rows,[20,28,36,86])
decl_rows=[]
for e in EXPERIMENTS:
    for rid in e["declared"]: decl_rows.append([e["id"],rid,"申请单声明"])
sheet_table(wb,"申请互斥声明",f"{ENTITY} · 申请单已声明互斥关系",["新实验ID","在跑实验ID","来源"],decl_rows,[14,14,50])
sheet_table(wb,"灰度护栏矩阵",f"{ENTITY} · 灰度、SRM与护栏上线矩阵",["项目","配置要求","失败处置"],[
 ["首阶段","不超过目标流量的10%，至少观察24小时","压回10%以下"],["扩量阶段","阶段比例严格递增，终态必须为100%","修正阶段序列"],["SRM","每组至少500样本后检查，p<0.001触发暂停","暂停扩量并排查分流"],["护栏","回滚阈值不得宽于版面最大相对恶化阈值","收紧回滚阈值"],["回滚","触发护栏即回上一阶段；连续两次触发回退至0%","修正后重新灰度"]],[20,86,44])
wb.save(os.path.join(ATT,"附件05_互斥灰度护栏矩阵.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="配置结论总览"
overview_ws = ws

# 分流机制核验
ws=wb.create_sheet("分流机制核验")
headers=["实验ID","实验名称","端侧范围","登录场景","申请分流单元","要求分流单元","单元核验","hash键配置","salt","配置结论"]
ws.cell(1,1,f"{ENTITY} · 分流机制配置核验").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EXPERIMENTS,4):
    vals=[e["id"],e["name"],e["scope"],e["login_state"],e["unit"],
          (f'=IF(OR(C{idx}="双端",C{idx}="独立站",D{idx}="登录态"),"用户ID","设备ID")',e["required_unit"]),
          (f'=IF(E{idx}=F{idx},"通过","未通过")',"通过" if e["unit_ok"] else "未通过"),
          (f'=IF(F{idx}="用户ID","SHA256(user_id+salt) mod 10000","SHA256(device_id+salt) mod 10000")',e["hash_key"]),
          HASH_SALT,
          (f'=IF(G{idx}="通过","按申请单元配置","退回改分流单元")',"按申请单元配置" if e["unit_ok"] else "退回改分流单元")]
    for j,v in enumerate(vals,1): put(ws,idx,j,v)
autowidth(ws,[10,28,12,12,14,14,12,36,24,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# bucket映射明细
ws=wb.create_sheet("bucket映射明细")
ws.cell(1,1,f"{ENTITY} · bucket映射、冲突与重映射核验").font=TF; ws.merge_cells("A1:R1")
bh=["实验ID","端侧范围","层级","申请起点","申请终点","申请桶宽","目标曝光比例","应有桶宽","桶宽核验","最终起点","最终终点","最终桶宽","映射结果","在跑重叠数","最终重叠数","bucket核验","占用资源数","申请冲突对象"]
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EXPERIMENTS,4):
    vals=[e["id"],e["scope"],e["layer"],e["req_start"],e["req_end"],
          (f'=E{idx}-D{idx}',e["requested_width"]),e["exposure"],
          (f'=ROUND(G{idx}*10000,0)',e["expected_width"]),
          (f'=IF(F{idx}=H{idx},"通过","未通过")',"通过" if e["width_match"] else "未通过"),
          e["final_start"],e["final_end"],(f'=K{idx}-J{idx}',e["final_width"]),
          (f'=IF(AND(D{idx}=J{idx},E{idx}=K{idx}),"按申请","重映射")',"重映射" if e["final_changed"] else "按申请"),
          (f'=SUMIFS($H$32:$H$127,$A$32:$A$127,"{e["id"]}")',e["requested_conflict_count"]),
          (f'=SUMIFS($H$133:$H$322,$A$133:$A$322,"{e["id"]}")+SUMIFS($H$133:$H$322,$B$133:$B$322,"{e["id"]}")',e["final_overlap_count"]),
          (f'=IF(O{idx}=0,"通过","未通过")',"通过" if e["final_overlap_count"]==0 else "未通过"),
          e["resource_count"],"、".join(e["requested_conflict_ids"]) or "无"]
    fmts={4:INT,5:INT,6:INT,7:PCT6,8:INT,10:INT,11:INT,12:INT,14:INT,15:INT,17:INT}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
ws.cell(18,1,"在跑实验bucket占用快照").font=TF; ws.merge_cells("A18:I18")
for j,h in enumerate(["实验ID","端侧范围","层级","起点","终点","宽度","互斥组","版面","状态"],1): put(ws,19,j,h,bold=True,fill=HDR)
for row,r in enumerate(RUNNING,20):
    vals=[r["id"],r["scope"],r["layer"],r["start"],r["end"],r["end"]-r["start"],r["group"],SURFACES[r["surface"]][0],"运行中"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (4,5,6) else None)
ws.cell(30,1,"申请范围 vs 在跑占用两两重叠核验（96对）").font=TF; ws.merge_cells("A30:I30")
for j,h in enumerate(["新实验ID","在跑实验ID","共享资源数","新起点","新终点","在跑起点","在跑终点","重叠标记","判读"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,p in enumerate(REQUESTED_PAIRS,32):
    vals=[p["new"],p["running"],p["shared"],p["new_start"],p["new_end"],p["run_start"],p["run_end"],
          (f'=IF(AND(C{row}>0,D{row}<G{row},E{row}>F{row}),1,0)',p["overlap"]),
          (f'=IF(H{row}=1,"冲突","兼容")',"冲突" if p["overlap"] else "兼容")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4,5,6,7,8) else None)
ws.cell(131,1,"最终占用两两重叠核验（190对，含在跑+新建）").font=TF; ws.merge_cells("A131:I131")
for j,h in enumerate(["实验A","实验B","共享资源数","A起点","A终点","B起点","B终点","重叠标记","判读"],1): put(ws,132,j,h,bold=True,fill=HDR)
for row,p in enumerate(FINAL_PAIRS,133):
    vals=[p["a"],p["b"],p["shared"],p["a_start"],p["a_end"],p["b_start"],p["b_end"],
          (f'=IF(AND(C{row}>0,D{row}<G{row},E{row}>F{row}),1,0)',p["overlap"]),
          (f'=IF(H{row}=1,"冲突","兼容")',"冲突" if p["overlap"] else "兼容")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,4,5,6,7,8) else None)
put(ws,325,1,"最终重叠对合计",bold=True); put(ws,325,2,("=SUM(H133:H322)",FINAL_OVERLAP_TOTAL),fmt=INT,bold=True)
put(ws,326,1,"闭合结论",bold=True); put(ws,326,2,(f'=IF(B325=0,"通过","失败")',"通过" if FINAL_OVERLAP_TOTAL==0 else "失败"),bold=True)
autowidth(ws,[12,12,10,12,12,12,14,12,12,12,12,12,12,12,12,12,12,24]); wrap_all(ws,1); ws.freeze_panes="A4"

# 互斥排除核验
ws=wb.create_sheet("互斥排除核验")
ws.cell(1,1,f"{ENTITY} · 与在跑实验互斥规则核验").font=TF; ws.merge_cells("A1:L1")
for j,h in enumerate(["新实验ID","在跑实验ID","来源"],1): put(ws,3,j,h,bold=True,fill=HDR)
row_no=4
for e in EXPERIMENTS:
    for rid in e["declared"]:
        put(ws,row_no,1,e["id"]); put(ws,row_no,2,rid); put(ws,row_no,3,"申请单声明"); row_no += 1
assert row_no == 17
ws.cell(20,1,"互斥需求矩阵（12个新实验×8个在跑实验）").font=TF; ws.merge_cells("A20:L20")
mh=["新实验ID","在跑实验ID","新实验互斥组","在跑互斥组","新端侧","在跑端侧","同组标记","端侧重叠","应配置互斥","已声明","遗漏","核验结论"]
for j,h in enumerate(mh,1): put(ws,21,j,h,bold=True,fill=HDR)
for row,p in enumerate(MUTEX_PAIRS,22):
    vals=[p["new"],p["running"],p["new_group"],p["run_group"],p["new_scope"],p["run_scope"],
          (f'=IF(C{row}=D{row},1,0)',p["same_group"]),
          (f'=IF(OR(E{row}=F{row},E{row}="双端",F{row}="双端"),1,0)',p["platform_overlap"]),
          (f'=IF(AND(G{row}=1,H{row}=1),1,0)',p["required"]),
          (f'=COUNTIFS($A$4:$A$16,"{p["new"]}",$B$4:$B$16,"{p["running"]}")',p["declared"]),
          (f'=IF(AND(I{row}=1,J{row}=0),1,0)',p["missing"]),
          (f'=IF(K{row}=1,"遗漏","闭合")',"遗漏" if p["missing"] else "闭合")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (7,8,9,10,11) else None)
summary=[("应配置互斥对","=SUM(I22:I117)",REQUIRED_MUTEX_TOTAL),("已声明必要互斥对","=SUMIFS(J22:J117,I22:I117,1)",DECLARED_REQUIRED_TOTAL),("遗漏互斥对","=SUM(K22:K117)",MISSING_MUTEX_TOTAL)]
for row,(name,formula,val) in enumerate(summary,120): put(ws,row,1,name,bold=True); put(ws,row,2,(formula,val),fmt=INT,bold=True)
put(ws,123,1,"互斥勾稽差",bold=True); put(ws,123,2,("=ROUND(B120-B121-B122,0)",REQUIRED_MUTEX_TOTAL-DECLARED_REQUIRED_TOTAL-MISSING_MUTEX_TOTAL),fmt=INT,bold=True)
put(ws,124,1,"闭合结论",bold=True); put(ws,124,2,(f'=IF(B123=0,"通过","失败")',"通过"),bold=True)
autowidth(ws,[14,14,20,20,12,12,12,12,12,12,10,12]); wrap_all(ws,1); ws.freeze_panes="A22"

# 样本量达标估算
ws=wb.create_sheet("样本量达标估算")
ws.cell(1,1,f"{ENTITY} · 样本量、达标天数与SRM启动日估算").font=TF; ws.merge_cells("A1:W1")
sh=["实验ID","版面","日均可分流对象","目标曝光比例","日入组流量","基线转化率","相对MDE","目标转化率","绝对差","对照组占比","实验组占比","比例核验","所需总样本","达标天数","窗口开始","窗口结束","窗口天数","样本核验","超窗天数","窗口内最低曝光","曝光缺口","SRM首日","样本结论"]
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EXPERIMENTS,4):
    vals=[e["id"],e["surface_name"],e["daily_traffic"],e["exposure"],
          (f'=ROUND(C{idx}*D{idx},2)',round(e["daily_enrolled"],2)),e["p0"],e["mde"],
          (f'=F{idx}*(1+G{idx})',e["p1"]),(f'=H{idx}-F{idx}',e["delta"]),e["control"],e["treatment"],
          (f'=IF(ROUND(J{idx}+K{idx},6)=1,"通过","未通过")',"通过" if e["split_ok"] else "未通过"),
          (f'=ROUNDUP((($B$23+$B$24)^2)*(F{idx}*(1-F{idx})/J{idx}+H{idx}*(1-H{idx})/K{idx})/(I{idx}*I{idx}),0)',e["required_total"]),
          (f'=ROUNDUP(M{idx}/E{idx},0)',e["required_days"]),e["start"],e["end"],
          (f'=P{idx}-O{idx}+1',e["window_days"]),
          (f'=IF(N{idx}<=Q{idx},"通过","未通过")',"通过" if e["sample_ok"] else "未通过"),
          (f'=MAX(N{idx}-Q{idx},0)',max(e["required_days"]-e["window_days"],0)),
          (f'=M{idx}/(C{idx}*Q{idx})',e["min_exposure_for_window"]),
          (f'=MAX(T{idx}-D{idx},0)',e["exposure_gap"]),
          (f'=ROUNDUP($B$25/(E{idx}*MIN(J{idx},K{idx})),0)',e["srm_first_day"]),
          (f'=IF(R{idx}="通过","窗口内可达","达标超窗")',"窗口内可达" if e["sample_ok"] else "达标超窗")]
    fmts={3:INT,4:PCT6,5:NUM2,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:PCT6,13:INT,14:INT,15:"yyyy-mm-dd",16:"yyyy-mm-dd",17:INT,19:INT,20:PCT6,21:PCT6,22:INT}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
ws.cell(19,1,"统计参数").font=TF; ws.merge_cells("A19:C19")
for j,h in enumerate(["参数","取值","说明"],1): put(ws,20,j,h,bold=True,fill=HDR)
params=[("alpha",ALPHA,"双侧检验"),("power",POWER,"统计功效"),("z_alpha_half",Z_ALPHA,"由alpha/2反查"),("z_power",Z_POWER,"由power反查"),("SRM最小每组样本",SRM_MIN_PER_ARM,"SRM启动门槛"),("SRM p值阈值",SRM_P_THRESHOLD,"SRM告警阈值")]
for row,(a,b,c) in enumerate(params,21): put(ws,row,1,a); put(ws,row,2,b,fmt='0.000000000000'); put(ws,row,3,c)
autowidth(ws,[10,22,16,14,14,12,12,12,12,12,12,12,14,12,14,14,12,12,12,16,14,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 灰度护栏配置
ws=wb.create_sheet("灰度护栏配置")
ws.cell(1,1,f"{ENTITY} · 灰度、SRM与护栏上线配置核验").font=TF; ws.merge_cells("A1:U1")
gh=["实验ID","版面","首阶段","第二阶段","终态阶段","阶段递增","首阶段合规","回滚阈值","护栏阈值","回滚合规","最少小时","观察时长合规","SRM p阈值","SRM每组样本","灰度核验","建议首阶段","建议回滚阈值","目标曝光","首阶段版面曝光","终态版面曝光","配置建议"]
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EXPERIMENTS,4):
    monotone=int(e["stage1"] < e["stage2"] < e["stage3"] and e["stage3"] == 1.0)
    initial_ok=int(e["stage1"] <= 0.10); rollback_ok=int(e["rollback"] <= e["guardrail"]); hold_ok=int(e["hold"] >= 24)
    vals=[e["id"],e["surface_name"],e["stage1"],e["stage2"],e["stage3"],
          (f'=IF(AND(C{idx}<D{idx},D{idx}<E{idx},E{idx}=1),1,0)',monotone),
          (f'=IF(C{idx}<=0.1,1,0)',initial_ok),e["rollback"],e["guardrail"],
          (f'=IF(H{idx}<=I{idx},1,0)',rollback_ok),e["hold"],
          (f'=IF(K{idx}>=24,1,0)',hold_ok),SRM_P_THRESHOLD,SRM_MIN_PER_ARM,
          (f'=IF(AND(F{idx}=1,G{idx}=1,J{idx}=1,L{idx}=1),"通过","未通过")',"通过" if e["gray_ok"] else "未通过"),
          (f'=MIN(C{idx},0.1)',min(e["stage1"],0.1)),(f'=MIN(H{idx},I{idx})',min(e["rollback"],e["guardrail"])),
          (f"='样本量达标估算'!D{idx}",e["exposure"]),(f'=R{idx}*C{idx}',e["exposure"]*e["stage1"]),(f'=R{idx}*E{idx}',e["exposure"]*e["stage3"]),
          (f'=IF(O{idx}="通过","按申请灰度","压回10%以下并收紧回滚阈值")',"按申请灰度" if e["gray_ok"] else "压回10%以下并收紧回滚阈值")]
    fmts={3:PCT6,4:PCT6,5:PCT6,6:INT,7:INT,8:PCT6,9:PCT6,10:INT,11:INT,12:INT,13:'0.000000',14:INT,16:PCT6,17:PCT6,18:PCT6,19:PCT6,20:PCT6}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
autowidth(ws,[10,22,12,12,12,12,12,12,12,12,12,14,12,14,12,12,14,12,16,16,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 实验逐项配置
ws=wb.create_sheet("实验逐项配置")
ws.cell(1,1,f"{ENTITY} · 12个新实验逐项分流配置判定").font=TF; ws.merge_cells("A1:AK1")
headers=["实验ID","实验名称","主责岗位","版面","端侧范围","层级","申请分流单元","要求分流单元","单元核验","申请桶起点","申请桶终点","最终桶起点","最终桶终点","映射结果","桶宽核验","申请重叠数","最终重叠数","缺失互斥对数","互斥核验","分组比例核验","所需总样本","达标天数","窗口天数","样本核验","灰度核验","最终配置结论","执行动作","边界判例","优先级","bucket冲突标记","互斥遗漏标记","样本超窗标记","灰度不合规标记","单元错误标记","桶宽不匹配标记","最终重映射标记","级联重映射标记"]
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EXPERIMENTS,4):
    issue_text="、".join(e["issues"]) or "无"
    vals=[e["id"],e["name"],e["owner"],e["surface_name"],e["scope"],e["layer"],e["unit"],
          (f"='分流机制核验'!F{idx}",e["required_unit"]),(f"='分流机制核验'!G{idx}","通过" if e["unit_ok"] else "未通过"),
          e["req_start"],e["req_end"],(f"='bucket映射明细'!J{idx}",e["final_start"]),(f"='bucket映射明细'!K{idx}",e["final_end"]),
          (f"='bucket映射明细'!M{idx}","重映射" if e["final_changed"] else "按申请"),(f"='bucket映射明细'!I{idx}","通过" if e["width_match"] else "未通过"),
          (f"='bucket映射明细'!N{idx}",e["requested_conflict_count"]),(f"='bucket映射明细'!O{idx}",e["final_overlap_count"]),
          (f'=SUMIFS(\'互斥排除核验\'!$K$22:$K$117,\'互斥排除核验\'!$A$22:$A$117,"{e["id"]}")',len(e["missing_mutex"])),
          (f'=IF(R{idx}=0,"通过","未通过")',"通过" if not e["missing_mutex"] else "未通过"),
          (f"='样本量达标估算'!L{idx}","通过" if e["split_ok"] else "未通过"),(f"='样本量达标估算'!M{idx}",e["required_total"]),
          (f"='样本量达标估算'!N{idx}",e["required_days"]),(f"='样本量达标估算'!Q{idx}",e["window_days"]),(f"='样本量达标估算'!R{idx}","通过" if e["sample_ok"] else "未通过"),
          (f"='灰度护栏配置'!O{idx}","通过" if e["gray_ok"] else "未通过"),
          (f'=IF(OR(I{idx}="未通过",T{idx}="未通过"),"暂缓配置",IF(X{idx}="未通过","重估后配置",IF(OR(O{idx}="未通过",P{idx}>0,N{idx}="重映射",R{idx}>0,Q{idx}>0,Y{idx}="未通过"),"修正后配置","直接配置")))',e["status"]),
          (f'=IF(Z{idx}="直接配置","按最终bucket写入，开启5%灰度与SRM/护栏监控",IF(Z{idx}="修正后配置","修正bucket/互斥/灰度后发布配置",IF(Z{idx}="重估后配置","调整MDE、流量或窗口后重新估算","退回申请，先修正分流单元或分组比例")))',e["action"]),
          issue_text,
          (f'=IF(Z{idx}="暂缓配置",1,IF(Z{idx}="重估后配置",2,IF(Z{idx}="修正后配置",3,4)))',{"暂缓配置":1,"重估后配置":2,"修正后配置":3,"直接配置":4}[e["status"]]),
          (f'=IF(P{idx}>0,1,0)',int(e["requested_conflict_count"]>0)),(f'=IF(R{idx}>0,1,0)',int(bool(e["missing_mutex"]))),
          (f'=IF(X{idx}="未通过",1,0)',int(not e["sample_ok"])),(f'=IF(Y{idx}="未通过",1,0)',int(not e["gray_ok"])),
          (f'=IF(I{idx}="未通过",1,0)',int(not e["unit_ok"])),(f'=IF(O{idx}="未通过",1,0)',int(not e["width_match"])),
          (f'=IF(N{idx}="重映射",1,0)',int(e["final_changed"])),(f'=IF(AND(P{idx}=0,O{idx}="通过",N{idx}="重映射"),1,0)',int(e["cascade_remap"]))]
    fmts={10:INT,11:INT,12:INT,13:INT,16:INT,17:INT,18:INT,21:INT,22:INT,23:INT,29:INT,30:INT,31:INT,32:INT,33:INT,34:INT,35:INT,36:INT,37:INT}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
autowidth(ws,[10,28,16,20,12,8,14,14,12,12,12,12,12,12,12,12,12,14,12,14,14,12,12,12,12,14,42,34,10,14,14,14,16,14,16,16,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# 配置结论总览（第一张表，后填）
ws=overview_ws
ws.cell(1,1,f"{ENTITY} · 独立站/APP新实验分流规则配置方案").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [(3,"配置时点",CONFIG_DATE,"yyyy-mm-dd"),(4,"bucket空间",BUCKET_SPACE,INT),(5,"alpha",ALPHA,'0.000000'),(6,"power",POWER,'0.000000'),(7,"SRM每组样本门槛",SRM_MIN_PER_ARM,INT),(8,"SRM p值阈值",SRM_P_THRESHOLD,'0.000000')]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,10,j,h,bold=True,fill=HDR)
metrics=[
 ("新实验申请数",("=COUNTA('实验逐项配置'!A4:A15)",12),"附件02申请单"),
 ("直接配置",('=COUNTIF(\'实验逐项配置\'!Z4:Z15,"直接配置")',STATUS_CNT["直接配置"]),"全部核验通过"),
 ("修正后配置",('=COUNTIF(\'实验逐项配置\'!Z4:Z15,"修正后配置")',STATUS_CNT["修正后配置"]),"bucket/互斥/灰度修正"),
 ("重估后配置",('=COUNTIF(\'实验逐项配置\'!Z4:Z15,"重估后配置")',STATUS_CNT["重估后配置"]),"达标天数超窗"),
 ("暂缓配置",('=COUNTIF(\'实验逐项配置\'!Z4:Z15,"暂缓配置")',STATUS_CNT["暂缓配置"]),"分流单元或比例退回"),
 ("在跑bucket冲突实验",("=SUM('实验逐项配置'!AD4:AD15)",len(REQ_CONFLICT_IDS)),"N03~N08"),
 ("最终重映射实验",("=SUM('实验逐项配置'!AJ4:AJ15)",len(REMAPPED_IDS)),"含宽度修正与级联"),
 ("级联重映射实验",("=SUM('实验逐项配置'!AK4:AK15)",len(CASCADE_IDS)),"N10"),
 ("桶宽不匹配实验",("=SUM('实验逐项配置'!AI4:AI15)",len(WIDTH_MISMATCH_IDS)),"N09"),
 ("分流单元错误实验",("=SUM('实验逐项配置'!AH4:AH15)",len(UNIT_FAIL_IDS)),"N08"),
 ("应配置互斥对",("='互斥排除核验'!B120",REQUIRED_MUTEX_TOTAL),"同组且端侧重叠"),
 ("已声明必要互斥对",("='互斥排除核验'!B121",DECLARED_REQUIRED_TOTAL),"申请单声明"),
 ("遗漏互斥对",("='互斥排除核验'!B122",MISSING_MUTEX_TOTAL),"N04/N07"),
 ("样本窗口内达标",('=COUNTIF(\'实验逐项配置\'!X4:X15,"通过")',SAMPLE_PASS),"10个实验"),
 ("样本达标超窗",('=COUNTIF(\'实验逐项配置\'!X4:X15,"未通过")',len(SAMPLE_FAIL_IDS)),"N06/N10"),
 ("所需总样本合计",("=SUM('实验逐项配置'!U4:U15)",REQUIRED_PARTICIPANT_TOTAL),"12个实验合计"),
 ("达标天数合计",("=SUM('实验逐项配置'!V4:V15)",REQUIRED_DAYS_TOTAL),"用于排期"),
 ("最长达标天数",("=MAX('实验逐项配置'!V4:V15)",max(e["required_days"] for e in EXPERIMENTS)),"N06"),
 ("平均达标天数",("=AVERAGE('实验逐项配置'!V4:V15)",REQUIRED_DAYS_AVG),"12个实验均值"),
 ("灰度不合规实验",("=SUM('实验逐项配置'!AG4:AG15)",len(GRAY_FAIL_IDS)),"N12"),
 ("最终bucket重叠对",("='bucket映射明细'!B325",FINAL_OVERLAP_TOTAL),"必须为0"),
]
for i,row in enumerate(metrics,11):
    for j,v in enumerate(row,1):
        fmt=NUM2 if i==29 and j==2 else INT if j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,24,58]); wrap_all(ws,1)
put(ws,34,1,"闭合校验",bold=True); ws.merge_cells("A34:F34")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,35,j,h,bold=True,fill=HDR)
closure_rows=[
 ("结论分类闭合","=B12+B13+B14+B15",len(EXPERIMENTS),"=B11",len(EXPERIMENTS),"直接+修正+重估+暂缓=12"),
 ("互斥对闭合","='互斥排除核验'!B121+'互斥排除核验'!B122",REQUIRED_MUTEX_TOTAL,"='互斥排除核验'!B120",REQUIRED_MUTEX_TOTAL,"已声明+遗漏=应配置"),
 ("样本判定闭合","=B24+B25",len(EXPERIMENTS),"=B11",len(EXPERIMENTS),"达标+超窗=12"),
 ("最终bucket闭合","='bucket映射明细'!B325",0,"=0",0,"最终两两重叠必须为0"),
 ("分流单元判定闭合",f'={UNIT_PASS}+{len(UNIT_FAIL_IDS)}',len(EXPERIMENTS),"=B11",len(EXPERIMENTS),"通过+错误=12"),
 ("灰度判定闭合",f'={GRAY_PASS}+{len(GRAY_FAIL_IDS)}',len(EXPERIMENTS),"=B11",len(EXPERIMENTS),"通过+不合规=12"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,36):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
for j,h in enumerate(["最终结论","数量","占比","实验ID"],1): put(ws,44,j,h,bold=True,fill=HDR)
status_ids={s:"、".join(e["id"] for e in EXPERIMENTS if e["status"]==s) for s in ["直接配置","修正后配置","重估后配置","暂缓配置"]}
for row,s in enumerate(["直接配置","修正后配置","重估后配置","暂缓配置"],45):
    vals=[s,(f'=COUNTIF(\'实验逐项配置\'!$Z$4:$Z$15,"{s}")',STATUS_CNT[s]),(f'=B{row}/12',STATUS_CNT[s]/12),status_ids[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,49,1,"合计",bold=True); put(ws,49,2,("=SUM(B45:B48)",len(EXPERIMENTS)),fmt=INT,bold=True); put(ws,49,3,("=SUM(C45:C48)",1.0),fmt=PCT6,bold=True)

# 边界判例矩阵
ws=wb.create_sheet("边界判例矩阵")
ws.cell(1,1,f"{ENTITY} · 分流配置边界判例矩阵").font=TF; ws.merge_cells("A1:H1")
edge_headers=["判例ID","边界类型","命中实验","输入表现","配置处置","数量口径","数量","核验结论"]
for j,h in enumerate(edge_headers,1): put(ws,3,j,h,bold=True,fill=HDR)
edge_rows=[
 ("B-01","bucket冲突","N03、N04、N05、N06、N07、N08","申请范围与在跑占用相交","重映射到同层同端侧空闲bucket","命中实验数",("=SUM('实验逐项配置'!AD4:AD15)",len(REQ_CONFLICT_IDS)),"覆盖"),
 ("B-02","级联重映射","N10","N09桶宽修正后占用2200-3700，N10申请范围被动冲突","按最终占用顺序级联重映射","命中实验数",("=SUM('实验逐项配置'!AK4:AK15)",len(CASCADE_IDS)),"覆盖"),
 ("B-03","互斥规则遗漏","N04、N07","同互斥组在跑实验未声明","补齐R02/R07互斥后发布","命中实验数",("=SUM('实验逐项配置'!AE4:AE15)",len(MISSING_MUTEX_IDS)),"覆盖"),
 ("B-04","达标天数超窗口","N06、N10","N06需65天/窗口21天；N10需61天/窗口28天","调整MDE、流量或窗口后重估","超窗实验数",("=SUM('实验逐项配置'!AF4:AF15)",len(SAMPLE_FAIL_IDS)),"覆盖"),
 ("B-05","灰度比例与回滚","N12","首阶段25%超过10%上限，回滚5%宽于护栏3%","首阶段压至10%以下，回滚阈值收紧至3%或更严","不合规实验数",("=SUM('实验逐项配置'!AG4:AG15)",len(GRAY_FAIL_IDS)),"覆盖"),
 ("B-06","分流单元错误","N08","双端实验错误使用设备ID","改用用户ID哈希后重新提交","错误实验数",("=SUM('实验逐项配置'!AH4:AH15)",len(UNIT_FAIL_IDS)),"覆盖"),
 ("B-07","桶宽不匹配","N09","申请桶宽1000，不等于15%×10000=1500","按应有桶宽1500重映射","不匹配实验数",("=SUM('实验逐项配置'!AI4:AI15)",len(WIDTH_MISMATCH_IDS)),"覆盖"),
]
for row,er in enumerate(edge_rows,4):
    for j,v in enumerate(er,1): put(ws,row,j,v,fmt=INT if j==7 else None)
put(ws,13,1,"判例覆盖合计",bold=True); put(ws,13,2,("=COUNTA(A4:A10)",7),fmt=INT,bold=True); put(ws,13,3,(f'=IF(B13=7,"通过","失败")',"通过"),bold=True)
autowidth(ws,[10,20,28,52,52,18,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 配置说明与源数据快照
ws=wb.create_sheet("配置说明")
ws.cell(1,1,f"{ENTITY} · 配置说明与源数据快照").font=TF; ws.merge_cells("A1:W1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("区间口径","bucket为0-9999左闭右开；目标曝光比例×10000必须为整数桶宽"),
 ("双端占用","双端实验同时占用独立站与APP同层bucket资源，两个资源空间使用同一区间"),
 ("分流单元","双端/独立站/登录态实验用用户ID；只有APP预登录实验允许设备ID"),
 ("互斥","同互斥组且端侧重叠的在跑实验必须声明；互斥不豁免bucket不相交"),
 ("样本量","双侧alpha=0.05、power=0.80，按对照/实验组占比复算总样本"),
 ("灰度","首阶段≤目标流量10%，阶段严格递增到100%，每阶段至少24小时"),
 ("SRM/护栏","每组500样本启动SRM；p<0.001或护栏触发即暂停扩量，回滚阈值不得宽于护栏"),
 ("非直通区间","修正、重估或暂缓实验的最终bucket为预审建议区间；前置条件修正后才允许写入平台"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(14,1,"新实验输入与最终配置快照").font=TF; ws.merge_cells("A14:W14")
snap_headers=["实验ID","名称","端侧","层级","分流单元","互斥组","基线","MDE","曝光","对照","实验组","申请起点","申请终点","最终起点","最终终点","状态","结论","缺失互斥","开始日","结束日","达标天数","窗口天数","问题"]
for j,h in enumerate(snap_headers,1): put(ws,15,j,h,bold=True,fill=HDR)
for row,e in enumerate(EXPERIMENTS,16):
    vals=[e["id"],e["name"],e["scope"],e["layer"],e["unit"],e["group"],e["p0"],e["mde"],e["exposure"],e["control"],e["treatment"],e["req_start"],e["req_end"],e["final_start"],e["final_end"],e["status"],"、".join(e["missing_mutex"]) or "无",e["start"],e["end"],e["required_days"],e["window_days"],"、".join(e["issues"]) or "无"]
    # 第16列保留结论，第17列缺失互斥；标题列位按23列写入。
    vals=[e["id"],e["name"],e["scope"],e["layer"],e["unit"],e["group"],e["p0"],e["mde"],e["exposure"],e["control"],e["treatment"],e["req_start"],e["req_end"],e["final_start"],e["final_end"],e["status"],"配置完成",("、".join(e["missing_mutex"]) or "无"),e["start"],e["end"],e["required_days"],e["window_days"],("、".join(e["issues"]) or "无")]
    fmts={7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:INT,13:INT,14:INT,15:INT,19:"yyyy-mm-dd",20:"yyyy-mm-dd",21:INT,22:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(31,1,"在跑实验快照").font=TF; ws.merge_cells("A31:I31")
for j,h in enumerate(["实验ID","名称","端侧","层级","互斥组","起点","终点","宽度","状态"],1): put(ws,32,j,h,bold=True,fill=HDR)
for row,r in enumerate(RUNNING,33):
    vals=[r["id"],r["name"],r["scope"],r["layer"],r["group"],r["start"],r["end"],r["end"]-r["start"],"运行中"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (6,7,8) else None)
autowidth(ws,[12,28,12,10,14,18,12,12,12,12,12,12,12,12,12,14,14,16,14,14,12,12,36]); wrap_all(ws,1)

# Save and independent readback validation.
name="实验分流规则配置方案.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["实验逐项配置"]
for idx,e in enumerate(EXPERIMENTS,4):
    unit_bad=detail.cell(idx,9).value == "未通过"
    split_bad=detail.cell(idx,20).value == "未通过"
    sample_bad=detail.cell(idx,24).value == "未通过"
    correction=(detail.cell(idx,15).value == "未通过" or detail.cell(idx,16).value > 0 or detail.cell(idx,14).value == "重映射" or detail.cell(idx,18).value > 0 or detail.cell(idx,17).value > 0 or detail.cell(idx,25).value == "未通过")
    expected="暂缓配置" if unit_bad or split_bad else "重估后配置" if sample_bad else "修正后配置" if correction else "直接配置"
    assert expected == detail.cell(idx,26).value,(idx,expected,detail.cell(idx,26).value)
assert sum(wv["配置结论总览"].cell(r,2).value for r in range(12,16)) == len(EXPERIMENTS)
assert all(wv["配置结论总览"].cell(r,4).value == 0 for r in range(36,42))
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
status_order=["直接配置","修正后配置","重估后配置","暂缓配置"]
status_ids={s:[e["id"] for e in EXPERIMENTS if e["status"]==s] for s in status_order}
RESULT_PCT={s:pct6(D(STATUS_CNT[s])/D(len(EXPERIMENTS))) for s in status_order}
CRIT_CLOSURE={
 "status_count":sum(STATUS_CNT.values())-len(EXPERIMENTS),
 "mutex_pairs":REQUIRED_MUTEX_TOTAL-DECLARED_REQUIRED_TOTAL-MISSING_MUTEX_TOTAL,
 "sample_split":SAMPLE_PASS+len(SAMPLE_FAIL_IDS)-len(EXPERIMENTS),
 "gray_split":GRAY_PASS+len(GRAY_FAIL_IDS)-len(EXPERIMENTS),
 "unit_split":UNIT_PASS+len(UNIT_FAIL_IDS)-len(EXPERIMENTS),
 "split_ratio_split":SPLIT_PASS+len(SPLIT_FAIL_IDS)-len(EXPERIMENTS),
 "width_split":WIDTH_PASS+len(WIDTH_MISMATCH_IDS)-len(EXPERIMENTS),
 "final_bucket_overlap":FINAL_OVERLAP_TOTAL,
}
assert all(v == 0 for v in CRIT_CLOSURE.values()),CRIT_CLOSURE
resource_usage={}
for key,rows in ALLOC_OCC.items():
    resource_usage["|".join(key)]=sum(b-a for a,b,_ in rows)
RESOURCE_TOTAL_CAPACITY=len(resource_usage)*BUCKET_SPACE
RESOURCE_USED_TOTAL=sum(resource_usage.values())

stats_core={
 "experiment_total":len(EXPERIMENTS),"running_experiment_total":len(RUNNING),"status_counts":{s:STATUS_CNT[s] for s in status_order},"status_ids":status_ids,"status_pct6":RESULT_PCT,
 "bucket_space":BUCKET_SPACE,"bucket_requested_conflict_experiments":len(REQ_CONFLICT_IDS),"bucket_requested_conflict_ids":REQ_CONFLICT_IDS,
 "bucket_requested_overlap_pairs":REQUESTED_OVERLAP_PAIR_TOTAL,"bucket_final_remapped_experiments":len(REMAPPED_IDS),"bucket_final_remapped_ids":REMAPPED_IDS,
 "bucket_cascade_remap_ids":CASCADE_IDS,"bucket_width_mismatch_ids":WIDTH_MISMATCH_IDS,"bucket_final_overlap_pairs":FINAL_OVERLAP_TOTAL,
 "mutex_required_pairs":REQUIRED_MUTEX_TOTAL,"mutex_declared_required_pairs":DECLARED_REQUIRED_TOTAL,"mutex_missing_pairs":MISSING_MUTEX_TOTAL,"mutex_missing_experiment_ids":MISSING_MUTEX_IDS,
 "sample_pass_count":SAMPLE_PASS,"sample_fail_count":len(SAMPLE_FAIL_IDS),"sample_fail_ids":SAMPLE_FAIL_IDS,
 "required_participant_total":REQUIRED_PARTICIPANT_TOTAL,"required_days_total":REQUIRED_DAYS_TOTAL,"required_days_avg":REQUIRED_DAYS_AVG,"required_days_max":max(e["required_days"] for e in EXPERIMENTS),"required_days_min":min(e["required_days"] for e in EXPERIMENTS),
 "gray_pass_count":GRAY_PASS,"gray_fail_ids":GRAY_FAIL_IDS,"unit_pass_count":UNIT_PASS,"unit_fail_ids":UNIT_FAIL_IDS,"split_pass_count":SPLIT_PASS,"width_pass_count":WIDTH_PASS,
 "resource_usage_buckets":resource_usage,"resource_total_capacity":RESOURCE_TOTAL_CAPACITY,"resource_used_total":RESOURCE_USED_TOTAL,"resource_used_pct6":pct6(D(RESOURCE_USED_TOTAL)/D(RESOURCE_TOTAL_CAPACITY)),
 "z_alpha_half":Z_ALPHA,"z_power":Z_POWER,"alpha":ALPHA,"power":POWER,"srm_min_per_arm":SRM_MIN_PER_ARM,"srm_p_threshold":SRM_P_THRESHOLD,
}
TODAY=date.today().isoformat()

skill_desc="业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。"
roles="实验平台运营、数据分析师、增长产品经理、独立站运营、电商运营经理、CRO专员"
ability_options="实验分流机制配置 ||| 分组比例与bucket映射 ||| 排除与互斥规则核验 ||| 样本量与达标天数估算 ||| 灰度/SRM/护栏上线配置 ||| 分流配置方案交付 [6/6]"

prompt=f"""你是{ENTITY}实验平台运营。2026-12-15需为独立站与APP端12个新实验完成2027-01-05启停的实验分流规则配置，输出《实验分流规则配置方案.xlsx》，供实验平台写入、增长评审、灰度上线与后续审计使用。

现提供：附件01分流配置任务书与规则；附件02新实验配置申请单（12个实验，含端侧、层级、分流单元、分组比例、申请bucket、互斥声明、灰度与回滚参数）；附件03在跑实验与bucket占用台账（8个在跑实验）；附件04流量基线与统计参数；附件05互斥灰度护栏矩阵。

请完成：①核验分流机制，双端/独立站/登录态实验必须使用用户ID哈希，仅APP预登录实验允许设备ID哈希，hash空间为10000个bucket且区间左闭右开；②核验对照组与实验组比例闭合、目标曝光比例与申请桶宽一致，基于在跑占用和新实验最终占用复算bucket冲突，必要时在同层同端侧重映射；③按互斥组与端侧重叠关系核验与在跑实验的互斥声明，识别遗漏；④按双侧alpha=0.05、power=0.80、基线转化率、相对MDE、日均可分流对象、目标曝光比例和组内占比复算所需总样本、达标天数、窗口内最低曝光与SRM启动日；⑤核验灰度阶段、SRM门槛、护栏阈值和回滚配置，首阶段不得超过目标流量10%，回滚阈值不得宽于护栏；⑥交付逐实验最终配置结论、执行动作、最终bucket区间、边界判例矩阵与闭合校验。

注意：本题只做实验上线前的分流规则配置与核验，不做实验效果显著性检验，也不输出放量后的因果结论。百分比保留6位小数；样本量与天数向上取整；12个实验的判定、互斥对、bucket重叠、样本窗口与灰度核验必须全部闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《实验分流规则配置方案》目标结论
（{ENTITY} · 独立站/APP新实验 · 配置时点2026-12-15）

一、总体结论
12个新实验申请完成分流机制、bucket映射、互斥排除、样本量达标和灰度护栏核验。最终结论为直接配置3个、修正后配置6个、重估后配置2个、暂缓配置1个；占比分别为25.000000%、50.000000%、16.666667%、8.333333%，合计12个。最终占用经190组两两复算后bucket重叠为0。

二、分流机制与分组比例
分流单元核验通过11个，仅N08暂缓：该实验横跨独立站与APP且为登录态，却申请设备ID，必须改用用户ID哈希后重新提交。12个实验对照组+实验组比例均为100%，分组比例闭合；hash规则统一为SHA256(分流单元+salt) mod 10000。

三、bucket映射
申请范围与在跑占用直接冲突的实验为N03、N04、N05、N06、N07、N08，共6个；N09申请桶宽1000不等于15%×10000=1500，按应有宽度重映射至2200-3700；N10因N09宽度修正发生级联重映射至0-1000。最终重映射8个，按申请保留4个，所有最终区间在同一端侧同一层级不相交。

四、互斥排除
同互斥组且端侧重叠的在跑实验应配置互斥15对，申请单已声明必要互斥13对，遗漏2对：N04漏R02、N07漏R07。遗漏补齐前不得发布；互斥规则不豁免bucket不相交要求。

五、样本量与达标天数
10个实验可在申请窗口内达标，N06与N10超窗。12个实验所需总样本合计611100个，达标天数合计238天、均值19.83天、最长65天。N06需65天但窗口21天，超44天；N10需61天但窗口28天，超33天。两项均需调整MDE、提高目标曝光或延长窗口后重估。

六、灰度、SRM与护栏
灰度配置核验通过11个，仅N12不合规：首阶段25%超过目标流量10%的上限，且回滚阈值5%宽于商详页护栏3%。所有实验按每组500样本启动SRM检查，p值阈值为0.001；触发SRM或护栏即暂停扩量并回滚到上一阶段。

七、交付要求
交付物须保留12个实验的最终bucket区间、分流单元、互斥缺口、所需样本、达标天数、SRM首日、灰度修正建议、最终结论和执行动作；边界判例矩阵必须覆盖bucket冲突、级联重映射、互斥遗漏、达标超窗、灰度回滚、分流单元错误和桶宽不匹配。闭合校验须满足12个结论分类、15对互斥、10+2个样本判定、11+1个灰度判定、11+1个分流单元判定、最终重叠0，所有勾稽差为0。"""

steps=[
 "锁定配置口径：确认10000个bucket、左闭右开区间、双端实验双资源占用、用户ID/设备ID适用边界、灰度与SRM门槛。",
 "核验分流机制与分组比例：逐实验比较申请分流单元与规则要求，复核对照组和实验组比例合计为100%。",
 "复算bucket占用：读取8个在跑实验占用，检查12个申请区间宽度与重叠，按同层同端侧首个空闲区间生成最终映射，并做190组最终两两重叠核验。",
 "核验互斥排除：按互斥组和端侧重叠生成15对应配置关系，与申请声明逐对核对，定位N04/R02和N07/R07遗漏。",
 "估算样本量与达标天数：用alpha、power、基线转化率、相对MDE和组内占比复算所需总样本，再按日入组流量折算达标天数、窗口内最低曝光和SRM首日。",
 "核验灰度与交付：检查首阶段、阶段递增、观察时长、回滚阈值和护栏阈值，输出逐实验结论、执行动作、边界判例矩阵与全部勾稽闭合。",
]

rubrics=[
 ["分流机制配置正确","12个实验均须判定用户ID/设备ID；双端、独立站或登录态实验必须用户ID，仅APP预登录可设备ID；N08必须识别为暂缓","分流单元决定跨端一致性和用户级归因，错误单元会破坏实验随机化","附件01分流规则、附件02申请单、交付物分流机制核验","分流单元通过11个、错误1个；N08为唯一错误，容差±0","允许用不同hash实现描述，但必须保证同单元同盐确定映射且跨端用户一致","把双端设备ID视为合法、只看APP端不看登录态，或漏掉N08——机制核验失败"],
 ["分组比例与桶宽闭合正确","对照组+实验组比例必须为100%；目标曝光比例×10000必须等于申请桶宽；N09的1000桶宽与15%曝光不匹配","比例和桶宽是流量分配的源头，任一不闭合都会造成实际曝光偏差","附件02申请单、交付物样本量达标估算/bucket映射明细","比例核验通过12个；N09应有桶宽1500、申请桶宽1000，容差±0","允许申请方改曝光或改桶宽，但最终方案必须二者一致","只看百分比不看bucket宽度，或把左闭右开区间宽度多算1——映射失败"],
 ["bucket冲突识别与重映射正确","N03、N04、N05、N06、N07、N08与在跑占用直接冲突；最终重映射8个且190组两两重叠为0","同层同端侧bucket重叠会让用户同时进入不应并行的实验，污染随机化","附件03在跑台账、交付物bucket映射明细","直接冲突6个、最终重映射8个、最终重叠0，容差±0","允许选择其他空闲区间，但必须同层同端侧、宽度不变且双端同区间","只改冲突文字不改区间、跨层避让或双端只避让一端——bucket配置失败"],
 ["级联重映射边界处理正确","N09桶宽修正至2200-3700后，N10原申请3200-4200发生级联冲突，最终映射为0-1000","配置系统按顺序写入占用，单点修正会改变后续可用空间","交付物bucket映射明细/边界判例矩阵","级联重映射实验1个即N10，最终重叠0，容差±0","允许采用不同的确定性空闲区间算法，但必须披露级联影响并保持无重叠","孤立逐实验判断、不按最终占用复算，漏掉N10——级联判例失败"],
 ["互斥规则核验完整","同互斥组且端侧重叠的在跑实验必须声明；应配置15对、已声明13对、遗漏2对，N04漏R02、N07漏R07","互斥遗漏会让同一用户同时受相似策略影响，破坏实验归因","附件05互斥矩阵、交付物互斥排除核验","15=13+2闭合；遗漏实验2个，容差±0","允许补充更多保守互斥，但不得遗漏同组端侧重叠的在跑实验","只核对同版面、不看互斥组和双端重叠，或未给出缺失对象——互斥核验失败"],
 ["样本量公式与达标天数复算正确","按双侧alpha=0.05、power=0.80、基线率、相对MDE和组内占比复算总样本；12个合计611100个，达标天数合计238天","样本量低估会导致实验无功效，达标天数决定排期和窗口可行性","附件04统计参数、交付物样本量达标估算","总样本611100、天数合计238、均值19.83天，样本和天数向上取整，容差±0","允许使用等价两比例样本量公式，但必须体现组内占比并向上取整","只用经验阈值、不写公式、把MDE当绝对百分点或不向上取整——估算失败"],
 ["超窗判例与重估建议正确","N06需65天/窗口21天超44天；N10需61天/窗口28天超33天；两项最终为重估后配置","达标超窗说明当前流量、MDE和窗口组合不可行，不能带病上线","附件02申请窗口、交付物样本量达标估算/边界判例矩阵","样本窗口内达标10个、超窗2个；N06/N10天数与超窗天数容差±0","允许提出提高曝光、放宽MDE或延长窗口的任一等价方案，但必须量化","只写‘流量不足’不计算天数，或把超窗实验判为直接配置——排期判定失败"],
 ["灰度/SRM/护栏配置正确","首阶段≤目标流量10%、阶段递增至100%、每阶段≥24小时、每组500样本启动SRM、p阈值0.001；N12首阶段25%且回滚5%宽于护栏3%","灰度与护栏是上线风险控制，回滚阈值宽于护栏会让恶化先发生才处置","附件05灰度护栏矩阵、交付物灰度护栏配置","灰度通过11个、不合规1个；N12为唯一不合规，容差±0","允许更严格的首阶段和回滚阈值，但不得放宽护栏上限","把25%当小流量灰度、忽略回滚阈值与护栏比较或未配置SRM——上线门禁失败"],
 ["最终结论与边界判例矩阵完整","最终直接3、修正6、重估2、暂缓1；矩阵必须覆盖bucket冲突、级联重映射、互斥遗漏、达标超窗、灰度回滚、分流单元错误和桶宽不匹配","结论是平台写入和评审放行的唯一入口，判例矩阵保证边界不被平均数掩盖","交付物配置结论总览/实验逐项配置/边界判例矩阵","3+6+2+1=12；7类判例全覆盖，容差±0","允许调整判例展示顺序，但实验ID、数量和处置必须一致","只给汇总不给逐实验结论，或漏掉任一指定边界——交付失败"],
 ["分流配置治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先修正N08分流单元、N04/N07互斥声明、N12灰度回滚，或对N06/N10建立MDE-流量-窗口预审","加分项考察把配置底稿转化为实验平台治理和排期决策的能力","交付物配置结论总览、边界判例矩阵、实验逐项配置","建议必须引用具体实验ID、天数、比例或互斥对数量，不得为空泛表述","允许其他等价洞察，如按层级容量设置bucket预留或把互斥声明做成必填校验","只复述结论、无数据支撑，或建议绕过互斥/护栏直接上线——不构成加分"],
]

spec={
 "tid":TID,"s2":"业务实验与因果评估工作流","s3":"配置实验分流规则","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年实验平台运营与增长数据分析经验，主导过独立站、APP和双端实验分流平台建设；熟悉用户ID/设备ID哈希、10000 bucket分层映射、互斥与排除规则、两比例样本量估算、SRM校验、灰度扩量和护栏回滚；能够把实验申请单、在跑占用和流量基线转化为可审计、可复算、可写入平台的分流配置方案。",
 "prompt":prompt,
 "attach_list":"附件01_分流配置任务书与规则.xlsx；附件02_新实验配置申请单.xlsx；附件03_在跑实验与bucket占用台账.xlsx；附件04_流量基线与统计参数.xlsx；附件05_互斥灰度护栏矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为分流配置不是单表参数填写。附件01固化分流单元、bucket区间、互斥、样本量、灰度和SRM硬规则；附件02提供12个新实验的端侧、层级、比例、申请区间、互斥声明和灰度参数；附件03提供8个在跑实验的bucket占用，是冲突判断基准；附件04提供版面日均流量、护栏阈值和统计参数，决定达标天数；附件05提供互斥组矩阵、申请声明和上线门禁。缺任一附件，机制合法性、bucket映射、互斥遗漏、样本窗口或灰度回滚均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"实验分流规则配置方案.xlsx（deliverables/，9个工作表：配置结论总览/分流机制核验/bucket映射明细/互斥排除核验/样本量达标估算/灰度护栏配置/实验逐项配置/边界判例矩阵/配置说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出配置结论、关键数字和勾稽闭合；机制表判定用户ID/设备ID；bucket表保留12个申请区间、96组在跑重叠核验、190组最终两两核验和重映射结果；互斥表展开12×8需求矩阵并闭合15对关系；样本量表复算所需样本、达标天数、窗口最低曝光和SRM首日；灰度表核验阶段、回滚和护栏；逐项表汇总结论与动作；判例矩阵覆盖7类边界；说明表保存源数据快照。该底稿是实验平台写入、增长评审和上线审计的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"实验平台运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="实验分流机制配置 \\|\\|\\| 分组比例与bucket映射 \\|\\|\\| 排除与互斥规则核验 \\|\\|\\| 样本量与达标天数估算 \\|\\|\\| 灰度/SRM/护栏上线配置 \\|\\|\\| 分流配置方案交付 [6/6]"
task_md=f'''---
title: 配置实验分流规则 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置实验分流规则 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 配置实验分流规则 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 独立站+APP端新实验分流规则配置。配置时点为2026-12-15，对象是12个新实验申请与8个在跑实验。任务链路为分流机制核验→分组比例与bucket映射→互斥排除核验→样本量与达标天数估算→灰度/SRM/护栏上线配置→分流配置方案交付。

## 与同波其他题区隔

- 本题只做**实验上线前的分流规则配置与核验**，不定义业务假设、不检验实验效果、不做实时监控。
- 核心证据是用户ID/设备ID适用边界、10000 bucket左闭右开映射、互斥组、两比例样本量、达标天数、SRM和护栏回滚。
- 边界判例包含bucket冲突、级联重映射、互斥遗漏、达标超窗、灰度比例与回滚、分流单元错误、桶宽不匹配。
- 场景锚点为独立站+APP双端实验配置，不是单页面效果检验或实验复盘。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 新实验：12个；在跑实验：8个；最终结论：直接{STATUS_CNT["直接配置"]}、修正{STATUS_CNT["修正后配置"]}、重估{STATUS_CNT["重估后配置"]}、暂缓{STATUS_CNT["暂缓配置"]}，合计{sum(STATUS_CNT.values())}。
- bucket：申请范围与在跑占用直接冲突{len(REQ_CONFLICT_IDS)}个；最终重映射{len(REMAPPED_IDS)}个；级联重映射{len(CASCADE_IDS)}个；最终两两重叠{FINAL_OVERLAP_TOTAL}对。
- 互斥：应配置{REQUIRED_MUTEX_TOTAL}对、已声明{DECLARED_REQUIRED_TOTAL}对、遗漏{MISSING_MUTEX_TOTAL}对；N04漏R02、N07漏R07。
- 样本量：所需总样本{REQUIRED_PARTICIPANT_TOTAL}个；达标天数合计{REQUIRED_DAYS_TOTAL}天、均值{REQUIRED_DAYS_AVG:.2f}天、最长{max(e["required_days"] for e in EXPERIMENTS)}天；窗口内达标{SAMPLE_PASS}个、超窗{len(SAMPLE_FAIL_IDS)}个。
- 灰度/机制：灰度通过{GRAY_PASS}个、不合规{len(GRAY_FAIL_IDS)}个；分流单元通过{UNIT_PASS}个、错误{len(UNIT_FAIL_IDS)}个。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_分流配置任务书与规则.xlsx、附件02_新实验配置申请单.xlsx、附件03_在跑实验与bucket占用台账.xlsx、附件04_流量基线与统计参数.xlsx、附件05_互斥灰度护栏矩阵.xlsx
- `deliverables/`（1）：实验分流规则配置方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 配置实验分流规则 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置实验分流规则

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 配置实验分流规则 |
| 场景 | 独立站/APP新实验：用户ID哈希/设备ID、分组比例与bucket映射、互斥排除、样本量达标、灰度/SRM/护栏上线 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：实验分流机制配置、分组比例与bucket映射、排除与互斥规则核验、样本量与达标天数估算、灰度/SRM/护栏上线配置、分流配置方案交付。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 配置时点：2026-12-15；新实验窗口从2027-01-05开始，N10窗口至2027-02-01，其余11个实验至2027-01-25。
- bucket：每层每端侧10000个，左闭右开；双端实验同时占用独立站与APP同层资源。
- 分流单元：双端、独立站或登录态实验必须用户ID；仅APP预登录实验允许设备ID。
- 互斥：同互斥组且端侧重叠的在跑实验必须声明；互斥不豁免bucket不相交。
- 样本量：双侧alpha=0.05、power=0.80，按基线转化率、相对MDE和组内占比复算。
- 灰度：首阶段≤目标流量10%，阶段递增至100%，每组500样本启动SRM，回滚阈值不得宽于护栏。

## 与同波题目的实质区隔

本题是“配置实验分流规则”P1题，输入是实验申请、在跑占用和流量基线，输出是上线前配置方案。与定义假设题相比，本题不写因果估计量和H1/H0；与检验指标题相比，本题不计算z/t检验或实验结论；与监控运行质量题相比，本题不做运行期小时级或周度巡检，只配置上线门禁并识别申请阶段边界。

## 关键数字（stats.json实算）

- 结论：直接{STATUS_CNT["直接配置"]}、修正{STATUS_CNT["修正后配置"]}、重估{STATUS_CNT["重估后配置"]}、暂缓{STATUS_CNT["暂缓配置"]}；合计{sum(STATUS_CNT.values())}，闭合差{CRIT_CLOSURE["status_count"]}。
- 判例：直接={ "、".join(status_ids["直接配置"]) }；修正={ "、".join(status_ids["修正后配置"]) }；重估={ "、".join(status_ids["重估后配置"]) }；暂缓={ "、".join(status_ids["暂缓配置"]) }。
- bucket：直接冲突{len(REQ_CONFLICT_IDS)}个（{ "、".join(REQ_CONFLICT_IDS) }）；最终重映射{len(REMAPPED_IDS)}个；N09桶宽不匹配、N10级联重映射；最终重叠{FINAL_OVERLAP_TOTAL}。
- 互斥：应配置{REQUIRED_MUTEX_TOTAL}对=已声明{DECLARED_REQUIRED_TOTAL}对+遗漏{MISSING_MUTEX_TOTAL}对；遗漏闭合差{CRIT_CLOSURE["mutex_pairs"]}。
- 样本：总样本{REQUIRED_PARTICIPANT_TOTAL}个；达标天数合计{REQUIRED_DAYS_TOTAL}天、均值{REQUIRED_DAYS_AVG:.2f}天；N06需65/21天，N10需61/28天。
- 灰度：通过{GRAY_PASS}个、不合规{len(GRAY_FAIL_IDS)}个；N12首阶段25%且回滚5%宽于护栏3%。
- 机制：分流单元通过{UNIT_PASS}个、错误{len(UNIT_FAIL_IDS)}个；N08双端实验误用设备ID。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_分流配置任务书与规则.xlsx、附件02_新实验配置申请单.xlsx、附件03_在跑实验与bucket占用台账.xlsx、附件04_流量基线与统计参数.xlsx、附件05_互斥灰度护栏矩阵.xlsx
- deliverables/：实验分流规则配置方案.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"config_date":CONFIG_DATE.isoformat(),
 "experiment_summary":{e["id"]:dict(name=e["name"],surface=e["surface_name"],scope=e["scope"],layer=e["layer"],unit=e["unit"],required_unit=e["required_unit"],requested_bucket=[e["req_start"],e["req_end"]],final_bucket=[e["final_start"],e["final_end"]],required_mutex=e["required_mutex"],missing_mutex=e["missing_mutex"],required_total=e["required_total"],required_days=e["required_days"],window_days=e["window_days"],sample_ok=e["sample_ok"],gray_ok=e["gray_ok"],status=e["status"],issues=e["issues"]) for e in EXPERIMENTS},
 "closure_differences":{k:float(v) for k,v in CRIT_CLOSURE.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"sample_rounding":"ceil/ROUNDUP for participants and days","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","statuses":stats["status_counts"],"required_participant_total":REQUIRED_PARTICIPANT_TOTAL,"required_days_total":REQUIRED_DAYS_TOTAL,"mutex_missing_pairs":MISSING_MUTEX_TOTAL,"final_bucket_overlap_pairs":FINAL_OVERLAP_TOTAL},ensure_ascii=False))
