#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037455094206251 棉朵BloomBaby国内成熟市场年度品牌认知诊断。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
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

TID = "7709037455094206251"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 11, 30)
BASELINE_YEAR, CURRENT_YEAR = 2025, 2026
SURVEY_START, SURVEY_END = date(2026, 9, 1), date(2026, 10, 31)
VOICE_START, VOICE_END = date(2025, 12, 1), date(2026, 11, 30)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def pct6(x): return f"{float(x)*100:.6f}%"
def num2(x): return f"{float(x):.2f}"
def jnum(x): return float(x) if isinstance(x, Decimal) else x

DIM_ROWS = [
 ("D1","安全纯净",D("0.78"),D("0.672"),"信任门槛","低敏、纯净、安全检测联想"),
 ("D2","亲肤舒适",D("0.74"),D("0.668"),"产品体验核心","柔软、透气、贴身舒适联想"),
 ("D3","专业母婴护理",D("0.70"),D("0.560"),"专业溢价","分龄护理、专业研发、医护背书联想"),
 ("D4","科学成长陪伴",D("0.64"),D("0.487"),"长期陪伴黏性","成长阶段陪伴、科学育儿内容联想"),
 ("D5","设计美感生活方式",D("0.56"),D("0.522"),"年轻父母审美扩散","高颜值、生活方式、礼赠场景联想"),
 ("D6","高性价比信赖",D("0.62"),D("0.558"),"大众转化与复购","价格价值感、促销信任、复购划算联想"),
]
DIMS = [x[0] for x in DIM_ROWS]
DIM_NAME = {x[0]:x[1] for x in DIM_ROWS}
TARGET = {x[0]:x[2] for x in DIM_ROWS}
PRIOR = {x[0]:x[3] for x in DIM_ROWS}
STRATEGIC_ROLE = {x[0]:x[4] for x in DIM_ROWS}
MEASURE_DEF = {x[0]:x[5] for x in DIM_ROWS}

SEGMENTS = [
 ("S1","一线/新一线高知父母",D("0.22"),310),
 ("S2","二三线城镇家庭",D("0.34"),430),
 ("S3","县域下沉家庭",D("0.24"),320),
 ("S4","孕产新手父母",D("0.20"),240),
]
BRANDS = [ENTITY,"安贝舒","萌初","柔星宝贝"]
COMPETITORS = BRANDS[1:]
SURVEY_RATES = {
 ENTITY:{
  "D1":[.76,.70,.64,.72],"D2":[.77,.70,.65,.73],"D3":[.60,.52,.47,.56],
  "D4":[.57,.49,.43,.54],"D5":[.66,.56,.49,.61],"D6":[.57,.50,.44,.53]},
 "安贝舒":{
  "D1":[.82,.76,.70,.78],"D2":[.70,.65,.60,.68],"D3":[.72,.66,.60,.70],
  "D4":[.58,.52,.47,.56],"D5":[.52,.46,.41,.50],"D6":[.55,.49,.44,.52]},
 "萌初":{
  "D1":[.68,.60,.54,.64],"D2":[.72,.66,.60,.69],"D3":[.58,.51,.46,.55],
  "D4":[.66,.58,.52,.62],"D5":[.73,.66,.60,.70],"D6":[.52,.46,.42,.50]},
 "柔星宝贝":{
  "D1":[.70,.64,.60,.66],"D2":[.78,.72,.68,.75],"D3":[.55,.48,.45,.52],
  "D4":[.54,.49,.45,.51],"D5":[.55,.48,.44,.52],"D6":[.72,.66,.62,.69]},
}

def round_count(rate, sample):
    return int((D(str(rate))*D(sample)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

SURVEY_ROWS = []
rid = 1
for dim_id, dim_name, _t, _p, _r, _m in DIM_ROWS:
    for seg_idx, (seg_id, seg_name, weight, sample) in enumerate(SEGMENTS):
        for brand in BRANDS:
            count = round_count(SURVEY_RATES[brand][dim_id][seg_idx], sample)
            contribution = weight * D(count) / D(sample)
            SURVEY_ROWS.append(dict(
                row_id=f"Q{rid:03d}", dim_id=dim_id, dimension=dim_name,
                seg_id=seg_id, segment=seg_name, weight=weight, sample=sample,
                brand=brand, assoc_count=count, contribution=contribution))
            rid += 1
assert len(SURVEY_ROWS) == 96
assert sum((x[2] for x in SEGMENTS), D("0")) == D("1")
assert sum(x[3] for x in SEGMENTS) == 1300
assert all(0 <= r["assoc_count"] <= r["sample"] for r in SURVEY_ROWS)

EVIDENCE_TYPES = ["社交媒体","搜索行为","电商评价","专业背书"]
TYPE_WEIGHT = {"社交媒体":D("1.00"),"搜索行为":D("0.85"),"电商评价":D("0.90"),"专业背书":D("1.10")}
EVIDENCE_SPEC = {
"D1":[("社交媒体","小红书","2025-12~2026-01",7200,.82,.05),("社交媒体","抖音","2026-02~2026-03",6400,.80,.06),("搜索行为","综合搜索","2026-04~2026-05",5200,.76,.08),("电商评价","天猫评价","2026-06~2026-07",6100,.86,.04),("电商评价","京东评价","2026-08~2026-09",4800,.84,.04),("专业背书","儿科科普机构","2026-10~2026-11",3600,.88,.03)],
"D2":[("社交媒体","小红书","2025-12~2026-01",5900,.78,.06),("社交媒体","抖音","2026-02~2026-03",5200,.76,.07),("搜索行为","综合搜索","2026-04~2026-05",4300,.74,.08),("电商评价","天猫评价","2026-06~2026-07",5600,.83,.04),("电商评价","京东评价","2026-08~2026-09",4500,.81,.05),("专业背书","皮肤测试机构","2026-10~2026-11",2800,.78,.05)],
"D3":[("社交媒体","小红书","2025-12~2026-01",4200,.55,.18),("社交媒体","抖音","2026-02~2026-03",3300,.52,.20),("社交媒体","视频号","2026-04~2026-05",2600,.50,.19),("搜索行为","综合搜索","2026-06~2026-07",2500,.49,.16),("电商评价","天猫评价","2026-08~2026-09",3100,.58,.14),("电商评价","京东评价","2026-10~2026-11",2200,.54,.16)],
"D4":[("社交媒体","小红书","2025-12~2026-01",3900,.62,.11),("社交媒体","抖音","2026-02~2026-03",2800,.58,.13),("社交媒体","视频号","2026-04~2026-05",2100,.56,.14),("搜索行为","综合搜索","2026-06~2026-07",3000,.57,.12),("电商评价","天猫评价","2026-08~2026-09",2600,.61,.10),("电商评价","京东评价","2026-10~2026-11",1800,.56,.12)],
"D5":[("社交媒体","小红书","2025-12~2026-01",6800,.76,.06),("社交媒体","抖音","2026-02~2026-03",5400,.73,.07),("社交媒体","视频号","2026-04~2026-05",3600,.70,.08),("电商评价","天猫评价","2026-06~2026-07",3900,.71,.07),("电商评价","京东评价","2026-08~2026-09",2500,.69,.08),("专业背书","设计奖项年鉴","2026-10~2026-11",2200,.66,.06)],
"D6":[("社交媒体","小红书","2025-12~2026-01",4500,.48,.21),("社交媒体","抖音","2026-02~2026-03",2900,.45,.23),("搜索行为","综合搜索","2026-04~2026-05",3800,.46,.18),("电商评价","天猫评价","2026-06~2026-07",5200,.55,.15),("电商评价","京东评价","2026-08~2026-09",4100,.51,.17),("专业背书","消费者权益测评","2026-10~2026-11",1800,.50,.16)],
}

def make_evidence_rows():
    rows, seq = [], 1
    for dim_id in DIMS:
        for typ, channel, period, mentions, pos_rate, neg_rate in EVIDENCE_SPEC[dim_id]:
            positive = int((D(mentions)*D(str(pos_rate))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            negative = int((D(mentions)*D(str(neg_rate))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            neutral = mentions - positive - negative
            assert positive >= 0 and neutral >= 0 and negative >= 0
            weight = TYPE_WEIGHT[typ]
            rows.append(dict(evidence_id=f"E{seq:03d}",dim_id=dim_id,dimension=DIM_NAME[dim_id],
                evidence_type=typ,channel=channel,period=period,mentions=mentions,
                positive=positive,neutral=neutral,negative=negative,weight=weight,
                signal=D(positive)*weight,count_diff=mentions-positive-neutral-negative))
            seq += 1
    return rows
EVIDENCE_ROWS = make_evidence_rows()
assert len(EVIDENCE_ROWS) == 36
assert all(r["count_diff"] == 0 for r in EVIDENCE_ROWS)

PROOF_INPUT = {
"安贝舒":{
"D1":("医护级安全屏障","儿科科普机构联合安全测评",28,"专业背书"),
"D2":("柔护敏感肌","皮肤刺激测试白皮书",19,"专业背书"),
"D3":("分龄专业护理","母婴护理专家共创课程",34,"专业背书"),
"D4":("阶段成长方案","分龄成长手册与专家直播",21,"内容IP"),
"D5":("简约功能美学","母婴设计年鉴入选案例",9,"设计传播"),
"D6":("品质值得价","会员复购口碑专题",14,"电商运营")},
"萌初":{
"D1":("纯净配方透明","成分溯源短视频专栏",17,"内容传播"),
"D2":("云感亲肤","面料触感众测报告",18,"用户测评"),
"D3":("育儿知识伙伴","母婴科普内容矩阵",22,"内容传播"),
"D4":("科学成长陪伴","分龄成长内容IP",31,"内容IP"),
"D5":("高颜值亲子生活","生活方式联名与礼赠场景",29,"设计传播"),
"D6":("新客轻体验","试用装转化活动",15,"电商运营")},
"柔星宝贝":{
"D1":("安心基础款","平台品质抽检合格公示",16,"平台背书"),
"D2":("柔软亲肤口碑","舒适体验万人评价专题",26,"用户测评"),
"D3":("实用护理方案","店铺护理顾问直播",13,"电商运营"),
"D4":("日常陪伴好物","亲子场景短视频",14,"内容传播"),
"D5":("清新实用设计","社交电商种草合集",12,"内容传播"),
"D6":("高性价比首选","价格力测评与会员权益",32,"电商运营")},
}
PROOF_ROWS = []
for brand in COMPETITORS:
    for dim_id in DIMS:
        claim, asset, activity_count, channel = PROOF_INPUT[brand][dim_id]
        PROOF_ROWS.append(dict(key=f"{dim_id}|{brand}",brand=brand,dim_id=dim_id,dimension=DIM_NAME[dim_id],
            claim=claim,asset=asset,activity_count=activity_count,channel=channel))
assert len(PROOF_ROWS) == 18
PROOF_LOOKUP = {(r["dim_id"],r["brand"]):r for r in PROOF_ROWS}

# ---------- metrics ----------
def survey_value(dim_id, brand):
    return sum((r["contribution"] for r in SURVEY_ROWS if r["dim_id"] == dim_id and r["brand"] == brand), D("0"))
SURVEY_ACTUAL = {(d,b):survey_value(d,b) for d in DIMS for b in BRANDS}

def clamp01(x):
    return max(D("0"), min(D("1"), x))

def grade_gap(gap):
    if gap <= 0: return "目标超前"
    if gap < D("0.05"): return "轻度差距"
    if gap < D("0.10"): return "中度差距"
    if gap < D("0.15"): return "重度差距"
    return "危机差距"
GRADE_ORDER = ["目标超前","轻度差距","中度差距","重度差距","危机差距"]
GRADE_NO = {g:i for i,g in enumerate(GRADE_ORDER)}

EV = {}
for dim_id in DIMS:
    rows = [r for r in EVIDENCE_ROWS if r["dim_id"] == dim_id]
    mentions = sum(r["mentions"] for r in rows)
    positive = sum(r["positive"] for r in rows)
    neutral = sum(r["neutral"] for r in rows)
    negative = sum(r["negative"] for r in rows)
    signal = sum((r["signal"] for r in rows), D("0"))
    types = sorted(set(r["evidence_type"] for r in rows), key=EVIDENCE_TYPES.index)
    type_mentions = {t:sum(r["mentions"] for r in rows if r["evidence_type"] == t) for t in types}
    dominant = max(EVIDENCE_TYPES, key=lambda t:type_mentions.get(t,0))
    missing = [t for t in EVIDENCE_TYPES if t not in types]
    EV[dim_id] = dict(mentions=mentions,positive=positive,neutral=neutral,negative=negative,
        positive_rate=D(positive)/D(mentions),negative_rate=D(negative)/D(mentions),signal=signal,
        types=types,coverage=len(types),dominant=dominant,missing=missing,
        missing_text="链路完整" if not missing else "缺少"+missing[0])
MAX_SIGNAL = max(EV[d]["signal"] for d in DIMS)
for dim_id in DIMS:
    e = EV[dim_id]
    e["signal_norm"] = e["signal"] / MAX_SIGNAL
    e["strength"] = D("0.7")*e["signal_norm"] + D("0.3")*D(e["coverage"])/D("4")
    e["weakness"] = D("1") - e["strength"]
    if e["weakness"] >= D("0.5"):
        e["diagnosis"] = "证据链薄弱"
    elif e["negative_rate"] >= D("0.15"):
        e["diagnosis"] = "负向声量偏高"
    elif e["coverage"] < 4:
        e["diagnosis"] = "链路不完整"
    else:
        e["diagnosis"] = "证据链较强"

METRICS = {}
for dim_id, dim_name, target, prior, role, measure in DIM_ROWS:
    own = SURVEY_ACTUAL[(dim_id,ENTITY)]
    comp_vals = {b:SURVEY_ACTUAL[(dim_id,b)] for b in COMPETITORS}
    best_brand = max(COMPETITORS, key=lambda b: comp_vals[b])
    best_val = comp_vals[best_brand]
    gap = target - own
    yoy = own - prior
    comp_gap = best_val - own
    rank = 1 + sum(1 for b in COMPETITORS if comp_vals[b] > own)
    grade = grade_gap(gap)
    gap_severity = clamp01(gap/D("0.15"))
    comp_pressure = clamp01(comp_gap/D("0.15"))
    momentum_risk = clamp01((prior-own)/D("0.08"))
    target_importance = target
    evidence_weakness = EV[dim_id]["weakness"]
    score_raw = D("100")*(D("0.50")*gap_severity + D("0.20")*target_importance + D("0.10")*comp_pressure + D("0.10")*evidence_weakness + D("0.10")*momentum_risk)
    score = score_raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    tier = "P0立即治理" if score >= D("70") else "P1优先治理" if score >= D("42") else "P2持续巩固"
    proof = PROOF_LOOKUP[(dim_id,best_brand)]
    METRICS[dim_id] = dict(dim_id=dim_id,dimension=dim_name,target=target,prior=prior,own=own,
        gap=gap,gap_pp=gap*D("100"),yoy=yoy,direction="改善" if yoy > 0 else "下滑" if yoy < 0 else "持平",
        grade=grade,grade_no=GRADE_NO[grade],comp_vals=comp_vals,best_brand=best_brand,best_val=best_val,
        comp_gap=comp_gap,rank=rank,overall_leader=ENTITY if own >= best_val else best_brand,
        gap_severity=gap_severity,comp_pressure=comp_pressure,momentum_risk=momentum_risk,
        target_importance=target_importance,evidence_weakness=evidence_weakness,priority_score=score,tier=tier,
        proof_asset=proof["asset"],proof_activities=proof["activity_count"],
        target_uplift=target-prior,target_progress=(yoy/(target-prior) if target != prior else D("0")))
MVALS = [METRICS[d] for d in DIMS]
PRIORITY_SORTED = sorted(MVALS, key=lambda x: (-x["priority_score"], -x["target"], x["dim_id"]))
for i, m in enumerate(PRIORITY_SORTED, 1):
    m["priority_rank"] = i
assert [m["priority_rank"] for m in PRIORITY_SORTED] == [1,2,3,4,5,6]
assert len(set(round(float(m["priority_score"]),10) for m in MVALS)) == 6

GRADE_CNT = Counter(m["grade"] for m in MVALS)
TIER_CNT = Counter(m["tier"] for m in MVALS)
DIRECTION_CNT = Counter(m["direction"] for m in MVALS)
LEADER_CNT = Counter(m["overall_leader"] for m in MVALS)
assert sum(GRADE_CNT.values()) == 6 and sum(TIER_CNT.values()) == 6 and sum(DIRECTION_CNT.values()) == 6
assert sum(LEADER_CNT.values()) == 6
AVG = dict(
    target=sum((m["target"] for m in MVALS),D("0"))/D("6"),
    prior=sum((m["prior"] for m in MVALS),D("0"))/D("6"),
    own=sum((m["own"] for m in MVALS),D("0"))/D("6"),
    gap=sum((m["gap"] for m in MVALS),D("0"))/D("6"),
    yoy=sum((m["yoy"] for m in MVALS),D("0"))/D("6"),
    comp_best=sum((m["best_val"] for m in MVALS),D("0"))/D("6"),
    comp_gap=sum((m["comp_gap"] for m in MVALS),D("0"))/D("6"),
)
assert abs((AVG["target"]-AVG["own"])-AVG["gap"]) < D("0.0000000001")
VOICE_TOTAL = dict(
    mentions=sum(r["mentions"] for r in EVIDENCE_ROWS),
    positive=sum(r["positive"] for r in EVIDENCE_ROWS),
    neutral=sum(r["neutral"] for r in EVIDENCE_ROWS),
    negative=sum(r["negative"] for r in EVIDENCE_ROWS),
    signal=sum((r["signal"] for r in EVIDENCE_ROWS),D("0")),
)
VOICE_TOTAL["positive_rate"] = D(VOICE_TOTAL["positive"])/D(VOICE_TOTAL["mentions"])
VOICE_TOTAL["negative_rate"] = D(VOICE_TOTAL["negative"])/D(VOICE_TOTAL["mentions"])
assert VOICE_TOTAL["mentions"] == VOICE_TOTAL["positive"] + VOICE_TOTAL["neutral"] + VOICE_TOTAL["negative"]

GOVERNANCE = {
"D1":("保持安全纯净证据优势，补齐县域人群安全检测联想；把儿科科普内容转为电商详情页一致证据","品牌策略专员","30天内完成安全证据一致性巡检，县域认知贡献提升方案立项","安全检测报告、儿科科普机构背书、评价关键词一致性"),
"D2":("延续亲肤舒适体验资产，把面料触感测试转化为分人群内容，不再扩大泛曝光","品牌策略专员","30天内完成亲肤证据素材库和二三线人群内容复用盘点","皮肤测试、触感众测、电商舒适度评价"),
"D3":("重建专业母婴护理证据链，优先补齐专家共创、分龄护理课程和专业背书缺口","消费者洞察分析师","30天内完成专家背书矩阵上线，专业护理正向声量占比止跌","专业背书缺失、低正向率、安贝舒专业护理标杆"),
"D4":("将科学成长陪伴从泛内容升级为分龄成长方案，先聚焦0-3岁关键阶段内容IP","消费者洞察分析师","30天内完成分龄内容IP pilot，县域试读反馈回收","成长内容搜索、视频号完播、电商问答证据"),
"D5":("保持设计美感目标超前状态，但防止萌初在审美心智继续拉开领先；只做低成本资产复用","品牌营销经理","30天内完成设计资产复用清单，监测竞品联名声量","设计奖项、生活方式内容、礼赠场景评价"),
"D6":("把高性价比信赖列为信任修复工程，拆解价格价值感、促销承诺和复购权益，先处理负向声量","品牌营销经理","30天内完成价格价值证据页与负面评价闭环机制上线","电商评价、价格力测评、会员权益和负向声量"),
}

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, COEF = '0.00', '0.000000%', '#,##0', '0.000000'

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
sheet_table(wb,"诊断任务书",f"{ENTITY} · 国内成熟市场年度品牌认知诊断任务书",["项目","内容"],[
 ["诊断主体",f"{COMPANY}（品牌：{ENTITY}）"],["市场属性","国内成熟市场存量诊断；已有2025年认知基线与固定竞品panel"],["数据冻结日",FREEZE],["调研窗口",f"{SURVEY_START.isoformat()}至{SURVEY_END.isoformat()}"],["声量窗口",f"{VOICE_START.isoformat()}至{VOICE_END.isoformat()}"],["输出","棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[24,112],{3:"yyyy-mm-dd"})
sheet_table(wb,"差距分级规则",f"{ENTITY} · 目标-实际认知差距分级规则",["等级","判定规则","治理含义"],[
 ["目标超前","目标认知率-本年实际认知率≤0","目标已达成，转向资产巩固与竞品防守"],["轻度差距","0<差距<5个百分点","局部人群或触点补差"],["中度差距","5个百分点≤差距<10个百分点","需要专项内容和证据链补强"],["重度差距","10个百分点≤差距<15个百分点","进入年度治理优先级"],["危机差距","差距≥15个百分点","需要跨团队立即治理"]],[18,42,76])
sheet_table(wb,"优先级模型",f"{ENTITY} · 差距治理优先级模型",["因子","权重","计算口径"],[
 ["差距严重度","50%","min(max(目标差距/0.15,0),1)"],["目标重要性","20%","该维度目标认知率"],["竞争压力","10%","min(max(头部竞品领先差/0.15,0),1)"],["证据薄弱度","10%","1-(0.7×加权正向信号归一化+0.3×证据类型覆盖/4)"],["负向动量","10%","min(max((上年实际-本年实际)/0.08,0),1)"],["优先级分","合成","100×各因子加权求和，ROUND_HALF_UP保留2位；P0≥70，42≤P1<70，P2<42"]],[22,14,104])
sheet_table(wb,"边界说明",f"{ENTITY} · 诊断边界与排除项",["项目","说明"],[
 ["成熟市场前提","使用上年基线、固定竞品panel和连续声量台账；不是零基线进入前测绘"],["本题产出","心智差距量化分级、竞品对比、声量证据链映射、治理优先级排序"],["不做事项","不制定海外进入方案、不做媒介预算分配、不输出传播主题创意"],["数据精度","认知率保留6位小数，计数闭合差必须为0"]],[24,112])
wb.save(os.path.join(ATT,"附件01_年度认知诊断任务书与分级规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"心智目标基线",f"{ENTITY} · 2026心智目标与2025历史认知基线",["维度ID","心智维度","2026目标认知率","2025实际认知率","目标提升幅度","战略角色","测量口径"],
 [[d,DIM_NAME[d],float(TARGET[d]),float(PRIOR[d]),float(TARGET[d]-PRIOR[d]),STRATEGIC_ROLE[d],MEASURE_DEF[d]] for d in DIMS],
 [12,24,16,16,14,24,66],{3:PCT6,4:PCT6,5:PCT6},
 ["目标认知率与2025实际认知率为输入口径；附件不包含2026年实际认知率、差距、等级或优先级结果。"])
sheet_table(wb,"基线来源",f"{ENTITY} · 历史基线来源与成熟度说明",["项目","内容"],[
 ["2025基线来源","2025年第四季度同一国内panel、同一六维度心智测量问卷"],["2026调研设计","2026年9-10月同一人群分层、同一品牌与竞品测量题库"],["成熟市场证据","连续两年基线、固定竞品panel、连续12个月声量台账均存在"],["对比限制","2025年问卷样本结构已按2026人口权重重新校准，仍只做年度方向对比"]],[24,112])
wb.save(os.path.join(ATT,"附件02_心智目标与历史认知基线.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"调研设计",f"{ENTITY} · 国内成熟市场消费者认知调研设计",["人群ID","人群分层","人口权重","样本量","说明"],
 [[s,n,float(w),c,"每名被访者评价全部6个心智维度和4个品牌"] for s,n,w,c in SEGMENTS],
 [12,30,14,12,72],{3:PCT6,4:INT},
 ["总样本1300；测量记录粒度为维度×人群×品牌，共96行，样本量不可跨维度或品牌重复相加。"])
sheet_table(wb,"认知明细",f"{ENTITY} · 消费者心智认知测量明细",["记录ID","维度ID","心智维度","人群ID","人群分层","人口权重","样本量","品牌","认知人数"],
 [[r["row_id"],r["dim_id"],r["dimension"],r["seg_id"],r["segment"],float(r["weight"]),r["sample"],r["brand"],r["assoc_count"]] for r in SURVEY_ROWS],
 [12,10,22,10,28,12,10,18,12],{6:PCT6,7:INT,9:INT},
 ["认知人数为样本中把该品牌与该心智维度形成提示后关联的人数；附件不汇总本年实际认知率。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 调研字段口径",["字段","说明"],[
 ["人口权重","国内目标人口结构权重，四层合计=1"],["样本量","该人群层完成有效问卷人数"],["认知人数","提示品牌与心智线索后形成明确关联的人数"],["加权贡献","人口权重×认知人数/样本量；只在交付物中计算"]],[24,112])
wb.save(os.path.join(ATT,"附件03_消费者认知调研明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"竞品集界定",f"{ENTITY} · 国内成熟市场固定竞品panel",["品牌","panel角色","纳入原因","核心重叠人群"],[
 [ENTITY,"被诊断品牌","国内母婴护理存量品牌，需做年度认知治理","四层人群全覆盖"],["安贝舒","专业型竞品","专业护理心智强，代表专业证据标杆","一线/新一线高知父母"],["萌初","内容型竞品","成长陪伴与设计生活方式心智强，代表内容资产标杆","年轻父母与礼赠场景"],["柔星宝贝","价值型竞品","亲肤与高性价比心智强，代表大众转化标杆","二三线与县域家庭"]],[18,18,72,32])
sheet_table(wb,"竞品证据资产",f"{ENTITY} · 竞品认知证据资产台账",["对比键","品牌","维度ID","心智维度","核心主张","证据资产","年活动数","主渠道"],
 [[r["key"],r["brand"],r["dim_id"],r["dimension"],r["claim"],r["asset"],r["activity_count"],r["channel"]] for r in PROOF_ROWS],
 [18,18,10,22,28,46,12,18],{7:INT},
 ["年活动数为竞品证据资产曝光/更新活动次数，仅作解释证据，不直接计入认知率。"])
sheet_table(wb,"对比口径",f"{ENTITY} · 竞品认知对比口径",["指标","口径"],[
 ["头部竞品认知率","同一维度三名竞品加权认知率最大值"],["头部竞品领先差","头部竞品认知率-棉朵BloomBaby本年实际认知率"],["品牌名次","棉朵BloomBaby在4品牌同一维度内按认知率降序名次"],["竞争压力","min(max(头部竞品领先差/0.15,0),1)"],["证据资产使用","用于解释竞品为何形成心智优势，不替代调研认知率"]],[24,112])
wb.save(os.path.join(ATT,"附件04_竞品认知对比集与证据规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"证据类型权重",f"{ENTITY} · 声量证据类型权重",["证据类型","来源权重","链路角色"],[
 ["社交媒体",float(TYPE_WEIGHT["社交媒体"]),"内容触达与情绪扩散"],["搜索行为",float(TYPE_WEIGHT["搜索行为"]),"主动认知与需求验证"],["电商评价",float(TYPE_WEIGHT["电商评价"]),"购买后体验与转化证据"],["专业背书",float(TYPE_WEIGHT["专业背书"]),"权威验证与高信任证据"]],[18,12,70],{2:COEF})
sheet_table(wb,"声量证据台账",f"{ENTITY} · 连续12个月声量证据链台账",["证据ID","维度ID","心智维度","证据类型","渠道/来源","周期","声量条数","正向条数","中性条数","负向条数","来源权重"],
 [[r["evidence_id"],r["dim_id"],r["dimension"],r["evidence_type"],r["channel"],r["period"],r["mentions"],r["positive"],r["neutral"],r["negative"],float(r["weight"])] for r in EVIDENCE_ROWS],
 [12,10,22,14,22,12,12,12,12,12,12],{7:INT,8:INT,9:INT,10:INT,11:COEF},
 ["每行满足声量条数=正向+中性+负向；附件不做维度级汇总、证据强度或治理优先级计算。"])
sheet_table(wb,"链路口径",f"{ENTITY} · 证据链映射口径",["指标","口径"],[
 ["正向率","正向条数/声量条数"],["负向率","负向条数/声量条数"],["加权正向信号","正向条数×来源权重"],["信号归一化","本维度加权正向信号/六维度最大加权正向信号"],["周期粒度","六段双月窗口连续覆盖2025-12至2026-11"],["证据强度","0.7×信号归一化+0.3×证据类型覆盖数/4"],["证据薄弱度","1-证据强度"]],[24,112])
wb.save(os.path.join(ATT,"附件05_声量证据链台账.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="诊断结论总览"
ws.cell(1,1,f"{ENTITY} · 国内成熟市场年度品牌认知诊断报告").font=TF; ws.merge_cells("A1:F1")
base_rows=[
 ("诊断主体",f"{COMPANY}（品牌：{ENTITY}）"),("市场属性","国内成熟市场存量诊断；存在2025历史认知基线、固定竞品panel与连续声量台账"),
 ("数据冻结日",FREEZE.isoformat()),("调研窗口",f"{SURVEY_START.isoformat()}至{SURVEY_END.isoformat()}"),("声量窗口",f"{VOICE_START.isoformat()}至{VOICE_END.isoformat()}")]
for r,(a,b) in enumerate(base_rows,3): put(ws,r,1,a,bold=True); put(ws,r,2,b)
for j,h in enumerate(["指标","结果","说明"],1): put(ws,9,j,h,bold=True,fill=HDR)
overview=[
 ("诊断心智维度数",("=COUNTA('心智差距测算'!A4:A9)",6),INT,"六个心智目标维度"),
 ("调研样本量",("='调研明细复算'!C108",1300),INT,"四层人群样本合计"),
 ("测量记录数",("='调研明细复算'!D108",96),INT,"6维度×4人群×4品牌"),
 ("声量证据条目",("=COUNTA('声量明细复算'!A4:A39)",36),INT,"连续12个月证据链台账"),
 ("总声量条数",("='声量明细复算'!G41",VOICE_TOTAL["mentions"]),INT,"正向+中性+负向"),
 ("总正向率",("='声量明细复算'!N41",VOICE_TOTAL["positive_rate"]),PCT6,"正向条数/总声量"),
 ("平均目标认知率",("='心智差距测算'!C11",AVG["target"]),PCT6,"六维度算术平均"),
 ("平均本年实际认知率",("='心智差距测算'!E11",AVG["own"]),PCT6,"人口权重加权后平均"),
 ("平均目标差距",("='心智差距测算'!F11",AVG["gap"]),PCT6,"目标-实际"),
 ("年度改善维度数",("='年度基线对比'!B14",DIRECTION_CNT["改善"]),INT,"本年实际高于2025基线"),
 ("年度下滑维度数",("='年度基线对比'!B15",DIRECTION_CNT["下滑"]),INT,"本年实际低于2025基线"),
 ("P0立即治理维度数",("='治理优先级队列'!B14",TIER_CNT["P0立即治理"]),INT,"优先级分≥70"),
 ("P1优先治理维度数",("='治理优先级队列'!B15",TIER_CNT["P1优先治理"]),INT,"42≤优先级分<70"),
]
for i,row in enumerate(overview,10):
    put(ws,i,1,row[0]); put(ws,i,2,row[1],fmt=row[2]); put(ws,i,3,row[3])
put(ws,25,1,"差距等级分布",bold=True); ws.merge_cells("A25:C25")
for j,h in enumerate(["差距等级","维度数","占比"],1): put(ws,26,j,h,bold=True,fill=HDR)
for r,g in enumerate(GRADE_ORDER,27):
    idx=15+GRADE_ORDER.index(g)
    put(ws,r,1,g); put(ws,r,2,(f"='心智差距测算'!B{idx}",GRADE_CNT[g]),fmt=INT); put(ws,r,3,(f"='心智差距测算'!C{idx}",GRADE_CNT[g]/6),fmt=PCT6)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B27:B31)",6),fmt=INT,bold=True); put(ws,32,3,("=SUM(C27:C31)",1.0),fmt=PCT6,bold=True)
put(ws,35,1,"核心诊断",bold=True); ws.merge_cells("A35:F35")
top3="、".join(f"{m['dimension']}{num2(m['priority_score'])}分" for m in PRIORITY_SORTED[:3])
narrative=(f"六维度平均目标差距为{pct6(AVG['gap'])}；危机差距集中在{METRICS['D3']['dimension']}，"
           f"高性价比信赖出现{pct6(-METRICS['D6']['yoy'])}年度下滑。优先级前三为{top3}。"
           "本题使用国内成熟市场存量基线，不按海外新市场零基线口径外推。")
ws.merge_cells("A36:F39"); put(ws,36,1,narrative)
autowidth(ws,[30,24,72,14,14,14]); wrap_all(ws,1)

# Mind gap sheet
ws=wb.create_sheet("心智差距测算")
mh=["维度ID","心智维度","2026目标认知率","2025实际认知率","2026实际认知率","目标差距","差距百分点","年度变化","差距等级","等级序","目标重要性","头部竞品认知率","头部竞品","竞品领先差","竞争压力系数","负向动量系数","差距严重度"]
ws.cell(1,1,f"{ENTITY} · 心智目标与实际认知差距测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
def sumsurvey_formula(dim_id,brand):
    return (f"=SUMIFS('调研明细复算'!$J$4:$J$99,'调研明细复算'!$B$4:$B$99,\"{dim_id}\",'调研明细复算'!$H$4:$H$99,\"{brand}\")")
for idx,dim_id in enumerate(DIMS):
    row=idx+4; m=METRICS[dim_id]
    comp_forms=[sumsurvey_formula(dim_id,b) for b in COMPETITORS]
    vals=[dim_id,DIM_NAME[dim_id],
      (f"=VLOOKUP(A{row},'口径说明'!$A$16:$F$21,3,FALSE)",TARGET[dim_id]),
      (f"=VLOOKUP(A{row},'口径说明'!$A$16:$F$21,4,FALSE)",PRIOR[dim_id]),
      (sumsurvey_formula(dim_id,ENTITY),SURVEY_ACTUAL[(dim_id,ENTITY)]),
      (f"=C{row}-E{row}",m["gap"]),(f"=F{row}*100",m["gap_pp"]),(f"=E{row}-D{row}",m["yoy"]),
      (f'=IF(F{row}<=0,"目标超前",IF(F{row}<0.05,"轻度差距",IF(F{row}<0.1,"中度差距",IF(F{row}<0.15,"重度差距","危机差距"))))',m["grade"]),
      (f'=IF(I{row}="目标超前",0,IF(I{row}="轻度差距",1,IF(I{row}="中度差距",2,IF(I{row}="重度差距",3,4))))',m["grade_no"]),
      (f"=C{row}",m["target_importance"]),
      (f"=MAX({','.join(x[1:] for x in comp_forms)})",m["best_val"]),
      (f"=IF({comp_forms[0][1:]}=L{row},\"{COMPETITORS[0]}\",IF({comp_forms[1][1:]}=L{row},\"{COMPETITORS[1]}\",\"{COMPETITORS[2]}\"))",m["best_brand"]),
      (f"=L{row}-E{row}",m["comp_gap"]),
      (f"=MIN(MAX(N{row}/0.15,0),1)",m["comp_pressure"]),
      (f"=MIN(MAX((D{row}-E{row})/0.08,0),1)",m["momentum_risk"]),
      (f"=MIN(MAX(F{row}/0.15,0),1)",m["gap_severity"])]
    fmts={3:PCT6,4:PCT6,5:PCT6,6:PCT6,7:NUM2,8:PCT6,10:INT,11:PCT6,12:PCT6,14:PCT6,15:COEF,16:COEF,17:COEF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,11,1,"平均值",bold=True)
avg_formulas=[(3,"=AVERAGE(C4:C9)",AVG["target"],PCT6),(4,"=AVERAGE(D4:D9)",AVG["prior"],PCT6),(5,"=AVERAGE(E4:E9)",AVG["own"],PCT6),(6,"=AVERAGE(F4:F9)",AVG["gap"],PCT6),(7,"=F11*100",AVG["gap"]*100,NUM2),(8,"=AVERAGE(H4:H9)",AVG["yoy"],PCT6),(12,"=AVERAGE(L4:L9)",AVG["comp_best"],PCT6),(14,"=AVERAGE(N4:N9)",AVG["comp_gap"],PCT6)]
for col,formula,val,fmt in avg_formulas: put(ws,11,col,(formula,val),fmt=fmt,bold=True)
put(ws,13,1,"差距等级分布",bold=True); ws.merge_cells("A13:D13")
for j,h in enumerate(["差距等级","维度数","占比","判定规则"],1): put(ws,14,j,h,bold=True,fill=HDR)
grade_rules={"目标超前":"差距≤0","轻度差距":"0<差距<5pct","中度差距":"5pct≤差距<10pct","重度差距":"10pct≤差距<15pct","危机差距":"差距≥15pct"}
for r,g in enumerate(GRADE_ORDER,15):
    vals=[g,(f'=COUNTIF($I$4:$I$9,"{g}")',GRADE_CNT[g]),(f"=B{r}/6",GRADE_CNT[g]/6),grade_rules[g]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,20,1,"合计",bold=True); put(ws,20,2,("=SUM(B15:B19)",6),fmt=INT,bold=True); put(ws,20,3,("=SUM(C15:C19)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,22,16,16,16,14,12,14,14,10,14,16,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Baseline comparison sheet
ws=wb.create_sheet("年度基线对比")
bh=["维度ID","心智维度","2025实际认知率","2026实际认知率","年度变化","方向","负向动量系数","目标提升幅度","目标进度","年度诊断"]
ws.cell(1,1,f"{ENTITY} · 国内成熟市场历史基线与年度变化").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,dim_id in enumerate(DIMS):
    row=idx+4; src=idx+4; m=METRICS[dim_id]
    progress_diag = "存量心智流失，需优先修复" if m["direction"]=="下滑" else "已达年度目标进度" if m["target_progress"] >= 1 else "仍在目标爬坡途中"
    vals=[dim_id,DIM_NAME[dim_id],
      (f"='心智差距测算'!D{src}",m["prior"]),(f"='心智差距测算'!E{src}",m["own"]),(f"=D{row}-C{row}",m["yoy"]),
      (f'=IF(E{row}>0,"改善",IF(E{row}<0,"下滑","持平"))',m["direction"]),
      (f"='心智差距测算'!P{src}",m["momentum_risk"]),
      (f"='心智差距测算'!C{src}-'心智差距测算'!D{src}",m["target_uplift"]),
      (f"=IF(H{row}=0,0,E{row}/H{row})",m["target_progress"]),
      (f'=IF(F{row}="下滑","存量心智流失，需优先修复",IF(I{row}>=1,"已达年度目标进度","仍在目标爬坡途中"))',progress_diag)]
    fmts={3:PCT6,4:PCT6,5:PCT6,7:COEF,8:PCT6,9:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"方向分布",bold=True); ws.merge_cells("A12:C12")
for j,h in enumerate(["方向","维度数","占比"],1): put(ws,13,j,h,bold=True,fill=HDR)
# headers row doubles as first data position; use rows 14-16 for categories
for r,direction in enumerate(["改善","下滑","持平"],14):
    put(ws,r,1,direction); put(ws,r,2,(f'=COUNTIF($F$4:$F$9,"{direction}")',DIRECTION_CNT[direction]),fmt=INT); put(ws,r,3,(f"=B{r}/6",DIRECTION_CNT[direction]/6),fmt=PCT6)
put(ws,17,1,"合计",bold=True); put(ws,17,2,("=SUM(B14:B16)",6),fmt=INT,bold=True); put(ws,17,3,("=SUM(C14:C16)",1.0),fmt=PCT6,bold=True)
put(ws,19,1,"平均年度变化",bold=True); put(ws,19,2,("=AVERAGE(E4:E9)",AVG["yoy"]),fmt=PCT6,bold=True)
autowidth(ws,[10,22,16,16,14,10,14,14,14,42]); wrap_all(ws,1); ws.freeze_panes="A4"

# Competitor comparison sheet
ws=wb.create_sheet("竞品认知对比")
ch=["维度ID","心智维度","棉朵BloomBaby","安贝舒","萌初","柔星宝贝","头部竞品认知率","头部竞品","竞品领先差","棉朵名次","竞争压力系数","标杆证据资产","年活动数","对比诊断","全市场领跑者"]
ws.cell(1,1,f"{ENTITY} · 竞品认知对比").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,dim_id in enumerate(DIMS):
    row=idx+4; m=METRICS[dim_id]
    comp_formulas=[sumsurvey_formula(dim_id,b) for b in COMPETITORS]
    comp_diag = "显著落后头部竞品" if m["comp_gap"] >= D("0.10") else "小幅落后头部竞品" if m["comp_gap"] > 0 else "达到或超过头部竞品"
    vals=[dim_id,DIM_NAME[dim_id],(f"='心智差距测算'!E{row}",m["own"])]
    vals += [(comp_formulas[k],m["comp_vals"][COMPETITORS[k]]) for k in range(3)]
    vals += [
      (f"=MAX(D{row}:F{row})",m["best_val"]),
      (f"=IF(D{row}=G{row},\"{COMPETITORS[0]}\",IF(E{row}=G{row},\"{COMPETITORS[1]}\",\"{COMPETITORS[2]}\"))",m["best_brand"]),
      (f"=G{row}-C{row}",m["comp_gap"]),
      (f"=1+IF(D{row}>C{row},1,0)+IF(E{row}>C{row},1,0)+IF(F{row}>C{row},1,0)",m["rank"]),
      (f"='心智差距测算'!O{row}",m["comp_pressure"]),m["proof_asset"],m["proof_activities"],
      (f'=IF(I{row}>=0.1,"显著落后头部竞品",IF(I{row}>0,"小幅落后头部竞品","达到或超过头部竞品"))',comp_diag),
      (f'=IF(C{row}>=G{row},"{ENTITY}",H{row})',m["overall_leader"])]
    fmts={3:PCT6,4:PCT6,5:PCT6,6:PCT6,7:PCT6,9:PCT6,10:INT,11:COEF,13:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"全市场领跑分布",bold=True); ws.merge_cells("A12:C12")
for j,h in enumerate(["品牌","领跑维度数","占比"],1): put(ws,13,j,h,bold=True,fill=HDR)
for r,brand in enumerate(BRANDS,14):
    put(ws,r,1,brand); put(ws,r,2,(f'=COUNTIF($O$4:$O$9,"{brand}")',LEADER_CNT[brand]),fmt=INT); put(ws,r,3,(f"=B{r}/6",LEADER_CNT[brand]/6),fmt=PCT6)
put(ws,18,1,"合计",bold=True); put(ws,18,2,("=SUM(B14:B17)",6),fmt=INT,bold=True); put(ws,18,3,("=SUM(C14:C17)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,22,16,14,14,14,16,14,14,10,14,42,10,24,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Evidence chain sheet
ws=wb.create_sheet("声量证据链映射")
eh=["维度ID","心智维度","声量条数","正向条数","中性条数","负向条数","正向率","负向率","加权正向信号","信号归一化","证据类型覆盖数","证据强度","证据薄弱度","链路缺口","主证据类型","证据诊断"]
ws.cell(1,1,f"{ENTITY} · 声量证据链映射").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,dim_id in enumerate(DIMS):
    row=idx+4; e=EV[dim_id]
    crit=lambda typ: f"COUNTIFS('声量明细复算'!$B$4:$B$39,\"{dim_id}\",'声量明细复算'!$D$4:$D$39,\"{typ}\")"
    coverage_formula="+".join([f"IF({crit(t)}>0,1,0)" for t in EVIDENCE_TYPES])
    missing_formula=(f'=IF(K{row}=4,"链路完整",IF({crit("专业背书")}=0,"缺少专业背书",IF({crit("搜索行为")}=0,"缺少搜索行为",IF({crit("电商评价")}=0,"缺少电商评价","缺少社交媒体"))))')
    vals=[dim_id,DIM_NAME[dim_id],
      (f"=SUMIFS('声量明细复算'!$G$4:$G$39,'声量明细复算'!$B$4:$B$39,\"{dim_id}\")",e["mentions"]),
      (f"=SUMIFS('声量明细复算'!$H$4:$H$39,'声量明细复算'!$B$4:$B$39,\"{dim_id}\")",e["positive"]),
      (f"=SUMIFS('声量明细复算'!$I$4:$I$39,'声量明细复算'!$B$4:$B$39,\"{dim_id}\")",e["neutral"]),
      (f"=SUMIFS('声量明细复算'!$J$4:$J$39,'声量明细复算'!$B$4:$B$39,\"{dim_id}\")",e["negative"]),
      (f"=D{row}/C{row}",e["positive_rate"]),(f"=F{row}/C{row}",e["negative_rate"]),
      (f"=SUMIFS('声量明细复算'!$L$4:$L$39,'声量明细复算'!$B$4:$B$39,\"{dim_id}\")",e["signal"]),
      (f"=I{row}/MAX($I$4:$I$9)",e["signal_norm"]),
      ("="+coverage_formula,e["coverage"]),
      (f"=0.7*J{row}+0.3*K{row}/4",e["strength"]),(f"=1-L{row}",e["weakness"]),
      (missing_formula,e["missing_text"]),e["dominant"],
      (f'=IF(M{row}>=0.5,"证据链薄弱",IF(H{row}>=0.15,"负向声量偏高",IF(K{row}<4,"链路不完整","证据链较强")))',e["diagnosis"])]
    fmts={3:INT,4:INT,5:INT,6:INT,7:PCT6,8:PCT6,9:NUM2,10:COEF,11:INT,12:COEF,13:COEF}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,11,1,"合计/总体",bold=True)
for col,formula,val,fmt in [(3,"=SUM(C4:C9)",VOICE_TOTAL["mentions"],INT),(4,"=SUM(D4:D9)",VOICE_TOTAL["positive"],INT),(5,"=SUM(E4:E9)",VOICE_TOTAL["neutral"],INT),(6,"=SUM(F4:F9)",VOICE_TOTAL["negative"],INT),(7,"=D11/C11",VOICE_TOTAL["positive_rate"],PCT6),(8,"=F11/C11",VOICE_TOTAL["negative_rate"],PCT6),(9,"=SUM(I4:I9)",VOICE_TOTAL["signal"],NUM2)]:
    put(ws,11,col,(formula,val),fmt=fmt,bold=True)
put(ws,13,1,"类型覆盖分布",bold=True); ws.merge_cells("A13:C13")
for j,h in enumerate(["覆盖数","维度数","占比"],1): put(ws,14,j,h,bold=True,fill=HDR)
coverage_cnt=Counter(EV[d]["coverage"] for d in DIMS)
for r,cov in enumerate(sorted(coverage_cnt,reverse=True),15):
    put(ws,r,1,cov); put(ws,r,2,(f"=COUNTIF($K$4:$K$9,{cov})",coverage_cnt[cov]),fmt=INT); put(ws,r,3,(f"=B{r}/6",coverage_cnt[cov]/6),fmt=PCT6)
last_cov_row=15+len(coverage_cnt)
put(ws,last_cov_row,1,"合计",bold=True); put(ws,last_cov_row,2,(f"=SUM(B15:B{last_cov_row-1})",6),fmt=INT,bold=True); put(ws,last_cov_row,3,(f"=SUM(C15:C{last_cov_row-1})",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,22,12,12,12,12,12,12,16,14,14,12,14,20,14,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Governance priority sheet
ws=wb.create_sheet("治理优先级队列")
gh=["优先级名次","维度ID","心智维度","目标认知率","本年实际认知率","目标差距","差距等级","差距严重度","竞争压力","证据薄弱度","负向动量","目标重要性","优先级分","治理层级","治理动作","主责岗位","30天检查点","证据重点"]
ws.cell(1,1,f"{ENTITY} · 差距治理优先级排序")
ws.cell(1,1).font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
for out_idx,m in enumerate(PRIORITY_SORTED):
    row=out_idx+4; dim_id=m["dim_id"]
    comparisons=[]
    for rr in range(4,10):
        if rr != row: comparisons.append(f"IF($M${rr}>$M{row},1,0)")
    rank_formula="=1+"+"+".join(comparisons)
    action,owner,checkpoint,evidence_focus=GOVERNANCE[dim_id]
    vals=[(rank_formula,m["priority_rank"]),dim_id,
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,2,FALSE)",m["dimension"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,3,FALSE)",m["target"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,5,FALSE)",m["own"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,6,FALSE)",m["gap"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,9,FALSE)",m["grade"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,17,FALSE)",m["gap_severity"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,15,FALSE)",m["comp_pressure"]),
      (f"=VLOOKUP(B{row},'声量证据链映射'!$A$4:$P$9,13,FALSE)",m["evidence_weakness"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,16,FALSE)",m["momentum_risk"]),
      (f"=VLOOKUP(B{row},'心智差距测算'!$A$4:$Q$9,11,FALSE)",m["target_importance"]),
      (f"=ROUND(100*(0.5*H{row}+0.2*L{row}+0.1*I{row}+0.1*J{row}+0.1*K{row}),2)",m["priority_score"]),
      (f'=IF(M{row}>=70,"P0立即治理",IF(M{row}>=42,"P1优先治理","P2持续巩固"))',m["tier"]),
      action,owner,checkpoint,evidence_focus]
    fmts={1:INT,4:PCT6,5:PCT6,6:PCT6,8:COEF,9:COEF,10:COEF,11:COEF,12:PCT6,13:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"治理层级分布",bold=True); ws.merge_cells("A12:C12")
for j,h in enumerate(["治理层级","维度数","占比"],1): put(ws,13,j,h,bold=True,fill=HDR)
for r,tier in enumerate(["P0立即治理","P1优先治理","P2持续巩固"],14):
    put(ws,r,1,tier); put(ws,r,2,(f'=COUNTIF($N$4:$N$9,"{tier}")',TIER_CNT[tier]),fmt=INT); put(ws,r,3,(f"=B{r}/6",TIER_CNT[tier]/6),fmt=PCT6)
put(ws,17,1,"合计",bold=True); put(ws,17,2,("=SUM(B14:B16)",6),fmt=INT,bold=True); put(ws,17,3,("=SUM(C14:C16)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,10,22,14,14,14,14,12,12,12,12,12,12,14,72,18,48,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# Closure validation sheet
ws=wb.create_sheet("闭合校验")
ws.cell(1,1,f"{ENTITY} · 计数、桥接与口径闭合校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("心智维度数","=COUNTA('心智差距测算'!A4:A9)",6,"=6",6,"六个心智目标维度全覆盖"),
 ("调研测量记录数","=COUNTA('调研明细复算'!A4:A99)",96,"=6*4*4",96,"6维度×4人群×4品牌"),
 ("人口权重闭合","='调研明细复算'!B108",1.0,"=1",1.0,"四层目标人口权重合计=1"),
 ("调研样本量","='调研明细复算'!C108",1300,"=310+430+320+240",1300,"四层有效样本合计"),
 ("人群测量记录闭合","='调研明细复算'!D108",96,"=COUNTA('调研明细复算'!A4:A99)",96,"人群汇总记录=明细记录"),
 ("差距等级闭合","=SUM('心智差距测算'!B15:B19)",6,"=COUNTA('心智差距测算'!A4:A9)",6,"五级分类互斥"),
 ("平均差距桥接","='心智差距测算'!C11-'心智差距测算'!E11",float(AVG["target"]-AVG["own"]),"='心智差距测算'!F11",float(AVG["gap"]),"平均目标-平均实际=平均差距"),
 ("年度方向闭合","=SUM('年度基线对比'!B14:B16)",6,"=COUNTA('年度基线对比'!A4:A9)",6,"改善/下滑/持平互斥"),
 ("竞品领跑闭合","=SUM('竞品认知对比'!B14:B17)",6,"=COUNTA('竞品认知对比'!A4:A9)",6,"全市场领跑者逐维度唯一"),
 ("声量证据条目","=COUNTA('声量明细复算'!A4:A39)",36,"=36",36,"六维度各6条证据"),
 ("声量计数闭合","='声量明细复算'!G41",VOICE_TOTAL["mentions"],"='声量明细复算'!H41+'声量明细复算'!I41+'声量明细复算'!J41",VOICE_TOTAL["mentions"],"声量=正向+中性+负向"),
 ("证据行计数差","=SUM('声量明细复算'!M4:M39)",0,"=0",0,"逐行计数差合计=0"),
 ("治理层级闭合","=SUM('治理优先级队列'!B14:B16)",6,"=COUNTA('治理优先级队列'!B4:B9)",6,"P0/P1/P2互斥"),
 ("优先名次闭合","=SUM('治理优先级队列'!A4:A9)",21,"=6*7/2",21,"1至6名合计=21"),
]
assert len(checks)==14
for r,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},10)",0),fmt=NUM2); put(ws,r,5,(f'=IF(ABS(D{r})<0.0000001,"通过","失败")',"通过")); put(ws,r,6,note)
put(ws,20,1,"总体结果",bold=True); put(ws,20,2,(f'=IF(COUNTIF(E4:E17,"通过")=14,"全部通过","存在失败")',"全部通过"),bold=True)
autowidth(ws,[24,20,20,14,12,72]); wrap_all(ws,1)

# Survey detail calculation sheet
ws=wb.create_sheet("调研明细复算")
qh=["记录ID","维度ID","心智维度","人群ID","人群分层","人口权重","样本量","品牌","认知人数","加权贡献"]
ws.cell(1,1,f"{ENTITY} · 消费者认知调研明细复算").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,r in enumerate(SURVEY_ROWS):
    row=idx+4
    vals=[r["row_id"],r["dim_id"],r["dimension"],r["seg_id"],r["segment"],float(r["weight"]),r["sample"],r["brand"],r["assoc_count"],(f"=F{row}*I{row}/G{row}",r["contribution"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j in (6,10) else INT if j in (7,9) else None)
put(ws,102,1,"人群闭合汇总",bold=True); ws.merge_cells("A102:D102")
for j,h in enumerate(["人群ID","人口权重","样本量","测量记录数"],1): put(ws,103,j,h,bold=True,fill=HDR)
seg_row_counts={s:sum(1 for r in SURVEY_ROWS if r["seg_id"]==s) for s,_n,_w,_c in SEGMENTS}
for row,(seg_id,seg_name,weight,sample) in enumerate(SEGMENTS,104):
    put(ws,row,1,seg_id); put(ws,row,2,float(weight),fmt=PCT6); put(ws,row,3,sample,fmt=INT); put(ws,row,4,(f'=COUNTIF($D$4:$D$99,"{seg_id}")',seg_row_counts[seg_id]),fmt=INT)
put(ws,108,1,"合计",bold=True); put(ws,108,2,("=SUM(B104:B107)",1.0),fmt=PCT6,bold=True); put(ws,108,3,("=SUM(C104:C107)",1300),fmt=INT,bold=True); put(ws,108,4,("=SUM(D104:D107)",96),fmt=INT,bold=True)
autowidth(ws,[12,10,22,10,28,12,10,18,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Voice detail calculation sheet
ws=wb.create_sheet("声量明细复算")
vh=["证据ID","维度ID","心智维度","证据类型","渠道/来源","周期","声量条数","正向条数","中性条数","负向条数","来源权重","加权正向信号","计数差","正向率","负向率"]
ws.cell(1,1,f"{ENTITY} · 声量证据明细复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(vh))
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,r in enumerate(EVIDENCE_ROWS):
    row=idx+4
    vals=[r["evidence_id"],r["dim_id"],r["dimension"],r["evidence_type"],r["channel"],r["period"],r["mentions"],r["positive"],r["neutral"],r["negative"],float(r["weight"]),
      (f"=ROUND(H{row}*K{row},2)",r["signal"]),(f"=G{row}-H{row}-I{row}-J{row}",0),(f"=H{row}/G{row}",D(r["positive"])/D(r["mentions"])),(f"=J{row}/G{row}",D(r["negative"])/D(r["mentions"]))]
    fmts={7:INT,8:INT,9:INT,10:INT,11:COEF,12:NUM2,13:INT,14:PCT6,15:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,41,1,"合计",bold=True)
for col,formula,val,fmt in [(7,"=SUM(G4:G39)",VOICE_TOTAL["mentions"],INT),(8,"=SUM(H4:H39)",VOICE_TOTAL["positive"],INT),(9,"=SUM(I4:I39)",VOICE_TOTAL["neutral"],INT),(10,"=SUM(J4:J39)",VOICE_TOTAL["negative"],INT),(12,"=SUM(L4:L39)",VOICE_TOTAL["signal"],NUM2),(13,"=SUM(M4:M39)",0,INT),(14,"=H41/G41",VOICE_TOTAL["positive_rate"],PCT6),(15,"=J41/G41",VOICE_TOTAL["negative_rate"],PCT6)]:
    put(ws,41,col,(formula,val),fmt=fmt,bold=True)
put(ws,43,1,"计数闭合差",bold=True); put(ws,43,7,("=G41-H41-I41-J41",0),fmt=INT,bold=True)
autowidth(ws,[12,10,22,14,22,12,12,12,12,12,12,16,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Method and source snapshot sheet
ws=wb.create_sheet("口径说明")
ws.cell(1,1,f"{ENTITY} · 诊断口径、规则与源数据快照").font=TF; ws.merge_cells("A1:G1")
notes=[
 ("市场边界","国内成熟市场存量诊断；有2025历史认知基线、固定竞品panel和连续声量台账，不是海外新市场零基线进入前测绘"),
 ("认知率","按人口权重×认知人数/样本量逐层加权，再在同一维度同一品牌内求和"),
 ("目标差距","2026目标认知率-2026实际认知率；目标超前允许为负值"),
 ("分级规则","目标超前/轻度/中度/重度/危机五级互斥，阈值见附件01"),
 ("竞品对比","头部竞品为同维度三名竞品加权认知率最大值；名次覆盖4个品牌"),
 ("证据强度","0.7×加权正向信号归一化+0.3×证据类型覆盖数/4；证据薄弱度=1-证据强度"),
 ("证据周期","六段双月窗口连续覆盖2025-12至2026-11，与声量冻结窗口一致"),
 ("优先级","100×(50%差距严重度+20%目标重要性+10%竞争压力+10%证据薄弱度+10%负向动量)"),
 ("精度","百分比格式0.000000%；计数闭合差必须为0"),
]
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
for r,(a,b) in enumerate(notes,4): put(ws,r,1,a); put(ws,r,2,b)
ws.cell(14,1,"心智目标与历史基线快照（附件02只读镜像）").font=TF; ws.merge_cells("A14:F14")
for j,h in enumerate(["维度ID","心智维度","2026目标认知率","2025实际认知率","战略角色","测量口径"],1): put(ws,15,j,h,bold=True,fill=HDR)
for r,dim_id in enumerate(DIMS,16):
    vals=[dim_id,DIM_NAME[dim_id],float(TARGET[dim_id]),float(PRIOR[dim_id]),STRATEGIC_ROLE[dim_id],MEASURE_DEF[dim_id]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j in (3,4) else None)
ws.cell(24,1,"竞品证据资产快照（附件04只读镜像）").font=TF; ws.merge_cells("A24:G24")
for j,h in enumerate(["对比键","品牌","维度ID","核心主张","证据资产","年活动数","主渠道"],1): put(ws,25,j,h,bold=True,fill=HDR)
for r,p in enumerate(PROOF_ROWS,26):
    vals=[p["key"],p["brand"],p["dim_id"],p["claim"],p["asset"],p["activity_count"],p["channel"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j==6 else None)
ws.cell(46,1,"证据类型权重快照（附件05只读镜像）").font=TF; ws.merge_cells("A46:C46")
for j,h in enumerate(["证据类型","来源权重","链路角色"],1): put(ws,47,j,h,bold=True,fill=HDR)
roles={"社交媒体":"内容触达与情绪扩散","搜索行为":"主动认知与需求验证","电商评价":"购买后体验与转化证据","专业背书":"权威验证与高信任证据"}
for r,t in enumerate(EVIDENCE_TYPES,48): put(ws,r,1,t); put(ws,r,2,float(TYPE_WEIGHT[t]),fmt=COEF); put(ws,r,3,roles[t])
autowidth(ws,[24,34,18,32,52,14,20]); wrap_all(ws,1)

# Save and independent validation.
deliverable_name="棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx"
path=os.path.join(DEL,deliverable_name); formula_count=len(EXPECT)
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
assert all(wv["闭合校验"].cell(r,5).value=="通过" for r in range(4,18))
assert wv["闭合校验"].cell(20,2).value=="全部通过"
mind=wv["心智差距测算"]
for r,dim_id in enumerate(DIMS,4):
    assert mind.cell(r,9).value == METRICS[dim_id]["grade"]
queue=wv["治理优先级队列"]
for r,m in enumerate(PRIORITY_SORTED,4):
    assert queue.cell(r,1).value == m["priority_rank"],(r,queue.cell(r,1).value,m["priority_rank"])
    assert queue.cell(r,2).value == m["dim_id"]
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

# ---------- stats, spec, docs and scan ----------
TODAY=date.today().isoformat()
pctmap=lambda x:pct6(x)
grade_summary={g:GRADE_CNT[g] for g in GRADE_ORDER}
tier_summary={t:TIER_CNT[t] for t in ["P0立即治理","P1优先治理","P2持续巩固"]}
direction_summary={d:DIRECTION_CNT[d] for d in ["改善","下滑","持平"]}
leader_summary={b:LEADER_CNT[b] for b in BRANDS}
coverage_counts={str(k):coverage_cnt[k] for k in sorted(coverage_cnt)}
CLOSURE_DIFFS={
 "dimension_count":len(DIMS)-6,
 "survey_rows":len(SURVEY_ROWS)-96,
 "segment_weight":float(sum((x[2] for x in SEGMENTS),D("0"))-D("1")),
 "segment_sample":sum(x[3] for x in SEGMENTS)-1300,
 "segment_measurement_rows":sum(seg_row_counts.values())-len(SURVEY_ROWS),
 "grade_count":sum(GRADE_CNT.values())-6,
 "direction_count":sum(DIRECTION_CNT.values())-6,
 "leader_count":sum(LEADER_CNT.values())-6,
 "tier_count":sum(TIER_CNT.values())-6,
 "priority_rank_sum":sum(m["priority_rank"] for m in MVALS)-21,
 "evidence_rows":len(EVIDENCE_ROWS)-36,
 "evidence_component_total":VOICE_TOTAL["mentions"]-VOICE_TOTAL["positive"]-VOICE_TOTAL["neutral"]-VOICE_TOTAL["negative"],
 "evidence_row_diff_total":sum(r["count_diff"] for r in EVIDENCE_ROWS),
 "average_gap_bridge":float(((AVG["target"]-AVG["own"])-AVG["gap"]).quantize(Decimal("0.0000000001"),rounding=ROUND_HALF_UP)),
}
CLOSURE_DIFFS={k:(0 if v == 0 else v) for k,v in CLOSURE_DIFFS.items()}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="品牌定位与传播规划工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品牌定位与心智目标设定、传播渠道策略规划、品牌认知差距诊断、传播内容与预算执行、效果复盘的全链路管理。"
roles="品牌营销经理、品牌策略专员、消费者洞察分析师、VOC分析师、市场部经理"
ability_options="品牌认知差距量化分析 ||| 目标-实际差距分级 ||| 优先级分排序 ||| 竞品认知对比 ||| 声量证据链映射 ||| 差距治理建议输出 [6/6]"

prompt=f"""你是{ENTITY}品牌策略专员。{COMPANY}在国内成熟市场运营多年，已有2025年品牌认知基线、固定竞品panel和连续12个月声量台账。现以2026-11-30为数据冻结日，开展年度品牌认知诊断，输出《棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx》，供年度品牌治理优先级排期、专业证据链补建和2027年心智目标修订使用。

现提供：附件01年度认知诊断任务书与分级规则；附件02心智目标与2025历史认知基线；附件03消费者认知调研明细（6个心智维度×4类人群×4个品牌，含人口权重、样本量和认知人数）；附件04竞品认知对比集与证据规则；附件05连续12个月声量证据链台账（含社交媒体、搜索行为、电商评价、专业背书四类证据及正/中/负向计数）。

请完成：①按“人口权重×认知人数/样本量”复算棉朵BloomBaby六维度2026实际认知率，并与2026心智目标逐项比较；②按附件01规则完成目标-实际差距分级，负差距视为目标超前；③引入2025历史基线，计算年度变化、目标提升幅度和目标进度，明确改善/下滑/持平方向；④在同一调研panel内复算安贝舒、萌初、柔星宝贝各维度认知率，识别头部竞品、竞品领先差、棉朵名次和全市场领跑者；⑤按证据类型权重和正/中/负向计数映射声量证据链，计算正向率、负向率、加权正向信号、类型覆盖、证据强度和证据薄弱度；⑥按“50%差距严重度+20%目标重要性+10%竞争压力+10%证据薄弱度+10%负向动量”计算优先级分并排序，给出P0/P1/P2层级、治理动作、主责岗位、30天检查点和证据重点；⑦完成调研、声量、等级、竞品、年度方向和优先级计数闭合，所有勾稽差必须为0。

注意：本题是国内成熟市场存量诊断，必须使用2025历史基线和固定竞品panel；不得按海外新市场零基线进入前测绘口径处理，不制定海外进入方案，不做媒介预算分配。认知率和百分比保留6位小数，优先级分保留2位小数；所有数字须可由附件01~05独立复算。"""

golden=f"""《棉朵BloomBaby国内市场年度品牌认知诊断报告》目标结论
（{ENTITY} · 国内成熟市场 · 数据冻结日2026-11-30）

一、总体结论
六个心智维度平均目标认知率为{pct6(AVG['target'])}，2026年平均实际认知率为{pct6(AVG['own'])}，平均目标差距为{pct6(AVG['gap'])}。差距等级分布为：目标超前{GRADE_CNT['目标超前']}个、轻度差距{GRADE_CNT['轻度差距']}个、中度差距{GRADE_CNT['中度差距']}个、重度差距{GRADE_CNT['重度差距']}个、危机差距{GRADE_CNT['危机差距']}个，合计6个维度。与2025基线相比，改善{DIRECTION_CNT['改善']}个、下滑{DIRECTION_CNT['下滑']}个、持平{DIRECTION_CNT['持平']}个。

二、目标-实际差距分级
安全纯净实际{pct6(METRICS['D1']['own'])}、目标{pct6(TARGET['D1'])}、差距{pct6(METRICS['D1']['gap'])}，为{METRICS['D1']['grade']}；亲肤舒适实际{pct6(METRICS['D2']['own'])}、差距{pct6(METRICS['D2']['gap'])}，为{METRICS['D2']['grade']}；专业母婴护理实际{pct6(METRICS['D3']['own'])}、差距{pct6(METRICS['D3']['gap'])}，为{METRICS['D3']['grade']}；科学成长陪伴实际{pct6(METRICS['D4']['own'])}、差距{pct6(METRICS['D4']['gap'])}，为{METRICS['D4']['grade']}；设计美感生活方式实际{pct6(METRICS['D5']['own'])}、差距{pct6(METRICS['D5']['gap'])}，为{METRICS['D5']['grade']}；高性价比信赖实际{pct6(METRICS['D6']['own'])}、差距{pct6(METRICS['D6']['gap'])}，为{METRICS['D6']['grade']}。

三、成熟市场年度基线
本题使用2025历史基线而非零基线。年度变化分别为：安全纯净{pct6(METRICS['D1']['yoy'])}、亲肤舒适{pct6(METRICS['D2']['yoy'])}、专业母婴护理{pct6(METRICS['D3']['yoy'])}、科学成长陪伴{pct6(METRICS['D4']['yoy'])}、设计美感生活方式{pct6(METRICS['D5']['yoy'])}、高性价比信赖{pct6(METRICS['D6']['yoy'])}。专业母婴护理和高性价比信赖为下滑维度，其中高性价比信赖下滑{pct6(-METRICS['D6']['yoy'])}，负向动量系数{num2(METRICS['D6']['momentum_risk'])}。

四、竞品认知对比
棉朵BloomBaby六个维度均未成为全市场领跑者。头部竞品分布为：安贝舒领跑{LEADER_CNT['安贝舒']}个维度、萌初领跑{LEADER_CNT['萌初']}个维度、柔星宝贝领跑{LEADER_CNT['柔星宝贝']}个维度。专业母婴护理头部竞品为{METRICS['D3']['best_brand']}，认知率{pct6(METRICS['D3']['best_val'])}，领先棉朵{pct6(METRICS['D3']['comp_gap'])}；高性价比信赖头部竞品为{METRICS['D6']['best_brand']}，领先{pct6(METRICS['D6']['comp_gap'])}；设计美感生活方式虽然目标超前，但仍落后{METRICS['D5']['best_brand']}{pct6(METRICS['D5']['comp_gap'])}，说明目标达成不等于竞品领先。

五、声量证据链映射
连续12个月证据链共{len(EVIDENCE_ROWS)}条记录、总声量{VOICE_TOTAL['mentions']}条，正向{VOICE_TOTAL['positive']}条、中性{VOICE_TOTAL['neutral']}条、负向{VOICE_TOTAL['negative']}条，总正向率{pct6(VOICE_TOTAL['positive_rate'])}、总负向率{pct6(VOICE_TOTAL['negative_rate'])}。安全纯净证据强度{num2(EV['D1']['strength'])}且链路完整；专业母婴护理证据薄弱度{num2(EV['D3']['weakness'])}、缺少专业背书，正向率仅{pct6(EV['D3']['positive_rate'])}；高性价比信赖正向率{pct6(EV['D6']['positive_rate'])}、负向率{pct6(EV['D6']['negative_rate'])}，负向声量已经侵蚀价格价值信任。

六、治理优先级排序
优先级分排序为：1.{METRICS[PRIORITY_SORTED[0]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[0]['priority_score'])}分（{PRIORITY_SORTED[0]['tier']}），2.{METRICS[PRIORITY_SORTED[1]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[1]['priority_score'])}分（{PRIORITY_SORTED[1]['tier']}），3.{METRICS[PRIORITY_SORTED[2]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[2]['priority_score'])}分（{PRIORITY_SORTED[2]['tier']}），4.{METRICS[PRIORITY_SORTED[3]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[3]['priority_score'])}分，5.{METRICS[PRIORITY_SORTED[4]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[4]['priority_score'])}分，6.{METRICS[PRIORITY_SORTED[5]['dim_id']]['dimension']}{num2(PRIORITY_SORTED[5]['priority_score'])}分。P0立即治理{TIER_CNT['P0立即治理']}个、P1优先治理{TIER_CNT['P1优先治理']}个、P2持续巩固{TIER_CNT['P2持续巩固']}个。优先补建专业母婴护理专家背书和分龄护理证据链，同时把高性价比信赖作为信任修复工程处理负向评价与价格价值证明。

七、交付要求
交付物须保留96条调研测量明细的加权贡献、36条声量证据的正中负计数、六维度目标差距与年度基线、竞品对比、证据链映射、优先级队列和闭合校验。调研记录96条、证据记录36条、维度6个、优先级名次合计21，所有勾稽差为0.00。"""

steps=[
 "锁定口径：确认本题是国内成熟市场存量诊断，使用2025历史基线、固定竞品panel和连续声量台账；差距分级、证据权重和优先级模型以附件01为准。",
 "复算认知率：按人口权重×认知人数/样本量计算96条调研测量记录的加权贡献，并按维度×品牌汇总棉朵BloomBaby与三名竞品的2026实际认知率。",
 "量化目标差距：以2026目标认知率减2026实际认知率，按目标超前、轻度、中度、重度、危机五级分类；同时与2025基线比较年度变化、目标提升幅度和目标进度。",
 "完成竞品对比：在同一panel内比较4个品牌，识别头部竞品、竞品领先差、棉朵名次和全市场领跑者，并用竞品证据资产解释领先来源。",
 "映射声量证据链：逐条闭合36条声量证据的正向/中性/负向计数，按来源权重计算加权正向信号、类型覆盖、证据强度和证据薄弱度。",
 "排序治理优先级：按50%差距严重度、20%目标重要性、10%竞争压力、10%证据薄弱度、10%负向动量计算优先级分，输出P0/P1/P2层级、治理动作、岗位、30天检查点，并复核所有计数勾稽差为0。",
]

rubrics=[
 ["成熟市场存量诊断口径识别正确","必须明确使用2025历史认知基线、固定竞品panel和连续12个月声量台账；不得按海外新市场零基线进入前测绘口径处理","国内成熟市场存量诊断的核心是历史基线和上年对比，数据可得性与零基线新市场实质不同","附件01/02/04/05、交付物年度基线对比/口径说明","必须出现2025基线、2026实际、年度变化；改善/下滑/持平合计6个维度，容差±0","允许用文字说明成熟市场边界，但不得省略上年基线或把基线当目标","把本题写成进入前零基线测绘、只做一次性认知摸底或忽略年度变化——场景口径错误"],
 ["人群加权认知率复算正确","96条调研记录均须按人口权重×认知人数/样本量计算加权贡献，再按维度×品牌汇总；样本量不得跨维度或品牌重复相加","成熟panel的认知率必须可复算，错误加权会直接改变差距分级和竞品名次","附件03认知明细、交付物调研明细复算/心智差距测算",f"棉朵六维实际认知率为{pct6(METRICS['D1']['own'])}/{pct6(METRICS['D2']['own'])}/{pct6(METRICS['D3']['own'])}/{pct6(METRICS['D4']['own'])}/{pct6(METRICS['D5']['own'])}/{pct6(METRICS['D6']['own'])}，容差±0.000001个百分点","允许调整表格列顺序，但必须保留人群、样本量、认知人数和人口权重","直接平均四人群比例、把96行当独立样本加总或只用总样本粗算——加权逻辑错误"],
 ["目标-实际差距量化与分级正确","六维度均需计算目标差距=目标认知率-实际认知率，并按目标超前/轻度/中度/重度/危机五级互斥分级","差距分级决定治理优先级入口，负差距必须识别为目标超前而非零差距","附件01分级规则、交付物心智差距测算",f"等级分布为目标超前{GRADE_CNT['目标超前']}、轻度{GRADE_CNT['轻度差距']}、中度{GRADE_CNT['中度差距']}、重度{GRADE_CNT['重度差距']}、危机{GRADE_CNT['危机差距']}；D3差距{pct6(METRICS['D3']['gap'])}，容差±0","允许使用等价等级名称但阈值含义不得改变","把目标超前当作无差距、漏掉危机差距或阈值边界用错——分级失败"],
 ["历史基线与年度变化分析正确","必须使用2025实际认知率计算年度变化、目标提升幅度和目标进度；改善/下滑/持平方向互斥闭合","本题区别于零基线进入前诊断的关键证据是存量心智变化，尤其要识别下滑维度","附件02心智目标基线、交付物年度基线对比",f"改善{DIRECTION_CNT['改善']}个、下滑{DIRECTION_CNT['下滑']}个、持平{DIRECTION_CNT['持平']}个；D3年度变化{pct6(METRICS['D3']['yoy'])}、D6年度变化{pct6(METRICS['D6']['yoy'])}，容差±0.000001个百分点","允许增加季度趋势，但年度方向必须由2025到2026变化判定","只看目标差距不看上年基线、把目标提升幅度当实际改善或漏判D6下滑——基线分析失败"],
 ["竞品认知对比正确","安贝舒、萌初、柔星宝贝须在同一调研panel内按同一加权口径复算；识别头部竞品、领先差、棉朵名次和全市场领跑者","竞品对比必须使用同panel同口径，否则领先差和竞争压力不可比","附件03/04、交付物竞品认知对比",f"领跑分布为安贝舒{LEADER_CNT['安贝舒']}、萌初{LEADER_CNT['萌初']}、柔星宝贝{LEADER_CNT['柔星宝贝']}、棉朵{LEADER_CNT[ENTITY]}；D3头部竞品{METRICS['D3']['best_brand']}领先{pct6(METRICS['D3']['comp_gap'])}，容差±0.000001个百分点","允许增加竞品均值或份额分析，但头部竞品和名次必须逐维度可追溯","用外部市场份额代替认知率、混用不同样本口径或漏掉设计维度仍落后萌初的事实——竞品对比错误"],
 ["声量证据链聚合与计数闭合正确","36条证据逐行满足声量=正向+中性+负向；维度聚合需计算正向率、负向率和加权正向信号","证据链是解释认知差距成因的独立证据，不正负分离或计数不闭合会失去诊断价值","附件05声量证据台账、交付物声量明细复算/声量证据链映射",f"总声量{VOICE_TOTAL['mentions']}条=正向{VOICE_TOTAL['positive']}+中性{VOICE_TOTAL['neutral']}+负向{VOICE_TOTAL['negative']}；总正向率{pct6(VOICE_TOTAL['positive_rate'])}、总负向率{pct6(VOICE_TOTAL['negative_rate'])}，计数差0","允许按季度或渠道追加拆分，但36条记录和正中负闭合不得改变","只统计总声量不看正负能量、漏掉专业背书权重或计数差不闭合——证据聚合错误"],
 ["证据强度、链路缺口与证据诊断正确","证据强度=0.7×信号归一化+0.3×类型覆盖/4；证据薄弱度=1-证据强度；须识别缺失证据类型和负向声量风险","证据链映射不仅看声量大小，也看证据类型是否覆盖完整以及正向证据质量","附件01优先级模型、附件05链路口径、交付物声量证据链映射",f"D1证据强度{num2(EV['D1']['strength'])}；D3证据薄弱度{num2(EV['D3']['weakness'])}且{EV['D3']['missing_text']}；D6负向率{pct6(EV['D6']['negative_rate'])}，容差±0.01系数/±0.000001个百分点","允许把主证据类型作为补充，但强度和薄弱度公式不得改变","把声量最大直接当证据最强、忽略覆盖缺口或不识别D6负向声量——链路映射错误"],
 ["优先级分和排序正确","优先级分=100×(50%差距严重度+20%目标重要性+10%竞争压力+10%证据薄弱度+10%负向动量)；P0≥70、42≤P1<70、P2<42；名次1至6闭合","优先级排序必须把差距、战略重要性、竞争、证据和存量动量合成，不能只看差距大小","附件01优先级模型、交付物治理优先级队列/闭合校验",f"排序为{PRIORITY_SORTED[0]['dimension']}{num2(PRIORITY_SORTED[0]['priority_score'])}、{PRIORITY_SORTED[1]['dimension']}{num2(PRIORITY_SORTED[1]['priority_score'])}、{PRIORITY_SORTED[2]['dimension']}{num2(PRIORITY_SORTED[2]['priority_score'])}、{PRIORITY_SORTED[3]['dimension']}{num2(PRIORITY_SORTED[3]['priority_score'])}、{PRIORITY_SORTED[4]['dimension']}{num2(PRIORITY_SORTED[4]['priority_score'])}、{PRIORITY_SORTED[5]['dimension']}{num2(PRIORITY_SORTED[5]['priority_score'])}；容差±0.01分","允许并列展示各因子分，但权重、阈值和排序不得改变","只按目标差距排序、漏用证据薄弱度或负向动量、优先级名次重复——排序错误"],
 ["统计闭合、精度与勾稽正确","调研96条、证据36条、维度6个、等级/方向/领跑/治理层级均闭合；优先级名次合计21；百分比保留6位小数，勾稽差为0","年度诊断要进入治理排期，计数和精度必须可审计，任何闭合失败都会破坏结论可信度","交付物闭合校验、调研明细复算、声量明细复算",f"闭合校验14项全部通过；平均目标{pct6(AVG['target'])}-平均实际{pct6(AVG['own'])}=平均差距{pct6(AVG['gap'])}；容差±0.000001个百分点","允许增加校验项，但不得改变分母、互斥分类或精度","百分比只保留2位、类别合计不等于6、名次合计不等于21或勾稽差非零——统计失败"],
 ["差距治理建议具备数据驱动洞察（加分项）","至少提出2条引用具体维度、数字和证据链的治理建议，例如D3补专业背书、D6处理负向声量与价格价值信任，并给出主责岗位或30天检查点","加分项考察把诊断底稿转化为治理动作的能力，建议必须能从实算数据追溯","交付物治理优先级队列、声量证据链映射、竞品认知对比","建议须引用优先级分、差距、年度下滑、负向率或竞品领先差中的至少两类数字，不得为空泛表述","允许等价治理动作，如专家共创、证据页一致性、负向评价闭环；但不得跳过P0维度直接做传播创意","只复述结论、建议无数字无责任主体，或把目标超前维度列为最高治理优先级——不构成加分"],
]

spec={
 "tid":TID,"s2":"品牌定位与传播规划工作流","s3":"分析品牌认知差距","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"8年品牌策略、消费者洞察与品牌认知诊断经验，主导过国内成熟市场年度品牌健康追踪、心智目标设定、竞品panel对比和声量证据链治理；熟悉人群加权调研复算、目标-实际差距分级、历史基线年度对比、证据强度建模、优先级分排序和跨团队治理排期；能够把消费者调研、竞品证据和VOC声量转化为可审计、可复算、可执行的品牌认知治理报告。",
 "prompt":prompt,
 "attach_list":"附件01_年度认知诊断任务书与分级规则.xlsx；附件02_心智目标与历史认知基线.xlsx；附件03_消费者认知调研明细.xlsx；附件04_竞品认知对比集与证据规则.xlsx；附件05_声量证据链台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为成熟市场年度认知诊断不是单表评分。附件01固化差距分级、证据强度和优先级模型；附件02提供2026心智目标与2025历史认知基线，是国内成熟市场存量诊断的核心输入；附件03提供96条维度×人群×品牌调研测量明细，支撑同一panel加权复算；附件04界定固定竞品panel、竞品证据资产和对比口径；附件05提供36条连续12个月声量证据及正/中/负向计数。缺任一附件，目标差距、年度变化、竞品领先、证据链映射或优先级排序均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx（deliverables/，10个工作表：诊断结论总览/心智差距测算/年度基线对比/竞品认知对比/声量证据链映射/治理优先级队列/闭合校验/调研明细复算/声量明细复算/口径说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含10张工作表：总览给出成熟市场边界、核心指标和诊断结论；心智差距测算保留六维目标、实际、差距、等级和竞品压力系数；年度基线对比呈现2025-2026存量变化；竞品对比保留同panel四品牌认知率、头部竞品、名次和证据资产；声量证据链映射计算正中负、信号、覆盖、强度和薄弱度；优先级队列给出得分、层级、动作、岗位、30天检查点；闭合校验逐项验证计数、桥接和名次；两张明细复算表保留96条调研记录和36条证据记录；口径说明保存目标基线、竞品证据和权重快照。该底稿是年度品牌治理排期和2027心智目标修订依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"品牌策略专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")
task_md=f'''---
title: 分析品牌认知差距 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析品牌认知差距 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 分析品牌认知差距 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 国内成熟市场年度品牌认知诊断。数据冻结日为2026-11-30，已有2025年认知基线、固定竞品panel和连续12个月声量台账。任务链路为人群加权认知率复算→目标-实际差距分级→历史基线年度对比→竞品认知对比→声量证据链映射→差距治理优先级排序。

## 与同波其他题区隔

- 本题是**国内成熟市场存量诊断**，必须使用历史认知基线、上年对比和固定竞品panel。
- 同波T2是海外新市场进入前零基线认知测绘；本题不是零基线，不做海外进入方案，也不处理跨文化数据缺口。
- 核心证据是96条调研测量记录、2025/2026双年口径、3名固定竞品和36条连续声量证据。
- 输出只做认知差距诊断与治理优先级，不做传播主题创意、媒介预算分配或渠道触达测算。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 心智维度：6个；调研测量记录：96条；调研样本：1300人；声量证据：36条。
- 平均目标认知率{pct6(AVG['target'])}、平均实际认知率{pct6(AVG['own'])}、平均目标差距{pct6(AVG['gap'])}。
- 差距等级：目标超前{GRADE_CNT['目标超前']}、轻度{GRADE_CNT['轻度差距']}、中度{GRADE_CNT['中度差距']}、重度{GRADE_CNT['重度差距']}、危机{GRADE_CNT['危机差距']}。
- 年度方向：改善{DIRECTION_CNT['改善']}、下滑{DIRECTION_CNT['下滑']}、持平{DIRECTION_CNT['持平']}；D6年度变化{pct6(METRICS['D6']['yoy'])}。
- 竞品领跑：安贝舒{LEADER_CNT['安贝舒']}、萌初{LEADER_CNT['萌初']}、柔星宝贝{LEADER_CNT['柔星宝贝']}、棉朵BloomBaby{LEADER_CNT[ENTITY]}。
- 声量：总声量{VOICE_TOTAL['mentions']}条，正向率{pct6(VOICE_TOTAL['positive_rate'])}、负向率{pct6(VOICE_TOTAL['negative_rate'])}。
- 优先级前三：{PRIORITY_SORTED[0]['dimension']}{num2(PRIORITY_SORTED[0]['priority_score'])}分、{PRIORITY_SORTED[1]['dimension']}{num2(PRIORITY_SORTED[1]['priority_score'])}分、{PRIORITY_SORTED[2]['dimension']}{num2(PRIORITY_SORTED[2]['priority_score'])}分。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_年度认知诊断任务书与分级规则.xlsx、附件02_心智目标与历史认知基线.xlsx、附件03_消费者认知调研明细.xlsx、附件04_竞品认知对比集与证据规则.xlsx、附件05_声量证据链台账.xlsx
- `deliverables/`（1）：棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析品牌认知差距 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析品牌认知差距

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 分析品牌认知差距 |
| 场景 | 国内成熟市场年度认知诊断：心智目标vs实际认知差距分级、竞品对比、声量证据链、治理优先级 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：品牌认知差距量化分析、目标-实际差距分级、优先级分排序、竞品认知对比、声量证据链映射、差距治理建议输出。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 市场：国内成熟市场存量诊断，存在2025历史认知基线、固定竞品panel和连续12个月声量台账。
- 冻结日：2026-11-30；调研窗口：2026-09-01至2026-10-31；声量窗口：2025-12-01至2026-11-30。
- 调研粒度：6个心智维度×4类人群×4个品牌=96条测量记录，人口权重合计1，样本量合计1300。
- 声量粒度：6个心智维度×6条证据=36条记录，逐行闭合正向、中性、负向计数。
- 优先级模型：50%差距严重度+20%目标重要性+10%竞争压力+10%证据薄弱度+10%负向动量。

## 与同波题目的实质区隔

本题是国内成熟市场存量诊断，必须使用2025年历史认知基线、上年对比、固定竞品panel和连续声量证据链。同波T2是海外新市场进入前零基线认知测绘，数据可得性、口径和竞品集均不同；本题不做海外进入方案、不处理跨文化心智偏差、不做渠道预算分配。

## 关键数字（stats.json实算）

- 均值：目标{pct6(AVG['target'])}、实际{pct6(AVG['own'])}、差距{pct6(AVG['gap'])}、年度变化{pct6(AVG['yoy'])}。
- 差距等级：目标超前{GRADE_CNT['目标超前']}、轻度{GRADE_CNT['轻度差距']}、中度{GRADE_CNT['中度差距']}、重度{GRADE_CNT['重度差距']}、危机{GRADE_CNT['危机差距']}；合计6，闭合差{CLOSURE_DIFFS['grade_count']}。
- 年度方向：改善{DIRECTION_CNT['改善']}、下滑{DIRECTION_CNT['下滑']}、持平{DIRECTION_CNT['持平']}；D3变化{pct6(METRICS['D3']['yoy'])}，D6变化{pct6(METRICS['D6']['yoy'])}。
- 竞品：安贝舒领跑{LEADER_CNT['安贝舒']}个、萌初{LEADER_CNT['萌初']}个、柔星宝贝{LEADER_CNT['柔星宝贝']}个、棉朵BloomBaby{LEADER_CNT[ENTITY]}个；D3头部竞品{METRICS['D3']['best_brand']}领先{pct6(METRICS['D3']['comp_gap'])}。
- 声量：{VOICE_TOTAL['mentions']}条=正向{VOICE_TOTAL['positive']}+中性{VOICE_TOTAL['neutral']}+负向{VOICE_TOTAL['negative']}；正向率{pct6(VOICE_TOTAL['positive_rate'])}、负向率{pct6(VOICE_TOTAL['negative_rate'])}。
- 证据：D3证据薄弱度{num2(EV['D3']['weakness'])}，D6证据薄弱度{num2(EV['D6']['weakness'])}。
- 优先级：{'; '.join(f"{m['priority_rank']}.{m['dimension']}{num2(m['priority_score'])}分{m['tier']}" for m in PRIORITY_SORTED)}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_年度认知诊断任务书与分级规则.xlsx、附件02_心智目标与历史认知基线.xlsx、附件03_消费者认知调研明细.xlsx、附件04_竞品认知对比集与证据规则.xlsx、附件05_声量证据链台账.xlsx
- deliverables/：棉朵BloomBaby国内市场年度品牌认知诊断报告.xlsx（{len(wb.sheetnames)}表）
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

dim_stats={}
for m in MVALS:
    dim_stats[m["dim_id"]]=dict(dimension=m["dimension"],target=float(m["target"]),prior=float(m["prior"]),actual=float(m["own"]),
        gap=float(m["gap"]),gap_pct6=pct6(m["gap"]),actual_pct6=pct6(m["own"]),yoy=float(m["yoy"]),yoy_pct6=pct6(m["yoy"]),
        direction=m["direction"],grade=m["grade"],best_competitor=m["best_brand"],best_competitor_rate=float(m["best_val"]),
        competitor_gap=float(m["comp_gap"]),rank=m["rank"],overall_leader=m["overall_leader"],
        gap_severity=float(m["gap_severity"]),competitive_pressure=float(m["comp_pressure"]),evidence_weakness=float(m["evidence_weakness"]),
        momentum_risk=float(m["momentum_risk"]),priority_score=float(m["priority_score"]),priority_rank=m["priority_rank"],tier=m["tier"],
        evidence_strength=float(EV[m["dim_id"]]["strength"]),evidence_positive_rate=float(EV[m["dim_id"]]["positive_rate"]),evidence_negative_rate=float(EV[m["dim_id"]]["negative_rate"]),
        evidence_mentions=EV[m["dim_id"]]["mentions"],evidence_coverage=EV[m["dim_id"]]["coverage"],missing_link=EV[m["dim_id"]]["missing_text"])
stats={
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"baseline_year":BASELINE_YEAR,"current_year":CURRENT_YEAR,
 "survey_start":SURVEY_START.isoformat(),"survey_end":SURVEY_END.isoformat(),"voice_start":VOICE_START.isoformat(),"voice_end":VOICE_END.isoformat(),
 "market_type":"国内成熟市场存量诊断","distinction":"有2025历史认知基线、固定竞品panel和连续声量台账；区别于海外新市场零基线进入前测绘",
 "dimension_total":len(DIMS),"survey_row_total":len(SURVEY_ROWS),"survey_sample_total":sum(x[3] for x in SEGMENTS),
 "segment_weight_total":float(sum((x[2] for x in SEGMENTS),D("0"))),"brand_total":len(BRANDS),"competitor_total":len(COMPETITORS),
 "average_target":float(AVG["target"]),"average_actual":float(AVG["own"]),"average_gap":float(AVG["gap"]),"average_yoy":float(AVG["yoy"]),
 "average_target_pct6":pct6(AVG["target"]),"average_actual_pct6":pct6(AVG["own"]),"average_gap_pct6":pct6(AVG["gap"]),"average_yoy_pct6":pct6(AVG["yoy"]),
 "grade_counts":grade_summary,"tier_counts":tier_summary,"direction_counts":direction_summary,"leader_counts":leader_summary,
 "evidence_row_total":len(EVIDENCE_ROWS),"voice_total_mentions":VOICE_TOTAL["mentions"],"voice_positive":VOICE_TOTAL["positive"],
 "voice_neutral":VOICE_TOTAL["neutral"],"voice_negative":VOICE_TOTAL["negative"],"voice_positive_rate":float(VOICE_TOTAL["positive_rate"]),
 "voice_negative_rate":float(VOICE_TOTAL["negative_rate"]),"voice_weighted_signal":float(VOICE_TOTAL["signal"]),
 "evidence_coverage_distribution":coverage_counts,"dimension_stats":dim_stats,
 "priority_order":[m["dim_id"] for m in PRIORITY_SORTED],"priority_rank_sum":sum(m["priority_rank"] for m in MVALS),
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"priority_rounding":"2dp display; Decimal source","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","average_gap":stats["average_gap_pct6"],"grade_counts":grade_summary,"tier_counts":tier_summary,"voice_mentions":VOICE_TOTAL["mentions"],"priority_order":stats["priority_order"]},ensure_ascii=False))
