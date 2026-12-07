#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488170012452 候选渠道池五维加权评估。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from statistics import stdev
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037488170012452"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ASOF = date(2026, 11, 30)
DATA_START = date(2026, 8, 1)
DATA_END = date(2026, 10, 31)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def clamp100(x): return min(Decimal("100"), max(Decimal("0"), D(x)))
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

WEIGHTS = {
    "D1": Decimal("0.25"),
    "D2": Decimal("0.25"),
    "D3": Decimal("0.20"),
    "D4": Decimal("0.15"),
    "D5": Decimal("0.15"),
}
DIMENSIONS = [
    ("D1", "市场需求", "类目GMV规模分与类目增长还原分等权平均", WEIGHTS["D1"]),
    ("D2", "盈利质量", "贡献毛利还原分与账期还原分等权平均", WEIGHTS["D2"]),
    ("D3", "履约可行", "准时履约还原分与履约时效还原分等权平均", WEIGHTS["D3"]),
    ("D4", "合规稳健", "认证还原分与风险控制分等权平均", WEIGHTS["D4"]),
    ("D5", "数据协同", "API还原分与数据时效分等权平均", WEIGHTS["D5"]),
]
assert sum(WEIGHTS.values()) == Decimal("1.00")
VETO_TYPES = ["资质准入缺失", "合规高风险", "负贡献毛利", "排他冲突"]
PRIORITY_ORDER = ["P0优先洽谈", "P1备选谈判", "P2观察补证", "否决暂缓"]
ACTION = {
    "P0优先洽谈": "锁定商务窗口，30天内发起合作条件谈判",
    "P1备选谈判": "保留候选池，完成关键指标补证后滚动谈判",
    "P2观察补证": "暂缓投入，季度复评并补齐数据/履约证据",
    "否决暂缓": "暂停商务推进，待否决项解除后复评",
}
OWNER = {
    "P0优先洽谈": "渠道拓展经理",
    "P1备选谈判": "商业分析专员",
    "P2观察补证": "渠道战略专员",
    "否决暂缓": "渠道运营负责人",
}
SLA = {"P0优先洽谈": 30, "P1备选谈判": 45, "P2观察补证": 90, "否决暂缓": 14}

# 主数据+原始指标。比率字段均按“百分点”记录，不按小数记录。
# 字段：id,名称,类型,市场,进入模式,战略市场命中,人群契合,品类契合,资质状态,排他冲突,
# GMV百万元,增长率%,毛利率%,扣点%,物流补贴%,投放成本%,退货损失%,账期天,
# 准时率%,履约天数,认证完备%,未决限制,数据合规分,政策稳定分,API原始分,数据延迟小时
CHANNEL_ROWS = [
 ("C-01","湄云电商","平台电商","泰国","跨境平台","是",88,86,"完备","否","2600","22.0","38.0","12.0","6.0","7.0","3.0",35,"94.0",5,"96.0",0,88,82,90,12),
 ("C-02","星桥社交电商","社交电商","印尼","内容种草加店铺","是",90,84,"完备","否","1800","28.0","42.0","15.0","7.0","8.0","4.0",30,"91.0",6,"90.0",0,82,76,84,18),
 ("C-03","南帆母婴平台","垂直电商","印尼","平台入驻","是",86,88,"完备","否","1450","24.0","40.0","13.0","6.0","7.0","3.5",28,"93.0",5,"93.0",0,86,80,82,20),
 ("C-04","泰合母婴连锁","线下连锁","泰国","经销铺货","是",85,82,"缺失","否","1650","18.0","36.0","10.0","5.0","6.0","2.5",45,"95.0",4,"62.0",1,72,78,74,24),
 ("C-05","蓝鲸跨境平台","平台电商","马来西亚","跨境平台","是",82,81,"完备","否","1300","16.0","41.0","12.0","5.0","6.0","3.0",32,"96.0",4,"94.0",0,90,84,88,10),
 ("C-06","沙洲电商","平台电商","沙特","本地平台","是",87,85,"完备","否","1100","26.0","39.0","11.0","7.0","6.0","2.0",40,"89.0",8,"91.0",0,84,74,78,18),
 ("C-07","绿洲连锁药房","线下连锁","沙特","经销铺货","是",82,78,"完备","是","980","14.0","37.0","9.0","4.0","5.0","2.0",55,"95.0",4,"93.0",0,86,82,76,16),
 ("C-08","阿语母婴商城","垂直电商","阿联酋","平台入驻","否",80,76,"完备","否","860","20.0","35.0","10.0","6.0","5.0","2.5",60,"90.0",7,"87.0",0,80,79,72,24),
 ("C-09","椰风直播电商","直播电商","印尼","达人分销","是",84,82,"完备","否","1520","31.0","43.0","16.0","8.0","9.0","5.0",25,"88.0",6,"58.0",2,52,68,86,8),
 ("C-10","鲸选会员店","会员零售","新加坡","线下加线上","否",76,84,"完备","否","720","12.0","44.0","13.0","5.0","7.0","3.0",45,"97.0",3,"95.0",0,92,90,80,12),
 ("C-11","拉美阳光电商","平台电商","墨西哥","跨境平台","否",68,66,"完备","否","940","23.0","34.0","11.0","7.0","6.0","2.5",65,"87.0",10,"82.0",1,74,70,70,30),
 ("C-12","安第斯母婴连锁","线下连锁","智利","经销铺货","否",60,58,"完备","否","620","9.0","31.0","13.0","8.0","7.0","5.5",75,"84.0",12,"76.0",1,68,66,62,36),
 ("C-13","北欧严选电商","平台电商","瑞典","跨境平台","否",72,78,"完备","否","540","11.0","43.0","12.0","6.0","6.0","3.0",35,"95.0",6,"97.0",0,94,92,74,14),
 ("C-14","海湾社群团购","社群团购","沙特","社群分销","是",70,62,"完备","否","748","27.0","36.0","10.0","7.0","5.0","3.0",20,"86.0",8,"84.0",0,76,72,68,28),
 ("C-15","赤道便利连锁","便利连锁","印尼","经销铺货","是",72,68,"完备","否","1050","19.0","33.0","9.0","6.0","5.0","2.5",50,"92.0",5,"88.0",0,78,75,66,30),
 ("C-16","星河内容电商","内容电商","泰国","内容分销","是",86,84,"待补","否","1380","29.0","32.0","14.0","9.0","8.0","5.0",30,"90.0",6,"55.0",3,48,64,88,6),
 ("C-17","海峡母婴批发","批发平台","越南","B2B分销","否",62,60,"完备","否","760","15.0","30.0","7.0","5.0","4.0","2.0",70,"93.0",7,"86.0",0,80,76,58,40),
 ("C-18","沙丘百货","百货零售","阿联酋","联营专柜","否",75,72,"完备","否","890","17.0","35.0","11.0","6.0","6.0","3.5",58,"89.0",9,"83.0",0,76,74,64,32),
 ("C-19","南十字电商","平台电商","巴西","跨境平台","否",73,70,"完备","否","1180","25.0","37.0","12.0","8.0","6.0","3.5",62,"85.0",11,"80.0",1,70,68,68,34),
 ("C-20","晨曦母婴连锁","线下连锁","泰国","经销铺货","是",84,82,"完备","否","1220","21.0","38.0","10.0","5.0","6.0","3.0",42,"94.0",5,"92.0",0,84,80,72,22),
]
assert len(CHANNEL_ROWS) == 20 and all(len(r) == 26 for r in CHANNEL_ROWS)

CHANNELS = {}
for row in CHANNEL_ROWS:
    (cid,name,ctype,market,mode,hit,segment,assortment,qualification,exclusive,
     gmv,growth,gross,commission,logistics,media,return_loss,settlement_days,ontime,fulfill_days,
     cert,restriction_count,data_compliance,policy_stability,api_maturity,data_delay) = row
    gmv, growth, gross, commission, logistics, media, return_loss = map(D, (gmv,growth,gross,commission,logistics,media,return_loss))
    settlement_days, fulfill_days, restriction_count, data_compliance, policy_stability, api_maturity, data_delay = map(D, map(str, (settlement_days,fulfill_days,restriction_count,data_compliance,policy_stability,api_maturity,data_delay)))
    ontime, cert = D(ontime), D(cert)
    gmv_score = q2(clamp100(gmv / D(2500) * D(100)))
    growth_score = q2(clamp100(growth / D(25) * D(100)))
    margin_points = q2(gross - commission - logistics - media - return_loss)
    margin_score = q2(clamp100(margin_points / D(18) * D(100)))
    settlement_score = q2(clamp100((D(90) - settlement_days) / D(90) * D(100)))
    ontime_score = q2(clamp100(ontime / D(98) * D(100)))
    fulfill_score = q2(clamp100((D(14) - fulfill_days) / D(14) * D(100)))
    cert_score = q2(clamp100(cert))
    risk_control_score = q2(clamp100((data_compliance + policy_stability) / D(2) - restriction_count * D(20)))
    api_score = q2(clamp100(api_maturity))
    timeliness_score = q2(clamp100((D(72) - data_delay) / D(72) * D(100)))
    d1 = q2((gmv_score + growth_score) / D(2))
    d2 = q2((margin_score + settlement_score) / D(2))
    d3 = q2((ontime_score + fulfill_score) / D(2))
    d4 = q2((cert_score + risk_control_score) / D(2))
    d5 = q2((api_score + timeliness_score) / D(2))
    weighted = q2(d1*WEIGHTS["D1"] + d2*WEIGHTS["D2"] + d3*WEIGHTS["D3"] + d4*WEIGHTS["D4"] + d5*WEIGHTS["D5"])
    market_base = D(100) if hit == "是" else D(35)
    strategic_score = q2(market_base*D("0.40") + D(segment)*D("0.35") + D(assortment)*D("0.25"))
    if strategic_score >= D(85): strategic_tag = "高匹配"
    elif strategic_score >= D(70): strategic_tag = "中高匹配"
    elif strategic_score >= D(55): strategic_tag = "中匹配"
    else: strategic_tag = "低匹配"
    if hit == "是" and strategic_score >= D(85): strategic_note = "核心市场且人群/品类双高"
    elif hit == "是": strategic_note = "核心市场，需补强人群或品类适配"
    elif strategic_score >= D(55): strategic_note = "非核心市场，机会型储备"
    else: strategic_note = "非核心市场且适配不足"
    veto_flags = {
        "资质准入缺失": qualification != "完备",
        "合规高风险": restriction_count >= 2 or data_compliance < D(60),
        "负贡献毛利": margin_points < D(0),
        "排他冲突": exclusive == "是",
    }
    m = dict(id=cid,name=name,channel_type=ctype,market=market,entry_mode=mode,strategic_hit=hit,
             segment_fit=D(segment),assortment_fit=D(assortment),qualification=qualification,exclusive_conflict=exclusive,
             gmv=gmv,growth=growth,gross_margin=gross,commission=commission,logistics_subsidy=logistics,
             media_cost=media,return_loss=return_loss,settlement_days=settlement_days,ontime_rate=ontime,
             fulfill_days=fulfill_days,cert_complete=cert,restriction_count=int(restriction_count),
             data_compliance=data_compliance,policy_stability=policy_stability,api_maturity=api_maturity,data_delay=data_delay,
             gmv_score=gmv_score,growth_score=growth_score,margin_points=margin_points,margin_score=margin_score,
             settlement_score=settlement_score,ontime_score=ontime_score,fulfill_score=fulfill_score,
             cert_score=cert_score,risk_control_score=risk_control_score,api_score=api_score,timeliness_score=timeliness_score,
             d1=d1,d2=d2,d3=d3,d4=d4,d5=d5,weighted=weighted,market_base=market_base,
             strategic_score=strategic_score,strategic_tag=strategic_tag,strategic_note=strategic_note,
             veto_flags=veto_flags)
    CHANNELS[cid] = m
MVALUES = list(CHANNELS.values())

# 否决事件由硬规则从输入事实生成；另保留一条已解除事件用于状态排除验证。
VETO_ROWS = []
event_seed = 1
evidence_text = {
    "资质准入缺失": "准入资质或产品备案材料未达到平台入驻硬性要求",
    "合规高风险": "未决限制事件或数据合规基础分触发高风险线",
    "负贡献毛利": "按统一口径还原后贡献毛利为负",
    "排他冲突": "既有排他安排未解除，约束本品牌合作谈判",
}
event_dates = {"资质准入缺失":"2026-10-12","合规高风险":"2026-10-18","负贡献毛利":"2026-11-08","排他冲突":"2026-09-26"}
for m in MVALUES:
    for typ in VETO_TYPES:
        if m["veto_flags"][typ]:
            VETO_ROWS.append((f"X-{event_seed:03d}",m["id"],typ,"活跃",event_dates[typ],evidence_text[typ]))
            event_seed += 1
VETO_ROWS.append((f"X-{event_seed:03d}","C-18","排他冲突","已解除","2026-08-19","历史排他安排已在数据窗口前解除，仅作状态排除样例"))
for m in MVALUES:
    hits = sum(1 for v in VETO_ROWS if v[1] == m["id"] and v[3] == "活跃")
    m["veto_counts"] = {typ:sum(1 for v in VETO_ROWS if v[1] == m["id"] and v[2] == typ and v[3] == "活跃") for typ in VETO_TYPES}
    m["veto_hits"] = hits
    m["rankable"] = 1 if hits == 0 else 0
    tiny = m["strategic_score"] / D(1000000) + m["d2"] / D(100000000)
    m["rank_index"] = m["weighted"] + tiny if hits == 0 else D("-1")
for rank,m in enumerate(sorted((x for x in MVALUES if x["veto_hits"] == 0), key=lambda x: x["rank_index"], reverse=True),1):
    m["priority_rank"] = rank
for m in MVALUES:
    if m["veto_hits"] > 0:
        m["priority_rank"] = 0
        m["priority"] = "否决暂缓"
    elif m["priority_rank"] <= 5:
        m["priority"] = "P0优先洽谈"
    elif m["priority_rank"] <= 10:
        m["priority"] = "P1备选谈判"
    else:
        m["priority"] = "P2观察补证"
    m["action"] = ACTION[m["priority"]]
    m["owner"] = OWNER[m["priority"]]
    m["sla_days"] = SLA[m["priority"]]
    m["due_date"] = ASOF + timedelta(days=m["sla_days"])
    duplicate_weighted = sum(1 for x in MVALUES if x["weighted"] == m["weighted"]) > 1
    m["rank_note"] = "否决覆盖：解除后按同一口径复评" if m["veto_hits"] > 0 else ("同分按战略匹配分、盈利质量分依次决胜" if duplicate_weighted else "常规排序")

CNT = Counter(m["priority"] for m in MVALUES)
STRAT_CNT = Counter(m["strategic_tag"] for m in MVALUES)
VETO_HIT_TOTAL = sum(m["veto_hits"] for m in MVALUES)
VETO_AFFECTED = sum(1 for m in MVALUES if m["veto_hits"] > 0)
ACTIVE_EVENTS = sum(1 for v in VETO_ROWS if v[3] == "活跃")
INACTIVE_EVENTS = len(VETO_ROWS) - ACTIVE_EVENTS
RANKABLE = sum(m["rankable"] for m in MVALUES)
TYPE_HITS = {typ:sum(m["veto_counts"][typ] for m in MVALUES) for typ in VETO_TYPES}
TYPE_AFFECTED = {typ:sum(1 for m in MVALUES if m["veto_counts"][typ] > 0) for typ in VETO_TYPES}
assert (len(MVALUES),len(VETO_ROWS),ACTIVE_EVENTS,INACTIVE_EVENTS,VETO_HIT_TOTAL,VETO_AFFECTED,RANKABLE) == (20,8,7,1,7,5,15)
assert TYPE_HITS == {"资质准入缺失":2,"合规高风险":2,"负贡献毛利":2,"排他冲突":1}
assert {s:CNT[s] for s in PRIORITY_ORDER} == {"P0优先洽谈":5,"P1备选谈判":5,"P2观察补证":5,"否决暂缓":5}
assert CHANNELS["C-13"]["weighted"] == CHANNELS["C-14"]["weighted"]
assert CHANNELS["C-14"]["priority_rank"] < CHANNELS["C-13"]["priority_rank"]

WEIGHTED_VALUES = [m["weighted"] for m in MVALUES]
DIM_VALUES = {k:[m[k.lower()] for m in MVALUES] for k in ("D1","D2","D3","D4","D5")}
WEIGHTED_AVG = sum(WEIGHTED_VALUES) / D(len(MVALUES))
WEIGHTED_STDEV = stdev([float(x) for x in WEIGHTED_VALUES])
DIM_AVG = {k:sum(vals)/D(len(vals)) for k,vals in DIM_VALUES.items()}
DIM_AVG2 = {k:q2(v) for k,v in DIM_AVG.items()}
GMV_TOTAL = sum((m["gmv"] for m in MVALUES), D(0))
GMV_CORE = sum((m["gmv"] for m in MVALUES if m["strategic_hit"] == "是"), D(0))
GMV_NONCORE = GMV_TOTAL - GMV_CORE
NEG_MARGIN_COUNT = sum(1 for m in MVALUES if m["margin_points"] < 0)
RESTORED_COUNT = len(MVALUES) * 10
DIM_EVAL_COUNT = len(MVALUES) * 5
TIE_SCORE = CHANNELS["C-13"]["weighted"]
TIE_IDS = [m["id"] for m in MVALUES if m["weighted"] == TIE_SCORE]
assert len(TIE_IDS) == 2 and set(TIE_IDS) == {"C-13","C-14"}
QUEUE = sorted((m for m in MVALUES if m["veto_hits"] == 0), key=lambda x:x["priority_rank"]) + sorted((m for m in MVALUES if m["veto_hits"] > 0), key=lambda x:x["weighted"], reverse=True)
assert len(QUEUE) == 20
CLOSURE_DIFFS = {
    "priority_count":sum(CNT.values())-len(MVALUES),
    "rankable_split":CNT["P0优先洽谈"]+CNT["P1备选谈判"]+CNT["P2观察补证"]-RANKABLE,
    "veto_split":CNT["否决暂缓"]-VETO_AFFECTED,
    "veto_hit_cross":sum(TYPE_HITS.values())-VETO_HIT_TOTAL,
    "event_status":ACTIVE_EVENTS+INACTIVE_EVENTS-len(VETO_ROWS),
    "dimension_evaluations":DIM_EVAL_COUNT-len(MVALUES)*5,
    "restored_metrics":RESTORED_COUNT-len(MVALUES)*10,
    "gmv_market_split":float(GMV_CORE+GMV_NONCORE-GMV_TOTAL),
    "weight_sum":float(sum(WEIGHTS.values())-D(1)),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, SCORE6 = '0.00', '0.000000%', '#,##0', '0.000000'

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
    eps = Decimal("0.0000000001") if float(value) >= 0 else Decimal("-0.0000000001")
    return float((Decimal(str(value)) + eps).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xrank(number,refs,order=1):
    values=[float(v) for v in flatten(refs)]
    if int(order) == 0: return 1 + sum(1 for v in values if v > float(number))
    return 1 + sum(1 for v in values if v < float(number))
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
         'SUMIF':xsumif,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'RANK':xrank,'LEN':lambda value: len(excel_text(value))}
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
sheet_table(wb,"评估任务书",f"{ENTITY} · 候选渠道池五维评估任务书",["项目","内容"],[
 ["评估主体",f"{COMPANY}（品牌：{ENTITY}）"],["评估基准日","2026-11-30"],["数据窗口","2026-08-01至2026-10-31"],["对象","20个候选渠道；覆盖平台电商、社交电商、线下连锁、垂直平台与批发分销"],
 ["评估目标","完成指标口径还原、五维加权评分、否决规则核查、战略匹配标注和优先级排序"],["输出","候选渠道合作条件评估报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"五维权重",f"{ENTITY} · 五维加权评分权重",["维度","名称","权重","评分明细口径"],[
 [did,name,float(weight),desc] for did,name,desc,weight in DIMENSIONS],[12,18,12,92],{3:PCT6},
 ["权重合计必须等于100.000000%；五维得分均保留2位小数后再加权。"])
sheet_table(wb,"指标还原口径",f"{ENTITY} · 指标口径还原规则",["指标","原始口径","还原公式","封顶/封底"],[
 ["GMV规模分","类目GMV，百万元人民币","min(100,GMV/2500×100)","0~100"],["增长还原分","类目增长率，百分点","min(100,max(0,增长率/25×100))","0~100"],
 ["贡献毛利","毛利率-扣点-物流补贴-投放成本-退货损失，百分点","分项均为百分点，直接相减","可为负"],["贡献毛利分","贡献毛利，百分点","min(100,max(0,贡献毛利/18×100))","0~100"],
 ["账期还原分","结算账期，天","min(100,max(0,(90-账期)/90×100))","0~100"],["准时还原分","准时履约率，百分点","min(100,准时率/98×100)","0~100"],
 ["时效还原分","履约时长，天","min(100,max(0,(14-天数)/14×100))","0~100"],["认证还原分","认证完备率，百分点","min(100,认证完备率)","0~100"],
 ["风险控制分","数据合规基础分、政策稳定基础分、未决限制事件","max(0,(数据合规+政策稳定)/2-未决限制×20)","0~100"],["数据时效分","数据回传延迟，小时","min(100,max(0,(72-延迟)/72×100))","0~100"]],[20,38,64,14])
sheet_table(wb,"否决与优先级",f"{ENTITY} · 否决规则与优先级规则",["规则","口径","优先级"],[
 ["否决优先","资质准入缺失、合规高风险、负贡献毛利、排他冲突任一活跃事件命中即否决暂缓","1"],
 ["可排序池","无活跃否决事件的渠道才进入优先顺序","2"],["排序键","五维加权总分降序；同分依次比较战略匹配分、盈利质量分","3"],
 ["P0优先洽谈","可排序池第1~5名","4"],["P1备选谈判","可排序池第6~10名","5"],["P2观察补证","可排序池第11名及以后","6"],
 ["SLA","P0为30天、P1为45天、P2为90天、否决复核为14天","执行"]],[18,96,12])
wb.save(os.path.join(ATT,"附件01_评估任务书与指标口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"候选渠道主数据",f"{ENTITY} · 20个候选渠道主数据",["渠道ID","渠道名称","渠道类型","目标市场","进入模式","战略市场命中","核心人群契合分","品类组合契合分","资质状态","排他冲突"],
 [[m["id"],m["name"],m["channel_type"],m["market"],m["entry_mode"],m["strategic_hit"],int(m["segment_fit"]),int(m["assortment_fit"]),m["qualification"],m["exclusive_conflict"]] for m in MVALUES],
 [12,22,16,14,18,14,16,16,12,12],{7:INT,8:INT})
sheet_table(wb,"战略输入口径",f"{ENTITY} · 战略匹配输入口径",["字段","说明"],[
 ["战略市场命中","泰国、印尼、沙特、马来西亚属于本轮核心市场；命中得100，未命中得35"],["核心人群契合分","渠道母婴核心客群与品牌目标人群重合程度，0~100"],["品类组合契合分","渠道货架结构与棉朵BloomBaby核心SKU适配程度，0~100"],
 ["战略匹配分","市场基础分×40%+人群契合×35%+品类契合×25%"],["标签","85及以上高匹配；70~84.99中高匹配；55~69.99中匹配；55以下低匹配"]],[24,104])
wb.save(os.path.join(ATT,"附件02_候选渠道主数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"需求盈利原始指标",f"{ENTITY} · 需求与盈利原始指标台账",["渠道ID","渠道名称","类目GMV(百万元)","类目增长率(%)","毛利率(%)","扣点率(%)","物流补贴率(%)","投放成本率(%)","退货损失率(%)","结算账期(天)"],
 [[m["id"],m["name"],float(m["gmv"]),float(m["growth"]),float(m["gross_margin"]),float(m["commission"]),float(m["logistics_subsidy"]),float(m["media_cost"]),float(m["return_loss"]),int(m["settlement_days"])] for m in MVALUES],
 [12,22,18,16,14,14,16,16,16,14],{3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:INT},
 ["所有比率均按百分点记录；贡献毛利=毛利率-扣点率-物流补贴率-投放成本率-退货损失率。"])
sheet_table(wb,"来源口径说明",f"{ENTITY} · 需求盈利字段来源说明",["字段","说明"],[
 ["类目GMV","渠道方或第三方监测在数据窗口内折算的年度化母婴类目规模，单位为百万元人民币"],["类目增长率","数据窗口同比/环比 rolling 口径统一后的百分点"],["盈利分项","按渠道报价单和基准投放方案折算为百分点，不使用小数混入"],
 ["结算账期","从销售确认到回款入账的自然日数"]],[24,104])
wb.save(os.path.join(ATT,"附件03_需求盈利原始指标.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"履约合规协同指标",f"{ENTITY} · 履约、合规与协同原始指标台账",["渠道ID","渠道名称","准时履约率(%)","履约时长(天)","认证完备率(%)","未决限制事件","数据合规基础分","政策稳定基础分","API成熟度原始分","数据回传延迟(小时)"],
 [[m["id"],m["name"],float(m["ontime_rate"]),int(m["fulfill_days"]),float(m["cert_complete"]),m["restriction_count"],int(m["data_compliance"]),int(m["policy_stability"]),int(m["api_maturity"]),int(m["data_delay"])] for m in MVALUES],
 [12,22,16,14,16,14,16,16,18,18],{3:NUM2,4:INT,5:NUM2,6:INT,7:INT,8:INT,9:INT,10:INT},
 ["准时履约率和认证完备率按百分点记录；数据合规、政策稳定和API成熟度原始分均为0~100分。"])
sheet_table(wb,"风险还原口径",f"{ENTITY} · 风险控制还原口径",["字段","说明"],[
 ["风险控制分","(数据合规基础分+政策稳定基础分)/2-未决限制事件×20，低于0按0计"],["合规高风险","未决限制事件≥2或数据合规基础分<60"],["数据时效分","(72-数据回传延迟)/72×100，封顶100、封底0"],["API还原分","API成熟度原始分限制在0~100"]],[24,104])
wb.save(os.path.join(ATT,"附件04_履约合规协同指标.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"否决事件台账",f"{ENTITY} · 否决事件台账",["事件ID","渠道ID","否决类型","状态","触发日期","证据摘要"],
 [[v[0],v[1],v[2],v[3],dt(v[4]),v[5]] for v in VETO_ROWS],[12,12,18,12,14,82],{5:"yyyy-mm-dd"},
 ["活跃事件才计入否决；已解除事件只用于状态排除验证，不参与优先级阻断。"])
sheet_table(wb,"优先级矩阵",f"{ENTITY} · 优先级排序矩阵",["优先级","排序范围","建议动作","主责岗位","SLA天数"],[
 [s,("第1~5名" if s=="P0优先洽谈" else "第6~10名" if s=="P1备选谈判" else "第11名及以后" if s=="P2观察补证" else "任一活跃否决事件"),ACTION[s],OWNER[s],SLA[s]] for s in PRIORITY_ORDER],
 [18,24,72,18,12],{5:INT})
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["优先级分布","P0/P1/P2/否决暂缓互斥","四类合计=20"],["可排序池","P0+P1+P2","合计=无否决渠道数"],["否决事件","活跃+已解除","合计=事件台账行数"],
 ["指标还原","20渠道×10个还原指标","合计=200"],["维度评定","20渠道×5维","合计=100"],["金额拆分","核心市场GMV+非核心市场GMV","合计=GMV总额"],["百分比","数量/20","0.000000%"]],[22,64,58])
wb.save(os.path.join(ATT,"附件05_否决事件与优先级规则.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="评估结论总览"
ws.cell(1,1,f"{ENTITY} · 候选渠道合作条件评估报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"评估基准日",ASOF,"yyyy-mm-dd"),(4,"数据窗口起点",DATA_START,"yyyy-mm-dd"),(5,"数据窗口终点",DATA_END,"yyyy-mm-dd"),
 (6,"D1市场需求权重",float(WEIGHTS["D1"]),PCT6),(7,"D2盈利质量权重",float(WEIGHTS["D2"]),PCT6),(8,"D3履约可行权重",float(WEIGHTS["D3"]),PCT6),(9,"D4合规稳健权重",float(WEIGHTS["D4"]),PCT6),(10,"D5数据协同权重",float(WEIGHTS["D5"]),PCT6)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["候选渠道数",("=COUNTA('五维评分明细'!A4:A23)",20),"候选渠道池全覆盖"],
 ["维度评定向",("=B13*5",DIM_EVAL_COUNT),"20渠道×5维"],
 ["还原指标值",("=B13*10",RESTORED_COUNT),"20渠道×10个还原指标"],
 ["可排序渠道",("=SUM('五维评分明细'!M4:M23)",RANKABLE),"无活跃否决事件"],
 ["P0优先洽谈",('=COUNTIF(\'五维评分明细\'!O4:O23,"P0优先洽谈")',CNT["P0优先洽谈"]),"第1~5名"],
 ["P1备选谈判",('=COUNTIF(\'五维评分明细\'!O4:O23,"P1备选谈判")',CNT["P1备选谈判"]),"第6~10名"],
 ["P2观察补证",('=COUNTIF(\'五维评分明细\'!O4:O23,"P2观察补证")',CNT["P2观察补证"]),"第11名及以后"],
 ["否决暂缓",('=COUNTIF(\'五维评分明细\'!O4:O23,"否决暂缓")',CNT["否决暂缓"]),"否决优先"],
 ["否决事件命中",("=SUM('否决规则核查'!F15:F34)",VETO_HIT_TOTAL),"活跃事件按渠道归集"],
 ["否决影响渠道",("=SUM('否决规则核查'!M15:M34)",VETO_AFFECTED),"任一活跃否决即受影响"],
 ["最高加权分",("=MAX('五维评分明细'!H4:H23)",float(max(WEIGHTED_VALUES))),"五维加权总分"],
 ["最低加权分",("=MIN('五维评分明细'!H4:H23)",float(min(WEIGHTED_VALUES))),"五维加权总分"],
 ["平均加权分",("=ROUND(AVERAGE('五维评分明细'!H4:H23),2)",float(q2(WEIGHTED_AVG))),"均值保留2位"],
 ["高匹配渠道",('=COUNTIF(\'战略匹配标注\'!I4:I23,"高匹配")',STRAT_CNT["高匹配"]),"战略匹配标签"],
 ["负毛利渠道",("=SUM('指标口径还原'!AD4:AD23)",NEG_MARGIN_COUNT),"贡献毛利<0"],
 ["活跃否决事件",("=SUM('否决规则核查'!G4:G11)",ACTIVE_EVENTS),"事件台账状态=活跃"],
 ["已解除否决事件",('=COUNTIF(\'否决规则核查\'!D4:D11,"已解除")',INACTIVE_EVENTS),"状态排除样例"],
]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if j==2 and i in (23,24,25) else INT if j==2 else None)
autowidth(ws,[28,32,64]); wrap_all(ws,1)

# Metric restoration sheet
ws=wb.create_sheet("指标口径还原")
mh=["渠道ID","渠道名称","类目GMV_百万元","GMV规模分","类目增长率_%","增长还原分","毛利率_%","扣点率_%","物流补贴率_%","投放成本率_%","退货损失率_%","贡献毛利_百分点","贡献毛利分","结算账期_天","账期还原分","准时履约率_%","准时还原分","履约时长_天","时效还原分","认证完备率_%","认证还原分","未决限制事件","数据合规基础分","政策稳定基础分","风险控制分","API成熟度原始分","API还原分","数据延迟_小时","数据时效分","负毛利标记"]
ws.cell(1,1,f"{ENTITY} · 指标口径还原明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,4):
    vals=[m["id"],m["name"],float(m["gmv"]),
      (f'=ROUND(MIN(100,C{row}/2500*100),2)',float(m["gmv_score"])),
      float(m["growth"]),
      (f'=ROUND(MAX(0,MIN(100,E{row}/25*100)),2)',float(m["growth_score"])),
      float(m["gross_margin"]),float(m["commission"]),float(m["logistics_subsidy"]),float(m["media_cost"]),float(m["return_loss"]),
      (f'=ROUND(G{row}-H{row}-I{row}-J{row}-K{row},2)',float(m["margin_points"])),
      (f'=ROUND(MAX(0,MIN(100,L{row}/18*100)),2)',float(m["margin_score"])),
      int(m["settlement_days"]),
      (f'=ROUND(MAX(0,MIN(100,(90-N{row})/90*100)),2)',float(m["settlement_score"])),
      float(m["ontime_rate"]),
      (f'=ROUND(MIN(100,P{row}/98*100),2)',float(m["ontime_score"])),
      int(m["fulfill_days"]),
      (f'=ROUND(MAX(0,MIN(100,(14-R{row})/14*100)),2)',float(m["fulfill_score"])),
      float(m["cert_complete"]),
      (f'=ROUND(MIN(100,T{row}),2)',float(m["cert_score"])),
      m["restriction_count"],int(m["data_compliance"]),int(m["policy_stability"]),
      (f'=ROUND(MAX(0,(W{row}+X{row})/2-V{row}*20),2)',float(m["risk_control_score"])),
      int(m["api_maturity"]),
      (f'=ROUND(MAX(0,MIN(100,Z{row})),2)',float(m["api_score"])),
      int(m["data_delay"]),
      (f'=ROUND(MAX(0,MIN(100,(72-AB{row})/72*100)),2)',float(m["timeliness_score"])),
      (f'=IF(L{row}<0,1,0)',1 if m["margin_points"] < 0 else 0)]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:INT,15:NUM2,16:NUM2,17:NUM2,18:INT,19:NUM2,20:NUM2,21:NUM2,22:INT,23:INT,24:INT,25:NUM2,26:INT,27:NUM2,28:INT,29:NUM2,30:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,25,1,"合计",bold=True)
put(ws,25,12,("=SUM(L4:L23)",float(sum((m["margin_points"] for m in MVALUES),D(0)))),fmt=NUM2,bold=True)
put(ws,25,30,("=SUM(AD4:AD23)",NEG_MARGIN_COUNT),fmt=INT,bold=True)
put(ws,27,1,"口径备注",bold=True); put(ws,27,2,"比率原始值按百分点记录；所有还原分先封顶/封底再按ROUND_HALF_UP保留2位小数。")
autowidth(ws,[12,22,16,14,14,14,12,12,14,14,14,16,14,14,14,16,14,14,14,16,14,14,16,16,14,16,14,14,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Strategic fit sheet
ws=wb.create_sheet("战略匹配标注")
sh=["渠道ID","渠道名称","目标市场","战略市场命中","核心人群契合分","品类组合契合分","市场基础分","战略匹配分","战略匹配标签","匹配说明"]
ws.cell(1,1,f"{ENTITY} · 战略匹配标注").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,4):
    vals=[m["id"],m["name"],m["market"],m["strategic_hit"],int(m["segment_fit"]),int(m["assortment_fit"]),
      (f'=IF(D{row}="是",100,35)',float(m["market_base"])),
      (f'=ROUND(G{row}*0.4+E{row}*0.35+F{row}*0.25,2)',float(m["strategic_score"])),
      (f'=IF(H{row}>=85,"高匹配",IF(H{row}>=70,"中高匹配",IF(H{row}>=55,"中匹配","低匹配")))',m["strategic_tag"]),
      (f'=IF(AND(D{row}="是",H{row}>=85),"核心市场且人群/品类双高",IF(D{row}="是","核心市场，需补强人群或品类适配",IF(H{row}>=55,"非核心市场，机会型储备","非核心市场且适配不足")))',m["strategic_note"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (5,6) else NUM2 if j in (7,8) else None)
put(ws,26,1,"战略匹配分布",bold=True); ws.merge_cells("A26:E26")
for j,h in enumerate(["标签","数量","占比","渠道ID","说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
STRAT_ORDER=["高匹配","中高匹配","中匹配","低匹配"]
strat_ids={s:"、".join(m["id"] for m in MVALUES if m["strategic_tag"]==s) for s in STRAT_ORDER}
for row,tag in enumerate(STRAT_ORDER,28):
    vals=[tag,(f'=COUNTIF($I$4:$I$23,A{row})',STRAT_CNT[tag]),(f'=B{row}/20',STRAT_CNT[tag]/20),strat_ids[tag],"互斥标签"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B28:B31)",20),fmt=INT,bold=True); put(ws,32,3,("=SUM(C28:C31)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,14,14,16,16,14,14,14,54]); wrap_all(ws,1); ws.freeze_panes="A4"

# Veto verification sheet
ws=wb.create_sheet("否决规则核查")
eh=["事件ID","渠道ID","否决类型","状态","触发日期","证据摘要","活跃标记"]
ws.cell(1,1,f"{ENTITY} · 否决事件与规则核查").font=TF; ws.merge_cells("A1:M1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,v in enumerate(VETO_ROWS,4):
    active=1 if v[3]=="活跃" else 0
    vals=[v[0],v[1],v[2],v[3],dt(v[4]),v[5],(f'=IF(D{row}="活跃",1,0)',active)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==5 else INT if j==7 else None)
put(ws,13,1,"按渠道汇总",bold=True); ws.merge_cells("A13:M13")
vh=["渠道ID","资质准入缺失","合规高风险","负贡献毛利","排他冲突","否决命中合计","受影响标记","处置口径","资质影响标记","合规影响标记","负毛利影响标记","排他影响标记","任一否决渠道"]
for j,h in enumerate(vh,1): put(ws,14,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    row=idx+15
    vals=[m["id"]]
    for typ in VETO_TYPES:
        vals.append((f'=COUNTIFS($B$4:$B$11,A{row},$C$4:$C$11,"{typ}",$G$4:$G$11,1)',m["veto_counts"][typ]))
    vals += [
      (f'=SUM(B{row}:E{row})',m["veto_hits"]),
      (f'=IF(F{row}>0,1,0)',1 if m["veto_hits"]>0 else 0),
      (f'=IF(F{row}>0,"否决优先，暂停排序","无活跃否决")',"否决优先，暂停排序" if m["veto_hits"]>0 else "无活跃否决"),
      (f'=IF(B{row}>0,1,0)',1 if m["veto_counts"]["资质准入缺失"]>0 else 0),
      (f'=IF(C{row}>0,1,0)',1 if m["veto_counts"]["合规高风险"]>0 else 0),
      (f'=IF(D{row}>0,1,0)',1 if m["veto_counts"]["负贡献毛利"]>0 else 0),
      (f'=IF(E{row}>0,1,0)',1 if m["veto_counts"]["排他冲突"]>0 else 0),
      (f'=IF(F{row}>0,1,0)',1 if m["veto_hits"]>0 else 0)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (2,3,4,5,6,7,9,10,11,12,13) else None)
put(ws,37,1,"否决类型汇总",bold=True); ws.merge_cells("A37:D37")
for j,h in enumerate(["否决类型","活跃命中次数","受影响渠道数","受影响占比"],1): put(ws,38,j,h,bold=True,fill=HDR)
type_col={"资质准入缺失":("B","I"),"合规高风险":("C","J"),"负贡献毛利":("D","K"),"排他冲突":("E","L")}
for row,typ in enumerate(VETO_TYPES,39):
    ccol,fcol=type_col[typ]
    vals=[typ,(f'=SUM({ccol}15:{ccol}34)',TYPE_HITS[typ]),(f'=SUM({fcol}15:{fcol}34)',TYPE_AFFECTED[typ]),(f'=C{row}/20',TYPE_AFFECTED[typ]/20)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,43,1,"合计",bold=True); put(ws,43,2,("=SUM(B39:B42)",VETO_HIT_TOTAL),fmt=INT,bold=True); put(ws,43,3,("=SUM(M15:M34)",VETO_AFFECTED),fmt=INT,bold=True); put(ws,43,4,("=C43/20",VETO_AFFECTED/20),fmt=PCT6,bold=True)
put(ws,45,1,"事件闭合",bold=True); put(ws,45,2,("=SUM(F15:F34)",VETO_HIT_TOTAL),fmt=INT); put(ws,45,3,("=SUM(G4:G11)",ACTIVE_EVENTS),fmt=INT); put(ws,45,4,("=ROUND(B45-C45,2)",0),fmt=INT); put(ws,45,5,(f'=IF(ABS(D45)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,12,18,12,14,76,12,12,24,14,14,16,14]); wrap_all(ws,1)

# Five-dimension scoring sheet
ws=wb.create_sheet("五维评分明细")
dh=["渠道ID","渠道名称","D1市场需求","D2盈利质量","D3履约可行","D4合规稳健","D5数据协同","五维加权总分","贡献毛利_百分点","否决命中数","战略匹配分","排序指数","可排序标记","优先顺序","最终优先级"]
ws.cell(1,1,f"{ENTITY} · 五维加权评分明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,4):
    vals=[m["id"],m["name"],
      (f"=ROUND(('指标口径还原'!D{row}+'指标口径还原'!F{row})/2,2)",float(m["d1"])),
      (f"=ROUND(('指标口径还原'!M{row}+'指标口径还原'!O{row})/2,2)",float(m["d2"])),
      (f"=ROUND(('指标口径还原'!Q{row}+'指标口径还原'!S{row})/2,2)",float(m["d3"])),
      (f"=ROUND(('指标口径还原'!U{row}+'指标口径还原'!Y{row})/2,2)",float(m["d4"])),
      (f"=ROUND(('指标口径还原'!AA{row}+'指标口径还原'!AC{row})/2,2)",float(m["d5"])),
      (f"=ROUND(C{row}*'评估结论总览'!$B$6+D{row}*'评估结论总览'!$B$7+E{row}*'评估结论总览'!$B$8+F{row}*'评估结论总览'!$B$9+G{row}*'评估结论总览'!$B$10,2)",float(m["weighted"])),
      (f"='指标口径还原'!L{row}",float(m["margin_points"])),
      (f"=COUNTIFS('否决规则核查'!$B$4:$B$11,A{row},'否决规则核查'!$G$4:$G$11,1)",m["veto_hits"]),
      (f"='战略匹配标注'!H{row}",float(m["strategic_score"])),
      (f"=IF(J{row}=0,H{row}+K{row}/1000000+D{row}/100000000,-1)",float(m["rank_index"])),
      (f'=IF(J{row}=0,1,0)',m["rankable"]),
      (f'=IF(J{row}=0,RANK(L{row},$L$4:$L$23,0),0)',m["priority_rank"]),
      (f'=IF(J{row}>0,"否决暂缓",IF(N{row}<=5,"P0优先洽谈",IF(N{row}<=10,"P1备选谈判","P2观察补证")))',m["priority"])]
    fmts={3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:INT,11:NUM2,12:SCORE6,13:INT,14:INT}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
autowidth(ws,[12,22,14,14,14,14,14,14,16,12,14,16,12,12,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Priority queue sheet
ws=wb.create_sheet("优先级排序")
qh=["优先顺序","渠道ID","渠道名称","五维加权总分","战略匹配分","战略标签","否决命中","排序指数","最终优先级","建议动作","主责岗位","SLA天数","处理截止日","排序/否决说明"]
ws.cell(1,1,f"{ENTITY} · 候选渠道优先级排序").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
source_row={m["id"]:idx+4 for idx,m in enumerate(MVALUES)}
for out_idx,m in enumerate(QUEUE):
    row=out_idx+4; src=source_row[m["id"]]
    vals=[
      (f"=IF('五维评分明细'!N{src}=0,\"—\",'五维评分明细'!N{src})","—" if m["priority_rank"]==0 else m["priority_rank"]),
      (f"='五维评分明细'!A{src}",m["id"]),
      (f"='五维评分明细'!B{src}",m["name"]),
      (f"='五维评分明细'!H{src}",float(m["weighted"])),
      (f"='战略匹配标注'!H{src}",float(m["strategic_score"])),
      (f"='战略匹配标注'!I{src}",m["strategic_tag"]),
      (f"='五维评分明细'!J{src}",m["veto_hits"]),
      (f"='五维评分明细'!L{src}",float(m["rank_index"])),
      (f"='五维评分明细'!O{src}",m["priority"]),
      (f'=IF(I{row}="P0优先洽谈","{ACTION["P0优先洽谈"]}",IF(I{row}="P1备选谈判","{ACTION["P1备选谈判"]}",IF(I{row}="P2观察补证","{ACTION["P2观察补证"]}","{ACTION["否决暂缓"]}")))',m["action"]),
      (f'=IF(I{row}="P0优先洽谈","{OWNER["P0优先洽谈"]}",IF(I{row}="P1备选谈判","{OWNER["P1备选谈判"]}",IF(I{row}="P2观察补证","{OWNER["P2观察补证"]}","{OWNER["否决暂缓"]}")))',m["owner"]),
      (f'=IF(I{row}="P0优先洽谈",30,IF(I{row}="P1备选谈判",45,IF(I{row}="P2观察补证",90,14)))',m["sla_days"]),
      (f"='评估结论总览'!$B$3+L{row}",float(to_excel(m["due_date"]))),
      (f'=IF(G{row}>0,"否决覆盖：解除后按同一口径复评",IF(COUNTIF(\'五维评分明细\'!$H$4:$H$23,D{row})>1,"同分按战略匹配分、盈利质量分依次决胜","常规排序"))',m["rank_note"])]
    fmts={4:NUM2,5:NUM2,7:INT,8:SCORE6,12:INT,13:"yyyy-mm-dd"}
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=fmts.get(j))
put(ws,26,1,"优先级分布",bold=True); ws.merge_cells("A26:E26")
for j,h in enumerate(["最终优先级","数量","占比","渠道ID","闭合说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
priority_ids={s:"、".join(m["id"] for m in MVALUES if m["priority"]==s) for s in PRIORITY_ORDER}
for row,s in enumerate(PRIORITY_ORDER,28):
    vals=[s,(f'=COUNTIF($I$4:$I$23,A{row})',CNT[s]),(f'=B{row}/20',CNT[s]/20),priority_ids[s],"互斥分类；否决优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B28:B31)",20),fmt=INT,bold=True); put(ws,32,3,("=SUM(C28:C31)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,12,22,14,14,14,12,16,16,64,18,12,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# Closure and statistics sheet
ws=wb.create_sheet("统计闭合校验")
ws.cell(1,1,f"{ENTITY} · 计数、金额与公式闭合校验").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
rank_exists_formula="+".join([f'COUNTIF(\'五维评分明细\'!$N$4:$N$23,{i})' for i in range(1,RANKABLE+1)])
checks=[
 ("候选渠道覆盖","=COUNTA('五维评分明细'!A4:A23)",20,"=20",20,"20个候选渠道全覆盖"),
 ("优先级互斥闭合",'=COUNTIF(\'五维评分明细\'!O4:O23,"P0优先洽谈")+COUNTIF(\'五维评分明细\'!O4:O23,"P1备选谈判")+COUNTIF(\'五维评分明细\'!O4:O23,"P2观察补证")+COUNTIF(\'五维评分明细\'!O4:O23,"否决暂缓")',20,"=COUNTA('五维评分明细'!A4:A23)",20,"P0/P1/P2/否决合计=20"),
 ("可排序池闭合",'=COUNTIF(\'五维评分明细\'!O4:O23,"P0优先洽谈")+COUNTIF(\'五维评分明细\'!O4:O23,"P1备选谈判")+COUNTIF(\'五维评分明细\'!O4:O23,"P2观察补证")',RANKABLE,"=SUM('五维评分明细'!M4:M23)",RANKABLE,"P0+P1+P2=无否决渠道"),
 ("否决影响闭合",'=COUNTIF(\'五维评分明细\'!O4:O23,"否决暂缓")',CNT["否决暂缓"],"=SUM('否决规则核查'!M15:M34)",VETO_AFFECTED,"最终否决=受影响渠道"),
 ("维度评定闭合","=COUNTA('五维评分明细'!C4:C23,'五维评分明细'!D4:D23,'五维评分明细'!E4:E23,'五维评分明细'!F4:F23,'五维评分明细'!G4:G23)",DIM_EVAL_COUNT,"=20*5",DIM_EVAL_COUNT,"20渠道×5维"),
 ("还原指标闭合","=COUNTA('指标口径还原'!D4:D23,'指标口径还原'!F4:F23,'指标口径还原'!M4:M23,'指标口径还原'!O4:O23,'指标口径还原'!Q4:Q23,'指标口径还原'!S4:S23,'指标口径还原'!U4:U23,'指标口径还原'!Y4:Y23,'指标口径还原'!AA4:AA23,'指标口径还原'!AC4:AC23)",RESTORED_COUNT,"=20*10",RESTORED_COUNT,"20渠道×10个还原指标"),
 ("权重闭合","=SUM('评估结论总览'!B6:B10)",1.0,"=1",1.0,"五维权重合计=100%"),
 ("否决事件状态闭合","=SUM('否决规则核查'!G4:G11)+COUNTIF('否决规则核查'!D4:D11,\"已解除\")",len(VETO_ROWS),"=COUNTA('否决规则核查'!A4:A11)",len(VETO_ROWS),"活跃+已解除=事件行数"),
 ("否决命中复算","=SUM('否决规则核查'!F15:F34)",VETO_HIT_TOTAL,"=SUM('否决规则核查'!G4:G11)",ACTIVE_EVENTS,"COUNTIFS按渠道归集=活跃事件数"),
 ("负毛利一致性","=SUM('指标口径还原'!AD4:AD23)",NEG_MARGIN_COUNT,"=SUM('否决规则核查'!D15:D34)",TYPE_HITS["负贡献毛利"],"负毛利标记=负贡献毛利否决"),
 ("战略标签闭合",'=COUNTIF(\'战略匹配标注\'!I4:I23,"高匹配")+COUNTIF(\'战略匹配标注\'!I4:I23,"中高匹配")+COUNTIF(\'战略匹配标注\'!I4:I23,"中匹配")+COUNTIF(\'战略匹配标注\'!I4:I23,"低匹配")',20,"=20",20,"四类战略标签互斥"),
 ("优先顺序连续",f"={rank_exists_formula}",RANKABLE,"=SUM('五维评分明细'!M4:M23)",RANKABLE,"1~15名每个位次恰出现1次"),
 ("GMV市场拆分","=SUMIF('战略匹配标注'!D4:D23,\"是\",'指标口径还原'!C4:C23)+SUMIF('战略匹配标注'!D4:D23,\"否\",'指标口径还原'!C4:C23)",float(GMV_TOTAL),"=SUM('指标口径还原'!C4:C23)",float(GMV_TOTAL),"核心市场+非核心市场=GMV总额"),
 ("同分判例",f"=COUNTIF('五维评分明细'!H4:H23,{float(TIE_SCORE)})",len(TIE_IDS),f"={len(TIE_IDS)}",len(TIE_IDS),"C-13与C-14加权总分相同，排序由战略匹配分决胜"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
stat_start=4+len(checks)+2
put(ws,stat_start,1,"描述统计",bold=True); ws.merge_cells(start_row=stat_start,start_column=1,end_row=stat_start,end_column=6)
for j,h in enumerate(["指标","数值","格式/口径"],1): put(ws,stat_start+1,j,h,bold=True,fill=HDR)
stat_rows=[
 ("加权总分均值",("=ROUND(AVERAGE('五维评分明细'!H4:H23),2)",float(q2(WEIGHTED_AVG))),NUM2,"20个渠道，2位小数"),
 ("加权总分样本标准差",("=_xlfn.STDEV.S('五维评分明细'!H4:H23)",WEIGHTED_STDEV),SCORE6,"STDEV.S，6位小数"),
 ("D1市场需求均值",("=ROUND(AVERAGE('五维评分明细'!C4:C23),2)",float(DIM_AVG2["D1"])),NUM2,"维度均值"),
 ("D2盈利质量均值",("=ROUND(AVERAGE('五维评分明细'!D4:D23),2)",float(DIM_AVG2["D2"])),NUM2,"维度均值"),
 ("D3履约可行均值",("=ROUND(AVERAGE('五维评分明细'!E4:E23),2)",float(DIM_AVG2["D3"])),NUM2,"维度均值"),
 ("D4合规稳健均值",("=ROUND(AVERAGE('五维评分明细'!F4:F23),2)",float(DIM_AVG2["D4"])),NUM2,"维度均值"),
 ("D5数据协同均值",("=ROUND(AVERAGE('五维评分明细'!G4:G23),2)",float(DIM_AVG2["D5"])),NUM2,"维度均值"),
]
for row,(name,formula_val,fmt,note) in enumerate(stat_rows,stat_start+2):
    put(ws,row,1,name); put(ws,row,2,formula_val,fmt=fmt); put(ws,row,3,note)
autowidth(ws,[30,24,24,14,14,88]); wrap_all(ws,1)

# Audit notes and source snapshots
ws=wb.create_sheet("评估说明")
ws.cell(1,1,f"{ENTITY} · 评估说明与源数据快照").font=TF; ws.merge_cells("A1:Z1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("评估边界","本题只评估候选渠道合作条件和优先级，不提交审批、不谈判合同、不测算完整盈利模型"),
 ("数据窗口",f"{DATA_START.isoformat()}至{DATA_END.isoformat()}；评估基准日为{ASOF.isoformat()}"),
 ("还原口径","比率按百分点记录；10个还原指标先统一单位、封顶/封底，再用Decimal+ROUND_HALF_UP保留2位"),
 ("五维权重","D1 25%、D2 25%、D3 20%、D4 15%、D5 15%；权重合计100%"),
 ("否决规则","资质准入缺失、合规高风险、负贡献毛利、排他冲突任一活跃事件命中即否决暂缓"),
 ["排序规则","五维加权总分降序；同分依次比较战略匹配分和盈利质量分；否决渠道不进入位次"],
 ("优先级","P0第1~5名、P1第6~10名、P2第11名及以后；否决暂缓单列"),
 ("统计精度","百分比格式0.000000%；所有计数、GMV拆分和事件归集勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"候选渠道主数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:J15")
snap_headers=["渠道ID","渠道名称","渠道类型","目标市场","进入模式","战略市场命中","人群契合","品类契合","资质状态","排他冲突"]
for j,h in enumerate(snap_headers,1): put(ws,16,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,17):
    vals=[m["id"],m["name"],m["channel_type"],m["market"],m["entry_mode"],m["strategic_hit"],int(m["segment_fit"]),int(m["assortment_fit"]),m["qualification"],m["exclusive_conflict"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (7,8) else None)
ws.cell(39,1,"原始指标快照（附件03/04关键列只读镜像）").font=TF; ws.merge_cells("A39:R39")
raw_headers=["渠道ID","GMV百万元","增长率%","毛利率%","扣点%","物流补贴%","投放%","退货损失%","账期天","准时率%","履约天","认证%","限制事件","数据合规","政策稳定","API","延迟小时","贡献毛利百分点"]
for j,h in enumerate(raw_headers,1): put(ws,40,j,h,bold=True,fill=HDR)
for row,m in enumerate(MVALUES,41):
    vals=[m["id"],float(m["gmv"]),float(m["growth"]),float(m["gross_margin"]),float(m["commission"]),float(m["logistics_subsidy"]),float(m["media_cost"]),float(m["return_loss"]),int(m["settlement_days"]),float(m["ontime_rate"]),int(m["fulfill_days"]),float(m["cert_complete"]),m["restriction_count"],int(m["data_compliance"]),int(m["policy_stability"]),int(m["api_maturity"]),int(m["data_delay"]),float(m["margin_points"])]
    fmts={2:NUM2,3:NUM2,4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:INT,10:NUM2,11:INT,12:NUM2,13:INT,14:INT,15:INT,16:INT,17:INT,18:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(63,1,"否决事件快照（附件05只读镜像）").font=TF; ws.merge_cells("A63:F63")
for j,h in enumerate(["事件ID","渠道ID","否决类型","状态","触发日期","证据摘要"],1): put(ws,64,j,h,bold=True,fill=HDR)
for row,v in enumerate(VETO_ROWS,65):
    vals=[v[0],v[1],v[2],v[3],dt(v[4]),v[5]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd" if j==5 else None)
autowidth(ws,[24,28,18,16,18,16,14,14,14,14,14,14,14,14,14,14,14,18]); wrap_all(ws,1)

# Save and independent readback validation.
name="候选渠道合作条件评估报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final priorities from read-back evidence fields.
detail=wv["五维评分明细"]
for idx,m in enumerate(MVALUES,4):
    hits=detail.cell(idx,10).value
    rank=detail.cell(idx,14).value
    expected="否决暂缓" if hits>0 else "P0优先洽谈" if rank<=5 else "P1备选谈判" if rank<=10 else "P2观察补证"
    assert expected == detail.cell(idx,15).value,(idx,expected,detail.cell(idx,15).value)
assert sum(wv["优先级排序"].cell(r,2).value for r in range(28,32)) == 20
assert all(wv["统计闭合校验"].cell(r,4).value == 0 for r in range(4,4+len(checks)))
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
ids_text={s:"、".join(m["id"] for m in MVALUES if m["priority"]==s) for s in PRIORITY_ORDER}
ranked_ids={s:"、".join(m["id"] for m in sorted((x for x in MVALUES if x["priority"]==s),key=lambda x:x["priority_rank"])) for s in PRIORITY_ORDER[:3]}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(MVALUES))) for s in PRIORITY_ORDER}
STRAT_PCT={s:pct6(D(STRAT_CNT[s])/D(len(MVALUES))) for s in STRAT_ORDER}
TODAY=date.today().isoformat()
P0_LIST="、".join(f"{m['id']}({m['weighted']:.2f}分)" for m in sorted((x for x in MVALUES if x["priority"]=="P0优先洽谈"),key=lambda x:x["priority_rank"]))
P1_LIST="、".join(f"{m['id']}({m['weighted']:.2f}分)" for m in sorted((x for x in MVALUES if x["priority"]=="P1备选谈判"),key=lambda x:x["priority_rank"]))
P2_LIST="、".join(f"{m['id']}({m['weighted']:.2f}分)" for m in sorted((x for x in MVALUES if x["priority"]=="P2观察补证"),key=lambda x:x["priority_rank"]))
VETO_LIST="、".join(f"{m['id']}({m['veto_hits']}次)" for m in sorted((x for x in MVALUES if x["priority"]=="否决暂缓"),key=lambda x:x["weighted"],reverse=True))

stats_core={
 "channel_total":len(MVALUES),"dimension_count":len(DIMENSIONS),"dimension_evaluations":DIM_EVAL_COUNT,"restored_metric_count":RESTORED_COUNT,
 "priority_counts":{s:CNT[s] for s in PRIORITY_ORDER},"priority_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in PRIORITY_ORDER},
 "priority_pct6":RESULT_PCT,"rankable_channels":RANKABLE,"veto_hit_total":VETO_HIT_TOTAL,"veto_affected_channels":VETO_AFFECTED,
 "veto_event_total":len(VETO_ROWS),"veto_active_events":ACTIVE_EVENTS,"veto_inactive_events":INACTIVE_EVENTS,
 "veto_type_hits":TYPE_HITS,"veto_type_affected":TYPE_AFFECTED,
 "strategic_counts":{s:STRAT_CNT[s] for s in STRAT_ORDER},"strategic_pct6":STRAT_PCT,"strategic_ids":{s:strat_ids[s].split("、") if strat_ids[s] else [] for s in STRAT_ORDER},
 "weighted_avg":float(WEIGHTED_AVG),"weighted_avg_2dp":float(q2(WEIGHTED_AVG)),"weighted_min":float(min(WEIGHTED_VALUES)),"weighted_max":float(max(WEIGHTED_VALUES)),"weighted_stdev_s":WEIGHTED_STDEV,
 "dimension_avg":{k:float(v) for k,v in DIM_AVG.items()},"dimension_avg_2dp":{k:float(v) for k,v in DIM_AVG2.items()},
 "gmv_total_million":float(GMV_TOTAL),"gmv_core_million":float(GMV_CORE),"gmv_noncore_million":float(GMV_NONCORE),
 "negative_margin_channels":NEG_MARGIN_COUNT,"tie_score":float(TIE_SCORE),"tie_ids":TIE_IDS,
}

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。"
roles="渠道战略专员、海外运营经理、渠道拓展经理、商业分析专员、增长策略经理、渠道运营负责人"
ability_options="渠道指标提取与口径还原 ||| 五维加权评分计算 ||| 否决规则核查 ||| 战略匹配度标注 ||| 评估报告输出 [5/5]"

prompt=f"""你是{ENTITY}渠道战略专员。2026-11-30为候选渠道池评估基准日，数据窗口为2026-08-01至2026-10-31。请对20个候选渠道执行合作条件评估，输出《候选渠道合作条件评估报告.xlsx》，供2027年渠道进入谈判顺序、补证排期和否决复核使用。

现提供：附件01评估任务书与指标口径；附件02候选渠道主数据（20个渠道，含市场、进入模式、战略输入、资质状态与排他冲突）；附件03需求盈利原始指标（GMV、增长率、毛利率、扣点、物流补贴、投放成本、退货损失、账期）；附件04履约合规协同指标（准时率、履约时长、认证、限制事件、数据合规、政策稳定、API与数据延迟）；附件05否决事件与优先级规则。

请完成：①按附件01口径还原10类指标：GMV规模、增长、贡献毛利、账期、准时履约、履约时效、认证、风险控制、API、数据时效；比率原始值均按百分点处理，贡献毛利=毛利率-扣点-物流补贴-投放成本-退货损失；②计算五维得分并按D1 25%、D2 25%、D3 20%、D4 15%、D5 15%加权，所有还原分和维度分按Decimal+ROUND_HALF_UP保留2位；③核查资质准入缺失、合规高风险、负贡献毛利、排他冲突四类否决，活跃事件任一命中即否决暂缓，已解除事件不得计入；④按市场基础分×40%+人群契合×35%+品类契合×25%计算战略匹配分，并标注高/中高/中/低匹配；⑤仅对无活跃否决渠道排序，五维加权总分降序，同分依次比较战略匹配分和盈利质量分，第1~5名为P0优先洽谈、第6~10名为P1备选谈判、其余为P2观察补证；⑥输出逐渠道评分、否决覆盖、战略标签、优先顺序、建议动作、主责岗位、SLA与处理截止日，并完成计数、GMV市场拆分、事件归集和优先级分布勾稽。

注意：本题只做候选渠道合作条件评估与排序，不提交合作审批，不谈判合同，也不测算完整盈利模型。所有数字须可由附件01~05独立复算；百分比保留6位小数；20渠道×5维=100项维度评定、20渠道×10个还原指标=200项还原值必须闭合。"""

golden=f"""《候选渠道合作条件评估报告》目标结论
（{ENTITY} · 候选渠道池 · 评估基准日2026-11-30）

一、总体结论
20个候选渠道完成10类指标口径还原、5维加权评分、否决核查、战略匹配标注和优先级排序。维度评定100项、还原指标200项全部闭合。最终P0优先洽谈{CNT["P0优先洽谈"]}个、P1备选谈判{CNT["P1备选谈判"]}个、P2观察补证{CNT["P2观察补证"]}个、否决暂缓{CNT["否决暂缓"]}个，占比分别为{RESULT_PCT["P0优先洽谈"]}/{RESULT_PCT["P1备选谈判"]}/{RESULT_PCT["P2观察补证"]}/{RESULT_PCT["否决暂缓"]}，合计20个。

二、指标口径还原与五维评分
类目GMV总额为{GMV_TOTAL:.2f}百万元，其中核心市场{GMV_CORE:.2f}百万元、非核心市场{GMV_NONCORE:.2f}百万元，拆分勾稽差为0。20个渠道的五维加权总分最高{max(WEIGHTED_VALUES):.2f}分、最低{min(WEIGHTED_VALUES):.2f}分、均值{q2(WEIGHTED_AVG):.2f}分，样本标准差{WEIGHTED_STDEV:.6f}分。五维均值为市场需求{DIM_AVG2["D1"]:.2f}、盈利质量{DIM_AVG2["D2"]:.2f}、履约可行{DIM_AVG2["D3"]:.2f}、合规稳健{DIM_AVG2["D4"]:.2f}、数据协同{DIM_AVG2["D5"]:.2f}。

三、否决规则核查
事件台账共{len(VETO_ROWS)}条，其中活跃{ACTIVE_EVENTS}条、已解除{INACTIVE_EVENTS}条；活跃否决命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}个渠道。四类命中为资质准入缺失{TYPE_HITS["资质准入缺失"]}次、合规高风险{TYPE_HITS["合规高风险"]}次、负贡献毛利{TYPE_HITS["负贡献毛利"]}次、排他冲突{TYPE_HITS["排他冲突"]}次。受影响渠道为{VETO_LIST}；C-16同时命中资质、合规和负毛利三项，C-18的已解除排他事件不得计入。

四、战略匹配标注
战略匹配分布为高匹配{STRAT_CNT["高匹配"]}个、中高匹配{STRAT_CNT["中高匹配"]}个、中匹配{STRAT_CNT["中匹配"]}个、低匹配{STRAT_CNT["低匹配"]}个，占比为{STRAT_PCT["高匹配"]}/{STRAT_PCT["中高匹配"]}/{STRAT_PCT["中匹配"]}/{STRAT_PCT["低匹配"]}。C-13与C-14五维加权总分均为{TIE_SCORE:.2f}分；C-14战略匹配分80.00高于C-13的58.70，因此C-14排第8、C-13排第9。

五、优先级排序
P0优先洽谈：{P0_LIST}。P1备选谈判：{P1_LIST}。P2观察补证：{P2_LIST}。否决暂缓：{VETO_LIST}。P0/P1/P2合计{RANKABLE}个，等于无活跃否决渠道数；否决渠道不占用排序位次，解除后须按同一口径复评。

六、交付要求
交付物须保留指标原始值、还原公式、五维分、加权总分、排序指数、否决事件COUNTIFS归集、战略标签、优先顺序、建议动作、主责岗位、SLA和处理截止日。校验表须闭合20个渠道、100项维度评定、200项还原指标、8条事件、7次活跃命中、GMV总额{GMV_TOTAL:.2f}百万元和四类优先级20个渠道，所有勾稽差为0.00。"""

steps=[
 "锁定口径：以2026-11-30为评估基准日、2026-08-01至2026-10-31为数据窗口；五维权重、否决类型、排序规则和SLA以附件01/05为准。",
 "还原指标：把百分点、百万元、天数和小时数统一到0~100分口径，先计算贡献毛利等中间值，再逐项封顶/封底并按ROUND_HALF_UP保留2位。",
 "计算五维：分别合成市场需求、盈利质量、履约可行、合规稳健、数据协同五维分，再按25%/25%/20%/15%/15%加权得到总分。",
 "执行否决核查：用COUNTIFS按渠道归集活跃否决事件，剔除已解除事件；任一活跃命中即否决暂缓，并保留事件类型和影响渠道。",
 "标注战略匹配：计算市场基础分、人群契合和品类组合的加权分，标注高/中高/中/低匹配，并把战略分用于同分决胜。",
 "排序并闭合：仅对无否决渠道按总分、战略分、盈利质量分排序，分派P0/P1/P2；复核20个渠道、100项维度、200项还原指标、否决事件、GMV拆分和优先级分布勾稽差均为0。",
]

P0_ID_ORDER="/".join(m["id"] for m in sorted((x for x in MVALUES if x["priority"]=="P0优先洽谈"),key=lambda x:x["priority_rank"]))
NEG_MARGIN_IDS="/".join(m["id"] for m in MVALUES if m["margin_points"] < 0)
VETO_ID_SLASH="/".join(m["id"] for m in MVALUES if m["priority"]=="否决暂缓")
rubrics=[
 ["指标口径还原完整且正确",f"20个渠道均须完成10类还原指标，共{RESTORED_COUNT}项；GMV、增长、贡献毛利、账期、履约、认证、风险、API和数据时效不得漏项","口径还原是五维评分前置条件，原始单位混入会直接污染加权结果","附件01指标还原口径、附件03/04原始台账、交付物指标口径还原",f"还原指标{RESTORED_COUNT}项；贡献毛利按百分点相减；所有还原分保留2位，容差±0.01","允许调整列顺序，但每个原始字段、公式口径和还原值必须可追溯","直接拿原始百分比分、GMV金额或天数加权，或把比率当小数/百分点混用——口径还原失败"],
 ["五维加权评分计算正确",f"D1~D5分别由两项还原分等权合成，再按25%/25%/20%/15%/15%加权；最高{max(WEIGHTED_VALUES):.2f}、最低{min(WEIGHTED_VALUES):.2f}、均值{q2(WEIGHTED_AVG):.2f}","五维结构体现需求、盈利、履约、合规和协同的取舍，不允许用单一总分替代","附件01五维权重、交付物五维评分明细/评估结论总览",f"维度评定{DIM_EVAL_COUNT}项；权重合计100.000000%；均值{q2(WEIGHTED_AVG):.2f}，容差±0.01","允许增加敏感性分析，但不得改变五项权重和先合成再加权的主口径","自行改权重、只用部分维度、把维度分简单平均或跳过2位舍入——评分错误"],
 ["贡献毛利与盈利质量还原正确",f"贡献毛利=毛利率-扣点-物流补贴-投放成本-退货损失；负毛利渠道{NEG_MARGIN_COUNT}个，为{NEG_MARGIN_IDS}；D2均值{DIM_AVG2['D2']:.2f}","盈利质量决定渠道合作条件的商业可持续性，负毛利还是硬否决触发事实","附件03需求盈利原始指标、交付物指标口径还原/否决规则核查",f"C-12贡献毛利{CHANNELS['C-12']['margin_points']:.2f}个百分点、C-16为{CHANNELS['C-16']['margin_points']:.2f}个百分点；负毛利标记{NEG_MARGIN_COUNT}个，容差±0.01","允许展示月度利润敏感性，但贡献毛利基线口径不得改变","漏扣投放、物流或退货损失，或将负毛利渠道仍视为正常盈利——盈利还原错误"],
 ["否决规则核查与状态排除正确",f"{len(VETO_ROWS)}条事件中{ACTIVE_EVENTS}条活跃、{INACTIVE_EVENTS}条已解除；活跃命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}个渠道；任一活跃事件即否决暂缓","否决是一票阻断机制，已解除事件和活跃事件必须分开，否则会误判可排序池","附件05否决事件台账、交付物否决规则核查/五维评分明细",f"资质{TYPE_HITS['资质准入缺失']}次、合规{TYPE_HITS['合规高风险']}次、负毛利{TYPE_HITS['负贡献毛利']}次、排他{TYPE_HITS['排他冲突']}次；COUNTIFS归集合计{VETO_HIT_TOTAL}，容差±0","允许增加证据强度分级，但活跃状态和四类类型不得合并或改名","把已解除的C-18事件计入、漏算C-16三次命中，或先排序后补一句否决——否决规则错误"],
 ["战略匹配标注正确",f"战略匹配分=市场基础分×40%+人群契合×35%+品类契合×25%；高/中高/中/低匹配为{STRAT_CNT['高匹配']}/{STRAT_CNT['中高匹配']}/{STRAT_CNT['中匹配']}/{STRAT_CNT['低匹配']}个","战略匹配是排序同分决胜和谈判资源配置依据，不能只写主观判断","附件02候选渠道主数据、交付物战略匹配标注",f"高匹配{STRAT_CNT['高匹配']}个占{STRAT_PCT['高匹配']}；低匹配{STRAT_CNT['低匹配']}个占{STRAT_PCT['低匹配']}；分类合计20，容差±0","允许补充市场进入理由，但40/35/25权重和四档阈值不得改变","只按是否核心市场二分、漏用人群/品类输入，或标签合计不等于20——战略标注错误"],
 ["优先级排序与同分决胜正确",f"无否决渠道{RANKABLE}个进入排序；P0/P1/P2各5个；C-13与C-14同为{TIE_SCORE:.2f}分，C-14因战略匹配分更高排第{CHANNELS['C-14']['priority_rank']}、C-13排第{CHANNELS['C-13']['priority_rank']}","优先级决定谈判顺序和资源投入，必须处理否决剔除、平分决胜和位次连续性","交付物五维评分明细/优先级排序",f"P0={P0_ID_ORDER}；1~{RANKABLE}每个位次恰1次，容差±0","允许按优先级分组展示，但物理顺序或清单必须能看出全局排序","把否决渠道放入位次、同分不解释、只列名单不给排序依据——优先级排序错误"],
 ["否决暂缓渠道处置正确",f"{VETO_ID_SLASH}共{CNT['否决暂缓']}个否决暂缓，不占排序位次；解除后须按同一口径复评","否决渠道可能具有高分或战略价值，必须保留覆盖说明而不是删除","附件05否决事件与优先级规则、交付物优先级排序",f"否决暂缓{CNT['否决暂缓']}个占{RESULT_PCT['否决暂缓']}；受影响渠道与最终否决数差=0","允许按否决类型排序，但所有命中次数和解除复评动作必须列明","把高分否决渠道直接删除、或把否决暂缓混入P2观察池——处置错误"],
 ["计数、金额与统计闭合正确",f"20渠道、{DIM_EVAL_COUNT}项维度评定、{RESTORED_COUNT}项还原指标、{len(VETO_ROWS)}条事件、{ACTIVE_EVENTS}次活跃命中、GMV总额{GMV_TOTAL:.2f}百万元、四类优先级20个渠道全部闭合","评估报告要进入渠道决策链路，计数和金额拆分必须可审计、可复算","附件05统计闭合口径、交付物统计闭合校验",f"核心市场GMV+非核心市场GMV={GMV_TOTAL:.2f}百万元；所有勾稽差=0.00","允许增加更多校验项，但不得改变分母、互斥分类和百分比6位精度","类别重叠、事件计数跨表不一致、GMV拆分无法闭合或百分比只保留2位——统计错误"],
 ["交付物证据链与公式可追溯","交付物须含8个工作表，保留原始值、还原公式、五维分、否决COUNTIFS、战略标注、优先级、闭合校验和说明快照","渠道评估需要复核链条，只有结论没有中间证据无法支持谈判和复评","deliverables/候选渠道合作条件评估报告.xlsx","真实公式和OOXML缓存一一对应；公式回读零误差；缓存数=公式数","允许调整样式和列宽，但关键工作表、公式和源数据快照不得删除","只粘贴数值、删公式、缺少源快照或公式缓存缺失导致无法复算——交付失败"],
 ["渠道组合治理洞察与谈判建议（加分项）","提出至少1条基于实算结果的组合建议，如P0五渠道先谈、C-14利用战略优势优先补证、C-07/C-04高分否决解除后复评，或对低匹配P2渠道控制投入","加分项考察把评分底稿转化为渠道组合管理和谈判排序决策的能力","交付物评估结论总览、优先级排序、否决规则核查","建议必须引用具体渠道、分值、位次、否决次数或GMV，不得为空泛表述","允许其他等价洞察，如按核心市场GMV配置资源或复盘负毛利否决","只复述排名、无数据支撑，或建议绕过否决直接谈判——不构成加分"],
]

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"评估渠道合作条件","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年渠道战略、海外渠道评估与商业分析经验，主导过母婴品牌多渠道进入评估和候选池优先级排序；熟悉指标口径还原、五维加权评分、硬性否决规则、战略匹配标注、COUNTIFS事件归集、同分决胜和渠道谈判排期；能够把多源渠道台账转化为可审计、可复算、可执行的合作条件评估报告。",
 "prompt":prompt,
 "attach_list":"附件01_评估任务书与指标口径.xlsx；附件02_候选渠道主数据.xlsx；附件03_需求盈利原始指标.xlsx；附件04_履约合规协同指标.xlsx；附件05_否决事件与优先级规则.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为候选渠道评估不是单表打分。附件01固化五维权重、指标还原公式、否决优先和排序规则；附件02提供20个渠道的市场、进入模式、战略输入、资质状态和排他冲突；附件03提供需求与盈利原始指标；附件04提供履约、合规和数据协同原始指标；附件05提供否决事件、优先级矩阵和统计闭合口径。缺任一附件，指标还原、加权评分、否决归集、战略标注或优先级排序均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"候选渠道合作条件评估报告.xlsx（deliverables/，8个工作表：评估结论总览/指标口径还原/战略匹配标注/否决规则核查/五维评分明细/优先级排序/统计闭合校验/评估说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出基准日、权重、结论与关键统计；指标口径还原保留20个渠道10类还原指标；战略匹配标注保留市场、人群、品类输入和四档标签；否决表用COUNTIFS归集活跃事件并排除已解除事件；五维表保留维度分、加权总分、排序指数和最终优先级；优先级表给出排序、动作、岗位、SLA和截止日；闭合表复核计数、GMV拆分、事件、位次和同分判例；说明表保存源数据快照。该底稿是渠道谈判排序、补证排期和否决复评的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道战略专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="渠道指标提取与口径还原 \\|\\|\\| 五维加权评分计算 \\|\\|\\| 否决规则核查 \\|\\|\\| 战略匹配度标注 \\|\\|\\| 评估报告输出 [5/5]"
task_md=f'''---
title: 评估渠道合作条件 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估渠道合作条件 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 评估渠道合作条件 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby候选渠道池五维加权评估。评估基准日为2026-11-30，数据窗口为2026-08-01至2026-10-31，对象是20个候选渠道。任务链路为指标口径还原→五维加权评分→否决规则核查→战略匹配标注→优先级排序→勾稽闭合。

## 与同波其他题区隔

- 本题只做**候选渠道合作条件评估与优先级排序**，不制定进入方案，不提交审批，不核验合同条款。
- 核心证据是10类还原指标、五维权重、四类否决、战略匹配分和排序位次。
- 否决暂缓渠道不占排序位次；C-13/C-14同分判例用于验证战略匹配决胜。
- 场景锚点为候选渠道池评估，不是泰国Shopee进入方案、续约审批或KA线下连锁审批。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 渠道：20个；维度评定：100项；还原指标：200项。
- 最终优先级：P0 {CNT["P0优先洽谈"]}、P1 {CNT["P1备选谈判"]}、P2 {CNT["P2观察补证"]}、否决暂缓{CNT["否决暂缓"]}，合计{sum(CNT.values())}。
- 五维加权：最高{max(WEIGHTED_VALUES):.2f}、最低{min(WEIGHTED_VALUES):.2f}、均值{q2(WEIGHTED_AVG):.2f}、样本标准差{WEIGHTED_STDEV:.6f}。
- GMV：总额{GMV_TOTAL:.2f}百万元；核心市场{GMV_CORE:.2f}、非核心市场{GMV_NONCORE:.2f}，拆分闭合差0。
- 否决：事件{len(VETO_ROWS)}条=活跃{ACTIVE_EVENTS}+已解除{INACTIVE_EVENTS}；活跃命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}个渠道。
- 战略匹配：高{STRAT_CNT["高匹配"]}、中高{STRAT_CNT["中高匹配"]}、中{STRAT_CNT["中匹配"]}、低{STRAT_CNT["低匹配"]}。
- 同分判例：C-13/C-14均为{TIE_SCORE:.2f}分；C-14因战略匹配分高排第{CHANNELS["C-14"]["priority_rank"]}，C-13排第{CHANNELS["C-13"]["priority_rank"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_评估任务书与指标口径.xlsx、附件02_候选渠道主数据.xlsx、附件03_需求盈利原始指标.xlsx、附件04_履约合规协同指标.xlsx、附件05_否决事件与优先级规则.xlsx
- `deliverables/`（1）：候选渠道合作条件评估报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 评估渠道合作条件 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估渠道合作条件

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 评估渠道合作条件 |
| 场景 | 候选渠道池五维加权评估：指标口径还原、否决规则、战略匹配标注、优先级排序 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：渠道指标提取与口径还原、五维加权评分计算、否决规则核查、战略匹配度标注、评估报告输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 评估基准日：2026-11-30；数据窗口：2026-08-01至2026-10-31。
- 对象：20个候选渠道、100项维度评定、200项还原指标。
- 五维权重：市场需求25%、盈利质量25%、履约可行20%、合规稳健15%、数据协同15%。
- 否决规则：资质准入缺失、合规高风险、负贡献毛利、排他冲突任一活跃事件命中即暂缓。
- 排序规则：无否决渠道按五维加权总分降序；同分依次比较战略匹配分和盈利质量分。
- 优先级：P0第1~5名、P1第6~10名、P2第11名及以后；否决暂缓单列。

## 与同波题目的实质区隔

本题是“评估渠道合作条件”P1题，不进入泰国/印尼/沙特具体市场进入方案，不提交渠道合作审批，也不核验合同条款。它只回答候选渠道池内部“谁先谈、谁备选、谁观察、谁被否决”的问题；核心产出是可复算的评分、否决和排序底稿。

## 关键数字（stats.json实算）

- 优先级：P0 {CNT["P0优先洽谈"]}、P1 {CNT["P1备选谈判"]}、P2 {CNT["P2观察补证"]}、否决暂缓{CNT["否决暂缓"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["priority_count"]}。
- 判例：P0={ranked_ids["P0优先洽谈"]}；P1={ranked_ids["P1备选谈判"]}；P2={ranked_ids["P2观察补证"]}；否决={ids_text["否决暂缓"]}。
- 加权总分：最高{max(WEIGHTED_VALUES):.2f}、最低{min(WEIGHTED_VALUES):.2f}、均值{q2(WEIGHTED_AVG):.2f}、样本标准差{WEIGHTED_STDEV:.6f}。
- 维度均值：D1 {DIM_AVG2["D1"]:.2f}、D2 {DIM_AVG2["D2"]:.2f}、D3 {DIM_AVG2["D3"]:.2f}、D4 {DIM_AVG2["D4"]:.2f}、D5 {DIM_AVG2["D5"]:.2f}。
- GMV：总额{GMV_TOTAL:.2f}百万元；核心市场{GMV_CORE:.2f}、非核心市场{GMV_NONCORE:.2f}。
- 否决：事件{len(VETO_ROWS)}条；活跃{ACTIVE_EVENTS}、已解除{INACTIVE_EVENTS}；命中{VETO_HIT_TOTAL}次、影响{VETO_AFFECTED}个渠道。
- 战略：高匹配{STRAT_CNT["高匹配"]}、中高匹配{STRAT_CNT["中高匹配"]}、中匹配{STRAT_CNT["中匹配"]}、低匹配{STRAT_CNT["低匹配"]}。
- 同分：C-13/C-14均为{TIE_SCORE:.2f}分；C-14战略分{CHANNELS["C-14"]["strategic_score"]:.2f}高于C-13战略分{CHANNELS["C-13"]["strategic_score"]:.2f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_评估任务书与指标口径.xlsx、附件02_候选渠道主数据.xlsx、附件03_需求盈利原始指标.xlsx、附件04_履约合规协同指标.xlsx、附件05_否决事件与优先级规则.xlsx
- deliverables/：候选渠道合作条件评估报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"asof_date":ASOF.isoformat(),"data_start":DATA_START.isoformat(),"data_end":DATA_END.isoformat(),
 "dimension_weights":{k:float(v) for k,v in WEIGHTS.items()},
 "channel_summary":{m["id"]:dict(name=m["name"],market=m["market"],weighted=float(m["weighted"]),d1=float(m["d1"]),d2=float(m["d2"]),d3=float(m["d3"]),d4=float(m["d4"]),d5=float(m["d5"]),margin_points=float(m["margin_points"]),strategic_score=float(m["strategic_score"]),strategic_tag=m["strategic_tag"],veto_hits=m["veto_hits"],priority_rank=m["priority_rank"],priority=m["priority"],owner=m["owner"],sla_days=m["sla_days"],due_date=m["due_date"].isoformat()) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"score_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","priorities":stats["priority_counts"],"weighted_avg_2dp":stats["weighted_avg_2dp"],"veto_hit_total":VETO_HIT_TOTAL,"gmv_total_million":stats["gmv_total_million"]},ensure_ascii=False))
