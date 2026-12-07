#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488170209060 新市场平台入驻审批批量。"""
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

TID = "7709037488170209060"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 12, 15)
BATCH_CLOSE = date(2026, 12, 31)
SCORE_MIN = Decimal("70")
SCORE_APPROVE = Decimal("80")
SYNERGY_MIN = Decimal("55")
SYNERGY_APPROVE = Decimal("65")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dec2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dec6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"

DIMENSIONS = [
    ("D1", "市场需求与增长", Decimal("0.25")),
    ("D2", "平台运营与流量质量", Decimal("0.20")),
    ("D3", "母婴品类适配", Decimal("0.20")),
    ("D4", "履约与服务能力", Decimal("0.15")),
    ("D5", "财务与合作条件", Decimal("0.20")),
]
VETO_TYPES = [
    ("H1", "平台经营资质无效"),
    ("H2", "母婴品类准入缺失"),
    ("H3", "支付结算牌照异常"),
    ("H4", "品牌保护机制缺失"),
    ("H5", "数据跨境合规未通过"),
]
RESULT_ORDER = ["批准", "有条件批准", "驳回"]
ROUTE = {
    "批准": "渠道扩张委员会标准审批",
    "有条件批准": "渠道扩张委员会+风控合规会签",
    "驳回": "归档不提交，反馈补证或退出",
}
OWNER = {"批准": "渠道拓展经理", "有条件批准": "渠道战略分析师", "驳回": "商务拓展代表"}
SLA = {"批准": 5, "有条件批准": 8, "驳回": 3}
ACTION = {
    "批准": "提交合作审批单并启动入驻实施排期",
    "有条件批准": "将约束写入审批条件，完成会签后提交",
    "驳回": "不提交审批，出具驳回原因与补证路径",
}
PRIORITY = {"批准": 1, "有条件批准": 2, "驳回": 3}

# id, 平台, 市场, 类型, 目标上线季, D1-D5, 重叠率, 蚕食率, 新增触达(千人/月), 履约协同分, 战略协同分,
# 月GMV, 佣金率, 支付率, 物流率, 退货损耗率, 营销率, 月固定成本, 一次性投入, 证据摘要
PLATFORM_ROWS = [
("P-01","星桥母婴集市","泰国","综合电商平台","2027Q1",88,84,90,82,86,"0.18","0.08",430,86,92,680000,"0.068","0.012","0.082","0.026","0.060",110000,980000,"母婴搜索热度高，平台提供本地仓与品牌旗舰店资源"),
("P-02","海象优选","印尼","综合电商平台","2027Q1",82,80,81,74,81,"0.24","0.12",520,78,84,740000,"0.072","0.014","0.096","0.034","0.068",125000,1050000,"新增触达超过标准化上限，平台流量质量与品类承接较均衡"),
("P-03","绿洲家优选","沙特","综合电商平台","2027Q1",85,80,82,73,85,"0.16","0.07",390,74,88,590000,"0.081","0.016","0.104","0.030","0.061",100000,880000,"高客单母婴需求明确，阿语客服与高温履约方案已预审"),
("P-04","南方橙市","越南","综合电商平台","2027Q2",76,74,82,78,73,"0.22","0.10",360,81,80,430000,"0.076","0.013","0.092","0.031","0.058",82000,620000,"品类适配好，平台流量资源与账期条件仍需约束"),
("P-05","安第斯云仓","墨西哥","跨境电商平台","2027Q2",74,72,76,68,75,"0.30","0.16",410,70,76,510000,"0.084","0.018","0.118","0.042","0.071",95000,790000,"跨境履约半径长，物流成本与准时率需要进入约束"),
("P-06","波罗的海亲子仓","波兰","垂直母婴平台","2027Q2",70,68,74,72,71,"0.34","0.18",280,66,70,310000,"0.070","0.015","0.086","0.029","0.057",70000,540000,"垂直客群精准但规模有限，组合协同处于中低位"),
("P-07","椰林妈妈集市","菲律宾","内容电商平台","2027Q2",68,70,72,64,66,"0.28","0.14",330,64,68,280000,"0.078","0.014","0.101","0.037","0.064",74000,500000,"内容转化不稳定，履约服务和财务条件低于批次均值"),
("P-08","波斯湾优选","阿联酋","综合电商平台","2027Q1",86,82,84,76,80,"0.20","0.09",420,82,86,620000,"0.080","0.017","0.099","0.030","0.066",110000,920000,"商业条件优良，但数据出境评估缺失形成硬阻断"),
("P-09","金鹿生活馆","泰国","垂直母婴平台","2027Q2",78,76,80,74,77,"0.26","0.12",350,72,78,390000,"0.074","0.015","0.094","0.033","0.060",85000,600000,"母婴类目匹配度高，但平台主体资质存在硬伤"),
("P-10","赤道货架","印尼","折扣电商平台","2027Q3",72,70,74,66,70,"0.38","0.22",310,58,62,300000,"0.086","0.018","0.125","0.045","0.076",98000,560000,"折扣渠道价格弹性大，成本率、履约和协同均需严约束"),
("P-11","蓝港母婴汇","沙特","垂直母婴平台","2027Q1",81,79,83,75,79,"0.18","0.08",390,80,84,570000,"0.083","0.016","0.105","0.036","0.069",105000,830000,"品类和客群较强，但支付结算牌照异常"),
("P-12","潘帕斯亲子坊","阿根廷","跨境电商平台","2027Q3",72,70,74,66,70,"0.36","0.20",290,62,66,260000,"0.079","0.017","0.112","0.041","0.066",95000,480000,"汇率和跨境履约波动大，仅适合小规模约束试点"),
("P-13","北极星婴童馆","德国","垂直母婴平台","2027Q1",83,78,81,79,82,"0.32","0.15",260,76,86,480000,"0.069","0.014","0.082","0.025","0.052",115000,1100000,"合规与服务能力强，适合高标准化母婴品类进入"),
("P-14","珊瑚岛优选","马来西亚","综合电商平台","2027Q2",75,73,77,70,72,"0.20","0.11",340,73,79,360000,"0.075","0.013","0.089","0.030","0.059",80000,590000,"区域协同较好，流量资源和财务条款仍需写入条件"),
("P-15","红土市集","巴西","综合电商平台","2027Q3",69,67,71,63,65,"0.42","0.25",380,56,60,340000,"0.091","0.020","0.128","0.048","0.079",85000,610000,"准入证据和数据合规同时缺失，且评分低于门槛"),
("P-16","白鹭亲子云店","越南","内容电商平台","2027Q2",79,77,81,72,76,"0.50","0.30",180,55,62,330000,"0.077","0.015","0.096","0.034","0.062",73000,520000,"评分达标但与现有渠道重叠和蚕食过高，增量不足"),
("P-17","高原妈咪仓","智利","垂直母婴平台","2027Q3",71,69,73,67,69,"0.25","0.13",240,69,72,220000,"0.073","0.016","0.107","0.039","0.063",90000,450000,"小规模垂直平台，回本周期长，只适合分阶段试点"),
("P-18","黑海优选仓","土耳其","综合电商平台","2027Q1",84,80,82,77,81,"0.28","0.17",410,75,82,610000,"0.082","0.017","0.102","0.032","0.067",108000,900000,"商业得分高，但品牌备案和侵权治理机制缺失"),
]
VETO_HIT_MAP = {
    "P-08": {"H5": "数据出境影响评估缺失，跨境传输链路未通过合规复核"},
    "P-09": {"H1": "平台主体经营许可证年检状态异常，主体授权链不完整"},
    "P-11": {"H3": "本地支付结算主体牌照状态异常，回款路径无法核验"},
    "P-15": {
        "H2": "母婴类目准入清单缺少婴幼儿喂养用品类目批复",
        "H5": "用户数据本地化承诺与跨境回传方案冲突",
    },
    "P-18": {"H4": "平台未提供品牌备案、侵权下架时效和假货赔付机制"},
}
PASS_EVIDENCE = {
    "H1": "经营执照、平台主体授权与年检状态核查通过",
    "H2": "母婴类目准入、产品认证与类目批复核查通过",
    "H3": "支付结算主体、回款路径和牌照状态核查通过",
    "H4": "品牌备案、侵权下架时效和假货赔付机制核查通过",
    "H5": "数据出境评估、本地化承诺和跨境回传方案核查通过",
}
CONSTRAINT_TEXT = {
    "履约约束": "首季仅开放核心30个SKU，履约准时率达到95%后扩品",
    "财务约束": "佣金与物流费率合计上浮2个百分点即触发商务重议",
    "成本约束": "综合变动成本率不得超过30%，回本周期按月复核",
    "流量约束": "平台须书面确认类目资源位和月度流量复盘机制",
    "协同约束": "首90天限制跨渠道大促叠加并执行价格隔离",
}

PLATFORMS = []
VETO_ITEMS = []
for row in PLATFORM_ROWS:
    (pid,name,market,ptype,launch,d1,d2,d3,d4,d5,overlap,cannibal,reach,logi_syn,strat_syn,
     gmv,commission,payment,logistics,return_rate,marketing,fixed_cost,onboarding,evidence) = row
    dims = [Decimal(d1),Decimal(d2),Decimal(d3),Decimal(d4),Decimal(d5)]
    weighted_parts = [dec2(score * weight) for score,(_c,_n,weight) in zip(dims,DIMENSIONS)]
    score_total = dec2(sum(weighted_parts))
    overlap_d, cannibal_d = D(overlap), D(cannibal)
    reach_d, logi_d, strat_d = D(reach), D(logi_syn), D(strat_syn)
    reach_norm = min(reach_d / D(500), D(1))
    overlap_inverse = D(1) - overlap_d
    cannibal_inverse = D(1) - cannibal_d
    logistics_norm = logi_d / D(100)
    strategic_norm = strat_d / D(100)
    synergy = dec2(D(100) * (D("0.25")*reach_norm + D("0.25")*overlap_inverse + D("0.20")*cannibal_inverse + D("0.15")*logistics_norm + D("0.15")*strategic_norm))
    rates = [D(commission),D(payment),D(logistics),D(return_rate),D(marketing)]
    variable_rate = dec6(sum(rates))
    gmv_d, fixed_d, onboarding_d = D(gmv), D(fixed_cost), D(onboarding)
    variable_cost = money(gmv_d * variable_rate)
    contribution = money(gmv_d - variable_cost - fixed_d)
    breakeven = money(fixed_d / (D(1) - variable_rate))
    payback = dec2(onboarding_d / contribution)
    economic_watch = variable_rate >= D("0.300000") or payback >= D("5.50")
    veto_hits = VETO_HIT_MAP.get(pid,{})
    veto_hit_count = len(veto_hits)
    score_band = "高" if score_total >= SCORE_APPROVE else "中" if score_total >= SCORE_MIN else "低"
    synergy_band = "高" if synergy >= D(75) else "中" if synergy >= D(60) else "低"
    if veto_hit_count > 0:
        result, reject_reason = "驳回", "硬性否决"
    elif score_total < SCORE_MIN:
        result, reject_reason = "驳回", "评分不足"
    elif synergy < SYNERGY_MIN:
        result, reject_reason = "驳回", "协同不足"
    elif score_total >= SCORE_APPROVE and synergy >= SYNERGY_APPROVE:
        result, reject_reason = "批准", "—"
    else:
        result, reject_reason = "有条件批准", "—"
    constraint_flags = {
        "履约约束": result == "有条件批准" and d4 < 75,
        "财务约束": result == "有条件批准" and d5 < 75,
        "成本约束": result == "有条件批准" and economic_watch,
        "流量约束": result == "有条件批准" and d2 < 75,
        "协同约束": result == "有条件批准" and synergy < D(70),
    }
    constraints = [CONSTRAINT_TEXT[k] for k in CONSTRAINT_TEXT if constraint_flags[k]]
    if result == "有条件批准":
        assert constraints, pid
    p = dict(id=pid,name=name,market=market,platform_type=ptype,launch=launch,d1=d1,d2=d2,d3=d3,d4=d4,d5=d5,
             dims=dims,weighted_parts=weighted_parts,score_total=score_total,score_band=score_band,
             overlap=overlap_d,cannibalization=cannibal_d,incremental_reach=reach,logistics_synergy=logi_syn,strategic_fit=strat_syn,
             reach_norm=reach_norm,overlap_inverse=overlap_inverse,cannibal_inverse=cannibal_inverse,logistics_norm=logistics_norm,strategic_norm=strategic_norm,
             synergy_index=synergy,synergy_band=synergy_band,
             gmv=gmv_d,commission=rates[0],payment=rates[1],logistics=rates[2],return_rate=rates[3],marketing=rates[4],
             variable_rate=variable_rate,variable_cost=variable_cost,fixed_cost=fixed_d,contribution=contribution,breakeven=breakeven,
             onboarding=onboarding_d,payback=payback,economic_watch=economic_watch,
             veto_hits=veto_hits,veto_hit_count=veto_hit_count,veto_affected=1 if veto_hit_count else 0,
             result=result,reject_reason=reject_reason,route=ROUTE[result],owner=OWNER[result],sla_days=SLA[result],
             due_date=FREEZE+timedelta(days=SLA[result]),action=ACTION[result],priority=PRIORITY[result],
             constraint_flags=constraint_flags,constraints=constraints,constraint_count=len(constraints),evidence=evidence)
    PLATFORMS.append(p)
    for code,vname in VETO_TYPES:
        hit = code in veto_hits
        VETO_ITEMS.append(dict(check_id=f"VH-{pid}-{code}",platform=pid,code=code,name=vname,
                               status="命中" if hit else "通过",evidence=veto_hits.get(code,PASS_EVIDENCE[code]),active=1 if hit else 0))

PVALUES = PLATFORMS
CNT = Counter(p["result"] for p in PVALUES)
REJECT_REASON_CNT = Counter(p["reject_reason"] for p in PVALUES if p["result"] == "驳回")
SCORE_BAND_CNT = Counter(p["score_band"] for p in PVALUES)
SYNERGY_BAND_CNT = Counter(p["synergy_band"] for p in PVALUES)
VETO_TYPE_HITS = {code:sum(1 for item in VETO_ITEMS if item["code"]==code and item["active"]) for code,_n in VETO_TYPES}
VETO_HIT_TOTAL = sum(item["active"] for item in VETO_ITEMS)
VETO_PASS_TOTAL = sum(1 for item in VETO_ITEMS if item["status"] == "通过")
VETO_AFFECTED = sum(p["veto_affected"] for p in PVALUES)
CONSTRAINT_TYPE_CNT = {k:sum(1 for p in PVALUES if p["constraint_flags"][k]) for k in CONSTRAINT_TEXT}
CONSTRAINT_TOTAL = sum(p["constraint_count"] for p in PVALUES)
CONDITIONAL_TOTAL = CNT["有条件批准"]
ECONOMIC_WATCH_TOTAL = sum(1 for p in PVALUES if p["economic_watch"])

assert len(PVALUES) == 18 and len(VETO_ITEMS) == 90
assert CNT == Counter({"有条件批准":7,"批准":4,"驳回":7})
assert REJECT_REASON_CNT == Counter({"硬性否决":5,"评分不足":1,"协同不足":1})
assert VETO_TYPE_HITS == {"H1":1,"H2":1,"H3":1,"H4":1,"H5":2}
assert (VETO_HIT_TOTAL,VETO_PASS_TOTAL,VETO_AFFECTED) == (6,84,5)
assert CONSTRAINT_TYPE_CNT == {"履约约束":6,"财务约束":6,"成本约束":4,"流量约束":7,"协同约束":4}
assert CONSTRAINT_TOTAL == 27 and CONDITIONAL_TOTAL == 7 and ECONOMIC_WATCH_TOTAL == 7
assert SCORE_BAND_CNT == Counter({"中":10,"高":6,"低":2})
assert SYNERGY_BAND_CNT == Counter({"高":10,"中":7,"低":1})

SCORES = [p["score_total"] for p in PVALUES]
SYNERGIES = [p["synergy_index"] for p in PVALUES]
SCORE_SUM = sum(SCORES)
SYNERGY_SUM = sum(SYNERGIES)
SCORE_AVG = float(SCORE_SUM / D(len(PVALUES)))
SYNERGY_AVG = float(SYNERGY_SUM / D(len(PVALUES)))
SCORE_MIN_V, SCORE_MAX_V = min(SCORES), max(SCORES)
SYNERGY_MIN_V, SYNERGY_MAX_V = min(SYNERGIES), max(SYNERGIES)
def sample_stdev(values):
    vals=[float(v) for v in values]; mean=sum(vals)/len(vals)
    return (sum((v-mean)**2 for v in vals)/(len(vals)-1))**0.5
SCORE_STDEV = sample_stdev(SCORES)
SYNERGY_STDEV = sample_stdev(SYNERGIES)
DIM_AVG = {code:float(sum(D(p[{"D1":"d1","D2":"d2","D3":"d3","D4":"d4","D5":"d5"}[code]]) for p in PVALUES) / D(len(PVALUES))) for code,_n,_w in DIMENSIONS}

ECO = dict(
    gmv=sum((p["gmv"] for p in PVALUES), Decimal("0")),
    variable=sum((p["variable_cost"] for p in PVALUES), Decimal("0")),
    fixed=sum((p["fixed_cost"] for p in PVALUES), Decimal("0")),
    contribution=sum((p["contribution"] for p in PVALUES), Decimal("0")),
    breakeven=sum((p["breakeven"] for p in PVALUES), Decimal("0")),
    onboarding=sum((p["onboarding"] for p in PVALUES), Decimal("0")),
)
ECO["variable_rate"] = ECO["variable"] / ECO["gmv"]
PAYBACKS = [p["payback"] for p in PVALUES]
PAYBACK_SUM = sum(PAYBACKS)
PAYBACK_AVG = PAYBACK_SUM / D(len(PAYBACKS))
assert (ECO["gmv"],ECO["variable"],ECO["fixed"],ECO["contribution"],ECO["onboarding"]) == (Decimal("8020000"),Decimal("2329350.00"),Decimal("1700000"),Decimal("3990650.00"),Decimal("12920000"))
assert ECO["variable"] + ECO["fixed"] + ECO["contribution"] == ECO["gmv"]
assert (min(PAYBACKS),max(PAYBACKS),PAYBACK_SUM) == (Decimal("2.44"),Decimal("6.98"),Decimal("66.63"))
assert SCORE_SUM == Decimal("1367.45") and SYNERGY_SUM == Decimal("1341.15")
assert (SCORE_MIN_V,SCORE_MAX_V,SYNERGY_MIN_V,SYNERGY_MAX_V) == (Decimal("67.30"),Decimal("86.30"),Decimal("53.05"),Decimal("87.10"))

CLOSURE_DIFFS = {
    "result_count": sum(CNT.values()) - len(PVALUES),
    "reject_reason_count": sum(REJECT_REASON_CNT.values()) - CNT["驳回"],
    "veto_item_split": VETO_HIT_TOTAL + VETO_PASS_TOTAL - len(VETO_ITEMS),
    "veto_type_hits": sum(VETO_TYPE_HITS.values()) - VETO_HIT_TOTAL,
    "constraint_type_sum": sum(CONSTRAINT_TYPE_CNT.values()) - CONSTRAINT_TOTAL,
    "economic_bridge": float(ECO["variable"] + ECO["fixed"] + ECO["contribution"] - ECO["gmv"]),
    "decision_pct": sum(CNT[s]/len(PVALUES) for s in RESULT_ORDER) - 1,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS
ids_text = {s:"、".join(p["id"] for p in PVALUES if p["result"]==s) for s in RESULT_ORDER}
reject_ids = {r:"、".join(p["id"] for p in PVALUES if p["reject_reason"]==r) for r in ("硬性否决","评分不足","协同不足")}
constraint_ids = {k:"、".join(p["id"] for p in PVALUES if p["constraint_flags"][k]) or "无" for k in CONSTRAINT_TEXT}
RESULT_PCT = {s:pct6(D(CNT[s])/D(len(PVALUES))) for s in RESULT_ORDER}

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
sheet_table(wb,"审批任务书",f"{ENTITY} · 新市场平台入驻审批批次任务书",["项目","内容"],[
 ["审批主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["批次","2027Q1新市场平台入驻审批批量"],["冻结时点","2026-12-15 18:00"],["批次关闭目标","2026-12-31"],
 ["对象","18个新市场平台首次入驻申请；不含存量续约、条件变更或KA线下连锁进场"],["输出","新市场平台入驻审批决策报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
ws_rules=sheet_table(wb,"评分与门槛",f"{ENTITY} · 尽调评分权重与决策门槛",["代码","维度/门槛","权重或阈值","说明"],[
 ["D1","市场需求与增长",0.25,"市场规模、母婴需求增长、价格带匹配"],["D2","平台运营与流量质量",0.20,"流量质量、类目资源、运营工具与数据回传"],
 ["D3","母婴品类适配",0.20,"母婴类目深度、内容合规、目标客群匹配"],["D4","履约与服务能力",0.15,"本地仓配、逆向物流、客服与售后"],
 ["D5","财务与合作条件",0.20,"佣金、支付、物流、退货、营销、账期与固定成本"],["T1","最低总分门槛",70,"低于70分驳回"],["T2","批准总分门槛",80,"批准须同时满足协同阈值"],
 ["T3","最低协同门槛",55,"低于55分驳回"],["T4","批准协同门槛",65,"批准须总分≥80且协同≥65"]],[12,28,16,92])
for _r in range(4,9): ws_rules.cell(_r,3).number_format=PCT6
for _r in range(9,13): ws_rules.cell(_r,3).number_format=INT
sheet_table(wb,"否决与路由",f"{ENTITY} · 硬性否决与审批路由规则",["规则","口径","优先级"],[
 ["否决优先","H1~H5任一命中即驳回，不进入批准或有条件批准","1"],["最低门槛","无否决时，总分<70或协同指数<55均驳回","2"],
 ["批准","无否决且总分≥80、协同指数≥65，走标准审批","3"],["有条件批准","无否决、总分≥70、协同≥55但未达批准门槛，约束后会签","4"],
 ["SLA","批准5天/有条件8天/驳回3天；按自然日自冻结日计算","执行"]],[18,104,12])
wb.save(os.path.join(ATT,"附件01_入驻审批任务书与评分规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"平台尽调评分",f"{ENTITY} · 18个新市场平台尽调评分清单",["平台ID","平台名称","市场","平台类型","目标上线季","D1市场需求","D2平台运营","D3品类适配","D4履约服务","D5财务条件","证据摘要"],
 [[p["id"],p["name"],p["market"],p["platform_type"],p["launch"],p["d1"],p["d2"],p["d3"],p["d4"],p["d5"],p["evidence"]] for p in PVALUES],
 [12,22,12,18,12,12,12,12,12,12,80],{6:INT,7:INT,8:INT,9:INT,10:INT})
sheet_table(wb,"评分口径",f"{ENTITY} · 尽调评分口径",["维度","评分锚点","不得混入"],[
 ["D1市场需求与增长","0~100分；需求规模、增长速度、目标价格带与母婴消费频次","不得用平台品牌知名度替代需求证据"],
 ["D2平台运营与流量质量","0~100分；流量质量、资源位、运营工具、数据回传","不得把短期大促承诺当长期能力"],
 ["D3母婴品类适配","0~100分；母婴类目深度、内容规范、目标客群匹配","不得用全品类规模替代母婴适配"],
 ["D4履约与服务能力","0~100分；本地仓配、逆向物流、客服、售后时效","不得忽略高温、跨境和偏远地区履约"],
 ["D5财务与合作条件","0~100分；费率、账期、固定成本、营销要求和保证金","不得只比较名义佣金率"]],[22,82,72])
wb.save(os.path.join(ATT,"附件02_候选平台尽调评分清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"否决项核查台账",f"{ENTITY} · 硬性否决逐项核查台账",["核查ID","平台ID","否决项代码","否决项名称","核查状态","证据摘要"],
 [[v["check_id"],v["platform"],v["code"],v["name"],v["status"],v["evidence"]] for v in VETO_ITEMS],
 [18,12,12,24,12,92],None,
 ["18个平台×5项=90项核查；任一命中即一票否决。通过项与命中项必须逐项留证。"])
sheet_table(wb,"否决项口径",f"{ENTITY} · 硬性否决项口径",["代码","名称","命中口径","审批后果"],[
 [code,name,desc,"驳回，不提交合作审批"] for (code,name),desc in zip(VETO_TYPES,[
  "平台主体证照、授权链或年检状态无效","母婴类目准入、产品认证或类目批复缺失","支付结算主体、牌照或回款路径异常","品牌备案、侵权下架或假货赔付机制缺失","数据出境评估、本地化承诺或跨境回传方案不合规"])
 ],[12,26,90,34])
wb.save(os.path.join(ATT,"附件03_硬性否决项核查台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"合作条件经济测算",f"{ENTITY} · 合作条件与单位经济输入",["平台ID","平台名称","预测月GMV","平台佣金率","支付费率","履约物流率","退货损耗率","站内营销率","月固定成本","入驻一次性投入","证据摘要"],
 [[p["id"],p["name"],float(p["gmv"]),float(p["commission"]),float(p["payment"]),float(p["logistics"]),float(p["return_rate"]),float(p["marketing"]),float(p["fixed_cost"]),float(p["onboarding"]),p["evidence"]] for p in PVALUES],
 [12,22,16,12,12,12,12,12,16,18,72],{3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:NUM2,10:NUM2},
 ["金额单位为人民币元；费率均为GMV口径；月贡献额=GMV-变动成本-月固定成本。"])
sheet_table(wb,"经济口径",f"{ENTITY} · 经济测算口径",["项目","口径","闭合要求"],[
 ["综合变动成本率","佣金+支付+物流+退货损耗+站内营销","五项费率逐项加总"],["变动成本额","预测月GMV×综合变动成本率","Decimal+ROUND_HALF_UP保留2位"],
 ["月贡献额","预测月GMV-变动成本额-月固定成本","贡献+变动成本+固定成本=GMV"],["盈亏平衡GMV","月固定成本/(1-综合变动成本率)","仅用于经济约束，不替代评分"],["回本周期","入驻一次性投入/月贡献额","单位：月，保留2位"]],[22,76,62])
wb.save(os.path.join(ATT,"附件04_合作条件与经济测算.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"组合协同矩阵",f"{ENTITY} · 渠道组合与协同分析输入",["平台ID","平台名称","市场","现有渠道重叠率","蚕食率","新增独立触达(千人/月)","履约协同分","战略协同分","组合证据摘要"],
 [[p["id"],p["name"],p["market"],float(p["overlap"]),float(p["cannibalization"]),p["incremental_reach"],p["logistics_synergy"],p["strategic_fit"],p["evidence"]] for p in PVALUES],
 [12,22,12,16,12,22,14,14,82],{4:PCT6,5:PCT6,7:INT,8:INT,9:INT},
 ["新增独立触达按500千人/月封顶标准化；协同指数用于分档路由和约束设定。"])
sheet_table(wb,"协同与区隔",f"{ENTITY} · 协同指数口径与题边界",["项目","口径"],[
 ["协同指数","100×(25%×触达标准化+25%×(1-重叠率)+20%×(1-蚕食率)+15%×履约协同/100+15%×战略协同/100)"],
 ["协同等级","≥75为高，60~74.99为中，<60为低；路由门槛另按55/65执行"],
 ["本题边界","只处理新市场平台首次入驻批量审批；不处理存量渠道续约与条件变更，也不处理KA线下连锁进场费、账期、扣点和铺货SKU组合审批"],
 ["组合用途","协同指数参与路由；重叠和蚕食证据用于有条件批准的价格隔离与大促约束"]],[22,126])
wb.save(os.path.join(ATT,"附件05_渠道组合与协同分析.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="审批结论总览"
ws.cell(1,1,f"{ENTITY} · 新市场平台入驻审批决策报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"冻结日",FREEZE,"yyyy-mm-dd"),(4,"批次关闭目标",BATCH_CLOSE,"yyyy-mm-dd"),(5,"候选平台数",18,INT),
 (6,"D1权重",0.25,PCT6),(7,"D2权重",0.20,PCT6),(8,"D3权重",0.20,PCT6),(9,"D4权重",0.15,PCT6),(10,"D5权重",0.20,PCT6),
 (11,"最低总分门槛",70,INT),(12,"批准总分门槛",80,INT),(13,"最低协同门槛",55,INT),(14,"批准协同门槛",65,INT),(15,"硬性否决项数",5,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,17,j,h,bold=True,fill=HDR)
overview=[
 ["候选平台数",("=COUNTA('审批决策明细'!A4:A21)",18),"新市场平台首次入驻批量"],
 ["批准",('=COUNTIF(\'审批决策明细\'!P4:P21,"批准")',CNT["批准"]),"标准审批"],
 ["有条件批准",('=COUNTIF(\'审批决策明细\'!P4:P21,"有条件批准")',CNT["有条件批准"]),"约束后会签"],
 ["驳回",('=COUNTIF(\'审批决策明细\'!P4:P21,"驳回")',CNT["驳回"]),"否决或门槛不足"],
 ["硬否决命中次数",("=SUM('审批决策明细'!F4:F21)",VETO_HIT_TOTAL),"90项逐项核查"],
 ["硬否决受影响平台",("=SUM('硬性否决核验'!H98:H115)",VETO_AFFECTED),"5家各至少1项命中"],
 ["平均尽调总分",("=AVERAGE('尽调评分复算'!O4:O21)",SCORE_AVG),"五维加权"],
 ["平均协同指数",("=AVERAGE('组合协同分析'!M4:M21)",SYNERGY_AVG),"组合增量口径"],
 ["预测月GMV合计",("=SUM('经济测算复核'!C4:C21)",float(ECO["gmv"])),"人民币元"],
 ["综合变动成本率",("=SUM('经济测算复核'!J4:J21)/SUM('经济测算复核'!C4:C21)",float(ECO["variable_rate"])),"变动成本/GMV"],
 ["月贡献额合计",("=SUM('经济测算复核'!L4:L21)",float(ECO["contribution"])),"人民币元"],
 ["入驻一次性投入合计",("=SUM('经济测算复核'!N4:N21)",float(ECO["onboarding"])),"人民币元"],
 ["有条件批准约束项",("=SUM('条件约束与路由'!M4:M21)",CONSTRAINT_TOTAL),"5类约束合计"],
 ["经济桥接差",("=SUM('经济测算复核'!C4:C21)-SUM('经济测算复核'!J4:J21)-SUM('经济测算复核'!K4:K21)-SUM('经济测算复核'!L4:L21)",0.0),"GMV-变动-固定-贡献"],
 ["决策分布闭合差",("=COUNTA('审批决策明细'!A4:A21)-COUNTIF('审批决策明细'!P4:P21,\"批准\")-COUNTIF('审批决策明细'!P4:P21,\"有条件批准\")-COUNTIF('审批决策明细'!P4:P21,\"驳回\")",0),"三类互斥"],
]
for i,row in enumerate(overview,18):
    for j,v in enumerate(row,1):
        fmt = PCT6 if i==27 and j==2 else NUM2 if i in (26,28,29,31) and j==2 else INT if j==2 and i not in (24,25) else NUM2 if j==2 else None
        put(ws,i,j,v,fmt=fmt)
put(ws,35,1,"最终决策分布",bold=True); ws.merge_cells("A35:E35")
for j,h in enumerate(["最终决策","数量","占比","主责岗位","审批路由"],1): put(ws,36,j,h,bold=True,fill=HDR)
for row,s in enumerate(RESULT_ORDER,37):
    vals=[s,(f'=COUNTIF(\'审批决策明细\'!$P$4:$P$21,A{row})',CNT[s]),(f'=B{row}/18',CNT[s]/18),OWNER[s],ROUTE[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,40,1,"合计",bold=True); put(ws,40,2,("=SUM(B37:B39)",18),fmt=INT,bold=True); put(ws,40,3,("=SUM(C37:C39)",1.0),fmt=PCT6,bold=True)
put(ws,42,1,"区隔说明",bold=True); put(ws,42,2,"本报告只覆盖新市场平台首次入驻批量审批；不覆盖存量续约/条件变更，也不覆盖KA线下连锁进场审批。")
autowidth(ws,[28,30,70,22,42,20]); wrap_all(ws,1)

# Due diligence scoring sheet
ws=wb.create_sheet("尽调评分复算")
sh=["平台ID","平台名称","市场","平台类型","D1市场需求","D2平台运营","D3品类适配","D4履约服务","D5财务条件","D1加权分","D2加权分","D3加权分","D4加权分","D5加权分","尽调总分","分数档","达到最低分","达到批准分"]
ws.cell(1,1,f"{ENTITY} · 五维尽调评分复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],p["name"],p["market"],p["platform_type"],p["d1"],p["d2"],p["d3"],p["d4"],p["d5"],
          (f"=ROUND(E{row}*'审批结论总览'!$B$6,2)",float(p["weighted_parts"][0])),
          (f"=ROUND(F{row}*'审批结论总览'!$B$7,2)",float(p["weighted_parts"][1])),
          (f"=ROUND(G{row}*'审批结论总览'!$B$8,2)",float(p["weighted_parts"][2])),
          (f"=ROUND(H{row}*'审批结论总览'!$B$9,2)",float(p["weighted_parts"][3])),
          (f"=ROUND(I{row}*'审批结论总览'!$B$10,2)",float(p["weighted_parts"][4])),
          (f"=ROUND(SUM(J{row}:N{row}),2)",float(p["score_total"])),p["score_band"],
          (f"=IF(O{row}>='审批结论总览'!$B$11,1,0)",1 if p["score_total"]>=SCORE_MIN else 0),
          (f"=IF(O{row}>='审批结论总览'!$B$12,1,0)",1 if p["score_total"]>=SCORE_APPROVE else 0)]
    fmts={5:INT,6:INT,7:INT,8:INT,9:INT,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,17:INT,18:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"维度均值",bold=True)
for col,avg in zip(range(5,10),[DIM_AVG[c] for c,_n,_w in DIMENSIONS]):
    L=get_column_letter(col); put(ws,24,col,(f"=AVERAGE({L}4:{L}21)",avg),fmt=NUM2,bold=True)
put(ws,25,14,"总分合计",bold=True); put(ws,25,15,("=SUM(O4:O21)",float(SCORE_SUM)),fmt=NUM2,bold=True)
put(ws,26,14,"总分均值",bold=True); put(ws,26,15,("=AVERAGE(O4:O21)",SCORE_AVG),fmt=NUM2,bold=True)
put(ws,27,14,"总分最小",bold=True); put(ws,27,15,("=MIN(O4:O21)",float(SCORE_MIN_V)),fmt=NUM2,bold=True)
put(ws,28,14,"总分最大",bold=True); put(ws,28,15,("=MAX(O4:O21)",float(SCORE_MAX_V)),fmt=NUM2,bold=True)
for j,h in enumerate(["分数档","数量","占比"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,band in enumerate(["高","中","低"],32):
    put(ws,row,1,band); put(ws,row,2,(f'=COUNTIF($P$4:$P$21,A{row})',SCORE_BAND_CNT[band]),fmt=INT); put(ws,row,3,(f'=B{row}/18',SCORE_BAND_CNT[band]/18),fmt=PCT6)
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B32:B34)",18),fmt=INT,bold=True); put(ws,35,3,("=SUM(C32:C34)",1.0),fmt=PCT6,bold=True)
put(ws,37,1,"权重闭合",bold=True); put(ws,37,2,("=SUM('审批结论总览'!B6:B10)",1.0),fmt=PCT6); put(ws,37,3,"五维权重合计=100.000000%")
autowidth(ws,[12,22,12,18,12,12,12,12,12,12,12,12,12,12,12,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Hard veto sheet
ws=wb.create_sheet("硬性否决核验")
vh=["核查ID","平台ID","否决项代码","否决项名称","核查状态","证据摘要","活跃命中"]
ws.cell(1,1,f"{ENTITY} · 硬性否决逐项核验").font=TF; ws.merge_cells("A1:M1")
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,v in enumerate(VETO_ITEMS,4):
    vals=[v["check_id"],v["platform"],v["code"],v["name"],v["status"],v["evidence"],(f'=IF(E{row}="命中",1,0)',v["active"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j==7 else None)
put(ws,96,1,"按平台汇总",bold=True); ws.merge_cells("A96:M96")
mh=["平台ID","H1资质","H2准入","H3支付","H4品牌","H5数据","否决项合计","一票否决标记","命中项名称"]
for j,h in enumerate(mh,1): put(ws,97,j,h,bold=True,fill=HDR)
for idx,p in enumerate(PVALUES):
    row=idx+98
    vals=[p["id"]]
    for col,code in zip(range(2,7),[c for c,_n in VETO_TYPES]):
        count=sum(1 for v in VETO_ITEMS if v["platform"]==p["id"] and v["code"]==code and v["active"])
        vals.append((f'=COUNTIFS($B$4:$B$93,A{row},$C$4:$C$93,"{code}",$G$4:$G$93,1)',count))
    hitnames="、".join(dict(VETO_TYPES)[c] for c,_n in VETO_TYPES if c in p["veto_hits"])
    vals += [
      (f'=SUM(B{row}:F{row})',p["veto_hit_count"]),
      (f'=IF(G{row}>0,1,0)',p["veto_affected"]),
      hitnames or "无"]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (2,3,4,5,6,7,8) else None)
put(ws,118,1,"否决类型汇总",bold=True); ws.merge_cells("A118:D118")
for j,h in enumerate(["否决项","命中次数","受影响平台数","受影响占比"],1): put(ws,119,j,h,bold=True,fill=HDR)
type_cols={"H1":"B","H2":"C","H3":"D","H4":"E","H5":"F"}
for row,(code,name) in enumerate(VETO_TYPES,120):
    col=type_cols[code]
    vals=[f"{code} {name}",(f'=SUM({col}98:{col}115)',VETO_TYPE_HITS[code]),(f'=SUM({col}98:{col}115)',VETO_TYPE_HITS[code]),(f'=C{row}/18',VETO_TYPE_HITS[code]/18)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,126,1,"合计",bold=True); put(ws,126,2,("=SUM(B120:B124)",VETO_HIT_TOTAL),fmt=INT,bold=True); put(ws,126,3,("=SUM(H98:H115)",VETO_AFFECTED),fmt=INT,bold=True); put(ws,126,4,("=C126/18",VETO_AFFECTED/18),fmt=PCT6,bold=True)
for row,(name,lf,lv,rf,rv,note) in enumerate([
 ("核查项闭合","=COUNTA(A4:A93)",90,"=18*5",90,"18平台×5否决项"),
 ("状态拆分闭合","=COUNTIF(E4:E93,\"通过\")+SUM(G4:G93)",90,"=COUNTA(A4:A93)",90,"通过84+命中6=90"),
 ("命中汇总闭合","=SUM(G4:G93)",6,"=SUM(G98:G115)",6,"逐项命中=平台汇总命中"),
],128):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[18,12,12,24,12,78,10,12,54,12,12,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Economics sheet
ws=wb.create_sheet("经济测算复核")
eh=["平台ID","平台名称","预测月GMV","平台佣金率","支付费率","履约物流率","退货损耗率","站内营销率","综合变动成本率","变动成本额","月固定成本","月贡献额","盈亏平衡GMV","入驻一次性投入","回本周期月","经济约束标记","正贡献标记"]
ws.cell(1,1,f"{ENTITY} · 合作条件经济测算复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],p["name"],float(p["gmv"]),float(p["commission"]),float(p["payment"]),float(p["logistics"]),float(p["return_rate"]),float(p["marketing"]),
          (f"=ROUND(SUM(D{row}:H{row}),6)",float(p["variable_rate"])),
          (f"=ROUND(C{row}*I{row},2)",float(p["variable_cost"])),
          float(p["fixed_cost"]),
          (f"=ROUND(C{row}-J{row}-K{row},2)",float(p["contribution"])),
          (f"=ROUND(K{row}/(1-I{row}),2)",float(p["breakeven"])),
          float(p["onboarding"]),
          (f"=ROUND(N{row}/L{row},2)",float(p["payback"])),
          (f"=IF(OR(I{row}>=0.3,O{row}>=5.5),1,0)",1 if p["economic_watch"] else 0),
          (f"=IF(L{row}>0,1,0)",1 if p["contribution"]>0 else 0)]
    fmts={3:NUM2,4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:PCT6,9:PCT6,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,16:INT,17:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"合计",bold=True)
for col,val in [(3,float(ECO["gmv"])),(10,float(ECO["variable"])),(11,float(ECO["fixed"])),(12,float(ECO["contribution"])),(13,float(ECO["breakeven"])),(14,float(ECO["onboarding"])),(16,ECONOMIC_WATCH_TOTAL),(17,18)]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}21)",val),fmt=NUM2 if col in (3,10,11,12,13,14) else INT,bold=True)
put(ws,25,1,"汇总变动成本率",bold=True); put(ws,25,2,("=J24/C24",float(ECO["variable_rate"])),fmt=PCT6)
put(ws,26,1,"平均回本周期",bold=True); put(ws,26,2,("=AVERAGE(O4:O21)",float(PAYBACK_AVG)),fmt=NUM2)
put(ws,27,1,"经济桥接差",bold=True); put(ws,27,2,("=C24-J24-K24-L24",0.0),fmt=NUM2)
put(ws,28,1,"投入/贡献总回收期",bold=True); put(ws,28,2,("=N24/L24",float(ECO["onboarding"]/ECO["contribution"])),fmt=NUM2)
autowidth(ws,[12,22,16,12,12,12,12,12,16,16,16,16,16,18,12,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Portfolio synergy sheet
ws=wb.create_sheet("组合协同分析")
ch=["平台ID","平台名称","现有渠道重叠率","蚕食率","新增独立触达(千人/月)","履约协同分","战略协同分","触达标准化","低重叠分","低蚕食分","履约标准化","战略标准化","协同指数","协同等级","达到最低协同","达到批准协同"]
ws.cell(1,1,f"{ENTITY} · 渠道组合与协同分析").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],p["name"],float(p["overlap"]),float(p["cannibalization"]),p["incremental_reach"],p["logistics_synergy"],p["strategic_fit"],
          (f"=ROUND(MIN(E{row}/500,1),6)",float(dec6(p["reach_norm"]))),
          (f"=ROUND(1-C{row},6)",float(dec6(p["overlap_inverse"]))),
          (f"=ROUND(1-D{row},6)",float(dec6(p["cannibal_inverse"]))),
          (f"=ROUND(F{row}/100,6)",float(dec6(p["logistics_norm"]))),
          (f"=ROUND(G{row}/100,6)",float(dec6(p["strategic_norm"]))),
          (f"=ROUND(100*(0.25*H{row}+0.25*I{row}+0.2*J{row}+0.15*K{row}+0.15*L{row}),2)",float(p["synergy_index"])),p["synergy_band"],
          (f"=IF(M{row}>='审批结论总览'!$B$13,1,0)",1 if p["synergy_index"]>=SYNERGY_MIN else 0),
          (f"=IF(M{row}>='审批结论总览'!$B$14,1,0)",1 if p["synergy_index"]>=SYNERGY_APPROVE else 0)]
    fmts={3:PCT6,4:PCT6,5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:PCT6,11:PCT6,12:PCT6,13:NUM2,15:INT,16:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,12,"协同指数合计",bold=True); put(ws,24,13,("=SUM(M4:M21)",float(SYNERGY_SUM)),fmt=NUM2,bold=True)
put(ws,25,12,"协同指数均值",bold=True); put(ws,25,13,("=AVERAGE(M4:M21)",SYNERGY_AVG),fmt=NUM2,bold=True)
put(ws,26,12,"协同指数最小",bold=True); put(ws,26,13,("=MIN(M4:M21)",float(SYNERGY_MIN_V)),fmt=NUM2,bold=True)
put(ws,27,12,"协同指数最大",bold=True); put(ws,27,13,("=MAX(M4:M21)",float(SYNERGY_MAX_V)),fmt=NUM2,bold=True)
for j,h in enumerate(["协同等级","数量","占比"],1): put(ws,30,j,h,bold=True,fill=HDR)
for row,band in enumerate(["高","中","低"],31):
    put(ws,row,1,band); put(ws,row,2,(f'=COUNTIF($N$4:$N$21,A{row})',SYNERGY_BAND_CNT[band]),fmt=INT); put(ws,row,3,(f'=B{row}/18',SYNERGY_BAND_CNT[band]/18),fmt=PCT6)
put(ws,34,1,"合计",bold=True); put(ws,34,2,("=SUM(B31:B33)",18),fmt=INT,bold=True); put(ws,34,3,("=SUM(C31:C33)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,16,12,22,14,14,12,12,12,12,12,12,10,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Decision detail sheet
ws=wb.create_sheet("审批决策明细")
dh=["平台ID","平台名称","市场","尽调总分","分数档","硬否决命中数","协同指数","协同等级","综合变动成本率","月贡献额","回本周期月","评分门槛通过","协同门槛通过","无硬否决","批准门槛命中","最终决策","驳回首因","审批路由","主责岗位","SLA天数","审批截止日","决策说明","否决受影响标记"]
ws.cell(1,1,f"{ENTITY} · 审批决策分档与路由明细").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
SCORE_TABLE="'尽调评分复算'!$A$4:$R$21"
VETO_TABLE="'硬性否决核验'!$A$98:$I$115"
SYN_TABLE="'组合协同分析'!$A$4:$P$21"
ECO_TABLE="'经济测算复核'!$A$4:$Q$21"
for row,p in enumerate(PVALUES,4):
    vals=[p["id"],
      (f"=IFERROR(VLOOKUP(A{row},{SCORE_TABLE},2,FALSE),\"\")",p["name"]),
      (f"=IFERROR(VLOOKUP(A{row},{SCORE_TABLE},3,FALSE),\"\")",p["market"]),
      (f"=IFERROR(VLOOKUP(A{row},{SCORE_TABLE},15,FALSE),0)",float(p["score_total"])),
      (f"=IFERROR(VLOOKUP(A{row},{SCORE_TABLE},16,FALSE),\"\")",p["score_band"]),
      (f"=IFERROR(VLOOKUP(A{row},{VETO_TABLE},7,FALSE),0)",p["veto_hit_count"]),
      (f"=IFERROR(VLOOKUP(A{row},{SYN_TABLE},13,FALSE),0)",float(p["synergy_index"])),
      (f"=IFERROR(VLOOKUP(A{row},{SYN_TABLE},14,FALSE),\"\")",p["synergy_band"]),
      (f"=IFERROR(VLOOKUP(A{row},{ECO_TABLE},9,FALSE),0)",float(p["variable_rate"])),
      (f"=IFERROR(VLOOKUP(A{row},{ECO_TABLE},12,FALSE),0)",float(p["contribution"])),
      (f"=IFERROR(VLOOKUP(A{row},{ECO_TABLE},15,FALSE),0)",float(p["payback"])),
      (f"=IF(D{row}>='审批结论总览'!$B$11,1,0)",1 if p["score_total"]>=SCORE_MIN else 0),
      (f"=IF(G{row}>='审批结论总览'!$B$13,1,0)",1 if p["synergy_index"]>=SYNERGY_MIN else 0),
      (f"=IF(F{row}=0,1,0)",1 if p["veto_hit_count"]==0 else 0),
      (f"=IF(AND(D{row}>='审批结论总览'!$B$12,G{row}>='审批结论总览'!$B$14,F{row}=0),1,0)",1 if p["result"]=="批准" else 0),
      (f"=IF(F{row}>0,\"驳回\",IF(OR(D{row}<'审批结论总览'!$B$11,G{row}<'审批结论总览'!$B$13),\"驳回\",IF(AND(D{row}>='审批结论总览'!$B$12,G{row}>='审批结论总览'!$B$14),\"批准\",\"有条件批准\")))",p["result"]),
      (f"=IF(F{row}>0,\"硬性否决\",IF(D{row}<'审批结论总览'!$B$11,\"评分不足\",IF(G{row}<'审批结论总览'!$B$13,\"协同不足\",\"—\")))",p["reject_reason"]),
      (f"=IF(P{row}=\"批准\",\"{ROUTE['批准']}\",IF(P{row}=\"有条件批准\",\"{ROUTE['有条件批准']}\",\"{ROUTE['驳回']}\"))",p["route"]),
      (f"=IF(P{row}=\"批准\",\"{OWNER['批准']}\",IF(P{row}=\"有条件批准\",\"{OWNER['有条件批准']}\",\"{OWNER['驳回']}\"))",p["owner"]),
      (f"=IF(P{row}=\"批准\",5,IF(P{row}=\"有条件批准\",8,3))",p["sla_days"]),
      (f"='审批结论总览'!$B$3+T{row}",to_excel(p["due_date"])),
      (f"=IF(P{row}=\"批准\",\"通过批准门槛，提交标准审批\",IF(P{row}=\"有条件批准\",\"达到最低门槛但未达批准门槛，附加约束后提交\",\"存在硬性阻断或门槛不足，不提交合作审批\"))","通过批准门槛，提交标准审批" if p["result"]=="批准" else "达到最低门槛但未达批准门槛，附加约束后提交" if p["result"]=="有条件批准" else "存在硬性阻断或门槛不足，不提交合作审批"),
      (f"=IF(F{row}>0,1,0)",p["veto_affected"])]
    fmts={4:NUM2,6:INT,7:NUM2,9:PCT6,10:NUM2,11:NUM2,12:INT,13:INT,14:INT,15:INT,20:INT,21:"yyyy-mm-dd",23:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"决策分布",bold=True); ws.merge_cells("A24:D24")
for j,h in enumerate(["最终决策","数量","占比","驳回首因"],1): put(ws,25,j,h,bold=True,fill=HDR)
for row,s in enumerate(RESULT_ORDER,26):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($P$4:$P$21,A{row})',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/18',CNT[s]/18),fmt=PCT6)
    if s=="驳回": put(ws,row,4,"硬性否决5、评分不足1、协同不足1")
put(ws,29,1,"合计",bold=True); put(ws,29,2,("=SUM(B26:B28)",18),fmt=INT,bold=True); put(ws,29,3,("=SUM(C26:C28)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,22,12,12,10,14,12,10,16,16,12,12,12,12,12,12,12,34,18,10,14,48,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Conditional constraints and routing sheet
ws=wb.create_sheet("条件约束与路由")
qh=["平台ID","平台名称","最终决策","审批路由","主责岗位","SLA天数","审批截止日","履约约束","财务约束","成本约束","流量约束","协同约束","约束项数","约束条件","执行动作","优先级"]
ws.cell(1,1,f"{ENTITY} · 有条件批准约束设定与审批执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,p in enumerate(PVALUES,4):
    ctext="；".join(p["constraints"])
    vals=[
      (f"='审批决策明细'!A{row}",p["id"]),
      (f"='审批决策明细'!B{row}",p["name"]),
      (f"='审批决策明细'!P{row}",p["result"]),
      (f"='审批决策明细'!R{row}",p["route"]),
      (f"='审批决策明细'!S{row}",p["owner"]),
      (f"='审批决策明细'!T{row}",p["sla_days"]),
      (f"='审批决策明细'!U{row}",to_excel(p["due_date"])),
      (f"=IF(AND(C{row}=\"有条件批准\",IFERROR(VLOOKUP(A{row},{SCORE_TABLE},8,FALSE),0)<75),1,0)",1 if p["constraint_flags"]["履约约束"] else 0),
      (f"=IF(AND(C{row}=\"有条件批准\",IFERROR(VLOOKUP(A{row},{SCORE_TABLE},9,FALSE),0)<75),1,0)",1 if p["constraint_flags"]["财务约束"] else 0),
      (f"=IF(AND(C{row}=\"有条件批准\",OR(IFERROR(VLOOKUP(A{row},{ECO_TABLE},9,FALSE),0)>=0.3,IFERROR(VLOOKUP(A{row},{ECO_TABLE},15,FALSE),0)>=5.5)),1,0)",1 if p["constraint_flags"]["成本约束"] else 0),
      (f"=IF(AND(C{row}=\"有条件批准\",IFERROR(VLOOKUP(A{row},{SCORE_TABLE},6,FALSE),0)<75),1,0)",1 if p["constraint_flags"]["流量约束"] else 0),
      (f"=IF(AND(C{row}=\"有条件批准\",IFERROR(VLOOKUP(A{row},{SYN_TABLE},13,FALSE),0)<70),1,0)",1 if p["constraint_flags"]["协同约束"] else 0),
      (f"=SUM(H{row}:L{row})",p["constraint_count"]),
      ctext,
      (f"=IF(C{row}=\"批准\",\"{ACTION['批准']}\",IF(C{row}=\"有条件批准\",\"{ACTION['有条件批准']}\",\"{ACTION['驳回']}\"))",p["action"]),
      (f"=IF(C{row}=\"批准\",1,IF(C{row}=\"有条件批准\",2,3))",p["priority"])]
    fmts={6:INT,7:"yyyy-mm-dd",8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,16:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,24,1,"有条件批准平台数",bold=True); put(ws,24,2,('=COUNTIF(C4:C21,"有条件批准")',CONDITIONAL_TOTAL),fmt=INT)
put(ws,25,1,"约束项总数",bold=True); put(ws,25,2,("=SUM(M4:M21)",CONSTRAINT_TOTAL),fmt=INT)
put(ws,26,1,"平均每平台约束",bold=True); put(ws,26,2,("=B25/B24",CONSTRAINT_TOTAL/CONDITIONAL_TOTAL),fmt=NUM2)
for j,h in enumerate(["约束类型","平台数","平台ID"],1): put(ws,29,j,h,bold=True,fill=HDR)
flag_cols={"履约约束":"H","财务约束":"I","成本约束":"J","流量约束":"K","协同约束":"L"}
for row,(name,col) in enumerate(flag_cols.items(),30):
    put(ws,row,1,name); put(ws,row,2,(f"=SUM({col}4:{col}21)",CONSTRAINT_TYPE_CNT[name]),fmt=INT); put(ws,row,3,constraint_ids[name])
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B30:B34)",CONSTRAINT_TOTAL),fmt=INT,bold=True)
autowidth(ws,[12,22,14,34,18,10,14,10,10,10,10,10,10,96,52,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Closure statistics sheet
ws=wb.create_sheet("统计闭合校验")
ws.cell(1,1,f"{ENTITY} · 计数、金额、路由与精度闭合校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
closure_rows=[
 ("平台覆盖","=COUNTA('审批决策明细'!A4:A21)",18,"=18",18,"18个候选平台全覆盖"),
 ("决策闭合",'=COUNTIF(\'审批决策明细\'!P4:P21,"批准")+COUNTIF(\'审批决策明细\'!P4:P21,"有条件批准")+COUNTIF(\'审批决策明细\'!P4:P21,"驳回")',18,"=COUNTA('审批决策明细'!A4:A21)",18,"批准+有条件+驳回=18"),
 ("评分项闭合","=COUNTA('尽调评分复算'!A4:A21)*5",90,"=90",90,"18平台×5评分维度"),
 ("否决核查项","=COUNTA('硬性否决核验'!A4:A93)",90,"=18*5",90,"18平台×5否决项"),
 ("否决状态拆分","=COUNTIF('硬性否决核验'!E4:E93,\"通过\")+SUM('硬性否决核验'!G4:G93)",90,"=COUNTA('硬性否决核验'!A4:A93)",90,"通过84+命中6=90"),
 ("经济桥接","=SUM('经济测算复核'!J4:J21)+SUM('经济测算复核'!K4:K21)+SUM('经济测算复核'!L4:L21)",float(ECO["gmv"]),"=SUM('经济测算复核'!C4:C21)",float(ECO["gmv"]),"变动成本+固定成本+贡献=GMV"),
 ("协同覆盖","=COUNTA('组合协同分析'!A4:A21)",18,"=18",18,"协同矩阵全覆盖"),
 ("约束计数","=SUM('条件约束与路由'!M4:M21)",CONSTRAINT_TOTAL,"=27",CONSTRAINT_TOTAL,"五类约束合计27项"),
 ("权重闭合","=SUM('审批结论总览'!B6:B10)",1.0,"=1",1.0,"五维权重合计100%"),
 ("决策占比闭合",'=COUNTIF(\'审批决策明细\'!P4:P21,"批准")/18+COUNTIF(\'审批决策明细\'!P4:P21,"有条件批准")/18+COUNTIF(\'审批决策明细\'!P4:P21,"驳回")/18',1.0,"=1",1.0,"三档占比合计100%"),
 ("驳回首因闭合",'=COUNTIF(\'审批决策明细\'!Q4:Q21,"硬性否决")+COUNTIF(\'审批决策明细\'!Q4:Q21,"评分不足")+COUNTIF(\'审批决策明细\'!Q4:Q21,"协同不足")',CNT["驳回"],'=COUNTIF(\'审批决策明细\'!P4:P21,"驳回")',CNT["驳回"],"驳回首因互斥"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,4):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.000001,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,17,1,"决策与首因",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["类别","数量","占比","平台ID","路由/首因","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
for row,s in enumerate(RESULT_ORDER,19):
    vals=[s,(f'=COUNTIF(\'审批决策明细\'!$P$4:$P$21,A{row})',CNT[s]),(f'=B{row}/18',CNT[s]/18),ids_text[s],ROUTE[s],"三档互斥"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
for row,reason in enumerate(["硬性否决","评分不足","协同不足"],23):
    vals=[reason,(f'=COUNTIF(\'审批决策明细\'!$Q$4:$Q$21,A{row})',REJECT_REASON_CNT[reason]),(f'=B{row}/7',REJECT_REASON_CNT[reason]/7),reject_ids[reason],reason,"仅统计驳回平台"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,28,1,"分布与离散度",bold=True); ws.merge_cells("A28:F28")
for j,h in enumerate(["指标","均值","样本标准差","最小值","最大值","说明"],1): put(ws,29,j,h,bold=True,fill=HDR)
dist_rows=[
 ("尽调总分",("=AVERAGE('尽调评分复算'!O4:O21)",SCORE_AVG),("=_xlfn.STDEV.S('尽调评分复算'!O4:O21)",SCORE_STDEV),("=MIN('尽调评分复算'!O4:O21)",float(SCORE_MIN_V)),("=MAX('尽调评分复算'!O4:O21)",float(SCORE_MAX_V)),"五维加权总分"),
 ("协同指数",("=AVERAGE('组合协同分析'!M4:M21)",SYNERGY_AVG),("=_xlfn.STDEV.S('组合协同分析'!M4:M21)",SYNERGY_STDEV),("=MIN('组合协同分析'!M4:M21)",float(SYNERGY_MIN_V)),("=MAX('组合协同分析'!M4:M21)",float(SYNERGY_MAX_V)),"组合增量协同"),
]
for row,(name,avg,sd,minv,maxv,note) in enumerate(dist_rows,30):
    put(ws,row,1,name)
    for col,(formula,val) in enumerate([avg,sd,minv,maxv],2): put(ws,row,col,(formula,val),fmt=NUM2)
    put(ws,row,6,note)
put(ws,34,1,"否决类型命中",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["否决项","命中次数","平台占比","命中平台"],1): put(ws,35,j,h,bold=True,fill=HDR)
hit_ids={code:"、".join(p["id"] for p in PVALUES if code in p["veto_hits"]) or "无" for code,_n in VETO_TYPES}
for row,(code,name) in enumerate(VETO_TYPES,36):
    hit=VETO_TYPE_HITS[code]
    put(ws,row,1,f"{code} {name}"); put(ws,row,2,(f"='硬性否决核验'!B{119+[c for c,_n in VETO_TYPES].index(code)+1}",hit),fmt=INT); put(ws,row,3,(f"=B{row}/18",hit/18),fmt=PCT6); put(ws,row,4,hit_ids[code])
autowidth(ws,[24,18,18,14,12,76]); wrap_all(ws,1)

# Audit notes sheet
ws=wb.create_sheet("核验说明")
ws.cell(1,1,f"{ENTITY} · 审批口径、路由规则与题边界").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("适用边界","仅覆盖18个新市场平台首次入驻审批批量；不覆盖存量渠道续约与条件变更，不覆盖KA线下连锁渠道进场审批"),
 ("评分口径","D1~D5分别按25%/20%/20%/15%/20%加权，尽调总分保留2位；所有费率、金额用Decimal+ROUND_HALF_UP"),
 ("否决优先","H1~H5任一命中即驳回，且不再用高分或高协同覆盖否决结论"),
 ("最低门槛","无否决时，总分<70或协同指数<55均驳回；首因按否决→评分→协同优先级互斥归类"),
 ["批准门槛","无否决、总分≥80且协同指数≥65为批准，走渠道扩张委员会标准审批"],
 ["有条件批准","无否决、总分≥70且协同≥55但未达批准门槛，写入约束后走风控合规会签"],
 ["协同公式","100×(25%×触达标准化+25%×(1-重叠率)+20%×(1-蚕食率)+15%×履约协同/100+15%×战略协同/100)，触达按500千人/月封顶"],
 ["SLA","批准5天、有条件批准8天、驳回3天；按冻结日2026-12-15加自然日"],
 ["统计","计数、否决项、经济桥接、权重、占比和驳回首因闭合差均为0；百分比格式0.000000%"],
 ["平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"],
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(15,1,"输入数据快照索引").font=TF; ws.merge_cells("A15:F15")
for j,h in enumerate(["附件","内容","行数","用途"],1): put(ws,16,j,h,bold=True,fill=HDR)
for row,vals in enumerate([
 ("附件01","任务书、评分权重、否决与路由规则","3表","固定口径"),
 ("附件02","18个平台五维尽调评分与证据","18行","评分输入"),
 ("附件03","90项硬性否决核查","90行","否决输入"),
 ("附件04","18个平台合作条件与经济输入","18行","经济输入"),
 ("附件05","18个平台组合协同输入","18行","协同输入"),
],17):
    for j,v in enumerate(vals,1): put(ws,row,j,v)
autowidth(ws,[24,112,14,30,20,20]); wrap_all(ws,1)

# Save and independent readback validation.
name="新市场平台入驻审批决策报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
detail=wv["审批决策明细"]
for idx,p in enumerate(PVALUES,4):
    veto=detail.cell(idx,6).value
    score=D(detail.cell(idx,4).value)
    synergy=D(detail.cell(idx,7).value)
    expected="驳回" if veto>0 or score<SCORE_MIN or synergy<SYNERGY_MIN else "批准" if score>=SCORE_APPROVE and synergy>=SYNERGY_APPROVE else "有条件批准"
    assert expected == detail.cell(idx,16).value,(idx,expected,detail.cell(idx,16).value)
assert all(wv["统计闭合校验"].cell(r,5).value == "通过" for r in range(4,15))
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
TODAY=date.today().isoformat()
score_ids={band:"、".join(p["id"] for p in PVALUES if p["score_band"]==band) for band in ("高","中","低")}
synergy_ids={band:"、".join(p["id"] for p in PVALUES if p["synergy_band"]==band) for band in ("高","中","低")}
conditional_rows={p["id"]:p["constraint_count"] for p in PVALUES if p["result"]=="有条件批准"}
hit_detail={p["id"]:"、".join(dict(VETO_TYPES)[c] for c,_n in VETO_TYPES if c in p["veto_hits"]) for p in PVALUES if p["veto_hits"]}

stats_core={
 "platform_total":len(PVALUES),"scoring_dimensions":len(DIMENSIONS),"scoring_evaluations":len(PVALUES)*len(DIMENSIONS),
 "veto_items_per_platform":len(VETO_TYPES),"veto_evaluations":len(VETO_ITEMS),"veto_hit_total":VETO_HIT_TOTAL,"veto_pass_total":VETO_PASS_TOTAL,"veto_affected_platforms":VETO_AFFECTED,
 "veto_type_hits":{f"{code} {name}":VETO_TYPE_HITS[code] for code,name in VETO_TYPES},"veto_hit_detail":hit_detail,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") for s in RESULT_ORDER},"result_pct6":RESULT_PCT,
 "reject_reason_counts":dict(REJECT_REASON_CNT),"reject_reason_ids":{r:reject_ids[r].split("、") for r in reject_ids},
 "score_sum":float(SCORE_SUM),"score_avg":SCORE_AVG,"score_min":float(SCORE_MIN_V),"score_max":float(SCORE_MAX_V),"score_stdev":SCORE_STDEV,
 "score_band_counts":dict(SCORE_BAND_CNT),"score_band_ids":score_ids,"dimension_averages":DIM_AVG,
 "synergy_sum":float(SYNERGY_SUM),"synergy_avg":SYNERGY_AVG,"synergy_min":float(SYNERGY_MIN_V),"synergy_max":float(SYNERGY_MAX_V),"synergy_stdev":SYNERGY_STDEV,
 "synergy_band_counts":dict(SYNERGY_BAND_CNT),"synergy_band_ids":synergy_ids,
 "gmv_total":float(ECO["gmv"]),"variable_cost_total":float(ECO["variable"]),"fixed_cost_total":float(ECO["fixed"]),"contribution_total":float(ECO["contribution"]),
 "breakeven_total":float(ECO["breakeven"]),"onboarding_total":float(ECO["onboarding"]),"aggregate_variable_rate":float(ECO["variable_rate"]),"aggregate_variable_rate_pct6":pct6(ECO["variable_rate"]),
 "payback_min":float(min(PAYBACKS)),"payback_max":float(max(PAYBACKS)),"payback_sum":float(PAYBACK_SUM),"payback_avg":float(PAYBACK_AVG),"aggregate_payback_months":float(ECO["onboarding"]/ECO["contribution"]),
 "economic_watch_total":ECONOMIC_WATCH_TOTAL,"positive_contribution_total":sum(1 for p in PVALUES if p["contribution"]>0),
 "conditional_constraint_total":CONSTRAINT_TOTAL,"conditional_platform_total":CONDITIONAL_TOTAL,"constraints_per_conditional_avg":CONSTRAINT_TOTAL/CONDITIONAL_TOTAL,
 "constraint_type_counts":CONSTRAINT_TYPE_CNT,"constraint_type_ids":constraint_ids,"constraints_by_platform":conditional_rows,
}

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。"
roles="渠道拓展经理、渠道运营专员、海外市场经理、渠道战略分析师、商务拓展代表"
ability_options="渠道合作条件评估与评分 ||| 硬性否决条件逐项核查 ||| 审批决策分档与路由判定 ||| 有条件批准约束设定 ||| 渠道组合与协同分析"

prompt=f"""你是{ENTITY}渠道战略分析师。2026-12-15 18:00为2027Q1新市场平台入驻审批批量冻结时点，需对18个新市场平台首次入驻申请完成尽调评分、硬性否决核查、审批分档路由和有条件批准约束设定，输出《新市场平台入驻审批决策报告.xlsx》，供渠道扩张委员会审批、风控合规会签和驳回反馈使用。

现提供：附件01入驻审批任务书与评分规则；附件02候选平台尽调评分清单（18个平台，D1市场需求与增长、D2平台运营与流量质量、D3母婴品类适配、D4履约与服务能力、D5财务与合作条件）；附件03硬性否决项核查台账（18×5=90项）；附件04合作条件与经济测算；附件05渠道组合与协同分析矩阵。

请完成：①按25%/20%/20%/15%/20%权重逐项复算五维尽调总分，保留2位并输出高/中/低分数档；②逐项核查H1平台经营资质无效、H2母婴品类准入缺失、H3支付结算牌照异常、H4品牌保护机制缺失、H5数据跨境合规未通过，任一命中即一票否决，高分不得覆盖；③按互斥规则分档路由：任一否决命中、总分<70或协同指数<55均驳回；无否决且总分≥80、协同≥65为批准；其余达到最低门槛者为有条件批准；驳回首因按否决→评分→协同优先级唯一归类；④复算综合变动成本率、变动成本额、月贡献额、盈亏平衡GMV和回本周期，金额用Decimal+ROUND_HALF_UP保留2位；⑤按100×(25%×触达标准化+25%×(1-重叠率)+20%×(1-蚕食率)+15%×履约协同/100+15%×战略协同/100)复算协同指数，新增独立触达按500千人/月封顶；⑥为有条件批准平台逐项设定履约、财务、成本、流量、协同约束，输出审批路由、主责岗位、SLA、截止日和执行动作，并完成计数、金额、否决项、权重、占比和驳回首因闭合。

注意：本题只处理新市场平台首次入驻批量审批，不处理存量渠道续约与条件变更，也不处理KA线下连锁进场费、账期、扣点或铺货SKU组合审批。百分比保留6位小数；18平台、90项否决核查、三类决策、经济桥接和约束计数必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《新市场平台入驻审批决策报告》目标结论
（{ENTITY} · 2027Q1新市场平台入驻审批批量 · 冻结时点2026-12-15 18:00）

一、总体结论
18个新市场平台首次入驻申请完成审批分档：批准4家、有条件批准7家、驳回7家，占比分别为{RESULT_PCT['批准']}/{RESULT_PCT['有条件批准']}/{RESULT_PCT['驳回']}，合计18家。批准为P-01、P-02、P-03、P-13；有条件批准为P-04、P-05、P-06、P-10、P-12、P-14、P-17；驳回为P-07、P-08、P-09、P-11、P-15、P-16、P-18。

二、尽调评分
五维权重为25%/20%/20%/15%/20%。18家尽调总分最低{SCORE_MIN_V:.2f}、最高{SCORE_MAX_V:.2f}、均值{SCORE_AVG:.2f}，样本标准差{SCORE_STDEV:.2f}；分数档为高6家、中10家、低2家。维度均值为D1 {DIM_AVG['D1']:.2f}、D2 {DIM_AVG['D2']:.2f}、D3 {DIM_AVG['D3']:.2f}、D4 {DIM_AVG['D4']:.2f}、D5 {DIM_AVG['D5']:.2f}。P-01总分86.30最高；P-15总分67.30最低但首因仍按硬性否决归类。

三、硬性否决核查
90项核查中84项通过、6项命中，影响5家。H1/H2/H3/H4/H5命中次数为1/1/1/1/2。P-08数据跨境合规未通过，P-09平台经营资质无效，P-11支付结算牌照异常，P-15母婴品类准入缺失且数据跨境合规未通过，P-18品牌保护机制缺失。P-08、P-11、P-18即使总分或协同达到批准区间，仍因一票否决驳回。

四、分档路由与驳回首因
批准4家均满足无否决、总分≥80且协同≥65，走渠道扩张委员会标准审批，SLA 5天，截止2026-12-20。7家有条件批准达到最低门槛但未达批准门槛，走渠道扩张委员会+风控合规会签，SLA 8天，截止2026-12-23。7家驳回中，硬性否决5家、评分不足1家（P-07）、协同不足1家（P-16），首因合计7家，按归档不提交处理，SLA 3天，截止2026-12-18。

五、经济测算复核
预测月GMV合计8,020,000.00元，变动成本2,329,350.00元，月固定成本1,700,000.00元，月贡献额3,990,650.00元；变动成本+固定成本+贡献=GMV，桥接差0.00元。汇总变动成本率{pct6(ECO['variable_rate'])}，入驻一次性投入合计12,920,000.00元；单平台回本周期最小2.44个月、最大6.98个月、均值{float(PAYBACK_AVG):.2f}个月。P-10、P-12、P-17等成本或回本指标须进入约束。

六、组合协同分析
协同指数最低53.05、最高87.10、均值{SYNERGY_AVG:.2f}，样本标准差{SYNERGY_STDEV:.2f}；高10家、中7家、低1家。P-02新增独立触达520千人/月，按500千人/月封顶标准化。P-16总分77.35且无硬否决，但现有渠道重叠率50.000000%、蚕食率30.000000%、协同指数53.05，低于55门槛，首因归为协同不足并驳回。

七、有条件批准约束
7家有条件批准平台共生成27项约束，平均每家3.86项；履约6项、财务6项、成本4项、流量7项、协同4项，分类合计27项。P-10、P-12、P-17各5项约束，P-06为4项，P-05和P-14各3项，P-04为2项。交付物须保留逐平台五维分、否决项、经济测算、协同指数、最终决策、审批路由、主责岗位、SLA、截止日、约束条件和执行动作；所有计数、金额、占比和勾稽差必须为0。"""

steps=[
 "锁定口径：以2026-12-15 18:00为冻结时点，确认本题只覆盖18个新市场平台首次入驻申请；评分权重、否决项、门槛、路由和SLA以附件01为准。",
 "复算尽调评分：逐平台提取D1~D5，按25%/20%/20%/15%/20%加权汇总，保留2位，输出总分、分数档、最低/批准门槛命中和维度均值。",
 "逐项核查否决：将18×5=90项核查按平台与H1~H5归集，识别6次命中和5家受影响平台，验证通过84+命中6=90。",
 "执行分档路由：按否决优先、最低门槛、批准门槛顺序判定批准/有条件批准/驳回，并将驳回首因互斥归为硬性否决、评分不足或协同不足。",
 "复算经济与协同：逐项计算变动成本率、变动成本额、月贡献额、盈亏平衡GMV、回本周期和协同指数，核对经济桥接差为0。",
 "设定约束并闭合：为有条件批准平台生成履约、财务、成本、流量、协同约束，输出路由、岗位、SLA和截止日；复核18家、90项否决、三档决策、占比、首因和约束计数全部闭合。",
]

rubrics=[
 ["批量对象与题边界识别正确","必须明确本题是18个新市场平台首次入驻审批批量；不得混入存量渠道续约、条件变更或KA线下连锁进场审批","题边界决定审批对象、证据口径和路由规则；本题不是续约变更或线下KA进场题","附件01审批任务书、附件05协同与区隔、交付物核验说明","18个平台、首次入驻、批量审批；对象数容差±0","允许在背景中比较其他渠道场景，但最终数据不得混入非本题对象","把存量续约条件、KA进场费或铺货SKU组合当作本题审批对象——场景识别失败"],
 ["五维尽调评分复算正确","D1~D5按25%/20%/20%/15%/20%加权；18家总分最低67.30、最高86.30、均值75.97；总分合计1367.45","尽调总分是门槛路由的核心输入，权重或舍入错误会改变分档","附件02尽调评分清单、交付物尽调评分复算","权重合计100.000000%；总分容差±0.01，均值容差±0.01","允许调整列顺序，但五维分项、权重和逐平台总分必须可追溯","只用简单平均、漏掉权重、把单项分当总分或用银行家舍入——评分错误"],
 ["硬性否决逐项核查正确","18×5=90项核查；84项通过、6项命中、5家受影响；H1/H2/H3/H4/H5命中为1/1/1/1/2","硬性否决是一票阻断机制，必须逐项核查而非只给平台级结论","附件03否决项核查台账、交付物硬性否决核验","命中平台为P-08/P-09/P-11/P-15/P-18；P-15命中2项；计数容差±0","允许改变证据表述，但否决项代码、命中次数和平台归属必须一致","只写‘合规不通过’、不逐项列H1~H5，或漏掉P-15第二项命中——否决核验失败"],
 ["否决优先与高分覆盖判例正确","P-08总分82.10、P-11协同83.00、P-18总分81.15，均因否决命中驳回；任何高分或高协同不得覆盖否决","审批治理中硬阻断优先于商业吸引力，顺序错误会产生错误批准","附件01否决与路由、交付物审批决策明细/硬性否决核验","3个高分或高协同覆盖判例全部驳回，容差±0","允许补充风险说明，但最终决策必须是否决优先","先批准再提示合规风险，或把否决项当普通扣分——优先级错误"],
 ["审批分档与路由判定正确","批准4家、有条件批准7家、驳回7家；批准=P-01/P-02/P-03/P-13，有条件=P-04/P-05/P-06/P-10/P-12/P-14/P-17，驳回=P-07/P-08/P-09/P-11/P-15/P-16/P-18","分档决定审批链、SLA和是否提交合作审批，必须互斥闭合","附件01路由规则、交付物审批决策明细/统计闭合校验","三档占比22.222222%/38.888889%/38.888889%；合计18家，容差±0","允许使用等价表头，但三档名称、成员、路由和互斥关系不得改变","把评分70分以上一律批准、漏判协同门槛或让平台同时属于两档——路由错误"],
 ["驳回首因互斥归类正确","7家驳回中硬性否决5家、评分不足1家、协同不足1家；P-07为评分不足，P-16为协同不足，P-15首因为硬性否决","首因用于反馈和补证路径，必须按否决→评分→协同优先级唯一归类","交付物审批决策明细/统计闭合校验","首因计数5/1/1且合计7，容差±0；P-15不得归为评分不足","允许列次要差距，但首因必须唯一并符合优先级","把多重原因并列为首因、漏掉P-16协同驳回或把P-15归为低分——首因错误"],
 ["经济测算与金额勾稽正确","预测月GMV合计8020000.00元、变动成本2329350.00元、固定成本1700000.00元、月贡献3990650.00元；桥接差0.00元","合作条件评估必须可财务复算，费率、贡献和固定成本不能割裂","附件04经济测算、交付物经济测算复核","汇总变动成本率29.044264%；回本周期最小2.44、最大6.98、均值3.70个月；金额容差±0.01","允许增加敏感性分析，但不得改变五项费率和桥接口径","只比较佣金率、漏算退货/营销/固定成本或金额桥接差非零——经济测算失败"],
 ["渠道组合与协同分析正确","协同指数最低53.05、最高87.10、均值74.51；高10家、中7家、低1家；P-02触达520千人/月按500封顶","协同分析识别增量与蚕食，防止重复开店侵蚀现有渠道","附件05组合协同矩阵、交付物组合协同分析","P-16重叠率50.000000%、蚕食率30.000000%、协同53.05并驳回；指数容差±0.01","允许增加市场层级图，但公式五项权重和500千人封顶不得改变","只看新增触达不看蚕食、未执行封顶或漏掉P-16低协同——协同分析失败"],
 ["有条件批准约束设定正确","7家有条件批准共27项约束；履约6、财务6、成本4、流量7、协同4；P-10/P-12/P-17各5项，P-06为4项，P-05/P-14各3项，P-04为2项","有条件批准的价值在于把差距转化为可执行约束，不能只写原则性要求","交付物条件约束与路由","分类合计27项、平均3.86项/家；计数容差±0","允许改写约束措辞，但触发维度、平台归属和数量必须一致","只写‘加强管理’、不区分约束类型或把约束套用到批准/驳回平台——约束设定失败"],
 ["统计闭合、精度、日期与公式交付正确（加分项）","18平台、90项评分、90项否决、三档决策、五类约束、经济桥接、权重和占比闭合差均为0；百分比6位小数，日期转Excel serial，交付物保留真实公式与缓存","加分项考察审计级交付能力；公式和缓存决定审阅者能否追溯并复现","交付物统计闭合校验/审批决策明细/经济测算复核","公式缓存回读误差0；金额2位、百分比6位、闭合差0.00","允许增加更多校验视图，但不得破坏互斥分类、分母、精度或缓存","用静态文本冒充计算、百分比只保留2位、日期按文本拼接或勾稽差非零——不构成加分"],
]

spec={
 "tid":TID,"s2":"渠道战略与拓展工作流","s3":"提交渠道合作审批","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年母婴品牌渠道战略、新市场进入与平台合作审批经验，主导过东南亚、中东、拉美和欧洲多平台入驻评估；熟悉五维尽调评分、硬性否决逐项核查、渠道组合增量/蚕食分析、合作条件经济测算、批准/有条件批准/驳回分档路由和审批约束设计；能够把平台级证据台账转化为可审计、可复算、可执行的渠道合作审批底稿。",
 "prompt":prompt,
 "attach_list":"附件01_入驻审批任务书与评分规则.xlsx；附件02_候选平台尽调评分清单.xlsx；附件03_硬性否决项核查台账.xlsx；附件04_合作条件与经济测算.xlsx；附件05_渠道组合与协同分析.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为新市场平台入驻审批不是单一评分表排序。附件01固化五维权重、门槛、否决优先、路由和SLA；附件02提供18个平台D1~D5尽调评分及证据；附件03提供18×5=90项硬性否决逐项核查；附件04提供费率、固定成本、GMV和一次性投入等合作条件经济数据；附件05提供重叠率、蚕食率、新增触达、履约协同和战略协同输入。缺任一附件，总分、否决、经济、协同、分档路由或约束设定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"新市场平台入驻审批决策报告.xlsx（deliverables/，9个工作表：审批结论总览/尽调评分复算/硬性否决核验/经济测算复核/组合协同分析/审批决策明细/条件约束与路由/统计闭合校验/核验说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出冻结时点、权重、门槛、决策分布和核心金额；评分表复算18家五维加权总分；否决表保留90项逐项核查与平台汇总；经济表复算变动成本、贡献、盈亏平衡和回本周期；协同表复算组合增量指数；决策明细给出三档、首因、路由、岗位、SLA和截止日；约束表列明27项有条件批准约束；统计表闭合平台数、评分项、否决项、经济桥接、权重、占比和首因；说明表保存口径与本题边界。该底稿是渠道扩张委员会审批、风控合规会签和驳回反馈的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道战略分析师"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="渠道合作条件评估与评分 \\|\\|\\| 硬性否决条件逐项核查 \\|\\|\\| 审批决策分档与路由判定 \\|\\|\\| 有条件批准约束设定 \\|\\|\\| 渠道组合与协同分析 [5/5]"
task_md=f'''---
title: 提交渠道合作审批 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交渠道合作审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 提交渠道合作审批 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2027Q1新市场平台入驻审批批量。冻结时点为2026-12-15 18:00，对象是18个新市场平台首次入驻申请。任务链路为五维尽调评分→硬性否决逐项核查→批准/有条件批准/驳回分档路由→合作条件经济测算→渠道组合协同分析→有条件批准约束设定→审批执行队列与闭合校验。

## 与同波其他题区隔

- 本题只做**新市场平台首次入驻批量审批**，对象是候选新平台。
- 不做存量渠道续约与条件变更审批，不比较续约/退出，也不测算扣点或账期变化对存量合作的影响。
- 不做KA线下连锁渠道审批，不处理进场费、线下账期、扣点结构或铺货SKU组合。
- 核心证据是五维尽调评分、H1~H5硬性否决、合作条件经济测算、渠道组合协同和审批路由。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`。能力选项原文为旧格式，本包写入剥掉后缀的5项原文，由构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 平台：18个；五维评分项：90项；硬性否决核查：90项。
- 最终决策：批准{CNT["批准"]}、有条件批准{CNT["有条件批准"]}、驳回{CNT["驳回"]}，合计{sum(CNT.values())}。
- 驳回首因：硬性否决{REJECT_REASON_CNT["硬性否决"]}、评分不足{REJECT_REASON_CNT["评分不足"]}、协同不足{REJECT_REASON_CNT["协同不足"]}，合计{CNT["驳回"]}。
- 尽调总分：最低{SCORE_MIN_V:.2f}、最高{SCORE_MAX_V:.2f}、均值{SCORE_AVG:.2f}；高{SCORE_BAND_CNT["高"]}/中{SCORE_BAND_CNT["中"]}/低{SCORE_BAND_CNT["低"]}。
- 否决：90项中通过{VETO_PASS_TOTAL}、命中{VETO_HIT_TOTAL}，影响{VETO_AFFECTED}家；H1/H2/H3/H4/H5=1/1/1/1/2。
- 经济：GMV {ECO["gmv"]:.2f}元、变动成本{ECO["variable"]:.2f}元、固定成本{ECO["fixed"]:.2f}元、月贡献{ECO["contribution"]:.2f}元，桥接差0.00元。
- 协同：指数最低{SYNERGY_MIN_V:.2f}、最高{SYNERGY_MAX_V:.2f}、均值{SYNERGY_AVG:.2f}；高{SYNERGY_BAND_CNT["高"]}/中{SYNERGY_BAND_CNT["中"]}/低{SYNERGY_BAND_CNT["低"]}。
- 约束：有条件批准{CONDITIONAL_TOTAL}家，共{CONSTRAINT_TOTAL}项约束；履约{CONSTRAINT_TYPE_CNT["履约约束"]}/财务{CONSTRAINT_TYPE_CNT["财务约束"]}/成本{CONSTRAINT_TYPE_CNT["成本约束"]}/流量{CONSTRAINT_TYPE_CNT["流量约束"]}/协同{CONSTRAINT_TYPE_CNT["协同约束"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_入驻审批任务书与评分规则.xlsx、附件02_候选平台尽调评分清单.xlsx、附件03_硬性否决项核查台账.xlsx、附件04_合作条件与经济测算.xlsx、附件05_渠道组合与协同分析.xlsx
- `deliverables/`（1）：新市场平台入驻审批决策报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 提交渠道合作审批 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 提交渠道合作审批

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 提交渠道合作审批 |
| 场景 | 新市场平台入驻审批批量：五维尽调评分、硬性否决逐项核查、批准/有条件/驳回分档路由 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：渠道合作条件评估与评分、硬性否决条件逐项核查、审批决策分档与路由判定、有条件批准约束设定、渠道组合与协同分析。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-12-15 18:00；对象：18个新市场平台首次入驻申请。
- 五维权重：D1 25%、D2 20%、D3 20%、D4 15%、D5 20%。
- 否决项：H1平台经营资质无效、H2母婴品类准入缺失、H3支付结算牌照异常、H4品牌保护机制缺失、H5数据跨境合规未通过。
- 路由：任一否决命中、总分<70或协同<55均驳回；无否决且总分≥80、协同≥65为批准；其余达到最低门槛者为有条件批准。
- SLA：批准5天、有条件批准8天、驳回3天，按冻结日加自然日。

## 与同波题目的实质区隔

本题是“提交渠道合作审批”下的**新市场平台首次入驻批量审批**。姊妹题一为存量渠道续约与条件变更审批，关注扣点/账期变化、协同分析和续约 vs 退出对比；姊妹题二为KA线下连锁渠道审批，关注进场费、账期、扣点结构和铺货SKU组合。本题不处理存量续约，也不处理KA线下连锁进场；所有证据、结论和路由均只针对新市场平台入驻候选批次。

## 关键数字（stats.json实算）

- 决策：批准{CNT["批准"]}、有条件批准{CNT["有条件批准"]}、驳回{CNT["驳回"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：批准={ids_text["批准"]}；有条件={ids_text["有条件批准"]}；驳回={ids_text["驳回"]}。
- 驳回首因：硬性否决{REJECT_REASON_CNT["硬性否决"]}（{reject_ids["硬性否决"]}）、评分不足{REJECT_REASON_CNT["评分不足"]}（{reject_ids["评分不足"]}）、协同不足{REJECT_REASON_CNT["协同不足"]}（{reject_ids["协同不足"]}）。
- 评分：18×5=90项；总分合计{SCORE_SUM:.2f}、均值{SCORE_AVG:.2f}、最低{SCORE_MIN_V:.2f}、最高{SCORE_MAX_V:.2f}、样本标准差{SCORE_STDEV:.2f}。
- 否决：90项=通过{VETO_PASS_TOTAL}+命中{VETO_HIT_TOTAL}；影响{VETO_AFFECTED}家；类型命中H1/H2/H3/H4/H5=1/1/1/1/2。
- 经济：GMV {ECO["gmv"]:.2f}元=变动成本{ECO["variable"]:.2f}+固定成本{ECO["fixed"]:.2f}+月贡献{ECO["contribution"]:.2f}；汇总变动成本率{pct6(ECO["variable_rate"])}。
- 回本：最小{min(PAYBACKS):.2f}个月、最大{max(PAYBACKS):.2f}个月、均值{float(PAYBACK_AVG):.2f}个月；一次性投入{ECO["onboarding"]:.2f}元。
- 协同：均值{SYNERGY_AVG:.2f}、最低{SYNERGY_MIN_V:.2f}、最高{SYNERGY_MAX_V:.2f}；高{SYNERGY_BAND_CNT["高"]}/中{SYNERGY_BAND_CNT["中"]}/低{SYNERGY_BAND_CNT["低"]}。
- 约束：{CONSTRAINT_TOTAL}项；履约{CONSTRAINT_TYPE_CNT["履约约束"]}、财务{CONSTRAINT_TYPE_CNT["财务约束"]}、成本{CONSTRAINT_TYPE_CNT["成本约束"]}、流量{CONSTRAINT_TYPE_CNT["流量约束"]}、协同{CONSTRAINT_TYPE_CNT["协同约束"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_入驻审批任务书与评分规则.xlsx、附件02_候选平台尽调评分清单.xlsx、附件03_硬性否决项核查台账.xlsx、附件04_合作条件与经济测算.xlsx、附件05_渠道组合与协同分析.xlsx
- deliverables/：新市场平台入驻审批决策报告.xlsx（{len(wb.sheetnames)}表）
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
    for pth in dict.fromkeys(paths):
        if pth.endswith('.xlsx'):
            with zipfile.ZipFile(pth) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(pth,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(pth,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"batch_close":BATCH_CLOSE.isoformat(),
 "score_min_threshold":float(SCORE_MIN),"score_approve_threshold":float(SCORE_APPROVE),"synergy_min_threshold":float(SYNERGY_MIN),"synergy_approve_threshold":float(SYNERGY_APPROVE),
 "weights":{code:float(weight) for code,_n,weight in DIMENSIONS},"platform_summary":{p["id"]:dict(name=p["name"],market=p["market"],score=float(p["score_total"]),score_band=p["score_band"],synergy=float(p["synergy_index"]),synergy_band=p["synergy_band"],veto_hits=list(p["veto_hits"]),result=p["result"],reject_reason=p["reject_reason"],route=p["route"],owner=p["owner"],sla_days=p["sla_days"],due_date=p["due_date"].isoformat(),constraint_count=p["constraint_count"],constraints=p["constraints"],variable_rate=float(p["variable_rate"]),contribution=float(p["contribution"]),payback=float(p["payback"])) for p in PVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"veto_hits":VETO_HIT_TOTAL,"constraint_total":CONSTRAINT_TOTAL,"contribution_total":stats["contribution_total"]},ensure_ascii=False))
