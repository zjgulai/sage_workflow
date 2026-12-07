#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037528410853156 常规滚动周期需求调整申请受理与审批判定（P1 组二变体B）。"""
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

TID = "7709037528410853156"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BATCH = "OPS-2027-03"
CYCLE_NAME = "2027年3月滚动计划周期"
MONTHS = ["2027-04", "2027-05", "2027-06", "2027-07", "2027-08", "2027-09"]
ACT_MONTHS = ["2026-10", "2026-11", "2026-12", "2027-01", "2027-02", "2027-03"]
SUBMIT_OPEN, SUBMIT_CLOSE = date(2027, 2, 24), date(2027, 3, 4)
JUDGE_DATE = date(2027, 3, 6)
AMP_LIMIT = Decimal("0.15")
L1_MAX, L2_MAX = Decimal("0.05"), Decimal("0.12")
TREND_THRESHOLD = Decimal("0.03")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def rnd_unit(x):
    return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# SKU 主数据：id, 名称, 品类, 基线需求[2027-04..09](件), 近6月实际销量[2026-10..2027-03](件)
SKU_ROWS = [
 ("S01","爱睿悠幼儿配方奶粉3段850g","奶粉",[620,640,660,680,700,720],[560,580,600,630,650,670]),
 ("S02","绒守纸尿裤XL码44片","纸尿裤",[880,900,920,940,960,980],[800,820,840,870,890,910]),
 ("S03","晚棠婴儿湿巾80抽*6","湿巾",[1500,1480,1520,1550,1500,1580],[1500,1520,1480,1510,1490,1530]),
 ("S04","谷芽米粉婴儿辅食225g","辅食",[430,450,470,490,510,530],[420,430,440,431,441,451]),
 ("S05","沐光婴儿洗发沐浴二合一300ml","洗护",[380,400,420,440,460,480],[380,390,400,420,430,440]),
 ("S06","云朵恒温睡袋1-3岁","寝具",[320,340,360,380,400,420],[310,330,350,290,300,310]),
 ("S07","初见婴儿纯棉连体衣66码","服饰",[260,280,300,320,340,360],[265,285,305,268,288,308]),
 ("S08","禾语有机藜麦粉500g","辅食",[350,370,390,410,430,450],[350,360,370,320,330,340]),
 ("S09","安朵婴儿益生菌滴剂5mL*20","营养保健",[410,430,450,470,490,510],[410,420,430,450,460,470]),
 ("S10","绵云纸尿裤L码40片","纸尿裤",[700,720,740,760,780,800],[700,720,740,705,725,745]),
 ("S11","朵语婴儿磨牙棒6支","辅食",[240,250,260,270,280,290],[240,250,260,210,220,230]),
 ("S12","暖阳婴儿润肤乳200ml","洗护",[330,350,370,390,410,430],[330,340,350,360,370,380]),
 ("S13","星尘恒温水壶600ml","喂养器具",[280,300,320,340,360,380],[280,290,300,260,270,280]),
 ("S14","棉朵有机棉口水巾5条装","用品",[520,540,560,580,600,620],[520,540,560,525,545,565]),
 ("S15","晚风婴儿防惊睡袋2-4岁","寝具",[290,310,330,350,370,390],[290,300,310,270,280,290]),
 ("S16","青禾婴儿藕粉300g","辅食",[460,480,500,520,540,560],[460,470,480,500,510,520]),
 ("S17","蜜桃婴儿洗衣液1L","洗护",[390,410,430,450,470,490],[390,400,410,395,405,415]),
 ("S18","云梯婴儿学步鞋3-6岁","服饰",[180,195,210,225,240,255],[180,190,200,165,175,185]),
 ("S19","初乳高钙奶粉3段800g","奶粉",[540,560,580,600,620,640],[540,560,580,590,610,630]),
 ("S20","森语婴儿安抚巾2条","用品",[470,490,510,530,550,570],[470,480,490,475,485,495]),
]

# 调整申请批次：id, sku, 目标月份, 调整类型, 幅度(小数), 依据类型, 佐证编号, 提交岗位, 提交日期, 申请摘要
APP_ROWS = [
 ("A-001","S01","2027-05","常规上调",0.045,"市场反馈","EV-101","预测运营专员","2027-02-24","Q2终端动销反馈高于基线预期"),
 ("A-002","S03","2027-06","常规下调",-0.030,"库存去化","EV-102","商品计划师","2027-02-24","渠道库存周转天数上升，去化提速"),
 ("A-003","S10","2027-07","常规上调",0.050,"渠道库存","EV-103","需求计划专员","2027-02-25","新渠道铺货计划确认，备货上调"),
 ("A-004","S14","2027-08","常规下调",-0.0425,"需求走弱","EV-104","销售与运营计划经理","2027-02-25","末端复购率连续两月下滑"),
 ("A-005","S07","2027-09","趋势修正",0.020,"市场反馈","EV-105","商品计划师","2027-02-26","秋装动销修正，微调上行"),
 ("A-006","S17","2027-04","常规下调",-0.050,"库存去化","EV-106","预测运营专员","2027-02-26","库存水位偏高，阶段性下调"),
 ("A-007","S20","2027-05","常规上调",0.015,"市场反馈","EV-107","需求计划专员","2027-02-27","礼盒装渠道试销反馈良好"),
 ("A-008","S04","2027-06","常规上调",0.040,"渠道库存","EV-108","商品计划师","2027-02-27","商超渠道新增陈列位"),
 ("A-009","S02","2027-04","常规上调",0.080,"促销计划","EV-109","销售与运营计划经理","2027-02-28","3月大促备货计划上调"),
 ("A-010","S05","2027-05","常规上调",0.095,"季节备货","EV-110","预测运营专员","2027-02-28","换季皮肤护理需求上行"),
 ("A-011","S12","2027-06","常规上调",0.110,"市场反馈","EV-111","商品计划师","2027-03-01","竞品缺货带来份额转移"),
 ("A-012","S16","2027-07","常规上调",0.120,"季节备货","EV-112","需求计划专员","2027-03-01","暑期辅食需求季节性上行"),
 ("A-013","S19","2027-08","常规上调",0.105,"新品爬坡","EV-113","销售与运营计划经理","2027-03-01","新段位口碑发酵，放量爬坡"),
 ("A-014","S09","2027-04","常规下调",-0.065,"需求走弱","EV-114","预测运营专员","2027-03-02","复购周期拉长，需求走弱"),
 ("A-015","S11","2027-05","常规下调",-0.080,"库存去化","EV-115","商品计划师","2027-03-02","临期批次去化，下调补货"),
 ("A-016","S13","2027-06","常规下调",-0.0725,"竞品分流","EV-116","供应链计划经理","2027-03-02","竞品新品分流，需求下修"),
 ("A-017","S06","2027-09","常规上调",0.135,"季节备货","EV-117","销售与运营计划经理","2027-03-03","冬季睡袋换季备货上调"),
 ("A-018","S15","2027-04","常规下调",-0.140,"库存去化","EV-118","预测运营专员","2027-03-03","春季品类库存去化，下调"),
 ("A-019","S01","2027-07","常规上调",0.150,"促销计划","EV-119","商品计划师","2027-03-03","中秋礼盒大促备货上调"),
 ("A-020","S02","2027-08","常规下调",-0.1325,"需求走弱","EV-120","需求计划专员","2027-03-03","大码纸尿裤渗透见顶，下修"),
 ("A-021","S03","2027-09","常规上调",0.060,"临时调拨","EV-121","预测运营专员","2027-03-03","跨仓临时调拨需求上调"),
 ("A-022","S06","2027-06","常规上调",0.070,"市场反馈","EV-122","商品计划师","2027-03-03","门店动销反馈偏强，上调"),
 ("A-023","S10","2027-08","临时冲量",0.090,"促销计划","EV-123","销售与运营计划经理","2027-03-04","临时冲量提报"),
 ("A-024","S16","2027-09","常规下调",-0.060,"市场反馈","EV-124","需求预测分析师","2027-03-04","动销放缓，下调"),
 ("A-025","S04","2027-04","常规下调",-0.055,"库存去化","EV-125","预测运营专员","2027-03-04","老品库存去化，下调老品"),
 ("A-026","S12","2027-05","常规上调",0.151,"促销计划","EV-126","商品计划师","2027-03-04","品牌日大促备货上调"),
 ("A-027","S19","2027-06","常规下调",-0.160,"库存去化","EV-127","预测运营专员","2027-03-04","渠道库存高位，下调"),
 ("A-028","S07","2027-08","常规上调",0.065,"市场反馈","EV-128","销售与运营计划经理","2027-03-04","门店反馈动销超预期"),
 ("A-029","S07","2027-08","常规下调",-0.040,"需求走弱","EV-129","商品计划师","2027-03-04","复核后下调备货"),
 ("A-030","S09","2027-10","常规上调",0.030,"渠道库存","EV-130","需求计划专员","2027-03-04","下月渠道铺货意向上调"),
]

TYPES = {"常规上调", "常规下调", "趋势修正"}
BASES = {"市场反馈", "渠道库存", "促销计划", "季节备货", "需求走弱", "库存去化", "竞品分流", "新品爬坡"}
UP_EXEMPT = {"促销计划", "季节备货", "新品爬坡"}
DOWN_EXEMPT = {"需求走弱", "库存去化", "竞品分流"}
RESULT_ORDER = ["合规受理", "不合规驳回", "超幅度转专项", "退回补正"]
LEVEL_ORDER = ["L1", "L2", "L3"]
TREND_ORDER = ["上升", "平稳", "下降"]
LEVEL_INFO = {
 "L1": ("需求计划专员", 2),
 "L2": ("供应链计划经理", 3),
 "L3": ("需求预测负责人", 5),
}
ACTION = {
 "合规受理": "按审批级别提交审批；审批通过后写入滚动计划并归档依据记录",
 "不合规驳回": "退回申请人；按核验意见修正后重新提交",
 "超幅度转专项": "转专项审批流程；本批次不予生效",
 "退回补正": "补正材料或合并重复申请后于窗口内重提",
}
PRIORITY = {"合规受理": 1, "退回补正": 2, "不合规驳回": 3, "超幅度转专项": 4}

# ---------- SKU 派生 ----------
SKUS = {}
for sid, name, cat, base, act in SKU_ROWS:
    first3, last3 = sum(act[:3]), sum(act[3:])
    chg = D(last3 - first3) / D(first3)
    trend = "上升" if chg >= TREND_THRESHOLD else ("下降" if chg <= -TREND_THRESHOLD else "平稳")
    SKUS[sid] = dict(id=sid, name=name, cat=cat, baseline=base, actuals=act,
                     first3=first3, last3=last3, chg=chg, trend=trend)
assert len(SKUS) == 20
TREND_CNT = Counter(s["trend"] for s in SKUS.values())
assert TREND_CNT == Counter({"上升": 7, "平稳": 7, "下降": 6}), TREND_CNT
BASELINE_TOTAL = sum(sum(s["baseline"]) for s in SKUS.values())

# ---------- 申请派生 ----------
EVID = {}
for i, (aid, sku, month, typ, rate, basis, evid, role, sdate, summary) in enumerate(APP_ROWS, 1):
    status = "失效" if evid == "EV-125" else "有效"
    EVID[evid] = dict(id=evid, sku=sku, basis=basis, date=dt(sdate) + timedelta(days=3),
                      summary=summary, status=status)
# 两条未被引用的失效佐证，保持台账真实性
EVID["EV-131"] = dict(id="EV-131", sku="S05", basis="促销计划", date=date(2026, 12, 18),
                      summary="去年双十一备货佐证，已过有效期", status="失效")
EVID["EV-132"] = dict(id="EV-132", sku="S11", basis="季节备货", date=date(2027, 1, 9),
                      summary="年前备货测算，窗口已关闭", status="失效")
assert len(EVID) == 32

APPS = []
pair_count = Counter((a[1], a[2]) for a in APP_ROWS)
for aid, sku, month, typ, rate, basis, evid, role, sdate, summary in APP_ROWS:
    rate_d = D(rate)
    sku_ok = sku in SKUS
    month_ok = MONTHS[0] <= month <= MONTHS[-1]
    fields_ok = all([aid, sku, month, typ, evid, role, sdate, summary]) and rate is not None
    conflict = pair_count[(sku, month)] > 1
    accept_ok = fields_ok and sku_ok and month_ok and not conflict
    k1 = typ in TYPES
    k2 = rate_d != 0 and abs(rate_d) <= AMP_LIMIT
    ev = EVID[evid]
    evid_match = ev["sku"] == sku and ev["basis"] == basis and ev["status"] == "有效"
    k3 = basis in BASES and evid_match
    trend = SKUS[sku]["trend"] if sku_ok else ""
    if rate_d > 0 and trend == "下降":
        k4 = basis in UP_EXEMPT
    elif rate_d < 0 and trend == "上升":
        k4 = basis in DOWN_EXEMPT
    else:
        k4 = True
    if not accept_ok:
        result, reason = "退回补正", ("同SKU同月重复申请" if conflict else ("目标月份超出滚动周期" if not month_ok else "SKU或字段无效"))
    elif abs(rate_d) > AMP_LIMIT:
        result, reason = "超幅度转专项", "幅度超出常规滚动周期±15%上限"
    elif not (k1 and k2 and k3 and k4):
        result, reason = "不合规驳回", "+".join(n for n, ok in (("类型", k1), ("幅度", k2), ("依据", k3), ("趋势", k4)) if not ok) + "要件未通过"
    else:
        result, reason = "合规受理", "四要件全部通过"
    level = ""
    if result == "合规受理":
        ar = abs(rate_d)
        level = "L1" if ar <= L1_MAX else ("L2" if ar <= L2_MAX else "L3")
    approver, sla = LEVEL_INFO.get(level, ("—", 0))
    due = JUDGE_DATE + timedelta(days=sla) if level else None
    month_idx = MONTHS.index(month) if month_ok else None
    baseline = SKUS[sku]["baseline"][month_idx] if (sku_ok and month_idx is not None) else None
    delta = rnd_unit(D(baseline) * rate_d) if baseline is not None else None
    adjusted = baseline + delta if delta is not None else None
    APPS.append(dict(id=aid, sku=sku, month=month, type=typ, rate=rate_d, basis=basis,
                     evid=evid, role=role, sdate=dt(sdate), summary=summary,
                     sku_ok=sku_ok, month_ok=month_ok, fields_ok=fields_ok, conflict=conflict,
                     accept_ok=accept_ok, k1=k1, k2=k2, k3=k3, k4=k4, trend=trend,
                     result=result, reason=reason, level=level, approver=approver, sla=sla,
                     due=due, baseline=baseline, adjusted=adjusted, delta=delta))
assert len(APPS) == 30
CNT = Counter(a["result"] for a in APPS)
assert {s: CNT[s] for s in RESULT_ORDER} == {"合规受理": 20, "不合规驳回": 5, "超幅度转专项": 2, "退回补正": 3}, CNT
LEVEL_CNT = Counter(a["level"] for a in APPS if a["result"] == "合规受理")
assert {s: LEVEL_CNT[s] for s in LEVEL_ORDER} == {"L1": 8, "L2": 8, "L3": 4}, LEVEL_CNT
KPASS = {k: sum(1 for a in APPS if a[k]) for k in ("k1", "k2", "k3", "k4")}
assert KPASS == {"k1": 29, "k2": 28, "k3": 28, "k4": 28}, KPASS
ACCEPT_N = sum(1 for a in APPS if a["accept_ok"])
assert ACCEPT_N == 27
EFFECTIVE = [a for a in APPS if a["result"] == "合规受理"]
assert len(EFFECTIVE) == 20 and len({(a["sku"], a["month"]) for a in EFFECTIVE}) == 20
EFF_BASE = sum(a["baseline"] for a in EFFECTIVE)
EFF_DELTA = sum(a["delta"] for a in EFFECTIVE)
EFF_ADJ = sum(a["adjusted"] for a in EFFECTIVE)
assert EFF_ADJ - EFF_BASE - EFF_DELTA == 0
CYCLE_ADJ_TOTAL = BASELINE_TOTAL + EFF_DELTA
TREND_APP_CNT = Counter(a["trend"] for a in APPS)
TYPE_CNT = Counter(a["type"] for a in APPS)
BASIS_CNT = Counter(a["basis"] for a in APPS)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, RATE2 = '0.00', '0.000000%', '#,##0', '0.00%'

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
         'COUNT':lambda *args: sum(1 for v in flatten(args) if isinstance(v,(int,float)) and not isinstance(v,bool)),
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
sheet_table(wb,"受理规则",f"{ENTITY} · {CYCLE_NAME}调整受理规则",["项目","内容"],[
 ["批次编号",BATCH],["滚动计划周期",CYCLE_NAME],["预测窗口","2027-04至2027-09共6个月"],["申请受理窗口","2027-02-24至2027-03-04"],
 ["受理判定时点","2027-03-06"],["常规幅度上限","|调整幅度|≤15.00%，0除外"],["趋势核验口径","近3月实际销量合计 vs 前3月，变化率≥+3.00%为上升、≤-3.00%为下降、其余为平稳"],
 ["合规核验要件","K1类型合规、K2幅度合规、K3依据合规、K4趋势合规"],["判定优先级","受理完整性→幅度边界→类型/依据/趋势合规"],
 ["结果类别","合规受理/不合规驳回/超幅度转专项/退回补正（互斥）"],["审批权限","L1≤5.00%需求计划专员；L2≤12.00%供应链计划经理；L3≤15.00%需求预测负责人；>15.00%转专项"],
],[26,112])
sheet_table(wb,"合规与审批矩阵",f"{ENTITY} · 合规核验与审批权限矩阵",["维度","口径","边界判例"],[
 ["K1调整类型","常规上调/常规下调/趋势修正","枚举外类型（如临时冲量）判未通过"],
 ["K2调整幅度","0<|幅度|≤15.00%","恰5.00%/12.00%/15.00%为边界值；15.10%与-16.00%超幅度转专项"],
 ["K3调整依据","依据类型在枚举内且佐证编号命中有效证据（SKU+依据类型匹配）","依据类型非法或佐证失效判未通过"],
 ["K4趋势合规","上调遇下降趋势、下调遇上升趋势时，依据须在豁免集内","豁免集：上调{促销计划,季节备货,新品爬坡}；下调{需求走弱,库存去化,竞品分流}"],
 ["受理判定","字段完整+SKU在基线台账+目标月份在窗口+同SKU同月无重复","同SKU同月多条申请全部退回补正；超周期月份退回补正"],
 ["审批分级","按|幅度|分级，恰5.00%归L1、恰12.00%归L2、恰15.00%归L3","L1专员2工作日/L2经理3工作日/L3负责人5工作日"],
],[16,80,64])
wb.save(os.path.join(ATT,"附件01_滚动计划调整受理规则与审批权限矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[[s["id"],s["name"],s["cat"]]+s["baseline"] for s in SKUS.values()]
sheet_table(wb,"需求基线台账",f"{ENTITY} · SKU需求基线预测台账（{CYCLE_NAME}）",
 ["SKU编号","SKU名称","品类","2027-04","2027-05","2027-06","2027-07","2027-08","2027-09"],rows,
 [10,34,10,10,10,10,10,10,10],{4:INT,5:INT,6:INT,7:INT,8:INT,9:INT},
 ["基线需求为模型基准预测，单位件/月；调整后需求仅对合规受理申请生效。"])
wb.save(os.path.join(ATT,"附件02_SKU需求基线预测台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"调整申请批次",f"{ENTITY} · {BATCH}常规需求调整申请批次明细",
 ["申请编号","SKU编号","目标月份","调整类型","调整幅度","依据类型","佐证编号","提交岗位","提交日期","申请摘要"],
 [[a["id"],a["sku"],a["month"],a["type"],float(a["rate"]),a["basis"],a["evid"],a["role"],a["sdate"],a["summary"]] for a in APPS],
 [10,10,11,11,10,12,10,16,12,52],{5:RATE2,9:"yyyy-mm-dd"},
 ["调整幅度以小数存储：0.0500=5.00%，正值上调、负值下调；本表为原始申请，不含受理与判定结果。"])
wb.save(os.path.join(ATT,"附件03_需求调整申请批次明细.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"历史销量趋势",f"{ENTITY} · SKU近6月实际销量趋势台账",
 ["SKU编号","SKU名称","2026-10","2026-11","2026-12","2027-01","2027-02","2027-03"],
 [[s["id"],s["name"]]+s["actuals"] for s in SKUS.values()],
 [10,34,10,10,10,10,10,10],{3:INT,4:INT,5:INT,6:INT,7:INT,8:INT},
 ["趋势方向由近3月合计与前3月合计计算：变化率≥+3.00%为上升、≤-3.00%为下降、其余为平稳。"])
sheet_table(wb,"调整依据佐证",f"{ENTITY} · 调整依据佐证台账",
 ["证据编号","SKU编号","依据类型","佐证日期","佐证摘要","状态"],
 [[e["id"],e["sku"],e["basis"],e["date"],e["summary"],e["status"]] for e in EVID.values()],
 [10,10,12,12,64,10],{4:"yyyy-mm-dd"},
 ["佐证状态=有效方可作为依据合规证据；失效或缺失佐证将导致K3未通过。"])
wb.save(os.path.join(ATT,"附件04_历史销量趋势与调整依据佐证台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"结果类别矩阵",f"{ENTITY} · 判定结果类别与后续动作矩阵",
 ["结果类别","适用条件","本批生效","后续动作","主责岗位"],
 [["合规受理","受理判定通过且K1~K4全部通过","是","按L1/L2/L3审批级别提交审批","需求计划专员/供应链计划经理/需求预测负责人"],
  ["不合规驳回","受理通过但K1/K3/K4任一未通过","否","退回申请人修正后重新提交","需求计划专员"],
  ["超幅度转专项","|幅度|>15.00%","否","转专项审批流程，本批不生效","供应链计划经理"],
  ["退回补正","受理判定未通过（字段/SKU/月份/冲突）","否","补正或合并后窗口内重提","预测运营专员"]],
 [14,52,10,48,32])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计与勾稽闭合口径",
 ["项目","口径","闭合要求"],
 [["申请计数","30条申请","受理判定通过+退回补正=30"],
  ["结果分布","合规受理/不合规驳回/超幅度转专项/退回补正互斥","四类合计=30"],
  ["审批分级","仅合规受理进入L1/L2/L3","L1+L2+L3=合规受理数"],
  ["合规核验","30条×4要件=120项","通过+未通过=120"],
  ["调整后需求","调整后=ROUND_HALF_UP(基线×(1+幅度),0)件","调整量=调整后-基线，勾稽差=0"],
  ["周期勾稽","全周期调整后需求=全周期基线+本批生效调整量合计","差异=0"]],
 [16,72,52])
wb.save(os.path.join(ATT,"附件05_判定矩阵与统计口径.xlsx"))

# ---------- deliverable ----------
DETAIL = "申请受理与合规核验"
wb=openpyxl.Workbook(); ws=wb.active; ws.title="受理结论总览"
ws.cell(1,1,f"{ENTITY} · {BATCH}常规需求调整受理与审批判定报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"批次编号",BATCH,None),(4,"滚动计划周期",CYCLE_NAME,None),(5,"预测窗口","2027-04至2027-09",None),
 (6,"申请受理窗口","2027-02-24至2027-03-04",None),(7,"受理判定时点",JUDGE_DATE,"yyyy-mm-dd"),
 (8,"常规幅度上限","±15.00%",None),(9,"趋势核验阈值","±3.00%（近3月vs前3月）",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
D_=f"'{DETAIL}'"
overview=[
 ["申请总数",(f"=COUNTA({D_}!A4:A33)",30),"本批次全部提报"],
 ["受理判定通过",(f'=COUNTIF({D_}!O4:O33,"通过")',27),"字段/SKU/月份/冲突四项前置"],
 ["退回补正",(f'=COUNTIF({D_}!O4:O33,"退回补正")',3),"含同SKU同月冲突2条、超周期1条"],
 ["合规受理",(f'=COUNTIF({D_}!T4:T33,"合规受理")',20),"K1~K4全部通过"],
 ["不合规驳回",(f'=COUNTIF({D_}!T4:T33,"不合规驳回")',5),"类型/依据/趋势要件未通过"],
 ["超幅度转专项",(f'=COUNTIF({D_}!T4:T33,"超幅度转专项")',2),"|幅度|>15.00%"],
 ["审批L1",(f'=COUNTIFS({D_}!T4:T33,"合规受理",{D_}!U4:U33,"L1")',8),"|幅度|≤5.00%"],
 ["审批L2",(f'=COUNTIFS({D_}!T4:T33,"合规受理",{D_}!U4:U33,"L2")',8),"5.00%<|幅度|≤12.00%"],
 ["审批L3",(f'=COUNTIFS({D_}!T4:T33,"合规受理",{D_}!U4:U33,"L3")',4),"12.00%<|幅度|≤15.00%"],
 ["本批生效调整",("=B15",20),"合规受理条数"],
 ["周期基线需求合计",("='受理说明与源数据快照'!$D$16+$E$16+$F$16+$G$16+$H$16+$I$16",None),"见统计勾稽"],
]
# 修正：周期基线合计用SUM跨20行
BASE_SNAP="'受理说明与源数据快照'!$D$16:$I$35"
overview[10]=["周期基线需求合计",(f"=SUM({BASE_SNAP})",BASELINE_TOTAL),"20SKU×6月基线"]
EFF_ADJ_F="'调整后需求计算'!F4:F33"; EFF_FLAG="'调整后需求计算'!H4:H33"
overview += [
 ["生效调整量合计",(f'=SUMIF({EFF_FLAG},"是",\'调整后需求计算\'!G4:G33)',EFF_DELTA),"合规受理20条"],
 ["调整后生效需求合计",(f'=SUMIF({EFF_FLAG},"是",\'调整后需求计算\'!F4:F33)',EFF_ADJ),"基线+调整量"],
 ["全周期调整后需求合计",(f"=B22+B23",CYCLE_ADJ_TOTAL),"基线合计+生效调整量"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=INT if j==2 else None)
autowidth(ws,[26,40,56]); wrap_all(ws,1)

# Detail sheet: 申请受理与合规核验
SNAP="'受理说明与源数据快照'"
SKU_RANGE=f"{SNAP}!$A$16:$I$35"
TREND_RANGE=f"{SNAP}!$A$39:$L$58"
EVID_RANGE=f"{SNAP}!$A$95:$F$126"
TENUM=f"{SNAP}!$B$130:$B$132"; BENUM=f"{SNAP}!$B$133:$B$140"
UPEX=f"{SNAP}!$B$141:$B$143"; DNEX=f"{SNAP}!$B$144:$B$146"
ws=wb.create_sheet(DETAIL)
headers=["申请编号","SKU编号","SKU名称","品类","目标月份","调整类型","调整幅度","依据类型","佐证编号","佐证SKU","佐证依据类型","佐证状态","佐证匹配","趋势方向","受理判定","K1类型合规","K2幅度合规","K3依据合规","K4趋势合规","最终结论","审批级别","审批岗位","SLA工作日","审批截止日"]
ws.cell(1,1,f"{ENTITY} · {BATCH}30条申请受理与合规核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,a in enumerate(APPS):
    row=idx+4; ev=EVID[a["evid"]]
    sku=SKUS[a["sku"]]
    vals=[
     a["id"],a["sku"],
     (f"=VLOOKUP(B{row},{SKU_RANGE},2,FALSE)",sku["name"]),
     (f"=VLOOKUP(B{row},{SKU_RANGE},3,FALSE)",sku["cat"]),
     a["month"],a["type"],float(a["rate"]),a["basis"],a["evid"],
     (f"=VLOOKUP(I{row},{EVID_RANGE},2,FALSE)",ev["sku"]),
     (f"=VLOOKUP(I{row},{EVID_RANGE},3,FALSE)",ev["basis"]),
     (f"=VLOOKUP(I{row},{EVID_RANGE},6,FALSE)",ev["status"]),
     (f'=IF(AND(J{row}=B{row},K{row}=H{row},L{row}="有效"),"匹配","不匹配")',"匹配" if (ev["sku"]==a["sku"] and ev["basis"]==a["basis"] and ev["status"]=="有效") else "不匹配"),
     (f"=VLOOKUP(B{row},{TREND_RANGE},12,FALSE)",a["trend"]),
     (f'=IF(OR(B{row}="",E{row}="",F{row}="",G{row}="",H{row}="",I{row}="",COUNTIF({SNAP}!$A$16:$A$35,B{row})=0,OR(E{row}<"2027-04",E{row}>"2027-09"),COUNTIFS($B$4:$B$33,B{row},$E$4:$E$33,E{row})>=2),"退回补正","通过")',"退回补正" if not a["accept_ok"] else "通过"),
     (f"=IF(COUNTIF({TENUM},F{row})>0,\"通过\",\"未通过\")","通过" if a["k1"] else "未通过"),
     (f"=IF(AND(G{row}<>0,ABS(G{row})<=0.15),\"通过\",\"未通过\")","通过" if a["k2"] else "未通过"),
     (f"=IF(AND(COUNTIF({BENUM},H{row})>0,M{row}=\"匹配\"),\"通过\",\"未通过\")","通过" if a["k3"] else "未通过"),
     (f'=IF(AND(G{row}>0,N{row}="下降"),IF(COUNTIF({UPEX},H{row})>0,"通过","未通过"),IF(AND(G{row}<0,N{row}="上升"),IF(COUNTIF({DNEX},H{row})>0,"通过","未通过"),"通过"))',"通过" if a["k4"] else "未通过"),
     (f'=IF(O{row}="退回补正","退回补正",IF(ABS(G{row})>0.15,"超幅度转专项",IF(OR(P{row}="未通过",Q{row}="未通过",R{row}="未通过",S{row}="未通过"),"不合规驳回","合规受理")))',a["result"]),
     (f'=IF(T{row}="合规受理",IF(ABS(G{row})<=0.05,"L1",IF(ABS(G{row})<=0.12,"L2","L3")),"—")',a["level"] if a["level"] else "—"),
     (f'=IF(U{row}="L1","需求计划专员",IF(U{row}="L2","供应链计划经理",IF(U{row}="L3","需求预测负责人","—")))',a["approver"]),
     (f'=IF(U{row}="L1",2,IF(U{row}="L2",3,IF(U{row}="L3",5,0)))',a["sla"]),
     (f'=IF(T{row}="合规受理",\'受理结论总览\'!$B$7+W{row},"—")',float(to_excel(a["due"])) if a["due"] else "—"),
    ]
    fmts={5:None,7:RATE2,9:None,15:None,16:None,17:None,18:None,19:None,20:None,21:None,22:None,23:INT,24:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1):
        val = v[1] if isinstance(v,tuple) else v
        exp = v[1] if isinstance(v,tuple) else v
        cell_val = v if isinstance(v,tuple) else v
        put(ws,row,j,cell_val,fmt=fmts.get(j))
autowidth(ws,[10,10,26,10,11,10,10,12,10,10,12,10,10,10,10,12,12,12,12,12,10,16,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 调整后需求计算
ws=wb.create_sheet("调整后需求计算")
ch=["申请编号","SKU编号","目标月份","基线需求","调整幅度","调整后需求","调整量","生效标记","勾稽差"]
ws.cell(1,1,f"{ENTITY} · 调整后需求计算与基线勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
MONTH_COL={"2027-04":4,"2027-05":5,"2027-06":6,"2027-07":7,"2027-08":8,"2027-09":9}
for idx,a in enumerate(APPS):
    row=idx+4
    if a["month_ok"]:
        vals=[a["id"],a["sku"],a["month"],
          (f"=VLOOKUP(B{row},{SKU_RANGE},{MONTH_COL[a['month']]},FALSE)",a["baseline"]),
          (f"='申请受理与合规核验'!G{row}",float(a["rate"])),
          (f"=D{row}+ROUND(D{row}*E{row},0)",a["adjusted"]),
          (f"=ROUND(D{row}*E{row},0)",a["delta"]),
          (f'=IF(\'申请受理与合规核验\'!T{row}="合规受理","是","否")',"是" if a["result"]=="合规受理" else "否"),
          (f"=ROUND(F{row}-D{row}-G{row},2)",0)]
    else:
        vals=[a["id"],a["sku"],a["month"],"超出周期",
          (f"='申请受理与合规核验'!G{row}",float(a["rate"])),"—","—",
          (f'=IF(\'申请受理与合规核验\'!T{row}="合规受理","是","否")',"否"),0]
    fmts={4:INT,5:RATE2,6:INT,7:INT,9:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,35,1,"合计",bold=True)
put(ws,35,4,(f"=SUMIF(H4:H33,\"是\",D4:D33)",EFF_BASE),fmt=INT,bold=True)
put(ws,35,6,(f"=SUMIF(H4:H33,\"是\",F4:F33)",EFF_ADJ),fmt=INT,bold=True)
put(ws,35,7,(f"=SUMIF(H4:H33,\"是\",G4:G33)",EFF_DELTA),fmt=INT,bold=True)
for row,(name,lf,lv,rf,rv,note) in enumerate([
 ("生效调整量闭合","=G35",EFF_DELTA,"=F35-D35",EFF_DELTA,"调整量=调整后-基线逐行成立"),
 ("勾稽差合计","=SUM(I4:I33)",0,"=0",0,"全部勾稽差=0"),
 ("生效条数",'=COUNTIF(H4:H33,"是")',20,"=COUNTIF('申请受理与合规核验'!T4:T33,\"合规受理\")",20,"与判定结论一致"),
 ("超出周期行数",'=COUNTIF(D4:D33,"超出周期")',1,"=1",1,"A-030目标月份2027-10超出窗口"),
],37):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[10,10,11,12,10,12,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

APP_ROW={a["id"]:i+4 for i,a in enumerate(APPS)}
D_="'申请受理与合规核验'"

# 审批权限分级核验
ws=wb.create_sheet("审批权限分级核验")
ws.cell(1,1,f"{ENTITY} · 审批权限分级核验与边界判例").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["审批级别","幅度区间（含边界）","审批岗位","SLA工作日","适用说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
rules=[["L1","幅度绝对值≤5.00%（含恰5.00%）","需求计划专员",2,"常规小幅调整，专员自批"],
       ["L2","幅度绝对值＞5.00%且≤12.00%（含恰12.00%）","供应链计划经理",3,"中等幅度调整，经理审批"],
       ["L3","幅度绝对值＞12.00%且≤15.00%（含恰15.00%）","需求预测负责人",5,"大幅调整，负责人审批"],
       ["专项","幅度绝对值＞15.00%","供应链计划经理",0,"超出常规滚动周期权限，转专项审批"]]
for i,row in enumerate(rules,4):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=INT if j==4 else None)
put(ws,9,1,"边界判例",bold=True); ws.merge_cells("A9:H9")
for j,h in enumerate(["判例类型","申请编号","关键幅度","期望级别/结论","实际级别/结论","核验","说明"],1): put(ws,10,j,h,bold=True,fill=HDR)
boundary=[
 ("幅度边界","A-003","恰5.00%","L1","U"),
 ("幅度边界","A-006","恰-5.00%","L1","U"),
 ("幅度边界","A-012","恰12.00%","L2","U"),
 ("幅度边界","A-019","恰15.00%","L3","U"),
 ("幅度越界","A-026","15.10%","超幅度转专项","T"),
 ("幅度越界","A-027","-16.00%","超幅度转专项","T"),
 ("批量冲突","A-028/A-029","S07·2027-08","退回补正","T"),
 ("周期越界","A-030","2027-10","退回补正","T"),
]
for i,(kind,aid,key,expect,col) in enumerate(boundary,11):
    ar=APP_ROW[aid.split("/")[0]]
    vals=[kind,aid,key,expect,(f"={D_}!{col}{ar}",{"L1":"L1","L2":"L2","L3":"L3","超幅度转专项":"超幅度转专项","退回补正":"退回补正"}[expect]),
          (f"=IF(D{i}=E{i},\"通过\",\"失败\")","通过"),(f"恰边界归低一级；{key}触发{expect}")]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j==4 else None)
put(ws,20,1,"逐申请级别复核",bold=True); ws.merge_cells("A20:H20")
for j,h in enumerate(["申请编号","SKU编号","调整幅度","最终结论","工作表级别","复核级别","核验","说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
for idx,a in enumerate(APPS):
    row=idx+22; ar=APP_ROW[a["id"]]
    vals=[
     (f"={D_}!A{ar}",a["id"]),
     (f"={D_}!B{ar}",a["sku"]),
     (f"={D_}!G{ar}",float(a["rate"])),
     (f"={D_}!T{ar}",a["result"]),
     (f"={D_}!U{ar}",a["level"] if a["level"] else "—"),
     (f'=IF({D_}!T{ar}="合规受理",IF(ABS({D_}!G{ar})<=0.05,"L1",IF(ABS({D_}!G{ar})<=0.12,"L2","L3")),"—")',a["level"] if a["level"] else "—"),
     (f'=IF(E{row}=F{row},"一致","不一致")',"一致"),
     a["reason"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=RATE2 if j==3 else INT if j==4 else None)
put(ws,53,1,"级别复核闭合",bold=True); ws.merge_cells("A53:D53")
for j,h in enumerate(["校验项","左侧值","右侧值","差异"],1): put(ws,54,j,h,bold=True,fill=HDR)
for row,(name,lf,lv,rf,rv) in enumerate([
 ("复核不一致行数",'=COUNTIF(G22:G51,"不一致")',0,"=0",0),
 ("合规受理复核数",'=30-COUNTIF(F22:F51,"—")',20,"=COUNTIF('申请受理与合规核验'!T4:T33,\"合规受理\")",20),
],55):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,12,12,14,12,12,10,56]); wrap_all(ws,1); ws.freeze_panes="A4"

# 需求调整依据记录
ws=wb.create_sheet("需求调整依据记录")
rh=["记录编号","申请编号","SKU编号","目标月份","调整类型","调整幅度","依据类型","佐证编号","佐证状态","趋势方向","受理判定","类型核验","幅度核验","依据核验","趋势核验","最终结论","审批级别","审批岗位","基线需求","调整后需求","调整量","记录状态"]
ws.cell(1,1,f"{ENTITY} · 需求调整依据记录输出（{BATCH}）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,a in enumerate(APPS):
    row=idx+4; ar=APP_ROW[a["id"]]
    vals=[
     (f'="JL-"&{D_}!A{ar}',"JL-"+a["id"]),
     (f"={D_}!A{ar}",a["id"]),(f"={D_}!B{ar}",a["sku"]),(f"={D_}!E{ar}",a["month"]),
     (f"={D_}!F{ar}",a["type"]),(f"={D_}!G{ar}",float(a["rate"])),(f"={D_}!H{ar}",a["basis"]),
     (f"={D_}!I{ar}",a["evid"]),(f"={D_}!L{ar}",EVID[a["evid"]]["status"]),(f"={D_}!N{ar}",a["trend"]),
     (f"={D_}!O{ar}","退回补正" if not a["accept_ok"] else "通过"),
     (f"={D_}!P{ar}","通过" if a["k1"] else "未通过"),(f"={D_}!Q{ar}","通过" if a["k2"] else "未通过"),
     (f"={D_}!R{ar}","通过" if a["k3"] else "未通过"),(f"={D_}!S{ar}","通过" if a["k4"] else "未通过"),
     (f"={D_}!T{ar}",a["result"]),(f"={D_}!U{ar}",a["level"] if a["level"] else "—"),(f"={D_}!V{ar}",a["approver"]),
     (f"='调整后需求计算'!D{ar}",a["baseline"] if a["baseline"] is not None else "超出周期"),
     (f"='调整后需求计算'!F{ar}",a["adjusted"] if a["adjusted"] is not None else "—"),
     (f"='调整后需求计算'!G{ar}",a["delta"] if a["delta"] is not None else "—"),
     (f'=IF({D_}!T{ar}="合规受理","已生效记录","不生效记录")',"已生效记录" if a["result"]=="合规受理" else "不生效记录")]
    fmts={6:RATE2,19:INT,20:INT,21:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[12,10,10,11,10,10,12,10,10,10,10,10,10,10,10,12,10,14,10,12,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 统计勾稽
ws=wb.create_sheet("统计勾稽")
ws.cell(1,1,f"{ENTITY} · 统计闭合与需求勾稽校验").font=TF; ws.merge_cells("A1:G1")
put(ws,3,1,"计数闭合校验",bold=True); ws.merge_cells("A3:G3")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
COUNT_CHECKS=[
 ("申请总数",f"=COUNTA({D_}!A4:A33)",30,"=30",30,"30条申请全覆盖"),
 ("受理判定闭合",f'=COUNTIF({D_}!O4:O33,"通过")+COUNTIF({D_}!O4:O33,"退回补正")',30,"=30",30,"通过27+退回3=30"),
 ("结果分布闭合",f'=COUNTIF({D_}!T4:T33,"合规受理")+COUNTIF({D_}!T4:T33,"不合规驳回")+COUNTIF({D_}!T4:T33,"超幅度转专项")+COUNTIF({D_}!T4:T33,"退回补正")',30,"=30",30,"20+5+2+3=30"),
 ("审批级别闭合",f'=COUNTIF({D_}!U4:U33,"L1")+COUNTIF({D_}!U4:U33,"L2")+COUNTIF({D_}!U4:U33,"L3")',20,f'=COUNTIF({D_}!T4:T33,"合规受理")',20,"L1+L2+L3=合规受理20"),
 ("K要件判定项",f"=COUNTA({D_}!P4:P33)*4",120,"=30*4",120,"30条×4要件=120"),
 ("K要件通过合计",f'=COUNTIF({D_}!P4:P33,"通过")+COUNTIF({D_}!Q4:Q33,"通过")+COUNTIF({D_}!R4:R33,"通过")+COUNTIF({D_}!S4:S33,"通过")',113,"=113",113,"29+28+28+28=113"),
 ("K要件未通过合计",f'=COUNTIF({D_}!P4:P33,"未通过")+COUNTIF({D_}!Q4:Q33,"未通过")+COUNTIF({D_}!R4:R33,"未通过")+COUNTIF({D_}!S4:S33,"未通过")',7,"=120-113",7,"1+2+2+2=7"),
 ("趋势方向闭合",f'=COUNTIF({D_}!N4:N33,"上升")+COUNTIF({D_}!N4:N33,"平稳")+COUNTIF({D_}!N4:N33,"下降")',30,"=30",30,"申请级趋势分布合计30"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(COUNT_CHECKS,5):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
put(ws,14,1,"分布统计",bold=True); ws.merge_cells("A14:G14")
put(ws,15,1,"类别",bold=True,fill=HDR); put(ws,15,2,"数量",bold=True,fill=HDR); put(ws,15,3,"占比",bold=True,fill=HDR); put(ws,15,4,"说明",bold=True,fill=HDR)
def dist_rows(start,items,col=None):
    for i,(name,cnt,share,note) in enumerate(items):
        r=start+i
        lf=f'=COUNTIF({col},"{name}")' if col else None
        put(ws,r,1,name)
        if lf: put(ws,r,2,(lf,cnt),fmt=INT); put(ws,r,3,(f"=B{r}/30",share),fmt=PCT6)
        else: put(ws,r,2,cnt,fmt=INT); put(ws,r,3,(f"=B{r}/30",share),fmt=PCT6)
        put(ws,r,4,note)
dist_rows(16,[(s,CNT[s],CNT[s]/30,"互斥结果类别") for s in RESULT_ORDER],f"{D_}!T4:T33")
put(ws,21,1,"审批级别分布",bold=True); ws.merge_cells("A21:D21")
for j,h in enumerate(["级别","数量","占全部申请","说明"],1): put(ws,22,j,h,bold=True,fill=HDR)
for i,s in enumerate(LEVEL_ORDER,23):
    put(ws,i,1,s); put(ws,i,2,(f'=COUNTIF({D_}!U4:U33,"{s}")',LEVEL_CNT[s]),fmt=INT); put(ws,i,3,(f"=B{i}/30",LEVEL_CNT[s]/30),fmt=PCT6); put(ws,i,4,LEVEL_INFO[s][0])
put(ws,27,1,"K要件通过数",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["要件","通过","未通过","通过率"],1): put(ws,28,j,h,bold=True,fill=HDR)
KN=[("K1类型合规","P"),("K2幅度合规","Q"),("K3依据合规","R"),("K4趋势合规","S")]
for i,(nm,col) in enumerate(KN,29):
    put(ws,i,1,nm); put(ws,i,2,(f'=COUNTIF({D_}!{col}4:{col}33,"通过")',KPASS[{"K1类型合规":"k1","K2幅度合规":"k2","K3依据合规":"k3","K4趋势合规":"k4"}[nm]]),fmt=INT)
    put(ws,i,3,(f'=COUNTIF({D_}!{col}4:{col}33,"未通过")',30-KPASS[{"K1类型合规":"k1","K2幅度合规":"k2","K3依据合规":"k3","K4趋势合规":"k4"}[nm]]),fmt=INT)
    put(ws,i,4,(f"=B{i}/30",KPASS[{"K1类型合规":"k1","K2幅度合规":"k2","K3依据合规":"k3","K4趋势合规":"k4"}[nm]]/30),fmt=PCT6)
put(ws,34,1,"需求勾稽校验",bold=True); ws.merge_cells("A34:G34")
for j,h in enumerate(["项目","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,35,j,h,bold=True,fill=HDR)
CALC="'调整后需求计算'"
REQ_CHECKS=[
 ("周期基线需求合计",f"=SUM({SNAP}!$D$16:$I$35)",BASELINE_TOTAL,"=SUM('受理说明与源数据快照'!$D$16:$I$35)",BASELINE_TOTAL,"20SKU×6月基线合计"),
 ("生效基线合计",f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!D4:D33)",EFF_BASE,f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!D4:D33)",EFF_BASE,"合规受理20条的基线"),
 ("生效调整量合计",f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!G4:G33)",EFF_DELTA,f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!G4:G33)",EFF_DELTA,"调整后-基线逐行成立"),
 ("生效调整后需求合计",f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!F4:F33)",EFF_ADJ,f"=SUMIF({CALC}!H4:H33,\"是\",{CALC}!F4:F33)",EFF_ADJ,"基线+调整量"),
 ("全周期调整后需求",f"=B36+B38",CYCLE_ADJ_TOTAL,f"=SUM({SNAP}!$D$16:$I$35)+SUMIF({CALC}!H4:H33,\"是\",{CALC}!G4:G33)",CYCLE_ADJ_TOTAL,"基线合计+生效调整量"),
 ("勾稽差合计",f"=SUM({CALC}!I4:I33)",0,"=0",0,"逐行勾稽差全为0"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(REQ_CHECKS,36):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
put(ws,43,1,"调整类型分布",bold=True); ws.merge_cells("A43:D43")
for j,h in enumerate(["调整类型","数量","占比","说明"],1): put(ws,44,j,h,bold=True,fill=HDR)
for i,t in enumerate(sorted(TYPE_CNT),45):
    put(ws,i,1,t); put(ws,i,2,(f'=COUNTIF({D_}!F4:F33,A{i})',TYPE_CNT[t]),fmt=INT); put(ws,i,3,(f"=B{i}/30",TYPE_CNT[t]/30),fmt=PCT6); put(ws,i,4,"含枚举外临时冲量1条")
put(ws,50,1,"幅度样本标准差",bold=True); put(ws,50,2,("=_xlfn.STDEV.S('申请受理与合规核验'!G4:G33)",float(__import__('statistics').stdev([float(a['rate']) for a in APPS]))),fmt=RATE2)
put(ws,50,3,"本批30条幅度（小数）样本标准差",bold=True)
autowidth(ws,[22,14,14,14,10,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 执行队列
ws=wb.create_sheet("执行队列")
eh=["申请编号","SKU编号","目标月份","调整幅度","最终结论","审批级别","审批岗位","SLA工作日","审批截止日","执行动作","优先级","队列状态"]
ws.cell(1,1,f"{ENTITY} · {BATCH}受理结果执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,a in enumerate(APPS):
    row=idx+4; ar=APP_ROW[a["id"]]
    vals=[
     (f"={D_}!A{ar}",a["id"]),(f"={D_}!B{ar}",a["sku"]),(f"={D_}!E{ar}",a["month"]),
     (f"={D_}!G{ar}",float(a["rate"])),(f"={D_}!T{ar}",a["result"]),(f"={D_}!U{ar}",a["level"] if a["level"] else "—"),
     (f"={D_}!V{ar}",a["approver"]),(f"={D_}!W{ar}",a["sla"]),(f"={D_}!X{ar}",float(to_excel(a["due"])) if a["due"] else "—"),
     (f'=IF({D_}!T{ar}="合规受理","按审批级别提交审批；审批通过后写入滚动计划并归档依据记录",IF({D_}!T{ar}="不合规驳回","退回申请人；按核验意见修正后重新提交",IF({D_}!T{ar}="超幅度转专项","转专项审批流程；本批次不予生效","补正材料或合并重复申请后于窗口内重提")))',ACTION[a["result"]]),
     (f'=IF({D_}!T{ar}="合规受理",1,IF({D_}!T{ar}="退回补正",2,IF({D_}!T{ar}="不合规驳回",3,4)))',PRIORITY[a["result"]]),
     (f'=IF({D_}!T{ar}="合规受理","待审批","已关闭")',"待审批" if a["result"]=="合规受理" else "已关闭")]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=RATE2 if j==4 else INT if j in (8,11) else "yyyy-mm-dd" if j==9 else None)
put(ws,35,1,"队列汇总",bold=True); ws.merge_cells("A35:L35")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,36,j,h,bold=True,fill=HDR)
QUEUE_CHECKS=[
 ("合规受理入队",'=COUNTIF(E4:E33,"合规受理")',20,f"=COUNTIF({D_}!T4:T33,\"合规受理\")",20,"20条进入审批队列"),
 ("待审批条数",'=COUNTIF(L4:L33,"待审批")',20,"=20",20,"与合规受理一致"),
 ("非受理关闭",'=COUNTIF(L4:L33,"已关闭")',10,"=30-20",10,"驳回/退回/转专项不进审批"),
 ("优先级1条数",'=COUNTIF(K4:K33,1)',20,f"=COUNTIF({D_}!T4:T33,\"合规受理\")",20,"合规受理为最高优先级"),
 ("审批截止日完整",f"=COUNT({D_}!X4:X33)",20,"=20",20,"合规受理均有数值截止日"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(QUEUE_CHECKS,37):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[10,10,11,10,12,10,16,10,12,56,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 受理说明与源数据快照（公式引用的固定区域）
ws=wb.create_sheet("受理说明与源数据快照")
ws.cell(1,1,f"{ENTITY} · {CYCLE_NAME}源数据快照与受理口径说明").font=TF; ws.merge_cells("A1:L1")
for i,(k,v) in enumerate([
 ("快照用途","本表为受理判定与核验公式的唯一数据源；SKU主数据、趋势台账、佐证台账、枚举白名单均固定于本表指定区域"),
 ("SKU主数据","$A$16:$I$35：20个SKU×(编号/名称/品类/2027-04至2027-09基线需求6列)，单位件/月"),
 ("趋势台账","$A$39:$L$58：20个SKU×(编号/名称/2026-10至2027-03实际销量6列/前3月合计/近3月合计/变化率/趋势方向)"),
 ("趋势口径","变化率=(近3月合计-前3月合计)/前3月合计；≥+3.00%上升、≤-3.00%下降、其余平稳"),
 ("佐证台账","$A$95:$F$126：32条佐证(编号/SKU/依据类型/日期/摘要/状态)；状态=有效方可作为K3证据"),
 ("枚举白名单","$B$130:$B$132调整类型、$B$133:$B$140依据类型、$B$141:$B$143上调趋势豁免、$B$144:$B$146下调趋势豁免"),
 ("受理窗口","申请受理窗口2027-02-24至2027-03-04；受理判定时点2027-03-06"),
 ("幅度上限","常规滚动周期调整幅度|幅度|≤15.00%且不为0；超出转专项审批"),
],3):
    put(ws,i,1,k,bold=True); put(ws,i,2,v); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=8)
# SKU 主数据 A15:I35
for j,h in enumerate(["SKU编号","SKU名称","品类","2027-04","2027-05","2027-06","2027-07","2027-08","2027-09"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS.values(),16):
    put(ws,i,1,s["id"]); put(ws,i,2,s["name"]); put(ws,i,3,s["cat"])
    for j,v in enumerate(s["baseline"],4): put(ws,i,j,v,fmt=INT)
# 趋势台账 A38:L58
for j,h in enumerate(["SKU编号","SKU名称","2026-10","2026-11","2026-12","2027-01","2027-02","2027-03","前3月合计","近3月合计","变化率","趋势方向"],1): put(ws,38,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS.values(),39):
    put(ws,i,1,s["id"]); put(ws,i,2,s["name"])
    for j,v in enumerate(s["actuals"],3): put(ws,i,j,v,fmt=INT)
    put(ws,i,9,s["first3"],fmt=INT); put(ws,i,10,s["last3"],fmt=INT)
    put(ws,i,11,float(s["chg"]),fmt=NUM2); put(ws,i,12,s["trend"])
# 申请批次快照 A60:J91
ws.cell(60,1,"申请批次快照（30条原始申请）").font=Font(bold=True)
for j,h in enumerate(["申请编号","SKU编号","目标月份","调整类型","调整幅度","依据类型","佐证编号","提交岗位","提交日期","申请摘要"],1): put(ws,61,j,h,bold=True,fill=HDR)
for i,a in enumerate(APPS,62):
    put(ws,i,1,a["id"]); put(ws,i,2,a["sku"]); put(ws,i,3,a["month"]); put(ws,i,4,a["type"])
    put(ws,i,5,float(a["rate"]),fmt=RATE2); put(ws,i,6,a["basis"]); put(ws,i,7,a["evid"])
    put(ws,i,8,a["role"]); put(ws,i,9,a["sdate"],fmt="yyyy-mm-dd"); put(ws,i,10,a["summary"])
# 佐证台账 A93:F126
ws.cell(93,1,"调整依据佐证台账（32条）").font=Font(bold=True)
for j,h in enumerate(["证据编号","SKU编号","依据类型","佐证日期","佐证摘要","状态"],1): put(ws,94,j,h,bold=True,fill=HDR)
for i,e in enumerate(EVID.values(),95):
    put(ws,i,1,e["id"]); put(ws,i,2,e["sku"]); put(ws,i,3,e["basis"]); put(ws,i,4,e["date"],fmt="yyyy-mm-dd")
    put(ws,i,5,e["summary"]); put(ws,i,6,e["status"])
# 枚举白名单 B130:B146
ws.cell(129,1,"枚举口径（白名单）").font=Font(bold=True)
for i,(label,vals) in enumerate([
 ("调整类型枚举（K1白名单）",["常规上调","常规下调","趋势修正"]),
 ("依据类型枚举（K3白名单）",["市场反馈","渠道库存","促销计划","季节备货","需求走弱","库存去化","竞品分流","新品爬坡"]),
 ("上调趋势豁免依据",["促销计划","季节备货","新品爬坡"]),
 ("下调趋势豁免依据",["需求走弱","库存去化","竞品分流"]),
]):
    r=130+i*3 if i<2 else 141+(i-2)*3
    put(ws,r,1,label,bold=True)
    for j,v in enumerate(vals): put(ws,r+j,2,v)
autowidth(ws,[12,34,12,12,12,12,12,12,12,12,12,40]); wrap_all(ws,1); ws.freeze_panes="A15"

# ---------- save + independent readback validation ----------
name="常规滚动周期需求调整受理与审批判定报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas==formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got==exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp))<1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Re-derive final conclusions from read-back cells.
det=wv[DETAIL]; calc=wv["调整后需求计算"]
for idx,a in enumerate(APPS):
    row=idx+4
    assert det.cell(row,20).value==a["result"],(a["id"],det.cell(row,20).value,a["result"])
    assert det.cell(row,21).value==(a["level"] if a["level"] else "—"),(a["id"],det.cell(row,21).value)
    if a["month_ok"]:
        assert calc.cell(row,6).value==a["adjusted"],(a["id"],calc.cell(row,6).value,a["adjusted"])
        assert calc.cell(row,7).value==a["delta"],(a["id"],calc.cell(row,7).value,a["delta"])
assert calc.cell(35,7).value==EFF_DELTA and calc.cell(35,4).value==EFF_BASE and calc.cell(35,6).value==EFF_ADJ
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached+=1
assert cached==formula_count,(cached,formula_count)

# ---------- stats, spec, docs, brand scan ----------
ids_text={s:"、".join(a["id"] for a in APPS if a["result"]==s) for s in RESULT_ORDER}
level_ids={s:"、".join(a["id"] for a in APPS if a["level"]==s) for s in LEVEL_ORDER}
reason_ids={}
for a in APPS:
    if a["result"]!="合规受理": reason_ids.setdefault(a["result"],[]).append(a["id"])
EVID_VALID=sum(1 for e in EVID.values() if e["status"]=="有效")
EVID_INVALID=len(EVID)-EVID_VALID
RATE_STDEV=float(__import__('statistics').stdev([float(a['rate']) for a in APPS]))
AMPS=[float(a['rate']) for a in APPS]
TODAY=date.today().isoformat()

stats_core={
 "application_total":len(APPS),"sku_total":len(SKUS),"month_total":len(MONTHS),"forecast_months":MONTHS,
 "cycle_window":f"{MONTHS[0]}至{MONTHS[-1]}","submit_window":f"{SUBMIT_OPEN.isoformat()}至{SUBMIT_CLOSE.isoformat()}","judge_date":JUDGE_DATE.isoformat(),
 "evidence_total":len(EVID),"evidence_valid":EVID_VALID,"evidence_invalid":EVID_INVALID,
 "accept_pass_total":ACCEPT_N,"accept_return_total":len(APPS)-ACCEPT_N,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:(ids_text[s].split("、") if ids_text[s] else []) for s in RESULT_ORDER},
 "result_pct6":{s:pct6(D(CNT[s])/D(len(APPS))) for s in RESULT_ORDER},
 "level_counts":{s:LEVEL_CNT[s] for s in LEVEL_ORDER},"level_ids":{s:(level_ids[s].split("、") if level_ids[s] else []) for s in LEVEL_ORDER},
 "level_info":{s:{"approver":LEVEL_INFO[s][0],"sla_days":LEVEL_INFO[s][1]} for s in LEVEL_ORDER},
 "k_evaluations":len(APPS)*4,"k_pass_counts":KPASS,"k_fail_counts":{k:len(APPS)-KPASS[k] for k in KPASS},
 "k_pass_total":sum(KPASS.values()),"k_fail_total":len(APPS)*4-sum(KPASS.values()),
 "trend_sku_counts":{s:TREND_CNT[s] for s in TREND_ORDER},"trend_app_counts":{s:TREND_APP_CNT[s] for s in TREND_ORDER},
 "type_counts":{k:TYPE_CNT[k] for k in sorted(TYPE_CNT)},"basis_counts":{k:BASIS_CNT[k] for k in sorted(BASIS_CNT)},
 "rate_min":min(AMPS),"rate_max":max(AMPS),"rate_mean":sum(AMPS)/len(AMPS),"rate_stdev":RATE_STDEV,
 "rate_boundary":[{"id":"A-003","rate":0.05,"level":"L1"},{"id":"A-006","rate":-0.05,"level":"L1"},{"id":"A-012","rate":0.12,"level":"L2"},{"id":"A-019","rate":0.15,"level":"L3"}],
 "over_limit":[{"id":"A-026","rate":0.151},{"id":"A-027","rate":-0.16}],
 "conflict_pair":["A-028","A-029"],"out_of_cycle":["A-030"],
 "baseline_total":BASELINE_TOTAL,"effective_baseline_total":EFF_BASE,"effective_delta_total":EFF_DELTA,
 "effective_adjusted_total":EFF_ADJ,"cycle_adjusted_total":CYCLE_ADJ_TOTAL,
 "application_detail":[{"id":a["id"],"sku":a["sku"],"month":a["month"],"type":a["type"],"rate":float(a["rate"]),
   "basis":a["basis"],"evid":a["evid"],"trend":a["trend"],"accept":a["accept_ok"],"k":{k:a[k] for k in ("k1","k2","k3","k4")},
   "result":a["result"],"reason":a["reason"],"level":a["level"] or None,"approver":a["approver"],"sla":a["sla"],
   "due":a["due"].isoformat() if a["due"] else None,"baseline":a["baseline"],"adjusted":a["adjusted"],"delta":a["delta"]} for a in APPS],
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(APPS),
 "accept_count":(ACCEPT_N+(len(APPS)-ACCEPT_N))-len(APPS),
 "k_evaluations":(sum(KPASS.values())+sum(len(APPS)-v for v in KPASS.values()))-len(APPS)*4,
 "level_vs_accepted":sum(LEVEL_CNT.values())-CNT["合规受理"],
 "adjusted_bridge":EFF_ADJ-EFF_BASE-EFF_DELTA,
 "cycle_bridge":CYCLE_ADJ_TOTAL-(BASELINE_TOTAL+EFF_DELTA),
 "evidence_split":(EVID_VALID+EVID_INVALID)-len(EVID),
 "effective_unique":len(EFFECTIVE)-len({(a["sku"],a["month"]) for a in EFFECTIVE}),
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="需求预测工作流是“需求计划与预测”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“模型基准预测形成且运营侧提交调整申请”启动，编排原子Skill并交付“经规则判定与审批的调整后需求预测及调整依据记录”。"
roles="需求计划专员、需求预测分析师、商品计划师、供应链计划经理、销售与运营计划经理、预测运营专员"
ability_options="需求调整申请受理与判定 ||| 调整类型/幅度/依据/趋势合规核验 ||| 调整后需求计算 ||| 审批权限分级 ||| 需求调整依据记录输出"

prompt=f"""你是{ENTITY}需求计划专员。{CYCLE_NAME}（{BATCH}）进入常规滚动周期调整申请受理环节：预测窗口为2027-04至2027-09共6个月，申请受理窗口2027-02-24至2027-03-04已关闭，受理判定时点为2027-03-06。需对本批30条SKU需求调整申请逐条受理、合规核验、审批分级并输出调整后需求与依据记录，形成《常规滚动周期需求调整受理与审批判定报告.xlsx》，供需求计划、供应链与商品计划岗位审批执行使用。

现提供：附件01滚动计划调整受理规则与审批权限矩阵；附件02 SKU需求基线预测台账（20个SKU×6个月基线需求）；附件03需求调整申请批次明细（30条原始申请，含SKU、目标月份、调整类型、幅度、依据类型、佐证编号、提交岗位与日期）；附件04历史销量趋势与调整依据佐证台账（SKU近6月实际销量、趋势口径、32条佐证及有效状态）；附件05判定矩阵与统计口径。

请完成：①受理判定——逐条核验字段完整性、SKU是否在基线台账、目标月份是否在2027-04至2027-09窗口内、同SKU同月是否重复申请，任一不满足即退回补正；②合规核验K1~K4——K1调整类型须在常规上调/常规下调/趋势修正枚举内，K2幅度|幅度|≤15.00%且不为0，K3依据类型在枚举内且佐证编号命中SKU与依据类型匹配且状态为有效的证据，K4趋势合规（上调遇下降趋势或下调遇上升趋势时依据须在对应豁免集内）；③结果判定优先级为受理判定→幅度边界→K1~K4合规，输出合规受理/不合规驳回/超幅度转专项/退回补正四类互斥结论；④审批分级——仅合规受理进入L1/L2/L3：|幅度|≤5.00%为L1需求计划专员2个工作日，≤12.00%为L2供应链计划经理3个工作日，≤15.00%为L3需求预测负责人5个工作日，审批截止日=受理判定时点+SLA；⑤调整后需求计算——调整量=ROUND_HALF_UP(基线需求×调整幅度,0)件，调整后需求=基线+调整量，勾稽差=调整后-基线-调整量须为0，仅合规受理生效；⑥依据记录与统计——输出每条申请的调整依据记录（含佐证状态、核验要件、结论、级别、审批岗位），并完成申请计数、结果分布、审批级别、K要件、趋势方向、调整类型与需求勾稽的闭合校验。

注意：本题做常规滚动周期调整申请的受理与审批判定，不做大促脉冲专项测算，也不执行库存或采购下单。所有需求单位为件/月，幅度以小数存储（0.0500=5.00%）；30条申请×4要件=120项判定必须闭合，受理判定通过数+退回补正数=30，合规受理+不合规驳回+超幅度转专项+退回补正=30，L1+L2+L3=合规受理数，所有数字须可由附件01~05独立复算。"""

golden=f"""《常规滚动周期需求调整受理与审批判定报告》目标结论
（{ENTITY} · {CYCLE_NAME} · {BATCH} · 受理判定时点{JUDGE_DATE.isoformat()}）

一、总体结论
本批30条SKU需求调整申请完成受理判定与K1~K4合规核验。受理判定通过27条、退回补正3条；最终结论为合规受理20条、不合规驳回5条、超幅度转专项2条、退回补正3条，四类互斥合计30条。合规受理按|幅度|分级为L1共8条、L2共8条、L3共4条，分别由需求计划专员、供应链计划经理、需求预测负责人在2/3/5个工作日内审批。

二、受理判定
字段完整、SKU在基线台账、目标月份在2027-04至2027-09窗口内、同SKU同月无重复为通过口径。退回补正3条：A-028与A-029同为S07·2027-08构成同SKU同月重复申请、全部退回；A-030目标月份2027-10超出滚动窗口、退回补正。其余27条受理判定通过。

三、合规核验（120项）
K1类型合规通过29条、未通过1条（A-023类型为枚举外“临时冲量”）；K2幅度合规通过28条、未通过2条（A-026幅度15.10%、A-027幅度-16.00%超±15%上限）；K3依据合规通过28条、未通过2条（A-021依据类型“临时调拨”不在枚举、A-025佐证EV-125状态失效）；K4趋势合规通过28条、未通过2条（A-022上调遇S06下降趋势且依据“市场反馈”不在上调豁免集、A-024下调遇S16上升趋势且依据“市场反馈”不在下调豁免集）。合计通过113项、未通过7项。

四、结果分类与边界判例
合规受理20条进入审批队列；不合规驳回5条（A-021/A-023/A-025要件未通过，A-022/A-024趋势要件未通过）；超幅度转专项2条（A-026、A-027，|幅度|>15%）；退回补正3条。边界判例：A-003恰5.00%、A-006恰-5.00%归L1，A-012恰12.00%归L2，A-019恰15.00%归L3；A-026为15.10%越界转专项。

五、调整后需求与勾稽
周期基线需求合计{BASELINE_TOTAL}件；20条合规受理的基线合计{EFF_BASE}件、生效调整量合计{EFF_DELTA}件、调整后生效需求合计{EFF_ADJ}件；全周期调整后需求合计{CYCLE_ADJ_TOTAL}件=基线合计+生效调整量。逐行调整量=ROUND_HALF_UP(基线×幅度,0)、调整后=基线+调整量、勾稽差=0，全部勾稽差合计为0。

六、依据记录与执行队列
每条申请输出调整依据记录（申请编号、SKU、月份、类型、幅度、依据类型、佐证编号与状态、趋势方向、受理判定、四要件核验、最终结论、审批级别、审批岗位、基线/调整后/调整量、记录状态）。执行队列按合规受理优先编排，20条待审批、10条已关闭；非受理结论不进入审批流。

七、交付要求
交付物含受理结论总览、申请受理与合规核验、调整后需求计算、审批权限分级核验、需求调整依据记录、统计勾稽、执行队列、受理说明与源数据快照8张工作表，真实公式含OOXML缓存。校验表须闭合30条申请、120项要件、32条佐证、20家SKU×6月基线、四类结论与L1/L2/L3分级，所有勾稽差为0。"""

steps=[
 "锁定口径：以2027-03-06为受理判定时点，预测窗口2027-04至2027-09，受理窗口2027-02-24至2027-03-04；受理规则、合规要件、豁免集与审批分级以附件01为准。",
 "复算受理判定：逐条核验字段完整性、SKU在基线台账、目标月份在窗口内、同SKU同月是否重复；任一不满足即退回补正，形成27通过+3退回的闭合。",
 "执行K1~K4合规核验：K1类型枚举、K2幅度±15%边界、K3依据枚举+佐证SKU/依据/有效状态匹配、K4趋势方向与豁免集；汇总120项判定与7项未通过。",
 "判定结果优先级：受理判定→幅度边界（>15%转专项）→K1~K4合规，输出合规受理/不合规驳回/超幅度转专项/退回补正四类互斥结论。",
 "审批分级与SLA：仅合规受理按|幅度|分L1/L2/L3，匹配审批岗位、SLA工作日与截止日=判定时点+SLA；恰5%/12%/15%边界归低一级。",
 "计算调整后需求：调整量=ROUND_HALF_UP(基线×幅度,0)、调整后=基线+调整量，仅合规受理生效；完成基线合计、生效调整量、调整后需求与全周期调整后需求勾稽。",
 "编制依据记录与闭合：输出每条申请的调整依据记录与执行队列，复核30申请、120要件、32佐证、四类结论、L1/L2/L3分级与需求勾稽差均为0。",
]

rubrics=[
 ["受理判定四要件完整且口径正确","30条申请均须完成受理判定：字段完整+SKU在基线台账+目标月份在2027-04至2027-09窗口+同SKU同月无重复；通过27条、退回补正3条，不得漏判或错分","受理判定是后续合规核验的前置门禁，字段/SKU/月份/冲突任一缺失都必须退回","附件01受理规则、附件03申请批次、交付物申请受理与合规核验","受理通过27+退回补正3=30，容差±0；退回含A-028/A-029同SKU同月冲突与A-030超周期","允许调整列顺序，但每条申请的受理判定与命中原因必须可追溯","只给结果分类不做受理前置判定，或把冲突/超周期混入合规驳回——受理判定失败"],
 ["K1~K4合规核验完整且要件口径正确","30条×4要件=120项判定，K1类型通过29、K2幅度通过28、K3依据通过28、K4趋势通过28，合计通过113、未通过7","四要件独立判定，类型/幅度/依据/趋势任一未通过即不合规，不能以总评替代逐项","附件01合规矩阵、附件04佐证台账、交付物申请受理与合规核验/统计勾稽","K1未通过1条(A-023临时冲量)、K2未通过2条(A-026/A-027超幅)、K3未通过2条(A-021临时调拨/A-025失效佐证)、K4未通过2条(A-022/A-024趋势冲突)，容差±0","允许合并展示要件，但每项通过/未通过与证据字段必须可复核","漏掉枚举外类型、失效佐证或趋势豁免集边界——要件核验错误"],
 ["结果分类优先级与互斥正确","判定优先级为受理判定→幅度边界→K1~K4合规；合规受理20、不合规驳回5、超幅度转专项2、退回补正3，四类互斥合计30","优先级决定边界案件归属：受理未过先退回、超幅度先转专项、要件未过才驳回，顺序不能颠倒","附件01判定优先级、附件05结果矩阵、交付物申请受理与合规核验","四类20+5+2+3=30；A-026/A-027为超幅度转专项而非驳回，容差±0","允许增设说明列，但四类结论必须互斥且与优先级一致","把超幅度并入不合规驳回、把冲突并入驳回或四类有重叠——分类错误"],
 ["审批权限分级边界正确","仅合规受理进入L1/L2/L3：|幅度|≤5.00%归L1需求计划专员2工作日、≤12.00%归L2供应链计划经理3工作日、≤15.00%归L3需求预测负责人5工作日；L1=8、L2=8、L3=4","恰5%/12%/15%为边界值归低一级，超15%不进常规审批；分级直接决定审批岗位与SLA","附件01审批权限、交付物审批权限分级核验","A-003/A-006恰±5%归L1、A-012恰12%归L2、A-019恰15%归L3；L1+L2+L3=20，容差±0","允许调整级别命名，但幅度区间、岗位、SLA必须与规则一致","边界值归高一级、非合规受理也分级或SLA与级别不匹配——分级错误"],
 ["调整后需求计算与勾稽正确","调整量=ROUND_HALF_UP(基线×幅度,0)、调整后需求=基线+调整量、勾稽差=调整后-基线-调整量=0；仅合规受理20条生效，基线按SKU×目标月份VLOOKUP取值","调整后需求是受理结论的落地值，必须与基线台账和幅度勾稽，非合规受理不生效","附件02基线台账、交付物调整后需求计算/统计勾稽","生效基线合计、调整量合计、调整后合计与全周期调整后需求闭合，勾稽差合计=0，容差±0件","允许改变列布局，但基线取值、ROUND_HALF_UP口径与生效范围不得变","用调整幅统一加减、把非合规受理也计入生效或勾稽差非零——计算错误"],
 ["需求调整依据记录输出完整","每条申请输出依据记录：申请编号、SKU、月份、类型、幅度、依据类型、佐证编号与状态、趋势方向、受理判定、K1~K4、最终结论、级别、岗位、基线/调整后/调整量、记录状态","依据记录是审计追溯载体，须把原始申请、佐证证据与判定结论逐条对应","附件03申请明细、附件04佐证台账、交付物需求调整依据记录","30条记录齐全；已生效记录20条、不生效记录10条，容差±0","允许增列佐证摘要或责任人，但证据编号与状态必须与台账一致","缺佐证状态、把失效佐证当有效或记录与申请不对应——依据记录失败"],
 ["统计闭合与精度正确","申请计数、受理判定、结果分布、审批级别、K要件、趋势方向、调整类型与需求勾稽全部闭合；百分比6位小数、需求为整数件、幅度为小数","审计报告必须可复算，闭合差和精度直接影响受理结论可信度","附件05统计口径、交付物统计勾稽/受理结论总览","30申请、120要件、32佐证、四类30、L1/L2/L3=8/8/4、勾稽差0，容差±0","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比保留不足6位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["执行队列与SLA编排正确","合规受理20条进入待审批队列并给出审批岗位、SLA与截止日；退回补正/驳回/转专项10条关闭不进审批；优先级与结论对应","执行队列把判定结论转化为可执行动作，SLA截止日=受理判定时点+对应工作日","交付物执行队列/审批权限分级核验","待审批20+已关闭10=30；优先级1条数=合规受理20，审批截止日20条齐全，容差±0","允许调整队列排序，但动作、优先级、岗位与截止日必须与结论一致","把非受理结论也排入审批、漏SLA或截止日计算错误——队列错误"],
 ["多源证据交叉判定正确","SKU基线、历史销量趋势、佐证台账须交叉复算；趋势方向由近3月合计vs前3月合计按±3%阈值判定，佐证须SKU+依据类型+有效状态三者匹配","多源交叉防止把失效佐证、错误SKU或错误趋势带入结论","附件02/04、交付物受理说明与源数据快照/申请受理与合规核验","SKU趋势分布上升7/平稳7/下降6；佐证32条=30条申请佐证+2条未引用失效佐证，容差±0","允许另设证据矩阵，但趋势阈值、佐证匹配三要素不得改变","直接采信申请自报依据、不核验佐证状态或SKU归属——证据判定错误"],
 ["受理运营洞察与改进建议（加分项）","提出至少1条基于实算结果的运营建议，如对15%~16%临界申请建立预审、对失效佐证建立有效期提醒、对同SKU同月冲突建立提交前查重","加分项考察把受理底稿转化为滚动计划运营改进的能力","交付物受理结论总览、执行队列、统计勾稽","建议必须引用具体申请编号、条数、幅度或比例，不得为空泛表述","允许其他等价洞察，如按审批级别分层预审或复盘趋势豁免命中","只复述结论、无数据支撑，或建议绕过合规核验直接放行——不构成加分"],
]

spec={
 "tid":TID,"s2":"需求预测工作流","s3":"记录需求调整依据","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"6年母婴零售需求计划与预测经验，主导过滚动周期SKU需求调整受理与S&OP协同；熟悉调整类型/幅度/依据/趋势四要件合规核验、±15%常规幅度边界、L1/L2/L3审批分级与SLA编排、基线×幅度调整后需求计算及依据记录审计；能够把申请批次与佐证台账转化为可复算、可审批、可追溯的受理判定报告。",
 "prompt":prompt,
 "attach_list":"附件01_滚动计划调整受理规则与审批权限矩阵.xlsx；附件02_SKU需求基线预测台账.xlsx；附件03_需求调整申请批次明细.xlsx；附件04_历史销量趋势与调整依据佐证台账.xlsx；附件05_判定矩阵与统计口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为常规滚动周期调整受理不是单表判定。附件01固化受理规则、K1~K4要件、豁免集、结果优先级与审批分级；附件02提供20个SKU×6个月的基线需求，作为受理判定与调整后需求计算的基准；附件03提供30条原始申请的类型、幅度、依据、佐证与提交信息；附件04提供SKU近6月实际销量、趋势口径与32条佐证有效状态；附件05提供结果类别矩阵与统计闭合口径。缺任一附件，受理判定、合规核验、审批分级或需求勾稽均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"常规滚动周期需求调整受理与审批判定报告.xlsx（deliverables/，8个工作表：受理结论总览/申请受理与合规核验/调整后需求计算/审批权限分级核验/需求调整依据记录/统计勾稽/执行队列/受理说明与源数据快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出批次、窗口、判定时点与总体结论；申请受理与合规核验保留30条×(受理判定+K1~K4+结论+级别+岗位+SLA+截止日)；调整后需求计算保留基线VLOOKUP、调整量、调整后需求与勾稽差；审批权限分级核验含规则表、边界判例与30条逐申请复核；需求调整依据记录输出30条审计记录；统计勾稽闭合计数、分布与需求桥接；执行队列给出动作、优先级、岗位与截止日；源数据快照保存SKU/趋势/佐证/枚举白名单。该底稿是审批流转与计划调整的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"需求计划专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="需求调整申请受理与判定 \\|\\|\\| 调整类型/幅度/依据/趋势合规核验 \\|\\|\\| 调整后需求计算 \\|\\|\\| 审批权限分级 \\|\\|\\| 需求调整依据记录输出 [5/5]"
task_md=f'''---
title: 记录需求调整依据（常规滚动受理判定） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录需求调整依据（常规滚动受理判定） · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 记录需求调整依据 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby {CYCLE_NAME}（{BATCH}）常规滚动周期调整申请受理。预测窗口2027-04至2027-09，申请受理窗口2027-02-24至2027-03-04已关闭，受理判定时点2027-03-06。任务链路为受理判定→K1~K4合规核验→结果分类→审批分级→调整后需求计算→依据记录输出→统计勾稽闭合。

## 与同波其他题区隔

- 本题是 P1 组二变体B（域名「需求计划与预测」），与 T1（组一变体A「需求计划、库存与补货」、大促脉冲上调）meta 本身不同且场景不同：T1做大促脉冲上调，本题做常规滚动周期受理判定。
- 本题只做**常规滚动周期调整申请的受理、合规核验、审批分级与依据记录**，不做大促专项测算、不执行库存或采购下单。
- 核心证据是受理四要件、K1~K4合规要件、±15%幅度边界、L1/L2/L3审批分级、基线×幅度调整后需求勾稽与佐证台账。
- 场景锚点为月度滚动计划周期批量受理，不是单一SKU预测调整或异常处置。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 申请：30条；受理判定通过{ACCEPT_N}、退回补正{len(APPS)-ACCEPT_N}。
- 结论：合规受理{CNT["合规受理"]}、不合规驳回{CNT["不合规驳回"]}、超幅度转专项{CNT["超幅度转专项"]}、退回补正{CNT["退回补正"]}，合计{sum(CNT.values())}。
- 审批分级：L1={LEVEL_CNT["L1"]}、L2={LEVEL_CNT["L2"]}、L3={LEVEL_CNT["L3"]}，合计{sum(LEVEL_CNT.values())}。
- K要件：120项，通过{sum(KPASS.values())}、未通过{120-sum(KPASS.values())}；K1~K4通过数{KPASS["k1"]}/{KPASS["k2"]}/{KPASS["k3"]}/{KPASS["k4"]}。
- 佐证：{len(EVID)}条，有效{EVID_VALID}、失效{EVID_INVALID}。
- 需求：周期基线合计{BASELINE_TOTAL}件；生效基线{EFF_BASE}件、调整量{EFF_DELTA}件、调整后{EFF_ADJ}件；全周期调整后{CYCLE_ADJ_TOTAL}件。
- 趋势（SKU）：上升{TREND_CNT["上升"]}、平稳{TREND_CNT["平稳"]}、下降{TREND_CNT["下降"]}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_滚动计划调整受理规则与审批权限矩阵.xlsx、附件02_SKU需求基线预测台账.xlsx、附件03_需求调整申请批次明细.xlsx、附件04_历史销量趋势与调整依据佐证台账.xlsx、附件05_判定矩阵与统计口径.xlsx
- `deliverables/`（1）：常规滚动周期需求调整受理与审批判定报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 记录需求调整依据（常规滚动受理判定） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录需求调整依据（常规滚动受理判定）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 记录需求调整依据 |
| 场景 | 常规滚动周期调整申请受理：30条申请受理判定、K1~K4合规核验、审批分级、调整后需求与依据记录 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：需求调整申请受理与判定、调整类型/幅度/依据/趋势合规核验、调整后需求计算、审批权限分级、需求调整依据记录输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 周期：{CYCLE_NAME}；预测窗口{MONTHS[0]}至{MONTHS[-1]}；受理窗口{SUBMIT_OPEN.isoformat()}至{SUBMIT_CLOSE.isoformat()}；判定时点{JUDGE_DATE.isoformat()}。
- 对象：30条申请、20个SKU、32条佐证、30×4=120项要件判定。
- 受理判定：字段完整+SKU在台账+月份在窗口+同SKU同月无重复；通过{ACCEPT_N}、退回{len(APPS)-ACCEPT_N}。
- 合规核验：K1类型枚举、K2幅度±15%、K3依据枚举+佐证匹配、K4趋势方向+豁免集。
- 结果优先级：受理判定→幅度边界→K1~K4；四类互斥：合规受理{CNT["合规受理"]}/不合规驳回{CNT["不合规驳回"]}/超幅度转专项{CNT["超幅度转专项"]}/退回补正{CNT["退回补正"]}。
- 审批分级：仅合规受理入L1/L2/L3，|幅度|≤5%/≤12%/≤15%对应专员2天/经理3天/负责人5天。
- 需求计算：调整量=ROUND_HALF_UP(基线×幅度,0)、调整后=基线+调整量、勾稽差=0，仅合规受理生效。

## 与同波题目的实质区隔

本题是“记录需求调整依据”P1组二变体B题（域名「需求计划与预测」）。与T1（组一变体A、大促脉冲上调）meta与场景均不同；与T3异常识别、T4调整执行不同，本题只做受理判定与审批分级，不做异常检测也不做预测值调整执行。判例类型为受理完整性、合规要件、幅度边界、审批分级与勾稽闭合。

## 关键数字（stats.json实算）

- 结论：合规受理{CNT["合规受理"]}、不合规驳回{CNT["不合规驳回"]}、超幅度转专项{CNT["超幅度转专项"]}、退回补正{CNT["退回补正"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：合规受理={ids_text["合规受理"]}；超幅度={ids_text["超幅度转专项"]}；退回={ids_text["退回补正"]}；不合规驳回={ids_text["不合规驳回"]}。
- 分级：L1={LEVEL_CNT["L1"]}（{level_ids["L1"]}）、L2={LEVEL_CNT["L2"]}、L3={LEVEL_CNT["L3"]}。
- 要件：通过{sum(KPASS.values())}、未通过{120-sum(KPASS.values())}，合计120；K1~K4通过{KPASS["k1"]}/{KPASS["k2"]}/{KPASS["k3"]}/{KPASS["k4"]}。
- 佐证：{len(EVID)}条=有效{EVID_VALID}+失效{EVID_INVALID}。
- 需求：基线{BASELINE_TOTAL}件；生效基线{EFF_BASE}、调整量{EFF_DELTA}、调整后{EFF_ADJ}；全周期调整后{CYCLE_ADJ_TOTAL}件。
- 趋势（SKU）：上升{TREND_CNT["上升"]}/平稳{TREND_CNT["平稳"]}/下降{TREND_CNT["下降"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_滚动计划调整受理规则与审批权限矩阵.xlsx、附件02_SKU需求基线预测台账.xlsx、附件03_需求调整申请批次明细.xlsx、附件04_历史销量趋势与调整依据佐证台账.xlsx、附件05_判定矩阵与统计口径.xlsx
- deliverables/：常规滚动周期需求调整受理与审批判定报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"batch":BATCH,"cycle_name":CYCLE_NAME,"judge_date":JUDGE_DATE.isoformat(),
 "amplitude_limit":float(AMP_LIMIT),"l1_max":float(L1_MAX),"l2_max":float(L2_MAX),"trend_threshold":float(TREND_THRESHOLD),
 "application_summary":{a["id"]:dict(sku=a["sku"],month=a["month"],type=a["type"],rate=float(a["rate"]),basis=a["basis"],evid=a["evid"],trend=a["trend"],accept=a["accept_ok"],k1=a["k1"],k2=a["k2"],k3=a["k3"],k4=a["k4"],result=a["result"],reason=a["reason"],level=a["level"] or None,approver=a["approver"],sla=a["sla"],due=a["due"].isoformat() if a["due"] else None,baseline=a["baseline"],adjusted=a["adjusted"],delta=a["delta"]) for a in APPS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"unit_rounding":"ROUND_HALF_UP to integer units","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"levels":stats["level_counts"],"k_pass_total":stats["k_pass_total"],"baseline_total":BASELINE_TOTAL,"cycle_adjusted_total":CYCLE_ADJ_TOTAL},ensure_ascii=False))

