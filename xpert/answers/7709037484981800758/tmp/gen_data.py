#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037484981800758 制定零售防损措施（仓储中心损耗防控）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037484981800758"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-09"
PERIOD_START, PERIOD_END = date(2026, 9, 1), date(2026, 9, 30)
COUNT_DATE = date(2026, 9, 30)
REPORT_BASE = date(2026, 10, 8)
DCS = [("DC-E1","华东仓"),("DC-S2","华南仓")]
CATS = ["奶粉辅食","纸尿裤","湿巾","洗护用品","母婴玩具","服饰"]
THRESH = {"奶粉辅食":0.006,"纸尿裤":0.008,"湿巾":0.008,"洗护用品":0.008,"母婴玩具":0.008,"服饰":0.008}
DC_RATE_GOOD, DC_RATE_WATCH = 0.005, 0.008
CAT_RATE_LIMIT = 0.008
SINGLE_EVENT_LIMIT = 3000.00
TYPE_CONC_LIMIT = 0.60
STAGE_SHARE_LIMIT = 0.50
ACCURACY_LIMIT = 0.99
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 核算单元：2 DC × 6 品类 = 12 单元 ----------
# uid, dc_code, dc, cat, outbound(出库金额), threshold(品类损耗率阈值)
UNIT_DEFS = [
 ("U01","DC-E1","华东仓","奶粉辅食",5200000.00,THRESH["奶粉辅食"]),
 ("U02","DC-E1","华东仓","纸尿裤",6100000.00,THRESH["纸尿裤"]),
 ("U03","DC-E1","华东仓","湿巾",3800000.00,THRESH["湿巾"]),
 ("U04","DC-E1","华东仓","洗护用品",2900000.00,THRESH["洗护用品"]),
 ("U05","DC-E1","华东仓","母婴玩具",2400000.00,THRESH["母婴玩具"]),
 ("U06","DC-E1","华东仓","服饰",1600000.00,THRESH["服饰"]),
 ("U07","DC-S2","华南仓","奶粉辅食",3400000.00,THRESH["奶粉辅食"]),
 ("U08","DC-S2","华南仓","纸尿裤",4200000.00,THRESH["纸尿裤"]),
 ("U09","DC-S2","华南仓","湿巾",2600000.00,THRESH["湿巾"]),
 ("U10","DC-S2","华南仓","洗护用品",1900000.00,THRESH["洗护用品"]),
 ("U11","DC-S2","华南仓","母婴玩具",1500000.00,THRESH["母婴玩具"]),
 ("U12","DC-S2","华南仓","服饰",900000.00,THRESH["服饰"]),
]
UNITS = {u[0]:dict(uid=u[0],dc_code=u[1],dc=u[2],cat=u[3],outbound=u[4],threshold=u[5]) for u in UNIT_DEFS}

# ---------- 损耗事件台账（破损/丢失，36 条） ----------
# eid, uid, date, type(破损/丢失), stage(入库/拣选/仓储/出库/运输), qty, price,
# root(根因归因), status(已定责/待核实/申诉中), audit(已立案/不适用), note
EVENT_DEFS = [
 ("L-001","U02","2026-09-03","破损","运输",12,400.00,"运输挤压","已定责","已立案","整托纸尿裤运输途中受潮破损，单笔超阈已立案"),
 ("L-002","U03","2026-09-04","破损","运输",8,325.00,"包装强度不足","已定责","不适用","湿巾整箱压损"),
 ("L-003","U04","2026-09-05","破损","运输",15,120.00,"搬运操作不当","已定责","不适用","洗护件跌落破损"),
 ("L-004","U05","2026-09-06","破损","运输",4,800.00,"运输挤压","已定责","已立案","玩具礼盒挤压变形，单笔超阈已立案"),
 ("L-005","U06","2026-09-07","破损","运输",25,60.00,"包装强度不足","已定责","不适用","服饰外箱破损"),
 ("L-006","U01","2026-09-08","破损","入库",5,1240.00,"搬运操作不当","已定责","已立案","奶粉罐体磕碰凹陷，单笔超阈已立案"),
 ("L-007","U02","2026-09-09","破损","拣选",3,300.00,"搬运操作不当","已定责","不适用","拣选搬运磕碰"),
 ("L-008","U03","2026-09-10","破损","出库",7,100.00,"搬运操作不当","已定责","不适用","出库复核跌落"),
 ("L-009","U05","2026-09-11","破损","出库",11,100.00,"搬运操作不当","已定责","不适用","玩具散件压损"),
 ("L-010","U07","2026-09-12","破损","运输",3,1300.00,"温控失效","待核实","已立案","奶粉运输温控异常待承运举证，单笔超阈"),
 ("L-011","U08","2026-09-13","破损","运输",7,400.00,"运输挤压","已定责","不适用","纸尿裤整箱受潮"),
 ("L-012","U09","2026-09-14","破损","运输",8,200.00,"包装强度不足","已定责","不适用","湿巾压损"),
 ("L-013","U10","2026-09-15","破损","运输",10,140.00,"搬运操作不当","已定责","不适用","洗护件破损"),
 ("L-014","U11","2026-09-16","破损","运输",3,700.00,"运输挤压","已定责","不适用","玩具礼盒破损"),
 ("L-015","U12","2026-09-17","破损","运输",15,60.00,"包装强度不足","已定责","不适用","服饰外箱破损"),
 ("L-016","U08","2026-09-18","破损","拣选",2,400.00,"搬运操作不当","已定责","不适用","拣选磕碰"),
 ("L-017","U09","2026-09-19","破损","出库",3,200.00,"搬运操作不当","已定责","不适用","出库跌落"),
 ("L-018","U01","2026-09-20","破损","运输",2,1200.00,"运输挤压","已定责","不适用","奶粉外箱压损"),
 ("L-019","U06","2026-09-21","破损","拣选",5,100.00,"搬运操作不当","已定责","不适用","服饰件破损"),
 ("L-020","U02","2026-09-22","丢失","拣选",7,500.00,"门禁出库核验缺失","待核实","已立案","拣选区扫码缺失待核实，单笔超阈"),
 ("L-021","U03","2026-09-23","丢失","拣选",6,200.00,"盘点遗漏","已定责","不适用","拣选差异已查明"),
 ("L-022","U05","2026-09-24","丢失","仓储",6,700.00,"盘点遗漏","待核实","已立案","库位异常待核实，单笔超阈"),
 ("L-023","U06","2026-09-25","丢失","仓储",30,60.00,"门禁出库核验缺失","申诉中","不适用","申诉中，监控调取核查"),
 ("L-024","U01","2026-09-26","丢失","仓储",4,1400.00,"疑似盗窃未证实","待核实","已立案","高值奶粉疑似失窃待证据，单笔超阈"),
 ("L-025","U04","2026-09-27","丢失","拣选",6,150.00,"理货差错","已定责","不适用","错拣漏扫已查明"),
 ("L-026","U02","2026-09-28","丢失","出库",3,500.00,"理货差错","已定责","不适用","出库错发已查明"),
 ("L-027","U07","2026-09-29","丢失","运输",2,2300.00,"承运交接差异","已定责","已立案","承运丢件已索赔，单笔超阈"),
 ("L-028","U08","2026-09-29","丢失","运输",5,580.00,"承运交接差异","已定责","不适用","承运短少已索赔"),
 ("L-029","U09","2026-09-30","丢失","仓储",5,220.00,"盘点遗漏","已定责","不适用","库位盘点差异"),
 ("L-030","U11","2026-09-18","丢失","拣选",2,650.00,"理货差错","已定责","不适用","拣选漏扫"),
 ("L-031","U10","2026-09-20","丢失","仓储",8,200.00,"理货差错","已定责","不适用","上架错位差异"),
 ("L-032","U12","2026-09-22","丢失","拣选",10,80.00,"门禁出库核验缺失","已定责","不适用","拣选扫码缺失已补正"),
 ("L-033","U04","2026-09-24","丢失","仓储",14,150.00,"疑似盗窃未证实","申诉中","不适用","申诉中，证据复核"),
 ("L-034","U08","2026-09-26","丢失","仓储",4,600.00,"盘点遗漏","已定责","不适用","库位盘点差异"),
 ("L-035","U05","2026-09-28","丢失","运输",2,950.00,"承运交接差异","已定责","不适用","承运短少已索赔"),
 ("L-036","U09","2026-09-30","丢失","运输",7,100.00,"承运交接差异","已定责","不适用","承运短少已索赔"),
]
EVENTS = []
for eid,uid,day,typ,stage,qty,price,root,status,audit,note in EVENT_DEFS:
    u = UNITS[uid]
    amt = money(D(qty)*D(price))
    EVENTS.append(dict(eid=eid,uid=uid,dc=u["dc"],dc_code=u["dc_code"],cat=u["cat"],
        date=dt(day),dtype=typ,stage=stage,qty=qty,price=price,amount=float(amt),
        root=root,status=status,audit=audit,note=note))

# ---------- 月末盘点台账（12 单元） ----------
# uid, 账面金额, 盘亏金额, 盘盈金额, 盘亏归因, 盘点方式, 备注
COUNT_DEFS = [
 ("U01",2340000.00,22000.00,0.00,"错发漏发","月末全盘","奶粉串码错发致账实差异"),
 ("U02",2745000.00,18000.00,0.00,"盘点差异未查明","月末全盘","纸尿裤库位差异待查"),
 ("U03",1710000.00,12000.00,0.00,"退货未入账","月末全盘","退货未入账差异"),
 ("U04",1305000.00,9000.00,0.00,"盘点差异未查明","月末全盘","洗护库位差异"),
 ("U05",1080000.00,26000.00,0.00,"系统库存偏差","周转盘+月末全盘","玩具SKU多，系统库存偏差集中"),
 ("U06",720000.00,8000.00,1500.00,"盘点差异未查明","月末全盘","服饰盘盈冲减净差异"),
 ("U07",1530000.00,8000.00,0.00,"错发漏发","月末全盘","奶粉串码错发"),
 ("U08",1890000.00,12000.00,0.00,"盘点差异未查明","月末全盘","纸尿裤库位差异"),
 ("U09",1170000.00,6000.00,800.00,"退货未入账","月末全盘","湿巾退货未入账，盘盈冲减"),
 ("U10",855000.00,5000.00,0.00,"盘点差异未查明","月末全盘","洗护库位差异"),
 ("U11",675000.00,7000.00,0.00,"错发漏发","月末全盘","玩具错发漏发"),
 ("U12",405000.00,2000.00,0.00,"盘点差异未查明","月末全盘","服饰库位差异"),
]
COUNTS = {}
for uid,book,short,gain,cause,method,note in COUNT_DEFS:
    u = UNITS[uid]
    COUNTS[uid] = dict(uid=uid,dc=u["dc"],dc_code=u["dc_code"],cat=u["cat"],
        book=book,short=short,gain=gain,cause=cause,method=method,note=note,
        actual=book-short+gain, net=short-gain)

# ---------- 聚合计算 ----------
def ev_sum(uid=None, dtype=None, stage=None, status=None, cat=None, dc=None):
    return sum(e["amount"] for e in EVENTS
               if (uid is None or e["uid"]==uid) and (dtype is None or e["dtype"]==dtype)
               and (stage is None or e["stage"]==stage) and (status is None or e["status"]==status)
               and (cat is None or e["cat"]==cat) and (dc is None or e["dc"]==dc))

LOSS_TYPES = ["破损","丢失","盘亏"]
STAGES = ["入库","拣选","仓储","出库","运输"]
STATUSES = ["已定责","待核实","申诉中"]

# 每单元损耗金额 = 事件(破损+丢失) + 盘亏
UNIT_STATS = {}
for uid,u in UNITS.items():
    dmg = ev_sum(uid=uid, dtype="破损")
    los = ev_sum(uid=uid, dtype="丢失")
    cnt = COUNTS[uid]["short"]
    total = money(dmg + los + cnt)
    rate = float(total) / u["outbound"]
    grade = "超标" if rate > u["threshold"] else "达标"
    # 主导损耗类型（仅三路）
    parts = {"破损":dmg,"丢失":los,"盘亏":cnt}
    dominant = max(parts, key=lambda k: parts[k])
    UNIT_STATS[uid] = dict(dmg=dmg,los=los,count=cnt,total=float(total),rate=rate,
        grade=grade,dominant=dominant,parts=parts,
        major_events=[e["eid"] for e in EVENTS if e["uid"]==uid and e["amount"]>=SINGLE_EVENT_LIMIT],
        pending_events=[e["eid"] for e in EVENTS if e["uid"]==uid and e["status"]=="待核实"])

DC_STATS = {}
for dc_code,dc in DCS:
    uids = [uid for uid,u in UNITS.items() if u["dc_code"]==dc_code]
    out = sum(UNITS[uid]["outbound"] for uid in uids)
    dmg = sum(UNIT_STATS[uid]["dmg"] for uid in uids)
    los = sum(UNIT_STATS[uid]["los"] for uid in uids)
    cnt = sum(COUNTS[uid]["short"] for uid in uids)
    gain = sum(COUNTS[uid]["gain"] for uid in uids)
    book = sum(COUNTS[uid]["book"] for uid in uids)
    total = money(dmg+los+cnt)
    net = money(cnt-gain)
    total_f = float(total)
    DC_STATS[dc_code] = dict(dc=dc,outbound=out,dmg=dmg,los=los,count=cnt,gain=gain,
        book=book,total=total_f,rate=total_f/out,net=float(net),
        accuracy=1-float(net)/book,
        dc_grade=("达标" if total_f/out<=DC_RATE_GOOD else ("关注" if total_f/out<=DC_RATE_WATCH else "红线")))

OUT_TOTAL = sum(u["outbound"] for u in UNITS.values())
EV_TOTAL = sum(e["amount"] for e in EVENTS)
DMG_T, LOS_T = ev_sum(dtype="破损"), ev_sum(dtype="丢失")
CNT_T = sum(c["short"] for c in COUNTS.values())
GAIN_T = sum(c["gain"] for c in COUNTS.values())
BOOK_T = sum(c["book"] for c in COUNTS.values())
NET_T = money(CNT_T-GAIN_T)
LOSS_TOTAL = money(DMG_T+LOS_T+CNT_T)
OVERALL_RATE = float(LOSS_TOTAL)/OUT_TOTAL
TYPE_PARTS = {"破损":DMG_T,"丢失":LOS_T,"盘亏":float(CNT_T)}
STAGE_PARTS = {s:sum(e["amount"] for e in EVENTS if e["stage"]==s) for s in STAGES}
STATUS_PARTS = {s:sum(e["amount"] for e in EVENTS if e["status"]==s) for s in STATUSES}
STATUS_CNT = {s:sum(1 for e in EVENTS if e["status"]==s) for s in STATUSES}
ROOT_PARTS = {r:sum(e["amount"] for e in EVENTS if e["root"]==r) for r in sorted({e["root"] for e in EVENTS})}
CAUSE_PARTS = {c["cause"]:sum(COUNTS[u]["short"] for u in COUNTS if COUNTS[u]["cause"]==c["cause"]) for c in COUNTS.values()}
CAUSE_UNITS = defaultdict(list)
for uid,c in COUNTS.items(): CAUSE_UNITS[c["cause"]].append(uid)
MAJOR_EVENTS = [e for e in EVENTS if e["amount"]>=SINGLE_EVENT_LIMIT]
MAJOR_FILED = [e for e in MAJOR_EVENTS if e["audit"]=="已立案"]
MAJOR_UNFILED = [e for e in MAJOR_EVENTS if e["audit"]!="已立案"]
SETTLED_AMT = sum(e["amount"] for e in EVENTS if e["status"]=="已定责")
SETTLE_RATE = SETTLED_AMT/EV_TOTAL
OVER_RATE_UNITS = [uid for uid in UNITS if UNIT_STATS[uid]["rate"]>UNITS[uid]["threshold"]]
GRADE_DIST = Counter(UNIT_STATS[uid]["grade"] for uid in UNITS)

assert len(EVENTS)==36 and len(UNITS)==12 and len(COUNTS)==12
assert abs(DMG_T+LOS_T-EV_TOTAL)<0.005,(DMG_T,LOS_T,EV_TOTAL)
LOSS_TOTAL_F = float(LOSS_TOTAL)
assert abs(LOSS_TOTAL_F - (DMG_T+LOS_T+float(CNT_T)))<0.005
assert abs(sum(TYPE_PARTS.values())-LOSS_TOTAL_F)<0.005
assert abs(sum(STAGE_PARTS.values())-EV_TOTAL)<0.005
assert abs(sum(STATUS_PARTS.values())-EV_TOTAL)<0.005
assert abs(sum(ROOT_PARTS.values())-EV_TOTAL)<0.005
assert abs(sum(CAUSE_PARTS.values())-float(CNT_T))<0.005
assert GRADE_DIST==Counter({"达标":10,"超标":2})
assert OVER_RATE_UNITS==["U01","U05"]
assert len(MAJOR_EVENTS)==8 and len(MAJOR_FILED)==8 and len(MAJOR_UNFILED)==0
assert (STATUS_CNT["已定责"],STATUS_CNT["待核实"],STATUS_CNT["申诉中"])==(30,4,2)
print("units E1 rate",DC_STATS["DC-E1"]["rate"],"S2",DC_STATS["DC-S2"]["rate"],"all",OVERALL_RATE)
print("loss total",LOSS_TOTAL,"types",TYPE_PARTS,"stages",STAGE_PARTS)

# ---------- 防损规则阈值判定（R1~R6） ----------
RULES = [
 ("R1","DC综合损耗率分级","综合损耗率=损耗合计/出库金额；≤0.50%达标、(0.50%,0.80%]关注、>0.80%红线"),
 ("R2","品类损耗率阈值","单元损耗率=单元损耗合计/单元出库金额；奶粉辅食阈值0.60%、其余品类0.80%，超阈即超标"),
 ("R3","单笔损耗金额阈值","单笔损耗金额≥3000.00元须专项核查立案，未立案须24小时补办"),
 ("R4","损耗类型集中度阈值","单一损耗类型金额占总损耗>60%判定归因主导类型（破损/丢失/盘亏三路）"),
 ("R5","环节损耗占比阈值","单一作业环节金额占事件损耗（破损+丢失）>50%判定环节主导"),
 ("R6","盘点准确率阈值","DC盘点准确率=1-净盘亏/账面金额≥99.0%，净盘亏=盘亏-盘盈"),
]
R1_OBJECTS = [("综合",OVERALL_RATE,"关注" if DC_RATE_GOOD<OVERALL_RATE<=DC_RATE_WATCH else ("达标" if OVERALL_RATE<=DC_RATE_GOOD else "红线")),
              ("DC-E1 华东仓",DC_STATS["DC-E1"]["rate"],DC_STATS["DC-E1"]["dc_grade"]),
              ("DC-S2 华南仓",DC_STATS["DC-S2"]["rate"],DC_STATS["DC-S2"]["dc_grade"])]
TYPE_SHARES = {k:TYPE_PARTS[k]/LOSS_TOTAL_F for k in LOSS_TYPES}
STAGE_SHARES = {k:STAGE_PARTS[k]/EV_TOTAL for k in STAGES}
DOMINANT_TYPE = max(TYPE_PARTS,key=lambda k:TYPE_PARTS[k])
DOMINANT_STAGE = max(STAGE_PARTS,key=lambda k:STAGE_PARTS[k])
ACCURACY_MIN = min(DC_STATS[c]["accuracy"] for c,_d in DCS)
R4_TRIGGER = TYPE_SHARES[DOMINANT_TYPE] > TYPE_CONC_LIMIT
R5_TRIGGER = STAGE_SHARES[DOMINANT_STAGE] > STAGE_SHARE_LIMIT
R6_PASS = all(DC_STATS[c]["accuracy"]>=ACCURACY_LIMIT for c,_d in DCS)
R3_MAJOR_N = len(MAJOR_EVENTS); R3_UNFILED_N = len(MAJOR_UNFILED)
R2_OVER_N = len(OVER_RATE_UNITS)
RULE_RESULTS = {
 "R1":R1_OBJECTS,"R2":GRADE_DIST,"R3":(R3_MAJOR_N,R3_UNFILED_N),
 "R4":(DOMINANT_TYPE,TYPE_SHARES[DOMINANT_TYPE],R4_TRIGGER),
 "R5":(DOMINANT_STAGE,STAGE_SHARES[DOMINANT_STAGE],R5_TRIGGER),
 "R6":(ACCURACY_MIN,R6_PASS)}

# ---------- 既有措施基线（附件05） ----------
EXISTING_MEASURES = [
 ("M-01","承运保险与破损免赔条款全覆盖",0.95,"全部承运线路","财务/供应链"),
 ("M-02","高值品独立库位与双人复核",0.88,"奶粉/玩具等高值品类","仓储"),
 ("M-03","月末全盘+重点库位周转盘",0.92,"全品类月末盘点","库存"),
 ("M-04","拣选扫码复核全覆盖",0.90,"拣选环节","仓储"),
 ("M-05","重点库位视频监控",0.85,"高值与高差异库位","风控"),
 ("M-06","承运商季度服务考核",1.00,"承运商KPI考核","供应链"),
]
EX_RATE = sum(m[2] for m in EXISTING_MEASURES)/len(EXISTING_MEASURES)

# ---------- 新防损措施方案（6 项） ----------
PLAN_MEASURES = [
 ("N-01","盘亏专项治理","盘亏占损耗63.41%为主导路径；E1奶粉辅食0.6962%、E1母婴玩具1.5167%双双超品类阈值",
  "玩具类周转盘复核、SKU条码化、盘亏48小时查因闭环、盘盈差异月度通报","仓储主管","2026-10-15","2026-11-30",
  "E1玩具品类月度损耗率首月降至≤1.20%，盘亏金额环比降30%","K1/K2"),
 ("N-02","承运损耗管控","运输环节占事件损耗50.19%为主导环节；运输丢失含承运交接差异",
  "承运赔付条款落地、签收拍照、在途监控全覆盖、季度索赔台账","供应链分析师","2026-10-20","2026-11-30",
  "运输类损耗金额环比降20%","K1"),
 ("N-03","拣选仓储差错防控","拣选占12.71%、仓储占24.13%，理货差错与门禁核验缺失并存",
  "拣选扫码复核、库位双人上架、差异即时上报、月度差错复盘","库存主管","2026-10-15","2026-11-15",
  "拣选仓储类损耗金额环比降15%","K1/K4"),
 ("N-04","定责闭环提速","损耗定责率低于90%目标，待核实4起、申诉中2起",
  "定责SLA 7个工作日、证据链模板标准化、超期自动升级","风控专员","2026-10-15","2026-11-30",
  "定责率提升至≥90%","K4"),
 ("N-05","单笔超阈事件核查闭环","8起单笔≥3000.00元事件须专项核查",
  "24小时立案、专项核查清单、核查结果回写台账","运营经理","2026-10-10","2026-10-31",
  "重大事件核查闭环率100%","K5"),
 ("N-06","KPI看板与复盘机制落地","综合损耗率/品类达标率/定责率未达标，需机制化跟踪",
  "损耗看板上线、周/月/季复盘排期、升级路径固化","供应链分析师","2026-10-15","2026-11-30",
  "复盘机制全量运行，KPI月度可追踪","K1-K6"),
]

# ---------- KPI 与复盘机制 ----------
KPI_DEFS = [
 ("K1","综合月度损耗率","损耗合计/出库金额",0.005,OVERALL_RATE,"≤0.50%","月度","未达标" if OVERALL_RATE>0.005 else "达标"),
 ("K2","品类损耗率达标率","损耗率≤品类阈值的单元占比",0.95,GRADE_DIST["达标"]/12,"≥95%","月度","未达标" if GRADE_DIST["达标"]/12<0.95 else "达标"),
 ("K3","盘点准确率","1-净盘亏/账面金额（取两仓最低）",0.99,ACCURACY_MIN,"≥99.0%","月度","达标" if R6_PASS else "未达标"),
 ("K4","损耗定责率","已定责事件金额/事件损耗总额",0.90,SETTLE_RATE,"≥90%","月度","未达标" if SETTLE_RATE<0.90 else "达标"),
 ("K5","重大事件立案率","已立案/应立案（单笔≥3000元）",1.0,len(MAJOR_FILED)/R3_MAJOR_N,"100%","事件级","达标" if len(MAJOR_UNFILED)==0 else "未达标"),
 ("K6","既有措施执行率","6项既有措施执行率均值",0.90,EX_RATE,"≥90%","月度","达标" if EX_RATE>=0.90 else "未达标"),
]
REVIEW_RULES = [
 ("周复盘","每周一10:00损耗速览会","滚动7天事件损耗口径","仓储主管","当周损耗异常即启动"),
 ("月度复盘","次月5日前月度损耗复盘会","核算报告+措施调整单","运营经理","KPI未达标项必讲"),
 ("季度评审","季末防损评审会","KPI达成与措施有效性评估","运营总监","措施有效性低于预期即调整"),
 ("升级机制","综合损耗率连续2月>0.50%或单笔>5000元","专项升级","运营总监/风控专员","24小时内上报"),
 ("预警机制","品类损耗率达阈值80%","提前关注预警","仓储主管","触发即列入下周复盘"),
]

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
sheet_table(wb,"防损任务书",f"{ENTITY} · 仓储中心损耗防控任务书",["项目","内容"],[
 ["核算主体",f"{COMPANY}（品牌：{ENTITY}，母婴快消）"],["核算期间",f"{PERIOD}（{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}）"],
 ["盘点基准日",COUNT_DATE.isoformat()],["报告基准日",REPORT_BASE.isoformat()],
 ["仓储中心","DC-E1华东仓、DC-S2华南仓，共2个"],["核算单元","2仓×6品类=12个单元"],
 ["损耗三路","破损/丢失（事件台账）+盘亏（月末盘点台账）"],["输出","仓储中心损耗防控与防损措施方案报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"损耗口径与规则",f"{ENTITY} · 损耗口径与防损规则",["规则","口径","阈值/判定"],[list(x) for x in RULES],[10,72,72])
sheet_table(wb,"品类阈值",f"{ENTITY} · 品类损耗率阈值表",["品类","月度损耗率阈值","阈值说明"],[
 ["奶粉辅食","0.60%","临期与温控风险较高，从严控制"],["纸尿裤","0.80%","高频走量品类"],
 ["湿巾","0.80%","高频走量品类"],["洗护用品","0.80%","常规快消品类"],
 ["母婴玩具","0.80%","高值小件、SKU多"],["服饰","0.80%","季节性波动品类"]],[16,18,72])
wb.save(os.path.join(ATT,"附件01_防损任务书与核算规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for uid,u in UNITS.items():
    rows.append([uid,u["dc_code"],u["dc"],u["cat"],u["outbound"],u["threshold"],PERIOD+"-01",PERIOD+"-30"])
sheet_table(wb,"出库销售台账",f"{ENTITY} · {PERIOD}出库销售台账",["单元编号","仓代码","仓库","品类","出库金额(元)","品类损耗率阈值","统计期起","统计期止"],rows,
 [10,10,12,14,16,16,12,12],{5:NUM2,6:PCT6},
 ["出库金额为不含税出库口径，按出库单汇总；损耗率分母统一采用出库金额。"])
sheet_table(wb,"仓储中心主数据",f"{ENTITY} · 仓储中心主数据",["仓代码","仓库","区域","月均出库金额(元)","主要作业环节"],[
 ["DC-E1","华东仓","华东","22000000.00","入库/拣选/仓储/出库/运输"],
 ["DC-S2","华南仓","华南","14500000.00","入库/拣选/仓储/出库/运输"]],[10,12,10,18,40],{4:NUM2})
wb.save(os.path.join(ATT,"附件02_出库销售与品类主数据.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
erows=[[e["eid"],e["uid"],e["dc"],e["cat"],e["date"],e["dtype"],e["stage"],e["qty"],e["price"],e["amount"],e["root"],e["status"],e["audit"],e["note"]] for e in EVENTS]
sheet_table(wb,"损耗事件台账",f"{ENTITY} · 破损/丢失损耗事件台账（{PERIOD}）",
 ["事件ID","单元编号","仓库","品类","损耗日期","损耗类型","损耗环节","数量","单位成本(元)","损耗金额(元)","根因归因","责任判定","核查状态","备注"],erows,
 [10,10,10,12,12,10,10,8,14,14,20,12,10,44],{5:"yyyy-mm-dd",8:INT,9:NUM2,10:NUM2},
 [f"事件损耗金额=数量×单位成本；单笔≥{SINGLE_EVENT_LIMIT:.2f}元须专项核查立案；责任判定含已定责/待核实/申诉中。"])
sheet_table(wb,"事件口径",f"{ENTITY} · 损耗事件口径",["字段","口径"],[
 ["损耗类型","破损=包装/搬运/温控/运输挤压造成的实物损坏；丢失=盘点与出库环节无法找到的货品"],
 ["损耗环节","入库/拣选/仓储/出库/运输五类作业环节，运输含承运段"],
 ["根因归因","按事件直接原因归因到根因类别；运输丢失归入承运交接差异"],
 ["责任判定","已定责=责任已确认；待核实=证据未闭环；申诉中=责任方提出申诉"],
 ["核查状态","单笔≥3000.00元事件须已立案；其余为不适用"],
 ["金额口径","损耗金额=数量×单位成本，Decimal+ROUND_HALF_UP保留2位"]],[16,110])
wb.save(os.path.join(ATT,"附件03_破损丢失损耗事件台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
crows=[]
for uid,c in COUNTS.items():
    crows.append([uid,c["dc"],c["cat"],c["book"],c["short"],c["gain"],c["actual"],c["net"],c["cause"],c["method"],c["note"]])
sheet_table(wb,"盘点台账",f"{ENTITY} · {PERIOD_END.isoformat()}月末盘点与盘亏台账",
 ["单元编号","仓库","品类","账面金额(元)","盘亏金额(元)","盘盈金额(元)","实盘金额(元)","净盘亏(元)","盘亏归因","盘点方式","备注"],crows,
 [10,10,12,16,14,14,16,14,18,16,36],{4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2},
 ["实盘金额=账面-盘亏+盘盈；净盘亏=盘亏-盘盈；损耗金额按盘亏总额口径计入，盘盈单独披露不抵减。"])
sheet_table(wb,"盘点口径",f"{ENTITY} · 盘点口径",["项目","口径"],[
 ["盘点基准日","2026-09-30全仓月末盘点"],["盘亏金额","账面金额-实盘金额为正的差异"],
 ["盘盈金额","实盘金额-账面金额为正的差异，单独披露不抵减损耗"],
 ["盘点准确率","1-净盘亏/账面金额，按仓汇总计算"],
 ["盘亏归因","按差异性质归入盘点差异未查明/系统库存偏差/错发漏发/退货未入账"]],[16,100])
wb.save(os.path.join(ATT,"附件04_月末盘点与盘亏台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"防损规则阈值",f"{ENTITY} · 防损规则阈值判定规则",["规则编号","规则名称","判定口径"],[list(x) for x in RULES],[10,22,110])
sheet_table(wb,"既有措施台账",f"{ENTITY} · 既有防损措施执行台账",["措施编号","措施名称","执行率","覆盖范围","责任部门"],
 [list(m) for m in EXISTING_MEASURES],[10,30,10,30,14],{3:PCT6})
sheet_table(wb,"KPI基线",f"{ENTITY} · 防损KPI基线与目标",["KPI","口径","目标值","监测频率"],[
 ["综合月度损耗率","损耗合计/出库金额","≤0.50%","月度"],
 ["品类损耗率达标率","损耗率≤品类阈值的单元占比","≥95%","月度"],
 ["盘点准确率","1-净盘亏/账面金额","≥99.0%","月度"],
 ["损耗定责率","已定责事件金额/事件损耗总额","≥90%","月度"],
 ["重大事件立案率","已立案/应立案（单笔≥3000元）","100%","事件级"],
 ["既有措施执行率","6项既有措施执行率均值","≥90%","月度"]],[18,56,14,12])
sheet_table(wb,"复盘机制参数",f"{ENTITY} · 复盘机制参数",["机制","频率/触发","输出","责任岗位","升级路径"],[list(x) for x in REVIEW_RULES],[12,40,36,14,32])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["核算单元","2仓×6品类","单元合计=12，出库合计闭合"],
 ["损耗三路","破损+丢失+盘亏","三路合计=损耗合计，差异=0"],
 ["事件台账","36条事件","事件金额合计=破损+丢失合计"],
 ["盘点台账","12条盘点记录","实盘=账面-盘亏+盘盈逐单元闭合"],
 ["占比口径","类型/环节/定责占比","分母统一，合计=100.000000%"],
 ["百分比精度","损耗率与占比","保留6位小数"]],[18,52,70])
wb.save(os.path.join(ATT,"附件05_防损措施与KPI基线.xlsx"))
print("attachments done")

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核算结论总览"
ws.cell(1,1,f"{ENTITY} · 仓储中心损耗防控与防损措施方案报告").font=TF; ws.merge_cells("A1:F1")
params=[
 ("评估期间",f"{PERIOD}（{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}）",None),
 ("盘点基准日",COUNT_DATE,"yyyy-mm-dd"),("报告基准日",REPORT_BASE,"yyyy-mm-dd"),
 ("单笔损耗金额阈值(元)",SINGLE_EVENT_LIMIT,NUM2),
 ("综合损耗率目标",DC_RATE_GOOD,PCT6),("综合损耗率关注线",DC_RATE_WATCH,PCT6),
 ("品类损耗率阈值-奶粉辅食",THRESH["奶粉辅食"],PCT6),("品类损耗率阈值-其余品类",THRESH["纸尿裤"],PCT6),
 ("损耗类型集中度阈值",TYPE_CONC_LIMIT,PCT6),("环节占比阈值",STAGE_SHARE_LIMIT,PCT6),
 ("盘点准确率阈值",ACCURACY_LIMIT,PCT6)]
for i,(label,val,fmt) in enumerate(params,3):
    put(ws,i,1,label,bold=True); put(ws,i,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,15,j,h,bold=True,fill=HDR)
metric_rows=[]
def metric(name,formula,expected,fmt,basis):
    metric_rows.append((name,(formula,expected),fmt,basis))
metric("核算单元数","=COUNTA('出库与损耗率核算'!$A$4:$A$15)",12,INT,"2仓×6品类")
metric("损耗事件数","=COUNTA('损耗事件复算'!$A$4:$A$39)",36,INT,"破损+丢失事件台账")
metric("盘点记录数","=COUNTA('盘点复算'!$A$4:$A$15)",12,INT,"12单元月末盘点")
metric("出库金额合计","='出库与损耗率核算'!$B$20",36500000.0,NUM2,"两仓出库合计")
metric("事件损耗合计","=SUM('损耗事件复算'!$J$4:$J$39)",EV_TOTAL,NUM2,"破损+丢失")
metric("盘亏金额合计","=SUM('盘点复算'!$E$4:$E$15)",float(CNT_T),NUM2,"月末盘点总额口径")
metric("损耗合计","=B20+B21",float(LOSS_TOTAL),NUM2,"事件损耗+盘亏")
metric("综合损耗率","=B22/B19",OVERALL_RATE,PCT6,"损耗合计/出库合计")
metric("破损金额","=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$F$4:$F$39,\"破损\")",DMG_T,NUM2,"三路归因之一")
metric("丢失金额","=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$F$4:$F$39,\"丢失\")",LOS_T,NUM2,"三路归因之一")
metric("盘亏占比","=B21/B22",TYPE_SHARES["盘亏"],PCT6,"主导损耗路径")
metric("品类超标单元","=COUNTIF('出库与损耗率核算'!$K$4:$K$15,\"超标\")",R2_OVER_N,INT,"U01/U05")
metric("触发规则数","=COUNTIF('阈值判定统计'!$D$4:$D$9,1)",3,INT,"R2/R4/R5触发")
metric("单笔超阈事件","=SUM('损耗事件复算'!$O$4:$O$39)",R3_MAJOR_N,INT,"≥3000元均已立案")
metric("损耗定责率","='根因归因分析'!$B$51",SETTLE_RATE,PCT6,"已定责/事件损耗总额")
for i,(name,val,fmt,basis) in enumerate(metric_rows,16):
    put(ws,i,1,name,bold=True); put(ws,i,2,val,fmt=fmt); put(ws,i,3,basis)
autowidth(ws,[22,18,60]); wrap_all(ws,1)

# 出库与损耗率核算
ws=wb.create_sheet("出库与损耗率核算")
ws.cell(1,1,f"{ENTITY} · 出库金额与损耗率核算（{PERIOD}）").font=TF; ws.merge_cells("A1:L1")
uh=["单元编号","仓库","品类","出库金额(元)","品类损耗率阈值","破损金额(元)","丢失金额(元)","盘亏金额(元)","损耗合计(元)","损耗率","阈值判定","主导损耗类型"]
for j,h in enumerate(uh,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'说明与快照'!$A$17:$E$28"
for idx,(uid,u) in enumerate(UNITS.items()):
    row=idx+4; st=UNIT_STATS[uid]
    vals=[uid,
      (f"=IFERROR(VLOOKUP($A{row},{SNAP},2,FALSE),\"\")",u["dc"]),
      (f"=IFERROR(VLOOKUP($A{row},{SNAP},3,FALSE),\"\")",u["cat"]),
      (f"=IFERROR(VLOOKUP($A{row},{SNAP},4,FALSE),0)",u["outbound"]),
      (f"=IFERROR(VLOOKUP($A{row},{SNAP},5,FALSE),0)",u["threshold"]),
      (f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$B$4:$B$39,$A{row},'损耗事件复算'!$F$4:$F$39,\"破损\")",st["dmg"]),
      (f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$B$4:$B$39,$A{row},'损耗事件复算'!$F$4:$F$39,\"丢失\")",st["los"]),
      (f"=IFERROR(VLOOKUP($A{row},'盘点复算'!$A$4:$K$15,5,FALSE),0)",float(COUNTS[uid]["short"])),
      (f"=ROUND(F{row}+G{row}+H{row},2)",st["total"]),
      (f"=I{row}/MAX(D{row},1)",st["rate"]),
      (f"=IF(J{row}>E{row},\"超标\",\"达标\")",st["grade"]),
      (f"=IF(F{row}>=G{row},IF(F{row}>=H{row},\"破损\",IF(G{row}>=H{row},\"丢失\",\"盘亏\")),IF(G{row}>=H{row},\"丢失\",\"盘亏\"))",st["dominant"])]
    fmts={4:NUM2,5:PCT6,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
for j,h in enumerate(["仓库","出库金额(元)","破损金额(元)","丢失金额(元)","盘亏金额(元)","损耗合计(元)","损耗率","分级"],1): put(ws,17,j,h,bold=True,fill=HDR)
for r,(dc_code,dc) in [(18,("DC-E1","华东仓")),(19,("DC-S2","华南仓")),(20,("ALL","合计"))]:
    st=DC_STATS[dc_code] if dc_code!="ALL" else None
    if dc_code=="ALL":
        vals=["合计",
          ("=B18+B19",OUT_TOTAL),("=C18+C19",DMG_T+0.0),("=D18+D19",LOS_T+0.0),("=E18+E19",float(CNT_T)),
          ("=F18+F19",LOSS_TOTAL_F),("=F20/MAX(B20,1)",OVERALL_RATE),
          ("=IF(G20<='核算结论总览'!$B$7,\"达标\",IF(G20<='核算结论总览'!$B$8,\"关注\",\"红线\"))","关注")]
    else:
        vals=[dc,
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$D$4:$D$15)",st["outbound"]),
          (f"=SUMIFS($F$4:$F$15,$B$4:$B$15,\"{dc}\")",st["dmg"]),
          (f"=SUMIFS($G$4:$G$15,$B$4:$B$15,\"{dc}\")",st["los"]),
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$H$4:$H$15)",st["count"]),
          (f"=C{r}+D{r}+E{r}",st["total"]),
          (f"=F{r}/MAX(B{r},1)",st["rate"]),
          (f"=IF(G{r}<='核算结论总览'!$B$7,\"达标\",IF(G{r}<='核算结论总览'!$B$8,\"关注\",\"红线\"))",st["dc_grade"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (2,3,4,5,6) else PCT6 if j==7 else None)
notes=["损耗率=损耗合计/出库金额，分母统一为不含税出库金额；品类阈值：奶粉辅食0.60%、其余0.80%。",
 "损耗合计=破损+丢失（事件台账）+盘亏（月末盘点台账）；盘盈不抵减损耗、单独披露。",
 "主导损耗类型按单元三路金额取最大值；仓库汇总行按SUMIF/SUMIFS自单元行复算。"]
for k,n in enumerate(notes,22): ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=12)
autowidth(ws,[10,10,12,16,16,14,14,14,14,12,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets 1-2 done")

# 损耗事件复算
ws=wb.create_sheet("损耗事件复算")
ws.cell(1,1,f"{ENTITY} · 破损/丢失损耗事件复算（{PERIOD}）").font=TF; ws.merge_cells("A1:U1")
eh=["事件ID","单元编号","仓库","品类","损耗日期","损耗类型","损耗环节","数量","单位成本(元)","损耗金额(元)","根因归因","责任判定","核查状态","备注","重大事件标记","重大已立案","重大未立案","待核实标记","申诉标记","已定责标记","定责金额(元)"]
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
ESNAP="'说明与快照'!$A$17:$E$28"
for idx,e in enumerate(EVENTS):
    row=idx+4
    vals=[e["eid"],e["uid"],
      (f"=IFERROR(VLOOKUP($B{row},{ESNAP},2,FALSE),\"\")",e["dc"]),
      (f"=IFERROR(VLOOKUP($B{row},{ESNAP},3,FALSE),\"\")",e["cat"]),
      e["date"],e["dtype"],e["stage"],e["qty"],e["price"],
      (f"=ROUND(H{row}*I{row},2)",e["amount"]),e["root"],e["status"],e["audit"],e["note"],
      (f"=IF(J{row}>='核算结论总览'!$B$6,1,0)",1 if e["amount"]>=SINGLE_EVENT_LIMIT else 0),
      (f"=IF(AND(J{row}>='核算结论总览'!$B$6,M{row}=\"已立案\"),1,0)",1 if e["amount"]>=SINGLE_EVENT_LIMIT and e["audit"]=="已立案" else 0),
      (f"=IF(AND(J{row}>='核算结论总览'!$B$6,M{row}<>\"已立案\"),1,0)",1 if e["amount"]>=SINGLE_EVENT_LIMIT and e["audit"]!="已立案" else 0),
      (f"=IF(L{row}=\"待核实\",1,0)",1 if e["status"]=="待核实" else 0),
      (f"=IF(L{row}=\"申诉中\",1,0)",1 if e["status"]=="申诉中" else 0),
      (f"=IF(L{row}=\"已定责\",1,0)",1 if e["status"]=="已定责" else 0),
      (f"=IF(T{row}=1,J{row},0)",e["amount"] if e["status"]=="已定责" else 0)]
    fmts={5:"yyyy-mm-dd",8:INT,9:NUM2,10:NUM2,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
notes=["损耗金额=数量×单位成本，Decimal+ROUND_HALF_UP保留2位；单笔≥3000.00元标记重大事件。",
 "责任判定三态：已定责/待核实/申诉中；定责金额仅统计已定责事件，用于定责率核算。"]
for k,n in enumerate(notes,41): ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=21)
autowidth(ws,[10,10,10,12,12,10,10,8,14,14,20,12,10,40,12,12,12,12,12,12,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 盘点复算
ws=wb.create_sheet("盘点复算")
ws.cell(1,1,f"{ENTITY} · 月末盘点与盘亏复算（基准日{COUNT_DATE.isoformat()}）").font=TF; ws.merge_cells("A1:K1")
ch=["单元编号","仓库","品类","账面金额(元)","盘亏金额(元)","盘盈金额(元)","实盘金额(元)","净盘亏(元)","盘亏归因","盘点方式","备注"]
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
CSNAP="'说明与快照'!$A$32:$F$43"
for idx,(uid,c) in enumerate(COUNTS.items()):
    row=idx+4
    vals=[uid,
      (f"=IFERROR(VLOOKUP($A{row},{ESNAP},2,FALSE),\"\")",c["dc"]),
      (f"=IFERROR(VLOOKUP($A{row},{ESNAP},3,FALSE),\"\")",c["cat"]),
      (f"=IFERROR(VLOOKUP($A{row},{CSNAP},2,FALSE),0)",c["book"]),
      (f"=IFERROR(VLOOKUP($A{row},{CSNAP},3,FALSE),0)",c["short"]),
      (f"=IFERROR(VLOOKUP($A{row},{CSNAP},4,FALSE),0)",c["gain"]),
      (f"=ROUND(D{row}-E{row}+F{row},2)",c["actual"]),
      (f"=E{row}-F{row}",c["net"]),
      (f"=IFERROR(VLOOKUP($A{row},{CSNAP},5,FALSE),\"\")",c["cause"]),
      (f"=IFERROR(VLOOKUP($A{row},{CSNAP},6,FALSE),\"\")",c["method"]),
      c["note"]]
    fmts={4:NUM2,5:NUM2,6:NUM2,7:NUM2,8:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,16,1,"仓库汇总",bold=True); ws.merge_cells("A16:G16")
for j,h in enumerate(["仓库","账面金额(元)","盘亏金额(元)","盘盈金额(元)","实盘金额(元)","净盘亏(元)","盘点准确率"],1): put(ws,17,j,h,bold=True,fill=HDR)
for r,(dc_code,dc) in [(18,("DC-E1","华东仓")),(19,("DC-S2","华南仓")),(20,("ALL","合计"))]:
    if dc_code=="ALL":
        vals=["合计",
          ("=B18+B19",BOOK_T),("=C18+C19",float(CNT_T)),("=D18+D19",float(GAIN_T)),
          ("=E18+E19",float(BOOK_T-CNT_T+GAIN_T)),("=F18+F19",float(NET_T)),
          ("=1-F20/MAX(B20,1)",1-float(NET_T)/BOOK_T)]
    else:
        st=DC_STATS[dc_code]
        vals=[dc,
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$D$4:$D$15)",st["book"]),
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$E$4:$E$15)",st["count"]),
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$F$4:$F$15)",st["gain"]),
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$G$4:$G$15)",st["book"]-st["count"]+st["gain"]),
          (f"=SUMIF($B$4:$B$15,\"{dc}\",$H$4:$H$15)",st["net"]),
          (f"=1-F{r}/MAX(B{r},1)",st["accuracy"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (2,3,4,5,6) else PCT6 if j==7 else None)
notes=["实盘金额=账面-盘亏+盘盈；净盘亏=盘亏-盘盈；盘点准确率=1-净盘亏/账面金额。",
 "损耗金额按盘亏总额口径计入损耗合计，盘盈单独披露不抵减；合计行准确率为两仓合并口径。"]
for k,n in enumerate(notes,22): ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=11)
autowidth(ws,[10,10,12,16,14,14,16,14,18,14,36]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets 3-4 done")

# 阈值判定统计
ws=wb.create_sheet("阈值判定统计")
ws.cell(1,1,f"{ENTITY} · 防损规则阈值判定统计（{PERIOD}）").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则编号","规则名称","核心判定数值","是否触发","触发对象","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
rule_stats=[
 ("R1","DC综合损耗率分级",("=COUNTIF('出库与损耗率核算'!$H$18:$H$20,\"红线\")",0),INT,"无红线对象","综合关注、华东仓关注、华南仓达标；≤0.50%达标、(0.50%,0.80%]关注、>0.80%红线"),
 ("R2","品类损耗率阈值",("=COUNTIF('出库与损耗率核算'!$K$4:$K$15,\"超标\")",R2_OVER_N),INT,"U01奶粉辅食、U05母婴玩具","单元损耗率>品类阈值即超标；奶粉辅食0.60%、其余0.80%"),
 ("R3","单笔损耗金额阈值",("=SUM('损耗事件复算'!$Q$4:$Q$39)",R3_UNFILED_N),INT,"无未立案","单笔≥3000.00元须立案；超阈8起已全部立案"),
 ("R4","损耗类型集中度阈值",("='根因归因分析'!$C$6",TYPE_SHARES["盘亏"]),PCT6,"盘亏主导","单一损耗类型占总损耗>60%判定归因主导"),
 ("R5","环节损耗占比阈值",("='根因归因分析'!$C$21",STAGE_SHARES["运输"]),PCT6,"运输主导","单一环节占事件损耗>50%判定环节主导"),
 ("R6","盘点准确率阈值",("=MIN('盘点复算'!$G$18:$G$19)",ACCURACY_MIN),PCT6,"双仓达标","盘点准确率=1-净盘亏/账面金额≥99.0%"),
]
TRIG_EXPECT={"R1":0,"R2":1 if R2_OVER_N>0 else 0,"R3":1 if R3_UNFILED_N>0 else 0,"R4":1 if R4_TRIGGER else 0,"R5":1 if R5_TRIGGER else 0,"R6":0 if R6_PASS else 1}
for i,(rid,rname,cval,cfmt,robj,note) in enumerate(rule_stats,4):
    put(ws,i,1,rid); put(ws,i,2,rname); put(ws,i,3,cval,fmt=cfmt)
    trig_formula={"R4":f"=IF(C{i}>'核算结论总览'!$B$11,1,0)","R5":f"=IF(C{i}>'核算结论总览'!$B$12,1,0)","R6":f"=IF(C{i}<'核算结论总览'!$B$13,1,0)"}.get(rid,f"=IF(C{i}>0,1,0)")
    put(ws,i,4,(trig_formula,TRIG_EXPECT[rid]),fmt=INT)
    put(ws,i,5,robj); put(ws,i,6,note)
put(ws,10,1,"合计",bold=True); put(ws,10,3,"触发规则数",bold=True)
put(ws,10,4,("=SUM(D4:D9)",3),fmt=INT,bold=True); put(ws,10,6,"R2/R4/R5触发，R1关注不触发，R3已闭环，R6达标")
put(ws,12,1,"超标单元清单",bold=True); ws.merge_cells("A12:F12")
for j,h in enumerate(["单元编号","仓库","品类","损耗率","品类阈值","超阈幅度"],1): put(ws,13,j,h,bold=True,fill=HDR)
for i,uid in enumerate(OVER_RATE_UNITS,14):
    u=UNITS[uid]; st=UNIT_STATS[uid]
    vals=[uid,
      (f"=IFERROR(VLOOKUP($A{i},'出库与损耗率核算'!$A$4:$L$15,2,FALSE),\"\")",u["dc"]),
      (f"=IFERROR(VLOOKUP($A{i},'出库与损耗率核算'!$A$4:$L$15,3,FALSE),\"\")",u["cat"]),
      (f"=IFERROR(VLOOKUP($A{i},'出库与损耗率核算'!$A$4:$L$15,10,FALSE),0)",st["rate"]),
      (f"=IFERROR(VLOOKUP($A{i},'出库与损耗率核算'!$A$4:$L$15,5,FALSE),0)",u["threshold"]),
      (f"=D{i}-E{i}",st["rate"]-u["threshold"])]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=PCT6 if j in (4,5,6) else None)
put(ws,17,1,"单笔超阈事件清单",bold=True); ws.merge_cells("A17:J17")
for j,h in enumerate(["事件ID","单元编号","仓库","品类","损耗日期","损耗类型","损耗环节","损耗金额(元)","责任判定","核查状态"],1): put(ws,18,j,h,bold=True,fill=HDR)
ES2="'损耗事件复算'!$A$4:$U$39"
for i,e in enumerate(MAJOR_EVENTS,19):
    vals=[e["eid"],
      (f"=IFERROR(VLOOKUP($A{i},{ES2},2,FALSE),\"\")",e["uid"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},3,FALSE),\"\")",e["dc"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},4,FALSE),\"\")",e["cat"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},5,FALSE),\"\")",to_excel(e["date"])),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},6,FALSE),\"\")",e["dtype"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},7,FALSE),\"\")",e["stage"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},10,FALSE),0)",e["amount"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},12,FALSE),\"\")",e["status"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},13,FALSE),\"\")",e["audit"])]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt="yyyy-mm-dd" if j==5 else NUM2 if j==8 else None)
put(ws,28,1,"待核实与申诉清单",bold=True); ws.merge_cells("A28:H28")
for j,h in enumerate(["事件ID","单元编号","损耗金额(元)","损耗类型","损耗环节","责任判定","核查状态","备注"],1): put(ws,29,j,h,bold=True,fill=HDR)
PENDING_EVENTS=[e for e in EVENTS if e["status"] in ("待核实","申诉中")]
for i,e in enumerate(PENDING_EVENTS,30):
    vals=[e["eid"],
      (f"=IFERROR(VLOOKUP($A{i},{ES2},2,FALSE),\"\")",e["uid"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},10,FALSE),0)",e["amount"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},6,FALSE),\"\")",e["dtype"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},7,FALSE),\"\")",e["stage"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},12,FALSE),\"\")",e["status"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},13,FALSE),\"\")",e["audit"]),
      (f"=IFERROR(VLOOKUP($A{i},{ES2},14,FALSE),\"\")",e["note"])]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=NUM2 if j==3 else None)
put(ws,37,1,"闭合校验",bold=True); ws.merge_cells("A37:F37")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
vchecks=[
 ("规则判定数","=COUNTA(A4:A9)",6,"=6",6,"R1~R6全覆盖"),
 ("触发规则数","=SUM(D4:D9)",3,"=3",3,"R2/R4/R5"),
 ("超标单元","=COUNTIF('出库与损耗率核算'!$K$4:$K$15,\"超标\")",R2_OVER_N,"=COUNTA(A14:A15)",R2_OVER_N,"清单与判定一致"),
 ("单笔超阈事件","=SUM('损耗事件复算'!$O$4:$O$39)",R3_MAJOR_N,"=COUNTA(A19:A26)",R3_MAJOR_N,"清单与标记一致"),
 ("待核实申诉事件","=SUM('损耗事件复算'!$R$4:$R$39)+SUM('损耗事件复算'!$S$4:$S$39)",len(PENDING_EVENTS),"=COUNTA(A30:A35)",len(PENDING_EVENTS),"清单与标记一致"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(vchecks,39):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[10,20,16,10,26,56]); wrap_all(ws,1); ws.freeze_panes="A4"
print("stats sheet done")

# 根因归因分析
ws=wb.create_sheet("根因归因分析")
ws.cell(1,1,f"{ENTITY} · 损耗根因归因分析（三路×仓库×环节×根因）").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["损耗路径","金额(元)","占总损耗","路径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
type_rows=[("破损",("=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$F$4:$F$39,\"破损\")",DMG_T),"事件台账口径"),
           ("丢失",("=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$F$4:$F$39,\"丢失\")",LOS_T),"事件台账口径"),
           ("盘亏",("=SUM('盘点复算'!$E$4:$E$15)",float(CNT_T)),"月末盘点总额口径，盘盈不抵减")]
for i,(t,(f,v),note) in enumerate(type_rows,4):
    put(ws,i,1,t); put(ws,i,2,(f,v),fmt=NUM2); put(ws,i,3,(f"=B{i}/$B$7",TYPE_SHARES[t]),fmt=PCT6); put(ws,i,4,note)
put(ws,7,1,"合计",bold=True); put(ws,7,2,("=SUM(B4:B6)",LOSS_TOTAL_F),fmt=NUM2,bold=True)
put(ws,7,3,("=SUM(C4:C6)",1.0),fmt=PCT6,bold=True); put(ws,7,4,"差异=0")
put(ws,9,1,"仓库×损耗路径矩阵",bold=True); ws.merge_cells("A9:F9")
for j,h in enumerate(["仓库","破损金额(元)","丢失金额(元)","盘亏金额(元)","损耗合计(元)","占总损耗"],1): put(ws,10,j,h,bold=True,fill=HDR)
for i,(dc_code,dc) in [(11,("DC-E1","华东仓")),(12,("DC-S2","华南仓"))]:
    st=DC_STATS[dc_code]
    vals=[dc,
      (f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$C$4:$C$39,\"{dc}\",'损耗事件复算'!$F$4:$F$39,\"破损\")",st["dmg"]),
      (f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$C$4:$C$39,\"{dc}\",'损耗事件复算'!$F$4:$F$39,\"丢失\")",st["los"]),
      (f"=SUMIFS('盘点复算'!$E$4:$E$15,'盘点复算'!$B$4:$B$15,\"{dc}\")",st["count"]),
      (f"=B{i}+C{i}+D{i}",st["total"]),
      (f"=E{i}/'核算结论总览'!$B$22",st["total"]/LOSS_TOTAL_F)]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=NUM2 if j in (2,3,4,5) else PCT6 if j==6 else None)
put(ws,13,1,"合计",bold=True)
put(ws,13,2,("=SUM(B11:B12)",DMG_T),fmt=NUM2,bold=True); put(ws,13,3,("=SUM(C11:C12)",LOS_T),fmt=NUM2,bold=True)
put(ws,13,4,("=SUM(D11:D12)",float(CNT_T)),fmt=NUM2,bold=True); put(ws,13,5,("=SUM(E11:E12)",LOSS_TOTAL_F),fmt=NUM2,bold=True)
put(ws,13,6,("=SUM(F11:F12)",1.0),fmt=PCT6,bold=True)
put(ws,15,1,"作业环节归因（事件损耗口径）",bold=True); ws.merge_cells("A15:F15")
for j,h in enumerate(["作业环节","金额(元)","占事件损耗","说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,s in enumerate(STAGES,17):
    put(ws,i,1,s); put(ws,i,2,(f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$G$4:$G$39,\"{s}\")",STAGE_PARTS[s]),fmt=NUM2)
    put(ws,i,3,(f"=B{i}/$B$22",STAGE_SHARES[s]),fmt=PCT6); put(ws,i,4,"含承运段" if s=="运输" else "")
put(ws,22,1,"合计",bold=True); put(ws,22,2,("=SUM(B17:B21)",EV_TOTAL),fmt=NUM2,bold=True)
put(ws,22,3,("=SUM(C17:C21)",1.0),fmt=PCT6,bold=True)
put(ws,24,1,"根因类别归因（事件损耗口径）",bold=True); ws.merge_cells("A24:F24")
for j,h in enumerate(["根因归因","金额(元)","事件数","占事件损耗","主损耗类型"],1): put(ws,25,j,h,bold=True,fill=HDR)
root_dtype={}
for e in EVENTS: root_dtype.setdefault(e["root"],set()).add(e["dtype"])
root_sorted=sorted(ROOT_PARTS.items(),key=lambda kv:-kv[1])
for i,(root,amt) in enumerate(root_sorted,26):
    assert len(root_dtype[root])==1
    put(ws,i,1,root); put(ws,i,2,(f"=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$K$4:$K$39,\"{root}\")",amt),fmt=NUM2)
    put(ws,i,3,(f"=COUNTIFS('损耗事件复算'!$K$4:$K$39,\"{root}\")",sum(1 for e in EVENTS if e["root"]==root)),fmt=INT)
    put(ws,i,4,(f"=B{i}/$B$35",amt/EV_TOTAL),fmt=PCT6); put(ws,i,5,list(root_dtype[root])[0])
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B26:B34)",EV_TOTAL),fmt=NUM2,bold=True)
put(ws,35,3,("=SUM(C26:C34)",36),fmt=INT,bold=True); put(ws,35,4,("=SUM(D26:D34)",1.0),fmt=PCT6,bold=True)
put(ws,37,1,"盘亏归因（盘点口径）",bold=True); ws.merge_cells("A37:F37")
for j,h in enumerate(["盘亏归因","盘亏金额(元)","单元数","占盘亏","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
cause_sorted=sorted(CAUSE_PARTS.items(),key=lambda kv:-kv[1])
cause_note={"盘点差异未查明":"多单元分散差异，需专项排查","系统库存偏差":"玩具SKU多，系统库存偏差集中",
            "错发漏发":"奶粉串码错发为主","退货未入账":"退货未及时入账形成账实差"}
for i,(cause,amt) in enumerate(cause_sorted,39):
    put(ws,i,1,cause); put(ws,i,2,(f"=SUMIFS('盘点复算'!$E$4:$E$15,'盘点复算'!$I$4:$I$15,\"{cause}\")",amt),fmt=NUM2)
    put(ws,i,3,(f"=COUNTIFS('盘点复算'!$I$4:$I$15,\"{cause}\")",len(CAUSE_UNITS[cause])),fmt=INT)
    put(ws,i,4,(f"=B{i}/'核算结论总览'!$B$21",amt/float(CNT_T)),fmt=PCT6); put(ws,i,5,cause_note.get(cause,""))
put(ws,43,1,"合计",bold=True); put(ws,43,2,("=SUM(B39:B42)",float(CNT_T)),fmt=NUM2,bold=True)
put(ws,43,3,("=SUM(C39:C42)",12),fmt=INT,bold=True); put(ws,43,4,("=SUM(D39:D42)",1.0),fmt=PCT6,bold=True)
put(ws,45,1,"责任判定归因（事件损耗口径）",bold=True); ws.merge_cells("A45:F45")
for j,h in enumerate(["责任判定","金额(元)","事件数","占事件损耗"],1): put(ws,46,j,h,bold=True,fill=HDR)
for i,st_name in enumerate(STATUSES,47):
    put(ws,i,1,st_name); put(ws,i,2,(f"=SUMIF('损耗事件复算'!$L$4:$L$39,\"{st_name}\",'损耗事件复算'!$J$4:$J$39)",STATUS_PARTS[st_name]),fmt=NUM2)
    put(ws,i,3,(f"=COUNTIF('损耗事件复算'!$L$4:$L$39,\"{st_name}\")",STATUS_CNT[st_name]),fmt=INT)
    put(ws,i,4,(f"=B{i}/$B$50",STATUS_PARTS[st_name]/EV_TOTAL),fmt=PCT6)
put(ws,50,1,"合计",bold=True); put(ws,50,2,("=SUM(B47:B49)",EV_TOTAL),fmt=NUM2,bold=True)
put(ws,50,3,("=SUM(C47:C49)",36),fmt=INT,bold=True); put(ws,50,4,("=SUM(D47:D49)",1.0),fmt=PCT6,bold=True)
put(ws,51,1,"损耗定责率",bold=True); put(ws,51,2,("=B47/B50",SETTLE_RATE),fmt=PCT6,bold=True)
put(ws,51,3,"目标≥90%",bold=True); put(ws,51,4,("=IF(B51>=0.9,\"达标\",\"未达标\")","未达标"))
stage_2sum=STAGE_PARTS["拣选"]+STAGE_PARTS["仓储"]
findings=[
 f"盘亏为主导损耗路径：盘亏{float(CNT_T):,.2f}元占总损耗{pct6(TYPE_SHARES['盘亏'])}，其中盘点差异未查明{CAUSE_PARTS['盘点差异未查明']:,.2f}元、错发漏发{CAUSE_PARTS['错发漏发']:,.2f}元、系统库存偏差{CAUSE_PARTS['系统库存偏差']:,.2f}元、退货未入账{CAUSE_PARTS['退货未入账']:,.2f}元。",
 f"运输为主导作业环节：运输损耗{STAGE_PARTS['运输']:,.2f}元占事件损耗{pct6(STAGE_SHARES['运输'])}，含承运交接差异与温控失效；拣选+仓储合计{stage_2sum:,.2f}元占{pct6(stage_2sum/EV_TOTAL)}。",
 f"U01奶粉辅食（{pct6(UNIT_STATS['U01']['rate'])}>0.60%）与U05母婴玩具（{pct6(UNIT_STATS['U05']['rate'])}>0.80%）为品类超标单元；DC-E1综合损耗率{pct6(DC_STATS['DC-E1']['rate'])}处关注档、DC-S2 {pct6(DC_STATS['DC-S2']['rate'])}达标。",
 f"8起单笔≥3000.00元事件已全部立案；待核实{STATUS_CNT['待核实']}起、申诉中{STATUS_CNT['申诉中']}起，定责率{pct6(SETTLE_RATE)}低于90%目标。",
 f"触发规则R2/R4/R5；R1综合与华东仓关注、华南仓达标；R6双仓盘点准确率均≥99.0%达标。"]
for k,n in enumerate(findings,53): ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[18,16,12,14,14,50]); wrap_all(ws,1); ws.freeze_panes="A4"
print("attrition sheet done")

# 措施方案与KPI
ws=wb.create_sheet("措施方案与KPI")
ws.cell(1,1,f"{ENTITY} · 防损措施方案与KPI跟踪").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["编号","措施名称","针对发现","措施内容","责任岗位","启动日期","目标节点","预期效果","关联KPI","关联实算值"],1): put(ws,3,j,h,bold=True,fill=HDR)
jcalc=[("=SUM('盘点复算'!$E$4:$E$15)",float(CNT_T),NUM2),
       ("=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$G$4:$G$39,\"运输\")",STAGE_PARTS["运输"],NUM2),
       ("=SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$G$4:$G$39,\"拣选\")+SUMIFS('损耗事件复算'!$J$4:$J$39,'损耗事件复算'!$G$4:$G$39,\"仓储\")",stage_2sum,NUM2),
       ("='根因归因分析'!$B$51",SETTLE_RATE,PCT6),
       ("=SUM('损耗事件复算'!$O$4:$O$39)",float(R3_MAJOR_N),INT),
       ("=COUNTIF('阈值判定统计'!$D$4:$D$9,1)",3,INT)]
for i,m in enumerate(PLAN_MEASURES,4):
    for j,v in enumerate(m,1): put(ws,i,j,v)
    put(ws,i,10,jcalc[i-4],fmt=jcalc[i-4][2])
put(ws,12,1,"KPI跟踪",bold=True); ws.merge_cells("A12:H12")
for j,h in enumerate(["KPI编号","KPI名称","口径","目标值","本期值","目标差","达成判定","监控频率"],1): put(ws,13,j,h,bold=True,fill=HDR)
kpi_calc=[
 ("='出库与损耗率核算'!$G$20",OVERALL_RATE,"<=","未达标"),
 ("=COUNTIF('出库与损耗率核算'!$K$4:$K$15,\"达标\")/12",GRADE_DIST["达标"]/12,">=","未达标"),
 ("=MIN('盘点复算'!$G$18:$G$19)",ACCURACY_MIN,">=","达标"),
 ("='根因归因分析'!$B$51",SETTLE_RATE,">=","未达标"),
 ("=SUM('损耗事件复算'!$P$4:$P$39)/SUM('损耗事件复算'!$O$4:$O$39)",1.0,">=","达标"),
 ("=AVERAGE('说明与快照'!$C$47:$C$52)",EX_RATE,">=","达标")]
for i,(kid,kname,caliber,target,actual,ttext,freq,verdict) in enumerate(KPI_DEFS,14):
    kf,ke,kcmp,kverdict=kpi_calc[i-14]
    put(ws,i,1,kid); put(ws,i,2,kname); put(ws,i,3,caliber); put(ws,i,4,target,fmt=PCT6)
    put(ws,i,5,(kf,ke),fmt=PCT6)
    put(ws,i,6,(f"=E{i}-D{i}",ke-float(target)),fmt=PCT6)
    put(ws,i,7,(f"=IF(E{i}{kcmp}D{i},\"达标\",\"未达标\")",kverdict))
    put(ws,i,8,freq)
put(ws,20,1,"复盘机制",bold=True); ws.merge_cells("A20:E20")
for j,h in enumerate(["机制","频率/触发","输出","责任岗位","升级路径"],1): put(ws,21,j,h,bold=True,fill=HDR)
for i,r in enumerate(REVIEW_RULES,22):
    for j,v in enumerate(r,1): put(ws,i,j,v)
put(ws,28,1,"本期触发项",bold=True); ws.merge_cells("A28:J28")
triggers=[
 "R2品类超标：U01奶粉辅食、U05母婴玩具损耗率超品类阈值，纳入N-01盘亏专项治理与N-03差错防控。",
 "R4类型主导：盘亏占总损耗63.41%超60%阈值，主导路径为盘点差异与错发漏发，落实N-01周转盘复核与48小时查因。",
 "R5环节主导：运输占事件损耗50.19%超50%阈值，落实N-02承运赔付条款、签收拍照与在途监控。",
 "KPI未达标：K1综合损耗率、K2品类达标率、K4定责率未达标，由N-04定责闭环与N-06看板复盘跟踪。",
 "已达标项：K3盘点准确率、K5重大事件立案率、K6既有措施执行率达标，维持现有机制。"]
for k,n in enumerate(triggers,29): ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=10)
autowidth(ws,[8,16,44,52,12,12,12,40,10,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 说明与快照
ws=wb.create_sheet("说明与快照")
ws.cell(1,1,f"{ENTITY} · 口径说明与数据快照").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["口径项","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes_snap=[
 ("损耗口径","损耗金额=破损+丢失（事件台账）+盘亏（月末盘点台账）；盘盈不抵减损耗、单独披露。"),
 ("损耗率分母","出库金额（不含税出库口径），品类阈值：奶粉辅食0.60%、其余品类0.80%。"),
 ("DC分级","综合损耗率≤0.50%达标、(0.50%,0.80%]关注、>0.80%红线；品类超标按单元判定。"),
 ("单笔阈值","单笔损耗金额≥3000.00元须专项核查立案，未立案须24小时补办。"),
 ("责任判定","已定责/待核实/申诉中三态；定责率=已定责事件金额/事件损耗总额。"),
 ("盘点口径","净盘亏=盘亏-盘盈；盘点准确率=1-净盘亏/账面金额，按仓汇总。"),
 ("占比口径","类型占比分母=损耗合计；环节/根因/定责占比分母=事件损耗合计；盘亏归因占比分母=盘亏合计。"),
 ("环节归因","仅事件损耗（破损+丢失）口径，盘亏无作业环节不参与环节归因。"),
 ("金额精度","Decimal+ROUND_HALF_UP保留2位；损耗率与占比保留6位小数。"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对能力选项。")]
for i,(k,v) in enumerate(notes_snap,4): put(ws,i,1,k,bold=True); put(ws,i,2,v)
put(ws,15,1,"单元损耗快照",bold=True); ws.merge_cells("A15:E15")
for j,h in enumerate(["单元编号","仓库","品类","出库金额(元)","损耗率阈值"],1): put(ws,16,j,h,bold=True,fill=HDR)
for i,(uid,u) in enumerate(UNITS.items(),17):
    for j,v in enumerate([uid,u["dc"],u["cat"],u["outbound"],u["threshold"]],1):
        put(ws,i,j,v,fmt=NUM2 if j==4 else PCT6 if j==5 else None)
put(ws,30,1,"盘点快照",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["单元编号","账面金额(元)","盘亏金额(元)","盘盈金额(元)","盘亏归因","盘点方式"],1): put(ws,31,j,h,bold=True,fill=HDR)
for i,(uid,c) in enumerate(COUNTS.items(),32):
    for j,v in enumerate([uid,c["book"],c["short"],c["gain"],c["cause"],c["method"]],1):
        put(ws,i,j,v,fmt=NUM2 if j in (2,3,4) else None)
put(ws,45,1,"既有措施快照",bold=True); ws.merge_cells("A45:E45")
for j,h in enumerate(["措施编号","措施名称","执行率","覆盖范围","责任部门"],1): put(ws,46,j,h,bold=True,fill=HDR)
for i,m in enumerate(EXISTING_MEASURES,47):
    for j,v in enumerate(m,1): put(ws,i,j,v,fmt=PCT6 if j==3 else None)
put(ws,54,1,"阈值规则快照",bold=True); ws.merge_cells("A54:C54")
for j,h in enumerate(["规则编号","规则名称","判定口径"],1): put(ws,55,j,h,bold=True,fill=HDR)
for i,r in enumerate(RULES,56):
    for j,v in enumerate(r,1): put(ws,i,j,v)
autowidth(ws,[16,60]); wrap_all(ws,1)
for rng in ["A16:E16","A31:F31","A46:E46","A55:C55"]:
    for row in ws[rng]:
        for c in row: c.fill=HDR; c.font=HF
ws.freeze_panes="A4"
print("sheets 5-8 done")

# ---------- readback validation ----------
name="仓储中心损耗防控与防损措施方案报告.xlsx"; path=os.path.join(DEL,name)
formula_count=len(EXPECT)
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

# ---------- stats core ----------
TODAY=date.today().isoformat()
root_sorted_stats=sorted(ROOT_PARTS.items(),key=lambda kv:-kv[1])
cause_sorted_stats=sorted(CAUSE_PARTS.items(),key=lambda kv:-kv[1])
stage_sorted_stats=sorted(STAGE_PARTS.items(),key=lambda kv:-kv[1])
CLOSURE={
 "unit_total":len(UNITS)-12,"event_total":len(EVENTS)-36,"count_record_total":len(COUNTS)-12,
 "event_type_split":DMG_T+LOS_T-EV_TOTAL,"event_vs_types":EV_TOTAL-(DMG_T+LOS_T),
 "loss_three_way":LOSS_TOTAL_F-(DMG_T+LOS_T+float(CNT_T)),
 "stage_sum":sum(STAGE_PARTS.values())-EV_TOTAL,"root_sum":sum(ROOT_PARTS.values())-EV_TOTAL,
 "status_sum":sum(STATUS_PARTS.values())-EV_TOTAL,"cause_sum":sum(CAUSE_PARTS.values())-float(CNT_T),
 "grade_sum":sum(GRADE_DIST.values())-12,"major_split":len(MAJOR_FILED)+len(MAJOR_UNFILED)-len(MAJOR_EVENTS),
 "pending_split":STATUS_CNT["待核实"]+STATUS_CNT["申诉中"]-6,
 "dc_outbound":sum(DC_STATS[c]["outbound"] for c,_d in DCS)-OUT_TOTAL,
 "dc_loss":sum(DC_STATS[c]["total"] for c,_d in DCS)-LOSS_TOTAL_F,
 "type_share_sum":sum(TYPE_SHARES.values())-1.0,"stage_share_sum":sum(STAGE_SHARES.values())-1.0,
}
assert all(abs(v)<0.005 for v in CLOSURE.values()),CLOSURE
stats_core={
 "period":PERIOD,"count_date":COUNT_DATE.isoformat(),"report_base":REPORT_BASE.isoformat(),
 "dc_total":len(DCS),"category_total":len(CATS),"unit_total":len(UNITS),"unit_matrix":"2仓×6品类=12单元",
 "outbound_total":OUT_TOTAL,
 "event_total":len(EVENTS),"damage_event_count":sum(1 for e in EVENTS if e["dtype"]=="破损"),"loss_event_count":sum(1 for e in EVENTS if e["dtype"]=="丢失"),
 "event_amount_total":EV_TOTAL,"damage_amount_total":DMG_T,"loss_amount_total":LOS_T,
 "count_record_total":len(COUNTS),"book_total":BOOK_T,"short_total":float(CNT_T),"gain_total":float(GAIN_T),"net_total":float(NET_T),
 "loss_total":LOSS_TOTAL_F,"overall_loss_rate":OVERALL_RATE,"overall_loss_rate_pct6":pct6(OVERALL_RATE),
 "type_amounts":TYPE_PARTS,"type_shares":TYPE_SHARES,"type_share_pct6":{k:pct6(v) for k,v in TYPE_SHARES.items()},
 "stage_amounts":STAGE_PARTS,"stage_shares":STAGE_SHARES,"stage_share_pct6":{k:pct6(v) for k,v in STAGE_SHARES.items()},
 "dominant_type":DOMINANT_TYPE,"dominant_type_share":TYPE_SHARES[DOMINANT_TYPE],"dominant_stage":DOMINANT_STAGE,"dominant_stage_share":STAGE_SHARES[DOMINANT_STAGE],
 "status_amounts":STATUS_PARTS,"status_counts":STATUS_CNT,
 "settled_amount":SETTLED_AMT,"settle_rate":SETTLE_RATE,"settle_rate_pct6":pct6(SETTLE_RATE),
 "root_amounts":{k:v for k,v in root_sorted_stats},"root_counts":{r:sum(1 for e in EVENTS if e["root"]==r) for r,_a in root_sorted_stats},
 "root_share_pct6":{k:pct6(v/EV_TOTAL) for k,v in root_sorted_stats},
 "cause_amounts":{k:v for k,v in cause_sorted_stats},"cause_unit_counts":{c:len(CAUSE_UNITS[c]) for c,_a in cause_sorted_stats},
 "cause_share_pct6":{k:pct6(v/float(CNT_T)) for k,v in cause_sorted_stats},
 "dc_stats":{c:dict(dc=DC_STATS[c]["dc"],outbound=DC_STATS[c]["outbound"],damage=DC_STATS[c]["dmg"]+DC_STATS[c]["los"],count=DC_STATS[c]["count"],total=DC_STATS[c]["total"],rate=DC_STATS[c]["rate"],rate_pct6=pct6(DC_STATS[c]["rate"]),grade=DC_STATS[c]["dc_grade"],accuracy=DC_STATS[c]["accuracy"],accuracy_pct6=pct6(DC_STATS[c]["accuracy"])) for c,_d in DCS},
 "unit_stats":{uid:dict(dc=u["dc"],cat=u["cat"],outbound=u["outbound"],damage=UNIT_STATS[uid]["dmg"]+UNIT_STATS[uid]["los"],count=UNIT_STATS[uid]["count"],total=UNIT_STATS[uid]["total"],rate=UNIT_STATS[uid]["rate"],rate_pct6=pct6(UNIT_STATS[uid]["rate"]),threshold=u["threshold"],threshold_pct6=pct6(u["threshold"]),grade=UNIT_STATS[uid]["grade"],dominant=UNIT_STATS[uid]["dominant"]) for uid,u in UNITS.items()},
 "grade_distribution":dict(GRADE_DIST),"over_rate_units":OVER_RATE_UNITS,
 "major_event_count":R3_MAJOR_N,"major_filed_count":len(MAJOR_FILED),"major_unfiled_count":R3_UNFILED_N,
 "pending_counts":{k:STATUS_CNT[k] for k in ("待核实","申诉中")},
 "rule_results":{
  "R1":{"objects":[dict(name=n,rate=r,grade=g,rate_pct6=pct6(r)) for n,r,g in R1_OBJECTS],"redline_count":sum(1 for _n,_r,g in R1_OBJECTS if g=="红线")},
  "R2":{"over_units":OVER_RATE_UNITS,"over_count":R2_OVER_N,"grade_dist":dict(GRADE_DIST)},
  "R3":{"major_count":R3_MAJOR_N,"unfiled_count":R3_UNFILED_N},
  "R4":{"dominant":DOMINANT_TYPE,"share":TYPE_SHARES[DOMINANT_TYPE],"share_pct6":pct6(TYPE_SHARES[DOMINANT_TYPE]),"trigger":R4_TRIGGER},
  "R5":{"dominant":DOMINANT_STAGE,"share":STAGE_SHARES[DOMINANT_STAGE],"share_pct6":pct6(STAGE_SHARES[DOMINANT_STAGE]),"trigger":R5_TRIGGER},
  "R6":{"accuracy_min":ACCURACY_MIN,"accuracy_min_pct6":pct6(ACCURACY_MIN),"pass":R6_PASS}},
 "triggered_rules":[r for r in ("R2","R4","R5") if {"R2":R2_OVER_N>0,"R4":R4_TRIGGER,"R5":R5_TRIGGER}[r]],
 "kpi_results":[dict(kid=k[0],name=k[1],target=k[3],actual=k[4],verdict=k[7]) for k in KPI_DEFS],
 "existing_measure_count":len(EXISTING_MEASURES),"existing_measure_rate":EX_RATE,"existing_measure_rate_pct6":pct6(EX_RATE),
 "new_measure_count":len(PLAN_MEASURES),"review_rule_count":len(REVIEW_RULES),
 "closure_differences":{k:float(v) for k,v in CLOSURE.items()},
}

# ---------- spec ----------
skill_desc="零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。"
roles="仓储主管、库存主管、风控专员、运营经理、供应链分析师"
ability_options="零售损耗率核算 ||| 防损规则阈值判定 ||| 损耗根因归因 ||| 防损措施方案制定 ||| KPI与复盘机制设计"

prompt=f"""你是{ENTITY}仓储中心防损专员。2026年9月为本核算期，盘点基准日2026-09-30，报告基准日2026-10-08。需对DC-E1华东仓、DC-S2华南仓两个仓储中心完成月度损耗防控核算，输出《仓储中心损耗防控与防损措施方案报告.xlsx》，供仓储负责人防损整改、风控复核和运营层KPI考核使用。

现提供：附件01防损任务书与核算规则；附件02出库销售与品类主数据（2仓×6品类=12个核算单元及品类损耗率阈值）；附件03破损/丢失损耗事件台账（36条，含根因归因、责任判定与核查状态）；附件04月末盘点与盘亏台账（12条）；附件05防损规则阈值、既有措施执行台账、KPI基线与复盘机制参数。

请完成：①按「2仓×6品类」核算单元汇总出库金额，分别复算破损、丢失（事件台账）与盘亏（月末盘点）三路损耗金额，计算单元与仓库综合损耗率；②按R1~R6规则判定：DC综合损耗率分级（≤0.50%达标、(0.50%,0.80%]关注、>0.80%红线）、品类损耗率阈值（奶粉辅食0.60%、其余0.80%）、单笔损耗金额阈值（≥3000.00元须立案）、损耗类型集中度阈值（>60%）、环节损耗占比阈值（>50%）、盘点准确率阈值（≥99.0%）；③按损耗路径×仓库×作业环节×根因类别×责任判定做三路归因，识别主导路径与主导环节；④针对触发规则制定防损措施方案，明确责任岗位、启动/目标节点、预期效果与关联KPI；⑤设计KPI跟踪与周/月/季复盘机制，对K1~K6逐项给出本期值、目标差与达成判定；⑥完成单元、事件、盘点、三路、占比、规则、KPI各层计数与金额勾稽，所有数字须可由附件01~05独立复算。

注意：本题覆盖仓储中心破损/丢失/盘亏三路损耗防控，不涉及门店收银退换场景；盘盈不抵减损耗、单独披露。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；36条事件与12条盘点记录必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《仓储中心损耗防控与防损措施方案报告》目标结论
（{ENTITY} · 2026-09核算期 · DC-E1华东仓/DC-S2华南仓 · 盘点基准日2026-09-30）

一、核算结论
12个核算单元（2仓×6品类）出库金额合计36,500,000.00元；事件损耗（破损+丢失）{EV_TOTAL:,.2f}元，盘亏{float(CNT_T):,.2f}元，损耗合计{LOSS_TOTAL_F:,.2f}元，综合损耗率{pct6(OVERALL_RATE)}。DC-E1华东仓损耗率{pct6(DC_STATS['DC-E1']['rate'])}处关注档、DC-S2华南仓{pct6(DC_STATS['DC-S2']['rate'])}达标。

二、三路损耗归因
破损{DMG_T:,.2f}元（{pct6(TYPE_SHARES['破损'])}）、丢失{LOS_T:,.2f}元（{pct6(TYPE_SHARES['丢失'])}）、盘亏{float(CNT_T):,.2f}元（{pct6(TYPE_SHARES['盘亏'])}），三路合计=损耗合计，差异=0。盘亏为主导损耗路径；盘亏归因中盘点差异未查明{CAUSE_PARTS['盘点差异未查明']:,.2f}元、错发漏发{CAUSE_PARTS['错发漏发']:,.2f}元、系统库存偏差{CAUSE_PARTS['系统库存偏差']:,.2f}元、退货未入账{CAUSE_PARTS['退货未入账']:,.2f}元。

三、规则判定
R2触发：U01奶粉辅食{pct6(UNIT_STATS['U01']['rate'])}>0.60%、U05母婴玩具{pct6(UNIT_STATS['U05']['rate'])}>0.80%品类超标；R3：8起单笔≥3000.00元事件全部立案、未立案0起；R4触发：盘亏占比{pct6(TYPE_SHARES['盘亏'])}>60%；R5触发：运输占事件损耗{pct6(STAGE_SHARES['运输'])}>50%；R1综合与华东仓关注、华南仓达标、无红线对象；R6双仓盘点准确率{pct6(DC_STATS['DC-E1']['accuracy'])}/{pct6(DC_STATS['DC-S2']['accuracy'])}均≥99.0%达标。触发规则3条（R2/R4/R5）。

四、环节与责任归因
已定责30起{SETTLED_AMT:,.2f}元（定责率{pct6(SETTLE_RATE)}）、待核实{STATUS_CNT['待核实']}起{STATUS_PARTS['待核实']:,.2f}元、申诉中{STATUS_CNT['申诉中']}起{STATUS_PARTS['申诉中']:,.2f}元。运输环节{STAGE_PARTS['运输']:,.2f}元占事件损耗{pct6(STAGE_SHARES['运输'])}为主导环节；根因金额前三为运输挤压{ROOT_PARTS['运输挤压']:,.2f}元、搬运操作不当{ROOT_PARTS['搬运操作不当']:,.2f}元、承运交接差异{ROOT_PARTS['承运交接差异']:,.2f}元。

五、防损措施与KPI
6项新防损措施（N-01~N-06）覆盖盘亏专项治理、承运损耗管控、拣选仓储差错防控、定责闭环提速、单笔超阈事件核查、KPI看板与复盘机制。KPI判定：K1综合损耗率{pct6(OVERALL_RATE)}未达标（目标≤0.50%）、K2品类损耗率达标率{pct6(GRADE_DIST['达标']/12)}未达标（≥95%）、K3盘点准确率{pct6(ACCURACY_MIN)}达标、K4定责率{pct6(SETTLE_RATE)}未达标（≥90%）、K5重大事件立案率100.000000%达标、K6既有措施执行率{pct6(EX_RATE)}达标。

六、勾稽与精度
12单元、36事件（破损19+丢失17）、12盘点记录、9类根因、4类盘亏归因、3类责任判定全部闭合；类型/环节/根因/定责占比合计100.000000%；金额Decimal+ROUND_HALF_UP保留2位、百分比保留6位小数，各层勾稽差=0。"""

steps=[
 "锁定口径：以2026-09为核算期、2026-09-30为盘点基准日；损耗=破损+丢失（事件台账）+盘亏（月末盘点），分母统一为不含税出库金额，阈值与KPI以附件01/05为准。",
 "复算出库与损耗：按2仓×6品类汇总12个核算单元出库金额，事件台账按单元×类型汇总破损/丢失，盘点台账取盘亏金额，计算单元与仓库损耗率。",
 "执行规则判定：按R1~R6逐条判定DC分级、品类阈值、单笔立案、类型集中度、环节占比与盘点准确率，标记触发规则与超标/超阈对象。",
 "完成三路归因：按损耗路径×仓库矩阵、五作业环节、9类根因、4类盘亏归因与3类责任判定汇总，识别主导路径、主导环节与定责率。",
 "制定措施与KPI：针对触发规则与未达标KPI制定措施方案，明确责任岗位、节点与预期效果；建立周/月/季复盘与升级/预警机制。",
 "编制报告与闭合：输出逐单元损耗率、规则判定、归因矩阵、措施与KPI跟踪；复核12单元、36事件、12盘点、三路与各占比合计100.000000%、勾稽差均为0。",
]

rubrics=[
 ["损耗率核算完整且口径正确","12个核算单元（2仓×6品类）须逐单元复算出库金额、三路损耗金额与损耗率；出库合计36,500,000.00元、损耗合计212,900.00元、综合损耗率0.583288%；分母统一为不含税出库金额","损耗率是全部阈值判定的分母基础，口径错误会导致规则判定与KPI全盘失真","附件02出库销售台账、附件03/04损耗台账、交付物出库与损耗率核算/核算结论总览","单元12个、事件36条（破损19+丢失17）、盘点12条；综合损耗率0.583288%，容差±0.000001","允许用矩阵或透视展示，但单元级出库、三路金额与损耗率必须可追溯","只给仓库汇总不列单元、把盘盈抵减损耗或分母误用账面金额——核算失败"],
 ["三路损耗归集与占比正确","破损39,800.00元（18.6920%）、丢失38,100.00元（17.8956%）、盘亏135,000.00元（63.4099%）；三路合计=损耗合计，差异=0","三路来自不同台账（事件vs盘点），归集错误会误导主导路径判断","附件03损耗事件台账、附件04盘点台账、交付物根因归因分析","类型占比合计100.000000%；金额容差±0.01元","允许增加分品类损耗率视图，但三路金额与占比不得改变","盘亏按扣除盘盈后的净额入账、占比分母混用——归集错误"],
 ["防损规则阈值判定完整正确","R1~R6全部判定；R2触发（U01奶粉辅食0.696154%>0.60%、U05母婴玩具1.516667%>0.80%）、R3超阈8起全部立案、R4盘亏占比63.4099%>60%触发、R5运输占比50.1926%>50%触发、R1无红线、R6双仓准确率≥99.0%","阈值判定是措施触发的直接依据，漏判或错判会导致措施错配","附件01防损任务书与核算规则、附件05阈值基线、交付物阈值判定统计","触发规则3条（R2/R4/R5）；超标单元2个；超阈事件8起、未立案0起","允许调整判定表结构，但每条规则须给出阈值、判定值与结论","把关注档当红线触发、漏判U05玩具超标或未标记未立案事件——判定失败"],
 ["根因归因到路径/环节/根因正确","三路×仓库矩阵、五作业环节、9类根因、4类盘亏归因全部闭合；运输39,100.00元占事件损耗50.1926%为主导环节；盘亏主导归因为盘点差异未查明54,000.00元","归因决定措施指向，环节主导须与运输承运事实对应","附件03事件根因字段、交付物根因归因分析","环节占比合计100.000000%（事件口径）、根因合计=事件损耗77,900.00元、盘亏归因合计=盘亏135,000.00元","允许合并低频根因，但主导项金额与合计不得改变","把盘亏归入作业环节、根因金额与事件台账不符——归因错误"],
 ["责任判定与定责率计算正确","已定责30起56,800.00元、待核实4起17,200.00元、申诉中2起3,900.00元；定责率72.913992%低于90%目标","定责率是K4考核指标，责任状态直接影响索赔与整改责任归属","附件03责任判定字段、交付物损耗事件复算/根因归因分析","三态合计36起=事件总数；定责率容差±0.000001","允许按责任方细分，但三态金额与事件数必须闭合","把申诉中计入已定责、定责率分母误用含盘亏的损耗合计——口径错误"],
 ["仓库分级与盘点准确率正确","DC-E1综合损耗率0.651818%关注、DC-S2华南仓0.479310%达标、综合0.583288%关注；盘点准确率E1 99.055556%、S2 99.399234%，均≥99.0%达标","DC分级决定资源倾斜方向，盘点准确率是盘点质量底线","交付物出库与损耗率核算/盘点复算/核算结论总览","净盘亏E1 93,500.00元、S2 39,200.00元；准确率容差±0.000001","允许分级阈值展示方式不同，但三档边界与计算口径不得改变","用损耗率充当盘点准确率、净盘亏未扣除盘盈——分级错误"],
 ["防损措施方案可执行且映射规则","≥5项措施，每项含针对发现、措施内容、责任岗位、启动/目标节点、预期效果、关联KPI；须覆盖R2/R4/R5触发项与K1/K2/K4未达标项","措施是报告的行动交付物，映射不全则触发项与未达标KPI无闭环","附件05既有措施台账、交付物措施方案与KPI","6项措施N-01~N-06；关联实算值可回溯（盘亏135,000.00元、运输39,100.00元、定责率72.913992%）","允许措施合并或拆分，但触发规则与未达标KPI须全覆盖","措施与触发项脱节、缺责任岗位或时间节点——方案不可执行"],
 ["KPI与复盘机制设计完整","K1~K6逐项给出口径、目标值、本期值、目标差、达成判定、监控频率；K1/K2/K4未达标、K3/K5/K6达标；周/月/季复盘与升级/预警机制成文","KPI把本期结论转化为持续监控，复盘机制决定闭环有效性","附件05 KPI基线与复盘参数、交付物措施方案与KPI","K1 0.583288%（目标≤0.50%）、K2 83.333333%（≥95%）、K4 72.913992%（≥90%）未达标；K5 100%、K6 91.666667%达标","允许增补KPI，但原6项口径与判定方向不得改变","只列目标不列本期值、损耗率判定方向写反——机制失效"],
 ["统计闭合、舍入与精度正确","单元12、事件36（破损19+丢失17）、盘点12、根因9、盘亏归因4、责任判定3全部闭合；类型/环节/根因/定责占比合计100.000000%；金额2位小数、百分比6位小数；勾稽差=0","审计底稿必须可复算，勾稽差与精度直接影响财务与合规可信度","交付物阈值判定统计闭合校验、各表合计行","损耗合计212,900.00元=事件77,900.00元+盘亏135,000.00元；占比合计100.000000%","允许增加校验项，但分母、精度与互斥分类不得改变","百分比只留2位、跨表金额不一致或闭合差非零——统计错误"],
 ["仓储防损治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先治理U05玩具SKU系统库存偏差、运输承运索赔闭环、定责率提升至90%路径、盘点差异未查明专项排查","加分项考察把核验底稿转化为仓储治理与排期决策的能力","交付物核算结论总览、措施方案与KPI、根因归因分析关键发现","建议须引用具体单元、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或季度评审机制","只复述结论无数据支撑，或建议绕过规则直接放行——不构成加分"],
]

spec={
 "tid":TID,"s2":"零售损耗与防损工作流","s3":"制定零售防损措施","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年零售仓储与损耗防控经验，主导过DC仓储中心月度损耗核算与年度防损体系建设；熟悉破损/丢失/盘亏三路损耗口径、品类与单笔阈值判定、根因归因、承运索赔与定责闭环、盘点准确率管理及损耗KPI与复盘机制设计；能够把事件台账、盘点台账与出库数据转化为可审计、可复算、可执行的防损措施方案报告。",
 "prompt":prompt,
 "attach_list":"附件01_防损任务书与核算规则.xlsx；附件02_出库销售与品类主数据.xlsx；附件03_破损丢失损耗事件台账.xlsx；附件04_月末盘点与盘亏台账.xlsx；附件05_防损措施与KPI基线.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为仓储中心损耗防控不是单表状态检查。附件01固化核算主体、期间、三路损耗口径与R1~R6规则阈值；附件02提供2仓×6品类=12个核算单元的出库金额与品类阈值，是损耗率分母与品类判定的唯一来源；附件03提供36条破损/丢失事件的数量、单位成本、根因、责任判定与核查状态，是事件损耗与环节/根因/定责归因的唯一来源；附件04提供12条月末盘点的账面、盘亏、盘盈与归因，是盘亏金额与盘点准确率的唯一来源；附件05提供既有措施执行率、KPI基线与复盘机制参数，是措施对标与KPI判定的基准。缺任一附件，损耗率、规则判定、归因或KPI均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"仓储中心损耗防控与防损措施方案报告.xlsx（deliverables/，8个工作表：核算结论总览/出库与损耗率核算/损耗事件复算/盘点复算/阈值判定统计/根因归因分析/措施方案与KPI/说明与快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出期间、阈值与核心结论数字；出库与损耗率核算保留12单元出库、三路损耗与DC分级；损耗事件复算保留36条事件的金额复算与重大/立案/责任标记；盘点复算保留12条盘点的实盘、净盘亏与准确率；阈值判定统计给出R1~R6判定、超标单元、超阈事件、待核实申诉清单与闭合校验；根因归因分析给出三路×仓库矩阵、五环节、9类根因、4类盘亏归因与责任判定；措施方案与KPI给出6项措施、K1~K6跟踪与复盘机制；说明与快照保存全部源数据快照。该底稿是仓储防损整改、风控复核与运营考核的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"仓储主管"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="零售损耗率核算 \\|\\|\\| 防损规则阈值判定 \\|\\|\\| 损耗根因归因 \\|\\|\\| 防损措施方案制定 \\|\\|\\| KPI与复盘机制设计 [5/5]"
task_md=f'''---
title: 制定零售防损措施 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定零售防损措施 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 制定零售防损措施 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby仓储中心2026年9月损耗防控。核算期为2026-09，盘点基准日2026-09-30，覆盖DC-E1华东仓、DC-S2华南仓两个仓储中心、2仓×6品类=12个核算单元。损耗三路为破损/丢失（36条事件台账）与盘亏（12条月末盘点台账）。任务链路为出库与损耗率核算→R1~R6规则阈值判定→三路根因归因→防损措施方案→KPI与复盘机制→统计勾稽闭合。

## 与同波其他题区隔

- 本题做**仓储中心损耗防控与防损措施制定**，不做门店收银退换防损（T6同s3同meta但场景为门店收银扫码核验/退货欺诈/小票合规，损耗源与措施类型完全不同）。
- 本题做**措施制定**，不做损耗原因调查归集计价（T3）也不做防损措施效果监控（T4仓储/T5门店）。
- 核心证据是三路损耗（破损+丢失+盘亏）、6条规则阈值、9类根因、4类盘亏归因、3类责任判定与K1~K6。
- 场景锚点为仓储中心月度损耗防控报告，不是异常退款识别、门店商品损耗核算或平台清退核验。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 单元：12个（2仓×6品类）；出库合计{OUT_TOTAL:,.2f}元；事件36条（破损{sum(1 for e in EVENTS if e['dtype']=='破损')}+丢失{sum(1 for e in EVENTS if e['dtype']=='丢失')}）；盘点12条。
- 损耗：事件损耗{EV_TOTAL:,.2f}元、盘亏{float(CNT_T):,.2f}元、损耗合计{LOSS_TOTAL_F:,.2f}元、综合损耗率{pct6(OVERALL_RATE)}；E1 {pct6(DC_STATS['DC-E1']['rate'])}关注、S2 {pct6(DC_STATS['DC-S2']['rate'])}达标。
- 三路：破损{DMG_T:,.2f}（{pct6(TYPE_SHARES['破损'])}）、丢失{LOS_T:,.2f}（{pct6(TYPE_SHARES['丢失'])}）、盘亏{float(CNT_T):,.2f}（{pct6(TYPE_SHARES['盘亏'])}）。
- 规则：R2超标{R2_OVER_N}单元（U01/U05）、R3超阈{R3_MAJOR_N}起全立案、R4盘亏{pct6(TYPE_SHARES['盘亏'])}>60%、R5运输{pct6(STAGE_SHARES['运输'])}>50%、R6双仓准确率≥99.0%；触发规则3条。
- 归因：运输{STAGE_PARTS['运输']:,.2f}元占事件损耗{pct6(STAGE_SHARES['运输'])}主导；定责率{pct6(SETTLE_RATE)}（已定责{STATUS_CNT['已定责']}起/待核实{STATUS_CNT['待核实']}起/申诉中{STATUS_CNT['申诉中']}起）。
- KPI：K1/K2/K4未达标，K3/K5/K6达标；措施6项、复盘机制5条。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_防损任务书与核算规则.xlsx、附件02_出库销售与品类主数据.xlsx、附件03_破损丢失损耗事件台账.xlsx、附件04_月末盘点与盘亏台账.xlsx、附件05_防损措施与KPI基线.xlsx
- `deliverables/`（1）：仓储中心损耗防控与防损措施方案报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定零售防损措施 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定零售防损措施

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售损耗与防损工作流 |
| 三级Skill | 制定零售防损措施 |
| 场景 | 仓储中心损耗防控：2仓×6品类三路损耗核算、R1~R6阈值判定、根因归因、防损措施与KPI复盘 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：零售损耗率核算、防损规则阈值判定、损耗根因归因、防损措施方案制定、KPI与复盘机制设计。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 核算期：2026-09；盘点基准日：2026-09-30；报告基准日：2026-10-08。
- 对象：DC-E1华东仓、DC-S2华南仓；12个核算单元=2仓×6品类（奶粉辅食/纸尿裤/湿巾/洗护用品/母婴玩具/服饰）。
- 损耗三路：破损+丢失走事件台账（36条）、盘亏走月末盘点台账（12条）；盘盈不抵减、单独披露。
- 规则R1~R6：DC综合分级（≤0.50%达标/(0.50%,0.80%]关注/>0.80%红线）、品类阈值（奶粉辅食0.60%、其余0.80%）、单笔≥3000.00元须立案、类型集中度>60%、环节占比>50%、盘点准确率≥99.0%。
- 归因链：损耗路径×仓库→五作业环节→9类根因→4类盘亏归因→3类责任判定→定责率。
- KPI：K1综合损耗率、K2品类达标率、K3盘点准确率、K4定责率、K5重大事件立案率、K6既有措施执行率；周/月/季复盘+升级+预警。

## 与同波题目的实质区隔

本题是「制定零售防损措施」P1题，场景为**仓储中心损耗防控**（破损/丢失/盘亏三路+仓储作业环节归因）。同s3同meta的T6（7709037546001207094）为**门店收银退换防损**（扫码核验/退货欺诈/小票合规），损耗源、证据台账与措施类型完全不同，不得混用模板。与T3（调查商品损耗原因）相比，本题不做损耗事件归集计价与根因调查报告，而做阈值判定+措施方案+KPI复盘；与T4（监控防损措施效果）相比，本题是措施制定而非效果监控。

## 关键数字（stats.json实算）

- 出库合计{OUT_TOTAL:,.2f}元；事件损耗{EV_TOTAL:,.2f}元、盘亏{float(CNT_T):,.2f}元、损耗合计{LOSS_TOTAL_F:,.2f}元、综合损耗率{pct6(OVERALL_RATE)}。
- DC分级：E1 {pct6(DC_STATS['DC-E1']['rate'])}关注、S2 {pct6(DC_STATS['DC-S2']['rate'])}达标、综合关注；超标单元U01（{pct6(UNIT_STATS['U01']['rate'])}>0.60%）、U05（{pct6(UNIT_STATS['U05']['rate'])}>0.80%）。
- 三路占比：破损{pct6(TYPE_SHARES['破损'])}、丢失{pct6(TYPE_SHARES['丢失'])}、盘亏{pct6(TYPE_SHARES['盘亏'])}；主导环节运输{pct6(STAGE_SHARES['运输'])}。
- 规则触发：R2/R4/R5三条；R3超阈{R3_MAJOR_N}起全部立案；R6双仓准确率{pct6(DC_STATS['DC-E1']['accuracy'])}/{pct6(DC_STATS['DC-S2']['accuracy'])}达标。
- 责任：已定责{STATUS_CNT['已定责']}起{SETTLED_AMT:,.2f}元、待核实{STATUS_CNT['待核实']}起、申诉中{STATUS_CNT['申诉中']}起；定责率{pct6(SETTLE_RATE)}未达标。
- KPI：K1 {pct6(OVERALL_RATE)}未达标、K2 {pct6(GRADE_DIST['达标']/12)}未达标、K3 {pct6(ACCURACY_MIN)}达标、K4 {pct6(SETTLE_RATE)}未达标、K5 100%达标、K6 {pct6(EX_RATE)}达标。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_防损任务书与核算规则.xlsx、附件02_出库销售与品类主数据.xlsx、附件03_破损丢失损耗事件台账.xlsx、附件04_月末盘点与盘亏台账.xlsx、附件05_防损措施与KPI基线.xlsx
- deliverables/：仓储中心损耗防控与防损措施方案报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"period":PERIOD,"count_date":COUNT_DATE.isoformat(),"report_base":REPORT_BASE.isoformat(),
 "single_event_limit":SINGLE_EVENT_LIMIT,"type_conc_limit":TYPE_CONC_LIMIT,"stage_share_limit":STAGE_SHARE_LIMIT,"accuracy_limit":ACCURACY_LIMIT,
 "dc_rate_good":DC_RATE_GOOD,"dc_rate_watch":DC_RATE_WATCH,"category_thresholds":THRESH,
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "attachment_count":5,"deliverable_count":1,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","loss_total":LOSS_TOTAL_F,"overall_rate_pct6":pct6(OVERALL_RATE),"triggered_rules":stats_core["triggered_rules"],"sheets":wb.sheetnames},ensure_ascii=False))
