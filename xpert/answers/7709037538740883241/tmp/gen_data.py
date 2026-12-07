#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037538740883241 618大促期间经营异常专项识别。"""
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

TID = "7709037538740883241"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PROMO_START, PROMO_END = date(2026, 6, 1), date(2026, 6, 20)
BASE_DATE = date(2026, 6, 21)                 # 识别基准日（窗口次日）
WINDOW_DAYS = 20
HOLIDAYS = {date(2026, 6, 19), date(2026, 6, 20)}   # 端午假期落在窗口内的两天
NORMAL_DAYS = 30                              # 日常基线窗口 2026-05-02~05-31
BASELINE_LABEL_D = "2026-05-02至2026-05-31（日常30日均值）"
BASELINE_LABEL_P = "2025-06-01至2025-06-20（去年618同期日均）"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xr(x, n):
    q = Decimal(1).scaleb(-int(n))
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))
def dt(s): return date.fromisoformat(s)

# ---------- 门店主数据与基线 ----------
# id, 店名, 区域, 可售面积m2,
# 日常基线(30日均): 客流,订单,销售额,人时 ; 促销基线(去年618日均): 客流,订单,销售额,人时
# g=2026促销相对去年同期增长系数; mult=(t,o,s,h)窗口级异常系数;
# closed=歇业日序号集; bad={日序号:(客流系数,订单系数,销售额系数,人时系数)};
# act=(满减,直播场次,地推天数,会员日)
STORES = [
 ("S01","棉朵BloomBaby 五角场万达店","上海",420, 620,52,46800,44, 880,78,78000,52, 1.18, (1,1,1,1), set(), {}, ("是",3,3,"是")),
 ("S02","棉朵BloomBaby 徐家汇港汇店","上海",380, 580,50,43500,42, 820,74,72000,50, 1.15, (1,1,1,1), set(), {}, ("是",3,3,"是")),
 ("S03","棉朵BloomBaby 静安寺久光店","上海",310, 540,46,37800,40, 760,68,64000,46, 1.12, (1,1,1,1), set(), {}, ("是",3,2,"是")),
 ("S04","棉朵BloomBaby 武康路复旦店","上海",260, 430,38,27900,34, 600,54,47000,40, 1.10, (1,1,1,1), set(), {}, ("是",2,2,"是")),
 ("S05","棉朵BloomBaby 环球港店","上海",350, 560,48,39200,40, 800,72,68000,48, 1.22, (1,1,1,1), set(), {}, ("是",3,3,"是")),
 ("S06","棉朵BloomBaby 前滩太古里店","上海",400, 600,51,45000,43, 850,76,75000,51, 1.16, (1,1,1,1), set(), {}, ("是",3,3,"是")),
 # S07 转化率崩盘+人效被摊薄 -> R2+R4 -> P1
 ("S07","棉朵BloomBaby 杭州万象城店","浙江",330, 500,44,35200,38, 720,66,60000,44, 1.10, (1.00,0.58,0.68,0.92), set(), {}, ("是",2,1,"是")),
 # S08 客流+销售双降+单日暴跌+活动缺失 -> R1+R3+R4+R5+R6 -> P0
 ("S08","棉朵BloomBaby 南京德基店","江苏",280, 470,40,32900,36, 680,62,56000,42, 1.05, (0.55,0.60,0.58,1.00), set(), {17:(0.30,0.30,0.15,0.60)}, ("否",0,0,"否")),
 # S09 排班人时虚高、人效低 -> R4 -> P2
 ("S09","棉朵BloomBaby 苏州观前街店","江苏",240, 450,40,30600,36, 660,60,54000,42, 1.15, (1.00,1.00,0.95,1.45), set(), {}, ("是",3,2,"是")),
 # S10 单日暴跌(系统故障半天) -> R6 -> P2
 ("S10","棉朵BloomBaby 杭州湖滨银泰店","浙江",290, 480,42,33600,37, 700,64,58000,44, 1.12, (1,1,1,1), set(), {17:(0.30,0.30,0.15,0.60)}, ("是",3,3,"是")),
 # S11 客流骤降但销售额守住 -> R3 -> P2
 ("S11","棉朵BloomBaby 宁波天一店","浙江",250, 440,39,28600,35, 640,58,52000,42, 1.15, (0.52,0.88,0.92,1.00), set(), {}, ("否",1,0,"否")),
 # S12 促销期闭店4天+整体低迷 -> R1+R3+R4 -> P0(坪效按营业天数口径未触发R5)
 ("S12","棉朵BloomBaby 合肥万象城店","安徽",310, 520,45,35100,39, 740,68,62000,46, 1.00, (0.78,0.78,0.75,1.00), {8,9,10,11}, {}, ("是",1,0,"否")),
]

# 活动阶段（促销窗口内）：预售 6/1-6/3，开门红 6/4-6/6，高潮 6/7-6/15，返场 6/16-6/20
PHASE_NAME = {1:"预售期",2:"预售期",3:"预售期",4:"开门红",5:"开门红",6:"开门红",
              7:"高潮期",8:"高潮期",9:"高潮期",10:"高潮期",11:"高潮期",12:"高潮期",13:"高潮期",
              14:"高潮期",15:"高潮期",16:"返场期",17:"返场期",18:"返场期",19:"返场期",20:"返场期"}
PHASE_SALES = {1:0.70,2:0.70,3:0.70,4:1.60,5:1.60,6:1.60,
               7:1.40,8:1.40,9:1.40,10:1.40,11:1.40,12:1.40,13:1.40,
               14:1.40,15:1.40,16:1.10,17:1.10,18:1.10,19:1.10,20:1.10}
PHASE_HOURS = {1:0.90,2:0.90,3:0.90,4:1.35,5:1.35,6:1.35,
               7:1.25,8:1.25,9:1.25,10:1.25,11:1.25,12:1.25,13:1.25,
               14:1.25,15:1.25,16:1.10,17:1.10,18:1.10,19:1.10,20:1.10}
HOLIDAY_MULT = 0.72      # 节假日客流/订单/销售额系数（端午出行分流）
HOLIDAY = lambda d: (PROMO_START + timedelta(days=d-1)) in HOLIDAYS

def jitter(si, d, f):
    return 1 + (((si*37 + d*11 + f*5) % 17) - 8) * 0.004   # ±3.2% 确定性波动

RULES = [
 ("R1","销售额达成异常","促销期日均销售额 ÷ 促销基线日均销售额 < 0.80","0.80","促销基线"),
 ("R2","转化率异常","促销期转化率 < min(日常基线转化率,促销基线转化率) × 0.90","0.90","双基线取低"),
 ("R3","客流不足异常","促销期日均客流 ÷ 促销基线日均客流 < 0.80","0.80","促销基线"),
 ("R4","人效偏低异常","促销期人效 ÷ 促销基线人效 < 0.85","0.85","促销基线"),
 ("R5","坪效偏低异常","促销期坪效 ÷ 促销基线坪效 < 0.85","0.85","促销基线"),
 ("R6","日级暴跌异常","存在营业日单日销售额 < 日常基线日均销售额×阈值(普通0.50/节假日0.40)","0.50/0.40","日常基线"),
]
R1_T, R2_T, R3_T, R4_T, R5_T = 0.80, 0.90, 0.80, 0.85, 0.85
R6_T, R6_T_HOL = 0.50, 0.40
GRADE = {"P0":"P0严重","P1":"P1重大","P2":"P2一般","OK":"正常"}
LEVEL = {"P0":"区域级升级","P1":"门店处置·区域备案","P2":"门店处置","OK":"常规监控"}
SLA_DAYS = {"P0":1,"P1":2,"P2":3,"OK":0}
OWNER = {"P0":"区域运营经理","P1":"门店店长","P2":"门店店长","OK":"—"}
REVIEWER = {"P0":"门店数据分析师","P1":"区域运营专员","P2":"区域运营专员","OK":"—"}
RULE_NAME = {"R1":"R1销售额下滑","R2":"R2转化率异常","R3":"R3客流不足","R4":"R4人效偏低","R5":"R5坪效偏低","R6":"R6日级暴跌"}
RULE_ACTION = {
 "R1":"核查库存可售率与货盘，启动紧急补货与满减话术",
 "R2":"排查收银与会员链路，开展导购转化话术复训",
 "R3":"上线本地生活引流与会员唤醒，安排门口地推",
 "R4":"复盘排班与人效配置，优化高峰时段人力",
 "R5":"调整陈列动线与高毛利商品置顶，提升坪效",
 "R6":"核查当日暴跌原因（系统故障/盘点/缺货），补录并制定补救",
}
RULE_CAUSE = {
 "R1":"销售额未达促销基线","R2":"转化率低于基线","R3":"客流引流不足",
 "R4":"人效低于促销基线","R5":"坪效低于促销基线","R6":"单日经营异常需核查",
}

# ---------- 生成日经营台账 ----------
# 每行: store_idx, day(1..20), date, phase, holiday_flag, status, traffic, orders, sales, hours, week
DAILY = []
for si, st in enumerate(STORES):
    (sid,name,region,area, dt_,do_,ds_,dh, pt_,po_,ps_,ph, g, mult, closed, bad, act) = st
    mt,mo,ms,mh = mult
    for d in range(1, WINDOW_DAYS+1):
        day_date = PROMO_START + timedelta(days=d-1)
        phase = PHASE_NAME[d]; hol = 1 if day_date in HOLIDAYS else 0
        week = 1 if d<=7 else (2 if d<=14 else 3)
        if d in closed:
            DAILY.append((si,d,day_date,phase,hol,"歇业",0,0,0,0.0,week)); continue
        jt,jo,js,jh = jitter(si,d,1),jitter(si,d,2),jitter(si,d,3),jitter(si,d,4)
        hm = HOLIDAY_MULT if hol else 1.0
        traffic = round(pt_*g*PHASE_SALES[d]*hm*jt*mt)
        orders  = round(po_*g*PHASE_SALES[d]*hm*jo*mo)
        sales   = round(ps_*g*PHASE_SALES[d]*hm*js*ms)
        hours   = round(ph*g*PHASE_HOURS[d]*jh*mh,1)
        if d in bad:
            bt,bo,bs,bhf = bad[d]
            traffic,orders,sales,hours = round(traffic*bt),round(orders*bo),round(sales*bs),round(hours*bhf,1)
        DAILY.append((si,d,day_date,phase,hol,"营业",traffic,orders,sales,hours,week))
assert len(DAILY) == len(STORES)*WINDOW_DAYS == 240

# ---------- 基线派生指标 ----------
def base_row(area, t,o,s,h):
    return dict(avg_traffic=float(t),avg_orders=float(o),avg_sales=float(s),avg_hours=float(h),
                ticket=xr(s/o,2), conv=xr(o/t,6), eff=xr(s/h,4), sqm=xr(s/area,4))
BASELINES = {}
for st in STORES:
    (sid,name,region,area, dt_,do_,ds_,dh, pt_,po_,ps_,ph, g, mult, closed, bad, act) = st
    BASELINES[sid] = dict(area=area, daily=base_row(area,dt_,do_,ds_,dh), promo=base_row(area,pt_,po_,ps_,ph),
                          act_types=(1 if act[0]=="是" else 0)+(1 if act[1]>0 else 0)+(1 if act[2]>0 else 0)+(1 if act[3]=="是" else 0))

# ---------- 门店窗口指标（与 Excel 公式同口径复算） ----------
MET = {}
for si, st in enumerate(STORES):
    sid = st[0]; area = st[3]
    rows = [r for r in DAILY if r[0]==si]
    tt = sum(r[6] for r in rows); to = sum(r[7] for r in rows)
    ts = sum(r[8] for r in rows); th = sum(r[9] for r in rows)
    open_days = sum(1 for r in rows if r[5]=="营业")
    bl = BASELINES[sid]
    m = dict(
        total_traffic=tt,total_orders=to,total_sales=ts,total_hours=th,open_days=open_days,
        avg_sales=xr(ts/WINDOW_DAYS,2), avg_traffic=xr(tt/WINDOW_DAYS,2), avg_orders=xr(to/WINDOW_DAYS,2),
        ticket=xr(ts/to,2), conv=xr(to/tt,6), eff=xr(ts/th,4), sqm=xr(ts/(area*open_days),4),
        d_avg_sales=bl["daily"]["avg_sales"], d_avg_traffic=bl["daily"]["avg_traffic"],
        d_conv=bl["daily"]["conv"], d_eff=bl["daily"]["eff"], d_sqm=bl["daily"]["sqm"],
        p_avg_sales=bl["promo"]["avg_sales"], p_avg_traffic=bl["promo"]["avg_traffic"],
        p_conv=bl["promo"]["conv"], p_eff=bl["promo"]["eff"], p_sqm=bl["promo"]["sqm"],
        act_types=bl["act_types"])
    m["sales_ratio"]  = xr(m["avg_sales"]/m["p_avg_sales"],6)
    m["traffic_ratio"]= xr(m["avg_traffic"]/m["p_avg_traffic"],6)
    m["eff_ratio"]    = xr(m["eff"]/m["p_eff"],6)
    m["sqm_ratio"]    = xr(m["sqm"]/m["p_sqm"],6)
    m["conv_floor"]   = xr(min(m["d_conv"],m["p_conv"])*R2_T,6)
    m["vs_daily"]     = xr(m["avg_sales"]/m["d_avg_sales"],6)
    w = [sum(r[8] for r in rows if r[10]==k) for k in (1,2,3)]
    m["week_sales"] = w
    m["wow21"] = xr(w[1]/w[0],6)
    m["wow32"] = xr(w[2]*7/(w[1]*6),6)
    MET[sid] = m

# ---------- 日级暴跌标记（与台账L列公式同口径） ----------
# 每行12列: si,d,date,phase,hol,status,t,o,s,h,week,flag
DAILY12 = []
for r in DAILY:
    si,d,day_date,phase,hol,status,traffic,orders,sales,hours,week = r
    sid = STORES[si][0]
    thr = BASELINES[sid]["daily"]["avg_sales"] * (R6_T_HOL if hol else R6_T)
    flag = 1 if (status=="营业" and sales < thr) else 0
    DAILY12.append((si,d,day_date,phase,hol,status,traffic,orders,sales,hours,week,flag))
DAILY = DAILY12

# ---------- 规则触发 / 合并分级 / 升级 ----------
for si, st in enumerate(STORES):
    sid = st[0]; m = MET[sid]
    flags = {
        "R1": 1 if m["sales_ratio"] < R1_T else 0,
        "R2": 1 if m["conv"] < m["conv_floor"] else 0,
        "R3": 1 if m["traffic_ratio"] < R3_T else 0,
        "R4": 1 if m["eff_ratio"] < R4_T else 0,
        "R5": 1 if m["sqm_ratio"] < R5_T else 0,
        "R6": sum(1 for r in DAILY if r[0]==si and r[11]==1),
    }
    m["flags"] = flags
    m["rule_count"] = sum(1 for k in ("R1","R2","R3","R4","R5","R6") if flags[k]>0)
    m["r6_days"] = flags["R6"]
    if m["rule_count"]>=3 or m["sales_ratio"]<0.60: m["grade"]="P0"
    elif m["rule_count"]==2 or flags["R1"]: m["grade"]="P1"
    elif m["rule_count"]==1: m["grade"]="P2"
    else: m["grade"]="OK"
    m["level"] = LEVEL[m["grade"]]

MVALUES = [MET[st[0]] for st in STORES]
SIDS = [st[0] for st in STORES]
GRADE_CNT = Counter(m["grade"] for m in MVALUES)
LEVEL_CNT = Counter(m["level"] for m in MVALUES)
RULE_HITS = {k:sum(1 for m in MVALUES if m["flags"][k]>0) for k in ("R1","R2","R3","R4","R5","R6")}
R6_TOTAL_DAYS = sum(m["r6_days"] for m in MVALUES)
ANOMALY = [m for m in MVALUES if m["grade"]!="OK"]

assert len(MVALUES)==12 and len(DAILY)==240
assert GRADE_CNT == Counter({"P0":2,"P1":1,"P2":3,"OK":6}), GRADE_CNT
assert LEVEL_CNT == Counter({"区域级升级":2,"门店处置·区域备案":1,"门店处置":3,"常规监控":6}), LEVEL_CNT
assert RULE_HITS == {"R1":2,"R2":1,"R3":3,"R4":4,"R5":1,"R6":2}, RULE_HITS
assert R6_TOTAL_DAYS == 2, R6_TOTAL_DAYS
assert len(ANOMALY)==6
# 逐店明细核对（防回归）
EXPECT_FLAGS = {"S01":(),"S02":(),"S03":(),"S04":(),"S05":(),"S06":(),
                "S07":("R2","R4"),"S08":("R1","R3","R4","R5","R6"),"S09":("R4",),
                "S10":("R6",),"S11":("R3",),"S12":("R1","R3","R4")}
for st in STORES:
    sid=st[0]; got=tuple(k for k in ("R1","R2","R3","R4","R5","R6") if MET[sid]["flags"][k]>0)
    assert got==EXPECT_FLAGS[sid],(sid,got,EXPECT_FLAGS[sid])
assert {m["grade"] for m in MVALUES if m["sales_ratio"]<0.6} <= {"P0"}
assert sum(1 for m in MVALUES if m["open_days"]==20)==11 and MET["S12"]["open_days"]==16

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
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

# ---------- concat helper：顶层&拼接，段尾带； ----------
def flag_concat(sheet,row,cols,names):
    parts=[f"IF('{sheet}'!{c}{row}=1,\"{n}；\",\"\")" for c,n in zip(cols,names)]
    return "=" + "&".join(parts)

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 618大促期间经营异常识别任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["监控窗口","2026-06-01至2026-06-20（20天，618大促期）"],
 ["监控对象","12家线下门店；日经营指标台账"],["识别基准日","2026-06-21"],
 ["输出","大促期间经营异常识别报告.xlsx"],["节假日","2026-06-19~06-20端午假期落在窗口内，适用节假日特殊阈值"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"指标口径",f"{ENTITY} · 指标口径定义",["指标","口径","说明"],[
 ["客流","窗口内进店人次合计","按门店POS/客流计数台账汇总"],
 ["成交订单","窗口内成交订单笔数合计","剔除退货单与测试单"],
 ["销售额","窗口内成交销售额合计（元）","金额单位人民币元"],
 ["客单价","窗口销售额合计 ÷ 窗口成交订单合计","元/单"],
 ["转化率","窗口成交订单合计 ÷ 窗口客流合计","订单/人次"],
 ["人效","窗口销售额合计 ÷ 窗口排班人时合计","促销期排班人时含大促加班，元/人时"],
 ["坪效","窗口销售额合计 ÷ (可售面积m² × 实际营业天数)","促销期按实际营业天数折算分母，闭店日不计入，元/m²/营业日"],
 ["日均口径","窗口合计 ÷ 20（窗口日数）","闭店日按0计入日均分子分母"],
 ["日常基线","2026-05-02至05-31共30日日均指标","日常经营参照"],
 ["促销基线","2025-06-01至06-20去年618同期日均指标","大促同期参照"],
 ["周次","W1=6/1-6/7、W2=6/8-6/14、W3=6/15-6/20","周环比按区间日均销售额计算"]],[14,52,72])
sheet_table(wb,"异常规则",f"{ENTITY} · 异常识别规则（R1-R6）",["规则","名称","判定口径","阈值","比较基线"],[list(r) for r in RULES],[8,18,72,12,14],None,
 ["R6节假日特殊阈值：端午假期日（6/19-6/20）单日暴跌阈值放宽至0.40；其余营业日0.50。","分级/合并/升级/处置规则见附件05。"])
wb.save(os.path.join(ATT,"附件01_大促异常识别任务书与指标口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"日经营台账",f"{ENTITY} · 门店日经营指标台账（2026-06-01~06-20）",
 ["门店ID","店名","日期","活动阶段","节假日标记","营业状态","客流(人次)","成交订单(笔)","销售额(元)","排班人时(h)","周次"],
 [[STORES[r[0]][0],STORES[r[0]][1],r[2],r[3],r[4],r[5],r[6],r[7],r[8],r[9],r[10]] for r in DAILY],
 [10,26,12,10,10,10,10,12,12,12,8],{3:"yyyy-mm-dd"},
 ["节假日标记：1=端午假期日（6/19-6/20）；歇业日各指标为0；金额单位元。"])
sheet_table(wb,"门店档案",f"{ENTITY} · 门店档案",["门店ID","店名","区域","可售面积(m²)","门店状态"],
 [[st[0],st[1],st[2],st[3],"营业"] for st in STORES],[10,30,10,14,10])
wb.save(os.path.join(ATT,"附件02_门店日经营指标台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
def baseline_rows(st,key):
    bl=BASELINES[st[0]][key]
    return [st[0],bl["avg_traffic"],bl["avg_orders"],bl["avg_sales"],bl["avg_hours"],bl["ticket"],bl["conv"],bl["eff"],bl["sqm"]]
sheet_table(wb,"日常基线",f"{ENTITY} · 日常基线台账（{BASELINE_LABEL_D}）",
 ["门店ID","日均客流(人次)","日均订单(笔)","日均销售额(元)","日均人时(h)","客单价(元)","转化率","人效(元/人时)","坪效(元/m²/日)"],
 [baseline_rows(st,"daily") for st in STORES],[10,14,12,14,12,12,12,14,16],{2:"#,##0.00",3:"#,##0",4:"#,##0",5:"#,##0.00",6:"0.000000",7:"#,##0.0000",8:"#,##0.0000"},
 ["日常基线=2026年5月日常经营30日均值；客单价/转化率/人效/坪效由日均值派生。"])
sheet_table(wb,"促销基线",f"{ENTITY} · 促销基线台账（{BASELINE_LABEL_P}）",
 ["门店ID","日均客流(人次)","日均订单(笔)","日均销售额(元)","日均人时(h)","客单价(元)","转化率","人效(元/人时)","坪效(元/m²/日)"],
 [baseline_rows(st,"promo") for st in STORES],[10,14,12,14,12,12,12,14,16],{2:"#,##0.00",3:"#,##0",4:"#,##0",5:"#,##0.00",6:"0.000000",7:"#,##0.0000",8:"#,##0.0000"},
 ["促销基线=2025年618同期20日均值；与日常基线配对使用，R1/R3/R4/R5以促销基线为参照，R2取双基线较低转化率，R6以日常基线日均销售额为日级参照。"])
wb.save(os.path.join(ATT,"附件03_促销与日常基线台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"活动阶段",f"{ENTITY} · 618活动阶段日历",["阶段","日期范围","天数","阶段系数(销售额)"],
 [["预售期","2026-06-01~06-03",3,0.70],["开门红","2026-06-04~06-06",3,1.60],
  ["高潮期","2026-06-07~06-15",9,1.40],["返场期","2026-06-16~06-20",5,1.10]],
 [12,22,8,18])
sheet_table(wb,"节假日",f"{ENTITY} · 节假日与特殊阈值",["节假日","日期","窗口内天数","特殊口径"],
 [["端午节","2026-06-19~06-21",2,"窗口内6/19-6/20两天：客流/订单/销售额预期下调系数0.72；R6单日暴跌阈值放宽至0.40"],
  ["（无其他法定节假日落入窗口）","—",0,"其余营业日R6阈值0.50"]],[16,20,12,96])
sheet_table(wb,"门店活动参与",f"{ENTITY} · 门店促销活动参与台账",["门店ID","满减参与","直播场次","地推天数","会员日参与","活动类型数"],
 [[st[0],st[16][0],st[16][1],st[16][2],st[16][3],BASELINES[st[0]]["act_types"]] for st in STORES],
 [10,12,10,10,12,12],None,
 ["活动类型数=满减+直播(>0场)+地推(>0天)+会员日 四类参与数；用于活动相关异常归因。"])
sheet_table(wb,"口径调整",f"{ENTITY} · 促销期人效/坪效口径调整说明",["项目","调整口径","说明"],
 [["人效","销售额合计 ÷ 排班人时合计","促销期排班人时含大促加班与节假日排班，与实际在岗口径一致"],
  ["坪效","销售额合计 ÷ (可售面积 × 实际营业天数)","闭店/歇业日不计入分母，避免把计划外闭店误判为坪效低"],
  ["日均","窗口合计 ÷ 20","闭店日销售额按0计入，反映真实经营损失"],
  ["周环比","区间日均销售额环比","W1=6/1-7、W2=6/8-14、W3=6/15-20(6天)，按区间日均计算消除天数差"]],[12,44,96])
wb.save(os.path.join(ATT,"附件04_活动阶段与门店活动参与.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"分级规则",f"{ENTITY} · 异常合并与分级规则",["等级","判定条件","处置层级","SLA","主责岗位","复核岗位"],
 [["P0严重","触发规则≥3条 或 销售额比率<0.60","区域级升级","1天(24h)","区域运营经理","门店数据分析师"],
  ["P1重大","触发规则=2条 或 仅R1销售额类规则触发","门店处置·区域备案","2天(48h)","门店店长","区域运营专员"],
  ["P2一般","仅1条非销售额类规则触发","门店处置","3天(72h)","门店店长","区域运营专员"],
  ["正常","无规则触发","常规监控","—","门店店长","—"]],[10,44,18,14,16,16],None,
 ["同一门店多条规则合并为一条异常记录；分级取最严重档；SLA自识别基准日2026-06-21起算。"])
sheet_table(wb,"处置动作模板",f"{ENTITY} · 分规则处置动作模板",["规则","处置动作","参考时限","主责岗位"],
 [[r[0],RULE_ACTION[r[0]],"按等级SLA",OWNER["P1"]] for r in RULES],[8,72,12,14],None,
 ["处置动作按触发规则逐条叠加输出；时限与主责以分级规则为准。"])
sheet_table(wb,"归因规则",f"{ENTITY} · 活动相关异常归因规则",["情形","归因提示"],
 [["活动类型数≤1 且存在异常","促销活动参与不足（满减/直播/地推/会员日缺位），优先补齐引流动作"],
  ["R3客流不足","客流引流不足，核查活动参与与地推/直播执行"],
  ["R4人效偏低","排班人时与产出不匹配，复盘排班与加班安排"],
  ["R5坪效偏低","陈列与货盘效率问题，调整动线与高毛利置顶"],
  ["R6日级暴跌","单日异常，核查系统故障/盘点/缺货/停业半天"],
  ["R1销售额未达基线","货盘与活动力度不足，核查库存可售率与价格竞争力"]],[18,96])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],
 [["门店覆盖","12家门店全量","指标复算=12、台账门店=12"],
  ["台账行数","12店×20天=240行","日经营台账行数=240"],
  ["规则触发","6条规则逐店判定","触发总次数=各规则命中门店数之和"],
  ["等级分布","P0/P1/P2/正常互斥","四类合计=12=异常门店+正常门店"],
  ["处置计划","仅异常门店列计划","处置计划条数=异常门店数"],
  ["升级判定","区域级/门店备案/门店处置/常规监控互斥","四类合计=12"],
  ["勾稽","台账合计=复算合计","销售额/客流/订单/人时勾稽差=0"],
  ["百分比","数量占比保留6位小数","0.000000%格式"]],[18,56,72])
wb.save(os.path.join(ATT,"附件05_异常分级升级与处置规则.xlsx"))

# ---------- deliverable ----------
SM = "口径与主数据"; LED = "日经营台账"; METS = "门店指标复算"; TRIG = "异常规则触发"
GRD = "异常合并与分级"; ESC = "门店升级判定"; PLAN = "处置计划"; OV = "识别结论总览"
# 口径与主数据固定行位（公式引用契约）
STORE_TBL = f"'{SM}'!$A$19:$E$30"      # 门店主数据 ID..状态
BASE_D    = f"'{SM}'!$A$33:$I$44"      # 日常基线
BASE_P    = f"'{SM}'!$A$48:$I$59"      # 促销基线
ACT_TBL   = f"'{SM}'!$A$63:$F$74"      # 活动参与
LED_A = f"'{LED}'!$A$4:$A$243"; LED_F = f"'{LED}'!$F$4:$F$243"
LED_G = f"'{LED}'!$G$4:$G$243"; LED_H = f"'{LED}'!$H$4:$H$243"; LED_I = f"'{LED}'!$I$4:$I$243"
LED_J = f"'{LED}'!$J$4:$J$243"; LED_K = f"'{LED}'!$K$4:$K$243"; LED_L = f"'{LED}'!$L$4:$L$243"

wb=openpyxl.Workbook(); ws=wb.active; ws.title=OV
ws.cell(1,1,f"{ENTITY} · 618大促期间经营异常识别报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt,note in [
 (3,"促销窗口起",PROMO_START,"yyyy-mm-dd","2026-06-01"),
 (4,"促销窗口止",PROMO_END,"yyyy-mm-dd","2026-06-20"),
 (5,"识别基准日",BASE_DATE,"yyyy-mm-dd","窗口次日，SLA起算点"),
 (6,"窗口天数",WINDOW_DAYS,INT,"日均=合计/20"),
 (7,"节假日","端午假期6/19-6/20（窗口内2天）",None,"R6阈值放宽至0.40"),
 (8,"异常规则数",6,INT,"R1-R6"),
 (9,"分级口径","P0严重/P1重大/P2一般/正常",None,"多规则合并取最重"),
 (10,"处置SLA","P0=1天 P1=2天 P2=3天",None,"自识别基准日起算")]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note or "")
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["监控门店数",("=COUNTA('"+METS+"'!A4:A15)",12),"12家门店全量覆盖"],
 ["异常门店数",("=COUNTIF('"+GRD+"'!F4:F15,\"P0严重\")+COUNTIF('"+GRD+"'!F4:F15,\"P1重大\")+COUNTIF('"+GRD+"'!F4:F15,\"P2一般\")",6),"P0+P1+P2"],
 ["P0严重",('=COUNTIF(\''+GRD+'\'!F4:F15,"P0严重")',GRADE_CNT["P0"]),"≥3规则或销售额比率<0.60"],
 ["P1重大",('=COUNTIF(\''+GRD+'\'!F4:F15,"P1重大")',GRADE_CNT["P1"]),"2规则或R1单触发"],
 ["P2一般",('=COUNTIF(\''+GRD+'\'!F4:F15,"P2一般")',GRADE_CNT["P2"]),"单条非销售额规则"],
 ["正常",('=COUNTIF(\''+GRD+'\'!F4:F15,"正常")',GRADE_CNT["OK"]),"无规则触发"],
 ["等级合计",("=SUM(B15:B18)",12),"四类互斥合计12"],
 ["规则触发总次数",("=SUM('"+TRIG+"'!I4:I15)",sum(RULE_HITS.values())),"R1-R6逐店判定"],
 ["区域级升级",('=COUNTIF(\''+ESC+'\'!F4:F15,"区域级升级")',LEVEL_CNT["区域级升级"]),"P0移交区域运营经理"],
 ["门店处置备案",('=COUNTIF(\''+ESC+'\'!F4:F15,"门店处置·区域备案")',LEVEL_CNT["门店处置·区域备案"]),"P1店长处置+区域备案"],
 ["门店处置",('=COUNTIF(\''+ESC+'\'!F4:F15,"门店处置")',LEVEL_CNT["门店处置"]),"P2店长限期处置"],
 ["常规监控",('=COUNTIF(\''+ESC+'\'!F4:F15,"常规监控")',LEVEL_CNT["常规监控"]),"无异常"],
 ["处置计划条数",("=COUNTA('"+PLAN+"'!A4:A9)",len(ANOMALY)),"仅异常门店"],
 ["日级暴跌标记天数",("=SUM('"+LED+"'!L4:L243)",R6_TOTAL_DAYS),"营业日单日销售额低于日常基线阈值"],
 ["促销期总销售额",("=SUM('"+METS+"'!H4:H15)",sum(m["total_sales"] for m in MVALUES)),"12店合计"],
 ["日常基线日均销售额合计",("=SUM('"+METS+"'!Q4:Q15)",sum(m["d_avg_sales"] for m in MVALUES)),"30日均值参照"],
]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if j==2 and i in (27,28) else INT if j==2 and i not in (27,28) else None)
autowidth(ws,[24,40,60]); wrap_all(ws,1)

# ---- 日经营台账（源数据快照+日级暴跌标记公式） ----
ws=wb.create_sheet(LED)
led_headers=["门店ID","店名","日期","活动阶段","节假日标记","营业状态","客流(人次)","成交订单(笔)","销售额(元)","排班人时(h)","周次","日级暴跌标记"]
ws.cell(1,1,f"{ENTITY} · 门店日经营指标台账（2026-06-01~06-20，240行）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(led_headers))
for j,h in enumerate(led_headers,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for i,r in enumerate(DAILY,4):
    si,d,day_date,phase,hol,status,t,o,s,h,week,flag = r
    st = STORES[si]
    vals=[st[0],st[1],day_date,phase,hol,status,t,o,s,h,week,
          (f'=IF(AND(F{i}="营业",I{i}<VLOOKUP(A{i},{BASE_D},4,FALSE)*IF(E{i}=1,{R6_T_HOL},{R6_T})),1,0)',flag)]
    fmts={3:"yyyy-mm-dd",5:INT,7:INT,8:INT,9:INT,10:'0.0',11:INT,12:INT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,245,1,"台账闭合校验",bold=True); ws.merge_cells("A245:L245")
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,246,j,h,bold=True,fill=HDR)
led_checks=[
 ("数据行数","=COUNTA(A4:A243)",240,"=240",240,"12店×20天"),
 ("日级暴跌标记天数","=SUM(L4:L243)",R6_TOTAL_DAYS,"="+str(R6_TOTAL_DAYS),R6_TOTAL_DAYS,"营业日低于日常基线阈值"),
 ("销售额合计","=SUM(I4:I243)",sum(m["total_sales"] for m in MVALUES),"="+str(sum(m["total_sales"] for m in MVALUES)),sum(m["total_sales"] for m in MVALUES),"台账=指标复算"),
 ("客流合计","=SUM(G4:G243)",sum(m["total_traffic"] for m in MVALUES),"="+str(sum(m["total_traffic"] for m in MVALUES)),sum(m["total_traffic"] for m in MVALUES),"台账=指标复算"),
]
for k,(name,lf,lv,rf,rv,note) in enumerate(led_checks,247):
    put(ws,k,1,name); put(ws,k,2,(lf,lv),fmt=INT); put(ws,k,3,(rf,rv),fmt=INT)
    put(ws,k,4,(f"=ROUND(B{k}-C{k},2)",0),fmt=INT); put(ws,k,5,(f'=IF(ABS(D{k})<0.005,"通过","失败")',"通过")); put(ws,k,6,note)
autowidth(ws,[10,28,12,10,10,10,10,12,12,12,8,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 门店指标复算 ----
ws=wb.create_sheet(METS)
mh=["门店ID","店名","区域","可售面积(m²)","营业天数","窗口总客流","窗口总订单","窗口总销售额","窗口总人时",
    "日均销售额","日均客流","日均订单","客单价","转化率","人效","坪效",
    "日常日均销售额","日常日均客流","日常转化率","日常人效","日常坪效",
    "促销日均销售额","促销日均客流","促销转化率","促销人效","促销坪效",
    "销售额比率","客流比率","人效比率","坪效比率","转化率下限","活动类型数","促销/日常销售额比",
    "第1周销售额","第2周销售额","第3周销售额","周环比W2/W1","周环比W3/W2"]
ws.cell(1,1,f"{ENTITY} · 12家门店促销期指标复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,st in enumerate(STORES,4):
    sid=st[0]; m=MET[sid]; bl=BASELINES[sid]
    vals=[
      sid,
      (f"=VLOOKUP(A{i},{STORE_TBL},2,FALSE)",st[1]),
      (f"=VLOOKUP(A{i},{STORE_TBL},3,FALSE)",st[2]),
      (f"=VLOOKUP(A{i},{STORE_TBL},4,FALSE)",float(st[3])),
      (f"=COUNTIFS({LED_A},A{i},{LED_F},\"营业\")",m["open_days"]),
      (f"=SUMIF({LED_A},A{i},{LED_G})",m["total_traffic"]),
      (f"=SUMIF({LED_A},A{i},{LED_H})",m["total_orders"]),
      (f"=SUMIF({LED_A},A{i},{LED_I})",m["total_sales"]),
      (f"=SUMIF({LED_A},A{i},{LED_J})",m["total_hours"]),
      (f"=ROUND(H{i}/{WINDOW_DAYS},2)",m["avg_sales"]),
      (f"=ROUND(F{i}/{WINDOW_DAYS},2)",m["avg_traffic"]),
      (f"=ROUND(G{i}/{WINDOW_DAYS},2)",m["avg_orders"]),
      (f"=ROUND(H{i}/G{i},2)",m["ticket"]),
      (f"=ROUND(G{i}/F{i},6)",m["conv"]),
      (f"=ROUND(H{i}/I{i},4)",m["eff"]),
      (f"=ROUND(H{i}/(D{i}*E{i}),4)",m["sqm"]),
      (f"=VLOOKUP(A{i},{BASE_D},4,FALSE)",m["d_avg_sales"]),
      (f"=VLOOKUP(A{i},{BASE_D},2,FALSE)",bl["daily"]["avg_traffic"]),
      (f"=VLOOKUP(A{i},{BASE_D},7,FALSE)",m["d_conv"]),
      (f"=VLOOKUP(A{i},{BASE_D},8,FALSE)",m["d_eff"]),
      (f"=VLOOKUP(A{i},{BASE_D},9,FALSE)",m["d_sqm"]),
      (f"=VLOOKUP(A{i},{BASE_P},4,FALSE)",m["p_avg_sales"]),
      (f"=VLOOKUP(A{i},{BASE_P},2,FALSE)",bl["promo"]["avg_traffic"]),
      (f"=VLOOKUP(A{i},{BASE_P},7,FALSE)",m["p_conv"]),
      (f"=VLOOKUP(A{i},{BASE_P},8,FALSE)",m["p_eff"]),
      (f"=VLOOKUP(A{i},{BASE_P},9,FALSE)",m["p_sqm"]),
      (f"=ROUND(J{i}/V{i},6)",m["sales_ratio"]),
      (f"=ROUND(K{i}/W{i},6)",m["traffic_ratio"]),
      (f"=ROUND(O{i}/Y{i},6)",m["eff_ratio"]),
      (f"=ROUND(P{i}/Z{i},6)",m["sqm_ratio"]),
      (f"=ROUND(MIN(S{i},X{i})*{R2_T},6)",m["conv_floor"]),
      (f"=VLOOKUP(A{i},{ACT_TBL},6,FALSE)",m["act_types"]),
      (f"=ROUND(J{i}/Q{i},6)",m["vs_daily"]),
      (f"=SUMIFS({LED_I},{LED_A},A{i},{LED_K},1)",m["week_sales"][0]),
      (f"=SUMIFS({LED_I},{LED_A},A{i},{LED_K},2)",m["week_sales"][1]),
      (f"=SUMIFS({LED_I},{LED_A},A{i},{LED_K},3)",m["week_sales"][2]),
      (f"=ROUND(AI{i}/AH{i},6)",m["wow21"]),
      (f"=ROUND(AJ{i}*7/(AI{i}*6),6)",m["wow32"]),
    ]
    fmts={4:'0.0',5:INT,6:INT,7:INT,8:INT,9:INT,10:NUM2,11:'0.00',12:'0.00',13:NUM2,14:PCT6,15:'#,##0.0000',16:'#,##0.0000',
          17:NUM2,18:'0.00',19:PCT6,20:'#,##0.0000',21:'#,##0.0000',22:NUM2,23:'0.00',24:PCT6,25:'#,##0.0000',26:'#,##0.0000',
          27:PCT6,28:PCT6,29:PCT6,30:PCT6,31:PCT6,32:INT,33:PCT6,34:INT,35:INT,36:INT,37:PCT6,38:PCT6}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,17,1,"合计",bold=True)
for col,agg,fmtv in [(6,"traffic","#,##0"),(7,"orders","#,##0"),(8,"sales","#,##0"),(9,"hours","#,##0.0")]:
    L=get_column_letter(col)
    if col==9:
        put(ws,17,col,(f"=SUM(I4:I15)",sum(m["total_hours"] for m in MVALUES)),fmt='#,##0.0',bold=True)
    else:
        put(ws,17,col,(f"=SUM({L}4:{L}15)",sum(m[{"traffic":"total_traffic","orders":"total_orders","sales":"total_sales"}[agg]] for m in MVALUES)),fmt=fmtv,bold=True)
put(ws,17,10,("=SUM(J4:J15)",sum(m["avg_sales"] for m in MVALUES)),fmt=NUM2,bold=True)
autowidth(ws,[10,28,8,12,10,11,11,13,11,11,10,10,10,10,11,11,12,11,10,10,11,12,11,10,10,11,10,10,10,10,10,11,10,12,12,12,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 异常规则触发 ----
ws=wb.create_sheet(TRIG)
th=["门店ID","店名","R1销售额","R2转化率","R3客流","R4人效","R5坪效","R6日级暴跌","触发规则数","销售额比率","日均销售额(元)"]
ws.cell(1,1,f"{ENTITY} · 异常规则触发判定（12店×6规则）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(th))
for j,h in enumerate(th,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,st in enumerate(STORES,4):
    sid=st[0]; m=MET[sid]
    vals=[
      sid,(f"='{METS}'!B{i}",st[1]),
      (f"=IF('{METS}'!AA{i}<0.8,1,0)",m["flags"]["R1"]),
      (f"=IF('{METS}'!N{i}<'{METS}'!AE{i},1,0)",m["flags"]["R2"]),
      (f"=IF('{METS}'!AB{i}<0.8,1,0)",m["flags"]["R3"]),
      (f"=IF('{METS}'!AC{i}<0.85,1,0)",m["flags"]["R4"]),
      (f"=IF('{METS}'!AD{i}<0.85,1,0)",m["flags"]["R5"]),
      (f"=IF(SUMIFS({LED_L},{LED_A},A{i})>0,1,0)",1 if m["flags"]["R6"]>0 else 0),
      (f"=SUM(C{i}:H{i})",m["rule_count"]),
      (f"='{METS}'!AA{i}",m["sales_ratio"]),
      (f"='{METS}'!J{i}",m["avg_sales"]),
    ]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (1,3,4,5,6,7,8,9) else PCT6 if j==10 else NUM2 if j==11 else None)
put(ws,17,1,"合计",bold=True); put(ws,17,3,("=SUM(C4:C15)",RULE_HITS["R1"]),fmt=INT,bold=True); put(ws,17,4,("=SUM(D4:D15)",RULE_HITS["R2"]),fmt=INT,bold=True)
put(ws,17,5,("=SUM(E4:E15)",RULE_HITS["R3"]),fmt=INT,bold=True); put(ws,17,6,("=SUM(F4:F15)",RULE_HITS["R4"]),fmt=INT,bold=True)
put(ws,17,7,("=SUM(G4:G15)",RULE_HITS["R5"]),fmt=INT,bold=True); put(ws,17,8,("=SUM(H4:H15)",RULE_HITS["R6"]),fmt=INT,bold=True)
put(ws,17,9,("=SUM(I4:I15)",sum(RULE_HITS.values())),fmt=INT,bold=True)
autowidth(ws,[10,28,9,9,9,9,9,11,10,10,13]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 异常合并与分级 ----
ws=wb.create_sheet(GRD)
gh=["门店ID","店名","触发规则数","触发规则","销售额比率","异常等级","等级说明"]
ws.cell(1,1,f"{ENTITY} · 异常合并与分级（12店）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
RULE_COLS=["C","D","E","F","G","H"]; RULE_NAMES=["R1销售额下滑","R2转化率异常","R3客流不足","R4人效偏低","R5坪效偏低","R6日级暴跌"]
for i,st in enumerate(STORES,4):
    sid=st[0]; m=MET[sid]
    trig_text = "无" if m["rule_count"]==0 else "".join(RULE_NAME[k]+"；" for k in ("R1","R2","R3","R4","R5","R6") if m["flags"][k]>0)
    trig_formula = "=IF('"+TRIG+"'!I"+str(i)+"=0,\"无\",\"\")&" + flag_concat(TRIG,i,RULE_COLS,RULE_NAMES)[1:]
    vals=[
      sid,(f"='{METS}'!B{i}",st[1]),
      (f"='{TRIG}'!I{i}",m["rule_count"]),
      (trig_formula,trig_text),
      (f"='{TRIG}'!J{i}",m["sales_ratio"]),
      (f"=IF(OR(C{i}>=3,E{i}<0.6),\"P0严重\",IF(OR(C{i}=2,'{TRIG}'!C{i}=1),\"P1重大\",IF(C{i}>=1,\"P2一般\",\"正常\")))",GRADE[m["grade"]]),
      (f"=IF(F{i}=\"P0严重\",\"多规则触发或销售额比率低于0.60\",IF(F{i}=\"P1重大\",\"两条规则触发或销售额类单规则\",IF(F{i}=\"P2一般\",\"单条非销售额规则触发\",\"无异常规则触发\")))","无异常规则触发" if m["grade"]=="OK" else {"P0":"多规则触发或销售额比率低于0.60","P1":"两条规则触发或销售额类单规则","P2":"单条非销售额规则触发"}[m["grade"]]),
    ]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (1,3) else PCT6 if j==5 else None)
put(ws,17,1,"合计",bold=True)
put(ws,18,1,"等级分布",bold=True)
for k,(g,cnt) in enumerate([("P0严重",GRADE_CNT["P0"]),("P1重大",GRADE_CNT["P1"]),("P2一般",GRADE_CNT["P2"]),("正常",GRADE_CNT["OK"])],19):
    put(ws,k,1,g); put(ws,k,2,(f"=COUNTIF($F$4:$F$15,A{k})",cnt),fmt=INT); put(ws,k,3,(f"=B{k}/12",cnt/12),fmt=PCT6)
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B19:B22)",12),fmt=INT,bold=True); put(ws,24,3,("=SUM(C19:C22)",1.0),fmt=PCT6,bold=True)
# 校验区
put(ws,27,1,"校验",bold=True)
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,28,j,h,bold=True,fill=HDR)
gchecks=[
 ("门店数","=COUNTA(A4:A15)",12,"=12",12,"12店全覆盖"),
 ("触发规则数合计","=SUM(C4:C15)",sum(m["rule_count"] for m in MVALUES),"="+str(sum(m["rule_count"] for m in MVALUES)),sum(m["rule_count"] for m in MVALUES),"＝规则触发总次数"),
 ("异常门店数","=COUNTIF(F4:F15,\"P0严重\")+COUNTIF(F4:F15,\"P1重大\")+COUNTIF(F4:F15,\"P2一般\")",len(ANOMALY),"="+str(len(ANOMALY)),len(ANOMALY),"P0+P1+P2"),
 ("等级合计","=B24",12,"=12",12,"四类合计12"),
]
for k,(name,lf,lv,rf,rv,note) in enumerate(gchecks,29):
    put(ws,k,1,name); put(ws,k,2,(lf,lv),fmt=INT); put(ws,k,3,(rf,rv),fmt=INT)
    put(ws,k,4,(f"=ROUND(B{k}-C{k},2)",0),fmt=INT); put(ws,k,5,(f'=IF(ABS(D{k})<0.005,"通过","失败")',"通过")); put(ws,k,6,note)
autowidth(ws,[10,28,10,44,10,10,50]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 门店升级判定 ----
ws=wb.create_sheet(ESC)
eh=["门店ID","店名","异常等级","触发规则数","销售额比率","升级层级","升级原因","SLA天数","主责岗位","复核岗位"]
ws.cell(1,1,f"{ENTITY} · 门店级升级判定（12店）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,st in enumerate(STORES,4):
    sid=st[0]; m=MET[sid]
    vals=[
      sid,(f"='{METS}'!B{i}",st[1]),
      (f"='{GRD}'!F{i}",GRADE[m["grade"]]),
      (f"='{TRIG}'!I{i}",m["rule_count"]),
      (f"='{TRIG}'!J{i}",m["sales_ratio"]),
      (f"=IF(C{i}=\"P0严重\",\"区域级升级\",IF(C{i}=\"P1重大\",\"门店处置·区域备案\",IF(C{i}=\"P2一般\",\"门店处置\",\"常规监控\")))",m["level"]),
      (f"=IF(F{i}=\"区域级升级\",\"P0严重异常，移交区域运营经理\",IF(F{i}=\"门店处置·区域备案\",\"P1重大异常，店长处置并区域备案\",IF(F{i}=\"门店处置\",\"P2一般异常，店长限期处置\",\"无异常规则触发\")))","无异常规则触发" if m["grade"]=="OK" else {"P0":"P0严重异常，移交区域运营经理","P1":"P1重大异常，店长处置并区域备案","P2":"P2一般异常，店长限期处置"}[m["grade"]]),
      (f"=IF(C{i}=\"P0严重\",1,IF(C{i}=\"P1重大\",2,IF(C{i}=\"P2一般\",3,0)))",SLA_DAYS[m["grade"]]),
      (f"=IF(C{i}=\"正常\",\"—\",IF(C{i}=\"P0严重\",\"区域运营经理\",\"门店店长\"))",OWNER[m["grade"]]),
      (f"=IF(C{i}=\"正常\",\"—\",IF(C{i}=\"P0严重\",\"门店数据分析师\",\"区域运营专员\"))",REVIEWER[m["grade"]]),
    ]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (1,4,8) else PCT6 if j==5 else None)
put(ws,17,1,"层级分布",bold=True)
for k,(lv,cnt) in enumerate([("区域级升级",LEVEL_CNT["区域级升级"]),("门店处置·区域备案",LEVEL_CNT["门店处置·区域备案"]),("门店处置",LEVEL_CNT["门店处置"]),("常规监控",LEVEL_CNT["常规监控"])],18):
    put(ws,k,1,lv); put(ws,k,2,(f"=COUNTIF($F$4:$F$15,A{k})",cnt),fmt=INT); put(ws,k,3,(f"=B{k}/12",cnt/12),fmt=PCT6)
put(ws,23,1,"合计",bold=True); put(ws,23,2,("=SUM(B18:B21)",12),fmt=INT,bold=True); put(ws,23,3,("=SUM(C18:C21)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,28,10,10,10,16,52,8,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 处置计划（仅异常门店，按等级排序） ----
ws=wb.create_sheet(PLAN)
anom_with_idx = [(i,st) for i,st in enumerate(STORES) if MET[st[0]]["grade"]!="OK"]
anom_with_idx.sort(key=lambda t:({"P0":0,"P1":1,"P2":2}[MET[t[1][0]]["grade"]], t[0]))
ph=["序号","门店ID","店名","异常等级","触发规则","销售额比率","处置动作","SLA天数","主责岗位","复核岗位","识别基准日","处置截止日","优先级","归因提示"]
ws.cell(1,1,f"{ENTITY} · 大促经营异常处置计划（{len(anom_with_idx)}家异常门店）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
ACT_COLS=["C","D","E","F","G","H"]; ACT_NAMES=[RULE_ACTION[k] for k in ("R1","R2","R3","R4","R5","R6")]
CAUSE_COLS=["C","D","E","F","G","H"]; CAUSE_NAMES=[RULE_CAUSE[k] for k in ("R1","R2","R3","R4","R5","R6")]
for r,(si,st) in enumerate(anom_with_idx,4):
    sid=st[0]; m=MET[sid]; src=si+4
    act_text="".join(RULE_ACTION[k]+"；" for k in ("R1","R2","R3","R4","R5","R6") if m["flags"][k]>0)
    cause_text=("促销活动参与不足，" if (m["act_types"]<=1 and m["rule_count"]>=1) else "") + "".join(RULE_CAUSE[k]+"；" for k in ("R1","R2","R3","R4","R5","R6") if m["flags"][k]>0)
    vals=[
      r-3,sid,
      (f"=VLOOKUP(B{r},{STORE_TBL},2,FALSE)",st[1]),
      (f"='{GRD}'!F{src}",GRADE[m["grade"]]),
      (f"='{GRD}'!D{src}", "".join(RULE_NAME[k]+"；" for k in ("R1","R2","R3","R4","R5","R6") if m["flags"][k]>0)),
      (f"='{TRIG}'!J{src}",m["sales_ratio"]),
      (flag_concat(TRIG,src,ACT_COLS,ACT_NAMES),act_text),
      (f"='{ESC}'!H{src}",SLA_DAYS[m["grade"]]),
      (f"='{ESC}'!I{src}",OWNER[m["grade"]]),
      (f"='{ESC}'!J{src}",REVIEWER[m["grade"]]),
      (f"='{OV}'!$B$5",float(to_excel(BASE_DATE))),
      (f"=K{r}+H{r}",float(to_excel(BASE_DATE))+SLA_DAYS[m["grade"]]),
      r-3,
      ("=" + "&".join([f"IF(AND('{METS}'!AF{src}<=1,'{TRIG}'!I{src}>=1),\"促销活动参与不足，\",\"\")"] + [f"IF('{TRIG}'!{c}{src}=1,\"{n}；\",\"\")" for c,n in zip(CAUSE_COLS,CAUSE_NAMES)]),cause_text),
    ]
    fmts={1:INT,6:PCT6,8:INT,11:"yyyy-mm-dd",12:"yyyy-mm-dd",13:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,11,1,"计划闭合",bold=True)
for j,h in enumerate(["校验项","左值","右侧值","差异","结果","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
pchecks=[
 ("处置计划条数","=COUNTA(B4:B9)",len(anom_with_idx),"="+str(len(anom_with_idx)),len(anom_with_idx),"＝异常门店数"),
 ("P0计划数",'=COUNTIF(D4:D9,"P0严重")',GRADE_CNT["P0"],"="+str(GRADE_CNT["P0"]),GRADE_CNT["P0"],"区域级升级"),
 ("SLA天数分布",'="P0x"&COUNTIF(D4:D9,"P0严重")&"/P1x"&COUNTIF(D4:D9,"P1重大")&"/P2x"&COUNTIF(D4:D9,"P2一般")',"P0x2/P1x1/P2x3","=\"P0x2/P1x1/P2x3\"","P0x2/P1x1/P2x3","与等级分布一致"),
]
for k,(name,lf,lv,rf,rv,note) in enumerate(pchecks,13):
    put(ws,k,1,name); put(ws,k,2,(lf,lv)); put(ws,k,3,(rf,rv))
    put(ws,k,4,(f'=IF(B{k}=C{k},0,1)',0)); put(ws,k,5,(f'=IF(D{k}=0,"通过","失败")',"通过")); put(ws,k,6,note)
autowidth(ws,[6,10,30,10,40,10,80,8,12,12,12,12,8,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 口径与主数据 ----
ws=wb.create_sheet(SM)
ws.cell(1,1,f"{ENTITY} · 口径、主数据与基线快照").font=TF; ws.merge_cells("A1:L1")
# 一、识别参数
ws.cell(3,1,"一、识别参数").font=TF; ws.merge_cells("A3:C3")
for j,h in enumerate(["参数","取值","口径说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
params=[
 ("促销窗口起",PROMO_START,"2026-06-01"),("促销窗口止",PROMO_END,"2026-06-20"),
 ("窗口天数",WINDOW_DAYS,"日均=合计/20"),("识别基准日",BASE_DATE,"SLA起算点"),
 ("节假日","2026-06-19~06-20","端午假期，窗口内2天，R6阈值放宽至0.40"),
 ("异常规则数",6,"R1-R6"),("分级口径","P0/P1/P2/正常","多规则合并取最重"),
 ("处置SLA","P0=1天 P1=2天 P2=3天","自识别基准日起算"),("人效口径","销售额÷排班人时","促销期含加班人时"),
 ("坪效口径","销售额÷(面积×营业天数)","闭店日不计入分母"),("日常基线","2026-05-02~05-31","30日均值"),
 ("促销基线","2025-06-01~06-20","去年618同期日均")]
for k,(a,b,c) in enumerate(params,5):
    put(ws,k,1,a,bold=True); put(ws,k,2,b,fmt="yyyy-mm-dd" if isinstance(b,date) else INT if isinstance(b,int) else None); put(ws,k,3,c)
# 二、门店主数据 rows19-30（表头row18）
ws.cell(17,1,"二、门店主数据").font=TF; ws.merge_cells("A17:E17")
for j,h in enumerate(["门店ID","店名","区域","可售面积(m²)","门店状态"],1): put(ws,18,j,h,bold=True,fill=HDR)
for i,st in enumerate(STORES,19):
    for j,v in enumerate([st[0],st[1],st[2],float(st[3]),"营业"],1): put(ws,i,j,v,fmt='0.0' if j==4 else None)
# 三、日常基线 rows33-44
ws.cell(31,1,"三、日常基线（2026-05-02至2026-05-31，30日均值）").font=TF; ws.merge_cells("A31:I31")
for j,h in enumerate(["门店ID","日均客流(人次)","日均订单(笔)","日均销售额(元)","日均人时(h)","客单价(元)","转化率","人效(元/人时)","坪效(元/m²/日)"],1): put(ws,32,j,h,bold=True,fill=HDR)
for i,st in enumerate(STORES,33):
    bl=BASELINES[st[0]]["daily"]
    vals=[st[0],bl["avg_traffic"],bl["avg_orders"],bl["avg_sales"],bl["avg_hours"],bl["ticket"],bl["conv"],bl["eff"],bl["sqm"]]
    fmts={2:'0.00',3:'#,##0',4:'#,##0',5:'#,##0.00',6:'0.000000',7:'#,##0.0000',8:'#,##0.0000'}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
# 四、促销基线 rows48-59
ws.cell(46,1,"四、促销基线（2025-06-01至2025-06-20去年618同期日均）").font=TF; ws.merge_cells("A46:I46")
for j,h in enumerate(["门店ID","日均客流(人次)","日均订单(笔)","日均销售额(元)","日均人时(h)","客单价(元)","转化率","人效(元/人时)","坪效(元/m²/日)"],1): put(ws,47,j,h,bold=True,fill=HDR)
for i,st in enumerate(STORES,48):
    bl=BASELINES[st[0]]["promo"]
    vals=[st[0],bl["avg_traffic"],bl["avg_orders"],bl["avg_sales"],bl["avg_hours"],bl["ticket"],bl["conv"],bl["eff"],bl["sqm"]]
    fmts={2:'0.00',3:'#,##0',4:'#,##0',5:'#,##0.00',6:'0.000000',7:'#,##0.0000',8:'#,##0.0000'}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
# 五、门店活动参与 rows63-74
ws.cell(61,1,"五、门店活动参与").font=TF; ws.merge_cells("A61:F61")
for j,h in enumerate(["门店ID","满减参与","直播场次","地推天数","会员日参与","活动类型数"],1): put(ws,62,j,h,bold=True,fill=HDR)
for i,st in enumerate(STORES,63):
    act=st[16]; bl=BASELINES[st[0]]
    vals=[st[0],act[0],act[1],act[2],act[3],bl["act_types"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (3,4,6) else None)
# 六、异常规则 rows78-83
ws.cell(76,1,"六、异常规则与判定口径").font=TF; ws.merge_cells("A76:E76")
for j,h in enumerate(["规则","名称","判定口径","阈值","比较基线"],1): put(ws,77,j,h,bold=True,fill=HDR)
for i,r in enumerate(RULES,78):
    for j,v in enumerate(r,1): put(ws,i,j,v)
# 七、分级与升级 rows87-90
ws.cell(85,1,"七、分级与升级规则").font=TF; ws.merge_cells("A85:F85")
for j,h in enumerate(["等级","判定条件","处置层级","SLA","主责岗位","复核岗位"],1): put(ws,86,j,h,bold=True,fill=HDR)
GRADE_KEY={"P0严重":"P0","P1重大":"P1","P2一般":"P2","正常":"OK"}
SLA_BY_GRADE={"P0严重":1,"P1重大":2,"P2一般":3,"正常":0}
for i,(g,cond,lvl) in enumerate([("P0严重","触发规则≥3条 或 销售额比率<0.60","区域级升级"),("P1重大","触发规则=2条 或 仅R1销售额类规则触发","门店处置·区域备案"),("P2一般","仅1条非销售额类规则触发","门店处置"),("正常","无规则触发","常规监控")],87):
    for j,v in enumerate([g,cond,lvl,SLA_BY_GRADE[g],OWNER[GRADE_KEY[g]],REVIEWER[GRADE_KEY[g]]],1): put(ws,i,j,v,fmt=INT if j==4 else None)
# 八、处置动作模板 rows94-99
ws.cell(92,1,"八、处置动作模板").font=TF; ws.merge_cells("A92:D92")
for j,h in enumerate(["规则","处置动作","参考时限","主责岗位"],1): put(ws,93,j,h,bold=True,fill=HDR)
for i,r in enumerate(RULES,94):
    for j,v in enumerate([r[0],RULE_ACTION[r[0]],"按等级SLA","门店店长"],1): put(ws,i,j,v)
# 九、归因规则 rows103-108
ws.cell(101,1,"九、归因规则").font=TF; ws.merge_cells("A101:B101")
for j,h in enumerate(["情形","归因提示"],1): put(ws,102,j,h,bold=True,fill=HDR)
causes=[("活动类型数≤1 且存在异常","促销活动参与不足（满减/直播/地推/会员日缺位），优先补齐引流动作"),
 ("R3客流不足","客流引流不足，核查活动参与与地推/直播执行"),("R4人效偏低","排班人时与产出不匹配，复盘排班与加班安排"),
 ("R5坪效偏低","陈列与货盘效率问题，调整动线与高毛利置顶"),("R6日级暴跌","单日异常，核查系统故障/盘点/缺货/停业半天"),
 ("R1销售额未达基线","货盘与活动力度不足，核查库存可售率与价格竞争力")]
for i,(a,b) in enumerate(causes,103): put(ws,i,1,a,bold=True); put(ws,i,2,b)
# 十、统计闭合校验 rows112+
ws.cell(110,1,"十、统计闭合校验").font=TF; ws.merge_cells("A110:F110")
for j,h in enumerate(["校验项","左值","右侧值","差异","结果","说明"],1): put(ws,111,j,h,bold=True,fill=HDR)
TSUM=sum(m["total_sales"] for m in MVALUES)
schecks=[
 ("门店数","=COUNTA('"+METS+"'!A4:A15)",12,"=12",12,"指标复算12店"),
 ("台账行数","=COUNTA('"+LED+"'!A4:A243)",240,"=240",240,"12店×20天"),
 ("规则触发总次数","=SUM('"+TRIG+"'!I4:I15)",sum(RULE_HITS.values()),"="+str(sum(RULE_HITS.values())),sum(RULE_HITS.values()),"＝各规则命中合计"),
 ("各规则命中合计","=SUM('"+TRIG+"'!C17:H17)",sum(RULE_HITS.values()),"=SUM('"+TRIG+"'!C4:H15)",sum(RULE_HITS.values()),"触发表逐店求和"),
 ("等级分布合计","=COUNTA('"+GRD+"'!A4:A15)",12,"=12",12,"12店全覆盖"),
 ("异常门店数","=COUNTIF('"+GRD+"'!F4:F15,\"P0严重\")+COUNTIF('"+GRD+"'!F4:F15,\"P1重大\")+COUNTIF('"+GRD+"'!F4:F15,\"P2一般\")",len(ANOMALY),"="+str(len(ANOMALY)),len(ANOMALY),"P0+P1+P2"),
 ("处置计划条数","=COUNTA('"+PLAN+"'!B4:B9)",len(anom_with_idx),"="+str(len(anom_with_idx)),len(anom_with_idx),"＝异常门店数"),
 ("升级层级合计","=COUNTA('"+ESC+"'!A4:A15)",12,"=12",12,"12店全覆盖"),
 ("销售额勾稽","=SUM('"+LED+"'!I4:I243)",TSUM,"=SUM('"+METS+"'!H4:H15)",TSUM,"台账=复算"),
 ("日级暴跌天数","=SUM('"+LED+"'!L4:L243)",R6_TOTAL_DAYS,"="+str(R6_TOTAL_DAYS),R6_TOTAL_DAYS,"＝R6命中天数"),
]
for k,(name,lf,lv,rf,rv,note) in enumerate(schecks,112):
    put(ws,k,1,name); put(ws,k,2,(lf,lv),fmt=INT); put(ws,k,3,(rf,rv),fmt=INT)
    put(ws,k,4,(f"=ROUND(B{k}-C{k},2)",0),fmt=INT); put(ws,k,5,(f'=IF(ABS(D{k})<0.005,"通过","失败")',"通过")); put(ws,k,6,note)
autowidth(ws,[22,16,60,14,12,14,30,12,12,12,12,50]); wrap_all(ws,1)

# Save and independent readback validation.
name="大促期间经营异常识别报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute final grades from read-back evidence fields.
detail=wv[METS]; trig=wv[TRIG]; grd=wv[GRD]
for i,st in enumerate(STORES,4):
    cnt=trig.cell(i,9).value; r1=trig.cell(i,3).value; ratio=trig.cell(i,10).value
    expected="P0严重" if (cnt>=3 or ratio<0.6) else "P1重大" if (cnt==2 or r1==1) else "P2一般" if cnt==1 else "正常"
    assert expected == grd.cell(i,6).value,(i,expected,grd.cell(i,6).value)
assert sum(grd.cell(r,2).value for r in range(19,23)) == 12
assert all(wv[SM].cell(r,4).value == 0 for r in range(112,122))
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
ids_by_grade={g:"、".join(st[0] for st in STORES if MET[st[0]]["grade"]==g) for g in ("P0","P1","P2","OK")}
ids_by_level={l:"、".join(st[0] for st in STORES if MET[st[0]]["level"]==l) for l in ("区域级升级","门店处置·区域备案","门店处置","常规监控")}
ids_by_rule={k:"、".join(st[0] for st in STORES if MET[st[0]]["flags"][k]>0) for k in ("R1","R2","R3","R4","R5","R6")}
GRADE_PCT={g:xr(D(GRADE_CNT[g])/D(12)*100,6) for g in ("P0","P1","P2","OK")}
TOTAL_SALES=sum(m["total_sales"] for m in MVALUES); TOTAL_TRAFFIC=sum(m["total_traffic"] for m in MVALUES)
TOTAL_ORDERS=sum(m["total_orders"] for m in MVALUES); TOTAL_HOURS=sum(m["total_hours"] for m in MVALUES)
SALES_RATIO_LIST=[m["sales_ratio"] for m in MVALUES]
SR_MEAN=sum(SALES_RATIO_LIST)/12
SR_STD=(sum((x-SR_MEAN)**2 for x in SALES_RATIO_LIST)/11)**0.5
WEEK_TOTALS=[sum(m["week_sales"][k] for m in MVALUES) for k in range(3)]
CLOSURE_DIFFS={
 "store_count":len(MVALUES)-12,
 "ledger_rows":len(DAILY)-240,
 "rule_total":sum(RULE_HITS.values())-sum(m["rule_count"] for m in MVALUES),
 "grade_sum":sum(GRADE_CNT.values())-12,
 "anomaly_plan":len(ANOMALY)-len(anom_with_idx),
 "level_sum":sum(LEVEL_CNT.values())-12,
 "ledger_vs_metrics_sales":sum(r[8] for r in DAILY)-TOTAL_SALES,
 "ledger_vs_metrics_traffic":sum(r[6] for r in DAILY)-TOTAL_TRAFFIC,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。"
roles="门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师"
ability_options="异常规则触发判定 ||| 周/月环比与比率指标核算 ||| 异常合并与分级 ||| 门店级升级判定 ||| 处置计划输出"

prompt=f"""你是{ENTITY}区域运营经理。618大促（2026-06-01至06-20）已结束，需对12家线下门店做经营异常专项识别，输出《大促期间经营异常识别报告.xlsx》，供区域运营与门店整改排期使用。

现提供：附件01大促异常识别任务书与指标口径（R1-R6规则、促销/日常双基线口径、节假日特殊阈值）；附件02门店日经营指标台账（12店×20天=240行日经营数据+门店档案）；附件03促销与日常基线台账（日常30日均值+去年618同期日均）；附件04活动阶段与门店活动参与（四阶段系数、端午节假日、活动参与度、人效/坪效口径调整）；附件05异常分级升级与处置规则（P0/P1/P2分级、升级层级、处置动作、归因规则、闭合口径）。

请完成：①按指标口径复算12店促销期指标——客流/订单/销售额/客单价/转化率/人效/坪效，日均=合计÷20，坪效分母用可售面积×实际营业天数；②周环比核算（W1=6/1-7、W2=6/8-14、W3=6/15-20按区间日均）与促销/日常基线比率；③逐店判定R1-R6：销售额比率<0.80、转化率<双基线较低值×0.90、客流比率<0.80、人效比率<0.85、坪效比率<0.85、营业日单日销售额<日常基线日均×0.50（端午日0.19-6/20放宽至0.40）；④同店多规则合并分级：P0=≥3规则或销售额比率<0.60，P1=2规则或R1单触发，P2=单条非销售额规则；⑤门店级升级判定：P0→区域级升级、P1→门店处置·区域备案、P2→门店处置、正常→常规监控；⑥输出异常门店处置计划（动作/时限/主责/复核/截止日/归因提示），并完成12店、240行、6规则、等级分布与金额勾稽闭合。

注意：本题只做异常识别、分级、升级判定与处置计划输出，不执行库存调整、人员排班或门店整改操作。促销期人效按排班人时（含加班）、坪效按实际营业天数口径；金额与计数须可由附件01~05独立复算，勾稽差=0，百分比保留6位小数。"""

golden=f"""《618大促期间经营异常识别报告》目标结论
（{ENTITY} · 促销窗口2026-06-01~06-20 · 识别基准日2026-06-21）

一、总体结论
12家门店完成6规则×12店=72项判定，触发13次、覆盖6家异常门店。等级分布：P0严重2家（{ids_by_grade["P0"]}）、P1重大1家（{ids_by_grade["P1"]}）、P2一般3家（{ids_by_grade["P2"]}）、正常6家（{ids_by_grade["OK"]}）。升级层级：区域级升级2家、门店处置·区域备案1家、门店处置3家、常规监控6家。

二、规则触发明细
R1销售额达成异常2家（S08、S12）；R2转化率异常1家（S07）；R3客流不足3家（S08、S11、S12）；R4人效偏低4家（S07、S08、S09、S12）；R5坪效偏低1家（S08）；R6日级暴跌2家各1天（S08、S10，均在6/17返场期）。

三、分级判例
S08触发R1+R3+R4+R5+R6共5条且活动类型数=0，判P0并区域级升级；S12促销期闭店4天（6/8-6/11）叠加整体低迷触发R1+R3+R4共3条，判P0；S07转化率崩盘（订单系数0.58）叠加人效被摊薄触发R2+R4，判P1；S09排班人时虚高触发R4、S10单日暴跌触发R6、S11客流骤降但销售额守住触发R3，均判P2。

四、口径要点
人效=销售额÷排班人时（含大促加班）；坪效=销售额÷(可售面积×实际营业天数)，S12闭店4天坪效比未触发R5（按营业天数折算）；R6端午日（6/19-6/20）阈值放宽至0.40；促销/日常基线分别为去年618同期与2026年5月30日均值。

五、处置计划
6家异常门店列处置计划：P0两家移交区域运营经理（24h），P1一家店长处置+区域备案（48h），P2三家店长限期处置（72h）；归因提示含活动参与不足（S08/S11活动类型数≤1）、客流引流、转化链路、人效排班、坪效陈列与单日故障核查方向。

六、勾稽
12店、240行台账、72项规则判定、13次触发、等级四类合计12、处置计划6条、升级四类合计12；销售额/客流/订单/人时台账与复算勾稽差=0，日级暴跌标记天数=2。"""

steps=[
 "锁定口径：促销窗口2026-06-01~06-20共20天，识别基准日2026-06-21；促销基线=2025年618同期日均，日常基线=2026年5月30日均值；人效按排班人时、坪效按面积×营业天数、日均=合计÷20。",
 "复算指标：按门店汇总240行台账的客流/订单/销售额/人时，计算客单价/转化率/人效/坪效及周环比（W1/W2/W3区间日均），并与双基线取比率。",
 "判定R1-R6：逐店比较销售额比率<0.80、转化率<双基线较低值×0.90、客流比率<0.80、人效比率<0.85、坪效比率<0.85、营业日单日销售额<日常基线日均×0.50（端午日0.40）。",
 "合并分级：同店多规则合并为一条异常，P0=≥3规则或销售额比率<0.60、P1=2规则或R1单触发、P2=单条非销售额规则、正常=无触发。",
 "升级判定：P0→区域级升级（区域运营经理），P1→门店处置·区域备案，P2→门店处置，正常→常规监控；SLA 1/2/3天自基准日起算。",
 "输出处置计划与归因：6家异常门店列处置动作（按规则叠加）、时限、主责、复核、截止日与归因提示（活动参与不足/引流/转化/人效/坪效/单日故障）；完成12店、240行、72项判定、13次触发与金额勾稽闭合。",
]

rubrics=[
 ["指标复算口径正确","12店均须复算客流/订单/销售额/客单价/转化率/人效/坪效；日均=合计÷20、坪效分母=可售面积×实际营业天数、人效分母=排班人时合计","口径错误会系统性扭曲所有比率与规则判定，是本题第一道门禁","附件01指标口径、附件02台账、交付物门店指标复算","S12营业天数=16（闭店6/8-11四天）；促销期总销售额与台账合计一致，容差±0","允许调整列顺序或拆分工作表，但每项指标口径不得改变","用窗口天数20做坪效分母、用排班人数替代人时、或漏掉闭店日——口径错误导致全盘判定失真"],
 ["双基线与节假日阈值运用正确","促销基线（去年618同期）用于R1/R3/R4/R5，日常基线（5月30日均）用于R2取低与R6日级参照；端午日6/19-6/20的R6阈值放宽至0.40","促销基线vs日常基线是本题核心区隔，节假日特殊阈值防止误报","附件03基线台账、附件04节假日、交付物门店指标复算","R6普通日阈值0.50、节假日0.40；促销/日常销售额比单独列示，容差±0.000001","允许把双基线合并展示，但R1-R6各自参照基线不得混用","一律用日常基线判销售额达成、或端午日仍用0.50阈值——基线与阈值误用"],
 ["异常规则触发判定完整","12店×6规则=72项判定，触发13次：R1=2、R2=1、R3=3、R4=4、R5=1、R6=2；逐店明细可溯","规则触发是异常识别的事实层，漏判或误判直接改变分级","附件01规则、附件02台账、交付物异常规则触发","各规则命中门店数与明细一致，容差±0","允许增列规则命中天数等辅助列，但6条规则判定不得增删改","只判销售额不判比率、漏掉R6日级暴跌或把歇业日计入日级判定——触发不完整"],
 ["异常合并与分级正确","同店多规则合并为一条异常记录；P0=2家（S08五规则、S12三规则）、P1=1家（S07两规则）、P2=3家（S09/S10/S11各一规则）、正常6家","合并分级决定处置资源分配，分级口径必须与附件05一致","附件05分级规则、交付物异常合并与分级","P0=2/P1=1/P2=3/正常=6，合计12；S12虽闭店仍按规则数判P0，容差±0","允许调整分级展示形式，但P0/P1/P2判定条件不得改变","按规则条数简单计数不管严重度、或把S12因闭店判正常——分级错误"],
 ["门店级升级判定正确","P0→区域级升级2家（S08、S12）、P1→门店处置·区域备案1家（S07）、P2→门店处置3家、正常→常规监控6家","升级判定把异常转化为组织动作，层级必须互斥且有主责","附件05升级规则、交付物门店升级判定","四层级2/1/3/6合计12；S08/S12为区域级升级，容差±0","允许合并门店处置两档，但区域级升级边界不得放宽","P0未升级、或把P1/P2也推给区域——升级层级错误"],
 ["处置计划输出完整可执行","6家异常门店列处置计划：动作按触发规则叠加（S08含补货/引流/人效/坪效/故障核查五类）、SLA 1/2/3天、主责区域运营经理或门店店长、复核岗位、截止日=基准日+SLA、归因提示含活动参与不足","处置计划是报告的落地出口，缺动作/时限/归因则不可执行","附件05处置模板、交付物处置计划","6条计划=6家异常门店；截止日S08/S12=2026-06-22、S07=06-23、S09-S11=06-24，容差±0天","允许调整动作措辞，但每条规则对应动作、时限与主责不得缺失","只写‘加强管理’无具体动作、漏掉归因提示或截止日无法由SLA推算——处置不可执行"],
 ["活动相关异常归因正确","归因提示须关联活动参与度：S08活动类型数=0、S11=1判定活动参与不足；S12=2不触发该归因；R3/R4/R5/R6各有对应归因方向","活动归因是大促专项区别于日常异常识别的关键证据","附件04活动参与、交付物处置计划归因提示","S08/S11前缀‘促销活动参与不足’，S12无此前缀；其余按规则归因，容差±0","允许归因表述不同，但活动参与不足判定条件（类型数≤1且有异常）不得改变","无视活动参与数据、或把S12也标为活动不足——归因错误"],
 ["周环比与比率指标核算正确","周环比按区间日均：W2/W1与W3(6天)/W2(7天)消除天数差；促销/日常销售额比单独列示；比率指标（客单/转化/人效/坪效）与基线比率保留6位小数","周/月环比与比率核算是ability核心，口径与精度直接影响判定","附件01指标口径、交付物门店指标复算","周环比分母按实际天数（W3=6天）；百分比0.000000%，容差±0.000001","允许增列更多比率，但W3/W2必须按6/7天折算而非直接除","W3直接除以W2不调天数、比率只留2位小数——环比与精度错误"],
 ["统计闭合、舍入与精度正确","12店、240行、72项判定、13次触发、等级4/1/3/6合计12、升级4/1/3/6合计12、处置计划6条、日级暴跌2天；台账与复算销售额/客流/订单/人时勾稽差=0；金额与计数精确","审计报告必须可复算，勾稽差和精度影响可信度","附件05闭合口径、交付物各校验区","所有闭合差=0；百分比6位小数；金额单位元，容差±0","允许增加校验项，但分母、精度与互斥分类不得改变","类别重叠、勾稽差非零、百分比精度不足——统计错误"],
 ["大促异常治理洞察与处置建议（加分项）","提出至少1条基于实算结果的治理建议，如S08活动类型数=0须补齐满减/直播/地推、S12闭店4天影响约X%销售额、S09人时虚高需排班复盘、S10单日故障需系统核查","加分项考察把识别底稿转化为大促复盘与下轮预案的能力","交付物识别结论总览、处置计划、口径与主数据","建议须引用具体门店、规则、天数或金额，不得空泛","允许其他等价洞察，如按SLA分层推进或端午阈值复盘","只复述结论无数据支撑、或建议绕过分级直接处罚——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"识别门店经营异常","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年零售门店运营与数据分析经验，主导过618/双11大促经营复盘与异常治理；熟悉客流/订单/销售额/转化率/客单价/人效/坪效口径、促销基线与日常基线对比、节假日特殊阈值、活动参与归因、P0/P1/P2分级与区域/门店升级处置编排；能够把门店日经营台账转化为可审计、可复算、可执行的异常识别报告。",
 "prompt":prompt,
 "attach_list":"附件01_大促异常识别任务书与指标口径.xlsx；附件02_门店日经营指标台账.xlsx；附件03_促销与日常基线台账.xlsx；附件04_活动阶段与门店活动参与.xlsx；附件05_异常分级升级与处置规则.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大促异常识别不是单表阈值检查。附件01固化指标口径与R1-R6规则阈值；附件02提供12店×20天=240行日经营原始数据与门店档案；附件03提供日常30日基线与去年618同期促销基线（双基线参照）；附件04提供活动阶段系数、端午节假日特殊阈值、门店活动参与度与人效/坪效口径调整；附件05提供分级、合并、升级、处置动作、归因规则与闭合口径。缺任一附件，双基线比率、节假日阈值、活动归因或分级处置均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"大促期间经营异常识别报告.xlsx（deliverables/，8个工作表：识别结论总览/日经营台账/门店指标复算/异常规则触发/异常合并与分级/门店升级判定/处置计划/口径与主数据，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出窗口、基准日、分级与升级结论；日经营台账保留240行源数据与日级暴跌标记公式；指标复算保留12店全量指标、双基线、比率、周环比与活动类型数；规则触发保留72项判定；合并分级保留触发规则文本与P0/P1/P2/正常；升级判定保留四层级与SLA；处置计划给出6家异常门店的动作/时限/主责/复核/截止日/归因；口径与主数据保存参数、主数据、双基线、活动参与、规则模板与闭合校验。该底稿是区域整改排期与大促复盘的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店运营经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="异常规则触发判定 \\|\\|\\| 周/月环比与比率指标核算 \\|\\|\\| 异常合并与分级 \\|\\|\\| 门店级升级判定 \\|\\|\\| 处置计划输出 [5/5]"
task_md=f'''---
title: 识别门店经营异常 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 识别门店经营异常 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 识别门店经营异常 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 618大促期间经营异常专项识别。监控窗口2026-06-01至06-20（20天），对象12家线下门店，识别基准日2026-06-21。任务链路为指标口径复算→双基线比率与周环比→R1-R6规则触发→异常合并分级→门店级升级判定→处置计划与归因→勾稽闭合。

## 与同波其他题区隔

- 本题是**大促期间经营异常专项识别**（组五meta，参考包7705057762959347492，双题共享meta需场景区隔），侧重大促专项：促销基线vs日常基线、节假日特殊阈值、活动相关异常归因、促销期人效/坪效口径调整。
- 同波T6（7709037528411049764）做**常态日常经营异常识别**（全门店日/周/月环比与常规运营台账），本题不做日常常态监控，只做618促销期专项。
- 本题只做**异常识别、分级、升级判定与处置计划输出**，不执行库存调整、人员排班或门店整改操作。
- 核心证据是双基线（去年618同期vs5月日常）、R1-R6规则、P0/P1/P2分级、四层级升级、活动参与归因与人效/坪效促销口径。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组五契约；`ability_pick=[0,1,2,3,4]`，answer.json 能力串合成 `[5/5]` 后缀且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 规模：12店、240行台账、6规则、72项判定、13次触发、6家异常门店、6条处置计划。
- 规则命中：R1={RULE_HITS["R1"]}（{ids_by_rule["R1"]}）、R2={RULE_HITS["R2"]}（{ids_by_rule["R2"]}）、R3={RULE_HITS["R3"]}（{ids_by_rule["R3"]}）、R4={RULE_HITS["R4"]}（{ids_by_rule["R4"]}）、R5={RULE_HITS["R5"]}（{ids_by_rule["R5"]}）、R6={RULE_HITS["R6"]}（{ids_by_rule["R6"]}）。
- 分级：P0={GRADE_CNT["P0"]}（{ids_by_grade["P0"]}）、P1={GRADE_CNT["P1"]}（{ids_by_grade["P1"]}）、P2={GRADE_CNT["P2"]}（{ids_by_grade["P2"]}）、正常={GRADE_CNT["OK"]}（{ids_by_grade["OK"]}）。
- 升级：区域级={LEVEL_CNT["区域级升级"]}、门店备案={LEVEL_CNT["门店处置·区域备案"]}、门店处置={LEVEL_CNT["门店处置"]}、常规监控={LEVEL_CNT["常规监控"]}。
- 销售额比率：最小{min(SALES_RATIO_LIST):.6f}、最大{max(SALES_RATIO_LIST):.6f}、均值{SR_MEAN:.6f}、样本标准差{SR_STD:.6f}。
- 周销额合计：W1={WEEK_TOTALS[0]:,}、W2={WEEK_TOTALS[1]:,}、W3={WEEK_TOTALS[2]:,}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_大促异常识别任务书与指标口径.xlsx、附件02_门店日经营指标台账.xlsx、附件03_促销与日常基线台账.xlsx、附件04_活动阶段与门店活动参与.xlsx、附件05_异常分级升级与处置规则.xlsx
- `deliverables/`（1）：大促期间经营异常识别报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 识别门店经营异常 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 识别门店经营异常

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 识别门店经营异常 |
| 场景 | 618大促期间经营异常专项识别：双基线比率+R1-R6规则+P0/P1/P2分级+四层级升级+处置计划 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：异常规则触发判定、周/月环比与比率指标核算、异常合并与分级、门店级升级判定、处置计划输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控窗口：2026-06-01至06-20（20天）；识别基准日2026-06-21；对象12家门店。
- 双基线：促销基线=2025-06-01~06-20去年618同期日均；日常基线=2026-05-02~05-31共30日均值。
- 节假日：端午6/19-6/20落在窗口内，R6单日暴跌阈值放宽至0.40（普通日0.50）。
- 口径：人效=销售额÷排班人时（含加班）；坪效=销售额÷(可售面积×实际营业天数)；日均=合计÷20。
- 规则：R1销售额比率<0.80、R2转化率<双基线较低值×0.90、R3客流比率<0.80、R4人效比率<0.85、R5坪效比率<0.85、R6营业日单日销售额<日常基线日均×阈值。
- 分级：P0=≥3规则或销售额比率<0.60；P1=2规则或R1单触发；P2=单条非销售额规则；正常=无触发。
- 升级：P0→区域级升级、P1→门店处置·区域备案、P2→门店处置、正常→常规监控。

## 与同波题目的实质区隔

本题是「识别门店经营异常」P1题（组五meta，参考包7705057762959347492），场景为**618大促期间经营异常专项识别**。同波T6（7709037528411049764）做常态日常经营异常识别（全门店日/周/月环比与常规运营台账），本题侧重大促专项：促销基线vs日常基线、节假日特殊阈值、活动相关异常归因、促销期人效/坪效口径调整。与可售率监控（T1/T3）、客流转化（T2）、运营任务调整（T4）、销售目标分析（T5）均不同——本题只判定经营异常并输出处置计划，不做可售率、转化漏斗、任务调度或目标达成分析。

## 关键数字（stats.json实算）

- 规模：12店、240行、6规则、72项判定、13次触发、6家异常、6条处置计划；闭合差{CLOSURE_DIFFS}。
- 规则：R1={RULE_HITS["R1"]}、R2={RULE_HITS["R2"]}、R3={RULE_HITS["R3"]}、R4={RULE_HITS["R4"]}、R5={RULE_HITS["R5"]}、R6={RULE_HITS["R6"]}。
- 判例：P0={ids_by_grade["P0"]}；P1={ids_by_grade["P1"]}；P2={ids_by_grade["P2"]}；正常={ids_by_grade["OK"]}。
- 升级：区域级={ids_by_level["区域级升级"]}；备案={ids_by_level["门店处置·区域备案"]}；门店处置={ids_by_level["门店处置"]}；常规={ids_by_level["常规监控"]}。
- 销售额：总计{TOTAL_SALES:,}元；客流{TOTAL_TRAFFIC:,}人次；订单{TOTAL_ORDERS:,}笔；人时{TOTAL_HOURS:,.1f}h；周销额W1/W2/W3={WEEK_TOTALS[0]:,}/{WEEK_TOTALS[1]:,}/{WEEK_TOTALS[2]:,}。
- 销售额比率：最小{min(SALES_RATIO_LIST):.6f}、最大{max(SALES_RATIO_LIST):.6f}、均值{SR_MEAN:.6f}、标准差{SR_STD:.6f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_大促异常识别任务书与指标口径.xlsx、附件02_门店日经营指标台账.xlsx、附件03_促销与日常基线台账.xlsx、附件04_活动阶段与门店活动参与.xlsx、附件05_异常分级升级与处置规则.xlsx
- deliverables/：大促期间经营异常识别报告.xlsx（{len(wb.sheetnames)}表）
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

stats={
 "tid":TID,"generated_date":date.today().isoformat(),"promo_start":PROMO_START.isoformat(),"promo_end":PROMO_END.isoformat(),
 "base_date":BASE_DATE.isoformat(),"window_days":WINDOW_DAYS,"holidays":[d.isoformat() for d in sorted(HOLIDAYS)],
 "store_total":len(MVALUES),"rule_count":6,"rule_evaluations":len(MVALUES)*6,
 "rule_trigger_total":sum(RULE_HITS.values()),"rule_hit_counts":RULE_HITS,"rule_hit_stores":ids_by_rule,
 "grade_counts":{k:GRADE_CNT[k] for k in ("P0","P1","P2","OK")},
 "grade_pct6":GRADE_PCT,"grade_stores":ids_by_grade,
 "level_counts":{k:LEVEL_CNT[k] for k in ("区域级升级","门店处置·区域备案","门店处置","常规监控")},"level_stores":ids_by_level,
 "anomaly_store_count":len(ANOMALY),"plan_row_count":len(anom_with_idx),"r6_flag_days":R6_TOTAL_DAYS,
 "total_sales":TOTAL_SALES,"total_traffic":TOTAL_TRAFFIC,"total_orders":TOTAL_ORDERS,"total_hours":round(TOTAL_HOURS,1),
 "week_sales_totals":WEEK_TOTALS,
 "sales_ratio_min":min(SALES_RATIO_LIST),"sales_ratio_max":max(SALES_RATIO_LIST),"sales_ratio_mean":SR_MEAN,"sales_ratio_stdev":SR_STD,
 "store_metrics":{st[0]:dict(name=st[1],region=st[2],area=st[3],open_days=MET[st[0]]["open_days"],
    total_traffic=MET[st[0]]["total_traffic"],total_orders=MET[st[0]]["total_orders"],total_sales=MET[st[0]]["total_sales"],total_hours=MET[st[0]]["total_hours"],
    avg_sales=MET[st[0]]["avg_sales"],avg_traffic=MET[st[0]]["avg_traffic"],avg_orders=MET[st[0]]["avg_orders"],
    ticket=MET[st[0]]["ticket"],conv=MET[st[0]]["conv"],eff=MET[st[0]]["eff"],sqm=MET[st[0]]["sqm"],
    sales_ratio=MET[st[0]]["sales_ratio"],traffic_ratio=MET[st[0]]["traffic_ratio"],eff_ratio=MET[st[0]]["eff_ratio"],sqm_ratio=MET[st[0]]["sqm_ratio"],
    week_sales=MET[st[0]]["week_sales"],wow21=MET[st[0]]["wow21"],wow32=MET[st[0]]["wow32"],
    flags=MET[st[0]]["flags"],rule_count=MET[st[0]]["rule_count"],grade=MET[st[0]]["grade"],level=MET[st[0]]["level"],act_types=MET[st[0]]["act_types"]) for st in STORES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_unit":"CNY元","brand_scan_hits":brand_hits}
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","grades":stats["grade_counts"],"levels":stats["level_counts"],"rule_hits":RULE_HITS,"total_sales":TOTAL_SALES},ensure_ascii=False))
