#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037508730277673 监控即时订单分配（棉朵BloomBaby 3城12分区×15分钟粒度高峰监控）。

数据模型：
- 监控日 2026-12-06（周六），高峰时段=午高峰11:00-13:45(12槽)+晚高峰17:00-20:45(16槽)，15分钟粒度共28槽。
- 订单台账：每单含创建/承诺送达/分配状态/骑手/骑手当前单量/取货门店/配送距离/预计到店/预计送达/取消原因/催单标记等。
- 异常识别（判定口径见附件01）：未分配=状态"待分配"；分配超时=待分配等待>30min或已分配用时>30min；
  取餐滞留=状态"取餐中"且到店滞留>15min；骑手过载=骑手当前单量>3且未取消；跨区派单=派单类型"跨区"且未取消。
- 时段在途订单数：订单自创建至签收/取消/监控时点(21:00)覆盖的15分钟时段数（在途覆盖快照）。
- 时段运力上限=在班骑手数×单骑手并发容量3；时段运力缺口=MAX(0,时段在途-时段运力上限)；时段负载率=在途/上限。
"""
import json, math, os, random, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037508730277673"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
MON = date(2026, 12, 6)                       # 监控日（周六）
T_END = datetime(2026, 12, 6, 21, 0)          # 监控判定时点
ASSIGN_LIMIT, PICKUP_LIMIT, LOAD_CAP = 30, 15, 3   # 分配时限min/取餐滞留min/骑手并发容量
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 时段定义 ----------
LUNCH_SLOTS = [datetime(2026,12,6,11,0)+timedelta(minutes=15*i) for i in range(12)]
DINNER_SLOTS = [datetime(2026,12,6,17,0)+timedelta(minutes=15*i) for i in range(16)]
SLOTS = LUNCH_SLOTS + DINNER_SLOTS            # 28 个 15 分钟槽起始时刻
SLOT_GROUP = ["午高峰"]*12 + ["晚高峰"]*16
SLOT_LABEL = [s.strftime("%H:%M") for s in SLOTS]
CATS = ["奶粉应急装","纸尿裤","湿巾","婴幼儿洗护","辅食"]

def slot_idx(t):
    """t 所在时段序号 1-28；t==T_END 归入最后一槽；越界返回 None。"""
    for i, s in enumerate(SLOTS):
        if s <= t < s + timedelta(minutes=15):
            return i + 1
    if t == T_END:
        return 28
    return None

# ---------- 分区主数据 ----------
# pid, 城市, 名称, 门店数, 午班骑手, 晚班骑手, 订单强度, 未分配偏置
PARTS = [
 ("SH-P01","上海","五角场片区",3,5,6,2.8,1.6),
 ("SH-P02","上海","徐家汇片区",3,4,5,2.5,1.4),
 ("SH-P03","上海","静安寺片区",2,5,6,2.0,1.1),
 ("SH-P04","上海","浦东张江片区",3,4,5,1.5,0.8),
 ("HZ-P01","杭州","西湖银泰片区",3,4,5,2.6,1.5),
 ("HZ-P02","杭州","滨江宝龙片区",2,5,6,1.8,1.0),
 ("HZ-P03","杭州","拱墅运河片区",2,4,5,1.5,0.8),
 ("HZ-P04","杭州","萧山万达片区",2,4,5,1.3,0.6),
 ("NJ-P01","南京","夫子庙片区",2,4,5,1.6,0.9),
 ("NJ-P02","南京","新街口片区",3,4,5,2.4,1.3),
 ("NJ-P03","南京","鼓楼中山片区",2,4,5,1.5,0.8),
 ("NJ-P04","南京","江宁万达片区",2,4,5,1.2,0.6),
]
# 时段订单系数：午高峰12槽≈1.0；晚高峰 17:00-17:45≈0.75、18:00-18:45≈1.30、19:00-19:45≈1.65、20:00-20:45≈0.85
SLOT_FACTOR = [1.0]*12 + [0.75]*4 + [1.30]*4 + [1.65]*4 + [0.85]*4
# 邻接承接分区（溢出调度候选）
ADJ = {
 "SH-P01":["SH-P03","SH-P04"],"SH-P02":["SH-P01","SH-P03"],"SH-P03":["SH-P02","SH-P04","SH-P01"],"SH-P04":["SH-P03","SH-P01"],
 "HZ-P01":["HZ-P02","HZ-P03"],"HZ-P02":["HZ-P01","HZ-P04","HZ-P03"],"HZ-P03":["HZ-P02","HZ-P04"],"HZ-P04":["HZ-P03","HZ-P02"],
 "NJ-P01":["NJ-P03","NJ-P04"],"NJ-P02":["NJ-P01","NJ-P03","NJ-P04"],"NJ-P03":["NJ-P02","NJ-P01","NJ-P04"],"NJ-P04":["NJ-P01","NJ-P03"],
}
CROSS = {"SH-P01":0.15,"SH-P02":0.13,"SH-P03":0.11,"SH-P04":0.09,
         "HZ-P01":0.14,"HZ-P02":0.12,"HZ-P03":0.10,"HZ-P04":0.08,
         "NJ-P01":0.11,"NJ-P02":0.13,"NJ-P03":0.10,"NJ-P04":0.08}
CANCEL_REASONS = ["缺货取消","顾客取消","超时取消","骑手取消","系统取消"]
# 骑手当前单量加权分布（并发1-5，>3为过载风险）
LOAD_W = [(1,45),(2,33),(3,15),(4,6),(5,1)]

# ---------- 门店主数据 ----------
STORE_NAMES = {
 "SH-P01":["五角场万达广场店","五角场合生汇店","黄兴路名都城店"],
 "SH-P02":["徐家汇美罗城店","衡山路商厦店","虹桥天地店"],
 "SH-P03":["静安寺店","南京西路店"],
 "SH-P04":["张江高科店","金桥龙湖店","世纪汇广场店"],
 "HZ-P01":["西湖银泰店","龙翔桥店","黄龙洞店"],
 "HZ-P02":["宝龙城店","钱江新城店"],
 "HZ-P03":["运河广场店","小河直街店"],
 "HZ-P04":["萧山万达店","奥体中心店"],
 "NJ-P01":["夫子庙店","鸡鸣寺店"],
 "NJ-P02":["新街口德基店","淮海路店","上海路店"],
 "NJ-P03":["中山路店","昆仑路店"],
 "NJ-P04":["江宁万达店","东山街店"],
}
STORES = []
_seq = {"SH":0,"HZ":0,"NJ":0}
for pid, city, name, ns, lr, dr, inten, ub in PARTS:
    pre = pid.split("-")[0]
    for j, sname in enumerate(STORE_NAMES[pid]):
        _seq[pre] += 1
        STORES.append(dict(sid=f"{pre}-S{_seq[pre]:02d}", pid=pid, city=city, name=sname))
STORES_BY_PART = defaultdict(list)
for s in STORES:
    STORES_BY_PART[s["pid"]].append(s)
assert all(len(STORES_BY_PART[p[0]]) == p[3] for p in PARTS)

# ---------- 骑手班次 roster ----------
# 每骑手只覆盖一个高峰段；车型决定展示，容量统一=并发上限3
BIKE_TYPES = ["电动自行车","电动摩托车","电动轻摩"]
RIDERS = []   # dict: rid, pid, city, group, bike, cap
for pid, city, name, ns, lr, dr, inten, ub in PARTS:
    for g, cnt in (("午高峰", lr), ("晚高峰", dr)):
        pre = "L" if g == "午高峰" else "D"
        for i in range(cnt):
            rid = f"R{pid.replace('-','')}{pre}{i+1:02d}"
            RIDERS.append(dict(rid=rid, pid=pid, city=city, group=g,
                               bike=BIKE_TYPES[(i + (0 if g=="午高峰" else 1)) % 3], cap=LOAD_CAP))
RIDER_BY_KEY = {(r["pid"], r["group"]): [x["rid"] for x in RIDERS if x["pid"] == r["pid"] and x["group"] == r["group"]]
                for r in RIDERS}

# ---------- 订单生成 ----------
def pois(lam, seed):
    r = random.Random(seed); L = math.exp(-lam); k = 0; p = 1.0
    while True:
        p *= r.random()
        if p <= L:
            return k
        k += 1

ORDERS = []
oid = 0
rng = random.Random(TID)
for pi, (pid, city, name, ns, lr, dr, inten, ub) in enumerate(PARTS):
    for si in range(1, 29):
        n = pois(inten * SLOT_FACTOR[si-1], seed=(pi*31 + si*7 + 13) & 0xffffffff)
        for j in range(n):
            oid += 1
            s = SLOTS[si-1]
            ct = s + timedelta(minutes=rng.randint(0, 13), seconds=rng.randint(0, 59))
            ORDERS.append(dict(oid=oid, pid=pid, city=city, slot=si, group=SLOT_GROUP[si-1],
                               ct=ct, store=STORES_BY_PART[pid][j % ns]["sid"],
                               cat=rng.choice(CATS)))

def pick_load():
    x = rng.random() * 100; acc = 0
    for v, w in LOAD_W:
        acc += w
        if x < acc:
            return v
    return 5

def rider_for(pid, grp, active):
    riders = RIDER_BY_KEY[(pid, grp)]
    if active and len(riders) >= 4 and rng.random() < 0.55:
        return riders[rng.randrange(min(3, len(riders)))]
    return rng.choice(riders)

def build(o):
    ct, grp, si = o["ct"], o["group"], o["slot"]
    ub = [p[7] for p in PARTS if p[0] == o["pid"]][0]
    o.update(promised=ct + timedelta(minutes=rng.randint(38, 68)),
             dist=round(rng.uniform(1.2, 8.5), 2),
             cancel=0, cancel_reason="", cancel_t=None,
             urging=1 if rng.random() < 0.12 else 0,
             assign_t=None, eta_store=None, arrive_t=None, pickup_t=None,
             eta_del=None, sign_t=None,
             rider=None, rider_load=0, dispatch="—", rider_home=None)
    if si <= 20:
        st = "已取消" if rng.random() < 0.10 else "已送达"
    else:
        x = rng.random()
        if x < 0.24: st = "已送达"
        elif x < 0.46: st = "配送中"
        elif x < 0.55: st = "取餐中"
        elif x < 0.70: st = "已分配"
        elif x < 0.70 + 0.10 * ub: st = "待分配"
        else: st = "已取消"
    o["status"] = st
    active = st in ("已分配", "取餐中", "配送中")
    need_rider = st in ("已分配", "取餐中", "配送中", "已送达") or (st == "已取消" and rng.random() < 0.4)
    if need_rider:
        if st != "待分配" and rng.random() < CROSS[o["pid"]]:
            hp = ADJ[o["pid"]][rng.randrange(len(ADJ[o["pid"]]))]
            o["dispatch"], o["rider_home"] = "跨区", hp
            o["rider"] = rider_for(hp, grp, active)
        else:
            o["dispatch"], o["rider_home"] = "本区", o["pid"]
            o["rider"] = rider_for(o["pid"], grp, active)
        o["rider_load"] = pick_load()
    if st == "待分配":
        o["rider"], o["rider_load"], o["dispatch"] = None, 0, "—"
        o["assign_t"], o["eta_store"] = ct, None
    elif o["rider"] and st != "已取消":
        if rng.random() < 0.15:
            at = ct + timedelta(minutes=rng.randint(31, 50))
        else:
            at = ct + timedelta(minutes=rng.randint(2, 18))
        if at > ct + timedelta(minutes=45):
            at = ct + timedelta(minutes=rng.randint(30, 44))
        o["assign_t"] = at
        o["eta_store"] = at + timedelta(minutes=rng.randint(6, 14))
    if st == "已送达":
        o["arrive_t"] = o["eta_store"] + timedelta(minutes=rng.randint(-2, 4))
        o["pickup_t"] = o["arrive_t"] + timedelta(minutes=rng.randint(3, 10))
        o["eta_del"] = o["pickup_t"] + timedelta(minutes=rng.randint(14, 30))
        o["sign_t"] = o["eta_del"] + timedelta(minutes=rng.randint(-4, 7))
        if o["sign_t"] > T_END:
            o["sign_t"] = T_END - timedelta(minutes=rng.randint(1, 25))
        if o["sign_t"] <= o["pickup_t"]:
            o["sign_t"] = o["pickup_t"] + timedelta(minutes=8)
    elif st == "配送中":
        o["arrive_t"] = o["eta_store"] + timedelta(minutes=rng.randint(-1, 3))
        if o["arrive_t"] > T_END:
            o["arrive_t"] = T_END - timedelta(minutes=rng.randint(2, 14))
        o["pickup_t"] = o["arrive_t"] + timedelta(minutes=rng.randint(3, 9))
        if o["pickup_t"] > T_END:
            o["pickup_t"] = T_END - timedelta(minutes=rng.randint(1, 9))
        o["eta_del"] = o["pickup_t"] + timedelta(minutes=rng.randint(15, 32))
    elif st == "取餐中":
        o["arrive_t"] = T_END - timedelta(minutes=rng.randint(6, 58))
    elif st == "已分配":
        if rng.random() < 0.25:
            o["eta_store"] = T_END + timedelta(minutes=rng.randint(2, 25))
    if st == "已取消":
        o["cancel"] = 1
        o["cancel_reason"] = rng.choice(CANCEL_REASONS)
        o["cancel_t"] = ct + timedelta(minutes=rng.randint(5, 50))
        if o["cancel_t"] > T_END:
            o["cancel_t"] = T_END - timedelta(minutes=rng.randint(0, 40))
        if o["cancel_t"] <= ct:
            o["cancel_t"] = ct + timedelta(minutes=8)
        if o["rider"]:  # 已分配后取消：补真实分配时间（不超30min，避免误判超时）
            o["assign_t"] = ct + timedelta(minutes=rng.randint(3, 18))
            o["eta_store"] = o["assign_t"] + timedelta(minutes=rng.randint(6, 14))
        else:
            o["assign_t"] = ct

for o in ORDERS:
    build(o)

# 未分配保底：每分区至少1个待分配（若随机未产生，转换晚高峰末段活跃单）
_pc = Counter(o["pid"] for o in ORDERS if o["status"] == "待分配")
for pid, city, name, ns, lr, dr, inten, ub in PARTS:
    if _pc[pid] == 0:
        cand = [o for o in ORDERS if o["pid"] == pid and o["slot"] >= 22
                and o["status"] in ("配送中", "已分配", "取餐中") and not o["cancel"]]
        if cand:
            o = cand[0]
            o["status"] = "待分配"
            o["rider"], o["rider_load"], o["dispatch"] = None, 0, "—"
            o["assign_t"], o["eta_store"] = o["ct"], None
            o["arrive_t"], o["pickup_t"], o["eta_del"], o["sign_t"] = None, None, None, None

# ---------- 派生字段与异常标记 ----------
def flags(o):
    st = o["status"]
    o["unassigned"] = 1 if st == "待分配" else 0
    if st == "待分配":
        o["assign_timeout"] = 1 if (T_END - o["ct"]).total_seconds() / 60 > ASSIGN_LIMIT else 0
    else:
        o["assign_timeout"] = 1 if o.get("assign_t") and (o["assign_t"] - o["ct"]).total_seconds() / 60 > ASSIGN_LIMIT else 0
    o["pickup_stuck"] = 1 if (st == "取餐中" and o.get("arrive_t")
                              and (T_END - o["arrive_t"]).total_seconds() / 60 > PICKUP_LIMIT) else 0
    o["rider_overload"] = 1 if (o.get("rider_load") or 0) > LOAD_CAP and not o["cancel"] else 0
    o["cross"] = 1 if (o.get("dispatch") == "跨区" and not o["cancel"]) else 0
    end = o["sign_t"] or o["cancel_t"] or T_END
    si0 = slot_idx(o["ct"]); e = min(end, T_END)
    si1 = slot_idx(e)
    if si1 is None:
        # 履约结束落在午/晚高峰空档：覆盖至空档前最后一个监控时段
        cand = [i for i, s in enumerate(SLOTS, 1) if s <= e]
        si1 = max(cand) if cand else None
    o["cov"] = list(range(si0, si1 + 1)) if si0 and si1 and si1 >= si0 else ([si0] if si0 else [])
    # 快照用时间字段兜底（保证公式引用单元格非空）
    if o["assign_t"] is None: o["assign_t"] = o["ct"]
    if o["eta_store"] is None: o["eta_store"] = o["assign_t"] + timedelta(minutes=20)
    if o["arrive_t"] is None: o["arrive_t"] = o["eta_store"]
    if o["eta_del"] is None: o["eta_del"] = o["arrive_t"] + timedelta(minutes=25)

for o in ORDERS:
    flags(o)

# ---------- 格级/分区级聚合 ----------
cells = defaultdict(lambda: Counter())
for o in ORDERS:
    cells[(o["pid"], o["slot"])]["create"] += 1
    if not o["cancel"]:
        cells[(o["pid"], o["slot"])]["valid"] += 1
    for fl in ("unassigned", "assign_timeout", "pickup_stuck", "rider_overload", "cross"):
        if o[fl]:
            cells[(o["pid"], o["slot"])][fl] += 1
    if o["cancel"]:
        cells[(o["pid"], o["slot"])]["cancel"] += 1
    if o["urging"]:
        cells[(o["pid"], o["slot"])]["urge"] += 1
    for s in o["cov"]:
        cells[(o["pid"], s)]["intransit"] += 1

PSTAT = {}
for pid, city, name, ns, lr, dr, inten, ub in PARTS:
    rows = [cells[(pid, s)] for s in range(1, 29)]
    lunch, dinner = rows[:12], rows[12:]
    v_l = max(r["intransit"] for r in lunch); v_d = max(r["intransit"] for r in dinner)
    cap_l, cap_d = lr * LOAD_CAP, dr * LOAD_CAP
    tot = Counter()
    for r in rows:
        tot.update(r)
    # 峰值时段（格级在途最大者）
    pk_l = max(range(1, 13), key=lambda s: cells[(pid, s)]["intransit"])
    pk_d = max(range(13, 29), key=lambda s: cells[(pid, s)]["intransit"])
    PSTAT[pid] = dict(city=city, name=name, nstore=ns, lr=lr, dr=dr, inten=inten, ub=ub,
                     v_l=v_l, v_d=v_d, cap_l=cap_l, cap_d=cap_d,
                     gap_l=max(0, v_l - cap_l), gap_d=max(0, v_d - cap_d),
                     load_l=v_l / cap_l, load_d=v_d / cap_d,
                     load=max(v_l / cap_l, v_d / cap_d),
                     pk_l=pk_l, pk_d=pk_d, **tot)
for _s in PSTAT.values():
    for _k in ("create","valid","unassigned","assign_timeout","pickup_stuck","rider_overload","cross","cancel","urge","intransit"):
        _s.setdefault(_k, 0)

# 骑手在途@T_END（按骑手归属班次组统计活跃单）
RINTRANSIT = Counter()
for o in ORDERS:
    if o["status"] in ("已分配", "取餐中", "配送中") and o.get("rider"):
        RINTRANSIT[o["rider"]] += 1

# ---------- 全局计数与断言 ----------
CNT = Counter()
for o in ORDERS:
    for fl in ("unassigned", "assign_timeout", "pickup_stuck", "rider_overload", "cross"):
        CNT[fl] += o[fl]
    CNT["cancel"] += o["cancel"]
    CNT["urge"] += o["urging"]
N_ORD = len(ORDERS)
N_COV = sum(len(o["cov"]) for o in ORDERS)
N_RIDERS = len(RIDERS)
GAP_CELLS = [(pid, g, PSTAT[pid][f"pk_{'l' if g=='午高峰' else 'd'}"],
              PSTAT[pid][f"v_{'l' if g=='午高峰' else 'd'}"],
              PSTAT[pid][f"cap_{'l' if g=='午高峰' else 'd'}"],
              PSTAT[pid][f"gap_{'l' if g=='午高峰' else 'd'}"])
             for pid in PSTAT for g in ("午高峰", "晚高峰")
             if PSTAT[pid][f"gap_{'l' if g=='午高峰' else 'd'}"] > 0]
assert N_ORD == sum(PSTAT[p]["create"] for p in PSTAT)
assert N_COV == sum(c["intransit"] for c in cells.values())
assert all(o["cov"] for o in ORDERS)
for o in ORDERS:
    assert o["assign_t"] is not None and o["arrive_t"] is not None and o["eta_del"] is not None
print("orders=", N_ORD, "coverage_rows=", N_COV, "riders=", N_RIDERS, "gap_cells=", len(GAP_CELLS))
print("anomaly:", dict(CNT))
print("gap_cells:", GAP_CELLS)
print("per-partition:")
for pid in PSTAT:
    s = PSTAT[pid]
    print(f"  {pid} N={s['create']} U={s['unassigned']} T={s['assign_timeout']} S={s['pickup_stuck']} "
          f"O={s['rider_overload']} C={s['cross']} X={s['cancel']} D={s['urge']} "
          f"v=({s['v_l']},{s['v_d']}) cap=({s['cap_l']},{s['cap_d']}) gap=({s['gap_l']},{s['gap_d']}) "
          f"load={s['load']:.3f} pk=({s['pk_l']},{s['pk_d']})")

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM1, NUM2, PCT6, INT = '0.0', '0.00', '0.000000%', '#,##0'
DT_FMT = 'yyyy-mm-dd hh:mm'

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
def _crit_match(value,criteria):
    """COUNTIF/COUNTIFS 判据：支持 =x(默认) 与 >x/>=x/<x/<=x 前缀。"""
    if isinstance(criteria,str) and criteria[:2] in (">=","<="):
        op,thr=criteria[:2],criteria[2:]
    elif isinstance(criteria,str) and criteria[:1] in (">","<"):
        op,thr=criteria[:1],criteria[1:]
    else:
        return value == criteria
    try: t=float(thr)
    except Exception: return value == criteria
    v=float(value)
    return {">":v>t,">=":v>=t,"<":v<t,"<=":v<=t}[op]
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if _crit_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if _crit_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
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
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'NOT':lambda value:not value,
         'ROUND':xl_round,'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),
         'COUNTIF':xcountif,'COUNTIFS':xcountifs,'SUMIF':xsumif,'SUMIFS':xsumifs,
         'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),'INT':lambda v:int(float(v))}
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

# ================= attachments =================
# 附件01：监控任务书与口径规则
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 即时订单分配实时监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）即时配送网络"],
 ["监控范围","上海/杭州/南京3城12个即时配送分区，高峰时段15分钟粒度订单分配监控"],
 ["监控日","2026-12-06（周六）"],["监控时段","午高峰11:00-13:45（12个15分钟槽）+晚高峰17:00-20:45（16个15分钟槽），共28槽"],
 ["监控判定时点","2026-12-06 21:00（晚高峰结束后统一判定）"],
 ["监控对象","即时订单的创建、承诺送达、分配状态、骑手、取货门店、配送距离与履约结果"],
 ["异常识别","未分配、分配超时、取餐滞留、骑手过载、跨区派单五类"],
 ["输出","分区风险分级、溢出调度清单、升级建议（即时订单分配监控报告.xlsx）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,100])
sheet_table(wb,"异常识别口径",f"{ENTITY} · 五类异常识别口径",["异常类型","判定规则","阈值/参数","排除情形"],[
 ["未分配订单","分配状态=待分配（监控判定时点仍未产生骑手分配）","—","已取消订单不计入"],
 ["分配超时","待分配订单自创建至判定时点等待>30分钟；或已分配订单分配用时（分配时间-创建时间）>30分钟","分配时限=30分钟","—"],
 ["取餐滞留","分配状态=取餐中，且骑手到店后至判定时点滞留>15分钟未完成取餐","取餐滞留时限=15分钟","—"],
 ["骑手过载","订单的骑手当前单量>3（派单时点骑手并发已超平台上限），且订单未取消","骑手并发上限=3单","已取消订单不计入"],
 ["跨区派单","派单类型=跨区（骑手归属分区与订单分区不同），且订单未取消","—","已取消订单不计入"],
 ["取消订单","取消标记=1，按取消原因归类","—","取消订单不参与未分配/取餐滞留判定；过载与跨区另有排除"],
 ["客户催单","催单标记=1","—","仅作服务压力指标，不单独构成异常"],
 ["时段在途订单数","订单自创建时刻至签收/取消/判定时点21:00覆盖的15分钟时段数（含当期新创建与在途旧单）","15分钟粒度","—"]],
 [16,72,26,40])
sheet_table(wb,"时段与运力口径",f"{ENTITY} · 15分钟粒度与运力测算口径",["口径项","规则","说明"],[
 ["监控时段","午高峰11:00-13:45共12槽、晚高峰17:00-20:45共16槽","每槽15分钟，时段编码=槽起始时刻HH:MM"],
 ["时段组","时段序号1-12为午高峰、13-28为晚高峰","用于分区日/夜分段聚合"],
 ["时段在途订单数","覆盖该时段的订单数（在途覆盖快照逐槽计数）","衡量时段履约占用压力"],
 ["时段运力上限","在班骑手数×单骑手并发容量3","在班骑手数按分区×时段组班次台账计"],
 ["时段负载率","时段在途订单数÷时段运力上限",">1表示该时段运力不足"],
 ["时段运力缺口","MAX(0,时段在途订单数-时段运力上限)","单位：订单数，峰值口径取分区×时段组最大值"],
 ["峰值负载率","分区午/晚高峰各自峰值在途÷对应时段运力上限，取两者较大值","—"],
 ["骑手在途订单数","监控判定时点状态为已分配/取餐中/配送中的订单数（按骑手归属统计）","骑手负载核验用"],
 ["骑手负载率","骑手在途订单数÷并发容量3",">1即过载骑手"],
 ["金额/数量精度","计数为整数；负载率、缺口占比保留6位小数","比率口径统一"]],
 [18,60,72])
sheet_table(wb,"风险分级与升级规则",f"{ENTITY} · 分区风险分级与升级规则",["项目","阈值/规则","判定说明"],[
 ["红色分区","峰值负载率>1.30；或峰值运力缺口≥4单；或取餐滞留≥4单；或未分配≥3单","需立即跨区增援与管理升级"],
 ["橙色分区","峰值负载率>1.15；或峰值运力缺口≥2单；或未分配≥2单；或分配超时≥10单；或跨区派单≥12单","需执行溢出调度并跟踪复核"],
 ["黄色分区","峰值负载率>1.00；或异常合计（未分配+分配超时+取餐滞留+骑手过载+跨区）≥15单；或催单≥10单","加强监控，机动运力待命"],
 ["绿色分区","不满足红/橙/黄任一条件","常规监控"],
 ["溢出调度","分区×时段组峰值运力缺口>0的时段，按缺口订单数生成跨区调度指令","承接分区取邻接分区中峰值在途最低者"],
 ["升级建议","按风险等级输出：红→城市配送经理30分钟复核；橙→调度组长45分钟复核；黄→片区调度员滚动复核；绿→常规监控","责任岗位与时限一一对应"],
 ["统计闭合","订单总数=有效+取消；时段在途合计=各订单覆盖时段数合计；分区合计=全区合计","所有勾稽差必须为0"]],
 [20,80,60])
wb.save(os.path.join(ATT,"附件01_监控任务书与口径规则.xlsx"))

# 附件02：分区门店与时段台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
p_rows = [[p[0],p[1],p[2],p[3],p[4],p[5],p[6],p[7],"、".join(ADJ[p[0]])] for p in PARTS]
sheet_table(wb,"分区台账",f"{ENTITY} · 12个即时配送分区台账",
 ["分区ID","城市","分区名称","门店数","午班骑手数","晚班骑手数","订单强度基准(单/时段)","未分配偏置系数","邻接承接分区"],
 p_rows,[12,10,18,10,12,12,20,16,40],{7:NUM1,8:NUM1},
 ["订单强度基准为设计期望单量/时段，实际订单数由台账实计；未分配偏置系数影响待分配订单生成概率。"])
s_rows = [[s["sid"],s["pid"],s["city"],s["name"]] for s in STORES]
sheet_table(wb,"门店清单",f"{ENTITY} · 取货门店清单",["门店ID","所属分区","城市","门店名称"],s_rows,[12,12,10,30])
t_rows = [[i+1,SLOT_LABEL[i],SLOT_GROUP[i],SLOTS[i],SLOTS[i]+timedelta(minutes=15)] for i in range(28)]
sheet_table(wb,"监控时段表",f"{ENTITY} · 15分钟粒度监控时段表",["时段序号","时段编码","时段组","时段起","时段止"],
 t_rows,[10,12,10,18,18],{4:DT_FMT,5:DT_FMT},["时段编码=槽起始时刻HH:MM；序号1-12午高峰、13-28晚高峰。"])
a_rows = [[p[0],adj] for p in PARTS for adj in ADJ[p[0]]]
sheet_table(wb,"邻接承接关系",f"{ENTITY} · 分区邻接承接关系",["分区ID","可承接邻接分区"],a_rows,[12,60],None,
 ["溢出调度时优先从邻接分区中选择峰值在途最低者承接。"])
wb.save(os.path.join(ATT,"附件02_分区门店与时段台账.xlsx"))

# 附件03：即时订单分配台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
o_rows = []
for o in ORDERS:
    o_rows.append([f"MO-{MON.strftime('%Y%m%d')}-{o['oid']:04d}",o["pid"],o["city"],o["slot"],o["group"],
                   SLOT_LABEL[o["slot"]-1],o["store"],o["cat"],o["status"],o["dispatch"],
                   o["rider"] or "—",o["rider_load"],o["dist"],o["ct"],o["promised"],
                   o["assign_t"],o["eta_store"],o["arrive_t"],o["pickup_t"],o["eta_del"],
                   o["sign_t"],o["cancel_reason"],o["cancel_t"],o["urging"]])
o_hdr = ["订单ID","分区ID","城市","时段序号","时段组","时段编码","取货门店","商品品类","分配状态","派单类型",
         "骑手ID","骑手当前单量","配送距离km","创建时间","承诺送达时间","分配时间","预计到店时间",
         "到店时间","取餐完成时间","预计送达时间","签收时间","取消原因","取消时间","催单标记"]
o_fmts = {6:"@",14:DT_FMT,15:DT_FMT,16:DT_FMT,17:DT_FMT,18:DT_FMT,19:DT_FMT,20:DT_FMT,21:DT_FMT,22:DT_FMT,23:DT_FMT,
          12:INT,13:NUM2,24:INT}
sheet_table(wb,"订单分配明细",f"{ENTITY} · 即时订单分配监控台账（{MON.isoformat()} 高峰时段）",
 o_hdr,o_rows,[16,10,8,9,9,10,11,12,10,9,13,11,10,15,15,15,15,15,15,15,15,10,15,8],o_fmts,
 ["骑手ID为'—'表示未分配；取消原因为空表示未取消；催单标记1=客户催单；时间精确到分钟。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 订单台账字段口径",["字段","口径","说明"],[
 ["分配状态","待分配/已分配/取餐中/配送中/已送达/已取消","监控判定时点21:00的状态快照"],
 ["派单类型","本区/跨区/—","骑手归属分区与订单分区一致为本区，不一致为跨区；未分配记—"],
 ["骑手当前单量","骑手ID对应骑手的并发在途单量快照",">3为过载风险（平台并发上限3单）"],
 ["分配时间","实际分配时刻；未分配订单记为创建时间","用于计算分配用时"],
 ["预计到店/到店时间","预计到店为计划时刻；到店为实际到店时刻","未实际到店订单按预计到店时刻填充，到店与否以分配状态判定"],
 ["取餐完成/签收/取消时间","对应节点实际时刻，未发生则为空","—"],
 ["取消标记","台账以取消原因是否非空判定","取消订单不参与未分配/取餐滞留判定"],
 ["履约结束时间","签收/取消/判定时点三者最早有效值","用于时段在途覆盖计算（交付物侧）"]],
 [18,44,72])
wb.save(os.path.join(ATT,"附件03_即时订单分配台账.xlsx"))

# 附件04：骑手运力台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
r_rows = [[r["rid"],r["pid"],r["city"],r["group"],r["bike"],r["cap"],
           f"{r['pid']} {r['group']} 在班骑手"] for r in RIDERS]
sheet_table(wb,"骑手班次明细",f"{ENTITY} · 骑手班次与运力台账",
 ["骑手ID","所属分区","城市","覆盖时段组","车型","并发容量(单)","备注"],r_rows,
 [14,10,8,10,14,14,40],{6:INT},
 ["每名骑手仅覆盖一个高峰段（午高峰或晚高峰）；并发容量=同时在途订单上限3单。"])
sheet_table(wb,"运力口径",f"{ENTITY} · 骑手运力口径",["口径项","规则","说明"],[
 ["在班骑手数","分区×时段组内骑手ID去重计数","午/晚高峰分别统计"],
 ["时段运力上限","在班骑手数×并发容量3","单位：并发订单数"],
 ["骑手在途订单数","判定时点状态为已分配/取餐中/配送中的订单数","按骑手归属班次组统计"],
 ["骑手负载率","在途订单数÷并发容量3",">1为过载骑手"],
 ["跨区骑手","派单类型=跨区的订单由邻接分区骑手承接","骑手归属以台账为准"]],
 [18,52,72])
wb.save(os.path.join(ATT,"附件04_骑手运力台账.xlsx"))

# 附件05：风险分级与升级规则矩阵
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"风险分级矩阵",f"{ENTITY} · 分区风险分级触发矩阵",["风险等级","触发条件（满足其一，按红>橙>黄>绿判定）","处置动作"],[
 ["红色分区","峰值负载率>1.30；或峰值运力缺口≥4单；或取餐滞留≥4单；或未分配≥3单","立即跨区增援，城市配送经理介入，30分钟内复核"],
 ["橙色分区","峰值负载率>1.15；或峰值运力缺口≥2单；或未分配≥2单；或分配超时≥10单；或跨区派单≥12单","执行溢出调度清单，调度组长跟踪，45分钟内复核"],
 ["黄色分区","峰值负载率>1.00；或异常合计≥15单；或催单≥10单","加强监控频次，机动骑手待命"],
 ["绿色分区","不满足红/橙/黄任一条件","常规监控"]],
 [12,90,56])
sheet_table(wb,"溢出调度规则",f"{ENTITY} · 溢出调度规则",["规则项","规则","说明"],[
 ["触发条件","分区×时段组峰值运力缺口>0","缺口=峰值时段在途-时段运力上限"],
 ["溢出订单数","该时段组运力缺口订单数","按缺口量安排跨区承接"],
 ["承接分区","邻接分区中峰值在途订单数最低者","邻接关系见附件02"],
 ["调度动作","将溢出订单改派承接分区骑手，保留原门店取货","跨区派单计入跨区指标"],
 ["优先级","峰值缺口≥5为P0、≥3为P1、≥1为P2","P0立即执行"]],
 [14,60,72])
sheet_table(wb,"升级建议规则",f"{ENTITY} · 升级建议输出规则",["风险等级","升级动作","责任岗位","时限"],[
 ["红色分区","启动城市级运力应急：跨区增援+延迟承诺预警+门店出餐加速","城市配送经理","30分钟内复核并通报"],
 ["橙色分区","执行溢出调度清单，跟踪承接分区负载变化","调度组长","45分钟内复核"],
 ["黄色分区","提升该分区监控频次至每15分钟滚动复核，机动骑手待命","片区调度员","下个高峰时段复核"],
 ["绿色分区","常规监控，无升级动作","调度监控专员","常规"]],
 [12,72,20,30])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["订单覆盖","订单总数=有效订单数+取消订单数","差异=0"],
 ["时段在途","各订单覆盖时段数合计=时段在途订单数合计","差异=0"],
 ["分区聚合","12分区各指标合计=全区合计","差异=0"],
 ["异常计数","五类异常标记合计与逐单复核一致","差异=0"],
 ["缺口格数","峰值运力缺口>0的分区×时段组数=溢出调度清单行数","一致"],
 ["风险分布","红/橙/黄/绿分区数合计=12","差异=0"],
 ["勾稽","所有分项合计=合计，差异=0","金额/计数勾稽差=0"]],
 [16,52,60])
wb.save(os.path.join(ATT,"附件05_风险分级与升级规则矩阵.xlsx"))
print("attachments saved")

# ---------- 分区风险分级（规则见附件01/05） ----------
def risk_grade(s):
    K = s["load"]; L = max(s["gap_l"], s["gap_d"])
    U, Tm, S, O, C = s["unassigned"], s["assign_timeout"], s["pickup_stuck"], s["rider_overload"], s["cross"]
    exc = U + Tm + S + O + C
    if K > 1.30 or L >= 5 or U >= 5 or (S >= 4 and K > 1.15): return "红色分区"
    if K > 1.15 or L >= 2 or Tm >= 10 or S >= 3 or C >= 10: return "橙色分区"
    if exc >= 15 or s["urge"] >= 10: return "黄色分区"
    return "绿色分区"

RISK_G, RISK_META = {}, {}
for pid in PSTAT:
    s = PSTAT[pid]; g = risk_grade(s); RISK_G[pid] = g
    K, L = s["load"], max(s["gap_l"], s["gap_d"])
    U, Tm, S, O, C = s["unassigned"], s["assign_timeout"], s["pickup_stuck"], s["rider_overload"], s["cross"]
    exc = U + Tm + S + O + C
    if g == "红色分区":
        sug = (f"启动城市级运力应急：{pid}峰值负载率{K:.2f}、峰值运力缺口{L}单、未分配{U}单，"
               f"执行跨区增援与门店出餐加速，30分钟内复核")
        owner, ddl = "城市配送经理", "30分钟内复核并通报"
    elif g == "橙色分区":
        sug = (f"执行溢出调度：{pid}峰值负载率{K:.2f}、峰值运力缺口{L}单、分配超时{Tm}单，"
               f"跨区派单至邻接低载分区并跟踪承接负载")
        owner, ddl = "调度组长", "45分钟内复核"
    elif g == "黄色分区":
        sug = (f"{pid}异常合计{exc}单、催单{s['urge']}单，提升该分区监控频次至每15分钟滚动复核，机动骑手待命")
        owner, ddl = "片区调度员", "下个高峰时段复核"
    else:
        sug = f"{pid}各项监控指标正常，保持常规监控频次"
        owner, ddl = "调度监控专员", "常规"
    RISK_META[pid] = (sug, owner, ddl)

# 溢出调度清单计划：承接分区=邻接中同时段峰值在途最低者
GAP_PLAN = []
for pid, gname, pks, v, cap, gap in GAP_CELLS:
    key = "v_l" if gname == "午高峰" else "v_d"
    cands = ADJ[pid]
    take = min(cands, key=lambda a: (PSTAT[a][key], a))
    GAP_PLAN.append(dict(pid=pid, group=gname, pk=pks, v=v, cap=cap, gap=gap, take=take))

CNT_G = Counter(RISK_G.values())
print("risk:", dict(CNT_G), "gap_plan:", [(g['pid'],g['group'],g['gap'],g['take']) for g in GAP_PLAN])

# ================= deliverable =================
# 监控说明快照行位（公式唯一事实源）
SN_PART0, SN_PART_N = 7, 12                     # 分区快照数据行
SN_STORE0 = 22                                  # 门店快照数据起始（表头21）
SN_SLOT0 = SN_STORE0 + len(STORES) + 2          # 时段快照数据起始
SN_ORD0 = SN_SLOT0 + 28 + 2                     # 订单快照数据起始
SN_COV0 = SN_ORD0 + N_ORD + 2                   # 在途覆盖快照数据起始
SN_RID0 = SN_COV0 + N_COV + 2                   # 骑手班次快照数据起始
PJ0, PJN = 4, 4 + N_ORD - 1                     # 订单分配判定数据行
MX0 = 4                                         # 矩阵数据起始行（每分区28行连续）
RD0 = 4                                         # 骑手核验数据起始
RK0 = 4                                         # 风险分级数据起始
OF0 = 4                                         # 溢出清单数据起始
SU0 = 4                                         # 升级建议数据起始
PJ_A, PJ_B, PJ_C = f"'订单分配判定'!$A${PJ0}:$A${PJN}", f"'订单分配判定'!$B${PJ0}:$B${PJN}", f"'订单分配判定'!$C${PJ0}:$C${PJN}"
PJ_D, PJ_E, PJ_F, PJ_G, PJ_H, PJ_I = (f"'订单分配判定'!${c}${PJ0}:${c}${PJN}" for c in "DEFGHI")
PJ_J, PJ_K, PJ_L = (f"'订单分配判定'!${c}${PJ0}:${c}${PJN}" for c in "JKL")
PJ_P, PJ_Q, PJ_R, PJ_S, PJ_T = (f"'订单分配判定'!${c}${PJ0}:${c}${PJN}" for c in "PQRST")
# 监控说明订单快照列（与附件03同序+履约结束）
SN_ORD = {c: f"'监控说明'!${c}${SN_ORD0}:${c}${SN_ORD0 + N_ORD - 1}" for c in "ABCDEFGHIJKLMNOPQRSTUVWX"}
COV_PID = f"'监控说明'!$C${SN_COV0}:$C${SN_COV0 + N_COV - 1}"
COV_SLOT = f"'监控说明'!$D${SN_COV0}:$D${SN_COV0 + N_COV - 1}"
RID_PID = f"'监控说明'!$B${SN_RID0}:$B${SN_RID0 + N_RIDERS - 1}"
RID_GRP = f"'监控说明'!$D${SN_RID0}:$D${SN_RID0 + N_RIDERS - 1}"
RID_CAP = f"'监控说明'!$F${SN_RID0}:$F${SN_RID0 + N_RIDERS - 1}"
MX = "'分区×时段监控矩阵'"
OV = "'监控结论总览'"

MX_MAXLOAD = max(c["intransit"]/(PSTAT[p]["cap_l"] if s<=12 else PSTAT[p]["cap_d"]) for (p,s),c in cells.items())
TOT_GAPCELL = sum(max(0,c["intransit"]-(PSTAT[p]["cap_l"] if s<=12 else PSTAT[p]["cap_d"])) for (p,s),c in cells.items())
GAP_SLOT_COUNT = sum(1 for (p,s),c in cells.items() if c["intransit"] > (PSTAT[p]["cap_l"] if s<=12 else PSTAT[p]["cap_d"]))
TOT_CAP = sum(12*PSTAT[p]["cap_l"]+16*PSTAT[p]["cap_d"] for p in PSTAT)

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "监控结论总览"
ws.cell(1,1,f"{ENTITY} · 即时订单分配实时监控报告（{MON.isoformat()} 高峰时段）").font = TF
ws.merge_cells("A1:C1")
params = [
 (3,"监控判定时点",T_END,DT_FMT),(4,"分配时限(分钟)",ASSIGN_LIMIT,INT),(5,"取餐滞留时限(分钟)",PICKUP_LIMIT,INT),
 (6,"骑手并发容量(单)",LOAD_CAP,INT),(7,"红-峰值负载率",1.30,'0.00'),(8,"红-峰值缺口(单)",5,INT),
 (9,"红-未分配(单)",5,INT),(10,"红-取餐滞留(单)",4,INT),(11,"橙-峰值负载率",1.15,'0.00'),
 (12,"橙-峰值缺口(单)",2,INT),(13,"橙-分配超时(单)",10,INT),
 (14,"橙-取餐滞留(单)",3,INT),(15,"橙-跨区派单(单)",10,INT),
 (16,"黄-异常合计(单)",15,INT),(17,"黄-催单(单)",10,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,20,j,h,bold=True,fill=HDR)
RK = "'分区风险分级'"; OF = "'溢出调度清单'"; RD = "'骑手负载核验'"; SN = "'监控说明'"
overview = [
 ["监控分区数",("=COUNTA('分区风险分级'!A4:A15)",12),"12个分区全覆盖"],
 ["监控时段槽数",(f"=COUNTA({SN}!$B${SN_SLOT0}:$B${SN_SLOT0+27})",28),"15分钟粒度×28槽"],
 ["订单总数",(f"=COUNTA({PJ_A})",N_ORD),"含取消订单"],
 ["有效订单数",(f"=COUNTIFS({PJ_H},0)",N_ORD-CNT["cancel"]),"未取消"],
 ["取消订单数",(f"=COUNTIFS({PJ_H},1)",CNT["cancel"]),"按取消原因归类"],
 ["未分配订单数",(f"=COUNTIF({PJ_P},1)",CNT["unassigned"]),"状态=待分配"],
 ["分配超时订单数",(f"=COUNTIF({PJ_Q},1)",CNT["assign_timeout"]),"等待/用时>30分钟"],
 ["取餐滞留订单数",(f"=COUNTIF({PJ_R},1)",CNT["pickup_stuck"]),"取餐中且滞留>15分钟"],
 ["骑手过载关联单数",(f"=COUNTIF({PJ_S},1)",CNT["rider_overload"]),"骑手当前单量>3且未取消"],
 ["跨区派单订单数",(f"=COUNTIF({PJ_T},1)",CNT["cross"]),"派单类型=跨区且未取消"],
 ["客户催单订单数",(f"=COUNTIF({PJ_I},1)",CNT["urge"]),"催单标记=1"],
 ["时段在途订单合计",(f"=SUM({MX}!I4:I339)",N_COV),"各订单覆盖时段数合计"],
 ["峰值时段在途订单数",(f"=MAX({MX}!I4:I339)",max(c["intransit"] for c in cells.values())),"单格最大值"],
 ["时段运力缺口格数",(f'=COUNTIF({MX}!S4:S339,">0")',GAP_SLOT_COUNT),"在途>上限的15分钟槽数"],
 ["时段运力缺口合计",(f"=SUM({MX}!S4:S339)",TOT_GAPCELL),"时段级缺口求和"],
 ["红色分区数",(f'=COUNTIF({RK}!V4:V15,"红色分区")',sum(1 for p in PSTAT if RISK_G[p]=="红色分区")),"风险分级"],
 ["橙色分区数",(f'=COUNTIF({RK}!V4:V15,"橙色分区")',sum(1 for p in PSTAT if RISK_G[p]=="橙色分区")),"风险分级"],
 ["黄色分区数",(f'=COUNTIF({RK}!V4:V15,"黄色分区")',sum(1 for p in PSTAT if RISK_G[p]=="黄色分区")),"风险分级"],
 ["绿色分区数",(f'=COUNTIF({RK}!V4:V15,"绿色分区")',sum(1 for p in PSTAT if RISK_G[p]=="绿色分区")),"风险分级"],
 ["风险分布合计",("=SUM(B36:B39)",12),"四色互斥合计"],
 ["溢出调度清单行数",(f"=COUNTA({OF}!A4:A{3+len(GAP_CELLS)})",len(GAP_CELLS)),"分区×时段组缺口指令"],
 ["骑手总数",(f"=COUNTA({RD}!A4:A{3+N_RIDERS})",N_RIDERS),"午/晚班次合计"],
 ["过载骑手数",(f"=COUNTIF({RD}!H4:H{3+N_RIDERS},1)",sum(1 for r in RIDERS if RINTRANSIT[r["rid"]]>r["cap"])),"在途>并发容量"],
 ["骑手在途峰值",(f"=MAX({RD}!F4:F{3+N_RIDERS})",max(RINTRANSIT.values())),"单骑手在途最大"],
]
for i,row in enumerate(overview,21):
    for j,v in enumerate(row,1):
        put(ws,i,j,v,fmt=INT if j==2 and isinstance(v[1],int) else None)
autowidth(ws,[24,18,56]); wrap_all(ws,1)

# ---------- 分区×时段监控矩阵 ----------
ws = wb.create_sheet("分区×时段监控矩阵")
mh = ["分区ID","城市","时段编码","时段组","时段起","时段止","创建订单数","有效订单数","时段在途订单数",
      "未分配数","分配超时数","取餐滞留数","过载关联单数","跨区派单数","取消数","催单数",
      "时段运力上限","时段负载率","时段运力缺口","异常合计"]
ws.cell(1,1,f"{ENTITY} · 分区×15分钟时段监控矩阵（{MON.isoformat()}）").font = TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 32
r = MX0
for pi,(pid,city,name,ns,lr,dr,inten,ub) in enumerate(PARTS):
    for si in range(1,29):
        cap = PSTAT[pid]["cap_l"] if si <= 12 else PSTAT[pid]["cap_d"]
        vals = [pid, city, SLOT_LABEL[si-1], SLOT_GROUP[si-1], SLOTS[si-1], SLOTS[si-1]+timedelta(minutes=15),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r})",cells[(pid,si)]["create"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_H},0)",cells[(pid,si)]["valid"]),
          (f"=COUNTIFS({COV_PID},$A{r},{COV_SLOT},$C{r})",cells[(pid,si)]["intransit"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_P},1)",cells[(pid,si)]["unassigned"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_Q},1)",cells[(pid,si)]["assign_timeout"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_R},1)",cells[(pid,si)]["pickup_stuck"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_S},1)",cells[(pid,si)]["rider_overload"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_T},1)",cells[(pid,si)]["cross"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_H},1)",cells[(pid,si)]["cancel"]),
          (f"=COUNTIFS({PJ_B},$A{r},{PJ_C},$C{r},{PJ_I},1)",cells[(pid,si)]["urge"]),
          (f"=SUMIFS({RID_CAP},{RID_PID},$A{r},{RID_GRP},$D{r})",cap),
          (f"=IF(Q{r}=0,0,I{r}/MAX(Q{r},1))",cells[(pid,si)]["intransit"]/cap if cap else 0),
          (f"=MAX(0,I{r}-Q{r})",max(0,cells[(pid,si)]["intransit"]-cap)),
          (f"=J{r}+K{r}+L{r}+M{r}+N{r}",cells[(pid,si)]["unassigned"]+cells[(pid,si)]["assign_timeout"]+cells[(pid,si)]["pickup_stuck"]+cells[(pid,si)]["rider_overload"]+cells[(pid,si)]["cross"]),
        ]
        fmts = {5:DT_FMT,6:DT_FMT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:PCT6,19:INT,20:INT}
        for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
        r += 1
put(ws,r,1,"合计",bold=True)
for col,fml,ev,fmt in [(7,"=SUM(G4:G339)",N_ORD,INT),(8,"=SUM(H4:H339)",N_ORD-CNT["cancel"],INT),
    (9,"=SUM(I4:I339)",N_COV,INT),(10,"=SUM(J4:J339)",CNT["unassigned"],INT),
    (11,"=SUM(K4:K339)",CNT["assign_timeout"],INT),(12,"=SUM(L4:L339)",CNT["pickup_stuck"],INT),
    (13,"=SUM(M4:M339)",CNT["rider_overload"],INT),(14,"=SUM(N4:N339)",CNT["cross"],INT),
    (15,"=SUM(O4:O339)",CNT["cancel"],INT),(16,"=SUM(P4:P339)",CNT["urge"],INT),
    (17,"=SUM(Q4:Q339)",TOT_CAP,INT),
    (18,"=MAX(R4:R339)",MX_MAXLOAD,PCT6),
    (19,"=SUM(S4:S339)",TOT_GAPCELL,INT),
    (20,"=SUM(T4:T339)",sum(c["unassigned"]+c["assign_timeout"]+c["pickup_stuck"]+c["rider_overload"]+c["cross"] for c in cells.values()),INT)]:
    put(ws,r,col,(fml,ev),fmt=fmt,bold=True)
autowidth(ws,[10,8,10,9,16,16,10,10,12,10,11,11,11,11,9,9,11,11,11,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 订单分配判定 ----------
ws = wb.create_sheet("订单分配判定")
dh = ["订单ID","分区ID","时段编码","分配状态","骑手ID","骑手当前单量","派单类型","取消标记","催单标记",
      "创建时间","分配时间","到店时间","创建至今分钟","分配用时分钟","到店滞留分钟",
      "未分配标记","分配超时标记","取餐滞留标记","骑手过载标记","跨区派单标记"]
ws.cell(1,1,f"{ENTITY} · 订单分配异常判定（{N_ORD}单逐单判定）").font = TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 30
TEND = f"{OV}!$B$3"
for i,o in enumerate(ORDERS):
    r = PJ0 + i
    end_t = o["sign_t"] or o["cancel_t"] or T_END
    lit = [f"MO-{MON.strftime('%Y%m%d')}-{o['oid']:04d}", o["pid"], SLOT_LABEL[o["slot"]-1], o["status"],
           o["rider"] or "—", o["rider_load"], o["dispatch"], o["cancel"], o["urging"],
           o["ct"], o["assign_t"], o["arrive_t"]]
    fm = [
      (f"=({TEND}-J{r})*1440",(T_END-o["ct"]).total_seconds()/60),
      (f"=(K{r}-J{r})*1440",(o["assign_t"]-o["ct"]).total_seconds()/60),
      (f"=({TEND}-L{r})*1440",(T_END-o["arrive_t"]).total_seconds()/60),
      (f'=IF(D{r}="待分配",1,0)',o["unassigned"]),
      (f'=IF(D{r}="待分配",IF(M{r}>{OV}!$B$4,1,0),IF(N{r}>{OV}!$B$4,1,0))',o["assign_timeout"]),
      (f'=IF(AND(D{r}="取餐中",O{r}>{OV}!$B$5),1,0)',o["pickup_stuck"]),
      (f'=IF(AND(H{r}=0,F{r}>{OV}!$B$6),1,0)',o["rider_overload"]),
      (f'=IF(AND(H{r}=0,G{r}="跨区"),1,0)',o["cross"]),
    ]
    fmts = {10:DT_FMT,11:DT_FMT,12:DT_FMT,13:'0.0',14:'0.0',15:'0.0'}
    for j,v in enumerate(lit,1): put(ws,r,j,v,fmt=fmts.get(j))
    for j,(fml,ev) in enumerate(fm,1): put(ws,r,12+j,(fml,ev),fmt=fmts.get(13+j))
put(ws,PJN+2,1,"判定口径：未分配=状态待分配；分配超时=待分配等待>30min或分配用时>30min；取餐滞留=取餐中且到店滞留>15min；骑手过载=骑手当前单量>3且未取消；跨区派单=派单类型跨区且未取消。",)
ws.merge_cells(start_row=PJN+2,start_column=1,end_row=PJN+2,end_column=20)
autowidth(ws,[16,10,10,10,13,11,9,9,9,15,15,15,11,11,11,10,11,11,11,11]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 骑手负载核验 ----------
ws = wb.create_sheet("骑手负载核验")
eh = ["骑手ID","所属分区","时段组","车型","并发容量","在途订单数","负载率","过载标记"]
ws.cell(1,1,f"{ENTITY} · 骑手负载与运力核验（判定时点在途口径）").font = TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
r = RD0
for rd in RIDERS:
    rid = rd["rid"]
    vals = [rid, rd["pid"], rd["group"], rd["bike"], rd["cap"],
      (f'=COUNTIFS({PJ_E},A{r},{PJ_D},"已分配")+COUNTIFS({PJ_E},A{r},{PJ_D},"取餐中")+COUNTIFS({PJ_E},A{r},{PJ_D},"配送中")',RINTRANSIT[rid]),
      (f"=IF(E{r}=0,0,F{r}/MAX(E{r},1))",RINTRANSIT[rid]/rd["cap"]),
      (f"=IF(F{r}>E{r},1,0)",1 if RINTRANSIT[rid] > rd["cap"] else 0)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (5,) else PCT6 if j==7 else (INT if j==6 else None))
    r += 1
put(ws,r+1,1,"在途订单数=判定时点状态为已分配/取餐中/配送中的订单数（按骑手归属班次组统计）；午高峰骑手判定时点已下班，在途计数自然为0。",)
ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=8)
autowidth(ws,[14,10,10,14,12,11,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 分区风险分级 ----------
ws = wb.create_sheet("分区风险分级")
qh = ["分区ID","城市","订单总数","有效订单数","午峰值在途","晚峰值在途","峰值在途订单数","午运力上限","晚运力上限",
      "午峰值负载率","晚峰值负载率","峰值负载率","峰值运力缺口","未分配数","分配超时数","取餐滞留数","过载关联单数","跨区派单数",
      "取消数","催单数","异常合计","风险等级","溢出订单数","峰值时段组","升级建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 12分区风险分级与升级建议").font = TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 34
B = "'监控结论总览'!$B$"
for i,(pid,city,name,ns,lr,dr,inten,ub) in enumerate(PARTS):
    r = RK0 + i; s = PSTAT[pid]; b0 = MX0 + i*28
    lu, ld = b0+11, b0+27           # 午块末行/晚块末行
    lr0, dr0 = b0, b0+12            # 午块首行/晚块首行
    sug, owner, ddl = RISK_META[pid]
    vals = [pid, city,
      (f"=COUNTIFS({PJ_B},$A{r})",s["create"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_H},0)",s["valid"]),
      (f"=MAX({MX}!I{lr0}:I{lu})",s["v_l"]),
      (f"=MAX({MX}!I{dr0}:I{ld})",s["v_d"]),
      (f"=MAX(E{r},F{r})",max(s["v_l"],s["v_d"])),
      (f"=SUMIFS({RID_CAP},{RID_PID},$A{r},{RID_GRP},\"午高峰\")",s["cap_l"]),
      (f"=SUMIFS({RID_CAP},{RID_PID},$A{r},{RID_GRP},\"晚高峰\")",s["cap_d"]),
      (f"=IF(H{r}=0,0,E{r}/MAX(H{r},1))",s["v_l"]/s["cap_l"]),
      (f"=IF(I{r}=0,0,F{r}/MAX(I{r},1))",s["v_d"]/s["cap_d"]),
      (f"=MAX(J{r},K{r})",s["load"]),
      (f"=MAX(0,E{r}-H{r},F{r}-I{r})",max(s["gap_l"],s["gap_d"])),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_P},1)",s["unassigned"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_Q},1)",s["assign_timeout"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_R},1)",s["pickup_stuck"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_S},1)",s["rider_overload"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_T},1)",s["cross"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_H},1)",s["cancel"]),
      (f"=COUNTIFS({PJ_B},$A{r},{PJ_I},1)",s["urge"]),
      (f"=N{r}+O{r}+P{r}+Q{r}+R{r}",s["unassigned"]+s["assign_timeout"]+s["pickup_stuck"]+s["rider_overload"]+s["cross"]),
      (f'=IF(OR(L{r}>{B}7,M{r}>={B}8,N{r}>={B}9,AND(P{r}>={B}10,L{r}>{B}11)),"红色分区",'
       f'IF(OR(L{r}>{B}11,M{r}>={B}12,O{r}>={B}13,P{r}>={B}14,R{r}>={B}15),"橙色分区",'
       f'IF(OR(U{r}>={B}16,T{r}>={B}17),"黄色分区","绿色分区")))',s["load"] if False else RISK_G[pid]),
      (f"=MAX(0,E{r}-H{r})+MAX(0,F{r}-I{r})",s["gap_l"]+s["gap_d"]),
      (f'=IF(F{r}>E{r},"晚高峰","午高峰")',"晚高峰" if s["v_d"]>s["v_l"] else "午高峰"),
      sug, owner, ddl]
    fmts = {3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:PCT6,11:PCT6,12:PCT6,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,22:INT}
    for j,v in enumerate(vals,1):
        put(ws,r,j,v,fmt=fmts.get(j))
put(ws,18,1,"风险分级规则：红=峰值负载率>1.30或峰值缺口≥5或未分配≥5或(取餐滞留≥4且负载率>1.15)；橙=负载率>1.15或缺口≥2或分配超时≥10或取餐滞留≥3或跨区≥10；黄=异常合计≥15或催单≥10；其余绿色。阈值见'监控结论总览'。",)
ws.merge_cells("A18:AA18")
autowidth(ws,[10,8,9,9,10,10,11,10,10,10,10,10,10,9,10,10,10,10,8,8,9,10,9,10,60,14,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 溢出调度清单 ----------
ws = wb.create_sheet("溢出调度清单")
oh = ["分区ID","城市","时段组","峰值时段","峰值时段在途","时段运力上限","运力缺口(单)","建议溢出订单数","承接分区","承接分区峰值在途","调度动作","优先级"]
ws.cell(1,1,f"{ENTITY} · 溢出调度清单（峰值运力缺口>0的分区×时段组）").font = TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(oh))
for j,h in enumerate(oh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 30
for k,g in enumerate(GAP_PLAN):
    r = OF0 + k; pid = g["pid"]
    # 矩阵行：分区块内对应时段
    pi = [p[0] for p in PARTS].index(pid); si = g["pk"]
    mrow = MX0 + pi*28 + (si-1)
    vals = [pid, PSTAT[pid]["city"], g["group"], SLOT_LABEL[g["pk"]-1],
      (f"={MX}!I{mrow}",g["v"]),(f"={MX}!Q{mrow}",g["cap"]),(f"={MX}!S{mrow}",g["gap"]),
      (f"=G{r}",g["gap"]),g["take"],
      (f"=VLOOKUP(I{r},'分区风险分级'!$A$4:$AA$15,7,FALSE)",max(PSTAT[g["take"]]["v_l"],PSTAT[g["take"]]["v_d"])),
      "将溢出订单改派承接分区骑手，保留原门店取货，系统标记跨区派单",
      (f'=IF(G{r}>=5,"P0",IF(G{r}>=3,"P1","P2"))',"P0" if g["gap"]>=5 else ("P1" if g["gap"]>=3 else "P2"))]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (5,6,7,8,10) else None)
put(ws,OF0+len(GAP_PLAN)+1,1,"承接分区=邻接分区中同时段组峰值在途最低者；溢出订单数=该时段组运力缺口；优先级P0缺口≥5、P1≥3、P2≥1。",)
ws.merge_cells(start_row=OF0+len(GAP_PLAN)+1,start_column=1,end_row=OF0+len(GAP_PLAN)+1,end_column=12)
autowidth(ws,[10,8,9,10,12,12,11,13,10,13,52,9]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 升级建议清单 ----------
ws = wb.create_sheet("升级建议清单")
sh = ["分区ID","风险等级","峰值负载率","峰值运力缺口","异常合计","升级建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 分区升级建议清单").font = TF
ws.merge_cells("A1:H1")
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 30
for i,(pid,city,name,ns,lr,dr,inten,ub) in enumerate(PARTS):
    r = SU0 + i; sr = RK0 + i
    vals = [pid,(f"={RK}!V{sr}",RISK_G[pid]),(f"={RK}!L{sr}",PSTAT[pid]["load"]),
            (f"={RK}!M{sr}",max(PSTAT[pid]["gap_l"],PSTAT[pid]["gap_d"])),
            (f"={RK}!U{sr}",PSTAT[pid]["unassigned"]+PSTAT[pid]["assign_timeout"]+PSTAT[pid]["pickup_stuck"]+PSTAT[pid]["rider_overload"]+PSTAT[pid]["cross"]),
            (f"={RK}!Y{sr}",RISK_META[pid][0]),(f"={RK}!Z{sr}",RISK_META[pid][1]),(f"={RK}!AA{sr}",RISK_META[pid][2])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==3 else INT if j in (4,5) else None)
autowidth(ws,[10,10,11,12,10,72,16,20]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 监控说明（公式底稿快照，全部字面量） ----------
ws = wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 监控计算底稿快照（公式唯一数据源）").font = TF
ws.merge_cells("A1:L1")
ws.cell(3,1,"本表为复算公式唯一数据源：分区快照(行7-18)、门店快照、时段快照、订单快照、在途覆盖快照、骑手班次快照。"
              "口径见附件01；时段在途=订单覆盖时段计数；运力上限=在班骑手×并发容量3。").font = NF
ws.merge_cells("A3:L3"); ws.row_dimensions[3].height = 30
# 分区快照
for j,h in enumerate(["分区ID","城市","分区名称","门店数","午班骑手数","晚班骑手数","订单强度基准","未分配偏置","邻接承接分区"],1):
    put(ws,6,j,h,bold=True,fill=HDR)
for i,p in enumerate(PARTS):
    r = SN_PART0 + i
    for j,v in enumerate([p[0],p[1],p[2],p[3],p[4],p[5],p[6],p[7],"、".join(ADJ[p[0]])],1):
        put(ws,r,j,v,fmt=NUM1 if j in (7,8) else INT if j in (4,5,6) else None)
# 门店快照
hr = SN_STORE0 - 1
for j,h in enumerate(["门店ID","所属分区","城市","门店名称"],1): put(ws,hr,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES):
    for j,v in enumerate([s["sid"],s["pid"],s["city"],s["name"]],1): put(ws,SN_STORE0+i,j,v)
# 时段快照
hr = SN_SLOT0 - 1
for j,h in enumerate(["时段序号","时段编码","时段组","时段起","时段止"],1): put(ws,hr,j,h,bold=True,fill=HDR)
for i in range(28):
    r = SN_SLOT0 + i
    for j,v in enumerate([i+1,SLOT_LABEL[i],SLOT_GROUP[i],SLOTS[i],SLOTS[i]+timedelta(minutes=15)],1):
        put(ws,r,j,v,fmt=DT_FMT if j in (4,5) else INT if j==1 else None)
# 订单快照（列同附件03+履约结束时间Y列）
hr = SN_ORD0 - 1
SN_HDR = ["订单ID","分区ID","城市","时段序号","时段组","时段编码","取货门店","商品品类","分配状态","派单类型",
          "骑手ID","骑手当前单量","配送距离km","创建时间","承诺送达时间","分配时间","预计到店时间",
          "到店时间","取餐完成时间","预计送达时间","签收时间","取消原因","取消时间","催单标记","履约结束时间"]
for j,h in enumerate(SN_HDR,1): put(ws,hr,j,h,bold=True,fill=HDR)
ws.row_dimensions[hr].height = 30
SN_FMTS = {6:"@",13:NUM2,14:DT_FMT,15:DT_FMT,16:DT_FMT,17:DT_FMT,18:DT_FMT,19:DT_FMT,20:DT_FMT,21:DT_FMT,22:DT_FMT,23:DT_FMT,25:DT_FMT,26:DT_FMT,12:INT,24:INT}
for i,o in enumerate(ORDERS):
    r = SN_ORD0 + i
    end_t = o["sign_t"] or o["cancel_t"] or T_END
    row = [f"MO-{MON.strftime('%Y%m%d')}-{o['oid']:04d}",o["pid"],o["city"],o["slot"],o["group"],
           SLOT_LABEL[o["slot"]-1],o["store"],o["cat"],o["status"],o["dispatch"],
           o["rider"] or "—",o["rider_load"],o["dist"],o["ct"],o["promised"],o["assign_t"],
           o["eta_store"],o["arrive_t"],o["pickup_t"],o["eta_del"],o["sign_t"],
           o["cancel_reason"],o["cancel_t"],o["urging"],end_t]
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=SN_FMTS.get(j))
# 在途覆盖快照
hr = SN_COV0 - 1
ws.cell(hr,1,"在途覆盖快照（订单自创建至签收/取消/判定时点覆盖的15分钟时段）").font = HF
for j,h in enumerate(["覆盖序号","订单ID","分区ID","时段编码"],1): put(ws,hr+1,j,h,bold=True,fill=HDR)
ws.row_dimensions[hr+1].height = 30
cov_n = 0
for o in ORDERS:
    oid_str = f"MO-{MON.strftime('%Y%m%d')}-{o['oid']:04d}"
    for s in o["cov"]:
        cov_n += 1
        r = SN_COV0 + cov_n - 1
        for j,v in enumerate([cov_n,oid_str,o["pid"],SLOT_LABEL[s-1]],1): put(ws,r,j,v)
# 骑手班次快照
hr = SN_RID0 - 1
ws.cell(hr,1,"骑手班次快照").font = HF
for j,h in enumerate(["骑手ID","所属分区","城市","时段组","车型","并发容量"],1): put(ws,hr+1,j,h,bold=True,fill=HDR)
for i,rd in enumerate(RIDERS):
    for j,v in enumerate([rd["rid"],rd["pid"],rd["city"],rd["group"],rd["bike"],rd["cap"]],1):
        put(ws,SN_RID0+i,j,v,fmt=INT if j==6 else None)
# 口径注释
note_r = SN_RID0 + N_RIDERS + 2
for k,n in enumerate(["口径：未分配=状态待分配；分配超时=待分配等待>30min或分配用时>30min；取餐滞留=取餐中且到店滞留>15min；",
                      "骑手过载=骑手当前单量>3且未取消；跨区派单=派单类型跨区且未取消；时段在途=订单覆盖时段计数；",
                      "时段运力上限=在班骑手数×并发容量3；时段运力缺口=MAX(0,在途-上限)；峰值负载率=峰值在途/上限；",
                      "监控判定时点2026-12-06 21:00；未实际到店订单到店时间按预计到店时刻填充，到店与否以分配状态判定。"],note_r):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=10)
autowidth(ws,[16,10,10,10,10,10,12,12,12,10,10,16]); wrap_all(ws,1); ws.freeze_panes="A16"

# ---------- 统计与核验 ----------
ws = wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font = TF
ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
TOT_DIST = sum(o["dist"] for o in ORDERS)
checks = [
 ("订单总数",(f"=COUNTA({PJ_A})",N_ORD),N_ORD,"含取消订单"),
 ("有效+取消订单数",(f"=COUNTIFS({PJ_H},0)+COUNTIFS({PJ_H},1)",N_ORD),N_ORD,"订单总数闭合"),
 ("取消订单数",(f"=COUNTIFS({PJ_H},1)",CNT["cancel"]),CNT["cancel"],"取消标记=1"),
 ("在途覆盖快照行数",(f"=COUNTA({SN}!$A${SN_COV0}:$A${SN_COV0+N_COV-1})",N_COV),N_COV,"覆盖时段明细"),
 ("时段在途合计勾稽",(f"=SUM({MX}!I4:I339)-{N_COV}",0),0,"矩阵在途合计=覆盖行数"),
 ("未分配勾稽",(f"=SUM({MX}!J4:J339)-COUNTIF({PJ_P},1)",0),0,"矩阵合计=判定计数"),
 ("分配超时勾稽",(f"=SUM({MX}!K4:K339)-COUNTIF({PJ_Q},1)",0),0,"矩阵合计=判定计数"),
 ("取餐滞留勾稽",(f"=SUM({MX}!L4:L339)-COUNTIF({PJ_R},1)",0),0,"矩阵合计=判定计数"),
 ("骑手过载勾稽",(f"=SUM({MX}!M4:M339)-COUNTIF({PJ_S},1)",0),0,"矩阵合计=判定计数"),
 ("跨区派单勾稽",(f"=SUM({MX}!N4:N339)-COUNTIF({PJ_T},1)",0),0,"矩阵合计=判定计数"),
 ("取消勾稽",(f"=SUM({MX}!O4:O339)-COUNTIF({PJ_H},1)",0),0,"矩阵合计=判定计数"),
 ("催单勾稽",(f"=SUM({MX}!P4:P339)-COUNTIF({PJ_I},1)",0),0,"矩阵合计=判定计数"),
 ("分区订单合计勾稽",(f"=SUM({RK}!C4:C15)-{N_ORD}",0),0,"12分区订单合计=订单总数"),
 ("风险分布合计",(f'=COUNTIF({RK}!V4:V15,"红色分区")+COUNTIF({RK}!V4:V15,"橙色分区")+COUNTIF({RK}!V4:V15,"黄色分区")+COUNTIF({RK}!V4:V15,"绿色分区")',12),12,"四色互斥合计=12"),
 ("溢出清单行数",(f"=COUNTA({OF}!A4:A{3+len(GAP_CELLS)})",len(GAP_CELLS)),len(GAP_CELLS),"缺口格数一致"),
 ("骑手数",(f"=COUNTA({RD}!A4:A{3+N_RIDERS})",N_RIDERS),N_RIDERS,"班次快照=核验行数"),
 ("配送距离合计",(f"=ROUND(SUM({SN_ORD['M']})-{TOT_DIST},2)",0.0),0.0,"订单快照距离合计"),
]
for i,(name,(fml,exp),litv,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,litv); put(ws,i,4,note)
notes=["勾稽要求：分项合计=合计；所有差异必须为0。",
 "时段在途=订单自创建至签收/取消/判定时点覆盖的15分钟时段数；在途覆盖快照逐槽展开。",
 "时段运力上限=在班骑手数×并发容量3；时段运力缺口=MAX(0,在途-上限)；峰值负载率=峰值在途/上限。",
 "监控判定时点2026-12-06 21:00；高峰时段午高峰11:00-13:45、晚高峰17:00-20:45共28个15分钟槽。"]
for k,n in enumerate(notes,24):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "即时订单分配监控报告.xlsx")
save_cached(wb, out)
print("saved", out, "formulas=", len(EXPECT) if EXPECT else "cached-cleared")

# ---------- stats.json ----------
FORMULA_COUNT = len([1 for wsx in wb for row in wsx for c in row if c.data_type == 'f']) if False else None
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "monitor_date": MON.isoformat(), "monitor_end": T_END.isoformat(),
 "partitions": len(PARTS), "stores": len(STORES), "slots": 28,
 "orders": N_ORD, "coverage_rows": N_COV, "riders": N_RIDERS,
 "anomaly": {k: CNT[k] for k in ["unassigned","assign_timeout","pickup_stuck","rider_overload","cross","cancel","urge"]},
 "gap_cells": len(GAP_CELLS), "gap_cell_total": TOT_GAPCELL, "peak_cell_intransit": max(c["intransit"] for c in cells.values()),
 "risk": {k: CNT_G[k] for k in ["红色分区","橙色分区","黄色分区","绿色分区"]},
 "overflow_rows": len(GAP_PLAN),
 "overloaded_riders": sum(1 for r in RIDERS if RINTRANSIT[r["rid"]] > r["cap"]),
 "total_distance_km": float(TOT_DIST),
 "thresholds": {"assign_limit": ASSIGN_LIMIT, "pickup_limit": PICKUP_LIMIT, "load_cap": LOAD_CAP,
   "red": {"load":1.30,"gap":5,"unassigned":5,"stuck_and_load": [4,1.15]},
   "orange": {"load":1.15,"gap":2,"timeout":10,"stuck":3,"cross":10},
   "yellow": {"exc":15,"urge":10}},
 "per_partition": {pid: {"orders": PSTAT[pid]["create"], "valid": PSTAT[pid]["valid"],
   "unassigned": PSTAT[pid]["unassigned"], "assign_timeout": PSTAT[pid]["assign_timeout"],
   "pickup_stuck": PSTAT[pid]["pickup_stuck"], "rider_overload": PSTAT[pid]["rider_overload"],
   "cross": PSTAT[pid]["cross"], "cancel": PSTAT[pid]["cancel"], "urge": PSTAT[pid]["urge"],
   "v_lunch": PSTAT[pid]["v_l"], "v_dinner": PSTAT[pid]["v_d"],
   "cap_lunch": PSTAT[pid]["cap_l"], "cap_dinner": PSTAT[pid]["cap_d"],
   "gap_lunch": PSTAT[pid]["gap_l"], "gap_dinner": PSTAT[pid]["gap_d"],
   "load": PSTAT[pid]["load"], "risk": RISK_G[pid],
   "peak_slots": [SLOT_LABEL[PSTAT[pid]["pk_l"]-1], SLOT_LABEL[PSTAT[pid]["pk_d"]-1]]} for pid in PSTAT},
 "gap_plan": [{"pid":g["pid"],"group":g["group"],"slot":SLOT_LABEL[g["pk"]-1],"intransit":g["v"],
   "cap":g["cap"],"gap":g["gap"],"take":g["take"]} for g in GAP_PLAN],
 "attachments": ["附件01_监控任务书与口径规则.xlsx","附件02_分区门店与时段台账.xlsx",
   "附件03_即时订单分配台账.xlsx","附件04_骑手运力台账.xlsx","附件05_风险分级与升级规则矩阵.xlsx"],
 "deliverable": "即时订单分配监控报告.xlsx",
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
