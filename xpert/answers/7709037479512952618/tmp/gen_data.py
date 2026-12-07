#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037479512952618 全渠道门店商品可售率周度监控。

数据模型：
- 10 个销售单元（6 线下门店 + 4 线上旗舰店）
- 40 个 SKU（36 在售 + 4 已下架；6 品类；适用范围=全渠道/区域限定）
- 在架记录 = 门店×SKU 应在架对（243 条）
- 断货事件 = 在架∧不可售∧非预售 的子集（22 条）
- 预售中 = 计划预售，不计可售不计断货（3 条）
- 补货订单 = SKU 级全渠道采购单（在途/已到货/待审核）
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random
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

TID = "7709037479512952618"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
MON_START, MON_END = date(2026, 11, 23), date(2026, 11, 29)
DATA_CUTOFF = "2026-11-30 18:00"
CATS = ["婴幼儿奶粉", "纸尿裤", "喂养器具", "营养辅食", "母婴洗护", "童装配饰"]
REASONS = ["采购断供", "物流延误", "促销备货不足", "动销超预期", "系统未同步上架", "门店盘点差异"]
METHODS = ["系统库存预警", "巡店发现", "顾客投诉", "例行盘点"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def qty2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def i0(x): return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

rng = random.Random(int(TID) % (2**32))
def u(a, b): return rng.uniform(a, b)

# ---------------- 门店主数据 ----------------
# id, 名称, 区域, 渠道, 需求系数, 经营面积
STORES = [
 ("S-01","棉朵BloomBaby静安母婴店","华东","线下门店",1.25,320),
 ("S-02","棉朵BloomBaby浦东嘉定母婴店","华东","线下门店",1.10,260),
 ("S-03","棉朵BloomBaby天河母婴店","华南","线下门店",1.15,280),
 ("S-04","棉朵BloomBaby南山母婴店","华南","线下门店",0.95,220),
 ("S-05","棉朵BloomBaby中关村母婴店","华北","线下门店",1.05,240),
 ("S-06","棉朵BloomBaby天府母婴店","西南","线下门店",0.85,200),
 ("S-07","棉朵BloomBaby天猫旗舰店","全国","线上旗舰店",1.30,None),
 ("S-08","棉朵BloomBaby京东自营店","全国","线上旗舰店",1.20,None),
 ("S-09","棉朵BloomBaby小程序商城","全国","线上旗舰店",0.90,None),
 ("S-10","棉朵BloomBaby抖音旗舰店","全国","线上旗舰店",0.80,None),
]
STORE = {s[0]: dict(id=s[0], name=s[1], region=s[2], channel=s[3], coef=D(str(s[4])), area=s[5]) for s in STORES}
STORE_ORDER = [s[0] for s in STORES]

# ---------------- SKU 主数据 ----------------
# id, 品类, 商品名, 售价, ABC, 适用范围, 状态, 单店日均销量, 采购周期天, 最小起订量
SKUS = [
 ("P-001","婴幼儿奶粉","菁英幼崽奶粉3段",699.00,"A","全渠道","在售",6.5,14,50),
 ("P-002","婴幼儿奶粉","菁英幼崽奶粉2段",659.00,"A","全渠道","在售",5.8,14,50),
 ("P-003","婴幼儿奶粉","有机婴儿奶粉1段",899.00,"A","华东","在售",3.2,21,30),
 ("P-004","婴幼儿奶粉","有机婴儿奶粉2段",859.00,"A","华南","在售",2.9,21,30),
 ("P-005","婴幼儿奶粉","幼儿配方奶粉4段",529.00,"B","全渠道","在售",4.1,14,50),
 ("P-006","婴幼儿奶粉","水解低敏配方奶粉",769.00,"B","华东","在售",1.8,21,30),
 ("P-007","婴幼儿奶粉","经典幼儿配方奶粉",399.00,"C","全渠道","已下架",0.9,30,20),
 ("P-008","纸尿裤","云感纸尿裤NB码",159.00,"A","全渠道","在售",8.2,10,60),
 ("P-009","纸尿裤","云感纸尿裤S码",169.00,"A","全渠道","在售",7.6,10,60),
 ("P-010","纸尿裤","云感纸尿裤M码",179.00,"A","全渠道","在售",7.0,10,60),
 ("P-011","纸尿裤","夜用纸尿裤XL码",199.00,"B","华南","在售",3.4,14,40),
 ("P-012","纸尿裤","裤型纸尿裤L码",189.00,"B","华北","在售",2.8,14,40),
 ("P-013","纸尿裤","纸尿裤试用装NB-S",99.00,"C","全渠道","在售",2.2,10,80),
 ("P-014","纸尿裤","经典经济装纸尿裤M",129.00,"C","全渠道","已下架",1.5,30,40),
 ("P-015","喂养器具","防胀气奶瓶240ml",129.00,"A","全渠道","在售",5.5,14,40),
 ("P-016","喂养器具","母乳实感奶瓶150ml",139.00,"A","全渠道","在售",4.8,14,40),
 ("P-017","喂养器具","防胀气奶瓶300ml",149.00,"B","华北","在售",2.6,14,40),
 ("P-018","喂养器具","吸管学饮杯",89.00,"B","西南","在售",2.0,14,50),
 ("P-019","喂养器具","硅胶围兜2只装",59.00,"C","全渠道","在售",3.1,10,60),
 ("P-020","喂养器具","恒温调奶器",399.00,"B","全渠道","在售",1.4,21,20),
 ("P-021","喂养器具","玻璃储奶瓶",109.00,"C","全渠道","已下架",1.1,30,30),
 ("P-022","营养辅食","有机米粉原味",79.00,"A","全渠道","在售",6.0,10,60),
 ("P-023","营养辅食","胡萝卜泥婴儿餐",45.00,"A","全渠道","在售",5.2,10,80),
 ("P-024","营养辅食","蓝莓果泥婴儿餐",49.00,"B","华东","在售",2.4,10,80),
 ("P-025","营养辅食","牛肉蔬菜粒餐",55.00,"B","西南","在售",1.9,10,80),
 ("P-026","营养辅食","高铁婴儿米粉",69.00,"C","全渠道","在售",2.7,14,60),
 ("P-027","营养辅食","DHA藻油补充剂",119.00,"B","华南","在售",1.6,14,40),
 ("P-028","营养辅食","益生菌滴剂",139.00,"C","全渠道","已下架",1.3,30,30),
 ("P-029","母婴洗护","婴儿润肤乳",89.00,"A","全渠道","在售",4.4,10,60),
 ("P-030","母婴洗护","婴儿洗发沐浴二合一",79.00,"A","全渠道","在售",4.0,10,60),
 ("P-031","母婴洗护","婴儿防晒霜SPF30",119.00,"B","华东","在售",1.7,14,40),
 ("P-032","母婴洗护","婴儿痱子粉",49.00,"C","华南","在售",2.3,10,80),
 ("P-033","母婴洗护","护臀膏",69.00,"B","全渠道","在售",3.6,10,60),
 ("P-034","母婴洗护","产妇修复霜",159.00,"C","全渠道","在售",1.2,21,30),
 ("P-035","童装配饰","纯棉连体衣3件装",199.00,"A","全渠道","在售",3.8,14,40),
 ("P-036","童装配饰","纯棉哈衣2件装",159.00,"B","华南","在售",2.5,14,40),
 ("P-037","童装配饰","婴儿袜子5双装",39.00,"C","全渠道","在售",3.3,10,100),
 ("P-038","童装配饰","纯棉小礼服",269.00,"B","西南","在售",1.5,21,30),
 ("P-039","童装配饰","防踢婴儿睡袋",229.00,"B","全渠道","在售",2.1,14,40),
 ("P-040","童装配饰","宝宝帽子围巾套装",99.00,"C","全渠道","在售",1.8,14,50),
]
SKU = {s[0]: dict(id=s[0], cat=s[1], name=s[2], price=D(str(s[3])), abc=s[4], scope=s[5],
                status=s[6], daily=D(str(s[7])), lead=s[8], moq=D(str(s[9]))) for s in SKUS}
SKU_ORDER = [s[0] for s in SKUS]

def sku_stores(sku):
    """SKU 适用门店：在售 SKU 中，全渠道适用全部 10 个单元；区域限定仅线下对应区域门店。"""
    if SKU[sku]["status"] != "在售":
        return []
    sc = SKU[sku]["scope"]
    out = []
    for sid in STORE_ORDER:
        st = STORE[sid]
        if sc == "全渠道":
            out.append(sid)
        elif st["channel"] == "线下门店" and st["region"] == sc:
            out.append(sid)
    return out

for sid_, sk in SKU.items():
    sk["stores"] = sku_stores(sid_)
    sk["store_count"] = len(sk["stores"])
    sk["coef_sum"] = sum((STORE[s]["coef"] for s in sk["stores"]), D("0"))

# ---------------- 断货事件（22 条） ----------------
# store, sku, 原因码, 断货天数, 断货类型(显性=缺货下架/隐性=在售0库存), 发现日期, 发现方式
OOS_EVENTS = [
 ("S-01","P-001","采购断供",5,"显性断货","2026-11-24","系统库存预警"),
 ("S-02","P-001","采购断供",6,"显性断货","2026-11-25","系统库存预警"),
 ("S-07","P-001","采购断供",4,"隐性断货","2026-11-26","顾客投诉"),
 ("S-03","P-008","采购断供",5,"显性断货","2026-11-24","系统库存预警"),
 ("S-04","P-008","采购断供",4,"显性断货","2026-11-25","巡店发现"),
 ("S-09","P-008","采购断供",6,"隐性断货","2026-11-26","系统库存预警"),
 ("S-01","P-003","物流延误",6,"隐性断货","2026-11-24","系统库存预警"),
 ("S-02","P-003","物流延误",5,"显性断货","2026-11-25","例行盘点"),
 ("S-03","P-011","物流延误",4,"显性断货","2026-11-26","系统库存预警"),
 ("S-05","P-022","促销备货不足",3,"隐性断货","2026-11-25","系统库存预警"),
 ("S-06","P-022","促销备货不足",5,"显性断货","2026-11-24","顾客投诉"),
 ("S-05","P-026","促销备货不足",4,"隐性断货","2026-11-26","巡店发现"),
 ("S-01","P-015","动销超预期",3,"显性断货","2026-11-25","系统库存预警"),
 ("S-07","P-015","动销超预期",4,"隐性断货","2026-11-26","顾客投诉"),
 ("S-04","P-029","动销超预期",5,"显性断货","2026-11-24","巡店发现"),
 ("S-08","P-029","动销超预期",3,"隐性断货","2026-11-27","系统库存预警"),
 ("S-02","P-002","系统未同步上架",2,"隐性断货","2026-11-28","例行盘点"),
 ("S-06","P-002","系统未同步上架",3,"显性断货","2026-11-27","系统库存预警"),
 ("S-04","P-036","门店盘点差异",6,"显性断货","2026-11-26","例行盘点"),
 ("S-03","P-027","物流延误",5,"隐性断货","2026-11-25","系统库存预警"),
 ("S-04","P-027","门店盘点差异",4,"显性断货","2026-11-27","例行盘点"),
 ("S-09","P-033","系统未同步上架",3,"隐性断货","2026-11-28","巡店发现"),
]
OOS_MAP = {(e[0], e[1]): e for e in OOS_EVENTS}
PRESALE = {("S-01","P-013"), ("S-04","P-019"), ("S-09","P-034")}

# ---------------- 在架记录生成 ----------------
PAIRS = []
for sid in STORE_ORDER:
    st = STORE[sid]
    for skid in SKU_ORDER:
        sk = SKU[skid]
        if sid not in sk["stores"]:
            continue
        daily = qty2(sk["daily"] * st["coef"])
        ev = OOS_MAP.get((sid, skid))
        if ev:
            _, _, reason, days, otype, fdate, method = ev
            status = "缺货下架" if otype == "显性断货" else "在售"
            stock, sales = 0, i0(float(daily) * max(7 - days, 0) * u(0.7, 1.0))
        elif (sid, skid) in PRESALE:
            status = "预售中"
            stock = i0(float(daily) * u(1.0, 3.0))
            sales = i0(float(daily) * 3 * u(0.4, 0.9))
            reason = days = otype = fdate = method = None
        else:
            status = "在售"
            stock = max(1, i0(float(daily) * sk["lead"] * u(0.5, 2.2)))
            sales = i0(float(daily) * 7 * u(0.75, 1.15))
            reason = days = otype = fdate = method = None
        PAIRS.append(dict(store=sid, sku=skid, cat=sk["cat"], name=sk["name"], scope=sk["scope"],
                          abc=sk["abc"], status=status, stock=stock, sales=sales, daily=daily,
                          coef=st["coef"], region=st["region"], channel=st["channel"],
                          store_name=st["name"], reason=reason, days=days, otype=otype,
                          fdate=fdate, method=method))

# 判定（与交付物公式同口径）
def flags(p):
    sellable = 1 if (p["status"] == "在售" and p["stock"] > 0) else 0
    oos = 1 if (p["status"] == "缺货下架" or (p["status"] == "在售" and p["stock"] <= 0)) else 0
    presale = 1 if p["status"] == "预售中" else 0
    return sellable, oos, presale
for p in PAIRS:
    p["f_sell"], p["f_oos"], p["f_pre"] = flags(p)
    assert (p["f_oos"] == 1) == (p["reason"] is not None), (p["store"], p["sku"], p["status"], p["stock"])
    if p["reason"] is not None:
        assert p["stock"] == 0

# ---------------- 断货事件台账 ----------------
EVENTS = []
for i, (sid, skid, reason, days, otype, fdate, method) in enumerate(OOS_EVENTS, 1):
    sk = SKU[skid]; st = STORE[sid]
    daily = qty2(sk["daily"] * st["coef"])
    loss_qty = qty2(daily * days)
    loss_amt = money(loss_qty * sk["price"])
    EVENTS.append(dict(eid=f"E-{i:03d}", fdate=dt(fdate), store=sid, sku=skid, cat=sk["cat"],
                       otype=otype, days=days, daily=daily, price=sk["price"], reason=reason,
                       method=method, loss_qty=loss_qty, loss_amt=loss_amt))
assert len(EVENTS) == len(OOS_EVENTS) == 22
# 事件集合与在架断货标记闭合
assert {(e["store"], e["sku"]) for e in EVENTS} == {(p["store"], p["sku"]) for p in PAIRS if p["f_oos"] == 1}
assert sum(p["f_oos"] for p in PAIRS) == len(EVENTS)

# ---------------- 补货订单 ----------------
ORDERS = []
def add_order(sku, qty, status, od, eta):
    ORDERS.append(dict(no=f"PO-{len(ORDERS)+1:03d}", sku=sku, qty=D(str(qty)), odate=dt(od), eta=dt(eta), status=status))

# OOS SKU 定向订单（口径：断货SKU补货以在途覆盖为主）
ORDER_SPEC = {
 "P-001":[(110,"已到货","2026-11-18","2026-11-27"),(80,"待审核","2026-11-28","2026-12-12")],
 "P-002":[(130,"在途","2026-11-20","2026-12-04")],
 "P-003":[(60,"在途","2026-11-19","2026-12-08")],
 "P-008":[(160,"已到货","2026-11-17","2026-11-26"),(60,"待审核","2026-11-29","2026-12-15")],
 "P-011":[(40,"在途","2026-11-21","2026-12-05")],
 "P-015":[(35,"在途","2026-11-22","2026-12-03")],
 "P-022":[(210,"在途","2026-11-18","2026-11-30"),(100,"已到货","2026-11-15","2026-11-24")],
 "P-026":[(85,"在途","2026-11-20","2026-12-02")],
 "P-027":[(45,"在途","2026-11-21","2026-12-06")],
 "P-029":[(55,"在途","2026-11-22","2026-12-01")],
 "P-033":[(75,"在途","2026-11-19","2026-12-03")],
 "P-036":[(95,"已到货","2026-11-16","2026-11-25"),(30,"待审核","2026-11-27","2026-12-10")],
}
for sk in SKU_ORDER:
    if SKU[sk]["status"] != "在售":
        continue
    if sk in ORDER_SPEC:
        for qty, stt, od, eta in ORDER_SPEC[sk]:
            add_order(sk, qty, stt, od, eta)
        continue
    if rng.random() < 0.72:
        qty = i0(float(D(SKU[sk]["daily"]) * 10 * D(SKU[sk]["lead"]) / 7) * u(0.6, 1.4) / 10) * 10
        qty = max(qty, SKU[sk]["moq"])
        stt = rng.choices(["在途", "已到货", "待审核"], weights=[0.5, 0.3, 0.2])[0]
        if stt == "在途":
            od = (MON_END + timedelta(days=rng.randint(1, 4))).isoformat()
            eta = (MON_END + timedelta(days=rng.randint(5, 18))).isoformat()
        elif stt == "已到货":
            od = (MON_END - timedelta(days=rng.randint(6, 12))).isoformat()
            eta = (MON_END - timedelta(days=rng.randint(1, 5))).isoformat()
        else:
            od = (MON_END - timedelta(days=rng.randint(0, 3))).isoformat()
            eta = (MON_END + timedelta(days=rng.randint(6, 20))).isoformat()
        add_order(sk, qty, stt, od, eta)
ORDERS.sort(key=lambda o: o["no"])
for i, o in enumerate(ORDERS, 1):
    o["no"] = f"PO-{i:03d}"
IN_TRANSIT = {sk: sum((o["qty"] for o in ORDERS if o["sku"] == sk and o["status"] == "在途"), D("0")) for sk in SKU_ORDER}

# ---------------- 门店/SKU 指标（与公式同口径） ----------------
# 门店级
STORE_MET = {}
for sid in STORE_ORDER:
    rows = [p for p in PAIRS if p["store"] == sid]
    g = len(rows)
    h = sum(p["f_sell"] for p in rows); i_ = sum(p["f_oos"] for p in rows); j = sum(p["f_pre"] for p in rows)
    k = h / max(g, 1); l = i_ / max(g, 1)
    loss = sum((e["loss_amt"] for e in EVENTS if e["store"] == sid), money(0))
    lvl_rate = 3 if k < 0.90 else 2 if k < 0.95 else 1 if k < 0.97 else 0
    lvl_loss = 3 if loss >= 20000 else 2 if loss >= 8000 else 1 if loss >= 3000 else 0
    code = max(lvl_rate, lvl_loss)
    level = {3: "红色", 2: "橙色", 1: "黄色", 0: "正常"}[code]
    STORE_MET[sid] = dict(g=g, sell=h, oos=i_, pre=j, rate=k, orate=l, loss=loss,
                          lvl_rate=lvl_rate, lvl_loss=lvl_loss, code=code, level=level)

# SKU 级
REASON_PRIORITY = REASONS  # 众数并列时按此顺序取先者
SKU_MET = {}
for skid in SKU_ORDER:
    sk = SKU[skid]
    k = sum(1 for p in PAIRS if p["sku"] == skid)
    evs = [e for e in EVENTS if e["sku"] == skid]
    l_ = len(evs)
    rate = l_ / max(k, 1)
    loss = sum((e["loss_amt"] for e in evs), money(0))
    lossq = sum((e["loss_qty"] for e in evs), qty2(0))
    rc = {r: sum(1 for e in evs if e["reason"] == r) for r in REASONS}
    if l_ == 0:
        root = "无断货"
    else:
        mx = max(rc.values())
        root = next(r for r in REASON_PRIORITY if rc[r] == mx)
    lvl_loss = 3 if loss >= 30000 else 2 if loss >= 10000 else 1 if loss > 0 else 0
    lvl_cov = 3 if l_ >= 10 else 2 if l_ >= 5 else 1 if l_ >= 1 else 0
    w = max(lvl_loss, lvl_cov)
    level = {3: "红色", 2: "橙色", 1: "黄色", 0: "正常"}[w]
    coef_oos = sum((STORE[e["store"]]["coef"] for e in evs), D("0"))
    stock_oos = sum((p["stock"] for p in PAIRS if p["sku"] == skid and p["f_oos"] == 1), 0)
    cover = i0(D(sk["daily"]) * coef_oos * D(sk["lead"] + 3) / 7)
    gap = cover - stock_oos - IN_TRANSIT.get(skid, D("0"))
    if sk["status"] == "已下架":
        sugg = 0
    elif gap <= 0:
        sugg = 0
    elif gap < sk["moq"]:
        sugg = int(sk["moq"])
    else:
        sugg = i0(gap)
    SKU_MET[skid] = dict(stores=k, oos=l_, rate=rate, loss=loss, lossq=lossq, rc=rc, root=root,
                        lvl_loss=lvl_loss, lvl_cov=lvl_cov, w=w, level=level,
                        coef_oos=coef_oos, stock_oos=stock_oos, cover=cover, gap=gap,
                        transit=IN_TRANSIT.get(skid, D("0")), sugg=sugg)

# ---------------- 汇总与断言 ----------------
TOTAL_PAIRS = len(PAIRS)
SELL_T = sum(p["f_sell"] for p in PAIRS); OOS_T = sum(p["f_oos"] for p in PAIRS); PRE_T = sum(p["f_pre"] for p in PAIRS)
assert TOTAL_PAIRS == SELL_T + OOS_T + PRE_T == 243
assert (SELL_T, OOS_T, PRE_T) == (218, 22, 3)
assert sum(STORE_MET[s]["g"] for s in STORE_ORDER) == TOTAL_PAIRS
assert sum(STORE_MET[s]["sell"] for s in STORE_ORDER) == SELL_T
assert sum(STORE_MET[s]["oos"] for s in STORE_ORDER) == OOS_T
assert sum(STORE_MET[s]["pre"] for s in STORE_ORDER) == PRE_T
assert sum(SKU_MET[s]["stores"] for s in SKU_ORDER) == TOTAL_PAIRS
assert sum(SKU_MET[s]["oos"] for s in SKU_ORDER) == OOS_T
TOTAL_LOSS = sum((e["loss_amt"] for e in EVENTS), money(0))
assert sum((m["loss"] for m in SKU_MET.values()), money(0)) == TOTAL_LOSS
assert sum((m["loss"] for m in STORE_MET.values()), money(0)) == TOTAL_LOSS
OOS_SKU_COUNT = sum(1 for m in SKU_MET.values() if m["oos"] > 0)
assert OOS_SKU_COUNT == 12
# 阈值边界安全断言（避免恰好压线）
for sid in STORE_ORDER:
    k = STORE_MET[sid]["rate"]
    assert min(abs(k - t) for t in (0.90, 0.95, 0.97)) > 1e-9, sid
    for t in (3000, 8000, 20000):
        assert abs(STORE_MET[sid]["loss"] - t) > D("0.005"), (sid, t)
for skid in SKU_ORDER:
    m = SKU_MET[skid]
    for t in (10000, 30000):
        assert abs(m["loss"] - t) > D("0.005"), (skid, t)
# 金额勾稽：损失=损失销量×单价（已在生成时按 Decimal 计算）
for e in EVENTS:
    assert e["loss_amt"] == money(e["loss_qty"] * e["price"])

STORE_ALERT = {s: m for s, m in STORE_MET.items() if m["code"] > 0}
SKU_ALERT = {s: m for s, m in SKU_MET.items() if m["w"] > 0}
print("pairs", TOTAL_PAIRS, "sell/oos/pre", SELL_T, OOS_T, PRE_T,
      "loss", TOTAL_LOSS, "oos_sku", OOS_SKU_COUNT,
      "store_alert", Counter(m["level"] for m in STORE_MET.values()),
      "sku_alert", Counter(m["level"] for m in SKU_MET.values() if m["w"] > 0))

# ---------------- workbook helpers（沿用参考实现） ----------------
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
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as ex:
            raise AssertionError(f"EVAL-FAIL {sheet}!{coord} {formula!r} -> {ex}")
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------------- 附件01：监控任务书与口径规则 ----------------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"监控任务书",f"{ENTITY} · 全渠道门店可售率周度监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）全渠道销售网络"],["监控周期",f"{MON_START.isoformat()}至{MON_END.isoformat()}（周一至周日）"],
 ["出数时点",DATA_CUTOFF],["监控对象","10个销售单元（6家线下门店+4个线上旗舰店）×在售SKU在架记录"],
 ["输出文件","全渠道门店可售率周度监控报告.xlsx"],["口径版本","可售率V3.2；断货判定V2.1；预警分级V1.8"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"可售率口径",f"{ENTITY} · 可售率与断货判定口径",["项目","口径","备注"],[
 ["应在架SKU","SKU主数据状态=在售，且适用范围覆盖该销售单元（全渠道SKU适用全部单元；区域限定SKU仅适用对应区域线下门店，线上单元不适用）","已下架SKU不参与本期监控"],
 ["可售SKU","上架状态=在售 且 期末可用库存≥1","即时可售口径"],
 ["断货SKU","上架状态=缺货下架（显性断货），或上架状态=在售但期末可用库存=0（隐性断货）","计划外不可售"],
 ["预售SKU","上架状态=预售中","计划预售：不计可售、不计断货，不产生断货损失"],
 ["可售率","可售SKU数÷应在架SKU数","分母为0时按0处理"],
 ["断货率","断货SKU数÷应在架SKU数","与可售率、预售占比合计=100%"],
 ["断货损失","损失销量=日均需求×断货天数（保留2位）；损失金额=损失销量×单价（Decimal+ROUND_HALF_UP，2位）","日均需求=单店日均销量×门店需求系数"],
 ["断货天数","本监控周内累计断货天数，1~7天","以断货事件台账为准"],["金额单位","人民币元","保留2位小数"]],
 [18,80,60])
sheet_table(wb,"预警分级规则",f"{ENTITY} · 分级预警阈值",["层级","指标","阈值","等级"],[
 ["门店","可售率","<90.000000%","红色严重"],["门店","可售率","90.000000%~<95.000000%","橙色预警"],
 ["门店","可售率","95.000000%~<97.000000%","黄色关注"],["门店","可售率",">=97.000000%","正常"],
 ["门店","门店断货损失金额",">=20000.00元","红色（损失档）"],["门店","门店断货损失金额","8000.00~<20000.00元","橙色（损失档）"],
 ["门店","门店断货损失金额","3000.00~<8000.00元","黄色（损失档）"],
 ["门店","预警等级","取可售率档与损失档的较高者","红>橙>黄>正常"],
 ["SKU","SKU断货损失金额",">=30000.00元","红色（损失档）"],["SKU","SKU断货损失金额","10000.00~<30000.00元","橙色（损失档）"],
 ["SKU","SKU断货损失金额","0~<10000.00元","黄色（损失档）"],
 ["SKU","断货门店数",">=10家","红色（覆盖档）"],["SKU","断货门店数","5~<10家","橙色（覆盖档）"],
 ["SKU","断货门店数","1~<5家","黄色（覆盖档）"],["SKU","断货门店数","0家","正常"],
 ["SKU","预警等级","取损失档与覆盖档的较高者","红>橙>黄>正常"]],
 [14,26,34,26])
sheet_table(wb,"根因分类与整改",f"{ENTITY} · 断货根因分类与整改规则",["根因","定义","主责岗位","整改动作","SLA天数"],[
 ["采购断供","供应商无法按期交付，影响多门店同SKU断货","供应链专员","启动供应商交期确认与插单申请；评估替代供应商；同步调整到货排期",3],
 ["物流延误","在途批次延误或仓配异常，到货推迟","物流专员","联系仓配核查在途批次；调整到货排期并同步门店预售",5],
 ["促销备货不足","大促备货模型低估动销，活动库存缺口","商品运营专员","按大促备货模型重算安全库存；补充活动库存并复盘预测",7],
 ["动销超预期","实际动销超出预测，现有库存周转加快","需求计划专员","上调需求预测并触发临时补货；关注连带需求SKU",7],
 ["系统未同步上架","库存系统与实物/上架状态不一致，页面可售但无货","系统运维专员","修复库存同步接口；核对系统账与实物账",3],
 ["门店盘点差异","门店实物库存与系统账不符，账实差异","门店店长","门店盘点核查并修正库存账；排查收货/损耗流程",5],
 ["主根因归集","SKU级主根因=该SKU断货事件中原因码计数最多者；并列时按采购断供>物流延误>促销备货不足>动销超预期>系统未同步上架>门店盘点差异取先","门店数据分析师","事件级原因明细见断货事件与损失明细；SKU级损失与门店数按主根因归集",1]],
 [16,72,18,64,12])
sheet_table(wb,"补货建议规则",f"{ENTITY} · 补货建议测算规则",["项目","口径","备注"],[
 ["覆盖需求量","单店日均销量×断货门店需求系数合计×(采购周期+3)÷7，四舍五入取整","覆盖到货周期+3天安全库存"],
 ["断货门店需求系数合计","该SKU断货门店的门店需求系数之和","按在架记录门店需求系数字段汇总"],
 ["断货门店期末库存合计","该SKU断货门店的期末可用库存合计","断货门店库存通常为0"],
 ["在途数量合计","该SKU状态=在途的补货订单数量合计","已到货/待审核不计入在途"],
 ["建议补货量","max(最小起订量, 覆盖需求量-断货门店期末库存合计-在途数量合计)；缺口≤0时为0","已下架SKU不建议补货"],
 ["责任人与整改","按SKU主根因映射责任岗位与整改动作","见根因分类与整改表"]],[20,80,60])
wb.save(os.path.join(ATT,"附件01_监控任务书与口径规则.xlsx"))

# ---------------- 附件02：SKU 主数据 ----------------
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[[sk["id"],sk["cat"],sk["name"],float(sk["price"]),sk["abc"],sk["scope"],sk["status"],float(sk["daily"]),sk["lead"],int(sk["moq"]),sk["store_count"]] for sk in (SKU[i] for i in SKU_ORDER)]
sheet_table(wb,"SKU主数据",f"{ENTITY} · SKU主数据与商品状态",["SKU编号","品类","商品名","售价(元)","ABC等级","适用范围","商品状态","单店日均销量(件/天)","采购周期(天)","最小起订量(件)","适用门店数"],
 rows,[12,14,26,12,10,12,12,16,14,16,12],
 {4:NUM2,8:'0.0',10:INT,11:INT},
 ["单店日均销量为单店日均基准件数，门店实际日均需求=基准×门店需求系数（见附件03门店主数据）。",
  "适用范围=全渠道的在售SKU适用于全部10个销售单元；区域限定SKU仅适用对应区域线下门店，线上单元不适用。",
  "已下架SKU不参与本期可售率监控，在架记录中不出现。"])
sheet_table(wb,"品类与状态口径",f"{ENTITY} · 品类与商品状态口径",["品类","在售SKU数","已下架SKU数","说明"],[
 [c,sum(1 for sk in SKU.values() if sk["cat"]==c and sk["status"]=="在售"),sum(1 for sk in SKU.values() if sk["cat"]==c and sk["status"]=="已下架"),"6个品类共40个SKU"] for c in CATS]+[["合计",36,4,"在售36+已下架4=40"]],
 [16,14,16,60])
wb.save(os.path.join(ATT,"附件02_SKU主数据与商品状态.xlsx"))

# ---------------- 附件03：门店与在架库存台账 ----------------
wb=openpyxl.Workbook(); wb.remove(wb.active)
srows=[[sid,STORE[sid]["name"],STORE[sid]["region"],STORE[sid]["channel"],float(STORE[sid]["coef"]),STORE[sid]["area"] if STORE[sid]["area"] else "—"] for sid in STORE_ORDER]
sheet_table(wb,"门店主数据",f"{ENTITY} · 销售单元主数据",["单元编号","单元名称","区域","渠道类型","需求系数","经营面积(㎡)"],
 srows,[12,30,10,14,12,14],{5:'0.00'},
 ["需求系数用于把SKU单店日均销量折算为该单元日均需求；线上旗舰店按全国渠道口径管理，不适用区域限定SKU。"])
prows=[[p["store"],p["store_name"],p["region"],p["channel"],p["sku"],p["cat"],p["name"],p["scope"],p["abc"],p["status"],p["stock"],p["sales"],float(p["daily"]),float(p["coef"])] for p in PAIRS]
sheet_table(wb,"在架库存明细",f"{ENTITY} · 在架库存台账（{TOTAL_PAIRS}条应在架记录）",
 ["单元编号","单元名称","区域","渠道类型","SKU编号","品类","商品名","适用范围","ABC等级","上架状态","期末可用库存(件)","本周销量(件)","日均需求(件/天)","门店需求系数"],
 prows,[12,28,10,14,12,14,26,12,10,12,16,14,16,14],
 {11:INT,12:INT,13:'0.00',14:'0.00'},
 ["上架状态∈{在售,缺货下架,预售中}；期末可用库存为监控周末口径；日均需求=单店日均销量×门店需求系数（保留2位）。",
  "断货天数、断货原因与发现方式见附件04断货事件台账；本表不含断货判定结果列。"])
wb.save(os.path.join(ATT,"附件03_门店与SKU在架库存台账.xlsx"))

# ---------------- 附件04：断货事件台账 ----------------
wb=openpyxl.Workbook(); wb.remove(wb.active)
erows=[[e["eid"],e["fdate"],e["store"],e["sku"],e["cat"],e["otype"],e["days"],float(e["daily"]),float(e["price"]),e["reason"],e["method"]] for e in EVENTS]
sheet_table(wb,"断货事件台账",f"{ENTITY} · 断货事件台账（{len(EVENTS)}条）",
 ["事件ID","发现日期","单元编号","SKU编号","品类","断货类型","断货天数","日均需求(件/天)","单价(元)","原因码","发现方式"],
 erows,[12,14,12,12,14,14,12,16,12,18,16],
 {2:"yyyy-mm-dd",7:'0.00',8:NUM2,9:INT},
 ["显性断货=上架状态缺货下架；隐性断货=上架状态在售但期末库存为0。断货天数为本监控周内累计天数（1~7）。",
  "原因码枚举：采购断供/物流延误/促销备货不足/动销超预期/系统未同步上架/门店盘点差异。损失测算口径见附件01。"])
wb.save(os.path.join(ATT,"附件04_断货事件台账.xlsx"))

# ---------------- 附件05：补货订单 ----------------
wb=openpyxl.Workbook(); wb.remove(wb.active)
orows=[[o["no"],o["sku"],int(o["qty"]),o["odate"],o["eta"],o["status"]] for o in ORDERS]
sheet_table(wb,"补货订单台账",f"{ENTITY} · 补货订单与到货排期（{len(ORDERS)}单）",
 ["订单号","SKU编号","数量(件)","下单日期","预计到货日期","状态"],
 orows,[12,12,12,14,16,12],{3:"yyyy-mm-dd",4:"yyyy-mm-dd",5:INT},
 ["状态∈{在途,已到货,待审核}；在途数量合计仅统计状态=在途的订单，用于建议补货量测算。",
  "补货订单为SKU级全渠道采购口径，不区分门店。"])
wb.save(os.path.join(ATT,"附件05_补货订单与到货排期.xlsx"))

# ---------------- 交付物 ----------------
SNAP = "数据快照"; SM = "门店可售明细"; SK = "SKU断货分析"; EV = "断货事件与损失明细"
RC = "根因分类与整改"; AL = "分级预警清单"; CK = "勾稽校验"
# 快照区块行位（公式引用契约）
ST_H0, ST_D0, ST_N = 5, 5, 10          # 门店块：表头r4，数据r5-r14
MU_H0, MU_D0, MU_N = 17, 18, 40        # SKU主数据块：表头r17，数据r18-r57
PR_H0, PR_D0, PR_N = 60, 61, TOTAL_PAIRS  # 在架块：表头r60，数据r61-r303
OD_H0, OD_D0, OD_N = 306, 307, len(ORDERS)  # 订单块：表头r306，数据r307-r350

wb=openpyxl.Workbook(); wb.remove(wb.active)

# ===== 1. 数据快照 =====
ws=wb.create_sheet(SNAP); ws.title=SNAP
ws.cell(1,1,f"{ENTITY} · 数据快照与复算（源自附件02/03/05只读镜像+判定复算列）").font=TF
ws.merge_cells("A1:P1")
# 门店块
put(ws,3,1,"门店主数据",bold=True); ws.merge_cells("A3:F3")
for j,h in enumerate(["单元编号","单元名称","区域","渠道类型","需求系数","经营面积(㎡)"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,sid in enumerate(STORE_ORDER):
    r=ST_D0+i; st=STORE[sid]
    vals=[sid,st["name"],st["region"],st["channel"],float(st["coef"]),st["area"] if st["area"] else "—"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt='0.00' if j==5 else INT if j==6 and isinstance(st["area"],int) else None)
# SKU主数据块
put(ws,16,1,"SKU主数据",bold=True); ws.merge_cells("A16:K16")
for j,h in enumerate(["SKU编号","品类","商品名","适用范围","ABC等级","售价(元)","单店日均销量(件/天)","采购周期(天)","最小起订量(件)","商品状态","适用门店数"],1): put(ws,MU_H0,j,h,bold=True,fill=HDR)
for i,skid in enumerate(SKU_ORDER):
    r=MU_D0+i; sk=SKU[skid]
    vals=[skid,sk["cat"],sk["name"],sk["scope"],sk["abc"],float(sk["price"]),float(sk["daily"]),sk["lead"],int(sk["moq"]),sk["status"],sk["store_count"]]
    fmts={6:NUM2,7:'0.0',9:INT,11:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
# 在架库存块（含判定复算列 N/O/P）
put(ws,59,1,"在架库存明细（应在架记录+可售/断货/预售判定复算）",bold=True); ws.merge_cells("A59:P59")
for j,h in enumerate(["单元编号","单元名称","区域","渠道类型","SKU编号","品类","商品名","适用范围","ABC等级","上架状态","期末可用库存(件)","本周销量(件)","门店需求系数","可售标记","断货标记","预售标记"],1): put(ws,PR_H0,j,h,bold=True,fill=HDR)
for i,p in enumerate(PAIRS):
    r=PR_D0+i
    vals=[p["store"],p["store_name"],p["region"],p["channel"],p["sku"],p["cat"],p["name"],p["scope"],p["abc"],p["status"],p["stock"],p["sales"],float(p["coef"]),
          (f'=IF(AND(J{r}="在售",K{r}>0),1,0)',p["f_sell"]),
          (f'=IF(OR(J{r}="缺货下架",AND(J{r}="在售",K{r}=0)),1,0)',p["f_oos"]),
          (f'=IF(J{r}="预售中",1,0)',p["f_pre"])]
    fmts={11:INT,12:INT,13:'0.00',14:INT,15:INT,16:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
# 补货订单块
put(ws,305,1,"补货订单",bold=True); ws.merge_cells("A305:F305")
for j,h in enumerate(["订单号","SKU编号","数量(件)","下单日期","预计到货日期","状态"],1): put(ws,OD_H0,j,h,bold=True,fill=HDR)
for i,o in enumerate(ORDERS):
    r=OD_D0+i
    vals=[o["no"],o["sku"],int(o["qty"]),o["odate"],o["eta"],o["status"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j in (4,5) else INT if j==3 else None)
autowidth(ws,[12,26,10,14,12,16,24,12,10,12,14,14,14,10,10,10]); wrap_all(ws,1)

PAIR_A=f"'{SNAP}'!$A${PR_D0}:$A${PR_D0+PR_N-1}"; PAIR_E=f"'{SNAP}'!$E${PR_D0}:$E${PR_D0+PR_N-1}"
PAIR_N=f"'{SNAP}'!$N${PR_D0}:$N${PR_D0+PR_N-1}"; PAIR_O=f"'{SNAP}'!$O${PR_D0}:$O${PR_D0+PR_N-1}"; PAIR_P=f"'{SNAP}'!$P${PR_D0}:$P${PR_D0+PR_N-1}"
PAIR_K=f"'{SNAP}'!$K${PR_D0}:$K${PR_D0+PR_N-1}"; PAIR_M=f"'{SNAP}'!$M${PR_D0}:$M${PR_D0+PR_N-1}"
MU_TBL=f"'{SNAP}'!$A${MU_D0}:$K${MU_D0+MU_N-1}"
EV_D=f"'{EV}'!$D$4:$D${3+len(EVENTS)}"; EV_J=f"'{EV}'!$J$4:$J${3+len(EVENTS)}"
EV_L=f"'{EV}'!$L$4:$L${3+len(EVENTS)}"; EV_M=f"'{EV}'!$M$4:$M${3+len(EVENTS)}"
EV_C=f"'{EV}'!$C$4:$C${3+len(EVENTS)}"
OD_A=f"'{SNAP}'!$A${OD_D0}:$A${OD_D0+OD_N-1}"; OD_B=f"'{SNAP}'!$B${OD_D0}:$B${OD_D0+OD_N-1}"; OD_C=f"'{SNAP}'!$C${OD_D0}:$C${OD_D0+OD_N-1}"; OD_F=f"'{SNAP}'!$F${OD_D0}:$F${OD_D0+OD_N-1}"

# ===== 2. 门店可售明细 =====
ws=wb.create_sheet(SM)
ws.cell(1,1,f"{ENTITY} · 门店可售率周度明细（{MON_START.isoformat()}~{MON_END.isoformat()}）").font=TF; ws.merge_cells("A1:R1")
sh=["单元编号","单元名称","区域","渠道类型","需求系数","经营面积(㎡)","应在架SKU数","可售SKU数","断货SKU数","预售SKU数","可售率","断货率","门店断货损失(元)","可售率档","损失档","预警编码","预警等级","预警标记"]
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,sid in enumerate(STORE_ORDER):
    r=4+i; m=STORE_MET[sid]; st=STORE[sid]
    vals=[sid,
      (f"=VLOOKUP($A{r},'{SNAP}'!$A${ST_D0}:$F${ST_D0+ST_N-1},2,FALSE)",st["name"]),
      (f"=VLOOKUP($A{r},'{SNAP}'!$A${ST_D0}:$F${ST_D0+ST_N-1},3,FALSE)",st["region"]),
      (f"=VLOOKUP($A{r},'{SNAP}'!$A${ST_D0}:$F${ST_D0+ST_N-1},4,FALSE)",st["channel"]),
      (f"=VLOOKUP($A{r},'{SNAP}'!$A${ST_D0}:$F${ST_D0+ST_N-1},5,FALSE)",float(st["coef"])),
      (f"=VLOOKUP($A{r},'{SNAP}'!$A${ST_D0}:$F${ST_D0+ST_N-1},6,FALSE)",st["area"] if st["area"] else "—"),
      (f'=COUNTIF({PAIR_A},A{r})',m["g"]),
      (f'=COUNTIFS({PAIR_A},A{r},{PAIR_N},1)',m["sell"]),
      (f'=COUNTIFS({PAIR_A},A{r},{PAIR_O},1)',m["oos"]),
      (f'=COUNTIFS({PAIR_A},A{r},{PAIR_P},1)',m["pre"]),
      (f'=H{r}/MAX(G{r},1)',m["rate"]),
      (f'=I{r}/MAX(G{r},1)',m["orate"]),
      (f'=SUMIFS({EV_M},{EV_C},A{r})',float(m["loss"])),
      (f'=IF(K{r}<0.9,3,IF(K{r}<0.95,2,IF(K{r}<0.97,1,0)))',m["lvl_rate"]),
      (f'=IF(M{r}>=20000,3,IF(M{r}>=8000,2,IF(M{r}>=3000,1,0)))',m["lvl_loss"]),
      (f'=MAX(N{r},O{r})',m["code"]),
      (f'=IF(P{r}=3,"红色",IF(P{r}=2,"橙色",IF(P{r}=1,"黄色","正常")))',m["level"]),
      (f'=IF(P{r}>0,1,0)',1 if m["code"]>0 else 0)]
    fmts={5:'0.00',6:INT,11:PCT6,12:PCT6,13:NUM2,14:INT,15:INT,16:INT,18:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,26,10,14,12,12,12,12,12,12,12,12,16,12,10,10,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 3. SKU断货分析 =====
ws=wb.create_sheet(SK)
ws.cell(1,1,f"{ENTITY} · SKU断货分析（{len(SKU_ORDER)}个SKU）").font=TF; ws.merge_cells("A1:AG1")
kh=["SKU编号","品类","商品名","适用范围","ABC等级","商品状态","售价(元)","单店日均销量","采购周期(天)","最小起订量","适用门店数","断货门店数","SKU断货率","断货损失金额(元)","断货损失销量(件)","采购断供数","物流延误数","促销备货不足数","动销超预期数","系统未同步数","门店盘点差异数","主根因","预警编码","预警等级","断货门店系数合计","断货门店库存合计","在途数量合计","覆盖需求量(件)","建议补货量(件)","责任人","整改动作","断货SKU标记","预警标记"]
for j,h in enumerate(kh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
SKU_R0=4
for i,skid in enumerate(SKU_ORDER):
    r=SKU_R0+i; sk=SKU[skid]; m=SKU_MET[skid]
    rc=m["rc"]
    maxrc=max(rc.values()) if m["oos"]>0 else 0
    root_formula=f'=IF(L{r}=0,"无断货",IF(P{r}=MAX(P{r}:U{r}),"采购断供",IF(Q{r}=MAX(P{r}:U{r}),"物流延误",IF(R{r}=MAX(P{r}:U{r}),"促销备货不足",IF(S{r}=MAX(P{r}:U{r}),"动销超预期",IF(T{r}=MAX(P{r}:U{r}),"系统未同步上架","门店盘点差异"))))))'
    vals=[skid,
      (f"=VLOOKUP($A{r},{MU_TBL},2,FALSE)",sk["cat"]),
      (f"=VLOOKUP($A{r},{MU_TBL},3,FALSE)",sk["name"]),
      (f"=VLOOKUP($A{r},{MU_TBL},4,FALSE)",sk["scope"]),
      (f"=VLOOKUP($A{r},{MU_TBL},5,FALSE)",sk["abc"]),
      (f"=VLOOKUP($A{r},{MU_TBL},10,FALSE)",sk["status"]),
      (f"=VLOOKUP($A{r},{MU_TBL},6,FALSE)",float(sk["price"])),
      (f"=VLOOKUP($A{r},{MU_TBL},7,FALSE)",float(sk["daily"])),
      (f"=VLOOKUP($A{r},{MU_TBL},8,FALSE)",sk["lead"]),
      (f"=VLOOKUP($A{r},{MU_TBL},9,FALSE)",int(sk["moq"])),
      (f'=COUNTIF({PAIR_E},$A{r})',m["stores"]),
      (f'=COUNTIFS({EV_D},$A{r})',m["oos"]),
      (f'=L{r}/MAX(K{r},1)',m["rate"]),
      (f'=SUMIFS({EV_M},{EV_D},$A{r})',float(m["loss"])),
      (f'=SUMIFS({EV_L},{EV_D},$A{r})',float(m["lossq"])),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"采购断供")',rc["采购断供"]),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"物流延误")',rc["物流延误"]),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"促销备货不足")',rc["促销备货不足"]),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"动销超预期")',rc["动销超预期"]),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"系统未同步上架")',rc["系统未同步上架"]),
      (f'=COUNTIFS({EV_D},$A{r},{EV_J},"门店盘点差异")',rc["门店盘点差异"]),
      (root_formula,m["root"]),
      (f'=MAX(IF(N{r}>=30000,3,IF(N{r}>=10000,2,IF(N{r}>0,1,0))),IF(L{r}>=10,3,IF(L{r}>=5,2,IF(L{r}>=1,1,0))))',m["w"]),
      (f'=IF(W{r}=3,"红色",IF(W{r}=2,"橙色",IF(W{r}=1,"黄色","正常")))',m["level"]),
      (f'=SUMIFS({PAIR_M},{PAIR_E},$A{r},{PAIR_O},1)',float(m["coef_oos"])),
      (f'=SUMIFS({PAIR_K},{PAIR_E},$A{r},{PAIR_O},1)',m["stock_oos"]),
      (f'=SUMIFS({OD_C},{OD_B},$A{r},{OD_F},"在途")',float(m["transit"])),
      (f'=ROUND(H{r}*Y{r}*(I{r}+3)/7,0)',m["cover"]),
      (f'=IF(F{r}="已下架",0,IF(AB{r}-Z{r}-AA{r}<=0,0,IF(AB{r}-Z{r}-AA{r}<J{r},J{r},ROUND(AB{r}-Z{r}-AA{r},0))))',m["sugg"]),
      (f'=IF(V{r}="采购断供","供应链专员",IF(V{r}="物流延误","物流专员",IF(V{r}="促销备货不足","商品运营专员",IF(V{r}="动销超预期","需求计划专员",IF(V{r}="系统未同步上架","系统运维专员",IF(V{r}="门店盘点差异","门店店长","—"))))))',{"采购断供":"供应链专员","物流延误":"物流专员","促销备货不足":"商品运营专员","动销超预期":"需求计划专员","系统未同步上架":"系统运维专员","门店盘点差异":"门店店长","无断货":"—"}[m["root"]]),
      (f'=IF(V{r}="采购断供","启动供应商交期确认与插单申请；评估替代供应商；同步调整到货排期",IF(V{r}="物流延误","联系仓配核查在途批次；调整到货排期并同步门店预售",IF(V{r}="促销备货不足","按大促备货模型重算安全库存；补充活动库存并复盘预测",IF(V{r}="动销超预期","上调需求预测并触发临时补货；关注连带需求SKU",IF(V{r}="系统未同步上架","修复库存同步接口；核对系统账与实物账",IF(V{r}="门店盘点差异","门店盘点核查并修正库存账；排查收货/损耗流程","维持正常补货节奏"))))))',
       {"采购断供":"启动供应商交期确认与插单申请；评估替代供应商；同步调整到货排期","物流延误":"联系仓配核查在途批次；调整到货排期并同步门店预售","促销备货不足":"按大促备货模型重算安全库存；补充活动库存并复盘预测","动销超预期":"上调需求预测并触发临时补货；关注连带需求SKU","系统未同步上架":"修复库存同步接口；核对系统账与实物账","门店盘点差异":"门店盘点核查并修正库存账；排查收货/损耗流程","无断货":"维持正常补货节奏"}[m["root"]]),
      (f'=IF(L{r}>0,1,0)',1 if m["oos"]>0 else 0),
      (f'=IF(W{r}>0,1,0)',1 if m["w"]>0 else 0)]
    fmts={7:NUM2,8:'0.0',9:INT,10:INT,11:INT,12:INT,13:PCT6,14:NUM2,15:NUM2,16:INT,17:INT,18:INT,19:INT,20:INT,21:INT,25:'0.00',26:INT,27:INT,28:INT,29:INT,32:INT,33:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
SKU_E0,R_E1=SKU_R0,SKU_R0+len(SKU_ORDER)-1  # SKU数据 r4-r43
SKUL=f"'{SK}'!$L${SKU_E0}:$L${R_E1}"; SKUN=f"'{SK}'!$N${SKU_E0}:$N${R_E1}"; SKUV=f"'{SK}'!$V${SKU_E0}:$V${R_E1}"
SKUA=f"'{SK}'!$A${SKU_E0}:$A${R_E1}"; SKUB=f"'{SK}'!$B${SKU_E0}:$B${R_E1}"; SKUC=f"'{SK}'!$C${SKU_E0}:$C${R_E1}"
SKUW=f"'{SK}'!$W${SKU_E0}:$W${R_E1}"; SKUAD=f"'{SK}'!$AD${SKU_E0}:$AD${R_E1}"; SKUAF=f"'{SK}'!$AF${SKU_E0}:$AF${R_E1}"; SKUAG=f"'{SK}'!$AG${SKU_E0}:$AG${R_E1}"
autowidth(ws,[12,14,24,12,10,12,12,14,12,12,12,12,12,16,14,12,12,14,14,14,14,16,10,10,14,14,14,14,12,14,60,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 4. 断货事件与损失明细 =====
ws=wb.create_sheet(EV)
ws.cell(1,1,f"{ENTITY} · 断货事件与损失测算明细（{len(EVENTS)}条）").font=TF; ws.merge_cells("A1:N1")
eh=["事件ID","发现日期","单元编号","SKU编号","品类","断货类型","断货天数","日均需求(件/天)","单价(元)","原因码","发现方式","损失销量(件)","损失金额(元)","损失档"]
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,e in enumerate(EVENTS):
    r=4+i
    vals=[e["eid"],e["fdate"],e["store"],e["sku"],e["cat"],e["otype"],e["days"],float(e["daily"]),float(e["price"]),e["reason"],e["method"],
          (f'=ROUND(H{r}*G{r},2)',float(e["loss_qty"])),
          (f'=ROUND(L{r}*I{r},2)',float(e["loss_amt"])),
          (f'=IF(M{r}>=30000,3,IF(M{r}>=10000,2,IF(M{r}>0,1,0)))',3 if e["loss_amt"]>=30000 else 2 if e["loss_amt"]>=10000 else 1 if e["loss_amt"]>0 else 0)]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==2 else '0.00' if j in (8,) else NUM2 if j in (9,12,13) else INT if j in (7,14) else None)
EV_E0=4; EV_E1=3+len(EVENTS)
EV_A=f"'{EV}'!$A${EV_E0}:$A${EV_E1}"; EV_ID=f"'{EV}'!$A${EV_E0}:$A${EV_E1}"
autowidth(ws,[12,14,12,12,14,14,12,16,12,18,16,14,16,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 5. 根因分类与整改 =====
ws=wb.create_sheet(RC)
ws.cell(1,1,f"{ENTITY} · 断货根因分类与整改汇总（SKU主根因归集口径）").font=TF; ws.merge_cells("A1:H1")
rh=["主根因","主根因SKU数","断货门店对数","损失金额合计(元)","占断货SKU比","主责岗位","整改动作","整改SLA(天)"]
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ACT={"采购断供":("供应链专员","启动供应链端交期确认与插单申请；评估替代供应商；同步调整到货排期",3),
     "物流延误":("物流专员","联系仓配核查在途批次；调整到货排期并同步门店预售",5),
     "促销备货不足":("商品运营专员","按大促备货模型重算安全库存；补充活动库存并复盘预测",7),
     "动销超预期":("需求计划专员","上调需求预测并触发临时补货；关注连带需求SKU",7),
     "系统未同步上架":("系统运维专员","修复库存同步接口；核对系统账与实物账",3),
     "门店盘点差异":("门店店长","门店盘点核查并修正库存账；排查收货/损耗流程",5)}
reason_rows={r:[sk for sk in SKU_ORDER if SKU_MET[sk]["root"]==r] for r in REASONS}
for i,rname in enumerate(REASONS):
    r=4+i; ids=reason_rows[rname]; m_cnt=len(ids)
    pairs_cnt=sum(SKU_MET[s]["oos"] for s in ids); loss=sum((SKU_MET[s]["loss"] for s in ids),money(0))
    owner,act,sla=ACT[rname]
    vals=[rname,(f'=COUNTIFS({SKUV},A{r})',m_cnt),(f'=SUMIFS({SKUL},{SKUV},A{r})',pairs_cnt),(f'=SUMIFS({SKUN},{SKUV},A{r})',float(loss)),
          (f'=B{r}/$B$10',m_cnt/OOS_SKU_COUNT if OOS_SKU_COUNT else 0),owner,act,sla]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==5 else NUM2 if j==4 else INT if j in (2,3,8) else None)
put(ws,10,1,"合计",bold=True)
put(ws,10,2,("=SUM(B4:B9)",OOS_SKU_COUNT),fmt=INT,bold=True); put(ws,10,3,("=SUM(C4:C9)",OOS_T),fmt=INT,bold=True)
put(ws,10,4,("=SUM(D4:D9)",float(TOTAL_LOSS)),fmt=NUM2,bold=True); put(ws,10,5,("=SUM(E4:E9)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,12,j,h,bold=True,fill=HDR)
rchecks=[
 ("主根因SKU闭合","=B10",OOS_SKU_COUNT,"=COUNTIF('"+SK+"'!$AF$4:$AF$43,1)",OOS_SKU_COUNT,"断货SKU数=有断货SKU；无断货SKU主根因=无断货不计入"),
 ("断货门店对闭合","=C10",OOS_T,"=SUM('数据快照'!$O$61:$O$303)",OOS_T,"SKU级断货门店数合计=在架断货标记合计"),
 ("损失金额闭合","=D10",float(TOTAL_LOSS),"=SUM("+EV_M+")",float(TOTAL_LOSS),"根因汇总=事件台账损失合计"),
 ("占比闭合","=E10",1.0,"=1",1.0,"六类主根因占比合计=100%"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(rchecks):
    r=13+i
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0),fmt=NUM2); put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
put(ws,18,1,"口径说明",bold=True)
put(ws,19,1,"SKU级主根因=该SKU断货事件中原因码计数最多者，并列时按采购断供>物流延误>促销备货不足>动销超预期>系统未同步上架>门店盘点差异取先；SKU级门店对数与损失按主根因归集，事件级原因分布见SKU断货分析与断货事件与损失明细。")
ws.merge_cells("A19:H19")
autowidth(ws,[18,14,16,18,14,16,72,12]); wrap_all(ws,1)

# ===== 6. 分级预警清单 =====
ws=wb.create_sheet(AL)
ws.cell(1,1,f"{ENTITY} · 分级预警清单（门店{len(STORE_ALERT)}项+SKU{len(SKU_ALERT)}项）").font=TF; ws.merge_cells("A1:J1")
ah=["预警对象类型","对象编号","对象名称","预警等级","核心指标值","指标口径","建议动作","责任人","责任岗位","整改SLA(天)"]
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
alert_rows=[]
for sid in STORE_ORDER:
    m=STORE_MET[sid]
    if m["code"]>0:
        alert_rows.append(("门店",sid,4+STORE_ORDER.index(sid),m))
for skid in SKU_ORDER:
    m=SKU_MET[skid]
    if m["w"]>0:
        alert_rows.append(("SKU",skid,SKU_E0+SKU_ORDER.index(skid),m))
ACT_STORE={3:"立即启动断货SKU清单核查与紧急补货；24小时内恢复可售率≥95%",2:"限期补货并核查断货SKU；72小时内恢复可售率≥95%",1:"纳入周度关注清单；复查补货节奏与库存水位"}
SLA_L={3:3,2:7,1:14}
for i,(typ,oid,srow,m) in enumerate(alert_rows):
    r=4+i
    if typ=="门店":
        code=m["code"]
        vals=[typ,oid,(f"='门店可售明细'!B{srow}",STORE[oid]["name"]),
              (f"='门店可售明细'!Q{srow}",m["level"]),(f"='门店可售明细'!K{srow}",m["rate"]),
              "门店可售率（可售SKU÷应在架SKU）",ACT_STORE[code],"区域运营经理","按预警等级",SLA_L[code]]
    else:
        code=m["w"]
        root=m["root"]
        vals=[typ,oid,(f"='SKU断货分析'!C{srow}",SKU[oid]["name"]),
              (f"='SKU断货分析'!X{srow}",m["level"]),(f"='SKU断货分析'!N{srow}",float(m["loss"])),
              "SKU断货损失金额（元）","启动"+({"采购断供":"供应链端交期确认与插单","物流延误":"仓配在途批次核查","促销备货不足":"大促备货模型重算","动销超预期":"需求预测上调与临时补货","系统未同步上架":"库存同步接口修复","门店盘点差异":"门店盘点核查与账实修正"}[root])+"；建议补货量"+str(m["sugg"])+"件",
              (f"='SKU断货分析'!AD{srow}",{"采购断供":"供应链专员","物流延误":"物流专员","促销备货不足":"商品运营专员","动销超预期":"需求计划专员","系统未同步上架":"系统运维专员","门店盘点差异":"门店店长","无断货":"—"}[root]),
              "按SKU主根因",SLA_L[code]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=PCT6 if j==5 and typ=="门店" else NUM2 if j==5 else INT if j==10 else None)
AL_N0=4; AL_N1=3+len(alert_rows)
AL_A=f"'{AL}'!$A${AL_N0}:$A${AL_N1}"; AL_B=f"'{AL}'!$B${AL_N0}:$B${AL_N1}"
autowidth(ws,[14,12,30,10,16,30,72,14,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 7. 监控总览 =====
ws=wb.create_sheet("监控总览")
ws.cell(1,1,f"{ENTITY} · 全渠道门店可售率周度监控报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"监控周期",f"{MON_START.isoformat()}~{MON_END.isoformat()}",None),(4,"出数时点",DATA_CUTOFF,None),
 (5,"监控门店数",("=COUNTA('门店可售明细'!$A$4:$A$13)",10),INT),(6,"SKU总数",("=COUNTA('"+SNAP+"'!$A$18:$A$57)",40),INT),
 (7,"在售SKU数",("=COUNTIF('"+SNAP+"'!$J$18:$J$57,\"在售\")",36),INT),(8,"已下架SKU数",("=COUNTIF('"+SNAP+"'!$J$18:$J$57,\"已下架\")",4),INT),
 (9,"应在架记录数",("=COUNTA('"+SNAP+"'!$A$61:$A$303)",TOTAL_PAIRS),INT),
 (10,"全渠道可售率",("=SUM('"+SNAP+"'!$N$61:$N$303)/COUNTA('"+SNAP+"'!$A$61:$A$303)",SELL_T/TOTAL_PAIRS),PCT6),
 (11,"全渠道断货率",("=SUM('"+SNAP+"'!$O$61:$O$303)/COUNTA('"+SNAP+"'!$A$61:$A$303)",OOS_T/TOTAL_PAIRS),PCT6),
 (12,"预售中记录数",("=SUM('"+SNAP+"'!$P$61:$P$303)",PRE_T),INT),
 (13,"断货事件数",("=COUNTA('"+EV+"'!$A$4:$A$25)",len(EVENTS)),INT),
 (14,"断货SKU数",("=COUNTIF('"+SK+"'!$AF$4:$AF$43,1)",OOS_SKU_COUNT),INT),
 (15,"断货损失金额合计(元)",("=SUM('"+EV+"'!$M$4:$M$25)",float(TOTAL_LOSS)),NUM2),
 (16,"预警门店数",("=COUNTIF('"+SM+"'!$R$4:$R$13,1)",len(STORE_ALERT)),INT),
 (17,"预警SKU数",("=COUNTIF('"+SK+"'!$AG$4:$AG$43,1)",len(SKU_ALERT)),INT),
 (18,"预警清单总数",("=COUNTA("+AL_B+")",len(alert_rows)),INT),
 (19,"补货订单数",("=COUNTA("+OD_A+")",len(ORDERS)),INT),
 (20,"在途补货数量(件)",("=SUMIF("+OD_F+",\"在途\","+OD_C+")",float(sum((o["qty"] for o in ORDERS if o["status"]=="在途"),D(0)))),INT),
]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,22,1,"预警等级分布",bold=True)
for j,h in enumerate(["层级","门店数","SKU数","说明"],1): put(ws,23,j,h,bold=True,fill=HDR)
lv_rows=[("红色",3),("橙色",2),("黄色",1),("正常",0)]
for i,(lv,code) in enumerate(lv_rows):
    r=24+i
    put(ws,r,1,lv)
    put(ws,r,2,(f"=COUNTIF('{SM}'!$Q$4:$Q$13,\"{lv}\")",sum(1 for m in STORE_MET.values() if m["code"]==code)),fmt=INT)
    put(ws,r,3,(f"=COUNTIF('{SK}'!$X$4:$X$43,\"{lv}\")",sum(1 for m in SKU_MET.values() if m["w"]==code)),fmt=INT)
    put(ws,r,4,"门店含正常档；SKU正常档含无断货SKU（在售无断货+已下架），预警清单仅列示有断货SKU")
put(ws,28,1,"口径",bold=True); put(ws,29,1,"可售率=可售SKU÷应在架SKU；断货=缺货下架或在售0库存；预售中不计可售不计断货；分级预警取可售率档/损失档（门店）与损失档/覆盖档（SKU）的较高者；金额Decimal+ROUND_HALF_UP两位，百分比6位小数。")
ws.merge_cells("A29:F29")
autowidth(ws,[26,20,60]); wrap_all(ws,1)

# ===== 8. 勾稽校验 =====
ws=wb.create_sheet(CK)
ws.cell(1,1,f"{ENTITY} · 勾稽校验表").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("应在架记录闭合","=COUNTA('"+SNAP+"'!$A$61:$A$303)",TOTAL_PAIRS,"=SUM('"+SM+"'!$G$4:$G$13)",TOTAL_PAIRS,"在架记录数=门店应在架SKU数合计"),
 ("可售+断货+预售闭合","=SUM('"+SNAP+"'!$N$61:$N$303)+SUM('"+SNAP+"'!$O$61:$O$303)+SUM('"+SNAP+"'!$P$61:$P$303)",TOTAL_PAIRS,"=COUNTA('"+SNAP+"'!$A$61:$A$303)",TOTAL_PAIRS,"三类状态互斥且覆盖全部应在架记录"),
 ("断货事件闭合","=COUNTA('"+EV+"'!$A$4:$A$25)",len(EVENTS),"=SUM('"+SNAP+"'!$O$61:$O$303)",OOS_T,"断货事件数=在架断货标记合计"),
 ("断货SKU数闭合","=COUNTIF('"+SK+"'!$AF$4:$AF$43,1)",OOS_SKU_COUNT,"=COUNTIF('"+SK+"'!$AG$4:$AG$43,1)",len(SKU_ALERT),"断货SKU数=预警SKU数（断货必预警）"),
 ("损失金额闭合（事件=SKU）","=SUM('"+EV+"'!$M$4:$M$25)",float(TOTAL_LOSS),"=SUM("+SKUN+")",float(TOTAL_LOSS),"事件损失合计=SKU损失合计"),
 ("损失金额闭合（SKU=门店）","=SUM("+SKUN+")",float(TOTAL_LOSS),"=SUM('"+SM+"'!$M$4:$M$13)",float(TOTAL_LOSS),"SKU损失合计=门店损失合计"),
 ("预警门店数闭合","=COUNTIF('"+SM+"'!$R$4:$R$13,1)",len(STORE_ALERT),"=COUNTIF("+AL_A+",\"门店\")",sum(1 for t,_,_,_ in alert_rows if t=="门店"),"门店预警标记数=预警清单门店行数"),
 ("预警SKU数闭合","=COUNTIF('"+SK+"'!$AG$4:$AG$43,1)",len(SKU_ALERT),"=COUNTIF("+AL_A+",\"SKU\")",sum(1 for t,_,_,_ in alert_rows if t=="SKU"),"SKU预警标记数=预警清单SKU行数"),
 ("预警清单总数闭合","=COUNTA("+AL_B+")",len(alert_rows),"="+str(len(STORE_ALERT))+"+"+str(len(SKU_ALERT)),len(alert_rows),"预警清单=门店预警+SKU预警"),
 ("在途数量闭合","=SUM('"+SK+"'!$AA$4:$AA$43)",float(sum((m["transit"] for m in SKU_MET.values()),D(0))),"=SUMIF("+OD_F+",\"在途\","+OD_C+")",float(sum((o["qty"] for o in ORDERS if o["status"]=="在途"),D(0))),"SKU在途合计=订单在途合计"),
 ("订单数量闭合","=SUMIF("+OD_F+",\"在途\","+OD_C+")+SUMIF("+OD_F+",\"已到货\","+OD_C+")+SUMIF("+OD_F+",\"待审核\","+OD_C+")",int(sum((o["qty"] for o in ORDERS),D(0))),"=SUM("+OD_C+")",int(sum((o["qty"] for o in ORDERS),D(0))),"三态数量合计=订单数量合计（件）"),
 ("SKU总数闭合","=COUNTIF('"+SNAP+"'!$J$18:$J$57,\"在售\")+COUNTIF('"+SNAP+"'!$J$18:$J$57,\"已下架\")",40,"=COUNTA('"+SK+"'!$A$4:$A$43)",40,"SKU主数据=SKU分析行数"),
 ("门店数闭合","=COUNTA('"+SM+"'!$A$4:$A$13)",10,"=COUNTA('"+SNAP+"'!$A$5:$A$14)",10,"门店明细=快照门店块"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks):
    r=4+i
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=NUM2); put(ws,r,3,(rf,rv),fmt=NUM2)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},2)",0),fmt=NUM2); put(ws,r,5,(f'=IF(ABS(D{r})<0.005,"通过","失败")',"通过")); put(ws,r,6,note)
put(ws,19,1,"说明",bold=True)
put(ws,20,1,"订单数量闭合按件数口径：在途+已到货+待审核数量合计=订单数量合计；订单数（单）见监控总览。")
ws.merge_cells("A20:F20")
autowidth(ws,[26,18,18,12,10,64]); wrap_all(ws,1)

# ---------------- 回读校验 ----------------
name="全渠道门店可售率周度监控报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# XML cache presence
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

# ---------------- stats / spec / docs ----------------
ids_text=lambda pred:"、".join(s for s in STORE_ORDER if pred(STORE_MET[s]))
sku_ids_text=lambda pred:"、".join(s for s in SKU_ORDER if pred(SKU_MET[s]))
reason_dist={r:sum(1 for s in SKU_ORDER if SKU_MET[s]["root"]==r) for r in REASONS}
CLOSURE_DIFFS={
 "pair_total":sum(STORE_MET[s]["g"] for s in STORE_ORDER)-TOTAL_PAIRS,
 "sellable_total":sum(STORE_MET[s]["sell"] for s in STORE_ORDER)-SELL_T,
 "oos_total":sum(STORE_MET[s]["oos"] for s in STORE_ORDER)-OOS_T+sum(SKU_MET[s]["oos"] for s in SKU_ORDER)-OOS_T,
 "presale_total":sum(STORE_MET[s]["pre"] for s in STORE_ORDER)-PRE_T,
 "loss_store_sku":float(sum((m["loss"] for m in STORE_MET.values()),money(0))-TOTAL_LOSS),
 "loss_event_sku":float(TOTAL_LOSS-sum((m["loss"] for m in SKU_MET.values()),money(0))),
 "oos_sku_count":OOS_SKU_COUNT-sum(1 for s in SKU_ORDER if SKU_MET[s]["oos"]>0),
 "reason_partition":sum(reason_dist.values())-OOS_SKU_COUNT,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。"
roles="门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师"
ability_options="可售率口径计算 ||| 可售SKU判定与状态过滤 ||| 断货SKU识别与断货率统计 ||| 断货损失估算与分级预警 ||| 根因分类与补货整改建议输出"

rate_all=SELL_T/TOTAL_PAIRS; oos_all=OOS_T/TOTAL_PAIRS
store_lvl=Counter(m["level"] for m in STORE_MET.values())
sku_lvl=Counter(m["level"] for m in SKU_MET.values() if m["oos"]>0)
store_rate_sorted=sorted(STORE_ORDER,key=lambda s:(-STORE_MET[s]["rate"],s))
store_rate_text="、".join(f"{s}（{pct6(STORE_MET[s]['rate'])}，{STORE_MET[s]['level']}）" for s in store_rate_sorted)
escalated=[s for s in STORE_ORDER if STORE_MET[s]["lvl_loss"]>STORE_MET[s]["lvl_rate"]]
escalation_text=("；损失档升级："+"、".join(f"{s}（损失{STORE_MET[s]['loss']:.2f}元）" for s in escalated)+"可售率档为橙色/黄色但损失档抬升") if escalated else ""
root_top=max(reason_dist.items(),key=lambda x:x[1])

prompt=f"""你是{ENTITY}全渠道运营中心的门店运营经理。{MON_START.isoformat()}至{MON_END.isoformat()}为本监控周（双11后首个完整周度周期），需对全渠道10个销售单元（6家线下门店+4个线上旗舰店）的在售SKU做可售率周度监控，输出《全渠道门店可售率周度监控报告.xlsx》，供区域运营例会、断货整改与补货排期使用。

现提供：附件01监控任务书与口径规则（可售率/断货/预售判定、分级预警阈值、根因分类与补货测算规则）；附件02 SKU主数据与商品状态（40个SKU，36在售+4已下架，含适用范围/ABC/售价/单店日均销量/采购周期/最小起订量）；附件03门店与SKU在架库存台账（10个销售单元主数据+{TOTAL_PAIRS}条应在架记录，含上架状态/期末库存/本周销量/日均需求/门店需求系数）；附件04断货事件台账（{len(EVENTS)}条断货事件，含断货类型/断货天数/日均需求/单价/原因码/发现方式）；附件05补货订单与到货排期（{len(ORDERS)}张SKU级采购单，含在途/已到货/待审核状态）。

请完成：①按口径逐条判定{TOTAL_PAIRS}条在架记录的可售/断货/预售状态（可售=在售且库存≥1；断货=缺货下架或在售0库存；预售中不计可售不计断货），核对可售+断货+预售=应在架闭合；②汇总门店维度应在架/可售/断货/预售SKU数、可售率、断货率与门店断货损失；③按断货事件复算损失销量=日均需求×断货天数、损失金额=损失销量×单价，归集SKU维度断货门店数、断货率、损失金额与原因码分布；④分级预警：门店取可售率档与损失档较高者，SKU取损失档与断货门店覆盖档较高者，输出红/橙/黄/正常清单；⑤根因分类：SKU主根因=断货事件原因码众数（并列按采购断供>物流延误>促销备货不足>动销超预期>系统未同步上架>门店盘点差异取先），输出责任人、整改动作与SLA；⑥补货建议：覆盖需求量=单店日均销量×断货门店需求系数合计×(采购周期+3)÷7，建议补货量=max(最小起订量,覆盖需求量-断货门店期末库存合计-在途数量合计)，缺口≤0为0；⑦完成计数、断货、损失、预警、补货与订单勾稽，所有勾稽差为0。

注意：本题只做周度监控与整改建议，不执行实际补货下单、不调整价格、不下架商品。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；{TOTAL_PAIRS}条在架记录、{len(EVENTS)}条断货事件、{len(ORDERS)}张补货订单的计数必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《全渠道门店可售率周度监控报告》目标结论
（{ENTITY} · 监控周期{MON_START.isoformat()}~{MON_END.isoformat()} · 出数{DATA_CUTOFF}）

一、总体结论
10个销售单元、40个SKU（在售36+已下架4）形成{TOTAL_PAIRS}条应在架记录。可售{SELL_T}条、断货{OOS_T}条、预售中{PRE_T}条，三类闭合。全渠道可售率{pct6(rate_all)}、断货率{pct6(oos_all)}；断货事件{len(EVENTS)}条、涉及断货SKU{OOS_SKU_COUNT}个，断货损失金额合计{TOTAL_LOSS:.2f}元。

二、门店可售率
可售率从高到低：{store_rate_text}。门店预警分布：红色{store_lvl["红色"]}家、橙色{store_lvl["橙色"]}家、黄色{store_lvl["黄色"]}家、正常{store_lvl["正常"]}家{escalation_text}。

三、断货与损失
断货事件{len(EVENTS)}条中显性断货{sum(1 for e in EVENTS if e["otype"]=="显性断货")}条、隐性断货{sum(1 for e in EVENTS if e["otype"]=="隐性断货")}条。损失金额TOP SKU：P-001菁英幼崽奶粉3段约{SKU_MET["P-001"]["loss"]:.2f}元（采购断供，3店）、P-003有机婴儿奶粉1段约{SKU_MET["P-003"]["loss"]:.2f}元（物流延误，2店）、P-008云感纸尿裤NB码约{SKU_MET["P-008"]["loss"]:.2f}元（采购断供，3店）。SKU预警：红色{sku_lvl["红色"]}个、橙色{sku_lvl["橙色"]}个、黄色{sku_lvl["黄色"]}个。

四、根因与整改
主根因分布：采购断供{reason_dist["采购断供"]}个SKU、物流延误{reason_dist["物流延误"]}个、促销备货不足{reason_dist["促销备货不足"]}个、动销超预期{reason_dist["动销超预期"]}个、系统未同步上架{reason_dist["系统未同步上架"]}个、门店盘点差异{reason_dist["门店盘点差异"]}个；并列判例P-027（物流延误1票+门店盘点差异1票）按优先级归物流延误。各根因对应供应链/物流/商品运营/需求计划/系统运维/门店店长责任与3~7天SLA。

五、补货建议
按覆盖需求量-断货门店库存-在途数量测算建议补货量：P-001建议{SKU_MET["P-001"]["sugg"]}件、P-003建议{SKU_MET["P-003"]["sugg"]}件、P-008建议{SKU_MET["P-008"]["sugg"]}件；在途订单{len([o for o in ORDERS if o["status"]=="在途"])}张合计{sum((o["qty"] for o in ORDERS if o["status"]=="在途"),0)}件已计入抵扣。已下架SKU不建议补货，缺口≤0的SKU建议量为0。

六、交付要求
交付物含8张工作表：数据快照（门店/SKU主数据+在架记录判定复算+补货订单）、门店可售明细、SKU断货分析、断货事件与损失明细、根因分类与整改、分级预警清单、监控总览、勾稽校验。校验表须闭合{TOTAL_PAIRS}条在架记录、{len(EVENTS)}条断货事件、{len(ORDERS)}张订单、{OOS_SKU_COUNT}个断货SKU、损失{TOTAL_LOSS:.2f}元、预警{len(alert_rows)}项，所有勾稽差为0。"""

steps=[
 f"锁定口径：监控周期{MON_START.isoformat()}~{MON_END.isoformat()}，出数{DATA_CUTOFF}；可售=在售且库存≥1，断货=缺货下架或在售0库存，预售中不计可售不计断货；预警阈值、根因优先级与补货公式以附件01为准。",
 f"复算可售判定：对{TOTAL_PAIRS}条在架记录逐条判定可售/断货/预售，核对可售{SELL_T}+断货{OOS_T}+预售{PRE_T}={TOTAL_PAIRS}闭合，汇总门店与SKU两个维度的应在架/可售/断货/预售数。",
 f"识别断货与测算损失：按断货事件台账复算损失销量=日均需求×断货天数、损失金额=损失销量×单价（Decimal+ROUND_HALF_UP两位），归集门店与SKU损失并核对事件数={len(EVENTS)}。",
 "分级预警：门店预警=MAX(可售率档,损失档)，可售率档<90%红/<95%橙/<97%黄/其余正常，损失档≥20000红/≥8000橙/≥3000黄；SKU预警=MAX(损失档≥30000红/≥10000橙/>0黄,覆盖档断货门店≥10红/≥5橙/≥1黄)。",
 "根因分类与补货：SKU主根因=断货事件原因码众数并列按既定优先级取先；覆盖需求量=单店日均销量×断货门店需求系数合计×(采购周期+3)÷7，建议补货量=max(最小起订量,覆盖需求量-断货门店期末库存-在途数量)，缺口≤0为0，输出责任人/整改动作/SLA。",
 f"编制报告与闭合：输出数据快照、门店明细、SKU分析、事件损失、根因整改、预警清单、总览与勾稽校验8表；复核{TOTAL_PAIRS}条记录、{len(EVENTS)}条事件、{len(ORDERS)}张订单、{OOS_SKU_COUNT}个断货SKU、损失{TOTAL_LOSS:.2f}元、预警{len(alert_rows)}项及全部勾稽差为0。",
]

rubrics=[
 ["可售率口径计算完整正确","须按附件01口径逐条判定{TOTAL_PAIRS}条在架记录：应在架=在售SKU∩适用范围覆盖单元，已下架SKU不参与；可售率=可售÷应在架，全渠道可售率{pct6(rate_all)}、断货率{pct6(oos_all)}","可售率是全渠道库存健康的核心指标，口径错误会导致全部下游结论失真","附件01可售率口径、附件03在架台账、交付物数据快照/门店可售明细",f"可售{SELL_T}+断货{OOS_T}+预售{PRE_T}={TOTAL_PAIRS}；全渠道可售率{pct6(rate_all)}，容差±0","允许调整列顺序或拆分区域/渠道视图，但分母与判定规则不得改变","把预售中计入可售或把已下架SKU计入应在架——口径错误"],
 ["可售SKU判定与状态过滤正确","上架状态∈{{在售,缺货下架,预售中}}与期末库存联合判定：在售∧库存≥1=可售，在售∧库存=0=隐性断货，缺货下架=显性断货，预售中单列","状态与库存必须联合判定，单看状态会把隐性断货漏掉，单看库存会把预售误判为断货","附件03在架台账、交付物数据快照判定复算列","{SELL_T}/{OOS_T}/{PRE_T}三类计数闭合，容差±0","允许增加库存天数/库龄等辅助列，但三类判定不得改变","只按上架状态判定可售、漏掉在售0库存，或把预售中计入断货——判定错误"],
 ["断货SKU识别与断货率统计正确","{len(EVENTS)}条断货事件须与在架断货标记一一对应；断货SKU={OOS_SKU_COUNT}个（{sku_ids_text(lambda m:m['oos']>0)}），断货率=断货门店数÷适用门店数","断货识别是损失估算与预警的输入，事件与标记不闭合则全链失真","附件04断货事件台账、交付物断货事件与损失明细/SKU断货分析",f"事件{len(EVENTS)}条=断货标记{OOS_T}条；断货SKU{OOS_SKU_COUNT}个，容差±0","允许按显性/隐性拆分统计，但总数与SKU归集必须一致","断货事件与在架标记数量不符、或把预售中误计为断货——识别错误"],
 ["断货损失估算正确","损失销量=日均需求×断货天数（2位），损失金额=损失销量×单价（Decimal+ROUND_HALF_UP两位）；日均需求=单店日均销量×门店需求系数","损失估算决定预警等级与整改优先级，舍入与系数口径必须一致","附件01损失口径、附件04事件台账、交付物断货事件与损失明细","损失合计{TOTAL_LOSS:.2f}元；P-001约{SKU_MET['P-001']['loss']:.2f}元、P-003约{SKU_MET['P-003']['loss']:.2f}元，金额容差±0.01","允许增加损失销量/金额分档，但公式与精度不得改变","用销售额替代损失或漏乘门店需求系数/单价——估算错误"],
 ["分级预警判定正确","门店预警=MAX(可售率档,损失档)：可售率<90%红/<95%橙/<97%黄/其余正常，损失≥20000红/≥8000橙/≥3000黄；SKU预警=MAX(损失档≥30000红/≥10000橙/>0黄,覆盖档断货门店≥10红/≥5橙/≥1黄)","分级预警把监控结论转化为行动优先级，取高规则避免低估风险","附件01预警分级规则、交付物门店可售明细/SKU断货分析/分级预警清单",f"门店预警{len(STORE_ALERT)}项（红{store_lvl['红色']}/橙{store_lvl['橙色']}/黄{store_lvl['黄色']}）、SKU预警{len(SKU_ALERT)}项，容差±0","允许调整预警清单排序，但等级判定规则不得改变","只用可售率定级忽略损失档、或SKU覆盖档/损失档取低者——预警错误"],
 ["根因分类正确","SKU主根因=断货事件原因码众数，并列按采购断供>物流延误>促销备货不足>动销超预期>系统未同步上架>门店盘点差异取先；{OOS_SKU_COUNT}个断货SKU全部归类","根因分类决定责任岗位与整改动作，众数+优先级保证唯一归类","附件01根因分类规则、交付物SKU断货分析/根因分类与整改","主根因分布：采购断供{reason_dist['采购断供']}/物流延误{reason_dist['物流延误']}/促销备货不足{reason_dist['促销备货不足']}/动销超预期{reason_dist['动销超预期']}/系统未同步上架{reason_dist['系统未同步上架']}/门店盘点差异{reason_dist['门店盘点差异']}，合计{OOS_SKU_COUNT}，容差±0","允许事件级原因分布另列，但SKU主根因必须唯一且符合优先级","把P-027并列票判给门店盘点差异、或根因合计≠断货SKU数——分类错误"],
 ["补货整改建议可执行","建议补货量=max(最小起订量,覆盖需求量-断货门店期末库存合计-在途数量合计)，覆盖需求量=单店日均销量×断货门店需求系数合计×(采购周期+3)÷7；缺口≤0为0，已下架不补","补货建议必须扣除在途与现货，避免重复下单；最小起订量为硬约束","附件01补货建议规则、附件05补货订单、交付物SKU断货分析","P-001建议{SKU_MET['P-001']['sugg']}件、P-003建议{SKU_MET['P-003']['sugg']}件、P-008建议{SKU_MET['P-008']['sugg']}件，容差±0件","允许增加到货排期建议，但测算公式与在途抵扣不得改变","不扣在途数量、已下架SKU仍给补货量、或缺口为负仍建议补货——建议错误"],
 ["统计闭合、舍入与精度正确","{TOTAL_PAIRS}条在架记录=可售{SELL_T}+断货{OOS_T}+预售{PRE_T}；{len(EVENTS)}条事件={OOS_T}条断货标记；损失{TOTAL_LOSS:.2f}元在事件/SKU/门店三层一致；预警{len(alert_rows)}项闭合；金额2位、百分比6位","周度监控报告必须可复算，勾稽差和精度直接影响补货与整改决策","附件05统计口径、交付物勾稽校验/监控总览","占比{pct6(rate_all)}/{pct6(oos_all)}；损失{TOTAL_LOSS:.2f}元；预警{len(alert_rows)}项；勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["断货损失结构与门店分布洞察","指出断货损失的结构性特征：如P-001/P-003两大单品贡献约{(SKU_MET['P-001']['loss']+SKU_MET['P-003']['loss'])/TOTAL_LOSS*100:.1f}%损失、采购断供类SKU损失集中、S-04单店4个断货SKU+1预售为最差门店、S-10全店零断货","洞察把监控底稿转化为经营决策，考察结构性归因而非罗列数字","交付物SKU断货分析/门店可售明细/监控总览","须引用具体SKU、门店、金额或占比，不得为空泛表述","允许其他等价洞察，如按品类/区域/原因码聚合分析","只复述结论无数据支撑、或建议绕过根因直接降价清仓——不构成加分"],
 ["周度可售率治理洞察与整改建议（加分项）","提出至少1条基于实算结果的治理建议，如对采购断供SKU建立供应商交期预警、对促销备货不足SKU重建大促备货模型、对系统未同步上架建立库存同步日巡检、或对盘点差异门店开展账实核查专项","加分项考察把周度监控转化为长期治理机制的能力","交付物根因分类与整改/分级预警清单/监控总览","建议必须引用具体SKU、原因码、门店或金额，不得为空泛表述","允许其他等价洞察，如按SLA分层推进整改或设定下周复测门槛","只复述结论、无数据支撑，或建议绕过断货直接下架——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"监控门店商品可售率","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴零售全渠道门店运营与商品可售率管理经验，主导过连锁母婴品牌门店周度可售率监控与断货整改闭环；熟悉可售率/断货率口径、SKU上架状态与库存联合判定、断货损失估算、分级预警、根因分类与补货建议测算；能够把门店×SKU在架台账转化为可复算、可执行的周度监控报告。",
 "prompt":prompt,
 "attach_list":"附件01_监控任务书与口径规则.xlsx；附件02_SKU主数据与商品状态.xlsx；附件03_门店与SKU在架库存台账.xlsx；附件04_断货事件台账.xlsx；附件05_补货订单与到货排期.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为可售率周度监控不是单表状态检查。附件01固化应在架/可售/断货/预售口径、分级预警阈值、根因优先级与补货测算公式；附件02提供40个SKU的适用范围、状态、售价、日均销量、采购周期与最小起订量；附件03提供10个销售单元主数据与243条应在架记录（上架状态/期末库存/销量/日均需求/门店系数）；附件04提供22条断货事件（类型/天数/日均需求/单价/原因码/发现方式）；附件05提供SKU级补货订单与在途状态。缺任一附件，可售判定、损失估算、预警分级、根因归集或补货抵扣均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"全渠道门店可售率周度监控报告.xlsx（deliverables/，8个工作表：数据快照/门店可售明细/SKU断货分析/断货事件与损失明细/根因分类与整改/分级预警清单/监控总览/勾稽校验，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：数据快照保存门店/SKU主数据、在架记录判定复算列与补货订单镜像；门店可售明细给出10店应在架/可售/断货/预售与可售率/断货率/损失/预警；SKU断货分析给出40个SKU的断货门店、损失、原因分布、主根因、预警与补货建议；断货事件与损失明细保留22条事件级损失测算；根因分类与整改按主根因归集责任与SLA；分级预警清单汇总门店与SKU预警项；监控总览给出KPI；勾稽校验闭合全部计数与金额。该底稿是区域例会、断货整改与补货排期的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"门店运营经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="可售率口径计算 \\|\\|\\| 可售SKU判定与状态过滤 \\|\\|\\| 断货SKU识别与断货率统计 \\|\\|\\| 断货损失估算与分级预警 \\|\\|\\| 根因分类与补货整改建议输出 [5/5]"
task_md=f'''---
title: 监控门店商品可售率 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 监控门店商品可售率 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 监控门店商品可售率 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 全渠道门店可售率周度监控。监控周期2026-11-23至2026-11-29（双11后首个完整周度周期），出数时点2026-11-30 18:00。对象为10个销售单元（6家线下门店+4个线上旗舰店）×在售SKU的{TOTAL_PAIRS}条应在架记录。任务链路为可售率口径核算→可售SKU判定与状态过滤→断货SKU识别与断货率→断货损失估算→分级预警→根因分类→补货整改建议→勾稽闭合。

## 与同波其他题区隔

- 本题做**全量日常周度监控**，覆盖全部10个销售单元与全部在售SKU；同波T3为大促前重点品类（奶粉/纸尿裤/喂养器具）可售率冲刺专项，本题不做促销专项口径。
- 本题只输出监控报告与整改建议，不执行实际补货下单、不调整价格、不下架商品。
- 核心证据是{TOTAL_PAIRS}条在架记录、{len(EVENTS)}条断货事件、{len(ORDERS)}张补货订单与6类原因码。
- 场景锚点为双11后常规周度监控，不是客流转化、销售目标达成或经营异常处置。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`，builder 合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 在架记录：{TOTAL_PAIRS}条=可售{SELL_T}+断货{OOS_T}+预售{PRE_T}。
- 全渠道可售率{pct6(rate_all)}、断货率{pct6(oos_all)}；预售中{PRE_T}条。
- 断货事件：{len(EVENTS)}条（显性{sum(1 for e in EVENTS if e["otype"]=="显性断货")}+隐性{sum(1 for e in EVENTS if e["otype"]=="隐性断货")}）；断货SKU{OOS_SKU_COUNT}个。
- 断货损失：合计{TOTAL_LOSS:.2f}元；TOP SKU P-001约{SKU_MET['P-001']['loss']:.2f}元、P-003约{SKU_MET['P-003']['loss']:.2f}元、P-008约{SKU_MET['P-008']['loss']:.2f}元。
- 门店预警：{store_lvl["红色"]}红/{store_lvl["橙色"]}橙/{store_lvl["黄色"]}黄/{store_lvl["正常"]}正常（共{len(STORE_MET)}店）；SKU预警：红{sku_lvl["红色"]}/橙{sku_lvl["橙色"]}/黄{sku_lvl["黄色"]}（共{OOS_SKU_COUNT}个断货SKU）。
- 主根因：采购断供{reason_dist["采购断供"]}、物流延误{reason_dist["物流延误"]}、促销备货不足{reason_dist["促销备货不足"]}、动销超预期{reason_dist["动销超预期"]}、系统未同步上架{reason_dist["系统未同步上架"]}、门店盘点差异{reason_dist["门店盘点差异"]}。
- 补货订单：{len(ORDERS)}张；在途{sum(1 for o in ORDERS if o["status"]=="在途")}张合计{sum((o["qty"] for o in ORDERS if o["status"]=="在途"),0)}件。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_监控任务书与口径规则.xlsx、附件02_SKU主数据与商品状态.xlsx、附件03_门店与SKU在架库存台账.xlsx、附件04_断货事件台账.xlsx、附件05_补货订单与到货排期.xlsx
- `deliverables/`（1）：全渠道门店可售率周度监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 监控门店商品可售率 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {date.today().isoformat()}
updated: {date.today().isoformat()}
owner: self
source: ai
---

# 监控门店商品可售率

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 监控门店商品可售率 |
| 场景 | 全渠道门店可售率周度监控：可售率口径核算、断货识别与断货率、断货损失估算、分级预警、根因分类与补货整改 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：可售率口径计算、可售SKU判定与状态过滤、断货SKU识别与断货率统计、断货损失估算与分级预警、根因分类与补货整改建议输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控周期：2026-11-23至2026-11-29；出数时点：2026-11-30 18:00。
- 对象：10个销售单元（6线下+4线上）×在售SKU，{TOTAL_PAIRS}条应在架记录。
- 判定：可售=在售∧库存≥1；断货=缺货下架或在售∧库存=0；预售中不计可售不计断货。
- 损失：损失销量=日均需求×断货天数；损失金额=损失销量×单价（Decimal+ROUND_HALF_UP两位）。
- 预警：门店=MAX(可售率档,损失档)；SKU=MAX(损失档,断货门店覆盖档)。
- 根因：SKU主根因=原因码众数，并列按采购断供>物流延误>促销备货不足>动销超预期>系统未同步上架>门店盘点差异取先。
- 补货：建议补货量=max(最小起订量,覆盖需求量-断货门店库存-在途数量)，缺口≤0为0。

## 与同波题目的实质区隔

本题是"监控门店商品可售率"P1题，与同波T3（大促前重点品类可售率专项）区隔：本题覆盖全渠道全部门店与全部在售SKU的常规周度监控，不做618/双11前高动销品类冲刺口径；与客流转化、销售目标、运营任务、经营异常各题分属不同三级Skill。与生成补货订单题相比，本题只输出建议量与整改动作，不下单；与库存盘点核验相比，本题是可售率口径的周度监控而非账实差异专项。

## 关键数字（stats.json实算）

- 记录：{TOTAL_PAIRS}条=可售{SELL_T}+断货{OOS_T}+预售{PRE_T}；全渠道可售率{pct6(rate_all)}、断货率{pct6(oos_all)}。
- 断货：{len(EVENTS)}条事件（显性{sum(1 for e in EVENTS if e["otype"]=="显性断货")}+隐性{sum(1 for e in EVENTS if e["otype"]=="隐性断货")}）；断货SKU{OOS_SKU_COUNT}个；损失合计{TOTAL_LOSS:.2f}元。
- 预警：门店{len(STORE_ALERT)}项（红{store_lvl['红色']}/橙{store_lvl['橙色']}/黄{store_lvl['黄色']}）、SKU{len(SKU_ALERT)}项；清单合计{len(alert_rows)}项。
- 主根因：采购断供{reason_dist['采购断供']}、物流延误{reason_dist['物流延误']}、促销备货不足{reason_dist['促销备货不足']}、动销超预期{reason_dist['动销超预期']}、系统未同步上架{reason_dist['系统未同步上架']}、门店盘点差异{reason_dist['门店盘点差异']}。
- 补货：{len(ORDERS)}张订单，在途{sum((o["qty"] for o in ORDERS if o["status"]=="在途"),0)}件；建议补货量按覆盖需求-库存-在途测算。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_监控任务书与口径规则.xlsx、附件02_SKU主数据与商品状态.xlsx、附件03_门店与SKU在架库存台账.xlsx、附件04_断货事件台账.xlsx、附件05_补货订单与到货排期.xlsx
- deliverables/：全渠道门店可售率周度监控报告.xlsx（{len(wb.sheetnames)}表）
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

stats_core={
 "store_total":len(STORE_ORDER),"sku_total":len(SKU_ORDER),"sku_on_sale":sum(1 for s in SKU_ORDER if SKU[s]["status"]=="在售"),"sku_offline":sum(1 for s in SKU_ORDER if SKU[s]["status"]=="已下架"),
 "pair_total":TOTAL_PAIRS,"sellable_pairs":SELL_T,"oos_pairs":OOS_T,"presale_pairs":PRE_T,
 "channel_sellable_rate":rate_all,"channel_oos_rate":oos_all,
 "event_total":len(EVENTS),"event_explicit":sum(1 for e in EVENTS if e["otype"]=="显性断货"),"event_implicit":sum(1 for e in EVENTS if e["otype"]=="隐性断货"),
 "oos_sku_count":OOS_SKU_COUNT,"loss_total":float(TOTAL_LOSS),"loss_qty_total":float(sum((e["loss_qty"] for e in EVENTS),qty2(0))),
 "store_alert_counts":{k:store_lvl[k] for k in ("红色","橙色","黄色","正常")},"store_alert_total":len(STORE_ALERT),
 "sku_alert_counts":{k:sku_lvl[k] for k in ("红色","橙色","黄色")},"sku_alert_total":len(SKU_ALERT),"alert_list_total":len(alert_rows),
 "root_cause_sku_counts":reason_dist,"order_total":len(ORDERS),"order_in_transit_count":sum(1 for o in ORDERS if o["status"]=="在途"),"order_in_transit_qty":float(sum((o["qty"] for o in ORDERS if o["status"]=="在途"),D(0))),
 "order_status_counts":{s:sum(1 for o in ORDERS if o["status"]==s) for s in ("在途","已到货","待审核")},
 "top_loss_skus":[{"sku":s,"loss":float(SKU_MET[s]["loss"]),"root":SKU_MET[s]["root"],"sugg":SKU_MET[s]["sugg"]} for s in sorted(SKU_ORDER,key=lambda x:-SKU_MET[x]["loss"])[:5] if SKU_MET[s]["loss"]>0],
 "store_metrics":{s:dict(applicable=STORE_MET[s]["g"],sellable=STORE_MET[s]["sell"],oos=STORE_MET[s]["oos"],presale=STORE_MET[s]["pre"],sellable_rate=STORE_MET[s]["rate"],oos_rate=STORE_MET[s]["orate"],loss=float(STORE_MET[s]["loss"]),level=STORE_MET[s]["level"],alert_code=STORE_MET[s]["code"]) for s in STORE_ORDER},
 "sku_metrics":{s:dict(applicable=SKU_MET[s]["stores"],oos_stores=SKU_MET[s]["oos"],oos_rate=SKU_MET[s]["rate"],loss=float(SKU_MET[s]["loss"]),root=SKU_MET[s]["root"],level=SKU_MET[s]["level"],alert_code=SKU_MET[s]["w"],sugg=SKU_MET[s]["sugg"],transit=float(SKU_MET[s]["transit"])) for s in SKU_ORDER},
 "event_details":[dict(eid=e["eid"],store=e["store"],sku=e["sku"],otype=e["otype"],days=e["days"],daily=float(e["daily"]),price=float(e["price"]),reason=e["reason"],loss_qty=float(e["loss_qty"]),loss_amt=float(e["loss_amt"])) for e in EVENTS],
}
stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":date.today().isoformat(),"monitor_start":MON_START.isoformat(),"monitor_end":MON_END.isoformat(),"data_cutoff":DATA_CUTOFF,
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","sellable_rate":pct6(rate_all),"oos_rate":pct6(oos_all),"loss_total":float(TOTAL_LOSS),"oos_sku":OOS_SKU_COUNT,"alerts":len(alert_rows)},ensure_ascii=False))
