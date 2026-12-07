#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037473922780991 年货节前重点经销商进销存专项监控（棉朵BloomBaby 8家重点经销商×15个年货节SKU×30天日粒度）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, zlib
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

TID = "7709037473922780991"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
MON_START = date(2026, 11, 1)             # 监控窗口首日
DAYS = 30                                 # 日粒度监控天数
DATES = [MON_START + timedelta(days=i) for i in range(DAYS)]
WEEK_EDGES = [(0, 6), (7, 13), (14, 20), (21, 27), (28, 29)]   # 5个监控周（末周2天）
N_WEEKS = len(WEEK_EDGES)
REPORT_DATE = date(2026, 12, 4)            # 报告基准日：监控窗口已全部关闭
# 阈值与健康度参数（与附件01/05一致）
PRESS_DAYS = 40                            # 可销天数>40 → 压货过度
STALL_RATIO = 0.60                         # 日均出库<SKU基准×0.60 → 动销不足
STALL_DAYS = 45                            # 呆滞判定天数
STOCKOUT_DAYS = 3                          # 断货天数≥3 → 断货SKU
SCORE_HEALTH, SCORE_WATCH, SCORE_WARN = 85.0, 70.0, 62.0
# 健康度扣分权重（score=100-Σ权重×占比-呆滞/断货项）
W_PRESS, W_STALL, W_EXPIRY, W_STOCKOUT = 20.0, 20.0, 25.0, 15.0
W_STALE_AMT, W_STOCKOUT_RATE = 20.0, 10.0
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))
def noise01(*vals):
    """确定性伪随机 [0.90,1.10]，同输入恒同输出。"""
    h = zlib.crc32("|".join(str(v) for v in vals).encode("utf-8"))
    return 0.90 + 0.20 * ((h % 1000) / 1000.0)

# ---------- 经销商主数据（8家重点经销商，华东区域） ----------
# id, 简称, 全称, 城市, 区域, 合作层级, 仓库面积㎡, 年货节目标(万元), 联系人
DEALER_ROWS = [
 ("D-01","上海恒信","上海恒信商贸有限公司","上海市","华东","A类",2800,1200,"陈立群"),
 ("D-02","杭州广厦","杭州广厦商贸有限公司","浙江省杭州市","华东","A类",2400,1050,"吴雅琴"),
 ("D-03","南京金陵","南京金陵商贸有限公司","江苏省南京市","华东","A类",2200,980,"郑国强"),
 ("D-04","苏州观前","苏州观前商贸有限公司","江苏省苏州市","华东","B类",1800,760,"孙丽华"),
 ("D-05","宁波天一阁","宁波天一阁商贸有限公司","浙江省宁波市","华东","B类",1600,680,"何俊杰"),
 ("D-06","无锡太湖","无锡太湖商贸有限公司","江苏省无锡市","华东","B类",1500,620,"罗建军"),
 ("D-07","合肥庐州","合肥庐州商贸有限公司","安徽省合肥市","华东","B类",1400,560,"高文静"),
 ("D-08","南通崇川","南通崇川商贸有限公司","江苏省南通市","华东","B类",1200,480,"曹志远"),
]
DEALERS = [dict(id=r[0], short=r[1], name=r[2], city=r[3], region=r[4], tier=r[5],
                area=r[6], target=r[7], contact=r[8]) for r in DEALER_ROWS]
DEALER_SCALE = {"D-01":1.30,"D-02":1.25,"D-03":1.20,"D-04":1.00,
                "D-05":0.95,"D-06":0.90,"D-07":0.85,"D-08":0.75}
# 经销商经营画像（demand=需求系数 cover=库存覆盖系数 ship=补货强度 stockout=断货倾向）
DEALER_PROFILE = {
 "D-01":{"demand":1.00,"cover":1.00,"ship":1.00,"stockout":0.0},
 "D-02":{"demand":1.00,"cover":1.55,"ship":1.35,"stockout":0.0},
 "D-03":{"demand":1.10,"cover":0.75,"ship":0.75,"stockout":0.55},
 "D-04":{"demand":0.70,"cover":1.45,"ship":1.00,"stockout":0.0},
 "D-05":{"demand":0.80,"cover":1.30,"ship":1.00,"stockout":0.0},
 "D-06":{"demand":1.00,"cover":1.00,"ship":1.00,"stockout":0.0},
 "D-07":{"demand":0.90,"cover":1.45,"ship":0.85,"stockout":0.35},
 "D-08":{"demand":0.75,"cover":0.65,"ship":0.65,"stockout":0.75},
}

# ---------- 年货节SKU主数据（15个：年货节礼盒5+纸尿裤5+奶粉5） ----------
# code, 名称, 品类, 规格, 单位, 供货单价(元/件), 建议零售价, 效期至, 礼盒标记, 基准日均出库(件)
SKU_ROWS = [
 ("LB-01","棉朵BloomBaby 新春婴童大礼包（经典版）","年货节礼盒","组合装5件","件",299.00,399.00,"2027-05-31",1,6.0),
 ("LB-02","棉朵BloomBaby 新春母婴福袋（实用款）","年货节礼盒","组合装4件","件",199.00,269.00,"2027-05-31",1,7.0),
 ("LB-03","棉朵BloomBaby 婴童洗护套装礼盒","年货节礼盒","组合装6件","件",259.00,349.00,"2027-06-30",1,5.0),
 ("LB-04","棉朵BloomBaby 春节送礼组合（奶粉+纸尿裤）","年货节礼盒","组合装3件","件",399.00,529.00,"2027-05-31",1,4.0),
 ("LB-05","棉朵BloomBaby 年货季婴童零食礼盒","年货节礼盒","组合装8件","件",159.00,219.00,"2027-02-15",1,6.0),
 ("MB-01","棉朵BloomBaby 特级棉柔纸尿裤 XL码","纸尿裤","76片装","件",89.00,129.00,"2028-03-31",0,9.0),
 ("MB-02","棉朵BloomBaby 特级棉柔纸尿裤 L码","纸尿裤","88片装","件",99.00,139.00,"2028-03-31",0,10.0),
 ("MB-03","棉朵BloomBaby 特级棉柔纸尿裤 XXL码","纸尿裤","52片装","件",109.00,159.00,"2028-03-31",0,7.0),
 ("MB-04","棉朵BloomBaby 特级棉柔纸尿裤 NB码","纸尿裤","90片装","件",79.00,119.00,"2028-03-31",0,8.0),
 ("MB-05","棉朵BloomBaby 拉拉裤 M码","纸尿裤","68片装","件",95.00,135.00,"2028-06-30",0,8.0),
 ("MF-01","棉朵BloomBaby 婴幼儿配方奶粉 1段","奶粉","800g/罐","件",189.00,259.00,"2027-09-30",0,7.0),
 ("MF-02","棉朵BloomBaby 婴幼儿配方奶粉 2段","奶粉","800g/罐","件",199.00,269.00,"2027-09-30",0,8.0),
 ("MF-03","棉朵BloomBaby 婴幼儿配方奶粉 3段","奶粉","800g/罐","件",209.00,279.00,"2027-09-30",0,7.0),
 ("MF-04","棉朵BloomBaby 羊奶粉 3段","奶粉","750g/罐","件",259.00,349.00,"2027-10-31",0,5.0),
 ("MF-05","棉朵BloomBaby 有机配方奶粉 2段","奶粉","700g/罐","件",289.00,389.00,"2027-10-31",0,4.0),
]
SKUS = [dict(code=r[0], name=r[1], cat=r[2], spec=r[3], unit=r[4], cost=D(r[5]),
             retail=D(r[6]), expiry=dt(r[7]), gift=int(r[8]), base_daily=D(r[9])) for r in SKU_ROWS]
CATEGORIES = ["年货节礼盒", "纸尿裤", "奶粉"]

# ---------- 经销商×SKU配对参数与日度流水生成 ----------
# 每对参数：base_daily(基准日需求), open_cover(期初库存天数), ship_interval/ship_cover(补货),
#           lead(签收时滞), dist_ratio(分销占比), demand_mult(需求系数), transfers(调拨事件)
def season(t):
    """年货节前需求季节系数：窗口初~0.72，末~1.65。"""
    return 0.72 + 0.93 * (t / (DAYS - 1)) ** 1.2

def sku_boost(sku, t):
    """年货节礼盒在窗口后段需求放大；其余SKU=1。"""
    if sku["gift"] == 1 and t >= DAYS - 10:
        return 1.0 + 0.55 * (t - (DAYS - 10)) / 9.0
    return 1.0

# 逐对需求系数微调（制造动销不足样本）：(dealer_idx, sku_idx) -> mult
DEMAND_OVERRIDE = {
 (3,0):0.45,(3,1):0.45,(3,2):0.45,(3,3):0.45,(3,4):0.45,(3,9):0.45,(3,11):0.45,  # D-04动销不足
 (6,2):0.45,(6,5):0.45,(6,10):0.45,(6,13):0.45,                                    # D-07部分动销偏弱
 (4,0):0.65,(7,1):0.60,(7,4):0.60,(5,7):0.65,
 (7,5):0.75,(7,6):0.75,(7,7):0.75,(7,8):0.75,(7,9):0.75,(7,10):0.75,(7,11):0.75,(7,12):0.75,
}
# 逐对库存策略微调：(dealer_idx, sku_idx) -> 期初库存覆盖天数（基准需求天数）
COVER_OVERRIDE = {
 # D-02 杭州广厦：年货节礼盒高库存覆盖→压货过度
 (1,0):68.0,(1,1):70.0,(1,2):66.0,(1,3):68.0,(1,4):62.0,
 # D-03 南京金陵：奶粉低库存+补货稀疏→断货
 (2,10):4.0,(2,11):4.0,(2,12):4.0,(2,13):4.0,(2,14):4.0,
 # D-05 宁波天一阁：LB-05短效期高库存→效期风险；LB-01/LB-03温和高库存
 (4,4):120.0,(4,0):50.0,(4,2):50.0,
 # D-07 合肥庐州：礼盒压货+LB-05效期+MF-03压货
 (6,0):75.0,(6,1):75.0,(6,4):115.0,(6,12):70.0,
 # D-08 南通崇川：纸尿裤/奶粉高库存压货（年货节礼盒保持低库存断货）
 (7,5):115.0,(7,6):115.0,(7,7):115.0,(7,8):115.0,(7,9):115.0,(7,10):115.0,(7,11):115.0,(7,12):115.0,
 (7,0):3.0,(7,1):3.0,(7,2):3.0,(7,3):3.0,(7,4):3.0,(7,13):4.0,(7,14):4.0,
 # D-04 苏州观前：纸尿裤中等偏高库存（呆滞观察）
 (3,5):26.0,(3,6):26.0,(3,7):26.0,(3,8):26.0,
}
# 逐对补货间隔微调：(dealer_idx, sku_idx) -> ship_interval天
SHIP_GAP_OVERRIDE = {
 (2,10):9,(2,11):9,(2,12):9,(2,13):9,(2,14):9,           # D-03奶粉补货稀疏→断货
 (7,0):9,(7,1):9,(7,2):9,(7,3):9,(7,4):9,(7,13):12,(7,14):12,  # D-08礼盒+MF-04/05补货稀疏→断货
}

def pair_base_daily(di, si):
    d, s = DEALERS[di], SKUS[si]
    prof = DEALER_PROFILE[d["id"]]
    mult = DEMAND_OVERRIDE.get((di, si), prof["demand"])
    return D(s["base_daily"]) * D(DEALER_SCALE[d["id"]]) * D(mult) * D(noise01(di, si, "base"))

PAIRS = []   # 120个配对，顺序=经销商主序×SKU主序
DAILY = []   # 3600行日度流水
for di, d in enumerate(DEALERS):
    prof = DEALER_PROFILE[d["id"]]
    for si, s in enumerate(SKUS):
        base = pair_base_daily(di, si)
        oc = COVER_OVERRIDE.get((di, si))
        open_cover = oc if oc is not None else 10.0 * prof["cover"]
        ship_cover = 1.15 * prof["ship"]
        open_stock = int((base * D(open_cover)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        ship_interval = SHIP_GAP_OVERRIDE.get((di, si), 7)
        lead = 1 + (di + si) % 3
        dist_ratio = D("0.35") + D(noise01(di, si, "dist")) * D("0.30")   # 0.35~0.65
        # 补货计划：间隔天补货，覆盖 ship_cover×间隔天 需求；末次补货不晚于第24天
        ship_days, cur = [], 4 + (di + si) % 3
        while cur <= 24:
            ship_days.append(cur); cur += ship_interval
        # 节前末班补货：约1/4配对在窗口末段发货，部分签收落在窗口外→期末在途>0
        late_fd = None
        if (di * 5 + si * 3) % 4 == 0:
            late_fd = 26 + (di + si) % 3
            ship_days.append(late_fd)
        # 期初在途=0；期末在途由发货-签收时滞形成
        shipments, arrivals = {}, {}
        for sd in ship_days:
            qty = int((base * D(ship_interval) * D(ship_cover) * D(noise01(di, si, "ship", sd))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            if sd == late_fd:
                qty = max(1, int(qty * D("0.6")))
            qty = max(1, qty)
            shipments[sd] = shipments.get(sd, 0) + qty
            ad = sd + lead
            if ad <= DAYS - 1:
                arrivals[ad] = arrivals.get(ad, 0) + qty
        # 调拨事件：稀疏，净额入正出负
        transfers = {}
        if (di + si) % 11 == 0:
            td = 8 + (di * 5 + si * 3) % 14
            tq = max(2, int(base * D("2.5")))
            transfers[td] = tq if (di + si) % 22 == 0 else -tq
        # 日度模拟
        stock, transit = open_stock, 0
        rows = []
        for t in range(DAYS):
            day = DATES[t]
            receipts = arrivals.get(t, 0)
            ship_out = shipments.get(t, 0)
            transit += ship_out - receipts
            tr = transfers.get(t, 0)
            avail = stock + receipts + max(0, tr)
            if tr < 0:
                out_tr = min(-tr, avail)
                avail -= out_tr
                tr = -out_tr
            desired = int((base * D(str(season(t))) * D(str(sku_boost(s, t))) * D(noise01(di, si, t))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            desired = max(0, desired)
            actual = min(desired, max(0, avail))
            dist = int((D(actual) * dist_ratio * D(noise01(di, si, t, "d"))).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            dist = min(dist, actual)
            term = actual - dist
            stock = avail - actual
            unmet = desired - actual
            flag = 1 if unmet > 0 else 0
            rows.append(dict(day=day, di=di, si=si, ship=ship_out, recv=receipts,
                             dist=dist, term=term, transfer=tr, stock=stock,
                             transit=transit, flag=flag, desired=desired))
            assert stock >= 0 and transit >= 0, (d["id"], s["code"], t, stock, transit)
        pair = dict(di=di, si=si, dealer=d, sku=s, base=base, open_stock=open_stock,
                    open_transit=0, dist_ratio=dist_ratio, rows=rows,
                    ship_days=ship_days, lead=lead)
        PAIRS.append(pair)
        for r in rows:
            DAILY.append(r)

# ---------- 配对级指标（Python镜像，供stats与断言；交付物公式独立复算） ----------
def pair_metrics(p):
    rows = p["rows"]
    m = dict(
        ship=sum(r["ship"] for r in rows), recv=sum(r["recv"] for r in rows),
        dist=sum(r["dist"] for r in rows), term=sum(r["term"] for r in rows),
        transfer=sum(r["transfer"] for r in rows),
        stock_end=rows[-1]["stock"], transit_end=rows[-1]["transit"],
        stockout_days=sum(r["flag"] for r in rows),
        desired_total=sum(r["desired"] for r in rows),
        unmet=sum(max(0, r["desired"] - r["dist"] - r["term"]) for r in rows),
    )
    # 勾稽断言：期末库存=期初+签收+调拨-分销-动销；期末在途=期初在途+发货-签收
    expect_stock = p["open_stock"] + m["recv"] + m["transfer"] - m["dist"] - m["term"]
    expect_transit = p["open_transit"] + m["ship"] - m["recv"]
    assert m["stock_end"] == expect_stock, (p["dealer"]["id"], p["sku"]["code"], m["stock_end"], expect_stock)
    assert m["transit_end"] == expect_transit, (p["dealer"]["id"], p["sku"]["code"])
    out = m["dist"] + m["term"]
    m["daily_out"] = D(out) / D(DAYS)
    m["sell_days"] = (D(m["stock_end"]) / m["daily_out"]) if m["daily_out"] > 0 else (D("9999") if m["stock_end"] > 0 else D("0"))
    avg_inv = (D(p["open_stock"]) + D(m["stock_end"])) / 2
    m["turn_days"] = (D(DAYS) * avg_inv / D(out)) if out > 0 else D("0")
    m["stale_qty"] = max(D("0"), D(m["stock_end"]) - m["daily_out"] * D(STALL_DAYS))
    m["stale_ratio"] = (m["stale_qty"] / D(m["stock_end"])) if m["stock_end"] > 0 else D("0")
    remain = D((p["sku"]["expiry"] - REPORT_DATE).days)
    m["expiry_days"] = remain
    m["expiry_risk_qty"] = min(D(m["stock_end"]), max(D("0"), D(m["stock_end"]) - remain * m["daily_out"])) if remain < m["sell_days"] and m["stock_end"] > 0 else D("0")
    m["stockout_rate"] = D(m["stockout_days"]) / D(DAYS)
    m["sellthrough"] = (D(m["term"]) / D(out)) if out > 0 else D("0")
    # 风险标记
    m["f_press"] = 1 if (m["stock_end"] > 0 and m["sell_days"] > D(PRESS_DAYS)) else 0
    m["f_stall"] = 1 if (m["daily_out"] < p["sku"]["base_daily"] * D(STALL_RATIO)) else 0
    m["f_expiry"] = 1 if m["expiry_risk_qty"] > 0 else 0
    m["f_stockout"] = 1 if m["stockout_days"] >= STOCKOUT_DAYS else 0
    m["f_any"] = 1 if (m["f_press"] or m["f_stall"] or m["f_expiry"] or m["f_stockout"]) else 0
    m["f_count"] = m["f_press"] + m["f_stall"] + m["f_expiry"] + m["f_stockout"]
    return m

for p in PAIRS:
    p["m"] = pair_metrics(p)

# ---------- 经销商级聚合与健康度 ----------
def dealer_agg(di):
    ps = [p for p in PAIRS if p["di"] == di]
    m = dict(
        n_press=sum(p["m"]["f_press"] for p in ps),
        n_stall=sum(p["m"]["f_stall"] for p in ps),
        n_expiry=sum(p["m"]["f_expiry"] for p in ps),
        n_stockout=sum(p["m"]["f_stockout"] for p in ps),
        n_any=sum(p["m"]["f_any"] for p in ps),
        f_total=sum(p["m"]["f_count"] for p in ps),
        stockout_days=sum(p["m"]["stockout_days"] for p in ps),
        stock_end_amt=sum(D(p["m"]["stock_end"]) * p["sku"]["cost"] for p in ps),
        out_amt=sum(D(p["m"]["dist"] + p["m"]["term"]) * p["sku"]["cost"] for p in ps),
        term_amt=sum(D(p["m"]["term"]) * p["sku"]["cost"] for p in ps),
        ship_amt=sum(D(p["m"]["ship"]) * p["sku"]["cost"] for p in ps),
        recv_amt=sum(D(p["m"]["recv"]) * p["sku"]["cost"] for p in ps),
        stale_amt=sum(p["m"]["stale_qty"] * p["sku"]["cost"] for p in ps),
        expiry_amt=sum(p["m"]["expiry_risk_qty"] * p["sku"]["cost"] for p in ps),
    )
    n_sku = len(SKUS)
    stockout_rate = D(m["stockout_days"]) / D(n_sku * DAYS)
    stale_ratio = (m["stale_amt"] / m["stock_end_amt"]) if m["stock_end_amt"] > 0 else D("0")
    score = (D("100")
             - D(W_PRESS) * D(m["n_press"]) / D(n_sku)
             - D(W_STALL) * D(m["n_stall"]) / D(n_sku)
             - D(W_EXPIRY) * D(m["n_expiry"]) / D(n_sku)
             - D(W_STOCKOUT) * D(m["n_stockout"]) / D(n_sku)
             - D(W_STALE_AMT) * stale_ratio
             - D(W_STOCKOUT_RATE) * stockout_rate)
    score = max(D("0"), min(D("100"), score))
    m["score"] = score
    m["grade"] = ("健康" if score >= D(SCORE_HEALTH) else
                  "关注" if score >= D(SCORE_WATCH) else
                  "预警" if score >= D(SCORE_WARN) else "高危")
    m["stockout_rate"] = stockout_rate
    m["stale_ratio"] = stale_ratio
    # 期末可销天数（金额口径）：期末库存金额 / 日均出库金额
    daily_out_amt = m["out_amt"] / D(DAYS)
    m["sell_days_amt"] = (m["stock_end_amt"] / daily_out_amt) if daily_out_amt > 0 else (D("9999") if m["stock_end_amt"] > 0 else D("0"))
    return m

DEALER_AGG = {d["id"]: dealer_agg(di) for di, d in enumerate(DEALERS)}

# ---------- 周度三源对账与差异处理记录 ----------
# 真值口径：发货额=Σ发货量×供货价；统一进货额=Σ签收量×供货价；统一销售额=Σ终端动销×供货价
WEEKS = []   # 40行: dealer×week
for di, d in enumerate(DEALERS):
    ps = [p for p in PAIRS if p["di"] == di]
    for wi, (a, b) in enumerate(WEEK_EDGES, 1):
        ship_amt = recv_amt = term_amt = D("0")
        for p in ps:
            s = p["sku"]
            for t in range(a, b + 1):
                r = p["rows"][t]
                ship_amt += D(r["ship"]) * s["cost"]
                recv_amt += D(r["recv"]) * s["cost"]
                term_amt += D(r["term"]) * s["cost"]
        WEEKS.append(dict(di=di, wi=wi, a=a, b=b, days=b-a+1, dealer=d["id"],
                          ship_amt=ship_amt, recv_amt=recv_amt, term_amt=term_amt))

# 差异处理记录：每条含经销商/周次/类型/口径/原始差异额/调整金额(带符号)/规则/状态
DIFF_TYPES = [
 ("平台门店双报","销售","同一订单平台后台与门店POS重复上报，按订单号去重后冲正","冲正"),
 ("日报漏报","销售","门店POS当日小票未上报，按平台流水补记","补报"),
 ("跨日时滞","销售","平台T日流水与经销商T+1日报归属差异，按平台日重分类","重分类"),
 ("红字冲销","销售","取消单/退货冲正未在日报体现，按平台红字补记","补报"),
 ("ERP发货时滞","进货","公司ERP发货与经销商入库签收跨日，按签收日归集","时滞调整"),
 ("入库漏记","进货","经销商入库单漏记部分签收批次，按ERP发货单补记","补记"),
]
DIFF_NOTES = {
 "平台门店双报":"平台订单号与门店小票号双报，去重后保留平台口径",
 "日报漏报":"门店POS断网漏传，按平台流水订单补齐日报",
 "跨日时滞":"23:00后成交计入次日平台流水，按成交日重分类",
 "红字冲销":"平台红字订单未同步日报，按平台口径冲正",
 "ERP发货时滞":"发货与签收跨日属正常在途，统一按签收日确认进货",
 "入库漏记":"签收批次入库单漏开，按ERP出库单与签收单核对补记",
}
DIFFS = []
diff_n = 0
for w in WEEKS:
    di, wi = w["di"], w["wi"]
    n_rec = 1 + (di * 7 + wi * 3) % 3          # 每经销商×周1~3条
    kinds = [(0,), (1,), (4,), (2,), (5,), (3,)]
    for k in range(n_rec):
        dtype_i = kinds[(di + wi * 2 + k) % len(kinds)][0]
        dtype, scope, rule, _act = DIFF_TYPES[dtype_i]
        base_amt = w["term_amt"] if scope == "销售" else w["recv_amt"]
        pct = D("0.004") + D(noise01(di, wi, k, "dpct")) * D("0.010")
        mag = money(base_amt * pct)
        if mag <= 0:
            mag = money(D("100") + D(noise01(di, wi, k, "dm")) * D("900"))
        sign = -1 if dtype in ("平台门店双报", "ERP发货时滞") else 1
        adj = money(mag * sign)
        raw = money(abs(adj) * D("0.6") + D(noise01(di, wi, k, "raw")) * D("300"))
        diff_n += 1
        DIFFS.append(dict(id=f"YC-{diff_n:03d}", dealer=w["dealer"], wi=wi,
                          dtype=dtype, scope=scope, note=DIFF_NOTES[dtype],
                          raw=raw, adj=adj, rule=rule, status="已核对"))
# 周度调整净额 = Σ差异记录调整额（按销售/进货分列）
for w in WEEKS:
    w["adj_sales"] = sum((x["adj"] for x in DIFFS if x["dealer"] == w["dealer"] and x["wi"] == w["wi"] and x["scope"] == "销售"), D("0.00"))
    w["adj_recv"] = sum((x["adj"] for x in DIFFS if x["dealer"] == w["dealer"] and x["wi"] == w["wi"] and x["scope"] == "进货"), D("0.00"))
    # 三源原始值（含需调整项）：平台销售=统一销售-调整净额；日报进货=统一进货-进货调整净额
    w["platform_raw"] = money(w["term_amt"] - w["adj_sales"])
    w["report_recv"] = money(w["recv_amt"] - w["adj_recv"])
    # 日报销售额=统一销售+独立报差（信息列，不参与调整闭合）
    w["report_sales"] = money(w["term_amt"] + money(w["term_amt"] * D("0.003") * D(noise01(w["di"], w["wi"], "rs2"))))
    # 进货口径差=日报进货-统一进货
    w["recv_gap"] = money(w["report_recv"] - w["recv_amt"])

# ---------- 汇总与断言 ----------
CNT_GRADE = Counter(DEALER_AGG[d["id"]]["grade"] for d in DEALERS)
CNT_FLAGS = {k: sum(p["m"][k] for p in PAIRS) for k in ("f_press", "f_stall", "f_expiry", "f_stockout", "f_any")}
CNT_CONCL = Counter()
for d in DEALERS:
    a = DEALER_AGG[d["id"]]
    if a["grade"] == "高危": concl = "专项整改"
    elif a["stockout_rate"] > D("0.15") or a["n_stockout"] >= 2: concl = "断货应急"
    elif a["n_expiry"] > 0: concl = "效期清库"
    elif a["n_press"] >= 2 or a["sell_days_amt"] > D(PRESS_DAYS): concl = "压货消化"
    elif a["n_stall"] >= 3: concl = "动销拉动"
    elif a["grade"] == "预警": concl = "预警调整"
    elif a["grade"] == "关注": concl = "重点关注"
    else: concl = "健康推进"
    DEALER_AGG[d["id"]]["conclusion"] = concl
    CNT_CONCL[concl] += 1
assert len(PAIRS) == 120 and len(DAILY) == 3600 and len(WEEKS) == 40
assert sum(1 for r in DAILY if r["flag"] == 1) == sum(p["m"]["stockout_days"] for p in PAIRS)
# 全局金额合计
TOT = dict(
    ship=sum(D(p["m"]["ship"]) * p["sku"]["cost"] for p in PAIRS),
    recv=sum(D(p["m"]["recv"]) * p["sku"]["cost"] for p in PAIRS),
    dist=sum(D(p["m"]["dist"]) * p["sku"]["cost"] for p in PAIRS),
    term=sum(D(p["m"]["term"]) * p["sku"]["cost"] for p in PAIRS),
    transfer=sum(D(p["m"]["transfer"]) * p["sku"]["cost"] for p in PAIRS),
    stock_end=sum(D(p["m"]["stock_end"]) * p["sku"]["cost"] for p in PAIRS),
    out=sum(D(p["m"]["dist"] + p["m"]["term"]) * p["sku"]["cost"] for p in PAIRS),
    ship_q=sum(p["m"]["ship"] for p in PAIRS), recv_q=sum(p["m"]["recv"] for p in PAIRS),
    dist_q=sum(p["m"]["dist"] for p in PAIRS), term_q=sum(p["m"]["term"] for p in PAIRS),
    stockout_cells=sum(p["m"]["stockout_days"] for p in PAIRS),
)
TOT["unified_sales"] = TOT["term"]
TOT["unified_recv"] = TOT["recv"]
print("pairs=120 daily=3600 weeks=40 diffs=", len(DIFFS))
print("grades:", dict(CNT_GRADE), "flags:", CNT_FLAGS)
print("conclusions:", dict(CNT_CONCL))
print("totals:", {k: float(v) for k, v in TOT.items() if isinstance(v, Decimal)})
for d in DEALERS:
    a = DEALER_AGG[d["id"]]
    print(d["id"], d["short"], "score=%.2f" % float(a["score"]), a["grade"], a["conclusion"],
          "press=%d stall=%d expiry=%d so=%d" % (a["n_press"], a["n_stall"], a["n_expiry"], a["n_stockout"]))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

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

def _sec(ws,row,col,val):
    c=ws.cell(row,col,val); c.font=HF; c.fill=HDR
    c.alignment=Alignment(wrap_text=True,vertical="center")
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

# ---------- attachments ----------
# 附件01：专项监控任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"专项任务书",f"{ENTITY} · 年货节前重点经销商进销存专项监控任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）华东区域重点经销商网络"],
 ["监控对象","8家重点经销商×15个年货节SKU（年货节礼盒5+纸尿裤5+奶粉5），日粒度跟踪"],
 ["监控性质","年货节前专项监控：节前备货与动销专项，日粒度30天，与常规月度监控区隔"],
 ["监控窗口",f"{MON_START.isoformat()}至{DATES[-1].isoformat()}，共{DAYS}天，首尾日均计入"],
 ["报告基准日",REPORT_DATE.isoformat()],
 ["跟踪口径","公司压货、经销商签收、经销商分销、终端动销、礼盒库存、在途、仓间调拨六类流量"],
 ["输出","年货节前重点经销商进销存专项监控报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"六流口径与口径统一",f"{ENTITY} · 六流口径与多源数据口径统一规则",["口径项","规则","说明"],[
 ["公司压货量","公司当日向经销商发货量（发货口径）","以公司ERP出库单为准，单位件"],
 ["签收量","经销商当日签收入库量（到货口径）","以经销商入库单为准；在途=发货-签收累计"],
 ["经销商分销量","当日向下级分销商/商超/团购渠道出库量","B2B分销口径，单位件"],
 ["终端动销量","当日终端销售量（直营门店+平台自营合并）","平台后台订单与门店POS小票按订单号去重合并"],
 ["仓间调拨净额","调入量-调出量，正为净流入","含区域仓与经销商仓、经销商之间净流入"],
 ["期末库存量","当日末经销商可售库存","库存勾稽：期末=期初+签收+调拨净-分销-动销"],
 ["期末在途量","当日末已发货未签收数量","在途勾稽：期末=期初在途+发货-签收"],
 ["断货标记","当日存在未满足的分销/动销需求=1","期末库存为0且当日有需求未满足即断货"],
 ["金额口径","含税供货价（元/件）×数量","全报告统一按公司供货价核算，不含零售加价"],
 ["日报口径","经销商日报=ERP+门店POS合并，去重后为准","与平台流水按订单号去重，平台优先"],
 ["周报口径","监控周=自窗口首日起每7天一档，共5档","周报=该档日度数据加总，不跨周拆分"],
 ["平台流水口径","平台后台交易流水（支付成功口径）","与日报按订单号去重，差异见附件04"],
 ["精度","金额Decimal+ROUND_HALF_UP保留2位","百分比/比率保留6位小数"],
 ["勾稽要求","分项合计=合计，库存/在途勾稽差=0","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"阈值与健康度评分",f"{ENTITY} · 风险阈值与健康度评分规则",["项目","阈值/规则","判定说明"],[
 ["压货过度","经销商×SKU期末可销天数>40天","期末库存÷日均出库>40天判压货过度"],
 ["动销不足","日均出库<该SKU基准日均出库×60%","低于基准六成判动销不足"],
 ["效期风险","期末可销天数>SKU剩余效期天数","库存无法在效期内动销完判效期风险"],
 ["断货SKU","窗口内断货天数≥3天","断货天数累计≥3天判断货SKU"],
 ["呆滞库存","期末库存-日均出库×45天>0部分","超出45天可销部分计呆滞"],
 ["健康度评分","score=100-20×压货占比-20×动销占比-25×效期占比-15×断货占比-20×呆滞金额占比-10×断货率","占比=风险SKU对数÷15"],
 ["健康档","score≥85","健康推进"],
 ["关注档","70≤score<85","重点关注"],
 ["预警档","62≤score<70","预警调整"],
 ["高危档","score<62","专项整改"],
 ["结论优先级","专项整改→断货应急→效期清库→压货消化→动销拉动→预警调整→重点关注→健康推进","互斥分类，先命中先判定"]],
 [22,60,60])
wb.save(os.path.join(ATT,"附件01_年货节专项监控任务书与口径规则.xlsx"))

# 附件02：重点经销商与年货节SKU台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"经销商台账",f"{ENTITY} · 8家重点经销商台账",
 ["经销商ID","简称","全称","所在城市","区域","合作层级","仓库面积㎡","年货节目标(万元)","联系人"],
 [[d["id"],d["short"],d["name"],d["city"],d["region"],d["tier"],d["area"],d["target"],d["contact"]] for d in DEALERS],
 [12,14,26,16,10,12,12,18,12],{7:INT,8:INT},
 ["8家均为年货节前重点监控经销商，覆盖华东核心城市；监控窗口统一为2026-11-01至2026-11-30。"])
sheet_table(wb,"SKU台账",f"{ENTITY} · 15个年货节SKU台账",
 ["SKU编码","SKU名称","品类","规格","单位","供货单价(元/件)","建议零售价(元/件)","效期至","礼盒标记","基准日均出库(件/天)"],
 [[s["code"],s["name"],s["cat"],s["spec"],s["unit"],f2(s["cost"]),f2(s["retail"]),s["expiry"],s["gift"],float(s["base_daily"])] for s in SKUS],
 [12,40,12,14,8,16,18,14,10,20],{6:NUM2,7:NUM2,8:"yyyy-mm-dd",10:NUM2},
 ["年货节礼盒=品类为年货节礼盒的SKU；效期至为该SKU最早批次到期日，剩余效期天数=效期至-报告基准日。",
  "基准日均出库=该SKU在参考经销商（规模系数1.0、需求系数1.0）下的基准日均出库量，用于动销不足判定。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 台账口径",["字段","说明"],[
 ["经销商ID","D-01至D-08，年货节前重点监控经销商唯一标识"],
 ["合作层级","A类/B类重点经销商分级，不影响监控覆盖"],
 ["年货节目标","该经销商年货节期间销售目标额（万元），仅作背景参考"],
 ["SKU编码","LB-=年货节礼盒、MB-=纸尿裤、MF-=奶粉"],
 ["供货单价","公司对经销商含税供货价（元/件），全报告金额统一按此价核算"],
 ["效期至","该SKU最早生产批次到期日；剩余效期天数=效期至-报告基准日2026-12-04"],
 ["礼盒标记","1=年货节礼盒类SKU（季节性强、效期敏感），0=常规SKU"],
 ["基准日均出库","SKU级基准动销强度，动销不足判定分母"]],
 [16,110])
wb.save(os.path.join(ATT,"附件02_重点经销商与年货节SKU台账.xlsx"))

# 附件03：日度经营流水台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"日度经营流水",f"{ENTITY} · 日度经营流水台账（8经销商×15SKU×30天）",
 ["日期","经销商ID","SKU编码","公司压货发货量(件)","签收量(件)","分销出库量(件)","终端动销量(件)","仓间调拨净额(件)","期末库存量(件)","期末在途量(件)","断货标记","期末日标记"],
 [[r["day"],DEALERS[r["di"]]["id"],SKUS[r["si"]]["code"],r["ship"],r["recv"],r["dist"],r["term"],r["transfer"],r["stock"],r["transit"],r["flag"],1 if r["day"]==DATES[-1] else 0] for r in DAILY],
 [12,12,12,16,12,14,14,16,14,14,10,10],{1:"yyyy-mm-dd",4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:INT},
 ["每行=经销商×SKU×日；期末库存勾稽：期末=期初+签收+调拨净-分销-动销；期末在途=期初在途+发货-签收。",
  "断货标记=1表示当日存在未满足的分销/动销需求；期末日标记=1表示监控窗口最后一天，用于期末快照汇总。",
  "数据来源：公司ERP发货单、经销商入库/日报、平台后台流水与门店POS小票去重合并。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 日度流水口径",["字段","说明"],[
 ["公司压货发货量","公司当日向经销商发货量（发货口径，ERP出库单）"],
 ["签收量","经销商当日签收入库量（到货口径，入库单）"],
 ["分销出库量","当日向下级分销商/商超/团购渠道出库量"],
 ["终端动销量","当日终端销售量（直营门店+平台自营合并去重后）"],
 ["仓间调拨净额","调入-调出，正为净流入，影响期末库存"],
 ["期末库存量","当日末可售库存，库存勾稽见上"],
 ["期末在途量","当日末已发货未签收数量，在途勾稽见上"],
 ["断货标记","1=当日有需求未满足（断货发生日），0=无"],
 ["期末日标记","1=监控窗口最后一日（2026-11-30），0=其他日"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_日度经营流水台账.xlsx"))

# 附件04：三源口径对账与差异处理台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"周度三源对账",f"{ENTITY} · 经销商×监控周三源口径对账（8经销商×5周）",
 ["经销商ID","周次","周起","周止","工作日数","ERP发货额(元)","日报进货额(元)","统一确认进货额(元)","进货口径差(元)","平台流水销售额(元)","经销商日报销售额(元)","口径调整净额(元)","统一确认销售额(元)","核对状态"],
 [[w["dealer"],w["wi"],DATES[w["a"]],DATES[w["b"]],w["days"],f2(w["ship_amt"]),f2(w["report_recv"]),f2(w["recv_amt"]),f2(w["recv_gap"]),f2(w["platform_raw"]),f2(w["report_sales"]),f2(w["adj_sales"]),f2(w["term_amt"]),"已核对"] for w in WEEKS],
 [12,8,12,12,10,16,16,16,14,16,16,14,16,10],{2:"yyyy-mm-dd",3:"yyyy-mm-dd",5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2},
 ["统一确认进货额=Σ签收量×供货价（签收口径）；统一确认销售额=Σ终端动销×供货价（去重合并口径）。",
  "口径调整净额=Σ差异处理记录调整金额（销售口径）；平台流水销售额=统一确认销售额-口径调整净额。",
  "进货口径差=日报进货额-统一确认进货额，由进货类差异记录解释；日报销售额为信息列，不参与调整闭合。"])
sheet_table(wb,"差异处理记录",f"{ENTITY} · 三源口径差异处理记录（{len(DIFFS)}条）",
 ["记录ID","经销商ID","周次","差异类型","涉及口径","差异说明","原始差异额(元)","调整金额(元)","处理规则","处理状态"],
 [[x["id"],x["dealer"],x["wi"],x["dtype"],x["scope"],x["note"],f2(x["raw"]),f2(x["adj"]),x["rule"],x["status"]] for x in DIFFS],
 [12,12,8,14,10,56,14,14,40,10],{7:NUM2,8:NUM2},
 ["调整金额带符号：补报/补记/重分类为正，冲正/时滞调整为负；销售口径调整合计=周度对账口径调整净额。",
  "进货口径调整合计=周度对账进货口径差的相反数（统一进货=日报进货+进货调整）。"])
sheet_table(wb,"口径规则说明",f"{ENTITY} · 三源口径统一规则",["规则","说明"],[
 ["去重规则","平台后台订单与门店POS小票按订单号去重，同一订单双报时保留平台口径"],
 ["时滞规则","平台流水按成交日、经销商日报按营业日归集，跨日差异按平台日重分类"],
 ["进货口径","统一按签收日确认进货；ERP发货与签收跨日差异计入在途，不计入进货"],
 ["销售口径","统一确认销售额=平台流水销售额+口径调整净额=Σ终端动销×供货价"],
 ["周报口径","监控周=自2026-11-01起每7天一档（W5为11-29~11-30两天），周报=日度加总"],
 ["闭合要求","每条差异记录须有处理规则与状态；调整金额合计与周度对账列一致，差异=0"]],
 [16,110])
wb.save(os.path.join(ATT,"附件04_三源口径对账与差异处理台账.xlsx"))

# 附件05：风险阈值与健康度评分矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"风险阈值矩阵",f"{ENTITY} · 经销商×SKU风险阈值矩阵",["风险类型","触发条件","阈值","判定粒度","处置方向"],[
 ["压货过度","期末可销天数>40天","期末库存÷日均出库>40","经销商×SKU","节前压货消化，控制后续补货"],
 ["动销不足","日均出库<SKU基准日均出库×60%","基准×0.60","经销商×SKU","拉动动销，调整陈列与促销"],
 ["效期风险","期末可销天数>SKU剩余效期天数","可销天数>效期至-基准日","经销商×SKU","临期清库，优先动销短效期SKU"],
 ["断货SKU","窗口内断货天数≥3天","断货天数≥3","经销商×SKU","紧急补货，恢复区域供应"],
 ["呆滞库存","期末库存-日均出库×45天>0","超45天可销部分","经销商×SKU","呆滞部分降价/退换处理"]],
 [14,52,26,18,44])
sheet_table(wb,"健康度评分规则",f"{ENTITY} · 经销商健康度评分与分档",["项目","权重/阈值","说明"],[
 ["压货过度占比","权重20","扣分=20×压货过度SKU对数÷15"],
 ["动销不足占比","权重20","扣分=20×动销不足SKU对数÷15"],
 ["效期风险占比","权重25","扣分=25×效期风险SKU对数÷15"],
 ["断货占比","权重15","扣分=15×断货SKU对数÷15"],
 ["呆滞金额占比","权重20","扣分=20×呆滞金额÷期末库存金额"],
 ["断货率","权重10","扣分=10×断货SKU日数÷(15×30)"],
 ["健康度评分","score=100-Σ扣分","范围0~100，越高越健康"],
 ["健康档","score≥85","健康推进，常规监控"],
 ["关注档","70≤score<85","重点关注，定向辅导"],
 ["预警档","62≤score<70","预警调整，限期整改"],
 ["高危档","score<62","专项整改，公司介入"]],
 [20,20,72])
sheet_table(wb,"结论判定矩阵",f"{ENTITY} · 经销商最终结论判定矩阵（互斥，按优先级）",["最终结论","适用条件","含义"],[
 ["专项整改","健康度档位=高危","多项风险叠加，需公司层面介入"],
 ["断货应急","断货率>15%或断货SKU对数≥2","区域供应中断风险，优先恢复供货"],
 ["效期清库","效期风险SKU对数≥1","存在无法按期动销完的库存，需清库"],
 ["压货消化","压货过度SKU对数≥2或期末可销天数>40","节前压货过度，需消化库存"],
 ["动销拉动","动销不足SKU对数≥3","整体动销偏弱，需拉动销售"],
 ["预警调整","健康度档位=预警（未触发上述）","指标预警，需调整经营动作"],
 ["重点关注","健康度档位=关注","轻度风险，定向辅导"],
 ["健康推进","健康度档位=健康","经营健康，常规推进"]],
 [14,52,60])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["经销商覆盖","8家重点经销商全覆盖","逐项判定=8行"],
 ["SKU覆盖","15个年货节SKU全覆盖","经销商×SKU配对=120对"],
 ["日粒度","8×15×30天=3600行日度流水","断货标记合计=断货SKU日数合计"],
 ["监控周","5个监控周（末周2天）","周度对账=8×5=40行"],
 ["差异记录","三源口径差异处理记录","调整金额合计=周度对账调整列合计"],
 ["库存勾稽","期末库存=期初+签收+调拨-分销-动销","全局勾稽差=0"],
 ["在途勾稽","期末在途=期初在途+发货-签收","全局勾稽差=0"],
 ["金额勾稽","分项合计=合计，差异=0","所有金额差=0.00"]],
 [18,52,44])
wb.save(os.path.join(ATT,"附件05_风险阈值与健康度评分矩阵.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
# 快照行位（公式引用的唯一事实源；行位由数据量决定）
N_DAILY = len(DAILY)                      # 3600
DLV_B = "'日流水底稿'!$B$5:$B$3604"        # 经销商ID
DLV_C = "'日流水底稿'!$C$5:$C$3604"        # SKU编码
DLV_D = "'日流水底稿'!$D$5:$D$3604"        # 发货量
DLV_E = "'日流水底稿'!$E$5:$E$3604"        # 签收量
DLV_F = "'日流水底稿'!$F$5:$F$3604"        # 分销量
DLV_G = "'日流水底稿'!$G$5:$G$3604"        # 动销量
DLV_H = "'日流水底稿'!$H$5:$H$3604"        # 调拨净额
DLV_I = "'日流水底稿'!$I$5:$I$3604"        # 期末库存
DLV_J = "'日流水底稿'!$J$5:$J$3604"        # 期末在途
DLV_K = "'日流水底稿'!$K$5:$K$3604"        # 断货标记
DLV_L = "'日流水底稿'!$L$5:$L$3604"        # 期末日标记
SN = "'监控说明'"
PAIR_M0 = 35                               # 配对底稿数据起始行
DEAL_M0 = 6                                # 经销商主数据起始行
SKU_M0 = 17                                # SKU主数据起始行
WEEK_M0 = 158                              # 周度对账数据起始行
DIFF_M0 = 201                              # 差异记录数据起始行
N_DIFFS = len(DIFFS)
G_TOTAL = lambda col: f"=SUM({col}$4:{col}$123)"

# ===== Sheet 1: 监控结论总览 =====
wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 年货节前重点经销商进销存专项监控报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),(4,"监控窗口天数",DAYS,INT),(5,"经销商数",len(DEALERS),INT),
 (6,"SKU数",len(SKUS),INT),(7,"监控周数",N_WEEKS,INT),(8,"日流水行数",N_DAILY,INT),
 (9,"压货过度线（可销天数）",PRESS_DAYS,INT),(10,"呆滞天数阈值",STALL_DAYS,INT),
 (11,"动销不足系数",STALL_RATIO,PCT6),(12,"断货判定天数",STOCKOUT_DAYS,INT),
 (13,"健康度-健康线",SCORE_HEALTH,NUM2),(14,"健康度-关注线",SCORE_WATCH,NUM2),(15,"健康度-预警线",SCORE_WARN,NUM2),
 (16,"断货应急率",D("0.15"),PCT6),
 (17,"扣分-压货过度权重",W_PRESS,NUM2),(18,"扣分-动销不足权重",W_STALL,NUM2),(19,"扣分-效期风险权重",W_EXPIRY,NUM2),
 (20,"扣分-断货占比权重",W_STOCKOUT,NUM2),(21,"扣分-呆滞金额权重",W_STALE_AMT,NUM2),(22,"扣分-断货率权重",W_STOCKOUT_RATE,NUM2),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,25,j,h,bold=True,fill=HDR)
J="'经销商健康度判定'"; F2="'经销商SKU复算'"
overview=[
 ["监控经销商数",(f"=COUNTA({J}!A4:A11)",8),"8家重点经销商全覆盖"],
 ["监控SKU数",(f"=COUNTA({SN}!A{SKU_M0}:A{SKU_M0+len(SKUS)-1})",15),"年货节SKU全覆盖"],
 ["经销商×SKU配对数",(f"=COUNTA({SN}!A{PAIR_M0}:A{PAIR_M0+119})",120),"8×15=120对"],
 ["日度流水行数",(f"=COUNTA('日流水底稿'!A5:A{4+N_DAILY})",N_DAILY),"8×15×30天"],
 ["监控周对账行数",(f"=COUNTA({SN}!A{WEEK_M0}:A{WEEK_M0+39})",40),"8经销商×5监控周"],
 ["差异处理记录数",(f"=COUNTA({SN}!A{DIFF_M0}:A{DIFF_M0+N_DIFFS-1})",N_DIFFS),"三源口径差异记录"],
 ["断货SKU日数合计",(f"=SUM({F2}!S4:S123)",TOT["stockout_cells"]),"断货天数合计"],
 ["压货过度SKU对数",(f'=COUNTIF({F2}!AK4:AK123,1)',CNT_FLAGS["f_press"]),"可销天数>40"],
 ["动销不足SKU对数",(f'=COUNTIF({F2}!AL4:AL123,1)',CNT_FLAGS["f_stall"]),"日均出库<基准×60%"],
 ["效期风险SKU对数",(f'=COUNTIF({F2}!AM4:AM123,1)',CNT_FLAGS["f_expiry"]),"可销天数>剩余效期"],
 ["断货SKU对数",(f'=COUNTIF({F2}!AN4:AN123,1)',CNT_FLAGS["f_stockout"]),"断货天数≥3"],
 ["风险对数并集",(f'=COUNTIF({F2}!AO4:AO123,1)',CNT_FLAGS["f_any"]),"任一风险标记=1"],
 ["风险标记合计",(f"=SUM({F2}!AP4:AP123)",sum(p['m']['f_count'] for p in PAIRS)),"四类标记合计"],
 ["健康档-健康",(f'=COUNTIF({J}!W4:W11,"健康")',CNT_GRADE["健康"]),"score≥85"],
 ["健康档-关注",(f'=COUNTIF({J}!W4:W11,"关注")',CNT_GRADE["关注"]),"70≤score<85"],
 ["健康档-预警",(f'=COUNTIF({J}!W4:W11,"预警")',CNT_GRADE["预警"]),"62≤score<70"],
 ["健康档-高危",(f'=COUNTIF({J}!W4:W11,"高危")',CNT_GRADE["高危"]),"score<62"],
 ["出库金额合计",(f"=SUM({F2}!AG4:AG123)",float(TOT["out"])),"分销+动销×供货价"],
 ["期末库存金额合计",(f"=SUM({F2}!AH4:AH123)",float(TOT["stock_end"])),"期末库存×供货价"],
 ["统一确认销售额合计",(f"=SUM({SN}!M{WEEK_M0}:M{WEEK_M0+39})",float(TOT["unified_sales"])),"周度对账合计"],
 ["统一确认进货额合计",(f"=SUM({SN}!H{WEEK_M0}:H{WEEK_M0+39})",float(TOT["unified_recv"])),"周度对账合计"],
]
for i,row in enumerate(overview,26):
    for j,v in enumerate(row,1):
        fmt = NUM2 if j==2 and i in (43,44,45,46) else (INT if j==2 else None)
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,20,40]); wrap_all(ws,1)

# ===== Sheet 2: 经销商SKU复算 =====
ws=wb.create_sheet("经销商SKU复算")
fh=["配对键","经销商ID","SKU编码","经销商名称","SKU名称","品类","供货单价(元/件)","效期至","剩余效期天数","礼盒标记","基准日均出库(件/天)","期初库存(件)","期初在途(件)",
    "发货量(件)","签收量(件)","分销量(件)","动销量(件)","调拨净额(件)","断货天数",
    "期末库存(件)","期末在途(件)","日均出库(件/天)","可销天数","周转天数","呆滞库存量(件)","呆滞占比","临期风险量(件)","断货率","动销率",
    "发货金额(元)","签收金额(元)","动销金额(元)","出库金额(元)","库存金额(元)","呆滞金额(元)","临期金额(元)",
    "压货过度","动销不足","效期风险","断货SKU","风险对","风险标记数","断货损失金额(元)"]
ws.cell(1,1,f"{ENTITY} · 经销商×SKU进销存复算（8×15=120对）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
REPORT_SERIAL = float(to_excel(REPORT_DATE))
for i,p in enumerate(PAIRS):
    row=4+i; m=p["m"]; s=p["sku"]; mr=PAIR_M0+i
    cost=float(s["cost"]); base_daily=float(s["base_daily"])
    vals=[
      f'{p["dealer"]["id"]}|{s["code"]}', p["dealer"]["id"], s["code"],
      (f"={SN}!$C${mr}",p["dealer"]["name"]),
      (f"={SN}!$E${mr}",s["name"]),
      (f"={SN}!$F${mr}",s["cat"]),
      (f"={SN}!$G${mr}",cost),
      (f"={SN}!$H${mr}",float(to_excel(s["expiry"]))),
      (f"=H{row}-'监控结论总览'!$B$3",float(m["expiry_days"])),
      (f"={SN}!$I${mr}",s["gift"]),
      (f"={SN}!$J${mr}",base_daily),
      (f"={SN}!$K${mr}",p["open_stock"]),
      (f"={SN}!$L${mr}",p["open_transit"]),
      (f"=SUMIFS({DLV_D},{DLV_B},$B{row},{DLV_C},$C{row})",m["ship"]),
      (f"=SUMIFS({DLV_E},{DLV_B},$B{row},{DLV_C},$C{row})",m["recv"]),
      (f"=SUMIFS({DLV_F},{DLV_B},$B{row},{DLV_C},$C{row})",m["dist"]),
      (f"=SUMIFS({DLV_G},{DLV_B},$B{row},{DLV_C},$C{row})",m["term"]),
      (f"=SUMIFS({DLV_H},{DLV_B},$B{row},{DLV_C},$C{row})",m["transfer"]),
      (f"=COUNTIFS({DLV_B},$B{row},{DLV_C},$C{row},{DLV_K},1)",m["stockout_days"]),
      (f"=L{row}+O{row}+R{row}-P{row}-Q{row}",m["stock_end"]),
      (f"=M{row}+N{row}-O{row}",m["transit_end"]),
      (f"=(P{row}+Q{row})/'监控结论总览'!$B$4",float(m["daily_out"])),
      (f"=IF(V{row}=0,IF(T{row}>0,9999,0),T{row}/MAX(V{row},0.000001))",float(m["sell_days"])),
      (f"=IF(P{row}+Q{row}=0,0,'监控结论总览'!$B$4*(L{row}+T{row})/2/MAX(P{row}+Q{row},1))",float(m["turn_days"])),
      (f"=MAX(0,T{row}-V{row}*'监控结论总览'!$B$10)",float(m["stale_qty"])),
      (f"=IF(T{row}=0,0,Y{row}/MAX(T{row},1))",float(m["stale_ratio"])),
      (f"=MIN(T{row},MAX(0,T{row}-I{row}*V{row}))",float(m["expiry_risk_qty"])),
      (f"=S{row}/'监控结论总览'!$B$4",float(m["stockout_rate"])),
      (f"=IF(P{row}+Q{row}=0,0,Q{row}/MAX(P{row}+Q{row},1))",float(m["sellthrough"])),
      (f"=N{row}*G{row}",f2(m["ship"]*D(cost))),
      (f"=O{row}*G{row}",f2(m["recv"]*D(cost))),
      (f"=Q{row}*G{row}",f2(m["term"]*D(cost))),
      (f"=(P{row}+Q{row})*G{row}",f2((m["dist"]+m["term"])*D(cost))),
      (f"=T{row}*G{row}",f2(m["stock_end"]*D(cost))),
      (f"=Y{row}*G{row}",f2(m["stale_qty"]*D(cost))),
      (f"=AA{row}*G{row}",f2(m["expiry_risk_qty"]*D(cost))),
      (f"=IF(AND(T{row}>0,W{row}>'监控结论总览'!$B$9),1,0)",m["f_press"]),
      (f"=IF(V{row}<'监控结论总览'!$B$11*K{row},1,0)",m["f_stall"]),
      (f"=IF(AND(T{row}>0,W{row}>I{row}),1,0)",m["f_expiry"]),
      (f"=IF(S{row}>='监控结论总览'!$B$12,1,0)",m["f_stockout"]),
      (f"=IF(OR(AK{row}=1,AL{row}=1,AM{row}=1,AN{row}=1),1,0)",m["f_any"]),
      (f"=AK{row}+AL{row}+AM{row}+AN{row}",m["f_count"]),
      (f"=SUMIFS('日流水底稿'!$M$5:$M$3604,{DLV_B},$B{row},{DLV_C},$C{row})*G{row}",f2(m["unmet"]*D(cost))),
    ]
    fmts={7:NUM2,8:"yyyy-mm-dd",9:'0.00',10:INT,11:'0.00',12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,
          20:INT,21:INT,22:'0.00',23:'0.00',24:'0.00',25:'0.00',26:INT,27:'0.00',28:PCT6,29:PCT6,
          30:NUM2,31:NUM2,32:NUM2,33:NUM2,34:NUM2,35:NUM2,36:NUM2,37:INT,38:INT,39:INT,40:INT,41:INT,42:INT,43:NUM2}
    for j,v in enumerate(vals,1):
        put(ws,row,j,v,fmt=fmts.get(j))
widths=[14,10,10,16,34,12,14,14,12,9,13,10,10,10,10,10,10,11,9,10,10,11,10,10,10,10,9,11,9,9,13,13,13,13,13,13,13,8,8,8,8,8,8]
autowidth(ws,widths); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets: 总览/复算 done")

# ===== Sheet 3: 经销商健康度判定 =====
ws=wb.create_sheet("经销商健康度判定")
dh=["经销商ID","经销商名称","合作层级","仓库面积㎡","年货节目标(万元)","期末库存金额(元)","出库金额(元)","动销金额(元)","发货金额(元)","签收金额(元)",
    "压货过度对数","动销不足对数","效期风险对数","断货对数","风险对数并集","风险标记合计","断货天数合计","断货率","呆滞金额(元)","呆滞占比","期末可销天数",
    "健康度评分","健康度档位","最终结论","调整建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 8家重点经销商年货节健康度判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
SUG_OWNER = {"专项整改":("渠道总监+区域销售经理","7日"),"断货应急":("区域销售经理+供应链专员","3日"),
             "效期清库":("渠道经理+促销专员","7日"),"压货消化":("渠道经理+经销商运营专员","14日"),
             "动销拉动":("渠道经理+终端督导","14日"),"预警调整":("渠道经理","30日"),
             "重点关注":("经销商运营专员","30日"),"健康推进":("经销商运营专员","季度复盘")}
for di,d in enumerate(DEALERS):
    row=4+di; a=DEALER_AGG[d["id"]]; mr=DEAL_M0+di
    concl=a["conclusion"]; owner,deadline=SUG_OWNER[concl]
    # 调整建议文本（按结论与实算风险生成）
    risk_parts=[]
    if a["n_press"]: risk_parts.append(f'压货过度{a["n_press"]}对')
    if a["n_stall"]: risk_parts.append(f'动销不足{a["n_stall"]}对')
    if a["n_expiry"]: risk_parts.append(f'效期风险{a["n_expiry"]}对')
    if a["n_stockout"]: risk_parts.append(f'断货SKU{a["n_stockout"]}对')
    risk_txt="、".join(risk_parts) if risk_parts else "无显著风险"
    sugg_map={
     "专项整改":f'专项整改：{risk_txt}，健康度评分{float(a["score"]):.2f}分（高危档）；冻结新增压货审批，公司层面成立专项组进驻复盘备货与动销链路，7日内提交整改方案。',
     "断货应急":f'断货应急：{risk_txt}，断货率{float(a["stockout_rate"])*100:.2f}%；立即启动紧急补货与仓间调拨，优先保障年货节礼盒与奶粉SKU供应，3日内恢复断货SKU到货。',
     "效期清库":f'效期清库：{risk_txt}，存在库存无法在效期内动销完的SKU；对短效期SKU启动临期促销与搭赠，优先向动销快的区域调拨，7日内制定清库计划。',
     "压货消化":f'压货消化：{risk_txt}，期末可销天数{float(a["sell_days_amt"]):.1f}天超压货线；暂停新增压货，针对高库存SKU开展节前促销与混搭销售，14日内将可销天数降至40天以内。',
     "动销拉动":f'动销拉动：{risk_txt}，整体动销偏弱；针对动销不足SKU加强终端陈列、满减与平台流量投放，联动经销商下游网点拉动分销，14日内提升日均出库。',
     "预警调整":f'预警调整：{risk_txt}，健康度评分{float(a["score"]):.2f}分（预警档）；复核备货节奏与动销节奏匹配度，下轮监控周期复验指标。',
     "重点关注":f'重点关注：{risk_txt}，健康度评分{float(a["score"]):.2f}分（关注档）；定向辅导库存与动销管理，纳入下轮重点跟踪名单。',
     "健康推进":f'健康推进：{risk_txt}，健康度评分{float(a["score"]):.2f}分（健康档）；维持现行备货与动销节奏，按季度复盘健康度。',
    }
    vals=[
      d["id"],
      (f"={SN}!$C${mr}",d["name"]),
      (f"={SN}!$F${mr}",d["tier"]),
      (f"={SN}!$G${mr}",d["area"]),
      (f"={SN}!$H${mr}",d["target"]),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AH$4:$AH$123)",f2(a["stock_end_amt"])),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AG$4:$AG$123)",f2(a["out_amt"])),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AF$4:$AF$123)",f2(a["term_amt"])),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AD$4:$AD$123)",f2(a["ship_amt"])),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AE$4:$AE$123)",f2(a["recv_amt"])),
      (f"=COUNTIFS('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AK$4:$AK$123,1)",a["n_press"]),
      (f"=COUNTIFS('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AL$4:$AL$123,1)",a["n_stall"]),
      (f"=COUNTIFS('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AM$4:$AM$123,1)",a["n_expiry"]),
      (f"=COUNTIFS('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AN$4:$AN$123,1)",a["n_stockout"]),
      (f"=COUNTIFS('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AO$4:$AO$123,1)",a["n_any"]),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AP$4:$AP$123)",a["f_total"]),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$S$4:$S$123)",a["stockout_days"]),
      (f"=Q{row}/('监控结论总览'!$B$6*'监控结论总览'!$B$4)",float(a["stockout_rate"])),
      (f"=SUMIF('经销商SKU复算'!$B$4:$B$123,$A{row},'经销商SKU复算'!$AI$4:$AI$123)",f2(a["stale_amt"])),
      (f"=IF(F{row}=0,0,S{row}/MAX(F{row},1))",float(a["stale_ratio"])),
      (f"=IF(G{row}=0,IF(F{row}>0,9999,0),F{row}*'监控结论总览'!$B$4/MAX(G{row},0.000001))",float(a["sell_days_amt"])),
      (f"=100-('监控结论总览'!$B$17*K{row}+'监控结论总览'!$B$18*L{row}+'监控结论总览'!$B$19*M{row}+'监控结论总览'!$B$20*N{row})/'监控结论总览'!$B$6-'监控结论总览'!$B$21*T{row}-'监控结论总览'!$B$22*R{row}",float(a["score"])),
      (f"=IF(V{row}>='监控结论总览'!$B$13,\"健康\",IF(V{row}>='监控结论总览'!$B$14,\"关注\",IF(V{row}>='监控结论总览'!$B$15,\"预警\",\"高危\")))",a["grade"]),
      (f"=IF(W{row}=\"高危\",\"专项整改\",IF(OR(R{row}>'监控结论总览'!$B$16,N{row}>=2),\"断货应急\",IF(M{row}>0,\"效期清库\",IF(OR(K{row}>=2,U{row}>'监控结论总览'!$B$9),\"压货消化\",IF(L{row}>=3,\"动销拉动\",IF(W{row}=\"预警\",\"预警调整\",IF(W{row}=\"关注\",\"重点关注\",\"健康推进\")))))))",concl),
      sugg_map[concl], owner, deadline,
    ]
    fmts={4:INT,5:NUM2,6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:PCT6,19:NUM2,20:PCT6,21:'0.00',22:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
autowidth(ws,[10,18,10,12,16,14,12,12,12,12,11,11,11,10,11,11,10,9,9,10,10,11,10,10,12,60,16,10]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheet 判定 done")

# ===== Sheet 4: 口径统一核验 =====
ws=wb.create_sheet("口径统一核验")
ws.cell(1,1,f"{ENTITY} · 三源口径统一与勾稽核验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值(公式)","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
RC="'经销商SKU复算'"; DY="'日流水底稿'"; SM=SN
DIFF_END = DIFF_M0 + N_DIFFS - 1
checks=[]
def ck(name,lf,lv,rf,rv,fmt,note,eps=0.005):
    checks.append((name,lf,lv,rf,rv,fmt,note,eps))
# A. 覆盖与行数
ck("日流水总行数",f"=COUNTA({DY}!$A$5:$A${4+N_DAILY})",N_DAILY,3600,3600,INT,"8×15×30=3600",0)
for di,d in enumerate(DEALERS):
    ck(f"经销商{d['id']}日流水行数",f'=COUNTIFS({DY}!$B$5:$B${4+N_DAILY},"{d["id"]}")',len(SKUS)*DAYS,len(SKUS)*DAYS,INT,"15SKU×30天=450",0)
for code in ("LB-01","MB-01","MF-01"):
    ck(f"SKU{code}日流水行数",f'=COUNTIFS({DY}!$C$5:$C${4+N_DAILY},"{code}")',len(DEALERS)*DAYS,len(DEALERS)*DAYS,INT,"8经销商×30天=240",0)
ck("经销商×SKU配对底稿行数",f"=COUNTA({SM}!$A${PAIR_M0}:$A${PAIR_M0+119})",120,120,INT,"8×15=120对",0)
ck("周度三源对账行数",f"=COUNTA({SM}!$A${WEEK_M0}:$A${WEEK_M0+39})",40,40,INT,"8经销商×5监控周",0)
ck("差异处理记录行数",f"=COUNTA({SM}!$A${DIFF_M0}:$A${DIFF_END})",N_DIFFS,N_DIFFS,INT,"三源口径差异记录",0)
# B. 金额勾稽（元）
ck("发货金额勾稽",f"=SUM({RC}!$AD$4:$AD$123)",float(TOT["ship"]),f"=SUM({SM}!$F${WEEK_M0}:$F${WEEK_M0+39})",float(TOT["ship"]),NUM2,"复算发货金额=周度ERP发货额合计")
ck("统一进货金额勾稽",f"=SUM({RC}!$AE$4:$AE$123)",float(TOT["recv"]),f"=SUM({SM}!$H${WEEK_M0}:$H${WEEK_M0+39})",float(TOT["recv"]),NUM2,"复算签收金额=周度统一进货额合计")
ck("统一销售金额勾稽",f"=SUM({RC}!$AF$4:$AF$123)",float(TOT["term"]),f"=SUM({SM}!$M${WEEK_M0}:$M${WEEK_M0+39})",float(TOT["term"]),NUM2,"复算动销金额=周度统一销售额合计")
ck("出库金额合计",f"=SUM({RC}!$AG$4:$AG$123)",float(TOT["out"]),float(TOT["out"]),float(TOT["out"]),NUM2,"分销+动销×供货价",0.005)
ck("期末库存金额合计",f"=SUM({RC}!$AH$4:$AH$123)",float(TOT["stock_end"]),float(TOT["stock_end"]),float(TOT["stock_end"]),NUM2,"期末库存×供货价",0.005)
# C. 件数勾稽
ck("期末库存件数勾稽",f"=SUMIFS({DY}!$I$5:$I${4+N_DAILY},{DY}!$L$5:$L${4+N_DAILY},1)",float(sum(D(p['m']['stock_end']) for p in PAIRS)),f"=SUM({RC}!$T$4:$T$123)",float(sum(D(p['m']['stock_end']) for p in PAIRS)),INT,"底稿期末日库存=复算期末库存",0)
ck("期末在途件数勾稽",f"=SUMIFS({DY}!$J$5:$J${4+N_DAILY},{DY}!$L$5:$L${4+N_DAILY},1)",float(sum(D(p['m']['transit_end']) for p in PAIRS)),f"=SUM({RC}!$U$4:$U$123)",float(sum(D(p['m']['transit_end']) for p in PAIRS)),INT,"底稿期末日在途=复算期末在途",0)
ck("断货天数勾稽",f"=COUNTIFS({DY}!$K$5:$K${4+N_DAILY},1)",TOT["stockout_cells"],f"=SUM({RC}!$S$4:$S$123)",TOT["stockout_cells"],INT,"底稿断货标记=复算断货天数合计",0)
ck("断货损失金额合计",f"=SUM({RC}!$AQ$4:$AQ$123)",float(sum(D(p['m']['unmet'])*p['sku']['cost'] for p in PAIRS)),float(sum(D(p['m']['unmet'])*p['sku']['cost'] for p in PAIRS)),float(sum(D(p['m']['unmet'])*p['sku']['cost'] for p in PAIRS)),NUM2,"未满足需求×供货价",0.005)
# D. 库存/在途全局勾稽（件数）
ck("库存全局勾稽",f"=SUM({RC}!$T$4:$T$123)",float(sum(D(p['m']['stock_end']) for p in PAIRS)),
   f"=SUM({RC}!$L$4:$L$123)+SUM({RC}!$O$4:$O$123)+SUM({RC}!$R$4:$R$123)-SUM({RC}!$P$4:$P$123)-SUM({RC}!$Q$4:$Q$123)",
   float(sum(D(p['m']['stock_end']) for p in PAIRS)),INT,"期末=期初+签收+调拨-分销-动销（全局）",0)
ck("在途全局勾稽",f"=SUM({RC}!$U$4:$U$123)",float(sum(D(p['m']['transit_end']) for p in PAIRS)),
   f"=SUM({RC}!$M$4:$M$123)+SUM({RC}!$N$4:$N$123)-SUM({RC}!$O$4:$O$123)",
   float(sum(D(p['m']['transit_end']) for p in PAIRS)),INT,"期末在途=期初在途+发货-签收（全局）",0)
# E. 差异调整勾稽
adj_sales_tot = sum((x["adj"] for x in DIFFS if x["scope"] == "销售"), D("0.00"))
adj_recv_tot = sum((x["adj"] for x in DIFFS if x["scope"] == "进货"), D("0.00"))
wk_adj_sales = sum((w["adj_sales"] for w in WEEKS), D("0.00"))
wk_adj_recv_gap = sum((w["recv_amt"] - w["report_recv"] for w in WEEKS), D("0.00"))
ck("销售口径调整勾稽",f'=SUMIFS({SM}!$H${DIFF_M0}:$H${DIFF_END},{SM}!$E${DIFF_M0}:$E${DIFF_END},"销售")',float(adj_sales_tot),f"=SUM({SM}!$L${WEEK_M0}:$L${WEEK_M0+39})",float(wk_adj_sales),NUM2,"差异记录销售调整=周度口径调整净额合计")
ck("进货口径调整勾稽",f'=SUMIFS({SM}!$H${DIFF_M0}:$H${DIFF_END},{SM}!$E${DIFF_M0}:$E${DIFF_END},"进货")',float(adj_recv_tot),
   f"=SUM({SM}!$H${WEEK_M0}:$H${WEEK_M0+39})-SUM({SM}!$G${WEEK_M0}:$G${WEEK_M0+39})",float(wk_adj_recv_gap*-1*-1),NUM2,"差异记录进货调整=统一进货-日报进货")
ck("平台流水销售额勾稽",f"=SUM({SM}!$J${WEEK_M0}:$J${WEEK_M0+39})",float(sum(w['platform_raw'] for w in WEEKS)),
   f"=SUM({SM}!$M${WEEK_M0}:$M${WEEK_M0+39})-SUM({SM}!$L${WEEK_M0}:$L${WEEK_M0+39})",float(sum(w['platform_raw'] for w in WEEKS)),NUM2,"平台流水=统一销售-调整净额")
r=4
for name,lf,lv,rf,rv,fmt,note,eps in checks:
    put(ws,r,1,name); put(ws,r,2,(lf,lv),fmt=fmt)
    if isinstance(rf,str) and rf.startswith("="):
        put(ws,r,3,(rf,rv),fmt=fmt)
    else:
        put(ws,r,3,rf,fmt=fmt)
    put(ws,r,4,(f"=ROUND(B{r}-C{r},{2 if fmt==NUM2 else 0})",0),fmt=NUM2 if fmt==NUM2 else INT)
    put(ws,r,5,(f'=IF(ABS(D{r})<={eps},"通过","失败")',"通过")); put(ws,r,6,note)
    r+=1
put(ws,r+1,1,"勾稽说明",bold=True); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=6)
for k,n in enumerate(["所有金额勾稽差必须为0.00；所有计数勾稽差必须为0。",
  "库存/在途勾稽基于日粒度期末日标记行汇总，验证递推库存与期间净流量一致。",
  "三源口径：平台流水与经销商日报按订单号去重，差异经差异处理记录调整后与日度动销统一。"],r+2):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[24,18,18,12,10,56]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheet 核验 done, checks=",len(checks))

# ===== Sheet 5: 风险清单与建议 =====
ws=wb.create_sheet("风险清单与建议")
rh=["序号","经销商ID","经销商名称","SKU编码","SKU名称","品类","风险类型","触发说明","期末库存(件)","日均出库(件/天)","可销天数","断货天数","期末库存金额(元)","处理建议","责任岗位","时限"]
ws.cell(1,1,f"{ENTITY} · 经销商×SKU风险清单（逐条风险标记）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
RISK_META=[
 ("f_press","压货过度","期末可销天数>40天","可销天数{:.1f}天>40天","暂停新增压货，节前促销消化库存，14日内可销天数≤40天","渠道经理+经销商运营专员","14日"),
 ("f_stall","动销不足","日均出库<SKU基准×60%","日均出库{:.2f}件<基准{:.2f}×60%","加强终端陈列/满减/平台流量投放，联动下游网点，14日内回升至基准60%以上","渠道经理+终端督导","14日"),
 ("f_expiry","效期风险","可销天数>剩余效期天数","可销天数{:.1f}天>剩余效期{:.0f}天","临期清库：短效期SKU促销搭赠，优先调拨至动销快区域，7日内制定清库计划","渠道经理+促销专员","7日"),
 ("f_stockout","断货SKU","窗口内断货天数≥3天","断货天数{}天≥3天","紧急补货+仓间调拨，优先保障年货节礼盒与奶粉SKU，3日内恢复到货","区域销售经理+供应链专员","3日"),
]
FLAG_ORDER={"f_press":0,"f_stall":1,"f_expiry":2,"f_stockout":3}
risk_rows=[]
for i,p in enumerate(PAIRS):
    m=p["m"]; rr=4+i
    for key,rname,thresh,desc_tpl,sugg,owner,deadline in RISK_META:
        if m[key]:
            if key=="f_press": desc=desc_tpl.format(float(m["sell_days"]))
            elif key=="f_stall": desc=desc_tpl.format(float(m["daily_out"]),float(p["sku"]["base_daily"]))
            elif key=="f_expiry": desc=desc_tpl.format(float(m["sell_days"]),float(m["expiry_days"]))
            else: desc=desc_tpl.format(m["stockout_days"])
            risk_rows.append((p["di"],p["si"],FLAG_ORDER[key],i,key,rname,desc,rr,sugg,owner,deadline))
risk_rows.sort(key=lambda x:(x[0],x[1],x[2]))
for n,(di,si,_,i,key,rname,desc,rr,sugg,owner,deadline) in enumerate(risk_rows,1):
    p=PAIRS[i]; m=p["m"]
    vals=[
      n, p["dealer"]["id"], (f"='经销商SKU复算'!D{rr}",p["dealer"]["name"]), p["sku"]["code"],
      (f"='经销商SKU复算'!E{rr}",p["sku"]["name"]), (f"='经销商SKU复算'!F{rr}",p["sku"]["cat"]),
      rname, desc,
      (f"='经销商SKU复算'!T{rr}",m["stock_end"]), (f"='经销商SKU复算'!V{rr}",float(m["daily_out"])),
      (f"='经销商SKU复算'!W{rr}",float(m["sell_days"])), (f"='经销商SKU复算'!S{rr}",m["stockout_days"]),
      (f"='经销商SKU复算'!AH{rr}",f2(m["stock_end"]*D(p["sku"]["cost"]))),
      sugg, owner, deadline,
    ]
    fmts={9:INT,10:'0.00',11:'0.00',12:INT,13:NUM2}
    for j,v in enumerate(vals,1): put(ws,3+n,j,v,fmt=fmts.get(j))
autowidth(ws,[6,10,16,10,32,10,10,40,10,12,10,9,14,52,20,8]); wrap_all(ws,1); ws.freeze_panes="A4"
N_RISK_ROWS=len(risk_rows)
print("risk rows=",N_RISK_ROWS)

# ===== Sheet 6: 日流水底稿 =====
ws=wb.create_sheet("日流水底稿")
ws.cell(1,1,f"{ENTITY} · 日度经营流水底稿（{N_DAILY}行=8经销商×15SKU×30天）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=13)
ws.cell(2,1,"口径：公司压货发货/签收/分销/动销/调拨净额/期末库存/期末在途/断货标记/期末日标记/未满足需求量；金额统一按供货价在复算表核算。").font=NF
ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=13)
for j,h in enumerate(["日期","经销商ID","SKU编码","发货量(件)","签收量(件)","分销量(件)","动销量(件)","调拨净额(件)","期末库存(件)","期末在途(件)","断货标记","期末日标记","未满足需求量(件)"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
ws.row_dimensions[4].height=36
r=5
for row in DAILY:
    unmet=row["desired"]-row["dist"]-row["term"]
    vals=[row["day"],DEALERS[row["di"]]["id"],SKUS[row["si"]]["code"],row["ship"],row["recv"],
          row["dist"],row["term"],row["transfer"],row["stock"],row["transit"],row["flag"],
          1 if row["day"]==DATES[-1] else 0,unmet]
    for j,v in enumerate(vals,1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==1 else (INT if j>=4 else None))
    r+=1
assert r-5==N_DAILY
autowidth(ws,[12,10,10,10,10,10,10,11,10,10,9,10,12]); ws.freeze_panes="A5"
print("底稿 done rows=",r-5)

# ===== Sheet 7: 统计与核验 =====
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 专项监控统计闭合与核验").font=TF; ws.merge_cells("A1:D1")
ws.cell(2,1,"全部勾稽差必须为0；所有金额按含税供货价核算，百分比保留6位小数。").font=NF
ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=4)
_sec(ws,4,1,"一、覆盖统计"); ws.merge_cells("A4:D4")
for j,h in enumerate(["统计项","数值","口径","闭合要求"],1):
    if j>1: put(ws,5,j,h,bold=True)
put(ws,5,1,"统计项",bold=True)
COV=[
 ("经销商数",f"=COUNTA('经销商健康度判定'!A4:A11)",8,"8家重点经销商全覆盖","应等于8"),
 ("SKU数",f"=COUNTA({SN}!A{SKU_M0}:A{SKU_M0+len(SKUS)-1})",15,"15个年货节SKU全覆盖","应等于15"),
 ("经销商×SKU配对",f"=COUNTA({SN}!A{PAIR_M0}:A{PAIR_M0+119})",120,"8×15=120对","应等于120"),
 ("日度流水行数",f"=COUNTA('日流水底稿'!A5:A{4+N_DAILY})",N_DAILY,"8×15×30=3600","应等于3600"),
 ("监控周对账行数",f"=COUNTA({SN}!A{WEEK_M0}:A{WEEK_M0+39})",40,"8经销商×5监控周","应等于40"),
 ("差异处理记录",f"=COUNTA({SN}!A{DIFF_M0}:A{DIFF_END})",N_DIFFS,"三源口径差异全记录","应等于差异记录数"),
 ("风险清单条数",f"=COUNTA('风险清单与建议'!A4:A{3+N_RISK_ROWS})",N_RISK_ROWS,"四类风险标记逐条列示","应等于风险标记合计"),
]
r=6
for name,(fml,exp),note,req in [(c[0],(c[1],c[2]),c[3],c[4]) for c in COV]:
    put(ws,r,1,name); put(ws,r,2,(fml,exp)); put(ws,r,3,note); put(ws,r,4,req); r+=1
_sec(ws,r+1,1,"二、流量合计（件数口径）"); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=4)
QROWS=[
 ("发货总量(件)",f"=SUM('日流水底稿'!D5:D{4+N_DAILY})",TOT["ship_q"],"Σ公司压货发货量"),
 ("签收总量(件)",f"=SUM('日流水底稿'!E5:E{4+N_DAILY})",TOT["recv_q"],"Σ签收量"),
 ("分销总量(件)",f"=SUM('日流水底稿'!F5:F{4+N_DAILY})",TOT["dist_q"],"Σ分销出库量"),
 ("动销总量(件)",f"=SUM('日流水底稿'!G5:G{4+N_DAILY})",TOT["term_q"],"Σ终端动销量"),
 ("调拨净额合计(件)",f"=SUM('日流水底稿'!H5:H{4+N_DAILY})",sum(p['m']['transfer'] for p in PAIRS),"Σ调拨净额"),
 ("期末库存总量(件)",f"=SUMIFS('日流水底稿'!I5:I{4+N_DAILY},'日流水底稿'!L5:L{4+N_DAILY},1)",sum(p['m']['stock_end'] for p in PAIRS),"期末日标记行汇总"),
 ("期末在途总量(件)",f"=SUMIFS('日流水底稿'!J5:J{4+N_DAILY},'日流水底稿'!L5:L{4+N_DAILY},1)",sum(p['m']['transit_end'] for p in PAIRS),"期末日标记行汇总"),
 ("断货SKU日数合计",f"=COUNTIFS('日流水底稿'!K5:K{4+N_DAILY},1)",TOT["stockout_cells"],"断货标记=1行数"),
]
r+=2
for name,fml,exp,note in QROWS:
    put(ws,r,1,name); put(ws,r,2,(fml,exp)); put(ws,r,3,note); put(ws,r,4,"与复算表一致"); r+=1
_sec(ws,r+1,1,"三、金额合计（元，供货价口径）"); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=4)
AROWS=[
 ("发货金额合计",f"=SUM('经销商SKU复算'!AD4:AD123)",float(TOT["ship"])),
 ("签收金额合计",f"=SUM('经销商SKU复算'!AE4:AE123)",float(TOT["recv"])),
 ("动销金额合计",f"=SUM('经销商SKU复算'!AF4:AF123)",float(TOT["term"])),
 ("出库金额合计",f"=SUM('经销商SKU复算'!AG4:AG123)",float(TOT["out"])),
 ("期末库存金额合计",f"=SUM('经销商SKU复算'!AH4:AH123)",float(TOT["stock_end"])),
 ("呆滞金额合计",f"=SUM('经销商SKU复算'!AI4:AI123)",float(sum(p['m']['stale_qty']*p['sku']['cost'] for p in PAIRS))),
 ("临期金额合计",f"=SUM('经销商SKU复算'!AJ4:AJ123)",float(sum(p['m']['expiry_risk_qty']*p['sku']['cost'] for p in PAIRS))),
 ("断货损失金额合计",f"=SUM('经销商SKU复算'!AQ4:AQ123)",float(sum(D(p['m']['unmet'])*p['sku']['cost'] for p in PAIRS))),
]
r+=2
for name,fml,exp in AROWS:
    put(ws,r,1,name); put(ws,r,2,(fml,exp),fmt=NUM2); put(ws,r,3,"复算表金额列合计"); put(ws,r,4,"与核验表一致"); r+=1
_sec(ws,r+1,1,"四、风险与结论分布"); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=4)
DROWS=[
 ("压货过度SKU对数",f"=COUNTIF('经销商SKU复算'!AK4:AK123,1)",CNT_FLAGS["f_press"]),
 ("动销不足SKU对数",f"=COUNTIF('经销商SKU复算'!AL4:AL123,1)",CNT_FLAGS["f_stall"]),
 ("效期风险SKU对数",f"=COUNTIF('经销商SKU复算'!AM4:AM123,1)",CNT_FLAGS["f_expiry"]),
 ("断货SKU对数",f"=COUNTIF('经销商SKU复算'!AN4:AN123,1)",CNT_FLAGS["f_stockout"]),
 ("风险对数并集",f"=COUNTIF('经销商SKU复算'!AO4:AO123,1)",CNT_FLAGS["f_any"]),
 ("健康档-健康",f'=COUNTIF(\'经销商健康度判定\'!W4:W11,"健康")',CNT_GRADE["健康"]),
 ("健康档-关注",f'=COUNTIF(\'经销商健康度判定\'!W4:W11,"关注")',CNT_GRADE["关注"]),
 ("健康档-预警",f'=COUNTIF(\'经销商健康度判定\'!W4:W11,"预警")',CNT_GRADE["预警"]),
 ("健康档-高危",f'=COUNTIF(\'经销商健康度判定\'!W4:W11,"高危")',CNT_GRADE["高危"]),
]
r+=2
for name,fml,exp in DROWS:
    put(ws,r,1,name); put(ws,r,2,(fml,exp)); put(ws,r,3,"四类标记互斥并集"); put(ws,r,4,"四类标记合计=并集"); r+=1
_sec(ws,r+1,1,"五、勾稽核验结果"); ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=4)
CHK_END=4+len(checks)-1
VROWS=[
 ("核验项总数",f"=COUNTA('口径统一核验'!A4:A{CHK_END})",len(checks),"覆盖/勾稽/调整三类"),
 ("通过项数",f'=COUNTIF(\'口径统一核验\'!E4:E{CHK_END},"通过")',len(checks),"全部勾稽差=0"),
 ("失败项数",f'=COUNTIF(\'口径统一核验\'!E4:E{CHK_END},"失败")',0,"必须为0"),
]
r+=2
for name,fml,exp,note in VROWS:
    put(ws,r,1,name); put(ws,r,2,(fml,exp)); put(ws,r,3,note); put(ws,r,4,"闭合要求"); r+=1
notes=["勾稽要求：期末库存=期初+签收+调拨净-分销-动销；期末在途=期初在途+发货-签收；分项合计=合计。",
 "三源口径：平台流水与经销商日报按订单号去重，差异经差异处理记录调整后与日度动销统一，调整后差异=0。",
 "监控窗口2026-11-01至2026-11-30共30天，报告基准日2026-12-04；年货节前专项监控与常规月度监控口径区隔。",
 "健康度评分=100-20×压货占比-20×动销占比-25×效期占比-15×断货占比-20×呆滞金额占比-10×断货率，占比=风险对数÷15。"]
for k,n in enumerate(notes,r+2):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,14,44,26]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheet 统计 done")

# ===== Sheet 8: 监控说明（主数据与底稿） =====
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 年货节前重点经销商进销存专项监控 · 主数据与核验底稿").font=TF
ws.merge_cells("A1:M1")
ws.cell(2,1,f"监控窗口{MON_START.isoformat()}~{DATES[-1].isoformat()}（{DAYS}天）；报告基准日{REPORT_DATE.isoformat()}；金额单位：元（含税供货价）。").font=NF
ws.merge_cells("A2:M2")
# --- 经销商主数据 rows 6-13 ---
_sec(ws,3,1,"一、经销商主数据（8家重点经销商）"); ws.merge_cells("A3:M3")
ws.cell(4,1,"单位：仓库面积㎡；年货节目标万元；区域=华东；联系人=区域对接人。").font=NF; ws.merge_cells("A4:M4")
dh2=["经销商ID","简称","全称","所在城市","区域","合作层级","仓库面积(㎡)","年货节目标(万元)","联系人"]
for j,h in enumerate(dh2,1): put(ws,5,j,h,bold=True)
for di,d in enumerate(DEALERS):
    r=DEAL_M0+di
    for j,v in enumerate([d["id"],d["short"],d["name"],d["city"],d["region"],d["tier"],d["area"],d["target"],d["contact"]],1):
        put(ws,r,j,v,fmt=INT if j in (7,8) else None)
# --- SKU主数据 rows 17-31 ---
_sec(ws,15,1,"二、年货节SKU主数据（15个：年货节礼盒5+纸尿裤5+奶粉5）"); ws.merge_cells("A15:J15")
skh=["SKU编码","SKU名称","品类","规格","单位","供货单价(元/件)","建议零售价(元/件)","效期至","礼盒标记","基准日均出库(件/天)"]
for j,h in enumerate(skh,1): put(ws,16,j,h,bold=True)
for si,s in enumerate(SKUS):
    r=SKU_M0+si
    vals=[s["code"],s["name"],s["cat"],s["spec"],s["unit"],f2(s["cost"]),f2(s["retail"]),float(to_excel(s["expiry"])),s["gift"],float(s["base_daily"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (6,7) else ("yyyy-mm-dd" if j==8 else ('0.00' if j==10 else INT if j==9 else None)))
# --- 配对底稿 rows 35-154 ---
_sec(ws,33,1,"三、经销商×SKU配对底稿（120对=8经销商×15SKU，行序=经销商主序×SKU主序）"); ws.merge_cells("A33:M33")
ph=["配对键","经销商ID","经销商名称","SKU编码","SKU名称","品类","供货单价(元/件)","效期至","礼盒标记","基准日均出库(件/天)","期初库存(件)","期初在途(件)","经销商经营画像"]
for j,h in enumerate(ph,1): put(ws,34,j,h,bold=True)
for i,p in enumerate(PAIRS):
    r=PAIR_M0+i; s=p["sku"]; prof=DEALER_PROFILE[p["dealer"]["id"]]
    note=(f"需求系数{prof['demand']}·库存覆盖{prof['cover']}·补货强度{prof['ship']}·断货倾向{prof['stockout']};"
          f"期初库存={p['open_stock']}件≈{float(D(p['open_stock'])/p['base']):.1f}天基准需求")
    vals=[f'{p["dealer"]["id"]}|{s["code"]}',p["dealer"]["id"],p["dealer"]["name"],s["code"],s["name"],s["cat"],
          f2(s["cost"]),float(to_excel(s["expiry"])),s["gift"],float(s["base_daily"]),p["open_stock"],p["open_transit"],note]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j==7 else ("yyyy-mm-dd" if j==8 else ('0.00' if j==10 else INT if j in (9,11,12) else None)))
# --- 周度三源对账 rows 158-197 ---
_sec(ws,156,1,"四、周度三源对账（8经销商×5监控周=40行；监控周=窗口首日起每7天一档，W5=11-29~11-30两天）"); ws.merge_cells("A156:N156")
wh=["经销商ID","周次","周起","周止","天数","ERP发货额(元)","日报进货额(元)","统一确认进货额(元)","进货口径差(元)","平台流水销售额(元)","经销商日报销售额(元)","口径调整净额(元)","统一确认销售额(元)","核对状态"]
for j,h in enumerate(wh,1): put(ws,157,j,h,bold=True)
for i,w in enumerate(WEEKS):
    r=WEEK_M0+i
    vals=[w["dealer"],w["wi"],DATES[w["a"]],DATES[w["b"]],w["days"],f2(w["ship_amt"]),f2(w["report_recv"]),f2(w["recv_amt"]),
          f2(w["recv_gap"]),f2(w["platform_raw"]),f2(w["report_sales"]),f2(w["adj_sales"]),f2(w["term_amt"]),"已核对"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j in (3,4) else (NUM2 if 6<=j<=13 else INT if j in (2,5) else None))
# --- 差异处理记录 rows 201+ ---
_sec(ws,199,1,f"五、三源口径差异处理记录（{N_DIFFS}条；调整金额带符号，补报/补记/重分类为正，冲正/时滞为负）"); ws.merge_cells("A199:J199")
difh=["记录ID","经销商ID","周次","差异类型","涉及口径","差异说明","原始差异额(元)","调整金额(元)","处理规则","处理状态"]
for j,h in enumerate(difh,1): put(ws,200,j,h,bold=True)
for i,x in enumerate(DIFFS):
    r=DIFF_M0+i
    vals=[x["id"],x["dealer"],x["wi"],x["dtype"],x["scope"],x["note"],f2(x["raw"]),f2(x["adj"]),x["rule"],x["status"]]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (7,8) else INT if j==3 else None)
# --- 口径说明 notes ---
nr=DIFF_M0+N_DIFFS+2
_sec(ws,nr,1,"六、口径与勾稽说明"); ws.merge_cells(start_row=nr,start_column=1,end_row=nr,end_column=13)
notes2=[
 "统一确认进货额=Σ签收量×供货价（签收日口径）；统一确认销售额=Σ终端动销×供货价（平台+门店POS按订单号去重合并口径）。",
 "平台流水销售额=统一确认销售额-口径调整净额；日报进货额与统一确认进货额之差由进货类差异记录解释，调整后差异=0。",
 "库存勾稽：期末库存=期初库存+签收+调拨净额-分销-动销；在途勾稽：期末在途=期初在途+发货-签收；全局勾稽差=0。",
 "断货标记=1表示当日存在未满足的分销/动销需求；未满足需求量=期望需求-实际出库（≥0）。",
 "效期至=该SKU最早批次到期日；剩余效期天数=效期至-报告基准日2026-12-04；可销天数=期末库存÷日均出库。",
 "健康度评分与结论判定详见'经销商健康度判定'表；风险阈值详见附件05。",
]
for k,n in enumerate(notes2,nr+1):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=13)
autowidth(ws,[12,10,18,10,32,10,14,12,9,14,11,11,56]); wrap_all(ws,1); ws.freeze_panes="A5"
print("sheet 说明 done, diff_end=",DIFF_M0+N_DIFFS-1)

# ---------- validate & save deliverable ----------
err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"年货节前重点经销商进销存专项监控报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
per_dealer=[{
 "id":d["id"],"name":d["name"],"tier":d["tier"],"target_wan":d["target"],
 "stock_end_amt":float(DEALER_AGG[d["id"]]["stock_end_amt"]),
 "out_amt":float(DEALER_AGG[d["id"]]["out_amt"]),
 "term_amt":float(DEALER_AGG[d["id"]]["term_amt"]),
 "ship_amt":float(DEALER_AGG[d["id"]]["ship_amt"]),
 "recv_amt":float(DEALER_AGG[d["id"]]["recv_amt"]),
 "sell_days_amt":float(DEALER_AGG[d["id"]]["sell_days_amt"]),
 "stockout_days":DEALER_AGG[d["id"]]["stockout_days"],
 "stockout_rate":float(DEALER_AGG[d["id"]]["stockout_rate"]),
 "stale_amt":float(DEALER_AGG[d["id"]]["stale_amt"]),
 "stale_ratio":float(DEALER_AGG[d["id"]]["stale_ratio"]),
 "score":float(DEALER_AGG[d["id"]]["score"]),
 "grade":DEALER_AGG[d["id"]]["grade"],
 "conclusion":DEALER_AGG[d["id"]]["conclusion"],
 "risks":{"press":DEALER_AGG[d["id"]]["n_press"],"stall":DEALER_AGG[d["id"]]["n_stall"],
          "expiry":DEALER_AGG[d["id"]]["n_expiry"],"stockout":DEALER_AGG[d["id"]]["n_stockout"]},
} for d in DEALERS]
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "window":{"start":MON_START.isoformat(),"end":DATES[-1].isoformat(),"days":DAYS,"weeks":N_WEEKS},
 "dealers":len(DEALERS),"skus":len(SKUS),"pairs":len(PAIRS),"daily_rows":len(DAILY),
 "week_rows":len(WEEKS),"diff_records":len(DIFFS),"risk_rows":N_RISK_ROWS,
 "totals":{"ship_amt":float(TOT["ship"]),"recv_amt":float(TOT["recv"]),
   "dist_amt":float(TOT["dist"]),"term_amt":float(TOT["term"]),
   "out_amt":float(TOT["out"]),"stock_end_amt":float(TOT["stock_end"]),
   "ship_q":TOT["ship_q"],"recv_q":TOT["recv_q"],"dist_q":TOT["dist_q"],
   "term_q":TOT["term_q"],"stockout_cells":TOT["stockout_cells"],
   "unmet_loss_amt":float(sum(D(p['m']['unmet'])*p['sku']['cost'] for p in PAIRS)),
   "stale_amt":float(sum(p['m']['stale_qty']*p['sku']['cost'] for p in PAIRS)),
   "expiry_amt":float(sum(p['m']['expiry_risk_qty']*p['sku']['cost'] for p in PAIRS))},
 "flags":{k:CNT_FLAGS[k] for k in ("f_press","f_stall","f_expiry","f_stockout","f_any")},
 "grades":{k:CNT_GRADE[k] for k in ("健康","关注","预警","高危")},
 "conclusions":{k:CNT_CONCL[k] for k in ("专项整改","断货应急","效期清库","压货消化","动销拉动","预警调整","重点关注","健康推进")},
 "scores":[float(round(DEALER_AGG[d["id"]]["score"],4)) for d in DEALERS],
 "per_dealer":per_dealer,
 "thresholds":{"press_days":PRESS_DAYS,"stall_ratio":float(STALL_RATIO),"stall_days":STALL_DAYS,
   "stockout_days":STOCKOUT_DAYS,"score_health":SCORE_HEALTH,"score_watch":SCORE_WATCH,
   "score_warn":SCORE_WARN,"stockout_emergency":0.15,
   "weights":{"press":W_PRESS,"stall":W_STALL,"expiry":W_EXPIRY,"stockout":W_STOCKOUT,
              "stale_amt":W_STALE_AMT,"stockout_rate":W_STOCKOUT_RATE}},
 "attachments":["附件01_年货节专项监控任务书与口径规则.xlsx","附件02_重点经销商与年货节SKU台账.xlsx",
   "附件03_日度经营流水台账.xlsx","附件04_三源口径对账与差异处理台账.xlsx","附件05_风险阈值与健康度评分矩阵.xlsx"],
 "deliverable":"年货节前重点经销商进销存专项监控报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
print("ALL DONE")
