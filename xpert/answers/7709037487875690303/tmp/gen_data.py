#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487875690303 双11全平台大促经营结果复盘（棉朵BloomBaby 天猫/京东/抖音 3平台×30活动SKU）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import random
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037487875690303"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ACT_START, ACT_END = date(2026, 11, 1), date(2026, 11, 15)   # 活动期15天
ACT_DAYS = 15
BASE_DAYS = 28                                             # 活动前28天基线
BASE_START, BASE_END = date(2026, 10, 4), date(2026, 10, 31)
REPORT_DATE = date(2026, 11, 20)                            # 复盘报告基准日
PLATFORMS = [("TM", "天猫"), ("JD", "京东"), ("DY", "抖音")]
PNAME = {"TM": "天猫", "JD": "京东", "DY": "抖音"}

ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

def D_(x): return Decimal(str(x))
D = D_
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# 平台费率基准（占订单GMV比例）：退款率/平台券/店铺券/平台补贴/广告/达人佣金/仓配
PLAT_RATES = {
    "天猫": dict(refund=D("0.055"), pc=D("0.045"), sc=D("0.035"), ps=D("0.015"),
                ad=D("0.040"), cm=D("0.004"), ff=D("0.025")),
    "京东": dict(refund=D("0.048"), pc=D("0.035"), sc=D("0.032"), ps=D("0.010"),
                ad=D("0.035"), cm=D("0.012"), ff=D("0.028")),
    "抖音": dict(refund=D("0.095"), pc=D("0.055"), sc=D("0.045"), ps=D("0.035"),
                ad=D("0.065"), cm=D("0.055"), ff=D("0.038")),
}
PLAT_LIFT = {"TM": D("1.00"), "JD": D("0.95"), "DY": D("1.22")}  # 平台活动弹性系数

# ---------- SKU 主数据（30个活动SKU，6类×5） ----------
# 字段: sku, name, cat, cost(商品成本率,覆盖类目默认), base_daily(基线日均GMV合计,元), lift(活动弹性),
#       adm(广告倍率), comm(佣金倍率), scb(店铺券加深), refb(退款率加深)
SKU_CFG = [
 ("SK-01","棉朵有机婴幼儿配方奶粉3段 800g罐装","奶粉",D("0.70"),18000,2.35,1.90,1.4,0.016,0.0),
 ("SK-02","棉朵婴幼儿配方奶粉2段 900g听装","奶粉",None,10000,2.15,1.00,1.0,0.006,0.0),
 ("SK-03","棉朵有机羊奶粉3段 750g罐装","奶粉",None,5500,1.95,0.90,1.0,0.004,0.0),
 ("SK-04","棉朵较大婴儿配方奶粉1段 800g","奶粉",None,2600,1.75,0.65,1.0,0.006,0.0),
 ("SK-05","棉朵有机全脂牛奶粉3-6岁 400g","奶粉",None,1100,1.55,0.70,1.0,0.010,0.0),
 ("SK-06","棉朵云柔纸尿裤XL码 78片","纸尿裤",None,18000,2.30,1.10,1.0,0.006,0.0),
 ("SK-07","棉朵超薄纸尿裤L码 68片","纸尿裤",None,10000,2.10,1.00,1.0,0.005,0.0),
 ("SK-08","棉朵裤型纸尿裤XL码 40片","纸尿裤",None,5500,1.90,0.90,1.0,0.004,0.0),
 ("SK-09","棉朵夜用纸尿裤XXL码 52片","纸尿裤",None,2600,1.70,0.85,1.0,0.008,0.005),
 ("SK-10","棉朵纯棉纸尿裤M码 76片","纸尿裤",None,1100,1.50,0.75,1.0,0.012,0.0),
 ("SK-11","棉朵婴儿纯水湿巾 80抽×6包","湿巾",None,18000,2.40,1.20,1.0,0.010,0.0),
 ("SK-12","棉朵厚涂婴儿湿巾 100抽","湿巾",None,10000,2.20,1.60,1.0,0.008,0.0),
 ("SK-13","棉朵手口专用湿巾 50抽×3包","湿巾",None,5500,2.00,1.00,1.0,0.008,0.005),
 ("SK-14","棉朵婴儿洁面湿巾 30片×5包","湿巾",None,2600,1.80,0.90,1.0,0.006,0.0),
 ("SK-15","棉朵婴儿湿巾大包装 200抽","湿巾",D("0.70"),1100,1.45,2.80,2.2,0.030,0.020),
 ("SK-16","棉朵婴儿二合一沐浴露 500ml","洗护",None,18000,2.45,2.30,1.5,0.018,0.0),
 ("SK-17","棉朵婴儿保湿润肤乳 300ml","洗护",None,10000,2.25,1.30,1.2,0.010,0.0),
 ("SK-18","棉朵婴儿洗发沐浴二合一 400ml","洗护",None,5500,2.05,1.10,1.1,0.006,0.0),
 ("SK-19","棉朵婴儿护臀霜 80g","洗护",None,2600,1.85,1.00,1.0,0.008,0.005),
 ("SK-20","棉朵孕妇身体乳 450ml","洗护",None,1100,1.60,0.90,1.0,0.012,0.0),
 ("SK-21","棉朵有机婴儿米粉 225g×2盒","辅食",None,18000,2.50,1.40,1.3,0.012,0.010),
 ("SK-22","棉朵果泥吸吸果泥 120g×5袋","辅食",None,10000,2.30,1.20,1.2,0.010,0.008),
 ("SK-23","棉朵婴儿营养面条 300g×3盒","辅食",None,5500,2.10,1.10,1.1,0.008,0.006),
 ("SK-24","棉朵益生菌冻干粉 3g×30袋","辅食",None,2600,1.90,1.00,1.1,0.010,0.012),
 ("SK-25","棉朵进口有机藜麦婴儿辅食粉 300g","辅食",D("0.70"),1100,1.65,2.80,2.0,0.030,0.020),
 ("SK-26","棉朵防胀气奶瓶 240ml×2只","喂养器具",None,18000,2.35,2.00,1.4,0.016,0.0),
 ("SK-27","棉朵硅胶软勺 3支装","喂养器具",None,10000,2.15,1.20,1.2,0.010,0.005),
 ("SK-28","棉朵吸管学饮杯 200ml","喂养器具",None,5500,1.95,1.10,1.1,0.008,0.005),
 ("SK-29","棉朵防水围嘴口水巾 5条装","喂养器具",None,2600,1.75,1.00,1.0,0.010,0.005),
 ("SK-30","棉朵辅食研磨碗 500ml","喂养器具",None,1100,1.55,0.90,1.0,0.012,0.0),
]
CAT_COST = {"奶粉": D("0.62"), "纸尿裤": D("0.66"), "湿巾": D("0.54"), "洗护": D("0.46"),
            "辅食": D("0.58"), "喂养器具": D("0.50")}
CAT_SHARE = {  # 类目基线平台份额 (TM,JD,DY)
    "奶粉": (D("0.45"), D("0.35"), D("0.20")),
    "纸尿裤": (D("0.40"), D("0.40"), D("0.20")),
    "湿巾": (D("0.35"), D("0.25"), D("0.40")),
    "洗护": (D("0.30"), D("0.25"), D("0.45")),
    "辅食": (D("0.30"), D("0.20"), D("0.50")),
    "喂养器具": (D("0.35"), D("0.30"), D("0.35")),
}
# 单元格级覆盖：负增量（lift<基线噪声）与渠道错配加深
OVR = {
    ("SK-05", "JD"): {"lift": D("0.88")},
    ("SK-10", "TM"): {"lift": D("0.90")},
    ("SK-12", "TM"): {"lift": D("0.92")},
    ("SK-19", "JD"): {"lift": D("0.90")},
    ("SK-23", "TM"): {"lift": D("0.86")},
    ("SK-30", "DY"): {"lift": D("0.94")},
    ("SK-21", "DY"): {"adm": D("2.60"), "comm": D("2.10")},   # 抖音重投放错配
    ("SK-16", "DY"): {"adm": D("2.80"), "comm": D("1.90")},
    ("SK-26", "DY"): {"adm": D("2.50"), "comm": D("1.80")},
    ("SK-11", "DY"): {"adm": D("2.20"), "comm": D("1.60")},
}
RNG = random.Random(20261101)
SKU_ORDER = [c[0] for c in SKU_CFG]

# ---------- SKU 平台份额（类目基线+确定性抖动，归一化） ----------
SKUS = {}
for idx, (sku, name, cat, cost_ovr, bday, lift, adm, comm, scb, refb) in enumerate(SKU_CFG):
    shares_raw = []
    for j, p in enumerate(["TM", "JD", "DY"]):
        jit = D(str(round(1 + RNG.uniform(-0.06, 0.06), 6)))
        shares_raw.append(CAT_SHARE[cat][j] * jit)
    tot = sum(shares_raw)
    shares = {p: D(str(round(shares_raw[j] / tot, 6))) for j, p in enumerate(["TM", "JD", "DY"])}
    cost = cost_ovr if cost_ovr is not None else CAT_COST[cat]
    SKUS[sku] = dict(sku=sku, name=name, cat=cat, cost=cost, base_daily=D(str(bday)),
                     lift=D(str(lift)), adm=D(str(adm)), comm=D(str(comm)),
                     scb=D(str(scb)), refb=D(str(refb)), shares=shares, idx=idx)

# ---------- 单元格计算（30SKU×3平台=90） ----------
CELLS = []
cell_n = 0
for sku in SKU_ORDER:
    s = SKUS[sku]
    for pidx, (pcode, pname) in enumerate(PLATFORMS):
        pr = PLAT_RATES[pname]
        share = s["shares"][pcode]
        daily = s["base_daily"] * share
        n28 = D(1) + D(str(round(RNG.uniform(-0.06, 0.06), 4)))
        baseline28 = money(daily * BASE_DAYS * n28)
        ovr = OVR.get((sku, pcode), {})
        if "lift" in ovr:
            lift_cell = ovr["lift"]
        else:
            lift_cell = s["lift"] * PLAT_LIFT[pcode] * D(str(round(RNG.uniform(0.93, 1.07), 4)))
        adm = ovr.get("adm", s["adm"] * D(str(round(RNG.uniform(0.96, 1.04), 4))))
        comm = ovr.get("comm", s["comm"] * D(str(round(RNG.uniform(0.96, 1.04), 4))))
        order_gmv = money(daily * ACT_DAYS * lift_cell)
        refund_rate = (pr["refund"] + s["refb"]) * D(str(round(RNG.uniform(0.92, 1.08), 4)))
        refund = money(order_gmv * refund_rate)
        net = money(order_gmv - refund)
        pc = money(order_gmv * pr["pc"])
        sc = money(order_gmv * (pr["sc"] + s["scb"]))
        ps = money(order_gmv * pr["ps"])
        ad = money(order_gmv * pr["ad"] * adm)
        cm = money(order_gmv * pr["cm"] * comm)
        ff = money(order_gmv * pr["ff"])
        cogs = money(net * s["cost"])
        profit = money(net - cogs - pc - sc - ps - ad - cm - ff)
        base_scaled = money(baseline28 / BASE_DAYS * ACT_DAYS)
        inc_gmv = money(order_gmv - base_scaled)
        inc_rate = inc_gmv / base_scaled if base_scaled else D(0)
        profit_rate = profit / net if net else D(0)
        ad_roi = net / ad if ad else D(0)
        inv_roi = net / (ad + cm) if (ad + cm) else D(0)
        cell = dict(key=f"{sku}|{pname}", sku=sku, plat=pcode, pname=pname, pidx=pidx,
                    order_gmv=order_gmv, refund=refund, net=net, cogs=cogs,
                    pc=pc, sc=sc, ps=ps, ad=ad, cm=cm, ff=ff, profit=profit,
                    profit_rate=profit_rate, ad_roi=ad_roi, inv_roi=inv_roi,
                    baseline28=baseline28, base_scaled=base_scaled,
                    inc_gmv=inc_gmv, inc_rate=inc_rate,
                    cost_rate=s["cost"], idx=cell_n)
        CELLS.append(cell)
        cell_n += 1

# ---------- 判定 ----------
def cell_grade(c):
    if c["profit"] < 0: return "亏损单元"
    if c["profit_rate"] < D("0.04"): return "低效单元"
    if c["profit_rate"] >= D("0.12"): return "优质单元"
    return "良好单元"
for c in CELLS:
    c["grade"] = cell_grade(c)

def gsum(cells, k): return sum((c[k] for c in cells), D("0.00"))
SKU_AGG = {}
for sku in SKU_ORDER:
    cells = [c for c in CELLS if c["sku"] == sku]
    agg = dict(sku=sku, name=SKUS[sku]["name"], cat=SKUS[sku]["cat"],
               order_gmv=gsum(cells, "order_gmv"), refund=gsum(cells, "refund"),
               net=gsum(cells, "net"), cogs=gsum(cells, "cogs"),
               pc=gsum(cells, "pc"), sc=gsum(cells, "sc"), ps=gsum(cells, "ps"),
               ad=gsum(cells, "ad"), cm=gsum(cells, "cm"), ff=gsum(cells, "ff"),
               profit=gsum(cells, "profit"), base_scaled=gsum(cells, "base_scaled"),
               inc_gmv=gsum(cells, "inc_gmv"))
    agg["coupon"] = agg["pc"] + agg["sc"] + agg["ps"]
    agg["profit_rate"] = agg["profit"] / agg["net"] if agg["net"] else D(0)
    agg["ad_roi"] = agg["net"] / agg["ad"] if agg["ad"] else D(0)
    agg["inv_roi"] = agg["net"] / (agg["ad"] + agg["cm"]) if (agg["ad"] + agg["cm"]) else D(0)
    agg["inc_rate"] = agg["inc_gmv"] / agg["base_scaled"] if agg["base_scaled"] else D(0)
    SKU_AGG[sku] = agg
order_skus = sorted(SKU_AGG.values(), key=lambda a: (-a["order_gmv"], a["sku"]))
for rank, a in enumerate(order_skus, 1):
    a["rank"] = rank

def sku_grade(a):
    if a["profit"] < 0: return "亏损款"
    if a["rank"] <= 10 and a["profit_rate"] < D("0.06"): return "高GMV低贡献"
    if a["profit_rate"] >= D("0.18"): return "明星利润款"
    if a["profit_rate"] >= D("0.10"): return "利润款"
    return "待优化款"
for a in SKU_AGG.values():
    a["grade"] = sku_grade(a)

PLAT_AGG = {}
for pcode, pname in PLATFORMS:
    cells = [c for c in CELLS if c["plat"] == pcode]
    agg = dict(plat=pcode, pname=pname,
               order_gmv=gsum(cells, "order_gmv"), refund=gsum(cells, "refund"),
               net=gsum(cells, "net"), cogs=gsum(cells, "cogs"),
               coupon=gsum(cells, "pc") + gsum(cells, "sc") + gsum(cells, "ps"),
               ad=gsum(cells, "ad"), cm=gsum(cells, "cm"), ff=gsum(cells, "ff"),
               profit=gsum(cells, "profit"), base_scaled=gsum(cells, "base_scaled"),
               inc_gmv=gsum(cells, "inc_gmv"))
    agg["profit_rate"] = agg["profit"] / agg["net"] if agg["net"] else D(0)
    agg["inc_rate"] = agg["inc_gmv"] / agg["base_scaled"] if agg["base_scaled"] else D(0)
    agg["grade"] = ("亏损渠道" if agg["profit"] < 0 else
                    "低效渠道" if agg["profit_rate"] < D("0.06") else
                    "优质渠道" if agg["profit_rate"] >= D("0.14") else "良好渠道")
    PLAT_AGG[pcode] = agg
GRAND = dict(
    order_gmv=gsum(CELLS, "order_gmv"), refund=gsum(CELLS, "refund"),
    net=gsum(CELLS, "net"), cogs=gsum(CELLS, "cogs"),
    coupon=gsum(CELLS, "pc") + gsum(CELLS, "sc") + gsum(CELLS, "ps"),
    ad=gsum(CELLS, "ad"), cm=gsum(CELLS, "cm"), ff=gsum(CELLS, "ff"),
    profit=gsum(CELLS, "profit"), base_scaled=gsum(CELLS, "base_scaled"),
    inc_gmv=gsum(CELLS, "inc_gmv"),
)
GRAND["profit_rate"] = GRAND["profit"] / GRAND["net"]
GRAND["ad_roi"] = GRAND["net"] / GRAND["ad"]
GRAND["inv_roi"] = GRAND["net"] / (GRAND["ad"] + GRAND["cm"])
GRAND["inc_rate"] = GRAND["inc_gmv"] / GRAND["base_scaled"]

FLAGGED = [c for c in CELLS if c["grade"] in ("亏损单元", "低效单元")]
FLAGGED.sort(key=lambda c: (c["profit"], c["profit_rate"]))

# ---------- 订单流水（每单元格2~4单，金额拆分合计=单元格GMV/退款） ----------
ORDERS = []
FRACS = {2: [D("0.55"), D("0.45")], 3: [D("0.40"), D("0.35"), D("0.25")],
         4: [D("0.30"), D("0.27"), D("0.23"), D("0.20")]}
seq = 0
for c in CELLS:
    i = c["idx"]
    n = 2 + (i * 5 + c["pidx"] * 11) % 3
    fr = FRACS[n]
    parts = [money(c["order_gmv"] * f) for f in fr[:-1]]
    parts.append(money(c["order_gmv"] - sum(parts, D("0.00"))))
    rparts = [money(c["refund"] * (p / c["order_gmv"])) for p in parts[:-1]]
    rparts.append(money(c["refund"] - sum(rparts, D("0.00"))))
    for j in range(n):
        seq += 1
        day_off = (i * 7 + j * 5 + c["pidx"] * 3) % ACT_DAYS
        odate = ACT_START + timedelta(days=day_off)
        ORDERS.append(dict(oid=f"SO{odate.strftime('%Y%m%d')}-{seq:04d}",
                           key=c["key"], sku=c["sku"], plat=c["pname"],
                           pidx=c["pidx"], date=odate, gmv=parts[j], refund=rparts[j]))

# ---------- 断言与诊断 ----------
assert len(CELLS) == 90 and len(SKUS) == 30 and len(SKU_AGG) == 30
assert len(ORDERS) > 200
for c in CELLS:
    os_ = [o for o in ORDERS if o["key"] == c["key"]]
    assert sum((o["gmv"] for o in os_), D("0")) == c["order_gmv"], c["key"]
    assert sum((o["refund"] for o in os_), D("0")) == c["refund"], c["key"]
for a in SKU_AGG.values():
    cs = [c for c in CELLS if c["sku"] == a["sku"]]
    for k in ("order_gmv", "refund", "net", "cogs", "ad", "cm", "ff", "profit", "inc_gmv"):
        assert a[k] == sum((c[k] for c in cs), D("0.00")), (a["sku"], k)
for p in PLAT_AGG.values():
    cs = [c for c in CELLS if c["plat"] == p["plat"]]
    for k in ("order_gmv", "net", "profit", "inc_gmv"):
        assert p[k] == sum((c[k] for c in cs), D("0.00")), (p["plat"], k)
assert GRAND["profit"] == GRAND["net"] - GRAND["cogs"] - GRAND["coupon"] - GRAND["ad"] - GRAND["cm"] - GRAND["ff"]
assert GRAND["order_gmv"] - GRAND["refund"] == GRAND["net"]
# 边界安全：判定量距阈值足够远
for c in CELLS:
    assert abs(c["profit"]) > D("30") and abs(c["profit_rate"]) > D("0.002"), (c["key"], c["profit"], c["profit_rate"])
    for b in (D("0.04"), D("0.12")):
        assert abs(c["profit_rate"] - b) > D("0.004"), (c["key"], c["profit_rate"], b)
    assert abs(c["inc_rate"]) > D("0.01"), (c["key"], c["inc_rate"])
for a in SKU_AGG.values():
    assert abs(a["profit"]) > D("500") and abs(a["profit_rate"]) > D("0.003"), (a["sku"], a["profit"], a["profit_rate"])
    for b in (D("0.06"), D("0.10"), D("0.18")):
        assert abs(a["profit_rate"] - b) > D("0.004"), (a["sku"], a["profit_rate"], b)
for p in PLAT_AGG.values():
    assert abs(p["profit"]) > D("1000") and abs(p["profit_rate"]) > D("0.003"), (p["plat"], p["profit"], p["profit_rate"])
    for b in (D("0.06"), D("0.14")):
        assert abs(p["profit_rate"] - b) > D("0.004"), (p["plat"], p["profit_rate"], b)

CNT_CELL = Counter(c["grade"] for c in CELLS)
CNT_SKU = Counter(a["grade"] for a in SKU_AGG.values())
CNT_PLAT = Counter(p["grade"] for p in PLAT_AGG.values())
print("cells=90 skus=30 orders=", len(ORDERS), "flagged=", len(FLAGGED))
print("cell grades:", dict(CNT_CELL))
print("sku grades:", dict(CNT_SKU))
print("plat grades:", dict(CNT_PLAT))
print("grand: order_gmv=", GRAND["order_gmv"], "net=", GRAND["net"], "profit=", GRAND["profit"],
      "rate=", float(GRAND["profit_rate"]), "inc=", GRAND["inc_gmv"], "inc_rate=", float(GRAND["inc_rate"]))
for p in PLAT_AGG.values():
    print(" plat", p["pname"], "gmv=", p["order_gmv"], "profit=", p["profit"],
          "rate=", float(p["profit_rate"]), "grade=", p["grade"])
for a in sorted(SKU_AGG.values(), key=lambda x: x["rank"]):
    print(f'  {a["rank"]:>2} {a["sku"]} {a["name"][:16]:<18} gmv={a["order_gmv"]:>12} profit={a["profit"]:>11} rate={float(a["profit_rate"]):.4f} grade={a["grade"]}')
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, ROI2 = '0.00', '0.000000%', '#,##0', '0.000000', '0.00'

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

# ---------- attachments ----------
# 附件01：复盘任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"复盘任务书",f"{ENTITY} · 双11全平台大促经营结果复盘任务书",["项目","内容"],[
 ["复盘主体",f"{COMPANY}（品牌：{ENTITY}）电商全平台经营团队"],["复盘对象","2026-11-01至2026-11-15双11大促活动SKU经营结果"],
 ["覆盖范围","天猫/京东/抖音3个平台 × 30个活动SKU = 90个SKU×平台经营单元"],
 ["输入数据","订单GMV、退款退货、平台券、店铺券、平台补贴、广告消耗、达人佣金、仓配成本、活动前28天基线GMV、SKU成本率"],
 ["基线口径","活动前28天（2026-10-04至2026-10-31）同口径订单GMV，用于增量GMV对比"],
 ["输出","双11全平台大促经营复盘报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"经营口径与公式",f"{ENTITY} · 经营指标口径与核算公式",["指标","口径公式","说明"],[
 ["订单GMV","活动期（2026-11-01至11-15）该SKU×平台确认收货口径成交金额","含税成交口径，不扣任何券与补贴"],
 ["退款退货","活动期发生并冲回的退款金额","含活动期下单、活动后退款已按截止日入账口径"],
 ["净GMV","净GMV = 订单GMV − 退款退货","退款冲减口径，不扣券与补贴"],
 ["商品成本","商品成本 = 净GMV × SKU商品成本率","成本率含原料采购、干线物流与入仓成本，见附件04"],
 ["券补贴合计","券补贴 = 平台券 + 店铺券 + 平台补贴","三项让利/补贴合并列示为营销让利成本"],
 ["营销成本","营销成本 = 广告消耗 + 达人佣金","投放类成本合并列示"],
 ["履约成本","履约成本 = 仓配成本","仓储与配送履约成本"],
 ["贡献利润","贡献利润 = 净GMV − 商品成本 − 平台券 − 店铺券 − 平台补贴 − 广告消耗 − 达人佣金 − 仓配成本","未扣固定费用与税费的边际贡献口径"],
 ["贡献利润率","贡献利润率 = 贡献利润 ÷ 净GMV","分母为净GMV"],
 ["广告ROI","广告ROI = 净GMV ÷ 广告消耗","衡量广告投放产出"],
 ["投放ROI","投放ROI = 净GMV ÷（广告消耗 + 达人佣金）","衡量全渠道投放产出"],
 ["基线折算GMV","基线折算GMV = 活动前28天基线GMV ÷ 28 × 15","28天基线折算至15天活动期同长度"],
 ["增量GMV","增量GMV = 订单GMV − 基线折算GMV","同口径订单GMV对比，正值为增量"],
 ["增量率","增量率 = 增量GMV ÷ 基线折算GMV","衡量大促相对基线的增量幅度"],
 ["金额精度","金额Decimal+ROUND_HALF_UP保留2位小数","比率保留6位小数，两者单位不得混用"],
 ["勾稽要求","分项合计=合计；SKU汇总=单元格合计；平台汇总=单元格合计","所有勾稽差必须为0"]],
 [22,52,72])
sheet_table(wb,"成本结构与判定阈值",f"{ENTITY} · 成本结构拆解与判定阈值",["项目","阈值/界值","判定规则"],[
 ["券补贴结构","平台券+店铺券+平台补贴","占订单GMV比重用于结构拆解，不单独判定"],
 ["营销成本结构","广告消耗+达人佣金","占订单GMV比重用于结构拆解，不单独判定"],
 ["履约成本结构","仓配成本","占订单GMV比重用于结构拆解，不单独判定"],
 ["单元格-亏损单元","贡献利润 < 0","该SKU×平台单元亏损，优先处置"],
 ["单元格-低效单元","0 ≤ 贡献利润率 < 4%","盈利但贡献率过薄"],
 ["单元格-优质单元","贡献利润率 ≥ 12%","高效单元"],
 ["单元格-良好单元","4% ≤ 贡献利润率 < 12%","中间档"],
 ["SKU-亏损款","SKU贡献利润 < 0","SKU整体亏损，优先级最高"],
 ["SKU-高GMV低贡献","订单GMV排名前10 且 贡献利润率 < 6%","高GMV但贡献薄"],
 ["SKU-明星利润款","贡献利润率 ≥ 18%","高利润率款"],
 ["SKU-利润款","10% ≤ 贡献利润率 < 18%","中间档"],
 ["SKU-待优化款","0 ≤ 贡献利润率 < 10% 且非高GMV低贡献","需优化档"],
 ["渠道-亏损渠道","平台贡献利润 < 0","平台整体亏损"],
 ["渠道-低效渠道","平台贡献利润率 < 6%","平台贡献率过薄"],
 ["渠道-优质渠道","平台贡献利润率 ≥ 14%","平台高效"],
 ["渠道-良好渠道","6% ≤ 平台贡献利润率 < 14%","平台中间档"],
 ["渠道错配","SKU×平台单元判定为亏损单元或低效单元","即该单元贡献利润为负或贡献率<4%"]],
 [22,52,72])
wb.save(os.path.join(ATT,"附件01_双11复盘任务书与口径规则.xlsx"))

# 附件02：SKU×平台经营输入明细（90行，仅输入不含结果）
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows02=[]
for c in CELLS:
    s=SKUS[c["sku"]]
    rows02.append([c["key"],c["sku"],s["name"],s["cat"],c["pname"],
                   f2(c["order_gmv"]),f2(c["refund"]),f2(c["pc"]),f2(c["sc"]),f2(c["ps"]),
                   f2(c["ad"]),f2(c["cm"]),f2(c["ff"]),f2(c["baseline28"])])
sheet_table(wb,"经营输入明细",f"{ENTITY} · SKU×平台经营输入明细（90行=30SKU×3平台）",
 ["单元格键","SKU编号","商品名称","类目","平台","订单GMV","退款退货","平台券","店铺券","平台补贴","广告消耗","达人佣金","仓配成本","活动前28天基线GMV"],
 rows02,[16,10,34,10,8,14,12,12,12,12,12,12,12,18],{6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2},
 ["单元格键格式=SKU编号|平台名；金额单位元，活动期2026-11-01至11-15共15天；基线期2026-10-04至10-31共28天；本表仅含输入数据，不含核算结果。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 经营输入口径",["字段","说明"],[
 ["订单GMV","活动期该SKU×平台确认收货口径成交金额（含税）"],
 ["退款退货","活动期发生并冲回的退款金额"],
 ["平台券/店铺券/平台补贴","三项促销让利与补贴金额，计入券补贴成本"],
 ["广告消耗/达人佣金","投放类营销成本"],
 ["仓配成本","仓储与配送履约成本"],
 ["活动前28天基线GMV","活动前28天同口径订单GMV，用于增量GMV对比"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_SKU平台经营输入明细.xlsx"))

# 附件03：订单流水明细（270行）
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows03=[[o["oid"],o["key"],o["date"],f2(o["gmv"]),f2(o["refund"])] for o in ORDERS]
sheet_table(wb,"订单流水",f"{ENTITY} · 双11活动订单流水明细（{len(ORDERS)}行）",
 ["订单号","单元格键","支付日期","订单GMV","退款金额"],
 rows03,[22,16,14,14,12],{3:"yyyy-mm-dd",4:NUM2,5:NUM2},
 ["单元格键=SKU编号|平台名；同一单元格各订单GMV合计=该单元格订单GMV，退款合计=该单元格退款退货；支付日期均在2026-11-01至11-15。"])
sheet_table(wb,"勾稽说明",f"{ENTITY} · 订单流水勾稽口径",["勾稽项","口径","闭合要求"],[
 ["订单GMV勾稽","订单流水按单元格键汇总的订单GMV合计=附件02对应单元格订单GMV","逐单元格勾稽差=0"],
 ["退款勾稽","订单流水按单元格键汇总的退款金额合计=附件02对应单元格退款退货","逐单元格勾稽差=0"],
 ["全量勾稽","订单流水总GMV合计=90个单元格订单GMV合计","差异=0.00"],
 ["期间勾稽","支付日期全部落在2026-11-01至2026-11-15活动期","无期外订单"]],
 [18,60,50])
wb.save(os.path.join(ATT,"附件03_订单流水明细.xlsx"))

# 附件04：SKU主数据与成本率
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows04=[]
for sku in SKU_ORDER:
    s=SKUS[sku]; a=SKU_AGG[sku]
    rows04.append([sku,s["name"],s["cat"],float(s["cost"]),f2(s["base_daily"])])
sheet_table(wb,"SKU主数据",f"{ENTITY} · 30个活动SKU主数据与成本率",
 ["SKU编号","商品名称","类目","商品成本率","基线日均GMV"],
 rows04,[10,36,10,14,16],{4:'0.00%',5:NUM2},
 ["商品成本率=（原料采购+干线物流+入仓成本）÷净GMV，按SKU给定；基线日均GMV=活动前28天基线GMV合计÷28（3平台合计口径）。"])
sheet_table(wb,"成本率说明",f"{ENTITY} · 商品成本率口径",["类目","默认成本率","说明"],[
 ["奶粉","62%","婴幼儿配方奶粉原料成本占比高"],
 ["纸尿裤","66%","无纺布与高分子吸水树脂原料成本高"],
 ["湿巾","54%","水刺无纺布与固含量决定成本"],
 ["洗护","46%","日化品原料成本相对较低"],
 ["辅食","58%","有机原料与婴幼儿食安标准抬升成本"],
 ["喂养器具","50%","食品级硅胶与PP材质成本"],
 ["SKU覆盖","SK-01/SK-15/SK-25按SKU单独成本率","高端有机/进口款成本率上浮，见SKU主数据表"]],
 [14,14,80])
wb.save(os.path.join(ATT,"附件04_SKU主数据与成本率.xlsx"))

# 附件05：判定规则与阈值矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"单元格判定矩阵",f"{ENTITY} · SKU×平台单元格判定矩阵",["判定","条件","含义","处置优先级"],[
 ["亏损单元","贡献利润 < 0","该单元亏损","1-立即止损"],
 ["低效单元","0 ≤ 贡献利润率 < 4%","盈利但贡献率过薄","2-优化投放"],
 ["良好单元","4% ≤ 贡献利润率 < 12%","中间档","3-维持观察"],
 ["优质单元","贡献利润率 ≥ 12%","高效单元","4-加大倾斜"]],
 [12,40,40,20])
sheet_table(wb,"SKU评级矩阵",f"{ENTITY} · SKU评级判定矩阵（互斥按优先级）",["评级","条件","含义"],[
 ["亏损款","SKU贡献利润 < 0","SKU整体亏损"],
 ["高GMV低贡献","订单GMV排名前10 且 贡献利润率 < 6%","高GMV但贡献薄"],
 ["明星利润款","贡献利润率 ≥ 18%","高利润率款"],
 ["利润款","10% ≤ 贡献利润率 < 18%","中间偏优"],
 ["待优化款","0 ≤ 贡献利润率 < 10% 且非高GMV低贡献","需优化"]],
 [16,60,50])
sheet_table(wb,"渠道判定与错配规则",f"{ENTITY} · 渠道判定与错配识别规则",["项目","规则","说明"],[
 ["平台判定","贡献利润<0亏损渠道；利润率<6%低效渠道；≥14%优质渠道；其余良好渠道","按3平台分别判定"],
 ["渠道错配","SKU×平台单元判定为亏损单元或低效单元即构成渠道错配","识别SKU在特定渠道的低效/亏损"],
 ["平台错配","平台贡献利润率显著低于其他平台且GMV占比高","如抖音GMV占比高但利润率低"],
 ["处置建议","亏损单元优先核查投放结构；低效单元收紧券深度与投放","按错配类型输出建议"]],
 [18,70,60])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["单元格覆盖","30SKU×3平台=90个经营单元","逐项判定=90行"],
 ["订单流水","270条订单流水","订单GMV/退款按单元格勾稽差=0"],
 ["SKU汇总","90个单元格按SKU汇总=30个SKU","SKU合计=单元格合计"],
 ["平台汇总","90个单元格按平台汇总=3个平台","平台合计=单元格合计"],
 ["判定分布","单元格四档互斥合计=90","优质+良好+低效+亏损=90"],
 ["评级分布","SKU五档互斥合计=30","合计=30"],
 ["金额勾稽","所有分项合计=合计，差异=0","金额差=0.00"]],
 [18,50,50])
wb.save(os.path.join(ATT,"附件05_判定规则与阈值矩阵.xlsx"))
print("attachments saved")
# ---------- deliverable ----------
DET, CHAN, SKU_SH, FLAG_SH, SNAP = "平台经营核算", "渠道经营拆解", "SKU经营分析", "渠道错配与建议", "复盘说明"
DET_R0, DET_R1 = 4, 93          # 90行明细
SNAP0 = 7                       # 快照单元格数据起始行
N_ORD = len(ORDERS)
ORD_SNAP0 = 133                 # 订单快照数据起始行
ORD_SNAP1 = ORD_SNAP0 + N_ORD - 1
FLAG0 = 4                       # 错配清单数据起始行

# 每单元格明细列期望值（与公式同序浮点复算）
def cell_fx(c):
    s = SKUS[c["sku"]]
    f_order, f_refund = f2(c["order_gmv"]), f2(c["refund"])
    net_f = xl_round(f_order - f_refund, 2)
    cost_f = float(c["cost_rate"])
    cogs_f = xl_round(net_f * cost_f, 2)
    pc_f, sc_f, ps_f = f2(c["pc"]), f2(c["sc"]), f2(c["ps"])
    ad_f, cm_f, ff_f = f2(c["ad"]), f2(c["cm"]), f2(c["ff"])
    v = net_f
    for x in (cogs_f, pc_f, sc_f, ps_f, ad_f, cm_f, ff_f): v -= x
    profit_f = xl_round(v, 2)
    q_f = profit_f / max(net_f, 1)
    r_f = net_f / max(ad_f, 1)
    s_f = net_f / max(ad_f + cm_f, 1)
    b28_f = f2(c["baseline28"])
    t_f = xl_round((b28_f / 28) * 15, 2)
    u_f = xl_round(f_order - t_f, 2)
    v_f = u_f / max(t_f, 1)
    w_f = xl_round(pc_f + sc_f + ps_f, 2)
    x_f = xl_round(ad_f + cm_f, 2)
    return dict(A=c["key"], B=c["sku"], C=s["name"], D=s["cat"], E=c["pname"],
                F=f_order, G=f_refund, H=net_f, I=cogs_f, J=pc_f, K=sc_f, L=ps_f,
                M=ad_f, N=cm_f, O=ff_f, P=profit_f, Q=q_f, R=r_f, S=s_f,
                T=t_f, U=u_f, V=v_f, W=w_f, X=x_f, Y=c["grade"])

DET_FMTS = {6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:NUM2,
            16:NUM2,17:PCT6,18:ROI2,19:ROI2,20:NUM2,21:NUM2,22:PCT6,23:NUM2,24:NUM2,25:NUM2}
DET_FORMULAS = {
 "H": ("=ROUND(F{r}-G{r},2)", "H"),
 "I": ("=ROUND(H{r}*'{SNAP}'!O{s},2)", "I"),
 "P": ("=ROUND(H{r}-I{r}-J{r}-K{r}-L{r}-M{r}-N{r}-O{r},2)", "P"),
 "Q": ("=P{r}/MAX(H{r},1)", "Q"),
 "R": ("=H{r}/MAX(M{r},1)", "R"),
 "S": ("=H{r}/MAX(M{r}+N{r},1)", "S"),
 "T": ("=ROUND('{SNAP}'!N{s}/28*15,2)", "T"),
 "U": ("=ROUND(F{r}-T{r},2)", "U"),
 "V": ("=U{r}/MAX(T{r},1)", "V"),
 "W": ("=ROUND(J{r}+K{r}+L{r},2)", "W"),
 "X": ("=ROUND(M{r}+N{r},2)", "X"),
 "Y": ("=IF(P{r}<0,\"亏损单元\",IF(Q{r}<'复盘结论总览'!$B$11,\"低效单元\",IF(Q{r}>='复盘结论总览'!$B$12,\"优质单元\",\"良好单元\")))", "Y"),
}
DET_PASSTHRU = {  # 明细列 -> 快照列
 "A": "A", "B": "B", "C": "C", "D": "D", "E": "E",
 "F": "F", "G": "G", "J": "H", "K": "I", "L": "J", "M": "K", "N": "L", "O": "M",
}

wb=openpyxl.Workbook(); ws=wb.active; ws.title="复盘结论总览"
ws.cell(1,1,f"{ENTITY} · 双11全平台大促经营复盘报告").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"活动期","2026-11-01至2026-11-15",None),(4,"活动天数",ACT_DAYS,INT),(5,"基线天数",BASE_DAYS,INT),
 (6,"平台数",3,INT),(7,"活动SKU数",30,INT),(8,"经营单元数",90,INT),(9,"订单流水笔数",N_ORD,INT),
 (10,"报告基准日",REPORT_DATE,"yyyy-mm-dd"),
 (11,"单元格低效率线",0.04,PCT6),(12,"单元格优质率线",0.12,PCT6),
 (13,"SKU高GMV低贡献率线",0.06,PCT6),(14,"SKU明星利润率线",0.18,PCT6),
 (15,"SKU利润率线",0.10,PCT6),(16,"渠道低效率线",0.06,PCT6),(17,"渠道优质率线",0.14,PCT6),
 (18,"SKU高GMV排名界",10,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["指标","数值","口径/说明"],1): put(ws,19,j,h,bold=True,fill=HDR)
G=GRAND
ov=[
 ("订单GMV合计",("=ROUND(SUM('平台经营核算'!F4:F93),2)",f2(G["order_gmv"])),NUM2,"90个SKU×平台单元格合计"),
 ("退款退货合计",("=ROUND(SUM('平台经营核算'!G4:G93),2)",f2(G["refund"])),NUM2,"活动期退款冲回"),
 ("净GMV合计",("=ROUND(SUM('平台经营核算'!H4:H93),2)",f2(G["net"])),NUM2,"订单GMV−退款退货"),
 ("商品成本合计",("=ROUND(SUM('平台经营核算'!I4:I93),2)",f2(G["cogs"])),NUM2,"净GMV×SKU成本率"),
 ("券补贴合计",("=ROUND(SUM('平台经营核算'!W4:W93),2)",f2(G["coupon"])),NUM2,"平台券+店铺券+平台补贴"),
 ("广告消耗合计",("=ROUND(SUM('平台经营核算'!M4:M93),2)",f2(G["ad"])),NUM2,"站内外投放消耗"),
 ("达人佣金合计",("=ROUND(SUM('平台经营核算'!N4:N93),2)",f2(G["cm"])),NUM2,"达人带货分佣"),
 ("仓配成本合计",("=ROUND(SUM('平台经营核算'!O4:O93),2)",f2(G["ff"])),NUM2,"仓储与配送履约"),
 ("贡献利润合计",("=ROUND(SUM('平台经营核算'!P4:P93),2)",f2(G["profit"])),NUM2,"净GMV−商品成本−各项营销与履约成本"),
 ("综合贡献利润率",("=B28/MAX(B22,1)",float(G["profit_rate"])),PCT6,"贡献利润÷净GMV"),
 ("广告ROI",("=B22/MAX(B25,1)",float(G["net"]/G["ad"])),ROI2,"净GMV÷广告消耗"),
 ("投放ROI",("=B22/MAX(B25+B26,1)",float(G["net"]/(G["ad"]+G["cm"]))),ROI2,"净GMV÷（广告+佣金）"),
 ("基线折算GMV合计",("=ROUND(SUM('平台经营核算'!T4:T93),2)",f2(sum((c["base_scaled"] for c in CELLS),D("0.00")))),NUM2,"28天基线÷28×15天"),
 ("增量GMV合计",("=ROUND(SUM('平台经营核算'!U4:U93),2)",f2(G["inc_gmv"])),NUM2,"订单GMV−基线折算GMV"),
 ("增量率",("=B33/MAX(B32,1)",float(G["inc_rate"])),PCT6,"增量GMV÷基线折算GMV"),
 ("优质单元数",("=COUNTIF('平台经营核算'!Y4:Y93,\"优质单元\")",CNT_CELL["优质单元"]),INT,"贡献利润率≥12%"),
 ("良好单元数",("=COUNTIF('平台经营核算'!Y4:Y93,\"良好单元\")",CNT_CELL["良好单元"]),INT,"4%≤贡献利润率<12%"),
 ("低效单元数",("=COUNTIF('平台经营核算'!Y4:Y93,\"低效单元\")",CNT_CELL["低效单元"]),INT,"0≤贡献利润率<4%"),
 ("亏损单元数",("=COUNTIF('平台经营核算'!Y4:Y93,\"亏损单元\")",CNT_CELL["亏损单元"]),INT,"贡献利润<0"),
 ("渠道错配单元数",("=B37+B38",CNT_CELL["低效单元"]+CNT_CELL["亏损单元"]),INT,"低效+亏损单元"),
 ("亏损款SKU数",("=COUNTIF('SKU经营分析'!T4:T33,\"亏损款\")",CNT_SKU["亏损款"]),INT,"SKU贡献利润<0"),
 ("高GMV低贡献SKU数",("=COUNTIF('SKU经营分析'!T4:T33,\"高GMV低贡献\")",CNT_SKU["高GMV低贡献"]),INT,"GMV前10且利润率<6%"),
 ("明星利润款数",("=COUNTIF('SKU经营分析'!T4:T33,\"明星利润款\")",CNT_SKU["明星利润款"]),INT,"贡献利润率≥18%"),
 ("利润款数",("=COUNTIF('SKU经营分析'!T4:T33,\"利润款\")",CNT_SKU["利润款"]),INT,"10%≤贡献利润率<18%"),
 ("待优化款数",("=COUNTIF('SKU经营分析'!T4:T33,\"待优化款\")",CNT_SKU["待优化款"]),INT,"0≤贡献利润率<10%"),
 ("SKU评级合计",("=SUM(B40:B44)",30),INT,"五档互斥合计=30"),
 ("抖音渠道贡献利润率",("='渠道经营拆解'!K6",float(PLAT_AGG["DY"]["profit"]/PLAT_AGG["DY"]["net"])),PCT6,"抖音平台利润率"),
 ("抖音GMV占比",("='渠道经营拆解'!L6",float(PLAT_AGG["DY"]["order_gmv"]/G["order_gmv"])),PCT6,"抖音GMV占全平台比重"),
 ("抖音利润占比",("='渠道经营拆解'!M6",float(PLAT_AGG["DY"]["profit"]/G["profit"])),PCT6,"抖音利润占全平台比重"),
]
for i,(name,(fml,exp),fmt,note) in enumerate(ov,20):
    put(ws,i,1,name,bold=True); put(ws,i,2,(fml,exp),fmt=fmt); put(ws,i,3,note)
concl=[
 "核心结论：",
 f"1. 全平台订单GMV合计{f2(G['order_gmv']):,.2f}元、净GMV{f2(G['net']):,.2f}元、贡献利润{f2(G['profit']):,.2f}元，综合贡献利润率{float(G['profit_rate'])*100:.2f}%；增量GMV{f2(G['inc_gmv']):,.2f}元、增量率{float(G['inc_rate'])*100:.2f}%。",
 f"2. 渠道错配显著：抖音GMV占比{float(PLAT_AGG['DY']['order_gmv']/G['order_gmv'])*100:.1f}%但贡献利润率仅{float(PLAT_AGG['DY']['profit_rate'])*100:.2f}%（天猫{float(PLAT_AGG['TM']['profit_rate'])*100:.2f}%、京东{float(PLAT_AGG['JD']['profit_rate'])*100:.2f}%），抖音贡献利润占比仅{float(PLAT_AGG['DY']['profit']/G['profit'])*100:.1f}%。",
 f"3. {CNT_CELL['亏损单元']}个亏损单元全部位于抖音渠道（{'、'.join(c['key'] for c in CELLS if c['grade']=='亏损单元')}）；{CNT_CELL['低效单元']}个低效单元中{sum(1 for c in CELLS if c['grade']=='低效单元' and c['plat']=='DY')}个位于抖音。",
 f"4. 高GMV低贡献SKU：SK-21（GMV{f2(SKU_AGG['SK-21']['order_gmv']):,.2f}元、利润率{float(SKU_AGG['SK-21']['profit_rate'])*100:.2f}%）、SK-01（GMV{f2(SKU_AGG['SK-01']['order_gmv']):,.2f}元、利润率{float(SKU_AGG['SK-01']['profit_rate'])*100:.2f}%）；亏损款：SK-25、SK-15。",
 "5. 负增量单元6个（SK-05|京东、SK-10|天猫、SK-12|天猫、SK-19|京东、SK-23|天猫、SK-30|抖音），大促未带来正向增量，需复核其活动机制与库存匹配。",
]
for k,n in enumerate(concl,52):
    ws.cell(k,1,n).font = NF if k>52 else Font(bold=True)
    ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[30,16,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# 平台经营核算（90行）
ws=wb.create_sheet(DET)
dh=["单元格键","SKU编号","商品名称","类目","平台","订单GMV","退款退货","净GMV","商品成本",
    "平台券","店铺券","平台补贴","广告消耗","达人佣金","仓配成本","贡献利润","贡献利润率",
    "广告ROI","投放ROI","基线折算GMV","增量GMV","增量率","券补贴合计","营销成本合计","判定"]
ws.cell(1,1,f"{ENTITY} · SKU×平台经营核算明细（90行=30SKU×3平台）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
for i,c in enumerate(CELLS):
    r=DET_R0+i; s=SNAP0+i; fx=cell_fx(c)
    for colL in "ABCDEFGHIJKLMNOPQRSTUVWXY":
        if colL in DET_PASSTHRU:
            snap_col=DET_PASSTHRU[colL]
            put(ws,r,ord(colL)-64,(f"='{SNAP}'!{snap_col}{s}",fx[colL]),fmt=DET_FMTS.get(ord(colL)-64))
        elif colL in DET_FORMULAS:
            fml,key=DET_FORMULAS[colL]
            put(ws,r,ord(colL)-64,(fml.replace("{SNAP}",SNAP).format(r=r,s=s),fx[key]),fmt=DET_FMTS.get(ord(colL)-64))
        else:
            raise AssertionError(colL)
put(ws,95,1,"合计",bold=True)
for colL,agg_key in [("F","order_gmv"),("G","refund"),("H","net"),("I","cogs"),
                     ("J","pc"),("K","sc"),("L","ps"),("M","ad"),("N","cm"),("O","ff"),
                     ("P","profit"),("T","base_scaled"),("U","inc_gmv")]:
    colnum=ord(colL)-64
    if agg_key in ("pc", "sc", "ps"):
        exp = f2(sum((c[agg_key] for c in CELLS), D("0.00")))
    else:
        exp = f2(G[agg_key])
    put(ws,95,colnum,(f"=ROUND(SUM({colL}{DET_R0}:{colL}{DET_R1}),2)",exp),fmt=NUM2,bold=True)
put(ws,95,17,("=IF(H95=0,0,P95/H95)",float(G["profit_rate"])),fmt=PCT6,bold=True)
put(ws,95,23,(f"=ROUND(SUM(J{DET_R0}:J{DET_R1})+SUM(K{DET_R0}:K{DET_R1})+SUM(L{DET_R0}:L{DET_R1}),2)",f2(G["coupon"])),fmt=NUM2,bold=True)
put(ws,95,24,(f"=ROUND(SUM(M{DET_R0}:M{DET_R1})+SUM(N{DET_R0}:N{DET_R1}),2)",f2(G["ad"]+G["cm"])),fmt=NUM2,bold=True)
autowidth(ws,[16,10,34,10,8,14,12,14,13,11,11,12,12,12,12,14,12,10,10,14,13,10,13,13,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 渠道经营拆解
ws=wb.create_sheet(CHAN)
ch=["平台","订单GMV","退款退货","净GMV","商品成本","券补贴合计","广告消耗","达人佣金","仓配成本","贡献利润","贡献利润率","GMV占比","利润占比","判定"]
ws.cell(1,1,f"{ENTITY} · 分渠道经营拆解（3平台）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
CHAN_DET={"B":"F","C":"G","D":"H","E":"I","F":"W","G":"M","H":"N","I":"O","J":"P"}
CHAN_AGG={"B":"order_gmv","C":"refund","D":"net","E":"cogs","F":"coupon","G":"ad","H":"cm","I":"ff","J":"profit"}
plat_rows={}
for j,(pcode,pname) in enumerate(PLATFORMS):
    r=4+j; p=PLAT_AGG[pcode]; plat_rows[pname]=r
    put(ws,r,1,pname)
    for colL in "BCDEFGHIJ":
        cn=ord(colL)-64; dc=CHAN_DET[colL]; agg=CHAN_AGG[colL]
        put(ws,r,cn,(f"=ROUND(SUMIFS('{DET}'!${dc}${DET_R0}:${dc}${DET_R1},'{DET}'!$E${DET_R0}:$E${DET_R1},\"{pname}\"),2)",f2(p[agg])),fmt=NUM2)
    put(ws,r,11,(f"=J{r}/MAX(D{r},1)",float(p["profit"]/p["net"])),fmt=PCT6)
    put(ws,r,12,(f"=B{r}/MAX($B$7,1)",float(p["order_gmv"]/G["order_gmv"])),fmt=PCT6)
    put(ws,r,13,(f"=J{r}/MAX($J$7,1)",float(p["profit"]/G["profit"])),fmt=PCT6)
    put(ws,r,14,(f"=IF(J{r}<0,\"亏损渠道\",IF(K{r}<'复盘结论总览'!$B$16,\"低效渠道\",IF(K{r}>='复盘结论总览'!$B$17,\"优质渠道\",\"良好渠道\")))",p["grade"]))
put(ws,7,1,"合计",bold=True)
for colL,agg in [("B","order_gmv"),("C","refund"),("D","net"),("E","cogs"),("F","coupon"),
                 ("G","ad"),("H","cm"),("I","ff"),("J","profit")]:
    cn=ord(colL)-64
    put(ws,7,cn,(f"=ROUND(SUM({colL}4:{colL}6),2)",f2(G[agg])),fmt=NUM2,bold=True)
put(ws,7,11,("=J7/MAX(D7,1)",float(G["profit_rate"])),fmt=PCT6,bold=True)
put(ws,7,12,("=SUM(L4:L6)",1.0),fmt=PCT6,bold=True)
put(ws,7,13,("=SUM(M4:M6)",1.0),fmt=PCT6,bold=True)
put(ws,7,14,"—")
autowidth(ws,[10,14,12,14,13,13,12,12,12,14,12,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# SKU经营分析（30行，按订单GMV降序）
ws=wb.create_sheet(SKU_SH)
skh=["SKU编号","商品名称","类目","订单GMV","退款退货","净GMV","商品成本","券补贴合计","广告消耗","达人佣金","仓配成本","贡献利润","贡献利润率","广告ROI","投放ROI","基线折算GMV","增量GMV","增量率","GMV排名","评级"]
ws.cell(1,1,f"{ENTITY} · SKU经营分析（30个SKU，按订单GMV降序）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(skh))
for j,h in enumerate(skh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
SKU_DET={"D":"F","E":"G","F":"H","G":"I","H":"W","I":"M","J":"N","K":"O","L":"P","P":"T","Q":"U"}
SKU_AGGKEY={"D":"order_gmv","E":"refund","F":"net","G":"cogs","H":"coupon","I":"ad","J":"cm","K":"ff","L":"profit","P":"base_scaled","Q":"inc_gmv"}
for i,a in enumerate(order_skus):
    r=4+i; sk=a["sku"]
    put(ws,r,1,sk); put(ws,r,2,a["name"]); put(ws,r,3,a["cat"])
    for colL in "DEFGHIJKL":
        cn=ord(colL)-64; dc=SKU_DET[colL]; agg=SKU_AGGKEY[colL]
        put(ws,r,cn,(f"=ROUND(SUMIFS('{DET}'!${dc}${DET_R0}:${dc}${DET_R1},'{DET}'!$B${DET_R0}:$B${DET_R1},\"{sk}\"),2)",f2(a[agg])),fmt=NUM2)
    put(ws,r,13,(f"=L{r}/MAX(F{r},1)",float(a["profit"]/a["net"])),fmt=PCT6)
    put(ws,r,14,(f"=F{r}/MAX(I{r},1)",float(a["net"]/a["ad"])),fmt=ROI2)
    put(ws,r,15,(f"=F{r}/MAX(I{r}+J{r},1)",float(a["net"]/(a["ad"]+a["cm"]))),fmt=ROI2)
    put(ws,r,16,(f"=ROUND(SUMIFS('{DET}'!$T${DET_R0}:$T${DET_R1},'{DET}'!$B${DET_R0}:$B${DET_R1},\"{sk}\"),2)",f2(a["base_scaled"])),fmt=NUM2)
    put(ws,r,17,(f"=ROUND(SUMIFS('{DET}'!$U${DET_R0}:$U${DET_R1},'{DET}'!$B${DET_R0}:$B${DET_R1},\"{sk}\"),2)",f2(a["inc_gmv"])),fmt=NUM2)
    put(ws,r,18,(f"=Q{r}/MAX(P{r},1)",float(a["inc_gmv"]/a["base_scaled"])),fmt=PCT6)
    put(ws,r,19,a["rank"],fmt=INT)
    put(ws,r,20,(f"=IF(L{r}<0,\"亏损款\",IF(AND(S{r}<='复盘结论总览'!$B$18,M{r}<'复盘结论总览'!$B$13),\"高GMV低贡献\",IF(M{r}>='复盘结论总览'!$B$14,\"明星利润款\",IF(M{r}>='复盘结论总览'!$B$15,\"利润款\",\"待优化款\"))))",a["grade"]))
autowidth(ws,[10,36,10,14,12,14,13,13,12,12,12,14,12,10,10,14,13,10,9,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 渠道错配与建议
ws=wb.create_sheet(FLAG_SH)
fh=["单元格键","SKU编号","商品名称","类目","平台","订单GMV","贡献利润","贡献利润率","SKU整体贡献利润率","错配类型","处置建议"]
ws.cell(1,1,f"{ENTITY} · 渠道错配单元清单与处置建议（{len(FLAGGED)}个亏损/低效单元）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
def flag_type(c):
    a=SKU_AGG[c["sku"]]
    if c["profit"]<0: return "亏损错配"
    if c["profit_rate"] < a["profit_rate"] - D("0.10"): return "显著低效"
    return "低效单元"
def flag_advice(c,t):
    a=SKU_AGG[c["sku"]]; sr=float(a["profit_rate"]); cr=float(c["profit_rate"])
    pn=c["pname"]
    if t=="亏损错配":
        return (f"{pn}渠道该SKU贡献利润{f2(c['profit']):,.2f}元（利润率{cr*100:.2f}%）为负，"
                f"建议立即核查{pn}端广告投放与达人佣金结构，暂停或下调低效投放，48小时内提交止损方案。")
    if t=="显著低效":
        return (f"该单元贡献利润率{cr*100:.2f}%显著低于SKU整体{sr*100:.2f}%，疑似{pn}渠道投放错配，"
                f"建议对比{pn}与其他渠道成本结构，收紧券深度并优化达人佣金档位。")
    return (f"该单元贡献利润率{cr*100:.2f}%低于4%阈值，建议复核{pn}渠道券补贴与投放效率，下个复盘周期复评。")
for i,c in enumerate(FLAGGED):
    r=FLAG0+i; dr=DET_R0+c["idx"]; a=SKU_AGG[c["sku"]]; fx=cell_fx(c)
    t=flag_type(c)
    put(ws,r,1,(f"='{DET}'!A{dr}",c["key"]))
    put(ws,r,2,(f"='{DET}'!B{dr}",c["sku"]))
    put(ws,r,3,(f"='{DET}'!C{dr}",SKUS[c["sku"]]["name"]))
    put(ws,r,4,(f"='{DET}'!D{dr}",SKUS[c["sku"]]["cat"]))
    put(ws,r,5,(f"='{DET}'!E{dr}",c["pname"]))
    put(ws,r,6,(f"='{DET}'!F{dr}",f2(c["order_gmv"])),fmt=NUM2)
    put(ws,r,7,(f"='{DET}'!P{dr}",fx["P"]),fmt=NUM2)
    put(ws,r,8,(f"='{DET}'!Q{dr}",fx["Q"]),fmt=PCT6)
    sku_row=3+a["rank"]
    put(ws,r,9,(f"='{SKU_SH}'!M{sku_row}",float(a["profit"]/a["net"])),fmt=PCT6)
    put(ws,r,10,t)
    put(ws,r,11,flag_advice(c,t))
autowidth(ws,[16,10,34,10,8,14,13,12,14,12,80]); wrap_all(ws,1); ws.freeze_panes="A4"

# 复盘说明（快照底稿）
ws=wb.create_sheet(SNAP)
ws.cell(1,1,f"{ENTITY} · 复盘计算底稿快照").font=TF; ws.merge_cells("A1:O1")
ws.cell(3,1,"本表为复算公式唯一数据源：SKU×平台经营输入快照（行7-96，90行）、SKU主数据快照（行100-129，30行）、"
              "订单流水快照（行133-"+str(ORD_SNAP1)+"，"+str(N_ORD)+"行）。快照取自经营输入明细/订单流水/SKU主数据，口径见附件01。").font=NF
ws.merge_cells("A3:O3"); ws.row_dimensions[3].height=30
ws.cell(5,1,"一、SKU×平台经营输入快照（30SKU×3平台=90行）").font=HF; ws.merge_cells("A5:O5")
snap_h=["单元格键","SKU编号","商品名称","类目","平台","订单GMV","退款退货","平台券","店铺券","平台补贴","广告消耗","达人佣金","仓配成本","活动前28天基线GMV","成本率"]
for j,h in enumerate(snap_h,1): put(ws,6,j,h,bold=True,fill=HDR)
ws.row_dimensions[6].height=30
for i,c in enumerate(CELLS):
    r=SNAP0+i; s=SKUS[c["sku"]]
    vals=[c["key"],c["sku"],s["name"],s["cat"],c["pname"],f2(c["order_gmv"]),f2(c["refund"]),
          f2(c["pc"]),f2(c["sc"]),f2(c["ps"]),f2(c["ad"]),f2(c["cm"]),f2(c["ff"]),f2(c["baseline28"]),float(c["cost_rate"])]
    fmts={6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:NUM2,13:NUM2,14:NUM2,15:'0.00%'}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
ws.cell(98,1,"二、SKU主数据快照（30行）").font=HF; ws.merge_cells("A98:O98")
for j,h in enumerate(["SKU编号","商品名称","类目","成本率","基线日均GMV"],1): put(ws,99,j,h,bold=True,fill=HDR)
ws.row_dimensions[99].height=24
for i,sku in enumerate(SKU_ORDER):
    s=SKUS[sku]; r=100+i
    for j,v in enumerate([sku,s["name"],s["cat"],float(s["cost"]),f2(s["base_daily"])],1):
        put(ws,r,j,v,fmt='0.00%' if j==4 else NUM2 if j==5 else None)
ws.cell(131,1,"三、订单流水快照（"+str(N_ORD)+"行）").font=HF; ws.merge_cells("A131:O131")
for j,h in enumerate(["订单号","单元格键","支付日期","订单GMV","退款金额"],1): put(ws,132,j,h,bold=True,fill=HDR)
ws.row_dimensions[132].height=24
for i,o in enumerate(ORDERS):
    r=ORD_SNAP0+i
    for j,v in enumerate([o["oid"],o["key"],o["date"],f2(o["gmv"]),f2(o["refund"])],1):
        put(ws,r,j,v,fmt="yyyy-mm-dd" if j==3 else NUM2 if j in (4,5) else None)
notes=[
 "口径：净GMV=订单GMV−退款退货；商品成本=净GMV×成本率；贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本。",
 "基线折算GMV=活动前28天基线GMV÷28×15；增量GMV=订单GMV−基线折算GMV。",
 "判定：单元格 亏损<0/低效<4%/优质≥12%；SKU 亏损<0/高GMV低贡献(GMV前10且<6%)/明星≥18%/利润≥10%；渠道 亏损<0/低效<6%/优质≥14%。",
 "金额Decimal+ROUND_HALF_UP保留2位；比率保留6位小数。",
]
for k,n in enumerate(notes,404):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=15)
autowidth(ws,[16,10,34,10,8,13,12,11,11,12,12,12,12,16,10]); wrap_all(ws,1); ws.freeze_panes="A6"

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["核验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
SN,DT,CK,SK,FL=f"'{SNAP}'",f"'{DET}'",f"'{CHAN}'",f"'{SKU_SH}'",f"'{FLAG_SH}'"
FLAG_LAST=FLAG0+len(FLAGGED)-1
checks=[
 ("经营单元数",(f"=COUNTA({DT}!A{DET_R0}:A{DET_R1})",90),("=90",90),INT,"30SKU×3平台=90"),
 ("订单流水笔数",(f"=COUNTA({SN}!A{ORD_SNAP0}:A{ORD_SNAP1})",N_ORD),(f"={N_ORD}",N_ORD),INT,"订单流水快照"),
 ("SKU数",(f"=COUNTA({SK}!A4:A33)",30),("=30",30),INT,"SKU经营分析30行"),
 ("订单GMV勾稽",(f"=ROUND(SUM({SN}!D{ORD_SNAP0}:D{ORD_SNAP1}),2)",f2(G["order_gmv"])),(f"=ROUND(SUM({DT}!F{DET_R0}:F{DET_R1}),2)",f2(G["order_gmv"])),NUM2,"订单流水=单元格合计"),
 ("退款勾稽",(f"=ROUND(SUM({SN}!E{ORD_SNAP0}:E{ORD_SNAP1}),2)",f2(G["refund"])),(f"=ROUND(SUM({DT}!G{DET_R0}:G{DET_R1}),2)",f2(G["refund"])),NUM2,"订单流水=单元格合计"),
 ("净GMV勾稽",(f"=ROUND(SUM({DT}!H{DET_R0}:H{DET_R1}),2)",f2(G["net"])),(f"=ROUND(SUM({DT}!F{DET_R0}:F{DET_R1})-SUM({DT}!G{DET_R0}:G{DET_R1}),2)",f2(G["net"])),NUM2,"净GMV=订单−退款"),
 ("贡献利润勾稽",(f"=ROUND(SUM({DT}!P{DET_R0}:P{DET_R1}),2)",f2(G["profit"])),(f"=ROUND(SUM({DT}!H{DET_R0}:H{DET_R1})-SUM({DT}!I{DET_R0}:I{DET_R1})-SUM({DT}!J{DET_R0}:J{DET_R1})-SUM({DT}!K{DET_R0}:K{DET_R1})-SUM({DT}!L{DET_R0}:L{DET_R1})-SUM({DT}!M{DET_R0}:M{DET_R1})-SUM({DT}!N{DET_R0}:N{DET_R1})-SUM({DT}!O{DET_R0}:O{DET_R1}),2)",f2(G["profit"])),NUM2,"利润=净GMV−成本−费用"),
 ("SKU利润合计勾稽",(f"=ROUND(SUM({SK}!L4:L33),2)",f2(G["profit"])),(f"=ROUND(SUM({DT}!P{DET_R0}:P{DET_R1}),2)",f2(G["profit"])),NUM2,"30SKU=90单元格"),
 ("平台利润合计勾稽",(f"=ROUND(SUM({CK}!J4:J6),2)",f2(G["profit"])),(f"=ROUND(SUM({DT}!P{DET_R0}:P{DET_R1}),2)",f2(G["profit"])),NUM2,"3平台=90单元格"),
 ("单元格判定分布合计",(f"=COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"优质单元\")+COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"良好单元\")+COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"低效单元\")+COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"亏损单元\")",90),("=90",90),INT,"四档互斥=90"),
 ("SKU评级分布合计",(f"=COUNTIF({SK}!T4:T33,\"亏损款\")+COUNTIF({SK}!T4:T33,\"高GMV低贡献\")+COUNTIF({SK}!T4:T33,\"明星利润款\")+COUNTIF({SK}!T4:T33,\"利润款\")+COUNTIF({SK}!T4:T33,\"待优化款\")",30),("=30",30),INT,"五档互斥=30"),
 ("错配清单行数",(f"=COUNTA({FL}!A{FLAG0}:A{FLAG_LAST})",len(FLAGGED)),(f"=COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"亏损单元\")+COUNTIF({DT}!Y{DET_R0}:Y{DET_R1},\"低效单元\")",len(FLAGGED)),INT,"清单=亏损+低效单元"),
 ("增量GMV勾稽",(f"=ROUND(SUM({DT}!U{DET_R0}:U{DET_R1}),2)",f2(G["inc_gmv"])),(f"=ROUND(SUM({DT}!F{DET_R0}:F{DET_R1})-SUM({DT}!T{DET_R0}:T{DET_R1}),2)",f2(G["inc_gmv"])),NUM2,"增量=订单−基线折算"),
 ("券补贴结构勾稽",(f"=ROUND(SUM({DT}!W{DET_R0}:W{DET_R1}),2)",f2(G["coupon"])),(f"=ROUND(SUM({DT}!J{DET_R0}:J{DET_R1})+SUM({DT}!K{DET_R0}:K{DET_R1})+SUM({DT}!L{DET_R0}:L{DET_R1}),2)",f2(G["coupon"])),NUM2,"券补贴=平台券+店铺券+补贴"),
 ("营销成本结构勾稽",(f"=ROUND(SUM({DT}!X{DET_R0}:X{DET_R1}),2)",f2(G["ad"]+G["cm"])),(f"=ROUND(SUM({DT}!M{DET_R0}:M{DET_R1})+SUM({DT}!N{DET_R0}:N{DET_R1}),2)",f2(G["ad"]+G["cm"])),NUM2,"营销=广告+佣金"),
]
for i,(name,(lf,lv),(rf,rv),fmt,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmt); put(ws,i,3,(rf,rv),fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0.0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过"))
    put(ws,i,6,note)
notes2=["勾稽要求：订单流水按单元格键汇总=附件02单元格值；SKU汇总=单元格合计；平台汇总=单元格合计；所有差异必须为0。",
 "增量GMV=订单GMV−基线折算GMV（28天基线÷28×15）；负增量单元6个已在渠道错配与建议表标注。",
 "本报告基准日2026-11-20，活动期2026-11-01至11-15全部数据已闭合；退款按截止日入账口径。"]
for k,n in enumerate(notes2,22):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[22,16,16,12,10,50]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"双11全平台大促经营复盘报告.xlsx")
save_cached(wb,out)
n_formulas=len(EXPECT)
print("saved",out,"formulas=",n_formulas)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"report_date":REPORT_DATE.isoformat(),
 "activity":{"start":ACT_START.isoformat(),"end":ACT_END.isoformat(),"days":ACT_DAYS,
             "baseline":{"start":BASE_START.isoformat(),"end":BASE_END.isoformat(),"days":BASE_DAYS}},
 "counts":{"cells":len(CELLS),"skus":len(SKUS),"orders":len(ORDERS),"flagged":len(FLAGGED),
           "neg_increment_cells":sum(1 for c in CELLS if c["inc_gmv"]<0)},
 "cell_grades":{k:CNT_CELL[k] for k in ["优质单元","良好单元","低效单元","亏损单元"]},
 "sku_grades":{k:CNT_SKU[k] for k in ["亏损款","高GMV低贡献","明星利润款","利润款","待优化款"]},
 "plat_grades":{k:CNT_PLAT[k] for k in ["亏损渠道","低效渠道","良好渠道","优质渠道"]},
 "grand":{"order_gmv":float(G["order_gmv"]),"refund":float(G["refund"]),"net":float(G["net"]),
   "cogs":float(G["cogs"]),"coupon":float(G["coupon"]),"ad":float(G["ad"]),"cm":float(G["cm"]),
   "ff":float(G["ff"]),"profit":float(G["profit"]),"profit_rate":float(G["profit_rate"]),
   "ad_roi":float(G["ad_roi"]),"inv_roi":float(G["inv_roi"]),
   "base_scaled":float(G["base_scaled"]),"inc_gmv":float(G["inc_gmv"]),"inc_rate":float(G["inc_rate"])},
 "platforms":[{"plat":p["plat"],"pname":p["pname"],"order_gmv":float(p["order_gmv"]),
   "net":float(p["net"]),"profit":float(p["profit"]),"profit_rate":float(p["profit_rate"]),
   "inc_gmv":float(p["inc_gmv"]),"inc_rate":float(p["inc_rate"]),"grade":p["grade"],
   "gmv_share":float(p["order_gmv"]/G["order_gmv"]),"profit_share":float(p["profit"]/G["profit"])}
   for p in PLAT_AGG.values()],
 "top_skus":[{"rank":a["rank"],"sku":a["sku"],"name":a["name"],"cat":a["cat"],
   "order_gmv":float(a["order_gmv"]),"net":float(a["net"]),"profit":float(a["profit"]),
   "profit_rate":float(a["profit_rate"]),"ad_roi":float(a["ad_roi"]),"inv_roi":float(a["inv_roi"]),
   "inc_gmv":float(a["inc_gmv"]),"inc_rate":float(a["inc_gmv"]/a["base_scaled"]),"grade":a["grade"]}
   for a in order_skus[:10]],
 "loss_skus":[{"sku":a["sku"],"name":a["name"],"order_gmv":float(a["order_gmv"]),
   "profit":float(a["profit"]),"profit_rate":float(a["profit_rate"]),"grade":a["grade"]}
   for a in order_skus if a["grade"] in ("亏损款","高GMV低贡献")],
 "flagged_cells":[{"key":c["key"],"sku":c["sku"],"pname":c["pname"],"order_gmv":float(c["order_gmv"]),
   "profit":float(c["profit"]),"profit_rate":float(c["profit_rate"]),"grade":c["grade"],
   "flag_type":flag_type(c)} for c in FLAGGED],
 "neg_increment":[{"key":c["key"],"inc_gmv":float(c["inc_gmv"]),"inc_rate":float(c["inc_rate"])}
   for c in CELLS if c["inc_gmv"]<0],
 "thresholds":{"cell_low":0.04,"cell_high":0.12,"sku_hgl":0.06,"sku_star":0.18,"sku_ok":0.10,
   "plat_low":0.06,"plat_high":0.14,"hgl_rank":10},
 "attachments":["附件01_双11复盘任务书与口径规则.xlsx","附件02_SKU平台经营输入明细.xlsx",
   "附件03_订单流水明细.xlsx","附件04_SKU主数据与成本率.xlsx","附件05_判定规则与阈值矩阵.xlsx"],
 "deliverable":"双11全平台大促经营复盘报告.xlsx",
 "formula_semantics_max_error":err,"formula_count":n_formulas,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
# ---------- spec.json ----------
G, DY, TM, JD = GRAND, PLAT_AGG["DY"], PLAT_AGG["TM"], PLAT_AGG["JD"]
sk21, sk01 = SKU_AGG["SK-21"], SKU_AGG["SK-01"]
sk25, sk15 = SKU_AGG["SK-25"], SKU_AGG["SK-15"]
neg_inc = [c for c in CELLS if c["inc_gmv"] < 0]
loss_cells = [c for c in CELLS if c["grade"] == "亏损单元"]
low_cells = [c for c in CELLS if c["grade"] == "低效单元"]

def m(x): return f"{f2(x):,.2f}"
def r6(x): return f"{float(x)*100:.6f}%"
def r2(x): return f"{float(x)*100:.2f}%"

P = f"""你是棉朵BloomBaby平台活动运营专员。棉朵BloomBaby 2026年双11全平台大促（天猫/京东/抖音3个平台、30个活动SKU）已于2026-11-01至2026-11-15结束，需对活动SKU经营结果开展复盘，输出《双11全平台大促经营复盘报告.xlsx》，供大促复盘会、渠道资源调整与下周期活动优化使用。

现提供：附件01复盘任务书与口径规则（活动期/基线期边界、净GMV与贡献利润口径、判定阈值、统计闭合口径）；附件02SKU×平台经营输入明细（90行=30SKU×3平台的订单GMV、退款退货、平台券、店铺券、平台补贴、广告消耗、达人佣金、仓配成本、活动前28天基线GMV）；附件03订单流水明细（{len(ORDERS)}条订单流水，按单元格键可勾稽）；附件04SKU主数据与成本率（30个SKU的商品成本率与基线日均GMV）；附件05判定规则与阈值矩阵（单元格/SKU/渠道三级判定与渠道错配规则）。

请完成：①建立复盘口径：活动期2026-11-01至11-15共15天，基线期为活动前28天（2026-10-04至10-31），净GMV=订单GMV−退款退货，贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本；②核算90个SKU×平台单元格的净GMV、贡献利润、贡献利润率、广告ROI、投放ROI、基线折算GMV、增量GMV与增量率，并按单元格判定优质/良好/低效/亏损；③按SKU汇总30个SKU的GMV、利润、ROI、增量并判定亏损款/高GMV低贡献/明星利润款/利润款/待优化款；④按平台拆解3个渠道的经营结果并判定渠道等级，识别SKU×平台渠道错配单元；⑤输出成本结构拆解（券补贴/广告/佣金/履约占比）、高GMV低贡献SKU清单、亏损单元与负增量单元清单及逐条处置建议，所有分项合计与勾稽差必须为0。"""

STEPS = [
 "锁定复盘口径：活动期2026-11-01至11-15共15天、基线期活动前28天（2026-10-04至10-31）；净GMV=订单GMV−退款退货；商品成本=净GMV×SKU成本率；贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本；基线折算GMV=28天基线÷28×15，增量GMV=订单GMV−基线折算GMV。",
 "核算90个SKU×平台单元格：以附件02的90行输入为底稿，对每个单元格计算净GMV、商品成本、贡献利润、贡献利润率、广告ROI、投放ROI、基线折算GMV、增量GMV、增量率与券补贴/营销成本合计，并按贡献利润<0亏损、利润率<4%低效、≥12%优质判定单元格等级。",
 "按SKU汇总30个SKU：对90个单元格按SKU汇总订单GMV、净GMV、成本、券补贴、广告、佣金、仓配、贡献利润、基线折算与增量，计算SKU贡献利润率、广告ROI、投放ROI、增量率与GMV排名，按亏损款/高GMV低贡献（GMV前10且利润率<6%）/明星利润款（≥18%）/利润款（≥10%）/待优化款判定。",
 "按平台拆解3个渠道：对90个单元格按天猫/京东/抖音汇总同口径指标，计算渠道贡献利润率、GMV占比、利润占比并判定优质/良好/低效/亏损渠道。",
 "识别渠道错配与异常单元：汇总全部亏损单元与低效单元形成错配清单，逐条给出错配类型（亏损错配/显著低效/低效单元）与处置建议；单独列示增量GMV为负的单元格。",
 "输出成本结构与结论：拆解券补贴（平台券+店铺券+平台补贴）、营销成本（广告+达人佣金）、履约成本（仓配）占订单GMV比重；汇总单元格/SKU/渠道三级判定分布与核心经营结论。",
 "闭合核验：订单流水按单元格键汇总的订单GMV与退款须等于附件02对应单元格；SKU汇总=单元格合计、平台汇总=单元格合计；单元格判定分布合计=90、SKU评级分布合计=30、渠道判定合计=3，所有勾稽差=0。",
]

GOLDEN = f"""《双11全平台大促经营复盘报告》目标结论
（棉朵BloomBaby · 天猫/京东/抖音3平台 × 30个活动SKU · 活动期2026-11-01至2026-11-15 · 报告基准日2026-11-20）

一、总体结论
全平台订单GMV合计{m(G['order_gmv'])}元、退款退货{m(G['refund'])}元、净GMV{m(G['net'])}元；商品成本{m(G['cogs'])}元、券补贴{m(G['coupon'])}元、广告消耗{m(G['ad'])}元、达人佣金{m(G['cm'])}元、仓配成本{m(G['ff'])}元，贡献利润合计{m(G['profit'])}元、综合贡献利润率{r2(G['profit_rate'])}；广告ROI{float(G['ad_roi']):.2f}、投放ROI{float(G['inv_roi']):.2f}。基线折算GMV{m(G['base_scaled'])}元、增量GMV{m(G['inc_gmv'])}元、增量率{r2(G['inc_rate'])}。
单元格判定分布：优质单元{CNT_CELL['优质单元']}个、良好单元{CNT_CELL['良好单元']}个、低效单元{CNT_CELL['低效单元']}个、亏损单元{CNT_CELL['亏损单元']}个。SKU评级分布：亏损款{CNT_SKU['亏损款']}个、高GMV低贡献{CNT_SKU['高GMV低贡献']}个、明星利润款{CNT_SKU['明星利润款']}个、利润款{CNT_SKU['利润款']}个、待优化款{CNT_SKU['待优化款']}个。渠道判定：天猫优质渠道{r2(TM['profit_rate'])}、京东优质渠道{r2(JD['profit_rate'])}、抖音低效渠道{r2(DY['profit_rate'])}。

二、经营口径
活动期2026-11-01至11-15共15天；基线期为活动前28天（2026-10-04至10-31）。净GMV=订单GMV−退款退货；商品成本=净GMV×SKU成本率；贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本（未扣固定费用与税费的边际贡献口径）。基线折算GMV=活动前28天基线GMV÷28×15；增量GMV=订单GMV−基线折算GMV。金额Decimal+ROUND_HALF_UP保留2位小数，比率保留6位小数。

三、分渠道经营结果
天猫：订单GMV{m(TM['order_gmv'])}元、净GMV{m(TM['net'])}元、贡献利润{m(TM['profit'])}元、贡献利润率{r2(TM['profit_rate'])}、GMV占比{r2(TM['order_gmv']/G['order_gmv'])}、利润占比{r2(TM['profit']/G['profit'])}，判定优质渠道；增量GMV{m(TM['inc_gmv'])}元、增量率{r2(TM['inc_rate'])}。
京东：订单GMV{m(JD['order_gmv'])}元、净GMV{m(JD['net'])}元、贡献利润{m(JD['profit'])}元、贡献利润率{r2(JD['profit_rate'])}、GMV占比{r2(JD['order_gmv']/G['order_gmv'])}、利润占比{r2(JD['profit']/G['profit'])}，判定优质渠道；增量GMV{m(JD['inc_gmv'])}元、增量率{r2(JD['inc_rate'])}。
抖音：订单GMV{m(DY['order_gmv'])}元、净GMV{m(DY['net'])}元、贡献利润{m(DY['profit'])}元、贡献利润率{r2(DY['profit_rate'])}、GMV占比{r2(DY['order_gmv']/G['order_gmv'])}、利润占比{r2(DY['profit']/G['profit'])}，判定低效渠道；增量GMV{m(DY['inc_gmv'])}元、增量率{r2(DY['inc_rate'])}。
渠道错配核心发现：抖音GMV占比{r2(DY['order_gmv']/G['order_gmv'])}但贡献利润率仅{r2(DY['profit_rate'])}（天猫{r2(TM['profit_rate'])}、京东{r2(JD['profit_rate'])}），利润占比仅{r2(DY['profit']/G['profit'])}，达人佣金与广告消耗占比显著高于其他渠道。

四、SKU表现与错配识别
高GMV低贡献SKU（GMV排名前10且贡献利润率<6%）：SK-21{sk21['name']}订单GMV{m(sk21['order_gmv'])}元、贡献利润率{r2(sk21['profit_rate'])}；SK-01{sk01['name']}订单GMV{m(sk01['order_gmv'])}元、贡献利润率{r2(sk01['profit_rate'])}。
亏损款SKU：SK-25{sk25['name']}贡献利润{m(sk25['profit'])}元、利润率{r2(sk25['profit_rate'])}；SK-15{sk15['name']}贡献利润{m(sk15['profit'])}元、利润率{r2(sk15['profit_rate'])}。
渠道错配单元{len(FLAGGED)}个：亏损单元{len(loss_cells)}个全部位于抖音（{'、'.join(c['key'] for c in loss_cells)}）；低效单元{len(low_cells)}个中{sum(1 for c in low_cells if c['plat']=='DY')}个位于抖音。错配类型分为亏损错配、显著低效、低效单元三级，逐条给出处置建议。
增量GMV为负单元{len(neg_inc)}个：{'、'.join(c['key']+'('+r2(c['inc_rate'])+')' for c in neg_inc)}，大促未带来正向增量，需复核活动机制与库存匹配。

五、成本结构
券补贴合计{m(G['coupon'])}元（占订单GMV{r2(G['coupon']/G['order_gmv'])}），其中平台券/店铺券/平台补贴分列；营销成本合计{m(G['ad']+G['cm'])}元（广告{m(G['ad'])}、达人佣金{m(G['cm'])}，占订单GMV{r2((G['ad']+G['cm'])/G['order_gmv'])}）；履约成本仓配{m(G['ff'])}元（占订单GMV{r2(G['ff']/G['order_gmv'])}）。抖音渠道营销成本占比显著高于天猫/京东，是其低贡献的主因。

六、复盘建议
1. 抖音渠道：{len(FLAGGED)}个错配单元中{sum(1 for c in FLAGGED if c['plat']=='DY')}个位于抖音，建议立即核查达人佣金档位与千川/随心推广告结构，对亏损单元（{'、'.join(c['key'] for c in loss_cells)}）48小时内提交止损方案，收紧券深度或下调投放。
2. 高GMV低贡献SKU：SK-21、SK-01 GMV体量大但利润率过薄，建议重构其抖音端投放组合或调整券后毛利空间。
3. 亏损款SKU：SK-25、SK-15三平台整体亏损，建议评估是否继续参与大促或重构成本结构。
4. 负增量单元{len(neg_inc)}个：复核活动定价、库存匹配与流量承接，下周期观察。
5. 天猫/京东渠道表现优质，建议下周期向两渠道倾斜资源、对抖音设置更严格的投放ROI门槛。

数据勾稽：90个SKU×平台单元格、30个SKU汇总、3个平台汇总、{len(ORDERS)}条订单流水全部闭合，分项合计与总计差异=0。"""

RUBRICS = [
 ["经营口径与净GMV核算完整正确",
  "须界定活动期2026-11-01至11-15共15天、基线期活动前28天（2026-10-04至10-31）；净GMV=订单GMV−退款退货，订单GMV合计"+m(G['order_gmv'])+"元、退款退货"+m(G['refund'])+"元、净GMV"+m(G['net'])+"元；商品成本=净GMV×SKU成本率，成本率取自附件04",
  "大促复盘的分母与分子口径是全部指标的基础，退款冲减、券补贴不重复扣减、基线天数折算是三个最易错的口径点",
  "附件01口径规则、附件02经营输入明细、附件04SKU成本率、交付物复盘说明快照/平台经营核算",
  "订单GMV/退款/净GMV容差±0.01元；活动天数15、基线天数28容差0；成本率按SKU逐一对应",
  "允许调整列顺序与说明措辞，但净GMV公式、基线折算方式与成本率来源必须可追溯",
  "把平台补贴当收入加回、退款未冲减、基线按15天而非28天折算——经营口径建立失败"],
 ["贡献利润与ROI测算正确",
  "贡献利润=净GMV−商品成本−平台券−店铺券−平台补贴−广告消耗−达人佣金−仓配成本；贡献利润合计"+m(G['profit'])+"元、综合贡献利润率"+r2(G['profit_rate'])+"；广告ROI"+f"{float(G['ad_roi']):.2f}"+"、投放ROI"+f"{float(G['inv_roi']):.2f}"+"口径正确",
  "贡献利润是本题核心产出指标，漏扣任一成本项或分母错用订单GMV都会导致利润率失真",
  "附件01口径公式、附件02成本字段、交付物平台经营核算/复盘结论总览",
  "贡献利润容差±0.01元；利润率/ROI容差±0.000001（6位小数）",
  "允许用净GMV或订单GMV作ROI分子时须在口径中明示，但贡献利润公式必须与附件01一致",
  "漏扣达人佣金或仓配成本、贡献利润率分母误用订单GMV——贡献利润测算失败"],
 ["分渠道经营拆解正确",
  "天猫订单GMV"+m(TM['order_gmv'])+"元/利润"+m(TM['profit'])+"元/利润率"+r2(TM['profit_rate'])+"判优质渠道；京东"+m(JD['order_gmv'])+"元/"+m(JD['profit'])+"元/"+r2(JD['profit_rate'])+"判优质渠道；抖音"+m(DY['order_gmv'])+"元/"+m(DY['profit'])+"元/"+r2(DY['profit_rate'])+"判低效渠道；GMV占比与利润占比之和=100%",
  "渠道拆解是发现渠道错配的唯一途径，抖音高GMV低利润正是本题核心发现",
  "附件02平台字段、交付物渠道经营拆解/复盘结论总览",
  "三渠道金额容差±0.01元；占比容差±0.000001；渠道判定档位必须与阈值一致",
  "允许调整渠道列顺序，但三平台齐全、占比勾稽与判定档位不可缺",
  "只给总数不给分渠道拆解、或抖音错配结论缺失——分渠道拆解失败"],
 ["增量GMV与基线对比正确",
  "基线折算GMV=活动前28天基线GMV÷28×15逐单元格计算；增量GMV合计"+m(G['inc_gmv'])+"元、增量率"+r2(G['inc_rate'])+"；识别出"+str(len(neg_inc))+"个增量GMV为负的单元格（"+"、".join(c['key'] for c in neg_inc)+"）",
  "增量GMV衡量大促真实增量，基线折算天数错误或只算总增量不拆单元格都会掩盖负增量问题",
  "附件02基线字段、交付物平台经营核算增量列/渠道错配与建议",
  "增量GMV容差±0.01元；增量率容差±0.000001；负增量单元格数量与清单须完整",
  "允许增量率按订单GMV或基线折算GMV作分母时须明示口径，但基线折算=28天÷28×15不可变",
  "基线按15天折算、漏算负增量单元格——增量GMV与基线对比失败"],
 ["成本结构与SKU表现分析完整",
  "拆解券补贴（平台券+店铺券+平台补贴="+m(G['coupon'])+"元）、营销成本（广告"+m(G['ad'])+"+佣金"+m(G['cm'])+"="+m(G['ad']+G['cm'])+"元）、履约成本（仓配"+m(G['ff'])+"元）占订单GMV比重；30个SKU逐项给出GMV、净GMV、贡献利润、利润率、ROI、增量与评级",
  "成本结构拆解揭示费用投向，SKU逐项表现是定位问题单品的基础",
  "附件02成本字段、附件04成本率、交付物SKU经营分析/复盘结论总览",
  "30个SKU齐全；金额容差±0.01元；成本结构三项合计=订单GMV相关成本合计",
  "允许调整成本结构展示形式（占比/金额/趋势），但三类成本必须分项且合计勾稽",
  "只给总成本不给结构拆解、SKU缺档或评级缺失——成本结构与SKU表现分析失败"],
 ["高GMV低贡献SKU与渠道错配识别准确",
  "识别高GMV低贡献SKU：SK-21（GMV"+m(sk21['order_gmv'])+"元、利润率"+r2(sk21['profit_rate'])+"）、SK-01（GMV"+m(sk01['order_gmv'])+"元、利润率"+r2(sk01['profit_rate'])+"）；亏损款SKU：SK-25（利润"+m(sk25['profit'])+"元）、SK-15（利润"+m(sk15['profit'])+"元）；渠道错配单元"+str(len(FLAGGED))+"个（亏损"+str(len(loss_cells))+"+低效"+str(len(low_cells))+"）并逐条分类",
  "高GMV低贡献与渠道错配是本题命题核心，漏识别或误判档位即未完成复盘使命",
  "附件05判定矩阵、交付物SKU经营分析评级列/渠道错配与建议清单",
  "错配单元数量"+str(len(FLAGGED))+"个容差0；SKU名单与档位须完全一致；亏损单元"+str(len(loss_cells))+"个全部在抖音",
  "允许错配类型命名不同（如亏损/低效/显著低效），但判定依据（利润<0或利润率<4%）必须一致",
  "漏掉SK-21/SK-01高GMV低贡献、漏掉抖音亏损单元、或把低效单元误判为优质——错配识别失败"],
 ["数据勾稽与闭合正确",
  "90个SKU×平台单元格、30个SKU、3个平台、"+str(len(ORDERS))+"条订单流水全部闭合；SKU汇总=单元格合计、平台汇总=单元格合计；单元格判定分布合计=90（优质"+str(CNT_CELL['优质单元'])+"+良好"+str(CNT_CELL['良好单元'])+"+低效"+str(CNT_CELL['低效单元'])+"+亏损"+str(CNT_CELL['亏损单元'])+"）、SKU评级分布合计=30、渠道判定合计=3，所有勾稽差=0",
  "勾稽闭合是报告可信度的底线，任何一层汇总对不上总数都说明存在计算错误",
  "附件03订单流水、交付物统计与核验表/各汇总表",
  "勾稽差容差±0.01元（金额）或0（计数）；判定分布合计容差0",
  "允许增设辅助勾稽行，但既有勾稽关系不得缺失",
  "SKU汇总≠单元格合计、判定分布合计≠90、订单流水与单元格GMV对不上——数据勾稽失败"],
 ["金额与比率精度正确",
  "金额统一Decimal+ROUND_HALF_UP保留2位小数；比率（贡献利润率/增量率/占比）保留6位小数；ROI保留2位小数；金额与比率单位不得混用",
  "精度不一致会导致同一指标在不同表间出现尾差，影响审计与复算",
  "附件01口径规则、交付物全表",
  "金额容差±0.01元；比率容差±0.000001；比率显示为百分比或小数须与口径一致",
  "允许比率以百分比或小数展示，但同一指标全表口径统一",
  "金额留多位小数、比率不足6位、或把比率当金额加总——精度失败"],
 ["交付物完整性与可追溯",
  "交付物《双11全平台大促经营复盘报告.xlsx》含复盘结论总览/平台经营核算/渠道经营拆解/SKU经营分析/渠道错配与建议/复盘说明/统计与核验7张工作表；复盘说明为公式唯一数据源快照；关键计算为真实公式且含缓存值；5份附件不含结果数字",
  "可追溯的公式链与快照底稿是报告可审计的前提，硬编码数字无法复核",
  "附件01-05、交付物全部工作表",
  "工作表数量与命名可调整但功能等价；快照底稿必须存在；公式单元格可复算",
  "允许调整表结构与列顺序，但快照底稿、公式链与统计核验三要素不可缺",
  "交付物全为硬编码无公式、缺快照底稿、或附件直接给出结果数字——交付物完整性失败"],
 ["双11经营洞察与落地建议（加分项）",
  "在正确识别抖音渠道错配（GMV占比"+r2(DY['order_gmv']/G['order_gmv'])+"但利润率仅"+r2(DY['profit_rate'])+"）基础上，给出有数据支撑的根因分析（达人佣金+广告占比高）与分层处置建议：亏损单元止损、高GMV低贡献SKU重构投放、亏损款SKU评估去留、负增量单元复核、资源向天猫/京东倾斜",
  "复盘的价值在于把数据翻译成可执行的经营动作，只有数字没有建议等于没复盘",
  "交付物复盘结论总览结论区/渠道错配与建议处置建议列",
  "建议须与判定结果对应（亏损单元给止损、低效给优化），不得与结论矛盾",
  "允许建议形式灵活（分渠道/分SKU/分单元），但须覆盖错配单元与负增量单元",
  "给出无数据支撑的泛泛建议（如'加强运营'），或建议与判定结果脱节——加分项不成立"],
]

spec = {
 "tid": TID, "s2": "平台活动运营工作流", "s3": "评估活动经营结果", "industry": "零售电商",
 "meta_hit": True,
 "skill_desc": "平台活动运营工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖电商平台大促活动的报名资格筛选、资源排期、折扣管理、库存匹配与经营复盘的全生命周期管理，交付「可审计的平台活动报名名单与经营结论」。",
 "roles": "平台活动运营专员、海外运营专员、大促运营经理、渠道运营、活动数据分析师、增长分析师",
 "ability_options": "活动经营结果评估 ||| 净GMV与退款口径核算 ||| 贡献利润与ROI测算 ||| 分渠道经营拆解 ||| 增量GMV与基线对比 ||| 成本结构与SKU表现分析",
 "ability_pick": [0, 1, 2, 3, 4, 5],
 "qualification": "8年电商平台活动运营与经营分析经验，主导过天猫/京东/抖音多平台大促从活动上线到经营复盘的闭环；熟悉净GMV与退款口径核算、贡献利润与ROI测算、分渠道经营拆解、增量GMV基线对比、成本结构与SKU表现分析；能够把平台订单、退款、券补贴、投放与履约数据转化为可审计、可复算的大促经营复盘报告。",
 "prompt": P,
 "attach_list": "附件01_双11复盘任务书与口径规则.xlsx；附件02_SKU平台经营输入明细.xlsx；附件03_订单流水明细.xlsx；附件04_SKU主数据与成本率.xlsx；附件05_判定规则与阈值矩阵.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为双11全平台大促经营复盘不是单表对比。附件01固化活动期/基线期边界、净GMV与贡献利润口径、三级判定阈值与统计闭合口径；附件02提供90行SKU×平台经营输入（订单GMV、退款、券补贴、广告、佣金、仓配、28天基线）支撑单元格核算；附件03提供270条订单流水支撑订单GMV与退款的逐单元格勾稽；附件04提供30个SKU的商品成本率与基线日均GMV支撑成本核算；附件05提供单元格/SKU/渠道三级判定矩阵与渠道错配规则。缺任一附件，净GMV、贡献利润、增量GMV、SKU评级或渠道错配均不能唯一复算。",
 "steps": STEPS,
 "golden": GOLDEN,
 "deliverable": "双11全平台大促经营复盘报告.xlsx（deliverables/，7个工作表：复盘结论总览/平台经营核算/渠道经营拆解/SKU经营分析/渠道错配与建议/复盘说明/统计与核验，真实公式含OOXML缓存）",
 "long_attach2": "交付物含7张工作表：复盘结论总览给出口径参数、指标汇总与核心结论；平台经营核算保留90行SKU×平台单元格的全部指标与判定；渠道经营拆解保留3平台同口径指标与占比；SKU经营分析保留30个SKU按GMV降序的指标与评级；渠道错配与建议保留16个亏损/低效单元清单与逐条处置建议；复盘说明保存90行输入快照、30行SKU主数据与270条订单流水快照供公式唯一引用；统计与核验说明闭合90单元格、30SKU、3平台、270订单与金额勾稽。该底稿是大促复盘会、渠道资源调整与下周期活动优化的执行依据，压缩会丢失证据链。",
 "rubrics": RUBRICS,
 "online": False, "difficulty": "high", "position": "平台活动运营专员",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)
print("spec.json written, rubrics=", len(RUBRICS))
