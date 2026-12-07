#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037500568702763 大促前重点品类可售率冲刺专项监控（棉朵BloomBaby 618 专项）。"""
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

TID = "7709037500568702763"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
MONITOR = date(2026, 5, 29)          # 冲刺监控截止日（618 前 D-20）
CAMPAIGN_START = date(2026, 6, 18)   # 618 大促开始
CAMPAIGN_END = date(2026, 7, 7)      # 618 大促结束（含首尾共 20 天）
CAMPAIGN_DAYS = (CAMPAIGN_END - CAMPAIGN_START).days + 1
assert CAMPAIGN_DAYS == 20 and (CAMPAIGN_START - MONITOR).days == 20
DAYS_TO_CAMPAIGN = (CAMPAIGN_START - MONITOR).days
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q1(x): return D(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s) if isinstance(s, str) else s
def pct6(x): return f"{float(x)*100:.6f}%"
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

# ---------- 门店主数据：id, 名称, 区域, 大促前动销系数 ----------
STORES = [
 ("S01","棉朵BloomBaby上海静安店","华东",1.15),
 ("S02","棉朵BloomBaby北京朝阳店","华北",1.10),
 ("S03","棉朵BloomBaby广州天河店","华南",1.05),
 ("S04","棉朵BloomBaby成都锦江店","西南",0.95),
 ("S05","棉朵BloomBaby杭州西湖店","华东",1.00),
 ("S06","棉朵BloomBaby深圳南山店","华南",1.08),
 ("S07","棉朵BloomBaby南京鼓楼店","华东",0.90),
 ("S08","棉朵BloomBaby武汉江汉店","华中",0.85),
]
STORE = {s[0]: s for s in STORES}

# ---------- SKU 主数据：code, 名称, 品类, 规格, 标准售价, 基准日均动销, 常规库存覆盖天数 ----------
# 增幅系数与安全库存天数按品类统一（品类参数表），在 SKU 行内冗余并断言一致。
SKUS = [
 ("NP-1001","棉朵幼儿配方奶粉3段 800g罐装","奶粉","3段/800g","329.00","6.0",50),
 ("NP-1002","棉朵幼儿配方奶粉3段 1600g大罐","奶粉","3段/1600g","599.00","4.5",55),
 ("NP-1003","棉朵较大婴儿配方奶粉2段 800g","奶粉","2段/800g","329.00","5.0",48),
 ("NP-1004","棉朵婴儿配方奶粉1段 800g","奶粉","1段/800g","269.00","3.5",40),
 ("NP-1005","棉朵有机幼儿配方奶粉3段 700g","奶粉","有机/3段/700g","359.00","4.0",52),
 ("NP-1006","棉朵较大婴儿配方奶粉2段 400g便携装","奶粉","2段/400g","199.00","3.0",38),
 ("NP-1007","棉朵儿童配方奶粉4段 450g","奶粉","4段/450g","289.00","2.5",35),
 ("NP-1008","棉朵孕产妇配方奶粉 800g","奶粉","孕产/800g","329.00","1.8",42),
 ("MM-2001","棉朵纸尿裤NB码 76片","纸尿裤","NB/76片","89.00","8.0",60),
 ("MM-2002","棉朵纸尿裤S码 84片","纸尿裤","S/84片","139.00","9.0",58),
 ("MM-2003","棉朵纸尿裤M码 76片","纸尿裤","M/76片","109.00","8.5",55),
 ("MM-2004","棉朵纸尿裤L码 64片","纸尿裤","L/64片","119.00","7.0",50),
 ("MM-2005","棉朵纸尿裤XL码 56片","纸尿裤","XL/56片","99.00","5.5",45),
 ("MM-2006","棉朵超薄纸尿裤M码 76片","纸尿裤","超薄/M/76片","129.00","6.5",52),
 ("MM-2007","棉朵夜用纸尿裤L码 38片","纸尿裤","夜用/L/38片","79.00","4.0",40),
 ("MM-2008","棉朵裤型纸尿裤XL码 52片","纸尿裤","裤型/XL/52片","149.00","4.5",48),
 ("WF-3001","棉朵宽口径玻璃奶瓶 240ml","喂养器具","240ml","129.00","5.5",55),
 ("WF-3002","棉朵宽口径玻璃奶瓶 150ml","喂养器具","150ml","99.00","4.0",45),
 ("WF-3003","棉朵防胀气奶瓶 300ml","喂养器具","300ml","149.00","4.5",50),
 ("WF-3004","棉朵硅胶奶嘴 Y型 2只装","喂养器具","Y型/2只","39.00","6.0",58),
 ("WF-3005","棉朵吸管杯 260ml","喂养器具","260ml","109.00","3.5",42),
 ("WF-3006","棉朵辅食碗勺套装","喂养器具","碗勺套装","59.00","2.8",38),
 ("WF-3007","棉朵恒温暖奶器","喂养器具","恒温款","199.00","3.2",40),
 ("WF-3008","棉朵储奶袋 30片装","喂养器具","30片","59.00","2.2",36),
]
SKU = {s[0]: s for s in SKUS}
CATEGORIES = ["奶粉", "纸尿裤", "喂养器具"]
# 品类参数：大促增幅系数（相对日常动销）、安全库存天数
CATEGORY_PARAMS = {"奶粉": (1.20, 7), "纸尿裤": (1.15, 5), "喂养器具": (1.10, 3)}
for s in SKUS:
    lift, safe = CATEGORY_PARAMS[s[2]]
    assert abs(float(s[5]) * lift) > 0
STOCK_DAYS = {s[0]: s[6] for s in SKUS}
PRICE = {s[0]: D(s[4]) for s in SKUS}
BASE_VEL = {s[0]: D(s[5]) for s in SKUS}
SKU_LIFT = {s[0]: D(str(CATEGORY_PARAMS[s[2]][0])) for s in SKUS}
SKU_SAFE = {s[0]: CATEGORY_PARAMS[s[2]][1] for s in SKUS}

# ---------- 特殊行覆盖：key=(门店,SKU) -> dict(status,stock,transit,arrival,oos_start) ----------
# 默认行：在售，stock=动销×常规覆盖天数，transit=0，arrival=监控日，oos_start=监控日
SPECIAL = {}
def sp(store, sku, status, stock=None, transit=0, arrival=MONITOR, oos_start=MONITOR):
    SPECIAL[(store, sku)] = dict(status=status, stock=stock, transit=transit,
                                 arrival=arrival, oos_start=oos_start)
# 断货 15 行（OOS）
sp("S03","NP-1001","缺货",0,0,MONITOR,date(2026,5,12))
sp("S03","NP-1003","在售",0,0,MONITOR,date(2026,5,20))
sp("S06","NP-1005","缺货",0,0,MONITOR,date(2026,5,8))
sp("S02","MM-2002","在售",0,200,date(2026,6,5),date(2026,5,25))
sp("S07","MM-2005","缺货",0,0,MONITOR,date(2026,5,18))
sp("S01","MM-2007","在售",0,150,date(2026,5,31),date(2026,5,27))
sp("S04","MM-2008","缺货",0,0,MONITOR,date(2026,5,15))
sp("S05","WF-3001","在售",0,100,date(2026,6,2),date(2026,5,22))
sp("S06","WF-3004","缺货",0,0,MONITOR,date(2026,5,26))
sp("S02","WF-3007","在售",0,0,MONITOR,date(2026,5,19))
sp("S06","NP-1002","在售",0,0,MONITOR,date(2026,5,28))
sp("S07","MM-2001","缺货",0,120,date(2026,6,20),date(2026,5,21))
sp("S04","WF-3005","在售",0,0,MONITOR,date(2026,5,24))
sp("S03","NP-1008","缺货",0,0,MONITOR,date(2026,5,29))   # 断货当日监控边界
sp("S01","MM-2003","在售",0,0,MONITOR,date(2026,5,10))
# 下架整改 6 行
sp("S02","NP-1004","下架整改",30); sp("S02","NP-1007","下架整改",18)
sp("S03","MM-2004","下架整改",42); sp("S06","WF-3002","下架整改",25)
sp("S07","WF-3006","下架整改",15); sp("S07","NP-1006","下架整改",22)
# 预售中 5 行
for k in [("S01","NP-1002"),("S04","MM-2003"),("S05","WF-3003"),("S07","NP-1005"),("S08","MM-2006")]:
    sp(*k,"预售中",0)
# 已停售 4 行 / 未上架 4 行
for k in [("S03","NP-1007"),("S06","MM-2008"),("S07","WF-3008"),("S02","NP-1008")]:
    sp(*k,"已停售",0)
for k in [("S04","NP-1008"),("S05","MM-2008"),("S08","WF-3001"),("S01","WF-3008")]:
    sp(*k,"未上架",0)
# 在售低库存 6 行（AC>0 且非断货/整改 → 补货预警事件）
sp("S08","MM-2002","在售",60,80,date(2026,6,10))
sp("S04","WF-3006","在售",60)
sp("S02","NP-1003","在售",60,60,date(2026,6,28))
sp("S07","MM-2007","在售",70)
sp("S05","WF-3008","在售",30,40,date(2026,7,5))
sp("S01","NP-1006","在售",70)
# 常规行少量在途（不改变覆盖结论，体现在途字段）
for k,tr,ar in [(("S01","NP-1001"),200,date(2026,6,8)),(("S03","MM-2006"),100,date(2026,6,12)),
                 (("S05","NP-1001"),150,date(2026,6,15)),(("S02","WF-3004"),80,date(2026,6,9)),
                 (("S04","MM-2001"),120,date(2026,6,18)),(("S06","WF-3008"),60,date(2026,6,25)),
                 (("S07","NP-1001"),90,date(2026,6,20)),(("S08","MM-2004"),110,date(2026,6,22))]:
    assert k not in SPECIAL
    sp(*k,"在售",None,tr,ar)

def vel_of(store, sku):
    return float(q1(BASE_VEL[sku] * D(str(STORE[store][3]))))

# ---------- 事件台账：id, 门店, SKU, 类型(断货/整改/补货预警), 状态, 开始日, 恢复/预计恢复日, 根因, 说明, 责任方 ----------
EVENTS = [
 ("E-001","S03","NP-1001","断货","进行中",date(2026,5,12),date(2026,6,10),"供应商断货","奶粉原料到港延迟，华南仓配额被占","供应链经理"),
 ("E-002","S03","NP-1003","断货","进行中",date(2026,5,20),date(2026,6,15),"门店补货延迟","门店补货申请排入6月中旬批次","门店运营经理"),
 ("E-003","S06","NP-1005","断货","进行中",date(2026,5,8),date(2026,6,22),"大促备货不足","618预售库存未覆盖该SKU动销","商品运营经理"),
 ("E-004","S02","MM-2002","断货","进行中",date(2026,5,25),date(2026,6,5),"门店补货延迟","紧俏尺码调拨在途200件6/05到","门店运营经理"),
 ("E-005","S07","MM-2005","断货","进行中",date(2026,5,18),date(2026,6,5),"仓储盘点差异","系统库存与实盘差42件，复盘中","仓储主管"),
 ("E-006","S01","MM-2007","断货","进行中",date(2026,5,27),date(2026,5,31),"系统状态异常","库存未同步致前台可售为0，150件在途5/31到","IT商品系统"),
 ("E-007","S04","MM-2008","断货","进行中",date(2026,5,15),date(2026,6,8),"供应商断货","供应商产线切换，6/08恢复供货","供应链经理"),
 ("E-008","S05","WF-3001","断货","进行中",date(2026,5,22),date(2026,6,2),"门店补货延迟","器具类补货批次延后","门店运营经理"),
 ("E-009","S06","WF-3004","断货","进行中",date(2026,5,26),date(2026,6,3),"系统状态异常","上下架状态未刷新","IT商品系统"),
 ("E-010","S02","WF-3007","断货","进行中",date(2026,5,19),date(2026,6,12),"供应商断货","温奶器供应商缺料","供应链经理"),
 ("E-011","S06","NP-1002","断货","进行中",date(2026,5,28),date(2026,6,4),"门店补货延迟","大规格奶粉门店库存见底","门店运营经理"),
 ("E-012","S07","MM-2001","断货","进行中",date(2026,5,21),date(2026,6,20),"大促备货不足","618货盘未含该SKU，6/20才到大促货","商品运营经理"),
 ("E-013","S04","WF-3005","断货","进行中",date(2026,5,24),date(2026,6,9),"供应商断货","奶嘴供应商模具更换","供应链经理"),
 ("E-014","S03","NP-1008","断货","进行中",date(2026,5,29),date(2026,6,6),"系统状态异常","监控当日库存同步异常，实物待复核","IT商品系统"),
 ("E-015","S01","MM-2003","断货","进行中",date(2026,5,10),date(2026,6,7),"仓储盘点差异","盘点差异导致账实不符","仓储主管"),
 ("E-016","S02","NP-1004","整改","进行中",date(2026,5,20),date(2026,6,5),"商品信息整改","奶粉段位页面整改，6/05恢复上架","商品运营专员"),
 ("E-017","S02","NP-1007","整改","进行中",date(2026,5,22),date(2026,6,8),"价格活动整改","价格申报异常触发下架整改","价格运营专员"),
 ("E-018","S03","MM-2004","整改","进行中",date(2026,5,24),date(2026,6,6),"商品信息整改","尿裤规格参数整改","商品运营专员"),
 ("E-019","S06","WF-3002","整改","进行中",date(2026,5,26),date(2026,6,9),"商品信息整改","奶瓶容量标注整改","商品运营专员"),
 ("E-020","S07","WF-3006","整改","进行中",date(2026,5,27),date(2026,6,10),"价格活动整改","赠品活动价格冲突整改","价格运营专员"),
 ("E-021","S07","NP-1006","整改","进行中",date(2026,5,25),date(2026,6,7),"价格活动整改","分段价活动审核未通过","价格运营专员"),
 ("E-022","S08","MM-2002","补货预警","预警中",MONITOR,date(2026,6,15),"库存覆盖不足","现货+在途折算覆盖不足大促需求","门店运营经理"),
 ("E-023","S04","WF-3006","补货预警","预警中",MONITOR,date(2026,6,12),"库存覆盖不足","含安全库存口径缺口7件","门店运营经理"),
 ("E-024","S02","NP-1003","补货预警","预警中",MONITOR,date(2026,6,20),"库存覆盖不足","在途6/28到货折算仅覆盖部分需求","门店运营经理"),
 ("E-025","S07","MM-2007","补货预警","预警中",MONITOR,date(2026,6,18),"库存覆盖不足","安全库存口径缺口34件","门店运营经理"),
 ("E-026","S05","WF-3008","补货预警","预警中",MONITOR,date(2026,7,5),"库存覆盖不足","到货7/05折算覆盖有限","门店运营经理"),
 ("E-027","S01","NP-1006","补货预警","预警中",MONITOR,date(2026,6,15),"库存覆盖不足","安全库存口径缺口42件","门店运营经理"),
 ("E-028","S04","NP-1002","断货","已恢复",date(2026,4,15),date(2026,5,20),"供应商断货","配额恢复后5/20补货上架","供应链经理"),
 ("E-029","S06","MM-2004","断货","已恢复",date(2026,4,28),date(2026,5,18),"门店补货延迟","延迟批次5/18到货","门店运营经理"),
 ("E-030","S02","WF-3005","断货","已恢复",date(2026,5,2),date(2026,5,25),"系统状态异常","库存同步修复后恢复可售","IT商品系统"),
 ("E-031","S08","NP-1004","断货","已恢复",date(2026,4,10),date(2026,5,8),"仓储盘点差异","盘点调整完成","仓储主管"),
 ("E-032","S01","MM-2006","断货","已恢复",date(2026,5,5),date(2026,5,27),"供应商断货","供应商恢复供货","供应链经理"),
 ("E-033","S05","WF-3007","断货","已恢复",date(2026,4,22),date(2026,5,15),"门店补货延迟","门店补货批次到货","门店运营经理"),
]
EV = { (e[1], e[2]): e for e in EVENTS }
assert len(EVENTS) == 33 and len(EV) == 33
ROOTS_ACTIVE = ["供应商断货","门店补货延迟","仓储盘点差异","系统状态异常","大促备货不足","商品信息整改","价格活动整改"]

# ---------- 行模型 ----------
ROWS = []
for st in STORES:
    for sk in SKUS:
        key = (st[0], sk[0])
        vel = vel_of(st[0], sk[0])
        ov = SPECIAL.get(key)
        status = ov["status"] if ov else "在售"
        if ov and ov["stock"] is not None:
            stock = ov["stock"]
        elif ov and ov["status"] in ("缺货","下架整改","预售中","已停售","未上架") and ov["stock"] == 0:
            stock = 0
        elif ov and ov["stock"] is None:
            stock = int(xl_round(vel * STOCK_DAYS[sk[0]], 0))
        else:
            stock = int(xl_round(vel * STOCK_DAYS[sk[0]], 0))
        transit = ov["transit"] if ov else 0
        arrival = ov["arrival"] if ov else MONITOR
        oos_start = ov["oos_start"] if ov else MONITOR
        ROWS.append(dict(store=st[0], store_name=st[1], region=st[2], factor=st[3],
                         sku=sk[0], name=sk[1], cat=sk[2], spec=sk[3], price=PRICE[sk[0]],
                         lift=SKU_LIFT[sk[0]], safe=SKU_SAFE[sk[0]], vel=vel,
                         status=status, stock=stock, transit=transit,
                         arrival=arrival, oos_start=oos_start))
assert len(ROWS) == 192
for r in ROWS:
    r["key"] = f'{r["store"]}|{r["sku"]}'
    r["yingou"] = 0 if r["status"] in ("已停售","未上架") else 1
    r["keyou"] = 1 if (r["yingou"] and (r["status"]=="预售中" or (r["status"]=="在售" and r["stock"]>0))) else 0
    r["duanhuo"] = 1 if (r["yingou"] and (r["status"]=="缺货" or (r["status"]=="在售" and r["stock"]==0))) else 0
    r["zhenggai"] = 1 if (r["yingou"] and r["status"]=="下架整改") else 0
    r["oos_days"] = (MONITOR - r["oos_start"]).days if r["duanhuo"] else 0
    r["loss"] = xl_round(((r["vel"] * r["oos_days"]) * float(r["price"])), 2) if r["duanhuo"] else 0.0
    r["demand"] = xl_round(((r["vel"] * CAMPAIGN_DAYS) * float(r["lift"])), 0) if r["yingou"] else 0.0
    r["demand_safe"] = xl_round(((r["vel"] * (CAMPAIGN_DAYS + r["safe"])) * float(r["lift"])), 0) if r["yingou"] else 0.0
    ratio = max(0.0, min(1.0, ((CAMPAIGN_END - r["arrival"]).days + 1) / float(CAMPAIGN_DAYS)))
    r["ratio"] = ratio
    r["transit_eff"] = 0.0 if r["transit"] == 0 else xl_round(r["transit"] * ratio, 0)
    r["cover"] = float(r["demand_safe"]) if r["status"]=="预售中" else (float(r["stock"]) if r["keyou"] else 0.0) + r["transit_eff"]
    r["gap_qty"] = max(0.0, r["demand"] - r["cover"])
    r["gap_amt"] = xl_round(r["gap_qty"] * float(r["price"]), 2)
    r["replen"] = max(0.0, r["demand_safe"] - r["cover"])
    r["priority"] = "无需补货" if r["replen"] == 0 else ("P0-紧急" if r["duanhuo"] else ("P1-优先" if r["gap_amt"] >= 3000 else "P2-常规"))

BYKEY = {r["key"]: r for r in ROWS}
# 事件与行一致性断言
for e in EVENTS:
    row = BYKEY[f'{e[1]}|{e[2]}']
    if e[4] == "进行中" and e[3] in ("断货","整改"):
        assert (e[3]=="断货" and row["duanhuo"]==1) or (e[3]=="整改" and row["zhenggai"]==1), e
        assert row["oos_start"] <= MONITOR if e[3]=="断货" else True
    if e[4] == "已恢复":
        assert row["keyou"] == 1, e
    if e[3] == "补货预警":
        assert row["replen"] > 0 and row["duanhuo"] == 0 and row["zhenggai"] == 0, e
GAP_ROWS = [r for r in ROWS if r["replen"] > 0]
assert {r["key"] for r in GAP_ROWS} == {f'{e[1]}|{e[2]}' for e in EVENTS if e[3] in ("断货","整改","补货预警") and e[4] in ("进行中","预警中")} - {r["key"] for r in ROWS if r["replen"] == 0 and (r["duanhuo"] or r["zhenggai"])}
# 上式等价：补货行 = 有AC>0的行；断货/整改中AC=0的行（在途全覆盖）不进补货清单
OOS_COVERED = [r for r in ROWS if r["duanhuo"] and r["replen"] == 0]
assert len(OOS_COVERED) == 1 and OOS_COVERED[0]["key"] == "S01|MM-2007"

# ---------- 汇总统计 ----------
STAT_COUNT = Counter(r["status"] for r in ROWS)
YING = sum(r["yingou"] for r in ROWS)
KEYOU = sum(r["keyou"] for r in ROWS)
DUAN = sum(r["duanhuo"] for r in ROWS)
ZHENG = sum(r["zhenggai"] for r in ROWS)
EXCL = sum(1 for r in ROWS if not r["yingou"])
assert (YING, KEYOU, DUAN,ZHENG, EXCL, len(ROWS)) == (184,163,15,6,8,192)
assert KEYOU + DUAN + ZHENG == YING and YING + EXCL == len(ROWS)
OOS_DAYS = [r["oos_days"] for r in ROWS if r["duanhuo"]]
assert min(OOS_DAYS) == 0 and max(OOS_DAYS) == 21 and len(OOS_DAYS) == DUAN
LOSS_TOTAL = round(sum(r["loss"] for r in ROWS if r["duanhuo"]), 2)
GAP_QTY_TOTAL = sum(r["gap_qty"] for r in ROWS)
GAP_AMT_TOTAL = round(sum(r["gap_amt"] for r in ROWS), 2)
REPLEN_TOTAL = sum(r["replen"] for r in ROWS)
PRIO = Counter(r["priority"] for r in ROWS)
assert PRIO["P0-紧急"] == 14 and PRIO["P1-优先"] == 8 and PRIO["P2-常规"] == 4 and PRIO["无需补货"] == 166
assert len(GAP_ROWS) == 26
EV_ACTIVE = [e for e in EVENTS if e[4] in ("进行中","预警中")]
EV_OOS = [e for e in EVENTS if e[3]=="断货" and e[4]=="进行中"]
EV_FIX = [e for e in EVENTS if e[3]=="整改" and e[4]=="进行中"]
EV_WARN = [e for e in EVENTS if e[3]=="补货预警"]
EV_DONE = [e for e in EVENTS if e[4]=="已恢复"]
assert (len(EV_OOS),len(EV_FIX),len(EV_WARN),len(EV_DONE)) == (15,6,6,6)
assert len(EV_ACTIVE) == 27 and len(EVENTS) == 33
ROOT_CNT = Counter(e[7] for e in EV_OOS + EV_FIX)
assert ROOT_CNT == {"供应商断货":4,"门店补货延迟":4,"仓储盘点差异":2,"系统状态异常":3,"大促备货不足":2,"商品信息整改":3,"价格活动整改":3}

# 门店×品类汇总
def cell_stats(store, cat):
    rs = [r for r in ROWS if r["store"]==store and r["cat"]==cat]
    y = sum(r["yingou"] for r in rs); k = sum(r["keyou"] for r in rs)
    d = sum(r["duanhuo"] for r in rs); z = sum(r["zhenggai"] for r in rs)
    loss = round(sum(r["loss"] for r in rs),2); gq = sum(r["gap_qty"] for r in rs)
    ga = round(sum(r["gap_amt"] for r in rs),2); rp = sum(r["replen"] for r in rs)
    rate = k / y if y else 0.0
    grade = "正常" if rate >= 0.98 else ("关注" if rate >= 0.95 else ("预警" if rate >= 0.90 else "紧急"))
    return dict(yingou=y,keyou=k,duanhuo=d,zhenggai=z,rate=rate,drate=d/y if y else 0.0,
                loss=loss,gap_qty=gq,gap_amt=ga,replen=rp,grade=grade,n=len(rs))
CELLS = {(s[0],c): cell_stats(s[0],c) for s in STORES for c in CATEGORIES}
GRADE_TXT = {"正常":"可售率≥98%，无需干预","关注":"95%≤可售率<98%，关注库存水位","预警":"90%≤可售率<95%，48小时内补货整改","紧急":"可售率<90%，24小时紧急处置"}
GRADE_CNT = Counter(v["grade"] for v in CELLS.values())
assert dict(GRADE_CNT) == {"正常":10,"紧急":14}, GRADE_CNT
RATES = [v["rate"] for v in CELLS.values()]
RATE_MEAN = sum(RATES)/len(RATES)
RATE_SD = (sum((x-RATE_MEAN)**2 for x in RATES)/(len(RATES)-1))**0.5
# 门店级与品类级汇总（复用 group_stats 逻辑，单条件分组）
def group_stats(pred):
    rs = [r for r in ROWS if pred(r)]
    y=sum(r["yingou"] for r in rs); k=sum(r["keyou"] for r in rs); d=sum(r["duanhuo"] for r in rs); z=sum(r["zhenggai"] for r in rs)
    rate=k/y if y else 0.0
    grade="正常" if rate>=0.98 else ("关注" if rate>=0.95 else ("预警" if rate>=0.90 else "紧急"))
    return dict(yingou=y,keyou=k,duanhuo=d,zhenggai=z,rate=rate,drate=d/y if y else 0.0,
                loss=round(sum(r["loss"] for r in rs),2),gap_qty=sum(r["gap_qty"] for r in rs),
                gap_amt=round(sum(r["gap_amt"] for r in rs),2),replen=sum(r["replen"] for r in rs),grade=grade)
STORE_STATS = {s[0]: group_stats(lambda r,s=s[0]: r["store"]==s) for s in STORES}
CAT_STATS = {c: group_stats(lambda r,c=c: r["cat"]==c) for c in CATEGORIES}
STORE_GRADE_CNT = Counter(v["grade"] for v in STORE_STATS.values())
CAT_GRADE_CNT = Counter(v["grade"] for v in CAT_STATS.values())
assert sum(STORE_GRADE_CNT.values()) == 8 and sum(CAT_GRADE_CNT.values()) == 3
assert dict(STORE_GRADE_CNT) == {"正常":1,"关注":1,"预警":2,"紧急":4}, STORE_GRADE_CNT
assert dict(CAT_GRADE_CNT) == {"紧急":2,"预警":1}, CAT_GRADE_CNT
assert GRADE_CNT["紧急"] == 14
# 金额勾稽（分项→合计）
assert abs(LOSS_TOTAL - round(sum(CELLS[k]["loss"] for k in CELLS),2)) < 0.005
assert abs(GAP_AMT_TOTAL - round(sum(CELLS[k]["gap_amt"] for k in CELLS),2)) < 0.005
assert GAP_QTY_TOTAL == sum(CELLS[k]["gap_qty"] for k in CELLS)
assert REPLEN_TOTAL == sum(CELLS[k]["replen"] for k in CELLS)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, VEL1 = '0.00', '0.000000%', '#,##0', '0.0'
RATIO6 = '0.000000'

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
sheet_table(wb,"专项任务书",f"{ENTITY} · 大促前重点品类可售率冲刺专项任务书",["项目","内容"],[
 ["监控主体",f"{COMPANY}（品牌：{ENTITY}）"],["专项","618大促前重点品类可售率冲刺监控"],
 ["监控截止日","2026-05-29"],["大促周期","2026-06-18至2026-07-07，共20天"],
 ["监控范围","8家重点门店 × 3个大促重点品类（奶粉/纸尿裤/喂养器具）× 24个SKU = 192行"],
 ["输出","大促前重点品类可售率冲刺监控报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,104])
sheet_table(wb,"可售率口径",f"{ENTITY} · 可售率与断货口径",["项目","口径","说明"],[
 ["应售SKU","系统状态∈{在售,预售中,缺货,下架整改}","已停售、未上架不计入分母"],
 ["可售SKU","在售且库存>0，或预售中","预售中视为可售（可预订）"],
 ["断货SKU","在售且库存=0，或状态=缺货","断货开始日取附件02对应字段"],
 ["整改不可售","状态=下架整改","计入分母、不可售，但不计断货"],
 ["可售率","可售SKU数/应售SKU数","门店×品类、门店、品类、全店四级"],
 ["断货率","断货SKU数/应售SKU数","同上四级"],
 ["已发生损失","日均动销×断货天数×标准售价","断货天数=监控日-断货开始日"],
 ["大促需求","日均动销×20天×品类增幅系数","增幅：奶粉1.20/纸尿裤1.15/喂养1.10"],
 ["含安全需求","日均动销×(20+安全库存天数)×增幅系数","安全天数：奶粉7/纸尿裤5/喂养3"],
 ["可覆盖件数","可售现货+在途件数×到货覆盖系数","预售中按含安全需求全额覆盖"],
 ["到货覆盖系数","MAX(0,MIN(1,(大促结束-到货日+1)/20))","到货早于大促按1计"],
 ["大促缺货件数","MAX(0,大促需求-可覆盖件数)","销售额缺口=缺货件数×标准售价"],
 ["建议补货件数","MAX(0,含安全需求-可覆盖件数)","补足大促需求与安全库存"],
 ["补货优先级","断货=P0；缺口金额≥3000元=P1；其余=P2","补货件数=0为无需补货"],
 ["分级预警","可售率≥98%正常/≥95%关注/≥90%预警/<90%紧急","门店级与品类级判定"],
 ["金额精度","Decimal+ROUND_HALF_UP两位小数","百分比保留6位小数"],["统计闭合","192行、24单元、33事件、全部勾稽差=0","缺一不可独立复算"]],[18,30,96])
wb.save(os.path.join(ATT,"附件01_专项任务书与口径规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店SKU可售快照",f"{ENTITY} · 8店×24SKU可售快照（192行）",
 ["门店ID","门店名称","SKU编码","商品名称","品类","系统状态","库存件数","在途件数","预计到货日","断货开始日","日均动销件数"],
 [[r["store"],r["store_name"],r["sku"],r["name"],r["cat"],r["status"],r["stock"],r["transit"],r["arrival"],r["oos_start"],r["vel"]] for r in ROWS],
 [10,26,11,34,10,10,10,10,12,12,12],{9:"yyyy-mm-dd",10:"yyyy-mm-dd",11:VEL1},
 ["日均动销=门店动销系数×SKU基准动销（保留1位小数）；预计到货日仅在在途>0时为实际日期，否则记监控日；断货开始日仅断货行使用实际起始日，其余记监控日。"])
sheet_table(wb,"门店主数据",f"{ENTITY} · 门店主数据",["门店ID","门店名称","所属区域","大促前动销系数"],
 [[s[0],s[1],s[2],s[3]] for s in STORES],[10,30,10,14],{4:'0.00'})
wb.save(os.path.join(ATT,"附件02_门店SKU可售快照.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"断货与整改事件台账",f"{ENTITY} · 断货、整改与补货预警事件台账（33条）",
 ["事件ID","门店ID","SKU编码","事件类型","状态","开始日期","预计恢复日","根因分类","根因说明","责任方"],
 [[e[0],e[1],e[2],e[3],e[4],e[5],e[6],e[7],e[8],e[9]] for e in EVENTS],
 [10,10,11,12,10,12,12,14,64,14],{6:"yyyy-mm-dd",7:"yyyy-mm-dd"},
 ["事件类型∈{断货,整改,补货预警}；状态∈{进行中,预警中,已恢复}；已恢复事件不计入当前断货/整改口径，仅作历史参照；每个（门店,SKU）至多一条事件。"])
wb.save(os.path.join(ATT,"附件03_断货与整改事件台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU参数",f"{ENTITY} · 24个重点SKU参数",
 ["SKU编码","商品名称","品类","规格","标准售价（元）","大促增幅系数","安全库存天数"],
 [[s[0],s[1],s[2],s[3],float(s[4]),CATEGORY_PARAMS[s[2]][0],CATEGORY_PARAMS[s[2]][1]] for s in SKUS],
 [11,36,10,18,14,14,14],{5:NUM2,6:'0.00',7:INT},
 ["增幅系数与安全库存天数按品类统一；标准售价为门店统一零售价。"])
sheet_table(wb,"品类参数",f"{ENTITY} · 大促重点品类参数",["品类","大促增幅系数","安全库存天数","口径说明"],
 [[c,CATEGORY_PARAMS[c][0],CATEGORY_PARAMS[c][1],"增幅系数=618大促期日均动销/大促前基线动销；安全库存天数=常规周转缓冲"] for c in CATEGORIES],
 [12,16,16,80],{2:'0.00',3:INT})
wb.save(os.path.join(ATT,"附件04_SKU参数与品类参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"预警分级规则",f"{ENTITY} · 分级预警阈值",["预警等级","可售率区间","处置要求","适用层级"],
 [["正常","可售率≥98%","常规巡检","门店级/品类级/门店×品类"],
  ["关注","95%≤可售率<98%","关注库存水位，补货计划内消化","门店级/品类级"],
  ["预警","90%≤可售率<95%","48小时内完成补货或整改","门店级/品类级"],
  ["紧急","可售率<90%","24小时紧急处置，报区域运营","门店级/品类级"]],[12,22,44,26])
sheet_table(wb,"补货优先级规则",f"{ENTITY} · 补货优先级与统计闭合口径",["规则","口径","闭合要求"],[
 ["P0-紧急","断货SKU（在售库存=0或状态=缺货）","断货行优先级一律P0"],
 ["P1-优先","非断货且销售额缺口≥3000元","含整改与低库存可售SKU"],
 ["P2-常规","非断货且销售额缺口<3000元","常规补货渠道消化"],
 ["无需补货","建议补货件数=0","含在途足量覆盖的断货行"],
 ["行闭合","8店×24SKU=192行","应售184+停售4+未上架4"],
 ["单元闭合","8店×3品类=24个汇总单元","各单元应售数合计=184"],
 ["事件闭合","33条=断货15+整改6+预警6+已恢复6","进行中断货整改21条与SKU标记一致"],
 ["勾稽闭合","分项合计=汇总合计=报告合计","所有勾稽差=0，金额2位/百分比6位"]],[16,64,52])
wb.save(os.path.join(ATT,"附件05_预警分级与统计闭合口径.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="监控结论总览"
ws.cell(1,1,f"{ENTITY} · 大促前重点品类可售率冲刺监控报告").font=TF; ws.merge_cells("A1:D1")
for row,label,val,fmt in [
 (3,"监控截止日",MONITOR,"yyyy-mm-dd"),(4,"大促开始日",CAMPAIGN_START,"yyyy-mm-dd"),(5,"大促结束日",CAMPAIGN_END,"yyyy-mm-dd"),
 (6,"大促周期天数",("=B5-B4+1",CAMPAIGN_DAYS),INT),(7,"距大促天数",("=B4-B3",DAYS_TO_CAMPAIGN),INT),
 (8,"重点门店数",8,INT),(9,"重点SKU数",24,INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","口径/依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
SK="'SKU逐项复算'"; CEL="'门店品类汇总'"; EVS="'断货事件核验'"; GAP="'缺口与补货建议'"
overview=[
 ["SKU总行数",(f"=COUNTA({SK}!$D$4:$D$195)",192),"8店×24SKU"],
 ["应售SKU数",(f"=COUNTIF({SK}!$P$4:$P$195,1)",YING),"排除已停售/未上架"],
 ["可售SKU数",(f"=COUNTIF({SK}!$Q$4:$Q$195,1)",KEYOU),"在售有货+预售中"],
 ["断货SKU数",(f"=COUNTIF({SK}!$R$4:$R$195,1)",DUAN),"在售零库存或缺货状态"],
 ["整改不可售SKU数",(f"=COUNTIF({SK}!$S$4:$S$195,1)",ZHENG),"下架整改，不计断货"],
 ["排除SKU数",(f'=COUNTIF({SK}!$G$4:$G$195,"已停售")+COUNTIF({SK}!$G$4:$G$195,"未上架")',EXCL),"不计入分母"],
 ["全店可售率",(f"=B14/MAX(B13,1)",KEYOU/YING),"可售/应售"],
 ["全店断货率",(f"=B15/MAX(B13,1)",DUAN/YING),"断货/应售"],
 ["已发生断货损失合计（元）",(f"=SUM({SK}!$U$4:$U$195)",LOSS_TOTAL),"动销×断货天数×售价"],
 ["大促缺货件数合计",(f"=SUM({SK}!$AA$4:$AA$195)",GAP_QTY_TOTAL),"需求-可覆盖"],
 ["销售额缺口合计（元）",(f"=SUM({SK}!$AB$4:$AB$195)",GAP_AMT_TOTAL),"缺货件数×售价"],
 ["建议补货件数合计",(f"=SUM({SK}!$AC$4:$AC$195)",REPLEN_TOTAL),"含安全库存口径"],
 ["进行中断货整改事件数",(f"=COUNTIF({EVS}!$S$4:$S$36,1)",21),"计入标记=1"],
 ["已恢复事件数",(f'=COUNTIF({EVS}!$F$4:$F$36,"已恢复")',6),"历史参照不计入口径"],
 ["补货预警事件数",(f'=COUNTIF({EVS}!$E$4:$E$36,"补货预警")',6),"低库存可售SKU"],
 ["补货建议清单行数",(f"=COUNTA({GAP}!$B$4:$B$29)",len(GAP_ROWS)),"补货件数>0"],
 ["门店×品类-正常单元数",(f'=COUNTIF({CEL}!$N$4:$N$27,"正常")',GRADE_CNT["正常"]),"可售率≥98%"],
 ["门店×品类-关注单元数",(f'=COUNTIF({CEL}!$N$4:$N$27,"关注")',GRADE_CNT["关注"]),"95%~98%"],
 ["门店×品类-预警单元数",(f'=COUNTIF({CEL}!$N$4:$N$27,"预警")',GRADE_CNT["预警"]),"90%~95%"],
 ["门店×品类-紧急单元数",(f'=COUNTIF({CEL}!$N$4:$N$27,"紧急")',GRADE_CNT["紧急"]),"<90%"],
 ["补货优先级-P0紧急",(f'=COUNTIF({SK}!$AD$4:$AD$195,"P0-紧急")',PRIO["P0-紧急"]),"断货SKU"],
 ["补货优先级-P1优先",(f'=COUNTIF({SK}!$AD$4:$AD$195,"P1-优先")',PRIO["P1-优先"]),"缺口金额≥3000元"],
 ["补货优先级-P2常规",(f'=COUNTIF({SK}!$AD$4:$AD$195,"P2-常规")',PRIO["P2-常规"]),"缺口金额<3000元"],
 ["无需补货SKU数",(f'=COUNTIF({SK}!$AD$4:$AD$195,"无需补货")',PRIO["无需补货"]),"含排除行"],
 ["门店×品类可售率均值",(f"=AVERAGE({CEL}!$H$4:$H$27)",RATE_MEAN),"24个单元"],
 ["门店×品类可售率样本标准差",(f"=_xlfn.STDEV.S({CEL}!$H$4:$H$27)",RATE_SD),"n-1"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1):
        fmt = PCT6 if i in (18,19,36,37) and j==2 else NUM2 if i in (20,22) and j==2 else INT if j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[30,18,56]); wrap_all(ws,1)

# SKU 逐项复算
ws=wb.create_sheet("SKU逐项复算")
sh=["复核键","门店ID","门店名称","SKU编码","商品名称","品类","系统状态","库存件数","在途件数","预计到货日","断货开始日","日均动销件数","标准售价","大促增幅系数","安全库存天数","应售标记","可售标记","断货标记","整改标记","断货天数","已发生断货损失","大促需求件数","含安全库存需求件数","到货覆盖系数","在途有效覆盖件数","可覆盖件数","大促缺货件数","销售额缺口","建议补货件数","补货优先级"]
ws.cell(1,1,f"{ENTITY} · 192行SKU可售率逐项复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
OV="'监控结论总览'"; SN="'监控说明'!$A$22:$G$45"
for idx,r in enumerate(ROWS):
    row=idx+4
    vals=[
     (f'=B{row}&"|"&D{row}',r["key"]),
     r["store"],r["store_name"],r["sku"],r["name"],r["cat"],r["status"],r["stock"],r["transit"],r["arrival"],r["oos_start"],r["vel"],
     (f"=VLOOKUP(D{row},{SN},5,FALSE)",float(r["price"])),
     (f"=VLOOKUP(D{row},{SN},6,FALSE)",float(r["lift"])),
     (f"=VLOOKUP(D{row},{SN},7,FALSE)",r["safe"]),
     (f'=IF(OR(G{row}="已停售",G{row}="未上架"),0,1)',r["yingou"]),
     (f'=IF(P{row}=0,0,IF(OR(G{row}="预售中",AND(G{row}="在售",H{row}>0)),1,0))',r["keyou"]),
     (f'=IF(P{row}=0,0,IF(OR(G{row}="缺货",AND(G{row}="在售",H{row}=0)),1,0))',r["duanhuo"]),
     (f'=IF(AND(P{row}=1,G{row}="下架整改"),1,0)',r["zhenggai"]),
     (f"=IF(R{row}=1,{OV}!$B$3-K{row},0)",r["oos_days"]),
     (f"=IF(R{row}=1,ROUND(L{row}*T{row}*M{row},2),0)",r["loss"]),
     (f"=IF(P{row}=0,0,ROUND(L{row}*{OV}!$B$6*N{row},0))",r["demand"]),
     (f"=IF(P{row}=0,0,ROUND(L{row}*({OV}!$B$6+O{row})*N{row},0))",r["demand_safe"]),
     (f"=MAX(0,MIN(1,({OV}!$B$5-J{row}+1)/{OV}!$B$6))",r["ratio"]),
     (f"=IF(I{row}=0,0,ROUND(I{row}*X{row},0))",r["transit_eff"]),
     (f'=IF(G{row}="预售中",W{row},IF(Q{row}=1,H{row},0)+Y{row})',r["cover"]),
     (f"=MAX(0,V{row}-Z{row})",r["gap_qty"]),
     (f"=ROUND(AA{row}*M{row},2)",r["gap_amt"]),
     (f"=MAX(0,W{row}-Z{row})",r["replen"]),
     (f'=IF(AC{row}=0,"无需补货",IF(R{row}=1,"P0-紧急",IF(AB{row}>=3000,"P1-优先","P2-常规")))',r["priority"]),
    ]
    fmts={8:INT,9:INT,10:"yyyy-mm-dd",11:"yyyy-mm-dd",12:VEL1,13:NUM2,14:'0.00',15:INT,16:INT,17:INT,18:INT,19:INT,20:INT,21:NUM2,22:INT,23:INT,24:RATIO6,25:INT,26:INT,27:INT,28:NUM2,29:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,197,1,"口径",bold=True); ws.merge_cells("A197:B197")
put(ws,198,1,"应售=在售/预售中/缺货/下架整改；可售=在售有货或预售中；断货=在售零库存或缺货；整改=下架整改（不计断货）；停售/未上架不计分母。非断货行断货开始日与无在途行到货日均记监控日。", )
ws.merge_cells("A198:AD198"); ws.cell(198,1).font=NF
ws.cell(198,1).alignment=Alignment(wrap_text=True,vertical="top")
autowidth(ws,[12,10,24,11,32,10,10,10,10,12,12,12,12,12,12,10,10,10,10,10,14,12,16,12,14,12,12,12,14,12,12]); wrap_all(ws,1); ws.freeze_panes="D4"

# 门店品类汇总
ws=wb.create_sheet("门店品类汇总")
ch=["门店ID","门店名称","品类","应售SKU数","可售SKU数","断货SKU数","整改SKU数","可售率","断货率","已发生损失合计（元）","大促缺货件数合计","销售额缺口合计（元）","建议补货件数合计","预警等级","预警说明"]
ws.cell(1,1,f"{ENTITY} · 8店×3品类可售率汇总（24单元）").font=TF; ws.merge_cells("A1:O1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
cell_row={}
ri=4
for s in STORES:
    for c in CATEGORIES:
        v=CELLS[(s[0],c)]
        cell_row[(s[0],c)]=ri
        vals=[s[0],s[1],c,
         (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri},{SK}!$P$4:$P$195,1)",v["yingou"]),
         (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri},{SK}!$Q$4:$Q$195,1)",v["keyou"]),
         (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri},{SK}!$R$4:$R$195,1)",v["duanhuo"]),
         (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri},{SK}!$S$4:$S$195,1)",v["zhenggai"]),
         (f"=E{ri}/MAX(D{ri},1)",v["rate"]),
         (f"=F{ri}/MAX(D{ri},1)",v["drate"]),
         (f"=SUMIFS({SK}!$U$4:$U$195,{SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri})",v["loss"]),
         (f"=SUMIFS({SK}!$AA$4:$AA$195,{SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri})",v["gap_qty"]),
         (f"=SUMIFS({SK}!$AB$4:$AB$195,{SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri})",v["gap_amt"]),
         (f"=SUMIFS({SK}!$AC$4:$AC$195,{SK}!$B$4:$B$195,$A{ri},{SK}!$F$4:$F$195,$C{ri})",v["replen"]),
         (f'=IF(H{ri}>=0.98,"正常",IF(H{ri}>=0.95,"关注",IF(H{ri}>=0.90,"预警","紧急")))',v["grade"]),
         GRADE_TXT[v["grade"]]]
        fmts={4:INT,5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:NUM2,11:INT,12:NUM2,13:INT}
        for j,vv in enumerate(vals,1): put(ws,ri,j,vv,fmt=fmts.get(j))
        ri+=1
put(ws,ri,1,"门店合计",bold=True); ws.merge_cells(f"B{ri}:C{ri}"); ri+=1
store_row={}
for s in STORES:
    v=STORE_STATS[s[0]]; store_row[s[0]]=ri
    vals=[s[0],s[1],"门店合计",
     (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$P$4:$P$195,1)",v["yingou"]),
     (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$Q$4:$Q$195,1)",v["keyou"]),
     (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$R$4:$R$195,1)",v["duanhuo"]),
     (f"=COUNTIFS({SK}!$B$4:$B$195,$A{ri},{SK}!$S$4:$S$195,1)",v["zhenggai"]),
     (f"=E{ri}/MAX(D{ri},1)",v["rate"]),(f"=F{ri}/MAX(D{ri},1)",v["drate"]),
     (f"=SUMIFS({SK}!$U$4:$U$195,{SK}!$B$4:$B$195,$A{ri})",v["loss"]),
     (f"=SUMIFS({SK}!$AA$4:$AA$195,{SK}!$B$4:$B$195,$A{ri})",v["gap_qty"]),
     (f"=SUMIFS({SK}!$AB$4:$AB$195,{SK}!$B$4:$B$195,$A{ri})",v["gap_amt"]),
     (f"=SUMIFS({SK}!$AC$4:$AC$195,{SK}!$B$4:$B$195,$A{ri})",v["replen"]),
     (f'=IF(H{ri}>=0.98,"正常",IF(H{ri}>=0.95,"关注",IF(H{ri}>=0.90,"预警","紧急")))',v["grade"]),
     GRADE_TXT[v["grade"]]]
    for j,vv in enumerate(vals,1): put(ws,ri,j,vv,fmt={4:INT,5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:NUM2,11:INT,12:NUM2,13:INT}.get(j))
    ri+=1
put(ws,ri,1,"品类合计",bold=True); ws.merge_cells(f"B{ri}:C{ri}"); ri+=1
cat_row={}
for c in CATEGORIES:
    v=CAT_STATS[c]; cat_row[c]=ri
    vals=["品类合计","",c,
     (f"=COUNTIFS({SK}!$F$4:$F$195,$C{ri},{SK}!$P$4:$P$195,1)",v["yingou"]),
     (f"=COUNTIFS({SK}!$F$4:$F$195,$C{ri},{SK}!$Q$4:$Q$195,1)",v["keyou"]),
     (f"=COUNTIFS({SK}!$F$4:$F$195,$C{ri},{SK}!$R$4:$R$195,1)",v["duanhuo"]),
     (f"=COUNTIFS({SK}!$F$4:$F$195,$C{ri},{SK}!$S$4:$S$195,1)",v["zhenggai"]),
     (f"=E{ri}/MAX(D{ri},1)",v["rate"]),(f"=F{ri}/MAX(D{ri},1)",v["drate"]),
     (f"=SUMIFS({SK}!$U$4:$U$195,{SK}!$F$4:$F$195,$C{ri})",v["loss"]),
     (f"=SUMIFS({SK}!$AA$4:$AA$195,{SK}!$F$4:$F$195,$C{ri})",v["gap_qty"]),
     (f"=SUMIFS({SK}!$AB$4:$AB$195,{SK}!$F$4:$F$195,$C{ri})",v["gap_amt"]),
     (f"=SUMIFS({SK}!$AC$4:$AC$195,{SK}!$F$4:$F$195,$C{ri})",v["replen"]),
     (f'=IF(H{ri}>=0.98,"正常",IF(H{ri}>=0.95,"关注",IF(H{ri}>=0.90,"预警","紧急")))',v["grade"]),
     GRADE_TXT[v["grade"]]]
    for j,vv in enumerate(vals,1): put(ws,ri,j,vv,fmt={4:INT,5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:NUM2,11:INT,12:NUM2,13:INT}.get(j))
    ri+=1
put(ws,ri,1,"总计",bold=True)
tot=dict(yingou=YING,keyou=KEYOU,duanhuo=DUAN,zhenggai=ZHENG,rate=KEYOU/YING,drate=DUAN/YING,
         loss=LOSS_TOTAL,gap_qty=GAP_QTY_TOTAL,gap_amt=GAP_AMT_TOTAL,replen=REPLEN_TOTAL,
         grade="正常" if KEYOU/YING>=0.98 else ("关注" if KEYOU/YING>=0.95 else ("预警" if KEYOU/YING>=0.90 else "紧急")))
vals=["总计","","全部品类",
 ("=SUM(D4:D27)",YING),("=SUM(E4:E27)",KEYOU),("=SUM(F4:F27)",DUAN),("=SUM(G4:G27)",ZHENG),
 (f"=E{ri}/MAX(D{ri},1)",tot["rate"]),(f"=F{ri}/MAX(D{ri},1)",tot["drate"]),
 ("=SUM(J4:J27)",LOSS_TOTAL),("=SUM(K4:K27)",GAP_QTY_TOTAL),("=SUM(L4:L27)",GAP_AMT_TOTAL),("=SUM(M4:M27)",REPLEN_TOTAL),
 (f'=IF(H{ri}>=0.98,"正常",IF(H{ri}>=0.95,"关注",IF(H{ri}>=0.90,"预警","紧急")))',tot["grade"]),
 "全店口径"]
for j,vv in enumerate(vals,1): put(ws,ri,j,vv,fmt={4:INT,5:INT,6:INT,7:INT,8:PCT6,9:PCT6,10:NUM2,11:INT,12:NUM2,13:INT}.get(j))
put(ws,ri+3,1,"可售率样本统计",bold=True); ws.merge_cells(f"A{ri+3}:O{ri+3}")
put(ws,ri+4,1,"24单元可售率均值",); put(ws,ri+4,8,(f"=AVERAGE(H4:H27)",RATE_MEAN),fmt=PCT6)
put(ws,ri+5,1,"24单元可售率样本标准差",); put(ws,ri+5,8,(f"=_xlfn.STDEV.S(H4:H27)",RATE_SD),fmt=PCT6)
put(ws,ri+6,1,"预警等级分布",bold=True); ws.merge_cells(f"A{ri+6}:O{ri+6}")
for j,h in enumerate(["预警等级","单元数","占比"],1): put(ws,ri+7,j,h,bold=True,fill=HDR)
for i,g in enumerate(["正常","关注","预警","紧急"],ri+8):
    put(ws,i,1,g); put(ws,i,2,(f'=COUNTIF($N$4:$N$27,A{i})',GRADE_CNT[g]),fmt=INT); put(ws,i,3,(f'=B{i}/24',GRADE_CNT[g]/24),fmt=PCT6)
put(ws,ri+12,1,"合计",bold=True); put(ws,ri+12,2,("=SUM(B{}:B{})".format(ri+8,ri+11),24),fmt=INT,bold=True); put(ws,ri+12,3,("=SUM(C{}:C{})".format(ri+8,ri+11),1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,26,10,12,12,12,12,10,10,16,14,16,14,10,44]); wrap_all(ws,1); ws.freeze_panes="D4"

# 断货事件核验
ws=wb.create_sheet("断货事件核验")
eh=["事件ID","门店ID","SKU编码","复核键","事件类型","状态","开始日期","预计恢复日","根因分类","根因说明","责任方","断货天数","已发生损失","大促缺货件数","销售额缺口","补货优先级","断货标记","整改标记","计入标记"]
ws.cell(1,1,f"{ENTITY} · 33条事件台账复核").font=TF; ws.merge_cells("A1:S1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
EVK=f"{SK}!$A$4:$AD$195"
for idx,e in enumerate(EVENTS):
    row=idx+4; sk=BYKEY[f'{e[1]}|{e[2]}']
    vals=[e[0],e[1],e[2],(f'=B{row}&"|"&C{row}',f'{e[1]}|{e[2]}'),e[3],e[4],e[5],e[6],e[7],e[8],e[9],
     (f"=VLOOKUP(D{row},{EVK},20,FALSE)",sk["oos_days"]),
     (f"=VLOOKUP(D{row},{EVK},21,FALSE)",sk["loss"]),
     (f"=VLOOKUP(D{row},{EVK},27,FALSE)",sk["gap_qty"]),
     (f"=VLOOKUP(D{row},{EVK},28,FALSE)",sk["gap_amt"]),
     (f"=VLOOKUP(D{row},{EVK},30,FALSE)",sk["priority"]),
     (f"=VLOOKUP(D{row},{EVK},18,FALSE)",sk["duanhuo"]),
     (f"=VLOOKUP(D{row},{EVK},19,FALSE)",sk["zhenggai"]),
     (f'=IF(AND(F{row}="进行中",OR(E{row}="断货",E{row}="整改")),1,0)',1 if (e[4]=="进行中" and e[3] in ("断货","整改")) else 0)]
    fmts={7:"yyyy-mm-dd",8:"yyyy-mm-dd",12:INT,13:NUM2,14:INT,15:NUM2,17:INT,18:INT,19:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,38,1,"事件分布",bold=True); ws.merge_cells("A38:S38")
for j,h in enumerate(["事件类型/状态","事件数","占比"],1): put(ws,39,j,h,bold=True,fill=HDR)
et_rows=[("断货","进行中",15),("整改","进行中",6),("补货预警","预警中",6),("断货","已恢复",6)]
for i,(t,st,cnt) in enumerate(et_rows,40):
    put(ws,i,1,f"{t}/{st}")
    put(ws,i,2,(f'=COUNTIFS($E$4:$E$36,"{t}",$F$4:$F$36,"{st}")',cnt),fmt=INT)
    put(ws,i,3,(f'=B{i}/33',cnt/33),fmt=PCT6)
put(ws,44,1,"合计",bold=True); put(ws,44,2,("=SUM(B40:B43)",33),fmt=INT,bold=True); put(ws,44,3,("=SUM(C40:C43)",1.0),fmt=PCT6,bold=True)
put(ws,46,1,"断货+整改进行中根因分类分布（计入标记=1）",bold=True); ws.merge_cells("A46:S46")
for j,h in enumerate(["根因分类","事件数","占比"],1): put(ws,47,j,h,bold=True,fill=HDR)
for i,rt in enumerate(ROOTS_ACTIVE,48):
    put(ws,i,1,rt); put(ws,i,2,(f'=COUNTIFS($I$4:$I$36,A{i},$S$4:$S$36,1)',ROOT_CNT[rt]),fmt=INT); put(ws,i,3,(f'=B{i}/21',ROOT_CNT[rt]/21),fmt=PCT6)
put(ws,55,1,"合计",bold=True); put(ws,55,2,("=SUM(B48:B54)",21),fmt=INT,bold=True); put(ws,55,3,("=SUM(C48:C54)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,10,11,13,12,10,12,12,14,58,14,10,12,12,12,12,10,10,10]); wrap_all(ws,1); ws.freeze_panes="D4"

# 缺口与补货建议
GAP_ROWS_SORTED = sorted(GAP_ROWS, key=lambda r:(r["store"], r["sku"]))
ws=wb.create_sheet("缺口与补货建议")
gh=["门店ID","SKU编码","复核键","商品名称","品类","系统状态","日均动销件数","标准售价","断货天数","已发生断货损失","大促需求件数","含安全库存需求件数","可覆盖件数","大促缺货件数","销售额缺口","建议补货件数","补货优先级","根因分类","责任方","建议动作"]
ws.cell(1,1,f"{ENTITY} · 大促缺口与紧急补货建议清单（{len(GAP_ROWS_SORTED)}行）").font=TF; ws.merge_cells("A1:T1")
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
EVK2="'断货事件核验'!$D$4:$K$36"
for idx,r in enumerate(GAP_ROWS_SORTED):
    row=idx+4; e=EV[(r["store"],r["sku"])]
    vals=[r["store"],r["sku"],(f'=A{row}&"|"&B{row}',r["key"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,5,FALSE)",r["name"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,6,FALSE)",r["cat"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,7,FALSE)",r["status"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,12,FALSE)",r["vel"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,13,FALSE)",float(r["price"])),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,20,FALSE)",r["oos_days"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,21,FALSE)",r["loss"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,22,FALSE)",r["demand"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,23,FALSE)",r["demand_safe"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,26,FALSE)",r["cover"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,27,FALSE)",r["gap_qty"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,28,FALSE)",r["gap_amt"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,29,FALSE)",r["replen"]),
     (f"=VLOOKUP(C{row},{SK}!$A$4:$AD$195,30,FALSE)",r["priority"]),
     (f"=VLOOKUP(C{row},{EVK2},6,FALSE)",e[7]),
     (f"=VLOOKUP(C{row},{EVK2},8,FALSE)",e[9]),
     (f'=IF(Q{row}="P0-紧急","48小时内紧急调拨/空运补货，优先保障大促货盘",IF(Q{row}="P1-优先","优先排产补货，72小时内到货并上架","常规补货渠道补齐，保障安全库存"))',
      "48小时内紧急调拨/空运补货，优先保障大促货盘" if r["priority"]=="P0-紧急" else ("优先排产补货，72小时内到货并上架" if r["priority"]=="P1-优先" else "常规补货渠道补齐，保障安全库存"))]
    fmts={7:VEL1,8:NUM2,9:INT,10:NUM2,11:INT,12:INT,13:INT,14:INT,15:NUM2,16:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
last=3+len(GAP_ROWS_SORTED)
put(ws,last+1,1,"合计",bold=True); ws.merge_cells(f"C{last+1}:F{last+1}")
for col,totv,fmtv in [(10,round(sum(r["loss"] for r in GAP_ROWS_SORTED),2),NUM2),(11,sum(r["demand"] for r in GAP_ROWS_SORTED),INT),(12,sum(r["demand_safe"] for r in GAP_ROWS_SORTED),INT),(13,sum(r["cover"] for r in GAP_ROWS_SORTED),INT),(14,sum(r["gap_qty"] for r in GAP_ROWS_SORTED),INT),(15,round(sum(r["gap_amt"] for r in GAP_ROWS_SORTED),2),NUM2),(16,sum(r["replen"] for r in GAP_ROWS_SORTED),INT)]:
    L=get_column_letter(col); put(ws,last+1,col,(f"=SUM({L}4:{L}{last})",totv),fmt=fmtv,bold=True)
put(ws,last+2,1,"优先级分布",bold=True); ws.merge_cells(f"A{last+2}:F{last+2}")
for i,p in enumerate(["P0-紧急","P1-优先","P2-常规"],last+3):
    put(ws,i,1,p); put(ws,i,2,(f'=COUNTIF($Q$4:$Q${last},A{i})',PRIO[p]),fmt=INT); put(ws,i,3,(f'=B{i}/{len(GAP_ROWS_SORTED)}',PRIO[p]/len(GAP_ROWS_SORTED)),fmt=PCT6)
autowidth(ws,[10,11,13,32,10,10,12,12,10,14,12,16,12,12,14,12,12,14,14,52]); wrap_all(ws,1); ws.freeze_panes="D4"

# 勾稽校验
ws=wb.create_sheet("勾稽校验")
ws.cell(1,1,f"{ENTITY} · 可售率专项统计闭合校验").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
checks=[
 ("SKU总行数","=COUNTA('SKU逐项复算'!$D$4:$D$195)",192,"=192",192,"8店×24SKU=192"),
 ("应售+排除闭合","=COUNTIF('SKU逐项复算'!$P$4:$P$195,1)+COUNTIF('SKU逐项复算'!$G$4:$G$195,\"已停售\")+COUNTIF('SKU逐项复算'!$G$4:$G$195,\"未上架\")",192,"=192",192,"应售184+停售4+未上架4"),
 ("可售+断货+整改=应售","=COUNTIF('SKU逐项复算'!$Q$4:$Q$195,1)+COUNTIF('SKU逐项复算'!$R$4:$R$195,1)+COUNTIF('SKU逐项复算'!$S$4:$S$195,1)",184,"=COUNTIF('SKU逐项复算'!$P$4:$P$195,1)",YING,"三类互斥且覆盖应售"),
 ("进行中断货整改事件=SKU断货+整改","=COUNTIF('断货事件核验'!$S$4:$S$36,1)",21,"=COUNTIF('SKU逐项复算'!$R$4:$R$195,1)+COUNTIF('SKU逐项复算'!$S$4:$S$195,1)",DUAN+ZHENG,"事件与SKU标记一致"),
 ("已恢复事件SKU均可售","=COUNTIFS('断货事件核验'!$F$4:$F$36,\"已恢复\",'断货事件核验'!$Q$4:$Q$36,1)+COUNTIFS('断货事件核验'!$F$4:$F$36,\"已恢复\",'断货事件核验'!$R$4:$R$36,1)",0,"=0",0,"历史事件不复发为当前断货/整改"),
 ("门店品类汇总应售合计=SKU应售","=SUM('门店品类汇总'!$D$4:$D$27)",YING,"=COUNTIF('SKU逐项复算'!$P$4:$P$195,1)",YING,"24单元分组闭合"),
 ("门店品类汇总可售合计=SKU可售","=SUM('门店品类汇总'!$E$4:$E$27)",KEYOU,"=COUNTIF('SKU逐项复算'!$Q$4:$Q$195,1)",KEYOU,"24单元分组闭合"),
 ("汇总损失合计=明细损失合计","=SUM('门店品类汇总'!$J$4:$J$27)",LOSS_TOTAL,"=SUM('SKU逐项复算'!$U$4:$U$195)",LOSS_TOTAL,"分组=明细"),
 ("汇总缺口金额合计=明细缺口金额合计","=SUM('门店品类汇总'!$L$4:$L$27)",GAP_AMT_TOTAL,"=SUM('SKU逐项复算'!$AB$4:$AB$195)",GAP_AMT_TOTAL,"分组=明细"),
 ("汇总补货件数合计=明细补货件数合计","=SUM('门店品类汇总'!$M$4:$M$27)",REPLEN_TOTAL,"=SUM('SKU逐项复算'!$AC$4:$AC$195)",REPLEN_TOTAL,"分组=明细"),
 ("补货建议行数=SKU优先级分布合计","=COUNTA('缺口与补货建议'!$B$4:$B$29)",len(GAP_ROWS),"=COUNTIF('SKU逐项复算'!$AD$4:$AD$195,\"P0-紧急\")+COUNTIF('SKU逐项复算'!$AD$4:$AD$195,\"P1-优先\")+COUNTIF('SKU逐项复算'!$AD$4:$AD$195,\"P2-常规\")",len(GAP_ROWS),"26行=14+8+4"),
 ("补货预警事件=低库存可售SKU","=COUNTIF('断货事件核验'!$E$4:$E$36,\"补货预警\")",6,"=COUNTIFS('SKU逐项复算'!$AD$4:$AD$195,\"P1-优先\",'SKU逐项复算'!$R$4:$R$195,0,'SKU逐项复算'!$S$4:$S$195,0)+COUNTIFS('SKU逐项复算'!$AD$4:$AD$195,\"P2-常规\",'SKU逐项复算'!$R$4:$R$195,0,'SKU逐项复算'!$S$4:$S$195,0)",6,"预警6=低库存6"),
 ("大促周期天数","='监控结论总览'!$B$6",CAMPAIGN_DAYS,"=20",CAMPAIGN_DAYS,"6/18至7/7含首尾"),
 ("距大促天数","='监控结论总览'!$B$7",DAYS_TO_CAMPAIGN,"=20",DAYS_TO_CAMPAIGN,"监控日5/29至6/18"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks,4):
    fmtv = NUM2 if "合计" in name and ("元" in name or "损失" in name or "金额" in name) else INT
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=fmtv); put(ws,i,3,(rf,rv),fmt=fmtv)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0.0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[40,16,44,12,10,44]); wrap_all(ws,1)

# 监控说明
ws=wb.create_sheet("监控说明")
ws.cell(1,1,f"{ENTITY} · 监控口径、规则与源数据快照").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("监控边界","监控截止日2026-05-29；大促周期2026-06-18至2026-07-07共20天；距大促20天"),
 ("应售口径","系统状态∈{在售,预售中,缺货,下架整改}计入分母；已停售、未上架不计"),
 ("可售口径","在售且库存>0，或预售中；下架整改不可售但不计断货"),
 ("断货口径","在售且库存=0，或状态=缺货；断货天数=监控日-断货开始日"),
 ("损失口径","已发生损失=日均动销×断货天数×标准售价；断货当日监控损失为0但仍计断货"),
 ("大促口径","需求=动销×20天×增幅系数；含安全需求再乘(20+安全天数)；可覆盖=可售现货+在途×到货覆盖系数；预售中按含安全需求全额覆盖"),
 ("到货覆盖","系数=MAX(0,MIN(1,(大促结束-到货日+1)/20))；到货早于大促按1，晚于大促结束按0"),
 ("补货口径","建议补货=MAX(0,含安全需求-可覆盖)；优先级：断货P0、缺口金额≥3000元P1、其余P2、补货件数0为无需补货"),
 ("预警口径","可售率≥98%正常/≥95%关注/≥90%预警/<90%紧急；门店级、品类级、门店×品类三级"),
 ("事件口径","进行中断货/整改事件与SKU断货/整改标记一一对应；已恢复事件仅历史参照；补货预警对应低库存可售SKU"),
 ("精度口径","金额Decimal+ROUND_HALF_UP两位小数；百分比0.000000%；比率系数0.000000"),
 ("统计闭合","192行=应售184+停售4+未上架4；24单元应售合计184；33事件=15+6+6+6；勾稽差全为0"),
 ("字段约定","非断货行断货开始日记监控日；无在途行预计到货日记监控日；日均动销=门店系数×SKU基准动销保留1位"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(20,1,"SKU参数快照（附件04只读镜像）").font=TF; ws.merge_cells("A20:G20")
for j,h in enumerate(["SKU编码","商品名称","品类","规格","标准售价","大促增幅系数","安全库存天数"],1): put(ws,21,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS,22):
    lift,safe=CATEGORY_PARAMS[s[2]]
    vals=[s[0],s[1],s[2],s[3],float(s[4]),lift,safe]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=NUM2 if j==5 else ('0.00' if j==6 else INT if j==7 else None))
ws.cell(47,1,"门店快照（附件02只读镜像）").font=TF; ws.merge_cells("A47:D47")
for j,h in enumerate(["门店ID","门店名称","所属区域","大促前动销系数"],1): put(ws,48,j,h,bold=True,fill=HDR)
for i,s in enumerate(STORES,49):
    for j,v in enumerate([s[0],s[1],s[2],s[3]],1): put(ws,i,j,v,fmt='0.00' if j==4 else None)
ws.cell(58,1,"品类参数快照").font=TF; ws.merge_cells("A58:D58")
for j,h in enumerate(["品类","大促增幅系数","安全库存天数","口径"],1): put(ws,59,j,h,bold=True,fill=HDR)
for i,c in enumerate(CATEGORIES,60):
    put(ws,i,1,c); put(ws,i,2,CATEGORY_PARAMS[c][0],fmt='0.00'); put(ws,i,3,CATEGORY_PARAMS[c][1],fmt=INT); put(ws,i,4,"增幅=大促期动销/基线动销；安全天数=周转缓冲")
ws.cell(64,1,"事件快照（附件03只读镜像）").font=TF; ws.merge_cells("A64:J64")
for j,h in enumerate(["事件ID","门店ID","SKU编码","事件类型","状态","开始日期","预计恢复日","根因分类","根因说明","责任方"],1): put(ws,65,j,h,bold=True,fill=HDR)
for i,e in enumerate(EVENTS,66):
    vals=[e[0],e[1],e[2],e[3],e[4],e[5],e[6],e[7],e[8],e[9]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt="yyyy-mm-dd" if j in (6,7) else None)
autowidth(ws,[26,30,14,14,14,14,14,14,14,40]); wrap_all(ws,1)

# Save and independent readback validation.
name="大促前重点品类可售率冲刺监控报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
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
# Recompute headline decisions from read-back evidence.
detail=wv["SKU逐项复算"]
for idx,r in enumerate(ROWS,4):
    assert detail.cell(idx,16).value == r["yingou"], (idx,"yingou")
    assert detail.cell(idx,17).value == r["keyou"], (idx,"keyou")
    assert detail.cell(idx,18).value == r["duanhuo"], (idx,"duanhuo")
    assert abs(detail.cell(idx,21).value - r["loss"]) < 1e-8, (idx,"loss")
    assert abs(detail.cell(idx,28).value - r["gap_amt"]) < 1e-8, (idx,"gap_amt")
    assert detail.cell(idx,30).value == r["priority"], (idx,"priority")
assert sum(wv["门店品类汇总"].cell(i,4).value for i in range(4,28)) == YING
assert all(wv["勾稽校验"].cell(i,5).value == "通过" for i in range(4,4+len(checks)))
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
ids_by_grade={g:"、".join(f"{s[0]}×{c}" for s in STORES for c in CATEGORIES if CELLS[(s[0],c)]["grade"]==g) for g in ["正常","关注","预警","紧急"]}
oos_pairs=[f'{r["store"]}|{r["sku"]}' for r in ROWS if r["duanhuo"]]
fix_pairs=[f'{r["store"]}|{r["sku"]}' for r in ROWS if r["zhenggai"]]
warn_pairs=[f'{r["store"]}|{r["sku"]}' for r in GAP_ROWS if BYKEY[f'{r["store"]}|{r["sku"]}']["duanhuo"]==0 and BYKEY[f'{r["store"]}|{r["sku"]}']["zhenggai"]==0]
CLOSURE_DIFFS={
 "rows_total":len(ROWS)-192,
 "yingou_split":YING+EXCL-len(ROWS),
 "flag_cover":KEYOU+DUAN+ZHENG-YING,
 "cell_yingou":sum(v["yingou"] for v in CELLS.values())-YING,
 "cell_keyou":sum(v["keyou"] for v in CELLS.values())-KEYOU,
 "cell_loss":round(sum(v["loss"] for v in CELLS.values())-LOSS_TOTAL,2),
 "cell_gap_amt":round(sum(v["gap_amt"] for v in CELLS.values())-GAP_AMT_TOTAL,2),
 "cell_replen":sum(v["replen"] for v in CELLS.values())-REPLEN_TOTAL,
 "event_active":len(EV_ACTIVE)-(DUAN+ZHENG+6),
 "gap_rows":len(GAP_ROWS)-(PRIO["P0-紧急"]+PRIO["P1-优先"]+PRIO["P2-常规"]),
 "grade_cells":sum(GRADE_CNT.values())-24,
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

TODAY=date.today().isoformat()
stats_core={
 "row_total":len(ROWS),"sku_total":24,"store_total":8,"cell_total":24,
 "category_list":CATEGORIES,"yingou_total":YING,"keyou_total":KEYOU,"duanhuo_total":DUAN,"zhenggai_total":ZHENG,"excluded_total":EXCL,
 "keyou_rate":KEYOU/YING,"duanhuo_rate":DUAN/YING,
 "loss_total":LOSS_TOTAL,"loss_total_display":f"{LOSS_TOTAL:.2f}",
 "oos_days_min":min(OOS_DAYS),"oos_days_max":max(OOS_DAYS),"oos_days_sum":sum(OOS_DAYS),
 "demand_gap_qty_total":GAP_QTY_TOTAL,"gap_amt_total":GAP_AMT_TOTAL,"replenish_qty_total":REPLEN_TOTAL,
 "priority_counts":{k:PRIO[k] for k in ["P0-紧急","P1-优先","P2-常规","无需补货"]},
 "gap_row_count":len(GAP_ROWS),"oos_covered_by_transit":[r["key"] for r in OOS_COVERED],
 "event_total":len(EVENTS),"event_active":len(EV_ACTIVE),"event_oos_active":len(EV_OOS),"event_fix_active":len(EV_FIX),
 "event_warn":len(EV_WARN),"event_recovered":len(EV_DONE),
 "root_cause_counts":{k:ROOT_CNT[k] for k in ROOTS_ACTIVE},
 "cell_grade_counts":{g:GRADE_CNT[g] for g in ["正常","关注","预警","紧急"]},
 "cell_grade_ids":ids_by_grade,
 "store_grade_counts":{g:STORE_GRADE_CNT[g] for g in ["正常","关注","预警","紧急"]},
 "cat_grade_counts":{g:CAT_GRADE_CNT[g] for g in ["正常","关注","预警","紧急"]},
 "cell_rate_mean":RATE_MEAN,"cell_rate_stdev":RATE_SD,
 "cat_stats":{c:{k:CAT_STATS[c][k] for k in ("yingou","keyou","duanhuo","zhenggai","rate","drate","loss","gap_qty","gap_amt","replen","grade")} for c in CATEGORIES},
 "store_stats":{s[0]:{k:STORE_STATS[s[0]][k] for k in ("yingou","keyou","duanhuo","zhenggai","rate","drate","loss","gap_qty","gap_amt","replen","grade")} for s in STORES},
 "oos_sku_list":oos_pairs,"fix_sku_list":fix_pairs,"warn_sku_list":warn_pairs,
 "gap_detail":[{"key":r["key"],"store":r["store"],"sku":r["sku"],"name":r["name"],"cat":r["cat"],"status":r["status"],
   "oos_days":r["oos_days"],"loss":r["loss"],"demand":r["demand"],"demand_safe":r["demand_safe"],
   "cover":r["cover"],"gap_qty":r["gap_qty"],"gap_amt":r["gap_amt"],"replen":r["replen"],"priority":r["priority"]} for r in GAP_ROWS_SORTED],
}
skill_desc="门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。"
roles="门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师"
ability_options="可售率口径计算 ||| 可售SKU判定与状态过滤 ||| 断货SKU识别与断货率统计 ||| 断货损失估算与分级预警 ||| 根因分类与补货整改建议输出"

prompt=f"""你是{ENTITY}门店运营经理。2026-05-29为618大促前重点品类可售率冲刺监控截止日，大促周期2026-06-18至2026-07-07（共20天，距监控日20天）。需对8家重点门店×3个大促重点品类（奶粉/纸尿裤/喂养器具）共24个SKU的可售率做专项冲刺监控，输出《大促前重点品类可售率冲刺监控报告.xlsx》，供大促备货调度、门店补货指令和分级预警处置使用。

现提供：附件01专项任务书与口径规则（可售/断货/整改判定、损失与缺口公式、预警阈值、补货优先级、统计闭合口径）；附件02门店SKU可售快照（8店×24SKU=192行，含系统状态、库存件数、在途件数、预计到货日、断货开始日、日均动销件数，及门店主数据）；附件03断货与整改事件台账（33条：断货15条进行中、整改6条进行中、补货预警6条、已恢复6条）；附件04 SKU参数与品类参数（标准售价、大促增幅系数、安全库存天数）；附件05预警分级与统计闭合口径。

请完成：①按口径逐行判定应售/可售/断货/整改四类标记——已停售与未上架不计入分母，预售中计可售，下架整改计入分母但既非可售也不计断货；②逐店×品类计算可售率与断货率，并按≥98%/≥95%/≥90%/<90%阈值完成门店级、品类级、门店×品类三级分级预警；③复算断货天数与已发生断货损失（日均动销×断货天数×标准售价）；④估算大促期需求（动销×20天×增幅系数）与含安全库存需求（动销×(20+安全天数)×增幅系数），以可售现货加按到货覆盖系数折算的在途件数得出可覆盖件数，进而得出大促缺货件数、销售额缺口与建议补货件数；⑤输出P0/P1/P2补货优先级与根因分类（供应商断货/门店补货延迟/仓储盘点差异/系统状态异常/大促备货不足/商品信息整改/价格活动整改/库存覆盖不足），已恢复事件不计入当前口径；⑥完成门店×品类汇总与全部计数、金额、事件勾稽校验。

注意：本题为大促前重点品类专项监控，不做全量SKU周度监控，不预测销售目标达成。所有金额用Decimal与ROUND_HALF_UP保留2位小数，百分比保留6位小数；192行、24个门店×品类单元、33条事件必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《大促前重点品类可售率冲刺监控报告》目标结论
（{ENTITY} · 618专项 · 监控截止日2026-05-29 · 大促2026-06-18至2026-07-07共20天）

一、总体结论
8家门店×24个重点SKU共192行：应售SKU {YING}个、可售 {KEYOU}个、断货 {DUAN}个、整改不可售 {ZHENG}个、排除（已停售+未上架）{EXCL}个。全店可售率 {pct6(KEYOU/YING)}、断货率 {pct6(DUAN/YING)}。已发生断货损失合计 {LOSS_TOTAL:.2f} 元，大促期缺货件数合计 {int(GAP_QTY_TOTAL)} 件、销售额缺口 {GAP_AMT_TOTAL:.2f} 元、建议补货件数合计 {int(REPLEN_TOTAL)} 件。

二、分级预警
24个门店×品类单元中：正常 {GRADE_CNT['正常']} 个、关注 {GRADE_CNT['关注']} 个、预警 {GRADE_CNT['预警']} 个、紧急 {GRADE_CNT['紧急']} 个（占比 {pct6(GRADE_CNT['紧急']/24)} 为紧急）。可售率均值 {pct6(RATE_MEAN)}、样本标准差 {pct6(RATE_SD)}。门店级分级：正常 {STORE_GRADE_CNT['正常']} 家、关注 {STORE_GRADE_CNT['关注']} 家、预警 {STORE_GRADE_CNT['预警']} 家、紧急 {STORE_GRADE_CNT['紧急']} 家；品类级：奶粉、纸尿裤紧急，喂养器具预警。

三、断货与损失
15个断货SKU中14个进入补货清单，S01门店MM-2007因150件在途5/31到货可全额覆盖大促需求，暂不需补货。断货天数0~21天（S03 NP-1008为监控当日断货，已发生损失为0但仍计断货）。已发生断货损失按日均动销×断货天数×标准售价逐行复算，合计 {LOSS_TOTAL:.2f} 元。

四、缺口与补货
26行进入补货建议：P0紧急 {PRIO['P0-紧急']} 行（全部断货SKU）、P1优先 {PRIO['P1-优先']} 行（6个整改SKU缺口金额均≥3000元+2个低库存在售SKU）、P2常规 {PRIO['P2-常规']} 行（4个低库存在售SKU）。销售额缺口合计 {GAP_AMT_TOTAL:.2f} 元；最大单行缺口为 S06 NP-1002（缺货件数117件、缺口金额约7.0万元）。

五、根因与事件
33条事件=断货进行中15+整改进行中6+补货预警6+已恢复6。断货/整改进行中21条根因分布：供应商断货4、门店补货延迟4、系统状态异常3、商品信息整改3、仓储盘点差异2、大促备货不足2、价格活动整改3。6条已恢复事件对应SKU当前均可售，不计入口径。

六、交付要求
交付物须保留192行逐项复算（应售/可售/断货/整改标记、断货天数、损失、需求、可覆盖、缺口、补货、优先级）、24个门店×品类单元汇总与三级预警、33条事件核验、26行补货建议清单及全部勾稽校验；所有计数、金额、占比勾稽差为0。"""

steps=[
 "锁定口径：以2026-05-29为监控截止日，大促周期2026-06-18至2026-07-07共20天；应售/可售/断货/整改判定、损失与缺口公式、预警阈值、补货优先级以附件01/05为准。",
 "判定SKU状态：逐行核对系统状态、库存与在途，判定应售标记（排除已停售/未上架）、可售标记（在售有货或预售中）、断货标记（在售零库存或缺货）、整改标记（下架整改），复算断货天数。",
 "复算损失与大促缺口：按日均动销×断货天数×标准售价计算已发生损失；按动销×20天×增幅系数计算大促需求，按动销×(20+安全天数)×增幅系数计算含安全需求，以可售现货+在途×到货覆盖系数得出可覆盖件数，进而得出缺货件数、销售额缺口与建议补货件数。",
 "分级预警与补货排序：按可售率≥98%/≥95%/≥90%/<90%对门店×品类单元分级；按断货P0、缺口金额≥3000元P1、其余P2输出补货优先级与建议动作。",
 "归集事件根因：将33条事件按类型（断货/整改/补货预警/已恢复）与状态归集，核对进行中断货整改事件与SKU标记一一对应，输出根因分类分布；已恢复事件仅作历史参照。",
 "编制报告与闭合：输出逐项复算、门店×品类汇总、事件核验、补货建议清单与勾稽校验；复核192行、184应售、24单元、33事件、26补货行及全部金额勾稽差为0。",
]

rubrics=[
 ["可售率口径计算正确","24个门店×品类单元均须给出应售/可售/断货/整改计数与可售率、断货率；全店应售184、可售163、断货15、整改6、可售率88.586957%、断货率8.152174%","可售率是专项监控核心指标，分母口径决定全部下游结论","附件01口径规则、附件02快照、交付物SKU逐项复算/门店品类汇总","可售率=可售/应售，断货率=断货/应售，容差±0.000001","允许调整单元排列，但四级（门店×品类/门店/品类/全店）口径必须一致","把已停售/未上架计入分母、把下架整改计入断货或漏算预售中可售——口径错误"],
 ["可售SKU判定与状态过滤正确","在售且库存>0或预售中计可售；下架整改计入分母但不计可售也不计断货；已停售4行、未上架4行完全排除","状态过滤是本题第一道门禁，直接影响分母与可售率","附件02系统状态字段、交付物SKU逐项复算P~S列","应售184=可售163+断货15+整改6；排除8；容差±0","允许合并展示状态，但五种状态的归类必须可追溯","把预售中当缺货、把整改当断货、或把停售计入分母——状态过滤失败"],
 ["断货SKU识别与断货率统计正确","15个断货SKU=在售零库存8行+缺货状态7行；含S03 NP-1008断货当日监控（断货天数0）边界；断货率8.152174%","断货识别须覆盖两类触发形态与时间边界","附件02库存/状态/断货开始日、交付物SKU逐项复算R/T列","断货15行、断货天数0~21天、合计131天；容差±0","允许按门店或品类分组展示，但SKU级清单不得遗漏","漏掉在售零库存行、把断货当日误判为非断货或断货天数算错——断货识别失败"],
 ["断货损失估算正确","已发生损失=日均动销×断货天数×标准售价，逐行ROUND_HALF_UP两位；合计见stats实算值","损失估算是大促前损失量化的核心，须逐行可复算","附件02动销/断货开始日、附件04售价、交付物SKU逐项复算U列","15行损失合计以stats.json为准，金额容差±0.01","允许按门店/品类汇总展示，但逐行公式口径不得改变","用月均动销、漏乘断货天数或舍入错误——损失估算失败"],
 ["分级预警判定正确","门店×品类24单元按≥98%/≥95%/≥90%/<90%分级：正常10、紧急14（8个SKU/单元使关注与预警区间在单元级不可达）；门店级正常1、关注1、预警2、紧急4；品类级奶粉/纸尿裤紧急、喂养预警","分级预警决定处置优先级，阈值边界必须严格","附件05预警规则、交付物门店品类汇总N列","门店×品类计数10/0/0/14合计24，占比41.666667%/0%/0%/58.333333%；门店级计数1/1/2/4合计8；容差±0","允许增加门店级/品类级分级，但门店×品类单元阈值不得改变","阈值用错（如95%作紧急线）、单元重叠计数或等级与可售率不符——预警判定失败"],
 ["大促缺口与补货测算正确","大促需求=动销×20×增幅系数；含安全需求=动销×(20+安全天数)×增幅系数；可覆盖=可售现货+在途×到货覆盖系数（MAX(0,MIN(1,(大促结束-到货日+1)/20))）；缺货件数=MAX(0,需求-可覆盖)；销售额缺口=缺货件数×售价","缺口测算是补货建议的量化基础，覆盖系数处理到货时点","附件01口径、附件04参数、交付物SKU逐项复算V~AB列","缺货件数合计、销售额缺口合计、建议补货件数合计以stats.json为准，容差±0","允许先算日需求再折算，但公式口径与到货覆盖系数不得改变","到货覆盖系数漏除首尾日、预售中误算缺口或在途全额覆盖——缺口测算失败"],
 ["补货优先级与建议输出正确","建议补货件数=MAX(0,含安全需求-可覆盖)；26行清单=P0紧急14+P1优先8+P2常规4；S01 MM-2007断货但在途150件足额覆盖，不进清单","优先级把缺口转化为可执行调拨指令","附件05优先级规则、交付物缺口与补货建议","P0=14、P1=8、P2=4、清单26行；容差±0","允许调整清单排序，但优先级判定规则不得改变","断货行漏判P0、整改行误判P2或把无需补货行列入清单——补货输出失败"],
 ["根因分类与事件核验正确","33条事件=断货15+整改6+补货预警6+已恢复6；进行中断货整改21条根因分布：供应商断货4/门店补货延迟4/系统状态异常3/商品信息整改3/仓储盘点差异2/大促备货不足2/价格活动整改3","根因分类把缺口转化为责任归属，已恢复事件不得计入","附件03事件台账、交付物断货事件核验/监控说明","计入标记合计21；根因分布合计21；容差±0","允许合并同类根因，但事件类型与状态过滤不得改变","把已恢复事件计入断货、根因张冠李戴或事件与SKU标记不一致——根因核验失败"],
 ["统计闭合、舍入与精度正确","192=184+8；184=163+15+6；24单元应售合计184；33=15+6+6+6；26=14+8+4；分组汇总=明细合计=报告合计，勾稽差全为0；金额2位、百分比6位","专项报告必须可复算，勾稽差与精度直接影响大促调度可信度","附件05闭合口径、交付物勾稽校验/监控结论总览","全部校验项结果=通过；占比以0.000000%呈现；金额容差±0.01","允许增加校验项，但不得改变分母、精度或互斥分类","百分比只留2位、勾稽差非零或类别重叠——统计错误"],
 ["大促冲刺专项监控报告完整性（加分项）","报告须覆盖：可售率四级口径、状态过滤判例（预售可售/整改不计断货/断货当日边界）、断货损失、三级预警、缺口与补货优先级、根因分类、勾稽闭合，并给出至少1条基于实算结果的冲刺建议（如优先保障S06 NP-1002约7.0万元缺口、48小时内处置14个紧急门店×品类单元）","加分项考察把监控底稿转化为大促作战决策的能力","交付物监控结论总览、门店品类汇总、缺口与补货建议、断货事件核验","建议须引用具体门店/SKU/金额/单元数，不得为空泛表述","允许其他等价洞察，如按到货覆盖系数重排补货批次或复盘系统状态异常3起","只复述结论无数据支撑、遗漏断货当日边界或建议绕过P0直接常规补货——不构成加分"],
]

spec={
 "tid":TID,"s2":"门店日常经营工作流","s3":"监控门店商品可售率","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴零售门店运营与商品可售率管理经验，主导过618/双11大促前重点品类可售率冲刺监控；熟悉可售SKU口径判定、断货识别与损失估算、分级预警、缺口测算与紧急补货编排；能够把门店×SKU级台账转化为可审计、可复算、可执行的大促专项监控报告。",
 "prompt":prompt,
 "attach_list":"附件01_专项任务书与口径规则.xlsx；附件02_门店SKU可售快照.xlsx；附件03_断货与整改事件台账.xlsx；附件04_SKU参数与品类参数.xlsx；附件05_预警分级与统计闭合口径.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为大促前重点品类可售率专项不是单表状态检查。附件01固化可售/断货/整改口径、损失与缺口公式、预警阈值、补货优先级与统计闭合要求；附件02提供8店×24SKU共192行的系统状态、库存、在途、到货日、断货开始日与日均动销，以及门店动销系数主数据；附件03提供33条断货/整改/补货预警/已恢复事件及根因、责任方；附件04提供24个SKU的标准售价与品类增幅系数、安全库存天数；附件05固化预警分级阈值与闭合口径。缺任一附件，可售率分母、断货损失、大促缺口、补货优先级或事件闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"大促前重点品类可售率冲刺监控报告.xlsx（deliverables/，7个工作表：监控结论总览/SKU逐项复算/门店品类汇总/断货事件核验/缺口与补货建议/勾稽校验/监控说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出监控边界、参数与全部KPI；SKU逐项复算保留192行×30列的状态标记、断货天数、损失、需求、可覆盖、缺口、补货与优先级；门店品类汇总给出24单元+门店/品类/总计三级口径与预警分级；断货事件核验保留33条事件的类型/状态/根因分布与SKU标记核对；缺口与补货建议给出26行清单、优先级与建议动作；勾稽校验闭合全部计数与金额；说明表保存SKU/门店/品类参数与事件快照。该底稿是大促备货调度与门店补货指令的执行依据，压缩会丢失证据链。",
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
created: {TODAY}
updated: {TODAY}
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

棉朵BloomBaby 618大促前重点品类可售率冲刺专项。监控截止日2026-05-29，大促周期2026-06-18至2026-07-07（20天）。对象为8家重点门店×3个大促重点品类（奶粉/纸尿裤/喂养器具）×24个SKU共192行，以及33条断货/整改/补货预警/已恢复事件。任务链路为状态判定与过滤→可售率/断货率分级预警→断货损失估算→大促缺口与补货测算→根因分类→勾稽闭合。

## 与同波其他题区隔

- 本题只做**大促前重点品类可售率专项监控**（奶粉/纸尿裤/喂养器具24个SKU），不做全量SKU周度监控（同波T1全量日常场景）。
- 核心证据是SKU级状态快照、断货/整改/补货预警事件台账、品类增幅与安全库存参数。
- 输出含四级可售率口径、三级预警分级、断货损失、大促缺口、P0/P1/P2补货优先级与根因分类。
- 与销售目标达成、客流转化、运营任务调整、经营异常识别等同波题目均不重叠。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`，合成能力串 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 行数：8店×24SKU={len(ROWS)}行；应售{YING}、可售{KEYOU}、断货{DUAN}、整改{ZHENG}、排除{EXCL}。
- 全店可售率 {pct6(KEYOU/YING)}、断货率 {pct6(DUAN/YING)}。
- 断货天数：最小{min(OOS_DAYS)}天、最大{max(OOS_DAYS)}天、合计{sum(OOS_DAYS)}天；S03 NP-1008断货当日监控。
- 损失：已发生断货损失合计 {LOSS_TOTAL:.2f} 元。
- 大促缺口：缺货件数 {int(GAP_QTY_TOTAL)} 件、销售额缺口 {GAP_AMT_TOTAL:.2f} 元、建议补货 {int(REPLEN_TOTAL)} 件。
- 补货清单：{len(GAP_ROWS)}行=P0 {PRIO['P0-紧急']}+P1 {PRIO['P1-优先']}+P2 {PRIO['P2-常规']}；S01 MM-2007断货但在途足额覆盖不进清单。
- 预警：24单元=正常{GRADE_CNT['正常']}/关注{GRADE_CNT['关注']}/预警{GRADE_CNT['预警']}/紧急{GRADE_CNT['紧急']}；可售率均值{pct6(RATE_MEAN)}、标准差{pct6(RATE_SD)}。
- 事件：33条=断货15+整改6+预警6+已恢复6；进行中断货整改21条根因分布已闭合。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_专项任务书与口径规则.xlsx、附件02_门店SKU可售快照.xlsx、附件03_断货与整改事件台账.xlsx、附件04_SKU参数与品类参数.xlsx、附件05_预警分级与统计闭合口径.xlsx
- `deliverables/`（1）：大促前重点品类可售率冲刺监控报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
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
created: {TODAY}
updated: {TODAY}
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
| 场景 | 618大促前重点品类可售率冲刺专项：8店×24SKU可售率口径、断货损失、分级预警、缺口与补货、根因分类 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：可售率口径计算、可售SKU判定与状态过滤、断货SKU识别与断货率统计、断货损失估算与分级预警、根因分类与补货整改建议输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 监控截止日：2026-05-29；大促周期：2026-06-18至2026-07-07（20天，距监控日20天）。
- 对象：8家重点门店（上海/北京/广州/成都/杭州/深圳/南京/武汉）×3个大促重点品类（奶粉/纸尿裤/喂养器具）×24个SKU=192行。
- 事件：33条=断货进行中15+整改进行中6+补货预警6+已恢复6。
- 口径：应售=在售/预售中/缺货/下架整改；可售=在售有货或预售中；断货=在售零库存或缺货；停售/未上架排除。
- 损失：日均动销×断货天数×标准售价；大促需求=动销×20×增幅系数；可覆盖=现货+在途×到货覆盖系数。
- 预警：可售率≥98%正常/≥95%关注/≥90%预警/<90%紧急；补货优先级断货P0、缺口≥3000元P1、其余P2。

## 与同波题目的实质区隔

本题是「监控门店商品可售率」P1题的**大促前重点品类专项**变体，与同波T1全量日常周度监控区隔：本题只覆盖奶粉/纸尿裤/喂养器具24个SKU的618冲刺窗口，不做全量SKU、不做周度常态监控；核心交付是缺口清单与紧急补货建议，而非日常巡检报告。与销售目标达成（客流×转化×客单三因子）、客流转化监控、运营任务调整、经营异常识别各题均不重叠。

## 关键数字（stats.json实算）

- 行数与标记：{len(ROWS)}行；应售{YING}、可售{KEYOU}、断货{DUAN}、整改{ZHENG}、排除{EXCL}；闭合差{CLOSURE_DIFFS['flag_cover']}。
- 比率：可售率{pct6(KEYOU/YING)}、断货率{pct6(DUAN/YING)}。
- 断货：{DUAN}个SKU、断货天数{min(OOS_DAYS)}~{max(OOS_DAYS)}天（合计{sum(OOS_DAYS)}天）；判例：S03 NP-1008断货当日监控、S01 MM-2007在途足额覆盖。
- 损失与缺口：已发生损失{LOSS_TOTAL:.2f}元；大促缺货{int(GAP_QTY_TOTAL)}件、销售额缺口{GAP_AMT_TOTAL:.2f}元、建议补货{int(REPLEN_TOTAL)}件。
- 补货清单：{len(GAP_ROWS)}行=P0 {PRIO['P0-紧急']}+P1 {PRIO['P1-优先']}+P2 {PRIO['P2-常规']}。
- 预警：24单元=正常{GRADE_CNT['正常']}/关注{GRADE_CNT['关注']}/预警{GRADE_CNT['预警']}/紧急{GRADE_CNT['紧急']}；门店级{STORE_GRADE_CNT}；品类级{CAT_GRADE_CNT}。
- 事件：33条=断货15+整改6+预警6+已恢复6；根因分布{dict(ROOT_CNT)}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_专项任务书与口径规则.xlsx、附件02_门店SKU可售快照.xlsx、附件03_断货与整改事件台账.xlsx、附件04_SKU参数与品类参数.xlsx、附件05_预警分级与统计闭合口径.xlsx
- deliverables/：大促前重点品类可售率冲刺监控报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"monitor_date":MONITOR.isoformat(),"campaign_start":CAMPAIGN_START.isoformat(),
 "campaign_end":CAMPAIGN_END.isoformat(),"campaign_days":CAMPAIGN_DAYS,"days_to_campaign":DAYS_TO_CAMPAIGN,
 "sku_rows":[{ "store":r["store"],"sku":r["sku"],"name":r["name"],"cat":r["cat"],"status":r["status"],"stock":r["stock"],
   "transit":r["transit"],"arrival":r["arrival"].isoformat(),"oos_start":r["oos_start"].isoformat(),"vel":r["vel"],
   "yingou":r["yingou"],"keyou":r["keyou"],"duanhuo":r["duanhuo"],"zhenggai":r["zhenggai"],"oos_days":r["oos_days"],
   "loss":r["loss"],"demand":r["demand"],"demand_safe":r["demand_safe"],"ratio":r["ratio"],"transit_eff":r["transit_eff"],
   "cover":r["cover"],"gap_qty":r["gap_qty"],"gap_amt":r["gap_amt"],"replen":r["replen"],"priority":r["priority"]} for r in ROWS],
 "events":[{"id":e[0],"store":e[1],"sku":e[2],"type":e[3],"status":e[4],"start":e[5].isoformat(),"eta":e[6].isoformat(),"root":e[7],"owner":e[9]} for e in EVENTS],
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","yingou":YING,"keyou":KEYOU,"duanhuo":DUAN,"zhenggai":ZHENG,"loss_total":LOSS_TOTAL,"gap_amt_total":GAP_AMT_TOTAL,"replenish_total":REPLEN_TOTAL,"priority":dict(PRIO),"grades":dict(GRADE_CNT)},ensure_ascii=False))
