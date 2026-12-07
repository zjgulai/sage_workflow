#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037530175590163 2027Q1季度滚动区域履约需求预测。"""
import json, math, os, re, statistics, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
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

TID = "7709037530175590163"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 12, 31)
FORECAST_YEAR = 2027
FORECAST_MONTHS = [1, 2, 3]
MONTH_DAYS = {1: 31, 2: 28, 3: 31}
CONFIDENCE_THRESHOLD = 0.70
BASE_WEIGHTS = {10: 0.20, 11: 0.30, 12: 0.50}
ANALOG_WEIGHTS = {"R05": 0.60, "R04": 0.40}
COLD_SCALE = 0.72
COLD_UNCERTAINTY_MULT = 1.25
REVIEW_PERIOD_DAYS = 7
SERVICE_Z = 1.65
CADENCE = {1: 0.40, 2: 0.35, 3: 0.25}
HIGH_UTILIZATION_THRESHOLD = 0.90
MAX_TRANSFER_LEADTIME = 5
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def rhu(x, nd=0):
    quantum = Decimal(1).scaleb(-int(nd))
    return float(Decimal(str(x)).quantize(quantum, rounding=ROUND_HALF_UP))
def rhu_int(x): return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
def pct6(x): return f"{float(x)*100:.6f}%"
def dim(y, m): return date(y + (m == 12), m % 12 + 1, 1) - date(y, m, 1)
def days_in_month(y, m): return (dim(y, m)).days

REGIONS = [
    {"id":"R01","name":"华东区","warehouse":"W01上海青浦仓","launch":"成熟区域","inbound_capacity":10000},
    {"id":"R02","name":"华南区","warehouse":"W02广州黄埔仓","launch":"成熟区域","inbound_capacity":9000},
    {"id":"R03","name":"华北区","warehouse":"W03北京通州仓","launch":"成熟区域","inbound_capacity":8500},
    {"id":"R04","name":"华中区","warehouse":"W04武汉江夏仓","launch":"成熟区域","inbound_capacity":8000},
    {"id":"R05","name":"西南区","warehouse":"W05成都双流仓","launch":"成熟区域","inbound_capacity":7500},
    {"id":"R06","name":"东北区","warehouse":"W06沈阳浑南仓","launch":"2025-07扩区","inbound_capacity":4500},
    {"id":"R07","name":"西北新区","warehouse":"W07西安沣东仓","launch":"2027-01冷启动","inbound_capacity":4300},
]
REGION = {r["id"]:r for r in REGIONS}
REGION_IDS = [r["id"] for r in REGIONS]
CATEGORIES = [
    {"id":"C01","name":"纸尿裤","unit":"包","casepack":12,"coverage_days":21},
    {"id":"C02","name":"婴儿湿巾","unit":"包","casepack":24,"coverage_days":18},
    {"id":"C03","name":"棉柔巾","unit":"包","casepack":24,"coverage_days":18},
    {"id":"C04","name":"婴童睡袋","unit":"件","casepack":6,"coverage_days":24},
]
CATEGORY = {c["id"]:c for c in CATEGORIES}
CATEGORY_IDS = [c["id"] for c in CATEGORIES]
COMBOS = [(r,c) for r in REGION_IDS for c in CATEGORY_IDS]

BASE_MONTHLY = {
"R01":{"C01":2600,"C02":1900,"C03":1500,"C04":420},
"R02":{"C01":2200,"C02":1650,"C03":1350,"C04":380},
"R03":{"C01":2000,"C02":1480,"C03":1200,"C04":360},
"R04":{"C01":1600,"C02":1200,"C03":1000,"C04":300},
"R05":{"C01":1450,"C02":1080,"C03":900,"C04":270},
"R06":{"C01":780,"C02":600,"C03":500,"C04":150},
}
BASE_COEF = {
"C01":[1.06,.92,1.03,.98,1.00,1.01,.96,.97,1.00,1.02,1.04,1.05],
"C02":[1.04,.94,1.02,.99,1.01,1.03,1.02,1.02,1.00,.98,1.01,1.03],
"C03":[1.05,.93,1.02,.98,1.00,1.01,.98,.99,1.00,1.01,1.03,1.04],
"C04":[1.18,.96,1.05,.88,.78,.70,.65,.68,.82,1.02,1.12,1.20],
}
REGION_OFFSET = {"R01":0.00,"R02":-0.01,"R03":0.02,"R04":0.00,"R05":0.01,"R06":0.04,"R07":0.01}
CONFIDENCE = {"R01":0.92,"R02":0.90,"R03":0.88,"R04":0.86,"R05":0.84,"R06":0.58,"R07":0.50}

# 季节系数矩阵。R07 为冷启动区域，原始系数由 R05/R04 类比合成。
COEF = {}
COEFF_ROWS = []
for r in REGION_IDS:
    for c in CATEGORY_IDS:
        for m in range(1,13):
            if r == "R07":
                raw = sum(ANALOG_WEIGHTS[a] * (BASE_COEF[c][m-1] + REGION_OFFSET[a]) for a in ("R05","R04"))
                note = "R05权重0.60+R04权重0.40"
            else:
                raw = BASE_COEF[c][m-1] + REGION_OFFSET[r]
                note = "本区域历史季节系数"
            raw = round(raw, 4)
            COEF[(r,c,m)] = raw
            if r == "R07": support = 0
            elif r == "R06" and m <= 6: support = 1
            else: support = 2
            COEFF_ROWS.append({
                "region":r,"category":c,"month":m,"raw_coef":raw,"confidence":CONFIDENCE[r],
                "support_count":support,"cold_start":1 if r == "R07" else 0,"source_note":note,
            })
assert len(COEFF_ROWS) == 7*4*12

# 历史常规需求台账。该台账已剔除平台大促脉冲订单，只保留常规履约需求。
HISTORY = {}
HISTORY_ROWS = []
for r in BASE_MONTHLY:
    for c in CATEGORY_IDS:
        for y in (2025, 2026):
            for m in range(1,13):
                if r == "R06" and (y,m) < (2025,7):
                    continue
                idx = (y-2025)*12 + m - 1
                noise = 1 + 0.07*math.sin((idx + REGION_IDS.index(r)*2 + CATEGORY_IDS.index(c))*1.7) + 0.03*math.cos((idx*1.3 + CATEGORY_IDS.index(c)))
                growth = 1 + 0.004*idx
                units = rhu_int(BASE_MONTHLY[r][c]/30 * days_in_month(y,m) * COEF[(r,c,m)] * growth * noise)
                row = {"region":r,"category":c,"year":y,"month":m,"days":days_in_month(y,m),"units":units,
                       "demand_type":"常规基线","big_promo_excluded":"是"}
                HISTORY[(r,c,y,m)] = row
                HISTORY_ROWS.append(row)
assert len(HISTORY_ROWS) == 5*4*24 + 4*18

# 基线：2026-10/11/12 去季节化日需求，权重0.20/0.30/0.50。
BASELINE = {}
for r in BASE_MONTHLY:
    for c in CATEGORY_IDS:
        BASELINE[(r,c)] = sum(BASE_WEIGHTS[m] * (HISTORY[(r,c,2026,m)]["units"] / days_in_month(2026,m) / COEF[(r,c,m)]) for m in (10,11,12))
for c in CATEGORY_IDS:
    BASELINE[("R07",c)] = sum(ANALOG_WEIGHTS[a] * BASELINE[(a,c)] for a in ("R05","R04")) * COLD_SCALE

# 波动率输入：近12个月去季节化日需求样本波动，并设最低波动率；R07由类比区域放大。
VOLATILITY = {}
for r in BASE_MONTHLY:
    for c in CATEGORY_IDS:
        arr = [HISTORY[(r,c,y,m)]["units"] / days_in_month(y,m) / COEF[(r,c,m)]
               for y in (2025,2026) for m in range(1,13) if (r,c,y,m) in HISTORY][-12:]
        floor_rate = 0.14 if r == "R06" else 0.08
        VOLATILITY[(r,c)] = round(max(statistics.stdev(arr), BASELINE[(r,c)]*floor_rate), 4)
for c in CATEGORY_IDS:
    analog = sum(ANALOG_WEIGHTS[a] * VOLATILITY[(a,c)] for a in ("R05","R04")) * COLD_UNCERTAINTY_MULT
    VOLATILITY[("R07",c)] = round(max(analog, BASELINE[("R07",c)]*0.12), 4)

# 库存输入。on_hand+confirmed_inbound-quality_hold 构成期初可用库存。
INV_INPUT = {
("R01","C01"):(2500,0,0),("R01","C02"):(1370,0,20),("R01","C03"):(1100,0,0),("R01","C04"):(430,0,0),
("R02","C01"):(1700,0,0),("R02","C02"):(1550,0,0),("R02","C03"):(850,0,30),("R02","C04"):(350,0,0),
("R03","C01"):(1380,120,0),("R03","C02"):(980,0,0),("R03","C03"):(760,0,0),("R03","C04"):(390,0,0),
("R04","C01"):(1700,100,0),("R04","C02"):(950,0,0),("R04","C03"):(1150,0,0),("R04","C04"):(290,0,0),
("R05","C01"):(1120,0,0),("R05","C02"):(820,0,0),("R05","C03"):(650,0,0),("R05","C04"):(326,24,0),
("R06","C01"):(330,0,20),("R06","C02"):(360,0,0),("R06","C03"):(300,0,0),("R06","C04"):(80,0,0),
("R07","C01"):(0,0,0),("R07","C02"):(0,0,0),("R07","C03"):(0,0,0),("R07","C04"):(0,0,0),
}
LEADTIME = {"R01":6,"R02":6,"R03":7,"R04":6,"R05":7,"R06":8,"R07":8}
INVENTORY_ROWS = []
for r,c in COMBOS:
    onhand,inbound,hold = INV_INPUT[(r,c)]
    INVENTORY_ROWS.append({
        "region":r,"region_name":REGION[r]["name"],"warehouse":REGION[r]["warehouse"],"category":c,"category_name":CATEGORY[c]["name"],
        "on_hand":onhand,"confirmed_inbound":inbound,"quality_hold":hold,"casepack":CATEGORY[c]["casepack"],
        "leadtime_days":LEADTIME[r],"review_days":REVIEW_PERIOD_DAYS,"service_z":SERVICE_Z,
        "coverage_days":CATEGORY[c]["coverage_days"],"volatility_daily":VOLATILITY[(r,c)],
        "cold_multiplier":COLD_UNCERTAINTY_MULT if r == "R07" else 1.0,
    })
assert len(INVENTORY_ROWS) == 28

LANES = [
    {"id":"L01","source":"R01","dest":"R06","category":"C01","capacity":240,"leadtime":4,"priority":1},
    {"id":"L02","source":"R04","dest":"R07","category":"C01","capacity":360,"leadtime":5,"priority":1},
    {"id":"L03","source":"R02","dest":"R07","category":"C02","capacity":240,"leadtime":5,"priority":1},
    {"id":"L04","source":"R04","dest":"R07","category":"C03","capacity":240,"leadtime":5,"priority":2},
    {"id":"L05","source":"R05","dest":"R07","category":"C04","capacity":60,"leadtime":4,"priority":1},
    {"id":"L06","source":"R03","dest":"R06","category":"C04","capacity":48,"leadtime":3,"priority":2},
]

# 预测：置信度达阈值直接用常规季节系数；不足阈值按置信度向1收缩；不启用大促脉冲系数。
FORECAST_ROWS = []
FORECAST = {}
ADJ_COEF = {}
for r,c in COMBOS:
    for m in FORECAST_MONTHS:
        raw = COEF[(r,c,m)]
        conf = CONFIDENCE[r]
        adj = raw if conf >= CONFIDENCE_THRESHOLD else 1 + conf*(raw-1)
        units = rhu_int(BASELINE[(r,c)] * MONTH_DAYS[m] * adj)
        method = "冷启动类比" if r == "R07" else ("低置信收缩" if conf < CONFIDENCE_THRESHOLD else "常规系数")
        row = {"region":r,"region_name":REGION[r]["name"],"warehouse":REGION[r]["warehouse"],"category":c,"category_name":CATEGORY[c]["name"],
               "year":FORECAST_YEAR,"month":m,"month_label":f"{FORECAST_YEAR}-{m:02d}","days":MONTH_DAYS[m],
               "cold_start":1 if r == "R07" else 0,"baseline_daily":BASELINE[(r,c)],"raw_coef":raw,"confidence":conf,
               "adjusted_coef":adj,"forecast_units":units,"forecast_daily":units/MONTH_DAYS[m],"method":method,
               "coef_shrinkage":raw-adj}
        FORECAST_ROWS.append(row); FORECAST[(r,c,m)] = units; ADJ_COEF[(r,c,m)] = adj
assert len(FORECAST_ROWS) == 28*3

# 安全库存与期初覆盖缺口。
COVERAGE_ROWS = []
COVERAGE = {}
for inv in INVENTORY_ROWS:
    r,c = inv["region"],inv["category"]
    available = inv["on_hand"] + inv["confirmed_inbound"] - inv["quality_hold"]
    safety = rhu_int(inv["service_z"] * inv["volatility_daily"] * math.sqrt(inv["leadtime_days"] + inv["review_days"]) * inv["cold_multiplier"])
    jan_units = FORECAST[(r,c,1)]
    jan_daily = jan_units / MONTH_DAYS[1]
    coverage_exact = jan_daily * inv["coverage_days"]
    target = rhu_int(coverage_exact + safety)
    gap = max(target-available,0)
    surplus = max(available-target,0)
    row = dict(inv)
    row.update({"available":available,"safety_stock":safety,"jan_forecast":jan_units,"jan_daily":jan_daily,
                "coverage_exact":coverage_exact,"opening_target":target,"coverage_gap":gap,"transferable_surplus":surplus,
                "opening_cover_days":available/jan_daily if jan_daily else 0,
                "coverage_status":"缺口" if gap > 0 else ("偏紧" if available/jan_daily < inv["coverage_days"]*1.2 else "充足")})
    COVERAGE_ROWS.append(row); COVERAGE[(r,c)] = row

TRANSFER_ROWS = []
TRANSFER_IN = {combo:0 for combo in COMBOS}
TRANSFER_OUT = {combo:0 for combo in COMBOS}
for lane in LANES:
    src,dst,c = lane["source"],lane["dest"],lane["category"]
    gap = COVERAGE[(dst,c)]["coverage_gap"]
    surplus = COVERAGE[(src,c)]["transferable_surplus"]
    raw = min(gap,surplus,lane["capacity"])
    casepack = CATEGORY[c]["casepack"]
    qty = math.floor(raw/casepack)*casepack
    residual = gap - qty
    if qty == 0:
        reason = "来源盈余不足整箱" if surplus < casepack else ("需求缺口不足整箱" if gap < casepack else "线路能力或整箱限制")
    elif raw == lane["capacity"]:
        reason = "线路能力封顶"
    elif raw == surplus:
        reason = "来源盈余封顶"
    else:
        reason = "需求缺口封顶"
    row = dict(lane)
    row.update({"source_warehouse":REGION[src]["warehouse"],"dest_warehouse":REGION[dst]["warehouse"],"category_name":CATEGORY[c]["name"],
                "dest_gap":gap,"source_surplus":surplus,"raw_transferable":raw,"casepack":casepack,"transfer_qty":qty,
                "residual_gap":residual,"utilization":qty/lane["capacity"] if lane["capacity"] else 0,
                "binding_reason":reason,"leadtime_status":"满足" if lane["leadtime"] <= MAX_TRANSFER_LEADTIME else "超时",
                "active_flag":1 if qty > 0 else 0})
    TRANSFER_ROWS.append(row)
    TRANSFER_OUT[(src,c)] += qty; TRANSFER_IN[(dst,c)] += qty

# 季度外部补货：季度需求+期末目标库存-期初可用-净调拨，再按整箱向上取整。
REPLEN_ROWS = []
REPLEN = {}
for cov in COVERAGE_ROWS:
    r,c = cov["region"],cov["category"]
    qdemand = sum(FORECAST[(r,c,m)] for m in FORECAST_MONTHS)
    mar_units = FORECAST[(r,c,3)]
    mar_daily = mar_units / MONTH_DAYS[3]
    end_target = rhu_int(mar_daily*cov["coverage_days"] + cov["safety_stock"])
    tin,tout = TRANSFER_IN[(r,c)],TRANSFER_OUT[(r,c)]
    avail_after = cov["available"] + tin - tout
    raw_need = qdemand + end_target - avail_after
    order_qty = math.ceil(max(raw_need,0)/cov["casepack"])*cov["casepack"]
    projected_end = avail_after + order_qty - qdemand
    slack = projected_end - end_target
    jan_qty = rhu_int(order_qty*CADENCE[1])
    feb_qty = rhu_int(order_qty*CADENCE[2])
    mar_qty = order_qty - jan_qty - feb_qty
    row = {"region":r,"warehouse":cov["warehouse"],"category":c,"category_name":cov["category_name"],
           "quarter_demand":qdemand,"opening_available":cov["available"],"transfer_in":tin,"transfer_out":tout,
           "available_after_transfer":avail_after,"march_forecast":mar_units,"march_daily":mar_daily,
           "coverage_days":cov["coverage_days"],"safety_stock":cov["safety_stock"],"ending_target":end_target,
           "raw_need":raw_need,"casepack":cov["casepack"],"order_qty":order_qty,"projected_end":projected_end,
           "ending_slack":slack,"replenishment_status":"闭合" if slack >= 0 else "缺口",
           "jan_replenishment":jan_qty,"feb_replenishment":feb_qty,"mar_replenishment":mar_qty,
           "cadence_diff":order_qty-(jan_qty+feb_qty+mar_qty),"casepack_remainder":order_qty % cov["casepack"],
           "casepack_status":"闭合" if order_qty % cov["casepack"] == 0 else "未闭合",
           "cadence_status":"闭合" if order_qty-(jan_qty+feb_qty+mar_qty) == 0 else "差异"}
    assert mar_qty >= 0
    REPLEN_ROWS.append(row); REPLEN[(r,c)] = row

CAPACITY_ROWS = []
for region in REGIONS:
    r = region["id"]
    for m in FORECAST_MONTHS:
        planned = sum(REPLEN[(r,c)][{1:"jan_replenishment",2:"feb_replenishment",3:"mar_replenishment"}[m]] for c in CATEGORY_IDS)
        util = planned / region["inbound_capacity"]
        status = "超载" if util > 1 else ("临界" if util >= HIGH_UTILIZATION_THRESHOLD else "通过")
        CAPACITY_ROWS.append({"region":r,"warehouse":region["warehouse"],"month":m,"planned":planned,
                              "capacity":region["inbound_capacity"],"utilization":util,"status":status,
                              "action":"拆分到货批次并启用临时收货口" if status != "通过" else "按常规节奏收货"})

# 汇总指标，全部由上面的明细实算。
TOTAL_FORECAST = sum(FORECAST.values())
MONTH_FORECAST = {m:sum(FORECAST[(r,c,m)] for r,c in COMBOS) for m in FORECAST_MONTHS}
REGION_QUARTER_FORECAST = {r:sum(FORECAST[(r,c,m)] for c in CATEGORY_IDS for m in FORECAST_MONTHS) for r in REGION_IDS}
CATEGORY_QUARTER_FORECAST = {c:sum(FORECAST[(r,c,m)] for r in REGION_IDS for m in FORECAST_MONTHS) for c in CATEGORY_IDS}
TOTAL_SAFETY = sum(x["safety_stock"] for x in COVERAGE_ROWS)
TOTAL_OPENING_TARGET = sum(x["opening_target"] for x in COVERAGE_ROWS)
TOTAL_AVAILABLE = sum(x["available"] for x in COVERAGE_ROWS)
TOTAL_GAP = sum(x["coverage_gap"] for x in COVERAGE_ROWS)
TOTAL_SURPLUS = sum(x["transferable_surplus"] for x in COVERAGE_ROWS)
TOTAL_TRANSFER = sum(x["transfer_qty"] for x in TRANSFER_ROWS)
TOTAL_RESIDUAL_AFTER_LANE = sum(x["residual_gap"] for x in TRANSFER_ROWS)
TOTAL_ORDER = sum(x["order_qty"] for x in REPLEN_ROWS)
TOTAL_PROJECTED_END = sum(x["projected_end"] for x in REPLEN_ROWS)
TOTAL_END_TARGET = sum(x["ending_target"] for x in REPLEN_ROWS)
TRANSFER_IN_TOTAL = sum(TRANSFER_IN.values()); TRANSFER_OUT_TOTAL = sum(TRANSFER_OUT.values())
ACTIVE_LANES = sum(1 for x in TRANSFER_ROWS if x["active_flag"])
LOW_CONF_ROWS = sum(1 for x in FORECAST_ROWS if x["method"] == "低置信收缩")
COLD_ROWS = sum(1 for x in FORECAST_ROWS if x["method"] == "冷启动类比")
HIGH_CAP_COUNT = sum(1 for x in CAPACITY_ROWS if x["status"] == "临界")
OVERLOAD_CAP_COUNT = sum(1 for x in CAPACITY_ROWS if x["status"] == "超载")
NEG_SLACK_COUNT = sum(1 for x in REPLEN_ROWS if x["ending_slack"] < 0)
CASEPACK_VIOLATIONS = sum(1 for x in REPLEN_ROWS if x["casepack_remainder"] != 0)
LANE_OVER_COUNT = sum(1 for x in TRANSFER_ROWS if x["transfer_qty"] > x["capacity"])
LEADTIME_VIOLATIONS = sum(1 for x in TRANSFER_ROWS if x["leadtime"] > MAX_TRANSFER_LEADTIME)
assert TRANSFER_IN_TOTAL == TRANSFER_OUT_TOTAL == TOTAL_TRANSFER
assert sum(x["cadence_diff"] for x in REPLEN_ROWS) == 0
assert NEG_SLACK_COUNT == 0 and CASEPACK_VIOLATIONS == 0 and OVERLOAD_CAP_COUNT == 0

CLOSURE_DIFFS = {
    "forecast_rows":len(FORECAST_ROWS)-28*3,
    "inventory_rows":len(INVENTORY_ROWS)-28,
    "history_rows":len(HISTORY_ROWS)-(5*4*24+4*18),
    "coefficient_rows":len(COEFF_ROWS)-7*4*12,
    "forecast_vs_replenishment":sum(x["quarter_demand"] for x in REPLEN_ROWS)-TOTAL_FORECAST,
    "transfer_conservation":TRANSFER_IN_TOTAL-TRANSFER_OUT_TOTAL,
    "cadence_total":sum(x["cadence_diff"] for x in REPLEN_ROWS),
    "casepack_total":sum(x["casepack_remainder"] for x in REPLEN_ROWS),
    "ending_stock_bridge":sum(x["ending_slack"] for x in REPLEN_ROWS)-(TOTAL_PROJECTED_END-TOTAL_END_TARGET),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, PCT6, INT = '0.00', '0.0000', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    cell = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        cell.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        cell.value = val
    if fmt: cell.number_format = fmt
    if bold: cell.font = HF if fill else Font(bold=True)
    if fill: cell.fill = fill
    cell.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return cell

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] else wb.active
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
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),
         'ABS':abs,'SQRT':math.sqrt,'CEILING':lambda value,sig: math.ceil(float(value)/float(sig))*float(sig),
         'FLOOR':lambda value,sig: math.floor(float(value)/float(sig))*float(sig),
         'MOD':lambda value,div: float(value) % float(div),'LEN':lambda value: len(excel_text(value))}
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
sheet_table(wb,"任务书",f"{ENTITY} · 2027Q1季度滚动区域履约需求预测任务书",["项目","内容"],[
 ["预测主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["预测冻结日","2026-12-31"],["预测窗口","2027-01至2027-03，季度滚动"],
 ["业务边界","无平台大促干扰的常规基线预测；大促脉冲系数固定为1.000000，不适用峰值预测"],
 ["对象","7个区域仓、4个母婴品类、28个区域×品类组合"],["输出","2027Q1区域履约需求预测与分仓补货报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[24,116])
sheet_table(wb,"预测口径",f"{ENTITY} · 基线预测与季节系数口径",["规则","执行口径","边界处理"],[
 ["基线","取2026-10/11/12常规需求，先除以当月天数和当月季节系数，再按0.20/0.30/0.50加权","不得直接平均未去季节化销量"],
 ["常规季节系数","置信度≥0.70时直接使用区域×品类×月系数","系数来源必须有支持样本"],
 ["低置信收缩","置信度<0.70时：调整系数=1+置信度×(原始系数-1)","东北区2027Q1适用"],
 ["冷启动","无历史区域以R05权重0.60、R04权重0.40类比基线，再乘0.72市场缩放","西北新区适用；季节系数置信度按0.50收缩"],
 ["大促边界","本题不启用双11、618等平台大促脉冲系数","促销系数恒为1.000000"],
 ["精度","预测、库存、补货按四舍五入取整；百分比保留6位小数","Decimal+ROUND_HALF_UP"]],[18,92,52])
sheet_table(wb,"边界规则",f"{ENTITY} · 三类边界判例处理规则",["判例","识别条件","处理规则","审计要求"],[
 ["新区域无历史数据冷启动","历史台账行数=0","类比区域加权基线×市场缩放；波动率放大1.25倍","必须披露类比来源和缩放因子"],
 ["季节系数置信度不足","置信度<0.70或支持样本不足","系数向1收缩，不得机械套用原始季节波动","必须保留原始系数与调整系数"],
 ["缺口转移分仓间调拨","目的仓覆盖缺口>0且来源仓有目标外盈余","按同品类、整箱、线路能力和时效约束调拨","必须保留残余缺口与封顶原因"]],[24,42,72,52])
wb.save(os.path.join(ATT,"附件01_季度滚动预测任务书与口径.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
hist_rows=[]
for x in HISTORY_ROWS:
    r,c = x["region"],x["category"]
    hist_rows.append([r,REGION[r]["name"],REGION[r]["warehouse"],c,CATEGORY[c]["name"],x["year"],x["month"],x["days"],x["units"],x["demand_type"],x["big_promo_excluded"]])
sheet_table(wb,"历史常规需求",f"{ENTITY} · 2025-2026历史区域常规需求台账",["区域ID","区域","仓库","品类ID","品类","年份","月份","天数","常规需求件数","需求类型","大促订单已剔除"],hist_rows,
 [10,12,18,10,14,10,8,8,14,14,14],{6:INT,7:INT,8:INT,9:INT},
 ["台账仅含常规履约需求，平台大促脉冲订单已在源系统剔除；不得在本题回补大促系数。","R06东北区自2025-07开始记账；R07西北新区无历史行。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 历史台账字段口径",["字段","说明"],[
 ["常规需求件数","按区域仓实际履约出库口径汇总，含门店直送与仓配订单"],["需求类型","全部为基础履约需求，不含大促锁峰订单"],["大促订单已剔除","源系统按大促活动标签剔除双11、618等脉冲订单"],["缺失区域","R07没有历史行不是数据缺失，而是尚未运营"]],[22,110])
wb.save(os.path.join(ATT,"附件02_历史区域常规需求台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
coef_rows=[]
for x in COEFF_ROWS:
    coef_rows.append([x["region"],REGION[x["region"]]["name"],x["category"],CATEGORY[x["category"]]["name"],x["month"],x["raw_coef"],x["confidence"],x["support_count"],x["cold_start"],x["source_note"]])
sheet_table(wb,"季节系数矩阵",f"{ENTITY} · 区域品类月度季节系数与置信度",["区域ID","区域","品类ID","品类","月份","原始季节系数","置信度","支持样本数","冷启动标记","系数来源"],coef_rows,
 [10,12,10,14,8,14,12,12,12,42],{5:INT,6:NUM4,7:NUM4,8:INT,9:INT},
 ["置信度阈值为0.70；低于阈值时必须向1收缩。R07原始系数来自R05/R04类比，不视为本地验证系数。"])
vol_rows=[]
for inv in INVENTORY_ROWS:
    vol_rows.append([inv["region"],inv["region_name"],inv["category"],inv["category_name"],inv["volatility_daily"],0.14 if inv["region"]=="R06" else (0.12 if inv["region"]=="R07" else 0.08),"近12个月去季节化日需求样本波动与政策下限取大值"])
sheet_table(wb,"需求波动率",f"{ENTITY} · 安全库存需求波动率输入",["区域ID","区域","品类ID","品类","日需求波动率","最低波动率政策","口径"],vol_rows,
 [10,12,10,14,14,14,76],{5:NUM4,6:'0.00%'})
wb.save(os.path.join(ATT,"附件03_季节系数与置信度矩阵.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
inv_rows=[]
for x in INVENTORY_ROWS:
    inv_rows.append([x["region"],x["region_name"],x["warehouse"],x["category"],x["category_name"],x["on_hand"],x["confirmed_inbound"],x["quality_hold"],x["casepack"],x["leadtime_days"],x["review_days"],x["service_z"],x["coverage_days"],x["cold_multiplier"]])
sheet_table(wb,"库存仓位",f"{ENTITY} · 期初库存、装箱与服务参数",["区域ID","区域","仓库","品类ID","品类","现有库存","确认在途","质检冻结","整箱件数","补货提前期天","复盘周期天","服务Z值","目标覆盖天","冷启动不确定倍数"],inv_rows,
 [10,12,18,10,14,12,12,12,10,12,12,10,12,14],{6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:NUM2,13:INT,14:NUM2},
 ["期初可用库存=现有库存+确认在途-质检冻结。冻结时点为2026-12-31。"])
wh_rows=[[r["id"],r["name"],r["warehouse"],r["inbound_capacity"],r["launch"]] for r in REGIONS]
sheet_table(wb,"仓库能力",f"{ENTITY} · 仓库月度入库能力",["区域ID","区域","仓库","月度入库能力件数","运营状态"],wh_rows,[10,12,18,16,18],{4:INT},
 ["W07西安沣东仓为新仓，月度入库能力低于成熟仓；临界阈值为90.000000%。"])
wb.save(os.path.join(ATT,"附件04_库存仓位与履约约束.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"补货节奏",f"{ENTITY} · 常规季度滚动分仓补货节奏",["月份","补货比例","下单窗口","节奏说明"],[
 ["2027-01",0.40,"2026-12-31至2027-01-05","季度首月前置40%，覆盖提前期与安全库存重建"],
 ["2027-02",0.35,"2027-01-25至2027-02-03","次月常规补货35%，无大促脉冲加成"],
 ["2027-03",0.25,"2027-02-24至2027-03-03","季末补货25%，保持季度滚动"],],[14,12,28,82],{2:PCT6},
 ["比例合计100.000000%；本题不使用大促峰值前置比例。"])
lane_rows=[]
for x in LANES:
    lane_rows.append([x["id"],x["source"],REGION[x["source"]]["warehouse"],x["dest"],REGION[x["dest"]]["warehouse"],x["category"],CATEGORY[x["category"]]["name"],x["capacity"],x["leadtime"],x["priority"],"启用"])
sheet_table(wb,"调拨线路",f"{ENTITY} · 覆盖缺口分仓调拨线路",["线路ID","来源区域","来源仓","目的区域","目的仓","品类ID","品类","线路能力件数","运输时效天","优先级","状态"],lane_rows,
 [10,10,18,10,18,10,14,14,12,10,10],{8:INT,9:INT,10:INT},
 ["调拨量=min(目的仓覆盖缺口,来源仓目标外盈余,线路能力)，再按品类整箱向下取整。"])
sheet_table(wb,"约束矩阵",f"{ENTITY} · 履约约束校验矩阵",["约束","通过条件","临界/失败处理"],[
 ["月度入库能力","计划入库量≤仓库月度入库能力","90%及以上为临界；超过100%必须拆分批次"],
 ["运输时效","调拨线路时效≤5天","超时线路不得用于期初缺口覆盖"],
 ["整箱约束","外部补货量为品类整箱倍数","不得拆箱补货"],
 ["期末库存","期末预计库存≥期末目标库存","缺口必须回到补货计划重算"],
 ["节奏闭合","1月+2月+3月补货量=季度补货量","分项合计差必须为0"]],[20,54,72])
wb.save(os.path.join(ATT,"附件05_补货节奏与调拨规则.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="预测结论总览"
ws.cell(1,1,f"{ENTITY} · 2027Q1季度滚动区域履约需求预测报告").font=TF; ws.merge_cells("A1:F1")
params=[
 (3,"预测冻结日",FREEZE,"yyyy-mm-dd"),(4,"预测起始日",date(2027,1,1),"yyyy-mm-dd"),(5,"预测结束日",date(2027,3,31),"yyyy-mm-dd"),
 (6,"区域数",len(REGIONS),INT),(7,"品类数",len(CATEGORIES),INT),(8,"季节系数置信度阈值",CONFIDENCE_THRESHOLD,NUM4),
 (9,"服务Z值",SERVICE_Z,NUM2),(10,"复盘周期天",REVIEW_PERIOD_DAYS,INT),(11,"冷启动市场缩放",COLD_SCALE,NUM4),
 (12,"冷启动不确定倍数",COLD_UNCERTAINTY_MULT,NUM4),(13,"大促脉冲系数",1.0,NUM4),(14,"1月补货比例",CADENCE[1],PCT6),
 (15,"2月补货比例",CADENCE[2],PCT6),(16,"3月补货比例",CADENCE[3],PCT6),(17,"入库临界阈值",HIGH_UTILIZATION_THRESHOLD,PCT6),
 (18,"调拨最长时效天",MAX_TRANSFER_LEADTIME,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
put(ws,20,1,"核心输出",bold=True); ws.merge_cells("A20:F20")
for j,h in enumerate(["指标","数值","口径/说明"],1): put(ws,21,j,h,bold=True,fill=HDR)
HIST_START,HIST_END = 21,20+len(HISTORY_ROWS)
COEF_START,COEF_END = 581,580+len(COEFF_ROWS)
INV_START,INV_END = 925,924+len(INVENTORY_ROWS)
WH_START,WH_END = 960,959+len(REGIONS)
LANE_START,LANE_END = 974,973+len(LANES)
overview_items=[
 ("历史常规需求行数",("=COUNTA('口径与源数据'!$A$21:$A$572)",len(HISTORY_ROWS)),"5个成熟区域24个月+R06 18个月，R07无历史行",INT),
 ("季节系数矩阵行数",("=COUNTA('口径与源数据'!$A$581:$A$916)",len(COEFF_ROWS)),"7区域×4品类×12月",INT),
 ("区域×品类组合",("=COUNTA('安全库存与覆盖缺口'!$A$4:$A$31)",len(INVENTORY_ROWS)),"7×4=28",INT),
 ("预测明细行数",("=COUNTA('基线与季节预测'!$A$4:$A$87)",len(FORECAST_ROWS)),"28组合×3个月",INT),
 ("Q1预测需求总量",("=SUM('基线与季节预测'!$O$4:$O$87)",TOTAL_FORECAST),"单位按品类自然件数汇总",INT),
 ("2027-01预测需求",("=SUMIF('基线与季节预测'!$G$4:$G$87,1,'基线与季节预测'!$O$4:$O$87)",MONTH_FORECAST[1]),"月度合计",INT),
 ("2027-02预测需求",("=SUMIF('基线与季节预测'!$G$4:$G$87,2,'基线与季节预测'!$O$4:$O$87)",MONTH_FORECAST[2]),"月度合计",INT),
 ("2027-03预测需求",("=SUMIF('基线与季节预测'!$G$4:$G$87,3,'基线与季节预测'!$O$4:$O$87)",MONTH_FORECAST[3]),"月度合计",INT),
 ("安全库存总量",("=SUM('安全库存与覆盖缺口'!$O$4:$O$31)",TOTAL_SAFETY),"按区域×品类加总",INT),
 ("期初目标库存总量",("=SUM('安全库存与覆盖缺口'!$T$4:$T$31)",TOTAL_OPENING_TARGET),"覆盖天数需求+安全库存",INT),
 ("期初可用库存总量",("=SUM('安全库存与覆盖缺口'!$I$4:$I$31)",TOTAL_AVAILABLE),"现有+在途-冻结",INT),
 ("期初覆盖缺口总量",("=SUM('安全库存与覆盖缺口'!$U$4:$U$31)",TOTAL_GAP),"调拨前缺口",INT),
 ("目标外可转移盈余",("=SUM('安全库存与覆盖缺口'!$V$4:$V$31)",TOTAL_SURPLUS),"可用于调拨的库存池",INT),
 ("调拨执行量",("=SUM('缺口调拨矩阵'!$N$4:$N$9)",TOTAL_TRANSFER),"受线路能力与整箱约束",INT),
 ("外部补货总量",("=SUM('分仓补货计划'!$Q$4:$Q$31)",TOTAL_ORDER),"季度需求+期末目标-可用库存",INT),
 ("期末预计库存总量",("=SUM('分仓补货计划'!$R$4:$R$31)",TOTAL_PROJECTED_END),"补货后投影",INT),
 ("活跃调拨线路数",("=SUM('缺口调拨矩阵'!$S$4:$S$9)",ACTIVE_LANES),"实际调拨量>0",INT),
 ("低置信收缩预测行",("=COUNTIF('基线与季节预测'!$Q$4:$Q$87,\"低置信收缩\")",LOW_CONF_ROWS),"R06东北区",INT),
 ("冷启动预测行",("=COUNTIF('基线与季节预测'!$Q$4:$Q$87,\"冷启动类比\")",COLD_ROWS),"R07西北新区",INT),
 ("入库临界仓月数",("=COUNTIF('履约约束校验'!$G$4:$G$24,\"临界\")",HIGH_CAP_COUNT),"利用率≥90%且未超载",INT),
 ("入库超载仓月数",("=COUNTIF('履约约束校验'!$G$4:$G$24,\"超载\")",OVERLOAD_CAP_COUNT),"必须为0",INT),
 ("整箱闭合违规数",("=COUNTIF('分仓补货计划'!$Z$4:$Z$31,\"未闭合\")",CASEPACK_VIOLATIONS),"必须为0",INT),
 ("期末库存缺口组合数",("=COUNTIF('分仓补货计划'!$T$4:$T$31,\"缺口\")",NEG_SLACK_COUNT),"必须为0",INT),
]
for i,(label,formula_val,note,fmt) in enumerate(overview_items,22):
    put(ws,i,1,label); put(ws,i,2,formula_val,fmt=fmt); put(ws,i,3,note)
put(ws,47,1,"管理层结论",bold=True); ws.merge_cells("A47:F47")
summary_lines=[
 f"Q1常规预测需求{TOTAL_FORECAST:,}件，1/2/3月为{MONTH_FORECAST[1]:,}/{MONTH_FORECAST[2]:,}/{MONTH_FORECAST[3]:,}件；季节波动来自常规系数，大促脉冲系数固定为1.000000。",
 f"期初覆盖缺口{TOTAL_GAP:,}件，目标外盈余{TOTAL_SURPLUS:,}件；执行分仓调拨{TOTAL_TRANSFER:,}件，剩余缺口由外部补货覆盖。",
 f"外部补货总量{TOTAL_ORDER:,}件，按40.000000%/35.000000%/25.000000%常规节奏分解；入库超载0仓月，临界{HIGH_CAP_COUNT}仓月。",
 f"R07西北新区使用R05/R04类比冷启动，R06东北区因季节系数置信度不足执行向1收缩，L06线路展示来源盈余不足整箱的边界。",
]
for i,line in enumerate(summary_lines,48):
    ws.cell(i,1,line).alignment=Alignment(wrap_text=True,vertical="top"); ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=3)
autowidth(ws,[28,18,86,4,4,4]); wrap_all(ws,1)

# Forecast detail sheet
ws=wb.create_sheet("基线与季节预测")
fh=["区域ID","区域","仓库","品类ID","品类","预测年份","预测月份","月份","天数","冷启动标记","基线日需求","原始季节系数","置信度","调整季节系数","预测需求件数","预测日需求","预测方法","季节系数收缩量"]
ws.cell(1,1,f"{ENTITY} · 基线、常规季节系数与月度预测").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
FC_ROW={}
COMBO_MONTH1_ROW={}
idx=4
for r,c in COMBOS:
    for m in FORECAST_MONTHS:
        FC_ROW[(r,c,m)]=idx
        if m==1: COMBO_MONTH1_ROW[(r,c)]=idx
        idx+=1
hist_units="'口径与源数据'!$I$21:$I$572"; hist_region="'口径与源数据'!$A$21:$A$572"; hist_cat="'口径与源数据'!$D$21:$D$572"; hist_year="'口径与源数据'!$F$21:$F$572"; hist_month="'口径与源数据'!$G$21:$G$572"
coef_val="'口径与源数据'!$D$581:$D$916"; coef_region="'口径与源数据'!$A$581:$A$916"; coef_cat="'口径与源数据'!$B$581:$B$916"; coef_month="'口径与源数据'!$C$581:$C$916"; coef_conf="'口径与源数据'!$E$581:$E$916"
for row in FORECAST_ROWS:
    xr=FC_ROW[(row["region"],row["category"],row["month"])]
    r,c,m=row["region"],row["category"],row["month"]
    base_terms=[]
    for bm,bdays,weight in [(10,31,0.20),(11,30,0.30),(12,31,0.50)]:
        units_expr=f"SUMIFS({hist_units},{hist_region},A{xr},{hist_cat},D{xr},{hist_year},2026,{hist_month},{bm})"
        coef_expr=f"SUMIFS({coef_val},{coef_region},A{xr},{coef_cat},D{xr},{coef_month},{bm})"
        base_terms.append(f"{weight:.2f}*(({units_expr})/{bdays}/({coef_expr}))")
    r05row=COMBO_MONTH1_ROW[("R05",c)]; r04row=COMBO_MONTH1_ROW[("R04",c)]
    if row["cold_start"]:
        baseline_formula=f"=(0.6*K{r05row}+0.4*K{r04row})*'预测结论总览'!$B$11"
    else:
        baseline_formula=f"={'+'.join(base_terms)}"
    vals=[r,row["region_name"],row["warehouse"],c,row["category_name"],row["year"],m,row["month_label"],row["days"],row["cold_start"],
          (baseline_formula,row["baseline_daily"]),
          (f"=SUMIFS({coef_val},{coef_region},A{xr},{coef_cat},D{xr},{coef_month},G{xr})",row["raw_coef"]),
          (f"=SUMIFS({coef_conf},{coef_region},A{xr},{coef_cat},D{xr},{coef_month},G{xr})",row["confidence"]),
          (f"=IF(M{xr}>='预测结论总览'!$B$8,L{xr},1+M{xr}*(L{xr}-1))",row["adjusted_coef"]),
          (f"=ROUND(K{xr}*I{xr}*N{xr},0)",row["forecast_units"]),
          (f"=O{xr}/I{xr}",row["forecast_daily"]),
          (f"=IF(J{xr}=1,\"冷启动类比\",IF(M{xr}<'预测结论总览'!$B$8,\"低置信收缩\",\"常规系数\"))",row["method"]),
          (f"=L{xr}-N{xr}",row["coef_shrinkage"])]
    fmts={6:INT,7:INT,9:INT,10:INT,11:NUM4,12:NUM4,13:NUM4,14:NUM4,15:INT,16:NUM4,18:NUM4}
    for j,v in enumerate(vals,1): put(ws,xr,j,v,fmt=fmts.get(j))
autowidth(ws,[10,12,18,10,14,10,10,12,8,12,14,14,12,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Coverage and safety stock sheet
ws=wb.create_sheet("安全库存与覆盖缺口")
ch=["区域ID","区域","仓库","品类ID","品类","现有库存","确认在途","质检冻结","期初可用库存","日需求波动率","提前期天","复盘周期天","服务Z值","冷启动倍数","安全库存","目标覆盖天","1月预测件数","1月日需求","覆盖需求件数","期初目标库存","覆盖缺口","可转移盈余","期初覆盖天数","状态"]
ws.cell(1,1,f"{ENTITY} · 安全库存与期初覆盖缺口").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
COV_ROW={}
for i,cov in enumerate(COVERAGE_ROWS,4):
    COV_ROW[(cov["region"],cov["category"])]=i
    src=INV_START+COVERAGE_ROWS.index(cov)
    vals=[cov["region"],cov["region_name"],cov["warehouse"],cov["category"],cov["category_name"],
          (f"='口径与源数据'!F{src}",cov["on_hand"]),(f"='口径与源数据'!G{src}",cov["confirmed_inbound"]),(f"='口径与源数据'!H{src}",cov["quality_hold"]),
          (f"=F{i}+G{i}-H{i}",cov["available"]),(f"='口径与源数据'!N{src}",cov["volatility_daily"]),(f"='口径与源数据'!J{src}",cov["leadtime_days"]),
          (f"='口径与源数据'!K{src}",cov["review_days"]),(f"='口径与源数据'!L{src}",cov["service_z"]),(f"='口径与源数据'!O{src}",cov["cold_multiplier"]),
          (f"=ROUND(M{i}*J{i}*SQRT(K{i}+L{i})*N{i},0)",cov["safety_stock"]),(f"='口径与源数据'!M{src}",cov["coverage_days"]),
          (f"=SUMIFS('基线与季节预测'!$O$4:$O$87,'基线与季节预测'!$A$4:$A$87,A{i},'基线与季节预测'!$D$4:$D$87,D{i},'基线与季节预测'!$G$4:$G$87,1)",cov["jan_forecast"]),
          (f"=Q{i}/31",cov["jan_daily"]),(f"=R{i}*P{i}",cov["coverage_exact"]),(f"=ROUND(S{i}+O{i},0)",cov["opening_target"]),
          (f"=MAX(T{i}-I{i},0)",cov["coverage_gap"]),(f"=MAX(I{i}-T{i},0)",cov["transferable_surplus"]),(f"=I{i}/R{i}",cov["opening_cover_days"]),
          (f"=IF(U{i}>0,\"缺口\",IF(W{i}<P{i}*1.2,\"偏紧\",\"充足\"))",cov["coverage_status"])]
    fmts={6:INT,7:INT,8:INT,9:INT,10:NUM4,11:INT,12:INT,13:NUM2,14:NUM2,15:INT,16:INT,17:INT,18:NUM4,19:NUM2,20:INT,21:INT,22:INT,23:NUM2}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,12,18,10,14,12,12,12,14,14,10,10,10,12,12,12,14,12,14,14,12,12,14,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Transfer sheet
ws=wb.create_sheet("缺口调拨矩阵")
th=["线路ID","来源区域","目的区域","品类ID","品类","来源仓","目的仓","线路能力","时效天","目的仓覆盖缺口","来源仓可转移盈余","最小可调拨量","整箱件数","执行调拨量","调拨后残余缺口","线路利用率","封顶/失败原因","时效状态","活跃标记"]
ws.cell(1,1,f"{ENTITY} · 覆盖缺口分仓间调拨").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(th))
for j,h in enumerate(th,1): put(ws,3,j,h,bold=True,fill=HDR)
TR_ROW={}
for i,lane in enumerate(TRANSFER_ROWS,4):
    TR_ROW[lane["id"]]=i
    dst_row=COV_ROW[(lane["dest"],lane["category"])]; src_row=COV_ROW[(lane["source"],lane["category"])]
    vals=[lane["id"],lane["source"],lane["dest"],lane["category"],lane["category_name"],lane["source_warehouse"],lane["dest_warehouse"],lane["capacity"],lane["leadtime"],
          (f"='安全库存与覆盖缺口'!U{dst_row}",lane["dest_gap"]),(f"='安全库存与覆盖缺口'!V{src_row}",lane["source_surplus"]),
          (f"=MIN(J{i},K{i},H{i})",lane["raw_transferable"]),lane["casepack"],(f"=FLOOR(L{i},M{i})",lane["transfer_qty"]),
          (f"=J{i}-N{i}",lane["residual_gap"]),(f"=N{i}/H{i}",lane["utilization"]),
          (f"=IF(N{i}=0,IF(K{i}<M{i},\"来源盈余不足整箱\",IF(J{i}<M{i},\"需求缺口不足整箱\",\"线路能力或整箱限制\")),IF(L{i}=H{i},\"线路能力封顶\",IF(L{i}=K{i},\"来源盈余封顶\",\"需求缺口封顶\")))",lane["binding_reason"]),
          (f"=IF(I{i}<='预测结论总览'!$B$18,\"满足\",\"超时\")",lane["leadtime_status"]),(f"=IF(N{i}>0,1,0)",lane["active_flag"])]
    fmts={8:INT,9:INT,10:INT,11:INT,12:INT,13:INT,14:INT,15:INT,16:PCT6,19:INT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
put(ws,11,1,"合计",bold=True)
for col,val in [(8,sum(x["capacity"] for x in TRANSFER_ROWS)),(10,sum(x["dest_gap"] for x in TRANSFER_ROWS)),(11,sum(x["source_surplus"] for x in TRANSFER_ROWS)),(14,TOTAL_TRANSFER),(15,TOTAL_RESIDUAL_AFTER_LANE),(19,ACTIVE_LANES)]:
    L=get_column_letter(col); put(ws,11,col,(f"=SUM({L}4:{L}9)",val),fmt=INT,bold=True)
autowidth(ws,[10,10,10,10,14,18,18,12,10,16,18,14,12,12,16,12,22,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Replenishment sheet
ws=wb.create_sheet("分仓补货计划")
rh=["区域ID","仓库","品类ID","品类","Q1预测需求","期初可用库存","调入量","调出量","调拨后可用库存","3月预测件数","3月日需求","目标覆盖天","安全库存","期末目标库存","季度净需求","整箱件数","外部补货量","期末预计库存","期末盈余","补货状态","1月补货","2月补货","3月补货","节奏差异","整箱余数","整箱状态","节奏状态"]
ws.cell(1,1,f"{ENTITY} · 常规节奏分仓补货计划").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
REP_ROW={}
for i,rep in enumerate(REPLEN_ROWS,4):
    REP_ROW[(rep["region"],rep["category"])]=i
    covrow=COV_ROW[(rep["region"],rep["category"])]
    vals=[rep["region"],rep["warehouse"],rep["category"],rep["category_name"],
          (f"=SUMIFS('基线与季节预测'!$O$4:$O$87,'基线与季节预测'!$A$4:$A$87,A{i},'基线与季节预测'!$D$4:$D$87,C{i})",rep["quarter_demand"]),
          (f"='安全库存与覆盖缺口'!I{covrow}",rep["opening_available"]),
          (f"=SUMIFS('缺口调拨矩阵'!$N$4:$N$9,'缺口调拨矩阵'!$C$4:$C$9,A{i},'缺口调拨矩阵'!$D$4:$D$9,C{i})",rep["transfer_in"]),
          (f"=SUMIFS('缺口调拨矩阵'!$N$4:$N$9,'缺口调拨矩阵'!$B$4:$B$9,A{i},'缺口调拨矩阵'!$D$4:$D$9,C{i})",rep["transfer_out"]),
          (f"=F{i}+G{i}-H{i}",rep["available_after_transfer"]),
          (f"=SUMIFS('基线与季节预测'!$O$4:$O$87,'基线与季节预测'!$A$4:$A$87,A{i},'基线与季节预测'!$D$4:$D$87,C{i},'基线与季节预测'!$G$4:$G$87,3)",rep["march_forecast"]),
          (f"=J{i}/31",rep["march_daily"]),(f"='安全库存与覆盖缺口'!P{covrow}",rep["coverage_days"]),(f"='安全库存与覆盖缺口'!O{covrow}",rep["safety_stock"]),
          (f"=ROUND(K{i}*L{i}+M{i},0)",rep["ending_target"]),(f"=E{i}+N{i}-I{i}",rep["raw_need"]),
          (f"='口径与源数据'!I{INV_START+COMBOS.index((rep['region'],rep['category']))}",rep["casepack"]),
          (f"=CEILING(MAX(O{i},0),P{i})",rep["order_qty"]),(f"=I{i}+Q{i}-E{i}",rep["projected_end"]),(f"=R{i}-N{i}",rep["ending_slack"]),
          (f"=IF(S{i}>=0,\"闭合\",\"缺口\")",rep["replenishment_status"]),(f"=ROUND(Q{i}*'预测结论总览'!$B$14,0)",rep["jan_replenishment"]),
          (f"=ROUND(Q{i}*'预测结论总览'!$B$15,0)",rep["feb_replenishment"]),(f"=Q{i}-U{i}-V{i}",rep["mar_replenishment"]),
          (f"=Q{i}-SUM(U{i}:W{i})",rep["cadence_diff"]),(f"=MOD(Q{i},P{i})",rep["casepack_remainder"]),
          (f"=IF(Y{i}=0,\"闭合\",\"未闭合\")",rep["casepack_status"]),(f"=IF(X{i}=0,\"闭合\",\"差异\")",rep["cadence_status"])]
    fmts={5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:NUM4,12:INT,13:INT,14:INT,15:INT,16:INT,17:INT,18:INT,19:INT,21:INT,22:INT,23:INT,24:INT,25:INT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[10,18,10,14,14,14,10,10,16,14,12,12,12,14,14,10,14,14,12,10,12,12,12,10,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# Constraint validation sheet
ws=wb.create_sheet("履约约束校验")
ws.cell(1,1,f"{ENTITY} · 分仓入库、运输时效与库存约束校验").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(["区域ID","仓库","月份","计划入库量","月度入库能力","利用率","状态","处置建议"],1): put(ws,3,j,h,bold=True,fill=HDR)
month_col={1:"U",2:"V",3:"W"}
for i,cap in enumerate(CAPACITY_ROWS,4):
    src=WH_START+REGION_IDS.index(cap["region"])
    vals=[cap["region"],cap["warehouse"],cap["month"],
          (f"=SUMIFS('分仓补货计划'!${month_col[cap['month']]}$4:${month_col[cap['month']]}$31,'分仓补货计划'!$A$4:$A$31,A{i})",cap["planned"]),
          (f"='口径与源数据'!D{src}",cap["capacity"]),(f"=D{i}/E{i}",cap["utilization"]),
          (f"=IF(F{i}>1,\"超载\",IF(F{i}>='预测结论总览'!$B$17,\"临界\",\"通过\"))",cap["status"]),
          (f"=IF(G{i}=\"通过\",\"按常规节奏收货\",\"拆分到货批次并启用临时收货口\")",cap["action"])]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (3,4,5) else PCT6 if j==6 else None)
put(ws,27,1,"运输与整箱约束",bold=True); ws.merge_cells("A27:I27")
for j,h in enumerate(["线路ID","路径","品类","调拨量","线路能力","利用率","时效天","时效状态","约束状态"],1): put(ws,28,j,h,bold=True,fill=HDR)
for i,lane in enumerate(TRANSFER_ROWS,29):
    tr=TR_ROW[lane["id"]]
    vals=[lane["id"],f"{lane['source']}→{lane['dest']}",lane["category"],(f"='缺口调拨矩阵'!N{tr}",lane["transfer_qty"]),(f"='缺口调拨矩阵'!H{tr}",lane["capacity"]),
          (f"=D{i}/E{i}",lane["utilization"]),(f"='缺口调拨矩阵'!I{tr}",lane["leadtime"]),(f"='缺口调拨矩阵'!R{tr}",lane["leadtime_status"]),
          (f"=IF(D{i}<=E{i},\"通过\",\"超能力\")","通过")]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=PCT6 if j==6 else INT if j in (4,5,7) else None)
put(ws,37,1,"汇总校验",bold=True); ws.merge_cells("A37:I37")
for j,h in enumerate(["校验项","数量","阈值","结果","说明"],1): put(ws,38,j,h,bold=True,fill=HDR)
summary_checks=[
 ("入库超载仓月",('=COUNTIF(G4:G24,"超载")',OVERLOAD_CAP_COUNT),0,"通过","计划不得超过月度入库能力"),
 ("入库临界仓月",('=COUNTIF(G4:G24,"临界")',HIGH_CAP_COUNT),HIGH_CAP_COUNT,"提示","W07首月接近上限，需预留临时收货口"),
 ("调拨超能力线路",('=COUNTIF(I29:I34,"超能力")',LANE_OVER_COUNT),0,"通过","调拨量不得超线路能力"),
 ("运输超时线路",('=COUNTIF(H29:H34,"超时")',LEADTIME_VIOLATIONS),0,"通过","期初缺口调拨时效≤5天"),
 ("期末库存缺口组合",('=COUNTIF(\'分仓补货计划\'!T4:T31,"缺口")',NEG_SLACK_COUNT),0,"通过","期末预计库存不得低于目标"),
 ("整箱未闭合组合",('=COUNTIF(\'分仓补货计划\'!Z4:Z31,"未闭合")',CASEPACK_VIOLATIONS),0,"通过","外部补货必须为整箱倍数"),
]
for i,(name,formula_val,threshold,result,note) in enumerate(summary_checks,39):
    put(ws,i,1,name); put(ws,i,2,formula_val,fmt=INT); put(ws,i,3,threshold,fmt=INT); put(ws,i,4,result); put(ws,i,5,note)
autowidth(ws,[16,18,10,14,14,12,10,34,14]); wrap_all(ws,1)

# Boundary cases sheet
ws=wb.create_sheet("边界判例复盘")
bh=["判例","对象","证据指标","证据值","处理规则","结果指标","结果值","审计结论"]
ws.cell(1,1,f"{ENTITY} · 冷启动、低置信与缺口调拨边界判例").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(bh))
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
r07c1=FC_ROW[("R07","C01",1)]; r06c1=FC_ROW[("R06","C01",1)]
r07rep=REP_ROW[("R07","C01")]
boundary_rows=[
 ["新区域无历史数据冷启动","R07西北新区","R07历史台账行数",("=COUNTIFS('口径与源数据'!$A$21:$A$572,\"R07\")",0),"R05/R04类比基线×0.72，季节系数按0.50置信度收缩","R07 Q1预测件数",("=SUMIFS('基线与季节预测'!$O$4:$O$87,'基线与季节预测'!$A$4:$A$87,\"R07\")",REGION_QUARTER_FORECAST["R07"]),"已披露类比来源"],
 ["季节系数置信度不足","R06东北区C01","一月置信度",(f"='基线与季节预测'!M{r06c1}",CONFIDENCE["R06"]),"原始系数不直接采用，按1+0.58×(原始系数-1)收缩","调整后季节系数",(f"='基线与季节预测'!N{r06c1}",ADJ_COEF[("R06","C01",1)]),"调整后更接近1"],
 ["缺口转移能力封顶","L01 R01→R06 C01","线路能力件数",(f"='缺口调拨矩阵'!H{TR_ROW['L01']}",240),"目的缺口、来源盈余、线路能力三者取小并整箱","执行调拨件数",(f"='缺口调拨矩阵'!N{TR_ROW['L01']}",TRANSFER_ROWS[0]["transfer_qty"]),"线路能力封顶，残余缺口转外部补货"],
 ["缺口转移不足整箱","L06 R03→R06 C04","来源盈余件数",(f"='缺口调拨矩阵'!K{TR_ROW['L06']}",TRANSFER_ROWS[-1]["source_surplus"]),"来源盈余2件小于整箱6件，执行调拨0","执行调拨件数",(f"='缺口调拨矩阵'!N{TR_ROW['L06']}",TRANSFER_ROWS[-1]["transfer_qty"]),"边界不强行拼箱"],
 ["冷启动多线路分拨","R07西北新区","R07调入量",("=SUMIFS('缺口调拨矩阵'!$N$4:$N$9,'缺口调拨矩阵'!$C$4:$C$9,\"R07\")",sum(v for (r,c),v in TRANSFER_IN.items() if r=="R07")),"同品类多线路并行，仍受整箱与线路能力约束","R07外部补货件数",(f"=SUMIFS('分仓补货计划'!$Q$4:$Q$31,'分仓补货计划'!$A$4:$A$31,\"R07\")",sum(REPLEN[("R07",c)]["order_qty"] for c in CATEGORY_IDS)),"调拨不足部分由外部补货覆盖"],
 ["无大促干扰常规节奏","全网络","大促脉冲系数",(f"='预测结论总览'!B13",1.0),"大促脉冲系数固定1.000000，使用40/35/25常规节奏","1月补货比例",(f"='预测结论总览'!B14",CADENCE[1]),"与双11脉冲峰值预测区隔"],
]
for i,row in enumerate(boundary_rows,4):
    label,obj,evidence_label,evidence_formula,rule,result_label,result_formula,conclusion = row
    vals=[label,obj,evidence_label,evidence_formula,rule,result_label,result_formula,conclusion]
    if label == "无大促干扰常规节奏": fmts={4:NUM4,7:PCT6}
    elif label == "季节系数置信度不足": fmts={4:NUM4,7:NUM4}
    else: fmts={4:INT,7:INT}
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=fmts.get(j))
autowidth(ws,[26,20,34,14,62,34,16,42]); wrap_all(ws,1)

# Closure sheet
ws=wb.create_sheet("统计闭合")
ws.cell(1,1,f"{ENTITY} · 计数、预测、调拨与补货勾稽").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
closure_rows=[
 ("历史台账行数","=COUNTA('口径与源数据'!$A$21:$A$572)",len(HISTORY_ROWS),"=5*4*24+4*18",len(HISTORY_ROWS),"成熟区域与R06有限历史闭合"),
 ("季节系数行数","=COUNTA('口径与源数据'!$A$581:$A$916)",len(COEFF_ROWS),"=7*4*12",len(COEFF_ROWS),"区域×品类×月份"),
 ("库存组合数","=COUNTA('安全库存与覆盖缺口'!$A$4:$A$31)",len(INVENTORY_ROWS),"=7*4",len(INVENTORY_ROWS),"区域×品类"),
 ("预测明细行数","=COUNTA('基线与季节预测'!$A$4:$A$87)",len(FORECAST_ROWS),"=7*4*3",len(FORECAST_ROWS),"组合×Q1三个月"),
 ("季度预测总量","=SUM('基线与季节预测'!$O$4:$O$87)",TOTAL_FORECAST,"=SUM('分仓补货计划'!$E$4:$E$31)",sum(x["quarter_demand"] for x in REPLEN_ROWS),"预测明细=补货计划需求"),
 ("调拨流入守恒","=SUM('分仓补货计划'!$G$4:$G$31)",TRANSFER_IN_TOTAL,"=SUM('缺口调拨矩阵'!$N$4:$N$9)",TOTAL_TRANSFER,"线路调拨=目的仓调入"),
 ("调拨流出守恒","=SUM('分仓补货计划'!$H$4:$H$31)",TRANSFER_OUT_TOTAL,"=SUM('缺口调拨矩阵'!$N$4:$N$9)",TOTAL_TRANSFER,"线路调拨=来源仓调出"),
 ("补货节奏闭合","=SUM('分仓补货计划'!$Q$4:$Q$31)",TOTAL_ORDER,"=SUM('分仓补货计划'!$U$4:$W$31)",sum(x["jan_replenishment"]+x["feb_replenishment"]+x["mar_replenishment"] for x in REPLEN_ROWS),"季度补货=三月合计"),
 ("整箱余数合计","=SUM('分仓补货计划'!$Y$4:$Y$31)",sum(x["casepack_remainder"] for x in REPLEN_ROWS),"=0",0,"外部补货整箱"),
 ("期末库存桥接","=SUM('分仓补货计划'!$R$4:$R$31)-SUM('分仓补货计划'!$N$4:$N$31)",TOTAL_PROJECTED_END-TOTAL_END_TARGET,"=SUM('分仓补货计划'!$S$4:$S$31)",sum(x["ending_slack"] for x in REPLEN_ROWS),"期末预计-目标=期末盈余"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,4):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf,rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=INT); put(ws,i,5,(f"=IF(ABS(D{i})<0.005,\"通过\",\"失败\")","通过")); put(ws,i,6,note)
autowidth(ws,[24,18,18,12,12,64]); wrap_all(ws,1)

# Source snapshot sheet
ws=wb.create_sheet("口径与源数据")
ws.cell(1,1,f"{ENTITY} · 口径参数与源数据快照").font=TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["参数","值"],1): put(ws,3,j,h,bold=True,fill=HDR)
source_notes=[
 ("预测冻结日","2026-12-31"),("基线权重","2026-10=0.20；2026-11=0.30；2026-12=0.50"),("置信度阈值","0.70"),
 ("冷启动类比","R05权重0.60+R04权重0.40，市场缩放0.72"),("大促脉冲系数","1.000000（不启用）"),
 ("补货节奏","2027-01=40%；2027-02=35%；2027-03=25%"),("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for i,(a,b) in enumerate(source_notes,4): put(ws,i,1,a); put(ws,i,2,b)
ws.cell(18,1,"历史常规需求快照").font=TF; ws.merge_cells("A18:K18")
hh=["区域ID","区域","仓库","品类ID","品类","年份","月份","天数","常规需求件数","需求类型","大促订单已剔除"]
for j,h in enumerate(hh,1): put(ws,20,j,h,bold=True,fill=HDR)
for i,x in enumerate(HISTORY_ROWS,HIST_START):
    vals=[x["region"],REGION[x["region"]]["name"],REGION[x["region"]]["warehouse"],x["category"],CATEGORY[x["category"]]["name"],x["year"],x["month"],x["days"],x["units"],x["demand_type"],x["big_promo_excluded"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (6,7,8,9) else None)
ws.cell(577,1,"季节系数与置信度快照").font=TF; ws.merge_cells("A577:I577")
for j,h in enumerate(["区域ID","品类ID","月份","原始季节系数","置信度","支持样本数","冷启动标记","系数来源"],1): put(ws,COEF_START-1,j,h,bold=True,fill=HDR)
for i,x in enumerate(COEFF_ROWS,COEF_START):
    vals=[x["region"],x["category"],x["month"],x["raw_coef"],x["confidence"],x["support_count"],x["cold_start"],x["source_note"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=NUM4 if j in (4,5) else INT if j in (3,6,7) else None)
ws.cell(922,1,"库存、装箱与服务参数快照").font=TF; ws.merge_cells("A922:O922")
for j,h in enumerate(["区域ID","区域","仓库","品类ID","品类","现有库存","确认在途","质检冻结","整箱件数","提前期天","复盘周期天","服务Z值","目标覆盖天","日需求波动率","冷启动倍数"],1): put(ws,INV_START-1,j,h,bold=True,fill=HDR)
for i,x in enumerate(INVENTORY_ROWS,INV_START):
    vals=[x["region"],x["region_name"],x["warehouse"],x["category"],x["category_name"],x["on_hand"],x["confirmed_inbound"],x["quality_hold"],x["casepack"],x["leadtime_days"],x["review_days"],x["service_z"],x["coverage_days"],x["volatility_daily"],x["cold_multiplier"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (6,7,8,9,10,11,13) else NUM4 if j in (12,14,15) else None)
ws.cell(957,1,"仓库能力快照").font=TF; ws.merge_cells("A957:E957")
for j,h in enumerate(["区域ID","区域","仓库","月度入库能力","运营状态"],1): put(ws,WH_START-1,j,h,bold=True,fill=HDR)
for i,x in enumerate(REGIONS,WH_START):
    vals=[x["id"],x["name"],x["warehouse"],x["inbound_capacity"],x["launch"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j==4 else None)
ws.cell(971,1,"调拨线路快照").font=TF; ws.merge_cells("A971:I971")
for j,h in enumerate(["线路ID","来源区域","目的区域","品类ID","线路能力","时效天","优先级","来源仓","目的仓"],1): put(ws,LANE_START-1,j,h,bold=True,fill=HDR)
for i,x in enumerate(LANES,LANE_START):
    vals=[x["id"],x["source"],x["dest"],x["category"],x["capacity"],x["leadtime"],x["priority"],REGION[x["source"]]["warehouse"],REGION[x["dest"]]["warehouse"]]
    for j,v in enumerate(vals,1): put(ws,i,j,v,fmt=INT if j in (5,6,7) else None)
autowidth(ws,[14,14,20,12,16,14,14,14,14,12,12,12,14,14,14]); wrap_all(ws,1)

# Save and independent readback validation.
deliverable_name="2027Q1区域履约需求预测与分仓补货报告.xlsx"
path=os.path.join(DEL,deliverable_name); formula_count=len(EXPECT)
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
assert all(wv["统计闭合"].cell(r,4).value == 0 for r in range(4,14))

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
fmti=lambda x: f"{int(x):,}"
REGION_TEXT="；".join(f"{r}{REGION[r]['name']}{REGION_QUARTER_FORECAST[r]:,}件" for r in REGION_IDS)
CATEGORY_TEXT="；".join(f"{c}{CATEGORY[c]['name']}{CATEGORY_QUARTER_FORECAST[c]:,}件" for c in CATEGORY_IDS)
R07_TRANSFER=sum(v for (r,c),v in TRANSFER_IN.items() if r=="R07")
R07_ORDER=sum(REPLEN[("R07",c)]["order_qty"] for c in CATEGORY_IDS)
R06_ORDER=sum(REPLEN[("R06",c)]["order_qty"] for c in CATEGORY_IDS)
L01=TRANSFER_ROWS[0]; L06=TRANSFER_ROWS[-1]
LOW_CONF_RATIO=pct6(LOW_CONF_ROWS/len(FORECAST_ROWS))
COLD_RATIO=pct6(COLD_ROWS/len(FORECAST_ROWS))
UTIL_MAX=max(x["utilization"] for x in CAPACITY_ROWS)
UTIL_MAX_ROW=max(CAPACITY_ROWS,key=lambda x:x["utilization"])

stats_core={
 "region_count":len(REGIONS),"category_count":len(CATEGORIES),"combo_count":len(COMBOS),
 "history_rows":len(HISTORY_ROWS),"coefficient_rows":len(COEFF_ROWS),"forecast_rows":len(FORECAST_ROWS),
 "forecast_total_units":TOTAL_FORECAST,"month_forecast_units":MONTH_FORECAST,
 "region_quarter_forecast_units":REGION_QUARTER_FORECAST,"category_quarter_forecast_units":CATEGORY_QUARTER_FORECAST,
 "safety_stock_total":TOTAL_SAFETY,"opening_target_total":TOTAL_OPENING_TARGET,"opening_available_total":TOTAL_AVAILABLE,
 "coverage_gap_total":TOTAL_GAP,"transferable_surplus_total":TOTAL_SURPLUS,
 "transfer_qty_total":TOTAL_TRANSFER,"transfer_in_total":TRANSFER_IN_TOTAL,"transfer_out_total":TRANSFER_OUT_TOTAL,
 "active_transfer_lanes":ACTIVE_LANES,"lane_residual_gap_total":TOTAL_RESIDUAL_AFTER_LANE,
 "external_replenishment_total":TOTAL_ORDER,"projected_end_inventory_total":TOTAL_PROJECTED_END,"ending_target_total":TOTAL_END_TARGET,
 "low_confidence_forecast_rows":LOW_CONF_ROWS,"low_confidence_forecast_rows_pct6":LOW_CONF_RATIO,
 "cold_start_forecast_rows":COLD_ROWS,"cold_start_forecast_rows_pct6":COLD_RATIO,
 "capacity_rows":len(CAPACITY_ROWS),"capacity_high_utilization_count":HIGH_CAP_COUNT,"capacity_overload_count":OVERLOAD_CAP_COUNT,
 "max_capacity_utilization":UTIL_MAX,"max_capacity_utilization_pct6":pct6(UTIL_MAX),"max_capacity_utilization_key":{k:UTIL_MAX_ROW[k] for k in ("region","warehouse","month","planned","capacity","status")},
 "negative_ending_slack_count":NEG_SLACK_COUNT,"casepack_violations":CASEPACK_VIOLATIONS,
 "lane_over_capacity_count":LANE_OVER_COUNT,"leadtime_violations":LEADTIME_VIOLATIONS,
 "r07_quarter_forecast":REGION_QUARTER_FORECAST["R07"],"r07_transfer_in":R07_TRANSFER,"r07_external_replenishment":R07_ORDER,
 "r06_quarter_forecast":REGION_QUARTER_FORECAST["R06"],"r06_external_replenishment":R06_ORDER,
 "l01_transfer_qty":L01["transfer_qty"],"l01_residual_gap":L01["residual_gap"],"l01_binding_reason":L01["binding_reason"],
 "l06_transfer_qty":L06["transfer_qty"],"l06_residual_gap":L06["residual_gap"],"l06_binding_reason":L06["binding_reason"],
}

skill_desc="履约网络规划工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖区域履约需求预测、安全库存、分仓补货与运输约束的全链路决策。"
roles="供应链计划专员、履约网络规划经理、仓储运营经理、需求计划分析师、3PL对接专员、跨境物流经理"
ability_options="建立区域需求预测基线 ||| 执行季节与大促系数预测 ||| 计算安全库存与覆盖缺口 ||| 制定分仓补货与运输计划 ||| 校验履约约束与风险"
assert not re.search(r"\[\d+/\d+\]",ability_options)

prompt=f"""你是{ENTITY}供应链计划专员。2026-12-31为2027Q1季度滚动预测冻结时点，需在无平台大促干扰的前提下，完成7个区域仓、4个母婴品类的区域履约需求预测、安全库存与覆盖缺口测算、常规分仓补货节奏和履约约束校验，输出《2027Q1区域履约需求预测与分仓补货报告.xlsx》，供季度S&OP、仓网补货和3PL运力排期使用。

现提供：附件01季度滚动预测任务书与口径；附件02历史区域常规需求台账（2025-2026，已剔除大促脉冲订单，R06自2025-07记账，R07无历史行）；附件03季节系数与置信度矩阵；附件04库存仓位与履约约束；附件05补货节奏与调拨规则。

请完成：①用2026-10/11/12常规需求构建基线，先按当月天数和季节系数去季节化，再按0.20/0.30/0.50加权；②执行常规季节系数预测，置信度≥0.70直接使用，低于0.70按“1+置信度×(原始系数-1)”向1收缩；大促脉冲系数固定1.000000，不得引入双11或618峰值系数；③R07西北新区无历史数据，按R05权重0.60、R04权重0.40类比基线并乘0.72市场缩放，波动率放大1.25倍；④按Z值、日需求波动率、提前期+复盘周期计算安全库存，结合目标覆盖天测算期初覆盖缺口与目标外盈余；⑤对覆盖缺口执行同品类分仓调拨，调拨量取目的缺口、来源盈余、线路能力三者最小值，并按整箱向下取整；⑥以季度需求+期末目标库存-调拨后期初可用库存计算外部补货量，按整箱向上取整，再按40%/35%/25%常规节奏拆到1/2/3月；⑦校验月度入库能力、调拨线路能力、5天时效、整箱、期末库存与计数勾稽。

注意：本题是季度滚动常规预测，不是双11大促脉冲峰值预测；不得使用大促系数、峰值产能或前置压货逻辑。所有预测和库存件数用Decimal+ROUND_HALF_UP取整，百分比保留6位小数；7区域×4品类×3个月=84行预测明细必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《2027Q1区域履约需求预测与分仓补货报告》目标结论
（{ENTITY} · 季度滚动常规预测 · 冻结日2026-12-31）

一、总体结论
7个区域仓、4个品类、28个区域×品类组合完成2027Q1预测，预测明细84行闭合。Q1常规履约需求总量{fmti(TOTAL_FORECAST)}件，1月{fmti(MONTH_FORECAST[1])}件、2月{fmti(MONTH_FORECAST[2])}件、3月{fmti(MONTH_FORECAST[3])}件。区域季度需求为{REGION_TEXT}。品类季度需求为{CATEGORY_TEXT}。

二、基线与季节系数
基线采用2026-10/11/12常规需求，按月天数和当月季节系数去季节化后，以0.20/0.30/0.50加权。大促脉冲系数固定1.000000，本题不使用双11峰值系数。R06东北区因置信度0.58低于0.70阈值，2027Q1共{LOW_CONF_ROWS}行执行低置信收缩，占预测行{LOW_CONF_RATIO}；R07西北新区无历史数据，按R05/R04类比并乘0.72缩放，共{COLD_ROWS}行标记为冷启动，占{COLD_RATIO}。

三、安全库存与覆盖缺口
安全库存总量{fmti(TOTAL_SAFETY)}件，期初目标库存{fmti(TOTAL_OPENING_TARGET)}件，期初可用库存{fmti(TOTAL_AVAILABLE)}件，调拨前覆盖缺口{fmti(TOTAL_GAP)}件，目标外可转移盈余{fmti(TOTAL_SURPLUS)}件。覆盖缺口按同品类、整箱、线路能力和5天时效优先分仓调拨。

四、缺口调拨判例
执行调拨{fmti(TOTAL_TRANSFER)}件，活跃线路{ACTIVE_LANES}条。L01（R01→R06纸尿裤）目的缺口{L01['dest_gap']}件、来源盈余{L01['source_surplus']}件、线路能力240件，按整箱执行{L01['transfer_qty']}件，线路能力封顶，残余缺口{L01['residual_gap']}件转外部补货。L06（R03→R06婴童睡袋）来源盈余仅{L06['source_surplus']}件，小于整箱6件，执行0件，残余缺口{L06['residual_gap']}件，体现“不足整箱不强行拼箱”的边界。R07冷启动通过多线路调入{fmti(R07_TRANSFER)}件。

五、补货计划与履约约束
季度外部补货总量{fmti(TOTAL_ORDER)}件，其中R07西北新区{fmti(R07_ORDER)}件、R06东北区{fmti(R06_ORDER)}件；期末预计库存{fmti(TOTAL_PROJECTED_END)}件，期末目标库存{fmti(TOTAL_END_TARGET)}件。补货按1月40.000000%、2月35.000000%、3月25.000000%常规节奏拆分，季度总量与三月合计差为0。入库能力校验{len(CAPACITY_ROWS)}个仓月，超载{OVERLOAD_CAP_COUNT}个、临界{HIGH_CAP_COUNT}个；最高利用率为{UTIL_MAX_ROW['warehouse']}2027-{UTIL_MAX_ROW['month']:02d}的{fmti(UTIL_MAX_ROW['planned'])}/{fmti(UTIL_MAX_ROW['capacity'])}={pct6(UTIL_MAX)}。整箱违规0、期末库存缺口0、调拨超能力0、运输超时0。

六、交付要求
交付物须保留84行预测明细、28行安全库存与覆盖缺口、6条调拨线路、28行分仓补货计划、21个仓月能力校验、三类边界判例和统计闭合表。历史行数552、系数行数336、预测行数84、库存组合28、调拨流入=流出={fmti(TOTAL_TRANSFER)}件、补货节奏差=0、整箱余数合计=0，所有勾稽差为0。"""

steps=[
 "锁定常规预测边界：以2026-12-31为冻结日，预测2027Q1；历史台账只含常规基线需求，大促脉冲系数固定1.000000，不引入双11峰值逻辑。",
 "构建区域需求基线：取2026-10/11/12常规需求，分别除以当月天数与当月季节系数，按0.20/0.30/0.50加权形成基线日需求。",
 "执行季节系数预测：置信度≥0.70直接使用原始系数，低于0.70按置信度向1收缩；R07无历史数据时按R05/R04类比、0.72缩放并放大波动率。",
 "计算安全库存与覆盖缺口：按Z值、日需求波动率、提前期+复盘周期计算安全库存，叠加目标覆盖天需求，拆分期初覆盖缺口与目标外盈余。",
 "制定调拨与补货计划：同品类调拨取目的缺口、来源盈余、线路能力最小值并整箱向下取整；外部补货按季度需求+期末目标-调拨后可用库存计算并整箱向上取整。",
 "校验履约约束与闭合：按40%/35%/25%常规节奏拆分补货，校验入库能力、线路能力、5天时效、整箱、期末库存和84行预测计数，全部勾稽差必须为0。",
]

rubrics=[
 ["区域需求预测基线构建正确","必须使用2026-10/11/12常规需求，先按天数和当月季节系数去季节化，再按0.20/0.30/0.50加权；不得直接平均原始月销量","季度滚动预测首先要消除季节与月天数影响，否则会把12月季节性当作需求趋势","附件01预测口径、附件02历史台账、交付物基线与季节预测","基线覆盖28个区域×品类组合；历史行552=5×4×24+4×18，容差±0行","允许调整展示列顺序，但权重、去季节化顺序和数据窗口不得改变","直接平均10~12月销量、漏除季节系数、用全年均值替代滚动基线——基线错误"],
 ["常规季节系数与低置信收缩正确","置信度≥0.70直接使用原始系数；R06置信度0.58低于阈值，12行预测必须按1+置信度×(原始系数-1)收缩；大促系数固定1.000000","本题为常规季度预测，低样本区域机械套用季节系数会放大误判，大促脉冲更不得混入","附件03季节系数矩阵、交付物基线与季节预测/边界判例复盘","低置信收缩12行，占14.285714%；R06 C01一月调整系数须与交付物一致，系数容差±0.0001","允许使用等价收缩公式，但必须披露阈值、原始系数、置信度和调整后系数","把大促系数当季节系数、未收缩R06低置信系数或遗漏原始/调整系数对照——系数错误"],
 ["新区域冷启动处理正确","R07历史行数必须为0；基线按R05权重0.60、R04权重0.40类比并乘0.72；波动率放大1.25倍；12行预测标记冷启动","冷启动区域没有本地历史，直接按零需求或复制单区域都会造成补货失真","附件01边界规则、附件02缺失说明、交付物边界判例复盘",f"R07 Q1预测{fmti(REGION_QUARTER_FORECAST['R07'])}件；冷启动预测12行，容差±0","允许选择其他类比区域，但必须给出权重、缩放因子、依据和不确定性处理","把R07当数据缺失剔除、按零需求处理或无依据复制单一成熟区域——冷启动错误"],
 ["安全库存计算正确","安全库存=Z值×日需求波动率×SQRT(提前期+复盘周期)×冷启动不确定倍数，四舍五入取整；总量须与明细闭合","安全库存是覆盖需求之外的缓冲，漏掉提前期、复盘周期或冷启动倍数会低估缺货风险","附件03需求波动率、附件04库存仓位、交付物安全库存与覆盖缺口",f"安全库存总量{fmti(TOTAL_SAFETY)}件；28组合逐项闭合，件数容差±0","允许使用等价服务水平Z值表，但本题输入Z=1.65不得擅自变更","只用固定天数库存、不使用波动率或把安全库存并入覆盖需求——安全库存错误"],
 ["覆盖缺口与目标外盈余拆分正确","期初可用=现有+确认在途-质检冻结；期初目标=目标覆盖天需求+安全库存；缺口=max(目标-可用,0)，盈余=max(可用-目标,0)","缺口和盈余是调拨与补货的起点，方向颠倒会导致网络重复补货","附件04库存仓位、交付物安全库存与覆盖缺口",f"期初目标{fmti(TOTAL_OPENING_TARGET)}件、可用{fmti(TOTAL_AVAILABLE)}件、缺口{fmti(TOTAL_GAP)}件、盈余{fmti(TOTAL_SURPLUS)}件，容差±0","允许增加库存账龄分析，但不得改变四项库存口径","忽略在途或质检冻结、把缺口和盈余相互抵消后再调拨——覆盖缺口错误"],
 ["缺口转移分仓调拨正确","调拨量=min(目的缺口,来源盈余,线路能力)，再按整箱向下取整；L01执行240件且线路能力封顶，L06因来源盈余2件不足整箱执行0件","分仓调拨优先消耗网络内盈余，但必须尊重同品类、整箱、线路能力和时效约束","附件05调拨线路、交付物缺口调拨矩阵/边界判例复盘",f"调拨总量{fmti(TOTAL_TRANSFER)}件、活跃线路{ACTIVE_LANES}条；流入=流出={fmti(TOTAL_TRANSFER)}件，容差±0","允许增加调拨成本比较，但不得突破线路能力或为凑整拆箱","跨品类调拨、超过线路能力、把不足整箱的2件强制执行——调拨逻辑错误"],
 ["季度补货量与常规节奏正确","外部补货=季度需求+期末目标库存-调拨后期初可用库存，按整箱向上取整；再按40%/35%/25%拆到1/2/3月且合计闭合","补货节奏体现季度滚动常规运营，不是大促前置压货；节奏拆分错误会造成仓内收货排程失真","附件05补货节奏、交付物分仓补货计划",f"外部补货{fmti(TOTAL_ORDER)}件；期末预计{fmti(TOTAL_PROJECTED_END)}件、期末目标{fmti(TOTAL_END_TARGET)}件；节奏差0，容差±0","允许按月细化到周，但三个月比例和总量闭合不得改变","使用双11前置比例、未按整箱向上取整或三个月合计不等于季度补货量——补货节奏错误"],
 ["履约约束校验完整正确","必须校验21个仓月入库能力、6条线路能力、5天时效、整箱、期末库存和计数勾稽；超载0、超能力0、超时0","约束校验是把预测转化为可执行计划的门禁，只算需求不看仓线能力不可执行","附件04仓库能力、附件05约束矩阵、交付物履约约束校验/统计闭合",f"入库临界{HIGH_CAP_COUNT}仓月、超载0；整箱违规0、期末缺口0；最高利用率{pct6(UTIL_MAX)}","允许增加劳动力或出库能力校验，但既有约束不得删除","只给补货总量、不校验入库/运输/整箱，或发现超载仍不标注——约束校验失败"],
 ["计数闭合、舍入与精度正确","预测84行=7×4×3；历史552行、系数336行、库存28组合；预测总量=补货计划需求总量；调拨流入=流出；节奏差、整箱余数和勾稽差均为0","履约预测进入S&OP后会被多部门复用，任何计数或桥接差都会破坏审计链","附件01/05统计口径、交付物统计闭合",f"Q1预测{fmti(TOTAL_FORECAST)}件；百分比保留6位小数；所有闭合表差异为0，容差±0","允许增加更多勾稽视图，但不得改变分母、互斥口径和精度","用约数填报告、百分比只留2位、预测明细与补货表无法勾稽——统计闭合失败"],
 ["季度滚动治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如W07首月入库利用率90%以上需临时收货口、R07冷启动需周度复盘、L01残余缺口需外部补货优先排产","加分项考察能否把预测底稿转化为S&OP、仓网容量和冷启动治理动作","交付物预测结论总览、履约约束校验、边界判例复盘",f"建议必须引用具体数字，如R07补货{fmti(R07_ORDER)}件、调拨{fmti(R07_TRANSFER)}件或最高利用率{pct6(UTIL_MAX)}","允许其他等价洞察，如低置信系数下月复盘或按区域分层补货","只复述预测结果、无数字支撑，或建议引入大促脉冲系数——不构成加分"],
]

spec={
 "tid":TID,"s2":"履约网络规划工作流","s3":"预测区域履约需求","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年供应链计划、区域履约网络规划与S&OP经验，主导过季度滚动需求预测、季节系数治理、安全库存复盘、跨仓调拨与3PL入库能力编排；熟悉冷启动区域类比预测、低置信季节系数收缩、覆盖缺口测算、整箱补货和仓线约束校验；能够把历史履约台账转化为可审计、可复算、可执行的区域补货计划。",
 "prompt":prompt,
 "attach_list":"附件01_季度滚动预测任务书与口径.xlsx；附件02_历史区域常规需求台账.xlsx；附件03_季节系数与置信度矩阵.xlsx；附件04_库存仓位与履约约束.xlsx；附件05_补货节奏与调拨规则.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为季度滚动履约预测不是单表销量外推。附件01固定基线窗口、常规季节系数、低置信收缩、冷启动类比和大促排除边界；附件02提供552行历史常规需求，支撑滚动基线复算；附件03提供336行季节系数、置信度和需求波动率；附件04提供28个区域×品类库存、装箱、提前期、覆盖天数和仓库入库能力；附件05提供40/35/25常规补货节奏、6条调拨线路和履约约束矩阵。缺任一附件，预测、缺口、调拨、补货或约束校验均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"2027Q1区域履约需求预测与分仓补货报告.xlsx（deliverables/，9个工作表：预测结论总览/基线与季节预测/安全库存与覆盖缺口/缺口调拨矩阵/分仓补货计划/履约约束校验/边界判例复盘/统计闭合/口径与源数据，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览汇总预测、库存、调拨、补货与约束指标；预测明细保留84行基线、原始/调整季节系数和方法标记；安全库存表保留28组合期初可用、目标、缺口与盈余；调拨矩阵保留6条线路的能力、整箱、残余缺口和封顶原因；补货计划保留季度净需求、整箱补货、期末库存和40/35/25节奏；约束表校验21个仓月和6条线路；边界表复盘冷启动、低置信和不足整箱判例；统计闭合表证明所有勾稽差为0；源数据快照保证独立复算。压缩会丢失预测证据链和执行约束。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"供应链计划专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="建立区域需求预测基线 \\|\\|\\| 执行季节与大促系数预测 \\|\\|\\| 计算安全库存与覆盖缺口 \\|\\|\\| 制定分仓补货与运输计划 \\|\\|\\| 校验履约约束与风险 [5/5]"
task_md=f'''---
title: 预测区域履约需求 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 预测区域履约需求 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 预测区域履约需求 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2027Q1季度滚动区域履约需求预测。冻结日为2026-12-31，对象是7个区域仓、4个母婴品类、28个区域×品类组合。任务链路为常规基线预测→季节系数与低置信收缩→冷启动类比→安全库存与覆盖缺口→分仓调拨→常规补货节奏→履约约束校验。

## 与 T6 的实质区隔

- T6是双11大促脉冲峰值预测，核心是大促系数、峰值需求和前置压货。
- 本题是无大促干扰的季度滚动常规预测，大促脉冲系数固定1.000000。
- 本题使用常规季节系数、0.20/0.30/0.50滚动基线和40%/35%/25%常规补货节奏。
- 本题边界判例是新区域冷启动、季节系数置信度不足、覆盖缺口跨仓调拨，不是大促峰值产能扩张。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；ability_options 已剥掉旧格式后缀，`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 预测：7区域×4品类×3个月={len(FORECAST_ROWS)}行；Q1总量{fmti(TOTAL_FORECAST)}件，1/2/3月{fmti(MONTH_FORECAST[1])}/{fmti(MONTH_FORECAST[2])}/{fmti(MONTH_FORECAST[3])}件。
- 历史与系数：历史{len(HISTORY_ROWS)}行、季节系数{len(COEFF_ROWS)}行、库存组合{len(INVENTORY_ROWS)}个。
- 边界：R06低置信收缩{LOW_CONF_ROWS}行（{LOW_CONF_RATIO}）；R07冷启动{COLD_ROWS}行（{COLD_RATIO}）。
- 库存：安全库存{fmti(TOTAL_SAFETY)}件；期初目标{fmti(TOTAL_OPENING_TARGET)}件；期初可用{fmti(TOTAL_AVAILABLE)}件；覆盖缺口{fmti(TOTAL_GAP)}件；目标外盈余{fmti(TOTAL_SURPLUS)}件。
- 调拨：执行{fmti(TOTAL_TRANSFER)}件、活跃线路{ACTIVE_LANES}条；L01执行{L01['transfer_qty']}件残余{L01['residual_gap']}件；L06因不足整箱执行0件。
- 补货：外部补货{fmti(TOTAL_ORDER)}件；R07{fmti(R07_ORDER)}件；期末预计{fmti(TOTAL_PROJECTED_END)}件；节奏差0、整箱违规0、期末缺口0。
- 约束：入库超载{OVERLOAD_CAP_COUNT}、临界{HIGH_CAP_COUNT}；最高利用率{pct6(UTIL_MAX)}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_季度滚动预测任务书与口径.xlsx、附件02_历史区域常规需求台账.xlsx、附件03_季节系数与置信度矩阵.xlsx、附件04_库存仓位与履约约束.xlsx、附件05_补货节奏与调拨规则.xlsx
- `deliverables/`（1）：2027Q1区域履约需求预测与分仓补货报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 预测区域履约需求 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 预测区域履约需求

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 预测区域履约需求 |
| 场景 | 2027Q1季度滚动常规预测：无大促干扰基线、常规季节系数、安全库存、覆盖缺口、分仓补货与履约约束 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：建立区域需求预测基线、执行季节与大促系数预测、计算安全库存与覆盖缺口、制定分仓补货与运输计划、校验履约约束与风险。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结日：2026-12-31；预测窗口：2027-01至2027-03。
- 对象：7个区域仓、4个品类、28个区域×品类组合、84行预测明细。
- 基线：2026-10/11/12常规需求去季节化后按0.20/0.30/0.50加权。
- 季节系数：置信度阈值0.70；不足阈值向1收缩；大促脉冲系数固定1.000000。
- 冷启动：R07无历史数据，按R05权重0.60、R04权重0.40类比并乘0.72。
- 调拨：目的缺口、来源盈余、线路能力三者取小，按整箱向下取整。
- 补货：季度需求+期末目标-调拨后可用库存，整箱向上取整，按40%/35%/25%拆分。

## 与 T6 的实质区隔

T6是双11大促脉冲峰值预测，使用大促系数、峰值需求和前置压货节奏。本题是无大促干扰的季度滚动常规预测，使用常规季节系数、滚动基线和40%/35%/25%常规分仓补货节奏。两题的系数体系、库存缓冲目的、补货节奏和履约约束口径不同，不得复用双11峰值预测逻辑。

## 关键数字（stats.json实算）

- Q1预测：{fmti(TOTAL_FORECAST)}件；1月{fmti(MONTH_FORECAST[1])}件、2月{fmti(MONTH_FORECAST[2])}件、3月{fmti(MONTH_FORECAST[3])}件。
- 区域预测：{REGION_TEXT}。
- 品类预测：{CATEGORY_TEXT}。
- 边界：R06低置信{LOW_CONF_ROWS}行；R07冷启动{COLD_ROWS}行；R07 Q1预测{fmti(REGION_QUARTER_FORECAST['R07'])}件。
- 库存：安全库存{fmti(TOTAL_SAFETY)}件、期初目标{fmti(TOTAL_OPENING_TARGET)}件、期初可用{fmti(TOTAL_AVAILABLE)}件、缺口{fmti(TOTAL_GAP)}件、盈余{fmti(TOTAL_SURPLUS)}件。
- 调拨：{fmti(TOTAL_TRANSFER)}件，流入=流出，活跃线路{ACTIVE_LANES}条；L01={L01['transfer_qty']}件/{L01['binding_reason']}，L06={L06['transfer_qty']}件/{L06['binding_reason']}。
- 补货：外部{fmti(TOTAL_ORDER)}件；R07{fmti(R07_ORDER)}件、R06{fmti(R06_ORDER)}件；期末预计{fmti(TOTAL_PROJECTED_END)}件、目标{fmti(TOTAL_END_TARGET)}件。
- 约束：入库临界{HIGH_CAP_COUNT}、超载{OVERLOAD_CAP_COUNT}；最高利用率{pct6(UTIL_MAX)}；整箱违规{CASEPACK_VIOLATIONS}、期末缺口{NEG_SLACK_COUNT}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_季度滚动预测任务书与口径.xlsx、附件02_历史区域常规需求台账.xlsx、附件03_季节系数与置信度矩阵.xlsx、附件04_库存仓位与履约约束.xlsx、附件05_补货节奏与调拨规则.xlsx
- deliverables/：2027Q1区域履约需求预测与分仓补货报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"freeze_date":FREEZE.isoformat(),"forecast_year":FORECAST_YEAR,"forecast_months":FORECAST_MONTHS,
 "confidence_threshold":CONFIDENCE_THRESHOLD,"base_weights":BASE_WEIGHTS,"analog_weights":ANALOG_WEIGHTS,
 "cold_scale":COLD_SCALE,"cold_uncertainty_multiplier":COLD_UNCERTAINTY_MULT,"service_z":SERVICE_Z,"review_period_days":REVIEW_PERIOD_DAYS,
 "promotion_coefficient":1.0,"cadence":CADENCE,"high_utilization_threshold":HIGH_UTILIZATION_THRESHOLD,"max_transfer_leadtime":MAX_TRANSFER_LEADTIME,
 "coverage_detail":{f"{x['region']}|{x['category']}":{"available":x["available"],"safety_stock":x["safety_stock"],"opening_target":x["opening_target"],"coverage_gap":x["coverage_gap"],"transferable_surplus":x["transferable_surplus"]} for x in COVERAGE_ROWS},
 "transfer_detail":{x["id"]:{"source":x["source"],"dest":x["dest"],"category":x["category"],"capacity":x["capacity"],"dest_gap":x["dest_gap"],"source_surplus":x["source_surplus"],"transfer_qty":x["transfer_qty"],"residual_gap":x["residual_gap"],"binding_reason":x["binding_reason"]} for x in TRANSFER_ROWS},
 "replenishment_detail":{f"{x['region']}|{x['category']}":{"quarter_demand":x["quarter_demand"],"order_qty":x["order_qty"],"jan":x["jan_replenishment"],"feb":x["feb_replenishment"],"mar":x["mar_replenishment"],"projected_end":x["projected_end"],"ending_target":x["ending_target"]} for x in REPLEN_ROWS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"rounding":"Decimal+ROUND_HALF_UP","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"forecast_total_units":TOTAL_FORECAST,"coverage_gap_total":TOTAL_GAP,"transfer_qty_total":TOTAL_TRANSFER,"external_replenishment_total":TOTAL_ORDER,"stats":"tmp/stats.json"},ensure_ascii=False))
