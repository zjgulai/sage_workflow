#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037500567965483 印尼双平台渠道进入方案。"""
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

TID = "7709037500567965483"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
INDUSTRY, S2, S3 = "零售电商", "渠道战略与拓展工作流", "制定渠道进入方案"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def intidr(x): return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
def round100(x): return D(x).quantize(Decimal("1E+2"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def idr0(x): return f"IDR {intidr(x):,}"
def idr2(x): return f"IDR {money(x):,}"
def dt(s): return date.fromisoformat(s)

HORIZON_START, HORIZON_END = date(2025, 12, 1), date(2026, 5, 31)
RAMADAN_START, RAMADAN_END, EID_DATE = date(2026, 2, 18), date(2026, 3, 19), date(2026, 3, 20)
INBOUND_TARGET = date(2026, 2, 9)
FX = D("2250")
VAT_RATE = D("0.11")
TARGET_MARGIN = D("0.08")
PRICE_CAP = D("1.08")
SKU_LOGISTIC_CAP = D("0.30")
PORTFOLIO_LOGISTIC_CAP = D("0.20")
WEIGHT_LIMIT = D("2.5")
SIDE_LIMIT = 60
BUDGET_TOTAL = D("396000000")
MIN_CONTRIBUTION_COVERAGE = D("1.05")
MIN_PORTFOLIO_MARGIN = D("0.12")

PLATFORMS = {
    "Tokopedia": {
        "variable_rate": D("0.092"), "fixed_fee": D("1500"),
        "role": "搜索与货架电商主阵地", "peak_month": "2026-02",
        "demand_pct": [D("0.10"), D("0.16"), D("0.30"), D("0.20"), D("0.14"), D("0.10")],
        "budget_pct": [D("0.10"), D("0.15"), D("0.28"), D("0.22"), D("0.15"), D("0.10")],
    },
    "TikTok Shop": {
        "variable_rate": D("0.17"), "fixed_fee": D("2500"),
        "role": "内容、达人与直播增量阵地", "peak_month": "2026-03",
        "demand_pct": [D("0.07"), D("0.11"), D("0.21"), D("0.34"), D("0.17"), D("0.10")],
        "budget_pct": [D("0.08"), D("0.12"), D("0.20"), D("0.32"), D("0.18"), D("0.10")],
    },
}
PLATFORM_NAMES = list(PLATFORMS)

BUDGET_USES = {
    "Tokopedia": [
        ("搜索与站内广告", D("0.34")), ("平台活动与券补", D("0.22")),
        ("店铺内容与详情页本地化", D("0.12")), ("物流体验补贴", D("0.14")),
        ("合规与入驻服务", D("0.08")), ("预备金", D("0.10")),
    ],
    "TikTok Shop": [
        ("达人联盟与短视频", D("0.32")), ("直播间运营", D("0.18")),
        ("效果广告", D("0.20")), ("平台活动与券补", D("0.12")),
        ("物流体验补贴", D("0.08")), ("合规与入驻服务", D("0.04")),
        ("预备金", D("0.06")),
    ],
}

LANES = {
    "standard": {"name": "标准拼箱海空联运", "rate": D("22000"), "handling": D("2500"), "leadtime": 24, "planned": date(2026, 1, 10), "active": "是"},
    "textile": {"name": "纺织品集货海运", "rate": D("19000"), "handling": D("2000"), "leadtime": 27, "planned": date(2026, 1, 7), "active": "是"},
    "liquid": {"name": "液体敏感货专线", "rate": D("28000"), "handling": D("4000"), "leadtime": 31, "planned": date(2026, 1, 5), "active": "是"},
    "bulky": {"name": "大件海运专线", "rate": D("28000"), "handling": D("4500"), "leadtime": 35, "planned": date(2026, 1, 3), "active": "否"},
    "fragile": {"name": "易碎品加固专线", "rate": D("28000"), "handling": D("3500"), "leadtime": 29, "planned": date(2026, 1, 4), "active": "否"},
}

# id, name, category, exw_cny, weight_kg, longest_side_cm, lane, duty_rate,
# cert_ready, label_ready, restricted, battery, cold_chain, benchmark_idr,
# tokopedia_units_6m, tiktok_units_6m
SKU_INPUT = [
 ("SKU01","婴儿棉柔巾100抽","纸品","5.8","0.32",23,"standard","0.075","是","是","否","否","否","38000",3300,4100),
 ("SKU02","婴儿柔湿巾80抽","护理","8","0.48",24,"liquid","0.10","是","是","否","否","否","68000",3600,3400),
 ("SKU03","纸尿裤NB54片","尿裤","24","0.78",38,"standard","0.075","是","是","否","否","否","128000",2600,1800),
 ("SKU04","纸尿裤M44片","尿裤","23","0.72",37,"standard","0.075","是","是","否","否","否","122000",2400,1650),
 ("SKU05","拉拉裤L38片","尿裤","22","0.68",36,"standard","0.075","是","是","否","否","否","118000",2200,1550),
 ("SKU06","婴儿纱布浴巾","纺织","8.5","0.28",55,"textile","0.15","是","是","否","否","否","52000",1900,2600),
 ("SKU07","婴儿隔尿垫","纺织","9.8","0.45",52,"textile","0.15","是","是","否","否","否","62000",1800,2100),
 ("SKU08","硅胶围兜","喂养","5.2","0.18",24,"standard","0.10","是","是","否","否","否","39000",1700,3100),
 ("SKU09","婴儿咬胶","玩具","4.6","0.16",18,"standard","0.10","是","是","否","否","否","35000",1500,2900),
 ("SKU10","婴儿餐具套装","喂养","7.8","0.38",28,"standard","0.10","是","是","否","否","否","56000",1400,2250),
 ("SKU11","奶瓶刷套装","喂养","4.8","0.22",25,"standard","0.10","是","是","否","否","否","33000",1550,1900),
 ("SKU12","婴儿安抚巾","纺织","6.8","0.24",32,"textile","0.15","是","是","否","否","否","43000",1250,2050),
 ("SKU13","婴儿润肤乳200ml","护理","9","0.25",16,"liquid","0.10","否","是","否","否","否","65000",2600,3500),
 ("SKU14","婴儿洗发水300ml","护理","8","0.34",18,"liquid","0.10","是","是","是","否","否","62000",2300,3200),
 ("SKU15","恒温调奶器","电器","45","1.25",28,"fragile","0.10","是","是","否","是","否","310000",1300,1200),
 ("SKU16","电动吸鼻器","电器","18","0.42",22,"fragile","0.10","是","是","否","是","否","150000",1400,1500),
 ("SKU17","婴儿理发器","电器","16","0.38",20,"fragile","0.10","是","是","否","是","否","140000",1200,1600),
 ("SKU18","婴儿洗衣液1L","护理","10","1.12",24,"liquid","0.10","是","是","否","否","否","68000",2600,2150),
 ("SKU19","奶瓶清洁剂500ml","护理","7","0.58",19,"liquid","0.10","是","是","否","否","否","48000",1900,1750),
 ("SKU20","婴儿折叠浴盆","大件","28","1.9",68,"bulky","0.10","是","是","否","否","否","190000",1100,900),
 ("SKU21","婴儿游戏围栏","大件","55","3.2",82,"bulky","0.10","是","是","否","否","否","420000",600,500),
 ("SKU22","婴儿指甲剪套装","护理","3.8","0.12",15,"standard","0.10","是","是","否","否","否","28000",180,220),
 ("SKU23","婴儿辅食剪刀","喂养","6.8","0.18",17,"standard","0.10","是","是","否","否","否","42000",230,260),
 ("SKU24","婴儿抱被","纺织","15","0.85",58,"textile","0.15","是","是","否","否","否","84000",1400,1800),
]

# ---------- deterministic business calculations ----------
SKUS = []
for row in SKU_INPUT:
    (sid,name,cat,exw,weight,side,lane,duty,cert,label,restricted,battery,cold,benchmark,u_t,u_k) = row
    exw, weight, duty, benchmark = D(exw), D(weight), D(duty), D(benchmark)
    laneinfo = LANES[lane]
    product_cost = money(exw * FX)
    freight = money(weight * laneinfo["rate"] + laneinfo["handling"])
    duty_amt = money((product_cost + freight) * duty)
    vat_amt = money((product_cost + freight + duty_amt) * VAT_RATE)
    landed = money(product_cost + freight + duty_amt + vat_amt)
    req_t = money((landed + PLATFORMS["Tokopedia"]["fixed_fee"]) / (D(1) - PLATFORMS["Tokopedia"]["variable_rate"] - TARGET_MARGIN))
    req_k = money((landed + PLATFORMS["TikTok Shop"]["fixed_fee"]) / (D(1) - PLATFORMS["TikTok Shop"]["variable_rate"] - TARGET_MARGIN))
    price = round100(max(req_t, req_k))
    ceiling = money(benchmark * PRICE_CAP)
    fee_t = money(price * PLATFORMS["Tokopedia"]["variable_rate"])
    contrib_t = money(price - landed - PLATFORMS["Tokopedia"]["fixed_fee"] - fee_t)
    margin_t = contrib_t / price
    fee_k = money(price * PLATFORMS["TikTok Shop"]["variable_rate"])
    contrib_k = money(price - landed - PLATFORMS["TikTok Shop"]["fixed_fee"] - fee_k)
    margin_k = contrib_k / price
    total_units = u_t + u_k
    contribution_total = money(contrib_t * D(u_t) + contrib_k * D(u_k))
    weighted_contrib_unit = money(contribution_total / D(total_units))
    blended_margin = contribution_total / (price * D(total_units))
    freight_ratio = freight / price
    gmv_t = money(price * D(u_t))
    gmv_k = money(price * D(u_k))
    gmv_total = money(gmv_t + gmv_k)
    logistics_total = money(freight * D(total_units))
    stage1 = cert == "是" and label == "是" and restricted == "否" and battery == "否"
    stage2 = stage1 and weight <= WEIGHT_LIMIT and side <= SIDE_LIMIT and freight_ratio <= SKU_LOGISTIC_CAP and cold == "否"
    stage3 = stage2 and blended_margin >= TARGET_MARGIN and price <= ceiling and total_units >= 500
    final = "入选" if stage3 else "剔除"
    if not stage1:
        failure_stage = "阶段一合规"
    elif not stage2:
        failure_stage = "阶段二物流"
    elif not stage3:
        failure_stage = "阶段三商业"
    else:
        failure_stage = "无"
    if not stage1:
        if cert != "是": reason = "认证未就绪"
        elif label != "是": reason = "印尼语标签未就绪"
        elif restricted == "是": reason = "成分受限"
        else: reason = "带电/电器首批禁入"
    elif not stage2:
        if weight > WEIGHT_LIMIT: reason = "超重量上限"
        elif side > SIDE_LIMIT: reason = "超尺寸上限"
        elif freight_ratio > SKU_LOGISTIC_CAP: reason = "物流成本率超限"
        else: reason = "冷链约束"
    elif not stage3:
        if total_units < 500: reason = "双平台需求不足"
        elif price > ceiling: reason = "价格超过基准上限"
        else: reason = "贡献率低于门槛"
    else:
        reason = "无"
    if final != "入选":
        guardrail = "非入选，不执行"
    elif price / benchmark > D(1):
        guardrail = "高于基准但低于上限，周监控"
    else:
        guardrail = "不高于基准，可执行"
    SKUS.append(dict(
        id=sid,name=name,category=cat,exw=exw,weight=weight,side=side,lane=lane,duty_rate=duty,
        cert=cert,label=label,restricted=restricted,battery=battery,cold=cold,benchmark=benchmark,
        units_tokopedia=u_t,units_tiktok=u_k,product_cost=product_cost,freight=freight,duty_amt=duty_amt,
        vat_amt=vat_amt,landed=landed,req_tokopedia=req_t,req_tiktok=req_k,price=price,ceiling=ceiling,
        price_ratio=price/benchmark,fee_tokopedia=fee_t,contrib_tokopedia=contrib_t,margin_tokopedia=margin_t,
        fee_tiktok=fee_k,contrib_tiktok=contrib_k,margin_tiktok=margin_k,total_units=total_units,
        contribution_total=contribution_total,weighted_contrib_unit=weighted_contrib_unit,blended_margin=blended_margin,
        freight_ratio=freight_ratio,gmv_tokopedia=gmv_t,gmv_tiktok=gmv_k,gmv_total=gmv_total,
        logistics_total=logistics_total,stage1=stage1,stage2=stage2,stage3=stage3,final=final,
        failure_stage=failure_stage,failure_reason=reason,pricing_guardrail=guardrail,
    ))

CANDIDATE_TOTAL = len(SKUS)
STAGE1_PASS = sum(1 for s in SKUS if s["stage1"])
STAGE2_PASS = sum(1 for s in SKUS if s["stage2"])
FINAL_SKUS = [s for s in SKUS if s["final"] == "入选"]
FINAL_TOTAL = len(FINAL_SKUS)
STAGE_FAIL = Counter(s["failure_stage"] for s in SKUS if s["failure_stage"] != "无")
SELECTED_IDS = [s["id"] for s in FINAL_SKUS]
assert (CANDIDATE_TOTAL, STAGE1_PASS, STAGE2_PASS, FINAL_TOTAL) == (24, 19, 15, 12)
assert STAGE_FAIL == Counter({"阶段一合规": 5, "阶段二物流": 4, "阶段三商业": 3})
assert CANDIDATE_TOTAL == FINAL_TOTAL + sum(STAGE_FAIL.values())

UNITS_T = sum(s["units_tokopedia"] for s in FINAL_SKUS)
UNITS_K = sum(s["units_tiktok"] for s in FINAL_SKUS)
UNITS_TOTAL = UNITS_T + UNITS_K
GMV_T = sum((s["gmv_tokopedia"] for s in FINAL_SKUS), D("0.00"))
GMV_K = sum((s["gmv_tiktok"] for s in FINAL_SKUS), D("0.00"))
GMV_TOTAL = money(GMV_T + GMV_K)
CONTRIB_TOTAL = sum((s["contribution_total"] for s in FINAL_SKUS), D("0.00"))
LOGISTICS_TOTAL = sum((s["logistics_total"] for s in FINAL_SKUS), D("0.00"))
PORTFOLIO_MARGIN = CONTRIB_TOTAL / GMV_TOTAL
PORTFOLIO_LOGISTIC_RATIO = LOGISTICS_TOTAL / GMV_TOTAL
MIN_SELECTED_MARGIN = min(s["blended_margin"] for s in FINAL_SKUS)
MAX_SELECTED_PRICE_RATIO = max(s["price_ratio"] for s in FINAL_SKUS)
MAX_SELECTED_FREIGHT_RATIO = max(s["freight_ratio"] for s in FINAL_SKUS)
AVG_SELECTED_PRICE = GMV_TOTAL / D(UNITS_TOTAL)
T_RAW_SHARE = GMV_T / GMV_TOTAL
K_RAW_SHARE = GMV_K / GMV_TOTAL
TOK_BUDGET = intidr(BUDGET_TOTAL * T_RAW_SHARE)
TIK_BUDGET = BUDGET_TOTAL - TOK_BUDGET
CONTRIBUTION_COVERAGE = CONTRIB_TOTAL / BUDGET_TOTAL
BUDGET_GMV_RATIO = BUDGET_TOTAL / GMV_TOTAL
assert T_RAW_SHARE + K_RAW_SHARE == 1
assert TOK_BUDGET + TIK_BUDGET == BUDGET_TOTAL
assert PORTFOLIO_MARGIN >= MIN_PORTFOLIO_MARGIN
assert PORTFOLIO_LOGISTIC_RATIO <= PORTFOLIO_LOGISTIC_CAP
assert CONTRIBUTION_COVERAGE >= MIN_CONTRIBUTION_COVERAGE

def allocate(total, parts):
    vals = [intidr(total * p) for _name, p in parts[:-1]]
    vals.append(total - sum(vals))
    return vals
BUDGET_ALLOC = {p: allocate(TOK_BUDGET if p == "Tokopedia" else TIK_BUDGET, BUDGET_USES[p]) for p in PLATFORM_NAMES}
for p in PLATFORM_NAMES:
    assert sum(BUDGET_ALLOC[p]) == (TOK_BUDGET if p == "Tokopedia" else TIK_BUDGET)
    assert sum((x[1] for x in BUDGET_USES[p]), D("0")) == D("1")

MONTHS = [date(2025,12,1),date(2026,1,1),date(2026,2,1),date(2026,3,1),date(2026,4,1),date(2026,5,1)]
MONTH_PHASES = ["冷启动建档","冷启动放量","斋月前蓄水","斋月/开斋节峰值","开斋节后复购","常态化复盘"]
MONTH_FOCUS = [
    "双平台入驻、详情页印尼语本地化与首轮内容铺设",
    "搜索词卡位与达人短视频测试",
    "Tokopedia斋月前家庭囤货搜索峰值",
    "TikTok Shop斋月末段内容与直播峰值",
    "开斋节后复购、评价沉淀与券补收敛",
    "复购留存、ROI复盘与下一批SKU门槛复核",
]
MONTHLY = []
for idx, month in enumerate(MONTHS):
    rec = {"month": month, "phase": MONTH_PHASES[idx], "focus": MONTH_FOCUS[idx]}
    for p in PLATFORM_NAMES:
        key = "tokopedia" if p == "Tokopedia" else "tiktok"
        rec[f"demand_pct_{key}"] = PLATFORMS[p]["demand_pct"][idx]
        rec[f"budget_pct_{key}"] = PLATFORMS[p]["budget_pct"][idx]
        rec[f"units_{key}"] = intidr(D(UNITS_T if p == "Tokopedia" else UNITS_K) * rec[f"demand_pct_{key}"])
        rec[f"gmv_{key}"] = intidr((GMV_T if p == "Tokopedia" else GMV_K) * rec[f"demand_pct_{key}"])
    MONTHLY.append(rec)
# Demand percentages and base totals were chosen to keep unit forecasts integral.
for pkey, total_units, total_gmv in [("tokopedia", UNITS_T, GMV_T), ("tiktok", UNITS_K, GMV_K)]:
    assert sum(r[f"units_{pkey}"] for r in MONTHLY) == total_units
    assert sum(r[f"gmv_{pkey}"] for r in MONTHLY) == total_gmv
for pkey, total_budget in [("tokopedia", TOK_BUDGET), ("tiktok", TIK_BUDGET)]:
    vals = []
    for r in MONTHLY[:-1]:
        vals.append(intidr(total_budget * r[f"budget_pct_{pkey}"]))
    vals.append(total_budget - sum(vals))
    for r, v in zip(MONTHLY, vals):
        r[f"budget_{pkey}"] = v
    assert sum(r[f"budget_{pkey}"] for r in MONTHLY) == total_budget
for r in MONTHLY:
    r["budget_total"] = r["budget_tokopedia"] + r["budget_tiktok"]
    r["demand_gap_t_minus_k"] = r["demand_pct_tokopedia"] - r["demand_pct_tiktok"]
FEB_GAP = MONTHLY[2]["demand_pct_tokopedia"] - MONTHLY[2]["demand_pct_tiktok"]
MAR_GAP = MONTHLY[3]["demand_pct_tiktok"] - MONTHLY[3]["demand_pct_tokopedia"]
PEAK_MISMATCH_VIOLATIONS = 0 if (
    MONTHLY[2]["demand_pct_tokopedia"] >= D("0.28") and MONTHLY[3]["demand_pct_tiktok"] >= D("0.32")
    and max(r["budget_tokopedia"] for r in MONTHLY) == MONTHLY[2]["budget_tokopedia"]
    and max(r["budget_tiktok"] for r in MONTHLY) == MONTHLY[3]["budget_tiktok"]
) else 1
assert PEAK_MISMATCH_VIOLATIONS == 0

LANE_CALC = {}
for code, lane in LANES.items():
    latest = INBOUND_TARGET - timedelta(days=lane["leadtime"])
    buffer_days = (latest - lane["planned"]).days
    status = "阻断" if buffer_days < 0 else "紧张" if buffer_days < 5 else "通过"
    LANE_CALC[code] = dict(lane, latest=latest, buffer=buffer_days, status=status)
ACTIVE_BUFFER_MIN = min(LANE_CALC[c]["buffer"] for c in ("standard", "textile", "liquid"))
LOGISTICS_GATE_RESULT = "不通过" if ACTIVE_BUFFER_MIN < 0 else "有条件通过" if ACTIVE_BUFFER_MIN < 5 else "通过"
assert ACTIVE_BUFFER_MIN == 4 and LOGISTICS_GATE_RESULT == "有条件通过"

COUNT_CLOSURE_DIFF = CANDIDATE_TOTAL - FINAL_TOTAL - sum(STAGE_FAIL.values())
BUDGET_PLATFORM_DIFF = TOK_BUDGET + TIK_BUDGET - BUDGET_TOTAL
BUDGET_USE_DIFFS = {p: sum(BUDGET_ALLOC[p]) - (TOK_BUDGET if p == "Tokopedia" else TIK_BUDGET) for p in PLATFORM_NAMES}
BUDGET_CLOSURE_TOTAL = abs(BUDGET_PLATFORM_DIFF) + sum(abs(x) for x in BUDGET_USE_DIFFS.values())
MONTH_BUDGET_DIFFS = {p: sum(r[f"budget_{'tokopedia' if p == 'Tokopedia' else 'tiktok'}"] for r in MONTHLY) - (TOK_BUDGET if p == "Tokopedia" else TIK_BUDGET) for p in PLATFORM_NAMES}
assert COUNT_CLOSURE_DIFF == 0 and BUDGET_CLOSURE_TOTAL == 0 and all(v == 0 for v in MONTH_BUDGET_DIFFS.values())
GATE_RESULTS = [
    ("G1", "SKU漏斗计数闭合", COUNT_CLOSURE_DIFF, D("0"), "通过" if COUNT_CLOSURE_DIFF == 0 else "不通过"),
    ("G2", "组合贡献率不低于12%", PORTFOLIO_MARGIN, MIN_PORTFOLIO_MARGIN, "通过" if PORTFOLIO_MARGIN >= MIN_PORTFOLIO_MARGIN else "不通过"),
    ("G3", "入选组合物流成本率不超过20%", PORTFOLIO_LOGISTIC_RATIO, PORTFOLIO_LOGISTIC_CAP, "通过" if PORTFOLIO_LOGISTIC_RATIO <= PORTFOLIO_LOGISTIC_CAP else "不通过"),
    ("G4", "斋月节奏错位违例数为0", D(PEAK_MISMATCH_VIOLATIONS), D("0"), "通过" if PEAK_MISMATCH_VIOLATIONS == 0 else "不通过"),
    ("G5", "预算综合闭合差为0", BUDGET_CLOSURE_TOTAL, D("0"), "通过" if BUDGET_CLOSURE_TOTAL == 0 else "不通过"),
    ("G6", "活跃线路最小入仓缓冲天数", D(ACTIVE_BUFFER_MIN), D("0"), LOGISTICS_GATE_RESULT),
]
OVERALL_DECISION = "暂缓进入" if any(x[4] == "不通过" for x in GATE_RESULTS) else "有条件进入" if any(x[4] == "有条件通过" for x in GATE_RESULTS) else "进入"
assert OVERALL_DECISION == "有条件进入"

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM0, PCT6, INT = '0.00', '#,##0', '0.000000%', '#,##0'
RATIO2 = '0.00'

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
        tolerance=max(1e-7,abs(float(expected))*1e-11)
        if diff > tolerance: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments: evidence inputs and rules only, no result aggregates ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"进入任务书",f"{ENTITY} · 印尼双平台渠道进入任务书",["项目","内容"],[
 ["委托主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["目标市场","印度尼西亚；跨境母婴用品首发"],
 ["目标渠道","Tokopedia + TikTok Shop 双平台，不是单平台进入"],
 ["预测周期","2025-12-01至2026-05-31，覆盖斋月前、斋月、开斋节后"],
 ["启动运营预算","IDR 396,000,000；不含采购货款，含营销、内容、物流体验补贴、合规与预备金"],
 ["决策输出","印尼双平台渠道进入方案.xlsx；给出SKU、IDR定价、预算、月度节奏、物流约束、Gate与风险方案"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"],
],[28,112])
sheet_table(wb,"决策门槛",f"{ENTITY} · SKU、定价、预算与Gate规则",["规则","口径","阈值"],[
 ["阶段一合规","认证就绪、印尼语标签就绪、非成分受限、非带电/电器","四项同时成立"],
 ["阶段二物流","重量、最长边、物流成本率、冷链约束","重量≤2.5kg；最长边≤60cm；物流成本率≤30%；无冷链"],
 ["阶段三商业","双平台需求、价格上限、贡献率","需求≥500件；统一价≤基准价×108%；加权贡献率≥8%"],
 ["统一价定价","max(双平台必需价)，再按100 IDR粒度向上/就近舍入","ROUND(x,-2)"],
 ["预算分配","按入选SKU双平台预测GMV占比分配运营预算","平台预算合计=IDR 396,000,000"],
 ["组合护栏","组合贡献率、物流成本率、贡献覆盖","组合贡献率≥12%；物流成本率≤20%；贡献/预算≥105%"],
 ["Gate优先级","任一不通过即暂缓；无阻断但缓冲紧张则有条件进入","不通过>有条件通过>通过"],
],[20,82,48])
sheet_table(wb,"平台角色",f"{ENTITY} · Tokopedia与TikTok Shop角色分工",["平台","角色","变量费率","单件固定费IDR","需求峰值月"],[
 [p,PLATFORMS[p]["role"],float(PLATFORMS[p]["variable_rate"]),float(PLATFORMS[p]["fixed_fee"]),PLATFORMS[p]["peak_month"]] for p in PLATFORM_NAMES],
 [22,58,14,18,14],{3:PCT6,4:NUM2},
 ["平台角色用于预算用途与月度节奏设计，不预先给出预算分配结果。"])
wb.save(os.path.join(ATT,"附件01_进入任务书与决策规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sku_headers=["SKU ID","SKU名称","类目","EXW(CNY)","重量kg","最长边cm","线路代码","关税率","认证就绪","印尼语标签","成分受限","带电/电器","冷链要求","市场基准价IDR","Tokopedia 6月需求","TikTok Shop 6月需求"]
sheet_table(wb,"SKU候选池",f"{ENTITY} · 印尼首发24个SKU候选池",sku_headers,
 [list(r) for r in SKU_INPUT],
 [12,24,12,12,10,12,12,10,12,14,12,12,12,16,18,20],
 {4:NUM2,5:NUM2,6:INT,8:PCT6,14:NUM2,15:INT,16:INT},
 ["需求为2025-12至2026-05双平台预测件数；本附件只给候选输入，不给筛选结果。"])
sheet_table(wb,"合规证据口径",f"{ENTITY} · SKU合规证据口径",["字段","判定口径"],[
 ["认证就绪","印尼销售所需产品/进口文件已在首发前准备完成"],["印尼语标签","外包装、详情页和警示语具备印尼语版本"],["成分受限","含首批跨境禁限成分则为是"],["带电/电器","带电或电器类首批不进入跨境母婴首发"],["冷链要求","需要温控或冷链则为是"],["市场基准价","同规格印尼主流平台可比件价格中位数"]],[22,104])
wb.save(os.path.join(ATT,"附件02_SKU候选池与合规标签.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"平台费率参数",f"{ENTITY} · 双平台费率参数",["平台","变量费率","单件固定费IDR","角色"],[
 [p,float(PLATFORMS[p]["variable_rate"]),float(PLATFORMS[p]["fixed_fee"]),PLATFORMS[p]["role"]] for p in PLATFORM_NAMES],
 [22,14,18,62],{2:PCT6,3:NUM2},
 ["变量费率含平台佣金、支付/交易费及内容或活动的混合费率，用于保守测算。"])
budget_rows=[]
for p in PLATFORM_NAMES:
    for name,pct in BUDGET_USES[p]: budget_rows.append([p,name,float(pct),"输入比例；最终金额需在交付物复算"])
sheet_table(wb,"预算用途比例",f"{ENTITY} · 双平台运营预算用途比例",["平台","用途","比例","说明"],budget_rows,
 [22,30,14,58],{3:PCT6},
 ["启动运营预算不含采购货款；每个平台用途比例各自合计100%。"])
month_rows=[]
for i,m in enumerate(MONTHS):
    month_rows.append([m,MONTH_PHASES[i],float(PLATFORMS["Tokopedia"]["demand_pct"][i]),float(PLATFORMS["TikTok Shop"]["demand_pct"][i]),float(PLATFORMS["Tokopedia"]["budget_pct"][i]),float(PLATFORMS["TikTok Shop"]["budget_pct"][i]),MONTH_FOCUS[i]])
sheet_table(wb,"月度节奏参数",f"{ENTITY} · 斋月错位月度输入",["月份","阶段","Tokopedia需求占比","TikTok需求占比","Tokopedia预算占比","TikTok预算占比","运营重点"],month_rows,
 [14,18,18,18,18,18,84],{1:"yyyy-mm-dd",3:PCT6,4:PCT6,5:PCT6,6:PCT6},
 ["Tokopedia峰值在2026-02斋月前囤货，TikTok Shop峰值在2026-03斋月末段与开斋节内容转化。"])
sheet_table(wb,"斋月时间轴",f"{ENTITY} · 2026斋月时间轴",["节点","日期","运营含义"],[
 ["斋月开始",RAMADAN_START,"家庭消费与内容互动上升"],["斋月结束",RAMADAN_END,"开斋节礼赠与补货窗口"],["开斋节",EID_DATE,"TikTok内容转化高点"],["斋月入仓目标",INBOUND_TARGET,"跨境库存须在此前完成入仓"]],[22,16,84],{2:"yyyy-mm-dd"})
wb.save(os.path.join(ATT,"附件03_双平台费率预算与斋月参数.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
lane_rows=[]
for code,l in LANES.items():
    lane_rows.append([code,l["name"],float(l["rate"]),float(l["handling"]),l["leadtime"],2.5,60,l["active"],l["planned"]])
sheet_table(wb,"线路参数",f"{ENTITY} · 印尼跨境物流线路参数",["线路代码","线路名称","费率IDR/kg","操作费IDR/件","时效天数","重量上限kg","最长边cm","首批启用","计划订舱日"],lane_rows,
 [14,26,16,16,12,14,12,12,14],{3:NUM2,4:NUM2,5:INT,6:NUM2,7:INT,9:"yyyy-mm-dd"},
 ["斋月入仓目标日为2026-02-09；latest booking与缓冲天数需在交付物复算。"])
sheet_table(wb,"包装与申报约束",f"{ENTITY} · 跨境包装与申报约束",["约束","执行口径"],[
 ["液体敏感货","必须走液体敏感货专线，防漏内衬、独立密封和外箱警示"],["纺织品","按纺织集货线申报，成分标签与洗标需印尼语"],["大件/超尺寸","首批不进入；若后续进入需单独头程报价"],["带电/电器","首批跨境母婴SKU不进入"],["申报一致","SKU名称、材质、用途、申报价值与发票一致"],["冷链","需要温控的SKU不进入首发"]],[22,110])
wb.save(os.path.join(ATT,"附件04_跨境物流线路与约束.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"平台活动日历",f"{ENTITY} · 双平台活动日历",["月份","Tokopedia活动重点","TikTok Shop活动重点","节奏错位提示"],[
 ["2025-12","入驻、店铺基础分、搜索词建档","账号冷启动、达人建联、短视频素材库","双平台均冷启动"],
 ["2026-01","搜索广告小步放量、斋月前关键词预埋","内容测品与直播排期","TikTok内容需提前3周"],
 ["2026-02","斋月前家庭囤货搜索峰值","内容蓄水和达人种草","Tokopedia需求峰值先于TikTok"],
 ["2026-03","斋月后半段转化承接","斋月末段与开斋节直播峰值","TikTok峰值错后一个月"],
 ["2026-04","开斋节后复购、评价沉淀","复购短视频与直播复盘","预算收敛"],
 ["2026-05","常态化ROI复盘","内容资产复用与下一波达人","复盘下一批SKU"],
],[14,52,56,42])
sheet_table(wb,"风险登记",f"{ENTITY} · 进入方案风险登记",["风险ID","风险","触发信号","预案","主责岗位"],[
 ["R1","斋月节奏错位","Tokopedia 2月峰值被误搬到TikTok或TikTok 3月峰值预算不足","预算按平台+月锁定，跨平台挪用需重开Gate","渠道拓展经理"],
 ["R2","液体SKU物流成本接近上限","液体敏感货专线报价或汇率波动","周度报价复核，必要时缩量或改组合装","海外运营经理"],
 ["R3","斋月前入仓缓冲不足","活跃线路缓冲天数低于5天","提前订舱或拆分20%急单空运","跨境物流专员"],
 ["R4","统一价接近基准上限","价格/基准价超过100%但低于108%","周监控竞品价，优先组合装而非直接降价","商业分析专员"],
 ["R5","TikTok内容ROI低于预期","贡献覆盖低于105%或直播转化连续两周低于计划","暂停后段预算释放，重测达人与素材","增长策略经理"],
 ["R6","印尼语标签或认证缺口","任一入选SKU文件状态变化","冻结上架并重跑阶段一合规","合规专员"],
],[10,32,48,62,20])
sheet_table(wb,"Gate责任矩阵",f"{ENTITY} · Gate责任矩阵",["Gate","检查主题","主责岗位","输入附件"],[
 ["G1","SKU漏斗计数闭合","渠道战略专员","附件02"],["G2","组合贡献率","商业分析专员","附件02/03"],["G3","物流成本率","海外运营经理","附件02/04"],["G4","斋月节奏错位","增长策略经理","附件03/05"],["G5","预算闭合","渠道拓展经理","附件03"],["G6","入仓缓冲","跨境物流专员","附件04"]],[10,34,22,28])
wb.save(os.path.join(ATT,"附件05_平台活动日历与风险登记.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="进入方案总览"
ws.cell(1,1,f"{ENTITY} · 印尼双平台渠道进入方案").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"预测起点",HORIZON_START,"yyyy-mm-dd"),(4,"预测终点",HORIZON_END,"yyyy-mm-dd"),
 (5,"斋月开始",RAMADAN_START,"yyyy-mm-dd"),(6,"斋月结束",RAMADAN_END,"yyyy-mm-dd"),
 (7,"开斋节",EID_DATE,"yyyy-mm-dd"),(8,"启动运营预算",float(BUDGET_TOTAL),NUM0),
 (9,"币种","IDR",None),(10,"预算口径","不含采购货款；含营销、内容、物流体验补贴、合规与预备金",None)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview_rows=[
 ("候选SKU数",("=COUNTA('SKU分阶段筛选'!A4:A27)",CANDIDATE_TOTAL),"附件02候选池"),
 ("阶段一合规通过",('=COUNTIF(\'SKU分阶段筛选\'!AK4:AK27,"通过")',STAGE1_PASS),"认证/标签/成分/带电"),
 ("阶段二物流通过",('=COUNTIF(\'SKU分阶段筛选\'!AL4:AL27,"通过")',STAGE2_PASS),"重量/尺寸/物流成本率/冷链"),
 ("最终入选SKU",('=COUNTIF(\'SKU分阶段筛选\'!AN4:AN27,"入选")',FINAL_TOTAL),"三阶段筛选"),
 ("入选SKU清单","、".join(SELECTED_IDS),"互斥筛选结果"),
 ("Tokopedia预算",("='双平台预算分配'!B9",float(TOK_BUDGET)),"按入选SKU预测GMV占比"),
 ("TikTok Shop预算",("='双平台预算分配'!B10",float(TIK_BUDGET)),"按入选SKU预测GMV占比"),
 ("双平台预测GMV",("='IDR定价测算'!B36",float(GMV_TOTAL)),"6个月入选SKU"),
 ("组合贡献率",("='IDR定价测算'!B38",float(PORTFOLIO_MARGIN)),"贡献金额/GMV"),
 ("组合物流成本率",("='IDR定价测算'!B40",float(PORTFOLIO_LOGISTIC_RATIO)),"物流金额/GMV"),
 ("贡献覆盖倍数",("='双平台预算分配'!B12",float(CONTRIBUTION_COVERAGE)),"贡献金额/运营预算"),
 ("总体Gate决策",("='Gate与风险方案'!B11",OVERALL_DECISION),"任一不通过即暂缓"),
 ("斋月错位","Tokopedia需求峰值在2月；TikTok Shop需求峰值在3月","预算峰值同步错位"),
]
for i,row in enumerate(overview_rows,13):
    for j,v in enumerate(row,1):
        fmt = NUM0 if i in (18,19,20) and j==2 else PCT6 if i in (21,22) and j==2 else RATIO2 if i==23 and j==2 else None
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,48,66]); wrap_all(ws,1)

# SKU staged screening and unit economics.
ws=wb.create_sheet("SKU分阶段筛选")
headers=["SKU ID","SKU名称","类目","EXW(CNY)","重量kg","最长边cm","线路代码","关税率","认证就绪","印尼语标签","成分受限","带电/电器","冷链要求","市场基准价IDR","Tokopedia需求","TikTok需求","商品成本IDR","线路运费IDR","关税IDR","VAT IDR","落地成本IDR","运费/售价","Tokopedia必需价","TikTok必需价","统一上架价","价格上限","价格/基准","T变量费","T单件贡献","T贡献率","K变量费","K单件贡献","K贡献率","总需求件数","加权单件贡献","加权贡献率","阶段一合规","阶段二物流","阶段三商业","筛选结论","剔除阶段","主要阻断原因","T预测GMV","K预测GMV","总GMV","贡献金额合计","物流金额合计","入选物流率","入选贡献率或999","入选价格比或0"]
ws.cell(1,1,f"{ENTITY} · 24个SKU三阶段筛选与IDR单位经济").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
SNAP="'口径与源数据'!$A$34:$P$57"
LNE="'口径与源数据'!$A$24:$H$28"
raw_expect_keys=["name","category","exw","weight","side","lane","duty_rate","cert","label","restricted","battery","cold","benchmark","units_tokopedia","units_tiktok"]
for idx,s in enumerate(SKUS):
    r=idx+4
    vals=[s["id"]]
    for colno,key in enumerate(raw_expect_keys,2):
        vals.append((f'=IFERROR(VLOOKUP($A{r},{SNAP},{colno},FALSE),"")',s[key]))
    vals += [
      (f"=ROUND(D{r}*'口径与源数据'!$B$4,2)",s["product_cost"]),
      (f"=ROUND(E{r}*IFERROR(VLOOKUP(G{r},{LNE},3,FALSE),0)+IFERROR(VLOOKUP(G{r},{LNE},4,FALSE),0),2)",s["freight"]),
      (f"=ROUND((Q{r}+R{r})*H{r},2)",s["duty_amt"]),
      (f"=ROUND((Q{r}+R{r}+S{r})*'口径与源数据'!$B$5,2)",s["vat_amt"]),
      (f"=ROUND(Q{r}+R{r}+S{r}+T{r},2)",s["landed"]),
      (f"=R{r}/Y{r}",s["freight_ratio"]),
      (f"=ROUND((U{r}+'口径与源数据'!$C$19)/(1-'口径与源数据'!$B$19-'口径与源数据'!$B$6),2)",s["req_tokopedia"]),
      (f"=ROUND((U{r}+'口径与源数据'!$C$20)/(1-'口径与源数据'!$B$20-'口径与源数据'!$B$6),2)",s["req_tiktok"]),
      (f"=ROUND(MAX(W{r},X{r}),-2)",s["price"]),
      (f"=ROUND(N{r}*'口径与源数据'!$B$7,2)",s["ceiling"]),
      (f"=Y{r}/N{r}",s["price_ratio"]),
      (f"=ROUND(Y{r}*'口径与源数据'!$B$19,2)",s["fee_tokopedia"]),
      (f"=ROUND(Y{r}-U{r}-'口径与源数据'!$C$19-AB{r},2)",s["contrib_tokopedia"]),
      (f"=AC{r}/Y{r}",s["margin_tokopedia"]),
      (f"=ROUND(Y{r}*'口径与源数据'!$B$20,2)",s["fee_tiktok"]),
      (f"=ROUND(Y{r}-U{r}-'口径与源数据'!$C$20-AE{r},2)",s["contrib_tiktok"]),
      (f"=AF{r}/Y{r}",s["margin_tiktok"]),
      (f"=O{r}+P{r}",s["total_units"]),
      (f"=ROUND(AT{r}/AH{r},2)",s["weighted_contrib_unit"]),
      (f"=AT{r}/(Y{r}*AH{r})",s["blended_margin"]),
      (f'=IF(AND(I{r}="是",J{r}="是",K{r}="否",L{r}="否"),"通过","未通过")',"通过" if s["stage1"] else "未通过"),
      (f'=IF(AND(AK{r}="通过",E{r}<=\'口径与源数据\'!$B$10,F{r}<=\'口径与源数据\'!$B$11,V{r}<=\'口径与源数据\'!$B$8,M{r}="否"),"通过","未通过")',"通过" if s["stage2"] else "未通过"),
      (f'=IF(AND(AL{r}="通过",AJ{r}>=\'口径与源数据\'!$B$6,Y{r}<=Z{r},AH{r}>=500),"通过","未通过")',"通过" if s["stage3"] else "未通过"),
      (f'=IF(AM{r}="通过","入选","剔除")',s["final"]),
      (f'=IF(AK{r}="未通过","阶段一合规",IF(AL{r}="未通过","阶段二物流",IF(AM{r}="未通过","阶段三商业","无")))',s["failure_stage"]),
      (f'=IF(AK{r}="未通过",IF(I{r}<>"是","认证未就绪",IF(J{r}<>"是","印尼语标签未就绪",IF(K{r}="是","成分受限","带电/电器首批禁入"))),IF(AL{r}="未通过",IF(E{r}>\'口径与源数据\'!$B$10,"超重量上限",IF(F{r}>\'口径与源数据\'!$B$11,"超尺寸上限",IF(V{r}>\'口径与源数据\'!$B$8,"物流成本率超限","冷链约束"))),IF(AM{r}="未通过",IF(AH{r}<500,"双平台需求不足",IF(Y{r}>Z{r},"价格超过基准上限","贡献率低于门槛")),"无")))',s["failure_reason"]),
      (f"=Y{r}*O{r}",s["gmv_tokopedia"]),
      (f"=Y{r}*P{r}",s["gmv_tiktok"]),
      (f"=AQ{r}+AR{r}",s["gmv_total"]),
      (f"=ROUND(AC{r}*O{r}+AF{r}*P{r},2)",s["contribution_total"]),
      (f"=ROUND(R{r}*AH{r},2)",s["logistics_total"]),
      (f'=IF(AN{r}="入选",V{r},0)',s["freight_ratio"] if s["final"]=="入选" else 0),
      (f'=IF(AN{r}="入选",AJ{r},999)',s["blended_margin"] if s["final"]=="入选" else 999),
      (f'=IF(AN{r}="入选",AA{r},0)',s["price_ratio"] if s["final"]=="入选" else 0),
    ]
    fmts={4:NUM2,5:NUM2,6:INT,8:PCT6,14:NUM2,15:INT,16:INT,17:NUM2,18:NUM2,19:NUM2,20:NUM2,21:NUM2,22:PCT6,23:NUM2,24:NUM2,25:NUM0,26:NUM2,27:PCT6,28:NUM2,29:NUM2,30:PCT6,31:NUM2,32:NUM2,33:PCT6,34:INT,35:NUM2,36:PCT6,43:NUM0,44:NUM0,45:NUM0,46:NUM2,47:NUM2,48:PCT6,49:PCT6,50:PCT6}
    for j,val in enumerate(vals,1): put(ws,r,j,val,fmt=fmts.get(j))
widths=[12,24,10,12,10,10,12,10,10,12,10,10,10,14,13,13]+[14]*34
autowidth(ws,widths); wrap_all(ws,1); ws.freeze_panes="B4"

# Pricing presentation and portfolio economics.
ws=wb.create_sheet("IDR定价测算")
ph=["SKU ID","SKU名称","落地成本IDR","统一上架价","市场基准价","价格上限","价格/基准","T贡献率","K贡献率","加权贡献率","总需求","筛选结论","定价护栏"]
ws.cell(1,1,f"{ENTITY} · IDR统一定价与单位贡献测算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,s in enumerate(SKUS):
    r=idx+4; sr=idx+4
    vals=[
      (f"='SKU分阶段筛选'!A{sr}",s["id"]),(f"='SKU分阶段筛选'!B{sr}",s["name"]),
      (f"='SKU分阶段筛选'!U{sr}",s["landed"]),(f"='SKU分阶段筛选'!Y{sr}",s["price"]),
      (f"='SKU分阶段筛选'!N{sr}",s["benchmark"]),(f"='SKU分阶段筛选'!Z{sr}",s["ceiling"]),
      (f"='SKU分阶段筛选'!AA{sr}",s["price_ratio"]),(f"='SKU分阶段筛选'!AD{sr}",s["margin_tokopedia"]),
      (f"='SKU分阶段筛选'!AG{sr}",s["margin_tiktok"]),(f"='SKU分阶段筛选'!AJ{sr}",s["blended_margin"]),
      (f"='SKU分阶段筛选'!AH{sr}",s["total_units"]),(f"='SKU分阶段筛选'!AN{sr}",s["final"]),
      (f'=IF(L{r}<>"入选","非入选，不执行",IF(G{r}>1,"高于基准但低于上限，周监控","不高于基准，可执行"))',s["pricing_guardrail"]),
    ]
    fmts={3:NUM2,4:NUM0,5:NUM2,6:NUM2,7:PCT6,8:PCT6,9:PCT6,10:PCT6,11:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,30,1,"入选组合汇总",bold=True); ws.merge_cells("A30:M30")
for j,h in enumerate(["指标","数值","口径"],1): put(ws,31,j,h,bold=True,fill=HDR)
summary_rows=[
 ("入选SKU数",('=COUNTIF(\'SKU分阶段筛选\'!AN4:AN27,"入选")',FINAL_TOTAL),INT,"三阶段最终入选"),
 ("入选总需求",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!AH4:AH27)',UNITS_TOTAL),INT,"件"),
 ("Tokopedia GMV",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!AQ4:AQ27)',GMV_T),NUM0,"IDR"),
 ("TikTok Shop GMV",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!AR4:AR27)',GMV_K),NUM0,"IDR"),
 ("总GMV",("=B34+B35",GMV_TOTAL),NUM0,"双平台合计"),
 ("贡献金额",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!AT4:AT27)',CONTRIB_TOTAL),NUM2,"扣除落地成本、平台变动费与固定费"),
 ("组合贡献率",("=B37/B36",PORTFOLIO_MARGIN),PCT6,"贡献金额/GMV"),
 ("物流金额",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!AU4:AU27)',LOGISTICS_TOTAL),NUM2,"线路运费×需求"),
 ("组合物流成本率",("=B39/B36",PORTFOLIO_LOGISTIC_RATIO),PCT6,"物流金额/GMV"),
 ("最低单品加权贡献率",("=MIN('SKU分阶段筛选'!AW4:AW27)",MIN_SELECTED_MARGIN),PCT6,"入选SKU最小值"),
 ("最高价格/基准",("=MAX('SKU分阶段筛选'!AX4:AX27)",MAX_SELECTED_PRICE_RATIO),PCT6,"入选SKU最大值"),
 ("加权平均售价",("=B36/B33",AVG_SELECTED_PRICE),NUM2,"GMV/总需求"),
 ("Tokopedia入选需求",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!O4:O27)',UNITS_T),INT,"件"),
 ("TikTok入选需求",('=SUMIF(\'SKU分阶段筛选\'!AN4:AN27,"入选",\'SKU分阶段筛选\'!P4:P27)',UNITS_K),INT,"件"),
]
for row,(name,formula,fmt,note) in enumerate(summary_rows,32):
    put(ws,row,1,name); put(ws,row,2,formula,fmt=fmt); put(ws,row,3,note)
autowidth(ws,[12,24,16,14,14,14,12,12,12,14,12,12,42]); wrap_all(ws,1); ws.freeze_panes="A4"

# Dual-platform budget allocation.
ws=wb.create_sheet("双平台预算分配")
ws.cell(1,1,f"{ENTITY} · IDR双平台运营预算分配").font=TF; ws.merge_cells("A1:F1")
base_rows=[
 (3,"启动运营预算",("='口径与源数据'!$B$12",BUDGET_TOTAL),NUM0,"不含采购货款"),
 (4,"Tokopedia预测GMV",("='IDR定价测算'!B34",GMV_T),NUM0,"入选SKU 6个月"),
 (5,"TikTok Shop预测GMV",("='IDR定价测算'!B35",GMV_K),NUM0,"入选SKU 6个月"),
 (6,"预测GMV合计",("=B4+B5",GMV_TOTAL),NUM0,"双平台"),
 (7,"Tokopedia GMV占比",("=B4/B6",T_RAW_SHARE),PCT6,"预算分配权重"),
 (8,"TikTok Shop GMV占比",("=B5/B6",K_RAW_SHARE),PCT6,"预算分配权重"),
 (9,"Tokopedia预算",("=ROUND(B3*B7,0)",TOK_BUDGET),NUM0,"整数IDR"),
 (10,"TikTok Shop预算",("=B3-B9",TIK_BUDGET),NUM0," residual balancing"),
 (11,"平台预算闭合差",("=B9+B10-B3",BUDGET_PLATFORM_DIFF),NUM2,"必须为0"),
 (12,"贡献覆盖倍数",("='IDR定价测算'!B37/B3",CONTRIBUTION_COVERAGE),RATIO2,"贡献金额/启动运营预算"),
 (13,"预算/GMV",("=B3/B6",BUDGET_GMV_RATIO),PCT6,"运营投入强度"),
]
for row,label,val,fmt,note in base_rows:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note)

put(ws,16,1,"Tokopedia预算用途",bold=True); ws.merge_cells("A16:D16")
for j,h in enumerate(["用途","比例","金额IDR","口径"],1): put(ws,17,j,h,bold=True,fill=HDR)
t_amounts=BUDGET_ALLOC["Tokopedia"]
for i,(use,pct) in enumerate(BUDGET_USES["Tokopedia"]):
    r=18+i
    if i < len(BUDGET_USES["Tokopedia"])-1:
        amount=(f"=ROUND($B$9*B{r},0)",t_amounts[i])
    else:
        amount=(f"=$B$9-SUM(C18:C{r-1})",t_amounts[i])
    put(ws,r,1,use); put(ws,r,2,float(pct),fmt=PCT6); put(ws,r,3,amount,fmt=NUM0); put(ws,r,4,"末行残差闭合" if i==len(BUDGET_USES["Tokopedia"])-1 else "比例×平台预算")
put(ws,24,1,"Tokopedia合计",bold=True); put(ws,24,2,("=SUM(B18:B23)",1.0),fmt=PCT6,bold=True); put(ws,24,3,("=SUM(C18:C23)",TOK_BUDGET),fmt=NUM0,bold=True)

put(ws,27,1,"TikTok Shop预算用途",bold=True); ws.merge_cells("A27:D27")
for j,h in enumerate(["用途","比例","金额IDR","口径"],1): put(ws,28,j,h,bold=True,fill=HDR)
k_amounts=BUDGET_ALLOC["TikTok Shop"]
for i,(use,pct) in enumerate(BUDGET_USES["TikTok Shop"]):
    r=29+i
    if i < len(BUDGET_USES["TikTok Shop"])-1:
        amount=(f"=ROUND($B$10*B{r},0)",k_amounts[i])
    else:
        amount=(f"=$B$10-SUM(C29:C{r-1})",k_amounts[i])
    put(ws,r,1,use); put(ws,r,2,float(pct),fmt=PCT6); put(ws,r,3,amount,fmt=NUM0); put(ws,r,4,"末行残差闭合" if i==len(BUDGET_USES["TikTok Shop"])-1 else "比例×平台预算")
put(ws,36,1,"TikTok Shop合计",bold=True); put(ws,36,2,("=SUM(B29:B35)",1.0),fmt=PCT6,bold=True); put(ws,36,3,("=SUM(C29:C35)",TIK_BUDGET),fmt=NUM0,bold=True)

put(ws,39,1,"预算闭合校验",bold=True); ws.merge_cells("A39:F39")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,40,j,h,bold=True,fill=HDR)
budget_checks=[
 ("平台分配闭合","=B9+B10",TOK_BUDGET+TIK_BUDGET,"=B3",BUDGET_TOTAL,"平台金额合计=总预算"),
 ("Tokopedia用途闭合","=C24",TOK_BUDGET,"=B9",TOK_BUDGET,"用途合计=平台预算"),
 ("TikTok用途闭合","=C36",TIK_BUDGET,"=B10",TIK_BUDGET,"用途合计=平台预算"),
 ("用途比例闭合","=B24+B36",2.0,"=2",2.0,"两个平台用途比例均100%"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(budget_checks,41):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,45,1,"综合闭合差异",bold=True); put(ws,45,2,("=ABS(D41)+ABS(D42)+ABS(D43)+ABS(D44)",BUDGET_CLOSURE_TOTAL),fmt=NUM2,bold=True); put(ws,45,3,"必须为0")
autowidth(ws,[32,18,18,18,12,48]); wrap_all(ws,1)

# Ramadan-shifted monthly pacing.
ws=wb.create_sheet("斋月月度节奏")
ws.cell(1,1,f"{ENTITY} · 斋月错位下的双平台月度节奏").font=TF; ws.merge_cells("A1:P1")
put(ws,3,1,"节奏说明",bold=True); put(ws,3,2,"Tokopedia在2026-02承接斋月前搜索囤货峰值；TikTok Shop在2026-03承接斋月末段与开斋节内容峰值。预算峰值必须跟随各自需求峰值。")
mh=["月份","阶段","运营重点","T需求占比","K需求占比","T预算占比","K预算占比","T预测件数","K预测件数","T预测GMV","K预测GMV","T预算","K预算","预算合计","需求份额差T-K","备注"]
for j,h in enumerate(mh,1): put(ws,5,j,h,bold=True,fill=HDR)
monthly_budget_totals=[]
for i,r in enumerate(MONTHLY):
    row=6+i
    monthly_budget_totals.append(r["budget_total"])
    if i < 5:
        fb_t=(f"=ROUND('双平台预算分配'!$B$9*F{row},0)",r["budget_tokopedia"])
        fb_k=(f"=ROUND('双平台预算分配'!$B$10*G{row},0)",r["budget_tiktok"])
    else:
        fb_t=("='双平台预算分配'!$B$9-SUM(L6:L10)",r["budget_tokopedia"])
        fb_k=("='双平台预算分配'!$B$10-SUM(M6:M10)",r["budget_tiktok"])
    vals=[r["month"],r["phase"],r["focus"],float(r["demand_pct_tokopedia"]),float(r["demand_pct_tiktok"]),float(r["budget_pct_tokopedia"]),float(r["budget_pct_tiktok"]),
          (f"=ROUND('IDR定价测算'!$B$44*D{row},0)",r["units_tokopedia"]),(f"=ROUND('IDR定价测算'!$B$45*E{row},0)",r["units_tiktok"]),
          (f"=ROUND('IDR定价测算'!$B$34*D{row},0)",r["gmv_tokopedia"]),(f"=ROUND('IDR定价测算'!$B$35*E{row},0)",r["gmv_tiktok"]),
          fb_t,fb_k,(f"=L{row}+M{row}",r["budget_total"]),(f"=D{row}-E{row}",r["demand_gap_t_minus_k"]),
          "末月预算残差闭合" if i==5 else "输入比例复算"]
    fmts={1:"yyyy-mm",4:PCT6,5:PCT6,6:PCT6,7:PCT6,8:INT,9:INT,10:NUM0,11:NUM0,12:NUM0,13:NUM0,14:NUM0,15:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,12,1,"合计",bold=True)
for col,letter,val,fmt in [
 (4,"D",1.0,PCT6),(5,"E",1.0,PCT6),(6,"F",1.0,PCT6),(7,"G",1.0,PCT6),(8,"H",UNITS_T,INT),(9,"I",UNITS_K,INT),
 (10,"J",GMV_T,NUM0),(11,"K",GMV_K,NUM0),(12,"L",TOK_BUDGET,NUM0),(13,"M",TIK_BUDGET,NUM0),(14,"N",BUDGET_TOTAL,NUM0)]:
    put(ws,12,col,(f"=SUM({letter}6:{letter}11)",val),fmt=fmt,bold=True)
put(ws,15,1,"错位核验",bold=True); ws.merge_cells("A15:C15")
for j,h in enumerate(["指标","数值","口径"],1): put(ws,16,j,h,bold=True,fill=HDR)
ramadan_budget=sum(r["budget_total"] for r in MONTHLY[2:4])
post_eid_budget=sum(r["budget_total"] for r in MONTHLY[4:6])
post_eid_share=post_eid_budget/BUDGET_TOTAL
cadence_rows=[
 ("2月需求份额差（T-K）",("=D8-E8",FEB_GAP),PCT6,"正值表示Tokopedia更前置"),
 ("3月需求份额差（K-T）",("=E9-D9",MAR_GAP),PCT6,"正值表示TikTok更后置"),
 ("预算峰值错位违例数",('=IF(AND(D8>=0.28,E9>=0.32,L8=MAX($L$6:$L$11),M9=MAX($M$6:$M$11)),0,1)',D(PEAK_MISMATCH_VIOLATIONS)),INT,"0表示双平台预算峰值均跟随需求峰值"),
 ("斋月窗口预算合计",("=SUM(L8:M9)",ramadan_budget),NUM0,"2026-02与2026-03双平台预算"),
 ("开斋节后预算占比",("=(L10+L11+M10+M11)/'双平台预算分配'!B3",post_eid_share),PCT6,"2026-04至2026-05"),
]
for row,(name,val,fmt,note) in enumerate(cadence_rows,17):
    put(ws,row,1,name); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note)
autowidth(ws,[14,16,52,13,13,13,13,12,12,15,15,14,14,14,15,20]); wrap_all(ws,1); ws.freeze_panes="A6"

# Cross-border logistics constraints and date arithmetic.
ws=wb.create_sheet("跨境物流约束")
ws.cell(1,1,f"{ENTITY} · 印尼跨境物流约束与斋月入仓复算").font=TF; ws.merge_cells("A1:K1")
lh=["线路代码","线路名称","费率IDR/kg","操作费IDR/件","时效天数","入仓目标日","最晚订舱日","计划订舱日","缓冲天数","状态","首批启用"]
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,(code,l) in enumerate(LANES.items()):
    r=4+idx; lc=LANE_CALC[code]; src=24+idx
    vals=[code,(f"='口径与源数据'!B{src}",l["name"]),(f"='口径与源数据'!C{src}",l["rate"]),(f"='口径与源数据'!D{src}",l["handling"]),(f"='口径与源数据'!E{src}",l["leadtime"]),
          (f"='口径与源数据'!$B$14",float(to_excel(INBOUND_TARGET))),(f"=F{r}-E{r}",float(to_excel(lc["latest"]))),l["planned"],(f"=G{r}-H{r}",lc["buffer"]),
          (f'=IF(I{r}<0,"阻断",IF(I{r}<5,"紧张","通过"))',lc["status"]),l["active"]]
    fmts={3:NUM2,4:NUM2,5:INT,6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",9:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,11,1,"SKU物流约束逐项核验",bold=True); ws.merge_cells("A11:J11")
sh=["SKU ID","筛选结论","线路","重量kg","最长边cm","运费/售价","重量判定","尺寸判定","物流成本率判定","约束结论"]
for j,h in enumerate(sh,1): put(ws,12,j,h,bold=True,fill=HDR)
for idx,s in enumerate(SKUS):
    r=13+idx; sr=4+idx
    weight_ok = "通过" if s["weight"] <= WEIGHT_LIMIT else "未通过"
    side_ok = "通过" if s["side"] <= SIDE_LIMIT else "未通过"
    ratio_ok = "通过" if s["freight_ratio"] <= SKU_LOGISTIC_CAP else "未通过"
    verdict = "未入选" if s["final"] != "入选" else "通过" if (weight_ok==side_ok==ratio_ok=="通过") else "复核"
    vals=[
      (f"='SKU分阶段筛选'!A{sr}",s["id"]),(f"='SKU分阶段筛选'!AN{sr}",s["final"]),(f"='SKU分阶段筛选'!G{sr}",s["lane"]),
      (f"='SKU分阶段筛选'!E{sr}",s["weight"]),(f"='SKU分阶段筛选'!F{sr}",s["side"]),(f"='SKU分阶段筛选'!V{sr}",s["freight_ratio"]),
      (f'=IF(D{r}<=\'口径与源数据\'!$B$10,"通过","未通过")',weight_ok),
      (f'=IF(E{r}<=\'口径与源数据\'!$B$11,"通过","未通过")',side_ok),
      (f'=IF(F{r}<=\'口径与源数据\'!$B$8,"通过","未通过")',ratio_ok),
      (f'=IF(B{r}<>"入选","未入选",IF(AND(G{r}="通过",H{r}="通过",I{r}="通过"),"通过","复核"))',verdict),
    ]
    fmts={4:NUM2,5:INT,6:PCT6}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,40,1,"物流汇总与Gate输入",bold=True); ws.merge_cells("A40:D40")
for j,h in enumerate(["指标","数值","口径","备注"],1): put(ws,41,j,h,bold=True,fill=HDR)
log_rows=[
 ("入选组合物流成本率",("='IDR定价测算'!B40",PORTFOLIO_LOGISTIC_RATIO),PCT6,"物流金额/GMV","Gate≤20%"),
 ("入选最高单品物流成本率",("=MAX('SKU分阶段筛选'!AV4:AV27)",MAX_SELECTED_FREIGHT_RATIO),PCT6,"入选SKU最大值","单SKU≤30%"),
 ("阶段二剔除SKU数",('=COUNTIF(\'SKU分阶段筛选\'!AO4:AO27,"阶段二物流")',STAGE_FAIL["阶段二物流"]),INT,"物流硬约束剔除","计数闭合"),
 ("活跃线路最小缓冲天数",("=MIN(I4:I6)",D(ACTIVE_BUFFER_MIN)),INT,"标准/纺织/液体三条首批启用线路","液体线路最紧张"),
 ("活跃线路Gate状态",('=IF(B45<0,"不通过",IF(B45<5,"有条件通过","通过"))',LOGISTICS_GATE_RESULT),None,"<0不通过；0-4有条件；≥5通过","Gate输入"),
]
for row,(name,val,fmt,note,remark) in enumerate(log_rows,42):
    put(ws,row,1,name); put(ws,row,2,val,fmt=fmt); put(ws,row,3,note); put(ws,row,4,remark)
autowidth(ws,[14,24,14,15,12,14,14,14,12,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Gates and risk plan.
ws=wb.create_sheet("Gate与风险方案")
ws.cell(1,1,f"{ENTITY} · 进入Gate与风险方案").font=TF; ws.merge_cells("A1:G1")
gh=["Gate","检查项","当前值","阈值/规则","结果","证据位置","动作"]
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
gate_formulas=[
 ('=COUNTA(\'SKU分阶段筛选\'!A4:A27)-COUNTIF(\'SKU分阶段筛选\'!AN4:AN27,"入选")-COUNTIF(\'SKU分阶段筛选\'!AO4:AO27,"阶段一合规")-COUNTIF(\'SKU分阶段筛选\'!AO4:AO27,"阶段二物流")-COUNTIF(\'SKU分阶段筛选\'!AO4:AO27,"阶段三商业")',COUNT_CLOSURE_DIFF),
 ("='IDR定价测算'!B38",PORTFOLIO_MARGIN),
 ("='IDR定价测算'!B40",PORTFOLIO_LOGISTIC_RATIO),
 ("='斋月月度节奏'!B19",D(PEAK_MISMATCH_VIOLATIONS)),
 ("='双平台预算分配'!B45",BUDGET_CLOSURE_TOTAL),
 ("='跨境物流约束'!B45",D(ACTIVE_BUFFER_MIN)),
]
gate_evidence=["SKU分阶段筛选","IDR定价测算","跨境物流约束/IDR定价测算","斋月月度节奏","双平台预算分配","跨境物流约束"]
gate_action=["若差值非零，禁止提交进入方案","低于门槛则重算价格或缩减SKU","超限则剔除高物流SKU或重谈线路","违例则重排预算月份","非零则禁止预算释放","提前订舱或拆分急单空运"]
for idx,(gid,label,current,threshold,result) in enumerate(GATE_RESULTS):
    r=4+idx
    fmt=PCT6 if gid in ("G2","G3") else NUM2 if gid=="G5" else INT
    put(ws,r,1,gid); put(ws,r,2,label); put(ws,r,3,gate_formulas[idx],fmt=fmt)
    put(ws,r,4,f"阈值 {float(threshold):.6f}" if isinstance(threshold,Decimal) and threshold < 1 else f"阈值 {threshold}")
    if gid=="G6":
        res_formula=f'=IF(C{r}<0,"不通过",IF(C{r}<5,"有条件通过","通过"))'
    else:
        if gid in ("G2",): res_formula=f'=IF(C{r}>=0.12,"通过","不通过")'
        elif gid=="G3": res_formula=f'=IF(C{r}<=0.2,"通过","不通过")'
        else: res_formula=f'=IF(C{r}=0,"通过","不通过")'
    put(ws,r,5,(res_formula,result)); put(ws,r,6,gate_evidence[idx]); put(ws,r,7,gate_action[idx])
put(ws,11,1,"总体进入决策",bold=True)
put(ws,11,2,('=IF(COUNTIF(E4:E9,"不通过")>0,"暂缓进入",IF(COUNTIF(E4:E9,"有条件通过")>0,"有条件进入","进入"))',OVERALL_DECISION),bold=True)
put(ws,11,3,"决策规则：任一不通过→暂缓；无阻断但有条件→有条件进入；否则进入")
put(ws,14,1,"风险预案",bold=True); ws.merge_cells("A14:G14")
rh=["风险ID","风险","量化触发","预案","主责岗位","联动Gate","当前控制状态"]
for j,h in enumerate(rh,1): put(ws,15,j,h,bold=True,fill=HDR)
risk_rows=[
 ["R1","斋月节奏错位","Tokopedia 2月需求占比30.000000%，TikTok Shop 3月需求占比34.000000%；预算峰值错位违例数为0","预算按平台+月锁定；跨月挪用需重开G4","增长策略经理","G4","受控"],
 ["R2","液体SKU物流成本接近上限",f"SKU02运费/售价为{pct6([s for s in SKUS if s['id']=='SKU02'][0]['freight_ratio'])}，单SKU上限30.000000%","周度线路报价复核；必要时缩量或改组合装","海外运营经理","G3","受控"],
 ["R3","斋月前入仓缓冲不足",f"活跃线路最小缓冲{ACTIVE_BUFFER_MIN}天，低于5天舒适线","液体线路订舱提前或拆分20%急单空运","跨境物流专员","G6","有条件"],
 ["R4","统一价接近基准上限",f"入选SKU最高价格/基准为{pct6(MAX_SELECTED_PRICE_RATIO)}，硬上限108.000000%","周监控竞品价；优先组合装而非直接降价","商业分析专员","G2","受控"],
 ["R5","TikTok内容ROI低于预期",f"当前贡献覆盖倍数{float(CONTRIBUTION_COVERAGE):.2f}，低于1.05即暂停后段预算","暂停4-5月预算释放，重测达人与素材","渠道拓展经理","G5","受控"],
 ["R6","印尼语标签或认证缺口","任一入选SKU文件状态变化即重跑阶段一","冻结上架并回退SKU筛选","合规专员","G1","受控"],
]
for r,row in enumerate(risk_rows,16):
    for j,v in enumerate(row,1): put(ws,r,j,v)
autowidth(ws,[10,30,24,24,16,34,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# Source snapshots and calculation constants. Positions are contractual for formulas above.
ws=wb.create_sheet("口径与源数据")
ws.cell(1,1,f"{ENTITY} · 口径、参数与源数据快照").font=TF; ws.merge_cells("A1:P1")
for j,h in enumerate(["参数","数值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
param_rows=[
 (4,"汇率IDR/CNY",float(FX),"固定测算汇率"),(5,"VAT税率",float(VAT_RATE),"印尼进口VAT测算"),(6,"目标单件贡献率",float(TARGET_MARGIN),"定价与阶段三门槛"),
 (7,"价格上限系数",float(PRICE_CAP),"统一价≤基准价×1.08"),(8,"单SKU物流成本率上限",float(SKU_LOGISTIC_CAP),"阶段二硬约束"),(9,"组合物流成本率上限",float(PORTFOLIO_LOGISTIC_CAP),"组合Gate"),
 (10,"重量上限kg",float(WEIGHT_LIMIT),"阶段二硬约束"),(11,"最长边上限cm",SIDE_LIMIT,"阶段二硬约束"),(12,"启动运营预算IDR",float(BUDGET_TOTAL),"不含采购货款"),
 (13,"最低贡献覆盖倍数",float(MIN_CONTRIBUTION_COVERAGE),"贡献金额/运营预算"),(14,"斋月入仓目标日",INBOUND_TARGET,"跨境物流倒排"),(15,"预测月数",6,"2025-12至2026-05"),
]
for row,name,val,note in param_rows:
    put(ws,row,1,name); put(ws,row,2,val,fmt="yyyy-mm-dd" if isinstance(val,date) else PCT6 if isinstance(val,float) and val<1 else NUM2); put(ws,row,3,note)
ws.cell(17,1,"平台参数快照").font=TF; ws.merge_cells("A17:F17")
for j,h in enumerate(["平台","变量费率","单件固定费IDR","角色","需求峰值月","备注"],1): put(ws,18,j,h,bold=True,fill=HDR)
for row,p in enumerate(PLATFORM_NAMES,19):
    vals=[p,float(PLATFORMS[p]["variable_rate"]),float(PLATFORMS[p]["fixed_fee"]),PLATFORMS[p]["role"],PLATFORMS[p]["peak_month"],"附件03输入"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==2 else NUM2 if j==3 else None)
ws.cell(22,1,"物流线路快照").font=TF; ws.merge_cells("A22:H22")
for j,h in enumerate(["线路代码","线路名称","费率IDR/kg","操作费IDR/件","时效天数","重量上限kg","最长边cm","首批启用"],1): put(ws,23,j,h,bold=True,fill=HDR)
for row,(code,l) in enumerate(LANES.items(),24):
    vals=[code,l["name"],float(l["rate"]),float(l["handling"]),l["leadtime"],2.5,60,l["active"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,4,6) else INT if j in (5,7) else None)
ws.cell(31,1,"SKU源数据快照（附件02只读镜像）").font=TF; ws.merge_cells("A31:P31")
for j,h in enumerate(sku_headers,1): put(ws,33,j,h,bold=True,fill=HDR)
for row,s in enumerate(SKUS,34):
    vals=[s["id"],s["name"],s["category"],float(s["exw"]),float(s["weight"]),s["side"],s["lane"],float(s["duty_rate"]),s["cert"],s["label"],s["restricted"],s["battery"],s["cold"],float(s["benchmark"]),s["units_tokopedia"],s["units_tiktok"]]
    fmts={4:NUM2,5:NUM2,6:INT,8:PCT6,14:NUM2,15:INT,16:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(60,1,"月度节奏输入快照（附件03只读镜像）").font=TF; ws.merge_cells("A60:H60")
for j,h in enumerate(["月份","阶段","T需求占比","K需求占比","T预算占比","K预算占比","运营重点","备注"],1): put(ws,61,j,h,bold=True,fill=HDR)
for row,r in enumerate(MONTHLY,62):
    vals=[r["month"],r["phase"],float(r["demand_pct_tokopedia"]),float(r["demand_pct_tiktok"]),float(r["budget_pct_tokopedia"]),float(r["budget_pct_tiktok"]),r["focus"],"输入比例"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j==1 else PCT6 if j in (3,4,5,6) else None)
ws.cell(70,1,"预算用途输入快照（附件03只读镜像）").font=TF; ws.merge_cells("A70:D70")
for j,h in enumerate(["平台","用途","比例","备注"],1): put(ws,71,j,h,bold=True,fill=HDR)
row=72
for p in PLATFORM_NAMES:
    for use,pct in BUDGET_USES[p]:
        put(ws,row,1,p); put(ws,row,2,use); put(ws,row,3,float(pct),fmt=PCT6); put(ws,row,4,"输入比例；交付物复算金额"); row+=1
autowidth(ws,[22,28,16,20,18,18,18,18,14,14,14,14,16,16,18,18]); wrap_all(ws,1)

# Save and independent readback validation.
DELIVERABLE_NAME="印尼双平台渠道进入方案.xlsx"
path=os.path.join(DEL,DELIVERABLE_NAME)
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
# Recompute core decisions from read-back evidence.
sku_read=wv["SKU分阶段筛选"]
read_counts={
    "stage1":sum(1 for r in range(4,28) if sku_read.cell(r,37).value=="通过"),
    "stage2":sum(1 for r in range(4,28) if sku_read.cell(r,38).value=="通过"),
    "final":sum(1 for r in range(4,28) if sku_read.cell(r,40).value=="入选"),
}
assert read_counts == {"stage1":STAGE1_PASS,"stage2":STAGE2_PASS,"final":FINAL_TOTAL},read_counts
assert wv["Gate与风险方案"]["B11"].value == OVERALL_DECISION
assert abs(float(wv["双平台预算分配"]["B45"].value)) < 1e-8
assert sum(wv["斋月月度节奏"].cell(12,c).value for c in (12,13)) == float(BUDGET_TOTAL)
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
FAIL_IDS={stage:[s["id"] for s in SKUS if s["failure_stage"]==stage] for stage in ("阶段一合规","阶段二物流","阶段三商业")}
FAIL_ID_TEXT={k:"、".join(v) for k,v in FAIL_IDS.items()}
SELECTED_ID_TEXT="、".join(SELECTED_IDS)
STAGE1_ID_TEXT=FAIL_ID_TEXT["阶段一合规"]
STAGE2_ID_TEXT=FAIL_ID_TEXT["阶段二物流"]
STAGE3_ID_TEXT=FAIL_ID_TEXT["阶段三商业"]
FEB=MONTHLY[2]; MAR=MONTHLY[3]; APR=MONTHLY[4]; MAY=MONTHLY[5]
RAMADAN_BUDGET=sum(r["budget_total"] for r in MONTHLY[2:4])
POST_EID_BUDGET=sum(r["budget_total"] for r in MONTHLY[4:6])
POST_EID_SHARE=POST_EID_BUDGET/BUDGET_TOTAL
SKU02=[s for s in SKUS if s["id"]=="SKU02"][0]
SKU10=[s for s in SKUS if s["id"]=="SKU10"][0]
SKU24=[s for s in SKUS if s["id"]=="SKU24"][0]

stats_core={
 "candidate_total":CANDIDATE_TOTAL,"stage1_pass":STAGE1_PASS,"stage2_pass":STAGE2_PASS,"final_total":FINAL_TOTAL,
 "stage_fail_counts":{k:STAGE_FAIL[k] for k in ("阶段一合规","阶段二物流","阶段三商业")},
 "stage_fail_ids":FAIL_IDS,"selected_ids":SELECTED_IDS,
 "units": {"Tokopedia":UNITS_T,"TikTok Shop":UNITS_K,"total":UNITS_TOTAL},
 "gmv_idr": {"Tokopedia":float(GMV_T),"TikTok Shop":float(GMV_K),"total":float(GMV_TOTAL)},
 "contribution_idr":float(CONTRIB_TOTAL),"logistics_idr":float(LOGISTICS_TOTAL),
 "portfolio_margin":float(PORTFOLIO_MARGIN),"portfolio_margin_pct6":pct6(PORTFOLIO_MARGIN),
 "portfolio_logistic_ratio":float(PORTFOLIO_LOGISTIC_RATIO),"portfolio_logistic_ratio_pct6":pct6(PORTFOLIO_LOGISTIC_RATIO),
 "min_selected_margin":float(MIN_SELECTED_MARGIN),"min_selected_margin_pct6":pct6(MIN_SELECTED_MARGIN),
 "max_selected_price_ratio":float(MAX_SELECTED_PRICE_RATIO),"max_selected_price_ratio_pct6":pct6(MAX_SELECTED_PRICE_RATIO),
 "max_selected_freight_ratio":float(MAX_SELECTED_FREIGHT_RATIO),"max_selected_freight_ratio_pct6":pct6(MAX_SELECTED_FREIGHT_RATIO),
 "avg_selected_price_idr":float(AVG_SELECTED_PRICE),
 "budget_total_idr":float(BUDGET_TOTAL),
 "budget_platform": {
   "Tokopedia":{"gmv_share":float(T_RAW_SHARE),"gmv_share_pct6":pct6(T_RAW_SHARE),"amount_idr":float(TOK_BUDGET)},
   "TikTok Shop":{"gmv_share":float(K_RAW_SHARE),"gmv_share_pct6":pct6(K_RAW_SHARE),"amount_idr":float(TIK_BUDGET)},
 },
 "budget_use_amounts_idr":{p:{BUDGET_USES[p][i][0]:float(BUDGET_ALLOC[p][i]) for i in range(len(BUDGET_USES[p]))} for p in PLATFORM_NAMES},
 "contribution_coverage":float(CONTRIBUTION_COVERAGE),"budget_gmv_ratio":float(BUDGET_GMV_RATIO),"budget_gmv_ratio_pct6":pct6(BUDGET_GMV_RATIO),
 "monthly":[{
   "month":r["month"].isoformat(),"phase":r["phase"],
   "tokopedia_units":int(r["units_tokopedia"]),"tiktok_units":int(r["units_tiktok"]),
   "tokopedia_gmv_idr":float(r["gmv_tokopedia"]),"tiktok_gmv_idr":float(r["gmv_tiktok"]),
   "tokopedia_budget_idr":float(r["budget_tokopedia"]),"tiktok_budget_idr":float(r["budget_tiktok"]),
   "budget_total_idr":float(r["budget_total"]),
   "demand_pct_tokopedia":float(r["demand_pct_tokopedia"]),"demand_pct_tiktok":float(r["demand_pct_tiktok"]),
   "budget_pct_tokopedia":float(r["budget_pct_tokopedia"]),"budget_pct_tiktok":float(r["budget_pct_tiktok"]),
 } for r in MONTHLY],
 "feb_demand_gap_t_minus_k":float(FEB_GAP),"mar_demand_gap_k_minus_t":float(MAR_GAP),
 "ramadan_window_budget_idr":float(RAMADAN_BUDGET),"post_eid_budget_idr":float(POST_EID_BUDGET),"post_eid_budget_share":float(POST_EID_SHARE),
 "lane_calc":{code:{"leadtime_days":LANE_CALC[code]["leadtime"],"latest_booking":LANE_CALC[code]["latest"].isoformat(),"planned_booking":LANE_CALC[code]["planned"].isoformat(),"buffer_days":LANE_CALC[code]["buffer"],"status":LANE_CALC[code]["status"],"active":LANE_CALC[code]["active"]} for code in LANES},
 "active_buffer_min_days":ACTIVE_BUFFER_MIN,"logistics_gate_result":LOGISTICS_GATE_RESULT,
 "gate_results":[{ "gate":g,"item":item,"current":float(current),"threshold":float(threshold),"result":result} for g,item,current,threshold,result in GATE_RESULTS],
 "overall_decision":OVERALL_DECISION,
}
CLOSURE_DIFFS={
 "sku_funnel":COUNT_CLOSURE_DIFF,
 "stage1_split":STAGE1_PASS+STAGE_FAIL["阶段一合规"]-CANDIDATE_TOTAL,
 "stage2_split":STAGE2_PASS+STAGE_FAIL["阶段一合规"]+STAGE_FAIL["阶段二物流"]-CANDIDATE_TOTAL,
 "final_split":FINAL_TOTAL+sum(STAGE_FAIL.values())-CANDIDATE_TOTAL,
 "budget_platform":BUDGET_PLATFORM_DIFF,
 "budget_use_tokopedia":BUDGET_USE_DIFFS["Tokopedia"],
 "budget_use_tiktok":BUDGET_USE_DIFFS["TikTok Shop"],
 "budget_combined":BUDGET_CLOSURE_TOTAL,
 "monthly_budget_tokopedia":MONTH_BUDGET_DIFFS["Tokopedia"],
 "monthly_budget_tiktok":MONTH_BUDGET_DIFFS["TikTok Shop"],
 "monthly_units_tokopedia":sum(r["units_tokopedia"] for r in MONTHLY)-UNITS_T,
 "monthly_units_tiktok":sum(r["units_tiktok"] for r in MONTHLY)-UNITS_K,
 "monthly_gmv_tokopedia":sum(r["gmv_tokopedia"] for r in MONTHLY)-GMV_T,
 "monthly_gmv_tiktok":sum(r["gmv_tiktok"] for r in MONTHLY)-GMV_K,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。"
roles="渠道拓展经理、海外运营经理、渠道战略专员、市场进入经理、商业分析专员、增长策略经理"
ability_options="SKU分阶段筛选 ||| 泰铢定价计算 ||| 预算分项分配 ||| 月度节奏排布 ||| Gate与风险方案输出 [5/5]"

prompt=f"""你是{ENTITY}渠道拓展经理。公司计划在印度尼西亚通过Tokopedia与TikTok Shop双平台首发母婴用品，预测周期为2025-12-01至2026-05-31，须输出《印尼双平台渠道进入方案.xlsx》，用于管理层决定是否有条件进入、如何分配IDR启动运营预算以及如何控制斋月与跨境物流风险。

现提供：附件01进入任务书与决策规则；附件02 SKU候选池与合规标签（24个候选SKU，含认证、标签、成分、带电、冷链、成本、重量尺寸、基准价和双平台需求预测）；附件03双平台费率预算与斋月参数；附件04跨境物流线路与约束；附件05平台活动日历与风险登记。

请完成：①对24个候选SKU执行三阶段筛选：阶段一合规、阶段二跨境物流、阶段三商业可行性，不得用总分替代硬门槛；②按CNY→IDR汇率、跨境运费、关税、VAT、平台变量费与固定费复算落地成本、双平台必需价、统一上架价、单件贡献和加权贡献率，统一价以100 IDR为粒度；③以入选SKU双平台6个月预测GMV占比分配IDR 396,000,000启动运营预算，并按平台用途拆项，预算不含采购货款；④根据斋月节奏错位排布2025-12至2026-05月度需求、GMV与预算：Tokopedia峰值前置到2026-02，TikTok Shop峰值后置到2026-03；⑤复算跨境线路最晚订舱日、计划订舱缓冲和液体/重量/尺寸/成本率约束；⑥输出Gate结论、总体进入决策、量化风险触发器和预案。

注意：本题是印尼Tokopedia+TikTok Shop双平台、IDR币种、斋月错位和跨境物流约束，不是泰国Shopee泰铢单平台，也不是沙特noon SAR或阿语本地化题。金额使用Decimal与ROUND_HALF_UP；百分比保留6位小数；SKU漏斗、预算平台/用途/月度、需求、GMV和物流计数必须闭合；所有结果须能由附件01~05独立复算。"""

golden=f"""《印尼双平台渠道进入方案》目标结论
（{ENTITY} · Tokopedia + TikTok Shop · 2025-12至2026-05）

一、总体进入决策
24个候选SKU完成三阶段筛选：阶段一合规通过19个、剔除5个（{STAGE1_ID_TEXT}）；阶段二物流通过15个、剔除4个（{STAGE2_ID_TEXT}）；阶段三商业最终入选12个、剔除3个（{STAGE3_ID_TEXT}）。入选SKU为{SELECTED_ID_TEXT}。Gate结果为5项通过、1项有条件通过；因活跃跨境线路最小入仓缓冲只有{ACTIVE_BUFFER_MIN}天，总体决策为“{OVERALL_DECISION}”，不是无条件进入。

二、IDR定价与SKU组合
入选组合6个月需求{UNITS_TOTAL:,}件，其中Tokopedia {UNITS_T:,}件、TikTok Shop {UNITS_K:,}件。双平台预测GMV为{idr2(GMV_TOTAL)}，Tokopedia为{idr2(GMV_T)}、TikTok Shop为{idr2(GMV_K)}。组合贡献金额{idr2(CONTRIB_TOTAL)}，组合贡献率{pct6(PORTFOLIO_MARGIN)}；最低入选单品加权贡献率{pct6(MIN_SELECTED_MARGIN)}，高于8%门槛。入选SKU最高价格/基准为{pct6(MAX_SELECTED_PRICE_RATIO)}，低于108%硬上限。SKU24价格/基准达到{pct6(SKU24['price_ratio'])}，超过108%上限，因此在阶段三剔除；SKU22/SKU23因双平台需求不足剔除。

三、双平台IDR预算分配
启动运营预算为{idr0(BUDGET_TOTAL)}，不含采购货款。按入选SKU预测GMV占比分配，Tokopedia占{pct6(T_RAW_SHARE)}、预算{idr0(TOK_BUDGET)}；TikTok Shop占{pct6(K_RAW_SHARE)}、预算{idr0(TIK_BUDGET)}；两平台合计闭合差0。Tokopedia用途中搜索与站内广告{idr0(BUDGET_ALLOC['Tokopedia'][0])}、平台活动与券补{idr0(BUDGET_ALLOC['Tokopedia'][1])}；TikTok Shop用途中达人联盟与短视频{idr0(BUDGET_ALLOC['TikTok Shop'][0])}、直播间运营{idr0(BUDGET_ALLOC['TikTok Shop'][1])}、效果广告{idr0(BUDGET_ALLOC['TikTok Shop'][2])}。组合贡献覆盖倍数{float(CONTRIBUTION_COVERAGE):.6f}，高于1.05护栏；预算/GMV为{pct6(BUDGET_GMV_RATIO)}。

四、斋月节奏错位
Tokopedia需求峰值为2026-02，需求占比30.000000%、预测{FEB['units_tokopedia']:,}件、GMV {idr0(FEB['gmv_tokopedia'])}、预算{idr0(FEB['budget_tokopedia'])}；TikTok Shop需求峰值为2026-03，需求占比34.000000%、预测{MAR['units_tiktok']:,}件、GMV {idr0(MAR['gmv_tiktok'])}、预算{idr0(MAR['budget_tiktok'])}。2月需求份额差T-K为{pct6(FEB_GAP)}，3月需求份额差K-T为{pct6(MAR_GAP)}；预算峰值错位违例数为0。2026-02至2026-03斋月窗口双平台预算合计{idr0(RAMADAN_BUDGET)}；2026-04至2026-05开斋节后预算{idr0(POST_EID_BUDGET)}，占{pct6(POST_EID_SHARE)}。

五、跨境物流约束
入选组合物流金额{idr2(LOGISTICS_TOTAL)}，组合物流成本率{pct6(PORTFOLIO_LOGISTIC_RATIO)}，低于20%组合上限；入选最高单品物流成本率为SKU02的{pct6(MAX_SELECTED_FREIGHT_RATIO)}，低于30%单SKU上限但需周度监控。斋月入仓目标日为2026-02-09；标准线路缓冲6天、纺织线路缓冲6天、液体敏感货专线缓冲{ACTIVE_BUFFER_MIN}天。液体线路是唯一的紧张项，须提前订舱或拆分20%急单空运。

六、执行要求
交付物必须保留24个SKU逐项成本、运费、关税、VAT、双平台必需价、统一价、贡献率、三阶段结论和阻断原因；预算表必须闭合平台、用途、月度三条桥；月度表必须体现Tokopedia前置峰值与TikTok Shop后置峰值；物流表必须用日期差复算最晚订舱日和缓冲天数；Gate表必须输出“{OVERALL_DECISION}”及6条量化风险预案。所有计数、金额和百分比勾稽差为0。"""

steps=[
 "锁定口径：确认印尼双平台、IDR预算、预测周期、斋月节点、跨境入仓目标日和启动运营预算口径，区分泰国Shopee泰铢单平台与沙特noon SAR题。",
 "筛选SKU：按附件02逐项执行阶段一合规、阶段二物流、阶段三商业硬门槛，保留每个剔除SKU的阶段与阻断原因，并闭合24个候选计数。",
 "复算IDR单位经济：按汇率、线路运费、关税、VAT、平台变量费和固定费计算落地成本、必需价、统一上架价、单件贡献、加权贡献率与价格上限。",
 "分配双平台预算：用入选SKU的Tokopedia/TikTok Shop预测GMV占比分配总预算，再按平台用途比例拆项，末行用残差法保证金额闭合。",
 "排布斋月节奏：按月复算双平台需求件数、GMV和预算，校验Tokopedia 2026-02峰值与TikTok Shop 2026-03峰值的错位关系。",
 "核验物流与Gate：倒排最晚订舱日和缓冲天数，检查重量、尺寸、冷链、物流成本率、组合贡献率、预算闭合与计数闭合，输出进入决策和量化风险预案。",
]

rubrics=[
 ["SKU三阶段筛选完整且漏斗闭合","24个候选SKU必须逐项经历阶段一合规、阶段二物流、阶段三商业判定；通过数为19/15/12；剔除数为5/4/3；最终入选12个且漏斗闭合差为0","渠道进入首先是硬门槛组合，不能用综合评分掩盖合规、物流或商业单项失败","附件01决策门槛、附件02候选池、交付物SKU分阶段筛选","候选24；阶段一通过19；阶段二通过15；最终12；剔除5+4+3=12，容差±0","允许调整列顺序，但必须保留每个SKU的阶段结论、剔除阶段和阻断原因","只列入选12个、不解释12个剔除SKU，或把三阶段合并为一个总分——筛选失败"],
 ["阶段一合规证据判定正确","阶段一剔除SKU13/SKU14/SKU15/SKU16/SKU17，原因分别落在认证未就绪、成分受限或带电/电器首批禁入；不得把合规剔除误判为物流或商业失败","印尼跨境母婴首发对文件、标签、成分和电器属性敏感，硬合规必须先于利润测算","附件02合规标签、交付物SKU分阶段筛选/口径与源数据","阶段一通过19、剔除5；剔除ID为SKU13、SKU14、SKU15、SKU16、SKU17，容差±0","允许把多个合规原因并列展示，但主阻断阶段必须仍为阶段一","因SKU13需求高而破格入选，或把带电SKU15~17当作可售品——合规判定失败"],
 ["阶段二跨境物流约束判定正确","阶段二剔除SKU18/SKU19/SKU20/SKU21；重量≤2.5kg、最长边≤60cm、运费/售价≤30%、无冷链必须同时成立","跨境线路约束决定斋月前能否稳定履约，尤其液体和大件不能只按毛利率判断","附件04线路参数、交付物跨境物流约束/SKU分阶段筛选","阶段二通过15、剔除4；SKU18/SKU19物流成本率超限，SKU20/SKU21受尺寸或重量约束，容差±0","允许按主阻断原因排序，但四项物流硬条件均须可追溯","只看重量不看物流成本率，或让折叠浴盆/游戏围栏进入首发——物流判定失败"],
 ["IDR落地成本与统一定价复算正确","每个SKU须复算商品成本、线路运费、关税、VAT、落地成本、双平台必需价、100 IDR粒度统一价、价格上限和贡献率；入选组合贡献率为"+pct6(PORTFOLIO_MARGIN),"IDR定价是双平台预算与商业筛选的共同基础，任一成本层缺失都会扭曲进入决策","附件01/02/03/04、交付物SKU分阶段筛选/IDR定价测算","总GMV "+idr2(GMV_TOTAL)+"；贡献金额"+idr2(CONTRIB_TOTAL)+"；最低入选单品贡献率"+pct6(MIN_SELECTED_MARGIN)+"；金额容差±0.01 IDR","允许采用等价税费顺序展示，但必须保留汇率2250、VAT 11%、平台变量费和固定费","直接用基准价倒推利润、漏算VAT或平台固定费、统一价未按100 IDR粒度——定价失败"],
 ["双平台预算分配与用途拆项正确","按入选SKU预测GMV占比分配预算：Tokopedia "+pct6(T_RAW_SHARE)+"/"+idr0(TOK_BUDGET)+"，TikTok Shop "+pct6(K_RAW_SHARE)+"/"+idr0(TIK_BUDGET)+"；用途金额必须各自闭合","本题核心差异是双平台预算分配，不是泰国Shopee单平台；预算必须同时体现平台角色和金额勾稽","附件03费率预算参数、交付物双平台预算分配","总预算"+idr0(BUDGET_TOTAL)+"；平台闭合差0；Tokopedia搜索广告"+idr0(BUDGET_ALLOC['Tokopedia'][0])+"；TikTok达人短视频"+idr0(BUDGET_ALLOC['TikTok Shop'][0])+"，容差±1 IDR","允许在平台内微调用途比例，但总预算、平台权重和闭合关系不得改变","只给一个总预算、不区分Tokopedia与TikTok Shop，或用途金额之和不等于平台预算——预算失败"],
 ["斋月节奏错位排布正确","月度表须体现Tokopedia在2026-02达到30.000000%需求峰值、TikTok Shop在2026-03达到34.000000%需求峰值；预算峰值同步错位且违例数为0","斋月错位是双平台进入的关键排程风险，错误平移预算会造成一边缺货一边烧钱","附件03/05、交付物斋月月度节奏","2月需求份额差T-K="+pct6(FEB_GAP)+"；3月需求份额差K-T="+pct6(MAR_GAP)+"；斋月窗口预算"+idr0(RAMADAN_BUDGET)+"，容差±1 IDR/±0.000001个百分点","允许增加周粒度，但不得消除2月/3月的平台峰值错位","把双平台按同一月度曲线分配、漏掉开斋节后复盘，或预算峰值与需求峰值相反——节奏失败"],
 ["跨境入仓倒排与日期复算正确","以2026-02-09入仓目标倒排最晚订舱日；标准/纺织/液体线路缓冲为6/6/"+str(ACTIVE_BUFFER_MIN)+"天；液体线路状态为紧张并触发有条件通过","跨境时效必须用日期差实算，斋月前库存晚到会使月度节奏和预算失效","附件04线路参数、交付物跨境物流约束","入仓目标2026-02-09；液体专线时效31天、最晚订舱2026-01-09、计划2026-01-05、缓冲4天；日期容差±0天","允许给出提前订舱或空运拆分等不同预案，但日期计算不得改变","用手工文字估计时效、不把日期转Excel serial、缓冲天数算错或漏掉液体线路——物流倒排失败"],
 ["Gate与风险方案具备量化触发器","必须输出6个Gate：SKU漏斗、组合贡献率、物流成本率、斋月错位、预算闭合、入仓缓冲；总体决策为‘有条件进入’，且风险预案包含量化阈值和主责岗位","Gate把计算结果转化为可执行治理，不能只在结论中写‘建议进入’","附件05风险登记、交付物Gate与风险方案","Gate结果为5项通过+1项有条件通过；组合贡献率"+pct6(PORTFOLIO_MARGIN)+"；物流成本率"+pct6(PORTFOLIO_LOGISTIC_RATIO)+"；最小缓冲4天","允许增加Gate，但不得删除六项核心Gate或改变‘不通过/有条件通过/通过’优先级","全部写通过、忽略液体线路4天缓冲，或风险没有数值触发器——Gate失败"],
 ["统计闭合、舍入与精度正确","SKU漏斗、预算平台/用途/月度、需求件数、GMV、物流金额和计数必须闭合；金额使用Decimal+ROUND_HALF_UP，百分比保留6位小数","渠道进入方案需要审计级复算，微小舍入差会在IDR大额预算中放大","交付物双平台预算分配/斋月月度节奏/跨境物流约束、stats.json","预算闭合差0；月度T/K预算分别等于"+idr0(TOK_BUDGET)+"/"+idr0(TIK_BUDGET)+"；百分比格式0.000000%；货币容差±1 IDR","允许因整数IDR末行残差产生单月非整比例，但总额必须闭合","用银行家舍入、百分比只保留2位、月度合计不等于平台预算、计数差非零——统计失败"],
 ["双平台进入洞察与执行建议（加分项）","提出至少1条基于实算结果的进入洞察，例如液体专线缓冲4天需提前订舱、SKU02物流成本率"+pct6(SKU02['freight_ratio'])+"接近30%上限、SKU10贡献率"+pct6(SKU10['blended_margin'])+"为入选最低、或4-5月预算"+idr0(POST_EID_BUDGET)+"需按贡献覆盖解锁","加分项考察把计算底稿转化为渠道治理和风险控制动作的能力","交付物进入方案总览、Gate与风险方案、跨境物流约束","建议必须引用SKU、平台、金额、比例、日期或缓冲天数，不得为空泛表述","允许其他等价洞察，如设置斋月库存红线或按平台ROI分闸释放预算","只复述‘印尼市场有机会’、无数值依据，或建议绕过合规/物流Gate直接进入——不构成加分"],
]

spec={
 "tid":TID,"s2":S2,"s3":S3,"industry":INDUSTRY,"meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"9年跨境电商渠道战略、东南亚市场进入与母婴品类运营经验，主导过印尼双平台首发、IDR定价、斋月 campaign 排期、跨境物流倒排和渠道Gate评审；熟悉Tokopedia货架电商、TikTok Shop内容电商、SKU硬门槛筛选、预算分项分配、Decimal级金额勾稽与量化风险预案设计。",
 "prompt":prompt,
 "attach_list":"附件01_进入任务书与决策规则.xlsx；附件02_SKU候选池与合规标签.xlsx；附件03_双平台费率预算与斋月参数.xlsx；附件04_跨境物流线路与约束.xlsx；附件05_平台活动日历与风险登记.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为印尼双平台进入不是单一费率或单表利润计算。附件01固化任务、硬门槛、预算口径和Gate优先级；附件02提供24个候选SKU的合规、成本、重量尺寸、基准价和双平台需求输入；附件03提供平台费率、预算用途比例、斋月错位月度参数；附件04提供跨境线路费率、时效、重量尺寸和包装申报约束；附件05提供双平台活动日历、风险登记和Gate责任矩阵。缺任一附件，SKU筛选、IDR定价、双平台预算、斋月排期或物流Gate均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"印尼双平台渠道进入方案.xlsx（deliverables/，8个工作表：进入方案总览/SKU分阶段筛选/IDR定价测算/双平台预算分配/斋月月度节奏/跨境物流约束/Gate与风险方案/口径与源数据，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出关键输入、漏斗、预算、GMV、贡献、物流和总体Gate；SKU筛选表保留24个候选的成本税费、双平台必需价、统一价、贡献率、三阶段结论与阻断原因；定价表汇总入选组合单位经济；预算表闭合平台与用途拆项；月度表复算斋月错位下的需求、GMV和预算；物流表倒排入仓日期并逐项检查约束；Gate表输出决策与量化风险预案；口径表保存参数和源数据快照。该底稿是管理层进入审批、预算释放、斋月排期和物流预案的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"渠道拓展经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text=ability_options.replace("|||","\\|\\|\\|")
task_md=f'''---
title: 制定渠道进入方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定渠道进入方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby计划进入印度尼西亚市场，采用Tokopedia+TikTok Shop双平台。预测周期为2025-12-01至2026-05-31，覆盖2026年斋月与开斋节。任务链路为24个SKU三阶段筛选→IDR统一定价→双平台预算分配→斋月错位月度排布→跨境物流倒排→Gate与量化风险方案。

## 与同波其他题区隔

- 本题是**印尼Tokopedia+TikTok Shop双平台、IDR币种**。
- T1是泰国Shopee泰铢单平台，本题不是单平台定价题。
- T3是沙特noon、SAR币种、阿语本地化与高温合规，本题不是阿语本地化题。
- 本题核心差异为双平台预算分配、斋月2月/3月节奏错位、印尼跨境物流重量/尺寸/液体/入仓缓冲约束。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU漏斗：候选{CANDIDATE_TOTAL}个；阶段一通过{STAGE1_PASS}、阶段二通过{STAGE2_PASS}、最终入选{FINAL_TOTAL}；剔除{sum(STAGE_FAIL.values())}个，闭合差0。
- 入选SKU：{SELECTED_ID_TEXT}。
- 需求与GMV：{UNITS_TOTAL:,}件；GMV {idr2(GMV_TOTAL)}，Tokopedia {idr2(GMV_T)}、TikTok Shop {idr2(GMV_K)}。
- 预算：总额{idr0(BUDGET_TOTAL)}；Tokopedia {idr0(TOK_BUDGET)}（{pct6(T_RAW_SHARE)}）、TikTok Shop {idr0(TIK_BUDGET)}（{pct6(K_RAW_SHARE)}），闭合差0。
- 节奏：Tokopedia峰值2026-02，TikTok Shop峰值2026-03；2月需求差{pct6(FEB_GAP)}、3月需求差{pct6(MAR_GAP)}。
- 物流与Gate：组合物流成本率{pct6(PORTFOLIO_LOGISTIC_RATIO)}；活跃线路最小缓冲{ACTIVE_BUFFER_MIN}天；总体决策{OVERALL_DECISION}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_进入任务书与决策规则.xlsx、附件02_SKU候选池与合规标签.xlsx、附件03_双平台费率预算与斋月参数.xlsx、附件04_跨境物流线路与约束.xlsx、附件05_平台活动日历与风险登记.xlsx
- `deliverables/`（1）：印尼双平台渠道进入方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 制定渠道进入方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定渠道进入方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 印尼Tokopedia+TikTok Shop双平台进入：IDR预算分配、斋月节奏错位、跨境物流约束 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：SKU分阶段筛选、泰铢定价计算、预算分项分配、月度节奏排布、Gate与风险方案输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 市场与渠道：印度尼西亚；Tokopedia货架电商与TikTok Shop内容电商双平台。
- 币种与预算：IDR；启动运营预算{idr0(BUDGET_TOTAL)}，不含采购货款。
- 时间：2025-12-01至2026-05-31；斋月2026-02-18至2026-03-19，开斋节2026-03-20。
- SKU：24个候选，三阶段硬门槛为合规→跨境物流→商业可行性。
- 定价：CNY成本经汇率2250、线路运费、关税、VAT、平台费率转为IDR落地成本与统一价。
- 物流：斋月入仓目标2026-02-09；重量、最长边、液体、冷链、物流成本率和订舱缓冲均为约束。

## 与同波题目的实质区隔

本题不是T1泰国Shopee泰铢单平台题：本题必须同时分配Tokopedia与TikTok Shop预算，并处理双平台需求峰值错位。本题也不是T3沙特noon、SAR币种、阿语本地化SKU精简与高温合规题：本题使用IDR，核心证据是印尼斋月日历、双平台费率、跨境液体/重量/尺寸约束与入仓倒排。三题虽同属“制定渠道进入方案”，但市场、币种、平台数量、节奏风险和物流约束均不同。

## 关键数字（stats.json实算）

- SKU漏斗：24→19→15→12；阶段剔除为合规{STAGE_FAIL["阶段一合规"]}、物流{STAGE_FAIL["阶段二物流"]}、商业{STAGE_FAIL["阶段三商业"]}；闭合差{CLOSURE_DIFFS["final_split"]}。
- 判例：入选={SELECTED_ID_TEXT}；合规剔除={STAGE1_ID_TEXT}；物流剔除={STAGE2_ID_TEXT}；商业剔除={STAGE3_ID_TEXT}。
- 需求：{UNITS_TOTAL:,}件=Tokopedia {UNITS_T:,}+TikTok Shop {UNITS_K:,}；GMV {idr2(GMV_TOTAL)}={idr2(GMV_T)}+{idr2(GMV_K)}。
- 单位经济：贡献金额{idr2(CONTRIB_TOTAL)}；组合贡献率{pct6(PORTFOLIO_MARGIN)}；最低入选单品贡献率{pct6(MIN_SELECTED_MARGIN)}。
- 预算：Tokopedia {idr0(TOK_BUDGET)}（{pct6(T_RAW_SHARE)}）、TikTok Shop {idr0(TIK_BUDGET)}（{pct6(K_RAW_SHARE)}）；贡献覆盖倍数{float(CONTRIBUTION_COVERAGE):.6f}。
- 节奏：Tokopedia 2月预算{idr0(FEB["budget_tokopedia"])}、TikTok Shop 3月预算{idr0(MAR["budget_tiktok"])}；斋月窗口预算{idr0(RAMADAN_BUDGET)}。
- 物流：组合物流成本率{pct6(PORTFOLIO_LOGISTIC_RATIO)}；最高单品物流成本率{pct6(MAX_SELECTED_FREIGHT_RATIO)}；液体线路缓冲{ACTIVE_BUFFER_MIN}天。
- Gate：5项通过、1项有条件通过；总体决策{OVERALL_DECISION}。
- 公式：{formula_count}个；OOXML缓存{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_进入任务书与决策规则.xlsx、附件02_SKU候选池与合规标签.xlsx、附件03_双平台费率预算与斋月参数.xlsx、附件04_跨境物流线路与约束.xlsx、附件05_平台活动日历与风险登记.xlsx
- deliverables/：印尼双平台渠道进入方案.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"horizon_start":HORIZON_START.isoformat(),"horizon_end":HORIZON_END.isoformat(),
 "ramadan_start":RAMADAN_START.isoformat(),"ramadan_end":RAMADAN_END.isoformat(),"eid_date":EID_DATE.isoformat(),"inbound_target":INBOUND_TARGET.isoformat(),
 "budget_scope":"启动运营预算，不含采购货款","currency":"IDR","exchange_rate_idr_per_cny":float(FX),"vat_rate":float(VAT_RATE),
 "sku_summary":{s["id"]:dict(name=s["name"],category=s["category"],lane=s["lane"],landed_cost_idr=float(s["landed"]),uniform_price_idr=float(s["price"]),benchmark_idr=float(s["benchmark"]),price_ratio=float(s["price_ratio"]),freight_ratio=float(s["freight_ratio"]),blended_margin=float(s["blended_margin"]),units_tokopedia=s["units_tokopedia"],units_tiktok=s["units_tiktok"],final=s["final"],failure_stage=s["failure_stage"],failure_reason=s["failure_reason"]) for s in SKUS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp; budget allocation integer IDR with residual balancing","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
post_stats_hits=scan_forbidden()
assert not post_stats_hits,post_stats_hits
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"semantic_error":formula_semantics_max_error,"selected":FINAL_TOTAL,"decision":OVERALL_DECISION,"tokopedia_budget":float(TOK_BUDGET),"tiktok_budget":float(TIK_BUDGET),"gmv_total":float(GMV_TOTAL),"stats":"tmp/stats.json"},ensure_ascii=False))
