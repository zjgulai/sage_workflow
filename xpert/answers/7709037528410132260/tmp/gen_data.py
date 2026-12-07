#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037528410132260 棉朵BloomBaby 2026H1供应能力汇总计划（12 SKU×6月 S&OP）。"""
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

TID = "7709037528410132260"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_DATE = date(2026, 1, 5)                # 计划编制基准日：H1 规划窗口开启前
H1_MONTHS = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]
CNY_MONTHS = ["2026-01", "2026-02"]         # 春节停工影响评估窗口
# 春节停工窗口 2026-01-28 ~ 2026-02-12（含首尾共16天），仅折减自有产线产能
STOP_WINDOW = ("2026-01-28", "2026-02-12")
# 覆盖率分档界（覆盖率=月度供应能力上限/当月需求预测）
TIER_FULL, TIER_OK, TIER_TIGHT = 1.20, 1.00, 0.90
# SKU判定：严重缺口月数≥2 或 H1覆盖率<0.90 → 供给缺口；H1<1.00 或 严重缺口月数=1 → 供给偏紧；<1.20 → 供给可控；否则供给充足
SKU_GAP_MONTHS = 2
# 新品铺货核查：首发铺货量 ≤ 首月供应能力上限 → 通过
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

# ---------- 月度参数（春节停工折减只作用于自有产线） ----------
# (月份, 月份序号, 月天数, 停工天数, 自有有效系数=(月天数-停工天数)/月天数)
MONTH_PARAMS = [
    ("2026-01", 1, 31, 4, 27 / 31),
    ("2026-02", 2, 28, 12, 16 / 28),
    ("2026-03", 3, 31, 0, 1.0),
    ("2026-04", 4, 30, 0, 1.0),
    ("2026-05", 5, 31, 0, 1.0),
    ("2026-06", 6, 30, 0, 1.0),
]
MP = {m: dict(seq=seq, days=days, stop=stop, factor=factor)
      for m, seq, days, stop, factor in MONTH_PARAMS}

def self_eff_cap(cap, month):
    """自有产能有效上限=ROUND(月产能×(月天数-停工天数)/月天数,0)，与Excel ROUND一致。"""
    return int(xl_round(float(cap) * MP[month]["factor"], 0))

# ---------- SKU主数据 ----------
# code, name, 品类, 阶段, 上市日期, launch_idx(在H1_MONTHS中的序号, 老品=None), base月均需求,
# caps=(自有,外协,采购)月上限件数, 单位成本元/件
SKUS = [
    ("SK-01", "婴儿纸尿裤S码", "纸尿裤", "老品", "2024-06-01", None, 50000, (29000, 14000, 9000), "18.50"),
    ("SK-02", "婴儿纸尿裤M码", "纸尿裤", "老品", "2024-06-01", None, 62000, (38000, 18000, 10000), "19.80"),
    ("SK-03", "婴儿湿巾80抽", "湿巾", "老品", "2024-09-01", None, 38000, (23500, 11000, 7000), "12.60"),
    ("SK-04", "婴儿护臀膏", "护肤", "老品", "2024-11-01", None, 22000, (13000, 7500, 4500), "15.20"),
    ("SK-05", "婴儿润肤霜", "护肤", "老品", "2025-01-15", None, 18000, (9600, 5500, 3500), "22.40"),
    ("SK-06", "婴儿辅食米粉", "辅食", "老品", "2025-03-01", None, 26000, (18000, 10000, 6500), "28.90"),
    ("SK-07", "PPSU奶瓶180ml", "喂养", "老品", "2025-05-01", None, 16000, (11500, 6500, 4500), "45.60"),
    ("SK-08", "吸奶器配件套装", "喂养", "老品", "2025-08-01", None, 14000, (8500, 5500, 3500), "38.70"),
    ("SK-09", "婴儿纸尿裤L码", "纸尿裤", "新品", "2026-03-01", 2, 30000, (18000, 14000, 8000), "21.30"),
    ("SK-10", "有机婴儿湿巾", "湿巾", "新品", "2026-04-01", 3, 20000, (12000, 9000, 6000), "16.80"),
    ("SK-11", "婴儿洗发沐浴二合一", "洗护", "新品", "2026-04-15", 3, 15000, (10000, 8000, 5000), "24.50"),
    ("SK-12", "定制款安抚巾", "寝居", "新品", "2026-05-01", 4, 18000, (9000, 7000, 4000), "9.90"),
]
# 老品月度需求=ROUND(base×季节系数,0)；季节系数按H1_MONTHS顺序
OLD_FACTORS = ["0.94", "0.90", "1.00", "1.06", "1.03", "1.10"]
# 新品月度需求预测（上市当月起逐月，上市前月份不在售不排产）
NEW_DEMAND = {
    "SK-09": [30000, 38000, 42000, 46000],   # 2026-03~06
    "SK-10": [20000, 26000, 29500],          # 2026-04~06
    "SK-11": [15000, 26000, 29500],          # 2026-04~06（4-15上市，按整月口径）
    "SK-12": [22500, 24000],                 # 2026-05~06
}
NEW_LAUNCH_MONTH = {"SK-09": "2026-03", "SK-10": "2026-04", "SK-11": "2026-04", "SK-12": "2026-05"}
# 新品首发铺货量（件）——核查对象：铺货量 vs 首月供应能力上限
LAUNCH_SHIP = {"SK-09": 30000, "SK-10": 22000, "SK-11": 25000, "SK-12": 22000}

# ---------- 供需核算 ----------
CELLS = []          # SKU×在售月 供需核算行（60行）
for sku in SKUS:
    code, name, cat, stage, launch_s, lidx, base, caps, price = sku
    s_cap, o_cap, p_cap = caps
    for mi, m in enumerate(H1_MONTHS):
        if lidx is not None:
            if mi < lidx:
                continue                       # 上市前月份不在售、不参与供需核算
            demand = NEW_DEMAND[code][mi - lidx]
        else:
            demand = int(xl_round(D(base) * D(OLD_FACTORS[mi]), 0))
        seff = self_eff_cap(s_cap, m)
        supply = seff + o_cap + p_cap
        cov = supply / demand
        tier = ("供给充足" if cov >= TIER_FULL else "供给可控" if cov >= TIER_OK
                else "供给偏紧" if cov >= TIER_TIGHT else "供给缺口")
        gap = max(demand - supply, 0)
        gap_amt = money(D(gap) * D(price))
        CELLS.append(dict(sku=code, name=name, cat=cat, stage=stage, month=m,
                          seq=MP[m]["seq"], demand=demand, self_cap=s_cap,
                          self_eff=seff, out_cap=o_cap, proc_cap=p_cap,
                          supply=supply, cov=cov, tier=tier, gap=gap,
                          gap_amt=gap_amt, price=D(price), launch=launch_s))

# ---------- SKU级聚合与判定 ----------
SKUS_OUT = []
for sku in SKUS:
    code, name, cat, stage, launch_s, lidx, base, caps, price = sku
    s_cap, o_cap, p_cap = caps
    cs = [c for c in CELLS if c["sku"] == code]
    td = sum(c["demand"] for c in cs)
    ts = sum(c["supply"] for c in cs)
    h1_cov = ts / td
    gap_months = sum(1 for c in cs if c["cov"] < TIER_TIGHT)
    min_cov = min(c["cov"] for c in cs)
    min_cov_cell = min(cs, key=lambda c: c["cov"])
    gap_qty = sum(c["gap"] for c in cs)
    gap_amt = money(sum((c["gap_amt"] for c in cs), D("0.00")))
    # SKU判定（优先级：缺口 > 偏紧 > 可控 > 充足）
    if gap_months >= SKU_GAP_MONTHS or h1_cov < TIER_TIGHT:
        verdict = "供给缺口"
    elif h1_cov < TIER_OK or gap_months == 1:
        verdict = "供给偏紧"
    elif h1_cov < TIER_FULL:
        verdict = "供给可控"
    else:
        verdict = "供给充足"
    SKUS_OUT.append(dict(sku=code, name=name, cat=cat, stage=stage,
                         launch=dt(launch_s), launch_idx=lidx, caps=caps,
                         price=D(price), cells=cs, months_on_sale=len(cs),
                         demand_total=td, supply_total=ts, h1_cov=h1_cov,
                         gap_months=gap_months, min_cov=min_cov,
                         min_cov_month=min_cov_cell["month"],
                         gap_qty=gap_qty, gap_amt=gap_amt, verdict=verdict))

# ---------- 春节停工影响评估（老品8个×1-2月=16个SKU-月评估单元） ----------
CNY_MONTH_VERDICTS = ["停工致缺口", "缺口延续", "转为偏紧", "影响可控"]
def cny_month_verdict(post, pre):
    if post < TIER_TIGHT:
        return "停工致缺口" if pre >= TIER_TIGHT else "缺口延续"
    if post < TIER_OK and pre >= TIER_OK:
        return "转为偏紧"
    return "影响可控"
CNY_SKU_VERDICT_ORDER = ["停工致缺口", "缺口延续", "转为偏紧", "影响可控"]
def cny_sku_verdict(month_vs):
    for v in CNY_SKU_VERDICT_ORDER:
        if v in month_vs:
            return v
    return "影响可控"

CNY_EVAL = []   # 8行：每个老品SKU一行，内含1-2月两组评估
for s in SKUS_OUT:
    if s["stage"] != "老品":
        continue
    s_cap, o_cap, p_cap = s["caps"]
    months_ev = []
    for m in CNY_MONTHS:
        cell = [c for c in s["cells"] if c["month"] == m][0]
        mp = MP[m]
        seff = self_eff_cap(s_cap, m)
        supply = seff + o_cap + p_cap
        post = supply / cell["demand"]
        pre = (s_cap + o_cap + p_cap) / cell["demand"]
        months_ev.append(dict(month=m, demand=cell["demand"], stop=mp["stop"],
                              days=mp["days"], factor=mp["factor"], self_eff=seff,
                              supply=supply, cov_post=post, cov_pre=pre,
                              loss=s_cap - seff, verdict=cny_month_verdict(post, pre)))
    CNY_EVAL.append(dict(sku=s["sku"], name=s["name"], self_cap=s_cap,
                         out_cap=o_cap, proc_cap=p_cap, months=months_ev,
                         loss_total=sum(e["loss"] for e in months_ev),
                         verdict=cny_sku_verdict([e["verdict"] for e in months_ev])))

# ---------- 新品铺货上限核查 ----------
LAUNCH_CHECK = []
for s in SKUS_OUT:
    if s["stage"] != "新品":
        continue
    code = s["sku"]
    lm = NEW_LAUNCH_MONTH[code]
    ship = LAUNCH_SHIP[code]
    s_cap, o_cap, p_cap = s["caps"]
    seff = self_eff_cap(s_cap, lm)
    cap = seff + o_cap + p_cap
    dem = [c for c in s["cells"] if c["month"] == lm][0]["demand"]
    ok = ship <= cap
    LAUNCH_CHECK.append(dict(sku=code, name=s["name"], launch_month=lm,
                             launch=NEW_LAUNCH_MONTH[code], ship=ship,
                             demand=dem, self_eff=seff, out_cap=o_cap,
                             proc_cap=p_cap, cap=cap,
                             ratio=ship / cap, result="通过" if ok else "超限",
                             over=max(ship - cap, 0),
                             over_rate=max(ship / cap - 1, 0)))

# ---------- 汇总与断言 ----------
CNT_TIER = Counter(c["tier"] for c in CELLS)
CNT_VERDICT = Counter(s["verdict"] for s in SKUS_OUT)
CNT_CNY_SKU = Counter(e["verdict"] for e in CNY_EVAL)
CNT_CNY_MONTH = Counter(e["verdict"] for e in CNY_EVAL for e in e["months"])
CNT_LAUNCH = Counter(e["result"] for e in LAUNCH_CHECK)
assert len(SKUS) == 12 and len(SKUS_OUT) == 12
assert len([s for s in SKUS_OUT if s["stage"] == "老品"]) == 8
assert len([s for s in SKUS_OUT if s["stage"] == "新品"]) == 4
assert len(CELLS) == 60 == sum(s["months_on_sale"] for s in SKUS_OUT)
assert dict(CNT_TIER) == {"供给充足": 17, "供给可控": 25, "供给偏紧": 10, "供给缺口": 8}
assert dict(CNT_VERDICT) == {"供给充足": 2, "供给可控": 4, "供给偏紧": 4, "供给缺口": 2}
assert [CNT_CNY_SKU[k] for k in CNY_SKU_VERDICT_ORDER] == [3, 0, 2, 3]
assert CNT_CNY_MONTH["停工致缺口"] == 3 and CNT_CNY_MONTH["转为偏紧"] == 2
assert CNT_CNY_MONTH["缺口延续"] == 0 and CNT_CNY_MONTH["影响可控"] == 11
assert dict(CNT_LAUNCH) == {"通过": 2, "超限": 2}
assert len(CNY_EVAL) == 8 and len(LAUNCH_CHECK) == 4
# 边界安全断言：判定量距阈值足够远，避免浮点歧义
for c in CELLS:
    for b in (TIER_FULL, TIER_OK, TIER_TIGHT):
        assert abs(c["cov"] - b) > 0.002, (c["sku"], c["month"], c["cov"], b)
for s in SKUS_OUT:
    for b in (TIER_FULL, TIER_OK, TIER_TIGHT):
        assert abs(s["h1_cov"] - b) > 0.002, (s["sku"], s["h1_cov"], b)
for e in CNY_EVAL:
    for m in e["months"]:
        for v in (m["cov_post"], m["cov_pre"]):
            for b in (TIER_OK, TIER_TIGHT):
                assert abs(v - b) > 0.002, (e["sku"], m["month"], v, b)
for e in LAUNCH_CHECK:
    assert abs(e["ratio"] - 1.0) > 0.005, (e["sku"], e["ratio"])
# 数量勾稽：H1需求/供给合计、缺口量/金额、停工损失产能全部由分项加总
GRAND_DEMAND = sum(c["demand"] for c in CELLS)
GRAND_SUPPLY = sum(c["supply"] for c in CELLS)
GRAND_GAP_QTY = sum(c["gap"] for c in CELLS)
GRAND_GAP_AMT = money(sum((c["gap_amt"] for c in CELLS), D("0.00")))
CNY_LOSS_TOTAL = sum(e["loss_total"] for e in CNY_EVAL)
assert GRAND_GAP_AMT == money(sum((s["gap_amt"] for s in SKUS_OUT), D("0.00")))
assert CNY_LOSS_TOTAL == sum(m["loss"] for e in CNY_EVAL for m in e["months"])
assert sum(s["gap_qty"] for s in SKUS_OUT) == GRAND_GAP_QTY

# ---------- 逐SKU计划建议（实算数值嵌入） ----------
def cell_of(code, month):
    return next(c for c in CELLS if c["sku"] == code and c["month"] == month)
def pct2(x): return f"{float(x)*100:.2f}%"
SUG, SUG_OWNER, SUG_DEADLINE = {}, {}, {}
for s in SKUS_OUT:
    code = s["sku"]
    worst = s["min_cov_month"]
    if code == "SK-01":
        g = cell_of(code, "2026-02")["gap"]
        SUG[code] = (f"春节停工致2026-02覆盖率{pct2(cell_of(code,'2026-02')['cov'])}跌破90%缺口线"
                     f"（缺口{g:,}件），建议停工前完成外协预排产并储备补库，保障年后S码纸尿裤供应。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "供应链计划专员", "2026-01-20前（停工前完成外协排产）"
    elif code == "SK-02":
        g = cell_of(code, "2026-02")["gap"]
        SUG[code] = (f"2月停工致缺口{g:,}件且H1覆盖{pct2(s['h1_cov'])}贴线，"
                     f"建议锁定M码外协产能并评估产能扩容，避免旺季断供。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "供应链计划专员", "2026-01-20前（停工前完成外协排产）"
    elif code == "SK-03":
        SUG[code] = (f"2月覆盖率{pct2(cell_of(code,'2026-02')['cov'])}转为偏紧，"
                     f"春节期间锁定外协湿巾产能，节后复核促销排产节奏。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "采购计划专员", "2026-02-15前"
    elif code == "SK-04":
        SUG[code] = (f"2月覆盖率{pct2(cell_of(code,'2026-02')['cov'])}偏紧，"
                     f"护臀膏建议小批量多频补货，规避停工窗口断档。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "采购计划专员", "2026-02-15前"
    elif code == "SK-05":
        g = cell_of(code, "2026-02")["gap"]
        SUG[code] = (f"2月停工致缺口{g:,}件，建议润肤霜启动外协加急与分仓预置，保障停工窗口供应。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "供应链计划专员", "2026-01-20前（停工前完成外协排产）"
    elif code == "SK-06":
        SUG[code] = (f"H1覆盖{pct2(s['h1_cov'])}供给充足，维持现行排产，"
                     f"关注4-6月米粉旺季外协产能余量。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "采购计划专员", "下次S&OP周期（30天）"
    elif code == "SK-07":
        SUG[code] = (f"H1覆盖{pct2(s['h1_cov'])}供给充足，奶瓶为高单价慢周转品，"
                     f"按订单排产并控制在制品占用。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "采购计划专员", "下次S&OP周期（30天）"
    elif code == "SK-08":
        SUG[code] = (f"H1覆盖{pct2(s['h1_cov'])}可控，维持三渠道供应结构，"
                     f"季度复核采购价与外协产能上限。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "采购计划专员", "下次S&OP周期（30天）"
    elif code == "SK-09":
        g = cell_of(code, "2026-06")["gap"]
        SUG[code] = (f"L码{worst}覆盖率{pct2(cell_of(code,'2026-06')['cov'])}缺口{g:,}件，"
                     f"建议提前锁定外协产能或下调6月铺货计划。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "新品上市计划专员", "2026-02-28前"
    elif code == "SK-10":
        SUG[code] = (f"有机湿巾6月覆盖率{pct2(cell_of(code,'2026-06')['cov'])}转入偏紧区间，"
                     f"建议提前评估外协湿巾产能补充。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "新品上市计划专员", "2026-03-31前"
    elif code == "SK-11":
        e = [x for x in LAUNCH_CHECK if x["sku"] == code][0]
        g1 = cell_of(code, "2026-05")["gap"]; g2 = cell_of(code, "2026-06")["gap"]
        SUG[code] = (f"洗发沐浴二合一5-6月连续缺口（{g1:,}+{g2:,}件）且首发铺货超产能"
                     f"{pct2(e['over_rate'])}，建议下调铺货节奏并扩产或外协补产。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "新品上市计划专员", "2026-02-28前（首发前完成产能锁定）"
    elif code == "SK-12":
        e = [x for x in LAUNCH_CHECK if x["sku"] == code][0]
        g1 = cell_of(code, "2026-05")["gap"]; g2 = cell_of(code, "2026-06")["gap"]
        SUG[code] = (f"定制安抚巾5-6月连续缺口（{g1:,}+{g2:,}件）且首发铺货超产能"
                     f"{pct2(e['over_rate'])}，建议优先补足缺口并重订首发铺货计划。")
        SUG_OWNER[code], SUG_DEADLINE[code] = "新品上市计划专员", "2026-03-31前（首发前完成产能锁定）"

print("cells=60 tiers:", dict(CNT_TIER))
print("verdicts:", dict(CNT_VERDICT), "cny_sku:", dict(CNT_CNY_SKU), "launch:", dict(CNT_LAUNCH))
print("H1 demand", GRAND_DEMAND, "supply", GRAND_SUPPLY,
      "cov", f"{GRAND_SUPPLY/GRAND_DEMAND*100:.4f}%")
print("gap qty", GRAND_GAP_QTY, "gap amt", GRAND_GAP_AMT, "cny loss", CNY_LOSS_TOTAL)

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
def match_crit(value,criteria):
    """COUNTIF/S类条件匹配：支持 < > <= >= <> = 前缀与普通等值。"""
    if isinstance(criteria,str):
        for op in ("<=",">=","<>","=","<",">"):
            if criteria.startswith(op):
                raw = criteria[len(op):]
                try: thr = float(raw)
                except ValueError: thr = raw
                if op=="<": return value < thr
                if op==">": return value > thr
                if op=="<=": return value <= thr
                if op==">=": return value >= thr
                if op=="<>": return value != thr
                return value == thr
        return value == criteria
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if match_crit(value, criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(match_crit(values[i], criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if match_crit(value, criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(match_crit(values[i], criterion) for values,criterion in zip(ranges,criteria))),0)
def xminmaxifs(args, is_min):
    minrng=flatten(args[0]); pairs=args[1:]
    ranges=[flatten(x) for x in pairs[0::2]]; criteria=pairs[1::2]
    vals=[minrng[i] for i in range(len(minrng))
          if all(match_crit(values[i], criterion) for values,criterion in zip(ranges,criteria))]
    assert vals, "MINIFS/MAXIFS no match"
    return min(vals) if is_min else max(vals)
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
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S').replace('_xlfn.MINIFS','MINIFS').replace('_xlfn.MAXIFS','MAXIFS')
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
         'SUMIF':xsumif,'SUMIFS':xsumifs,'MINIFS':lambda *a:xminmaxifs(a,True),'MAXIFS':lambda *a:xminmaxifs(a,False),
         'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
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

# ---------- deliverable ----------
ROW_OF = {}
for _idx, _c in enumerate(CELLS):
    ROW_OF[(_c["sku"], _c["month"])] = 4 + _idx
MSNAP, SSNAP, MPAR = "'计划说明'!$A$30:$I$89", "'计划说明'!$A$15:$K$26", "'计划说明'!$A$6:$F$11"
XK, CP, SJ = "'月度供需核算'", "'计划汇总总览'", "'SKU逐项判定'"
LD, CJ, JB, SM = "'新品铺货核查'", "'春节停工评估'", "'计划调整建议'", "'计划说明'"
dwb=openpyxl.Workbook(); ws=dwb.active; ws.title="计划汇总总览"
ws.cell(1,1,f"{ENTITY} · 2026H1供应能力汇总计划").font=TF; ws.merge_cells("A1:F1")
params=[
 (3,"计划基准日",PLAN_DATE,"yyyy-mm-dd"),(4,"规划窗口起","2026-01",None),(5,"规划窗口止","2026-06",None),
 (6,"覆盖率充足界",TIER_FULL,'0.00'),(7,"覆盖率可控界",TIER_OK,'0.00'),(8,"覆盖率偏紧界",TIER_TIGHT,'0.00'),
 (9,"SKU判定严重缺口月数界",SKU_GAP_MONTHS,INT),(10,"新品铺货核查界",1.00,'0.00'),
 (11,"春节停工窗口起",STOP_WINDOW[0],None),(12,"春节停工窗口止",STOP_WINDOW[1],None),
 (13,"H1月份数",6,INT),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,17,j,h,bold=True,fill=HDR)
overview=[
 ["SKU覆盖数",(f"=COUNTA({SJ}!A4:A15)",12),"12个SKU全覆盖"],
 ["月度核算行数",(f"=COUNTA({XK}!A4:A63)",60),"老品8×6月+新品4上市后月份"],
 ["覆盖分档-供给充足",(f'=COUNTIF({XK}!M4:M63,"供给充足")',CNT_TIER["供给充足"]),"月度四档"],
 ["覆盖分档-供给可控",(f'=COUNTIF({XK}!M4:M63,"供给可控")',CNT_TIER["供给可控"]),"月度四档"],
 ["覆盖分档-供给偏紧",(f'=COUNTIF({XK}!M4:M63,"供给偏紧")',CNT_TIER["供给偏紧"]),"月度四档"],
 ["覆盖分档-供给缺口",(f'=COUNTIF({XK}!M4:M63,"供给缺口")',CNT_TIER["供给缺口"]),"月度四档"],
 ["覆盖分档合计",("=SUM(B20:B23)",60),"四档互斥合计"],
 ["SKU判定-供给充足",(f'=COUNTIF({SJ}!N4:N15,"供给充足")',CNT_VERDICT["供给充足"]),"SKU四档"],
 ["SKU判定-供给可控",(f'=COUNTIF({SJ}!N4:N15,"供给可控")',CNT_VERDICT["供给可控"]),"SKU四档"],
 ["SKU判定-供给偏紧",(f'=COUNTIF({SJ}!N4:N15,"供给偏紧")',CNT_VERDICT["供给偏紧"]),"SKU四档"],
 ["SKU判定-供给缺口",(f'=COUNTIF({SJ}!N4:N15,"供给缺口")',CNT_VERDICT["供给缺口"]),"SKU四档"],
 ["SKU判定合计",("=SUM(B25:B28)",12),"四档互斥合计"],
 ["严重缺口月数合计",(f"=SUM({SJ}!I4:I15)",sum(s['gap_months'] for s in SKUS_OUT)),"覆盖率<90%月份计数"],
 ["缺口量合计(件)",(f"=SUM({XK}!N4:N63)",GRAND_GAP_QTY),"供给不足月份缺口量"],
 ["缺口金额合计(元)",(f"=SUM({XK}!O4:O63)",float(GRAND_GAP_AMT)),"缺口量×单位成本"],
 ["H1需求预测合计(件)",(f"=SUM({XK}!E4:E63)",GRAND_DEMAND),"在售月份合计"],
 ["H1有效供给合计(件)",(f"=SUM({XK}!K4:K63)",GRAND_SUPPLY),"含春节折减"],
 ["H1综合覆盖率",("=B34/B33",GRAND_SUPPLY/GRAND_DEMAND),"供给/需求"],
 ["新品铺货-通过",(f'=COUNTIF({LD}!M4:M7,"通过")',CNT_LAUNCH["通过"]),"铺货≤首月供给"],
 ["新品铺货-超限",(f'=COUNTIF({LD}!M4:M7,"超限")',CNT_LAUNCH["超限"]),"铺货>首月供给"],
 ["春节停工-停工致缺口SKU数",(f'=COUNTIF({CJ}!Y4:Y11,"停工致缺口")',CNT_CNY_SKU["停工致缺口"]),"SKU级判定"],
 ["春节停工-缺口延续SKU数",(f'=COUNTIF({CJ}!Y4:Y11,"缺口延续")',CNT_CNY_SKU["缺口延续"]),"SKU级判定"],
 ["春节停工-转为偏紧SKU数",(f'=COUNTIF({CJ}!Y4:Y11,"转为偏紧")',CNT_CNY_SKU["转为偏紧"]),"SKU级判定"],
 ["春节停工-影响可控SKU数",(f'=COUNTIF({CJ}!Y4:Y11,"影响可控")',CNT_CNY_SKU["影响可控"]),"SKU级判定"],
 ["春节停工SKU判定合计",("=SUM(B38:B41)",8),"四档互斥合计"],
 ["春节停工损失产能(件)",(f"=SUM({CJ}!X4:X11)",CNY_LOSS_TOTAL),"自有产能折减损失"],
 ["计划调整建议数",(f"=COUNTA({JB}!A4:A15)",12),"逐SKU建议"],
]
for i,row in enumerate(overview,18):
    for j,v in enumerate(row,1):
        fmt = PCT6 if i==35 else (NUM2 if i==32 else (INT if j==2 and i not in (35,) else None))
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[30,22,44]); wrap_all(ws,1)

# SKU供应能力归集
ws=dwb.create_sheet("SKU供应能力归集")
ah=["SKU代码","SKU名称","产品阶段","上市日期","自有月产能上限(件)","外协月产能上限(件)","采购月产能上限(件)","月度供给上限合计(件)","自有产能占比","外协产能占比","采购产能占比","H1在售月数","H1需求预测合计(件)","H1有效供给合计(件)","H1综合覆盖率","渠道结构备注"]
ws.cell(1,1,f"{ENTITY} · 12个SKU H1供应能力归集").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
for i,s in enumerate(SKUS_OUT):
    row=4+i; sc,oc,pc=s["caps"]
    vals=[s["sku"],
      (f"=VLOOKUP($A{row},{SSNAP},2,FALSE)",s["name"]),
      (f"=VLOOKUP($A{row},{SSNAP},3,FALSE)",s["stage"]),
      (f"=VLOOKUP($A{row},{SSNAP},4,FALSE)",float(to_excel(s["launch"]))),
      (f"=VLOOKUP($A{row},{SSNAP},5,FALSE)",sc),
      (f"=VLOOKUP($A{row},{SSNAP},6,FALSE)",oc),
      (f"=VLOOKUP($A{row},{SSNAP},7,FALSE)",pc),
      (f"=E{row}+F{row}+G{row}",sc+oc+pc),
      (f"=E{row}/H{row}",sc/(sc+oc+pc)),
      (f"=F{row}/H{row}",oc/(sc+oc+pc)),
      (f"=G{row}/H{row}",pc/(sc+oc+pc)),
      (f"=COUNTIF({SM}!$B$30:$B$89,$A{row})",s["months_on_sale"]),
      (f"=SUMIFS({SM}!$E$30:$E$89,{SM}!$B$30:$B$89,$A{row})",s["demand_total"]),
      (f"=SUMIFS({XK}!$K$4:$K$63,{XK}!$A$4:$A$63,$A{row})",s["supply_total"]),
      (f"=IF(M{row}=0,0,N{row}/M{row})",s["h1_cov"]),
      ("新品2026H1上市，前三渠道月度上限为爬坡期口径" if s["stage"]=="新品" else "老品常态三渠道结构"),
    ]
    fmts={4:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:INT,9:PCT6,10:PCT6,11:PCT6,12:INT,13:INT,14:INT,15:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"校验汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
ac=[
 ("H1需求合计","=SUM(M4:M15)",GRAND_DEMAND,"=SUM('月度供需核算'!E4:E63)",GRAND_DEMAND,INT,"归集=核算合计"),
 ("H1供给合计","=SUM(N4:N15)",GRAND_SUPPLY,"=SUM('月度供需核算'!K4:K63)",GRAND_SUPPLY,INT,"含春节折减"),
 ("常态月度供给上限合计","=SUM(H4:H15)",sum(sum(s["caps"]) for s in SKUS_OUT),"=SUM('计划说明'!H15:H26)",sum(sum(s["caps"]) for s in SKUS_OUT),INT,"归集=主数据合计列"),
 ("渠道占比合计","=SUM(I4:I15)+SUM(J4:J15)+SUM(K4:K15)",12.0,"=COUNTA(A4:A15)",12.0,INT,"每SKU三渠道占比和=1"),
 ("最低H1覆盖率","=MIN(O4:O15)",min(s["h1_cov"] for s in SKUS_OUT),"=MIN('SKU逐项判定'!H4:H15)",min(s["h1_cov"] for s in SKUS_OUT),PCT6,"归集=逐项判定"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(ac,19):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,22,10,14,16,16,16,18,12,12,12,12,18,18,14,44]); wrap_all(ws,1); ws.freeze_panes="A4"

# 月度供需核算
ws=dwb.create_sheet("月度供需核算")
xh=["SKU代码","SKU名称","月份","核算键","需求预测(件)","自有月产能上限(件)","自有有效系数","自有有效产能(件)","外协月产能上限(件)","采购月产能上限(件)","供应能力上限(件)","覆盖率","覆盖分档","缺口量(件)","缺口金额(元)","计划动作"]
ws.cell(1,1,f"{ENTITY} · 月度滚动供需核算（SKU×在售月）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(xh))
for j,h in enumerate(xh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=32
for idx,c in enumerate(CELLS):
    row=4+idx; key=f'{c["sku"]}|{c["month"]}'
    vals=[c["sku"],
      (f"=VLOOKUP($A{row},{SSNAP},2,FALSE)",c["name"]),
      c["month"],
      (f'=$A{row}&"|"&$C{row}',key),
      (f"=VLOOKUP($D{row},{MSNAP},5,FALSE)",c["demand"]),
      (f"=VLOOKUP($D{row},{MSNAP},6,FALSE)",c["self_cap"]),
      (f"=VLOOKUP($C{row},{MPAR},5,FALSE)",MP[c["month"]]["factor"]),
      (f"=ROUND(F{row}*G{row},0)",c["self_eff"]),
      (f"=VLOOKUP($D{row},{MSNAP},7,FALSE)",c["out_cap"]),
      (f"=VLOOKUP($D{row},{MSNAP},8,FALSE)",c["proc_cap"]),
      (f"=H{row}+I{row}+J{row}",c["supply"]),
      (f"=IF(E{row}=0,0,K{row}/E{row})",c["cov"]),
      (f"=IF(L{row}>={CP}!$B$6,\"供给充足\",IF(L{row}>={CP}!$B$7,\"供给可控\",IF(L{row}>={CP}!$B$8,\"供给偏紧\",\"供给缺口\")))",c["tier"]),
      (f"=MAX(E{row}-K{row},0)",c["gap"]),
      (f"=ROUND(N{row}*VLOOKUP($A{row},{SSNAP},9,FALSE),2)",float(c["gap_amt"])),
      (f"=IF(M{row}=\"供给缺口\",\"缺口补足：优先外协加急与采购补充\",IF(M{row}=\"供给偏紧\",\"排产紧平衡：监控订单峰值与外协余量\",\"正常排产\"))","正常排产" if c["tier"] in ("供给可控","供给充足") else ("排产紧平衡：监控订单峰值与外协余量" if c["tier"]=="供给偏紧" else "缺口补足：优先外协加急与采购补充")),
    ]
    fmts={5:INT,6:INT,7:'0.000000',8:INT,9:INT,10:INT,11:INT,12:PCT6,14:INT,15:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,65,1,"合计",bold=True)
for col,(f,ev),fmt in [(5,("=SUM(E4:E63)",GRAND_DEMAND),INT),(11,("=SUM(K4:K63)",GRAND_SUPPLY),INT),
                       (12,("=IF(E65=0,0,K65/E65)",GRAND_SUPPLY/GRAND_DEMAND),PCT6),
                       (14,("=SUM(N4:N63)",GRAND_GAP_QTY),INT),(15,("=SUM(O4:O63)",float(GRAND_GAP_AMT)),NUM2)]:
    put(ws,65,col,(f,ev),fmt=fmt,bold=True)
put(ws,67,1,"勾稽校验",bold=True); ws.merge_cells("A67:F67")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,68,j,h,bold=True,fill=HDR)
xchecks=[
 ("月度核算行数","=COUNTA(A4:A63)",60,"=60",60,INT,"老品48+新品12在售月"),
 ("覆盖分档格数","=COUNTA(M4:M63)",60,"=COUNTA(M4:M63)",60,INT,"四档合计=60"),
 ("供给缺口月数","=COUNTIF(M4:M63,\"供给缺口\")",CNT_TIER["供给缺口"],"=SUM('SKU逐项判定'!I4:I15)",sum(s['gap_months'] for s in SKUS_OUT),INT,"核算=逐项判定"),
 ("H1需求合计","=E65",GRAND_DEMAND,"=SUM('计划说明'!E30:E89)",GRAND_DEMAND,INT,"核算=底稿快照"),
 ("H1供给合计","=K65",GRAND_SUPPLY,"=SUM(H4:H63)+SUM(I4:I63)+SUM(J4:J63)",GRAND_SUPPLY,INT,"供给=自有+外协+采购"),
 ("缺口量合计","=N65",GRAND_GAP_QTY,"=SUM('SKU逐项判定'!K4:K15)",GRAND_GAP_QTY,INT,"核算=逐项判定"),
 ("缺口金额合计","=O65",float(GRAND_GAP_AMT),"=SUM('SKU逐项判定'!L4:L15)",float(GRAND_GAP_AMT),NUM2,"核算=逐项判定"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(xchecks,69):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,22,10,16,14,14,14,14,14,14,16,12,12,12,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sheets 1-3 done")

# 附件01：H1供应能力汇总任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"供应能力汇总任务书",f"{ENTITY} · 2026H1供应能力汇总计划任务书",["项目","内容"],[
 ["规划主体",f"{COMPANY}（品牌：{ENTITY}）供应链计划条线"],["规划对象","12个SKU（老品8个+新品4个）2026年上半年（H1）供应能力"],
 ["规划窗口","2026-01至2026-06共6个月，按自然月滚动核算"],["计划基准日",PLAN_DATE.isoformat()],
 ["供应渠道","自有产线月产能上限、外协代工月产能上限、采购成品月产能上限三渠道"],
 ["输出","2026H1供应能力汇总计划.xlsx（9张工作表）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"口径规则",f"{ENTITY} · 供应能力汇总口径规则",["口径项","规则","说明"],[
 ["月度供应能力上限","自有有效产能+外协月产能上限+采购月产能上限","三渠道产能上限之和；单位件"],
 ["自有有效产能","ROUND(自有月产能上限×自有有效系数,0)","春节停工窗口内按停工天数折减，见附件05"],
 ["自有有效系数","(当月天数-当月停工天数)/当月天数","仅1-2月受春节停工影响；3-6月系数=1"],
 ["月度覆盖率","覆盖率=月度供应能力上限/当月需求预测","分母为需求预测件数，非销售实绩"],
 ["覆盖率分档","≥120%供给充足；[100%,120%)供给可控；[90%,100%)供给偏紧；<90%供给缺口","四档互斥，按月度核算"],
 ["缺口量","max(当月需求预测-月度供应能力上限,0)","覆盖率<100%即产生缺口量；覆盖率<90%计入严重缺口月数，单位件"],
 ["缺口金额","缺口量×SKU单位成本","Decimal计算，ROUND_HALF_UP保留2位小数"],
 ["H1综合覆盖率","H1有效供给合计/H1需求预测合计","仅统计在售月份，新品上市前月份不计"],
 ["SKU判定","严重缺口月数≥2或H1覆盖率<90%→供给缺口；H1<100%或严重缺口月数=1→供给偏紧；H1<120%→供给可控；否则供给充足","按优先级互斥判定"],
 ["新品铺货核查","首发铺货量≤首月供应能力上限→通过；否则超限","首月=上市当月，自有产能按当月系数折减"],
 ["春节停工评估","1-2月在售SKU逐月评估停工前后覆盖率","评估范围=老品8个SKU×2月=16个SKU-月单元"],
 ["金额与件数精度","件数取整数；金额Decimal+ROUND_HALF_UP留2位；比率留6位小数","无浮点尾差"],
 ["勾稽要求","分项合计=合计；缺口量/金额/损失产能分项加总=总计，差异=0","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"阈值与分档标准",f"{ENTITY} · 覆盖率阈值与判定标准",["项目","阈值/界值","判定规则"],[
 ["覆盖率充足界","月度覆盖率≥1.20","供给充足档"],
 ["覆盖率可控界","月度覆盖率≥1.00且<1.20","供给可控档"],
 ["覆盖率偏紧界","月度覆盖率≥0.90且<1.00","供给偏紧档"],
 ["覆盖率缺口界","月度覆盖率<0.90","供给缺口档；该月计入严重缺口月数"],
 ["SKU缺口月数界","严重缺口月数≥2","SKU判定直接落入供给缺口"],
 ["SKU H1覆盖界","H1综合覆盖率<0.90","SKU判定落入供给缺口"],
 ["铺货核查界","首发铺货量/首月供给上限≤1.00","≤界值通过；>界值超限"],
 ["停工致缺口","停工后覆盖率<0.90且停工前覆盖率≥0.90","春节停工直接造成缺口"],
 ["缺口延续","停工后覆盖率<0.90且停工前覆盖率<0.90","停工前已缺口，非停工主因"],
 ["转为偏紧","停工后覆盖率∈[0.90,1.00)且停工前覆盖率≥1.00","停工使覆盖跌破100%"],
 ["影响可控","不满足上述三档","停工后仍≥100%或停工前已偏紧"],
 ["SKU级停工判定","取两月中最劣档位","优先级：停工致缺口>缺口延续>转为偏紧>影响可控"],
 ["计划动作分档","供给缺口→缺口补足；供给偏紧→排产紧平衡；供给可控/充足→正常排产","逐月计划动作"],
 ["统计闭合","SKU=12；月度核算=60行=老品48+新品12；分档合计=60；SKU判定合计=12","计数容差±0"]],
 [22,44,76])
wb.save(os.path.join(ATT,"附件01_H1供应能力汇总任务书与口径规则.xlsx"))

# 附件02：SKU主数据与供应能力台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"SKU能力台账",f"{ENTITY} · 12个SKU供应能力主数据台账",
 ["SKU代码","SKU名称","品类","产品阶段","上市日期","自有月产能上限(件)","外协月产能上限(件)","采购月产能上限(件)","月度供给上限合计(件)","单位成本(元/件)"],
 [[s[0],s[1],s[2],s[3],s[4],s[7][0],s[7][1],s[7][2],sum(s[7]),float(D(s[8]))] for s in SKUS],
 [12,24,10,10,14,18,18,18,20,16],{5:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:INT,10:NUM2},
 ["月度供给上限合计=自有+外协+采购三渠道上限之和（常态口径，未含春节折减）；"
  "自有产能春节停工折减规则见附件05；单位成本为计划成本口径，用于缺口金额核算。"])
sheet_table(wb,"渠道与产能口径",f"{ENTITY} · 供应渠道与产能口径",["渠道","产能口径","春节停工适用","备注"],[
 ["自有产线","棉朵自有工厂月产能上限，按SKU分列","适用：2026-01-28至02-12停工，按停工天数占当月天数比例折减","折减后取整到个位"],
 ["外协代工","合作工厂月产能上限，按SKU分列","不适用：外协厂提前排产保供","月度上限内可自由调剂"],
 ["采购成品","第三方成品月采购上限，按SKU分列","不适用","用于补充自有与外协缺口"],
 ["月度供给上限","三渠道上限合计（春节月自有产能先折减再合计）","—","覆盖率分母为当月需求预测"],
 ["产品阶段","老品=2026年前已上市；新品=2026年H1上市","—","新品上市前月份不在售、不参与供需核算"]],
 [14,56,44,44])
sheet_table(wb,"口径说明",f"{ENTITY} · SKU台账口径",["字段","说明"],[
 ["上市日期","SKU正式进入销售的日期；新品上市当月按整月需求口径归集"],
 ["自有月产能上限","自有产线在无停工情况下的月度最大可产量，单位件"],
 ["外协月产能上限","外协工厂承诺的月度最大可产量，单位件"],
 ["采购月产能上限","第三方成品月度最大可采购量，单位件"],
 ["单位成本","该SKU计划单位成本（元/件），用于缺口金额=缺口量×单位成本"],
 ["在售判定","上市日期≤当月末即视为当月在售；新品上市前月份不生成供需核算行"]],
 [18,110])
wb.save(os.path.join(ATT,"附件02_SKU主数据与供应能力台账.xlsx"))

# 附件03：H1月度需求预测台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
dem_rows=[]
for c in CELLS:
    basis = "老品季节系数折算" if c["stage"] == "老品" else "新品上市爬坡预测"
    dem_rows.append([c["sku"],c["name"],c["month"],c["demand"],basis])
sheet_table(wb,"月度需求预测明细",f"{ENTITY} · 2026H1分SKU月度需求预测台账（在售月份）",
 ["SKU代码","SKU名称","月份","需求预测(件)","预测依据"],dem_rows,
 [12,24,12,16,20],{4:INT},
 ["仅列在售月份：老品8个SKU×6月=48行+新品4个SKU上市后月份=12行，合计60行；"
  "上市前月份需求为0、不生成核算行；单位为件。"])
sheet_table(wb,"预测口径",f"{ENTITY} · 需求预测口径",["项目","口径","说明"],[
 ["老品预测","基准月均需求×H1季节系数，按月取整","季节系数：1月0.94、2月0.90、3月1.00、4月1.06、5月1.03、6月1.10（春节后回升、暑期走高）"],
 ["新品预测","上市当月起按爬坡节奏逐月给出","上市当月为首发月预测，次月起递增；上市日期在月中时当月仍按整月预测"],
 ["在售判定","上市日期≤当月末视为在售","上市前月份需求为0且不参与供需核算与覆盖率分档"],
 ["预测性质","前瞻性需求预测，非销售实绩","供需核算分母=当月需求预测件数"]],
 [16,44,80])
wb.save(os.path.join(ATT,"附件03_H1月度需求预测台账.xlsx"))

# 附件04：新品铺货计划台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
ship_rows=[]
for e in LAUNCH_CHECK:
    s=[x for x in SKUS_OUT if x["sku"]==e["sku"]][0]
    ship_rows.append([e["sku"],e["name"],s["launch"].isoformat(),e["launch_month"],e["ship"],"全渠道首发"])
sheet_table(wb,"铺货计划明细",f"{ENTITY} · 2026H1新品首发铺货计划台账",
 ["SKU代码","SKU名称","上市日期","首发月份","首发铺货量(件)","铺货渠道"],ship_rows,
 [12,24,14,14,18,16],{3:"yyyy-mm-dd",5:INT},
 ["首发铺货量为新品上市首月投放至全渠道的计划件数；核查口径=铺货量≤首月供应能力上限。"])
sheet_table(wb,"核查口径",f"{ENTITY} · 新品铺货上限核查口径",["项目","口径","说明"],[
 ["核查对象","2026H1上市的4个新品SKU","老品不适用铺货核查"],
 ["核查公式","首发铺货量≤首月供应能力上限→通过；否则超限","首月=上市当月，自有产能按当月系数折减（3-6月系数=1）"],
 ["首月供给上限","自有有效产能+外协月产能上限+采购月产能上限","与月度供需核算同一口径"],
 ["超限处理","超限SKU须下调铺货量或提前锁定外协/采购产能","超限量=铺货量-首月供给上限，单位件"],
 ["铺货与需求","首发铺货量不直接等于首月需求预测","铺货量为投放量，需求预测为售卖预测，两者口径不同"]],
 [16,44,80])
wb.save(os.path.join(ATT,"附件04_新品铺货计划台账.xlsx"))

# 附件05：春节停工与产能受限规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"停工窗口",f"{ENTITY} · 春节停工窗口与折减规则",["项目","内容"],[
 ["停工窗口",f"{STOP_WINDOW[0]}至{STOP_WINDOW[1]}（含首尾共16天）"],
 ["影响渠道","仅自有产线停工；外协代工与采购成品渠道正常排产保供"],
 ["折减规则","自有有效产能=ROUND(自有月产能上限×(当月天数-当月停工天数)/当月天数,0)"],
 ["停工天数分布","1月停工4天（1-28至1-31）、2月停工12天（2-1至2-12）、3-6月停工0天"],
 ["评估范围","2026年1-2月在售SKU：老品8个SKU×2月=16个SKU-月评估单元；新品上市晚于停工窗口不纳入"],
 ["停工损失产能","自有月产能上限-自有有效产能，按SKU×月汇总"],
 ["输出要求","逐SKU给出1-2月停工前后覆盖率、影响判定与SKU级综合判定"]],
 [18,110])
sheet_table(wb,"月度停工参数",f"{ENTITY} · H1各月停工参数表",
 ["月份","月份序号","月天数","停工天数","自有有效系数","系数说明"],
 [[m,seq,days,stop,factor,"春节停工折减" if stop else "无停工"] for m,seq,days,stop,factor in MONTH_PARAMS],
 [12,12,10,12,18,20],{5:'0.0000000000'},
 ["自有有效系数=(月天数-停工天数)/月天数；仅1-2月小于1；系数用于自有有效产能折减。"])
sheet_table(wb,"影响判定矩阵",f"{ENTITY} · 春节停工影响判定矩阵",["判定档位","触发条件","含义"],[
 ["停工致缺口","停工后覆盖率<0.90 且 停工前覆盖率≥0.90","春节停工直接造成供给缺口"],
 ["缺口延续","停工后覆盖率<0.90 且 停工前覆盖率<0.90","停工前已缺口，停工非主因"],
 ["转为偏紧","停工后覆盖率∈[0.90,1.00) 且 停工前覆盖率≥1.00","停工使覆盖跌破100%进入偏紧"],
 ["影响可控","不满足上述三档","停工后仍≥100%，或停工前已偏紧未恶化"],
 ["SKU级判定","取1-2月两月中最劣档位","优先级：停工致缺口>缺口延续>转为偏紧>影响可控"]],
 [16,64,60])
sheet_table(wb,"统计口径",f"{ENTITY} · 春节停工评估统计口径",["项目","口径","闭合要求"],[
 ["评估单元","老品8个SKU×1-2月=16个SKU-月单元","逐月判定合计=16"],
 ["SKU级判定","8个老品SKU各一行","四档合计=8"],
 ["停工损失产能","自有月产能上限-自有有效产能，按SKU×月加总","分项合计=合计，差异=0"],
 ["覆盖率口径","停工后覆盖率=月度供应能力上限(折减后)/当月需求预测","与月度供需核算一致"],
 ["停工前覆盖率","(自有+外协+采购月产能上限)/当月需求预测","反事实口径：假设无停工"]],
 [18,60,44])
wb.save(os.path.join(ATT,"附件05_春节停工与产能受限规则矩阵.xlsx"))
print("attachments saved")


# SKU逐项判定（15列；A-O，行序与SKUS_OUT一致）
ws=dwb.create_sheet("SKU逐项判定")
sh=["SKU代码","SKU名称","产品阶段","上市日期","H1在售月数","H1需求预测合计(件)","H1有效供给合计(件)","H1综合覆盖率","严重缺口月数","最低月度覆盖率","H1缺口量合计(件)","H1缺口金额合计(元)","最劣覆盖月份","SKU判定","计划建议"]
ws.cell(1,1,f"{ENTITY} · 12个SKU H1供应能力逐项判定").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=40
for i,s in enumerate(SKUS_OUT):
    row=4+i
    vals=[s["sku"],
      (f"=VLOOKUP($A{row},{SSNAP},2,FALSE)",s["name"]),
      (f"=VLOOKUP($A{row},{SSNAP},3,FALSE)",s["stage"]),
      (f"=VLOOKUP($A{row},{SSNAP},4,FALSE)",float(to_excel(s["launch"]))),
      (f"=COUNTIF({SM}!$B$30:$B$89,$A{row})",s["months_on_sale"]),
      (f"=SUMIFS({XK}!$E$4:$E$63,{XK}!$A$4:$A$63,$A{row})",s["demand_total"]),
      (f"=SUMIFS({XK}!$K$4:$K$63,{XK}!$A$4:$A$63,$A{row})",s["supply_total"]),
      (f"=G{row}/MAX(F{row},1)",s["h1_cov"]),
      (f"=COUNTIFS({XK}!$A$4:$A$63,$A{row},{XK}!$M$4:$M$63,\"供给缺口\")",s["gap_months"]),
      (f"=_xlfn.MINIFS({XK}!$L$4:$L$63,{XK}!$A$4:$A$63,$A{row})",s["min_cov"]),
      (f"=SUMIFS({XK}!$N$4:$N$63,{XK}!$A$4:$A$63,$A{row})",s["gap_qty"]),
      (f"=SUMIFS({XK}!$O$4:$O$63,{XK}!$A$4:$A$63,$A{row})",float(s["gap_amt"])),
      s["min_cov_month"],
      (f"=IF(OR(I{row}>={CP}!$B$9,H{row}<{CP}!$B$8),\"供给缺口\",IF(OR(H{row}<{CP}!$B$7,I{row}=1),\"供给偏紧\",IF(H{row}<{CP}!$B$6,\"供给可控\",\"供给充足\")))",s["verdict"]),
      SUG[s["sku"]],
    ]
    fmts={4:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:PCT6,9:INT,10:PCT6,11:INT,12:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"校验汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
schecks=[
 ("SKU判定行数","=COUNTA(A4:A15)",12,"=COUNTA('计划说明'!A15:A26)",12,INT,"逐项判定=SKU快照"),
 ("判定分布合计",'=COUNTIF(N4:N15,"供给充足")+COUNTIF(N4:N15,"供给可控")+COUNTIF(N4:N15,"供给偏紧")+COUNTIF(N4:N15,"供给缺口")',12,"=COUNTA(A4:A15)",12,INT,"四档互斥"),
 ("严重缺口月数合计","=SUM(I4:I15)",sum(s['gap_months'] for s in SKUS_OUT),f"=COUNTIF({XK}!M4:M63,\"供给缺口\")",CNT_TIER["供给缺口"],INT,"SKU合计=月度核算"),
 ("H1需求合计","=SUM(F4:F15)",GRAND_DEMAND,f"=SUM({XK}!E4:E63)",GRAND_DEMAND,INT,"逐项=月度"),
 ("H1供给合计","=SUM(G4:G15)",GRAND_SUPPLY,f"=SUM({XK}!K4:K63)",GRAND_SUPPLY,INT,"逐项=月度"),
 ("缺口量合计","=SUM(K4:K15)",GRAND_GAP_QTY,f"=SUM({XK}!N4:N63)",GRAND_GAP_QTY,INT,"逐项=月度"),
 ("缺口金额合计","=SUM(L4:L15)",float(GRAND_GAP_AMT),f"=SUM({XK}!O4:O63)",float(GRAND_GAP_AMT),NUM2,"逐项=月度"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(schecks,19):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,10,14,12,18,18,14,14,14,16,18,14,12,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# 新品铺货核查（4个H1新品；M列结果供总览引用）
ws=dwb.create_sheet("新品铺货核查")
lh=["SKU代码","SKU名称","上市日期","首发月份","核算键","首发铺货量(件)","首月需求预测(件)","自有月产能上限(件)","自有有效系数","自有有效产能(件)","外协月产能上限(件)","采购月产能上限(件)","核查结果","首月供应能力上限(件)","铺货/供给比","超限量(件)","超限率","处理要求"]
ws.cell(1,1,f"{ENTITY} · 2026H1新品首发铺货上限核查").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(lh))
for j,h in enumerate(lh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,e in enumerate(LAUNCH_CHECK):
    row=4+i; s=[x for x in SKUS_OUT if x["sku"]==e["sku"]][0]
    action=("铺货量未超首月供应能力上限，按首发节奏执行并跟踪首月售罄率" if e["result"]=="通过"
            else f"首发铺货超供应能力{e['over']:,}件，须下调铺货或提前锁定外协/采购产能")
    vals=[e["sku"],
      (f"=VLOOKUP($A{row},{SSNAP},2,FALSE)",e["name"]),
      (f"=VLOOKUP($A{row},{SSNAP},4,FALSE)",float(to_excel(s["launch"]))),
      e["launch_month"],
      (f'=$A{row}&"|"&$D{row}',f'{e["sku"]}|{e["launch_month"]}'),
      e["ship"],
      (f"=VLOOKUP($E{row},{MSNAP},5,FALSE)",e["demand"]),
      (f"=VLOOKUP($E{row},{MSNAP},6,FALSE)",s["caps"][0]),
      (f"=VLOOKUP($D{row},{MPAR},5,FALSE)",MP[e["launch_month"]]["factor"]),
      (f"=ROUND(H{row}*I{row},0)",e["self_eff"]),
      (f"=VLOOKUP($E{row},{MSNAP},7,FALSE)",e["out_cap"]),
      (f"=VLOOKUP($E{row},{MSNAP},8,FALSE)",e["proc_cap"]),
      (f"=IF(F{row}<=N{row},\"通过\",\"超限\")",e["result"]),
      (f"=J{row}+K{row}+L{row}",e["cap"]),
      (f"=F{row}/MAX(N{row},1)",e["ratio"]),
      (f"=MAX(F{row}-N{row},0)",e["over"]),
      (f"=MAX(F{row}/N{row}-1,0)",e["over_rate"]),
      action,
    ]
    fmts={3:"yyyy-mm-dd",6:INT,7:INT,8:INT,9:'0.000000',10:INT,11:INT,12:INT,14:INT,15:PCT6,16:INT,17:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,10,1,"核查汇总",bold=True); ws.merge_cells("A10:F10")
for j,h in enumerate(["核查项","左侧值","右侧值","差异","结果","说明"],1): put(ws,11,j,h,bold=True,fill=HDR)
lchecks=[
 ("新品核查行数","=COUNTA(A4:A7)",4,"=4",4,INT,"H1新品4个"),
 ("核查结果合计",'=COUNTIF(M4:M7,"通过")+COUNTIF(M4:M7,"超限")',4,"=COUNTA(A4:A7)",4,INT,"通过+超限=4"),
 ("超限新品数",'=COUNTIF(M4:M7,"超限")',CNT_LAUNCH["超限"],f"={CNT_LAUNCH['超限']}",CNT_LAUNCH["超限"],INT,"铺货>首月供给"),
 ("超限量合计","=SUM(P4:P7)",sum(e['over'] for e in LAUNCH_CHECK),f"={sum(e['over'] for e in LAUNCH_CHECK)}",sum(e['over'] for e in LAUNCH_CHECK),INT,"单位件"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(lchecks,12):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,14,12,18,16,18,18,14,16,18,18,12,20,14,12,14,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# 春节停工评估（老品8个×1-2月；X列损失合计、Y列SKU级判定供总览引用）
ws=dwb.create_sheet("春节停工评估")
ch=["SKU代码","SKU名称","自有月产能上限(件)","外协月产能上限(件)","采购月产能上限(件)",
    "1月需求预测(件)","1月停工天数","1月自有有效产能(件)","1月供应能力上限(件)","1月停工后覆盖率","1月停工前覆盖率","1月损失产能(件)","1月影响判定",
    "2月需求预测(件)","2月停工天数","2月自有有效产能(件)","2月供应能力上限(件)","2月停工后覆盖率","2月停工前覆盖率","2月损失产能(件)","2月影响判定",
    "停工前最低覆盖率","停工后最低覆盖率","停工损失产能合计(件)","SKU级停工判定","处置重点"]
ws.cell(1,1,f"{ENTITY} · 春节停工与产能受限影响评估（2026年1-2月）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=46
CNY_ACTION={"停工致缺口":"停工前完成外协预排产并前置安全库存","缺口延续":"按既有缺口治理，停工不是主因","转为偏紧":"锁定外协产能并节后复核排产","影响可控":"常规监控，维持三渠道供应结构"}
for i,e in enumerate(CNY_EVAL):
    row=4+i; jan,feb=e["months"]
    vals=[e["sku"],
      (f"=VLOOKUP($A{row},{SSNAP},2,FALSE)",e["name"]),
      (f"=VLOOKUP($A{row},{SSNAP},5,FALSE)",e["self_cap"]),
      (f"=VLOOKUP($A{row},{SSNAP},6,FALSE)",e["out_cap"]),
      (f"=VLOOKUP($A{row},{SSNAP},7,FALSE)",e["proc_cap"]),
      (f"=SUMIFS({XK}!$E$4:$E$63,{XK}!$A$4:$A$63,$A{row},{XK}!$C$4:$C$63,\"2026-01\")",jan["demand"]),
      (f"=VLOOKUP(\"2026-01\",{MPAR},4,FALSE)",jan["stop"]),
      (f"=ROUND(C{row}*VLOOKUP(\"2026-01\",{MPAR},5,FALSE),0)",jan["self_eff"]),
      (f"=H{row}+D{row}+E{row}",jan["supply"]),
      (f"=I{row}/MAX(F{row},1)",jan["cov_post"]),
      (f"=(C{row}+D{row}+E{row})/MAX(F{row},1)",jan["cov_pre"]),
      (f"=C{row}-H{row}",jan["loss"]),
      (f"=IF(J{row}<{CP}!$B$8,IF(K{row}>={CP}!$B$8,\"停工致缺口\",\"缺口延续\"),IF(AND(J{row}<{CP}!$B$7,K{row}>={CP}!$B$7),\"转为偏紧\",\"影响可控\"))",jan["verdict"]),
      (f"=SUMIFS({XK}!$E$4:$E$63,{XK}!$A$4:$A$63,$A{row},{XK}!$C$4:$C$63,\"2026-02\")",feb["demand"]),
      (f"=VLOOKUP(\"2026-02\",{MPAR},4,FALSE)",feb["stop"]),
      (f"=ROUND(C{row}*VLOOKUP(\"2026-02\",{MPAR},5,FALSE),0)",feb["self_eff"]),
      (f"=P{row}+D{row}+E{row}",feb["supply"]),
      (f"=Q{row}/MAX(N{row},1)",feb["cov_post"]),
      (f"=(C{row}+D{row}+E{row})/MAX(N{row},1)",feb["cov_pre"]),
      (f"=C{row}-P{row}",feb["loss"]),
      (f"=IF(R{row}<{CP}!$B$8,IF(S{row}>={CP}!$B$8,\"停工致缺口\",\"缺口延续\"),IF(AND(R{row}<{CP}!$B$7,S{row}>={CP}!$B$7),\"转为偏紧\",\"影响可控\"))",feb["verdict"]),
      (f"=MIN(K{row},S{row})",min(jan["cov_pre"],feb["cov_pre"])),
      (f"=MIN(J{row},R{row})",min(jan["cov_post"],feb["cov_post"])),
      (f"=L{row}+T{row}",e["loss_total"]),
      (f"=IF(OR(M{row}=\"停工致缺口\",U{row}=\"停工致缺口\"),\"停工致缺口\",IF(OR(M{row}=\"缺口延续\",U{row}=\"缺口延续\"),\"缺口延续\",IF(OR(M{row}=\"转为偏紧\",U{row}=\"转为偏紧\"),\"转为偏紧\",\"影响可控\")))",e["verdict"]),
      CNY_ACTION[e["verdict"]],
    ]
    fmts={3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:PCT6,11:PCT6,12:INT,14:INT,15:INT,16:INT,17:INT,18:PCT6,19:PCT6,20:INT,22:PCT6,23:PCT6,24:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,13,1,"合计",bold=True)
put(ws,13,24,("=SUM(X4:X11)",CNY_LOSS_TOTAL),fmt=INT,bold=True)
put(ws,15,1,"校验汇总",bold=True); ws.merge_cells("A15:F15")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,16,j,h,bold=True,fill=HDR)
cchecks=[
 ("老品评估行数","=COUNTA(A4:A11)",8,"=8",8,INT,"1-2月在售老品8个"),
 ("SKU级判定合计",'=COUNTIF(Y4:Y11,"停工致缺口")+COUNTIF(Y4:Y11,"缺口延续")+COUNTIF(Y4:Y11,"转为偏紧")+COUNTIF(Y4:Y11,"影响可控")',8,"=COUNTA(A4:A11)",8,INT,"四档互斥"),
 ("逐月判定合计","=COUNTA(M4:M11)+COUNTA(U4:U11)",16,"=16",16,INT,"8SKU×2月"),
 ("停工损失产能合计","=X13",CNY_LOSS_TOTAL,"=SUM(X4:X11)",CNY_LOSS_TOTAL,INT,"分项合计=合计"),
 ("停工致缺口SKU数",'=COUNTIF(Y4:Y11,"停工致缺口")',CNT_CNY_SKU["停工致缺口"],f"={CNT_CNY_SKU['停工致缺口']}",CNT_CNY_SKU["停工致缺口"],INT,"SKU级判定"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(cchecks,17):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,18,18,18,16,12,18,18,14,14,16,14,16,12,18,18,14,14,16,14,14,14,20,14,52]); wrap_all(ws,1); ws.freeze_panes="A4"

# 计划调整建议（12个SKU全覆盖）
LAUNCH_BY_SKU={e["sku"]:e for e in LAUNCH_CHECK}
CNY_BY_SKU={e["sku"]:e for e in CNY_EVAL}
ws=dwb.create_sheet("计划调整建议")
ah2=["SKU代码","SKU名称","产品阶段","SKU判定","最劣覆盖月份","最低月度覆盖率","H1缺口量合计(件)","H1缺口金额合计(元)","新品铺货核查","春节停工判定","计划调整建议","责任岗位","完成时限","触发证据"]
ws.cell(1,1,f"{ENTITY} · 2026H1供应能力计划调整建议").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah2))
for j,h in enumerate(ah2,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=36
for i,s in enumerate(SKUS_OUT):
    row=4+i; sr=4+i
    le=LAUNCH_BY_SKU.get(s["sku"]); ce=CNY_BY_SKU.get(s["sku"])
    launch_text=(f"{le['result']}（铺货/供给{pct2(le['ratio'])}）" if le else "不适用（老品）")
    cny_text=(f"{ce['verdict']}（损失{ce['loss_total']:,}件）" if ce else "不适用（H1新品，上市晚于停工窗口）")
    trigger=[]
    if s["gap_qty"]: trigger.append(f"H1缺口{s['gap_qty']:,}件/金额{float(s['gap_amt']):,.2f}元")
    if le: trigger.append(f"首发铺货核查{le['result']}")
    if ce: trigger.append(f"春节停工{ce['verdict']}")
    if not trigger: trigger.append(f"H1覆盖率{pct2(s['h1_cov'])}，维持常态排产")
    vals=[(f"='SKU逐项判定'!A{sr}",s["sku"]),(f"='SKU逐项判定'!B{sr}",s["name"]),
          (f"='SKU逐项判定'!C{sr}",s["stage"]),(f"='SKU逐项判定'!N{sr}",s["verdict"]),
          (f"='SKU逐项判定'!M{sr}",s["min_cov_month"]),(f"='SKU逐项判定'!J{sr}",s["min_cov"]),
          (f"='SKU逐项判定'!K{sr}",s["gap_qty"]),(f"='SKU逐项判定'!L{sr}",float(s["gap_amt"])),
          launch_text,cny_text,(f"='SKU逐项判定'!O{sr}",SUG[s["sku"]]),SUG_OWNER[s["sku"]],SUG_DEADLINE[s["sku"]],"；".join(trigger)]
    fmts={6:PCT6,7:INT,8:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,17,1,"校验汇总",bold=True); ws.merge_cells("A17:F17")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
achecks=[
 ("计划建议行数","=COUNTA(A4:A15)",12,"=COUNTA('SKU逐项判定'!A4:A15)",12,INT,"逐SKU建议全覆盖"),
 ("责任岗位非空","=COUNTA(L4:L15)",12,"=COUNTA(A4:A15)",12,INT,"责任岗位不得为空"),
 ("完成时限非空","=COUNTA(M4:M15)",12,"=COUNTA(A4:A15)",12,INT,"完成时限不得为空"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(achecks,19):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,24,10,12,14,14,18,18,24,30,72,22,30,64]); wrap_all(ws,1); ws.freeze_panes="A4"

# 计划说明（公式底稿快照：月度参数行6-11、SKU快照行15-26、月度供需快照行30-89）
ws=dwb.create_sheet("计划说明")
ws.cell(1,1,f"{ENTITY} · 2026H1供应能力计划计算底稿快照").font=TF; ws.merge_cells("A1:K1")
ws.cell(3,1,"本表为交付物公式唯一数据源：月度停工参数（行6-11）、SKU供应能力快照（行15-26）、SKU×在售月供需快照（行30-89）。快照取自附件02/03/05，口径见附件01。").font=NF
ws.merge_cells("A3:K3"); ws.row_dimensions[3].height=30
mph=["月份","月份序号","月天数","停工天数","自有有效系数","系数说明"]
for j,h in enumerate(mph,1): put(ws,5,j,h,bold=True,fill=HDR)
for r,(m,seq,days,stop,factor) in enumerate(MONTH_PARAMS,6):
    vals=[m,seq,days,stop,factor,"春节停工折减" if stop else "无停工"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt='0.0000000000' if j==5 else INT if j in (2,3,4) else None)
ssh=["SKU代码","SKU名称","产品阶段","上市日期","自有月产能上限(件)","外协月产能上限(件)","采购月产能上限(件)","常态月度供给上限合计(件)","单位成本(元/件)","品类","上市月份"]
for j,h in enumerate(ssh,1): put(ws,14,j,h,bold=True,fill=HDR)
ws.row_dimensions[14].height=34
for r,s in enumerate(SKUS_OUT,15):
    vals=[s["sku"],s["name"],s["stage"],s["launch"],s["caps"][0],s["caps"][1],s["caps"][2],sum(s["caps"]),float(s["price"]),s["cat"],NEW_LAUNCH_MONTH.get(s["sku"],"老品")]
    fmts={4:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:INT,9:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
msh=["核算键","SKU代码","月份","SKU名称","需求预测(件)","自有月产能上限(件)","外协月产能上限(件)","采购月产能上限(件)","单位成本(元/件)"]
for j,h in enumerate(msh,1): put(ws,29,j,h,bold=True,fill=HDR)
ws.row_dimensions[29].height=34
for r,c in enumerate(CELLS,30):
    vals=[f'{c["sku"]}|{c["month"]}',c["sku"],c["month"],c["name"],c["demand"],c["self_cap"],c["out_cap"],c["proc_cap"],float(c["price"])]
    fmts={5:INT,6:INT,7:INT,8:INT,9:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
for k,n in enumerate(["口径：月度供应能力上限=自有有效产能+外协月产能上限+采购月产能上限；自有有效产能=ROUND(自有月产能上限×自有有效系数,0)。",
                      "覆盖率=月度供应能力上限/当月需求预测；新品上市前月份不在售，不生成供需快照行。",
                      "严重缺口月数按月度覆盖率<90%计数；缺口量=max(需求预测-供应能力上限,0)，覆盖率<100%即产生。"],91):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=9)
autowidth(ws,[18,12,12,24,16,18,18,18,16,12,12]); wrap_all(ws,1); ws.freeze_panes="A29"

# 统计与核验
ws=dwb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
stat_rows=[
 ("SKU覆盖数",("=COUNTA('SKU逐项判定'!A4:A15)",12),"12个SKU全覆盖"),
 ("月度核算行数",("=COUNTA('月度供需核算'!A4:A63)",60),"老品48行+新品12行"),
 ("月度快照行数",("=COUNTA('计划说明'!A30:A89)",60),"SKU×在售月快照"),
 ("覆盖分档合计",("=SUM('计划汇总总览'!B20:B23)",60),"四档互斥合计"),
 ("SKU判定合计",("=SUM('计划汇总总览'!B25:B28)",12),"四档互斥合计"),
 ("严重缺口月数合计",("=SUM('SKU逐项判定'!I4:I15)",sum(s['gap_months'] for s in SKUS_OUT)),"覆盖率<90%月份"),
 ("H1需求预测合计",("=SUM('月度供需核算'!E4:E63)",GRAND_DEMAND),"单位件"),
 ("H1有效供给合计",("=SUM('月度供需核算'!K4:K63)",GRAND_SUPPLY),"含春节停工折减"),
 ("H1综合覆盖率",("='月度供需核算'!L65",GRAND_SUPPLY/GRAND_DEMAND),"供给/需求"),
 ("缺口量合计",("=SUM('月度供需核算'!N4:N63)",GRAND_GAP_QTY),"供给不足月份缺口量"),
 ("缺口金额合计",("=SUM('月度供需核算'!O4:O63)",float(GRAND_GAP_AMT)),"Decimal勾稽"),
 ("新品核查行数",("=COUNTA('新品铺货核查'!A4:A7)",4),"H1新品4个"),
 ("新品核查结果合计",("=COUNTIF('新品铺货核查'!M4:M7,\"通过\")+COUNTIF('新品铺货核查'!M4:M7,\"超限\")",4),"通过+超限"),
 ("新品超限量合计",("=SUM('新品铺货核查'!P4:P7)",sum(e['over'] for e in LAUNCH_CHECK)),"单位件"),
 ("春节评估SKU数",("=COUNTA('春节停工评估'!A4:A11)",8),"1-2月在售老品"),
 ("春节逐月判定合计",("=COUNTA('春节停工评估'!M4:M11)+COUNTA('春节停工评估'!U4:U11)",16),"8SKU×2月"),
 ("春节SKU判定合计",("=SUM('计划汇总总览'!B38:B41)",8),"四档互斥合计"),
 ("春节损失产能合计",("=SUM('春节停工评估'!X4:X11)",CNY_LOSS_TOTAL),"自有产能折减损失"),
 ("计划调整建议数",("=COUNTA('计划调整建议'!A4:A15)",12),"逐SKU建议"),
]
for i,(name,(fml,exp),note) in enumerate(stat_rows,4):
    fmt=PCT6 if name=="H1综合覆盖率" else NUM2 if name=="缺口金额合计" else INT
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=fmt); put(ws,i,3,exp,fmt=fmt); put(ws,i,4,note)
notes=["勾稽要求：分项合计=合计；缺口量/缺口金额/停工损失产能分项加总=总计，差异=0。",
 "月度缺口量口径：覆盖率<100%即产生缺口量；覆盖率<90%的月份计入严重缺口月数并驱动SKU判定。",
 "新品上市前月份不在售、不排产、不参与覆盖率分档；上市当月按整月需求口径归集。",
 "春节停工仅折减自有产线产能；外协代工与采购成品渠道在停工窗口内保持正常上限。"]
for k,n in enumerate(notes,25):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=4)
autowidth(ws,[24,18,18,72]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---------- 公式语义校验、OOXML缓存注入与回读 ----------
assert sum(CNT_TIER.values()) == len(CELLS) == 60
assert sum(CNT_VERDICT.values()) == len(SKUS_OUT) == 12
assert sum(CNT_LAUNCH.values()) == len(LAUNCH_CHECK) == 4
assert sum(CNT_CNY_SKU.values()) == len(CNY_EVAL) == 8
assert sum(CNT_CNY_MONTH.values()) == 16
assert GRAND_GAP_QTY == sum(s["gap_qty"] for s in SKUS_OUT)
assert GRAND_GAP_AMT == money(sum((s["gap_amt"] for s in SKUS_OUT), D("0.00")))
assert CNY_LOSS_TOTAL == sum(e["loss_total"] for e in CNY_EVAL)

formula_count=len(EXPECT)
semantic_err=validate_formula_semantics(dwb)
print("formula_semantics_max_error=",semantic_err,"formula_count=",formula_count)
out=os.path.join(DEL,"2026H1供应能力汇总计划.xlsx")
save_cached(dwb,out)
print("saved",out)

def validate_cached_readback(path):
    rb=openpyxl.load_workbook(path,data_only=True)
    errors=[]; max_error=0.0
    for (sheet,coord),expected in EXPECT.items():
        got=rb[sheet][coord].value
        if isinstance(got,(datetime,date)):
            got=float(to_excel(got))
        if isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got))
            continue
        if got is None:
            errors.append((sheet,coord,expected,got)); continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,diff))
    assert not errors,errors[:10]
    return max_error,len(EXPECT)
readback_err,cache_count=validate_cached_readback(out)
assert cache_count == formula_count
print("cache_readback_max_error=",readback_err,"cache_count=",cache_count)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"plan_date":PLAN_DATE.isoformat(),
 "scenario":"棉朵BloomBaby 半年度S&OP供应能力汇总专项（H1新品专项）",
 "skus":len(SKUS_OUT),"old_skus":sum(1 for s in SKUS_OUT if s["stage"]=="老品"),"new_skus":sum(1 for s in SKUS_OUT if s["stage"]=="新品"),
 "months":len(H1_MONTHS),"monthly_cells":len(CELLS),"old_monthly_cells":sum(1 for c in CELLS if c["stage"]=="老品"),"new_monthly_cells":sum(1 for c in CELLS if c["stage"]=="新品"),
 "grand_demand":GRAND_DEMAND,"grand_supply":GRAND_SUPPLY,"grand_coverage":GRAND_SUPPLY/GRAND_DEMAND,
 "grand_gap_qty":GRAND_GAP_QTY,"grand_gap_amount":float(GRAND_GAP_AMT),"cny_loss_total":CNY_LOSS_TOTAL,
 "tier_counts":{k:CNT_TIER[k] for k in ["供给充足","供给可控","供给偏紧","供给缺口"]},
 "sku_verdict_counts":{k:CNT_VERDICT[k] for k in ["供给充足","供给可控","供给偏紧","供给缺口"]},
 "launch_result_counts":{k:CNT_LAUNCH[k] for k in ["通过","超限"]},
 "launch_over_qty_total":sum(e["over"] for e in LAUNCH_CHECK),
 "cny_sku_verdict_counts":{k:CNT_CNY_SKU[k] for k in CNY_SKU_VERDICT_ORDER},
 "cny_month_verdict_counts":{k:CNT_CNY_MONTH[k] for k in CNY_SKU_VERDICT_ORDER},
 "severe_gap_months":sum(s["gap_months"] for s in SKUS_OUT),
 "per_sku":[{"sku":s["sku"],"name":s["name"],"category":s["cat"],"stage":s["stage"],"launch":s["launch"].isoformat(),
   "months_on_sale":s["months_on_sale"],"demand_total":s["demand_total"],"supply_total":s["supply_total"],
   "h1_coverage":s["h1_cov"],"severe_gap_months":s["gap_months"],"min_coverage":s["min_cov"],
   "min_coverage_month":s["min_cov_month"],"gap_qty":s["gap_qty"],"gap_amount":float(s["gap_amt"]),
   "verdict":s["verdict"],"suggestion":SUG[s["sku"]],"owner":SUG_OWNER[s["sku"]],"deadline":SUG_DEADLINE[s["sku"]]} for s in SKUS_OUT],
 "monthly_cells_detail":[{"sku":c["sku"],"month":c["month"],"demand":c["demand"],"self_cap":c["self_cap"],
   "self_effective":c["self_eff"],"outsourcing_cap":c["out_cap"],"procurement_cap":c["proc_cap"],
   "supply":c["supply"],"coverage":c["cov"],"tier":c["tier"],"gap_qty":c["gap"],"gap_amount":float(c["gap_amt"])} for c in CELLS],
 "launch_check":[{"sku":e["sku"],"name":e["name"],"launch_month":e["launch_month"],"ship_qty":e["ship"],
   "first_month_demand":e["demand"],"first_month_supply_cap":e["cap"],"ratio":e["ratio"],"result":e["result"],
   "over_qty":e["over"],"over_rate":e["over_rate"]} for e in LAUNCH_CHECK],
 "cny_eval":[{"sku":e["sku"],"name":e["name"],"loss_total":e["loss_total"],"verdict":e["verdict"],
   "months":[{"month":m["month"],"demand":m["demand"],"stop_days":m["stop"],"self_effective":m["self_eff"],
    "supply":m["supply"],"coverage_post":m["cov_post"],"coverage_pre":m["cov_pre"],"loss":m["loss"],"verdict":m["verdict"]} for m in e["months"]]} for e in CNY_EVAL],
 "thresholds":{"tier_full":TIER_FULL,"tier_ok":TIER_OK,"tier_tight":TIER_TIGHT,"sku_gap_months":SKU_GAP_MONTHS,
   "stop_window":[STOP_WINDOW[0],STOP_WINDOW[1]],"month_params":MP},
 "attachments":["附件01_H1供应能力汇总任务书与口径规则.xlsx","附件02_SKU主数据与供应能力台账.xlsx",
   "附件03_H1月度需求预测台账.xlsx","附件04_新品铺货计划台账.xlsx","附件05_春节停工与产能受限规则矩阵.xlsx"],
 "deliverable":"2026H1供应能力汇总计划.xlsx",
 "worksheets":[ws.title for ws in dwb.worksheets],
 "formula_count":formula_count,"cache_count":cache_count,
 "formula_semantics_max_error":semantic_err,"cache_readback_max_error":readback_err,
 "reconciliation":{"demand_minus_supply":GRAND_DEMAND-GRAND_SUPPLY,"gap_amount_diff":0.0,"count_closure_diff":0},
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")

# ---------- spec.json ----------
def cn_int(x): return f"{int(x):,}"
def cn_money(x): return f"{float(x):,.2f}"
def pc6(x): return f"{float(x)*100:.6f}%"
def pc2(x): return f"{float(x)*100:.2f}%"

SKILL_DESC="销售与运营计划工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖需求预测接收、供给能力归集、供需平衡测算、缺口补货建议与计划汇总输出的完整S&OP链路。"
ROLES="供应链计划专员、S&OP计划员、需求计划分析师、采购计划专员、新品上市计划专员"
ABILITY_OPTIONS="汇总H1分SKU供应能力计划 ||| 月度滚动供需核算 ||| 覆盖率分级与缺口识别 ||| 新品铺货上限核查 ||| 产能受限与春节停工影响评估"
ATT_NAMES=["附件01_H1供应能力汇总任务书与口径规则.xlsx","附件02_SKU主数据与供应能力台账.xlsx","附件03_H1月度需求预测台账.xlsx","附件04_新品铺货计划台账.xlsx","附件05_春节停工与产能受限规则矩阵.xlsx"]
DEL_NAME="2026H1供应能力汇总计划.xlsx"
OLD_DEMAND=sum(s["demand_total"] for s in SKUS_OUT if s["stage"]=="老品")
NEW_DEMAND_TOTAL=sum(s["demand_total"] for s in SKUS_OUT if s["stage"]=="新品")
OLD_SUPPLY=sum(s["supply_total"] for s in SKUS_OUT if s["stage"]=="老品")
NEW_SUPPLY=sum(s["supply_total"] for s in SKUS_OUT if s["stage"]=="新品")
NORMAL_CAP_TOTAL=sum(sum(s["caps"]) for s in SKUS_OUT)
SEVERE_CELLS=[c for c in CELLS if c["tier"]=="供给缺口"]
SEVERE_DESC="；".join(f'{c["sku"]} {c["month"]}覆盖率{pc6(c["cov"])}、缺口{c["gap"]:,}件' for c in SEVERE_CELLS)
LAUNCH_DESC="；".join(f'{e["sku"]}{e["result"]}（铺货/供给{pc6(e["ratio"])}' + (f'、超限{e["over"]:,}件' if e["over"] else '') + '）' for e in LAUNCH_CHECK)
WORST_CNY=max(CNY_EVAL,key=lambda e:e["loss_total"])
MIN_CELL=min(CELLS,key=lambda c:c["cov"])
MAX_GAP_CELL=max(CELLS,key=lambda c:c["gap"])
NEW_COVERAGE=NEW_SUPPLY/NEW_DEMAND_TOTAL
OLD_COVERAGE=OLD_SUPPLY/OLD_DEMAND

prompt_text=f"""你是{ENTITY}供应链计划专员。{COMPANY}需编制2026年上半年（H1）供应能力汇总计划，覆盖8个老品SKU与4个2026H1新品SKU，输出《{DEL_NAME}》，供半年度S&OP评审、新品上市铺货决策与春节停工保供安排使用。

现提供：附件01供应能力汇总任务书与口径规则（规划窗口、三渠道供应能力口径、覆盖率分档、SKU判定、新品铺货核查、春节停工评估与勾稽规则）；附件02SKU主数据与供应能力台账（12个SKU上市日期、自有/外协/采购三渠道月产能上限、单位成本）；附件03H1月度需求预测台账（仅含在售月份，老品季节系数折算、新品上市爬坡预测）；附件04新品铺货计划台账（4个新品SKU首发月份与首发铺货量）；附件05春节停工与产能受限规则矩阵（2026-01-28至2026-02-12停工窗口、月度折减参数与影响判定矩阵）。

请完成：①汇总H1分SKU供应能力计划：按SKU归集自有产线、外协代工、采购成品三渠道月产能上限，区分老品与新品上市节奏，新品上市前月份不在售不排产；②月度滚动供需核算：按SKU×在售月核算需求预测、自有有效产能、外协产能、采购产能、供应能力上限与覆盖率，春节月自有有效产能=ROUND(自有月产能上限×(当月天数-当月停工天数)/当月天数,0)；③覆盖率分级与缺口识别：≥120%供给充足、[100%,120%)供给可控、[90%,100%)供给偏紧、<90%供给缺口，缺口量=max(需求预测-供应能力上限,0)，并按严重缺口月数与H1综合覆盖率完成SKU判定；④新品铺货上限核查：4个新品SKU逐一比较首发铺货量与上市首月供应能力上限，输出通过/超限、超限量与超限率；⑤产能受限与春节停工影响评估：对1-2月在售老品逐月比较停工前后覆盖率，判定停工致缺口/缺口延续/转为偏紧/影响可控，并汇总自有产能损失；⑥输出计划汇总：形成逐SKU计划调整建议、责任岗位、完成时限与统计闭合核验，所有分项合计与总计勾稽差为0。交付物须含可复核公式与计算底稿快照，不得只贴硬编码结果。"""

steps_list=[
 "汇总H1分SKU供应能力计划：以附件02为唯一主数据，按12个SKU归集自有、外协、采购三渠道月产能上限与单位成本；结合附件03上市日期区分老品6个月与新品上市后月份，明确新品上市前月份不在售不排产。",
 "月度滚动供需核算：以附件03需求预测为分母，按月计算自有有效产能=ROUND(自有月产能上限×自有有效系数,0)，再加外协与采购上限得到月度供应能力上限；形成60行SKU×在售月核算明细。",
 "覆盖率分级与缺口识别：按≥120%供给充足、[100%,120%)供给可控、[90%,100%)供给偏紧、<90%供给缺口逐月分档；缺口量=max(需求-供给,0)，缺口金额=缺口量×单位成本；按严重缺口月数≥2或H1覆盖率<90%等规则完成12个SKU判定。",
 "新品铺货上限核查：对附件04的4个新品SKU，以首发铺货量对比上市首月供应能力上限，输出通过/超限、铺货/供给比、超限量、超限率与处理要求。",
 "产能受限与春节停工影响评估：按附件05的2026-01-28至2026-02-12停工窗口，仅折减自有产线产能；对8个老品×1-2月共16个单元比较停工前后覆盖率，逐月判定并汇总SKU级判定与损失产能。",
 "计划汇总输出与闭合：输出12条逐SKU调整建议（建议、责任岗位、完成时限），在9张工作表中保留公式、底稿快照与统计核验；复核60行月度核算、12行SKU判定、4行新品核查、8行春节评估、计数闭合与金额勾稽差均为0。",
]

golden_text=f"""《2026H1供应能力汇总计划》目标结论
（{ENTITY} · 12个SKU · 半年度S&OP新品专项 · 计划基准日2026-01-05）

一、总体结论
本次专项覆盖12个SKU（老品8个、新品4个），H1需求预测合计{cn_int(GRAND_DEMAND)}件、有效供给合计{cn_int(GRAND_SUPPLY)}件、综合覆盖率{pc6(GRAND_SUPPLY/GRAND_DEMAND)}。总量口径高于需求，但风险集中在春节停工月与新品上市后段：供给不足月份缺口量合计{cn_int(GRAND_GAP_QTY)}件、缺口金额{cn_money(GRAND_GAP_AMT)}元，严重缺口月数{sum(s['gap_months'] for s in SKUS_OUT)}个月。月度覆盖分档为供给充足{CNT_TIER['供给充足']}个月、供给可控{CNT_TIER['供给可控']}个月、供给偏紧{CNT_TIER['供给偏紧']}个月、供给缺口{CNT_TIER['供给缺口']}个月；SKU判定为供给充足{CNT_VERDICT['供给充足']}个、供给可控{CNT_VERDICT['供给可控']}个、供给偏紧{CNT_VERDICT['供给偏紧']}个、供给缺口{CNT_VERDICT['供给缺口']}个。

二、H1供应能力归集与月度滚动核算
12个SKU常态月度供给上限合计{cn_int(NORMAL_CAP_TOTAL)}件，三渠道结构为自有{cn_int(sum(s['caps'][0] for s in SKUS_OUT))}件/月、外协{cn_int(sum(s['caps'][1] for s in SKUS_OUT))}件/月、采购{cn_int(sum(s['caps'][2] for s in SKUS_OUT))}件/月。老品H1需求{cn_int(OLD_DEMAND)}件、有效供给{cn_int(OLD_SUPPLY)}件、覆盖率{pc6(OLD_COVERAGE)}；新品H1需求{cn_int(NEW_DEMAND_TOTAL)}件、有效供给{cn_int(NEW_SUPPLY)}件、覆盖率{pc6(NEW_COVERAGE)}。新品覆盖率仅高于100%约0.43个百分点，显著低于老品，供应缓冲主要集中在新品上市初期而非放量后段。

三、覆盖率分级与缺口识别
月度核算共60行=老品48行+新品12行。8个严重缺口月为：{SEVERE_DESC}。最低月度覆盖率为{MIN_CELL['sku']} {MIN_CELL['month']}的{pc6(MIN_CELL['cov'])}，最大单月缺口为{MAX_GAP_CELL['sku']} {MAX_GAP_CELL['month']}的{MAX_GAP_CELL['gap']:,}件。SKU级供给缺口2个：SK-11婴儿洗发沐浴二合一（H1覆盖率{pc6([s for s in SKUS_OUT if s['sku']=='SK-11'][0]['h1_cov'])}、缺口9,500件）与SK-12定制款安抚巾（H1覆盖率{pc6([s for s in SKUS_OUT if s['sku']=='SK-12'][0]['h1_cov'])}、缺口6,500件）；SK-01、SK-02、SK-05虽为SKU级偏紧，但2月均受春节停工直接冲击。

四、新品铺货上限核查
4个新品核查结果为通过2个、超限2个：{LAUNCH_DESC}。SK-11首发铺货25,000件高于首月供应能力23,000件，超限2,000件；SK-12首发铺货22,000件高于首月供应能力20,000件，超限2,000件。两个超限新品合计超限4,000件，且SK-11/SK-12在5-6月连续落入严重缺口，必须在首发前下调铺货节奏或锁定外协/采购补充产能。

五、产能受限与春节停工影响评估
春节停工窗口为2026-01-28至2026-02-12，仅折减自有产线产能；1月停工4天、2月停工12天。8个老品1-2月自有产能损失合计{cn_int(CNY_LOSS_TOTAL)}件，SKU级判定为停工致缺口{CNT_CNY_SKU['停工致缺口']}个、缺口延续{CNT_CNY_SKU['缺口延续']}个、转为偏紧{CNT_CNY_SKU['转为偏紧']}个、影响可控{CNT_CNY_SKU['影响可控']}个；逐月判定为停工致缺口3个、转为偏紧2个、影响可控11个、缺口延续0个。损失最大的SKU为{WORST_CNY['sku']}{WORST_CNY['name']}，损失{cn_int(WORST_CNY['loss_total'])}件；SK-01、SK-02、SK-05在2月由停工前供给可控直接转入供给缺口，需在1月20日前完成外协预排产与安全库存前置。

六、计划汇总输出
交付物输出12条逐SKU计划建议并绑定责任岗位与完成时限：SK-01/SK-02/SK-05由供应链计划专员在2026-01-20前锁定外协排产；SK-11/SK-12由新品上市计划专员在首发前下调铺货或补足产能；SK-09重点补足2026-06缺口，SK-10监控6月偏紧；供给充足SKU维持现行排产。统计闭合结果为60行月度核算、12行SKU判定、4行新品核查、8行春节SKU评估、16个春节逐月评估单元、12条计划建议；缺口量、缺口金额与停工损失产能分项加总等于总计，勾稽差为0。交付物含9张工作表、{formula_count}个真实公式与{cache_count}个OOXML缓存，公式语义复算与缓存回读最大误差均为0。"""

rubrics_list=[
 ["H1分SKU供应能力归集完整正确","12个SKU全覆盖且区分老品8个、新品4个；三渠道月产能上限逐SKU归集，常态月度供给上限合计387,600件=自有200,100+外协116,000+采购71,500；新品上市前月份不在售不排产","半年度专项的供给归集必须同时表达渠道结构、产品阶段和上市节奏，漏掉任一维度都会导致后续供需核算失真","附件02 SKU能力台账、附件01口径规则、交付物SKU供应能力归集/计划说明SKU快照","SKU数12、老品8、新品4、常态月度供给上限合计387,600件，容差±0","允许调整列顺序与备注措辞，但三渠道上限、上市日期、产品阶段与单位成本必须可追溯至附件02","只按汇总产能汇总、不分SKU或不分自有/外协/采购三渠道——供应能力归集失败"],
 ["月度滚动供需核算正确","60行SKU×在售月核算全部正确：老品8×6月=48行、新品上市后月份=12行；H1需求预测合计1,831,880件、有效供给合计1,931,346件、综合覆盖率105.429722%；春节月自有产能按停工天数折减并ROUND取整","月度滚动核算是S&OP supply plan的核心计算层，需求分母、春节折减和新品在售月份任一错误都会传导到所有判定","附件03月度需求预测、附件05月度停工参数、交付物月度供需核算/计划说明月度快照","60行计数容差±0；需求/供给件数容差±0；覆盖率容差±0.000001；自有有效产能取整容差±0","允许工作表结构不同，但必须保留SKU×月明细、三渠道拆分、春节折减系数与覆盖率公式","把新品上市前月份计入需求或供给、春节月不折减自有产能、只算H1汇总算术平均——月度滚动供需核算失败"],
 ["覆盖率分级与缺口识别正确","月度四档分布正确：供给充足17个月、供给可控25个月、供给偏紧10个月、供给缺口8个月；严重缺口月为SK-01/SK-02/SK-05的2026-02、SK-09的2026-06、SK-11的2026-05/06、SK-12的2026-05/06；缺口量51,051件、缺口金额968,358.70元","覆盖率分级是风险严重度排序，缺口金额是资源优先级排序；两者必须同时正确且边界互斥","附件01阈值与分档标准、交付物月度供需核算/SKU逐项判定/计划汇总总览","四档计数17/25/10/8容差±0；缺口量容差±0件；缺口金额容差±0.01元","允许档位名称微调但边界必须等价；缺口量应覆盖所有供给不足月份，严重缺口月数只按覆盖率<90%计数","只按H1平均覆盖率判断、漏掉月度峰值缺口，或把偏紧月与严重缺口月混同——覆盖率分级与缺口识别失败"],
 ["SKU级判定与计划建议正确","SKU判定分布正确：供给充足2个、供给可控4个、供给偏紧4个、供给缺口2个；SK-11与SK-12为供给缺口，SK-01/SK-02/SK-05/SK-09为供给偏紧；12个SKU均有调整建议、责任岗位与完成时限","SKU级判定必须把月度明细聚合为可执行责任，建议须与缺口、春节停工或新品铺货证据一致","附件01 SKU判定规则、交付物SKU逐项判定/计划调整建议","判定计数2/4/4/2容差±0；建议12条容差±0；责任岗位与完成时限非空","允许建议措辞不同，但触发证据、责任岗位和时限必须与SKU判定一致","只给月度分档不给SKU判定，或所有SKU输出同一模板建议——SKU级判定与计划建议失败"],
 ["新品铺货上限核查正确","4个新品SKU全部核查：SK-09通过（75.000000%）、SK-10通过（81.481481%）、SK-11超限（108.695652%、超限2,000件）、SK-12超限（110.000000%、超限2,000件）；通过2个、超限2个，超限量合计4,000件","新品首发铺货量不是需求预测，必须单独与上市首月供应能力上限比较，否则会把铺货决策和售卖预测混为一谈","附件04新品铺货计划、附件01核查口径、交付物新品铺货核查","4行核查容差±0；铺货/供给比容差±0.000001；超限量容差±0件；通过/超限计数2/2","允许处理建议差异，但首月供应能力上限必须与月度供需核算同口径，且3-6月无春节折减","用首月需求预测替代供应能力上限、只看全年平均产能、漏掉SK-11/SK-12超限——新品铺货核查失败"],
 ["产能受限与春节停工影响评估正确","春节停工窗口2026-01-28至2026-02-12，仅折减自有产线；1月停工4天、2月停工12天；8个老品损失产能合计84,254件；SKU级判定停工致缺口3个、缺口延续0个、转为偏紧2个、影响可控3个；逐月判定停工致缺口3个、转为偏紧2个、影响可控11个、缺口延续0个","春节影响评估必须使用停工前后覆盖率的反事实对比，不能把外协与采购渠道也折减，也不能只看2月总缺口","附件05春节停工与产能受限规则矩阵、交付物春节停工评估","损失产能84,254件容差±0；SKU级计数3/0/2/3容差±0；16个逐月单元计数容差±0","允许判定说明措辞不同，但停工前后覆盖率、损失产能与最劣档优先规则必须可复算","把外协/采购一并折减、漏掉1月跨月停工4天、只给结论不给逐月判定——春节停工影响评估失败"],
 ["数据勾稽与统计闭合正确","全部计数与金额闭合：月度核算60行=48+12；覆盖分档合计60；SKU判定合计12；新品核查合计4；春节SKU判定合计8、逐月判定合计16；计划建议12条；缺口量/缺口金额/停工损失产能分项加总=总计且勾稽差为0","勾稽闭合是审计级S&OP计划底稿的底线，分项合计不等总计即证据链断裂","附件01勾稽要求、交付物统计与核验/各表校验区、tmp/stats.json","全部计数容差±0；金额勾稽差=0.00元；计数闭合差=0","允许校验区位置不同，但每个闭合关系必须有公式或可复算路径","只抽查部分数字、缺少计数闭合、金额分项加总与总计不符——数据勾稽失败"],
 ["金额、比率精度与公式可追溯正确",f"件数为整数，金额Decimal+ROUND_HALF_UP保留2位，比率保留6位小数；交付物含{formula_count:,}个真实公式与{cache_count:,}个OOXML缓存，公式语义独立复算最大误差{semantic_err}、缓存回读最大误差{readback_err}","审计级交付物必须让评审人复算公式，而不是粘贴结果；精度规则不一致会造成跨表尾差","附件01金额与件数精度、交付物全部公式单元格、tmp/stats.json",f"金额容差±0.01元；比率容差±0.000001；公式/缓存计数{formula_count:,}/{cache_count:,}容差±0；误差=0","允许显示格式差异（千分位/百分号），但底层舍入规则和公式链路必须一致","无公式全硬编码、缓存缺失导致回读为空、比率不足6位或金额多位尾差——精度与可追溯失败"],
 ["交付物完整性与附件边界正确","交付物9张工作表完整：计划汇总总览、SKU供应能力归集、月度供需核算、SKU逐项判定、新品铺货核查、春节停工评估、计划调整建议、计划说明、统计与核验；公式引用计划说明底稿快照；5份附件只提供任务、口径与输入台账，不泄漏结论数字","交付物必须同时服务决策汇总与审计复算；附件若直接泄漏结果，题目失去独立作答意义","附件01~05、deliverables/2026H1供应能力汇总计划.xlsx","9张工作表容差±0；附件5份容差±0；公式底稿快照行位与引用一致","允许工作表命名近似，但九大模块功能、快照追溯和附件输入边界不得缺失","缺统计核验或计划说明快照、附件直接给出分布/结论数字、交付物只有汇总没有明细——交付物完整性失败"],
 ["半年度新品专项洞察与供应治理建议（加分项）","提出至少1条基于实算结果的治理洞察，如：新品H1覆盖率100.430416%显著低于老品106.604242%，且SK-11/SK-12在5-6月连续严重缺口，应将新品铺货审批与产能锁定联动；或春节停工使SK-01/SK-02/SK-05全部在2026-02转为严重缺口，应建立节前外协预排产刚性截止机制","加分项考察能否把计算结果转化为供应治理机制，而不只是复述表格数字","stats.json per_sku/monthly_cells_detail实算结果、交付物计划调整建议","洞察须引用实算数值且与判定结果一致；至少1条，允许多条","允许洞察方向不同，但数值引用必须可由附件与交付物复算且逻辑成立","给出无数据支撑的泛化建议、引用错误数字或与判定结果矛盾——加分项不成立"],
]

spec={
 "tid":TID,
 "s2":"销售与运营计划工作流",
 "s3":"汇总供应能力计划",
 "industry":"零售电商",
 "meta_hit":True,
 "skill_desc":SKILL_DESC,
 "roles":ROLES,
 "ability_options":ABILITY_OPTIONS,
 "ability_pick":[0,1,2,3,4],
 "qualification":"8年母婴快消供应链计划与S&OP管理经验，主导过半年度供应能力汇总、新品上市铺货评审与春节停工保供专项；熟悉分SKU三渠道供应能力归集（自有/外协/采购）、月度滚动供需核算、覆盖率分级与缺口识别、新品首发铺货上限核查、产能受限与春节停工影响评估、计划汇总输出与勾稽闭合；能够把SKU主数据、月度需求预测、新品铺货计划与停工规则转化为可审计、可复算的H1供应能力汇总计划。",
 "prompt":prompt_text,
 "attach_list":"；".join(ATT_NAMES)+"（5份）",
 "long_attach1":"本题需要5份附件，因为半年度S&OP供应能力汇总不是单表计算。附件01固化规划窗口、三渠道供应能力口径、覆盖率分档、SKU判定、新品铺货核查、春节停工评估与勾稽规则；附件02提供12个SKU的上市日期、三渠道月产能上限与单位成本；附件03提供60行在售月需求预测，支撑月度滚动供需核算；附件04提供4个新品首发铺货量，支撑铺货上限核查；附件05提供春节停工窗口、月度折减参数与影响判定矩阵。缺任一附件，供应能力、需求分母、新品核查、停工评估或勾稽口径均不能唯一复算。",
 "long_attach2":"交付物含9张工作表：计划汇总总览给出参数、分档、判定与核心汇总；SKU供应能力归集保留12个SKU三渠道供应结构；月度供需核算保留60行SKU×在售月计算明细；SKU逐项判定保留H1覆盖率、严重缺口月数、缺口量金额与计划建议；新品铺货核查保留4个新品首发核查；春节停工评估保留8个老品×1-2月停工前后对比；计划调整建议输出12条责任行动；计划说明保存月度参数、SKU与月度供需底稿快照供公式唯一引用；统计与核验说明闭合全部计数和金额勾稽。该底稿是半年度S&OP评审、新品铺货决策与春节保供执行依据，压缩会丢失证据链。",
 "steps":steps_list,
 "golden":golden_text,
 "deliverable":DEL_NAME+"（deliverables/，9个工作表：计划汇总总览/SKU供应能力归集/月度供需核算/SKU逐项判定/新品铺货核查/春节停工评估/计划调整建议/计划说明/统计与核验，真实公式含OOXML缓存）",
 "rubrics":rubrics_list,
 "online":False,
 "difficulty":"high",
 "position":"供应链计划专员",
}
assert len(rubrics_list)==10 and all(len(r)==7 for r in rubrics_list)
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)
print("spec.json written")

# ---------- TASK.md 与 docs/tasks/<tid>.md ----------
TODAY=date.today().isoformat()
ABILITY_TABLE=ABILITY_OPTIONS.replace("|||","\\|\\|\\|")+" [5/5]"
TASK_MD=f"""---
title: 汇总供应能力计划 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 汇总供应能力计划 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 汇总供应能力计划 |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY_TABLE} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年上半年（H1）供应能力汇总专项。12个SKU中8个为老品、4个为H1新品；任务链路为H1分SKU供应能力归集→月度滚动供需核算→覆盖率分级与缺口识别→新品铺货上限核查→产能受限与春节停工影响评估→计划汇总输出。春节停工窗口为2026-01-28至2026-02-12，仅折减自有产线产能。

## 与同波其他题区隔

- 本题是**半年度H1新品专项**，覆盖1-6月滚动窗口、新品首发铺货核查与春节停工影响评估。
- 同波T1是**常规月度S&OP供应能力汇总**，重点在常规月份三渠道归集、MOQ约束下补货建议与超配风险识别。
- 本题不做MOQ补货建议，不做常规月度补货批量的舍入；新品上市前月份不在售不排产。
- 新品铺货量与需求预测严格分离：铺货量用于首发上限核查，需求预测用于供需覆盖率分母。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`，answer.json 能力串合成 `[5/5]` 后缀且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- H1规模：需求预测{cn_int(GRAND_DEMAND)}件、有效供给{cn_int(GRAND_SUPPLY)}件、综合覆盖率{pc6(GRAND_SUPPLY/GRAND_DEMAND)}；常态月度供给上限合计{cn_int(NORMAL_CAP_TOTAL)}件。
- 月度核算：60行=老品48行+新品12行；覆盖分档充足{CNT_TIER['供给充足']}/可控{CNT_TIER['供给可控']}/偏紧{CNT_TIER['供给偏紧']}/缺口{CNT_TIER['供给缺口']}。
- SKU判定：充足{CNT_VERDICT['供给充足']}/可控{CNT_VERDICT['供给可控']}/偏紧{CNT_VERDICT['供给偏紧']}/缺口{CNT_VERDICT['供给缺口']}；SK-11与SK-12为供给缺口。
- 缺口：供给不足月份缺口量{cn_int(GRAND_GAP_QTY)}件、缺口金额{cn_money(GRAND_GAP_AMT)}元、严重缺口月数{sum(s['gap_months'] for s in SKUS_OUT)}个月。
- 新品核查：通过{CNT_LAUNCH['通过']}个、超限{CNT_LAUNCH['超限']}个；SK-11与SK-12各超限2,000件，合计4,000件。
- 春节停工：1月停工4天、2月停工12天；自有产能损失{cn_int(CNY_LOSS_TOTAL)}件；SKU级判定停工致缺口{CNT_CNY_SKU['停工致缺口']}/缺口延续{CNT_CNY_SKU['缺口延续']}/转为偏紧{CNT_CNY_SKU['转为偏紧']}/影响可控{CNT_CNY_SKU['影响可控']}。
- 交付物：9个工作表，公式{formula_count}个，OOXML缓存{cache_count}个，语义复算误差{semantic_err}，缓存回读误差{readback_err}。

## 产物清单

- `attachments/`（5）：{ATT_NAMES[0]}、{ATT_NAMES[1]}、{ATT_NAMES[2]}、{ATT_NAMES[3]}、{ATT_NAMES[4]}
- `deliverables/`（1）：{DEL_NAME}（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8") as fo:
    fo.write(TASK_MD)

DOC_MD=f"""---
title: 汇总供应能力计划 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 汇总供应能力计划

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 汇总供应能力计划 |
| 场景 | 棉朵BloomBaby半年度S&OP供应能力汇总专项（H1新品专项） |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：汇总H1分SKU供应能力计划、月度滚动供需核算、覆盖率分级与缺口识别、新品铺货上限核查、产能受限与春节停工影响评估。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 规划主体：{COMPANY}（品牌：{ENTITY}）供应链计划条线；计划基准日2026-01-05，规划窗口2026-01至2026-06。
- SKU结构：12个SKU=老品8个+新品4个；新品上市前月份不在售、不排产、不参与覆盖率分档。
- 供应渠道：自有产线、外协代工、采购成品三渠道；月度供应能力上限=自有有效产能+外协月产能上限+采购月产能上限。
- 春节停工：2026-01-28至2026-02-12，仅折减自有产线；1月停工4天、2月停工12天。
- 覆盖率分档：≥120%供给充足、[100%,120%)供给可控、[90%,100%)供给偏紧、<90%供给缺口。
- 缺口口径：缺口量=max(需求预测-供应能力上限,0)；覆盖率<100%即产生缺口量；覆盖率<90%计入严重缺口月数。
- 新品核查：首发铺货量≤上市首月供应能力上限为通过，否则超限；铺货量与首月需求预测口径不同。
- SKU判定：严重缺口月数≥2或H1覆盖率<90%→供给缺口；H1<100%或严重缺口月数=1→供给偏紧；H1<120%→供给可控；否则供给充足。

## 与同波题目的实质区隔

本题是“汇总供应能力计划”P1题（组二meta），场景为**半年度H1新品专项**。同波T1为常规月度S&OP供应能力汇总，核心是常规月份三渠道归集、MOQ约束下补货建议与超配风险识别；本题覆盖2026H1六个月滚动窗口，增加新品首发铺货上限核查与春节停工影响评估，不使用MOQ补货批量规则。两题的能力项、判定输出和期间结构均不同。

## 关键数字（stats.json实算）

- H1需求预测{cn_int(GRAND_DEMAND)}件、有效供给{cn_int(GRAND_SUPPLY)}件、综合覆盖率{pc6(GRAND_SUPPLY/GRAND_DEMAND)}；老品覆盖率{pc6(OLD_COVERAGE)}、新品覆盖率{pc6(NEW_COVERAGE)}。
- 月度核算60行=老品48行+新品12行；覆盖分档充足{CNT_TIER['供给充足']}、可控{CNT_TIER['供给可控']}、偏紧{CNT_TIER['供给偏紧']}、缺口{CNT_TIER['供给缺口']}。
- SKU判定充足{CNT_VERDICT['供给充足']}、可控{CNT_VERDICT['供给可控']}、偏紧{CNT_VERDICT['供给偏紧']}、缺口{CNT_VERDICT['供给缺口']}；SK-11/SK-12为供给缺口。
- 缺口量{cn_int(GRAND_GAP_QTY)}件、缺口金额{cn_money(GRAND_GAP_AMT)}元；最低月度覆盖率{pc6(MIN_CELL['cov'])}（{MIN_CELL['sku']} {MIN_CELL['month']}）。
- 新品铺货核查通过{CNT_LAUNCH['通过']}、超限{CNT_LAUNCH['超限']}；SK-11超限2,000件、SK-12超限2,000件。
- 春节停工损失产能{cn_int(CNY_LOSS_TOTAL)}件；SKU级判定停工致缺口{CNT_CNY_SKU['停工致缺口']}、缺口延续{CNT_CNY_SKU['缺口延续']}、转为偏紧{CNT_CNY_SKU['转为偏紧']}、影响可控{CNT_CNY_SKU['影响可控']}。
- 计划建议12条；公式{formula_count}个；OOXML缓存{cache_count}个；缓存回读误差{readback_err}；公式语义独立复算误差{semantic_err}。

## 产物清单

- attachments/：{ATT_NAMES[0]}、{ATT_NAMES[1]}、{ATT_NAMES[2]}、{ATT_NAMES[3]}、{ATT_NAMES[4]}
- deliverables/：{DEL_NAME}（9表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
os.makedirs(os.path.join(ROOT,"docs","tasks"),exist_ok=True)
with open(os.path.join(ROOT,"docs","tasks",TID+".md"),"w",encoding="utf-8") as fo:
    fo.write(DOC_MD)
print("TASK.md and docs/tasks written")

# ---------- 品牌禁词扫描（扫描器字面量变形，避免自命中） ----------
BANNED_TERMS=["朵"+"芽","Doo"+"ya","doo"+"ya","乐购"+"优品"]
def scan_banned_paths(paths):
    hits=[]
    for path in paths:
        if not os.path.exists(path): continue
        if path.endswith(".xlsx"):
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    if not (name.endswith(".xml") or name.endswith(".rels")): continue
                    text=z.read(name).decode("utf-8","ignore")
                    for term in BANNED_TERMS:
                        if term in text: hits.append((path,name,term))
        else:
            text=open(path,encoding="utf-8",errors="ignore").read()
            for term in BANNED_TERMS:
                if term in text: hits.append((path,None,term))
    return hits
scan_targets=[os.path.join(ATT,n) for n in ATT_NAMES]+[out,os.path.join(HERE,"spec.json"),os.path.join(HERE,"stats.json"),os.path.join(PKG,"TASK.md"),os.path.join(ROOT,"docs","tasks",TID+".md"),os.path.abspath(__file__)]
brand_hits=scan_banned_paths(scan_targets)
assert not brand_hits,brand_hits[:10]
stats["brand_scan"]={"targets":len(scan_targets),"hits":0,"terms_count":len(BANNED_TERMS)}
stats["task_md"]="TASK.md"
stats["task_doc"]=f"docs/tasks/{TID}.md"
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("brand scan clean; stats updated")
