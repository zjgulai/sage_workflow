#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037464601808682 成熟跨境市场月度税差核对（棉朵BloomBaby 18 SKU×4市场×4渠道）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037464601808682"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_LABEL = "2026-10"
REPORT_DATE = date(2026, 11, 5)
S2, S3, INDUSTRY = "零售税务管理工作流", "检查跨区域税务差异", "零售电商"
SKILL_DESC = "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。"
ROLES = "税务专员、税务经理、财务法务专员、合规专员、财务总监、税务代理对接人"
ABILITY = "检查跨区域税务差异 ||| 税后实收统一折算 ||| 含税税外口径区分 ||| 税差偏离率判定 ||| 毛利一致性复核 ||| 建议零售价测算 [5/6]"
QUALIFICATION = "9年跨境电商税务与财务法务复合经验，主导过母婴零售企业在成熟跨境市场的月度税差核对、平台代收税复核、含税与税外价盘口径治理、毛利一致性复核和建议零售价测算；熟悉美国销售税、英国VAT、德国VAT、澳大利亚GST的零售核对差异，能够把成交样本、平台结算、退款税额、汇率和履约成本转化为可审计、可复算的跨区域税差核对报告。"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

# ---------- 基础规则与主数据 ----------
DEV_WATCH, DEV_EXCEPTION = 0.02, 0.05
MARGIN_TOL, MARGIN_SPREAD_MAX = 0.04, 0.08
PRICE_SMALL, PRICE_LARGE = 0.02, 0.05
COLLECT_TOL = 0.005

def xr(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def q2(x): return xr(x, 2)
def q4(x): return xr(x, 4)
def q6(x): return xr(x, 6)
def fm(x): return f"{x:,.2f}"
def pc(x): return f"{x*100:.6f}%"

MARKETS = [
    {"code":"US","name":"美国","currency":"USD","tax_name":"销售税","rate":0.0825,"fx":7.12,"default_basis":"税外","logistics":18.00},
    {"code":"UK","name":"英国","currency":"GBP","tax_name":"VAT","rate":0.20,"fx":9.18,"default_basis":"含税","logistics":16.00},
    {"code":"DE","name":"德国","currency":"EUR","tax_name":"VAT","rate":0.19,"fx":7.86,"default_basis":"含税","logistics":15.00},
    {"code":"AU","name":"澳大利亚","currency":"AUD","tax_name":"GST","rate":0.10,"fx":4.73,"default_basis":"含税","logistics":20.00},
]
CHANNELS = [
    {"name":"天猫国际","service":12.00,"platform":True,"premium":0.005},
    {"name":"京东国际","service":10.00,"platform":True,"premium":0.000},
    {"name":"抖音跨境","service":14.00,"platform":True,"premium":0.012},
    {"name":"独立站","service":8.00,"platform":False,"premium":-0.008},
]
MARKET_PREMIUM = {"美国":0.000,"英国":0.010,"德国":0.005,"澳大利亚":0.015}
def basis_for(market, channel):
    if market == "美国": return "税外"
    if market == "英国": return "税外" if channel == "独立站" else "含税"
    if market == "德国": return "含税" if channel in ("天猫国际", "京东国际") else "税外"
    if market == "澳大利亚": return "含税" if channel == "天猫国际" else "税外"
    raise ValueError(market)

SKUS = [
    {"id":"MF-001","name":"婴幼儿配方奶粉1段800g","category":"奶粉","cost":112.00,"target_margin":0.34},
    {"id":"MF-002","name":"婴幼儿配方奶粉2段800g","category":"奶粉","cost":108.00,"target_margin":0.34},
    {"id":"MF-003","name":"幼儿配方奶粉3段900g","category":"奶粉","cost":98.00,"target_margin":0.34},
    {"id":"MF-004","name":"高钙成长奶粉4段700g","category":"奶粉","cost":88.00,"target_margin":0.35},
    {"id":"DP-001","name":"婴儿纸尿裤NB68片","category":"纸尿裤","cost":68.00,"target_margin":0.36},
    {"id":"DP-002","name":"婴儿纸尿裤S62片","category":"纸尿裤","cost":64.00,"target_margin":0.36},
    {"id":"DP-003","name":"婴儿纸尿裤M54片","category":"纸尿裤","cost":58.00,"target_margin":0.36},
    {"id":"DP-004","name":"婴儿拉拉裤L46片","category":"纸尿裤","cost":54.00,"target_margin":0.37},
    {"id":"WP-001","name":"婴儿手口湿巾80抽","category":"湿巾","cost":16.00,"target_margin":0.39},
    {"id":"WP-002","name":"婴儿柔湿巾240抽组合","category":"湿巾","cost":34.00,"target_margin":0.38},
    {"id":"WP-003","name":"便携湿巾20抽5包装","category":"湿巾","cost":13.00,"target_margin":0.40},
    {"id":"PC-001","name":"婴儿洗发沐浴露500ml","category":"洗护","cost":32.00,"target_margin":0.42},
    {"id":"PC-002","name":"婴儿润肤乳200ml","category":"洗护","cost":28.00,"target_margin":0.42},
    {"id":"PC-003","name":"婴儿护臀膏100g","category":"洗护","cost":22.00,"target_margin":0.43},
    {"id":"PC-004","name":"婴儿洗衣液1.2L","category":"洗护","cost":24.00,"target_margin":0.41},
    {"id":"FD-001","name":"PPSU奶瓶240ml","category":"喂养器具","cost":36.00,"target_margin":0.40},
    {"id":"FD-002","name":"硅胶辅食碗套装","category":"喂养器具","cost":30.00,"target_margin":0.40},
    {"id":"FD-003","name":"保温吸管杯300ml","category":"喂养器具","cost":42.00,"target_margin":0.39},
]
# 个别 SKU×市场 的成熟市场本月价盘扰动，用于形成可解释但不贴近阈值的偏离样本。
SKU_MARKET_ADJ = {
    ("MF-001","英国"):0.070, ("MF-001","澳大利亚"):0.088,
    ("MF-003","德国"):0.080, ("MF-004","美国"):-0.060,
    ("DP-001","美国"):-0.055, ("DP-001","德国"):0.065,
    ("DP-004","美国"):0.060, ("DP-004","澳大利亚"):0.075,
    ("WP-001","英国"):-0.085, ("WP-001","澳大利亚"):0.080,
    ("WP-003","英国"):0.080, ("WP-003","德国"):-0.065,
    ("PC-002","美国"):0.070, ("PC-002","德国"):-0.060,
    ("PC-004","澳大利亚"):-0.092, ("PC-004","英国"):0.060,
    ("FD-002","德国"):0.070, ("FD-003","澳大利亚"):-0.070,
    ("MF-002","美国"):-0.045, ("DP-002","英国"):0.032,
    ("WP-002","德国"):-0.042, ("PC-001","美国"):0.033,
    ("FD-001","英国"):-0.038, ("MF-004","德国"):0.034,
}
M_BY_NAME = {m["name"]:m for m in MARKETS}
C_BY_NAME = {c["name"]:c for c in CHANNELS}
SKU_BY_ID = {s["id"]:s for s in SKUS}

# ---------- 成交样本生成与实算 ----------
def net_unit_price(list_price, basis, rate):
    return q4(list_price / (1 + rate)) if basis == "含税" else q4(list_price)

def normalize_display_price(list_price, row_basis, default_basis, rate):
    if row_basis == default_basis: return q2(list_price)
    if row_basis == "含税" and default_basis == "税外": return q2(list_price / (1 + rate))
    if row_basis == "税外" and default_basis == "含税": return q2(list_price * (1 + rate))
    raise ValueError((row_basis, default_basis))

def calc_sample(row):
    rate, fx = row["tax_rate"], row["fx"]
    row["net_units"] = row["qty"] - row["refund_units"]
    row["unit_net_local"] = net_unit_price(row["list_price"], row["basis"], rate)
    row["pre_net_local"] = q2(row["unit_net_local"] * row["qty"])
    row["refund_net_local"] = q2(row["unit_net_local"] * row["refund_units"])
    row["product_net_local"] = q2(row["pre_net_local"] - row["refund_net_local"])
    row["pre_tax_local"] = q2(row["pre_net_local"] * rate)
    row["net_tax_local"] = q2(row["pre_tax_local"] - row["refund_tax"])
    row["platform_net_local"] = 0.0 if not row["platform"] else q2(max(row["platform_tax"] - row["refund_tax"], 0))
    row["seller_tax_local"] = q2(max(row["net_tax_local"] - row["platform_net_local"], 0))
    row["after_tax_local"] = q2(row["settlement_local"] - row["seller_tax_local"])
    row["after_tax_cny"] = q2(row["after_tax_local"] * fx)
    row["unit_after_cny"] = q4(row["after_tax_cny"] / max(row["net_units"], 1))
    row["weighted_cost_cny"] = q2(row["unit_cost_cny"] * row["net_units"])
    row["margin"] = q6((row["unit_after_cny"] - row["unit_cost_cny"]) / max(row["unit_after_cny"], 1))
    row["norm_price_local"] = normalize_display_price(row["list_price"], row["basis"], row["default_basis"], rate)
    row["weighted_norm_price"] = q2(row["norm_price_local"] * row["net_units"])
    expected_platform = row["net_tax_local"] if row["platform"] else 0.0
    row["collect_diff_local"] = 0.0 if not row["platform"] else q2(row["platform_net_local"] - expected_platform)
    row["collect_dev"] = 0.0 if not row["platform"] else q6(row["collect_diff_local"] / max(expected_platform, 1))
    return row

def make_samples():
    rows, n = [], 0
    for si, sku in enumerate(SKUS):
        for mi, market in enumerate(MARKETS):
            for ci, channel in enumerate(CHANNELS):
                n += 1
                basis = basis_for(market["name"], channel["name"])
                unit_cost = q2(sku["cost"] + market["logistics"] + channel["service"])
                noise = (((si * 11 + mi * 7 + ci * 3) % 9) - 4) / 400
                adj = MARKET_PREMIUM[market["name"]] + channel["premium"] + noise + SKU_MARKET_ADJ.get((sku["id"], market["name"]), 0.0)
                base_net_local = (unit_cost / (1 - sku["target_margin"])) / market["fx"]
                list_price = q2(base_net_local * (1 + adj) * ((1 + market["rate"]) if basis == "含税" else 1))
                qty = 42 + (si * 17 + mi * 13 + ci * 7) % 78
                refund_units = (si + 2 * mi + ci) % 5
                unit_net = net_unit_price(list_price, basis, market["rate"])
                pre_net = q2(unit_net * qty)
                pre_tax = q2(pre_net * market["rate"])
                refund_tax = q2(unit_net * refund_units * market["rate"])
                net_liability = q2(pre_tax - refund_tax)
                product_net = q2(pre_net - q2(unit_net * refund_units))
                ratio = 0.0
                if channel["platform"] and (si + mi * 4 + ci) % 19 == 0: ratio = -0.028
                elif channel["platform"] and (si * 2 + mi + ci) % 23 == 0: ratio = 0.016
                platform_tax = q2(pre_tax * (1 + ratio)) if channel["platform"] else 0.0
                base_cash = product_net + (net_liability if not channel["platform"] else 0.0)
                noise_ratio = (((si * 5 + mi * 3 + ci * 2) % 7) - 3) * 0.0004
                if (si + mi + ci) % 29 == 0: noise_ratio += 0.006
                if (si * 3 + mi + ci) % 31 == 0: noise_ratio -= 0.005
                settlement = q2(base_cash * (1 + noise_ratio))
                row = {
                    "sample_id":f"TX-{n:04d}","month":PERIOD_LABEL,
                    "day":date(2026,10,1+(si+mi*3+ci*5)%28),
                    "sku_id":sku["id"],"sku_name":sku["name"],"category":sku["category"],
                    "market":market["name"],"channel":channel["name"],"currency":market["currency"],
                    "basis":basis,"tax_rate":market["rate"],"fx":market["fx"],"list_price":list_price,
                    "qty":qty,"refund_units":refund_units,"platform":channel["platform"],
                    "platform_tax":platform_tax,"refund_tax":refund_tax,"settlement_local":settlement,
                    "unit_cost_cny":unit_cost,"default_basis":market["default_basis"],
                    "market_code":market["code"],"tax_name":market["tax_name"],
                }
                rows.append(calc_sample(row))
    return rows

SAMPLES = make_samples()
assert len(SAMPLES) == 18 * 4 * 4 == 288
assert all(r["net_units"] > 0 for r in SAMPLES)
assert all(r["settlement_local"] > 0 and r["after_tax_cny"] > 0 for r in SAMPLES)

# ---------- 区域、毛利与定价实算 ----------
def sumif_rows(rows, keyfunc, valuefunc):
    return sum((valuefunc(r) for r in rows if keyfunc(r)), 0.0)

def deviation_grade(x):
    if abs(x) <= DEV_WATCH: return "偏离正常"
    if abs(x) <= DEV_EXCEPTION: return "偏离关注"
    return "偏离异常"
def margin_grade(diff):
    if abs(diff) <= MARGIN_TOL: return "毛利一致"
    return "毛利偏低" if diff < 0 else "毛利偏高"
def price_action(gap):
    if abs(gap) <= PRICE_SMALL: return "维持现价"
    if gap >= PRICE_LARGE: return "上调价盘"
    if gap >= PRICE_SMALL: return "小幅上调"
    if gap <= -PRICE_LARGE: return "下调价盘"
    return "小幅下调"

REGIONS = []
for si, sku in enumerate(SKUS):
    sku_rows = [r for r in SAMPLES if r["sku_id"] == sku["id"]]
    sku_units = sum(r["net_units"] for r in sku_rows)
    sku_after = sum((r["after_tax_cny"] for r in sku_rows), 0.0)
    benchmark = q4(sku_after / max(sku_units, 1))
    margins = []
    for market in MARKETS:
        rows = [r for r in sku_rows if r["market"] == market["name"]]
        units = sum(r["net_units"] for r in rows)
        after = sum((r["after_tax_cny"] for r in rows), 0.0)
        unit_after = q4(after / max(units, 1))
        dev = q6((unit_after - benchmark) / max(benchmark, 1))
        grade = deviation_grade(dev)
        cost_weighted_sum = sum((r["weighted_cost_cny"] for r in rows), 0.0)
        weighted_cost = q4(cost_weighted_sum / max(units, 1))
        margin = q6((unit_after - weighted_cost) / max(unit_after, 1))
        margin_diff = q6(margin - sku["target_margin"])
        mgrade = margin_grade(margin_diff)
        norm_weighted_sum = sum((r["weighted_norm_price"] for r in rows), 0.0)
        current_price = q2(norm_weighted_sum / max(units, 1))
        target_net_cny = q4(weighted_cost / (1 - sku["target_margin"]))
        target_net_local = q4(target_net_cny / market["fx"])
        suggested = q2(target_net_local * (1 + market["rate"])) if market["default_basis"] == "含税" else q2(target_net_local)
        gap = q6((suggested - current_price) / max(current_price, 1))
        action = price_action(gap)
        rec = {
            "sku_id":sku["id"],"sku_name":sku["name"],"category":sku["category"],"market":market["name"],
            "units":units,"after_cny":after,"unit_after":unit_after,"benchmark":benchmark,
            "deviation":dev,"dev_grade":grade,"weighted_cost":weighted_cost,"margin":margin,
            "target_margin":sku["target_margin"],"margin_diff":margin_diff,"margin_grade":mgrade,
            "default_basis":market["default_basis"],"currency":market["currency"],"fx":market["fx"],"tax_rate":market["rate"],
            "target_net_cny":target_net_cny,"target_net_local":target_net_local,"suggested_price":suggested,
            "current_price":current_price,"price_gap":gap,"price_action":action,
            "inclusive_samples":sum(1 for r in rows if r["basis"] == "含税"),
            "exclusive_samples":sum(1 for r in rows if r["basis"] == "税外"),
        }
        margins.append(margin)
        REGIONS.append(rec)
    for rec in REGIONS[-4:]:
        rec["margin_spread"] = q6(max(margins) - min(margins))
        rec["margin_review"] = "需复核" if rec["margin_grade"] != "毛利一致" or rec["margin_spread"] > MARGIN_SPREAD_MAX else "一致通过"
        if rec["dev_grade"] == "偏离异常" or rec["margin_review"] == "需复核": rec["check_result"] = "重点核对"
        elif rec["dev_grade"] == "偏离关注" or rec["price_action"] != "维持现价": rec["check_result"] = "常规调整"
        else: rec["check_result"] = "通过"
        if rec["check_result"] == "重点核对":
            rec["owner"], rec["deadline"] = "税务经理+区域财务负责人", "5个工作日内"
            rec["advice"] = f'复核{rec["market"]}价盘、平台代收税与退款税额；优先确认含税/税外口径是否错用。'
        elif rec["price_action"] in ("上调价盘", "下调价盘"):
            rec["owner"], rec["deadline"] = "税务专员+定价经理", "下个价盘周期"
            rec["advice"] = f'按建议零售价{rec["suggested_price"]:.2f}{rec["currency"]}校准{rec["market"]}价盘，并复测税后实收。'
        elif rec["check_result"] == "常规调整":
            rec["owner"], rec["deadline"] = "税务专员", "10个工作日内"
            rec["advice"] = "纳入月度例行跟踪，复核渠道口径、汇率与退款税额入账一致性。"
        else:
            rec["owner"], rec["deadline"] = "税务专员", "月度归档"
            rec["advice"] = "通过月度核对，保留现有价盘与平台代收证据。"

assert len(REGIONS) == 18 * 4 == 72
CNT_DEV = Counter(r["dev_grade"] for r in REGIONS)
CNT_MARGIN = Counter(r["margin_grade"] for r in REGIONS)
CNT_REVIEW = Counter(r["margin_review"] for r in REGIONS)
CNT_PRICE = Counter(r["price_action"] for r in REGIONS)
CNT_CHECK = Counter(r["check_result"] for r in REGIONS)
assert sum(CNT_DEV.values()) == sum(CNT_MARGIN.values()) == sum(CNT_REVIEW.values()) == 72
assert sum(CNT_PRICE.values()) == sum(CNT_CHECK.values()) == 72
TOTAL_UNITS = sum(r["net_units"] for r in SAMPLES)
TOTAL_AFTER = sum((r["after_tax_cny"] for r in SAMPLES), 0.0)
TOTAL_WEIGHTED_COST = sum((r["weighted_cost_cny"] for r in SAMPLES), 0.0)
PLATFORM_ROWS = sum(1 for r in SAMPLES if r["platform"])
COLLECT_EXCEPTIONS = sum(1 for r in SAMPLES if r["platform"] and abs(r["collect_dev"]) > COLLECT_TOL)
# 离阈值的数值边界必须充分，避免容差判断歧义。
for r in REGIONS:
    if abs(abs(r["deviation"]) - DEV_WATCH) <= 0.0005: print("near deviation watch", r["sku_id"], r["market"], r["deviation"])
    if abs(abs(r["deviation"]) - DEV_EXCEPTION) <= 0.0005: print("near deviation exception", r["sku_id"], r["market"], r["deviation"])
    if abs(abs(r["margin_diff"]) - MARGIN_TOL) <= 0.0005: print("near margin tolerance", r["sku_id"], r["market"], r["margin_diff"])
    if abs(r["margin_spread"] - MARGIN_SPREAD_MAX) <= 0.0005: print("near spread limit", r["sku_id"], r["market"], r["margin_spread"])
print("samples=288 regions=72 units=", TOTAL_UNITS, "after_cny=", q2(TOTAL_AFTER))
print("deviation:", dict(CNT_DEV), "margin:", dict(CNT_MARGIN), "review:", dict(CNT_REVIEW))
print("price:", dict(CNT_PRICE), "check:", dict(CNT_CHECK), "collect_exceptions:", COLLECT_EXCEPTIONS)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, PCT6, INT, INTG = "0.00", "0.0000", "0.000000%", "#,##0", "0.000000"

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xcriterion(value, criteria):
    if isinstance(criteria, str):
        for op in (">=", "<=", "<>", ">", "<"):
            if criteria.startswith(op):
                try: target = float(criteria[len(op):])
                except ValueError: return False
                try: number = float(value)
                except (TypeError, ValueError): return False
                return {">=":number >= target, "<=":number <= target, "<>":number != target, ">":number > target, "<":number < target}[op]
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if xcriterion(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xcriterion(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    return eval_excel_expr(formula[1:].strip(), wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f"__L{len(literals)-1}__"
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace("$", ""); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr); expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals): expr = expr.replace(f"__L{i}__", literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack: raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)
    env = {"CELL":cell,"IF":lambda condition, yes, no: yes if condition else no,
        "AND":lambda *args: all(flatten(args)),"OR":lambda *args: any(flatten(args)),"ROUND":xr,
        "SUM":lambda *args: sum((float(v) for v in flatten(args)), 0.0),"COUNTIF":xcountif,"COUNTIFS":xcountifs,"SUMIFS":xsumifs,
        "COUNTA":lambda *args: sum(1 for v in flatten(args) if v not in (None, "")),
        "AVERAGE":lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        "MIN":lambda *args: min(flatten(args)),"MAX":lambda *args: max(flatten(args)),"ABS":abs}
    return eval(expr, {"__builtins__":{}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff != 0: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error, len(formulas)
def verify_cached_readback(path):
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), expected in EXPECT.items():
        got = wbv[sheet][coord].value
        if isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got))
        elif got != expected:
            errors.append((sheet, coord, expected, got))
    wbv.close()
    assert not errors, errors[:10]
    return len(EXPECT)

# ---------- attachments ----------
ATT_FILES = [
    "附件01_跨区域税差核对任务书与口径规则.xlsx",
    "附件02_SKU成本与价盘主数据.xlsx",
    "附件03_成熟市场税制渠道与汇率规则.xlsx",
    "附件04_2026年10月成交样本台账.xlsx",
    "附件05_税差判定与定价规则矩阵.xlsx",
]
DEL_FILE = "成熟跨境市场月度税差核对报告.xlsx"

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "核对任务书", f"{ENTITY} · 成熟跨境市场月度税差核对任务书", ["项目", "内容"], [
    ["核对主体", f"{COMPANY}（品牌：{ENTITY}）跨境业务"],
    ["核对场景", "成熟跨境市场月度税差核对：美国、英国、德国、澳大利亚4个成熟市场，天猫国际、京东国际、抖音跨境、独立站4个渠道"],
    ["核对期间", "2026-10成交样本；报告基准日2026-11-05"],
    ["核对对象", "奶粉、纸尿裤、湿巾、洗护、喂养器具5类18个核心SKU"],
    ["输出", DEL_FILE],
    ["平台能力选项数量/顺序以领取时为准", "本题按异常形态逐字使用完整能力串"]], [28, 110])
sheet_table(wb, "税后实收口径", f"{ENTITY} · 税后实收统一折算口径", ["口径项", "规则", "说明"], [
    ["去税单价", "含税标价：去税单价=标价÷(1+适用税率)；税外标价：去税单价=标价", "先区分含税/税外口径，再进入税额复算"],
    ["净销量", "净销量=销量-退款量", "退款量只冲减数量，不直接冲减币种金额"],
    ["商品净销售", "商品净销售=去税单价×销量-去税单价×退款量", "金额保留2位小数"],
    ["净应纳税额", "净应纳税额=退款前净销售×适用税率-退款税额", "退款税额以平台或商家退税凭证为准"],
    ["平台净代收", "平台渠道=MAX(平台代收税额-退款税额,0)；独立站=0", "平台代收责任由附件03矩阵定义"],
    ["商家补留税", "商家补留税=MAX(净应纳税额-平台净代收,0)", "平台少收或独立站自缴时形成商家补留税"],
    ["税后实收", "税后实收原币=结算实收-商家补留税；人民币税后实收=税后实收原币×汇率", "统一折算为人民币后跨区域比较"],
    ["单位税后实收", "人民币税后实收÷净销量", "单位金额保留4位小数"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位；单位金额4位；比率6位", "所有勾稽差必须为0"]], [18, 68, 72])
sheet_table(wb, "核对边界", f"{ENTITY} · 核对边界与不纳入事项", ["边界项", "说明"], [
    ["市场边界", "只覆盖美国、英国、德国、澳大利亚4个成熟市场；不评估新兴市场试价"],
    ["期间边界", "只覆盖2026-10月度成交样本；不做全年义务识别或申报"],
    ["税种边界", "只核对销售税/VAT/GST零售口径；不核对关税、所得税、转让定价"],
    ["渠道边界", "覆盖4个销售渠道；平台代收责任按附件03，不推断未提供渠道"],
    ["退款边界", "退款税额作为输入证据使用；不重新判定退款原因"],
    ["定价边界", "建议零售价是税差核对后的价盘校准建议，不是营销促销方案"]], [18, 110])
wb.save(os.path.join(ATT, ATT_FILES[0]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "SKU主数据", f"{ENTITY} · 18个核心SKU成本与目标毛利主数据",
    ["SKU ID", "商品名称", "类目", "单位产品成本CNY", "目标毛利率", "价盘角色"],
    [[s["id"], s["name"], s["category"], s["cost"], s["target_margin"], "成熟市场核心价盘"] for s in SKUS],
    [12, 30, 12, 18, 14, 20], {4:NUM2, 5:PCT6},
    ["单位产品成本为人民币口径，不含跨境物流与渠道履约成本；目标毛利率用于一致性复核与建议零售价测算。"])
sheet_table(wb, "类目毛利口径", f"{ENTITY} · 类目目标毛利率口径", ["类目", "目标毛利率口径", "复核容差"], [
    ["奶粉", "目标毛利率34%-35%，按SKU主数据执行", "±4个百分点"],
    ["纸尿裤", "目标毛利率36%-37%，按SKU主数据执行", "±4个百分点"],
    ["湿巾", "目标毛利率38%-40%，按SKU主数据执行", "±4个百分点"],
    ["洗护", "目标毛利率41%-43%，按SKU主数据执行", "±4个百分点"],
    ["喂养器具", "目标毛利率39%-40%，按SKU主数据执行", "±4个百分点"]], [14, 72, 18])
sheet_table(wb, "成本口径", f"{ENTITY} · 履约成本口径", ["成本项", "口径", "来源"], [
    ["产品成本", "SKU单位产品成本，人民币/件", "本附件SKU主数据"],
    ["市场物流成本", "成熟市场跨境物流分摊，人民币/件", "附件03市场规则"],
    ["渠道履约成本", "渠道服务与履约分摊，人民币/件", "附件03渠道规则"],
    ["单位履约成本", "产品成本+市场物流成本+渠道履约成本", "交付物逐样本复算"],
    ["实收毛利率", "(单位税后实收-单位履约成本)÷单位税后实收", "分母用MAX(单位税后实收,1)守卫"]], [18, 70, 42])
wb.save(os.path.join(ATT, ATT_FILES[1]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "市场税制与汇率", f"{ENTITY} · 成熟市场税制、默认口径与汇率",
    ["市场", "币种", "税种", "适用税率", "2026-10汇率CNY", "默认标价口径", "市场物流成本CNY/件"],
    [[m["name"], m["currency"], m["tax_name"], m["rate"], m["fx"], m["default_basis"], m["logistics"]] for m in MARKETS],
    [14, 10, 12, 12, 16, 14, 20], {4:PCT6, 5:NUM4, 7:NUM2},
    ["汇率为2026-10月度核对汇率；适用税率为本题零售核对口径，不代表完整税法适用意见。"])
matrix_rows = []
for m in MARKETS:
    for c in CHANNELS:
        matrix_rows.append([m["name"], c["name"], basis_for(m["name"], c["name"]), "是" if c["platform"] else "否", c["service"], c["premium"]])
sheet_table(wb, "渠道口径矩阵", f"{ENTITY} · 市场×渠道标价口径与代收责任矩阵",
    ["市场", "渠道", "样本标价口径", "平台代收标记", "渠道履约成本CNY/件", "渠道价盘系数"],
    matrix_rows, [14, 14, 14, 14, 20, 14], {5:NUM2, 6:PCT6},
    ["平台代收标记=是表示平台承担代收代缴；独立站为商家自缴。样本标价口径必须与附件04逐行一致。"])
sheet_table(wb, "税制口径说明", f"{ENTITY} · 成熟市场税制核对说明", ["项目", "说明"], [
    ["美国", "销售税按税外标价口径核对，平台渠道代收，独立站商家自缴"],
    ["英国", "VAT默认含税价盘；独立站样本保留税外标价，需要先统一口径"],
    ["德国", "VAT默认含税价盘；天猫国际/京东国际含税，抖音跨境/独立站税外"],
    ["澳大利亚", "GST默认含税价盘；天猫国际含税，其余渠道税外"],
    ["退款税额", "退款税额冲减净应纳税额；平台渠道先冲减平台代收税额"],
    ["汇率", "税后实收原币乘以2026-10汇率，统一折算人民币"]], [16, 110])
wb.save(os.path.join(ATT, ATT_FILES[2]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sample_headers = ["样本ID", "月份", "样本日期", "SKU ID", "商品名称", "类目", "市场", "渠道", "币种", "标价口径", "适用税率", "汇率CNY", "标价原币", "销量", "退款量", "平台代收标记", "平台代收税额原币", "退款税额原币", "结算实收原币"]
sample_rows = [[r["sample_id"], r["month"], r["day"], r["sku_id"], r["sku_name"], r["category"], r["market"], r["channel"], r["currency"], r["basis"], r["tax_rate"], r["fx"], r["list_price"], r["qty"], r["refund_units"], "是" if r["platform"] else "否", r["platform_tax"], r["refund_tax"], r["settlement_local"]] for r in SAMPLES]
sheet_table(wb, "成交样本明细", f"{ENTITY} · 2026-10成熟市场成交样本台账", sample_headers, sample_rows,
    [12, 10, 12, 12, 30, 12, 12, 12, 10, 12, 12, 12, 12, 10, 10, 14, 18, 16, 18],
    {3:"yyyy-mm-dd", 11:PCT6, 12:NUM4, 13:NUM2, 14:INT, 15:INT, 17:NUM2, 18:NUM2, 19:NUM2},
    ["288条样本=18个SKU×4个成熟市场×4个渠道；本表只含输入证据，不含税后实收、偏离率、毛利或建议零售价结果。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 成交样本字段口径", ["字段", "口径"], [
    ["标价原币", "消费者在样本渠道看到的月度成交价盘口径单价；含税/税外由标价口径字段标识"],
    ["销量/退款量", "月度成交样本聚合数量；净销量需由答题者计算"],
    ["平台代收税额原币", "平台渠道退款前代收税额；独立站为0"],
    ["退款税额原币", "退款量对应税额，冲减净应纳税额"],
    ["结算实收原币", "平台或独立站结算给商家的实收金额，尚未扣除商家补留税"],
    ["汇率CNY", "2026-10税后实收统一折算汇率"],
    ["结果字段禁令", "本附件不提供税后实收、偏离率、毛利率、建议零售价等结果数字"]], [20, 110])
wb.save(os.path.join(ATT, ATT_FILES[3]))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "偏离率判定矩阵", f"{ENTITY} · 区域税差偏离率判定矩阵", ["档位", "判定规则", "处置"], [
    ["偏离正常", "ABS(税差偏离率)≤2%", "月度归档，保留证据"],
    ["偏离关注", "2%<ABS(税差偏离率)≤5%", "常规调整，次月跟踪"],
    ["偏离异常", "ABS(税差偏离率)>5%", "重点核对价盘、税制口径与代收差异"]], [14, 52, 72])
sheet_table(wb, "毛利复核矩阵", f"{ENTITY} · 毛利一致性复核矩阵", ["判定", "规则", "说明"], [
    ["毛利一致", "ABS(实收毛利率-目标毛利率)≤4个百分点，且同SKU四市场毛利极差≤8个百分点", "通过一致性复核"],
    ["毛利偏低", "实收毛利率-目标毛利率<-4个百分点", "复核成本、税后实收与平台补留税"],
    ["毛利偏高", "实收毛利率-目标毛利率>4个百分点", "复核价盘是否偏离目标或税率口径是否错用"],
    ["需复核", "毛利判定非一致，或同SKU四市场毛利极差>8个百分点", "触发跨区域一致性复核"]], [14, 72, 60])
sheet_table(wb, "定价规则矩阵", f"{ENTITY} · 建议零售价测算与调价动作矩阵", ["动作", "判定规则", "责任岗位", "时限"], [
    ["维持现价", "ABS(调价幅度)≤2%", "税务专员", "月度归档"],
    ["小幅上调", "2%<调价幅度<5%", "税务专员+定价经理", "下个价盘周期"],
    ["上调价盘", "调价幅度≥5%", "税务经理+定价经理", "5个工作日内"],
    ["小幅下调", "-5%<调价幅度<-2%", "税务专员+定价经理", "下个价盘周期"],
    ["下调价盘", "调价幅度≤-5%", "税务经理+定价经理", "5个工作日内"]], [14, 52, 28, 18])
sheet_table(wb, "复算公式契约", f"{ENTITY} · 税差核对复算公式契约", ["输出", "公式契约"], [
    ["税后实收原币", "结算实收-MAX(净应纳税额-平台净代收,0)"],
    ["人民币税后实收", "税后实收原币×汇率"],
    ["市场单位税后实收", "市场人民币税后实收合计÷市场净销量合计"],
    ["四市场基准", "同SKU四市场人民币税后实收合计÷四市场净销量合计"],
    ["税差偏离率", "(市场单位税后实收-四市场基准)÷MAX(四市场基准,1)"],
    ["实收毛利率", "(单位税后实收-单位履约成本)÷MAX(单位税后实收,1)"],
    ["目标单位税后实收", "加权履约成本÷(1-目标毛利率)"],
    ["建议零售价", "目标税后实收原币；默认含税口径市场乘以(1+税率)，税外口径市场不乘"],
    ["调价幅度", "(建议零售价-当前加权折算标价)÷MAX(当前加权折算标价,1)"]], [24, 110])
wb.save(os.path.join(ATT, ATT_FILES[4]))
print("attachments saved", len(ATT_FILES))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "核对结论总览"
ws.cell(1, 1, f"{ENTITY} · 成熟跨境市场月度税差核对报告").font = TF; ws.merge_cells("A1:C1")
params = [
    (3, "偏离关注阈值", DEV_WATCH, PCT6), (4, "偏离异常阈值", DEV_EXCEPTION, PCT6),
    (5, "毛利复核容差", MARGIN_TOL, PCT6), (6, "毛利极差上限", MARGIN_SPREAD_MAX, PCT6),
    (7, "调价小幅阈值", PRICE_SMALL, PCT6), (8, "调价大幅阈值", PRICE_LARGE, PCT6),
    (9, "平台代收差异容差", COLLECT_TOL, PCT6),
]
for row, label, val, fmt in params:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
put(ws, 10, 1, "核对期间", bold=True); put(ws, 10, 2, PERIOD_LABEL)
put(ws, 11, 1, "报告基准日", bold=True); put(ws, 11, 2, REPORT_DATE, fmt="yyyy-mm-dd")
for j, h in enumerate(["模块", "结果", "依据"], 1): put(ws, 13, j, h, bold=True, fill=HDR)
SMP = "'样本税后实收复算'"; REG = "'区域税差判定'"; MAR = "'毛利一致性复核'"; PRC = "'建议零售价测算'"; SRC = "'核对说明'"
overview = [
    ["SKU覆盖数", (f"=COUNTA({SRC}!A7:A24)", len(SKUS)), "18个核心SKU"],
    ["成熟市场覆盖数", (f"=COUNTA({SRC}!A29:A32)", len(MARKETS)), "美国/英国/德国/澳大利亚"],
    ["销售渠道覆盖数", (f"=COUNTA({SRC}!A37:A40)", len(CHANNELS)), "4个销售渠道"],
    ["成交样本行数", (f"=COUNTA({SMP}!A4:A291)", len(SAMPLES)), "18×4×4"],
    ["区域核对组合", (f"=COUNTA({REG}!A4:A75)", len(REGIONS)), "18 SKU×4市场"],
    ["净销量合计", (f"=SUM({SMP}!N4:N291)", TOTAL_UNITS), "销量扣退款量"],
    ["税后实收人民币合计", (f"=SUM({SMP}!AA4:AA291)", TOTAL_AFTER), "统一折算人民币"],
    ["偏离正常", (f'=COUNTIF({REG}!J4:J75,"偏离正常")', CNT_DEV["偏离正常"]), "ABS偏离率≤2%"],
    ["偏离关注", (f'=COUNTIF({REG}!J4:J75,"偏离关注")', CNT_DEV["偏离关注"]), "2%<ABS偏离率≤5%"],
    ["偏离异常", (f'=COUNTIF({REG}!J4:J75,"偏离异常")', CNT_DEV["偏离异常"]), "ABS偏离率>5%"],
    ["毛利一致", (f'=COUNTIF({MAR}!K4:K75,"毛利一致")', CNT_MARGIN["毛利一致"]), "目标毛利±4pp"],
    ["毛利偏低", (f'=COUNTIF({MAR}!K4:K75,"毛利偏低")', CNT_MARGIN["毛利偏低"]), "低于目标毛利容差"],
    ["毛利偏高", (f'=COUNTIF({MAR}!K4:K75,"毛利偏高")', CNT_MARGIN["毛利偏高"]), "高于目标毛利容差"],
    ["毛利一致通过", (f'=COUNTIF({MAR}!M4:M75,"一致通过")', CNT_REVIEW["一致通过"]), "同时满足毛利与极差"],
    ["毛利需复核", (f'=COUNTIF({MAR}!M4:M75,"需复核")', CNT_REVIEW["需复核"]), "触发复核"],
    ["维持现价", (f'=COUNTIF({PRC}!P4:P75,"维持现价")', CNT_PRICE["维持现价"]), "定价动作"],
    ["小幅上调", (f'=COUNTIF({PRC}!P4:P75,"小幅上调")', CNT_PRICE["小幅上调"]), "定价动作"],
    ["上调价盘", (f'=COUNTIF({PRC}!P4:P75,"上调价盘")', CNT_PRICE["上调价盘"]), "定价动作"],
    ["小幅下调", (f'=COUNTIF({PRC}!P4:P75,"小幅下调")', CNT_PRICE["小幅下调"]), "定价动作"],
    ["下调价盘", (f'=COUNTIF({PRC}!P4:P75,"下调价盘")', CNT_PRICE["下调价盘"]), "定价动作"],
    ["核对通过", (f'=COUNTIF({REG}!M4:M75,"通过")', CNT_CHECK["通过"]), "综合核对结论"],
    ["常规调整", (f'=COUNTIF({REG}!M4:M75,"常规调整")', CNT_CHECK["常规调整"]), "综合核对结论"],
    ["重点核对", (f'=COUNTIF({REG}!M4:M75,"重点核对")', CNT_CHECK["重点核对"]), "综合核对结论"],
    ["平台代收差异异常样本", (f'=COUNTIF({SMP}!AI4:AI291,">0.005")+COUNTIF({SMP}!AI4:AI291,"<-0.005")', COLLECT_EXCEPTIONS), "平台渠道代收差异率绝对值>0.5%"],
]
for i, row in enumerate(overview, 14):
    for j, v in enumerate(row, 1):
        fmt = NUM2 if j == 2 and i == 20 else (PCT6 if j == 2 and i in () else (INT if j == 2 else None))
        put(ws, i, j, v, fmt=fmt)
autowidth(ws, [26, 20, 58]); wrap_all(ws, 1)

# 样本税后实收复算
ws = wb.create_sheet("样本税后实收复算")
sh = ["样本ID", "SKU ID", "商品名称", "类目", "市场", "渠道", "币种", "标价口径", "税率", "汇率", "标价原币", "销量", "退款量", "净销量", "平台代收税额", "退款税额", "结算实收", "去税单价", "售前净销售额", "退款净额", "商品净销售额", "退款前应纳额", "净应纳税额", "平台净代收", "商家补留税", "税后实收原币", "税后实收人民币", "单位税后实收人民币", "单位履约成本人民币", "加权成本额", "实收毛利率", "市场口径折算标价", "加权折算标价", "平台代收差异", "代收差异率"]
ws.cell(1, 1, f"{ENTITY} · 2026-10成交样本税后实收统一折算").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sh))
for j, h in enumerate(sh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for i, r in enumerate(SAMPLES):
    row = 4 + i
    vals = [r["sample_id"], r["sku_id"], r["sku_name"], r["category"], r["market"], r["channel"], r["currency"], r["basis"], r["tax_rate"], r["fx"], r["list_price"], r["qty"], r["refund_units"],
        (f"=L{row}-M{row}", r["net_units"]), r["platform_tax"], r["refund_tax"], r["settlement_local"],
        (f'=IF(H{row}="含税",ROUND(K{row}/(1+I{row}),4),ROUND(K{row},4))', r["unit_net_local"]),
        (f"=ROUND(R{row}*L{row},2)", r["pre_net_local"]),
        (f"=ROUND(R{row}*M{row},2)", r["refund_net_local"]),
        (f"=ROUND(S{row}-T{row},2)", r["product_net_local"]),
        (f"=ROUND(S{row}*I{row},2)", r["pre_tax_local"]),
        (f"=ROUND(V{row}-P{row},2)", r["net_tax_local"]),
        (f'=IF(F{row}="独立站",0,ROUND(MAX(O{row}-P{row},0),2))', r["platform_net_local"]),
        (f"=ROUND(MAX(W{row}-X{row},0),2)", r["seller_tax_local"]),
        (f"=ROUND(Q{row}-Y{row},2)", r["after_tax_local"]),
        (f"=ROUND(Z{row}*J{row},2)", r["after_tax_cny"]),
        (f"=ROUND(AA{row}/MAX(N{row},1),4)", r["unit_after_cny"]),
        r["unit_cost_cny"],
        (f"=ROUND(AC{row}*N{row},2)", r["weighted_cost_cny"]),
        (f"=ROUND((AB{row}-AC{row})/MAX(AB{row},1),6)", r["margin"]),
        (f'=IF(H{row}="含税",IF(E{row}="美国",ROUND(K{row}/(1+I{row}),2),ROUND(K{row},2)),IF(E{row}="美国",ROUND(K{row},2),ROUND(K{row}*(1+I{row}),2)))', r["norm_price_local"]),
        (f"=ROUND(AF{row}*N{row},2)", r["weighted_norm_price"]),
        (f'=IF(F{row}="独立站",0,ROUND(X{row}-W{row},2))', r["collect_diff_local"]),
        (f'=IF(F{row}="独立站",0,ROUND(AH{row}/MAX(W{row},1),6))', r["collect_dev"])]
    fmts = {9:PCT6,10:NUM4,11:NUM2,12:INT,13:INT,14:INT,15:NUM2,16:NUM2,17:NUM2,18:NUM4,19:NUM2,20:NUM2,21:NUM2,22:NUM2,23:NUM2,24:NUM2,25:NUM2,26:NUM2,27:NUM2,28:NUM4,29:NUM2,30:NUM2,31:PCT6,32:NUM2,33:NUM2,34:NUM2,35:PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12,12,28,10,10,12,8,10,10,10,12,9,9,9,14,12,14,12,14,12,14,14,14,14,14,14,16,18,18,14,14,16,14,14,12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 区域税差判定
ws = wb.create_sheet("区域税差判定")
rh = ["SKU ID", "商品名称", "类目", "市场", "净销量", "税后实收人民币", "单位税后实收人民币", "四市场基准单位实收", "税差偏离率", "偏离档位", "含税样本数", "税外样本数", "核对结论"]
ws.cell(1, 1, f"{ENTITY} · 18 SKU×4成熟市场区域税差判定").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rh))
for j, h in enumerate(rh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
for i, rec in enumerate(REGIONS):
    row = 4 + i
    vals = [rec["sku_id"], rec["sku_name"], rec["category"], rec["market"],
        (f"=SUMIFS({SMP}!$N$4:$N$291,{SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row})", rec["units"]),
        (f"=SUMIFS({SMP}!$AA$4:$AA$291,{SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row})", rec["after_cny"]),
        (f"=ROUND(F{row}/MAX(E{row},1),4)", rec["unit_after"]),
        (f"=ROUND(SUMIFS({SMP}!$AA$4:$AA$291,{SMP}!$B$4:$B$291,$A{row})/MAX(SUMIFS({SMP}!$N$4:$N$291,{SMP}!$B$4:$B$291,$A{row}),1),4)", rec["benchmark"]),
        (f"=ROUND((G{row}-H{row})/MAX(H{row},1),6)", rec["deviation"]),
        (f'=IF(ABS(I{row})<=\'核对结论总览\'!$B$3,"偏离正常",IF(ABS(I{row})<=\'核对结论总览\'!$B$4,"偏离关注","偏离异常"))', rec["dev_grade"]),
        (f'=COUNTIFS({SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row},{SMP}!$H$4:$H$291,"含税")', rec["inclusive_samples"]),
        (f'=COUNTIFS({SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row},{SMP}!$H$4:$H$291,"税外")', rec["exclusive_samples"]),
        (f'=IF(OR(J{row}="偏离异常",\'毛利一致性复核\'!M{row}="需复核"),"重点核对",IF(OR(J{row}="偏离关注",\'建议零售价测算\'!P{row}<>"维持现价"),"常规调整","通过"))', rec["check_result"])]
    fmts = {5:INT,6:NUM2,7:NUM4,8:NUM4,9:PCT6,11:INT,12:INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12,28,10,12,10,16,18,18,14,12,12,12,12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 毛利一致性复核
ws = wb.create_sheet("毛利一致性复核")
mh = ["SKU ID", "商品名称", "类目", "市场", "净销量", "单位税后实收人民币", "加权履约成本人民币", "实收毛利率", "目标毛利率", "毛利偏差", "毛利判定", "区域毛利极差", "一致性结论", "复核重点"]
ws.cell(1, 1, f"{ENTITY} · 毛利一致性复核").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
for i, rec in enumerate(REGIONS):
    row = 4 + i; block_start = 4 + (i // 4) * 4; block_end = block_start + 3
    vals = [rec["sku_id"], rec["sku_name"], rec["category"], rec["market"],
        (f"='区域税差判定'!E{row}", rec["units"]),
        (f"='区域税差判定'!G{row}", rec["unit_after"]),
        (f"=ROUND(SUMIFS({SMP}!$AD$4:$AD$291,{SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row})/MAX(E{row},1),4)", rec["weighted_cost"]),
        (f"=ROUND((F{row}-G{row})/MAX(F{row},1),6)", rec["margin"]),
        rec["target_margin"],
        (f"=ROUND(H{row}-I{row},6)", rec["margin_diff"]),
        (f'=IF(ABS(J{row})<=\'核对结论总览\'!$B$5,"毛利一致",IF(J{row}<0,"毛利偏低","毛利偏高"))', rec["margin_grade"]),
        (f"=ROUND(MAX($H${block_start}:$H${block_end})-MIN($H${block_start}:$H${block_end}),6)", rec["margin_spread"]),
        (f'=IF(OR(K{row}<>"毛利一致",L{row}>\'核对结论总览\'!$B$6),"需复核","一致通过")', rec["margin_review"]),
        "成本、税后实收、平台补留税" if rec["margin_review"] == "需复核" else "月度归档"]
    fmts = {5:INT,6:NUM4,7:NUM4,8:PCT6,9:PCT6,10:PCT6,12:PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12,28,10,12,10,18,18,14,14,14,12,14,14,34]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 建议零售价测算
ws = wb.create_sheet("建议零售价测算")
ph = ["SKU ID", "商品名称", "类目", "市场", "市场默认口径", "币种", "汇率", "税率", "加权履约成本人民币", "目标毛利率", "目标单位税后实收人民币", "目标税后实收原币", "建议零售价", "当前加权折算标价", "调价幅度", "定价动作", "责任岗位", "完成时限", "处置建议"]
ws.cell(1, 1, f"{ENTITY} · 建议零售价测算与价盘调整").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for i, rec in enumerate(REGIONS):
    row = 4 + i
    vals = [rec["sku_id"], rec["sku_name"], rec["category"], rec["market"], rec["default_basis"], rec["currency"], rec["fx"], rec["tax_rate"],
        (f"='毛利一致性复核'!G{row}", rec["weighted_cost"]),
        (f"='毛利一致性复核'!I{row}", rec["target_margin"]),
        (f"=ROUND(I{row}/(1-J{row}),4)", rec["target_net_cny"]),
        (f"=ROUND(K{row}/G{row},4)", rec["target_net_local"]),
        (f'=IF(E{row}="含税",ROUND(L{row}*(1+H{row}),2),ROUND(L{row},2))', rec["suggested_price"]),
        (f"=ROUND(SUMIFS({SMP}!$AG$4:$AG$291,{SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row})/MAX(SUMIFS({SMP}!$N$4:$N$291,{SMP}!$B$4:$B$291,$A{row},{SMP}!$E$4:$E$291,$D{row}),1),2)", rec["current_price"]),
        (f"=ROUND((M{row}-N{row})/MAX(N{row},1),6)", rec["price_gap"]),
        (f'=IF(ABS(O{row})<=\'核对结论总览\'!$B$7,"维持现价",IF(O{row}>=\'核对结论总览\'!$B$8,"上调价盘",IF(O{row}>\'核对结论总览\'!$B$7,"小幅上调",IF(O{row}<0-\'核对结论总览\'!$B$8,"下调价盘","小幅下调"))))', rec["price_action"]),
        (f'=IF(OR(P{row}="上调价盘",P{row}="下调价盘"),"税务经理+定价经理",IF(P{row}="维持现价","税务专员","税务专员+定价经理"))', "税务经理+定价经理" if rec["price_action"] in ("上调价盘", "下调价盘") else ("税务专员" if rec["price_action"] == "维持现价" else "税务专员+定价经理")),
        (f'=IF(OR(P{row}="上调价盘",P{row}="下调价盘"),"5个工作日内",IF(P{row}="维持现价","月度归档","下个价盘周期"))', "5个工作日内" if rec["price_action"] in ("上调价盘", "下调价盘") else ("月度归档" if rec["price_action"] == "维持现价" else "下个价盘周期")),
        rec["advice"]]
    fmts = {7:NUM4,8:PCT6,9:NUM4,10:PCT6,11:NUM4,12:NUM4,13:NUM2,14:NUM2,15:PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12,28,10,12,14,8,10,10,18,14,20,18,14,18,14,12,24,16,72]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 核对说明
ws = wb.create_sheet("核对说明")
ws.cell(1, 1, f"{ENTITY} · 核对说明与主数据快照").font = TF; ws.merge_cells("A1:H1")
ws.cell(3, 1, "本表保存SKU成本、市场税制、渠道履约三类主数据。样本输入证据见附件04；计算过程见样本税后实收复算、区域税差判定、毛利一致性复核与建议零售价测算。").font = NF
ws.merge_cells("A3:H3"); ws.row_dimensions[3].height = 30
ws.cell(5, 1, "SKU成本与目标毛利快照").font = HF
for j, h in enumerate(["SKU ID", "商品名称", "类目", "单位产品成本CNY", "目标毛利率"], 1): put(ws, 6, j, h, bold=True, fill=HDR)
for i, s in enumerate(SKUS, 7):
    for j, v in enumerate([s["id"], s["name"], s["category"], s["cost"], s["target_margin"]], 1): put(ws, i, j, v, fmt=NUM2 if j == 4 else PCT6 if j == 5 else None)
ws.cell(27, 1, "市场税制与汇率快照").font = HF
for j, h in enumerate(["市场", "币种", "税种", "税率", "汇率CNY", "默认口径", "物流成本CNY/件"], 1): put(ws, 28, j, h, bold=True, fill=HDR)
for i, m in enumerate(MARKETS, 29):
    for j, v in enumerate([m["name"], m["currency"], m["tax_name"], m["rate"], m["fx"], m["default_basis"], m["logistics"]], 1): put(ws, i, j, v, fmt=PCT6 if j == 4 else NUM4 if j == 5 else NUM2 if j == 7 else None)
ws.cell(35, 1, "渠道履约与代收责任快照").font = HF
for j, h in enumerate(["渠道", "渠道履约成本CNY/件", "平台代收标记", "渠道价盘系数"], 1): put(ws, 36, j, h, bold=True, fill=HDR)
for i, c in enumerate(CHANNELS, 37):
    for j, v in enumerate([c["name"], c["service"], "是" if c["platform"] else "否", c["premium"]], 1): put(ws, i, j, v, fmt=NUM2 if j == 2 else PCT6 if j == 4 else None)
notes = [
    "税后实收口径：结算实收-商家补留税；商家补留税=MAX(净应纳税额-平台净代收,0)。",
    "含税/税外口径：含税标价先除以(1+税率)还原去税单价，税外标价直接作为去税单价。",
    "区域税差偏离率：市场单位税后实收相对同SKU四市场加权基准的偏离；≤2%正常、≤5%关注、>5%异常。",
    "毛利一致性：实收毛利率与SKU目标毛利率偏差±4pp内且同SKU四市场极差≤8pp为通过。",
    "建议零售价：目标税后实收按汇率折算原币，默认含税市场乘以(1+税率)，默认税外市场不乘。",
]
for k, n in enumerate(notes, 43):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=7)
autowidth(ws, [14, 30, 12, 18, 14, 14, 18, 14]); wrap_all(ws, 1)

# 统计与核验
ws = wb.create_sheet("统计与核验")
ws.cell(1, 1, f"{ENTITY} · 统计闭合与核验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
regional_after = sum((r["after_cny"] for r in REGIONS), 0.0)
regional_units = sum(r["units"] for r in REGIONS)
checks = [
    ("成交样本行数", f"=COUNTA({SMP}!A4:A291)", len(SAMPLES), "=18*4*4", len(SAMPLES), INT, "18 SKU×4市场×4渠道"),
    ("区域核对行数", f"=COUNTA({REG}!A4:A75)", len(REGIONS), "=18*4", len(REGIONS), INT, "18 SKU×4市场"),
    ("毛利复核行数", f"=COUNTA({MAR}!A4:A75)", len(REGIONS), "=18*4", len(REGIONS), INT, "与区域核对一致"),
    ("定价测算行数", f"=COUNTA({PRC}!A4:A75)", len(REGIONS), "=18*4", len(REGIONS), INT, "与区域核对一致"),
    ("净销量闭合", f"=SUM({SMP}!N4:N291)", TOTAL_UNITS, f"=SUM({REG}!E4:E75)", regional_units, INT, "样本净销量=区域净销量"),
    ("税后实收金额勾稽", f"=SUM({SMP}!AA4:AA291)", TOTAL_AFTER, f"=SUM({REG}!F4:F75)", regional_after, NUM2, "样本人民币税后实收=区域汇总，差=0"),
    ("偏离档位计数闭合", f'=COUNTIF({REG}!J4:J75,"偏离正常")+COUNTIF({REG}!J4:J75,"偏离关注")+COUNTIF({REG}!J4:J75,"偏离异常")', len(REGIONS), "=72", len(REGIONS), INT, "三档互斥"),
    ("毛利判定计数闭合", f'=COUNTIF({MAR}!K4:K75,"毛利一致")+COUNTIF({MAR}!K4:K75,"毛利偏低")+COUNTIF({MAR}!K4:K75,"毛利偏高")', len(REGIONS), "=72", len(REGIONS), INT, "三档互斥"),
    ("定价动作计数闭合", f'=COUNTIF({PRC}!P4:P75,"维持现价")+COUNTIF({PRC}!P4:P75,"小幅上调")+COUNTIF({PRC}!P4:P75,"上调价盘")+COUNTIF({PRC}!P4:P75,"小幅下调")+COUNTIF({PRC}!P4:P75,"下调价盘")', len(REGIONS), "=72", len(REGIONS), INT, "五档互斥"),
    ("核对结论计数闭合", f'=COUNTIF({REG}!M4:M75,"通过")+COUNTIF({REG}!M4:M75,"常规调整")+COUNTIF({REG}!M4:M75,"重点核对")', len(REGIONS), "=72", len(REGIONS), INT, "三档互斥"),
]
for row, (name, lf, lv, rf, rv, fmt, note) in enumerate(checks, 4):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=fmt); put(ws, row, 3, (rf, rv), fmt=fmt)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=NUM2)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过")); put(ws, row, 6, note)
for k, n in enumerate([
    "计数闭合：288=18×4×4；72=18×4；偏离、毛利、定价、核对结论各分布合计均等于72。",
    "金额勾稽：样本级人民币税后实收合计必须等于区域汇总合计，差异为0.00。",
    "退款税额只冲减净应纳税额，不重复冲减商品净销售；平台净代收与商家补留税分列。",
    "分母保护：单位实收、偏离率、毛利率、调价幅度均使用MAX(分母,1)守卫。",
], 17):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws, [24, 18, 18, 12, 10, 64]); wrap_all(ws, 1); ws.freeze_panes = "A4"

semantic_error, formula_count = validate_formula_semantics(wb)
out = os.path.join(DEL, DEL_FILE)
save_cached(wb, out)
cached_count = verify_cached_readback(out)
print("saved", out, "formulas=", formula_count, "cached=", cached_count, "semantic_error=", semantic_error)

# ---------- spec / TASK / docs / stats ----------
BASIS_CNT = Counter(r["basis"] for r in SAMPLES)
PLATFORM_CNT = Counter("平台代收" if r["platform"] else "商家自缴" for r in SAMPLES)
OVERALL_MARGIN = q6((TOTAL_AFTER - TOTAL_WEIGHTED_COST) / max(TOTAL_AFTER, 1))
TOP_DEV = sorted(REGIONS, key=lambda x: abs(x["deviation"]), reverse=True)[:6]
TOP_DEV_TEXT = "；".join(f'{r["sku_id"]} {r["market"]}{pc(r["deviation"])}' for r in TOP_DEV)
LOW_MARGIN = sorted([r for r in REGIONS if r["margin_grade"] == "毛利偏低"], key=lambda x: x["margin_diff"])
HIGH_MARGIN = sorted([r for r in REGIONS if r["margin_grade"] == "毛利偏高"], key=lambda x: x["margin_diff"], reverse=True)
LOW_MARGIN_TEXT = "；".join(f'{r["sku_id"]} {r["market"]}{pc(r["margin_diff"])}' for r in LOW_MARGIN) or "无"
HIGH_MARGIN_TEXT = "；".join(f'{r["sku_id"]} {r["market"]}{pc(r["margin_diff"])}' for r in HIGH_MARGIN[:5]) or "无"
LARGE_UP = [r for r in REGIONS if r["price_action"] == "上调价盘"]
LARGE_DOWN = [r for r in REGIONS if r["price_action"] == "下调价盘"]
UP_TEXT = "；".join(f'{r["sku_id"]} {r["market"]}{pc(r["price_gap"])}' for r in LARGE_UP[:5]) or "无"
DOWN_TEXT = "；".join(f'{r["sku_id"]} {r["market"]}{pc(r["price_gap"])}' for r in LARGE_DOWN[:5]) or "无"
COLLECT_ROWS = sorted([r for r in SAMPLES if r["platform"] and abs(r["collect_dev"]) > COLLECT_TOL], key=lambda x: abs(x["collect_dev"]), reverse=True)
COLLECT_TEXT = "；".join(f'{r["sample_id"]} {r["sku_id"]}/{r["market"]}/{r["channel"]}{pc(r["collect_dev"])}' for r in COLLECT_ROWS[:5])

prompt = f"""你是{ENTITY}税务专员。{COMPANY}跨境事业部已完成2026-10月结，需对奶粉、纸尿裤、湿巾、洗护、喂养器具5类18个核心SKU在美国、英国、德国、澳大利亚4个成熟市场、天猫国际/京东国际/抖音跨境/独立站4个销售渠道的成交样本开展月度跨区域税差核对，输出《{DEL_FILE}》，供税务例会、价盘校准与平台代收复核使用。

现提供：附件01跨区域税差核对任务书与口径规则（税后实收、含税/税外、平台代收、退款税额、汇率折算与核对边界）；附件02SKU成本与价盘主数据（18个SKU单位产品成本与目标毛利率）；附件03成熟市场税制渠道与汇率规则（4市场税种、税率、币种、汇率、默认口径、16组市场×渠道规则）；附件04 2026年10月成交样本台账（288条样本，含币种、标价、含税/税外口径、适用税率、平台代收税额、退款税额、汇率、结算实收）；附件05税差判定与定价规则矩阵（偏离率、毛利复核、建议零售价与调价动作规则）。

请完成：①按样本逐行区分含税/税外标价口径，计算去税单价、净销量、退款前后税额、平台净代收、商家补留税，并将税后实收统一折算为人民币；②按18 SKU×4市场聚合72个区域组合，计算市场单位税后实收、同SKU四市场加权基准与税差偏离率，按≤2%正常、≤5%关注、>5%异常分档；③核对平台代收税额与退款税额，识别平台代收差异异常样本，不得把独立站误作平台代收；④按产品成本、市场物流成本、渠道履约成本复核实收毛利率，目标毛利偏差±4个百分点且同SKU四市场毛利极差≤8个百分点为一致；⑤按目标毛利、汇率与市场默认标价口径测算建议零售价，比较当前加权折算标价并输出调价动作；⑥完成计数闭合、金额勾稽与异常处置建议，金额勾稽差必须为0。所有金额保留2位小数，单位金额保留4位小数，比率保留6位小数，公式必须真实可复算。"""

steps = [
    "锁定口径与证据：读取附件01/03的税后实收、含税/税外、平台代收、退款税额、汇率和核对边界规则，核对附件04的288条成交样本是否覆盖18 SKU×4成熟市场×4渠道。",
    "统一折算税后实收：逐样本区分含税与税外标价，计算去税单价、净销量、商品净销售、净应纳税额、平台净代收、商家补留税，再将税后实收原币按月度汇率折算人民币。",
    "判定区域税差偏离：按SKU×市场聚合72个组合，计算市场单位税后实收与同SKU四市场加权基准，输出偏离率和偏离正常/关注/异常三档。",
    "复核平台代收与毛利一致性：区分平台代收渠道与独立站自缴，核对代收差异；按产品成本、市场物流、渠道履约成本计算实收毛利率，复核目标偏差与四市场极差。",
    "测算建议零售价：以加权履约成本和目标毛利率推导目标税后实收，按汇率、税率与市场默认口径折算建议零售价，比较当前加权折算标价并输出调价动作。",
    "闭合统计并输出处置：复核288条样本、72个区域组合、各分布计数与金额勾稽，形成重点核对、常规调整、通过三类结论及责任时限。",
]

golden = f"""《成熟跨境市场月度税差核对报告》目标结论
（{ENTITY} · 2026-10成熟跨境市场 · 报告基准日2026-11-05）

一、总体结论
本次核对覆盖18个核心SKU、美国/英国/德国/澳大利亚4个成熟市场、4个销售渠道，成交样本288条=18×4×4；区域核对组合72个=18×4。净销量合计{TOTAL_UNITS:,}件，人民币税后实收合计{fm(q2(TOTAL_AFTER))}元，整体实收毛利率{pc(OVERALL_MARGIN)}。综合核对结论：通过{CNT_CHECK["通过"]}个、常规调整{CNT_CHECK["常规调整"]}个、重点核对{CNT_CHECK["重点核对"]}个。

二、税后实收统一折算与含税/税外口径
样本已逐行区分含税/税外口径：含税样本{BASIS_CNT["含税"]}条、税外样本{BASIS_CNT["税外"]}条。含税标价先除以(1+适用税率)还原去税单价，税外标价直接作为去税单价；退款税额只冲减净应纳税额，税后实收=结算实收-商家补留税，再乘2026-10汇率折算人民币。

三、区域税差偏离率判定
72个区域组合中偏离正常{CNT_DEV["偏离正常"]}个、偏离关注{CNT_DEV["偏离关注"]}个、偏离异常{CNT_DEV["偏离异常"]}个。绝对偏离率最高组合为：{TOP_DEV_TEXT}。偏离异常优先复核标价口径错用、平台代收差异、退款税额入账和渠道价盘扰动。

四、平台代收与退款税额核对
平台代收样本{PLATFORM_CNT["平台代收"]}条、独立站商家自缴样本{PLATFORM_CNT["商家自缴"]}条；平台代收差异率绝对值超过0.5%的样本{COLLECT_EXCEPTIONS}条。差异最高样本包括：{COLLECT_TEXT}。独立站平台代收税额为0，不得误判为平台代缴。

五、毛利一致性复核
毛利一致{CNT_MARGIN["毛利一致"]}个、毛利偏低{CNT_MARGIN["毛利偏低"]}个、毛利偏高{CNT_MARGIN["毛利偏高"]}个；同时考虑同SKU四市场毛利极差后，一致通过{CNT_REVIEW["一致通过"]}个、需复核{CNT_REVIEW["需复核"]}个。毛利偏低组合：{LOW_MARGIN_TEXT}；毛利偏高代表组合：{HIGH_MARGIN_TEXT}。

六、建议零售价测算与价盘动作
定价动作分布：维持现价{CNT_PRICE["维持现价"]}个、小幅上调{CNT_PRICE["小幅上调"]}个、上调价盘{CNT_PRICE["上调价盘"]}个、小幅下调{CNT_PRICE["小幅下调"]}个、下调价盘{CNT_PRICE["下调价盘"]}个。上调价盘代表：{UP_TEXT}；下调价盘代表：{DOWN_TEXT}。建议零售价按目标毛利、汇率与市场默认含税/税外口径测算，不直接复制任一渠道现价。

七、统计闭合与勾稽
计数闭合：288=18×4×4，72=18×4；偏离档位、毛利判定、定价动作、综合结论分布合计均为72。金额勾稽：样本级人民币税后实收合计=区域汇总合计，差异0.00元。交付物包含{formula_count}个真实公式、{cached_count}个OOXML缓存值，缓存回读零误差，公式语义独立复算误差{semantic_error}。"""

rubrics = [
    ["样本范围与核对对象完整", "成交样本必须完整覆盖288条=18个SKU×4个成熟市场×4个渠道；区域组合72个=18×4；市场限于美国、英国、德国、澳大利亚，渠道限于天猫国际、京东国际、抖音跨境、独立站", "样本覆盖是月度成熟市场核对的基础，遗漏任一SKU、市场或渠道都会改变加权基准与偏离率", "附件04成交样本明细、交付物样本税后实收复算/统计与核验", f"样本288条、区域72组、净销量{TOTAL_UNITS}件，计数容差±0", "允许调整样本列顺序，但不得增减样本或改变SKU×市场×渠道粒度", "只按市场汇总不保留渠道样本，或漏掉独立站——样本范围失败"],
    ["税后实收统一折算正确", "逐样本正确计算去税单价、净销量、商品净销售、净应纳税额、平台净代收、商家补留税、税后实收原币与人民币税后实收；人民币税后实收合计" + fm(q2(TOTAL_AFTER)) + "元", "税后实收是跨区域比较的唯一统一口径，必须同时消除币种、含税/税外、平台代收和退款税额差异", "附件01税后实收口径、附件04成交样本、交付物样本税后实收复算", "合计金额容差±0.01元；样本级金额容差±0.01元；单位税后实收保留4位", "允许中间列命名不同，但公式链必须等价且使用MAX分母守卫", "直接用结算实收乘汇率、不扣商家补留税，或退款税额重复冲减——折算失败"],
    ["含税税外口径区分正确", f"含税样本{BASIS_CNT['含税']}条、税外样本{BASIS_CNT['税外']}条全部正确识别；含税标价除以(1+税率)还原去税单价，税外标价不除以税率；市场默认口径折算标价用于当前价盘比较", "成熟市场同时存在VAT/GST含税价盘与美国销售税税外价盘，且部分渠道口径与市场默认口径不同，误判口径会放大税差", "附件03渠道口径矩阵、附件04标价口径字段、交付物样本税后实收复算", "含税/税外样本数容差±0；去税单价容差±0.0001原币", "允许用辅助列表达口径转换，但每个样本必须以实际标价口径为准", "把美国税外价当含税价，或把英国/德国/澳大利亚含税价当税外价——口径区分失败"],
    ["税差偏离率判定正确", f"72个区域组合偏离档位正确：偏离正常{CNT_DEV['偏离正常']}个、偏离关注{CNT_DEV['偏离关注']}个、偏离异常{CNT_DEV['偏离异常']}个；绝对偏离最高包括{TOP_DEV_TEXT}", "偏离率必须以同SKU四市场加权基准为参照，不能只看单一市场挂牌价或汇率差", "附件05偏离率判定矩阵、交付物区域税差判定", "三档计数容差±0；偏离率容差±0.000001；边界≤2%、≤5%、>5%", "允许基准列位置不同，但基准必须按同SKU四市场净销量加权", "用美国作固定基准导致美国偏离恒为0，或未按净销量加权——偏离率判定失败"],
    ["平台代收与退款税额核对正确", f"平台代收样本{PLATFORM_CNT['平台代收']}条、独立站商家自缴样本{PLATFORM_CNT['商家自缴']}条；平台代收差异率绝对值>0.5%的样本{COLLECT_EXCEPTIONS}条，差异最高包括{COLLECT_TEXT}", "平台代收、商家自缴与退款税额三者责任不同，独立站不得当作平台代收，退款税额必须冲减净应纳税额", "附件03代收责任矩阵、附件04平台代收税额/退款税额、交付物样本税后实收复算", "平台/自缴计数容差±0；异常样本数容差±0；代收差异率容差±0.000001", "允许增加平台差异明细表，但责任划分和退款冲减顺序不得改变", "把平台代收税额当作商家收入，或独立站也按平台代收处理——代收核对失败"],
    ["毛利一致性复核正确", f"毛利一致{CNT_MARGIN['毛利一致']}个、毛利偏低{CNT_MARGIN['毛利偏低']}个、毛利偏高{CNT_MARGIN['毛利偏高']}个；一致通过{CNT_REVIEW['一致通过']}个、需复核{CNT_REVIEW['需复核']}个；毛利偏低组合为{LOW_MARGIN_TEXT}", "毛利复核用于识别税差是否已侵蚀目标利润，必须同时使用SKU目标毛利偏差和同SKU四市场极差", "附件02SKU成本与目标毛利、附件03物流/渠道成本、交付物毛利一致性复核", "毛利判定计数容差±0；毛利率容差±0.000001；目标偏差容差±4pp、极差上限8pp", "允许复核展示顺序不同，但单位履约成本必须含产品成本、市场物流、渠道履约三项", "只看毛利额不看率，或漏算渠道履约成本——毛利复核失败"],
    ["建议零售价测算正确", f"72个组合均输出建议零售价与调价动作：维持现价{CNT_PRICE['维持现价']}个、小幅上调{CNT_PRICE['小幅上调']}个、上调价盘{CNT_PRICE['上调价盘']}个、小幅下调{CNT_PRICE['小幅下调']}个、下调价盘{CNT_PRICE['下调价盘']}个；上调代表{UP_TEXT}，下调代表{DOWN_TEXT}", "建议零售价必须由目标税后实收反推，并按市场默认含税/税外口径表达，不能简单复制现价比价", "附件05定价规则矩阵、交付物建议零售价测算", "五档计数容差±0；建议零售价容差±0.01原币；调价幅度容差±0.000001", "允许补充渠道级价格建议，但市场级建议零售价必须与目标毛利、汇率、税率一致", "直接用当前加权价当建议价，或含税市场忘记乘以(1+税率)——定价测算失败"],
    ["数据勾稽与计数闭合正确", "288=18×4×4、72=18×4；偏离档位、毛利判定、定价动作、综合结论各分布合计均为72；样本级人民币税后实收合计=区域汇总合计，金额勾稽差0.00元", "计数和金额闭合是税务核对可审计性的底线，任何分布不闭合都说明口径或聚合键错误", "附件01统计口径、交付物统计与核验", "全部计数容差±0；金额勾稽差=0.00元", "允许核验区布局不同，但必须同时覆盖样本数、组合数、分布合计与金额勾稽", "分项合计不等于72、样本与区域金额不一致或差异非0——勾稽失败"],
    ["交付物完整性与可追溯", f"交付物7张工作表齐全：核对结论总览/样本税后实收复算/区域税差判定/毛利一致性复核/建议零售价测算/核对说明/统计与核验；含{formula_count}个真实公式与{cached_count}个OOXML缓存值，缓存回读零误差；5份附件不泄漏结果数字", "跨区域税差核对必须保留从原始样本到区域结论、毛利复核、定价建议的完整证据链，硬编码结果不可审计", "附件01~05、deliverables/成熟跨境市场月度税差核对报告.xlsx", "7表齐全容差±0；公式语义复算误差必须为0", "允许工作表视觉样式不同，但核心公式、输入证据和统计闭合不得缺失", "附件直接给出结论、交付物无公式或缺统计核验——交付物完整性失败"],
    ["成熟市场税务治理洞察（加分项）", f"至少提出1条基于实算结果的治理洞察，例如：澳大利亚偏离异常集中且{TOP_DEV[0]['sku_id']} {TOP_DEV[0]['market']}偏离{pc(TOP_DEV[0]['deviation'])}，应复核澳洲渠道价盘系数；或平台代收异常样本{COLLECT_EXCEPTIONS}条集中在平台渠道，应将代收差异率纳入月结前置校验", "治理洞察体现从单次核对到机制预防的闭环，必须引用实算数字而非泛泛建议", "stats.json实算结果、交付物核对结论总览/统计与核验", "洞察至少1条且数值引用准确，容差±0.000001", "允许洞察方向不同，但必须与偏离、毛利、代收或定价实算结果一致", "只写加强管理、持续关注等无数据支撑表述——加分项不成立"],
]

spec = {
    "tid":TID,"s2":S2,"s3":S3,"industry":INDUSTRY,"meta_hit":True,
    "skill_desc":SKILL_DESC,"roles":ROLES,"ability":ABILITY,"qualification":QUALIFICATION,
    "prompt":prompt,
    "attach_list":"；".join(ATT_FILES) + "（5份）",
    "long_attach1":"本题需要5份附件，因为成熟跨境市场月度税差核对不是单表比价。附件01固化税后实收、含税/税外、平台代收、退款税额、汇率折算与核对边界；附件02提供18个SKU的产品成本与目标毛利率；附件03提供4个成熟市场税种、税率、币种、汇率、默认口径和16组市场×渠道规则；附件04提供288条成交样本输入证据；附件05提供偏离率、毛利复核、建议零售价和调价动作矩阵。缺任一附件，税后实收、区域偏离、毛利复核或定价建议均不能唯一复算。",
    "steps":steps,"golden":golden,
    "deliverable":DEL_FILE + "（deliverables/，7个工作表：核对结论总览/样本税后实收复算/区域税差判定/毛利一致性复核/建议零售价测算/核对说明/统计与核验，真实公式含OOXML缓存）",
    "long_attach2":"交付物含7张工作表：核对结论总览给出阈值参数、样本覆盖、偏离/毛利/定价/结论分布；样本税后实收复算保留288条样本从原始输入到人民币税后实收的完整公式链；区域税差判定保留72个SKU×市场组合的加权基准、偏离率与口径样本数；毛利一致性复核保留目标偏差与四市场极差；建议零售价测算保留目标价、现价、调价幅度、责任岗位与时限；核对说明保存SKU、市场、渠道主数据快照；统计与核验闭合样本数、组合数、分布计数和金额勾稽。该底稿是税务例会、价盘校准与平台代收复核的执行依据，压缩会丢失证据链。",
    "rubrics":rubrics,"online":False,"difficulty":"high","position":"税务专员",
}
assert len(spec["rubrics"]) == 10 and all(len(r) == 7 for r in spec["rubrics"])
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)

# stats 使用 Decimal 复核金额勾稽；Excel 浮点展示仍以交付物公式为准。
def dsum(values):
    return sum((Decimal(str(v)) for v in values), Decimal("0.00"))
sample_after_dec = dsum(r["after_tax_cny"] for r in SAMPLES)
region_after_dec = dsum(xr(r["after_cny"], 2) for r in REGIONS)
amount_diff_dec = sample_after_dec - region_after_dec
assert amount_diff_dec == Decimal("0.00")
counts_closed = (len(SAMPLES) == 288 and len(REGIONS) == 72 and sum(CNT_DEV.values()) == 72
    and sum(CNT_MARGIN.values()) == 72 and sum(CNT_PRICE.values()) == 72 and sum(CNT_CHECK.values()) == 72)
assert counts_closed
stats = {
    "tid":TID,"entity":ENTITY,"company":COMPANY,"period":PERIOD_LABEL,"report_date":REPORT_DATE.isoformat(),
    "skus":len(SKUS),"markets":len(MARKETS),"channels":len(CHANNELS),"samples":len(SAMPLES),"region_rows":len(REGIONS),
    "net_units":TOTAL_UNITS,"after_tax_cny_total":float(sample_after_dec),"weighted_cost_cny_total":float(dsum(r["weighted_cost_cny"] for r in SAMPLES)),
    "overall_margin":OVERALL_MARGIN,"amount_reconciliation_diff":float(amount_diff_dec),"counts_closed":counts_closed,
    "basis_counts":dict(BASIS_CNT),"platform_counts":dict(PLATFORM_CNT),
    "deviation_counts":{k:CNT_DEV[k] for k in ["偏离正常","偏离关注","偏离异常"]},
    "margin_counts":{k:CNT_MARGIN[k] for k in ["毛利一致","毛利偏低","毛利偏高"]},
    "margin_review_counts":{k:CNT_REVIEW[k] for k in ["一致通过","需复核"]},
    "price_action_counts":{k:CNT_PRICE[k] for k in ["维持现价","小幅上调","上调价盘","小幅下调","下调价盘"]},
    "check_result_counts":{k:CNT_CHECK[k] for k in ["通过","常规调整","重点核对"]},
    "platform_rows":PLATFORM_ROWS,"collect_exception_rows":COLLECT_EXCEPTIONS,
    "top_deviations":[{"sku_id":r["sku_id"],"market":r["market"],"deviation":r["deviation"],"grade":r["dev_grade"]} for r in TOP_DEV],
    "low_margin":[{"sku_id":r["sku_id"],"market":r["market"],"margin_diff":r["margin_diff"],"margin":r["margin"]} for r in LOW_MARGIN],
    "high_margin_top":[{"sku_id":r["sku_id"],"market":r["market"],"margin_diff":r["margin_diff"],"margin":r["margin"]} for r in HIGH_MARGIN[:5]],
    "price_up_top":[{"sku_id":r["sku_id"],"market":r["market"],"gap":r["price_gap"],"suggested_price":r["suggested_price"]} for r in LARGE_UP[:5]],
    "price_down_top":[{"sku_id":r["sku_id"],"market":r["market"],"gap":r["price_gap"],"suggested_price":r["suggested_price"]} for r in LARGE_DOWN[:5]],
    "collect_exception_top":[{"sample_id":r["sample_id"],"sku_id":r["sku_id"],"market":r["market"],"channel":r["channel"],"collect_dev":r["collect_dev"],"collect_diff_local":r["collect_diff_local"]} for r in COLLECT_ROWS[:10]],
    "per_region":[{k:r[k] for k in ["sku_id","sku_name","category","market","units","after_cny","unit_after","benchmark","deviation","dev_grade","weighted_cost","margin","target_margin","margin_diff","margin_grade","margin_spread","margin_review","default_basis","currency","fx","tax_rate","suggested_price","current_price","price_gap","price_action","check_result","owner","deadline"]} for r in REGIONS],
    "thresholds":{"dev_watch":DEV_WATCH,"dev_exception":DEV_EXCEPTION,"margin_tol":MARGIN_TOL,"margin_spread_max":MARGIN_SPREAD_MAX,"price_small":PRICE_SMALL,"price_large":PRICE_LARGE,"collect_tol":COLLECT_TOL},
    "attachments":ATT_FILES,"deliverable":DEL_FILE,
    "formula_count":formula_count,"cached_count":cached_count,"cache_readback_errors":0,"formula_semantics_max_error":semantic_error,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)

today = date.today().isoformat()
ability_md = ABILITY.replace("|", "\\|")
task_md = f"""---
title: 检查跨区域税务差异 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 检查跨区域税务差异 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ability_md} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}成熟跨境市场月度税差核对。2026-10月结后，对18个核心SKU（奶粉/纸尿裤/湿巾/洗护/喂养器具）在美国、英国、德国、澳大利亚4个成熟市场、天猫国际/京东国际/抖音跨境/独立站4个渠道的288条成交样本，统一折算人民币税后实收，区分含税/税外口径，判定区域税差偏离率，复核毛利一致性，并测算建议零售价。T2是成熟市场例行月结核对，与T3新兴市场试价专项区隔。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用 wave_80 brief 组二契约；`ability` 为异常形态完整串，保留 ` [5/6]` 后缀，`spec.json` 不写 `ability_options`/`ability_pick`。**平台能力选项数量/顺序以领取时为准**。

## 关键数字（tmp/stats.json 实算）

- 样本：288条=18 SKU×4市场×4渠道；区域组合72个=18×4；净销量{TOTAL_UNITS:,}件。
- 税后实收：人民币合计{fm(q2(TOTAL_AFTER))}元；金额勾稽差0.00元；整体实收毛利率{pc(OVERALL_MARGIN)}。
- 口径：含税样本{BASIS_CNT["含税"]}条、税外样本{BASIS_CNT["税外"]}条；平台代收{PLATFORM_CNT["平台代收"]}条、商家自缴{PLATFORM_CNT["商家自缴"]}条；代收差异异常{COLLECT_EXCEPTIONS}条。
- 偏离：正常{CNT_DEV["偏离正常"]}、关注{CNT_DEV["偏离关注"]}、异常{CNT_DEV["偏离异常"]}，合计72。
- 毛利：一致{CNT_MARGIN["毛利一致"]}、偏低{CNT_MARGIN["毛利偏低"]}、偏高{CNT_MARGIN["毛利偏高"]}；复核通过{CNT_REVIEW["一致通过"]}、需复核{CNT_REVIEW["需复核"]}。
- 定价：维持{CNT_PRICE["维持现价"]}、小幅上调{CNT_PRICE["小幅上调"]}、上调{CNT_PRICE["上调价盘"]}、小幅下调{CNT_PRICE["小幅下调"]}、下调{CNT_PRICE["下调价盘"]}。
- 结论：通过{CNT_CHECK["通过"]}、常规调整{CNT_CHECK["常规调整"]}、重点核对{CNT_CHECK["重点核对"]}。
- 交付物：7个工作表，公式{formula_count}个，OOXML缓存{cached_count}个，回读零误差；公式语义独立复算误差{semantic_error}。

## 产物清单

- `attachments/`（5）：{"、".join(ATT_FILES)}
- `deliverables/`（1）：{DEL_FILE}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(task_md)

doc_md = f"""---
title: 检查跨区域税务差异 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 检查跨区域税务差异

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 成熟跨境市场月度税差核对：18 SKU×4成熟市场×4渠道，税后实收折算、含税/税外区分、偏离率判定、毛利复核、建议零售价测算 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力串逐字使用 wave_80 brief 组二异常形态，保留 ` [5/6]` 后缀；不写 ability_options/ability_pick。
- difficulty=high；online=false；meta_hit=true；rubric=10组×7，第10组加分项。
- 品牌仅使用{ENTITY}/{COMPANY}。

## 场景要点与区隔

- T2是成熟跨境市场例行月度核对，覆盖美国、英国、德国、澳大利亚；T3是新兴市场进入前试价专项，二者不得混写。
- 样本粒度：18个核心SKU×4个成熟市场×4个销售渠道=288条；区域核对粒度：18×4=72组。
- 输入证据含币种、标价、含税/税外口径、适用税率、平台代收税额、退款税额、汇率、结算实收。
- 税后实收=结算实收-商家补留税；商家补留税=MAX(净应纳税额-平台净代收,0)；统一折人民币。
- 偏离率按同SKU四市场净销量加权基准判定；≤2%正常、≤5%关注、>5%异常。
- 毛利复核使用产品成本+市场物流+渠道履约成本；目标偏差±4pp且四市场极差≤8pp为一致。
- 建议零售价按目标税后实收、汇率与市场默认口径测算，不复制单一渠道现价。

## 关键数字（stats.json实算）

- 净销量{TOTAL_UNITS:,}件；人民币税后实收{fm(q2(TOTAL_AFTER))}元；金额勾稽差0.00元。
- 偏离：正常{CNT_DEV["偏离正常"]}/关注{CNT_DEV["偏离关注"]}/异常{CNT_DEV["偏离异常"]}。
- 毛利：一致{CNT_MARGIN["毛利一致"]}/偏低{CNT_MARGIN["毛利偏低"]}/偏高{CNT_MARGIN["毛利偏高"]}；需复核{CNT_REVIEW["需复核"]}。
- 定价：维持{CNT_PRICE["维持现价"]}/小幅上调{CNT_PRICE["小幅上调"]}/上调{CNT_PRICE["上调价盘"]}/小幅下调{CNT_PRICE["小幅下调"]}/下调{CNT_PRICE["下调价盘"]}。
- 结论：通过{CNT_CHECK["通过"]}/常规调整{CNT_CHECK["常规调整"]}/重点核对{CNT_CHECK["重点核对"]}。
- 平台：代收样本{PLATFORM_CNT["平台代收"]}、商家自缴{PLATFORM_CNT["商家自缴"]}、代收异常{COLLECT_EXCEPTIONS}。
- 公式：{formula_count}个；OOXML缓存：{cached_count}个；缓存回读误差0；公式语义独立复算误差{semantic_error}。

## 产物清单

- attachments/：{"、".join(ATT_FILES)}
- deliverables/：{DEL_FILE}（7表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(doc_md)
print("spec/stats/TASK/docs written")
