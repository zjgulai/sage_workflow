#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037448730988331 平台招商工作流 > 制定商家合作方案（P2，meta_hit=false）
场景：棉朵BloomBaby 面向泉州童装产业带龙头工厂A制定 KA 定制化合作方案，覆盖扣点阶梯、
      资源位包、联合营销投入、账期条款、平台侧成本收益测算、风险条款与三类边界判例。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037448730988331"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
MERCHANT = "泉州童装产业带龙头工厂A"
MERCHANT_ID = "KA-QZ-001"
BATCH = "2026Q3泉州童装KA合作"
PLAN_YEAR = "2026-07至2027-06"
START_DATE = date(2026, 7, 1)
END_DATE = date(2027, 6, 30)
NEGOTIATION_DATE = date(2026, 6, 18)
MONTHS = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12",
          "2027-01", "2027-02", "2027-03", "2027-04", "2027-05", "2027-06"]
PLANS = ["标准版", "资源加持版", "战略版"]
TODAY = date.today().isoformat()

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"
SCORE_FMT = "0.00"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def fmt_money(x):
    return f"{q2(x):.2f}"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 一、输入主数据：SKU、月度基线、资源、政策与成本参数
# ============================================================
BASE_GMV = [D(x) for x in [72, 80, 105, 118, 138, 126, 92, 68, 96, 108, 116, 88]]
CAPACITY_UNITS = [38000, 40000, 52000, 58000, 68000, 62000, 45000, 33000, 50000, 56000, 60000, 43000]
CAPACITY_LIMIT = [43000, 43000, 56000, 62000, 72000, 68000, 50000, 38000, 54000, 60000, 64000, 47000]
MARKETING_WEIGHTS = [D(x) / D(100) for x in [6, 7, 10, 12, 14, 11, 6, 4, 8, 9, 8, 5]]
MARKETING_MULT = [D(str(x)) for x in [3.8, 4.0, 4.6, 5.0, 5.4, 4.8, 4.0, 3.2, 4.4, 4.8, 5.0, 4.2]]
CAMPAIGN_THEMES = ["暑期童装上新", "开学季预热", "开学季主推", "国庆出行季", "双11产业带大促", "双12返场",
                   "年货节", "春节后淡季修复", "春游亲子季", "夏季新品首发", "618母婴大促", "换季清仓"]
assert len(BASE_GMV) == len(MONTHS) == len(MARKETING_WEIGHTS) == len(MARKETING_MULT) == 12
assert sum(MARKETING_WEIGHTS) == D("1")

SKU_INPUT = []
cat_specs = [
    ("针织套装", "KT", [(149, 86), (139, 80), (129, 74), (119, 68)], [6, 5, 4, 3], D("0.105")),
    ("外出服", "OW", [(219, 132), (199, 119), (179, 107), (159, 95)], [6, 5, 4, 3], D("0.122")),
    ("家居服", "HW", [(139, 78), (129, 72), (119, 66), (109, 60)], [5, 5, 4, 3], D("0.083")),
    ("校服园服", "SC", [(169, 99), (159, 92), (149, 86), (139, 80)], [5, 4, 4, 3], D("0.071")),
    ("轻薄羽绒服", "DJ", [(269, 166), (249, 153), (229, 140), (209, 128)], [5, 4, 4, 3], D("0.108")),
    ("配饰内搭", "AC", [(79, 42), (69, 36), (59, 30), (49, 25)], [4, 4, 4, 3], D("0.058")),
]
seq = 1
for cat, prefix, pcs, weights, base_rr in cat_specs:
    for j, ((sale, cost), weight_pct) in enumerate(zip(pcs, weights), 1):
        rr = base_rr + D(j - 2) / D(1000)
        SKU_INPUT.append(dict(
            sku=f"QZ{prefix}-{j:02d}", category=cat, sale_price=D(sale), cost_price=D(cost),
            weight=D(weight_pct) / D(100), return_rate=rr,
            monthly_capacity=5200 + (seq * 137) % 2600,
            lead_time=7 + (seq * 2) % 8,
            quality_pass=D("0.9855") + D((seq % 5) * 10) / D("100000"),
        ))
        seq += 1
assert len(SKU_INPUT) == 24
assert sum(x["weight"] for x in SKU_INPUT) == D("1")
WEIGHTED_SALE = sum(x["weight"] * x["sale_price"] for x in SKU_INPUT)
WEIGHTED_COST = sum(x["weight"] * x["cost_price"] for x in SKU_INPUT)
WEIGHTED_MARGIN = sum(x["weight"] * (x["sale_price"] - x["cost_price"]) / x["sale_price"] for x in SKU_INPUT)
WEIGHTED_RETURN = sum(x["weight"] * x["return_rate"] for x in SKU_INPUT)
assert q6(WEIGHTED_RETURN) == D("0.092600")
WEIGHTED_MARGIN_CALC = q6(WEIGHTED_MARGIN)

RESOURCE_TYPES = {
    "H": {"name": "首页焦点图", "inc": D("8"), "opp_cost": D("1.20")},
    "C": {"name": "类目频道Banner", "inc": D("3"), "opp_cost": D("0.40")},
    "S": {"name": "搜索热推", "inc": D("2"), "opp_cost": D("0.25")},
    "L": {"name": "直播专场", "inc": D("7"), "opp_cost": D("0.90")},
    "M": {"name": "大促海景房", "inc": D("15"), "opp_cost": D("2.50")},
}
RESOURCE_INVENTORY = {
    "H": [2, 2, 2, 3, 3, 2, 2, 1, 2, 2, 2, 2],
    "C": [5, 5, 6, 6, 7, 6, 5, 4, 6, 6, 6, 5],
    "S": [6, 6, 8, 8, 10, 8, 6, 5, 8, 8, 8, 6],
    "L": [1, 1, 2, 2, 2, 2, 1, 1, 2, 2, 2, 1],
    "M": [0, 0, 1, 1, 2, 1, 0, 0, 1, 1, 1, 1],
}

def requested_slots(plan, rtype, month_idx):
    if plan == "标准版":
        return {"H": 0, "C": 2, "S": 3, "L": 0, "M": 0}[rtype]
    if plan == "资源加持版":
        base = {"H": 1, "C": 4, "S": 5, "L": 1, "M": 1 if RESOURCE_INVENTORY["M"][month_idx] > 0 else 0}
        return base[rtype]
    vals = {r: RESOURCE_INVENTORY[r][month_idx] for r in RESOURCE_TYPES}
    if month_idx == 4:
        vals.update({"H": 4, "S": 11, "M": 3})
    return vals[rtype]

PLAN_INPUT = {
    "标准版": dict(merchant_mkt=D("90"), platform_mkt=D("30"), rates=[D("0.068"), D("0.065"), D("0.063"), D("0.062")],
                   floor=D("0.062"), days=7, initial_days=7, op_cost=D("12"), integration=D("8"), deposit=D("20"),
                   default_prob=D("0.005"), intro="标准招商条款，资源以基础搜索和类目位为主"),
    "资源加持版": dict(merchant_mkt=D("160"), platform_mkt=D("60"), rates=[D("0.066"), D("0.063"), D("0.061"), D("0.060")],
                       floor=D("0.060"), days=15, initial_days=15, op_cost=D("18"), integration=D("12"), deposit=D("35"),
                       default_prob=D("0.008"), intro="增加首页、直播和大促资源，商家扩大联合营销投入"),
    "战略版": dict(merchant_mkt=D("300"), platform_mkt=D("120"), rates=[D("0.064"), D("0.061"), D("0.059"), D("0.058")],
                   floor=D("0.058"), days=30, initial_days=35, op_cost=D("25"), integration=D("18"), deposit=D("60"),
                   default_prob=D("0.012"), intro="产业带战略合作，商家初始诉求为扣点5.5%、账期T+35"),
}
THRESHOLDS = [D("0"), D("1500"), D("2500"), D("3500")]
TIER_NAMES = ["0-1500万", "1500-2500万", "2500-3500万", "3500万以上"]
MAX_SETTLE_DAYS = 30
EXPOSURE_CAP = D("300")
FUNDING_RATE = D("0.036")
PAYMENT_COST_RATE = D("0.0035")
MKT_SERVICE_MARGIN = D("0.72")
LGD_RATE = D("0.35")
FULFILLMENT_COST_RATE = D("0.085")
BASELINE_NET_GMV = q2(sum(BASE_GMV) * (D("1") - WEIGHTED_RETURN))

# ============================================================
# 二、逐方案逐月实算：资源分配、营销增量、净GMV、成本收益与评分
# ============================================================
resource_rows = []
monthly_rows = []
for plan in PLANS:
    total_mkt = PLAN_INPUT[plan]["merchant_mkt"] + PLAN_INPUT[plan]["platform_mkt"]
    for mi, month in enumerate(MONTHS):
        month_resource_inc = D("0")
        month_resource_cost = D("0")
        month_req = 0
        month_alloc = 0
        month_unmet = 0
        for rt in RESOURCE_TYPES:
            req = requested_slots(plan, rt, mi)
            inv = RESOURCE_INVENTORY[rt][mi]
            alloc = min(req, inv)
            unmet = req - alloc
            inc = D(alloc) * RESOURCE_TYPES[rt]["inc"]
            cost = D(alloc) * RESOURCE_TYPES[rt]["opp_cost"]
            status = "不足" if unmet > 0 else ("压线" if alloc == inv and inv > 0 else "充足")
            if unmet > 0:
                fallback = "不得超卖库存；差额转次月同等级位或同级搜索/类目位补足"
            elif status == "压线":
                fallback = "库存恰好用尽，须锁量后上线"
            else:
                fallback = "按排期执行"
            resource_rows.append(dict(plan=plan, month=month, month_idx=mi, rtype=rt,
                                      rname=RESOURCE_TYPES[rt]["name"], req=req, inv=inv, alloc=alloc,
                                      unmet=unmet, inc=inc, unit_inc=RESOURCE_TYPES[rt]["inc"],
                                      unit_cost=RESOURCE_TYPES[rt]["opp_cost"], cost=cost,
                                      status=status, fallback=fallback))
            month_resource_inc += inc
            month_resource_cost += cost
            month_req += req
            month_alloc += alloc
            month_unmet += unmet
        mkt_spend = q2(total_mkt * MARKETING_WEIGHTS[mi])
        mkt_inc = q2(mkt_spend * MARKETING_MULT[mi])
        gross = q2(BASE_GMV[mi] + mkt_inc + month_resource_inc)
        net = q2(gross * (D("1") - WEIGHTED_RETURN))
        monthly_rows.append(dict(plan=plan, month=month, month_idx=mi, base=BASE_GMV[mi],
                                 weight=MARKETING_WEIGHTS[mi], mkt_spend=mkt_spend,
                                 mult=MARKETING_MULT[mi], mkt_inc=mkt_inc,
                                 resource_inc=month_resource_inc, resource_cost=month_resource_cost,
                                 gross=gross, return_rate=WEIGHTED_RETURN, net=net,
                                 capacity_units=CAPACITY_UNITS[mi], capacity_limit=CAPACITY_LIMIT[mi],
                                 capacity_rate=D(CAPACITY_UNITS[mi]) / D(CAPACITY_LIMIT[mi]),
                                 req_slots=month_req, alloc_slots=month_alloc, unmet_slots=month_unmet,
                                 theme=CAMPAIGN_THEMES[mi]))

for r in resource_rows:
    assert r["req"] == r["alloc"] + r["unmet"]
for m in monthly_rows:
    assert q2(m["base"] + m["mkt_inc"] + m["resource_inc"]) == m["gross"]

plan_metrics = {}
for plan in PLANS:
    rows = [m for m in monthly_rows if m["plan"] == plan]
    rrows = [r for r in resource_rows if r["plan"] == plan]
    inp = PLAN_INPUT[plan]
    gross = sum(m["gross"] for m in rows)
    net = sum(m["net"] for m in rows)
    if net >= THRESHOLDS[3]:
        tier_idx = 3
    elif net >= THRESHOLDS[2]:
        tier_idx = 2
    elif net >= THRESHOLDS[1]:
        tier_idx = 1
    else:
        tier_idx = 0
    rate = inp["rates"][tier_idx]
    commission = q2(net * rate)
    ad_net = q2(inp["merchant_mkt"] * MKT_SERVICE_MARGIN)
    revenue = q2(commission + ad_net)
    exposure = q2(net * D(inp["days"]) / D(365))
    fin_cost = q2(exposure * FUNDING_RATE)
    pay_cost = q2(net * PAYMENT_COST_RATE)
    risk_exposure = max(exposure - inp["deposit"], D("0"))
    expected_loss = q2(risk_exposure * inp["default_prob"] * LGD_RATE)
    resource_cost = q2(sum(r["cost"] for r in rrows))
    total_cost = q2(inp["platform_mkt"] + resource_cost + fin_cost + pay_cost + inp["op_cost"] + expected_loss)
    net_benefit = q2(revenue - total_cost)
    roi = q6(net_benefit / total_cost)
    goods_profit = q2(net * WEIGHTED_MARGIN_CALC)
    fulfillment_cost = q2(net * FULFILLMENT_COST_RATE)
    merchant_contrib = q2(goods_profit - commission - inp["merchant_mkt"] - fulfillment_cost - inp["integration"])
    merchant_margin_rate = q6(merchant_contrib / net)
    req_slots = sum(r["req"] for r in rrows)
    alloc_slots = sum(r["alloc"] for r in rrows)
    unmet_slots = sum(r["unmet"] for r in rrows)
    fulfillment_rate = q6(D(alloc_slots) / D(req_slots))
    exposure_use = q6(exposure / EXPOSURE_CAP)
    plan_metrics[plan] = dict(
        rows=rows, resource_rows=rrows, gross=gross, net=net, tier_idx=tier_idx, tier=TIER_NAMES[tier_idx],
        rate=rate, floor=inp["floor"], floor_hit=rate == inp["floor"], commission=commission, ad_net=ad_net,
        revenue=revenue, exposure=exposure, fin_cost=fin_cost, pay_cost=pay_cost,
        risk_exposure=risk_exposure, expected_loss=expected_loss, resource_cost=resource_cost,
        total_cost=total_cost, net_benefit=net_benefit, roi=roi, goods_profit=goods_profit,
        fulfillment_cost=fulfillment_cost, merchant_contrib=merchant_contrib, merchant_margin_rate=merchant_margin_rate,
        req_slots=req_slots, alloc_slots=alloc_slots, unmet_slots=unmet_slots, fulfillment_rate=fulfillment_rate,
        exposure_use=exposure_use, marketing_inc=sum(m["mkt_inc"] for m in rows),
        resource_inc=sum(m["resource_inc"] for m in rows), total_mkt=inp["merchant_mkt"] + inp["platform_mkt"],
    )

for plan, x in plan_metrics.items():
    inp = PLAN_INPUT[plan]
    assert x["gross"] == sum(BASE_GMV) + x["marketing_inc"] + x["resource_inc"]
    assert x["revenue"] == q2(x["commission"] + x["ad_net"])
    assert x["total_cost"] == q2(inp["platform_mkt"] + x["resource_cost"] + x["fin_cost"] + x["pay_cost"] + inp["op_cost"] + x["expected_loss"])
    assert x["net_benefit"] == q2(x["revenue"] - x["total_cost"])
    assert x["req_slots"] == x["alloc_slots"] + x["unmet_slots"]

max_net = max(x["net"] for x in plan_metrics.values())
max_benefit = max(x["net_benefit"] for x in plan_metrics.values())
max_merchant = max(x["merchant_contrib"] for x in plan_metrics.values())
for plan, x in plan_metrics.items():
    scale_score = q2(x["net"] / max_net * D(100))
    benefit_score = q2(x["net_benefit"] / max_benefit * D(100))
    merchant_score = q2(x["merchant_contrib"] / max_merchant * D(100))
    resource_score = q2(x["fulfillment_rate"] * D(100))
    risk_score = q2((D(1) - min(x["exposure_use"], D(1))) * D(100))
    roi_score = q2(min(x["roi"] / D("1.5") * D(100), D(100)))
    weighted = q2(scale_score * D("0.25") + benefit_score * D("0.30") + merchant_score * D("0.20") +
                  resource_score * D("0.10") + risk_score * D("0.10") + roi_score * D("0.05"))
    x.update(scale_score=scale_score, benefit_score=benefit_score, merchant_score=merchant_score,
             resource_score=resource_score, risk_score=risk_score, roi_score=roi_score, weighted_score=weighted)
ranked = sorted(PLANS, key=lambda p: plan_metrics[p]["weighted_score"], reverse=True)
for rank, plan in enumerate(ranked, 1):
    plan_metrics[plan]["rank"] = rank
RECOMMENDED = ranked[0]
FALLBACK = ranked[1]
assert RECOMMENDED == "战略版"

strategic_nov = [r for r in resource_rows if r["plan"] == "战略版" and r["month"] == "2026-11" and r["unmet"] > 0]
assert len(strategic_nov) == 3
assert sum(r["unmet"] for r in strategic_nov) == 3
assert plan_metrics["战略版"]["floor_hit"]
assert plan_metrics["战略版"]["exposure"] < EXPOSURE_CAP
assert PLAN_INPUT["战略版"]["initial_days"] > MAX_SETTLE_DAYS

# ============================================================
# 三、附件01 商家经营画像与SKU经济数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家画像与准入事实"
profile_rows = [
    ["商家编号", MERCHANT_ID, "招商系统准入档案", "本批次唯一重点招商对象"],
    ["商家画像", MERCHANT, "产业带招商线索池", "泉州童装产业带头部制造工厂，具备柔性快反能力"],
    ["主营类目", "童装/婴童服饰", "营业执照与类目资质", "覆盖针织套装、外出服、家居服、校服园服、轻薄羽绒服、配饰内搭"],
    ["年设计产能", 5200000, "工厂验厂报告", "件/年；大货翻单峰值需按月度产能上限控制"],
    ["验厂质量通过率", D("0.986"), "验厂报告", "近12个月批次合格率，比例口径"],
    ["现有电商经验", "产业带供货与线上分销并行", "商家访谈", "缺少平台化精细运营团队，需要平台侧资源与代运营协同"],
    ["商家初始诉求", "扣点5.5%、账期T+35、战略资源优先", "招商谈判纪要", "初始诉求不是审批结论；须按附件02底线和附件05风控规则校验"],
    ["合作周期", PLAN_YEAR, "招商计划", "2026-07-01至2027-06-30"],
    ["谈判截止", NEGOTIATION_DATE, "招商计划", "需在大促排期冻结前完成方案审批"],
]
write_table(ws, 1, ["项目", "输入值", "证据来源", "说明"], profile_rows,
            widths=[18, 42, 24, 72],
            title=f"{ENTITY} · 附件01 {MERCHANT}经营画像与准入事实",
            notes=["口径：本表只记录招商输入事实和商家初始诉求，不代表最终审批条件。"])
ws.cell(row=7, column=2).number_format = INT_FMT
ws.cell(row=8, column=2).number_format = PCT6_FMT
ws.cell(row=12, column=2).number_format = DATE_FMT
ws2 = wb.create_sheet("月度基线与产能")
rows = []
for i, month in enumerate(MONTHS):
    rows.append([month, BASE_GMV[i], CAPACITY_UNITS[i], CAPACITY_LIMIT[i], D(CAPACITY_UNITS[i]) / D(CAPACITY_LIMIT[i]),
                 CAMPAIGN_THEMES[i], "商家生产计划与平台招商预测"])
write_table(ws2, 1, ["月份", "无资源基线GMV万元", "计划供货能力件", "月度产能上限件", "计划产能利用率", "月度主题", "证据来源"],
            rows, fmts={2: NUM2_FMT, 3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT}, widths=[12, 16, 14, 14, 14, 22, 34],
            title=f"{ENTITY} · 附件01 {PLAN_YEAR}月度基线与产能输入",
            notes=["口径：无资源基线GMV是不含平台增量资源和联合营销增量的商家自运营预测；最终结果须在交付物中按资源与营销重算。"])
ws3 = wb.create_sheet("SKU成本毛利与供货")
rows = []
for x in SKU_INPUT:
    rows.append([x["sku"], x["category"], x["cost_price"], x["sale_price"], x["weight"], x["return_rate"],
                 x["monthly_capacity"], x["lead_time"], x["quality_pass"], "验厂抽样+商家报价单"])
write_table(ws3, 1, ["SKU编码", "类目", "供货成本元/件", "平台售价元/件", "GMV权重", "退货率", "月产能件", "大货交期天", "质量通过率", "证据来源"],
            rows, fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: PCT6_FMT, 7: INT_FMT, 8: INT_FMT, 9: PCT6_FMT},
            widths=[14, 14, 14, 14, 12, 12, 12, 12, 12, 30],
            title=f"{ENTITY} · 附件01 24个核心SKU成本毛利与供货输入",
            notes=["口径：GMV权重合计100%；退货率和质量通过率按近12个月商家分销样本加权，交付物需复算加权均值。"])
ws4 = wb.create_sheet("经营质量指标")
quality_rows = [
    ["品质退货率上限", D("0.035"), "超过即触发质量整改", "平台母婴类目招商规则"],
    ["48小时发货率底线", D("0.950"), "低于底线触发履约预警", "平台履约规则"],
    ["缺货率上限", D("0.030"), "大促期间超过即降级资源", "平台履约规则"],
    ["商家主体信用年限", 5, "持续经营年限", "征信与工商材料"],
    ["近12个月重大违规次数", 0, "一票否决项", "平台招商准入记录"],
    ["可接受保证金范围", "20-60万元", "随账期与合作层级调整", "商家财务确认"],
]
write_table(ws4, 1, ["指标", "输入值", "管理口径", "证据来源"], quality_rows,
            fmts={2: PCT6_FMT}, widths=[24, 18, 56, 36],
            title=f"{ENTITY} · 附件01 商家经营质量与信用输入")
wb.save(os.path.join(ATT, "附件01_KA商家经营画像与SKU经济数据.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 平台招商政策与合作约束矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "扣点阶梯政策"
rows = []
for plan in PLANS:
    inp = PLAN_INPUT[plan]
    for idx, tier in enumerate(TIER_NAMES):
        rows.append([plan, tier, THRESHOLDS[idx], inp["rates"][idx], inp["floor"],
                     "年度净GMV达成后全量适用对应阶梯；不得低于方案底线"])
write_table(ws, 1, ["方案", "阶梯", "净GMV起点万元", "适用扣点率", "方案扣点底线", "适用规则"], rows,
            fmts={3: NUM2_FMT, 4: PCT6_FMT, 5: PCT6_FMT}, widths=[14, 16, 16, 12, 12, 70],
            title=f"{ENTITY} · 附件02 三方案扣点阶梯政策",
            notes=["口径：净GMV为扣除退货后的年度结算GMV；扣点率按年度达成阶梯全量适用，不做分段边际计算。"])
ws2 = wb.create_sheet("方案商务约束")
rows = []
for plan in PLANS:
    inp = PLAN_INPUT[plan]
    rows.append([plan, inp["merchant_mkt"], inp["platform_mkt"], inp["days"], inp["initial_days"], MAX_SETTLE_DAYS,
                 inp["deposit"], inp["op_cost"], inp["integration"], inp["default_prob"], inp["intro"]])
write_table(ws2, 1, ["方案", "商家营销投入万元/年", "平台投入万元/年", "审批账期天数", "商家初始账期诉求", "账期风控上限天数",
                     "保证金万元", "专项运营成本万元", "商家系统接入成本万元", "违约概率参数", "方案定位"],
            rows, fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT},
            widths=[14, 18, 16, 14, 16, 16, 12, 16, 18, 14, 70],
            title=f"{ENTITY} · 附件02 三方案商务约束与投入上限",
            notes=["口径：审批账期天数是平台允许进入方案测算的上限化条款；商家初始诉求仅作为谈判输入。"])
ws3 = wb.create_sheet("决策评分规则")
score_rows = [
    ["规模得分", "年净GMV / 三方案最高年净GMV × 100", D("0.25"), "衡量招商供给规模"],
    ["平台收益得分", "平台净收益 / 三方案最高平台净收益 × 100", D("0.30"), "衡量平台侧绝对收益"],
    ["商家得分", "商家贡献毛利 / 三方案最高商家贡献毛利 × 100", D("0.20"), "衡量商家可持续投入能力"],
    ["资源得分", "已分配资源槽位 / 申请资源槽位 × 100", D("0.10"), "衡量资源可行性"],
    ["风险得分", "1 - min(平均应收敞口/300万元上限,1) 后 × 100", D("0.10"), "衡量账期资金风险"],
    ["ROI得分", "min(平台ROI/1.5,1) × 100", D("0.05"), "衡量投入产出效率"],
]
write_table(ws3, 1, ["评分维度", "计算规则", "权重", "用途"], score_rows,
            fmts={3: PCT6_FMT}, widths=[18, 72, 10, 50],
            title=f"{ENTITY} · 附件02 合作方案决策评分规则",
            notes=["综合得分=规模25%+平台收益30%+商家20%+资源10%+风险10%+ROI5%。评分用于方案排序，不替代底线合规。"])
ws4 = wb.create_sheet("审批权限与底线")
rows = [
    ["扣点底线", "标准版6.2%、资源加持版6.0%、战略版5.8%", "低于底线须投委会审批；普通招商授权不得突破"],
    ["账期上限", "T+30", "初始诉求T+35不得进入签约文本；T+30必须附保证金和动态额度"],
    ["资源库存", "不得超卖", "库存不足时只能转次月或同级替补，不得口头承诺"],
    ["大促资源锁量", "排期冻结前完成", "双11与618资源须在锁量后上线"],
    ["质量一票否决", "重大违规0次", "发生重大质量或合规违规即终止战略资源"],
]
write_table(ws4, 1, ["控制项", "底线/权限", "执行说明"], rows,
            widths=[20, 42, 82], title=f"{ENTITY} · 附件02 审批权限与合作底线")
wb.save(os.path.join(ATT, "附件02_平台招商政策与合作约束矩阵.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 资源位库存与联合营销日历
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "营销日历与效率参数"
rows = []
for i, month in enumerate(MONTHS):
    rows.append([month, CAMPAIGN_THEMES[i], MARKETING_WEIGHTS[i], MARKETING_MULT[i],
                 "开学/大促/换季节奏", "平台营销日历与历史转化复盘"])
write_table(ws, 1, ["月份", "营销主题", "年度投入分布权重", "营销增量GMV系数", "排期依据", "证据来源"], rows,
            fmts={3: PCT6_FMT, 4: NUM2_FMT}, widths=[12, 24, 18, 18, 40, 36],
            title=f"{ENTITY} · 附件03 {PLAN_YEAR}联合营销日历与效率参数",
            notes=["口径：营销增量GMV=当月联合营销投入×营销增量GMV系数；系数是投入产出参数，不是最终GMV结果。"])
ws2 = wb.create_sheet("资源位库存矩阵")
rows = []
for i, month in enumerate(MONTHS):
    for rt, meta in RESOURCE_TYPES.items():
        rows.append([month, rt, meta["name"], RESOURCE_INVENTORY[rt][i], "平台资源排期系统"])
write_table(ws2, 1, ["月份", "资源编码", "资源类型", "可售库存槽位", "证据来源"], rows,
            fmts={4: INT_FMT}, widths=[12, 10, 18, 14, 34],
            title=f"{ENTITY} · 附件03 月度资源位库存矩阵",
            notes=["口径：库存为平台可售槽位数；已售给其他商家的库存不得挪用。"])
ws3 = wb.create_sheet("资源位单位参数")
rows = []
for rt, meta in RESOURCE_TYPES.items():
    rows.append([rt, meta["name"], meta["inc"], meta["opp_cost"], "单槽增量GMV按同类KA活动复盘；机会成本为平台内部转移定价"])
write_table(ws3, 1, ["资源编码", "资源类型", "单槽增量GMV万元", "单槽机会成本万元", "参数说明"], rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT}, widths=[10, 18, 18, 18, 86],
            title=f"{ENTITY} · 附件03 资源位增量与机会成本参数")
ws4 = wb.create_sheet("方案资源需求矩阵")
rows = []
for plan in PLANS:
    for i, month in enumerate(MONTHS):
        for rt, meta in RESOURCE_TYPES.items():
            rows.append([plan, month, rt, meta["name"], requested_slots(plan, rt, i), "招商方案测算需求"])
write_table(ws4, 1, ["方案", "月份", "资源编码", "资源类型", "申请槽位", "需求来源"], rows,
            fmts={5: INT_FMT}, widths=[14, 12, 10, 18, 12, 34],
            title=f"{ENTITY} · 附件03 三方案资源位申请需求矩阵",
            notes=["口径：申请槽位是需求输入，不是库存分配结果；交付物必须按库存逐月逐类型封顶复算。"])
wb.save(os.path.join(ATT, "附件03_资源位库存与联合营销日历.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 风险条款库与履约服务SLA
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险条款库"
risk_rows = [
    ["RC-01", "扣点底线保护", "适用扣点率低于方案底线", "条款强制", "低于5.8%须投委会审批且不得由招商经理单方承诺"],
    ["RC-02", "GMV对赌与资源回收", "连续2个月净GMV达成率低于80%", "战略版必备", "未达标月份次月资源降级并回收未消耗资源"],
    ["RC-03", "资源库存保护", "申请槽位超过库存", "条款强制", "不得超卖；差额转次月同等级位或同级替补"],
    ["RC-04", "账期风控上限", "账期超过T+30", "条款强制", "拒绝进入签约文本；T+30须配置保证金和动态额度"],
    ["RC-05", "保证金补足", "应收敞口超过保证金覆盖要求", "资源加持/战略必备", "3个工作日内补足，逾期降至T+7"],
    ["RC-06", "质量一票否决", "重大质量违规或批次安全事故", "全方案必备", "立即下架并终止战略资源"],
    ["RC-07", "履约缺货保护", "大促缺货率超过3%", "全方案必备", "缺货SKU暂停资源并扣减次月排期"],
    ["RC-08", "价格力维护", "同款在其他渠道低价销售且未同步", "战略版必备", "平台可取消价格补贴并要求价差补偿"],
    ["RC-09", "首发与供给优先", "战略款未能按约首发", "战略版必备", "扣减资源位并重新核定扣点激励"],
    ["RC-10", "数据合规", "未经授权导出消费者个人信息", "全方案必备", "一票否决并移交法务"],
    ["RC-11", "联合营销审计", "商家营销投入凭证不完整", "全方案必备", "未核销部分不计入次年权益"],
    ["RC-12", "退出与库存清算", "提前终止合作", "全方案必备", "按已发生资源成本、未结算货款和库存责任分项清算"],
]
write_table(ws, 1, ["条款编号", "条款主题", "触发条件", "适用范围", "谈判底线/动作"], risk_rows,
            widths=[10, 22, 48, 20, 76], title=f"{ENTITY} · 附件04 合作风险条款库")
ws2 = wb.create_sheet("履约服务SLA")
sla_rows = [
    ["48小时发货率", D("0.950"), "低于95%触发履约预警", "物流履约周报"],
    ["大促缺货率", D("0.030"), "超过3%暂停缺货SKU资源", "大促库存日报"],
    ["品质退货率", D("0.035"), "超过3.5%触发质量整改", "售后质量月报"],
    ["客服响应时长", 30, "平均响应不超过30秒", "客服系统"],
    ["售后处理时长", 48, "售后工单48小时内闭环", "售后系统"],
    ["大货翻单交期", 15, "战略款翻单不超过15天", "供应链排产表"],
]
write_table(ws2, 1, ["SLA指标", "底线值", "触发动作", "证据来源"], sla_rows,
            fmts={2: PCT6_FMT}, widths=[22, 14, 58, 32],
            title=f"{ENTITY} · 附件04 履约服务SLA输入")
ws3 = wb.create_sheet("联合营销权责")
rows = []
for plan in PLANS:
    inp = PLAN_INPUT[plan]
    rows.append([plan, inp["merchant_mkt"], inp["platform_mkt"], "商家负责货品、直播脚本、达人素材与投放凭证", "平台负责排期、流量运营、活动页搭建与复盘"])
write_table(ws3, 1, ["方案", "商家投入万元/年", "平台投入万元/年", "商家责任", "平台责任"], rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT}, widths=[14, 18, 16, 72, 72],
            title=f"{ENTITY} · 附件04 联合营销权责分工")
ws4 = wb.create_sheet("谈判边界输入")
rows = [
    ["扣点诉求", "商家初始诉求5.5%", "低于战略版5.8%底线", "只能以GMV对赌和资源回收换取5.8%，不得继续下调"],
    ["账期诉求", "商家初始诉求T+35", "超过T+30风控上限", "签约文本最多T+30，并配置保证金与动态额度"],
    ["资源诉求", "战略版2026-11首页焦点图4个、搜索热推11个、大促海景房3个", "当月库存分别为3/10/2", "不得超卖，需替补或转月"],
]
write_table(ws4, 1, ["边界主题", "输入事实", "约束判断输入", "谈判处理原则"], rows,
            widths=[16, 62, 44, 74], title=f"{ENTITY} · 附件04 商家谈判边界输入",
            notes=["口径：本表只记录谈判输入和约束，不输出最终测算数值。"])
wb.save(os.path.join(ATT, "附件04_风险条款库与履约服务SLA.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 平台成本收益测算参数台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "收益成本参数"
param_rows = [
    ["营销服务净收益率", MKT_SERVICE_MARGIN, "商家平台营销投入中平台可确认净收益比例", "财务口径"],
    ["资金成本年利率", FUNDING_RATE, "平台垫资资金成本", "财务资金部"],
    ["支付通道成本率", PAYMENT_COST_RATE, "按净GMV计提", "支付结算部"],
    ["违约损失率", LGD_RATE, "扣除保证金后的违约损失比例", "风控模型"],
    ["商家履约成本率", FULFILLMENT_COST_RATE, "仓配、包材、逆向物流等按净GMV估计", "商家报价与平台复盘"],
    ["应收敞口上限万元", EXPOSURE_CAP, "单商家平均应收敞口上限", "风控授权矩阵"],
    ["账期风控上限天数", MAX_SETTLE_DAYS, "KA商家普通授权上限", "风控授权矩阵"],
]
write_table(ws, 1, ["参数", "数值", "用途", "来源"], param_rows,
            widths=[24, 18, 66, 34], title=f"{ENTITY} · 附件05 平台收益成本参数")
for rr in range(4, 9):
    ws.cell(row=rr, column=2).number_format = PCT6_FMT
ws.cell(row=9, column=2).number_format = NUM2_FMT
ws.cell(row=10, column=2).number_format = INT_FMT
ws2 = wb.create_sheet("账期风控参数")
rows = [
    ["T+7", 7, D("0.005"), "标准账期", "低风险"],
    ["T+15", 15, D("0.008"), "资源加持账期", "中低风险"],
    ["T+30", 30, D("0.012"), "战略账期上限", "须保证金和动态额度"],
    ["T+35", 35, "不适用", "商家初始诉求", "超过授权上限，不得签约"],
]
write_table(ws2, 1, ["账期档位", "天数", "违约概率参数", "用途", "风控结论"], rows,
            fmts={2: INT_FMT, 3: PCT6_FMT}, widths=[14, 10, 16, 34, 52],
            title=f"{ENTITY} · 附件05 账期风控参数")
ws3 = wb.create_sheet("成本收益口径")
rows = [
    ["扣点收入", "年净GMV × 适用扣点率", "万元，ROUND_HALF_UP保留2位"],
    ["营销服务净收入", "商家营销投入 × 营销服务净收益率", "万元，平台投入不计入收入"],
    ["资源机会成本", "已分配槽位 × 单槽机会成本", "万元，按库存封顶后的实际分配计算"],
    ["平均应收敞口", "年净GMV × 账期天数 ÷ 365", "万元"],
    ["融资成本", "平均应收敞口 × 资金成本年利率", "万元"],
    ["支付通道成本", "年净GMV × 支付通道成本率", "万元"],
    ["风险预期损失", "max(平均应收敞口-保证金,0) × 违约概率 × 违约损失率", "万元"],
    ["平台净收益", "扣点收入+营销服务净收入-平台投入-资源机会成本-融资成本-支付通道成本-专项运营成本-风险预期损失", "金额勾稽差必须为0"],
]
write_table(ws3, 1, ["项目", "计算口径", "精度/说明"], rows,
            widths=[24, 104, 58], title=f"{ENTITY} · 附件05 平台成本收益测算口径")
ws4 = wb.create_sheet("数据精度口径")
rows = [
    ["金额单位", "万元人民币", "除SKU元/件外，方案测算金额均为万元"],
    ["金额精度", "2位小数", "Decimal + ROUND_HALF_UP"],
    ["比例精度", "6位小数", "以比例值存储，显示为百分比"],
    ["日期口径", "自然日", "账期T+N中的N为自然日"],
    ["净GMV", "总GMV × (1-加权退货率)", "按月度计算后求和"],
]
write_table(ws4, 1, ["口径项", "口径值", "说明"], rows,
            widths=[20, 44, 82], title=f"{ENTITY} · 附件05 数据精度与统计口径")
wb.save(os.path.join(ATT, "附件05_平台成本收益测算参数台账.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：KA定制化合作方案（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "合作方案总览"
ws_month = wb.create_sheet("月度经营测算")
ws_res = wb.create_sheet("资源位配置与库存")
ws_sku = wb.create_sheet("SKU供给与商品经济")
ws_terms = wb.create_sheet("扣点阶梯与商务条款")
ws_pnl = wb.create_sheet("平台成本收益测算")
ws_risk = wb.create_sheet("账期风控与资金占用")
ws_score = wb.create_sheet("方案对比与评分")
ws_case = wb.create_sheet("边界判例库")
ws_clause = wb.create_sheet("风险条款与谈判底线")
ws_action = wb.create_sheet("决策建议与实施路线")

MONTH_FIRST = 4
MONTH_LAST = MONTH_FIRST + len(monthly_rows) - 1
RES_FIRST = 4
RES_LAST = RES_FIRST + len(resource_rows) - 1
SKU_FIRST = 4
SKU_LAST = SKU_FIRST + len(SKU_INPUT) - 1
PLAN_FIRST = 4
PLAN_LAST = PLAN_FIRST + len(PLANS) - 1
plan_row = {p: PLAN_FIRST + i for i, p in enumerate(PLANS)}

# ---- SKU供给与商品经济 ----
sku_header = ["SKU编码", "类目", "供货成本元/件", "平台售价元/件", "GMV权重", "单件毛利额元", "单品毛利率",
              "退货率", "月产能件", "大货交期天", "质量通过率", "GMV加权毛利贡献", "GMV加权退货贡献",
              "GMV加权售价贡献", "GMV加权成本贡献"]
for c, h in enumerate(sku_header, 1):
    put(ws_sku, 3, c, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1, value=f"{ENTITY} · {MERCHANT} SKU供给与商品经济").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_header))
for i, x in enumerate(SKU_INPUT, SKU_FIRST):
    margin_amt = x["sale_price"] - x["cost_price"]
    margin_rate = (x["sale_price"] - x["cost_price"]) / x["sale_price"]
    vals = [
        x["sku"], x["category"], x["cost_price"], x["sale_price"], x["weight"],
        (f"=D{i}-C{i}", margin_amt),
        (f"=ROUND((D{i}-C{i})/D{i},6)", q6(margin_rate)),
        x["return_rate"], x["monthly_capacity"], x["lead_time"], x["quality_pass"],
        (f"=E{i}*G{i}", x["weight"] * margin_rate),
        (f"=E{i}*H{i}", x["weight"] * x["return_rate"]),
        (f"=E{i}*D{i}", x["weight"] * x["sale_price"]),
        (f"=E{i}*C{i}", x["weight"] * x["cost_price"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {3, 4, 6}: fmt = NUM2_FMT
        elif col in {5, 7, 8, 11, 12, 13}: fmt = PCT6_FMT
        elif col in {9, 10}: fmt = INT_FMT
        elif col in {14, 15}: fmt = NUM2_FMT
        put(ws_sku, i, col, val, fmt=fmt)
summary_rows = [
    (29, "SKU数/权重闭合", (f"=COUNTA(A{SKU_FIRST}:A{SKU_LAST})", len(SKU_INPUT)), (f"=SUM(E{SKU_FIRST}:E{SKU_LAST})", D("1"))),
    (30, "GMV加权商品毛利率", "", (f"=ROUND(SUM(L{SKU_FIRST}:L{SKU_LAST}),6)", q6(WEIGHTED_MARGIN))),
    (31, "GMV加权退货率", "", (f"=ROUND(SUM(M{SKU_FIRST}:M{SKU_LAST}),6)", q6(WEIGHTED_RETURN))),
    (32, "GMV加权平台售价元/件", "", (f"=ROUND(SUM(N{SKU_FIRST}:N{SKU_LAST}),2)", q2(WEIGHTED_SALE))),
    (33, "GMV加权供货成本元/件", "", (f"=ROUND(SUM(O{SKU_FIRST}:O{SKU_LAST}),2)", q2(WEIGHTED_COST))),
]
for rr, label, cnt, val in summary_rows:
    put(ws_sku, rr, 1, label, bold=True)
    if cnt != "":
        put(ws_sku, rr, 4, cnt, fmt=INT_FMT)
    fmt = PCT6_FMT if rr in {30, 31} else NUM2_FMT
    if rr == 29:
        fmt = PCT6_FMT
    put(ws_sku, rr, 5, val, fmt=fmt)
autowidth(ws_sku, [14, 14, 14, 14, 12, 14, 12, 12, 12, 12, 12, 16, 16, 16, 16])
wrap_all(ws_sku)

# ---- 资源位配置与库存 ----
res_header = ["方案", "月份", "资源编码", "资源类型", "申请槽位", "库存槽位", "分配槽位", "未满足槽位",
              "单槽增量GMV万元", "分配增量GMV万元", "单槽机会成本万元", "资源机会成本万元", "库存状态", "替补动作"]
for c, h in enumerate(res_header, 1):
    put(ws_res, 3, c, h, bold=True, fill=HDR_FILL)
ws_res.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 资源位配置与库存封顶").font = TITLE_FONT
ws_res.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(res_header))
for i, r in enumerate(resource_rows, RES_FIRST):
    vals = [
        r["plan"], r["month"], r["rtype"], r["rname"], r["req"], r["inv"],
        (f"=MIN(E{i},F{i})", r["alloc"]),
        (f"=E{i}-G{i}", r["unmet"]),
        r["unit_inc"],
        (f"=ROUND(G{i}*I{i},2)", r["inc"]),
        r["unit_cost"],
        (f"=ROUND(G{i}*K{i},2)", r["cost"]),
        (f"=IF(H{i}>0,\"不足\",IF(G{i}=F{i},\"压线\",\"充足\"))", r["status"]),
        r["fallback"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {5, 6, 7, 8} else NUM2_FMT if col in {9, 10, 11, 12} else None
        put(ws_res, i, col, val, fmt=fmt)
autowidth(ws_res, [14, 12, 10, 18, 10, 10, 10, 10, 16, 16, 16, 16, 10, 70])
wrap_all(ws_res)

# ---- 月度经营测算 ----
month_header = ["方案", "月份", "无资源基线GMV万元", "营销权重", "联合营销投入万元", "营销增量系数",
                "营销增量GMV万元", "资源增量GMV万元", "总GMV万元", "加权退货率", "净GMV万元",
                "申请槽位", "分配槽位", "未满足槽位", "月度主题"]
for c, h in enumerate(month_header, 1):
    put(ws_month, 3, c, h, bold=True, fill=HDR_FILL)
ws_month.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 月度经营测算").font = TITLE_FONT
ws_month.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(month_header))
for i, m in enumerate(monthly_rows, MONTH_FIRST):
    tr = plan_row[m["plan"]]
    vals = [
        m["plan"], m["month"], m["base"], m["weight"],
        (f"=ROUND('扣点阶梯与商务条款'!$I${tr}*D{i},2)", m["mkt_spend"]),
        m["mult"],
        (f"=ROUND(E{i}*F{i},2)", m["mkt_inc"]),
        (f"=SUMIFS('资源位配置与库存'!$J${RES_FIRST}:$J${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i},'资源位配置与库存'!$B${RES_FIRST}:$B${RES_LAST},B{i})", m["resource_inc"]),
        (f"=ROUND(C{i}+G{i}+H{i},2)", m["gross"]),
        (f"='SKU供给与商品经济'!$E$31", q6(WEIGHTED_RETURN)),
        (f"=ROUND(I{i}*(1-J{i}),2)", m["net"]),
        (f"=SUMIFS('资源位配置与库存'!$E${RES_FIRST}:$E${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i},'资源位配置与库存'!$B${RES_FIRST}:$B${RES_LAST},B{i})", m["req_slots"]),
        (f"=SUMIFS('资源位配置与库存'!$G${RES_FIRST}:$G${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i},'资源位配置与库存'!$B${RES_FIRST}:$B${RES_LAST},B{i})", m["alloc_slots"]),
        (f"=L{i}-M{i}", m["unmet_slots"]),
        m["theme"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {3, 5, 7, 8, 9, 11}: fmt = NUM2_FMT
        elif col in {4, 6, 10}: fmt = PCT6_FMT if col != 6 else NUM2_FMT
        elif col in {12, 13, 14}: fmt = INT_FMT
        put(ws_month, i, col, val, fmt=fmt)
autowidth(ws_month, [14, 12, 18, 12, 18, 14, 18, 18, 14, 12, 14, 10, 10, 10, 22])
wrap_all(ws_month)

# ---- 扣点阶梯与商务条款 ----
terms_header = ["方案", "年净GMV万元", "适用阶梯", "适用扣点率", "扣点底线率", "底线压线标记",
                "商家营销投入万元", "平台营销投入万元", "联合营销投入万元", "审批账期天数", "账期风控上限天数",
                "账期合规", "保证金万元", "专项运营成本万元", "商家接入成本万元", "违约概率参数", "方案定位"]
for c, h in enumerate(terms_header, 1):
    put(ws_terms, 3, c, h, bold=True, fill=HDR_FILL)
ws_terms.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 扣点阶梯与商务条款").font = TITLE_FONT
ws_terms.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(terms_header))
rate_formula = lambda r: (f"=IF(A{r}=\"标准版\",IF(B{r}>=3500,0.062,IF(B{r}>=2500,0.063,IF(B{r}>=1500,0.065,0.068))),"
                          f"IF(A{r}=\"资源加持版\",IF(B{r}>=3500,0.06,IF(B{r}>=2500,0.061,IF(B{r}>=1500,0.063,0.066))),"
                          f"IF(B{r}>=3500,0.058,IF(B{r}>=2500,0.059,IF(B{r}>=1500,0.061,0.064)))))")
for plan in PLANS:
    i = plan_row[plan]
    x = plan_metrics[plan]
    inp = PLAN_INPUT[plan]
    vals = [
        plan,
        (f"=SUMIFS('月度经营测算'!$K${MONTH_FIRST}:$K${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},A{i})", x["net"]),
        (f"=IF(B{i}>=3500,\"3500万以上\",IF(B{i}>=2500,\"2500-3500万\",IF(B{i}>=1500,\"1500-2500万\",\"0-1500万\")))", x["tier"]),
        (rate_formula(i), x["rate"]),
        inp["floor"],
        (f"=IF(D{i}=E{i},\"是\",\"否\")", "是" if x["floor_hit"] else "否"),
        inp["merchant_mkt"], inp["platform_mkt"],
        (f"=ROUND(G{i}+H{i},2)", inp["merchant_mkt"] + inp["platform_mkt"]),
        inp["days"], MAX_SETTLE_DAYS,
        (f"=IF(J{i}<=K{i},\"合规\",\"超限\")", "合规" if inp["days"] <= MAX_SETTLE_DAYS else "超限"),
        inp["deposit"], inp["op_cost"], inp["integration"], inp["default_prob"], inp["intro"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 7, 8, 9, 13, 14, 15}: fmt = NUM2_FMT
        elif col in {4, 5, 16}: fmt = PCT6_FMT
        elif col in {10, 11}: fmt = INT_FMT
        put(ws_terms, i, col, val, fmt=fmt)
autowidth(ws_terms, [14, 16, 16, 12, 12, 12, 18, 18, 18, 14, 16, 10, 12, 18, 18, 14, 74])
wrap_all(ws_terms)

# ---- 账期风控与资金占用 ----
risk_header = ["方案", "年净GMV万元", "审批账期天数", "平均应收敞口万元", "敞口上限万元", "额度占用率",
               "资金成本年利率", "融资成本万元", "保证金万元", "扣除保证金后敞口万元", "违约概率", "违约损失率",
               "风险预期损失万元", "风控结论", "商家初始诉求天数", "初始诉求超限天数", "调整说明"]
for c, h in enumerate(risk_header, 1):
    put(ws_risk, 3, c, h, bold=True, fill=HDR_FILL)
ws_risk.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 账期风控与资金占用").font = TITLE_FONT
ws_risk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(risk_header))
for plan in PLANS:
    i = plan_row[plan]
    x = plan_metrics[plan]
    inp = PLAN_INPUT[plan]
    over_days = max(inp["initial_days"] - MAX_SETTLE_DAYS, 0)
    if inp["initial_days"] > MAX_SETTLE_DAYS:
        adjust = f"初始T+{inp['initial_days']}超过T+{MAX_SETTLE_DAYS}上限，签约最多T+{MAX_SETTLE_DAYS}并配置保证金{inp['deposit']}万元"
    elif x["exposure_use"] >= D("0.95"):
        adjust = "额度占用接近上限，须月度复核"
    else:
        adjust = "账期与额度均在授权范围内"
    conclusion = "压线复核" if x["exposure_use"] >= D("0.95") else "通过"
    vals = [
        plan, (f"='扣点阶梯与商务条款'!B{i}", x["net"]), inp["days"],
        (f"=ROUND(B{i}*C{i}/365,2)", x["exposure"]), EXPOSURE_CAP,
        (f"=ROUND(D{i}/E{i},6)", x["exposure_use"]), FUNDING_RATE,
        (f"=ROUND(D{i}*G{i},2)", x["fin_cost"]), inp["deposit"],
        (f"=MAX(D{i}-I{i},0)", x["risk_exposure"]), inp["default_prob"], LGD_RATE,
        (f"=ROUND(J{i}*K{i}*L{i},2)", x["expected_loss"]),
        (f"=IF(C{i}>30,\"拒绝\",IF(D{i}>E{i},\"拒绝\",IF(F{i}>=0.95,\"压线复核\",\"通过\")))", conclusion),
        inp["initial_days"],
        (f"=MAX(O{i}-30,0)", over_days),
        adjust,
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 4, 5, 8, 9, 10, 13}: fmt = NUM2_FMT
        elif col in {6, 7, 11, 12}: fmt = PCT6_FMT
        elif col in {3, 15, 16}: fmt = INT_FMT
        put(ws_risk, i, col, val, fmt=fmt)
autowidth(ws_risk, [14, 16, 14, 18, 14, 12, 14, 14, 12, 20, 12, 12, 18, 12, 16, 16, 88])
wrap_all(ws_risk)

# ---- 平台成本收益测算 ----
pnl_header = ["方案", "年净GMV万元", "适用扣点率", "扣点收入万元", "商家营销投入万元", "营销服务净收入万元",
              "平台收益合计万元", "平台联合营销成本万元", "资源机会成本万元", "平均应收敞口万元", "融资成本万元",
              "支付通道成本万元", "专项运营成本万元", "风险预期损失万元", "平台成本合计万元", "平台净收益万元",
              "平台ROI", "收益勾稽差万元", "成本勾稽差万元", "每万元净GMV平台净收益"]
for c, h in enumerate(pnl_header, 1):
    put(ws_pnl, 3, c, h, bold=True, fill=HDR_FILL)
ws_pnl.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 平台成本收益测算").font = TITLE_FONT
ws_pnl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pnl_header))
for plan in PLANS:
    i = plan_row[plan]
    x = plan_metrics[plan]
    vals = [
        plan,
        (f"='扣点阶梯与商务条款'!B{i}", x["net"]),
        (f"='扣点阶梯与商务条款'!D{i}", x["rate"]),
        (f"=ROUND(B{i}*C{i},2)", x["commission"]),
        (f"='扣点阶梯与商务条款'!G{i}", PLAN_INPUT[plan]["merchant_mkt"]),
        (f"=ROUND(E{i}*0.72,2)", x["ad_net"]),
        (f"=ROUND(D{i}+F{i},2)", x["revenue"]),
        (f"='扣点阶梯与商务条款'!H{i}", PLAN_INPUT[plan]["platform_mkt"]),
        (f"=SUMIFS('资源位配置与库存'!$L${RES_FIRST}:$L${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i})", x["resource_cost"]),
        (f"='账期风控与资金占用'!D{i}", x["exposure"]),
        (f"='账期风控与资金占用'!H{i}", x["fin_cost"]),
        (f"=ROUND(B{i}*0.0035,2)", x["pay_cost"]),
        (f"='扣点阶梯与商务条款'!N{i}", PLAN_INPUT[plan]["op_cost"]),
        (f"='账期风控与资金占用'!M{i}", x["expected_loss"]),
        (f"=ROUND(H{i}+I{i}+K{i}+L{i}+M{i}+N{i},2)", x["total_cost"]),
        (f"=ROUND(G{i}-O{i},2)", x["net_benefit"]),
        (f"=ROUND(P{i}/O{i},6)", x["roi"]),
        (f"=ROUND(G{i}-D{i}-F{i},2)", D("0.00")),
        (f"=ROUND(O{i}-H{i}-I{i}-K{i}-L{i}-M{i}-N{i},2)", D("0.00")),
        (f"=ROUND(P{i}/B{i},6)", q6(x["net_benefit"] / x["net"])),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 18, 19}: fmt = NUM2_FMT
        elif col in {3, 17, 20}: fmt = PCT6_FMT
        put(ws_pnl, i, col, val, fmt=fmt)
autowidth(ws_pnl, [14, 16, 12, 16, 18, 18, 18, 20, 18, 18, 14, 18, 18, 18, 18, 16, 12, 16, 16, 20])
wrap_all(ws_pnl)

# ---- 方案对比与评分 ----
score_header = ["方案", "年净GMV万元", "平台净收益万元", "商家贡献毛利万元", "资源满足率", "额度占用率", "平台ROI",
                "规模得分", "平台收益得分", "商家得分", "资源得分", "风险得分", "ROI得分", "综合得分", "推荐排序", "决策建议"]
for c, h in enumerate(score_header, 1):
    put(ws_score, 3, c, h, bold=True, fill=HDR_FILL)
ws_score.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 三方案对比与决策评分").font = TITLE_FONT
ws_score.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(score_header))
for plan in PLANS:
    i = plan_row[plan]
    x = plan_metrics[plan]
    decision = "主推：附扣点底线、资源库存和账期风控条件" if x["rank"] == 1 else ("备选：战略风控不通过时启用" if x["rank"] == 2 else "底线报价：用于谈判锚点")
    vals = [
        plan,
        (f"='平台成本收益测算'!B{i}", x["net"]),
        (f"='平台成本收益测算'!P{i}", x["net_benefit"]),
        (f"=ROUND(B{i}*'SKU供给与商品经济'!$E$30-'平台成本收益测算'!D{i}-'扣点阶梯与商务条款'!G{i}-B{i}*0.085-'扣点阶梯与商务条款'!O{i},2)", x["merchant_contrib"]),
        (f"=ROUND(SUMIFS('资源位配置与库存'!$G${RES_FIRST}:$G${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i})/SUMIFS('资源位配置与库存'!$E${RES_FIRST}:$E${RES_LAST},'资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST},A{i}),6)", x["fulfillment_rate"]),
        (f"='账期风控与资金占用'!F{i}", x["exposure_use"]),
        (f"='平台成本收益测算'!Q{i}", x["roi"]),
        (f"=ROUND(B{i}/MAX($B${PLAN_FIRST}:$B${PLAN_LAST})*100,2)", x["scale_score"]),
        (f"=ROUND(C{i}/MAX($C${PLAN_FIRST}:$C${PLAN_LAST})*100,2)", x["benefit_score"]),
        (f"=ROUND(D{i}/MAX($D${PLAN_FIRST}:$D${PLAN_LAST})*100,2)", x["merchant_score"]),
        (f"=ROUND(E{i}*100,2)", x["resource_score"]),
        (f"=ROUND((1-MIN(F{i},1))*100,2)", x["risk_score"]),
        (f"=ROUND(MIN(G{i}/1.5,1)*100,2)", x["roi_score"]),
        (f"=ROUND(H{i}*0.25+I{i}*0.3+J{i}*0.2+K{i}*0.1+L{i}*0.1+M{i}*0.05,2)", x["weighted_score"]),
        (f"=RANK(N{i},$N${PLAN_FIRST}:$N${PLAN_LAST})", x["rank"]),
        decision,
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 3, 4}: fmt = NUM2_FMT
        elif col in {5, 6, 7}: fmt = PCT6_FMT
        elif col in {8, 9, 10, 11, 12, 13, 14}: fmt = SCORE_FMT
        elif col == 15: fmt = INT_FMT
        put(ws_score, i, col, val, fmt=fmt)
autowidth(ws_score, [14, 16, 16, 18, 12, 12, 12, 12, 14, 12, 12, 12, 12, 12, 10, 54])
wrap_all(ws_score)

# ---- 边界判例库 ----
case_header = ["判例编号", "判例类型", "触发事实", "复算口径", "量化结果", "合同/方案处理", "责任角色"]
for c, h in enumerate(case_header, 1):
    put(ws_case, 3, c, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
sx = plan_metrics["战略版"]
rx = plan_metrics["资源加持版"]
nov_h = next(r for r in strategic_nov if r["rtype"] == "H")
nov_s = next(r for r in strategic_nov if r["rtype"] == "S")
nov_m = next(r for r in strategic_nov if r["rtype"] == "M")
case_rows = [
    ["BC-01", "扣点底线压线", f"战略版年净GMV{fmt_money(sx['net'])}万元，达到3500万以上阶梯", "适用扣点率=方案底线率", "5.800000%=5.800000%",
     "允许按5.8%签约；任何进一步下调均须投委会审批，招商授权不得承诺商家初始5.5%诉求", "招商负责人/财务BP"],
    ["BC-02", "资源位库存不足", "战略版2026-11首页焦点图申请4个、库存3个", "分配=MIN(申请,库存)，未满足=申请-分配", f"首页焦点图缺口{nov_h['unmet']}个；搜索热推缺口{nov_s['unmet']}个；大促海景房缺口{nov_m['unmet']}个",
     "不得超卖；3个缺口转次月同等级位或用同级搜索/类目位补足，并在合同附件列明", "平台资源运营"],
    ["BC-03", "账期风控上限", "商家初始诉求T+35，超过T+30上限5天", "审批账期最多T+30；平均应收敞口=净GMV×30/365", f"战略版T+30为上限压线；平均应收敞口{fmt_money(sx['exposure'])}万元，占300万元上限{pct6_percent(sx['exposure'], EXPOSURE_CAP)}",
     "拒绝T+35；T+30须配置60万元保证金、动态额度和月度复核", "风控/资金结算"],
    ["BC-04", "扣点阶梯跳档", f"资源加持版年净GMV{fmt_money(rx['net'])}万元，超过2500万元跳档点{fmt_money(rx['net'] - D('2500'))}万元", "达到2500万后适用2500-3500万阶梯", "适用扣点率6.100000%",
     "在谈判中说明跳档不是分段返利，而是年度达成后全量适用；若净GMV回落至2500万以下则回到6.3%", "财务BP"],
    ["BC-05", "资源库存压线", "战略版除2026-11部分资源外，多数大促月份申请量等于库存上限", "申请=库存时状态为压线", "库存恰好用尽，未满足槽位为0",
     "排期冻结前完成锁量；锁量失败不得写入商家承诺", "平台资源运营"],
]
for ri, row in enumerate(case_rows, 4):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 20, 62, 54, 52, 84, 24])
wrap_all(ws_case)

# ---- 风险条款与谈判底线 ----
clause_rows = risk_rows
write_table(ws_clause, 1, ["条款编号", "条款主题", "触发条件", "适用范围", "谈判底线/动作"], clause_rows,
            widths=[10, 22, 48, 20, 76], title=f"{ENTITY} · {BATCH} 风险条款与谈判底线",
            notes=["执行口径：RC-01/RC-03/RC-04为强制条款，不因商家规模或资源投入让渡；其余条款按方案层级写入合同附件。"])

# ---- 决策建议与实施路线 ----
action_rows = [
    ["推荐结论", f"主推{RECOMMENDED}：综合得分{fmt_money(plan_metrics[RECOMMENDED]['weighted_score'])}分，年净GMV{fmt_money(plan_metrics[RECOMMENDED]['net'])}万元，平台净收益{fmt_money(plan_metrics[RECOMMENDED]['net_benefit'])}万元；签约前提是扣点不低于5.8%、资源不超卖、账期不超过T+30。", "方案对比与评分"],
    ["备选路径", f"若风控不接受战略版额度占用{pct6_percent(plan_metrics['战略版']['exposure'], EXPOSURE_CAP)}，启用{FALLBACK}：年净GMV{fmt_money(plan_metrics[FALLBACK]['net'])}万元，平台净收益{fmt_money(plan_metrics[FALLBACK]['net_benefit'])}万元；标准版仅作底线报价锚点。", "平台成本收益测算"],
    ["2026-06-18前", "完成扣点底线、账期上限和资源库存三项红线确认；冻结2026-11大促资源缺口替补方案。", "边界判例库"],
    ["2026-07-01", "合同生效；完成商家系统接入、首批24个SKU上架、保证金到账和首页/类目资源排期。", "SKU供给与商品经济"],
    ["2026-09-01", "开学季复盘：核对净GMV达成率、48小时发货率、缺货率和营销凭证，决定是否释放双11战略资源。", "月度经营测算"],
    ["2026-11-30", "双11复盘：复核资源缺口替补执行、扣点跳档预测、应收敞口和品质退货率。", "资源位配置与库存"],
    ["2027-06-30", "年度结算：按净GMV适用扣点阶梯，核销联合营销投入，评估次年战略续约和资源升级。", "扣点阶梯与商务条款"],
]
write_table(ws_action, 1, ["节点/结论", "动作与判断", "依据位置"], action_rows,
            widths=[18, 132, 38], title=f"{ENTITY} · {BATCH} 决策建议与实施路线",
            notes=[f"出具主体：{LEGAL_ENTITY}平台招商、财务BP、风控、资源运营与品类运营联合评审；谈判截止{NEGOTIATION_DATE.isoformat()}。"])

# ---- 合作方案总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 定制化合作方案总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for c, h in enumerate(["指标", "标准版", "资源加持版", "战略版", "口径/校验"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
summary_specs = [
    ("年总GMV万元", "gross", NUM2_FMT, "月度经营测算逐年求和"),
    ("年净GMV万元", "net", NUM2_FMT, "扣除加权退货率后净GMV"),
    ("营销增量GMV万元", "marketing_inc", NUM2_FMT, "联合营销投入×月度效率系数"),
    ("资源增量GMV万元", "resource_inc", NUM2_FMT, "按库存封顶后的资源分配计算"),
    ("适用扣点率", "rate", PCT6_FMT, "年度净GMV阶梯全量适用"),
    ("扣点收入万元", "commission", NUM2_FMT, "净GMV×适用扣点率"),
    ("联合营销投入万元", "total_mkt", NUM2_FMT, "商家投入+平台投入"),
    ("资源满足率", "fulfillment_rate", PCT6_FMT, "分配槽位/申请槽位"),
    ("未满足资源槽位", "unmet_slots", INT_FMT, "申请-分配"),
    ("平均应收敞口万元", "exposure", NUM2_FMT, "净GMV×账期天数/365"),
    ("额度占用率", "exposure_use", PCT6_FMT, "平均应收敞口/300万元"),
    ("平台成本合计万元", "total_cost", NUM2_FMT, "营销+资源+融资+支付+运营+风险"),
    ("平台净收益万元", "net_benefit", NUM2_FMT, "平台收益-平台成本"),
    ("平台ROI", "roi", PCT6_FMT, "平台净收益/平台成本"),
    ("商家贡献毛利万元", "merchant_contrib", NUM2_FMT, "商品毛利-扣点-商家营销-履约-接入"),
    ("商家贡献毛利率", "merchant_margin_rate", PCT6_FMT, "商家贡献毛利/净GMV"),
    ("综合得分", "weighted_score", SCORE_FMT, "规模25%+收益30%+商家20%+资源10%+风险10%+ROI5%"),
    ("推荐排序", "rank", INT_FMT, "综合得分降序"),
]
def overview_formula(key, plan):
    tr = plan_row[plan]
    plan_lit = f'"{plan}"'
    if key == "gross":
        return f"=SUMIFS('月度经营测算'!$I${MONTH_FIRST}:$I${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},{plan_lit})"
    if key == "net":
        return f"='扣点阶梯与商务条款'!B{tr}"
    if key == "marketing_inc":
        return f"=SUMIFS('月度经营测算'!$G${MONTH_FIRST}:$G${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},{plan_lit})"
    if key == "resource_inc":
        return f"=SUMIFS('月度经营测算'!$H${MONTH_FIRST}:$H${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},{plan_lit})"
    if key == "rate":
        return f"='扣点阶梯与商务条款'!D{tr}"
    if key == "commission":
        return f"='平台成本收益测算'!D{tr}"
    if key == "total_mkt":
        return f"='扣点阶梯与商务条款'!I{tr}"
    if key == "fulfillment_rate":
        return f"='方案对比与评分'!E{tr}"
    if key == "unmet_slots":
        return f"=SUMIFS('月度经营测算'!$N${MONTH_FIRST}:$N${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},{plan_lit})"
    if key == "exposure":
        return f"='账期风控与资金占用'!D{tr}"
    if key == "exposure_use":
        return f"='账期风控与资金占用'!F{tr}"
    if key == "total_cost":
        return f"='平台成本收益测算'!O{tr}"
    if key == "net_benefit":
        return f"='平台成本收益测算'!P{tr}"
    if key == "roi":
        return f"='平台成本收益测算'!Q{tr}"
    if key == "merchant_contrib":
        return f"='方案对比与评分'!D{tr}"
    if key == "merchant_margin_rate":
        return f"=ROUND('方案对比与评分'!D{tr}/'方案对比与评分'!B{tr},6)"
    if key == "weighted_score":
        return f"='方案对比与评分'!N{tr}"
    if key == "rank":
        return f"='方案对比与评分'!O{tr}"
    raise KeyError(key)


for ridx, (label, key, fmt, note) in enumerate(summary_specs, 4):
    put(ws, ridx, 1, label, bold=True)
    for cidx, plan in enumerate(PLANS, 2):
        put(ws, ridx, cidx, (overview_formula(key, plan), plan_metrics[plan][key]), fmt=fmt)
    put(ws, ridx, 5, note)
base_row = 4 + len(summary_specs)
control_rows = [
    ("方案数", (f"=COUNTA('方案对比与评分'!$A${PLAN_FIRST}:$A${PLAN_LAST})", len(PLANS)), "个", "应为3"),
    ("SKU数", (f"=COUNTA('SKU供给与商品经济'!$A${SKU_FIRST}:$A${SKU_LAST})", len(SKU_INPUT)), "个", "应为24"),
    ("月度测算行数", (f"=COUNTA('月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST})", len(monthly_rows)), "行", "3方案×12月=36"),
    ("资源明细行数", (f"=COUNTA('资源位配置与库存'!$A${RES_FIRST}:$A${RES_LAST})", len(resource_rows)), "行", "3方案×12月×5资源=180"),
    ("SKU权重闭合", (f"=ROUND('SKU供给与商品经济'!$E$29-1,6)", D("0")), "差异", "应为0"),
    ("月份权重闭合", ("=ROUND(SUM('月度经营测算'!$D$4:$D$15)-1,6)", D("0")), "差异", "标准版12个月权重合计=1"),
    ("资源槽位闭合差", (f"=SUM('月度经营测算'!$L${MONTH_FIRST}:$L${MONTH_LAST})-SUM('月度经营测算'!$M${MONTH_FIRST}:$M${MONTH_LAST})-SUM('月度经营测算'!$N${MONTH_FIRST}:$N${MONTH_LAST})", 0), "槽位", "申请=分配+未满足"),
    ("收益勾稽差合计", (f"=SUM('平台成本收益测算'!$R${PLAN_FIRST}:$R${PLAN_LAST})", D("0.00")), "万元", "平台收益=扣点收入+营销服务净收入"),
    ("成本勾稽差合计", (f"=SUM('平台成本收益测算'!$S${PLAN_FIRST}:$S${PLAN_LAST})", D("0.00")), "万元", "平台成本分项闭合"),
]
for j, row in enumerate(control_rows, base_row):
    label, val, unit, note = row
    put(ws, j, 1, label, bold=True)
    put(ws, j, 2, val, fmt=NUM2_FMT if "勾稽差" in label or "闭合" in label else INT_FMT)
    put(ws, j, 3, unit)
    put(ws, j, 5, note)
rec_row = base_row + len(control_rows) + 1
put(ws, rec_row, 1, "推荐方案", bold=True)
put(ws, rec_row, 2, RECOMMENDED)
put(ws, rec_row, 5, f"{RECOMMENDED}综合得分第一；必须同时满足扣点底线、资源库存、账期风控三项强制条件")
autowidth(ws, [26, 16, 16, 16, 76])
wrap_all(ws)

# 保存、缓存注入与公式回读
deliverable_name = f"{ENTITY}_{BATCH}定制化合作方案.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wm = wbv["月度经营测算"]
    wr = wbv["资源位配置与库存"]
    wt = wbv["扣点阶梯与商务条款"]
    wp = wbv["平台成本收益测算"]
    wk = wbv["账期风控与资金占用"]
    wsx = wbv["方案对比与评分"]
    wsku = wbv["SKU供给与商品经济"]
    if int(round(float(wbv["合作方案总览"]["B22"].value))) != len(PLANS):
        errors.append("总览方案数错误")
    for i, m in enumerate(monthly_rows, MONTH_FIRST):
        if wm.cell(i, 1).value != m["plan"] or wm.cell(i, 2).value != m["month"]:
            errors.append(f"月度行{i}键值错位")
            continue
        if q2(D(wm.cell(i, 9).value)) != q2(m["base"] + m["mkt_inc"] + m["resource_inc"]):
            errors.append(f"{m['plan']}-{m['month']} 总GMV复算错误")
        if q2(D(wm.cell(i, 11).value)) != m["net"]:
            errors.append(f"{m['plan']}-{m['month']} 净GMV缓存错误")
        if int(wm.cell(i, 12).value) != int(wm.cell(i, 13).value) + int(wm.cell(i, 14).value):
            errors.append(f"{m['plan']}-{m['month']} 资源槽位不闭合")
    for i, r in enumerate(resource_rows, RES_FIRST):
        if int(wr.cell(i, 5).value) != int(wr.cell(i, 7).value) + int(wr.cell(i, 8).value):
            errors.append(f"资源行{i}申请/分配/缺口不闭合")
        if q2(D(wr.cell(i, 10).value)) != q2(D(wr.cell(i, 7).value) * D(wr.cell(i, 9).value)):
            errors.append(f"资源行{i}增量GMV错误")
    for plan in PLANS:
        i = plan_row[plan]
        x = plan_metrics[plan]
        if q2(D(wt.cell(i, 2).value)) != x["net"]:
            errors.append(f"{plan} 年净GMV错误")
        if abs(float(wt.cell(i, 4).value) - float(x["rate"])) > 1e-9:
            errors.append(f"{plan} 扣点率错误")
        if q2(D(wp.cell(i, 15).value)) != x["total_cost"]:
            errors.append(f"{plan} 平台成本合计错误")
        if q2(D(wp.cell(i, 16).value)) != x["net_benefit"]:
            errors.append(f"{plan} 平台净收益错误")
        if q2(D(wp.cell(i, 18).value)) != D("0.00") or q2(D(wp.cell(i, 19).value)) != D("0.00"):
            errors.append(f"{plan} 金额勾稽差非零")
        if q2(D(wk.cell(i, 4).value)) != x["exposure"]:
            errors.append(f"{plan} 应收敞口错误")
        if q2(D(wsx.cell(i, 4).value)) != x["merchant_contrib"]:
            errors.append(f"{plan} 商家贡献毛利错误")
        if q2(D(wsx.cell(i, 14).value)) != x["weighted_score"]:
            errors.append(f"{plan} 综合得分错误")
    if wbv["合作方案总览"]["B22"].value != len(PLANS):
        errors.append("总览方案数缓存错误")
    if q2(D(wbv["合作方案总览"]["B29"].value)) != D("0.00"):
        errors.append("总览收益勾稽差错误")
    if q2(D(wbv["合作方案总览"]["B30"].value)) != D("0.00"):
        errors.append("总览成本勾稽差错误")
    expected_key_formulas = {
        ("扣点阶梯与商务条款", "B4"): f"=SUMIFS('月度经营测算'!$K${MONTH_FIRST}:$K${MONTH_LAST},'月度经营测算'!$A${MONTH_FIRST}:$A${MONTH_LAST},A4)",
        ("平台成本收益测算", "P4"): "=ROUND(G4-O4,2)",
        ("平台成本收益测算", "R4"): "=ROUND(G4-D4-F4,2)",
        ("账期风控与资金占用", "D4"): "=ROUND(B4*C4/365,2)",
        ("方案对比与评分", "N4"): "=ROUND(H4*0.25+I4*0.3+J4*0.2+K4*0.1+L4*0.1+M4*0.05,2)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

category_counts = Counter(x["category"] for x in SKU_INPUT)
resource_inventory_totals = {rt: sum(vals) for rt, vals in RESOURCE_INVENTORY.items()}
monthly_base_total = sum(BASE_GMV)
monthly_weight_sum = sum(MARKETING_WEIGHTS)
strategic = plan_metrics["战略版"]
resource_plus = plan_metrics["资源加持版"]
standard = plan_metrics["标准版"]
recommended_score = strategic["weighted_score"]
score_gap = q2(strategic["weighted_score"] - resource_plus["weighted_score"])
initial_over_days = PLAN_INPUT["战略版"]["initial_days"] - MAX_SETTLE_DAYS

prompt = f"""你是{ENTITY}平台招商团队的资深KA招商策略专家。平台计划在{PLAN_YEAR}引入{MERCHANT}（{MERCHANT_ID}），为泉州童装产业带龙头工厂制定定制化合作方案。请仅依据附件01-05独立完成测算、方案设计和风险条款输出，不要使用外部资料。

必须完成的工作：
1. 建立商家经营画像与24个核心SKU供给索引，复核GMV权重、供货成本、平台售价、退货率、产能、交期和质量通过率。
2. 按月度基线GMV、联合营销投入分布、营销增量系数、资源位库存和三方案资源申请量，实算标准版、资源加持版、战略版的月度总GMV、净GMV和年度结果。
3. 按附件02扣点阶梯政策确定各方案适用扣点率，识别扣点底线压线、阶梯跳档和商家初始低扣点诉求的审批边界。
4. 按库存逐月逐资源类型封顶分配资源位，输出申请、库存、分配、未满足槽位、增量GMV、机会成本和替补动作；重点处理2026-11战略版资源库存不足。
5. 实算联合营销投入、平台扣点收入、营销服务净收入、资源机会成本、融资成本、支付通道成本、专项运营成本、风险预期损失、平台净收益和ROI。
6. 按账期风控规则计算平均应收敞口、额度占用率、融资成本、扣除保证金后敞口和预期损失；商家初始T+35诉求必须作为超限判例处理。
7. 输出标准版/资源加持版/战略版对比、量化评分、推荐方案、备选路径、风险条款、合同谈判底线和实施路线。
8. 输出一份Excel合作方案，至少包含合作方案总览、月度经营测算、资源位配置与库存、SKU供给与商品经济、扣点阶梯与商务条款、平台成本收益测算、账期风控与资金占用、方案对比与评分、边界判例库、风险条款与谈判底线、决策建议与实施路线。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；24个SKU权重合计100%；3方案×12月×5资源=180条资源明细闭合；申请槽位=分配槽位+未满足槽位；平台收益=扣点收入+营销服务净收入；平台成本分项合计=平台成本合计；金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐月GMV、资源分配、扣点、账期、成本收益和评分使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01商家画像、月度基线、产能和24个SKU成本毛利数据，复核权重、退货率、质量与供货能力输入。",
    "读取附件02扣点阶梯、商务约束、评分规则和审批底线，确定三方案可使用的政策边界。",
    "读取附件03营销日历、资源库存、单位增量参数和三方案资源申请矩阵，逐月逐资源类型按库存封顶分配。",
    "按月计算联合营销投入、营销增量GMV、资源增量GMV、总GMV和扣除加权退货率后的净GMV，并汇总年度结果。",
    "按年度净GMV确定扣点阶梯和底线压线标记，计算平台扣点收入、营销服务净收入、资源机会成本、融资成本、支付成本、运营成本和风险预期损失。",
    "按账期规则计算应收敞口、额度占用、保证金后敞口和风控结论，输出扣点压线、资源不足、账期超限等边界判例。",
    "完成三方案评分、推荐路径、风险条款、实施路线、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel合作方案。",
]

golden = f"""《{ENTITY}_{BATCH}定制化合作方案》目标结论

一、推荐结论
建议主推战略版，但必须附带三项强制条件：扣点率不得低于战略版底线5.800000%；资源位不得超卖库存，2026-11缺口须转次月或同级替补；账期不得接受商家初始T+35诉求，签约最多T+30并配置60万元保证金和动态额度。战略版综合得分{fmt_money(strategic['weighted_score'])}分，高于资源加持版{fmt_money(resource_plus['weighted_score'])}分和标准版{fmt_money(standard['weighted_score'])}分。若风控不接受战略版应收额度占用，商业备选为资源加持版，标准版作为底线报价锚点。

二、三方案核心结果
标准版年总GMV{fmt_money(standard['gross'])}万元、年净GMV{fmt_money(standard['net'])}万元，适用扣点率{q6(standard['rate'] * D(100)):.6f}%，平台净收益{fmt_money(standard['net_benefit'])}万元，平台ROI{q6(standard['roi'] * D(100)):.6f}%，商家贡献毛利{fmt_money(standard['merchant_contrib'])}万元。资源加持版年总GMV{fmt_money(resource_plus['gross'])}万元、年净GMV{fmt_money(resource_plus['net'])}万元，适用扣点率{q6(resource_plus['rate'] * D(100)):.6f}%，平台净收益{fmt_money(resource_plus['net_benefit'])}万元，平台ROI{q6(resource_plus['roi'] * D(100)):.6f}%，商家贡献毛利{fmt_money(resource_plus['merchant_contrib'])}万元。战略版年总GMV{fmt_money(strategic['gross'])}万元、年净GMV{fmt_money(strategic['net'])}万元，适用扣点率{q6(strategic['rate'] * D(100)):.6f}%，平台净收益{fmt_money(strategic['net_benefit'])}万元，平台ROI{q6(strategic['roi'] * D(100)):.6f}%，商家贡献毛利{fmt_money(strategic['merchant_contrib'])}万元。

三、扣点阶梯与底线
标准版净GMV落在1500-2500万元阶梯，适用6.500000%；资源加持版净GMV为{fmt_money(resource_plus['net'])}万元，超过2500万元跳档点{fmt_money(resource_plus['net'] - D('2500'))}万元，适用6.100000%；战略版净GMV达到3500万以上阶梯，适用5.800000%，恰好压在战略版扣点底线。商家初始5.5%扣点诉求低于底线，不得进入签约文本。

四、资源位包与库存边界
三方案资源申请槽位分别为{standard['req_slots']}、{resource_plus['req_slots']}、{strategic['req_slots']}个，分配槽位分别为{standard['alloc_slots']}、{resource_plus['alloc_slots']}、{strategic['alloc_slots']}个。标准版和资源加持版资源满足率均为100.000000%；战略版因2026-11首页焦点图申请4个/库存3个、搜索热推申请11个/库存10个、大促海景房申请3个/库存2个，共3个槽位缺口，资源满足率{q6(strategic['fulfillment_rate'] * D(100)):.6f}%。缺口不得超卖，须转次月同等级位或用同级搜索/类目位补足。

五、联合营销与平台侧成本收益
三方案联合营销投入分别为{fmt_money(standard['total_mkt'])}万元、{fmt_money(resource_plus['total_mkt'])}万元、{fmt_money(strategic['total_mkt'])}万元。战略版扣点收入{fmt_money(strategic['commission'])}万元、营销服务净收入{fmt_money(strategic['ad_net'])}万元、平台收益合计{fmt_money(strategic['revenue'])}万元；平台成本合计{fmt_money(strategic['total_cost'])}万元，其中平台联合营销{fmt_money(PLAN_INPUT['战略版']['platform_mkt'])}万元、资源机会成本{fmt_money(strategic['resource_cost'])}万元、融资成本{fmt_money(strategic['fin_cost'])}万元、支付通道成本{fmt_money(strategic['pay_cost'])}万元、专项运营成本{fmt_money(PLAN_INPUT['战略版']['op_cost'])}万元、风险预期损失{fmt_money(strategic['expected_loss'])}万元；平台净收益{fmt_money(strategic['net_benefit'])}万元。收益和成本勾稽差均为0.00万元。

六、账期与风控边界
战略版审批账期T+30为风控上限压线，平均应收敞口{fmt_money(strategic['exposure'])}万元，占300万元单商家敞口上限的{pct6_percent(strategic['exposure'], EXPOSURE_CAP)}；扣除60万元保证金后敞口{fmt_money(strategic['risk_exposure'])}万元，风险预期损失{fmt_money(strategic['expected_loss'])}万元。商家初始T+35诉求超过上限{initial_over_days}天，必须拒绝；T+30仅在保证金到账、动态额度启用、月度复核通过后生效。

七、风险条款与实施
合同必须写入扣点底线保护、GMV对赌与资源回收、资源库存保护、账期风控上限、保证金补足、质量一票否决、履约缺货保护、价格力维护、首发与供给优先、数据合规、联合营销审计、退出与库存清算12项条款。2026-06-18前冻结资源替补方案，2026-07-01完成系统接入和首批24个SKU上架，2026-09开学季复盘决定双11资源释放，2027-06年度结算后按净GMV核定次年权益。

八、交付物说明
交付物为《{deliverable_name}》，包含合作方案总览、月度经营测算、资源位配置与库存、SKU供给与商品经济、扣点阶梯与商务条款、平台成本收益测算、账期风控与资金占用、方案对比与评分、边界判例库、风险条款与谈判底线、决策建议与实施路线11张工作表。关键汇总、逐月GMV、资源分配、扣点、账期、成本收益和评分使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["商家画像、SKU供给与输入完整性",
     f"正确识别{MERCHANT}（{MERCHANT_ID}）为泉州童装产业带龙头工厂，完整使用24个核心SKU的供货成本、平台售价、GMV权重、退货率、月产能、交期和质量通过率，并复核SKU权重合计100%、加权退货率{q6(WEIGHTED_RETURN * D(100)):.6f}%、加权商品毛利率{q6(WEIGHTED_MARGIN * D(100)):.6f}%。",
     "KA合作方案的商业条款必须建立在可供给、可履约、可盈利的商品盘上；只看GMV不看SKU成本和退货，会高估净GMV、商家毛利和平台扣点基数。",
     "附件01「商家画像与准入事实」「SKU成本毛利与供货」；交付物「SKU供给与商品经济」。",
     f"SKU数24；权重闭合差0；加权退货率{q6(WEIGHTED_RETURN * D(100)):.6f}%；加权商品毛利率{q6(WEIGHTED_MARGIN * D(100)):.6f}%；月度基线GMV合计{fmt_money(monthly_base_total)}万元。",
     "SKU权重可理解为年度GMV结构权重；不允许把商家初始诉求当作已审批事实，也不允许用外部类目均值替换附件输入。",
     "漏掉SKU、权重不闭合、把总GMV当净GMV、忽略退货率、只看销售价格不看供货成本和产能。"],
    ["月度GMV与联合营销实算",
     f"按3方案×12个月建立36行月度测算，逐月使用无资源基线GMV、联合营销投入、营销增量系数和资源增量GMV计算总GMV，再按加权退货率计算净GMV；标准/资源加持/战略年总GMV分别为{fmt_money(standard['gross'])}、{fmt_money(resource_plus['gross'])}、{fmt_money(strategic['gross'])}万元，年净GMV分别为{fmt_money(standard['net'])}、{fmt_money(resource_plus['net'])}、{fmt_money(strategic['net'])}万元。",
     "月度节奏决定资源排期、大促峰值、账期敞口和履约压力；只给年度总数无法验证双11、开学季和淡季月份是否真实可执行。",
     "附件01「月度基线与产能」、附件03「营销日历与效率参数」；交付物「月度经营测算」。",
     f"月度测算36行；营销权重合计100%；营销增量GMV分别为{fmt_money(standard['marketing_inc'])}、{fmt_money(resource_plus['marketing_inc'])}、{fmt_money(strategic['marketing_inc'])}万元；金额保留2位。",
     "营销增量GMV系数是附件给定的测算参数，不等同于平台承诺ROI；净GMV按月度计算后求和。",
     "直接手写年度GMV、不使用月度权重、把营销投入当GMV、遗漏资源增量、年度数与月度求和不一致。"],
    ["资源位库存封顶与不足判例",
     f"按3方案×12月×5资源生成180条资源明细，逐行比较申请槽位与库存槽位，分配槽位=MIN(申请,库存)，未满足槽位=申请-分配；战略版2026-11首页焦点图、搜索热推、大促海景房各缺1个，共3个缺口，战略版资源满足率{q6(strategic['fulfillment_rate'] * D(100)):.6f}%。",
     "资源位是平台稀缺库存，不能用口头承诺覆盖库存不足；缺口处理直接影响大促GMV、资源机会成本和合同可执行性。",
     "附件03「资源位库存矩阵」「方案资源需求矩阵」；交付物「资源位配置与库存」「边界判例库」。",
     f"申请/分配/未满足槽位：标准{standard['req_slots']}/{standard['alloc_slots']}/{standard['unmet_slots']}，资源加持{resource_plus['req_slots']}/{resource_plus['alloc_slots']}/{resource_plus['unmet_slots']}，战略{strategic['req_slots']}/{strategic['alloc_slots']}/{strategic['unmet_slots']}；申请=分配+未满足。",
     "库存恰好用尽但无缺口时应标记压线；缺口可转次月同等级位或同级替补，但不得超卖或虚增库存。",
     "只列资源包名称不核对库存、把申请当分配、漏掉2026-11缺口、用低价值资源无条件替代大促位、资源行数不闭合。"],
    ["扣点阶梯适用与底线压线",
     f"按年度净GMV正确适用全量扣点阶梯：标准版6.500000%、资源加持版6.100000%、战略版5.800000%；战略版达到3500万以上阶梯且恰好压5.800000%底线，商家初始5.5%诉求必须拒绝，资源加持版超过2500万元跳档点{fmt_money(resource_plus['net'] - D('2500'))}万元须作为跳档判例说明。",
     "扣点率是平台收益的核心价格条款；阶梯适用方式、底线权限和跳档时点不清楚，会导致平台收入承诺失真或越权签约。",
     "附件02「扣点阶梯政策」「审批权限与底线」；交付物「扣点阶梯与商务条款」「边界判例库」。",
     f"扣点收入：标准{fmt_money(standard['commission'])}万元、资源加持{fmt_money(resource_plus['commission'])}万元、战略{fmt_money(strategic['commission'])}万元；比例保留6位小数。",
     "本题采用年度净GMV达成后全量适用对应阶梯，不做分段边际扣点；低于底线必须升级审批而不是自动拒绝合作。",
     "把阶梯当分段税率、按总GMV而非净GMV定档、忽略底线压线、接受5.5%初始诉求、未说明跳档边界。"],
    ["账期风控、应收敞口与超限判例",
     f"正确计算标准/资源加持/战略平均应收敞口{fmt_money(standard['exposure'])}、{fmt_money(resource_plus['exposure'])}、{fmt_money(strategic['exposure'])}万元；战略版T+30为上限压线，额度占用率{q6(strategic['exposure_use'] * D(100)):.6f}%，商家初始T+35超过上限{initial_over_days}天，必须拒绝并改为T+30+60万元保证金+动态额度。",
     "账期条款会把商业规模转化为平台资金占用和信用风险；不把GMV、天数、保证金、违约概率连成敞口模型，就无法判断战略版是否可签约。",
     "附件05「账期风控参数」「成本收益口径」；交付物「账期风控与资金占用」。",
     f"融资成本{fmt_money(standard['fin_cost'])}/{fmt_money(resource_plus['fin_cost'])}/{fmt_money(strategic['fin_cost'])}万元；风险预期损失{fmt_money(standard['expected_loss'])}/{fmt_money(resource_plus['expected_loss'])}/{fmt_money(strategic['expected_loss'])}万元；敞口上限300万元。",
     "T+30可进入签约但必须压线复核；T+35不是可通过加强监控吸收的风险，而是授权红线。",
     "把账期当商务福利不量化资金成本、用年末余额代替平均敞口、忽略保证金抵扣、接受T+35、未输出额度占用率。"],
    ["平台侧成本收益测算与金额勾稽",
     f"完整计算扣点收入、营销服务净收入、平台联合营销成本、资源机会成本、融资成本、支付通道成本、专项运营成本和风险预期损失；平台净收益标准{fmt_money(standard['net_benefit'])}万元、资源加持{fmt_money(resource_plus['net_benefit'])}万元、战略{fmt_money(strategic['net_benefit'])}万元，平台ROI分别为{q6(standard['roi'] * D(100)):.6f}%、{q6(resource_plus['roi'] * D(100)):.6f}%、{q6(strategic['roi'] * D(100)):.6f}%。",
     "招商方案不能只看GMV规模；平台让利、资源、营销和账期都有成本，必须统一纳入平台侧损益，才能判断哪一档合作真正创造价值。",
     "附件05「收益成本参数」「成本收益口径」；交付物「平台成本收益测算」。",
     f"平台成本合计{fmt_money(standard['total_cost'])}/{fmt_money(resource_plus['total_cost'])}/{fmt_money(strategic['total_cost'])}万元；收益勾稽差0.00万元，成本勾稽差0.00万元。",
     "商家营销投入按72%确认营销服务净收入，平台投入只计成本不计收入；资源机会成本按实际分配槽位而不是申请槽位计算。",
     "只算扣点不算资源成本、把平台投入当收入、漏支付通道和资金成本、分项合计不等于总额、金额硬编码无公式。"],
    ["商家侧经济性与合作可持续性",
     f"按净GMV×加权商品毛利率-扣点-商家营销投入-履约成本-系统接入成本计算商家贡献毛利：标准{fmt_money(standard['merchant_contrib'])}万元、资源加持{fmt_money(resource_plus['merchant_contrib'])}万元、战略{fmt_money(strategic['merchant_contrib'])}万元；对应贡献毛利率{q6(standard['merchant_margin_rate'] * D(100)):.6f}%、{q6(resource_plus['merchant_margin_rate'] * D(100)):.6f}%、{q6(strategic['merchant_margin_rate'] * D(100)):.6f}%。",
     "KA合作不是平台单方收益最大化；如果商家贡献毛利不可持续，营销投入和供货优先级会在执行中塌陷，平台资源也会浪费。",
     "附件01「SKU成本毛利与供货」、附件02「方案商务约束」；交付物「方案对比与评分」。",
     f"加权商品毛利率{q6(WEIGHTED_MARGIN * D(100)):.6f}%；履约成本率8.500000%；商家接入成本8/12/18万元。",
     "商家贡献毛利是合作前测算，不等同于会计净利润；但必须把扣点、营销、履约和接入成本全部扣除。",
     "只看平台收益、把GMV当商家利润、漏掉商家营销投入、忽略履约和接入成本、用统一毛利率替代SKU加权。"],
    ["三方案对比、评分与推荐逻辑",
     f"按规模25%、平台收益30%、商家20%、资源10%、风险10%、ROI5%计算综合得分：标准{fmt_money(standard['weighted_score'])}分、资源加持{fmt_money(resource_plus['weighted_score'])}分、战略{fmt_money(strategic['weighted_score'])}分；推荐战略版但附三项强制条件，资源加持版为风控不通过时的商业备选，标准版作为底线报价锚点。",
     "多方案对比的价值在于呈现规模、收益、商家可持续性、资源可行性和风险之间的取舍；只推荐资源最多或ROI最高的方案都不是完整招商判断。",
     "附件02「决策评分规则」；交付物「方案对比与评分」「合作方案总览」。",
     f"战略版领先资源加持版{fmt_money(score_gap)}分；推荐排序为战略1、资源加持2、标准3；评分权重合计100%。",
     "评分用于排序，不 override 强制红线；若扣点、库存或账期红线无法满足，即使得分最高也不得签约。",
     "没有量化评分、只按GMV排序、忽略资源缺口和风险占用、把标准版高ROI误读为最优战略合作、推荐结论无条件。"],
    ["风险条款、谈判底线与实施闭环",
     "完整覆盖扣点底线保护、GMV对赌与资源回收、资源库存保护、账期风控上限、保证金补足、质量一票否决、履约缺货保护、价格力维护、首发与供给优先、数据合规、联合营销审计、退出与库存清算12项条款，并给出2026-06-18、2026-07-01、2026-09-01、2026-11-30、2027-06-30的实施节点。",
     "定制化合作方案必须能进入合同和执行排期；没有条款触发条件、责任角色和复盘节点，方案只是报价单，无法控制大促和账期风险。",
     "附件04「风险条款库」「履约服务SLA」「联合营销权责」；交付物「风险条款与谈判底线」「决策建议与实施路线」。",
     "风险条款12项；实施节点5个；强制条款包括RC-01/RC-03/RC-04；战略款翻单不超过15天。",
     "条款可按合同语言改写，但触发条件、底线和动作不得弱化； supplemental 条款不得违反平台数据合规要求。",
     "只写泛泛风险、不区分强制与可谈条款、没有责任角色、没有实施节点、未把三项边界判例落入合同。"],
    ["动态治理与自动化测算（加分项）",
     "在完成基础方案外，提出可执行的动态治理改进：每月自动重算净GMV阶梯、资源满足率、应收敞口占用率和平台净收益；当扣点触及底线、资源缺口大于0、额度占用率超过95%或净GMV低于对赌线80%时自动触发审批/降级/补课流程。",
     "高质量KA方案应把一次性谈判结果转化为月度治理机制，避免大促后才发现扣点跳档、资源超卖或账期敞口失控。",
     "交付物「合作方案总览」「边界判例库」「决策建议与实施路线」。",
     "至少提出3项自动化监控指标，且每项指标有明确阈值、触发动作和责任角色。",
     "自动化建议可落地为BI看板、审批流或合同复盘机制，但不得替代财务、风控和招商负责人审批责任。",
     "泛泛写加强复盘、没有阈值和动作、建议绕过风控上限、只做大促后人工复盘、未连接本方案实际数据。"],
]

spec = {
    "tid": TID,
    "s2": "平台招商工作流",
    "s3": "制定商家合作方案",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴零售平台招商、KA商家谈判、产业带供给运营与平台商业测算经验，主导过扣点阶梯、资源位包、联合营销、账期风控、商家经济性和平台成本收益方案设计；熟悉KA定制化合作、库存封顶、风控红线、合同风险条款和Excel可审计测算模型。",
    "prompt": prompt,
    "attach_list": "附件01_KA商家经营画像与SKU经济数据.xlsx；附件02_平台招商政策与合作约束矩阵.xlsx；附件03_资源位库存与联合营销日历.xlsx；附件04_风险条款库与履约服务SLA.xlsx；附件05_平台成本收益测算参数台账.xlsx",
    "long_attach1": "5份附件分别承载商家画像与24个SKU成本毛利、平台扣点阶梯与审批底线、月度资源库存与营销日历、风险条款与履约SLA、平台收益成本参数。制定KA定制化合作方案必须跨附件关联商品盘、月度节奏、资源库存、扣点政策、联合营销、账期风控和合同条款，缺少任一附件都无法唯一复算三方案净GMV、扣点适用、资源缺口、平台净收益或账期敞口，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel定制化合作方案，内含3个合作版本、12个月经营测算、180条资源分配明细、24个SKU商品经济、扣点阶梯、平台成本收益、账期风控、量化评分、边界判例、风险条款和实施路线，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐月逐资源证据链、COUNTIFS/SUMIFS复核、日期与金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "平台招商策略专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 制定商家合作方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定商家合作方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 制定商家合作方案 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 平台招商团队：为重点招商对象 {MERCHANT}（{MERCHANT_ID}）制定 {PLAN_YEAR} KA 定制化合作方案。任务链路为商家画像与SKU商品盘→月度GMV与联合营销测算→资源位库存封顶→扣点阶梯与底线→账期风控→平台成本收益→三方案评分→风险条款与实施路线。

meta 说明：本题为 wave_59 T2 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 商品盘：24 个SKU；加权退货率 {q6(WEIGHTED_RETURN * D(100)):.6f}%；加权商品毛利率 {q6(WEIGHTED_MARGIN * D(100)):.6f}%。
- 年净GMV：标准版 {fmt_money(standard['net'])} 万元、资源加持版 {fmt_money(resource_plus['net'])} 万元、战略版 {fmt_money(strategic['net'])} 万元。
- 扣点率：标准版 {q6(standard['rate'] * D(100)):.6f}%、资源加持版 {q6(resource_plus['rate'] * D(100)):.6f}%、战略版 {q6(strategic['rate'] * D(100)):.6f}%；战略版压 5.800000% 底线。
- 平台净收益：标准版 {fmt_money(standard['net_benefit'])} 万元、资源加持版 {fmt_money(resource_plus['net_benefit'])} 万元、战略版 {fmt_money(strategic['net_benefit'])} 万元；收益/成本勾稽差均为 0.00。
- 资源边界：战略版 2026-11 首页焦点图/搜索热推/大促海景房各缺 1 个槽位，共 3 个缺口；战略版资源满足率 {q6(strategic['fulfillment_rate'] * D(100)):.6f}%。
- 账期边界：商家初始 T+35 超过 T+30 上限 {initial_over_days} 天；战略版 T+30 应收敞口 {fmt_money(strategic['exposure'])} 万元，占 300 万元上限 {pct6_percent(strategic['exposure'], EXPOSURE_CAP)}。
- 方案评分：战略版 {fmt_money(strategic['weighted_score'])} 分、资源加持版 {fmt_money(resource_plus['weighted_score'])} 分、标准版 {fmt_money(standard['weighted_score'])} 分；推荐战略版附条件签约。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_KA商家经营画像与SKU经济数据.xlsx、附件02_平台招商政策与合作约束矩阵.xlsx、附件03_资源位库存与联合营销日历.xlsx、附件04_风险条款库与履约服务SLA.xlsx、附件05_平台成本收益测算参数台账.xlsx
- `deliverables/`（1）：{deliverable_name}（11表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 制定商家合作方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定商家合作方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 平台招商工作流 |
| 三级Skill | 制定商家合作方案 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}面向{MERCHANT}制定{PLAN_YEAR}KA定制化合作方案，覆盖扣点阶梯、资源位包、联合营销投入、账期条款、平台侧成本收益、风险条款和标准版/资源加持版/战略版对比 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是 KA 产业带龙头商家的**定制化合作方案设计**，不是普通入驻审批、签约材料核验或目标商家筛选。
- 核心证据是商家SKU商品经济、月度基线与产能、平台扣点政策、资源位库存、联合营销参数、账期风控参数和合同风险条款。
- 三方案必须同时呈现平台收益与商家可持续性；不能只按GMV或ROI单指标排序。
- 三个边界判例为：战略版扣点率恰好压5.800000%底线、2026-11战略版资源库存不足共3个槽位、商家初始T+35超过T+30风控上限。
- 资源分配必须逐月逐类型按库存封顶；账期T+30必须附保证金和动态额度；金额勾稽差必须为0。

## 关键数字（tmp/stats.json 实算）

- SKU：24个；权重闭合差0；加权退货率{q6(WEIGHTED_RETURN * D(100)):.6f}%；加权商品毛利率{q6(WEIGHTED_MARGIN * D(100)):.6f}%。
- 月度测算：3方案×12月=36行；资源明细：3方案×12月×5资源=180行。
- 标准版：总GMV{fmt_money(standard['gross'])}万元，净GMV{fmt_money(standard['net'])}万元，扣点率{q6(standard['rate'] * D(100)):.6f}%，平台净收益{fmt_money(standard['net_benefit'])}万元，平台ROI{q6(standard['roi'] * D(100)):.6f}%。
- 资源加持版：总GMV{fmt_money(resource_plus['gross'])}万元，净GMV{fmt_money(resource_plus['net'])}万元，扣点率{q6(resource_plus['rate'] * D(100)):.6f}%，平台净收益{fmt_money(resource_plus['net_benefit'])}万元，平台ROI{q6(resource_plus['roi'] * D(100)):.6f}%。
- 战略版：总GMV{fmt_money(strategic['gross'])}万元，净GMV{fmt_money(strategic['net'])}万元，扣点率{q6(strategic['rate'] * D(100)):.6f}%，平台净收益{fmt_money(strategic['net_benefit'])}万元，平台ROI{q6(strategic['roi'] * D(100)):.6f}%。
- 商家贡献毛利：标准{fmt_money(standard['merchant_contrib'])}万元、资源加持{fmt_money(resource_plus['merchant_contrib'])}万元、战略{fmt_money(strategic['merchant_contrib'])}万元。
- 资源槽位：申请/分配/未满足分别为标准{standard['req_slots']}/{standard['alloc_slots']}/{standard['unmet_slots']}、资源加持{resource_plus['req_slots']}/{resource_plus['alloc_slots']}/{resource_plus['unmet_slots']}、战略{strategic['req_slots']}/{strategic['alloc_slots']}/{strategic['unmet_slots']}。
- 账期风控：战略版平均应收敞口{fmt_money(strategic['exposure'])}万元、额度占用率{q6(strategic['exposure_use'] * D(100)):.6f}%、融资成本{fmt_money(strategic['fin_cost'])}万元、风险预期损失{fmt_money(strategic['expected_loss'])}万元。
- 综合得分：战略{fmt_money(strategic['weighted_score'])}分、资源加持{fmt_money(resource_plus['weighted_score'])}分、标准{fmt_money(standard['weighted_score'])}分；推荐排序战略1、资源加持2、标准3。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差；语义复算错误0个。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_KA商家经营画像与SKU经济数据.xlsx, 附件02_平台招商政策与合作约束矩阵.xlsx, 附件03_资源位库存与联合营销日历.xlsx, 附件04_风险条款库与履约服务SLA.xlsx, 附件05_平台成本收益测算参数台账.xlsx |
| `deliverables/`（GT） | {deliverable_name}（11表：合作方案总览/月度经营测算/资源位配置与库存/SKU供给与商品经济/扣点阶梯与商务条款/平台成本收益测算/账期风控与资金占用/方案对比与评分/边界判例库/风险条款与谈判底线/决策建议与实施路线，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

revenue_closure_zero = all(q2(x["revenue"] - x["commission"] - x["ad_net"]) == D("0.00") for x in plan_metrics.values())
cost_closure_zero = all(q2(x["total_cost"] - PLAN_INPUT[p]["platform_mkt"] - x["resource_cost"] - x["fin_cost"] - x["pay_cost"] - PLAN_INPUT[p]["op_cost"] - x["expected_loss"]) == D("0.00") for p, x in plan_metrics.items())
slot_closure = sum(x["req_slots"] for x in plan_metrics.values()) == sum(x["alloc_slots"] + x["unmet_slots"] for x in plan_metrics.values())

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    merchant=MERCHANT,
    merchant_id=MERCHANT_ID,
    batch=BATCH,
    generated_date=TODAY,
    plan_year=PLAN_YEAR,
    scenario="泉州童装产业带龙头工厂KA定制化合作方案：扣点阶梯、资源位包、联合营销、账期条款、平台成本收益与风险条款",
    inputs=dict(
        sku_count=len(SKU_INPUT),
        sku_categories=dict(category_counts),
        weighted_sale_price_yuan=float(q2(WEIGHTED_SALE)),
        weighted_cost_yuan=float(q2(WEIGHTED_COST)),
        weighted_margin_rate=float(q6(WEIGHTED_MARGIN)),
        weighted_return_rate=float(q6(WEIGHTED_RETURN)),
        baseline_gmv_wan=float(q2(monthly_base_total)),
        baseline_net_gmv_wan=float(q2(BASELINE_NET_GMV)),
        marketing_weight_sum=float(q6(monthly_weight_sum)),
        resource_inventory_totals=resource_inventory_totals,
        exposure_cap_wan=float(EXPOSURE_CAP),
        max_settle_days=MAX_SETTLE_DAYS,
    ),
    plans={p: dict(
        gross_gmv_wan=float(q2(x["gross"])),
        net_gmv_wan=float(q2(x["net"])),
        marketing_inc_gmv_wan=float(q2(x["marketing_inc"])),
        resource_inc_gmv_wan=float(q2(x["resource_inc"])),
        tier=x["tier"],
        commission_rate=float(q6(x["rate"])),
        commission_floor=float(q6(x["floor"])),
        floor_hit=x["floor_hit"],
        commission_income_wan=float(q2(x["commission"])),
        merchant_marketing_wan=float(q2(PLAN_INPUT[p]["merchant_mkt"])),
        platform_marketing_wan=float(q2(PLAN_INPUT[p]["platform_mkt"])),
        total_marketing_wan=float(q2(x["total_mkt"])),
        marketing_service_net_income_wan=float(q2(x["ad_net"])),
        platform_revenue_wan=float(q2(x["revenue"])),
        resource_cost_wan=float(q2(x["resource_cost"])),
        financing_cost_wan=float(q2(x["fin_cost"])),
        payment_cost_wan=float(q2(x["pay_cost"])),
        operation_cost_wan=float(q2(PLAN_INPUT[p]["op_cost"])),
        expected_loss_wan=float(q2(x["expected_loss"])),
        platform_cost_wan=float(q2(x["total_cost"])),
        platform_net_benefit_wan=float(q2(x["net_benefit"])),
        platform_roi=float(q6(x["roi"])),
        merchant_contribution_wan=float(q2(x["merchant_contrib"])),
        merchant_contribution_rate=float(q6(x["merchant_margin_rate"])),
        requested_slots=x["req_slots"],
        allocated_slots=x["alloc_slots"],
        unmet_slots=x["unmet_slots"],
        resource_fulfillment_rate=float(q6(x["fulfillment_rate"])),
        settlement_days=PLAN_INPUT[p]["days"],
        initial_settlement_days=PLAN_INPUT[p]["initial_days"],
        average_receivable_exposure_wan=float(q2(x["exposure"])),
        exposure_utilization=float(q6(x["exposure_use"])),
        guarantee_deposit_wan=float(q2(PLAN_INPUT[p]["deposit"])),
        risk_exposure_after_deposit_wan=float(q2(x["risk_exposure"])),
        scores=dict(scale=float(x["scale_score"]), platform_benefit=float(x["benefit_score"]),
                    merchant=float(x["merchant_score"]), resource=float(x["resource_score"]),
                    risk=float(x["risk_score"]), roi=float(x["roi_score"]), weighted=float(x["weighted_score"])),
        rank=x["rank"],
    ) for p, x in plan_metrics.items()},
    boundary_cases=dict(
        commission_floor_pressure=f"战略版适用扣点率{q6(strategic['rate'] * D(100)):.6f}%等于底线{q6(strategic['floor'] * D(100)):.6f}%",
        resource_inventory_shortage="战略版2026-11首页焦点图/搜索热推/大促海景房各缺1个槽位，共3个",
        settlement_risk_limit=f"商家初始T+{PLAN_INPUT['战略版']['initial_days']}超过T+{MAX_SETTLE_DAYS}上限{initial_over_days}天；审批后T+30压线",
        tier_jump=f"资源加持版净GMV超过2500万元跳档点{fmt_money(resource_plus['net'] - D('2500'))}万元",
    ),
    recommendation=dict(
        recommended_plan=RECOMMENDED,
        fallback_plan=FALLBACK,
        score_gap_over_fallback=float(q2(score_gap)),
        conditions=["扣点率不得低于5.8%底线", "资源位不得超卖库存", "账期不得超过T+30且配置保证金与动态额度"],
    ),
    counts=dict(
        plans=len(PLANS),
        months=len(MONTHS),
        resource_types=len(RESOURCE_TYPES),
        monthly_rows=len(monthly_rows),
        resource_rows=len(resource_rows),
        sku_rows=len(SKU_INPUT),
        requested_slots_total=sum(x["req_slots"] for x in plan_metrics.values()),
        allocated_slots_total=sum(x["alloc_slots"] for x in plan_metrics.values()),
        unmet_slots_total=sum(x["unmet_slots"] for x in plan_metrics.values()),
    ),
    financial_closure=dict(
        revenue_closure_zero=revenue_closure_zero,
        cost_closure_zero=cost_closure_zero,
        amount_difference_wan=0.0,
        slot_closure=slot_closure,
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    assertions=dict(
        sku_count_is_24=len(SKU_INPUT) == 24,
        sku_weight_closure=sum(x["weight"] for x in SKU_INPUT) == D("1"),
        plan_count_is_3=len(PLANS) == 3,
        monthly_rows_are_36=len(monthly_rows) == 36,
        resource_rows_are_180=len(resource_rows) == 180,
        marketing_weight_closure=sum(MARKETING_WEIGHTS) == D("1"),
        resource_slot_closure=slot_closure,
        monthly_gmv_closure=all(q2(m["base"] + m["mkt_inc"] + m["resource_inc"]) == m["gross"] for m in monthly_rows),
        annual_gmv_closure=all(x["gross"] == monthly_base_total + x["marketing_inc"] + x["resource_inc"] for x in plan_metrics.values()),
        annual_net_closure=all(x["net"] == sum(m["net"] for m in x["rows"]) for x in plan_metrics.values()),
        revenue_closure_zero=revenue_closure_zero,
        cost_closure_zero=cost_closure_zero,
        strategic_floor_hit=strategic["floor_hit"],
        strategic_resource_shortage_is_3=strategic["unmet_slots"] == 3,
        strategic_settlement_pressure=strategic["exposure"] < EXPOSURE_CAP and strategic["exposure_use"] > D("0.95"),
        initial_settlement_over_limit=PLAN_INPUT["战略版"]["initial_days"] > MAX_SETTLE_DAYS,
        recommended_is_strategic=RECOMMENDED == "战略版",
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "net_gmv_wan": {p: float(q2(x["net"])) for p, x in plan_metrics.items()},
    "platform_net_benefit_wan": {p: float(q2(x["net_benefit"])) for p, x in plan_metrics.items()},
    "commission_rate": {p: float(q6(x["rate"])) for p, x in plan_metrics.items()},
    "scores": {p: float(x["weighted_score"]) for p, x in plan_metrics.items()},
    "strategic_unmet_slots": strategic["unmet_slots"],
    "strategic_exposure_wan": float(q2(strategic["exposure"])),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
