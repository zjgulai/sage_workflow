#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037500569145131 经营目标与绩效复盘工作流 > 记录经营复盘结论（P2）
场景：棉朵BloomBaby 2026年5月月度经营例会复盘，围绕毛利率下滑记录事实、
根因证据、反驳证据、结论置信度与跟踪台账。所有派生数字自下而上实算。
产出：5份附件、1份七表交付物、stats.json、spec.json、TASK.md与题目档案。
"""
import ast
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037500569145131"
ENTITY = "棉朵BloomBaby"
PERIOD = "2026年5月"
PRIOR_PERIOD = "2026年4月"
MEETING_DATE = "2026-06-08"
CURRENCY = "CNY"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
DOCS_TASK = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============================================================
# 一、原始输入与实算
# ============================================================
CHANNELS = [
    dict(name="Amazon US", apr_sales=10500000.0, apr_margin=0.37, may_sales=10000000.0, may_margin=0.34,
         apr_orders=52000, may_orders=50000, owner="海外运营经理"),
    dict(name="TikTok Shop US", apr_sales=5600000.0, apr_margin=0.32, may_sales=6400000.0, may_margin=0.26,
         apr_orders=14000, may_orders=16000, owner="内容电商经理"),
    dict(name="DTC独立站", apr_sales=4200000.0, apr_margin=0.37, may_sales=5000000.0, may_margin=0.36,
         apr_orders=7000, may_orders=8000, owner="独立站负责人"),
    dict(name="分销渠道", apr_sales=2800000.0, apr_margin=0.305, may_sales=3200000.0, may_margin=0.315,
         apr_orders=4000, may_orders=4500, owner="分销经理"),
]
for c in CHANNELS:
    c["apr_gp"] = c["apr_sales"] * c["apr_margin"]
    c["may_gp"] = c["may_sales"] * c["may_margin"]
    c["sales_delta"] = c["may_sales"] - c["apr_sales"]
    c["margin_delta"] = c["may_margin"] - c["apr_margin"]
    c["gp_delta"] = c["may_gp"] - c["apr_gp"]
    c["within"] = c["apr_sales"] * c["margin_delta"]
    c["mix"] = c["sales_delta"] * c["apr_margin"]
    c["interaction"] = c["sales_delta"] * c["margin_delta"]
    c["bridge_check"] = round(c["within"] + c["mix"] + c["interaction"] - c["gp_delta"], 6)

APR_SALES = sum(c["apr_sales"] for c in CHANNELS)
MAY_SALES = sum(c["may_sales"] for c in CHANNELS)
APR_GP = sum(c["apr_gp"] for c in CHANNELS)
MAY_GP = sum(c["may_gp"] for c in CHANNELS)
APR_MARGIN = APR_GP / APR_SALES
MAY_MARGIN = MAY_GP / MAY_SALES
MARGIN_DELTA = MAY_MARGIN - APR_MARGIN
GP_DELTA = MAY_GP - APR_GP
SALES_DELTA = MAY_SALES - APR_SALES
APR_ORDERS = sum(c["apr_orders"] for c in CHANNELS)
MAY_ORDERS = sum(c["may_orders"] for c in CHANNELS)
WITHIN = sum(c["within"] for c in CHANNELS)
MIX = sum(c["mix"] for c in CHANNELS)
INTERACTION = sum(c["interaction"] for c in CHANNELS)
BRIDGE_DIFF = round(WITHIN + MIX + INTERACTION - GP_DELTA, 6)

# 根因量化输入
TIKTOK_PROMO_ORDERS = 4800
TIKTOK_TOTAL_ORDERS = CHANNELS[1]["may_orders"]
TIKTOK_PROMO_SALES = 2304000.0
TIKTOK_PROMO_MARGIN = 0.185
TIKTOK_NONPROMO_SALES = CHANNELS[1]["may_sales"] - TIKTOK_PROMO_SALES
TIKTOK_NONPROMO_GP = CHANNELS[1]["may_gp"] - TIKTOK_PROMO_SALES * TIKTOK_PROMO_MARGIN
TIKTOK_NONPROMO_MARGIN = TIKTOK_NONPROMO_GP / TIKTOK_NONPROMO_SALES
TIKTOK_PROMO_SHARE = TIKTOK_PROMO_ORDERS / TIKTOK_TOTAL_ORDERS
H1_IMPACT = TIKTOK_PROMO_SALES * (TIKTOK_NONPROMO_MARGIN - TIKTOK_PROMO_MARGIN)
H1_COUNTER_PP = TIKTOK_NONPROMO_MARGIN - CHANNELS[1]["apr_margin"]

AMAZON_AFFECTED_SHARE = 0.60
AMAZON_GROSS_COST_UP = 6.48
AMAZON_REBATE_OFFSET = 1.08
AMAZON_NET_COST_UP = AMAZON_GROSS_COST_UP - AMAZON_REBATE_OFFSET
AMAZON_AFFECTED_ORDERS = CHANNELS[0]["may_orders"] * AMAZON_AFFECTED_SHARE
H2_IMPACT = AMAZON_AFFECTED_ORDERS * AMAZON_NET_COST_UP
H2_REBATE_RATE = AMAZON_REBATE_OFFSET / AMAZON_GROSS_COST_UP

BUNDLE_APR_SHARE = 0.112
BUNDLE_MAY_SHARE = 0.186
BUNDLE_MARGIN = 0.218
OTHER_MARGIN = 0.384
BUNDLE_SHARE_DELTA = BUNDLE_MAY_SHARE - BUNDLE_APR_SHARE
H3_IMPACT = MAY_SALES * BUNDLE_SHARE_DELTA * (OTHER_MARGIN - BUNDLE_MARGIN)
H4_IMPACT = 186000.0

HYPOTHESES = [
    dict(id="H-01", name="TikTok促销订单稀释毛利", impact=H1_IMPACT, status="暂定", owner="内容电商经理",
         support=f"促销订单占{TIKTOK_PROMO_SHARE*100:.6f}%，促销毛利率{TIKTOK_PROMO_MARGIN*100:.6f}%低于非促销{TIKTOK_NONPROMO_MARGIN*100:.6f}%",
         counter=f"剔除促销后TikTok毛利率仍较4月下降{abs(H1_COUNTER_PP)*100:.6f}个百分点，不能解释全部缺口"),
    dict(id="H-02", name="Amazon履约成本上升", impact=H2_IMPACT, status="暂定", owner="供应链经理",
         support="60.000000%订单适用新运价，毛增成本6.48元/单、返利抵扣1.08元/单，净增5.40元/单",
         counter="40.000000%订单仍适用旧运价，且返利已抵消16.666667%的毛增成本"),
    dict(id="H-03", name="低毛利入门套装占比上升", impact=H3_IMPACT, status="佐证", owner="商品经理",
         support="入门套装销售占比由11.200000%升至18.600000%，毛利率21.800000%低于其他商品38.400000%",
         counter="核心A类商品毛利率稳定在39.100000%，且H-03与H-01在套装订单上可能重叠"),
    dict(id="H-04", name="一次性库存减值计入销售成本", impact=H4_IMPACT, status="已验证", owner="财务经理",
         support="5月计提186,000.00元库存减值并计入销售成本，审批与SKU清单完整",
         counter="减值政策连续、SKU明确，不能因称为一次性而忽略；再次发生可能性需单独跟踪"),
]
IMPACT_TOTAL = sum(h["impact"] for h in HYPOTHESES)
PRIMARY_IMPACT = H1_IMPACT + H2_IMPACT + H4_IMPACT
PRIMARY_NORMALIZED_GP = MAY_GP + PRIMARY_IMPACT
PRIMARY_NORMALIZED_MARGIN = PRIMARY_NORMALIZED_GP / MAY_SALES
PRIMARY_NORMALIZED_DELTA = PRIMARY_NORMALIZED_MARGIN - APR_MARGIN

EVIDENCE = [
    ["E-01", "H-01", "支持", "TikTok促销订单占比", TIKTOK_PROMO_SHARE, "%", "S-03", "是", "订单行级促销标记"],
    ["E-02", "H-01", "支持", "TikTok促销毛利率", TIKTOK_PROMO_MARGIN, "%", "S-03", "是", "促销订单净销售与成本匹配"],
    ["E-03", "H-01", "反驳", "剔除促销后TikTok毛利率较4月变化", H1_COUNTER_PP, "pct_point", "S-02/S-03", "是", "仍为负，说明存在非促销因素"],
    ["E-04", "H-02", "支持", "Amazon新运价订单占比", AMAZON_AFFECTED_SHARE, "%", "S-04", "是", "按发货日匹配运价版本"],
    ["E-05", "H-02", "支持", "Amazon净增履约成本", AMAZON_NET_COST_UP, "CNY/单", "S-04/S-05", "是", "毛增成本减供应商返利"],
    ["E-06", "H-02", "反驳", "返利抵扣占毛增成本比例", H2_REBATE_RATE, "%", "S-05", "是", "不得按毛增成本全额归因"],
    ["E-07", "H-02", "限制", "Amazon旧运价订单占比", 1 - AMAZON_AFFECTED_SHARE, "%", "S-04", "是", "仅60%订单受影响"],
    ["E-08", "H-03", "支持", "入门套装占比变化", BUNDLE_SHARE_DELTA, "pct_point", "S-06", "是", "按净销售加权"],
    ["E-09", "H-03", "支持", "入门套装毛利率", BUNDLE_MARGIN, "%", "S-06", "是", "与其他商品毛利率差16.6pct"],
    ["E-10", "H-03", "反驳", "核心A类商品毛利率", 0.391, "%", "S-06", "是", "核心品未同步下滑"],
    ["E-11", "H-04", "支持", "库存减值金额", H4_IMPACT, "CNY", "S-07", "是", "审批、凭证、SKU清单三方一致"],
    ["E-12", "H-04", "反驳", "减值政策连续性", "连续", "text", "S-07/S-09", "是", "存在性高，但复发风险仍需跟踪"],
]
EVIDENCE_COUNTS = {
    "total": len(EVIDENCE),
    "support": sum(1 for e in EVIDENCE if e[2] == "支持"),
    "counter": sum(1 for e in EVIDENCE if e[2] == "反驳"),
    "limitation": sum(1 for e in EVIDENCE if e[2] == "限制"),
}

CRITERIA = [
    ("C-01", "数据质量", 0.25, "是否来自已关闭账期、明细与总账一致"),
    ("C-02", "来源独立性", 0.20, "是否跨系统或由非提出部门复核"),
    ("C-03", "时间一致性", 0.15, "是否能与4月及5月时序对应"),
    ("C-04", "机制具体性", 0.15, "是否有可解释的因果机制与量化影响"),
    ("C-05", "反驳检验", 0.25, "是否主动检验反例；分数越高表示反驳越弱"),
]
SCORES = {
    "H-01": [4, 4, 5, 4, 3],
    "H-02": [3, 4, 4, 4, 2],
    "H-03": [4, 3, 3, 5, 2],
    "H-04": [5, 4, 4, 5, 4],
}
for h in HYPOTHESES:
    h["scores"] = SCORES[h["id"]]
    h["weighted_score"] = sum(s * w for s, (_, _, w, _) in zip(h["scores"], CRITERIA))
    h["confidence"] = h["weighted_score"] / 5.0
    h["confidence_level"] = "高" if h["confidence"] >= 0.80 else ("中高" if h["confidence"] >= 0.70 else ("中" if h["confidence"] >= 0.60 else "低"))
OVERALL_CONFIDENCE = sum(h["impact"] * h["confidence"] for h in HYPOTHESES) / IMPACT_TOTAL
OVERALL_LEVEL = "高" if OVERALL_CONFIDENCE >= 0.80 else ("中高" if OVERALL_CONFIDENCE >= 0.70 else ("中" if OVERALL_CONFIDENCE >= 0.60 else "低"))

ACTIONS = [
    ["A-01", "H-01", "设置TikTok促销毛利护栏", "内容电商经理", "2026-06-15", "进行中", "促销订单毛利率≥22.000000%，渠道月毛利率≥28.000000%", "E-01/E-02"],
    ["A-02", "H-02", "完成Amazon运价逐单核验", "供应链经理", "2026-06-12", "待验证", "100%订单匹配运价版本；净增成本误差≤0.05元/单", "E-04/E-05/E-07"],
    ["A-03", "H-03", "重订入门套装价格与组合", "商品经理", "2026-06-18", "进行中", "套装销售占比≤16.000000%且毛利率≥24.000000%", "E-08/E-09/E-10"],
    ["A-04", "H-04", "归档库存减值并判定复发风险", "财务经理", "2026-06-10", "已完成", "186,000.00元审批、凭证、SKU清单完整；复发风险单独标记", "E-11/E-12"],
    ["A-05", "H-01", "补做促销与非促销队列对照", "数据分析师", "2026-06-20", "进行中", "同品类、同客群匹配；报告置信区间与样本量", "E-01/E-03"],
    ["A-06", "全部", "固化月度毛利数据血缘", "数据产品经理", "2026-06-30", "进行中", "S-01~S-12来源、SQL版本、刷新时间可回溯", "S-01~S-12"],
    ["A-07", "全部", "完成月度例会纪要归档", "经营复盘经理", "2026-06-09", "待验证", "事实、反驳、置信度、行动项四类信息齐备并归档", "E-01~E-12"],
    ["A-08", "全部", "验证6月毛利率修复", "FP&A负责人", "2026-07-08", "待验证", "6月毛利率≥33.000000%，且促销与套装护栏同时达标", "A-01/A-03"],
]
ACTION_COUNTS = {
    "total": len(ACTIONS),
    "in_progress": sum(1 for a in ACTIONS if a[5] == "进行中"),
    "pending_validation": sum(1 for a in ACTIONS if a[5] == "待验证"),
    "completed": sum(1 for a in ACTIONS if a[5] == "已完成"),
}
SOURCES = [
    ["S-01", "5月总账关账包", "财务", "2026-06-05", "v20260605", "净销售、销售成本、毛利"],
    ["S-02", "渠道月度损益表", "财务BP", "2026-06-06", "v2", "四渠道收入与毛利"],
    ["S-03", "TikTok订单行级明细", "内容电商", "2026-06-06", "v1", "促销标记、净销售、成本"],
    ["S-04", "Amazon发货与运价明细", "供应链", "2026-06-06", "v3", "发货日、运价版本、订单"],
    ["S-05", "供应商返利台账", "供应链财务", "2026-06-07", "v1", "返利抵扣"],
    ["S-06", "SKU主数据与套装映射", "商品中心", "2026-06-05", "v4", "套装占比、商品毛利率"],
    ["S-07", "库存减值审批备忘录", "财务", "2026-06-04", "final", "减值金额、SKU、审批"],
    ["S-08", "月度经营例会原始记录", "经营复盘", "2026-06-08", "draft", "事实与讨论原文"],
    ["S-09", "毛利与减值会计政策", "财务政策", "2026-01-01", "v2", "口径与复发判断"],
    ["S-10", "行动跟踪台账", "PMO", "2026-06-08", "v1", "责任、截止、状态"],
    ["S-11", "4月已关闭经营快报", "财务BP", "2026-05-07", "final", "4月对比基线"],
    ["S-12", "数据目录与血缘索引", "数据产品", "2026-06-07", "v2", "来源、SQL、刷新时间"],
]

# 闭合断言
assert math.isclose(APR_SALES, 23100000.0, abs_tol=1e-6)
assert math.isclose(MAY_SALES, 24600000.0, abs_tol=1e-6)
assert math.isclose(APR_GP, 8085000.0, abs_tol=1e-6)
assert math.isclose(MAY_GP, 7872000.0, abs_tol=1e-6)
assert math.isclose(WITHIN + MIX + INTERACTION, GP_DELTA, abs_tol=1e-6)
assert all(abs(c["bridge_check"]) < 1e-6 for c in CHANNELS)
assert math.isclose(TIKTOK_PROMO_SALES + TIKTOK_NONPROMO_SALES, CHANNELS[1]["may_sales"], abs_tol=1e-6)
assert math.isclose(H1_IMPACT, 270000.0, abs_tol=1e-6)
assert math.isclose(H2_IMPACT, 162000.0, abs_tol=1e-6)
assert math.isclose(H3_IMPACT, 302186.4, abs_tol=1e-6)
assert EVIDENCE_COUNTS == {"total": 12, "support": 7, "counter": 4, "limitation": 1}
assert ACTION_COUNTS == {"total": 8, "in_progress": 4, "pending_validation": 3, "completed": 1}
assert len(CHANNELS) == 4 and len(HYPOTHESES) == 4 and len(SOURCES) == 12

# ============================================================
# 二、样式、公式与OOXML缓存
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9EAF7")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_AUDIT = []
FORMULA_SAVE_START = 0
FILE_FORMULA_AUDIT = {}
FILE_FORMULA_COUNTS = {}
CNY = '#,##0.00'
CNY0 = '#,##0'
PCT = '0.000000%'
NUM6 = '#,##0.000000'
INT = '#,##0'
TEXT = '@'


def F(formula, value):
    return (formula, value)


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple):
        formula, cached = val
        cell.value = formula
        key = (ws.title, cell.coordinate)
        FORMULA_CACHE[key] = cached
        FORMULA_AUDIT.append(dict(sheet=ws.title, coord=cell.coordinate, formula=formula, expected=cached))
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def title(ws, text, ncols):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 24


def table(ws, headers, rows, start=3, fmts=None, widths=None, bold_last=False):
    for c, h in enumerate(headers, 1):
        put(ws, start, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[start].height = 30
    for i, row in enumerate(rows, 1):
        rr = start + i
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(rows)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(rows)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1
    return row


def save_with_cache(wb, path):
    global FORMULA_SAVE_START
    wb.save(path)
    items = FORMULA_AUDIT[FORMULA_SAVE_START:]
    FILE_FORMULA_AUDIT[os.path.basename(path)] = list(items)
    count = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.data_type == "f")
    FILE_FORMULA_COUNTS[os.path.basename(path)] = count
    assert count == len(items), (os.path.basename(path), count, len(items))
    if FORMULA_CACHE:
        NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ET.register_namespace("", NS)
        with zipfile.ZipFile(path, "r") as zin:
            files = {n: zin.read(n) for n in zin.namelist()}
        wb_root = ET.fromstring(files["xl/workbook.xml"])
        rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
        rid_to_target = {}
        for rel in rels_root:
            tgt = rel.attrib["Target"].lstrip("/")
            rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
        sheet_to_xml = {}
        for s_el in wb_root.iter(f"{{{NS}}}sheet"):
            sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
        by_xml = defaultdict(dict)
        for (sname, coord), cval in FORMULA_CACHE.items():
            by_xml[sheet_to_xml[sname]][coord] = cval
        for xml_path, cmap in by_xml.items():
            root = ET.fromstring(files[xml_path])
            for c_el in root.iter(f"{{{NS}}}c"):
                ref = c_el.attrib.get("r")
                if ref in cmap:
                    val = cmap[ref]
                    if isinstance(val, str):
                        c_el.attrib["t"] = "str"
                    else:
                        c_el.attrib.pop("t", None)
                    v_el = c_el.find(f"{{{NS}}}v")
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                    v_el.text = str(val)
            files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
            for n, c in files.items():
                zout.writestr(n, c)
    FORMULA_CACHE.clear()
    FORMULA_SAVE_START = len(FORMULA_AUDIT)


def fmt_value(v):
    if isinstance(v, (int, float)):
        return f"{v:,.6f}"
    return str(v)


def money(v):
    return f"{v:,.2f}"


def pct(v):
    return f"{v * 100:.6f}%"


# ============================================================
# 三、附件01 月度经营事实底表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道月度事实"
title(ws, f"{ENTITY} · 附件01 {PERIOD}渠道经营事实", 13)
rows = []
for idx, c in enumerate(CHANNELS, 1):
    rr = 3 + idx
    rows.append([
        c["name"], c["apr_sales"], c["apr_margin"], F(f"=B{rr}*C{rr}", c["apr_gp"]),
        c["may_sales"], c["may_margin"], F(f"=E{rr}*F{rr}", c["may_gp"]),
        F(f"=E{rr}-B{rr}", c["sales_delta"]), F(f"=F{rr}-C{rr}", c["margin_delta"]),
        F(f"=G{rr}-D{rr}", c["gp_delta"]), c["apr_orders"], c["may_orders"], c["owner"],
    ])
rows.append([
    "合计", F("=SUM(B4:B7)", APR_SALES), F("=D8/B8", APR_MARGIN), F("=SUM(D4:D7)", APR_GP),
    F("=SUM(E4:E7)", MAY_SALES), F("=G8/E8", MAY_MARGIN), F("=SUM(G4:G7)", MAY_GP),
    F("=E8-B8", SALES_DELTA), F("=F8-C8", MARGIN_DELTA), F("=G8-D8", GP_DELTA),
    F("=SUM(K4:K7)", APR_ORDERS), F("=SUM(L4:L7)", MAY_ORDERS), "财务BP",
])
table(ws, ["渠道", "4月净销售", "4月毛利率", "4月毛利额", "5月净销售", "5月毛利率", "5月毛利额",
           "净销售变化", "毛利率变化", "毛利额变化", "4月订单", "5月订单", "责任人"], rows,
      fmts={2: CNY, 3: PCT, 4: CNY, 5: CNY, 6: PCT, 7: CNY, 8: CNY, 9: PCT, 10: CNY, 11: INT, 12: INT},
      widths=[20, 16, 14, 16, 16, 14, 16, 16, 14, 16, 12, 12, 18], bold_last=True)
notes(ws, 11, ["口径：净销售已扣退款与取消；毛利=净销售×毛利率；毛利率变化以未舍入值计算，展示保留6位小数。"], 13)

ws2 = wb.create_sheet("毛利变动桥")
title(ws2, f"{ENTITY} · 附件01 4→5月毛利变动桥", 8)
rows2 = []
for idx, c in enumerate(CHANNELS, 1):
    rr = 3 + idx
    rows2.append([c["name"], F(f"='渠道月度事实'!B{rr}*( '渠道月度事实'!F{rr}-'渠道月度事实'!C{rr})", c["within"]),
                  F(f"=('渠道月度事实'!E{rr}-'渠道月度事实'!B{rr})*'渠道月度事实'!C{rr}", c["mix"]),
                  F(f"=('渠道月度事实'!E{rr}-'渠道月度事实'!B{rr})*('渠道月度事实'!F{rr}-'渠道月度事实'!C{rr})", c["interaction"]),
                  F(f"=SUM(B{rr}:D{rr})", c["gp_delta"]), F(f"='渠道月度事实'!J{rr}", c["gp_delta"]),
                  F(f"=ROUND(E{rr}-F{rr},6)", 0.0), F(f'=IF(ABS(G{rr})<0.000001,"PASS","FAIL")', "PASS")])
rows2.append(["合计", F("=SUM(B4:B7)", WITHIN), F("=SUM(C4:C7)", MIX), F("=SUM(D4:D7)", INTERACTION),
              F("=SUM(E4:E7)", GP_DELTA), F("=SUM(F4:F7)", GP_DELTA), F("=ROUND(E8-F8,6)", BRIDGE_DIFF),
              F('=IF(ABS(G8)<0.000001,"PASS","FAIL")', "PASS")])
table(ws2, ["渠道", "毛利率效应", "销售结构效应", "交互效应", "桥接毛利变化", "实际毛利变化", "勾稽差", "判定"], rows2,
      fmts={2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY}, widths=[20, 18, 18, 18, 18, 18, 16, 12], bold_last=True)
notes(ws2, 11, [f"桥接闭合：毛利率效应{money(WITHIN)}元+销售结构效应{money(MIX)}元+交互效应{money(INTERACTION)}元={money(GP_DELTA)}元，勾稽差0.00元。"], 8)

ws3 = wb.create_sheet("事实计数闭合")
title(ws3, f"{ENTITY} · 附件01 事实计数与口径闭合", 6)
count_rows = [
    ["渠道数", F("=COUNTA('渠道月度事实'!A4:A7)", 4), 4, "个", "四渠道", F('=IF(B4=C4,"PASS","FAIL")', "PASS")],
    ["4月订单合计", F("='渠道月度事实'!K8", APR_ORDERS), APR_ORDERS, "单", "渠道加总", F('=IF(B5=C5,"PASS","FAIL")', "PASS")],
    ["5月订单合计", F("='渠道月度事实'!L8", MAY_ORDERS), MAY_ORDERS, "单", "渠道加总", F('=IF(B6=C6,"PASS","FAIL")', "PASS")],
    ["4月净销售", F("='渠道月度事实'!B8", APR_SALES), APR_SALES, CURRENCY, "渠道加总", F('=IF(ABS(B7-C7)<0.000001,"PASS","FAIL")', "PASS")],
    ["5月净销售", F("='渠道月度事实'!E8", MAY_SALES), MAY_SALES, CURRENCY, "渠道加总", F('=IF(ABS(B8-C8)<0.000001,"PASS","FAIL")', "PASS")],
    ["毛利桥勾稽差", F("='毛利变动桥'!G8", BRIDGE_DIFF), 0.0, CURRENCY, "必须为0", F('=IF(ABS(B9-C9)<0.000001,"PASS","FAIL")', "PASS")],
]
table(ws3, ["审计项", "实算值", "期望值", "单位", "来源", "判定"], count_rows,
      fmts={2: NUM6, 3: NUM6}, widths=[24, 20, 20, 12, 24, 12])
save_with_cache(wb, os.path.join(ATT, "附件01_月度经营事实底表.xlsx"))

# ============================================================
# 四、附件02 根因证据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "根因假设"
title(ws, f"{ENTITY} · 附件02 根因假设与初步状态", 8)
hrows = []
for idx, h in enumerate(HYPOTHESES, 1):
    rr = 3 + idx
    hrows.append([h["id"], h["name"], h["status"], h["impact"], CURRENCY, h["support"], h["counter"], h["owner"]])
hrows.append(["合计", "量化影响（含重叠，仅作证据强度参考）", "", F("=SUM(D4:D7)", IMPACT_TOTAL), CURRENCY,
              "H-01与H-03可能重叠，主情景不得将四项简单相加", "", ""])
table(ws, ["假设ID", "根因假设", "初步状态", "量化影响", "单位", "支持证据摘要", "反驳/限制摘要", "责任人"], hrows,
      fmts={4: CNY}, widths=[10, 30, 12, 18, 10, 64, 64, 18], bold_last=True)

ws2 = wb.create_sheet("支持证据台账")
title(ws2, f"{ENTITY} · 附件02 支持证据台账", 9)
support_rows = [e for e in EVIDENCE if e[2] == "支持"]
table(ws2, ["证据ID", "假设ID", "方向", "指标", "数值", "单位", "来源ID", "独立验证", "说明"],
      [[e[0], e[1], e[2], e[3], e[4], e[5], e[6], e[7], e[8]] for e in support_rows],
      fmts={5: NUM6}, widths=[10, 10, 10, 36, 18, 14, 14, 12, 54])
notes(ws2, 12, ["支持证据只说明机制具有证据基础，不自动等同因果结论；置信度按附件04规则评分。"], 9)

ws3 = wb.create_sheet("影响量化")
title(ws3, f"{ENTITY} · 附件02 根因影响量化底表", 7)
impact_rows = [
    ["H-01", "TikTok促销毛利差", TIKTOK_PROMO_SALES, TIKTOK_NONPROMO_MARGIN - TIKTOK_PROMO_MARGIN, F("=C4*D4", H1_IMPACT), CURRENCY, "促销净销售×(非促销毛利率-促销毛利率)"],
    ["H-02", "Amazon净增履约成本", AMAZON_AFFECTED_ORDERS, AMAZON_NET_COST_UP, F("=C5*D5", H2_IMPACT), CURRENCY, "受影响订单×(毛增成本-返利抵扣)"],
    ["H-03", "低毛利套装结构差", MAY_SALES * BUNDLE_SHARE_DELTA, OTHER_MARGIN - BUNDLE_MARGIN, F("=C6*D6", H3_IMPACT), CURRENCY, "5月净销售×套装占比差×(其他毛利率-套装毛利率)"],
    ["H-04", "库存减值", 1.0, H4_IMPACT, F("=C7*D7", H4_IMPACT), CURRENCY, "一次性计提金额"],
]
table(ws3, ["假设ID", "影响项目", "数量/金额基数", "单位影响/率差", "量化影响", "单位", "公式口径"], impact_rows,
      fmts={3: NUM6, 4: NUM6, 5: CNY}, widths=[10, 28, 22, 20, 18, 10, 70])
ws3.cell(row=4, column=4).number_format = PCT
ws3.cell(row=6, column=4).number_format = PCT
notes(ws3, 10, [f"主情景采用H-01+H-02+H-04={money(PRIMARY_IMPACT)}元；H-03只作佐证，避免与H-01在套装订单上重复归因。"], 7)
save_with_cache(wb, os.path.join(ATT, "附件02_根因证据台账.xlsx"))

# ============================================================
# 五、附件03 反驳证据与标准化情景
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "反驳与限制证据"
title(ws, f"{ENTITY} · 附件03 反驳与限制证据", 9)
counter_rows = [e for e in EVIDENCE if e[2] in ("反驳", "限制")]
table(ws, ["证据ID", "假设ID", "方向", "指标", "数值", "单位", "来源ID", "独立验证", "说明"],
      [[e[0], e[1], e[2], e[3], e[4], e[5], e[6], e[7], e[8]] for e in counter_rows],
      fmts={5: NUM6}, widths=[10, 10, 10, 40, 18, 14, 14, 12, 60])

ws2 = wb.create_sheet("标准化情景")
title(ws2, f"{ENTITY} · 附件03 毛利标准化情景", 8)
scenarios = [
    ["S-00", "报告口径", 0.0, MAY_GP, MAY_MARGIN, "已报告", "不做调整"],
    ["S-01", "仅加回促销影响", H1_IMPACT, MAY_GP + H1_IMPACT, (MAY_GP + H1_IMPACT) / MAY_SALES, "诊断", "只检验H-01"],
    ["S-02", "仅加回履约影响", H2_IMPACT, MAY_GP + H2_IMPACT, (MAY_GP + H2_IMPACT) / MAY_SALES, "诊断", "只检验H-02"],
    ["S-03", "仅加回减值影响", H4_IMPACT, MAY_GP + H4_IMPACT, (MAY_GP + H4_IMPACT) / MAY_SALES, "诊断", "只检验H-04"],
    ["S-04", "主情景：H-01+H-02+H-04", PRIMARY_IMPACT, PRIMARY_NORMALIZED_GP, PRIMARY_NORMALIZED_MARGIN, "采用", "H-03与H-01重叠，主情景不计H-03"],
    ["S-05", "敏感性：H-01+H-03+H-04", H1_IMPACT + H3_IMPACT + H4_IMPACT,
     MAY_GP + H1_IMPACT + H3_IMPACT + H4_IMPACT, (MAY_GP + H1_IMPACT + H3_IMPACT + H4_IMPACT) / MAY_SALES, "敏感性", "替换H-02为H-03，仍不得四项全加"],
]
srows = []
for idx, s in enumerate(scenarios, 1):
    rr = 3 + idx
    srows.append([s[0], s[1], s[2], F(f"=$B$18+C{rr}", s[3]), F(f"=D{rr}/$B$17", s[4]),
                  F(f"=E{rr}-$B$19", s[4] - APR_MARGIN), s[5], s[6]])
table(ws2, ["情景ID", "情景", "加回影响", "标准化毛利额", "标准化毛利率", "较4月变化", "用途", "边界说明"], srows,
      fmts={3: CNY, 4: CNY, 5: PCT, 6: PCT}, widths=[10, 34, 18, 20, 18, 18, 12, 60])
table(ws2, ["事实输入", "数值", "单位"], [
    ["5月净销售", MAY_SALES, CURRENCY],
    ["5月毛利额", MAY_GP, CURRENCY],
    ["4月毛利率", APR_MARGIN, "%"],
], start=16, fmts={2: NUM6}, widths=[24, 22, 12])
ws2.cell(row=19, column=2).number_format = PCT
notes(ws2, 22, [f"主情景标准化毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}，较4月{PRIMARY_NORMALIZED_DELTA*100:+.6f}个百分点；说明已识别不利因素足以解释报告口径下滑，但不能证明因素可完全消除。"], 8)

ws3 = wb.create_sheet("口径边界")
title(ws3, f"{ENTITY} · 附件03 归因与标准化边界", 4)
table(ws3, ["规则ID", "规则", "执行口径", "禁用做法"], [
    ["B-01", "支持不等于因果", "支持、反驳、限制共同进入置信度评分", "只摘支持证据"],
    ["B-02", "重叠影响不得重复加回", "H-01与H-03主情景只计H-01，H-03作佐证", "四项量化影响直接相加"],
    ["B-03", "一次性不等于忽略", "H-04按已发生影响加回，同时跟踪复发风险", "把减值从经营事实中删除"],
    ["B-04", "标准化不是预算", "标准化情景只用于诊断，不替代6月目标", "把标准化毛利率写成实际业绩"],
    ["B-05", "比率全精度判定", "百分比至少保留6dp计算精度，展示可舍入", "用展示值反算阈值"],
], widths=[10, 28, 70, 52])
save_with_cache(wb, os.path.join(ATT, "附件03_反驳证据与标准化情景.xlsx"))

# ============================================================
# 六、附件04 置信度评分规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评分规则"
title(ws, f"{ENTITY} · 附件04 置信度评分规则", 5)
rule_rows = [[cid, name, weight, desc, "1~5分"] for cid, name, weight, desc in CRITERIA]
rule_rows.append(["合计", "权重合计", F("=SUM(C4:C8)", 1.0), "五项权重必须为100%", ""])
table(ws, ["标准ID", "评分维度", "权重", "评分说明", "分值"], rule_rows,
      fmts={3: PCT}, widths=[10, 20, 14, 76, 12], bold_last=True)
notes(ws, 12, ["置信度=Σ(维度得分×权重)/5；≥80%为高，70%~80%为中高，60%~70%为中，低于60%为低。"], 5)

ws2 = wb.create_sheet("置信度评分")
title(ws2, f"{ENTITY} · 附件04 四项根因置信度评分", 10)
score_rows = []
for idx, h in enumerate(HYPOTHESES, 1):
    rr = 3 + idx
    score_rows.append([h["id"], h["name"], *h["scores"], F(f"=SUMPRODUCT(C{rr}:G{rr},$C$4:$G$8)/5", h["confidence"]),
                       h["confidence_level"], h["impact"]])
# 说明：权重在C4:C8为纵向，评分表公式改用显式乘法，避免方向不一致。
score_rows = []
for idx, h in enumerate(HYPOTHESES, 1):
    rr = 3 + idx
    formula = f"=(C{rr}*'评分规则'!$C$4+D{rr}*'评分规则'!$C$5+E{rr}*'评分规则'!$C$6+F{rr}*'评分规则'!$C$7+G{rr}*'评分规则'!$C$8)/5"
    score_rows.append([h["id"], h["name"], *h["scores"], F(formula, h["confidence"]), h["confidence_level"], h["impact"]])
score_rows.append(["总体", "按量化影响加权（含重叠提示）", "", "", "", "", "",
                   F("=SUMPRODUCT(H4:H7,J4:J7)/SUM(J4:J7)", OVERALL_CONFIDENCE), OVERALL_LEVEL, F("=SUM(J4:J7)", IMPACT_TOTAL)])
table(ws2, ["假设ID", "根因假设", "数据质量", "来源独立性", "时间一致性", "机制具体性", "反驳检验", "置信度", "等级", "量化影响"], score_rows,
      fmts={8: PCT, 10: CNY}, widths=[10, 34, 12, 14, 14, 14, 12, 14, 12, 18], bold_last=True)
notes(ws2, 11, ["总体置信度仅表示证据综合强度；H-03与H-01可能重叠，量化影响加权不能替代主情景的防重叠处理。"], 10)

ws3 = wb.create_sheet("结论分级")
title(ws3, f"{ENTITY} · 附件04 结论状态与升级条件", 5)
table(ws3, ["状态", "条件", "可写入结论", "必须保留", "升级动作"], [
    ["已验证", "证据独立且量化影响闭合", "可作为本月已确认事实", "来源ID与复核记录", "月度复核是否复发"],
    ["暂定", "有支持证据但仍有反驳或限制", "可作为主因假设，不得写成唯一根因", "反驳证据与置信度", "补证后重新评分"],
    ["佐证", "支持方向但与其他假设重叠", "用于解释机制，不叠加量化影响", "重叠说明", "拆分订单或SKU后重算"],
    ["证据不足", "缺少独立数据或机制不清", "不得进入主结论", "缺口清单", "指定责任人与截止日"],
], widths=[14, 48, 52, 40, 40])
save_with_cache(wb, os.path.join(ATT, "附件04_置信度评分规则.xlsx"))

# ============================================================
# 七、附件05 跟踪台账与审计索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "行动跟踪台账"
title(ws, f"{ENTITY} · 附件05 月度复盘行动跟踪台账", 8)
table(ws, ["行动ID", "关联假设", "行动项", "责任人", "截止日", "状态", "验收口径", "证据引用"], ACTIONS,
      widths=[10, 12, 34, 18, 14, 14, 76, 20])
notes(ws, 14, ["状态口径：已完成需有验收证据；待验证表示动作已提交但复核未签认；进行中不得提前关闭。"], 8)

ws2 = wb.create_sheet("数据来源索引")
title(ws2, f"{ENTITY} · 附件05 数据来源与血缘索引", 6)
table(ws2, ["来源ID", "来源名称", "责任方", "关闭/更新时间", "版本", "覆盖字段"], SOURCES,
      widths=[10, 34, 18, 18, 14, 54])

ws3 = wb.create_sheet("审计勾稽")
title(ws3, f"{ENTITY} · 附件05 计数与勾稽审计", 6)
audit_rows = [
    ["证据总数", F("=7+4+1", 12), 12, "条", "支持7+反驳4+限制1", F('=IF(B4=C4,"PASS","FAIL")', "PASS")],
    ["行动总数", F("=COUNTA('行动跟踪台账'!A4:A11)", ACTION_COUNTS["total"]), 8, "项", "A-01~A-08", F('=IF(B5=C5,"PASS","FAIL")', "PASS")],
    ["进行中行动", F('=COUNTIF(\'行动跟踪台账\'!F4:F11,"进行中")', ACTION_COUNTS["in_progress"]), 4, "项", "状态计数", F('=IF(B6=C6,"PASS","FAIL")', "PASS")],
    ["待验证行动", F('=COUNTIF(\'行动跟踪台账\'!F4:F11,"待验证")', ACTION_COUNTS["pending_validation"]), 3, "项", "状态计数", F('=IF(B7=C7,"PASS","FAIL")', "PASS")],
    ["已完成行动", F('=COUNTIF(\'行动跟踪台账\'!F4:F11,"已完成")', ACTION_COUNTS["completed"]), 1, "项", "状态计数", F('=IF(B8=C8,"PASS","FAIL")', "PASS")],
    ["行动状态合计差", F("=SUM(B6:B8)-B5", 0), 0, "项", "状态合计=行动总数", F('=IF(B9=C9,"PASS","FAIL")', "PASS")],
    ["来源条目", F("=COUNTA('数据来源索引'!A4:A15)", 12), 12, "条", "S-01~S-12", F('=IF(B10=C10,"PASS","FAIL")', "PASS")],
]
table(ws3, ["审计项", "实算值", "期望值", "单位", "说明", "判定"], audit_rows,
      fmts={2: NUM6, 3: NUM6}, widths=[24, 18, 18, 12, 46, 12])
save_with_cache(wb, os.path.join(ATT, "附件05_跟踪台账与审计索引.xlsx"))

# ============================================================
# 八、交付物：七表月度经营复盘纪要
# ============================================================
DEL_NAME = "2026年5月月度经营例会复盘纪要.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "复盘结论总表"
title(ws, f"{ENTITY} · {PERIOD}月度经营例会复盘结论", 6)
summary_rows = [
    ["事实", "4月净销售", F("='毛利桥与事实'!B8", APR_SALES), CURRENCY, "S-11", "已关闭账期"],
    ["事实", "5月净销售", F("='毛利桥与事实'!E8", MAY_SALES), CURRENCY, "S-01/S-02", "已关闭账期"],
    ["事实", "4月毛利率", F("='毛利桥与事实'!C8", APR_MARGIN), "%", "S-11", "已关闭账期"],
    ["事实", "5月毛利率", F("='毛利桥与事实'!F8", MAY_MARGIN), "%", "S-01/S-02", "已关闭账期"],
    ["事实", "毛利率变化", F("='毛利桥与事实'!I8", MARGIN_DELTA), "pct_point", "S-01/S-02/S-11", "下滑3.000000个百分点"],
    ["结论", "主情景标准化毛利率", F("='标准化情景'!E8", PRIMARY_NORMALIZED_MARGIN), "%", "H-01/H-02/H-04", "H-03作佐证不叠加"],
    ["结论", "总体证据置信度", F("='置信度评分'!H8", OVERALL_CONFIDENCE), "%", "附件04", OVERALL_LEVEL],
    ["结论", "本月结论", "毛利率下滑真实；促销稀释、履约成本上升与库存减值有证据支持，低毛利套装占比上升为佐证；不得表述为单一根因", "text", "E-01~E-12", "暂定主因+已确认一次性影响"],
    ["跟踪", "行动项", F("='行动跟踪台账'!B13", ACTION_COUNTS["total"]), "项", "A-01~A-08", "1已完成/4进行中/3待验证"],
]
table(ws, ["层次", "项目", "数值/结论", "单位", "依据", "说明"], summary_rows,
      fmts={3: NUM6}, widths=[10, 30, 78, 14, 24, 48])
for rr in (6, 7, 9, 10):
    ws.cell(row=rr, column=3).number_format = PCT
ws.cell(row=8, column=3).number_format = PCT
notes(ws, 15, [f"例会日期{MEETING_DATE}；结论与数据通过来源ID、证据ID、假设ID、行动ID四类标识双向可追溯。"], 6)

ws2 = wb.create_sheet("毛利桥与事实")
title(ws2, f"{ENTITY} · {PERIOD}毛利事实与变动桥", 13)
fact_rows = []
for idx, c in enumerate(CHANNELS, 1):
    rr = 3 + idx
    fact_rows.append([c["name"], c["apr_sales"], c["apr_margin"], F(f"=B{rr}*C{rr}", c["apr_gp"]),
                      c["may_sales"], c["may_margin"], F(f"=E{rr}*F{rr}", c["may_gp"]),
                      F(f"=E{rr}-B{rr}", c["sales_delta"]), F(f"=F{rr}-C{rr}", c["margin_delta"]),
                      F(f"=G{rr}-D{rr}", c["gp_delta"]), c["apr_orders"], c["may_orders"], c["owner"]])
fact_rows.append(["合计", F("=SUM(B4:B7)", APR_SALES), F("=D8/B8", APR_MARGIN), F("=SUM(D4:D7)", APR_GP),
                  F("=SUM(E4:E7)", MAY_SALES), F("=G8/E8", MAY_MARGIN), F("=SUM(G4:G7)", MAY_GP),
                  F("=E8-B8", SALES_DELTA), F("=F8-C8", MARGIN_DELTA), F("=G8-D8", GP_DELTA),
                  F("=SUM(K4:K7)", APR_ORDERS), F("=SUM(L4:L7)", MAY_ORDERS), "财务BP"])
table(ws2, ["渠道", "4月净销售", "4月毛利率", "4月毛利额", "5月净销售", "5月毛利率", "5月毛利额",
            "净销售变化", "毛利率变化", "毛利额变化", "4月订单", "5月订单", "责任人"], fact_rows,
      fmts={2: CNY, 3: PCT, 4: CNY, 5: CNY, 6: PCT, 7: CNY, 8: CNY, 9: PCT, 10: CNY, 11: INT, 12: INT},
      widths=[20, 16, 14, 16, 16, 14, 16, 16, 14, 16, 12, 12, 18], bold_last=True)
bridge_rows = []
for idx, c in enumerate(CHANNELS, 1):
    src = 3 + idx
    bridge_rows.append([c["name"], F(f"=B{src}*(F{src}-C{src})", c["within"]), F(f"=(E{src}-B{src})*C{src}", c["mix"]),
                        F(f"=(E{src}-B{src})*(F{src}-C{src})", c["interaction"]), F(f"=SUM(B{11+idx}:D{11+idx})", c["gp_delta"]),
                        F(f"=J{src}", c["gp_delta"]), F(f"=ROUND(E{11+idx}-F{11+idx},6)", 0.0)])
bridge_rows.append(["合计", F("=SUM(B12:B15)", WITHIN), F("=SUM(C12:C15)", MIX), F("=SUM(D12:D15)", INTERACTION),
                    F("=SUM(E12:E15)", GP_DELTA), F("=SUM(F12:F15)", GP_DELTA), F("=ROUND(E16-F16,6)", BRIDGE_DIFF)])
table(ws2, ["渠道", "毛利率效应", "销售结构效应", "交互效应", "桥接毛利变化", "实际毛利变化", "勾稽差"], bridge_rows,
      start=11, fmts={2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY}, widths=[20, 18, 18, 18, 18, 18, 16], bold_last=True)
notes(ws2, 19, ["事实口径：净销售已扣退款与取消；订单数仅作规模辅助，不参与毛利桥；所有百分比按未舍入值计算。"], 13)

ws3 = wb.create_sheet("根因与反驳证据")
title(ws3, f"{ENTITY} · 根因、反驳与限制证据链", 9)
table(ws3, ["证据ID", "假设ID", "方向", "指标", "数值", "单位", "来源ID", "独立验证", "说明"], EVIDENCE,
      fmts={5: NUM6}, widths=[10, 10, 10, 42, 20, 14, 16, 12, 64])
notes(ws3, 18, [f"证据计数闭合：支持{EVIDENCE_COUNTS['support']}条+反驳{EVIDENCE_COUNTS['counter']}条+限制{EVIDENCE_COUNTS['limitation']}条={EVIDENCE_COUNTS['total']}条；反驳与限制不得从结论档案删除。"], 9)

ws4 = wb.create_sheet("置信度评分")
title(ws4, f"{ENTITY} · 根因结论置信度评分", 10)
score_rows2 = []
for idx, h in enumerate(HYPOTHESES, 1):
    rr = 3 + idx
    formula = f"=(C{rr}*$C$11+D{rr}*$C$12+E{rr}*$C$13+F{rr}*$C$14+G{rr}*$C$15)/5"
    score_rows2.append([h["id"], h["name"], *h["scores"], F(formula, h["confidence"]), h["confidence_level"], h["impact"]])
score_rows2.append(["总体", "按量化影响加权（含重叠提示）", "", "", "", "", "",
                    F("=SUMPRODUCT(H4:H7,J4:J7)/SUM(J4:J7)", OVERALL_CONFIDENCE), OVERALL_LEVEL, F("=SUM(J4:J7)", IMPACT_TOTAL)])
table(ws4, ["假设ID", "根因假设", "数据质量", "来源独立性", "时间一致性", "机制具体性", "反驳检验", "置信度", "等级", "量化影响"], score_rows2,
      fmts={8: PCT, 10: CNY}, widths=[10, 34, 12, 14, 14, 14, 12, 14, 12, 18], bold_last=True)
crit_rows = [[cid, name, weight, desc, "1~5分"] for cid, name, weight, desc in CRITERIA]
table(ws4, ["标准ID", "评分维度", "权重", "评分说明", "分值"], crit_rows,
      start=10, fmts={3: PCT}, widths=[10, 20, 14, 76, 12])
notes(ws4, 18, [f"总体置信度{pct(OVERALL_CONFIDENCE)}，等级{OVERALL_LEVEL}；等级只描述证据强度，不替代标准化情景的防重叠归因。"], 10)

ws5 = wb.create_sheet("标准化情景")
title(ws5, f"{ENTITY} · 毛利率标准化情景与归因边界", 8)
srows2 = []
for idx, s in enumerate(scenarios, 1):
    rr = 3 + idx
    srows2.append([s[0], s[1], s[2], F(f"='毛利桥与事实'!G8+C{rr}", s[3]), F(f"=D{rr}/'毛利桥与事实'!E8", s[4]),
                   F(f"=E{rr}-'毛利桥与事实'!C8", s[4] - APR_MARGIN), s[5], s[6]])
table(ws5, ["情景ID", "情景", "加回影响", "标准化毛利额", "标准化毛利率", "较4月变化", "用途", "边界说明"], srows2,
      fmts={3: CNY, 4: CNY, 5: PCT, 6: PCT}, widths=[10, 34, 18, 20, 18, 18, 12, 64])
notes(ws5, 12, [f"采用S-04主情景：加回{money(PRIMARY_IMPACT)}元，标准化毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}；H-03与H-01可能重叠，不进入主情景加总。"], 8)

ws6 = wb.create_sheet("行动跟踪台账")
title(ws6, f"{ENTITY} · 行动项、责任人与验收口径", 8)
table(ws6, ["行动ID", "关联假设", "行动项", "责任人", "截止日", "状态", "验收口径", "证据引用"], ACTIONS,
      widths=[10, 12, 34, 18, 14, 14, 76, 20])
status_rows = [
    ["行动总数", F("=COUNTA(A4:A11)", ACTION_COUNTS["total"]), "项"],
    ["进行中", F('=COUNTIF(F4:F11,"进行中")', ACTION_COUNTS["in_progress"]), "项"],
    ["待验证", F('=COUNTIF(F4:F11,"待验证")', ACTION_COUNTS["pending_validation"]), "项"],
    ["已完成", F('=COUNTIF(F4:F11,"已完成")', ACTION_COUNTS["completed"]), "项"],
    ["状态合计差", F("=SUM(B14:B16)-B13", 0), "项"],
]
table(ws6, ["状态审计", "数值", "单位"], status_rows, start=12, fmts={2: INT}, widths=[24, 18, 12])

ws7 = wb.create_sheet("审计索引")
title(ws7, f"{ENTITY} · 数据来源、计数与公式审计", 6)
audit_rows2 = [
    ["4月净销售", F("='毛利桥与事实'!B8", APR_SALES), APR_SALES, CURRENCY, "渠道加总", F('=IF(ABS(B4-C4)<0.000001,"PASS","FAIL")', "PASS")],
    ["5月净销售", F("='毛利桥与事实'!E8", MAY_SALES), MAY_SALES, CURRENCY, "渠道加总", F('=IF(ABS(B5-C5)<0.000001,"PASS","FAIL")', "PASS")],
    ["4月毛利额", F("='毛利桥与事实'!D8", APR_GP), APR_GP, CURRENCY, "渠道加总", F('=IF(ABS(B6-C6)<0.000001,"PASS","FAIL")', "PASS")],
    ["5月毛利额", F("='毛利桥与事实'!G8", MAY_GP), MAY_GP, CURRENCY, "渠道加总", F('=IF(ABS(B7-C7)<0.000001,"PASS","FAIL")', "PASS")],
    ["毛利桥勾稽差", F("='毛利桥与事实'!G16", BRIDGE_DIFF), 0.0, CURRENCY, "必须为0", F('=IF(ABS(B8-C8)<0.000001,"PASS","FAIL")', "PASS")],
    ["证据总数", F("=COUNTA('根因与反驳证据'!A4:A15)", 12), 12, "条", "E-01~E-12", F('=IF(B9=C9,"PASS","FAIL")', "PASS")],
    ["支持证据", F('=COUNTIF(\'根因与反驳证据\'!C4:C15,"支持")', 7), 7, "条", "方向计数", F('=IF(B10=C10,"PASS","FAIL")', "PASS")],
    ["反驳证据", F('=COUNTIF(\'根因与反驳证据\'!C4:C15,"反驳")', 4), 4, "条", "方向计数", F('=IF(B11=C11,"PASS","FAIL")', "PASS")],
    ["限制证据", F('=COUNTIF(\'根因与反驳证据\'!C4:C15,"限制")', 1), 1, "条", "方向计数", F('=IF(B12=C12,"PASS","FAIL")', "PASS")],
    ["证据方向合计差", F("=SUM(B10:B12)-B9", 0), 0, "条", "方向合计=证据总数", F('=IF(B13=C13,"PASS","FAIL")', "PASS")],
    ["行动总数", F("='行动跟踪台账'!B13", 8), 8, "项", "A-01~A-08", F('=IF(B14=C14,"PASS","FAIL")', "PASS")],
    ["行动状态合计差", F("='行动跟踪台账'!B17", 0), 0, "项", "状态合计=行动总数", F('=IF(B15=C15,"PASS","FAIL")', "PASS")],
    ["主情景加回影响", F("='标准化情景'!C8", PRIMARY_IMPACT), PRIMARY_IMPACT, CURRENCY, "H-01+H-02+H-04", F('=IF(ABS(B16-C16)<0.000001,"PASS","FAIL")', "PASS")],
    ["来源条目", F("=COUNTA(A22:A33)", 12), 12, "条", "S-01~S-12", F('=IF(B17=C17,"PASS","FAIL")', "PASS")],
]
table(ws7, ["审计项", "实算值", "期望值", "单位", "说明", "判定"], audit_rows2,
      fmts={2: NUM6, 3: NUM6}, widths=[26, 20, 20, 12, 44, 12])
table(ws7, ["来源ID", "来源名称", "责任方", "关闭/更新时间", "版本", "覆盖字段"], SOURCES,
      start=21, widths=[10, 34, 18, 18, 14, 54])
notes(ws7, 36, ["公式审计：所有公式单元格写入OOXML缓存；gen_data.py回读data_only、递归实算与独立复算三层校验，任何一层非零误差即断言失败。"], 6)
save_with_cache(wb, os.path.join(DEL, DEL_NAME))

# ============================================================
# 九、公式缓存、递归实算与独立回读复算
# ============================================================
def close(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-7)
    return a == b


def glob_xlsx(folder):
    return [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.endswith(".xlsx")]


def verify_formula_cache():
    errors = []
    max_abs = 0.0
    checks = 0
    for path in sorted(list(glob_xlsx(ATT)) + list(glob_xlsx(DEL))):
        items = FILE_FORMULA_AUDIT[os.path.basename(path)]
        wf = openpyxl.load_workbook(path, data_only=False)
        wv = openpyxl.load_workbook(path, data_only=True)
        for item in items:
            checks += 1
            sf = wf[item["sheet"]][item["coord"]]
            sv = wv[item["sheet"]][item["coord"]].value
            if sf.data_type != "f" or sf.value != item["formula"]:
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} formula mismatch")
            if not close(sv, item["expected"]):
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} cache {sv}!={item['expected']}")
            if isinstance(sv, (int, float)) and isinstance(item["expected"], (int, float)):
                max_abs = max(max_abs, abs(float(sv) - float(item["expected"])))
        wf.close()
        wv.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_formula_evaluation():
    """从原始单元格递归实算全部公式，不信任OOXML缓存。"""
    def flat(v):
        if isinstance(v, (list, tuple)):
            out = []
            for x in v:
                out.extend(flat(x))
            return out
        return [v]

    def SUM(*args):
        return sum(x for x in flat(list(args)) if isinstance(x, (int, float)))

    def SUMPRODUCT(*args):
        arrays = [flat(list(a)) for a in args]
        return sum(math.prod(vals) for vals in zip(*arrays))

    def COUNTA(*args):
        return sum(1 for x in flat(list(args)) if x is not None)

    def COUNTIF(rng, criteria):
        return sum(1 for x in flat(rng) if x == criteria)

    def COUNTIFS(*args):
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        return sum(1 for vals in zip(*ranges) if all(v == c for v, c in zip(vals, criteria)))

    def IF(cond, yes, no):
        return yes if cond else no

    def AND(*args):
        return all(args)

    ref_re = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")

    class Evaluator:
        def __init__(self, path):
            self.wb = openpyxl.load_workbook(path, data_only=False)
            self.memo = {}
            self.active = set()

        def value(self, sheet, coord):
            coord = coord.replace("$", "").upper()
            key = (sheet, coord)
            if key in self.memo:
                return self.memo[key]
            if key in self.active:
                raise ValueError("cycle " + str(key))
            self.active.add(key)
            cell = self.wb[sheet][coord]
            if cell.data_type != "f":
                val = cell.value
            else:
                expr = cell.value[1:]
                def repl(m):
                    sn = m.group(1) or m.group(2) or sheet
                    a = m.group(3).replace("$", "").upper()
                    b = m.group(4)
                    ref = a + ((":" + b.replace("$", "").upper()) if b else "")
                    return f"R({sn!r},{ref!r})"
                expr = ref_re.sub(repl, expr)
                expr = expr.replace("<>", "!=")
                expr = re.sub(r"(?<![<>=!])=(?!=)", "==", expr)
                val = self.safe_eval(expr)
            self.active.remove(key)
            self.memo[key] = val
            return val

        def safe_eval(self, expr):
            funcs = dict(R=self.ref, SUM=SUM, SUMPRODUCT=SUMPRODUCT, COUNTA=COUNTA,
                         COUNTIF=COUNTIF, COUNTIFS=COUNTIFS, IF=IF, AND=AND, ABS=abs,
                         ROUND=lambda x, n: round(x, n))
            binops = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b,
                      ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}
            cmpops = {ast.Eq: lambda a, b: a == b, ast.NotEq: lambda a, b: a != b,
                      ast.Lt: lambda a, b: a < b, ast.LtE: lambda a, b: a <= b,
                      ast.Gt: lambda a, b: a > b, ast.GtE: lambda a, b: a >= b}
            def walk(node):
                if isinstance(node, ast.Expression):
                    return walk(node.body)
                if isinstance(node, ast.Constant):
                    return node.value
                if isinstance(node, ast.BinOp) and type(node.op) in binops:
                    return binops[type(node.op)](walk(node.left), walk(node.right))
                if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                    v = walk(node.operand)
                    return v if isinstance(node.op, ast.UAdd) else -v
                if isinstance(node, ast.Compare):
                    left = walk(node.left)
                    for op, comp in zip(node.ops, node.comparators):
                        right = walk(comp)
                        if not cmpops[type(op)](left, right):
                            return False
                        left = right
                    return True
                if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs:
                    return funcs[node.func.id](*[walk(a) for a in node.args])
                raise ValueError("unsupported expression: " + ast.dump(node))
            return walk(ast.parse(expr, mode="eval"))

        def ref(self, sheet, ref):
            if ":" not in ref:
                return self.value(sheet, ref)
            min_c, min_r, max_c, max_r = range_boundaries(ref)
            return [[self.value(sheet, f"{get_column_letter(c)}{r}") for c in range(min_c, max_c + 1)]
                    for r in range(min_r, max_r + 1)]

    errors = []
    max_abs = 0.0
    checks = 0
    for path in sorted(list(glob_xlsx(ATT)) + list(glob_xlsx(DEL))):
        ev = Evaluator(path)
        expected_map = {(i["sheet"], i["coord"]): i["expected"] for i in FILE_FORMULA_AUDIT[os.path.basename(path)]}
        for ws in ev.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type != "f":
                        continue
                    checks += 1
                    try:
                        actual = ev.value(ws.title, cell.coordinate)
                        expected = expected_map[(ws.title, cell.coordinate)]
                        if not close(actual, expected):
                            errors.append(f"{os.path.basename(path)}:{ws.title}!{cell.coordinate} eval {actual}!={expected}")
                        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
                            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
                    except Exception as exc:
                        errors.append(f"{os.path.basename(path)}:{ws.title}!{cell.coordinate} {type(exc).__name__}:{exc}")
        ev.wb.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_independent_recalc():
    path = os.path.join(DEL, DEL_NAME)
    wb = openpyxl.load_workbook(path, data_only=True)
    s = wb["毛利桥与事实"]
    checks = {
        "4月净销售": (s["B8"].value, sum(c["apr_sales"] for c in CHANNELS)),
        "5月净销售": (s["E8"].value, sum(c["may_sales"] for c in CHANNELS)),
        "4月毛利额": (s["D8"].value, sum(c["apr_gp"] for c in CHANNELS)),
        "5月毛利额": (s["G8"].value, sum(c["may_gp"] for c in CHANNELS)),
        "4月毛利率": (s["C8"].value, APR_GP / APR_SALES),
        "5月毛利率": (s["F8"].value, MAY_GP / MAY_SALES),
        "毛利桥勾稽差": (s["G16"].value, 0.0),
    }
    for idx, c in enumerate(CHANNELS, 4):
        checks[f"{c['name']}毛利桥差"] = (s[f"G{idx + 8}"].value, 0.0)
    sc = wb["标准化情景"]
    checks["主情景加回影响"] = (sc["C8"].value, PRIMARY_IMPACT)
    checks["主情景标准化毛利"] = (sc["D8"].value, PRIMARY_NORMALIZED_GP)
    checks["主情景标准化毛利率"] = (sc["E8"].value, PRIMARY_NORMALIZED_MARGIN)
    cf = wb["置信度评分"]
    checks["总体置信度"] = (cf["H8"].value, OVERALL_CONFIDENCE)
    ac = wb["行动跟踪台账"]
    checks["行动总数"] = (ac["B13"].value, 8)
    checks["行动状态差"] = (ac["B17"].value, 0)
    au = wb["审计索引"]
    for rr in range(4, 18):
        checks[f"审计行{rr}"] = (au[f"F{rr}"].value, "PASS")
    errors = []
    max_abs = 0.0
    for name, (actual, expected) in checks.items():
        if not close(actual, expected):
            errors.append(f"{name}: {actual}!={expected}")
        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
    wb.close()
    return dict(checks=len(checks), errors=errors, max_abs_error=max_abs)


cache_verify = verify_formula_cache()
formula_eval_verify = verify_formula_evaluation()
recalc_verify = verify_independent_recalc()
assert not cache_verify["errors"], cache_verify["errors"]
assert not formula_eval_verify["errors"], formula_eval_verify["errors"]
assert not recalc_verify["errors"], recalc_verify["errors"]

# ============================================================
# 十、stats.json、spec.json、TASK.md与题目档案
# ============================================================
stats = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="记录经营复盘结论", period=PERIOD,
    prior_period=PRIOR_PERIOD, meeting_date=MEETING_DATE, currency=CURRENCY, entity=ENTITY,
    facts=dict(apr_sales=APR_SALES, may_sales=MAY_SALES, apr_gp=APR_GP, may_gp=MAY_GP,
               apr_margin=APR_MARGIN, may_margin=MAY_MARGIN, margin_delta=MARGIN_DELTA,
               sales_delta=SALES_DELTA, gp_delta=GP_DELTA, apr_orders=APR_ORDERS, may_orders=MAY_ORDERS,
               reconciliation_diff=BRIDGE_DIFF),
    channels=CHANNELS,
    bridge=dict(within=WITHIN, mix=MIX, interaction=INTERACTION, total=GP_DELTA, reconciliation_diff=BRIDGE_DIFF),
    hypotheses=HYPOTHESES,
    evidence=dict(counts=EVIDENCE_COUNTS, rows=EVIDENCE),
    normalization=dict(primary_impact=PRIMARY_IMPACT, primary_gp=PRIMARY_NORMALIZED_GP,
                       primary_margin=PRIMARY_NORMALIZED_MARGIN, primary_delta=PRIMARY_NORMALIZED_DELTA,
                       overlap_rule="H-01与H-03主情景只计H-01，H-03作佐证"),
    confidence=dict(overall=OVERALL_CONFIDENCE, level=OVERALL_LEVEL,
                    criteria=[dict(id=c[0], name=c[1], weight=c[2], description=c[3]) for c in CRITERIA]),
    actions=dict(counts=ACTION_COUNTS, rows=ACTIONS),
    sources=SOURCES,
    counts=dict(channels=4, hypotheses=4, evidence=12, support=7, counter=4, limitation=1,
                actions=8, in_progress=4, pending_validation=3, completed=1, sources=12),
    formulas=dict(by_file=FILE_FORMULA_COUNTS, total=sum(FILE_FORMULA_COUNTS.values()),
                  cache_verification=cache_verify, formula_evaluation=formula_eval_verify,
                  independent_recalculation=recalc_verify),
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

prompt = f"""你是{ENTITY}的经营复盘经理。公司于{MEETING_DATE}召开{PERIOD}月度经营例会，需要围绕毛利率下滑形成可追溯的复盘纪要。5月净销售{money(MAY_SALES)}元、毛利额{money(MAY_GP)}元、毛利率{pct(MAY_MARGIN)}；4月净销售{money(APR_SALES)}元、毛利额{money(APR_GP)}元、毛利率{pct(APR_MARGIN)}，毛利率环比下降{abs(MARGIN_DELTA)*100:.6f}个百分点。

现提供5份附件：附件01_月度经营事实底表.xlsx（四渠道净销售、毛利率、订单与毛利变动桥）；附件02_根因证据台账.xlsx（四项根因假设、支持证据与量化影响）；附件03_反驳证据与标准化情景.xlsx（反驳/限制证据、标准化情景与防重叠边界）；附件04_置信度评分规则.xlsx（五维评分、权重与结论分级）；附件05_跟踪台账与审计索引.xlsx（行动项、数据来源与计数勾稽）。

请输出《{DEL_NAME}》，包含7个Sheet：①复盘结论总表；②毛利桥与事实；③根因与反驳证据；④置信度评分；⑤标准化情景；⑥行动跟踪台账；⑦审计索引。要求：先记录事实，再列根因支持证据、反驳/限制证据；按附件04计算各项置信度；主情景采用H-01+H-02+H-04，H-03只作佐证，禁止把可能重叠的四项影响直接相加；所有结论保留来源ID、证据ID、假设ID与行动ID；行动项必须有责任人、截止日、状态和验收口径。所有数字必须由附件独立复算，计数闭合、勾稽差为0，关键计算使用真实Excel公式并写入OOXML缓存值。"""

steps = [
    f"核对事实口径：4月净销售{money(APR_SALES)}元、毛利{money(APR_GP)}元、毛利率{pct(APR_MARGIN)}；5月净销售{money(MAY_SALES)}元、毛利{money(MAY_GP)}元、毛利率{pct(MAY_MARGIN)}；毛利率变化{MARGIN_DELTA*100:+.6f}个百分点。",
    f"复算四渠道毛利桥：Amazon US/TikTok Shop US/DTC独立站/分销渠道毛利率效应合计{money(WITHIN)}元、销售结构效应{money(MIX)}元、交互效应{money(INTERACTION)}元，合计{money(GP_DELTA)}元，勾稽差0.00元。",
    f"量化根因：H-01促销毛利差{money(H1_IMPACT)}元；H-02 Amazon净增履约成本{money(H2_IMPACT)}元；H-03低毛利套装结构差{money(H3_IMPACT)}元；H-04库存减值{money(H4_IMPACT)}元。H-01与H-03可能重叠，主情景只计H-01。",
    f"保留反驳与限制：TikTok剔除促销后毛利率仍较4月变化{H1_COUNTER_PP*100:+.6f}个百分点；Amazon仅{AMAZON_AFFECTED_SHARE*100:.6f}%订单适用新运价且返利抵扣{H2_REBATE_RATE*100:.6f}%；核心A类商品毛利率稳定在39.100000%。",
    f"按五维规则评分：H-01置信度{pct(HYPOTHESES[0]['confidence'])}、H-02{pct(HYPOTHESES[1]['confidence'])}、H-03{pct(HYPOTHESES[2]['confidence'])}、H-04{pct(HYPOTHESES[3]['confidence'])}；总体加权置信度{pct(OVERALL_CONFIDENCE)}，等级{OVERALL_LEVEL}。",
    f"计算主情景：加回H-01+H-02+H-04={money(PRIMARY_IMPACT)}元，标准化毛利{money(PRIMARY_NORMALIZED_GP)}元、毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}，较4月{PRIMARY_NORMALIZED_DELTA*100:+.6f}个百分点；标准化只用于诊断，不替代实际业绩。",
    f"登记行动台账：8项行动=进行中{ACTION_COUNTS['in_progress']}+待验证{ACTION_COUNTS['pending_validation']}+已完成{ACTION_COUNTS['completed']}；A-01~A-08均保留责任人、截止日、状态、验收口径与证据引用。",
    "完成审计：四渠道、证据12条、假设4项、来源12条、行动8项全部闭合；毛利桥、证据方向、行动状态与主情景加回影响勾稽差均为0；公式缓存、递归实算、独立回读复算零误差。",
]

golden = f"""《{DEL_NAME}》
（{ENTITY} · {PERIOD}月度经营例会 · CNY · 例会日期{MEETING_DATE}）

一、事实层
4月净销售{money(APR_SALES)}元、毛利额{money(APR_GP)}元、毛利率{pct(APR_MARGIN)}；5月净销售{money(MAY_SALES)}元、毛利额{money(MAY_GP)}元、毛利率{pct(MAY_MARGIN)}。5月净销售环比增加{money(SALES_DELTA)}元，但毛利额减少{money(abs(GP_DELTA))}元，毛利率下降{abs(MARGIN_DELTA)*100:.6f}个百分点。订单由{APR_ORDERS:,}单增至{MAY_ORDERS:,}单，订单增长未带来毛利额增长。

二、毛利桥
四渠道毛利变化={money(WITHIN)}元（毛利率效应）+{money(MIX)}元（销售结构效应）+{money(INTERACTION)}元（交互效应）={money(GP_DELTA)}元，与实际毛利变化一致，勾稽差0.00元。TikTok Shop US毛利率由32.000000%降至26.000000%，Amazon US由37.000000%降至34.000000%，是主要毛利率拖累；DTC与分销渠道部分对冲。

三、根因与反驳
H-01 TikTok促销稀释：促销订单4,800单，占16,000单的37.500000%；促销净销售2,304,000.00元、毛利率18.500000%，非促销毛利率{TIKTOK_NONPROMO_MARGIN*100:.6f}%，量化影响{money(H1_IMPACT)}元。反驳证据：剔除促销后仍较4月下降{abs(H1_COUNTER_PP)*100:.6f}个百分点，不能解释全部缺口。置信度78.000000%，暂定。
H-02 Amazon履约成本上升：50,000单中60.000000%适用新运价，毛增6.48元/单、返利抵扣1.08元/单，净增5.40元/单，量化影响162,000.00元。反驳/限制：40.000000%订单仍用旧运价，返利已抵消16.666667%。置信度65.000000%，暂定。
H-03低毛利套装占比上升：入门套装占比由11.200000%升至18.600000%，毛利率21.800000%低于其他商品38.400000%，结构差量化302,186.40元。反驳：核心A类商品毛利率稳定39.100000%，且与H-01订单可能重叠。置信度66.000000%，仅作佐证。
H-04库存减值：5月计提186,000.00元计入销售成本，审批、凭证、SKU清单一致。反驳：政策连续，不能忽略复发风险。置信度88.000000%，存在性已验证、复发风险待跟踪。

四、标准化情景与结论置信度
主情景采用H-01+H-02+H-04，加回{money(PRIMARY_IMPACT)}元；标准化毛利{money(PRIMARY_NORMALIZED_GP)}元、毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}，较4月{PRIMARY_NORMALIZED_DELTA*100:+.6f}个百分点。H-03不进入主情景，避免与H-01重复归因。总体加权置信度{pct(OVERALL_CONFIDENCE)}，等级{OVERALL_LEVEL}。结论：毛利率下滑是事实，促销稀释、履约成本上升和一次性减值有较强证据，低毛利套装结构是佐证；不得写成单一根因，也不得把标准化毛利率当作实际业绩。

五、行动与跟踪
8项行动=进行中4+待验证3+已完成1。A-01设TikTok促销毛利护栏；A-02核验Amazon运价；A-03重订套装价格组合；A-04归档减值并判定复发风险；A-05补做促销队列对照；A-06固化数据血缘；A-07归档例会纪要；A-08验证6月毛利率修复。每项均有责任人、截止日、状态、验收口径与证据引用。

六、审计与留痕
四渠道净销售、毛利、订单加总一致；证据12条=支持7+反驳4+限制1；假设4项；来源12条；行动8项。毛利桥、证据方向、行动状态与主情景加回影响勾稽差均为0。所有公式含OOXML缓存值，回读data_only、递归实算与独立复算零误差。"""

rubrics = [
    ["月度事实与毛利率下滑复算正确", f"4月净销售{money(APR_SALES)}、毛利{money(APR_GP)}、毛利率{pct(APR_MARGIN)}；5月净销售{money(MAY_SALES)}、毛利{money(MAY_GP)}、毛利率{pct(MAY_MARGIN)}；毛利率变化{MARGIN_DELTA*100:+.6f}pct", "事实层必须先于解释，且净销售与毛利必须同口径", "附件01渠道月度事实；交付物毛利桥与事实", f"金额容差±0.01元；毛利率容差0.000001；毛利差{money(GP_DELTA)}元", "可调整展示顺序，但4月/5月事实不可缺", "用毛销售替代净销售、毛利率环比方向写反——事实层失败"],
    ["四渠道合计与毛利桥闭合", f"四渠道毛利率效应{money(WITHIN)}+结构效应{money(MIX)}+交互效应{money(INTERACTION)}={money(GP_DELTA)}元；勾稽差0.00元", "渠道明细、效应桥与实际变化必须三方闭合", "附件01毛利变动桥；交付物毛利桥与事实", "渠道4；订单{APR_ORDERS:,}/{MAY_ORDERS:,}；桥接差0.00元", "允许转置或增加效应维度，但原桥不得缺", "只给总盘不核渠道、效应合计不等于实际毛利变化——闭合失败"],
    ["根因量化影响计算正确", f"H-01={money(H1_IMPACT)}元；H-02={money(H2_IMPACT)}元；H-03={money(H3_IMPACT)}元；H-04={money(H4_IMPACT)}元", "量化影响必须有明确基数、单位影响与公式口径", "附件02影响量化；交付物根因与反驳证据", f"主情景加回{money(PRIMARY_IMPACT)}元；各项金额容差±0.01元", "可用分步表展示，但基数与单位影响不得缺", "漏扣返利、用全部Amazon订单、套装占比差方向写反——量化错误"],
    ["支持证据与来源追溯完整", f"证据12条=支持7+反驳4+限制1；每条保留证据ID、假设ID、方向、来源ID与独立验证标记", "支持证据必须能回溯到来源，不能只给结论", "附件02支持证据；附件05来源索引；交付物根因与反驳证据", "证据12、支持7、来源12；缺字段0", "允许合并证据，但ID与来源链路不可断", "只摘支持证据、无来源ID、把平台归因当独立验证——追溯失败"],
    ["反驳与限制证据被保留并影响结论", f"TikTok非促销毛利率仍变化{H1_COUNTER_PP*100:+.6f}pct；Amazon新运价仅覆盖{AMAZON_AFFECTED_SHARE*100:.6f}%且返利抵扣{H2_REBATE_RATE*100:.6f}%；核心品类稳定39.100000%", "反驳证据决定结论强度，不得从档案删除", "附件03反驳与限制证据；交付物根因与反驳证据", "反驳4、限制1；三项关键反例全部出现", "可补充反例，但原反驳与限制不可缺", "把H-01写成唯一根因、忽略40%旧运价、删除核心品类反例——结论越级"],
    ["防重叠标准化情景执行正确", f"主情景H-01+H-02+H-04={money(PRIMARY_IMPACT)}元，标准化毛利{money(PRIMARY_NORMALIZED_GP)}、毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}；H-03只作佐证", "H-01与H-03在套装订单上可能重叠，主情景不得四项全加", "附件03标准化情景；交付物标准化情景", f"主情景较4月{PRIMARY_NORMALIZED_DELTA*100:+.6f}pct；金额容差±0.01元", "可增加敏感性情景，但主情景防重叠规则不得改", "把四项影响直接相加、把标准化毛利率写成实际业绩——归因失真"],
    ["置信度评分与总体加权正确", f"H-01 78.000000%、H-02 65.000000%、H-03 66.000000%、H-04 88.000000%；总体{pct(OVERALL_CONFIDENCE)}，等级{OVERALL_LEVEL}", "五维权重25%/20%/15%/15%/25%，按量化影响加权总体置信度", "附件04评分规则；交付物置信度评分", "权重合计100%；比率容差0.000001；总体置信度与stats一致", "可用等价加权表达，但维度、权重与分值不可缺", "权重不等于100%、用简单平均替代影响加权、等级与阈值矛盾——评分失败"],
    ["结论状态与证据强度匹配", "H-01/H-02为暂定，H-03为佐证，H-04存在性已验证但复发风险待跟踪；总体结论不得写成单一根因", "结论状态必须与支持、反驳和重叠边界匹配", "附件04结论分级；交付物复盘结论总表", "四项状态全部正确；未闭合风险有跟踪动作", "可改述状态名称，但不得升级暂定/佐证结论", "把H-01/H-02写已验证、把H-03量化影响叠加、把一次性减值忽略——状态越级"],
    ["行动项责任截止与验收闭环", "行动8项=进行中4+待验证3+已完成1；A-01~A-08均有责任人、截止日、状态、验收口径与证据引用", "复盘结论必须转成可检查行动，而非建议口号", "附件05行动台账；交付物行动跟踪台账", "行动8；状态计数4/3/1；状态合计差0", "允许更新进度，但责任、截止、验收字段不可缺", "只写优化不给责任人、把待验证当已完成、漏验收口径——闭环失败"],
    ["七表可审计交付与公式缓存完整（加分项）", f"交付物含复盘结论总表/毛利桥与事实/根因与反驳证据/置信度评分/标准化情景/行动跟踪台账/审计索引七表；真实公式{sum(FILE_FORMULA_COUNTS.values())}个且OOXML缓存可回读", "七表共同形成事实—证据—结论—行动—审计链", f"deliverables/{DEL_NAME}；tmp/stats.json", f"七表齐全；缓存校验{cache_verify['checks']}通过；递归实算{formula_eval_verify['checks']}通过；独立复算{recalc_verify['checks']}通过；最大误差0", "Sheet命名可微调，但七类信息与关键公式链路不可缺", "只交文本或单表、公式无缓存、证据链断裂、勾稽差非0——交付结构失败"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="记录经营复盘结论", industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[],
    qualification="具备8年母婴电商经营管理、FP&A与月度经营复盘经验，主导过棉朵BloomBaby渠道毛利桥、促销与商品结构归因、库存减值复盘和跨部门行动闭环；熟悉事实—证据—反驳—置信度—行动台账的证据链，能够独立复算四渠道毛利变化、识别重叠归因、按五维规则评定结论置信度，并输出含真实公式、OOXML缓存与数据血缘的月度复盘纪要。",
    prompt=prompt,
    attach_list="附件01_月度经营事实底表.xlsx；附件02_根因证据台账.xlsx；附件03_反驳证据与标准化情景.xlsx；附件04_置信度评分规则.xlsx；附件05_跟踪台账与审计索引.xlsx（5份）",
    long_attach1="本题必须提供5份附件：附件01固定4月/5月四渠道净销售、毛利、订单与毛利变动桥，是事实层唯一底表；附件02固定四项根因假设、支持证据与量化公式；附件03固定反驳/限制证据、标准化情景及H-01与H-03防重叠边界；附件04固定五维置信度权重、阈值与结论分级；附件05固定8项行动、12条数据来源与计数勾稽。缺少任一附件，事实、归因、置信度或行动闭环均不能唯一复算。",
    steps=steps, golden=golden,
    deliverable=f"{DEL_NAME}（deliverables/，7个工作表：复盘结论总表/毛利桥与事实/根因与反驳证据/置信度评分/标准化情景/行动跟踪台账/审计索引）",
    long_attach2=f"《{DEL_NAME}》是月度经营例会的直接归档底稿：Sheet1给出事实、结论与置信度；Sheet2复算四渠道毛利桥；Sheet3保留12条支持/反驳/限制证据；Sheet4按五维规则评分；Sheet5执行防重叠标准化情景；Sheet6落实8项行动的责任人、截止日、状态与验收口径；Sheet7提供来源、计数、勾稽与公式审计。缺任一Sheet都会导致结论不可追溯或行动不可执行。",
    rubrics=rubrics, online=False, difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

TASK_TEXT = f"""---
title: 记录经营复盘结论（月度经营例会） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 记录经营复盘结论 · 月度经营例会 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 经营目标与绩效复盘工作流 |
| 三级Skill | 记录经营复盘结论 |
| 对应岗位 | 待领取后回填（spec-pending） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10组×7字段（第10组加分项） |

## 场景

{ENTITY}{PERIOD}月度经营例会复盘，CNY口径，例会日期{MEETING_DATE}。5月净销售{money(MAY_SALES)}元、毛利{money(MAY_GP)}元、毛利率{pct(MAY_MARGIN)}；4月毛利率{pct(APR_MARGIN)}，环比下降{abs(MARGIN_DELTA)*100:.6f}个百分点。题目要求记录事实、根因支持证据、反驳/限制证据、结论置信度与跟踪台账，并强调来源ID、证据ID、假设ID、行动ID双向可追溯。

本题是**月度经营例会纪要**，不是黑五大促项目制复盘；核心判例为毛利率下滑、证据反驳、置信度分级与防重叠归因，不采用目标—实际—归因—行动项四层项目档案结构。

## P2 契约

- `meta_hit=false`。
- `skill_desc`、`roles`、`ability_options` 均为空字符串。
- `ability` 为占位串「待领题后按平台技能能力选项勾选（spec-pending）」。
- `ability_pick=[]`。
- QA 预期恰 0 FAIL / 2 WARN；两条 WARN 分别来自空 meta 与无能力预设，不伪造 meta 消除。

## 关键数字（tmp/stats.json 实算）

- 4月：净销售{money(APR_SALES)}元、毛利{money(APR_GP)}元、毛利率{pct(APR_MARGIN)}、订单{APR_ORDERS:,}单。
- 5月：净销售{money(MAY_SALES)}元、毛利{money(MAY_GP)}元、毛利率{pct(MAY_MARGIN)}、订单{MAY_ORDERS:,}单；毛利率变化{MARGIN_DELTA*100:+.6f}个百分点。
- 毛利桥：毛利率效应{money(WITHIN)}元+结构效应{money(MIX)}元+交互效应{money(INTERACTION)}元={money(GP_DELTA)}元，勾稽差0.00元。
- 根因量化：H-01 {money(H1_IMPACT)}元；H-02 {money(H2_IMPACT)}元；H-03 {money(H3_IMPACT)}元；H-04 {money(H4_IMPACT)}元。H-01与H-03可能重叠。
- 主情景：H-01+H-02+H-04={money(PRIMARY_IMPACT)}元，标准化毛利率{pct(PRIMARY_NORMALIZED_MARGIN)}，较4月{PRIMARY_NORMALIZED_DELTA*100:+.6f}个百分点。
- 置信度：H-01 {pct(HYPOTHESES[0]['confidence'])}、H-02 {pct(HYPOTHESES[1]['confidence'])}、H-03 {pct(HYPOTHESES[2]['confidence'])}、H-04 {pct(HYPOTHESES[3]['confidence'])}；总体{pct(OVERALL_CONFIDENCE)}（{OVERALL_LEVEL}）。
- 证据12条=支持7+反驳4+限制1；假设4项；来源12条；行动8项=进行中4+待验证3+已完成1。
- 公式：6份xlsx共{sum(FILE_FORMULA_COUNTS.values())}个公式单元格；OOXML缓存校验{cache_verify['checks']}通过；递归实算{formula_eval_verify['checks']}通过；独立回读复算{recalc_verify['checks']}通过，最大绝对误差0。

## 与 T3 及参考包区隔

- 姊妹题 T3 `7709037425340157732`：黑五大促项目制复盘，期间2026-11-20至2026-11-30，核心为目标—实际—归因—行动项四层结论、渠道胜负手与未闭合假设。本题为2026年5月月度经营例会，核心为毛利率下滑下的事实、根因证据、反驳证据、结论置信度与跟踪台账；期间、对象、渠道数据、判例类型和全部数值均不同。
- 成熟参考包 `answers/7709037511326584630/`：资本项目回报评估。本题仅借鉴「原始输入→实算→规则→结论→审计」的答案包结构与OOXML缓存方法，未复制其资本项目场景、模型参数或数值。
- 未创建或模仿任何输入尝试目录。

## 产物清单

- `attachments/`（5）：附件01_月度经营事实底表.xlsx、附件02_根因证据台账.xlsx、附件03_反驳证据与标准化情景.xlsx、附件04_置信度评分规则.xlsx、附件05_跟踪台账与审计索引.xlsx
- `deliverables/`（1）：{DEL_NAME}（7表，真实公式+OOXML缓存）
- `tmp/`（恰7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(TASK_TEXT)

DOC_TEXT = f"""---
title: 记录经营复盘结论 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 记录经营复盘结论

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 经营目标与绩效复盘工作流 |
| 三级Skill | 记录经营复盘结论 |
| 对应岗位 | 待领取后按平台 meta 回填 |
| 场景 | {ENTITY}{PERIOD}月度经营例会；毛利率下滑；事实—根因—反驳—置信度—行动台账 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 完成验证） |

## 作答配置

- P2 契约：`meta_hit=false`；`skill_desc`、`roles`、`ability_options` 留空；`ability` 为占位串；`ability_pick=[]`。
- QA 预期：恰 0 FAIL / 2 WARN。两条 WARN 分别来自 spec-pending 空 meta 与 `meta_hit=false` 无能力预置，不通过伪造 meta 消除。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 组×7字段，第 10 组为加分项；全部数值由 `tmp/gen_data.py` 实算并写入 `tmp/stats.json`。

## 关键数字（tmp/stats.json 自洽）

- 4月净销售 {money(APR_SALES)} 元、毛利 {money(APR_GP)} 元、毛利率 {pct(APR_MARGIN)}；5月净销售 {money(MAY_SALES)} 元、毛利 {money(MAY_GP)} 元、毛利率 {pct(MAY_MARGIN)}；毛利率变化 {MARGIN_DELTA*100:+.6f} 个百分点。
- 毛利桥：毛利率效应 {money(WITHIN)} 元 + 销售结构效应 {money(MIX)} 元 + 交互效应 {money(INTERACTION)} 元 = {money(GP_DELTA)} 元；勾稽差 0.00 元。
- 根因量化：H-01 促销毛利差 {money(H1_IMPACT)} 元；H-02 Amazon 净增履约成本 {money(H2_IMPACT)} 元；H-03 低毛利套装结构差 {money(H3_IMPACT)} 元；H-04 库存减值 {money(H4_IMPACT)} 元。
- 防重叠主情景：H-01+H-02+H-04={money(PRIMARY_IMPACT)} 元；标准化毛利 {money(PRIMARY_NORMALIZED_GP)} 元、毛利率 {pct(PRIMARY_NORMALIZED_MARGIN)}，较4月 {PRIMARY_NORMALIZED_DELTA*100:+.6f} 个百分点。H-03 与 H-01 可能重叠，只作佐证。
- 置信度：H-01 {pct(HYPOTHESES[0]['confidence'])}、H-02 {pct(HYPOTHESES[1]['confidence'])}、H-03 {pct(HYPOTHESES[2]['confidence'])}、H-04 {pct(HYPOTHESES[3]['confidence'])}；总体 {pct(OVERALL_CONFIDENCE)}，等级 {OVERALL_LEVEL}。
- 计数闭合：渠道4、假设4、证据12=支持7+反驳4+限制1、来源12、行动8=进行中4+待验证3+已完成1。
- 公式与缓存：6份xlsx共 {sum(FILE_FORMULA_COUNTS.values())} 个公式单元格；缓存校验 {cache_verify['checks']}/{cache_verify['checks']} 通过；递归实算 {formula_eval_verify['checks']}/{formula_eval_verify['checks']} 通过；独立复算 {recalc_verify['checks']}/{recalc_verify['checks']} 通过；最大绝对误差 0。

## 与 T3 及参考题差异（防换皮）

- 姊妹题 T3 `7709037425340157732`：黑五大促项目制复盘，期间2026-11-20至2026-11-30，核心为目标—实际—归因—行动项四层结论、渠道胜负手与未闭合假设。本题为2026年5月月度经营例会，核心为毛利率下滑下的事实、根因支持证据、反驳/限制证据、结论置信度与跟踪台账；不采用大促项目目标或渠道胜负手判例。
- 成熟参考包 `7709037511326584630`：资本项目回报评估。本题仅借鉴答案包结构、七表组织与 OOXML 缓存方法；未复制其资本开支、收益源、币种或任何场景数值。
- 期间、对象、渠道数据、币种口径、判例类型与全部数值均为本题自建。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_月度经营事实底表.xlsx；附件02_根因证据台账.xlsx；附件03_反驳证据与标准化情景.xlsx；附件04_置信度评分规则.xlsx；附件05_跟踪台账与审计索引.xlsx |
| `deliverables/` | {DEL_NAME}（7表：复盘结论总表/毛利桥与事实/根因与反驳证据/置信度评分/标准化情景/行动跟踪台账/审计索引） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js（恰7文件） |
| 顶层 | TASK.md；answer.json（94行=70 rubric+24其他） |

## 豆包实验记录

- 状态：未实测（答案包已生成，待领取后按提交流程实测回填）。
"""
with open(DOCS_TASK, "w", encoding="utf-8") as f:
    f.write(DOC_TEXT)

# 禁用词与垃圾扫描：字面量以字符码构造，避免扫描器自我命中。
BAD_WORDS = [
    "".join(map(chr, [0x673a, 0x82b1])),
    "".join(map(chr, [0x44, 0x6f, 0x6f, 0x79, 0x61])),
    "".join(map(chr, [0x4e50, 0x8d2d, 0x4f18, 0x54c1])),
]
JUNK = ["attempt" + "_input", "_" * 2 + "py" + "cache", ".DS_" + "Store"]


def scan_text_tree():
    hits = []
    scanned = 0
    paths = []
    for base, _, files in os.walk(PKG):
        paths.extend(os.path.join(base, fn) for fn in files)
    paths.append(DOCS_TASK)
    for p in paths:
        if not os.path.isfile(p):
            continue
        scanned += 1
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                payload = b"\n".join(z.read(n) for n in z.namelist() if n.endswith(".xml")).decode("utf-8", "ignore")
        else:
            try:
                payload = open(p, encoding="utf-8").read()
            except Exception:
                continue
        for w in BAD_WORDS:
            if w in payload:
                hits.append((os.path.relpath(p, ROOT), w))
        for j in JUNK:
            if j in payload:
                hits.append((os.path.relpath(p, ROOT), j))
    return hits, scanned


scan_hits, scanned_file_count = scan_text_tree()
assert not scan_hits, scan_hits
stats["brand_and_junk_scan"] = dict(hits=scan_hits, scanned_files=scanned_file_count, status="PASS")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("=== 实算摘要 ===")
print(f"4月销售={APR_SALES:,.2f} 毛利={APR_GP:,.2f} 毛利率={APR_MARGIN:.9%}")
print(f"5月销售={MAY_SALES:,.2f} 毛利={MAY_GP:,.2f} 毛利率={MAY_MARGIN:.9%} 变化={MARGIN_DELTA:.9%}")
print(f"毛利桥={WITHIN:,.2f}+{MIX:,.2f}+{INTERACTION:,.2f}={GP_DELTA:,.2f} 差={BRIDGE_DIFF:.2f}")
print(f"主情景加回={PRIMARY_IMPACT:,.2f} 标准化毛利率={PRIMARY_NORMALIZED_MARGIN:.9%} 总体置信度={OVERALL_CONFIDENCE:.9%}")
print(f"公式={stats['formulas']['total']} 缓存={cache_verify} 实算={formula_eval_verify} 独立复算={recalc_verify}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
