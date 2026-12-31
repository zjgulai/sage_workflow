#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037498102468388 经营目标与绩效复盘工作流 > 制定经营纠偏方案（P2）

场景：棉朵BloomBaby 双11后 Q4 冲刺纠偏。输入只放原始事实、规则、约束与证据；
GT 从证据构造措施，完成退货回冲、透支修正、互斥协同、组合测算、周度止损与退出。
所有派生数字由原始输入自下而上实算，GT 公式写入 OOXML 缓存并递归回读校验。
"""
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037498102468388"
ENTITY = "棉朵BloomBaby"
LEGAL = "棉朵（上海）母婴科技有限公司"
ASOF = "2025-11-15"
PERIOD = "2025年Q4"
SPRINT = "2025-11-16~2025-12-31"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

D = Decimal

def dec(x):
    return x if isinstance(x, Decimal) else Decimal(str(x))

def q(v, places):
    return dec(v).quantize(Decimal(places), rounding=ROUND_HALF_UP)

def q0(v):
    return int(dec(v).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

def q2(v):
    return dec(v).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

def q6(v):
    return dec(v).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)

def q9(v):
    return dec(v).quantize(Decimal("0.000000001"), rounding=ROUND_HALF_UP)

def money(v):
    return f"{q2(v):,.2f}"

def pct(v):
    return f"{q6(dec(v) * 100):f}%"

def pp(v):
    return f"{q6(dec(v) * 100):f}"

def fmt_label(fmt):
    return {CNY: "金额CNY", INT: "整数", PCT: "比率(6dp)", NUM6: "数值(6dp)"}.get(fmt, "文本")

# ---------- 原始输入：10月已关账事实 ----------
OCT = [
    dict(channel="Amazon US", net=D("4200000"), gp=D("1419600"), new=2600),
    dict(channel="TikTok Shop US", net=D("2850000"), gp=D("866400"), new=1900),
    dict(channel="DTC独立站", net=D("3150000"), gp=D("1077300"), new=1500),
]
OCT_NET = sum(x["net"] for x in OCT)
OCT_GP = sum(x["gp"] for x in OCT)
OCT_NEW = sum(x["new"] for x in OCT)

# ---------- 原始输入：双11分渠道分品类事实 ----------
# gross/booked_return 为事实；final_return_rate、margin_rate、reverse_cost_rate 为退货与成本证据输入。
PROMO = [
    dict(channel="Amazon US", category="纸尿裤", gross=D("2300000"), booked=D("92000"), rr=D("0.060"), margin=D("0.340"), reverse=D("0.050"), new=780),
    dict(channel="Amazon US", category="辅食零食", gross=D("1250000"), booked=D("35000"), rr=D("0.040"), margin=D("0.360"), reverse=D("0.030"), new=620),
    dict(channel="Amazon US", category="喂养电器", gross=D("820000"), booked=D("42000"), rr=D("0.095"), margin=D("0.270"), reverse=D("0.090"), new=400),
    dict(channel="TikTok Shop US", category="纸尿裤", gross=D("1700000"), booked=D("85000"), rr=D("0.080"), margin=D("0.300"), reverse=D("0.060"), new=760),
    dict(channel="TikTok Shop US", category="辅食零食", gross=D("980000"), booked=D("33000"), rr=D("0.055"), margin=D("0.325"), reverse=D("0.040"), new=620),
    dict(channel="TikTok Shop US", category="喂养电器", gross=D("620000"), booked=D("41000"), rr=D("0.125"), margin=D("0.240"), reverse=D("0.110"), new=370),
    dict(channel="DTC独立站", category="纸尿裤", gross=D("1450000"), booked=D("45000"), rr=D("0.050"), margin=D("0.350"), reverse=D("0.040"), new=410),
    dict(channel="DTC独立站", category="辅食零食", gross=D("890000"), booked=D("22000"), rr=D("0.035"), margin=D("0.370"), reverse=D("0.025"), new=330),
    dict(channel="DTC独立站", category="喂养电器", gross=D("540000"), booked=D("27000"), rr=D("0.080"), margin=D("0.300"), reverse=D("0.070"), new=210),
]
for r in PROMO:
    r["final_return"] = r["gross"] * r["rr"]
    r["adj_net"] = r["gross"] - r["final_return"]
    r["adj_gp"] = r["adj_net"] * r["margin"] - r["final_return"] * r["reverse"]

PROMO_GROSS = sum(r["gross"] for r in PROMO)
PROMO_BOOKED = sum(r["booked"] for r in PROMO)
PROMO_FINAL_RET = sum(r["final_return"] for r in PROMO)
PROMO_RESERVE_DELTA = PROMO_FINAL_RET - PROMO_BOOKED
PROMO_ADJ_NET = sum(r["adj_net"] for r in PROMO)
PROMO_ADJ_GP = sum(r["adj_gp"] for r in PROMO)
PROMO_NEW = sum(r["new"] for r in PROMO)
CUM_NET = OCT_NET + PROMO_ADJ_NET
CUM_GP = OCT_GP + PROMO_ADJ_GP
CUM_MARGIN = CUM_GP / CUM_NET
CUM_NEW = OCT_NEW + PROMO_NEW

# ---------- 目标、阶段计划与基线 ----------
Q4_SALES_TARGET = D("36000000")
Q4_NEW_TARGET = 20000
MARGIN_TARGET = D("0.34")
PLAN_ASOF_SALES = D("23400000")
PLAN_ASOF_NEW = 13000
STAGE_SALES_GAP = PLAN_ASOF_SALES - CUM_NET
STAGE_NEW_GAP = PLAN_ASOF_NEW - CUM_NEW
STAGE_MARGIN_GAP = MARGIN_TARGET - CUM_MARGIN
REM_TARGET_SALES = Q4_SALES_TARGET - CUM_NET
REM_TARGET_NEW = Q4_NEW_TARGET - CUM_NEW

SPRINT_DAYS = 46
BASE_WEEKS = [
    ["SW1", "2025-11-16~11-22", 7, D("1950000"), 1050],
    ["SW2", "2025-11-23~11-29", 7, D("2350000"), 1300],
    ["SW3", "2025-11-30~12-06", 7, D("1750000"), 980],
    ["SW4", "2025-12-07~12-13", 7, D("1650000"), 900],
    ["SW5", "2025-12-14~12-20", 7, D("1550000"), 860],
    ["SW6", "2025-12-21~12-27", 7, D("1750000"), 950],
    ["SW7", "2025-12-28~12-31", 4, D("1600000"), 960],
]
BASE_SALES_ORIG = sum(x[3] for x in BASE_WEEKS)
BASE_NEW_ORIG = sum(x[4] for x in BASE_WEEKS)
BASE_MARGIN_RATE = D("0.337")
CHANNEL_WEIGHTS = {"Amazon US": D("0.45"), "TikTok Shop US": D("0.30"), "DTC独立站": D("0.25")}
RETENTION_VALID = {
    "Amazon US": [D("0.88"), D("0.89"), D("0.89"), D("0.91")],
    "TikTok Shop US": [D("0.82"), D("0.82"), D("0.81"), D("0.83")],
    "DTC独立站": [D("0.87"), D("0.86"), D("0.88"), D("0.87")],
}
def median_decimal(values):
    xs = sorted(values)
    n = len(xs)
    if n % 2:
        return xs[n // 2]
    return (xs[n // 2 - 1] + xs[n // 2]) / 2
CHANNEL_COEF = {k: median_decimal(v) for k, v in RETENTION_VALID.items()}
COEF_UNROUNDED = sum(CHANNEL_COEF[k] * CHANNEL_WEIGHTS[k] for k in CHANNEL_WEIGHTS)
PULL_COEF = dec(q(COEF_UNROUNDED, "0.01"))
BASE_SALES_ADJ = BASE_SALES_ORIG * PULL_COEF
BASE_NEW_ADJ = q0(BASE_NEW_ORIG * PULL_COEF)
PRE_GAP_SALES = REM_TARGET_SALES - BASE_SALES_ADJ
PRE_GAP_NEW = REM_TARGET_NEW - BASE_NEW_ADJ
BASE_GP = BASE_SALES_ADJ * BASE_MARGIN_RATE
BASE_FINAL_SALES = CUM_NET + BASE_SALES_ADJ
BASE_FINAL_GP = CUM_GP + BASE_GP
BASE_FINAL_MARGIN = BASE_FINAL_GP / BASE_FINAL_SALES
BASE_MARGIN_AMOUNT_GAP = BASE_FINAL_SALES * MARGIN_TARGET - BASE_FINAL_GP

# ---------- 增长机会原始证据聚合并形成GT措施 ----------
# 搜索簇周成本来自3条原始证据行；宽量周成本来自2条原始证据行。
SEARCH_WEEKLY_COST = D("3200") * D("3.45") + D("2600") * D("3.75") + D("1700") * D("3.65")
BROAD_WEEKLY_COST = D("9200") * D("2.95") + D("6600") * D("3.19")
ACTIONS = [
    dict(id="A-01", name="高意向搜索与再营销扩量", evidence="E-SEARCH-1/2/3", lag=2,
         traffic=D("7500"), conv=D("0.061"), aov=D("430"), new_share=D("0.312"), margin=D("0.31"),
         weekly_cost=SEARCH_WEEKLY_COST, fixed_cost=D("0"), impact=5, feasibility=5,
         owner="海外运营经理", note="品牌外高意向词与再营销搜索簇"),
    dict(id="A-02", name="TikTok低毛利套装止损换品", evidence="E-CONTENT-TT", lag=1,
         traffic=D("36000"), conv=D("0.0035"), aov=D("360"), new_share=D("0.55"), margin=D("0.38"),
         weekly_cost=D("7000"), fixed_cost=D("0"), impact=4, feasibility=5,
         owner="内容电商经理", note="低毛利纸尿裤套装向高毛利组合替换"),
    dict(id="A-03", name="DTC首单欢迎流与会员组合购", evidence="E-CRM-DTC", lag=4,
         traffic=D("24000"), conv=D("0.0085"), aov=D("410"), new_share=D("0.52"), margin=D("0.365"),
         weekly_cost=D("8000"), fixed_cost=D("0"), impact=4, feasibility=4,
         owner="独立站负责人", note="已授权高意向会话的首单与组合购测试"),
    dict(id="A-04", name="黑五返场宽量投流加码", evidence="E-BROAD-1/2", lag=3,
         traffic=D("15800"), conv=D("0.044"), aov=D("410"), new_share=D("0.58"), margin=D("0.24"),
         weekly_cost=BROAD_WEEKLY_COST, fixed_cost=D("0"), impact=3, feasibility=2,
         owner="内容电商经理", note="宽量人群包与返场流量"),
    dict(id="A-05", name="全渠道无门槛大额券", evidence="E-COUPON-ALL", lag=1,
         traffic=D("12500"), conv=D("0.052"), aov=D("365"), new_share=D("0.67"), margin=D("0.12"),
         weekly_cost=D("14000"), fixed_cost=D("0"), impact=1, feasibility=2,
         owner="营销总监", note="券后贡献毛利率低且跨渠道重叠"),
    dict(id="A-06", name="包装与入仓作业降本", evidence="E-PACK/E-FREIGHT", lag=10,
         traffic=D("0"), conv=D("0"), aov=D("0"), new_share=D("0"), margin=D("0"),
         weekly_cost=D("0"), fixed_cost=D("38000"), impact=4, feasibility=3,
         owner="供应链经理", note="包装减重与入仓集拼，不产生增量销售"),
]
for a in ACTIONS:
    a["weeks"] = (D(SPRINT_DAYS) - D(a["lag"])) / D(7)
    a["orders"] = a["traffic"] * a["conv"] * a["weeks"]
    a["sales"] = a["orders"] * a["aov"]
    a["new_raw"] = a["orders"] * a["new_share"]
    a["new"] = q0(a["new_raw"])
    if a["id"] == "A-02":
        a["margin_benefit"] = D("128000") * a["weeks"] * (D("0.38") - D("0.24")) * D("0.72")
    elif a["id"] == "A-06":
        a["margin_benefit"] = D("27800") * D("1.35") * D("0.78") + D("420") * D("280")
    else:
        a["margin_benefit"] = D("0")
    a["incremental_contrib"] = a["sales"] * a["margin"]
    a["contribution"] = a["incremental_contrib"] + a["margin_benefit"]
    a["cost"] = a["weekly_cost"] * a["weeks"] + a["fixed_cost"]
    a["net"] = a["contribution"] - a["cost"]
    a["score"] = a["impact"] * a["feasibility"]
for a in ACTIONS:
    a["rank"] = 1 + sum(1 for b in ACTIONS if b["score"] > a["score"])
A = {a["id"]: a for a in ACTIONS}

# 交互：A-01×A-02协同+3%；A-01×A-03按A-03销售/新客6%去重。
A1_ADJ_SALES = A["A-01"]["sales"] * D("1.03")
A1_ADJ_NEW = q0(A["A-01"]["new_raw"] * D("1.03"))
A1_ADJ_CONTRIB = A1_ADJ_SALES * A["A-01"]["margin"]
A2_ADJ_SALES = A["A-02"]["sales"]
A2_ADJ_NEW = A["A-02"]["new"]
A2_ADJ_CONTRIB = A["A-02"]["contribution"]
A3_ADJ_SALES = A["A-03"]["sales"] * D("0.94")
A3_ADJ_NEW = q0(A["A-03"]["new_raw"] * D("0.94"))
A3_ADJ_CONTRIB = A3_ADJ_SALES * A["A-03"]["margin"]
A6_ADJ_CONTRIB = A["A-06"]["contribution"]
APPROVED_IDS = ["A-01", "A-02", "A-03", "A-06"]
REJECTED_IDS = ["A-04", "A-05"]
PORT_SALES = A1_ADJ_SALES + A2_ADJ_SALES + A3_ADJ_SALES
PORT_NEW = A1_ADJ_NEW + A2_ADJ_NEW + A3_ADJ_NEW
PORT_CONTRIB = A1_ADJ_CONTRIB + A2_ADJ_CONTRIB + A3_ADJ_CONTRIB + A6_ADJ_CONTRIB
PORT_COST = sum(A[x]["cost"] for x in APPROVED_IDS)
PORT_NET = PORT_CONTRIB - PORT_COST
PORT_CAP = D("450000")
PORT_HEADROOM = PORT_CAP - PORT_COST
PORT_ROI = PORT_NET / PORT_COST
FINAL_SALES = BASE_FINAL_SALES + PORT_SALES
FINAL_GP = BASE_FINAL_GP + PORT_CONTRIB
FINAL_MARGIN = FINAL_GP / FINAL_SALES
FINAL_NEW = CUM_NEW + BASE_NEW_ADJ + PORT_NEW
SALES_GAP_AFTER = Q4_SALES_TARGET - FINAL_SALES
NEW_GAP_AFTER = Q4_NEW_TARGET - FINAL_NEW
MARGIN_GAP_AFTER = MARGIN_TARGET - FINAL_MARGIN
MARGIN_AMOUNT_GAP_AFTER = FINAL_SALES * MARGIN_TARGET - FINAL_GP
SALES_CLOSURE = PORT_SALES / PRE_GAP_SALES
NEW_CLOSURE = D(PORT_NEW) / D(PRE_GAP_NEW)
MARGIN_AMOUNT_CLOSURE = (BASE_MARGIN_AMOUNT_GAP - MARGIN_AMOUNT_GAP_AFTER) / BASE_MARGIN_AMOUNT_GAP
MARGIN_RATE_CLOSURE = (FINAL_MARGIN - BASE_FINAL_MARGIN) / (MARGIN_TARGET - BASE_FINAL_MARGIN)

# 宽量替代组合：A-04替代A-01；A-04与A-02冲突毛利率降3pct；A-03与A-04按10%去重。
ALT_SALES = A["A-04"]["sales"] + A["A-02"]["sales"] + A["A-03"]["sales"] * D("0.90")
ALT_NEW = A["A-04"]["new"] + A["A-02"]["new"] + q0(A["A-03"]["new_raw"] * D("0.90"))
ALT_CONTRIB = (A["A-04"]["sales"] * (A["A-04"]["margin"] - D("0.03")) +
               A["A-02"]["contribution"] +
               A["A-03"]["sales"] * D("0.90") * A["A-03"]["margin"] +
               A["A-06"]["contribution"])
ALT_COST = A["A-04"]["cost"] + A["A-02"]["cost"] + A["A-03"]["cost"] + A["A-06"]["cost"]
ALT_NET = ALT_CONTRIB - ALT_COST
ALT_FINAL_SALES = BASE_FINAL_SALES + ALT_SALES
ALT_FINAL_GP = BASE_FINAL_GP + ALT_CONTRIB
ALT_FINAL_MARGIN = ALT_FINAL_GP / ALT_FINAL_SALES
ALT_FINAL_NEW = CUM_NEW + BASE_NEW_ADJ + ALT_NEW
ALT_MARGIN_AMOUNT_GAP = ALT_FINAL_SALES * MARGIN_TARGET - ALT_FINAL_GP
ALT_SALES_GAP = Q4_SALES_TARGET - ALT_FINAL_SALES

# ---------- 样式、公式缓存与回读复算 ----------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE, FORMULA_AUDIT = {}, []
FILE_AUDIT, FILE_COUNTS = {}, {}
SAVE_START = 0
CNY, INT = '#,##0.00', '#,##0'
PCT, NUM6 = '0.000000%', '#,##0.000000'


def F(formula, value):
    return (formula, value)


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple):
        formula, cached = val
        cell.value = formula
        FORMULA_CACHE[(ws.title, cell.coordinate)] = cached
        FORMULA_AUDIT.append(dict(sheet=ws.title, coord=cell.coordinate, formula=formula, expected=cached))
    else:
        if isinstance(val, Decimal):
            cell.value = float(val)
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
        for c, v in enumerate(row, 1):
            put(ws, start + i, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(rows)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(rows)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1


def save_with_cache(wb, path):
    global SAVE_START
    wb.save(path)
    items = FORMULA_AUDIT[SAVE_START:]
    FILE_AUDIT[os.path.basename(path)] = list(items)
    count = sum(c.data_type == "f" for ws in wb.worksheets for row in ws.iter_rows() for c in row)
    FILE_COUNTS[os.path.basename(path)] = count
    assert count == len(items), (path, count, len(items))
    if FORMULA_CACHE:
        NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ET.register_namespace("", NS)
        with zipfile.ZipFile(path) as zin:
            files = {n: zin.read(n) for n in zin.namelist()}
        rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
        rid = {r.attrib["Id"]: r.attrib["Target"].lstrip("/") for r in rels}
        rid = {k: (v if v.startswith("xl/") else "xl/" + v) for k, v in rid.items()}
        wbroot = ET.fromstring(files["xl/workbook.xml"])
        smap = {s.attrib["name"]: rid[s.attrib[f"{{{RNS}}}id"]] for s in wbroot.iter(f"{{{NS}}}sheet")}
        by_xml = defaultdict(dict)
        for (sn, coord), val in FORMULA_CACHE.items():
            by_xml[smap[sn]][coord] = val
        for xml_path, cmap in by_xml.items():
            root = ET.fromstring(files[xml_path])
            for cell in root.iter(f"{{{NS}}}c"):
                if cell.attrib.get("r") in cmap:
                    val = cmap[cell.attrib["r"]]
                    if isinstance(val, str):
                        cell.attrib["t"] = "str"
                        text = val
                    else:
                        cell.attrib.pop("t", None)
                        # 缓存统一舍入到小数9位：高于6dp展示/审计精度，同时避免二进制浮点末位噪声。
                        num = dec(val).quantize(Decimal("0.000000001"), rounding=ROUND_HALF_UP)
                        text = format(num, "f")
                    v = cell.find(f"{{{NS}}}v")
                    if v is None:
                        v = ET.SubElement(cell, f"{{{NS}}}v")
                    v.text = text
            files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
            for n, content in files.items():
                zout.writestr(n, content)
    FORMULA_CACHE.clear()
    SAVE_START = len(FORMULA_AUDIT)


def round_half_up(x, ndigits=0):
    quantum = Decimal("1").scaleb(-int(ndigits))
    out = Decimal(str(x)).quantize(quantum, rounding=ROUND_HALF_UP)
    return int(out) if int(ndigits) == 0 else float(out)


def median_excel(*args):
    vals = []
    for x in args:
        if isinstance(x, (list, tuple)):
            vals.extend(x)
        else:
            vals.append(x)
    vals = sorted(float(x) for x in vals)
    n = len(vals)
    mid = n // 2
    return vals[mid] if n % 2 else (vals[mid - 1] + vals[mid]) / 2


def patch_formula_caches(path, calculated):
    """把公式缓存同步为递归重算的浮点结果（仅修缓存，不改公式/内容）。"""
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path) as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid = {r.attrib["Id"]: r.attrib["Target"].lstrip("/") for r in rels}
    rid = {k: (v if v.startswith("xl/") else "xl/" + v) for k, v in rid.items()}
    wbroot = ET.fromstring(files["xl/workbook.xml"])
    smap = {s.attrib["name"]: rid[s.attrib[f"{{{RNS}}}id"]] for s in wbroot.iter(f"{{{NS}}}sheet")}
    by_xml = defaultdict(dict)
    for (sn, coord), val in calculated.items():
        by_xml[smap[sn]][coord] = val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for cell in root.iter(f"{{{NS}}}c"):
            coord = cell.attrib.get("r")
            if coord not in cmap:
                continue
            val = cmap[coord]
            v = cell.find(f"{{{NS}}}v")
            if v is None:
                v = ET.SubElement(cell, f"{{{NS}}}v")
            if isinstance(val, str):
                cell.attrib["t"] = "str"
                v.text = val
            else:
                cell.attrib.pop("t", None)
                num = Decimal(str(round(val, 9))).quantize(Decimal("0.000000001"), rounding=ROUND_HALF_UP)
                v.text = format(num, "f")
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)


def excel_eval(path, repair=False):
    """独立读取公式，递归重算并逐格比对OOXML缓存；repair=True时仅用重算结果修复缓存。"""
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    memo = {}
    active = set()

    def cell_value(sheet, coord):
        coord = coord.replace("$", "")
        key = (sheet, coord)
        if key in memo:
            return memo[key]
        if key in active:
            raise AssertionError("循环引用 " + str(key))
        active.add(key)
        raw = wf[sheet][coord].value
        if isinstance(raw, str) and raw.startswith("="):
            out = formula_value(raw[1:], sheet)
        else:
            out = raw
        active.remove(key)
        memo[key] = out
        return out

    def range_values(rng, sheet):
        if "!" in rng:
            sheet, rng = rng.split("!", 1)
        sheet = sheet.strip("'")
        c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
        return [cell_value(sheet, f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def formula_value(expr, sheet):
        expr = expr.replace("$", "")
        tokens = []

        def hide_range(text):
            tokens.append(text)
            return f"§{len(tokens)-1}§"

        expr = re.sub(r"'([^']+)'!([A-Z]+\d+:[A-Z]+\d+)",
                      lambda m: hide_range(f"RNG({m.group(1)!r},{m.group(2)!r})"), expr)
        expr = re.sub(r'(?<![A-Z0-9_!])([A-Z]+\d+:[A-Z]+\d+)',
                      lambda m: hide_range(f"RNG({sheet!r},{m.group(1)!r})"), expr)
        expr = re.sub(r"(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!([A-Z]+\d+)",
                      lambda m: hide_range(f"CELL({(m.group(1) or m.group(2))!r},{m.group(3)!r})"), expr)
        expr = re.sub(r'(?<![A-Z0-9_!])([A-Z]+\d+)', lambda m: hide_range(f"CELL({sheet!r},{m.group(1)!r})"), expr)
        expr = re.sub(r'§(\d+)§', lambda m: tokens[int(m.group(1))], expr)
        expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
        expr = expr.replace("<>", "!=")
        env = dict(CELL=cell_value, RNG=lambda sn, rng: range_values(rng, sn),
                   SUM=lambda x: sum(x), ROUND=round_half_up, ABS=abs, MIN=min, MAX=max,
                   AND=lambda *xs: all(xs), IF=lambda b, t, f: t if b else f,
                   MEDIAN=median_excel,
                   RANK=lambda x, xs, order=0: 1 + sum(order == 0 and y > x or order != 0 and y < x for y in xs),
                   COUNTIF=lambda xs, criterion: sum(x == criterion for x in xs),
                   COUNTA=lambda xs: sum(x is not None and x != "" for x in xs))
        try:
            return eval(expr, {"__builtins__": {}}, env)
        except Exception as exc:
            raise AssertionError((sheet, expr)) from exc

    count = 0
    max_err = 0.0
    mismatches = []
    calculated = {}
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    count += 1
                    got = cell_value(ws.title, cell.coordinate)
                    calculated[(ws.title, cell.coordinate)] = got
                    cached = wv[ws.title][cell.coordinate].value
                    if isinstance(got, (int, float)) and isinstance(cached, (int, float)):
                        err = abs(round(got, 9) - round(cached, 9))
                        max_err = max(max_err, err)
                        if err != 0:
                            mismatches.append((ws.title, cell.coordinate, got, cached))
                    elif got != cached:
                        mismatches.append((ws.title, cell.coordinate, got, cached))
    wf.close()
    wv.close()
    if mismatches and repair:
        patch_formula_caches(path, calculated)
        return excel_eval(path, repair=False)
    assert not mismatches, (path, mismatches[:3])
    assert count == FILE_COUNTS[os.path.basename(path)]
    return dict(formulas=count, cached_pass=count, recursive_pass=count, max_abs_error=max_err)


def simple_sheet(ws, headers, data, widths, sheet_title, note_lines=None):
    r = 1
    ws.cell(r, 1, sheet_title).font = Font(bold=True, size=12)
    r += 1
    if note_lines:
        for n in note_lines:
            ws.cell(r, 1, n).font = NOTE_FONT
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(hr, c)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, float(v) if isinstance(v, Decimal) else v)
        r += 1
    autowidth(ws, widths)
    for row in ws.iter_rows(min_row=hr):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# ---------- 附件01 双11经营事实与退货流水 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "10月已关账事实"
simple_sheet(ws, ["渠道", "10月净销售", "10月贡献毛利", "10月去重新客", "关账状态", "币种", "数据截止"],
             [[x["channel"], x["net"], x["gp"], x["new"], "已关账", "CNY", "2025-10-31"] for x in OCT],
             [20, 18, 18, 16, 12, 10, 14],
             f"{ENTITY} · 附件01 10月已关账经营事实",
             ["本表只提供已关账原始事实，不包含双11回冲结论。"])
ws2 = wb.create_sheet("双11销售退货明细")
simple_sheet(ws2, ["渠道", "类目", "毛销售", "已入账退货", "预计最终退货率", "退货前贡献毛利率", "逆向净成本率", "有效新客", "数据状态"],
             [[r["channel"], r["category"], r["gross"], r["booked"], float(r["rr"]), float(r["margin"]), float(r["reverse"]), r["new"], "退货未闭合"] for r in PROMO],
             [20, 14, 16, 16, 16, 18, 16, 12, 14],
             f"{ENTITY} · 附件01 双11档期原始销售退货证据（11-01~11-11）",
             ["预计最终退货率来自类目退货模型与历史滞后曲线；退货尚未闭合，最终退货金额需按附件04口径另行计算。"])
ws3 = wb.create_sheet("目标与阶段计划")
simple_sheet(ws3, ["项目", "数值", "单位/格式", "口径"],
             [["Q4净销售目标", Q4_SALES_TARGET, "CNY", "经营委员会批准"],
              ["Q4去重新客目标", Q4_NEW_TARGET, "人", "90日跨渠道去重"],
              ["Q4贡献毛利率目标", float(MARGIN_TARGET), "比率", "含商品、履约、平台、券折扣与降本收益，不含固定项目资源成本"],
              ["至2025-11-11计划累计净销售", PLAN_ASOF_SALES, "CNY", "大促加权阶段计划，不是自然日线性进度"],
              ["至2025-11-11计划累计新客", PLAN_ASOF_NEW, "人", "大促加权阶段计划"],
              ["决策日", ASOF, "日期", "全部窗口与周次以此为时间基准"],
              ["冲刺窗口", SPRINT, "日期", "SW1~SW7，共46天"],
              ["冲刺天数", SPRINT_DAYS, "天", "11-16至12-31含首尾日"]],
             [30, 22, 14, 70],
             f"{ENTITY} · 附件01 Q4目标与阶段计划",
             ["阶段计划因双11前置而非线性；本表不给出实际完成值或缺口结论。"])
save_with_cache(wb, os.path.join(ATT, "附件01_双11经营事实与退货流水.xlsx"))

# ---------- 附件02 需求基线与历史大促透支证据 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "剩余46天基线计划"
simple_sheet(ws, ["周次", "日期", "天数", "原基线净销售", "原基线新客", "来源"],
             [x + ["双11前排期系统v11"] for x in BASE_WEEKS],
             [10, 24, 8, 18, 16, 24],
             f"{ENTITY} · 附件02 冲刺窗口原基线计划",
             ["原基线是大促前排期，未考虑双11提前消耗需求；本表不给出修正系数。"])
ws2 = wb.create_sheet("渠道基线权重")
simple_sheet(ws2, ["渠道", "原剩余基线净销售", "销售权重", "原剩余基线新客"],
             [["Amazon US", D("5670000"), float(D("0.45")), 3150],
              ["TikTok Shop US", D("3780000"), float(D("0.30")), 2100],
              ["DTC独立站", D("3150000"), float(D("0.25")), 1750]],
             [20, 20, 14, 18],
             f"{ENTITY} · 附件02 渠道基线权重")
ws3 = wb.create_sheet("历史大促后留存")
ret_rows = [
    ["Amazon US", "2023黑五后46天", 0.88, "无", "否", "2023-11-16~12-31"],
    ["Amazon US", "2024会员日后46天", 0.89, "无", "否", "2024-07-18~09-01"],
    ["Amazon US", "2024黑五后46天", 0.89, "无", "否", "2024-11-16~12-31"],
    ["Amazon US", "2025国庆促后46天", 0.91, "无", "否", "2025-10-08~11-22"],
    ["Amazon US", "2024春季促后46天", 0.97, "竞对集中断货", "是", "2024-03-20~05-04"],
    ["TikTok Shop US", "2023黑五后46天", 0.82, "无", "否", "2023-11-16~12-31"],
    ["TikTok Shop US", "2024会员日后46天", 0.82, "无", "否", "2024-07-18~09-01"],
    ["TikTok Shop US", "2024黑五后46天", 0.81, "无", "否", "2024-11-16~12-31"],
    ["TikTok Shop US", "2025开学季促后46天", 0.83, "无", "否", "2025-08-20~10-04"],
    ["TikTok Shop US", "2025春季促后46天", 0.74, "平台推荐故障", "是", "2025-03-20~05-04"],
    ["DTC独立站", "2023黑五后46天", 0.87, "无", "否", "2023-11-16~12-31"],
    ["DTC独立站", "2024会员日后46天", 0.86, "无", "否", "2024-07-18~09-01"],
    ["DTC独立站", "2024黑五后46天", 0.88, "无", "否", "2024-11-16~12-31"],
    ["DTC独立站", "2025国庆促后46天", 0.87, "无", "否", "2025-10-08~11-22"],
    ["DTC独立站", "2024春季促后46天", 0.95, "线下快闪一次性引流", "是", "2024-03-20~05-04"],
]
simple_sheet(ws3, ["渠道", "事件", "后46天需求留存率", "外部扰动", "一次性扰动", "观察窗口"],
             ret_rows, [20, 24, 18, 24, 14, 24],
             f"{ENTITY} · 附件02 历史大促后需求留存观测",
             ["留存率为事件后46天实际需求与原排期需求之比；是否可类比须按附件04规则判断。"])
ws4 = wb.create_sheet("先行指标")
simple_sheet(ws4, ["指标", "当前值", "参照值", "窗口", "来源", "质量备注"],
             [["高意向搜索量指数", 111.2, 100.0, "2025-11-08~11-14", "搜索后台", "7日均值"],
              ["宽量流量CPC指数", 96.4, 100.0, "2025-11-08~11-14", "广告后台", "返场库存仍在"],
              ["DTC可触达授权用户", 238400, 230100, "2025-11-14", "CRM", "含退订校验"],
              ["纸尿裤现货覆盖周数", 5.8, 5.0, "2025-11-14", "WMS", "含在途"],
              ["辅食零食现货覆盖周数", 6.4, 5.0, "2025-11-14", "WMS", "含在途"]],
             [28, 14, 14, 22, 18, 30],
             f"{ENTITY} · 附件02 需求与供给先行指标")
save_with_cache(wb, os.path.join(ATT, "附件02_需求基线与历史大促透支证据.xlsx"))

# ---------- 附件03 增长机会原始证据 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "搜索与投流测试"
simple_sheet(ws, ["证据ID", "渠道/触点", "对象或词群", "周流量", "单位流量成本", "转化/提升率", "客单价", "新客占比", "贡献毛利率", "上线滞后天", "数据窗口"],
             [["E-SEARCH-1", "Amazon US", "品牌外纸尿裤高意向词", 3200, 3.45, 0.061, 430, 0.312, 0.31, 2, "2025-11-01~11-11"],
              ["E-SEARCH-2", "Amazon US", "辅食零食长尾词", 2600, 3.75, 0.061, 430, 0.312, 0.31, 2, "2025-11-01~11-11"],
              ["E-SEARCH-3", "DTC独立站", "再营销搜索协同", 1700, 3.65, 0.061, 430, 0.312, 0.31, 2, "2025-11-01~11-11"],
              ["E-BROAD-1", "TikTok Shop US", "宽量相似人群", 9200, 2.95, 0.044, 410, 0.58, 0.24, 3, "2025-11-01~11-11"],
              ["E-BROAD-2", "Meta/TikTok", "返场宽量重定向", 6600, 3.19, 0.044, 410, 0.58, 0.24, 3, "2025-11-01~11-11"]],
             [14, 18, 28, 12, 16, 14, 12, 12, 14, 14, 22],
             f"{ENTITY} · 附件03 搜索与投流原始测试证据",
             ["本表为分簇实验或账户原始记录；是否构成可执行动作，须结合库存、预算、交互与护栏判断。"])
ws2 = wb.create_sheet("内容CRM与券测试")
simple_sheet(ws2, ["证据ID", "类型", "周流量/会话", "转化或提升率", "客单价", "新客占比", "贡献毛利率", "上线滞后天", "周固定成本", "受影响基线销售/周", "当前贡献毛利率", "替换保留率", "数据窗口"],
             [["E-CONTENT-TT", "低毛利套装替换A/B测试", 36000, 0.0035, 360, 0.55, 0.38, 1, 7000, 128000, 0.24, 0.72, "2025-11-04~11-11"],
              ["E-CRM-DTC", "授权高意向会话首单/组合购测试", 24000, 0.0085, 410, 0.52, 0.365, 4, 8000, "", "", "", "2025-11-01~11-11"],
              ["E-COUPON-ALL", "无门槛券小流量测试", 12500, 0.052, 365, 0.67, 0.12, 1, 14000, "", "", "", "2025-11-07~11-11"]],
             [15, 34, 15, 14, 12, 12, 14, 14, 14, 20, 16, 14, 22],
             f"{ENTITY} · 附件03 内容、CRM与券原始测试证据",
             ["券测试贡献毛利率已包含券折扣；宽表为空表示该证据无对应参数。"])
ws3 = wb.create_sheet("供应链与容量证据")
simple_sheet(ws3, ["证据ID", "参数", "数值", "单位", "适用范围", "质量/时效备注"],
             [["E-PACK-ORDERS", "冲刺期预测履约订单", 27800, "单", "全渠道", "按原基线订单结构"],
              ["E-PACK-SAVE", "包装减重单位节省", 1.35, "元/单", "纸尿裤与辅食", "供应商报价v3"],
              ["E-PACK-COVER", "可覆盖订单比例", 0.78, "比率", "纸尿裤与辅食", "需质量验证"],
              ["E-FREIGHT-CARTONS", "可集拼箱数", 420, "箱", "美国入仓", "12月舱位报价"],
              ["E-FREIGHT-SAVE", "单箱入仓节省", 280, "元/箱", "美国入仓", "货代报价"],
              ["E-IMPL-COST", "验证与切换实施成本", 38000, "元", "供应链", "含测试与切换"],
              ["E-QUALITY-BASE", "当前破损率", 0.018, "比率", "包装相关", "近4周"],
              ["E-QUALITY-TOL", "破损率升幅容忍", 0.0015, "pct_point", "包装相关", "超过即回退"]],
             [18, 26, 14, 14, 20, 30],
             f"{ENTITY} · 附件03 供应链与容量原始证据")
ws4 = wb.create_sheet("容量与库存约束")
simple_sheet(ws4, ["类目", "可售库存件数", "覆盖周数", "约束", "数据日期"],
             [["纸尿裤", 186000, 5.8, "黑五返场不超过周销1.35倍", "2025-11-14"],
              ["辅食零食", 142000, 6.4, "可支持组合购", "2025-11-14"],
              ["喂养电器", 23800, 4.7, "退货检修占用库存", "2025-11-14"]],
             [16, 16, 12, 44, 14],
             f"{ENTITY} · 附件03 库存与履约容量约束")
save_with_cache(wb, os.path.join(ATT, "附件03_增长机会原始证据.xlsx"))

# ---------- 附件04 经营约束资源与护栏规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径与评分规则"
simple_sheet(ws, ["规则ID", "类别", "规则内容"],
             [["R-01", "时间基准", "决策日2025-11-15；冲刺窗口2025-11-16~12-31共46天；SW1~SW7按附件02周表，最后一周4天。"],
              ["R-02", "净销售", "调整后净销售口径：毛销售 减 预计最终退货金额；预计最终退货金额按行级毛销售乘以预计最终退货率。"],
              ["R-03", "贡献毛利", "调整后贡献毛利口径：调整后净销售乘以退货前贡献毛利率，再减预计最终退货金额乘以逆向净成本率；固定项目资源成本不进入毛利率目标，但进入净纠偏价值。"],
              ["R-04", "统计分母", "Q4目标、阶段计划、剩余目标和措施前缺口分别列示；否决或缓行措施不进入批准组合，也不计入销售/新客/贡献。"],
              ["R-05", "舍入", "金额保留到分；百分比展示6位小数；人数在全部协同与去重后按ROUND_HALF_UP取整；中间计算不得先取整。"],
              ["R-06", "透支系数", "剔除非经常性的一次性外部扰动观测；每渠道取有效观测中位数，再按渠道原剩余基线销售权重加权，限制在0.80~0.92，ROUND_HALF_UP到0.01。"],
              ["R-07", "状态vocabulary", "批准=通过价值、预算、护栏与交互检查并进入组合；否决=因硬约束或组合机会成本不进入本期执行；缓行=证据不足但可在里程碑后复审。经营决策状态须使用这三类状态。"],
              ["R-08", "影响评分", "影响分1~5综合剩余销售缺口、新客缺口、毛利方向与净贡献；不得只按单一销售量打分。"],
              ["R-09", "可行性评分", "可行性分1~5综合上线滞后、跨部门依赖、证据质量、库存容量、质量与合规风险。"],
              ["R-10", "排序", "优先级评分：影响分乘以可行性分，降序；同分先比较对硬约束目标的保护，再比较净纠偏价值。"]],
             [10, 16, 116],
             f"{ENTITY} · 附件04 统一口径与评分规则")
ws2 = wb.create_sheet("组合约束与护栏")
simple_sheet(ws2, ["规则ID", "规则", "量化约束", "执行要求"],
             [["C-01", "组合预算", "批准组合资源成本上限450,000.00元", "媒体、内容、CRM、实施与验证成本全部计入"],
              ["C-02", "组合毛利护栏", "在累计毛利率低于目标时，批准组合期末预测毛利率不得低于33.500000%", "低于护栏的宽量组合不得仅因新客达标而批准"],
              ["C-03", "单措施毛利底线", "增量贡献毛利率低于18.000000%且主要依靠券补贴的措施不得批准", "毛利缺口未闭合时适用"],
              ["C-04", "高意向搜索与CRM去重", "二者同时执行时，按CRM证据增量销售与新客的6%扣除重叠", "同一用户90日内只计一次"],
              ["C-05", "内容换品与搜索协同", "低毛利套装替换若先于搜索扩量上线，搜索增量销售与新客按3%上调", "仅上调效果，不上调媒体成本"],
              ["C-06", "宽量投流冲突", "宽量返场投流若与低毛利套装替换同时执行，宽量证据贡献毛利率再降3pct", "深度折扣人群与毛利保护动作冲突"],
              ["C-07", "券重叠", "无门槛券与搜索重叠42%、与CRM重叠35%、与宽量重叠55%", "重叠部分不得重复计入组合"],
              ["C-08", "替代比较", "若放弃高意向搜索而选择宽量投流，必须并列披露销售、新客、成本、净价值、期末毛利率与毛利额缺口", "不能只披露新客收益"]],
             [10, 24, 64, 66],
             f"{ENTITY} · 附件04 组合约束、互斥协同与护栏")
ws3 = wb.create_sheet("周度止损模板规则")
simple_sheet(ws3, ["周次", "日期", "累计销售/新客验收比例", "累计成本消耗上限", "最低滚动贡献毛利率", "模板动作"],
             [["SW1", "2025-11-16~11-22", 0.05, 0.18, 0.15, "低于验收或成本越线即冻结未承诺支出"],
              ["SW2", "2025-11-23~11-29", 0.15, 0.38, 0.18, "黑五周复核CAC与毛利"],
              ["SW3", "2025-11-30~12-06", 0.30, 0.56, 0.20, "第一次组合去留裁决"],
              ["SW4", "2025-12-07~12-13", 0.48, 0.72, 0.20, "质量与降本验收"],
              ["SW5", "2025-12-14~12-20", 0.66, 0.85, 0.21, "圣诞前扩容/收缩决策"],
              ["SW6", "2025-12-21~12-27", 0.84, 0.94, 0.21, "末次扩容裁决"],
              ["SW7", "2025-12-28~12-31", 1.00, 1.00, 0.21, "结项验收与归档"]],
             [10, 24, 24, 20, 22, 58],
             f"{ENTITY} · 附件04 周度止损模板",
             ["模板只给最低治理要求；措施级阈值须由作答者结合证据量化。"])
ws4 = wb.create_sheet("角色资源日历")
simple_sheet(ws4, ["角色", "可用容量", "关键约束", "可授权动作"],
             [["海外运营经理", "1人×46天", "Amazon账户权限已具备", "搜索扩量、否词、每日预算调整"],
              ["内容电商经理", "1人×46天", "TikTok素材团队最多并行2个主题", "换品、素材重构、投流停启"],
              ["独立站负责人", "1人×46天", "CRM变更需隐私合规复核", "欢迎流、会员组合购、落地页调整"],
              ["供应链经理", "1人×46天", "供应商切换需质量验收", "包装验证、入仓集拼、回退"],
              ["FP&A负责人", "0.5人×46天", "每周五17:00关账", "护栏复核、预算冻结/恢复"],
              ["数据分析师", "0.5人×46天", "90日去重SQL需上线前验收", "增量归因、周报、审计"],
              ["经营总经理", "0.2人×46天", "只裁决跨部门冲突", "组合扩容、提前退出、恢复批准"]],
             [18, 18, 46, 52],
             f"{ENTITY} · 附件04 角色资源日历")
save_with_cache(wb, os.path.join(ATT, "附件04_经营约束资源与护栏规则.xlsx"))

# ---------- 附件05 证据质量与外部约束快照 ----------
SOURCES = [
    ["E-01", "订单与退款明细", "数据平台", "2025-11-15", "v4", "双11行级事实与退货率"],
    ["E-02", "10月关账表", "FP&A", "2025-11-05", "final", "10月净销售/毛利/新客"],
    ["E-03", "类目退货滞后曲线", "数据平台", "2025-11-14", "v7", "最终退货率"],
    ["E-04", "双11前剩余排期", "经营计划系统", "2025-10-31", "v11", "46天原基线"],
    ["E-05", "历史大促后需求复盘", "经营分析", "2025-10-30", "v2", "透支观测"],
    ["E-06", "Amazon搜索词报告", "广告后台", "2025-11-12", "v3", "高意向词证据"],
    ["E-07", "TikTok内容A/B测试", "内容电商", "2025-11-12", "v2", "换品证据"],
    ["E-08", "DTC CRM实验", "独立站", "2025-11-12", "v3", "欢迎流证据"],
    ["E-09", "宽量投流测试", "广告后台", "2025-11-12", "v2", "宽量证据"],
    ["E-10", "券小流量测试", "营销", "2025-11-12", "v1", "券转化与毛利"],
    ["E-11", "包材与入仓报价", "供应链", "2025-11-10", "v3", "降本证据"],
    ["E-12", "库存与容量快照", "WMS", "2025-11-14", "v1", "库存约束"],
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据索引"
simple_sheet(ws, ["证据ID", "来源", "责任部门", "截取日", "版本", "支撑范围"], SOURCES,
             [10, 34, 16, 14, 10, 48],
             f"{ENTITY} · 附件05 证据索引")
ws2 = wb.create_sheet("数据质量与冲突")
simple_sheet(ws2, ["主题", "原始事实", "影响范围", "处理边界"],
             [["退货未闭合", "截至11-15仅部分退货入账，喂养电器滞后最长", "双11净销售与毛利", "必须用最终退货率而不是已入账退货"],
              ["大促需求透支", "双11提前消耗部分11月下旬需求，程度因渠道不同", "46天基线", "用历史有效观测推导系数并披露敏感性"],
              ["TikTok归因噪声", "直播、短视频与搜索再营销存在跨触点重复", "新客与销售增量", "90日内同一用户只计一次"],
              ["券测试外推", "小流量券测试窗口仅5天，薅券与复购结构未稳定", "券类机会", "不得直接线性放大"],
              ["包材质量验证", "新包材完成实验室测试但大货破损率未验证", "降本机会", "SW4前设置质量回退线"],
              ["宽量流量库存", "黑五返场流量仍在但点击质量低于高意向词", "获客与毛利冲突", "必须并列比较毛利护栏"]],
             [18, 64, 28, 56],
             f"{ENTITY} · 附件05 数据质量与冲突快照")
ws3 = wb.create_sheet("计数快照")
simple_sheet(ws3, ["项目", "数值", "来源"],
             [["10月渠道数", 3, "附件01"],
              ["双11明细行数", 9, "附件01"],
              ["冲刺周数", 7, "附件02"],
              ["历史留存观测数", 15, "附件02"],
              ["搜索投流证据行数", 5, "附件03"],
              ["内容CRM券证据行数", 3, "附件03"],
              ["供应链参数行数", 8, "附件03"],
              ["证据索引行数", 12, "附件05"]],
             [26, 12, 18],
             f"{ENTITY} · 附件05 输入计数快照")
save_with_cache(wb, os.path.join(ATT, "附件05_证据质量与外部约束快照.xlsx"))

# ---------- 交付物：七表经营纠偏方案 ----------
# 审计快照行号契约（后续公式引用）。
SNAP_ROWS = {
    "sprint_days": 26, "q4_sales_target": 27, "q4_new_target": 28, "margin_target": 29,
    "planned_sales_asof": 30, "planned_new_asof": 31, "base_sales_original": 32,
    "base_new_original": 33, "baseline_margin_rate": 34, "oct_net": 35, "oct_gp": 36, "oct_new": 37,
    "amz1": 38, "amz2": 39, "amz3": 40, "amz4": 41,
    "tt1": 42, "tt2": 43, "tt3": 44, "tt4": 45,
    "dtc1": 46, "dtc2": 47, "dtc3": 48, "dtc4": 49,
    "weight_amz": 50, "weight_tt": 51, "weight_dtc": 52,
    "budget_cap": 53, "portfolio_margin_floor": 54, "measure_margin_floor": 55,
    "baseline_order_forecast": 56, "pack_unit_saving": 57, "pack_coverage": 58,
    "cartons": 59, "carton_saving": 60, "impl_cost": 61,
    "channel_count": 62, "promo_rows": 63, "sprint_weeks": 64,
    "measure_count": 65, "approved_count": 66, "rejected_count": 67, "evidence_count": 68,
}
def sn(key):
    return f"'审计勾稽'!B{SNAP_ROWS[key]}"

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "纠偏结论总表"
title(ws, f"{LEGAL} · 2025年双11后Q4冲刺经营纠偏方案（决策日{ASOF}）", 4)
conclusions = [
    ["决策", "批准A-01/A-02/A-03/A-06；否决A-04/A-05", f"批准成本{money(PORT_COST)}元≤上限{money(PORT_CAP)}元；净纠偏价值{money(PORT_NET)}元", "C-01/C-02"],
    ["回冲后经营位置", f"累计调整净销售{money(CUM_NET)}元、贡献毛利率{pct(CUM_MARGIN)}、新客{CUM_NEW}人", f"较11-11阶段计划净销售差{money(STAGE_SALES_GAP)}元、新客差{STAGE_NEW_GAP}人、毛利率差{pp(STAGE_MARGIN_GAP)}pct", "R-02/R-03"],
    ["透支修正", f"有效渠道中位数0.89/0.82/0.87，加权0.864，修正系数{PULL_COEF}", f"修正后46天基线销售{money(BASE_SALES_ADJ)}元、新客{BASE_NEW_ADJ}人", "R-06"],
    ["措施排序", "A-01(25)>A-02(20)>A-03(16)>A-06(12)>A-04(6)>A-05(2)", "影响×可行性；硬护栏优先于单纯获客规模", "R-08~R-10"],
    ["批准组合", f"增量销售{money(PORT_SALES)}元、新客{PORT_NEW}人、贡献{money(PORT_CONTRIB)}元、成本{money(PORT_COST)}元", f"价值/成本{pct(PORT_ROI)}；预算余额{money(PORT_HEADROOM)}元", "C-01"],
    ["结果边界", f"期末预测销售{money(FINAL_SALES)}元仍差{money(SALES_GAP_AFTER)}元；新客{FINAL_NEW}人仍差{NEW_GAP_AFTER}人；毛利率{pct(FINAL_MARGIN)}仍差{pp(MARGIN_GAP_AFTER)}pct", "部分改善而非达标，不得启动违反毛利护栏的宽量或券补", "C-02/C-03"],
    ["退出", "2025-12-31结项归档；任一SW周触发止损即冻结未承诺支出", "恢复须连续两周回到护栏内并经FP&A复核；新季度不自动顺延", "G-07"],
]
table(ws, ["决策要素", "结论", "量化依据/边界", "来源"], conclusions, widths=[18, 90, 88, 18])
notes(ws, 12, ["本方案不是双11复盘或进度监控：它回答回冲后的真实位置、剩余46天做什么、谁先谁后、花多少、何时停、谁负责与如何退出。"], 4)

# Sheet2 回冲后缺口测算
ws2 = wb.create_sheet("回冲后缺口测算")
title(ws2, f"{ENTITY} · 交付物01 退货回冲、透支修正与缺口测算", 11)
headers = ["渠道", "类目", "毛销售", "已入账退货", "预计最终退货率", "预计最终退货额", "调整后净销售", "退货前贡献毛利率", "逆向净成本率", "调整后贡献毛利", "有效新客"]
detail_rows = []
for idx, r in enumerate(PROMO, 4):
    detail_rows.append([r["channel"], r["category"], r["gross"], r["booked"], r["rr"],
                        F(f"=C{idx}*E{idx}", r["final_return"]),
                        F(f"=C{idx}-F{idx}", r["adj_net"]),
                        r["margin"], r["reverse"],
                        F(f"=G{idx}*H{idx}-F{idx}*I{idx}", r["adj_gp"]),
                        r["new"]])
detail_rows.append(["合计", "", F("=SUM(C4:C12)", PROMO_GROSS), F("=SUM(D4:D12)", PROMO_BOOKED), "",
                    F("=SUM(F4:F12)", PROMO_FINAL_RET), F("=SUM(G4:G12)", PROMO_ADJ_NET), "", "",
                    F("=SUM(J4:J12)", PROMO_ADJ_GP), F("=SUM(K4:K12)", PROMO_NEW)])
table(ws2, headers, detail_rows, fmts={3: CNY, 4: CNY, 5: PCT, 6: CNY, 7: CNY, 8: PCT, 9: PCT, 10: CNY, 11: INT},
      widths=[20, 14, 18, 16, 16, 18, 18, 18, 16, 18, 12], bold_last=True)
notes(ws2, 15, ["退货回冲逻辑：先按行级毛销售与最终退货率计算最终退货，再从净销售和贡献毛利两侧回冲；已入账退货只用于说明未闭合差额，不作为最终口径。"], 11)

metric_rows = [
    ["10月净销售", F(f"={sn('oct_net')}", OCT_NET), CNY, "已关账", "R-03"],
    ["10月贡献毛利", F(f"={sn('oct_gp')}", OCT_GP), CNY, "已关账", "R-03"],
    ["10月新客", F(f"={sn('oct_new')}", OCT_NEW), INT, "90日去重", "R-04"],
    ["双11调整净销售", F("=G13", PROMO_ADJ_NET), CNY, "最终退货回冲", "R-02"],
    ["双11调整贡献毛利", F("=J13", PROMO_ADJ_GP), CNY, "含逆向成本", "R-03"],
    ["累计调整净销售", F("=B17+B20", CUM_NET), CNY, "10月+双11", "R-02"],
    ["累计调整贡献毛利", F("=B18+B21", CUM_GP), CNY, "10月+双11", "R-03"],
    ["累计贡献毛利率", F("=B23/B22", CUM_MARGIN), PCT, "贡献毛利/净销售", "R-03"],
    ["累计新客", F("=B19+K13", CUM_NEW), INT, "90日去重", "R-04"],
    ["Q4净销售目标", F(f"={sn('q4_sales_target')}", Q4_SALES_TARGET), CNY, "经营委员会", "R-04"],
    ["Q4新客目标", F(f"={sn('q4_new_target')}", Q4_NEW_TARGET), INT, "90日去重", "R-04"],
    ["目标贡献毛利率", F(f"={sn('margin_target')}", MARGIN_TARGET), PCT, "经营委员会", "R-04"],
    ["至11-11计划净销售", F(f"={sn('planned_sales_asof')}", PLAN_ASOF_SALES), CNY, "大促加权", "R-04"],
    ["阶段净销售缺口", F("=B29-B22", STAGE_SALES_GAP), CNY, "计划-实际", "R-04"],
    ["至11-11计划新客", F(f"={sn('planned_new_asof')}", PLAN_ASOF_NEW), INT, "大促加权", "R-04"],
    ["阶段新客缺口", F("=B31-B25", STAGE_NEW_GAP), INT, "计划-实际", "R-04"],
    ["阶段毛利率差距", F("=B28-B24", STAGE_MARGIN_GAP), PCT, "目标-实际", "R-04"],
    ["剩余Q4净销售目标", F("=B26-B22", REM_TARGET_SALES), CNY, "Q4目标-累计", "R-04"],
    ["剩余Q4新客目标", F("=B27-B25", REM_TARGET_NEW), INT, "Q4目标-累计", "R-04"],
    ["原46天基线销售", F(f"={sn('base_sales_original')}", BASE_SALES_ORIG), CNY, "双11前排期", "R-06"],
    ["原46天基线新客", F(f"={sn('base_new_original')}", BASE_NEW_ORIG), INT, "双11前排期", "R-06"],
    ["Amazon留存中位数", F(f"=MEDIAN('审计勾稽'!B{SNAP_ROWS['amz1']}:B{SNAP_ROWS['amz4']})", CHANNEL_COEF["Amazon US"]), PCT, "剔除一次性扰动", "R-06"],
    ["TikTok留存中位数", F(f"=MEDIAN('审计勾稽'!B{SNAP_ROWS['tt1']}:B{SNAP_ROWS['tt4']})", CHANNEL_COEF["TikTok Shop US"]), PCT, "剔除一次性扰动", "R-06"],
    ["DTC留存中位数", F(f"=MEDIAN('审计勾稽'!B{SNAP_ROWS['dtc1']}:B{SNAP_ROWS['dtc4']})", CHANNEL_COEF["DTC独立站"]), PCT, "剔除一次性扰动", "R-06"],
    ["加权未舍入系数", F(f"=B38*{sn('weight_amz')}+B39*{sn('weight_tt')}+B40*{sn('weight_dtc')}", COEF_UNROUNDED), PCT, "按剩余基线销售权重", "R-06"],
    ["透支修正系数", F("=ROUND(B41,2)", PULL_COEF), PCT, "ROUND_HALF_UP到0.01", "R-06"],
    ["修正后基线销售", F("=B36*B42", BASE_SALES_ADJ), CNY, "原基线×系数", "R-06"],
    ["修正后基线新客", F("=ROUND(B37*B42,0)", BASE_NEW_ADJ), INT, "原基线×系数", "R-05"],
    ["措施前销售缺口", F("=B34-B43", PRE_GAP_SALES), CNY, "剩余目标-修正基线", "R-04"],
    ["措施前新客缺口", F("=B35-B44", PRE_GAP_NEW), INT, "剩余目标-修正基线", "R-04"],
    ["基线贡献毛利率", F(f"={sn('baseline_margin_rate')}", BASE_MARGIN_RATE), PCT, "原排期经营模型", "R-03"],
    ["修正基线贡献毛利", F("=B43*B47", BASE_GP), CNY, "销售×基线毛利率", "R-03"],
    ["无措施期末销售", F("=B22+B43", BASE_FINAL_SALES), CNY, "累计+修正基线", "R-04"],
    ["无措施期末贡献毛利", F("=B23+B48", BASE_FINAL_GP), CNY, "累计+修正基线", "R-03"],
    ["无措施期末毛利率", F("=B50/B49", BASE_FINAL_MARGIN), PCT, "贡献毛利/销售", "R-03"],
    ["无措施毛利额目标缺口", F("=B49*B28-B50", BASE_MARGIN_AMOUNT_GAP), CNY, "期末销售×目标率-贡献毛利", "R-03"],
]
for rr, row in enumerate(metric_rows, 17):
    for cc, val in enumerate(row, 1):
        fmt = row[2] if cc == 2 and isinstance(row[2], str) and row[2] in (CNY, INT, PCT, NUM6) else None
        if cc == 3:
            put(ws2, rr, cc, val)
        else:
            put(ws2, rr, cc, val, fmt=fmt if cc == 2 else None)
for c, h in enumerate(["指标", "实算值", "格式", "口径", "规则"], 1):
    put(ws2, 16, c, h, bold=True, fill=HDR_FILL)
# 修正格式列：第三列是文本，第二列格式由行定义。
for rr, row in enumerate(metric_rows, 17):
    ws2.cell(rr, 2).number_format = row[2]
    ws2.cell(rr, 3).value = fmt_label(row[2])
autowidth(ws2, [20, 14, 18, 16, 16, 18, 18, 18, 16, 18, 12])
notes(ws2, 55, ["阶段缺口用于诊断双11未达预期，措施前缺口用于决定46天纠偏规模；两者不得混用。审计快照只转录无一次性外部扰动的有效留存观测，异常事件仍在附件02保留。"], 11)

# Sheet3 机会量化与排序
ws3 = wb.create_sheet("机会量化与排序")
title(ws3, f"{ENTITY} · 交付物02 证据量化、影响×可行性评分与排序", 25)
measure_rows = []
for idx, a in enumerate(ACTIONS, 4):
    if a["id"] == "A-02":
        margin_benefit_formula = F(f"=128000*E{idx}*(0.38-0.24)*0.72", a["margin_benefit"])
    elif a["id"] == "A-06":
        margin_benefit_formula = F(f"={sn('baseline_order_forecast')}*{sn('pack_unit_saving')}*{sn('pack_coverage')}+{sn('cartons')}*{sn('carton_saving')}", a["margin_benefit"])
    else:
        margin_benefit_formula = D("0")
    measure_rows.append([
        a["id"], a["name"], a["evidence"], a["lag"],
        F(f"=({sn('sprint_days')}-D{idx})/7", a["weeks"]),
        a["traffic"], a["conv"], a["aov"],
        F(f"=F{idx}*G{idx}*E{idx}", a["orders"]),
        F(f"=I{idx}*H{idx}", a["sales"]),
        a["new_share"],
        F(f"=ROUND(I{idx}*K{idx},0)", a["new"]),
        a["margin"],
        F(f"=J{idx}*M{idx}", a["incremental_contrib"]),
        margin_benefit_formula,
        F(f"=N{idx}+O{idx}", a["contribution"]),
        a["weekly_cost"], a["fixed_cost"],
        F(f"=Q{idx}*E{idx}+R{idx}", a["cost"]),
        F(f"=P{idx}-S{idx}", a["net"]),
        a["impact"], a["feasibility"],
        F(f"=U{idx}*V{idx}", a["score"]),
        F(f"=RANK(W{idx},$W$4:$W$9,0)", a["rank"]),
        a["note"]
    ])
table(ws3, ["措施ID", "措施（由证据构造）", "证据ID", "上线滞后天", "有效周", "周流量/点击", "转化/提升率", "客单价", "增量订单", "增量销售", "新客占比", "增量新客", "贡献毛利率", "增量贡献", "存量毛利/降本收益", "贡献合计", "周资源成本", "固定资源成本", "资源成本", "独立净价值", "影响分", "可行性分", "评分", "排名", "评分依据摘要"],
      measure_rows,
      fmts={5: NUM6, 6: NUM6, 7: PCT, 8: CNY, 9: NUM6, 10: CNY, 11: PCT, 12: INT, 13: PCT, 14: CNY, 15: CNY, 16: CNY, 17: CNY, 18: CNY, 19: CNY, 20: CNY, 21: INT, 22: INT, 23: INT, 24: INT},
      widths=[10, 34, 18, 12, 12, 14, 14, 12, 14, 18, 12, 12, 14, 18, 18, 18, 16, 16, 18, 18, 10, 12, 10, 8, 42])
notes(ws3, 12, ["影响分同时考虑销售、新客、毛利方向与净贡献；可行性分考虑上线滞后、依赖、证据质量、库存和质量风险。A-04/A-05并非没有规模，而是目标冲突或硬护栏风险更高。"], 25)

# Sheet4 批准组合测算
ws4 = wb.create_sheet("批准组合测算")
title(ws4, f"{ENTITY} · 交付物03 批准组合、交互去重与替代方案比较", 9)
combo_rows = []
combo_specs = {
    "A-01": dict(sales_formula=F("='机会量化与排序'!J4*1.03", A1_ADJ_SALES),
                 new_formula=F("=ROUND('机会量化与排序'!I4*'机会量化与排序'!K4*1.03,0)", A1_ADJ_NEW),
                 contrib_formula=F("=C4*'机会量化与排序'!M4", A1_ADJ_CONTRIB), decision="批准", reason="与A-02协同，高意向且毛利可守"),
    "A-02": dict(sales_formula=F("='机会量化与排序'!J5", A2_ADJ_SALES),
                 new_formula=F("='机会量化与排序'!L5", A2_ADJ_NEW),
                 contrib_formula=F("='机会量化与排序'!P5", A2_ADJ_CONTRIB), decision="批准", reason="换品止损并保护毛利"),
    "A-03": dict(sales_formula=F("='机会量化与排序'!J6*0.94", A3_ADJ_SALES),
                 new_formula=F("=ROUND('机会量化与排序'!I6*'机会量化与排序'!K6*0.94,0)", A3_ADJ_NEW),
                 contrib_formula=F("=C6*'机会量化与排序'!M6", A3_ADJ_CONTRIB), decision="批准", reason="与A-01去重后仍有正向价值"),
    "A-04": dict(sales_formula=F("='机会量化与排序'!J7", A["A-04"]["sales"]),
                 new_formula=F("='机会量化与排序'!L7", A["A-04"]["new"]),
                 contrib_formula=F("='机会量化与排序'!P7", A["A-04"]["contribution"]), decision="否决", reason="宽量替代组合跌破33.500000%毛利护栏"),
    "A-05": dict(sales_formula=F("='机会量化与排序'!J8", A["A-05"]["sales"]),
                 new_formula=F("='机会量化与排序'!L8", A["A-05"]["new"]),
                 contrib_formula=F("='机会量化与排序'!P8", A["A-05"]["contribution"]), decision="否决", reason="贡献毛利率12.000000%低于18.000000%底线且重叠"),
    "A-06": dict(sales_formula=F("='机会量化与排序'!J9", D("0")),
                 new_formula=F("='机会量化与排序'!L9", 0),
                 contrib_formula=F("='机会量化与排序'!P9", A6_ADJ_CONTRIB), decision="批准", reason="降本收益明确，需质量护栏"),
}
for idx, aid in enumerate(["A-01", "A-02", "A-03", "A-04", "A-05", "A-06"], 4):
    spec = combo_specs[aid]
    a = A[aid]
    combo_rows.append([aid, spec["decision"], spec["sales_formula"], spec["new_formula"], spec["contrib_formula"],
                       F(f"='机会量化与排序'!S{idx}", a["cost"]),
                       F(f"=E{idx}-F{idx}", a["net"] if aid in REJECTED_IDS else (A1_ADJ_CONTRIB - a["cost"] if aid == "A-01" else A2_ADJ_CONTRIB - a["cost"] if aid == "A-02" else A3_ADJ_CONTRIB - a["cost"] if aid == "A-03" else A6_ADJ_CONTRIB - a["cost"])),
                       spec["reason"]])
combo_rows.append(["批准合计", "", F("=C4+C5+C6+C9", PORT_SALES), F("=D4+D5+D6+D9", PORT_NEW),
                   F("=E4+E5+E6+E9", PORT_CONTRIB), F("=F4+F5+F6+F9", PORT_COST), F("=G4+G5+G6+G9", PORT_NET), "仅批准措施计入"])
table(ws4, ["措施ID", "决策", "调整后增量销售", "调整后增量新客", "调整后贡献", "资源成本", "净纠偏价值", "决策依据"],
      combo_rows, fmts={3: CNY, 4: INT, 5: CNY, 6: CNY, 7: CNY},
      widths=[10, 10, 20, 18, 20, 18, 20, 58], bold_last=True)

# 实际布局：13表头，14成本，15上限，16余额，17预算校验，18销售，19新客，20贡献，21净价值，22ROI，
# 23措施前销售缺口，24措施后销售缺口，25销售闭合，26措施前新客，27措施后新客，28新客闭合，
# 29期末销售，30期末毛利，31期末毛利率，32目标差距，33毛利额缺口，34基线缺口，35毛利额闭合，36毛利率闭合，37三项未闭合。
portfolio_metrics = [
    ("批准组合资源成本", F("=F10", PORT_COST), CNY),
    ("批准预算上限", F(f"={sn('budget_cap')}", PORT_CAP), CNY),
    ("预算余额", F("=B15-B14", PORT_HEADROOM), CNY),
    ("预算校验", F('=IF(B14<=B15,"PASS","FAIL")', "PASS"), None),
    ("组合增量销售", F("=C10", PORT_SALES), CNY),
    ("组合增量新客", F("=D10", PORT_NEW), INT),
    ("组合贡献（毛利率口径）", F("=E10", PORT_CONTRIB), CNY),
    ("组合净纠偏价值", F("=G10", PORT_NET), CNY),
    ("组合价值/成本", F("=B21/B14", PORT_ROI), PCT),
    ("措施前销售缺口", F("='回冲后缺口测算'!B45", PRE_GAP_SALES), CNY),
    ("措施后销售缺口", F("=B23-B18", SALES_GAP_AFTER), CNY),
    ("销售缺口闭合率", F("=B18/B23", SALES_CLOSURE), PCT),
    ("措施前新客缺口", F("='回冲后缺口测算'!B46", PRE_GAP_NEW), INT),
    ("措施后新客缺口", F("=B26-B19", NEW_GAP_AFTER), INT),
    ("新客缺口闭合率", F("=B19/B26", NEW_CLOSURE), PCT),
    ("期末预测销售", F("='回冲后缺口测算'!B49+B18", FINAL_SALES), CNY),
    ("期末预测贡献毛利", F("='回冲后缺口测算'!B50+B20", FINAL_GP), CNY),
    ("期末预测毛利率", F("=B30/B29", FINAL_MARGIN), PCT),
    ("毛利率目标差距", F("='回冲后缺口测算'!B28-B31", MARGIN_GAP_AFTER), PCT),
    ("毛利额目标缺口", F("=B29*'回冲后缺口测算'!B28-B30", MARGIN_AMOUNT_GAP_AFTER), CNY),
    ("无措施毛利额目标缺口", F("='回冲后缺口测算'!B52", BASE_MARGIN_AMOUNT_GAP), CNY),
    ("毛利额缺口闭合率", F("=(B34-B33)/B34", MARGIN_AMOUNT_CLOSURE), PCT),
    ("毛利率差距闭合率", F("=(B31-'回冲后缺口测算'!B51)/('回冲后缺口测算'!B28-'回冲后缺口测算'!B51)", MARGIN_RATE_CLOSURE), PCT),
    ["三项仍未完全闭合", F('=IF(AND(B24>0,B27>0,B32>0),"是","否")', "是"), None],
]
for c, h in enumerate(["测算项", "实算值", "展示口径"], 1):
    put(ws4, 13, c, h, bold=True, fill=HDR_FILL)
for i, (label, val, fmt) in enumerate(portfolio_metrics, 14):
    put(ws4, i, 1, label)
    put(ws4, i, 2, val, fmt=fmt)
    put(ws4, i, 3, fmt_label(fmt))
notes(ws4, 39, [f"批准组合只闭合销售缺口{pct(SALES_CLOSURE)}、新客缺口{pct(NEW_CLOSURE)}、毛利额缺口{pct(MARGIN_AMOUNT_CLOSURE)}；结论为部分改善，不得为表面达标启动A-04/A-05。"], 9)

# 替代组合比较
for c, h in enumerate(["组合", "增量销售", "增量新客", "资源成本", "贡献", "净纠偏价值", "期末毛利率", "期末新客", "未选/选择原因"], 1):
    put(ws4, 41, c, h, bold=True, fill=HDR_FILL)
put(ws4, 42, 1, "批准组合")
put(ws4, 42, 2, F("=B18", PORT_SALES), fmt=CNY)
put(ws4, 42, 3, F("=B19", PORT_NEW), fmt=INT)
put(ws4, 42, 4, F("=B14", PORT_COST), fmt=CNY)
put(ws4, 42, 5, F("=B20", PORT_CONTRIB), fmt=CNY)
put(ws4, 42, 6, F("=B21", PORT_NET), fmt=CNY)
put(ws4, 42, 7, F("=B31", FINAL_MARGIN), fmt=PCT)
put(ws4, 42, 8, FINAL_NEW, fmt=INT)
put(ws4, 42, 9, "选择：毛利率高于33.500000%护栏，净价值更高")
put(ws4, 43, 1, "宽量替代组合")
alt_sales_formula = "='机会量化与排序'!J7+'机会量化与排序'!J5+'机会量化与排序'!J6*0.9"
alt_new_formula = "='机会量化与排序'!L7+'机会量化与排序'!L5+ROUND('机会量化与排序'!I6*'机会量化与排序'!K6*0.9,0)"
alt_cost_formula = "='机会量化与排序'!S7+'机会量化与排序'!S5+'机会量化与排序'!S6+'机会量化与排序'!S9"
alt_contrib_formula = "='机会量化与排序'!J7*('机会量化与排序'!M7-0.03)+'机会量化与排序'!P5+'机会量化与排序'!J6*0.9*'机会量化与排序'!M6+'机会量化与排序'!P9"
put(ws4, 43, 2, F(alt_sales_formula, ALT_SALES), fmt=CNY)
put(ws4, 43, 3, F(alt_new_formula, ALT_NEW), fmt=INT)
put(ws4, 43, 4, F(alt_cost_formula, ALT_COST), fmt=CNY)
put(ws4, 43, 5, F(alt_contrib_formula, ALT_CONTRIB), fmt=CNY)
put(ws4, 43, 6, F("=E43-D43", ALT_NET), fmt=CNY)
alt_final_margin_formula = f"=('回冲后缺口测算'!B50+E43)/('回冲后缺口测算'!B49+B43)"
put(ws4, 43, 7, F(alt_final_margin_formula, ALT_FINAL_MARGIN), fmt=PCT)
put(ws4, 43, 8, ALT_FINAL_NEW, fmt=INT)
put(ws4, 43, 9, f"未选：虽使新客预测{ALT_FINAL_NEW}人，但毛利率{pct(ALT_FINAL_MARGIN)}低于33.500000%护栏，毛利额缺口{money(ALT_MARGIN_AMOUNT_GAP)}元")
autowidth(ws4, [16, 20, 14, 18, 18, 18, 16, 14, 72])

# Sheet5 周度止损与里程碑
ws5 = wb.create_sheet("周度止损与里程碑")
title(ws5, f"{ENTITY} · 交付物04 SW1~SW7量化止损与里程碑", 10)
weekly_rows = []
volume_pcts = [D("0.05"), D("0.15"), D("0.30"), D("0.48"), D("0.66"), D("0.84"), D("1.00")]
cost_pcts = [D("0.18"), D("0.38"), D("0.56"), D("0.72"), D("0.85"), D("0.94"), D("1.00")]
min_margins = [D("0.15"), D("0.18"), D("0.20"), D("0.20"), D("0.21"), D("0.21"), D("0.21")]
actions = ["未达验收或成本越线：冻结未承诺支出", "复核CAC与毛利，越线停扩量", "第一次组合去留裁决", "质量与降本验收，失败回退", "圣诞前扩容或收缩", "末次扩容裁决", "结项验收与归档"]
for i, bw in enumerate(BASE_WEEKS, 4):
    k = i - 4
    weekly_rows.append([bw[0], bw[1], volume_pcts[k],
                        F(f"='批准组合测算'!B18*C{i}", PORT_SALES * volume_pcts[k]),
                        F(f"=ROUND('批准组合测算'!B19*C{i},0)", q0(PORT_NEW * volume_pcts[k])),
                        cost_pcts[k],
                        F(f"='批准组合测算'!B14*F{i}", PORT_COST * cost_pcts[k]),
                        min_margins[k], actions[k], "FP&A负责人+措施责任人"])
table(ws5, ["周次", "日期", "累计验收比例", "累计销售验收线", "累计新客验收线", "成本上限比例", "累计成本上限", "最低滚动贡献毛利率", "触发动作", "责任接口"],
      weekly_rows, fmts={3: PCT, 4: CNY, 5: INT, 6: PCT, 7: CNY, 8: PCT},
      widths=[8, 24, 16, 20, 16, 16, 20, 22, 56, 28])
for c, h in enumerate(["措施", "责任人", "周度止损线", "触发动作", "恢复条件"], 1):
    put(ws5, 13, c, h, bold=True, fill=HDR_FILL)
measure_stops = [
    ["A-01", "海外运营经理", "SW1末增量CAC≤210.00元；SW2起滚动7日增量CAC≤190.00元，且贡献毛利率≥31.000000%", "越线当日暂停新增关键词与再营销预算", "连续两周回到护栏内，FP&A复核后恢复"],
    ["A-02", "内容电商经理", "SW1末替换组合首轮上线；受影响纸尿裤组合贡献毛利率≥29.000000%，低毛利套装曝光占比下降≥40.000000%", "未达则回退原排品并停发新素材", "连续两周毛利与转化双达标后恢复"],
    ["A-03", "独立站负责人", "SW2末转化 uplift≥0.700000pct且增量CAC≤82.00元；授权退订率不高于基线0.300000pct", "未达则缩回小流量并暂停扩量", "隐私复核通过且两周达标后恢复"],
    ["A-06", "供应链经理", "SW4前破损率升幅≤0.150000pct，且单订单验证节省≥1.20元", "质量越线即回退原包材并停止切换", "质量复测合格且节省兑现后恢复"],
]
for r, row in enumerate(measure_stops, 14):
    for c, v in enumerate(row, 1):
        put(ws5, r, c, v)
autowidth(ws5, [10, 18, 82, 44, 48, 16, 18, 20, 52, 28])
for c, h in enumerate(["节点ID", "日期", "周次", "里程碑", "责任人", "验收口径", "未达处理"], 1):
    put(ws5, 20, c, h, bold=True, fill=HDR_FILL)
milestones = [
    ["G-01", "2025-11-18", "SW1", "A-01上线且A-02换品首轮发布，预算与90日去重SQL锁定", "海外运营经理", "上线记录、预算锁定、去重SQL验收三项齐备", "未达则冻结A-01扩量"],
    ["G-02", "2025-11-22", "SW1", "第一次周度护栏验收", "FP&A负责人", "累计销售/新客达SW1验收线且成本≤上限", "未达冻结未承诺支出"],
    ["G-03", "2025-11-29", "SW2", "黑五周复盘与A-03小流量验收", "独立站负责人", "A-03 uplift与CAC达止损线；组合滚动贡献毛利率≥18.000000%", "未达收缩A-03"],
    ["G-04", "2025-12-06", "SW3", "第一次组合去留裁决", "经营总经理", "累计达成率≥30.000000%且滚动贡献毛利率≥20.000000%", "未达只保留A-02/A-06"],
    ["G-05", "2025-12-13", "SW4", "A-06质量与降本验收", "供应链经理", "破损率升幅≤0.150000pct且单订单节省≥1.20元", "失败即回退原包材"],
    ["G-06", "2025-12-21", "SW6", "圣诞周前最终扩容/收缩裁决", "经营总经理", "累计达成率≥84.000000%且预测毛利率≥33.500000%", "未达停止获客扩张"],
    ["G-07", "2025-12-31", "SW7", "结项退出与复盘归档", "经营复盘经理", "实际销售/新客/毛利、成本、止损与恢复记录完整", "无论是否达标均结项"],
]
for r, row in enumerate(milestones, 21):
    for c, v in enumerate(row, 1):
        put(ws5, r, c, v)
notes(ws5, 30, ["止损是执行授权的一部分：措施责任人可在触发当日先停新增支出，无需等待周会；恢复必须连续两周回到护栏内并经FP&A复核。"], 10)

# Sheet6 资源需求与退出条件
ws6 = wb.create_sheet("资源需求与退出条件")
title(ws6, f"{ENTITY} · 交付物05 资源需求、依赖、恢复与退出", 8)
res_rows = []
for aid in APPROVED_IDS:
    a = A[aid]
    res_rows.append([aid, a["owner"], a["cost"], a["evidence"],
                     {"A-01": "广告账户、否词与90日去重SQL", "A-02": "素材团队、替换组合库存", "A-03": "CRM授权、隐私复核", "A-06": "供应商、质量验证、入仓舱位"}[aid],
                     "触发止损当日停新增支出", "连续两周回到护栏内并经FP&A复核", "2025-12-31结项"])
res_rows.append(["合计", "FP&A负责人", F("=SUM(C4:C7)", PORT_COST), "E-01~E-12", "预算上限450,000.00元", "成本越线即冻结", "预算回线且复核通过", "不自动顺延"])
table(ws6, ["措施ID", "资源责任人", "资源成本CNY", "证据ID", "关键依赖", "触发动作", "恢复条件", "退出"], res_rows,
      fmts={3: CNY}, widths=[10, 18, 18, 20, 42, 36, 42, 22], bold_last=True)
exit_rows = [
    ["正常退出", "2025-12-31冲刺结束：实际值、假设、成本、止损/恢复记录齐备后结项归档"],
    ["提前退出A", "任一SW周累计销售或新客达成率低于当周验收线70.000000%，且成本超过当周上限：冻结未承诺支出"],
    ["提前退出B", "任一周预测期末毛利率低于33.500000%：停止A-01/A-03获客扩张，仅保留A-02/A-06毛利保护动作"],
    ["提前退出C", "SW4末组合净纠偏贡献仍为负：终止A-01/A-03，重新评审是否保留搜索小流量"],
    ["质量退出", "A-06破损率升幅>0.150000pct或单订单节省<1.20元：回退原包材并终止切换"],
    ["恢复", "措施级阈值连续两周恢复且FP&A确认无口径重述，方可恢复预算；新季度资源不自动顺延"],
]
for c, h in enumerate(["退出类型", "条件与动作"], 1):
    put(ws6, 12, c, h, bold=True, fill=HDR_FILL)
for r, row in enumerate(exit_rows, 13):
    put(ws6, r, 1, row[0])
    put(ws6, r, 2, row[1])
    ws6.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
notes(ws6, 21, ["退出不等于删除失败记录：实际值、假设差异、资源消耗、止损触发与恢复证据必须进入复盘归档。"], 8)

# Sheet7 审计勾稽
ws7 = wb.create_sheet("审计勾稽")
title(ws7, f"{ENTITY} · 交付物06 计数、勾稽与公式审计", 6)
audit_rows = [
    ["措施数", F("=COUNTA('机会量化与排序'!A4:A9)", 6), F(f"={sn('measure_count')}", 6), "项", F('=IF(B4=C4,"PASS","FAIL")', "PASS"), "A01"],
    ["批准措施", F("=COUNTIF('批准组合测算'!B4:B9,\"批准\")", 4), F(f"={sn('approved_count')}", 4), "项", F('=IF(B5=C5,"PASS","FAIL")', "PASS"), "A02"],
    ["否决措施", F("=COUNTIF('批准组合测算'!B4:B9,\"否决\")", 2), F(f"={sn('rejected_count')}", 2), "项", F('=IF(B6=C6,"PASS","FAIL")', "PASS"), "A03"],
    ["批准+否决", F("=B5+B6", 6), F("=B4", 6), "项", F('=IF(B7=C7,"PASS","FAIL")', "PASS"), "A04"],
    ["批准成本勾稽", F("='批准组合测算'!B14", PORT_COST), F("=SUM('机会量化与排序'!S4:S6)+'机会量化与排序'!S9", PORT_COST), "CNY", F('=IF(ABS(B8-C8)<0.000001,"PASS","FAIL")', "PASS"), "A05"],
    ["组合销售勾稽", F("='批准组合测算'!B18", PORT_SALES), F("='批准组合测算'!C4+'批准组合测算'!C5+'批准组合测算'!C6+'批准组合测算'!C9", PORT_SALES), "CNY", F('=IF(ABS(B9-C9)<0.000001,"PASS","FAIL")', "PASS"), "A06"],
    ["组合新客勾稽", F("='批准组合测算'!B19", PORT_NEW), F("='批准组合测算'!D4+'批准组合测算'!D5+'批准组合测算'!D6+'批准组合测算'!D9", PORT_NEW), "人", F('=IF(ABS(B10-C10)<0.000001,"PASS","FAIL")', "PASS"), "A07"],
    ["组合贡献勾稽", F("='批准组合测算'!B20", PORT_CONTRIB), F("='批准组合测算'!E4+'批准组合测算'!E5+'批准组合测算'!E6+'批准组合测算'!E9", PORT_CONTRIB), "CNY", F('=IF(ABS(B11-C11)<0.000001,"PASS","FAIL")', "PASS"), "A08"],
    ["透支系数", F("='回冲后缺口测算'!B42", PULL_COEF), D("0.86"), "比率", F('=IF(ABS(B12-C12)<0.000001,"PASS","FAIL")', "PASS"), "A09"],
    ["修正基线销售", F("='回冲后缺口测算'!B43", BASE_SALES_ADJ), F(f"={sn('base_sales_original')}*B12", BASE_SALES_ADJ), "CNY", F('=IF(ABS(B13-C13)<0.000001,"PASS","FAIL")', "PASS"), "A10"],
    ["累计调整净销售", F("='回冲后缺口测算'!B22", CUM_NET), D("20069850"), "CNY", F('=IF(ABS(B14-C14)<0.000001,"PASS","FAIL")', "PASS"), "A11"],
    ["累计调整贡献毛利", F("='回冲后缺口测算'!B23", CUM_GP), D("6539114.25"), "CNY", F('=IF(ABS(B15-C15)<0.000001,"PASS","FAIL")', "PASS"), "A12"],
    ["期末预测销售", F("='批准组合测算'!B29", FINAL_SALES), F("='回冲后缺口测算'!B49+'批准组合测算'!B18", FINAL_SALES), "CNY", F('=IF(ABS(B16-C16)<0.000001,"PASS","FAIL")', "PASS"), "A13"],
    ["期末预测毛利率", F("='批准组合测算'!B31", FINAL_MARGIN), F("='批准组合测算'!B30/'批准组合测算'!B29", FINAL_MARGIN), "比率", F('=IF(ABS(B17-C17)<0.000000000001,"PASS","FAIL")', "PASS"), "A14"],
    ["预算判定", F("='批准组合测算'!B14", PORT_COST), F(f"={sn('budget_cap')}", PORT_CAP), "CNY", F('=IF(B18<=C18,"PASS","FAIL")', "PASS"), "A15"],
]
table(ws7, ["审计项", "实算值", "期望值", "单位", "判定", "编号"], audit_rows,
      fmts={2: NUM6, 3: NUM6}, widths=[26, 24, 24, 12, 12, 10])
put(ws7, 21, 1, "总勾稽差")
put(ws7, 21, 2, F("=ABS(B8-C8)+ABS(B9-C9)+ABS(B10-C10)+ABS(B11-C11)+ABS(B13-C13)+ABS(B14-C14)+ABS(B15-C15)+ABS(B16-C16)", D("0")), fmt=NUM6)
notes(ws7, 23, ["审计快照为原始输入转录与有效观测筛选结果；异常外部扰动观测保留在附件02，不进入中位数。保存后递归重算公式并逐格比对OOXML缓存。"], 6)
# 输入快照
put(ws7, 25, 1, "输入快照", bold=True, fill=HDR_FILL)
put(ws7, 25, 2, "数值", bold=True, fill=HDR_FILL)
put(ws7, 25, 3, "格式/来源", bold=True, fill=HDR_FILL)
snapshot = [
    ("sprint_days", "冲刺天数", SPRINT_DAYS, INT, "附件01"),
    ("q4_sales_target", "Q4净销售目标", Q4_SALES_TARGET, CNY, "附件01"),
    ("q4_new_target", "Q4新客目标", Q4_NEW_TARGET, INT, "附件01"),
    ("margin_target", "目标贡献毛利率", MARGIN_TARGET, PCT, "附件01"),
    ("planned_sales_asof", "至11-11计划净销售", PLAN_ASOF_SALES, CNY, "附件01"),
    ("planned_new_asof", "至11-11计划新客", PLAN_ASOF_NEW, INT, "附件01"),
    ("base_sales_original", "原46天基线销售", BASE_SALES_ORIG, CNY, "附件02"),
    ("base_new_original", "原46天基线新客", BASE_NEW_ORIG, INT, "附件02"),
    ("baseline_margin_rate", "基线贡献毛利率", BASE_MARGIN_RATE, PCT, "附件02"),
    ("oct_net", "10月净销售", OCT_NET, CNY, "附件01"),
    ("oct_gp", "10月贡献毛利", OCT_GP, CNY, "附件01"),
    ("oct_new", "10月新客", OCT_NEW, INT, "附件01"),
]
for key, label, val, fmt, source in snapshot:
    pass
# 追加留存有效观测、权重与资源参数，顺序必须与SNAP_ROWS一致。
snapshot_values = {
    26: ("冲刺天数", SPRINT_DAYS, INT, "附件01"),
    27: ("Q4净销售目标", Q4_SALES_TARGET, CNY, "附件01"),
    28: ("Q4新客目标", Q4_NEW_TARGET, INT, "附件01"),
    29: ("目标贡献毛利率", MARGIN_TARGET, PCT, "附件01"),
    30: ("至11-11计划净销售", PLAN_ASOF_SALES, CNY, "附件01"),
    31: ("至11-11计划新客", PLAN_ASOF_NEW, INT, "附件01"),
    32: ("原46天基线销售", BASE_SALES_ORIG, CNY, "附件02"),
    33: ("原46天基线新客", BASE_NEW_ORIG, INT, "附件02"),
    34: ("基线贡献毛利率", BASE_MARGIN_RATE, PCT, "附件02"),
    35: ("10月净销售", OCT_NET, CNY, "附件01"),
    36: ("10月贡献毛利", OCT_GP, CNY, "附件01"),
    37: ("10月新客", OCT_NEW, INT, "附件01"),
    38: ("Amazon有效观测1", D("0.88"), PCT, "附件02"),
    39: ("Amazon有效观测2", D("0.89"), PCT, "附件02"),
    40: ("Amazon有效观测3", D("0.89"), PCT, "附件02"),
    41: ("Amazon有效观测4", D("0.91"), PCT, "附件02"),
    42: ("TikTok有效观测1", D("0.82"), PCT, "附件02"),
    43: ("TikTok有效观测2", D("0.82"), PCT, "附件02"),
    44: ("TikTok有效观测3", D("0.81"), PCT, "附件02"),
    45: ("TikTok有效观测4", D("0.83"), PCT, "附件02"),
    46: ("DTC有效观测1", D("0.87"), PCT, "附件02"),
    47: ("DTC有效观测2", D("0.86"), PCT, "附件02"),
    48: ("DTC有效观测3", D("0.88"), PCT, "附件02"),
    49: ("DTC有效观测4", D("0.87"), PCT, "附件02"),
    50: ("Amazon销售权重", CHANNEL_WEIGHTS["Amazon US"], PCT, "附件02"),
    51: ("TikTok销售权重", CHANNEL_WEIGHTS["TikTok Shop US"], PCT, "附件02"),
    52: ("DTC销售权重", CHANNEL_WEIGHTS["DTC独立站"], PCT, "附件02"),
    53: ("批准预算上限", PORT_CAP, CNY, "附件04"),
    54: ("组合毛利率护栏", D("0.335"), PCT, "附件04"),
    55: ("单措施毛利率底线", D("0.18"), PCT, "附件04"),
    56: ("冲刺期预测履约订单", D("27800"), INT, "附件03"),
    57: ("包装减重单位节省", D("1.35"), CNY, "附件03"),
    58: ("可覆盖订单比例", D("0.78"), PCT, "附件03"),
    59: ("可集拼箱数", D("420"), INT, "附件03"),
    60: ("单箱入仓节省", D("280"), CNY, "附件03"),
    61: ("验证与切换实施成本", D("38000"), CNY, "附件03"),
    62: ("渠道数", 3, INT, "附件01"),
    63: ("双11明细行数", 9, INT, "附件01"),
    64: ("冲刺周数", 7, INT, "附件02"),
    65: ("措施数", 6, INT, "GT构造"),
    66: ("批准措施数", 4, INT, "GT决策"),
    67: ("否决措施数", 2, INT, "GT决策"),
    68: ("证据索引行数", 12, INT, "附件05"),
}
for row in range(26, 69):
    label, val, fmt, source = snapshot_values[row]
    put(ws7, row, 1, label)
    put(ws7, row, 2, val, fmt=fmt)
    put(ws7, row, 3, source)
autowidth(ws7, [30, 24, 24, 12, 12, 10])
save_with_cache(wb, os.path.join(DEL, "2025年双11后Q4冲刺经营纠偏方案.xlsx"))

# ---------- 独立回读与原始输入复算 ----------
audits = {}
for folder in (ATT, DEL):
    for fn in sorted(os.listdir(folder)):
        if fn.endswith(".xlsx"):
            audits[fn] = excel_eval(os.path.join(folder, fn), repair=True)

independent = {
    "promo_gross": (PROMO_GROSS, sum(r["gross"] for r in PROMO)),
    "promo_final_return": (PROMO_FINAL_RET, sum(r["gross"] * r["rr"] for r in PROMO)),
    "promo_adjusted_net": (PROMO_ADJ_NET, sum(r["gross"] - r["gross"] * r["rr"] for r in PROMO)),
    "promo_adjusted_gp": (PROMO_ADJ_GP, sum((r["gross"] - r["gross"] * r["rr"]) * r["margin"] - r["gross"] * r["rr"] * r["reverse"] for r in PROMO)),
    "cumulative_net": (CUM_NET, OCT_NET + PROMO_ADJ_NET),
    "cumulative_margin": (CUM_MARGIN, CUM_GP / CUM_NET),
    "stage_sales_gap": (STAGE_SALES_GAP, PLAN_ASOF_SALES - CUM_NET),
    "pull_coefficient": (PULL_COEF, dec(q(COEF_UNROUNDED, "0.01"))),
    "baseline_adjusted_sales": (BASE_SALES_ADJ, BASE_SALES_ORIG * PULL_COEF),
    "pre_measure_sales_gap": (PRE_GAP_SALES, REM_TARGET_SALES - BASE_SALES_ADJ),
    "portfolio_sales": (PORT_SALES, A1_ADJ_SALES + A2_ADJ_SALES + A3_ADJ_SALES),
    "portfolio_new": (D(PORT_NEW), D(A1_ADJ_NEW + A2_ADJ_NEW + A3_ADJ_NEW)),
    "portfolio_contribution": (PORT_CONTRIB, A1_ADJ_CONTRIB + A2_ADJ_CONTRIB + A3_ADJ_CONTRIB + A6_ADJ_CONTRIB),
    "portfolio_cost": (PORT_COST, sum(A[x]["cost"] for x in APPROVED_IDS)),
    "portfolio_net": (PORT_NET, PORT_CONTRIB - PORT_COST),
    "final_margin": (FINAL_MARGIN, FINAL_GP / FINAL_SALES),
    "sales_gap_after": (SALES_GAP_AFTER, Q4_SALES_TARGET - FINAL_SALES),
    "new_gap_after": (D(NEW_GAP_AFTER), D(Q4_NEW_TARGET - FINAL_NEW)),
    "margin_amount_gap_after": (MARGIN_AMOUNT_GAP_AFTER, FINAL_SALES * MARGIN_TARGET - FINAL_GP),
    "alternative_margin": (ALT_FINAL_MARGIN, ALT_FINAL_GP / ALT_FINAL_SALES),
    "budget_headroom": (PORT_HEADROOM, PORT_CAP - PORT_COST),
    "reconciliation_diff": (D("0"), PORT_CONTRIB - (A1_ADJ_CONTRIB + A2_ADJ_CONTRIB + A3_ADJ_CONTRIB + A6_ADJ_CONTRIB)),
}
for name, (a, b) in independent.items():
    assert math.isclose(float(a), float(b), rel_tol=0, abs_tol=1e-7), (name, a, b)

stats = dict(
    tid=TID, as_of=ASOF, period=PERIOD, sprint=SPRINT, currency="CNY", entity=ENTITY,
    inputs=dict(oct=OCT, promo=PROMO, q4_sales_target=Q4_SALES_TARGET, q4_new_target=Q4_NEW_TARGET,
                margin_target=MARGIN_TARGET, plan_asof_sales=PLAN_ASOF_SALES, plan_asof_new=PLAN_ASOF_NEW,
                baseline_sales_original=BASE_SALES_ORIG, baseline_new_original=BASE_NEW_ORIG,
                baseline_margin_rate=BASE_MARGIN_RATE, pull_coefficient=PULL_COEF, portfolio_cap=PORT_CAP),
    metrics=dict(promo_gross=q2(PROMO_GROSS), promo_booked_return=q2(PROMO_BOOKED),
                 promo_final_return=q2(PROMO_FINAL_RET), reserve_delta=q2(PROMO_RESERVE_DELTA),
                 promo_adjusted_net=q2(PROMO_ADJ_NET), promo_adjusted_gp=q2(PROMO_ADJ_GP),
                 cumulative_net=q2(CUM_NET), cumulative_gp=q2(CUM_GP), cumulative_margin=q9(CUM_MARGIN),
                 cumulative_new=CUM_NEW, stage_sales_gap=q2(STAGE_SALES_GAP), stage_new_gap=STAGE_NEW_GAP,
                 stage_margin_gap=q9(STAGE_MARGIN_GAP), remaining_sales_target=q2(REM_TARGET_SALES),
                 remaining_new_target=REM_TARGET_NEW, coefficient_unrounded=q9(COEF_UNROUNDED),
                 pull_coefficient=PULL_COEF, baseline_adjusted_sales=q2(BASE_SALES_ADJ),
                 baseline_adjusted_new=BASE_NEW_ADJ, pre_gap_sales=q2(PRE_GAP_SALES), pre_gap_new=PRE_GAP_NEW,
                 baseline_final_margin=q9(BASE_FINAL_MARGIN), baseline_margin_amount_gap=q2(BASE_MARGIN_AMOUNT_GAP)),
    actions=[dict(id=a["id"], name=a["name"], impact=a["impact"], feasibility=a["feasibility"], score=a["score"],
                  rank=a["rank"], sales=q2(a["sales"]), new=a["new"], contribution=q2(a["contribution"]),
                  cost=q2(a["cost"]), net=q2(a["net"]), approved=a["id"] in APPROVED_IDS,
                  owner=a["owner"], evidence=a["evidence"]) for a in ACTIONS],
    portfolio=dict(sales=q2(PORT_SALES), new=PORT_NEW, contribution=q2(PORT_CONTRIB), cost=q2(PORT_COST),
                   net_value=q2(PORT_NET), roi=q9(PORT_ROI), budget_headroom=q2(PORT_HEADROOM),
                   final_sales=q2(FINAL_SALES), final_gp=q2(FINAL_GP), final_margin=q9(FINAL_MARGIN),
                   final_new=FINAL_NEW, sales_gap_after=q2(SALES_GAP_AFTER), new_gap_after=NEW_GAP_AFTER,
                   margin_gap_after=q9(MARGIN_GAP_AFTER), margin_amount_gap_after=q2(MARGIN_AMOUNT_GAP_AFTER),
                   sales_closure=q9(SALES_CLOSURE), new_closure=q9(NEW_CLOSURE),
                   margin_amount_closure=q9(MARGIN_AMOUNT_CLOSURE), margin_rate_closure=q9(MARGIN_RATE_CLOSURE)),
    alternative=dict(sales=q2(ALT_SALES), new=ALT_NEW, contribution=q2(ALT_CONTRIB), cost=q2(ALT_COST),
                     net_value=q2(ALT_NET), final_margin=q9(ALT_FINAL_MARGIN), final_new=ALT_FINAL_NEW,
                     margin_amount_gap=q2(ALT_MARGIN_AMOUNT_GAP), sales_gap=q2(ALT_SALES_GAP)),
    counts=dict(channels=3, promo_rows=len(PROMO), sprint_weeks=7, actions=len(ACTIONS),
                approved=len(APPROVED_IDS), rejected=len(REJECTED_IDS), milestones=7, sources=len(SOURCES),
                reconciliation_diff=0.0),
    formula_audit=audits,
    formula_totals=dict(files=len(audits), formulas=sum(x["formulas"] for x in audits.values()),
                        cached_pass=sum(x["cached_pass"] for x in audits.values()),
                        recursive_pass=sum(x["recursive_pass"] for x in audits.values()),
                        max_abs_error=max(x["max_abs_error"] for x in audits.values())),
    independent_checks={k: dict(expected=float(a), actual=float(b), pass_=math.isclose(float(a), float(b), rel_tol=0, abs_tol=1e-7)) for k, (a, b) in independent.items()},
)

class DecimalEncoder(json.JSONEncoder):
    def default(self, obj):
        if isinstance(obj, Decimal):
            return float(obj)
        return json.JSONEncoder.default(self, obj)

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1, cls=DecimalEncoder)

print("GEN_OK", stats["formula_totals"], "independent", len(independent))
print("KEY", money(CUM_NET), pct(CUM_MARGIN), money(PORT_SALES), PORT_NEW, money(PORT_COST), money(PORT_NET), pct(FINAL_MARGIN))
