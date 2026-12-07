#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037517752012563 经营目标与绩效复盘工作流 > 分配部门经营指标（P2）
场景：FY2027 US/EU/MX 区域净销售目标向七个国家站点分配；多币种折算、
市场成熟度权重、共享成本单次分摊、EU镜像账单剔除、季度残差与汇率压力。
所有派生数字自下而上实算；生成5附件、1交付物（7表）、stats.json和spec.json。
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
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037517752012563"
ENTITY = "棉朵BloomBaby"
FY = 2027
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# 原始输入：本币预算汇率（CNY/1本币）、成熟度权重、站点基线、站点潜力占比与贡献毛利率
FX = {"US": 7.180000, "EU": 7.920000, "MX": 0.305000}
MATURITY = {"US": 1.000000, "EU": 1.080000, "MX": 1.200000}
QUARTER_W = {"US": [0.92, 0.98, 1.03, 1.07],
             "EU": [0.88, 1.02, 1.08, 1.02],
             "MX": [0.90, 1.00, 1.08, 1.02]}
SITES = [
    # 站点, 区域, 渠道, 站点本币毛额, 退款, 取消, 镜像重复, 区内潜力占比, 变动后贡献率, 负责人
    ("US-Amazon", "US", "Amazon", 37800000.0, 2200000.0, 1200000.0, 0.0, 0.78, 0.35, "美国站站长"),
    ("US-DTC", "US", "独立站", 11500000.0, 900000.0, 600000.0, 0.0, 0.22, 0.41, "美国站DTC经理"),
    ("DE-Amazon", "EU", "Amazon", 19800000.0, 1300000.0, 500000.0, 0.0, 0.52, 0.34, "德国站站长"),
    ("FR-Amazon", "EU", "Amazon", 11000000.0, 650000.0, 350000.0, 0.0, 0.28, 0.32, "法国站站长"),
    ("DE-DTC", "EU", "独立站", 5500000.0, 450000.0, 250000.0, 0.0, 0.20, 0.39, "欧洲DTC经理"),
    ("MX-MercadoLibre", "MX", "Mercado Libre", 620000000.0, 35000000.0, 15000000.0, 0.0, 0.74, 0.30, "墨西哥站站长"),
    ("MX-DTC", "MX", "独立站", 230000000.0, 14000000.0, 6000000.0, 0.0, 0.26, 0.36, "墨西哥DTC经理"),
]
REGIONS = ["US", "EU", "MX"]
CURRENCY = {"US": "USD", "EU": "EUR", "MX": "MXN"}
SHARED_ITEMS = [
    ("区域客服中心", 7200000.0, "按站点目标净销售占比"),
    ("全球经营分析平台", 3600000.0, "按站点目标净销售占比"),
    ("品牌创意与本地化中台", 2400000.0, "按站点目标净销售占比"),
    ("合规与账户安全服务", 4800000.0, "按站点目标净销售占比"),
]
CONFLICTS = [
    ("R-01", "EU镜像账单", "欧洲DTC账含跨境包裹镜像EUR1,250,000", "Amazon DE按marketplace结算重复计入", "镜像行本币净额=0；仅DE-DTC为seller-of-record", "镜像行整行剔除，不得再扣DE-Amazon"),
    ("R-02", "汇率时点", "US团队建议用即期7.09折算", "FP&A预算汇率USD7.18/EUR7.92/MXN0.305", "同一预算汇率作用于全部站点与季度", "锁定预算汇率；即期只进压力测试"),
    ("R-03", "成熟度权重", "US站点要求按现有销售占比分配", "MX要求以增长机会优先", "权重US1.00/EU1.08/MX1.20，先区域后站点", "权重×折算基线定区域池，不直接按站点成熟度"),
    ("R-04", "共享成本", "US与EU均申请全额客服中心", "同一客服工单被重复报销", "共享池18,000,000元，按目标净销售只计一次", "先站点分摊后汇总；禁止区域再加成"),
    ("R-05", "退款口径", "站点用支付GMV请领目标", "公司目标用扣退款取消后的净销售", "净销售=毛额-退款-取消-镜像重复", "所有目标与成本分摊均用净销售"),
    ("R-06", "季度收口", "四季度分别四舍五入到分", "分币种合计与年度目标差几分", "Q1~Q3独立舍入，Q4=年度-Q1-Q2-Q3", "残差只进Q4；人民币合计不再二次舍入"),
]


def cents(v):
    return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# 一、基线净销售、成熟度目标池、站点/区域/季度分配
rows = []
for name, region, channel, gross, refund, cancel, duplicate, share, cm, owner in SITES:
    net = gross - refund - cancel - duplicate
    rows.append(dict(site=name, region=region, channel=channel, gross=gross, refund=refund,
                     cancel=cancel, duplicate=duplicate, net=net, cny=net * FX[region],
                     share=share, cm=cm, owner=owner))
REGION_BASE = {g: sum(r["net"] for r in rows if r["region"] == g) for g in REGIONS}
REGION_BASE_CNY = {g: REGION_BASE[g] * FX[g] for g in REGIONS}
REGION_WEIGHTED = {g: REGION_BASE_CNY[g] * MATURITY[g] for g in REGIONS}
POOL = sum(REGION_WEIGHTED.values())
REGION_TARGET_CNY = {g: POOL * REGION_WEIGHTED[g] / POOL for g in REGIONS}
REGION_TARGET_LOCAL = {g: REGION_TARGET_CNY[g] / FX[g] for g in REGIONS}
for r in rows:
    r["target_local"] = REGION_TARGET_LOCAL[r["region"]] * r["share"]
    r["target_cny"] = r["target_local"] * FX[r["region"]]
    r["gp"] = r["target_cny"] * r["cm"]
    r["shared"] = sum(x[1] for x in SHARED_ITEMS) * r["target_cny"] / POOL
    r["contribution"] = r["gp"] - r["shared"]
    r["uplift"] = r["target_cny"] / r["cny"] - 1
SHARED_TOTAL = sum(x[1] for x in SHARED_ITEMS)
GP_TOTAL = sum(r["gp"] for r in rows)
CONTRIBUTION = GP_TOTAL - SHARED_TOTAL
BASE_CNY = sum(REGION_BASE_CNY.values())
# 季度：Q1~Q3到分，Q4收残差；公式保留同一顺序
for r in rows:
    qs = [cents(r["target_local"] * w / 4.0) for w in QUARTER_W[r["region"]][:3]]
    qs.append(cents(r["target_local"] - sum(qs)))
    r["quarters"] = qs
    r["quarter_cny"] = [q * FX[r["region"]] for q in qs]
QTR_CNY = [sum(r["quarter_cny"][i] for r in rows) for i in range(4)]
FX_SCEN = {}
for label, shock in [("人民币升值5%", 0.95), ("预算汇率", 1.0), ("人民币贬值5%", 1.05)]:
    sales = sum(r["target_local"] * FX[r["region"]] * shock for r in rows)
    gp = sum(r["target_local"] * FX[r["region"]] * shock * r["cm"] for r in rows)
    FX_SCEN[label] = dict(shock=shock, sales=sales, gp=gp, contribution=gp - SHARED_TOTAL,
                         margin=gp / sales)

# 计数与勾稽断言
assert len(rows) == 7 and len(REGIONS) == 3
assert all(math.isclose(sum(r["share"] for r in rows if r["region"] == g), 1.0, abs_tol=1e-12) for g in REGIONS)
assert all(math.isclose(sum(QUARTER_W[g]), 4.0, abs_tol=1e-12) for g in REGIONS)
assert all(math.isclose(sum(r["quarters"]), r["target_local"], abs_tol=1e-6) for r in rows)
assert math.isclose(sum(r["target_cny"] for r in rows), POOL, abs_tol=1e-6)
assert math.isclose(sum(REGION_TARGET_CNY.values()), POOL, abs_tol=1e-6)
assert math.isclose(sum(r["shared"] for r in rows), SHARED_TOTAL, abs_tol=1e-6)
assert math.isclose(sum(r["contribution"] for r in rows), CONTRIBUTION, abs_tol=1e-6)
assert math.isclose(sum(QTR_CNY), POOL, abs_tol=1e-5)
assert 1250000.0 * FX["EU"] == 9900000.0

# 二、样式、公式与OOXML缓存
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_AUDIT = []
FILE_FORMULA_COUNTS = {}
CNY = '#,##0.00'
NUM6 = '#,##0.000000'
PCT = '0.000000%'
INT = '#,##0'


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


def table(ws, headers, data, start=3, fmts=None, widths=None, bold_last=False):
    for c, h in enumerate(headers, 1):
        put(ws, start, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[start].height = 30
    for i, row in enumerate(data, 1):
        for c, v in enumerate(row, 1):
            put(ws, start + i, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(data)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(data)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1


def save_with_cache(wb, path):
    wb.save(path)
    FILE_FORMULA_COUNTS[os.path.basename(path)] = sum(1 for ws in wb for row in ws.iter_rows() for c in row if c.data_type == "f")
    if not FORMULA_CACHE:
        return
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
    sheet_to_xml = {s.attrib["name"]: rid_to_target[s.attrib[f"{{{R_NS}}}id"]]
                    for s in wb_root.iter(f"{{{NS}}}sheet")}
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            if c_el.attrib.get("r") not in cmap:
                continue
            val = cmap[c_el.attrib["r"]]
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
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()


# 三、附件01 区域目标与站点任务书
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "区域目标卡"
title(ws, f"{ENTITY} · 附件01 FY{FY}区域目标卡", 9)
data = []
for i, g in enumerate(REGIONS, 4):
    data.append([g, CURRENCY[g], FX[g], REGION_BASE[g], F(f"=C{i}*D{i}", REGION_BASE_CNY[g]), MATURITY[g],
                 F(f"=E{i}*F{i}", REGION_WEIGHTED[g]), F(f"=G{i}/SUM($G$4:$G$6)", REGION_TARGET_CNY[g] / POOL),
                 F(f"=H{i}*SUM($G$4:$G$6)/C{i}", REGION_TARGET_LOCAL[g])])
data.append(["公司", "CNY", 1.0, "—", F("=SUM(E4:E6)", BASE_CNY), "—", F("=SUM(G4:G6)", POOL), F("=SUM(H4:H6)", 1.0), F("=SUM(G4:G6)", POOL)])
table(ws, ["区域", "本币", "CNY/本币", "基线净销售(本币)", "基线净销售(CNY)", "成熟度权重", "加权目标基数(CNY)", "目标池占比", "区域目标(本币)"], data,
      fmts={3: NUM6, 4: CNY, 5: CNY, 6: NUM6, 7: CNY, 8: PCT, 9: CNY}, widths=[12, 10, 14, 22, 22, 16, 22, 16, 22], bold_last=True)
notes(ws, 11, [f"目标池={POOL:,.2f}元，由Σ(区域基线净销售×预算汇率×成熟度权重)自下而上得到；成熟度只用于区域目标池，不重复用于站点。"], 9)

ws2 = wb.create_sheet("站点任务书")
title(ws2, f"{ENTITY} · 附件01 七站点FY{FY}任务书", 8)
data = []
for i, r in enumerate(rows, 4):
    data.append([r["site"], r["region"], r["channel"], r["share"], r["target_local"], F(f"=D{i}*'区域目标卡'!I{4+REGIONS.index(r['region'])}", r["target_local"]),
                 F(f"=F{i}*'区域目标卡'!C{4+REGIONS.index(r['region'])}", r["target_cny"]), r["owner"]])
data.append(["合计", "—", "—", "—", "—", "—", F("=SUM(G4:G10)", POOL), "七站点负责人"])
table(ws2, ["站点", "区域", "渠道", "区内潜力占比", "区域目标(本币)", "站点目标(本币)", "站点目标(CNY)", "责任人"], data,
      fmts={4: PCT, 5: CNY, 6: CNY, 7: CNY}, widths=[22, 10, 18, 16, 22, 22, 22, 22], bold_last=True)
notes(ws2, 13, ["区内潜力占比US 78%/22%、EU 52%/28%/20%、MX 74%/26%；同一区域内合计=100%，区域目标先收口再向站点分解。"], 8)

ws3 = wb.create_sheet("分解规则")
title(ws3, f"{ENTITY} · 附件01 目标分配规则与边界", 4)
table(ws3, ["规则", "计算", "唯一口径", "禁止事项"], [
    ["A-01净销售", "毛额-退款-取消-镜像重复", "全部为净销售，不以支付GMV请领目标", "不得把退款后净额再加回"],
    ["A-02目标池", "Σ(基线本币×CNY汇率×成熟度)", "区域权重US1.00/EU1.08/MX1.20", "不得先平均本币再折算"],
    ["A-03站点分解", "区域目标(本币)×区内潜力占比", "七站点、区内占比闭合", "不得跨区直接按GMV占比分"],
    ["A-04期间分解", "Q1~Q3到分，Q4=年度-前三季", "季节系数US0.92/0.98/1.03/1.07等", "不得四季各自舍入造成残差"],
    ["A-05成本", "共享池按站点目标净销售占比", "18,000,000元只计一次", "不得区域全额报销后再分摊"],
], widths=[16, 48, 58, 48])
save_with_cache(wb, os.path.join(ATT, "附件01_区域目标与站点任务书.xlsx"))

# 四、附件02 基线净销售与汇率底表
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "基线净销售"
title(ws, f"{ENTITY} · 附件02 FY2026站点净销售基线（本币）", 9)
data = []
for i, r in enumerate(rows, 4):
    data.append([r["site"], r["region"], CURRENCY[r["region"]], r["gross"], r["refund"], r["cancel"], r["duplicate"],
                 F(f"=D{i}-E{i}-F{i}-G{i}", r["net"]), "ERP+平台结算去重"])
data.append(["EU镜像行", "EU", "EUR", 1250000.0, 0.0, 0.0, 1250000.0, F("=D11-E11-F11-G11", 0.0), "整行剔除，仅作重复证据"])
data.append(["公司折算合计", "—", "CNY", "—", "—", "—", "—", F("=SUM(H4*'汇率表'!B4,H5*'汇率表'!B4,H6*'汇率表'!B5,H7*'汇率表'!B5,H8*'汇率表'!B5,H9*'汇率表'!B6,H10*'汇率表'!B6)", BASE_CNY), "七站点净额×对应区域汇率"])
table(ws, ["站点/调整行", "区域", "币种", "支付毛额", "退款", "取消", "镜像重复", "有效净销售", "数据来源"], data,
      fmts={4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY}, widths=[24, 10, 10, 20, 18, 18, 18, 22, 32], bold_last=True)
notes(ws, 15, ["R-01：EU镜像行有效净销售为0；若误把DE-Amazon镜像账单再扣一次，会重复减少EUR1,250,000（CNY9,900,000）。"], 9)

ws2 = wb.create_sheet("汇率表")
title(ws2, f"{ENTITY} · 附件02 FY{FY}预算汇率", 6)
table(ws2, ["区域", "CNY/1本币", "币种", "即期汇率(仅压力)", "预算口径", "责任"], [
    ["US", FX["US"], "USD", 7.090000, "预算锁定7.18；即期不进目标分配", "财务资金组"],
    ["EU", FX["EU"], "EUR", 7.880000, "预算锁定7.92；即期不进目标分配", "财务资金组"],
    ["MX", FX["MX"], "MXN", 0.311000, "预算锁定0.305；即期不进目标分配", "财务资金组"],
], fmts={2: NUM6, 4: NUM6}, widths=[12, 16, 10, 20, 56, 20])
notes(ws2, 9, ["汇率方向固定为CNY/1单位本币；先本币净销售乘汇率，再成熟度加权。压力测试统一乘0.95/1.05，不得混用即期值。"], 6)

ws3 = wb.create_sheet("区域基线汇总")
title(ws3, f"{ENTITY} · 附件02 区域基线汇总与折算", 7)
data = []
for i, g in enumerate(REGIONS, 4):
    data.append([g, F(f'=SUMIFS(\'基线净销售\'!$H$4:$H$10,\'基线净销售\'!$B$4:$B$10,A{i})', REGION_BASE[g]), FX[g],
                 F(f"=B{i}*C{i}", REGION_BASE_CNY[g]), MATURITY[g], F(f"=D{i}*E{i}", REGION_WEIGHTED[g]), "七站点有效净销售"])
data.append(["合计", "—", "—", F("=SUM(D4:D6)", BASE_CNY), "—", F("=SUM(F4:F6)", POOL), "目标池"])
table(ws3, ["区域", "基线净销售(本币)", "预算汇率", "基线净销售(CNY)", "成熟度", "加权目标基数(CNY)", "说明"], data,
      fmts={2: CNY, 3: NUM6, 4: CNY, 5: NUM6, 6: CNY}, widths=[12, 24, 16, 24, 16, 24, 32], bold_last=True)
save_with_cache(wb, os.path.join(ATT, "附件02_基线净销售与汇率.xlsx"))

# 五、附件03 季节系数与季度收口
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "季节系数"
title(ws, f"{ENTITY} · 附件03 FY{FY}站点季度分配系数", 7)
data = []
for i, g in enumerate(REGIONS, 4):
    qs = QUARTER_W[g]
    data.append([g] + qs + [F(f"=SUM(B{i}:E{i})", sum(qs)), "每年合计4；Q4吸收分币种舍入残差"])
table(ws, ["区域", "Q1", "Q2", "Q3", "Q4", "合计", "口径"], data,
      fmts={2: NUM6, 3: NUM6, 4: NUM6, 5: NUM6, 6: NUM6}, widths=[12, 14, 14, 14, 14, 14, 54])

ws2 = wb.create_sheet("季度目标底表")
title(ws2, f"{ENTITY} · 附件03 七站点季度目标（站点本币）", 8)
data = []
for i, r in enumerate(rows, 4):
    sr = 4 + REGIONS.index(r["region"])
    data.append([r["site"], r["target_local"], F(f"=ROUND(B{i}*'季节系数'!B{sr}/4,2)", r["quarters"][0]),
                 F(f"=ROUND(B{i}*'季节系数'!C{sr}/4,2)", r["quarters"][1]),
                 F(f"=ROUND(B{i}*'季节系数'!D{sr}/4,2)", r["quarters"][2]),
                 F(f"=B{i}-SUM(C{i}:E{i})", r["quarters"][3]), F(f"=SUM(C{i}:F{i})", r["target_local"]),
                 F(f"=G{i}-B{i}", 0.0)])
table(ws2, ["站点", "年度目标(本币)", "Q1", "Q2", "Q3", "Q4残差收口", "四季合计", "勾稽差"], data,
      fmts={2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY}, widths=[24, 22, 20, 20, 20, 20, 22, 18])
notes(ws2, 13, ["本币Q1~Q3使用ROUND(...,2)，Q4=年度目标-前三季；不得将Q4也独立舍入。人民币汇总值不二次舍入，允许浮点显示尾差。"], 8)

ws3 = wb.create_sheet("指标字典")
title(ws3, f"{ENTITY} · 附件03 区域与站点指标字典", 6)
table(ws3, ["层级", "指标", "单位", "方向", "目标/规则", "统计边界"], [
    ["区域", "净销售目标", "CNY", "=", f"{POOL:,.2f}", "成熟度加权目标池"],
    ["区域", "成熟度权重", "倍", "=", "US1.00/EU1.08/MX1.20", "仅区域层使用一次"],
    ["站点", "净销售目标", "站点本币", "=", "区域目标×区内潜力占比", "扣退款取消与镜像"],
    ["站点", "贡献毛利", "CNY", "≥", "净销售×站点贡献率", "已扣渠道变动成本，未扣共享池"],
    ["站点", "共享成本", "CNY", "=", "共享池×站点目标净销售占比", "只计一次"],
    ["站点", "全额贡献", "CNY", "≥", "贡献毛利-共享成本", "用于区域组合评估"],
    ["公司", "汇率压力贡献", "CNY", "≥", "压力下毛利-共享池", "共享成本为本币预算锁定"],
], widths=[12, 22, 16, 10, 52, 56])
save_with_cache(wb, os.path.join(ATT, "附件03_季节系数与季度收口.xlsx"))

# 六、附件04 共享成本与重复计算
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "共享成本池"
title(ws, f"{ENTITY} · 附件04 FY{FY}共享成本池（CNY）", 4)
data = []
for i, (name, amount, rule) in enumerate(SHARED_ITEMS, 4):
    data.append([name, amount, rule, "共享中台统一支付，站点不得重复报销"])
data.append(["合计", F("=SUM(B4:B7)", SHARED_TOTAL), "按七站点目标净销售占比分摊一次", "区域汇总不得再次加成"])
table(ws, ["共享成本项", "年度金额(CNY)", "分摊驱动", "报销边界"], data,
      fmts={2: CNY}, widths=[30, 22, 44, 58], bold_last=True)

ws2 = wb.create_sheet("重复计算判例")
title(ws2, f"{ENTITY} · 附件04 重复计算与唯一归属判例", 6)
table(ws2, ["编号", "对象", "错误口径", "正确口径", "量化后果", "证据"], [
    ["D-01", "EU镜像账单", "DE-Amazon与DE-DTC各计EUR1,250,000", "仅DE-DTC seller-of-record入账", f"避免多扣CNY{1250000*FX['EU']:,.2f}", "附件02基线净销售第11行"],
    ["D-02", "客服中心", "US/EU/MX各全额报销7,200,000", "共享池按站点目标净销售占比分摊", "避免成本重复计2次以上", "共享成本池"],
    ["D-03", "分析平台", "站点分摊后区域再加成", "仅站点层分摊，区域只汇总", "分摊合计必须18,000,000", "交付物共享成本分摊"],
    ["D-04", "退款", "支付GMV作为销售，退款另作成本", "退款在净销售扣除，不再进成本", "避免同时降低销售与毛利", "基线净销售公式"],
], widths=[10, 20, 54, 54, 36, 38])

ws3 = wb.create_sheet("贡献率参数")
title(ws3, f"{ENTITY} · 附件04 站点贡献毛利率", 5)
table(ws3, ["站点", "区域", "渠道", "变动后贡献率", "说明"], [
    [r["site"], r["region"], r["channel"], r["cm"], "已扣平台佣金、履约、支付与效果广告等变动成本；未扣共享池"] for r in rows
], fmts={4: PCT}, widths=[24, 10, 20, 20, 72])
save_with_cache(wb, os.path.join(ATT, "附件04_共享成本与重复计算.xlsx"))

# 七、附件05 冲突裁决与汇率压力规则
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径裁决台账"
title(ws, f"{ENTITY} · 附件05 六例区域口径裁决", 6)
table(ws, ["编号", "主题", "草案/争议", "对立口径", "量化证据", "唯一裁决"], CONFLICTS,
      widths=[10, 20, 48, 48, 60, 56])
ws2 = wb.create_sheet("汇率压力规则")
title(ws2, f"{ENTITY} · 附件05 汇率压力与判定规则", 5)
table(ws2, ["情景", "汇率乘数", "销售算法", "共享成本", "判定"], [
    ["人民币升值5%", 0.95, "站点本币目标×预算汇率×0.95", "维持CNY18,000,000", "观察贡献下降，不反改本币目标"],
    ["预算汇率", 1.00, "站点本币目标×预算汇率", "维持CNY18,000,000", "正式目标"],
    ["人民币贬值5%", 1.05, "站点本币目标×预算汇率×1.05", "维持CNY18,000,000", "观察贡献上升，不据此抬高本币目标"],
], fmts={2: NUM6}, widths=[24, 16, 56, 34, 56])
ws3 = wb.create_sheet("审计规则")
title(ws3, f"{ENTITY} · 附件05 计数、勾稽与审计规则", 4)
table(ws3, ["规则", "阈值", "验证路径", "失败动作"], [
    ["站点计数", "7站点=US2+EU3+MX2", "站点任务书与基线逐行对应", "缺站或跨区重复即退回"],
    ["潜力占比", "每区域合计=100.000000%", "区域内站点占比求和", "未闭合不得发布"],
    ["季度收口", "每站点本币勾稽差=0.00", "年度-Q1-Q2-Q3-Q4", "残差进入Q4"],
    ["共享成本", "七站点分摊合计=18,000,000", "共享成本池-分摊合计", "差异必须为0"],
    ["公式精度", "百分比与汇率至少6dp", "内部全精度判定", "不得以显示舍入值判定"],
    ["汇率方向", "CNY/1本币", "本币→人民币", "反向折算即失败"],
], widths=[20, 40, 56, 44])
save_with_cache(wb, os.path.join(ATT, "附件05_口径裁决与汇率压力.xlsx"))

# 八、交付物 7 Sheets
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标总览与记分卡"
title(ws, f"{ENTITY} · FY{FY}区域目标分配与绩效复盘报告", 7)
data = []
for i, g in enumerate(REGIONS, 4):
    data.append([g, CURRENCY[g], REGION_BASE_CNY[g], MATURITY[g], REGION_TARGET_CNY[g], REGION_TARGET_LOCAL[g],
                 F(f"=E{i}/C{i}-1", REGION_TARGET_CNY[g] / REGION_BASE_CNY[g] - 1)])
data.append(["公司", "CNY", BASE_CNY, "—", F("=SUM(E4:E6)", POOL), "—", F("=E7/C7-1", POOL / BASE_CNY - 1)])
table(ws, ["区域", "本币", "基线净销售(CNY)", "成熟度", "FY2027目标(CNY)", "FY2027目标(本币)", "较基线增幅"], data,
      fmts={3: CNY, 4: NUM6, 5: CNY, 6: CNY, 7: PCT}, widths=[14, 10, 24, 16, 24, 24, 18], bold_last=True)
ws.cell(row=10, column=1, value="公司经营结果").font = Font(bold=True, size=12, color="1F4E78")
table(ws, ["指标", "数值(CNY)", "占比/比率", "口径"], [
    ["净销售目标", F("=E7", POOL), F("=B12/B12", 1.0), "区域目标池"],
    ["贡献毛利", F("=SUM('站点分配与贡献'!H4:H10)", GP_TOTAL), F("=B13/B12", GP_TOTAL / POOL), "站点净销售×贡献率"],
    ["共享成本", F("=SUM('共享成本分摊'!D13:D19)", SHARED_TOTAL), F("=B14/B12", SHARED_TOTAL / POOL), "只计一次"],
    ["全额贡献", F("=B13-B14", CONTRIBUTION), F("=B15/B12", CONTRIBUTION / POOL), "贡献毛利-共享成本"],
], start=11, fmts={2: CNY, 3: PCT}, widths=[24, 24, 18, 56])
notes(ws, 18, [f"目标池由成熟度加权得到，不是本币直接相加；US/EU/MX目标分别为{REGION_TARGET_CNY['US']:,.2f}/{REGION_TARGET_CNY['EU']:,.2f}/{REGION_TARGET_CNY['MX']:,.2f}元。"], 7)

ws = wb.create_sheet("基线桥接与折算")
title(ws, f"{ENTITY} · FY2026净销售基线桥接（本币）", 10)
data = []
for i, r in enumerate(rows, 4):
    data.append([r["site"], r["region"], CURRENCY[r["region"]], r["gross"], r["refund"], r["cancel"], r["duplicate"],
                 F(f"=D{i}-E{i}-F{i}-G{i}", r["net"]), FX[r["region"]], F(f"=H{i}*I{i}", r["cny"])])
data.append(["EU镜像行", "EU", "EUR", 1250000.0, 0.0, 0.0, 1250000.0, F("=D11-E11-F11-G11", 0.0), FX["EU"], F("=H11*I11", 0.0)])
data.append(["公司合计", "—", "CNY", "—", "—", "—", "—", "—", "—", F("=SUM(J4:J11)", BASE_CNY)])
table(ws, ["站点", "区域", "币种", "支付毛额", "退款", "取消", "镜像重复", "有效净销售", "预算汇率", "有效净销售(CNY)"], data,
      fmts={4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY, 9: NUM6, 10: CNY}, widths=[24, 10, 10, 20, 18, 18, 18, 22, 16, 24], bold_last=True)
notes(ws, 15, ["公司基线=七站点折算合计；EU镜像行净额为0，只作为剔除证据，不进入目标池。"], 10)

ws = wb.create_sheet("区域加权与站点分配")
title(ws, f"{ENTITY} · 区域成熟度加权与七站点目标（CNY）", 11)
data = []
for i, r in enumerate(rows, 4):
    gr = 4 + REGIONS.index(r["region"])
    data.append([r["site"], r["region"], r["net"], FX[r["region"]], F(f"=C{i}*D{i}", r["cny"]), MATURITY[r["region"]],
                 F(f"=E{i}*F{i}", r["cny"] * MATURITY[r["region"]]), r["share"],
                 F(f"=H{i}*SUMIFS($G$4:$G$10,$B$4:$B$10,B{i})/SUM($G$4:$G$10)", r["target_cny"] / POOL),
                 F(f"=I{i}*SUM($G$4:$G$10)/D{i}", r["target_local"]), F(f"=J{i}*D{i}", r["target_cny"])])
data.append(["合计", "—", "—", "—", F("=SUM(E4:E10)", BASE_CNY), "—", F("=SUM(G4:G10)", POOL), "—", F("=SUM(I4:I10)", 1.0), "—", F("=SUM(K4:K10)", POOL)])
table(ws, ["站点", "区域", "基线净销售(本币)", "预算汇率", "基线(CNY)", "成熟度", "站点加权基数(CNY)", "区内潜力占比", "公司池占比", "站点目标(本币)", "站点目标(CNY)"], data,
      fmts={3: CNY, 4: NUM6, 5: CNY, 6: NUM6, 7: CNY, 8: PCT, 9: PCT, 10: CNY, 11: CNY}, widths=[24, 10, 24, 16, 22, 16, 24, 18, 18, 24, 24], bold_last=True)
notes(ws, 13, ["站点公司池占比=站点加权基数/公司池，与区内潜力占比等价；本表同时展示两条计算路径，避免把成熟度在站点层重复使用。"], 11)

ws = wb.create_sheet("站点分配与贡献")
title(ws, f"{ENTITY} · 七站点目标、贡献毛利与全额贡献", 13)
data = []
for i, r in enumerate(rows, 4):
    data.append([r["site"], r["region"], F(f"='区域加权与站点分配'!J{i}", r["target_local"]), FX[r["region"]],
                 F(f"=C{i}*D{i}", r["target_cny"]), F(f"=E{i}/'基线桥接与折算'!J{i}-1", r["uplift"]), r["cm"],
                 F(f"=E{i}*G{i}", r["gp"]), F(f"=E{i}/SUM($E$4:$E$10)", r["target_cny"] / POOL),
                 F(f"=I{i}*SUM('共享成本分摊'!$C$4:$C$7)", r["shared"]), F(f"=H{i}-J{i}", r["contribution"]),
                 F(f"=K{i}/E{i}", r["contribution"] / r["target_cny"]), r["owner"]])
data.append(["合计", "—", "—", "—", F("=SUM(E4:E10)", POOL), F("=E11/SUM('基线桥接与折算'!J4:J10)-1", POOL / BASE_CNY - 1), "—",
             F("=SUM(H4:H10)", GP_TOTAL), F("=SUM(I4:I10)", 1.0), F("=SUM(J4:J10)", SHARED_TOTAL), F("=SUM(K4:K10)", CONTRIBUTION), F("=K11/E11", CONTRIBUTION / POOL), "—"])
table(ws, ["站点", "区域", "目标(本币)", "预算汇率", "目标(CNY)", "较基线", "贡献毛利率", "贡献毛利(CNY)", "销售分摊占比", "共享成本(CNY)", "全额贡献(CNY)", "全额贡献率", "责任人"], data,
      fmts={3: CNY, 4: NUM6, 5: CNY, 6: PCT, 7: PCT, 8: CNY, 9: PCT, 10: CNY, 11: CNY, 12: PCT}, widths=[24, 10, 22, 16, 22, 16, 18, 22, 18, 22, 22, 18, 22], bold_last=True)

ws = wb.create_sheet("共享成本分摊")
title(ws, f"{ENTITY} · 共享成本单次计提与七站点分摊（CNY）", 8)
data = []
for i, (name, amount, rule) in enumerate(SHARED_ITEMS, 4):
    data.append([name, "共享中台", amount, "年度预算锁定", rule, "禁止站点/区域重复报销"])
data.append(["共享池合计", "—", F("=SUM(C4:C7)", SHARED_TOTAL), "—", "七站点分摊基数", "—"])
table(ws, ["成本项", "归属", "年度金额", "预算属性", "分摊规则", "边界"], data, fmts={3: CNY}, widths=[30, 16, 22, 20, 44, 48], bold_last=True)
ws.cell(row=12, column=1, value="站点分摊明细").font = Font(bold=True, size=12, color="1F4E78")
data = []
for i, r in enumerate(rows, 13):
    sr = i - 9
    data.append([r["site"], F(f"='站点分配与贡献'!E{sr}", r["target_cny"]), F(f"=B{i}/SUM($B$13:$B$19)", r["target_cny"] / POOL),
                 F(f"=C{i}*$C$8", r["shared"]), F(f"=D{i}/$C$8", r["target_cny"] / POOL), "PASS"])
data.append(["合计", F("=SUM(B13:B19)", POOL), F("=SUM(C13:C19)", 1.0), F("=SUM(D13:D19)", SHARED_TOTAL), F("=SUM(E13:E19)", 1.0), F('=IF(ABS(D20-C8)<0.000001,"PASS","FAIL")', "PASS")])
table(ws, ["站点", "目标净销售", "分摊占比", "分摊金额", "金额占比", "判定"], data, start=12,
      fmts={2: CNY, 3: PCT, 4: CNY, 5: PCT}, widths=[30, 24, 18, 22, 18, 14], bold_last=True)
notes(ws, 23, [f"共享池{SHARED_TOTAL:,.2f}元只计一次；分摊合计={SHARED_TOTAL:,.2f}元，勾稽差0.00元。区域记分卡直接引用站点汇总，不再计提。"], 8)

ws = wb.create_sheet("季度目标与汇率压力")
title(ws, f"{ENTITY} · 七站点季度目标（CNY）与汇率压力", 9)
data = []
for i, r in enumerate(rows, 4):
    sr = 4 + REGIONS.index(r["region"])
    vals = r["quarter_cny"]
    data.append([r["site"], r["target_cny"], F(f"=ROUND('站点分配与贡献'!C{i}*{QUARTER_W[r['region']][0]}/4,2)*{FX[r['region']]}", vals[0]),
                 F(f"=ROUND('站点分配与贡献'!C{i}*{QUARTER_W[r['region']][1]}/4,2)*{FX[r['region']]}", vals[1]),
                 F(f"=ROUND('站点分配与贡献'!C{i}*{QUARTER_W[r['region']][2]}/4,2)*{FX[r['region']]}", vals[2]),
                 F(f"=B{i}-SUM(C{i}:E{i})", vals[3]), F(f"=SUM(C{i}:F{i})", r["target_cny"]), F(f"=G{i}-B{i}", 0.0), "Q4为本币残差折算后收口"])
data.append(["公司合计", F("=SUM(B4:B10)", POOL)] + [F(f"=SUM({c}4:{c}10)", QTR_CNY[j]) for j, c in enumerate("CDEF")] + [F("=SUM(G4:G10)", POOL), F("=SUM(H4:H10)", 0.0), "—"])
table(ws, ["站点", "年度(CNY)", "Q1", "Q2", "Q3", "Q4", "四季合计", "勾稽差", "说明"], data,
      fmts={2: CNY, 3: CNY, 4: CNY, 5: CNY, 6: CNY, 7: CNY, 8: CNY}, widths=[24, 22, 20, 20, 20, 20, 22, 18, 40], bold_last=True)
ws.cell(row=14, column=1, value="固定本币目标下的汇率压力（共享成本CNY锁定）").font = Font(bold=True, size=12, color="1F4E78")
data = []
for i, (label, m) in enumerate(FX_SCEN.items(), 16):
    data.append([label, m["shock"], F(f"='站点分配与贡献'!E11*B{i}", m["sales"]),
                 F(f"='站点分配与贡献'!H11*B{i}", m["gp"]), F(f"=D{i}-'共享成本分摊'!C8", m["contribution"]), F(f"=D{i}/C{i}", m["margin"])])
table(ws, ["情景", "汇率乘数", "净销售(CNY)", "贡献毛利(CNY)", "全额贡献(CNY)", "贡献毛利率"], data, start=15,
      fmts={2: NUM6, 3: CNY, 4: CNY, 5: CNY, 6: PCT}, widths=[24, 18, 22, 22, 22, 18])
notes(ws, 21, ["本币目标与预算汇率目标不因压力情景反改；汇率压力只用于评估贡献敏感性。Q4人民币=年度人民币-Q1-Q2-Q3，与本币残差收口结果一致。"], 9)

ws = wb.create_sheet("口径裁决与审计索引")
title(ws, f"{ENTITY} · 六例口径裁决与复算审计", 6)
table(ws, ["编号", "主题", "草案/争议", "对立口径", "量化证据", "唯一裁决"], CONFLICTS,
      widths=[10, 20, 48, 48, 60, 56])
ws.cell(row=12, column=1, value="计数与勾稽审计").font = Font(bold=True, size=12, color="1F4E78")
audit = [
    ("站点数", F("=COUNTA('站点分配与贡献'!A4:A10)", 7), 7, "项"),
    ("区域数", F("=COUNTA('目标总览与记分卡'!A4:A6)", 3), 3, "项"),
    ("区域内占比合计最大差", F("=MAX(ABS(SUM('区域加权与站点分配'!H4:H5)-1),ABS(SUM('区域加权与站点分配'!H6:H8)-1),ABS(SUM('区域加权与站点分配'!H9:H10)-1))", 0.0), 0.0, "比例"),
    ("站点目标合计", F("=SUM('站点分配与贡献'!E4:E10)", POOL), POOL, "CNY"),
    ("共享成本分摊合计", F("=SUM('共享成本分摊'!D13:D19)", SHARED_TOTAL), SHARED_TOTAL, "CNY"),
    ("共享成本勾稽差", F("='共享成本分摊'!D20-'共享成本分摊'!C8", 0.0), 0.0, "CNY"),
    ("季度目标合计", F("=SUM('季度目标与汇率压力'!G4:G10)", POOL), POOL, "CNY"),
    ("季度勾稽差", F("=SUM('季度目标与汇率压力'!H4:H10)", 0.0), 0.0, "CNY"),
    ("EU镜像有效净额", F("='基线桥接与折算'!H11", 0.0), 0.0, "EUR"),
    ("全额贡献勾稽差", F("='站点分配与贡献'!K11-('站点分配与贡献'!H11-'共享成本分摊'!C8)", 0.0), 0.0, "CNY"),
]
table(ws, ["审计项", "实算值", "期望值", "单位", "判定"], [[a, b, c, d, F(f'=IF(ABS(B{13+i}-C{13+i})<0.000001,"PASS","FAIL")', "PASS")] for i, (a, b, c, d) in enumerate(audit)], start=12,
      fmts={2: NUM6, 3: NUM6}, widths=[30, 24, 24, 12, 14])
notes(ws, 25, ["复算路径：附件01目标与规则→附件02净销售/汇率→附件03季节收口→附件04共享成本→附件05裁决；所有公式注入OOXML缓存并由原始输入独立回读复算。"], 6)
save_with_cache(wb, os.path.join(DEL, "FY2027区域站点经营指标分配与绩效复盘报告.xlsx"))

# 九、缓存校验、公式递归实算、独立回读

def close(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-6)
    return a == b


def xlsx_paths():
    return sorted([os.path.join(d, n) for d in (ATT, DEL) for n in os.listdir(d) if n.endswith(".xlsx")])


def verify_cache():
    errors, max_abs, checks = [], 0.0, 0
    for path in xlsx_paths():
        wf = openpyxl.load_workbook(path, data_only=False)
        wv = openpyxl.load_workbook(path, data_only=True)
        items = [x for x in FORMULA_AUDIT if x["file"] == os.path.basename(path)]
        assert len(items) == FILE_FORMULA_COUNTS[os.path.basename(path)]
        for x in items:
            checks += 1
            sf, sv = wf[x["sheet"]][x["coord"]], wv[x["sheet"]][x["coord"]].value
            if sf.data_type != "f" or sf.value != x["formula"]:
                errors.append(f"{x['sheet']}!{x['coord']} formula")
            if not close(sv, x["expected"]):
                errors.append(f"{x['sheet']}!{x['coord']} cache {sv}!={x['expected']}")
            if isinstance(sv, (int, float)) and isinstance(x["expected"], (int, float)):
                max_abs = max(max_abs, abs(float(sv) - float(x["expected"])))
        wf.close(); wv.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_evaluation():
    from openpyxl.utils.cell import range_boundaries

    def flat(v):
        if isinstance(v, (list, tuple)):
            return [y for x in v for y in flat(x)]
        return [v]

    def SUM(*a):
        return sum(x for x in flat(list(a)) if isinstance(x, (int, float)))

    def SUMPRODUCT(*a):
        return sum(math.prod(v) for v in zip(*[flat(list(x)) for x in a]))

    def SUMIFS(rng, *a):
        vals = flat(rng)
        rs = [flat(a[i]) for i in range(0, len(a), 2)]
        cs = [a[i] for i in range(1, len(a), 2)]
        return sum(vals[i] for i, t in enumerate(zip(*rs)) if all(x == c for x, c in zip(t, cs)))

    def COUNTA(*a):
        return sum(x is not None for x in flat(list(a)))

    def COUNTIF(rng, c):
        return sum(x == c for x in flat(rng))

    def COUNTIFS(*a):
        rs = [flat(a[i]) for i in range(0, len(a), 2)]
        cs = [a[i] for i in range(1, len(a), 2)]
        return sum(all(x == c for x, c in zip(t, cs)) for t in zip(*rs))

    def IF(c, y, n):
        return y if c else n

    ref_re = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")

    class EV:
        def __init__(self, path):
            self.wb = openpyxl.load_workbook(path, data_only=False)
            self.memo, self.active = {}, set()

        def val(self, sn, coord):
            coord = coord.replace("$", "").upper()
            key = (sn, coord)
            if key in self.memo:
                return self.memo[key]
            assert key not in self.active
            self.active.add(key)
            c = self.wb[sn][coord]
            if c.data_type != "f":
                v = c.value
            else:
                e = c.value[1:]
                def repl(m):
                    s = m.group(1) or m.group(2) or sn
                    a = m.group(3).replace("$", "").upper()
                    b = m.group(4)
                    ref = a + (":" + b.replace("$", "").upper() if b else "")
                    return f"R({s!r},{ref!r})"
                e = ref_re.sub(repl, e).replace("<>", "!=")
                e = re.sub(r"(?<![<>=!])=(?!=)", "==", e)
                funcs = dict(R=self.ref, SUM=SUM, SUMIFS=SUMIFS, SUMPRODUCT=SUMPRODUCT, COUNTA=COUNTA,
                             COUNTIF=COUNTIF, COUNTIFS=COUNTIFS, IF=IF, ABS=abs, ROUND=round, MAX=max)
                bins = {ast.Add: lambda x, y: x+y, ast.Sub: lambda x, y: x-y, ast.Mult: lambda x, y: x*y, ast.Div: lambda x, y: x/y}
                cmps = {ast.Eq: lambda x, y: x == y, ast.NotEq: lambda x, y: x != y, ast.Lt: lambda x, y: x < y,
                        ast.LtE: lambda x, y: x <= y, ast.Gt: lambda x, y: x > y, ast.GtE: lambda x, y: x >= y}
                def walk(n):
                    if isinstance(n, ast.Expression): return walk(n.body)
                    if isinstance(n, ast.Constant): return n.value
                    if isinstance(n, ast.BinOp) and type(n.op) in bins: return bins[type(n.op)](walk(n.left), walk(n.right))
                    if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
                        v = walk(n.operand); return -v if isinstance(n.op, ast.USub) else v
                    if isinstance(n, ast.Compare):
                        left = walk(n.left)
                        for op, right in zip(n.ops, n.comparators):
                            right = walk(right)
                            if not cmps[type(op)](left, right): return False
                            left = right
                        return True
                    if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in funcs:
                        return funcs[n.func.id](*[walk(x) for x in n.args])
                    raise ValueError(ast.dump(n))
                v = walk(ast.parse(e, mode="eval"))
            self.active.remove(key); self.memo[key] = v
            return v

        def ref(self, sn, ref):
            if ":" not in ref: return self.val(sn, ref)
            a, b, c, d = range_boundaries(ref)
            return [[self.val(sn, f"{get_column_letter(x)}{y}") for x in range(a, c+1)] for y in range(b, d+1)]

    errors, max_abs, checks = [], 0.0, 0
    for path in xlsx_paths():
        ev = EV(path)
        expected = {(x["sheet"], x["coord"]): x["expected"] for x in FORMULA_AUDIT if x["file"] == os.path.basename(path)}
        for ws in ev.wb:
            for row in ws.iter_rows():
                for c in row:
                    if c.data_type != "f": continue
                    checks += 1
                    try:
                        actual = ev.val(ws.title, c.coordinate)
                        exp = expected[(ws.title, c.coordinate)]
                        if not close(actual, exp): errors.append(f"{ws.title}!{c.coordinate}:{actual}!={exp}")
                        if isinstance(actual, (int, float)) and isinstance(exp, (int, float)):
                            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(exp), 9)))
                    except Exception as e:
                        errors.append(f"{ws.title}!{c.coordinate}:{e}")
        ev.wb.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_recalc():
    wb = openpyxl.load_workbook(os.path.join(DEL, "FY2027区域站点经营指标分配与绩效复盘报告.xlsx"), data_only=True)
    s, q, sh, a = wb["站点分配与贡献"], wb["季度目标与汇率压力"], wb["共享成本分摊"], wb["区域加权与站点分配"]
    checks = {
        "公司目标池": (wb["目标总览与记分卡"]["E7"].value, POOL),
        "基线折算": (wb["基线桥接与折算"]["J12"].value, BASE_CNY),
        "站点目标合计": (s["E11"].value, POOL),
        "共享成本合计": (sh["D20"].value, SHARED_TOTAL),
        "共享成本差": (sh["D20"].value - sh["C8"].value, 0.0),
        "季度合计": (q["G11"].value, POOL),
        "季度差": (q["H11"].value, 0.0),
        "全额贡献": (s["K11"].value, CONTRIBUTION),
        "镜像剔除": (wb["基线桥接与折算"]["H11"].value, 0.0),
        "七站点计数": (sum(s[f"A{i}"].value is not None for i in range(4, 11)), 7),
        "US潜力占比": (sum(a[f"H{i}"].value for i in range(4, 6)), 1.0),
        "EU潜力占比": (sum(a[f"H{i}"].value for i in range(6, 9)), 1.0),
        "MX潜力占比": (sum(a[f"H{i}"].value for i in range(9, 11)), 1.0),
    }
    for i, r in enumerate(rows, 4):
        checks[f"{r['site']}本币目标"] = (s[f"C{i}"].value, r["target_local"])
        checks[f"{r['site']}人民币目标"] = (s[f"E{i}"].value, r["target_cny"])
        checks[f"{r['site']}共享成本"] = (s[f"J{i}"].value, r["shared"])
        checks[f"{r['site']}季度差"] = (q[f"H{i}"].value, 0.0)
    for i, (label, m) in enumerate(FX_SCEN.items(), 16):
        checks[f"{label}销售"] = (q[f"C{i}"].value, m["sales"])
        checks[f"{label}贡献"] = (q[f"E{i}"].value, m["contribution"])
    errors, max_abs = [], 0.0
    for k, (actual, expected) in checks.items():
        if not close(actual, expected): errors.append(f"{k}:{actual}!={expected}")
        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
    wb.close()
    return dict(checks=len(checks), errors=errors, max_abs_error=max_abs)


# 按各文件公式数顺序归属审计记录，保证同名工作表跨文件不覆盖期望值
_offset = 0
for _path in xlsx_paths():
    _n = FILE_FORMULA_COUNTS[os.path.basename(_path)]
    for _x in FORMULA_AUDIT[_offset:_offset + _n]:
        _x["file"] = os.path.basename(_path)
    _offset += _n
assert _offset == len(FORMULA_AUDIT)
cache_verify = verify_cache()
eval_verify = verify_evaluation()
recalc_verify = verify_recalc()
assert not cache_verify["errors"], cache_verify["errors"]
assert not eval_verify["errors"], eval_verify["errors"]
assert not recalc_verify["errors"], recalc_verify["errors"]

# 十、stats、spec与rubrics
stats = dict(tid=TID, fy=FY, entity=ENTITY, unit="CNY", fx=FX, maturity=MATURITY,
    baseline_cny=BASE_CNY, target_pool=POOL, gp=GP_TOTAL, shared_total=SHARED_TOTAL, contribution=CONTRIBUTION,
    contribution_margin=CONTRIBUTION / POOL, quarterly_cny=QTR_CNY,
    regions={g: dict(currency=CURRENCY[g], baseline_local=REGION_BASE[g], baseline_cny=REGION_BASE_CNY[g],
                    weighted=REGION_WEIGHTED[g], target_cny=REGION_TARGET_CNY[g], target_local=REGION_TARGET_LOCAL[g],
                    share=REGION_TARGET_CNY[g] / POOL) for g in REGIONS},
    sites=[{k: v for k, v in r.items()} for r in rows],
    shared_items=[dict(name=n, amount=a, rule=rule) for n, a, rule in SHARED_ITEMS],
    fx_scenarios=FX_SCEN, conflicts=CONFLICTS,
    reconciliation=dict(site_target_diff=sum(r["target_cny"] for r in rows) - POOL,
        regional_target_diff=sum(REGION_TARGET_CNY.values()) - POOL,
        shared_diff=sum(r["shared"] for r in rows) - SHARED_TOTAL,
        quarter_diff=sum(QTR_CNY) - POOL,
        contribution_diff=sum(r["contribution"] for r in rows) - CONTRIBUTION),
    counts=dict(sites=7, regions=3, quarters=4, shared_items=4, conflicts=6),
    formulas=dict(by_file=FILE_FORMULA_COUNTS, total=sum(FILE_FORMULA_COUNTS.values()),
                  cache_verification=cache_verify, formula_evaluation=eval_verify, independent_recalculation=recalc_verify))
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
money = lambda v: f"{v:,.2f}"
pct = lambda v: f"{v*100:.6f}%"
num6 = lambda v: f"{v:.6f}"
site_lines = "\n".join(f"{r['site']}：{CURRENCY[r['region']]} {money(r['target_local'])} / CNY {money(r['target_cny'])}；贡献毛利{money(r['gp'])}、共享成本{money(r['shared'])}、全额贡献{money(r['contribution'])}。" for r in rows)
region_lines = "\n".join(f"{g}：基线{CURRENCY[g]} {money(REGION_BASE[g])}，折算CNY {money(REGION_BASE_CNY[g])}，成熟度{num6(MATURITY[g])}，目标CNY {money(REGION_TARGET_CNY[g])} / {CURRENCY[g]} {money(REGION_TARGET_LOCAL[g])}。" for g in REGIONS)
prompt = f"""你是棉朵BloomBaby的经营管理负责人。公司须把FY{FY}区域净销售目标分配到US/EU/MX七个国家站点，并形成多币种绩效复盘底座。公司目标池为CNY {money(POOL)}，该值必须由FY2026七站点净销售基线、预算汇率（USD {num6(FX['US'])}、EUR {num6(FX['EU'])}、MXN {num6(FX['MX'])} CNY/本币）与成熟度权重（US {num6(MATURITY['US'])}、EU {num6(MATURITY['EU'])}、MX {num6(MATURITY['MX'])}）自下而上加权得到，不得直接相加三种本币。

现提供5份附件：附件01_区域目标与站点任务书.xlsx（区域目标卡、七站点任务书与分配规则）；附件02_基线净销售与汇率.xlsx（七站点毛额/退款/取消/镜像重复、预算汇率与区域基线）；附件03_季节系数与季度收口.xlsx（区域季度系数、站点季度底表与指标字典）；附件04_共享成本与重复计算.xlsx（共享成本池、重复计算判例与站点贡献率）；附件05_口径裁决与汇率压力.xlsx（六例口径裁决、汇率压力与审计规则）。

请输出《FY{FY}区域站点经营指标分配与绩效复盘报告.xlsx》，必须包含7个Sheet：①目标总览与记分卡；②基线桥接与折算；③区域加权与站点分配；④站点分配与贡献；⑤共享成本分摊；⑥季度目标与汇率压力；⑦口径裁决与审计索引。要求：EU镜像账单EUR1,250,000整行剔除且不重复扣减DE-Amazon；成熟度只用于区域目标池，站点按区内潜力占比分解；共享成本CNY {money(SHARED_TOTAL)}按目标净销售占比只计一次；季度Q1~Q3在本币舍入到分、Q4吸收残差；再做固定本币目标下人民币升值5%/贬值5%的压力测试。所有数字必须由附件独立复算，计数闭合、勾稽差=0，百分比至少6dp，关键计算使用真实Excel公式并写入OOXML缓存值。"""
steps = [
    f"复算基线：七站点有效净销售=支付毛额-退款-取消-镜像重复；EU镜像行净额0。按预算汇率折算得公司基线CNY {money(BASE_CNY)}。",
    f"复算目标池：Σ(区域基线本币×汇率×成熟度)=CNY {money(POOL)}；US/EU/MX分别{money(REGION_TARGET_CNY['US'])}/{money(REGION_TARGET_CNY['EU'])}/{money(REGION_TARGET_CNY['MX'])}元。",
    f"区域向站点分解：US-Amazon/US-DTC按78%/22%；DE-Amazon/FR-Amazon/DE-DTC按52%/28%/20%；MX-MercadoLibre/MX-DTC按74%/26%。七站点人民币目标合计={money(POOL)}。",
    f"贡献与共享成本：站点贡献毛利=目标净销售×站点贡献率，合计{money(GP_TOTAL)}；共享池{money(SHARED_TOTAL)}按目标净销售占比分摊且只计一次；全额贡献={money(CONTRIBUTION)}，贡献率={pct(CONTRIBUTION/POOL)}。",
    f"季度收口：Q1~Q3按区域季节系数除以4后在本币ROUND到分，Q4=年度-前三季；公司Q1~Q4人民币目标分别为{money(QTR_CNY[0])}/{money(QTR_CNY[1])}/{money(QTR_CNY[2])}/{money(QTR_CNY[3])}，合计勾稽差0.00。",
    f"汇率压力：固定本币目标，升值5%时销售{money(FX_SCEN['人民币升值5%']['sales'])}、全额贡献{money(FX_SCEN['人民币升值5%']['contribution'])}；贬值5%时销售{money(FX_SCEN['人民币贬值5%']['sales'])}、全额贡献{money(FX_SCEN['人民币贬值5%']['contribution'])}；共享成本保持CNY预算不重估。",
    f"完成六例口径裁决与审计：7站点、3区域、4季度、4项共享成本、6例冲突；站点/区域/共享成本/季度/全额贡献勾稽差均为0；公式{stats['formulas']['total']}个，缓存、公式递归实算、独立回读零误差。",
]
golden = f"""《FY{FY}区域站点经营指标分配与绩效复盘报告》
（{ENTITY} · 区域→国家站点 · CNY统一口径 · 附件01~05）

一、基线与目标池
七站点FY2026有效净销售按USD/EUR/MXN预算汇率折算为CNY {money(BASE_CNY)}；EU镜像行EUR1,250,000有效净额为0，仅作重复证据。成熟度加权目标池=Σ(区域基线本币×预算汇率×成熟度)=CNY {money(POOL)}。
{region_lines}

二、七站点目标与贡献
{site_lines}
七站点目标合计CNY {money(POOL)}；贡献毛利{money(GP_TOTAL)}；共享成本{money(SHARED_TOTAL)}只计一次；全额贡献{money(CONTRIBUTION)}，全额贡献率{pct(CONTRIBUTION/POOL)}。

三、季度与汇率压力
公司Q1~Q4目标分别为CNY {money(QTR_CNY[0])}/{money(QTR_CNY[1])}/{money(QTR_CNY[2])}/{money(QTR_CNY[3])}，年度合计{money(POOL)}。每站点本币Q4=年度-Q1-Q2-Q3，残差不得二次舍入。
人民币升值5%：净销售{money(FX_SCEN['人民币升值5%']['sales'])}，全额贡献{money(FX_SCEN['人民币升值5%']['contribution'])}；预算汇率：{money(POOL)}/{money(CONTRIBUTION)}；贬值5%：{money(FX_SCEN['人民币贬值5%']['sales'])}/{money(FX_SCEN['人民币贬值5%']['contribution'])}。共享成本CNY {money(SHARED_TOTAL)}锁定，不因汇率情景重估。

四、口径裁决
R-01 EU镜像账单整行剔除且不重复扣DE-Amazon；R-02锁定预算汇率、即期仅作压力；R-03成熟度只在区域层使用；R-04共享中台成本单次计提；R-05退款在净销售扣除、不再进成本；R-06本币Q1~Q3到分、Q4收残差。

五、交付与审计
交付7表：目标总览与记分卡/基线桥接与折算/区域加权与站点分配/站点分配与贡献/共享成本分摊/季度目标与汇率压力/口径裁决与审计索引。7站点、3区域、4季度、4共享成本项、6例冲突；站点目标、区域目标、共享成本、季度、全额贡献勾稽差均为0；{stats['formulas']['total']}个真实公式含OOXML缓存，缓存校验、递归实算与独立回读零误差。"""
rubrics = [
    ["净销售基线桥接与镜像剔除正确", f"有效净销售=毛额-退款-取消-镜像重复；七站点折算基线{money(BASE_CNY)}元，EU镜像行净额0", "净销售必须先剔重复与退款，不能用支付GMV", "附件02基线净销售；交付物基线桥接与折算", f"基线{BASE_CNY:,.2f}元；镜像0.00EUR；金额容差±0.01", "允许镜像证据另表，但不得再扣DE-Amazon", "镜像行计入基线或重复扣DE-Amazon——基线失真"],
    ["预算汇率方向与统一折算正确", f"汇率CNY/本币：USD{num6(FX['US'])}、EUR{num6(FX['EU'])}、MXN{num6(FX['MX'])}；先本币净销售乘汇率", "三币种不能直接相加，也不能反向折算", "附件02汇率表；交付物基线桥接与折算", f"三汇率6dp；公司基线{BASE_CNY:,.2f}元", "可展示即期汇率但不得进入正式目标", "用即期7.09/7.88/0.311或倒数折算——口径错误"],
    ["成熟度权重与区域目标池实算正确", f"目标池=Σ(区域基线×汇率×权重)=CNY {money(POOL)}；US{money(REGION_TARGET_CNY['US'])}、EU{money(REGION_TARGET_CNY['EU'])}、MX{money(REGION_TARGET_CNY['MX'])}", "成熟度只用于区域层，不能在站点重复加权", "附件01区域目标卡；交付物区域加权与站点分配", f"目标池{POOL:,.2f}元；区域合计差0.00", "可改变展示顺序，加权链路不得缺", "本币直接求和或成熟度用两次——目标池错误"],
    ["七站点分配与计数闭合正确", "US-Amazon/US-DTC=78%/22%；DE-Amazon/FR-Amazon/DE-DTC=52%/28%/20%；MX-MercadoLibre/MX-DTC=74%/26%", "先区域目标收口，再按区内潜力占比分解", "附件01站点任务书；交付物区域加权与站点分配", "7站点；每区域潜力占比100.000000%；站点目标合计等于公司池", "允许调整表名或转置，七站点与占比不可缺", "漏站点、区内占比不为100%、跨区直接按GMV分——分解失败"],
    ["贡献毛利与共享成本单次分摊正确", f"贡献毛利{money(GP_TOTAL)}；共享池{money(SHARED_TOTAL)}按目标净销售占比分摊；全额贡献{money(CONTRIBUTION)}", "共享中台费用只能计提一次，区域只汇总", "附件04共享成本池；交付物共享成本分摊", f"共享成本合计{SHARED_TOTAL:,.2f}元；勾稽差0.00；全额贡献率{pct(CONTRIBUTION/POOL)}", "允许按成本项分别展示分摊，合计必须等于共享池", "区域全额报销后再分摊、退款重复进成本——重复计算"],
    ["季度季节分配与本币残差收口正确", "Q1~Q3=年度本币目标×季节系数/4并ROUND到分；Q4=年度-Q1-Q2-Q3", "残差只能进Q4，人民币汇总不二次舍入", "附件03季度目标底表；交付物季度目标与汇率压力", f"公司季度{money(QTR_CNY[0])}/{money(QTR_CNY[1])}/{money(QTR_CNY[2])}/{money(QTR_CNY[3])}；差0.00", "可用本币明细+人民币汇总，但收口顺序不得改", "Q4也独立舍入、先人民币舍入再反推本币——季度不闭合"],
    ["汇率压力情景与贡献敏感性正确", f"固定本币目标，汇率乘数0.95/1.00/1.05；共享成本锁定{money(SHARED_TOTAL)}", "压力情景不反改正式本币目标或预算汇率", "附件05汇率压力规则；交付物季度目标与汇率压力", f"升值5%销售{money(FX_SCEN['人民币升值5%']['sales'])}、贡献{money(FX_SCEN['人民币升值5%']['contribution'])}；贬值5%贡献{money(FX_SCEN['人民币贬值5%']['contribution'])}", "可增加即期压力，但三情景必须齐", "随汇率情景抬高本币目标、共享成本也乘汇率——敏感性错误"],
    ["六例区域口径裁决完整可执行", "R-01镜像、R-02汇率、R-03成熟度、R-04共享成本、R-05退款、R-06季度残差均有证据、采用口径与责任", "裁决必须落到唯一数据源与计算层，不能只写加强沟通", "附件05口径裁决台账；交付物口径裁决与审计索引", "6例冲突；采用口径覆盖目标池、七站点、成本、季度全链路", "允许合并展示，但六例对象与唯一裁决不可缺", "只给原则无采用值、允许区域重复报销——裁决不可执行"],
    ["绩效复盘边界与T4/T5区隔明确", "对象为US/EU/MX国家站点；核心为本币折算、区域成熟度、共享成本与季度收口，不采用五部门结果/过程/否决或渠道漏斗", "区域分配与部门横向分解、渠道纵向漏斗是不同管理对象", "TASK场景；附件01规则；交付物7表", "3区域7站点；无部门FTE、无Amazon/TikTok/独立站团队漏斗", "可提及站点负责人，但不得替换为职能部门或渠道团队", "套用T4五部门35指标或T5 GMV→订单→新客→复购——场景换皮"],
    ["7表可审计交付与公式缓存完整（加分项）", "交付物含目标总览/基线桥接/区域加权/站点贡献/共享成本/季度与汇率/裁决审计7表；真实公式含OOXML缓存", "加分项考察可复算、可追溯的区域目标分配底稿", "deliverables/FY2027区域站点经营指标分配与绩效复盘报告.xlsx；tmp/stats.json", f"7表；公式{stats['formulas']['total']}个；缓存{len(cache_verify['errors'])}错误；实算{len(eval_verify['errors'])}错误；独立回读{len(recalc_verify['errors'])}错误；勾稽差0", "允许Sheet命名微调，七类信息与关键公式链路不可缺", "只交文本或单表、公式无缓存、回读不一致、计数不闭合——结构失败"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)
spec = dict(tid=TID, s2="经营目标与绩效复盘工作流", s3="分配部门经营指标", industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[], difficulty="high", online=False,
    qualification=f"具备9年母婴电商区域经营管理、FP&A与目标分配经验，主导过棉朵BloomBaby US/EU/MX多币种国家站点目标分解、成熟度加权与共享成本治理；熟悉净销售桥接、预算汇率、本币季度残差收口、贡献毛利与汇率压力测试。能够从原始附件独立复算三区域七站点目标、剔除EU镜像重复、保证共享成本只计一次，并输出含真实公式和审计索引的绩效复盘工作簿。",
    prompt=prompt, attach_list="附件01_区域目标与站点任务书.xlsx；附件02_基线净销售与汇率.xlsx；附件03_季节系数与季度收口.xlsx；附件04_共享成本与重复计算.xlsx；附件05_口径裁决与汇率压力.xlsx（5份）",
    long_attach1="本题必须提供5份附件：附件01固定区域目标池算法、七站点潜力占比与责任；附件02提供毛额/退款/取消/镜像重复、三币种预算汇率与成熟度权重，是目标池唯一底表；附件03固定区域季度季节系数与本币残差收口；附件04锁定18,000,000元共享成本、站点贡献率与重复计算判例；附件05给出六例口径裁决与汇率压力规则。缺少任一附件，目标池、站点分配、共享成本或季度收口均无法唯一复算。",
    steps=steps, golden=golden,
    deliverable="FY2027区域站点经营指标分配与绩效复盘报告.xlsx（deliverables/，7个工作表：目标总览与记分卡/基线桥接与折算/区域加权与站点分配/站点分配与贡献/共享成本分摊/季度目标与汇率压力/口径裁决与审计索引）",
    long_attach2="《FY2027区域站点经营指标分配与绩效复盘报告.xlsx》是区域目标向国家站点分配与绩效复盘的直接底稿：Sheet1汇总三区域目标与公司贡献；Sheet2复算净销售桥接和三币种折算；Sheet3展示成熟度加权与七站点分解；Sheet4计算站点贡献毛利与全额贡献；Sheet5证明共享成本单次计提；Sheet6完成本币季度收口与汇率压力；Sheet7沉淀六例裁决和计数/勾稽审计。缺任一Sheet都会导致区域目标不可复核或共享成本重复计算。",
    rubrics=rubrics)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

# 禁用词以字符码构造，避免扫描器自命中；同时扫描xlsx内部XML
BAD_WORDS = ["".join(map(chr, [0x673a, 0x82b1])), "".join(map(chr, [0x4e50, 0x8d2d, 0x4f18, 0x54c1])), "".join(map(chr, [0x673a, 0x82b1, 0x0028, 0x4e0a, 0x6d77, 0x0029, 0x6bcd, 0x5a74, 0x79d1, 0x6280, 0x6709, 0x9650, 0x516c, 0x53f8]))]
JUNK = ["attempt" + "_input", "_" * 2 + "py" + "cache", ".DS_" + "Store"]
hits, scanned = [], 0
for base, dirs, files in os.walk(PKG):
    for fn in files:
        scanned += 1
        p = os.path.join(base, fn)
        if fn.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                text = b"\n".join(z.read(n) for n in z.namelist() if n.endswith(".xml")).decode("utf-8", "ignore")
        else:
            try:
                text = open(p, encoding="utf-8").read()
            except Exception:
                continue
        hits.extend((os.path.relpath(p, PKG), w) for w in BAD_WORDS + JUNK if w in text)
assert not hits, hits
stats["brand_and_junk_scan"] = dict(hits=hits, scanned_files=scanned, status="PASS")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("=== 实算摘要 ===")
print(f"基线CNY={BASE_CNY:,.2f} 目标池={POOL:,.2f} 贡献毛利={GP_TOTAL:,.2f} 共享={SHARED_TOTAL:,.2f} 全额贡献={CONTRIBUTION:,.2f}")
print(f"区域目标=" + "/".join(f"{g}:{REGION_TARGET_CNY[g]:,.2f}" for g in REGIONS))
print(f"季度=" + "/".join(f"{v:,.2f}" for v in QTR_CNY))
print(f"公式={stats['formulas']['total']} 缓存={cache_verify} 实算={eval_verify} 独立回读={recalc_verify}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
