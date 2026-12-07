#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037483141615403 智能补货工作流 > 核验补货约束条件（P2，meta_hit=false，wave_81 T3）
场景：棉朵BloomBaby 补货候选单约束核验——40 行候选补货行（SKU×仓×供应商），
      逐行核验 MOQ、箱规取整、供应商周产能、仓库可用库位、效期覆盖、
      品类采购预算与供应商现金占用，输出通过/需调整/阻断三类清单，
      需调整行给出批准数量，阻断行给出原因与替代供应商建议。
核验口径（附件05规范）：
  - 资源超限时同组各行按统一核减系数等比削减（系数=上限÷组内申请合计，封顶1）；
  - 综合系数=产能/库位/预算/现金四系数最小值；核减后数量=申请数量×综合系数；
  - 核减后数量向下取整至箱规整数倍；结果低于MOQ判阻断；
  - 申请数量<MOQ的行：按申请口径复核补足MOQ后是否超各组上限，
    可行判需调整（批准=MOQ），不可行判阻断；
  - 效期覆盖（批次效期-到货日）<要求覆盖天数判阻断，给出替代供应商建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json
"""
import json
import math
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037483141615403"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 11, 6)          # 核验基准日
ORDER_START = date(2026, 11, 16)       # 候选行到货窗口起
ORDER_END = date(2026, 11, 21)
PERIOD_TXT = "2026-11-16至2026-11-21"

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有包同构）
# ============================================================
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
VOL4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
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
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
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
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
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
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = v
    cmap = {}
    wanted = set(expected)
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        fval = fmap.get(key)
        cval = cmap.get(key)
        if not isinstance(fval, str) or not fval.startswith("="):
            errors.append(f"{key[0]}!{key[1]} 未保留公式: {fval!r}")
            continue
        sheet, coord = key
        if exp == "" and cval in (None, ""):
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、主数据：SKU / 仓库 / 供应商 / 约束参数
# ============================================================
# SKU: code, name, cat_code, cat_name, box(件/箱), moq(件), std_price(元/件),
#      vol(m3/件), shelf_life(天), req_cover(要求覆盖天数)
CATS = [
    ("DAIRY", "奶粉"), ("DIAPER", "纸尿裤"), ("WIPES", "湿巾"), ("CARE", "洗护"),
    ("FEED", "喂养用品"), ("SLEEP", "寝居用品"), ("TOY", "益智玩具"),
]
CAT_NAME = dict(CATS)
CAT_ORDER = [c[0] for c in CATS]

SKUS = [
    ("SKU-D01", "金装幼儿配方奶粉3段800g罐", "DAIRY", 12, 48, 258.00, 0.0058, 720, 75),
    ("SKU-D02", "有机婴幼儿配方奶粉1段900g罐", "DAIRY", 6, 24, 318.00, 0.0062, 540, 75),
    ("SKU-D03", "羊奶粉3段300g×8袋", "DAIRY", 8, 32, 186.00, 0.0039, 365, 60),
    ("SKU-P01", "超薄纸尿裤XL码40片×4包", "DIAPER", 4, 16, 168.00, 0.0041, 1095, 90),
    ("SKU-P02", "纯棉亲肤纸尿裤L码36片×4包", "DIAPER", 4, 16, 196.00, 0.0043, 1095, 90),
    ("SKU-P03", "学步裤XXL码26片×6包", "DIAPER", 6, 24, 152.00, 0.0040, 730, 90),
    ("SKU-W01", "水润婴儿湿巾80抽×6包", "WIPES", 6, 24, 58.00, 0.0017, 540, 45),
    ("SKU-W02", "加厚干湿两用巾120抽×4包", "WIPES", 4, 16, 46.00, 0.0019, 365, 45),
    ("SKU-W03", "口手专用湿巾30ml×10片×8包", "WIPES", 8, 32, 38.00, 0.0014, 365, 45),
    ("SKU-C01", "婴儿润肤乳200ml", "CARE", 12, 48, 68.00, 0.0026, 730, 60),
    ("SKU-C02", "婴儿洗发沐浴二合一500ml", "CARE", 6, 24, 52.00, 0.0030, 730, 60),
    ("SKU-C03", "婴儿防晒霜乳SPF30 60ml", "CARE", 12, 24, 88.00, 0.0024, 540, 60),
    ("SKU-F01", "PPSU宽口奶瓶240ml", "FEED", 6, 24, 76.00, 0.0048, 3650, 120),
    ("SKU-F02", "硅胶奶嘴Y孔3只装", "FEED", 12, 48, 22.00, 0.0012, 1825, 120),
    ("SKU-F03", "辅食碗吸盘2只装", "FEED", 12, 48, 34.00, 0.0015, 3650, 120),
    ("SKU-S01", "婴儿连体睡袋TOG2.5", "SLEEP", 4, 12, 158.00, 0.0160, 365, 90),
    ("SKU-S02", "全棉包被四季款110×150cm", "SLEEP", 6, 18, 132.00, 0.0190, 365, 90),
    ("SKU-S03", "婴儿床围四件套", "SLEEP", 4, 12, 218.00, 0.0210, 365, 90),
    ("SKU-T01", "早教布书套装3本", "TOY", 12, 36, 66.00, 0.0068, 1825, 90),
    ("SKU-T02", "积木桌兼收纳椅", "TOY", 2, 8, 388.00, 0.0450, 3650, 120),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
assert len(SKUS) == 20
for s in SKUS:
    assert s[4] % s[3] == 0 or True  # box/moq 独立字段
    assert s[3] > 0 and s[4] > 0

# 仓库: code, name, city, free_m3(可用库位)
WHS = [
    ("WH-E", "华东中心仓", "上海", 34.0),
    ("WH-S", "华南中心仓", "广州", 23.0),
    ("WH-W", "西南中心仓", "成都", 12.0),
]
WH_BY_CODE = {w[0]: w for w in WHS}
WH_ORDER = [w[0] for w in WHS]

# 供应商: code, name, cash_ratio(现金支付比例), cash_cap(月现金占用上限元)
SUPS = [
    ("SUP-01", "华东乳品供应链有限公司", 0.30, 145000.00),
    ("SUP-02", "江南日化用品供应链有限公司", 0.35, 115000.00),
    ("SUP-03", "北方母婴用品供应链有限公司", 0.25, 90000.00),
    ("SUP-04", "岭南喂养用品有限公司", 0.40, 44000.00),
    ("SUP-05", "中原寝居用品有限公司", 0.30, 118000.00),
]
SUP_BY_CODE = {s[0]: s for s in SUPS}
SUP_ORDER = [s[0] for s in SUPS]

# 供应商×品类 周产能（件/周）；未列出的组合=不供（0）
PAIR_CAP = {
    ("SUP-01", "DAIRY"): 1600, ("SUP-01", "WIPES"): 1250, ("SUP-01", "TOY"): 300,
    ("SUP-02", "CARE"): 1900, ("SUP-02", "WIPES"): 2100, ("SUP-02", "FEED"): 1300,
    ("SUP-03", "DIAPER"): 1400, ("SUP-03", "SLEEP"): 500,
    ("SUP-04", "FEED"): 1500, ("SUP-04", "TOY"): 880,
    ("SUP-05", "SLEEP"): 580, ("SUP-05", "DIAPER"): 1150,
    ("SUP-05", "CARE"): 1000, ("SUP-05", "DAIRY"): 900,
}
# 供应商×品类 批次效期（到货批次剩余效期日期）
# SUP-02/WIPES 效期刻意压线：行15到货日+45天恰=效期，判达标（恰压线判例）
PAIR_EXPIRY = {
    ("SUP-01", "DAIRY"): date(2027, 8, 31), ("SUP-01", "WIPES"): date(2027, 6, 30),
    ("SUP-01", "TOY"): date(2028, 6, 30),
    ("SUP-02", "CARE"): date(2027, 7, 31), ("SUP-02", "WIPES"): date(2027, 1, 4),
    ("SUP-02", "FEED"): date(2027, 9, 30),
    ("SUP-03", "DIAPER"): date(2028, 3, 31), ("SUP-03", "SLEEP"): date(2027, 2, 10),
    ("SUP-04", "FEED"): date(2027, 3, 10), ("SUP-04", "TOY"): date(2028, 1, 31),
    ("SUP-05", "SLEEP"): date(2027, 7, 31), ("SUP-05", "DIAPER"): date(2028, 1, 31),
    ("SUP-05", "CARE"): date(2027, 9, 30), ("SUP-05", "DAIRY"): date(2027, 6, 30),
}
# 品类月度补货预算（元）
CAT_BUDGET = {
    "DAIRY": 450000.00, "DIAPER": 420000.00, "WIPES": 180000.00, "CARE": 210000.00,
    "FEED": 130000.00, "SLEEP": 170000.00, "TOY": 95000.00,
}

def pair_cap(sup, cat):
    return PAIR_CAP.get((sup, cat), 0)


def pair_expiry(sup, cat):
    return PAIR_EXPIRY.get((sup, cat), date(2027, 1, 1))

# ============================================================
# 三、候选补货行（40 行输入事实）
#   (seq, sku_code, wh_code, sup_code, qty, arrival_date, reason)
# ============================================================
ROWS_SPEC = [
    (1,  "SKU-D01", "WH-E", "SUP-01", 720, date(2026, 11, 16), "常规周补·华东仓奶粉动销正常"),
    (2,  "SKU-D01", "WH-S", "SUP-01", 360, date(2026, 11, 17), "常规周补·华南仓奶粉动销正常"),
    (3,  "SKU-D02", "WH-E", "SUP-05", 144, date(2026, 11, 18), "有机奶粉备货·中原供"),
    (4,  "SKU-D02", "WH-W", "SUP-01", 108, date(2026, 11, 16), "有机奶粉备货·华东供"),
    (5,  "SKU-D03", "WH-E", "SUP-01", 288, date(2026, 11, 19), "羊奶粉常规补货"),
    (6,  "SKU-P01", "WH-E", "SUP-03", 560, date(2026, 11, 16), "纸尿裤XL码常规周补"),
    (7,  "SKU-P01", "WH-S", "SUP-05", 700, date(2026, 11, 18), "纸尿裤XL码备货·中原供"),
    (8,  "SKU-P02", "WH-W", "SUP-03", 420, date(2026, 11, 17), "纯棉纸尿裤常规周补"),
    (9,  "SKU-P02", "WH-E", "SUP-05", 308, date(2026, 11, 20), "纯棉纸尿裤备货·中原供"),
    (10, "SKU-P03", "WH-S", "SUP-03", 504, date(2026, 11, 19), "学步裤常规周补"),
    (11, "SKU-P03", "WH-W", "SUP-05",  20, date(2026, 11, 16), "学步裤补单·数量不足MOQ复核"),
    (12, "SKU-W01", "WH-E", "SUP-02", 840, date(2026, 11, 16), "湿巾常规周补"),
    (13, "SKU-W01", "WH-S", "SUP-01", 630, date(2026, 11, 18), "湿巾备货·华东供"),
    (14, "SKU-W02", "WH-W", "SUP-02", 455, date(2026, 11, 17), "加厚湿巾周补·尾箱拼装"),
    (15, "SKU-W02", "WH-E", "SUP-02", 340, date(2026, 11, 20), "加厚湿巾周补·效期恰压线"),
    (16, "SKU-W03", "WH-S", "SUP-01", 560, date(2026, 11, 19), "口手湿巾备货"),
    (17, "SKU-W03", "WH-W", "SUP-02", 700, date(2026, 11, 16), "口手湿巾周补"),
    (18, "SKU-C01", "WH-E", "SUP-02", 840, date(2026, 11, 16), "润肤乳常规周补"),
    (19, "SKU-C01", "WH-S", "SUP-05", 420, date(2026, 11, 18), "润肤乳备货·中原供"),
    (20, "SKU-C02", "WH-W", "SUP-02", 315, date(2026, 11, 17), "洗发沐浴二合一周补"),
    (21, "SKU-C02", "WH-E", "SUP-05", 216, date(2026, 11, 19), "洗发沐浴二合一备货"),
    (22, "SKU-C03", "WH-S", "SUP-02", 588, date(2026, 11, 20), "防晒霜周补"),
    (23, "SKU-C03", "WH-W", "SUP-05", 336, date(2026, 11, 16), "防晒霜备货·中原供"),
    (24, "SKU-F01", "WH-E", "SUP-04", 630, date(2026, 11, 16), "奶瓶常规周补·短效期批次"),
    (25, "SKU-F01", "WH-S", "SUP-02", 420, date(2026, 11, 18), "奶瓶备货·江南供"),
    (26, "SKU-F02", "WH-W", "SUP-04", 210, date(2026, 11, 17), "奶嘴常规周补·短效期批次"),
    (27, "SKU-F02", "WH-E", "SUP-04", 126, date(2026, 11, 19), "奶嘴补单·短效期批次"),
    (28, "SKU-F03", "WH-S", "SUP-02", 504, date(2026, 11, 20), "辅食碗备货·江南供"),
    (29, "SKU-F03", "WH-W", "SUP-02", 336, date(2026, 11, 16), "辅食碗备货·江南供"),
    (30, "SKU-S01", "WH-E", "SUP-03", 168, date(2026, 11, 16), "连体睡袋常规周补·短效期批次"),
    (31, "SKU-S01", "WH-S", "SUP-05", 210, date(2026, 11, 18), "连体睡袋备货·中原供"),
    (32, "SKU-S02", "WH-W", "SUP-03", 189, date(2026, 11, 17), "全棉包被周补·短效期批次"),
    (33, "SKU-S02", "WH-E", "SUP-05", 252, date(2026, 11, 19), "全棉包被备货·中原供"),
    (34, "SKU-S03", "WH-S", "SUP-05",  10, date(2026, 11, 20), "床围四件套补单·MOQ复核"),
    (35, "SKU-S03", "WH-W", "SUP-05",  12, date(2026, 11, 16), "床围四件套补单·恰=MOQ复核"),
    (36, "SKU-T01", "WH-E", "SUP-04", 504, date(2026, 11, 16), "早教布书常规周补"),
    (37, "SKU-T01", "WH-S", "SUP-04", 336, date(2026, 11, 18), "早教布书常规周补"),
    (38, "SKU-T02", "WH-W", "SUP-04",   6, date(2026, 11, 17), "积木桌补单·MOQ补足超限复核"),
    (39, "SKU-T02", "WH-E", "SUP-01",   8, date(2026, 11, 19), "积木桌备货·恰=MOQ判例"),
    (40, "SKU-T01", "WH-W", "SUP-01", 252, date(2026, 11, 20), "早教布书备货·华东供"),
]
N_ROWS = len(ROWS_SPEC)
assert N_ROWS == 40

# ============================================================
# 四、核验引擎（Python 镜像 Excel 公式语义，float 运算）
# ============================================================
def build_rows():
    rows = []
    for seq, sku, wh, sup, qty, arr, reason in ROWS_SPEC:
        s = SKU_BY_CODE[sku]
        w = WH_BY_CODE[wh]
        sp = SUP_BY_CODE[sup]
        cat = s[2]
        rows.append(dict(
            seq=seq, sku=sku, sku_name=s[1], cat=cat, cat_name=CAT_NAME[cat],
            wh=wh, wh_name=w[1], sup=sup, sup_name=sp[1],
            qty=qty, box=s[3], moq=s[4], price=float(s[5]), vol=float(s[6]),
            shelf_life=s[7], req_cover=s[8], arrival=arr,
            expiry=pair_expiry(sup, cat), cap=pair_cap(sup, cat),
            cash_ratio=sp[2], cash_cap=sp[3], reason=reason,
        ))
    return rows

ROWS = build_rows()
assert all(r["moq"] % r["box"] == 0 for r in ROWS), "MOQ必须为箱规整数倍"
assert all(r["cap"] > 0 for r in ROWS), "存在供应商不供组合"

# ---- 组内申请合计（float，按行序累加，镜像 SUMIFS）----
pair_qty_f = defaultdict(float)
wh_vol_f = defaultdict(float)
cat_amt_f = defaultdict(float)
sup_cash_f = defaultdict(float)
for r in ROWS:
    amt = r["qty"] * r["price"]
    vol = r["qty"] * r["vol"]
    cash = amt * r["cash_ratio"]
    r["amt"] = amt
    r["vol_use"] = vol
    r["cash_use"] = cash
    pair_qty_f[(r["sup"], r["cat"])] += r["qty"]
    wh_vol_f[r["wh"]] += vol
    cat_amt_f[r["cat"]] += amt
    sup_cash_f[r["sup"]] += cash

PAIR_QTY = {k: float(v) for k, v in pair_qty_f.items()}
WH_VOL = {k: float(v) for k, v in wh_vol_f.items()}
CAT_AMT = {k: float(v) for k, v in cat_amt_f.items()}
SUP_CASH = {k: float(v) for k, v in sup_cash_f.items()}
WH_FREE = {w[0]: w[3] for w in WHS}

TOTAL_QTY = float(sum(r["qty"] for r in ROWS))
TOTAL_AMT = float(sum(r["amt"] for r in ROWS))
TOTAL_CASH = float(sum(r["cash_use"] for r in ROWS))
TOTAL_VOL = float(sum(r["vol_use"] for r in ROWS))

# ---- 逐行核验 ----
def evaluate(r):
    """返回 dict: cover_days, shelf_ok, s_cap,s_wh,s_bud,s_cash,s,fit,n_box,n,verdict,reason"""
    cover = (r["expiry"] - r["arrival"]).days
    shelf_ok = cover >= r["req_cover"]
    # 四个核减系数（float 镜像 =MIN(1,上限/MAX(合计,1))）
    pq = PAIR_QTY[(r["sup"], r["cat"])]
    wv = WH_VOL[r["wh"]]
    ca = CAT_AMT[r["cat"]]
    sc = SUP_CASH[r["sup"]]
    s_cap = min(1.0, r["cap"] / max(pq, 1.0))
    s_wh = min(1.0, WH_FREE[r["wh"]] / max(wv, 1.0))
    s_bud = min(1.0, CAT_BUDGET[r["cat"]] / max(ca, 1.0))
    s_cash = min(1.0, r["cash_cap"] / max(sc, 1.0))
    s = min(s_cap, s_wh, s_bud, s_cash)
    qty, box, moq, price, vol, ratio = r["qty"], r["box"], r["moq"], r["price"], r["vol"], r["cash_ratio"]
    if not shelf_ok:
        return dict(cover=cover, shelf_ok=False, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                    fit=qty * s, n_box=0, n=0, verdict="阻断",
                    reason=f"效期覆盖不达标：批次效期{r['expiry'].isoformat()}距到货日仅{cover}天，"
                           f"低于要求{r['req_cover']}天")
    if qty < moq:
        # MOQ补足可行性（申请口径复核四组上限）
        feas = (pq - qty + moq <= r["cap"] + 1e-9 and
                wv - qty * vol + moq * vol <= WH_FREE[r["wh"]] + 1e-6 and
                ca - qty * price + moq * price <= CAT_BUDGET[r["cat"]] + 0.005 and
                sc - qty * price * ratio + moq * price * ratio <= r["cash_cap"] + 0.005)
        if feas:
            return dict(cover=cover, shelf_ok=True, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                        fit=qty * s, n_box=0, n=moq, verdict="需调整",
                        reason=f"申请数量{qty}件低于MOQ{moq}件，建议补足至{moq}件"
                               f"（箱规{box}件/箱整数倍）")
        return dict(cover=cover, shelf_ok=True, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                    fit=qty * s, n_box=0, n=0, verdict="阻断",
                    reason=f"申请数量{qty}件低于MOQ{moq}件，且补足至{moq}件后超出"
                           f"供应商周产能/仓库库位/品类预算/现金占用上限")
    fit = qty * s
    n_box = int(fit / box) * box
    # float 边界安全断言：fit/box 距"下一个"整数边界需 >1e-6（frac≈1 才危险）
    frac = fit / box - math.floor(fit / box)
    if frac > 1 - 1e-6:
        print(f"WARN boundary row{r['seq']} fit/box frac={frac}")
    if n_box >= moq:
        if n_box == qty:
            return dict(cover=cover, shelf_ok=True, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                        fit=fit, n_box=n_box, n=n_box, verdict="通过", reason="全部约束核验通过")
        # 找主要约束（系数最小者）
        names = ["供应商周产能", "仓库可用库位", "品类采购预算", "供应商现金占用"]
        scales = [s_cap, s_wh, s_bud, s_cash]
        main = names[scales.index(min(scales))] if min(scales) < 1.0 else "箱规取整"
        if qty % box != 0 and s == 1.0:
            main = "箱规取整"
        return dict(cover=cover, shelf_ok=True, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                    fit=fit, n_box=n_box, n=n_box, verdict="需调整",
                    reason=f"{main}约束核减：批准{n_box}件（申请{qty}件，"
                           f"综合核减系数{s:.6f}，向下取整至箱规{box}件/箱）")
    return dict(cover=cover, shelf_ok=True, scales=(s_cap, s_wh, s_bud, s_cash), s=s,
                fit=fit, n_box=n_box, n=0, verdict="阻断",
                reason=f"资源核减后可批{n_box}件低于MOQ{moq}件")


for r in ROWS:
    r.update(evaluate(r))
    r["amt_appr"] = r["n"] * r["price"]
    r["verdict"] = r["verdict"]

# ---- 替代供应商建议（阻断行）----
def alt_supplier(r):
    """为阻断行找替代供应商：同品类、效期覆盖达标、周产能>0，按剩余产能降序。"""
    cands = []
    for sup in SUP_ORDER:
        if sup == r["sup"]:
            continue
        cap = pair_cap(sup, r["cat"])
        if cap <= 0:
            continue
        exp = pair_expiry(sup, r["cat"])
        cover = (exp - r["arrival"]).days
        if cover < r["req_cover"]:
            continue
        used = PAIR_QTY.get((sup, r["cat"]), 0.0)
        cands.append((cap - used, sup, exp, cover, cap))
    if not cands:
        return None
    cands.sort(reverse=True)
    _, sup, exp, cover, cap = cands[0]
    return dict(sup=sup, name=SUP_BY_CODE[sup][1], expiry=exp, cover=cover, cap=cap)


for r in ROWS:
    if r["verdict"] == "阻断":
        alt = alt_supplier(r)
        r["alt"] = alt
        if "效期覆盖不达标" in r["reason"]:
            if alt:
                r["reason"] += (f"；建议转由{alt['name']}供应"
                                f"（批次效期{alt['expiry'].isoformat()}，覆盖{alt['cover']}天，"
                                f"周产能{alt['cap']}件）")
            else:
                r["reason"] += "；建议调整到货批次或与供应商协商提前生产日期"
        elif "低于MOQ" in r["reason"]:
            if alt:
                r["reason"] += (f"；可评估转由{alt['name']}供应"
                                f"（批次效期{alt['expiry'].isoformat()}，周产能{alt['cap']}件）")
            elif "建议" not in r["reason"]:
                r["reason"] += "；建议拆分批次或顺延下单窗口"

# ---- 判定分布与断言 ----
V_PASS = [r for r in ROWS if r["verdict"] == "通过"]
V_ADJ = [r for r in ROWS if r["verdict"] == "需调整"]
V_BLK = [r for r in ROWS if r["verdict"] == "阻断"]
print("verdicts: 通过", len(V_PASS), "| 需调整", len(V_ADJ), "| 阻断", len(V_BLK))
for r in ROWS:
    print(f"  #{r['seq']:02d} {r['sku']} {r['wh']} {r['sup']} qty={r['qty']} "
          f"s={r['s']:.4f} n={r['n']} -> {r['verdict']} | {r['reason'][:60]}")

# 批准占用闭合断言：各组批准合计 <= 上限
appr_pair = defaultdict(float)
appr_wh_vol = defaultdict(float)
appr_cat_amt = defaultdict(float)
appr_sup_cash = defaultdict(float)
for r in ROWS:
    appr_pair[(r["sup"], r["cat"])] += r["n"]
    appr_wh_vol[r["wh"]] += r["n"] * r["vol"]
    appr_cat_amt[r["cat"]] += r["n"] * r["price"]
    appr_sup_cash[r["sup"]] += r["n"] * r["price"] * r["cash_ratio"]
for (sup, cat), v in appr_pair.items():
    assert v <= pair_cap(sup, cat) + 1e-6, f"产能超限 {sup}/{cat}: {v}>{pair_cap(sup,cat)}"
for wh, v in appr_wh_vol.items():
    assert v <= WH_FREE[wh] + 1e-6, f"库位超限 {wh}: {v}>{WH_FREE[wh]}"
for cat, v in appr_cat_amt.items():
    assert v <= CAT_BUDGET[cat] + 0.005, f"预算超限 {cat}: {v}>{CAT_BUDGET[cat]}"
for sup, v in appr_sup_cash.items():
    assert v <= SUP_BY_CODE[sup][3] + 0.005, f"现金超限 {sup}: {v}>{SUP_BY_CODE[sup][3]}"

APPR_AMT = float(sum(r["amt_appr"] for r in ROWS))
REDUCE_AMT = TOTAL_AMT - APPR_AMT
print(f"total qty={TOTAL_QTY} amt={TOTAL_AMT:.2f} cash={TOTAL_CASH:.2f} vol={TOTAL_VOL:.4f}")
print(f"approved amt={APPR_AMT:.2f} reduce={REDUCE_AMT:.2f}")

# ============================================================
# 十五、附件01 补货候选单约束核验任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验批次清单"
batch_rows = [
    ["核验批次", PERIOD_TXT, "核验基准日", BASE_DATE.isoformat()],
    ["候选行数", N_ROWS, "覆盖范围", "20个SKU×3仓×5供应商，40行候选补货行"],
    ["到货窗口", f"{ORDER_START.isoformat()}~{ORDER_END.isoformat()}",
     "核验责任", "商品计划组牵头，供应链管理部与仓储中心复核"],
    ["品牌主体", LEGAL_ENTITY, "数据状态", "候选补货行已归集完毕待核验"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], batch_rows,
            widths=[14, 60, 14, 60],
            title=f"{ENTITY} · 附件01 补货候选单约束核验任务总账",
            notes=["口径：本批次为常规周度补货候选单，全部行须按附件02七项约束逐条核验；"
                   "核验结果按附件05口径归集为通过/需调整/阻断三类清单。"])
ws2 = wb.create_sheet("核验任务")
task_rows = [
    ["核验对象", f"{N_ROWS}行候选补货行（SKU×仓×供应商组合）", "核验约束",
     "MOQ/箱规取整/供应商周产能/仓库可用库位/效期覆盖/品类采购预算/供应商现金占用"],
    ["数据来源", "附件03候选补货行明细台账", "主数据来源", "附件04 SKU/仓库/供应商与约束参数表"],
    ["判定输出", "通过/需调整/阻断三类清单", "调整口径",
     "需调整行给出批准数量；阻断行给出原因与替代供应商建议"],
    ["复核节点", "商品计划组初核→供应链复核→仓储容量复核", "归集要求",
     "行级核验→供应商×品类/仓库/品类/供应商四组上限闭合，批准占用不得超上限"],
    ["责任部门", "商品计划组牵头，供应链管理部与仓储中心复核", "金额精度",
     "Decimal+ROUND_HALF_UP保留2位（元）"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 80, 14, 60],
            title=f"{ENTITY} · 附件01 补货约束核验任务安排",
            notes=["口径：本附件只提供核验范围与任务安排；约束规则见附件02，候选行输入见附件03，"
                   "参数主数据见附件04，归集与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_补货候选单约束核验任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十六、附件02 补货约束核验规则规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验规则总表"
rule_rows = [
    ["R1", "MOQ最低起订量", "申请数量低于SKU最低起订量时，先按申请口径复核补足MOQ后是否超各组上限：可行判需调整（批准=MOQ），不可行判阻断；资源核减后数量低于MOQ同样判阻断",
     "低于MOQ直接阻断或直接放行均判错"],
    ["R2", "箱规取整", "资源核减或系数计算后的批准数量一律向下取整至箱规（件/箱）整数倍，不得四舍五入、不得向上取整",
     "批准数量非箱规整数倍即判错"],
    ["R3", "供应商周产能", "同一供应商×同一品类的申请数量合计不得超周产能上限；超限时组内各行按统一核减系数等比削减（系数=上限÷组内申请合计，封顶1）",
     "只削减单行或超上限放行均判错"],
    ["R4", "仓库可用库位", "同一仓库全部候选行占用体积合计（数量×单件体积）不得超可用库位；超限时组内各行按统一核减系数等比削减",
     "占用体积口径或等比削减缺失即判错"],
    ["R5", "效期覆盖", "批次效期距到货日的覆盖天数必须≥SKU要求覆盖天数；不达标判阻断，并给出满足效期要求的替代供应商建议",
     "效期不达标仍放行或无替代建议即判错"],
    ["R6", "品类采购预算", "同一品类全部候选行申请金额合计（数量×单价）不得超月度补货预算；超限时组内各行按统一核减系数等比削减",
     "金额口径或等比削减缺失即判错"],
    ["R7", "供应商现金占用", "同一供应商全部候选行现金占用合计（申请金额×现金支付比例）不得超月现金占用上限；超限时组内各行按统一核减系数等比削减",
     "现金口径或等比削减缺失即判错"],
]
write_table(ws, 1, ["规则编号", "约束项", "核验口径", "判错情形"], rule_rows,
            widths=[9, 16, 95, 40],
            title=f"{ENTITY} · 附件02 补货约束核验规则总表（七项约束）",
            notes=["口径：资源类约束（R3/R4/R6/R7）超限时组内等比核减，综合系数=四系数最小值；"
                   "判定顺序与恰压线口径见「核验顺序与系数口径」表，判定分类见「判定分类口径」表。"])
ws2 = wb.create_sheet("核验顺序与系数口径")
seq_rows = [
    ["第一步·效期覆盖", "计算覆盖天数=批次效期-到货日；覆盖天数<要求覆盖天数判阻断（R5），不再进入资源核验"],
    ["第二步·MOQ分支", "申请数量<MOQ的行：按申请口径复核补足MOQ后四组上限（产能/库位/预算/现金），可行判需调整（批准=MOQ），不可行判阻断"],
    ["第三步·资源核减", "申请数量≥MOQ的行：分别计算产能/库位/预算/现金四个核减系数（=MIN(1,上限÷组内申请合计)），综合系数=四者最小值"],
    ["第四步·箱规取整", "核减后数量=申请数量×综合系数，向下取整至箱规整数倍；结果≥MOQ判通过（数量不变）或需调整（数量核减），<MOQ判阻断"],
    ["综合系数", "s=MIN(产能系数,库位系数,预算系数,现金系数)，各系数=MIN(1,上限÷组内申请合计)；组内申请合计≤上限时系数=1"],
    ["等比削减", "同组（供应商×品类/仓库/品类/供应商）全部行使用同一核减系数，保证批准占用≤上限且组内公平"],
    ["恰压线口径", "覆盖天数=要求天数、系数=1、批准数量=MOQ、核减后恰为箱规整数倍等边界一律按达标/通过侧判定（不严格大于才触发）"],
]
write_table(ws2, 1, ["环节", "口径说明"], seq_rows, widths=[20, 120],
            title=f"{ENTITY} · 附件02 核验顺序与核减系数口径")
ws3 = wb.create_sheet("判定分类口径")
cls_rows = [
    ["通过", "效期覆盖达标、申请数量≥MOQ、资源核减后箱规取整数≥MOQ且等于申请数量；全部七项约束核验通过，批准数量=申请数量",
     "进入补货执行清单，不再调整"],
    ["需调整", "效期覆盖达标但批准数量≠申请数量：含资源核减（产能/库位/预算/现金超限等比削减）、箱规取整核减、MOQ补足三类情形；必须给出批准数量",
     "按批准数量执行，申请与批准差额列入核减统计"],
    ["阻断", "效期覆盖不达标、申请数量<MOQ且补足后超上限、资源核减后低于MOQ三类情形；不得进入执行清单",
     "必须给出阻断原因；效期类须给出替代供应商建议，MOQ类给出拆分/顺延/更换供应商建议"],
    ["替代供应商建议", "为阻断行推荐同品类、效期覆盖达标、仍有供货能力的替代供应商；无可行替代时给出调整批次或顺延窗口建议",
     "建议须注明批次效期、覆盖天数与周产能上限"],
    ["输出要求", "三类清单齐全：通过清单、需调整清单（含批准数量）、阻断清单（含原因与建议）；行级核验须可回查至附件03单行",
     "缺类、缺字段或数量口径不符即判错"],
]
write_table(ws3, 1, ["判定类别", "判定口径", "处置要求"], cls_rows,
            widths=[18, 100, 50],
            title=f"{ENTITY} · 附件02 判定分类与处置口径",
            notes=["口径：判定类别以附件05归集规范为准；替代供应商建议仅对阻断行必填。"])
wb.save(os.path.join(ATT, "附件02_补货约束核验规则规范.xlsx"))
print("att02 done")

# ============================================================
# 十七、附件03 候选补货行明细台账（40行输入事实，不含核验结果）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选补货行明细"
rows = []
for r in ROWS:
    rows.append([r["seq"], r["sku"], r["sku_name"], r["cat_name"],
                 r["wh"], r["wh_name"], r["sup"], r["sup_name"],
                 r["qty"], r["arrival"], r["reason"]])
write_table(ws, 1,
            ["序号", "SKU编码", "SKU名称", "品类", "仓库编码", "仓库名称",
             "供应商编码", "供应商名称", "申请数量（件）", "到货日期", "补货原因"],
            rows,
            fmts={9: INT_FMT, 10: DATE_FMT},
            widths=[7, 10, 34, 10, 9, 14, 10, 30, 13, 12, 46],
            title=f"{ENTITY} · 附件03 候选补货行明细台账（{N_ROWS}行，{PERIOD_TXT}）",
            notes=["口径：本表为候选补货行输入事实，不含核验结果；箱规/MOQ/单价/体积/效期等SKU参数"
                   "见附件04，约束规则见附件02，判定口径见附件05。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["序号", "候选行唯一序号，按补货批次排序，1~40连续"],
    ["SKU编码/名称", "商品中心标准SKU口径，与附件04 SKU主数据一致"],
    ["品类", "商品中心标准品类口径，与附件04品类预算表一致"],
    ["仓库编码/名称", "收货仓库，与附件04仓库表一致"],
    ["供应商编码/名称", "拟合作供应商，与附件04供应商表一致"],
    ["申请数量", "候选补货数量（件），为最小销售单位"],
    ["到货日期", "计划到货日期，全部落在2026-11-16~2026-11-21窗口内"],
    ["补货原因", "补货发起事由（常规周补/备货/补单等），供追溯不参与核验计算"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 候选补货行明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_候选补货行明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十八、附件04 SKU/仓库/供应商与约束参数表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for s in SKUS:
    sku_rows.append([s[0], s[1], s[2], CAT_NAME[s[2]], s[3], s[4],
                     q2(D(str(s[5]))), s[6], s[7], s[8]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类编码", "品类", "箱规（件/箱）", "MOQ（件）",
             "标准单价（元/件）", "单件体积（m³/件）", "保质期（天）", "要求覆盖天数（天）"],
            sku_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: VOL4_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[10, 36, 10, 10, 12, 10, 14, 14, 11, 16],
            title=f"{ENTITY} · 附件04 SKU主数据（{len(SKUS)}个SKU）",
            notes=["口径：箱规=最小采购包装数量；MOQ=最低起订量且为箱规整数倍；"
                   "要求覆盖天数=到货后需覆盖的最少天数；保质期为该SKU标称保质期天数。"])
ws2 = wb.create_sheet("仓库与可用库位")
wh_rows = []
for w in WHS:
    wh_rows.append([w[0], w[1], w[2], w[3]])
write_table(ws2, 1, ["仓库编码", "仓库名称", "所在城市", "可用库位（m³）"], wh_rows,
            fmts={4: VOL4_FMT}, widths=[10, 16, 8, 14],
            title=f"{ENTITY} · 附件04 仓库与可用库位（核验基准日{BASE_DATE.isoformat()}）",
            notes=["口径：可用库位为核验基准日该仓可用于本批次补货的剩余可用库容（m³），"
                   "占用体积=申请数量×SKU单件体积。"])
ws3 = wb.create_sheet("供应商与现金参数")
sup_rows = []
for s in SUPS:
    sup_rows.append([s[0], s[1], s[2], s[3]])
write_table(ws3, 1, ["供应商编码", "供应商名称", "现金支付比例", "月现金占用上限（元）"], sup_rows,
            fmts={3: PCT6_FMT, 4: NUM2_FMT}, widths=[10, 32, 13, 18],
            title=f"{ENTITY} · 附件04 供应商与现金占用参数（{len(SUPS)}家）",
            notes=["口径：现金占用=申请金额×现金支付比例；月现金占用上限为该供应商本月可承接的现金支付上限。"])
ws4 = wb.create_sheet("供应商×品类产能与效期")
pair_rows = []
for (sup, cat), cap in sorted(PAIR_CAP.items(),
                              key=lambda kv: (SUP_ORDER.index(kv[0][0]), CAT_ORDER.index(kv[0][1]))):
    exp = pair_expiry(sup, cat)
    pair_rows.append([sup, SUP_BY_CODE[sup][1], cat, CAT_NAME[cat], cap,
                      exp, f"到货批次效期，要求覆盖天数见SKU主数据"])
write_table(ws4, 1,
            ["供应商编码", "供应商名称", "品类编码", "品类", "周产能上限（件/周）",
             "批次效期", "效期口径"],
            pair_rows,
            fmts={5: INT_FMT, 6: DATE_FMT},
            widths=[10, 30, 10, 10, 15, 12, 40],
            title=f"{ENTITY} · 附件04 供应商×品类周产能与批次效期（{len(pair_rows)}个供货组合）",
            notes=["口径：未列出的供应商×品类组合视为不供（产能上限=0）；"
                   "批次效期为该组合本批次到货产品的剩余效期日期，效期覆盖=批次效期-到货日。"])
ws5 = wb.create_sheet("品类采购预算")
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], CAT_BUDGET[c[0]]])
write_table(ws5, 1, ["品类编码", "品类", "月度补货预算（元）"], cat_rows,
            fmts={3: NUM2_FMT}, widths=[10, 12, 18],
            title=f"{ENTITY} · 附件04 品类月度补货预算（{len(CATS)}个品类）",
            notes=["口径：品类预算为本月该品类全部补货申请金额（数量×标准单价）上限。"])
wb.save(os.path.join(ATT, "附件04_SKU供应商与约束参数表.xlsx"))
print("att04 done")

# ============================================================
# 十九、附件05 核验结果归集与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "判定分类与输出"
out_rows = [
    ["通过清单", "判定=通过的行：批准数量=申请数量，须列示序号/SKU/品类/仓/供应商/申请数量/批准数量/申请金额/到货日期"],
    ["需调整清单", "判定=需调整的行：须在通过清单字段基础上增加核减系数、主要约束与调整数量（批准-申请）"],
    ["阻断清单", "判定=阻断的行：须列示阻断原因、效期覆盖天数/要求覆盖天数与替代供应商建议"],
    ["三类互斥", "每行只能归入一类；通过+需调整+阻断行数合计必须=候选行总数40"],
    ["批准数量口径", "需调整行批准数量=资源核减箱规取整数或MOQ补足值；阻断行批准数量=0；通过行=申请数量"],
    ["替代供应商建议", "仅阻断行必填：推荐同品类、效期覆盖达标、仍有供货能力的供应商，注明批次效期/覆盖天数/周产能上限；无可行替代时给出拆分批次或顺延窗口建议"],
]
write_table(ws, 1, ["输出项", "规范要求"], out_rows, widths=[18, 120],
            title=f"{ENTITY} · 附件05 判定分类与输出规范",
            notes=["口径：三类清单字段以本表为准；行级判定原因须可回查至附件03单行与附件02规则编号。"])
ws2 = wb.create_sheet("归集层级")
agg_rows = [
    ["L1 行级核验", f"{N_ROWS}行候选补货行逐行判定：效期→MOQ→资源核减→箱规取整→通过/需调整/阻断"],
    ["L2 供应商×品类层", "14个供货组合：申请数量合计≤周产能上限，批准数量合计≤上限"],
    ["L3 仓库层", "3个仓库：申请体积合计≤可用库位，批准体积合计≤可用库位"],
    ["L4 品类层", "7个品类：申请金额合计≤月度预算，批准金额合计≤预算"],
    ["L5 供应商层", "5家供应商：申请现金合计≤月现金上限，批准现金合计≤上限"],
    ["L6 判定汇总", "通过/需调整/阻断三类行数合计=40；申请/批准/核减金额三层勾稽"],
]
write_table(ws2, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[20, 120],
            title=f"{ENTITY} · 附件05 核验归集层级规范（六级归集）",
            notes=["口径：L2~L5各组批准占用不得超对应上限；任一组批准占用>上限即判核验不闭合。"])
ws3 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["行数闭合", "通过行数+需调整行数+阻断行数=候选行总数40，无遗漏无重复"],
    ["数量闭合", "申请数量合计=通过批准数量合计+需调整批准数量合计；核减数量=申请-批准"],
    ["金额闭合", "申请金额合计-批准金额合计=核减金额合计，差异=0.00元"],
    ["产能闭合", "每个供应商×品类组合批准数量合计≤周产能上限"],
    ["库位闭合", "每个仓库批准体积合计≤可用库位"],
    ["预算闭合", "每个品类批准金额合计≤月度补货预算"],
    ["现金闭合", "每家供应商批准现金合计≤月现金占用上限"],
    ["容差", "金额容差0.005元（ROUND_HALF_UP后必须为0.00）；体积容差0.0001m³"],
]
write_table(ws3, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 核验闭合校验口径")
ws4 = wb.create_sheet("边界判例口径")
bd_rows = [
    ["效期恰压线", "覆盖天数=要求覆盖天数判达标（不严格大于才阻断），该行仍按资源约束正常核验"],
    ["系数恰=1", "组内申请合计=上限时系数=1不核减；合计>上限才核减"],
    ["恰=MOQ", "申请数量=MOQ且核减后箱规取整数=MOQ判通过；核减后<MOQ判阻断"],
    ["箱规边界", "核减后数量恰为箱规整数倍倍数边界时向下取整（INT截断），不得进位"],
    ["MOQ补足", "申请<MOQ但补足后四组上限均不超判需调整（批准=MOQ）；任一组超限判阻断"],
    ["替代供应商", "替代建议须满足同品类供货、效期覆盖达标、产能上限>0三条件，按剩余产能排序取首选"],
]
write_table(ws4, 1, ["边界情形", "判定口径"], bd_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件05 边界判例口径",
            notes=["口径：全部边界按闭区间/低档侧判定；与附件02「恰压线口径」一致。"])
wb.save(os.path.join(ATT, "附件05_核验结果归集与判定规范.xlsx"))
print("att05 done")

# ---- 交付物用汇总量（实算，不硬编码）----
APPR_QTY_V = float(sum(r["n"] for r in ROWS))
APPR_VOL_V = float(sum(r["n"] * r["vol"] for r in ROWS))
APPR_CASH_V = float(sum(r["n"] * r["price"] * r["cash_ratio"] for r in ROWS))
WH_FREE_TOTAL = float(sum(w[3] for w in WHS))
CAT_BUDGET_TOTAL = float(sum(CAT_BUDGET.values()))
SUP_CASH_CAP_TOTAL = float(sum(s[3] for s in SUPS))
SHELF_FAIL_N = sum(1 for r in ROWS if not r["shelf_ok"])
MOQ_LT_N = sum(1 for r in ROWS if r["qty"] < r["moq"])
RES_ADJ_N = sum(1 for r in ROWS if r["verdict"] == "需调整" and r["s"] < 1.0)
S1_ADJ_N = sum(1 for r in ROWS if r["verdict"] == "需调整" and r["s"] >= 1.0)
ALT_SUG_N = sum(1 for r in ROWS if r["verdict"] == "阻断" and "转由" in r["reason"])
PAIR_K_MAX = max(appr_pair[k] / max(pair_cap(*k), 1.0) for k in appr_pair)
WH_K_MAX = max(appr_wh_vol[k] / max(WH_FREE[k], 1.0) for k in appr_wh_vol)
CAT_K_MAX = max(appr_cat_amt[k] / max(CAT_BUDGET[k], 1.0) for k in appr_cat_amt)
SUP_K_MAX = max(appr_sup_cash[k] / max(SUP_BY_CODE[k][3], 1.0) for k in appr_sup_cash)

# ============================================================
# 二十、交付物：补货候选单约束核验底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
DET = "候选行核验明细"
PAIR_S = "供应商×品类产能核验"
WH_S = "仓库库位核验"
CAT_S = "品类预算核验"
SUP_S = "供应商现金占用核验"
PASS_S = "通过清单"
ADJ_S = "需调整清单"
BLK_S = "阻断清单与替代建议"
SUM_S = "核验结论总览"
RULE_S = "核验规则口径与边界判例"

ws_sum = wb.active
ws_sum.title = SUM_S
ws_det = wb.create_sheet(DET)
ws_pair = wb.create_sheet(PAIR_S)
ws_wh = wb.create_sheet(WH_S)
ws_cat = wb.create_sheet(CAT_S)
ws_sup = wb.create_sheet(SUP_S)
ws_pass = wb.create_sheet(PASS_S)
ws_adj = wb.create_sheet(ADJ_S)
ws_blk = wb.create_sheet(BLK_S)
ws_rule = wb.create_sheet(RULE_S)

DS = f"'{DET}'"
D_FIRST, D_LAST = 4, 4 + N_ROWS - 1                    # 4..43
P_FIRST, P_LAST = 4, 4 + len(PAIR_CAP) - 1             # 4..17（14个供货组合）
W_FIRST, W_LAST = 4, 4 + len(WHS) - 1                  # 4..6
C_FIRST, C_LAST = 4, 4 + len(CATS) - 1                 # 4..10
U_FIRST, U_LAST = 4, 4 + len(SUPS) - 1                 # 4..8
PA_FIRST, PA_LAST = 4, 4 + len(V_PASS) - 1             # 4..17
AJ_FIRST, AJ_LAST = 4, 4 + len(V_ADJ) - 1              # 4..21
BK_FIRST, BK_LAST = 4, 4 + len(V_BLK) - 1              # 4..11

# ---- Sheet2 候选行核验明细（46列，40行）----
det_head = [
    "序号", "SKU编码", "SKU名称", "品类编码", "品类", "仓库编码", "仓库名称",
    "供应商编码", "供应商名称", "申请数量（件）", "箱规（件/箱）", "MOQ（件）",
    "单价（元/件）", "单件体积（m³/件）", "现金支付比例", "到货日期", "批次效期",
    "要求覆盖天数（天）", "申请金额（元）", "占用体积（m³）", "现金占用（元）",
    "覆盖天数（天）", "效期判定", "周产能上限（件/周）", "仓库可用库位（m³）",
    "品类预算上限（元）", "供应商现金上限（元）",
    "供应商×品类申请合计（件）", "仓库申请体积合计（m³）", "品类申请金额合计（元）",
    "供应商申请现金合计（元）", "产能核减系数", "库位核减系数", "预算核减系数",
    "现金核减系数", "综合核减系数", "核减后数量（件）", "箱规取整数（件）",
    "MOQ补足可行", "批准数量（件）", "批准金额（元）", "批准体积（m³）",
    "批准现金（元）", "判定", "核减主因", "判定原因",
]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 补货候选行约束核验明细（{N_ROWS}行，{PERIOD_TXT}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

PAIR_KEYS = sorted(PAIR_CAP.keys(),
                   key=lambda kv: (SUP_ORDER.index(kv[0]), CAT_ORDER.index(kv[1])))


def moq_feas_calc(r):
    """MOQ补足可行性（与附件02口径一致，含容差）。"""
    pq = PAIR_QTY[(r["sup"], r["cat"])]
    return int(
        pq - r["qty"] + r["moq"] <= r["cap"] + 1e-9 and
        WH_VOL[r["wh"]] - r["qty"] * r["vol"] + r["moq"] * r["vol"] <= WH_FREE[r["wh"]] + 1e-6 and
        CAT_AMT[r["cat"]] - r["qty"] * r["price"] + r["moq"] * r["price"] <= CAT_BUDGET[r["cat"]] + 0.005 and
        SUP_CASH[r["sup"]] - r["qty"] * r["price"] * r["cash_ratio"] + r["moq"] * r["price"] * r["cash_ratio"]
        <= SUP_BY_CODE[r["sup"]][3] + 0.005)


def main_cause(r):
    if r["verdict"] != "需调整":
        return "—"
    if r["qty"] < r["moq"]:
        return "MOQ补足"
    if r["s"] >= 1.0:
        return "箱规取整"
    names = ["供应商周产能", "仓库可用库位", "品类采购预算", "供应商现金占用"]
    return names[r["scales"].index(min(r["scales"]))]


for r in ROWS:
    i = r["seq"] + 3                                     # 数据行 4..43
    sc = r["scales"]
    vals = [
        r["seq"], r["sku"], r["sku_name"], r["cat"], r["cat_name"],
        r["wh"], r["wh_name"], r["sup"], r["sup_name"],
        r["qty"], r["box"], r["moq"], r["price"], r["vol"], r["cash_ratio"],
        r["arrival"], r["expiry"], r["req_cover"],
        (f"=J{i}*M{i}", r["amt"]),
        (f"=J{i}*N{i}", r["vol_use"]),
        (f"=S{i}*O{i}", r["cash_use"]),
        (f"=Q{i}-P{i}", r["cover"]),
        (f'=IF(V{i}>=R{i},"达标","不达标")', "达标" if r["shelf_ok"] else "不达标"),
        r["cap"], WH_FREE[r["wh"]], CAT_BUDGET[r["cat"]], r["cash_cap"],
        (f"=SUMIFS($J${D_FIRST}:$J${D_LAST},$H${D_FIRST}:$H${D_LAST},H{i},"
         f"$D${D_FIRST}:$D${D_LAST},D{i})", PAIR_QTY[(r["sup"], r["cat"])]),
        (f"=SUMIFS($T${D_FIRST}:$T${D_LAST},$F${D_FIRST}:$F${D_LAST},F{i})",
         WH_VOL[r["wh"]]),
        (f"=SUMIFS($S${D_FIRST}:$S${D_LAST},$E${D_FIRST}:$E${D_LAST},E{i})",
         CAT_AMT[r["cat"]]),
        (f"=SUMIFS($U${D_FIRST}:$U${D_LAST},$H${D_FIRST}:$H${D_LAST},H{i})",
         SUP_CASH[r["sup"]]),
        (f"=MIN(1,X{i}/MAX(AB{i},1))", sc[0]),
        (f"=MIN(1,Y{i}/MAX(AC{i},1))", sc[1]),
        (f"=MIN(1,Z{i}/MAX(AD{i},1))", sc[2]),
        (f"=MIN(1,AA{i}/MAX(AE{i},1))", sc[3]),
        (f"=MIN(AF{i},AG{i},AH{i},AI{i})", r["s"]),
        (f"=J{i}*AJ{i}", r["fit"]),
        (f"=INT(AK{i}/K{i})*K{i}", r["n_box"]),
        (f"=IF(AND(AB{i}-J{i}+L{i}<=X{i}+0.000001,"
         f"AC{i}-J{i}*N{i}+L{i}*N{i}<=Y{i}+0.000001,"
         f"AD{i}-J{i}*M{i}+L{i}*M{i}<=Z{i}+0.005,"
         f"AE{i}-J{i}*M{i}*O{i}+L{i}*M{i}*O{i}<=AA{i}+0.005),1,0)",
         moq_feas_calc(r)),
        (f'=IF(W{i}="不达标",0,IF(J{i}<L{i},IF(AM{i}=1,L{i},0),IF(AL{i}>=L{i},AL{i},0)))',
         r["n"]),
        (f"=AN{i}*M{i}", r["amt_appr"]),
        (f"=AN{i}*N{i}", r["n"] * r["vol"]),
        (f"=AN{i}*M{i}*O{i}", r["n"] * r["price"] * r["cash_ratio"]),
        (f'=IF(AN{i}=J{i},"通过",IF(AN{i}>0,"需调整","阻断"))', r["verdict"]),
        (f'=IF(AR{i}<>"需调整","—",IF(J{i}<L{i},"MOQ补足",'
         f'IF(AJ{i}>=1,"箱规取整",INDEX({{"供应商周产能","仓库可用库位","品类采购预算","供应商现金占用"}},'
         f'MATCH(MIN(AF{i}:AI{i}),AF{i}:AI{i},0)))))', main_cause(r)),
        r["reason"],
    ]
    fmts = {10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: VOL4_FMT,
            15: PCT6_FMT, 16: DATE_FMT, 17: DATE_FMT, 18: INT_FMT,
            19: NUM2_FMT, 20: VOL4_FMT, 21: NUM2_FMT, 22: INT_FMT,
            24: INT_FMT, 25: VOL4_FMT, 26: NUM2_FMT, 27: NUM2_FMT,
            28: INT_FMT, 29: VOL4_FMT, 30: NUM2_FMT, 31: NUM2_FMT,
            32: RATIO6_FMT, 33: RATIO6_FMT, 34: RATIO6_FMT, 35: RATIO6_FMT,
            36: RATIO6_FMT, 37: NUM2_FMT, 38: INT_FMT, 39: INT_FMT,
            40: INT_FMT, 41: NUM2_FMT, 42: VOL4_FMT, 43: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
dtr = D_LAST + 1
tot_vals = {
    10: (f"=SUM(J{D_FIRST}:J{D_LAST})", TOTAL_QTY, INT_FMT),
    19: (f"=SUM(S{D_FIRST}:S{D_LAST})", TOTAL_AMT, NUM2_FMT),
    20: (f"=SUM(T{D_FIRST}:T{D_LAST})", TOTAL_VOL, VOL4_FMT),
    21: (f"=SUM(U{D_FIRST}:U{D_LAST})", TOTAL_CASH, NUM2_FMT),
    40: (f"=SUM(AN{D_FIRST}:AN{D_LAST})", APPR_QTY_V, INT_FMT),
    41: (f"=SUM(AO{D_FIRST}:AO{D_LAST})", APPR_AMT, NUM2_FMT),
    42: (f"=SUM(AP{D_FIRST}:AP{D_LAST})", APPR_VOL_V, VOL4_FMT),
    43: (f"=SUM(AQ{D_FIRST}:AQ{D_LAST})", APPR_CASH_V, NUM2_FMT),
    44: (f'=COUNTIF(AR{D_FIRST}:AR{D_LAST},"通过")&" / "&COUNTIF(AR{D_FIRST}:AR{D_LAST},"需调整")'
         f'&" / "&COUNTIF(AR{D_FIRST}:AR{D_LAST},"阻断")',
         f"{len(V_PASS)} / {len(V_ADJ)} / {len(V_BLK)}", None),
    45: (None, "—", None),
}
for col in range(1, len(det_head) + 1):
    f, cache, fmt = tot_vals.get(col, (None, None, None))
    if isinstance(f, str) and f.startswith("="):
        put(ws_det, dtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_det, dtr, col, f if f is not None else (cache if cache is not None else ""),
            fmt=fmt, bold=True)
put(ws_det, dtr, 1, "合计", bold=True)
autowidth(ws_det, [6, 9, 30, 9, 9, 9, 13, 9, 26, 11, 10, 9, 10, 11, 10,
                   11, 11, 12, 11, 11, 11, 10, 9, 12, 12, 12, 13,
                   14, 14, 14, 14, 10, 10, 10, 10, 10, 11, 10, 10,
                   10, 10, 11, 11, 11, 9, 10, 52])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 供应商×品类产能核验 ----
pair_head = ["供应商编码", "供应商名称", "品类编码", "品类", "周产能上限（件/周）",
             "申请数量合计（件）", "核减系数", "批准数量合计（件）", "批准金额合计（元）",
             "申请占用率", "批准占用率", "核验结论"]
for ccol, h in enumerate(pair_head, 1):
    put(ws_pair, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pair.cell(row=1, column=1,
             value=f"{ENTITY} · 供应商×品类周产能核验（{len(PAIR_KEYS)}个供货组合）").font = TITLE_FONT
ws_pair.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pair_head))
PAIR_ROWS = PAIR_KEYS
for ri, (sup, cat) in enumerate(PAIR_ROWS, P_FIRST):
    cap = pair_cap(sup, cat)
    pq = PAIR_QTY.get((sup, cat), 0.0)
    ap_q = appr_pair.get((sup, cat), 0.0)
    ap_amt = sum(r["amt_appr"] for r in ROWS if r["sup"] == sup and r["cat"] == cat)
    s_pair = min(1.0, cap / max(pq, 1.0))
    j_rate = pq / max(cap, 1.0)
    k_rate = ap_q / max(cap, 1.0)
    verdict = ("批准超限" if k_rate > 1.0 else
               ("申请超上限·已核减" if j_rate > 1.0 else "申请在限内"))
    vals = [
        sup, SUP_BY_CODE[sup][1], cat, CAT_NAME[cat], cap,
        (f"=SUMIFS({DS}!$J${D_FIRST}:$J${D_LAST},{DS}!$H${D_FIRST}:$H${D_LAST},A{ri},"
         f"{DS}!$D${D_FIRST}:$D${D_LAST},C{ri})", pq),
        (f"=MIN(1,E{ri}/MAX(F{ri},1))", s_pair),
        (f"=SUMIFS({DS}!$AN${D_FIRST}:$AN${D_LAST},{DS}!$H${D_FIRST}:$H${D_LAST},A{ri},"
         f"{DS}!$D${D_FIRST}:$D${D_LAST},C{ri})", ap_q),
        (f"=SUMIFS({DS}!$AO${D_FIRST}:$AO${D_LAST},{DS}!$H${D_FIRST}:$H${D_LAST},A{ri},"
         f"{DS}!$D${D_FIRST}:$D${D_LAST},C{ri})", ap_amt),
        (f"=F{ri}/MAX(E{ri},1)", j_rate),
        (f"=H{ri}/MAX(E{ri},1)", k_rate),
        (f'=IF(K{ri}>1,"批准超限",IF(J{ri}>1,"申请超上限·已核减","申请在限内"))', verdict),
    ]
    fmts = {1: None, 5: INT_FMT, 6: INT_FMT, 7: RATIO6_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: RATIO6_FMT, 11: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pair, ri, col, val, fmt=fmts.get(col))
ptr = P_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(F{P_FIRST}:F{P_LAST})", float(sum(PAIR_QTY.values())), INT_FMT),
        (None, None, None),
        (f"=SUM(H{P_FIRST}:H{P_LAST})", float(sum(appr_pair.values())), INT_FMT),
        (f"=SUM(I{P_FIRST}:I{P_LAST})", APPR_AMT, NUM2_FMT),
        (None, None, None), (None, None, None), (None, "—", None),
], 1):
    if f:
        put(ws_pair, ptr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_pair, ptr, col, cache if cache is not None else "", bold=True)
put(ws_pair, ptr, 1, "合计", bold=True)
autowidth(ws_pair, [10, 30, 10, 10, 15, 15, 10, 15, 15, 11, 11, 20])
wrap_all(ws_pair)
print("pair sheet done")

# ---- Sheet4 仓库库位核验 ----
wh_head = ["仓库编码", "仓库名称", "可用库位（m³）", "申请体积合计（m³）",
           "核减系数", "批准体积合计（m³）", "申请占用率", "批准占用率", "核验结论"]
for ccol, h in enumerate(wh_head, 1):
    put(ws_wh, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_wh.cell(row=1, column=1,
           value=f"{ENTITY} · 仓库可用库位核验（{len(WHS)}个仓库）").font = TITLE_FONT
ws_wh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(wh_head))
for ri, w in enumerate(WHS, W_FIRST):
    code = w[0]
    free = w[3]
    vol = WH_VOL.get(code, 0.0)
    ap_vol = appr_wh_vol.get(code, 0.0)
    s_wh = min(1.0, free / max(vol, 1.0))
    j_rate = vol / max(free, 1.0)
    k_rate = ap_vol / max(free, 1.0)
    verdict = ("批准超限" if k_rate > 1.0 else
               ("申请超库位·已核减" if j_rate > 1.0 else "申请在限内"))
    vals = [
        code, w[1], free,
        (f"=SUMIFS({DS}!$T${D_FIRST}:$T${D_LAST},{DS}!$F${D_FIRST}:$F${D_LAST},A{ri})", vol),
        (f"=MIN(1,C{ri}/MAX(D{ri},1))", s_wh),
        (f"=SUMIFS({DS}!$AP${D_FIRST}:$AP${D_LAST},{DS}!$F${D_FIRST}:$F${D_LAST},A{ri})", ap_vol),
        (f"=D{ri}/MAX(C{ri},1)", j_rate),
        (f"=F{ri}/MAX(C{ri},1)", k_rate),
        (f'=IF(H{ri}>1,"批准超限",IF(G{ri}>1,"申请超库位·已核减","申请在限内"))', verdict),
    ]
    fmts = {3: VOL4_FMT, 4: VOL4_FMT, 5: RATIO6_FMT, 6: VOL4_FMT,
            7: RATIO6_FMT, 8: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_wh, ri, col, val, fmt=fmts.get(col))
wtr = W_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{W_FIRST}:C{W_LAST})", WH_FREE_TOTAL, VOL4_FMT),
        (f"=SUM(D{W_FIRST}:D{W_LAST})", TOTAL_VOL, VOL4_FMT),
        (None, None, None),
        (f"=SUM(F{W_FIRST}:F{W_LAST})", APPR_VOL_V, VOL4_FMT),
        (None, None, None), (None, None, None), (None, "—", None),
], 1):
    if f:
        put(ws_wh, wtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_wh, wtr, col, cache if cache is not None else "", bold=True)
put(ws_wh, wtr, 1, "合计", bold=True)
autowidth(ws_wh, [10, 16, 13, 16, 10, 16, 11, 11, 20])
wrap_all(ws_wh)
print("wh sheet done")

# ---- Sheet5 品类预算核验 ----
cat_head = ["品类编码", "品类", "月度预算上限（元）", "申请金额合计（元）",
            "核减系数", "批准金额合计（元）", "申请占用率", "批准占用率", "核验结论"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 品类月度采购预算核验（{len(CATS)}个品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ri, c in enumerate(CATS, C_FIRST):
    code = c[0]
    budget = CAT_BUDGET[code]
    amt = CAT_AMT.get(code, 0.0)
    ap_amt = appr_cat_amt.get(code, 0.0)
    s_bud = min(1.0, budget / max(amt, 1.0))
    j_rate = amt / max(budget, 1.0)
    k_rate = ap_amt / max(budget, 1.0)
    verdict = ("批准超限" if k_rate > 1.0 else
               ("申请超预算·已核减" if j_rate > 1.0 else "申请在限内"))
    vals = [
        code, c[1], budget,
        (f"=SUMIFS({DS}!$S${D_FIRST}:$S${D_LAST},{DS}!$E${D_FIRST}:$E${D_LAST},A{ri})", amt),
        (f"=MIN(1,C{ri}/MAX(D{ri},1))", s_bud),
        (f"=SUMIFS({DS}!$AO${D_FIRST}:$AO${D_LAST},{DS}!$E${D_FIRST}:$E${D_LAST},A{ri})", ap_amt),
        (f"=D{ri}/MAX(C{ri},1)", j_rate),
        (f"=F{ri}/MAX(C{ri},1)", k_rate),
        (f'=IF(H{ri}>1,"批准超限",IF(G{ri}>1,"申请超预算·已核减","申请在限内"))', verdict),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: RATIO6_FMT, 6: NUM2_FMT,
            7: RATIO6_FMT, 8: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cat, ri, col, val, fmt=fmts.get(col))
ctr = C_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{C_FIRST}:C{C_LAST})", CAT_BUDGET_TOTAL, NUM2_FMT),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_AMT, NUM2_FMT),
        (None, None, None),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", APPR_AMT, NUM2_FMT),
        (None, None, None), (None, None, None), (None, "—", None),
], 1):
    if f:
        put(ws_cat, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cat, ctr, col, cache if cache is not None else "", bold=True)
put(ws_cat, ctr, 1, "合计", bold=True)
autowidth(ws_cat, [10, 12, 16, 16, 10, 16, 11, 11, 20])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet6 供应商现金占用核验 ----
sup_head = ["供应商编码", "供应商名称", "现金上限（元）", "申请现金合计（元）",
            "核减系数", "批准现金合计（元）", "申请占用率", "批准占用率", "核验结论"]
for ccol, h in enumerate(sup_head, 1):
    put(ws_sup, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sup.cell(row=1, column=1,
            value=f"{ENTITY} · 供应商月现金占用核验（{len(SUPS)}家）").font = TITLE_FONT
ws_sup.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sup_head))
for ri, s in enumerate(SUPS, U_FIRST):
    code = s[0]
    cap = s[3]
    cash = SUP_CASH.get(code, 0.0)
    ap_cash = appr_sup_cash.get(code, 0.0)
    s_cash = min(1.0, cap / max(cash, 1.0))
    j_rate = cash / max(cap, 1.0)
    k_rate = ap_cash / max(cap, 1.0)
    verdict = ("批准超限" if k_rate > 1.0 else
               ("申请超现金上限·已核减" if j_rate > 1.0 else "申请在限内"))
    vals = [
        code, s[1], cap,
        (f"=SUMIFS({DS}!$U${D_FIRST}:$U${D_LAST},{DS}!$H${D_FIRST}:$H${D_LAST},A{ri})", cash),
        (f"=MIN(1,C{ri}/MAX(D{ri},1))", s_cash),
        (f"=SUMIFS({DS}!$AQ${D_FIRST}:$AQ${D_LAST},{DS}!$H${D_FIRST}:$H${D_LAST},A{ri})", ap_cash),
        (f"=D{ri}/MAX(C{ri},1)", j_rate),
        (f"=F{ri}/MAX(C{ri},1)", k_rate),
        (f'=IF(H{ri}>1,"批准超限",IF(G{ri}>1,"申请超现金上限·已核减","申请在限内"))', verdict),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: RATIO6_FMT, 6: NUM2_FMT,
            7: RATIO6_FMT, 8: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sup, ri, col, val, fmt=fmts.get(col))
str_ = U_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{U_FIRST}:C{U_LAST})", SUP_CASH_CAP_TOTAL, NUM2_FMT),
        (f"=SUM(D{U_FIRST}:D{U_LAST})", TOTAL_CASH, NUM2_FMT),
        (None, None, None),
        (f"=SUM(F{U_FIRST}:F{U_LAST})", APPR_CASH_V, NUM2_FMT),
        (None, None, None), (None, None, None), (None, "—", None),
], 1):
    if f:
        put(ws_sup, str_, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sup, str_, col, cache if cache is not None else "", bold=True)
put(ws_sup, str_, 1, "合计", bold=True)
autowidth(ws_sup, [10, 30, 14, 16, 10, 16, 11, 11, 22])
wrap_all(ws_sup)
print("sup sheet done")

# ---- Sheet7/8/9 三类清单（跨表引用投影）----
def ref_cell(sheet_row, col_letter):
    return f"={DS}!{col_letter}{sheet_row}"


def write_list_sheet(ws, title_text, head, row_specs, widths, notes):
    for ccol, h in enumerate(head, 1):
        put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws.cell(row=1, column=1, value=title_text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    for ri, spec in enumerate(row_specs, 4):
        for col, val in enumerate(spec, 1):
            fmt = None
            if isinstance(val, tuple) and len(val) == 3:
                f_, c_, fmt = val
                val = (f_, c_) if isinstance(f_, str) and f_.startswith("=") \
                    else (f_ if f_ is not None else c_)
            put(ws, ri, col, val, fmt=fmt)
    autowidth(ws, widths)
    if notes:
        nr = 4 + len(row_specs) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(head))
            nr += 1


# 通过清单：序号/SKU/品类/仓/供应商/申请/批准/金额/到货/说明
pass_specs = []
for r in V_PASS:
    dr = r["seq"] + 3
    pass_specs.append([
        r["seq"],
        (ref_cell(dr, "B"), r["sku"]), (ref_cell(dr, "C"), r["sku_name"]),
        (ref_cell(dr, "E"), r["cat_name"]), (ref_cell(dr, "G"), r["wh_name"]),
        (ref_cell(dr, "I"), r["sup_name"]),
        (ref_cell(dr, "J"), r["qty"]), (ref_cell(dr, "AN"), r["n"]),
        (ref_cell(dr, "S"), r["amt"]), r["arrival"],
        (ref_cell(dr, "AR"), r["verdict"]), (ref_cell(dr, "AT"), r["reason"]),
    ])
pass_specs.append(["合计", "", "", "", "", "", (f"=SUM(G4:G{PA_LAST})", float(sum(r['qty'] for r in V_PASS)), INT_FMT),
                   (f"=SUM(H4:H{PA_LAST})", float(sum(r['n'] for r in V_PASS)), INT_FMT),
                   (f"=SUM(I4:I{PA_LAST})", float(sum(r['amt'] for r in V_PASS)), NUM2_FMT),
                   "", "", ""])
write_list_sheet(
    ws_pass,
    f"{ENTITY} · 通过清单（{len(V_PASS)}行，批准数量=申请数量）",
    ["序号", "SKU编码", "SKU名称", "品类", "仓库", "供应商",
     "申请数量（件）", "批准数量（件）", "申请金额（元）", "到货日期", "判定", "核验说明"],
    pass_specs,
    [6, 10, 32, 10, 14, 28, 12, 12, 13, 12, 8, 40],
    ["口径：本清单行与「候选行核验明细」通过判定行一一对应；批准数量=申请数量。"])
print("pass sheet done")

# 需调整清单
adj_specs = []
for r in V_ADJ:
    dr = r["seq"] + 3
    adj_specs.append([
        r["seq"],
        (ref_cell(dr, "B"), r["sku"]), (ref_cell(dr, "C"), r["sku_name"]),
        (ref_cell(dr, "E"), r["cat_name"]), (ref_cell(dr, "G"), r["wh_name"]),
        (ref_cell(dr, "I"), r["sup_name"]),
        (ref_cell(dr, "J"), r["qty"]), (ref_cell(dr, "AN"), r["n"]),
        (f"={DS}!AN{dr}-{DS}!J{dr}", r["n"] - r["qty"]),
        (ref_cell(dr, "AJ"), r["s"]), (ref_cell(dr, "AS"), main_cause(r)),
        (ref_cell(dr, "S"), r["amt"]), (ref_cell(dr, "AO"), r["amt_appr"]),
        r["arrival"], (ref_cell(dr, "AT"), r["reason"]),
    ])
adj_specs.append(["合计", "", "", "", "", "", "",
                  (f"=SUM(H4:H{AJ_LAST})", float(sum(r['n'] for r in V_ADJ)), INT_FMT),
                  (f"=SUM(I4:I{AJ_LAST})", float(sum(r['n'] - r['qty'] for r in V_ADJ)), INT_FMT),
                  "", "", "",
                  (f"=SUM(L4:L{AJ_LAST})", float(sum(r['amt'] for r in V_ADJ)), NUM2_FMT),
                  (f"=SUM(M4:M{AJ_LAST})", float(sum(r['amt_appr'] for r in V_ADJ)), NUM2_FMT),
                  "", ""])
write_list_sheet(
    ws_adj,
    f"{ENTITY} · 需调整清单（{len(V_ADJ)}行，须按批准数量执行）",
    ["序号", "SKU编码", "SKU名称", "品类", "仓库", "供应商",
     "申请数量（件）", "批准数量（件）", "调整数量（件）", "综合核减系数",
     "主要约束", "申请金额（元）", "批准金额（元）", "到货日期", "判定原因"],
    adj_specs,
    [6, 10, 30, 10, 14, 26, 12, 12, 12, 12, 12, 13, 13, 12, 52],
    ["口径：调整数量=批准数量-申请数量（MOQ补足为正值，资源核减为负值）；"
     "综合核减系数与主要约束取自「候选行核验明细」对应行。"])
print("adj sheet done")

# 阻断清单与替代建议
def alt_text(r):
    alt = r.get("alt")
    if alt:
        return (f"转由{alt['name']}供应（批次效期{alt['expiry'].isoformat()}，"
                f"覆盖{alt['cover']}天，周产能{alt['cap']}件）")
    return "建议拆分批次、顺延下单窗口或与供应商协商调整到货批次"


blk_specs = []
for r in V_BLK:
    dr = r["seq"] + 3
    blk_specs.append([
        r["seq"],
        (ref_cell(dr, "B"), r["sku"]), (ref_cell(dr, "C"), r["sku_name"]),
        (ref_cell(dr, "E"), r["cat_name"]), (ref_cell(dr, "G"), r["wh_name"]),
        (ref_cell(dr, "I"), r["sup_name"]),
        (ref_cell(dr, "J"), r["qty"]), r["arrival"],
        (ref_cell(dr, "V"), r["cover"]), (ref_cell(dr, "R"), r["req_cover"]),
        (ref_cell(dr, "AT"), r["reason"]), alt_text(r),
    ])
write_list_sheet(
    ws_blk,
    f"{ENTITY} · 阻断清单与替代供应商建议（{len(V_BLK)}行，不得进入执行清单）",
    ["序号", "SKU编码", "SKU名称", "品类", "仓库", "供应商", "申请数量（件）",
     "到货日期", "效期覆盖天数", "要求覆盖天数", "阻断原因", "替代供应商建议"],
    blk_specs,
    [6, 10, 30, 10, 14, 26, 12, 12, 12, 12, 60, 60],
    ["口径：阻断原因与「候选行核验明细」判定原因列一致；替代供应商建议按附件02口径"
     "（同品类供货、效期覆盖达标、产能上限>0）给出。"])
print("blk sheet done")

# ---- Sheet10 核验规则口径与边界判例 ----
rule_lines = [
    ("一、七项核验约束",
     "R1 MOQ最低起订量：申请<MOQ按申请口径复核补足可行性；资源核减后<MOQ判阻断。\n"
     "R2 箱规取整：批准数量向下取整至箱规整数倍（INT截断，不得进位）。\n"
     "R3 供应商周产能：同供应商×同品类申请合计≤周产能上限，超限组内等比核减。\n"
     "R4 仓库可用库位：同仓申请体积合计（数量×单件体积）≤可用库位，超限等比核减。\n"
     "R5 效期覆盖：批次效期-到货日≥要求覆盖天数，不达标判阻断并给替代供应商建议。\n"
     "R6 品类采购预算：同品类申请金额合计≤月度预算，超限等比核减。\n"
     "R7 供应商现金占用：同供应商申请现金合计（金额×现金比例）≤月现金上限，超限等比核减。"),
    ("二、核验顺序",
     "效期覆盖→MOQ分支→四系数核减（产能/库位/预算/现金取最小）→箱规取整→判定。"
     "综合系数=MIN(四系数)，各系数=MIN(1,上限÷组内申请合计)；组内各行同系数等比削减。"),
    ("三、判定分类",
     f"通过{len(V_PASS)}行（批准=申请）、需调整{len(V_ADJ)}行（资源核减/箱规取整/MOQ补足，"
     f"须给批准数量）、阻断{len(V_BLK)}行（效期不达标/MOQ补足超限/核减后低于MOQ，"
     "须给原因与替代供应商建议）。"),
    ("四、边界判例",
     "SKU-W02行15（WH-E SUP-02）效期覆盖恰=要求45天判达标，仍按资源约束核减至304件；"
     "SKU-T02行39申请8件恰=MOQ且全部约束通过判通过；SKU-S03行35申请12件恰=MOQ但WH-W库位"
     "核减后仅可批8件<MOQ判阻断；SKU-S03行34申请10件<MOQ补足12件后四组上限均不超判需调整"
     "（批准=12件）；SKU-P03行11申请20件<MOQ补足24件后WH-W库位超限判阻断。"),
    ("五、闭合校验",
     "通过+需调整+阻断=40行；各供应商×品类/仓库/品类/供应商四组批准占用均≤对应上限；"
     "申请金额-批准金额=核减金额，勾稽差=0.00元。"),
]
r = 3
for title, body in rule_lines:
    ws_rule.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws_rule.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws_rule.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_rule.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws_rule.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws_rule, [24, 110])
print("rule sheet done")

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货候选单约束核验结论总览（{N_ROWS}行，{PERIOD_TXT}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("候选补货行数", (f"=COUNTA({DS}!$A${D_FIRST}:$A${D_LAST})", N_ROWS), "行", "附件03明细台账"),
    ("覆盖SKU数", (f"=SUMPRODUCT(1/COUNTIF({DS}!$B${D_FIRST}:$B${D_LAST},{DS}!$B${D_FIRST}:$B${D_LAST}))",
                   len(SKU_CODES)), "个", "附件04 SKU主数据20个"),
    ("覆盖仓库数", (f"=COUNTA('{WH_S}'!$A${W_FIRST}:$A${W_LAST})", len(WHS)), "个", "附件04仓库表"),
    ("覆盖供应商数", (f"=COUNTA('{SUP_S}'!$A${U_FIRST}:$A${U_LAST})", len(SUPS)), "个", "附件04供应商表"),
    ("覆盖品类数", (f"=COUNTA('{CAT_S}'!$A${C_FIRST}:$A${C_LAST})", len(CATS)), "个", "附件04品类预算表"),
    ("通过行数", (f"=COUNTIF({DS}!$AR${D_FIRST}:$AR${D_LAST},\"通过\")", len(V_PASS)),
     "行", "判定=通过，批准数量=申请数量"),
    ("需调整行数", (f"=COUNTIF({DS}!$AR${D_FIRST}:$AR${D_LAST},\"需调整\")", len(V_ADJ)),
     "行", "资源核减/箱规取整/MOQ补足，须按批准数量执行"),
    ("阻断行数", (f"=COUNTIF({DS}!$AR${D_FIRST}:$AR${D_LAST},\"阻断\")", len(V_BLK)),
     "行", "效期不达标/MOQ补足超限/核减后低于MOQ"),
    ("通过占比", (f"=ROUND(COUNTIF({DS}!$AR${D_FIRST}:$AR${D_LAST},\"通过\")/COUNTA({DS}!$A${D_FIRST}:$A${D_LAST}),6)",
                   q6(len(V_PASS) / N_ROWS)), "比例", "通过行数÷候选行数，6位小数"),
    ("申请数量合计", (f"=SUM({DS}!$J${D_FIRST}:$J${D_LAST})", TOTAL_QTY), "件", "40行申请数量合计"),
    ("申请金额合计", (f"=SUM({DS}!$S${D_FIRST}:$S${D_LAST})", TOTAL_AMT), "元",
     "数量×标准单价，ROUND_HALF_UP"),
    ("批准数量合计", (f"=SUM({DS}!$AN${D_FIRST}:$AN${D_LAST})", APPR_QTY_V), "件",
     "通过=申请，需调整=批准，阻断=0"),
    ("批准金额合计", (f"=SUM({DS}!$AO${D_FIRST}:$AO${D_LAST})", APPR_AMT), "元", "批准数量×单价"),
    ("核减金额合计", (f"=SUM({DS}!$S${D_FIRST}:$S${D_LAST})-SUM({DS}!$AO${D_FIRST}:$AO${D_LAST})",
                   REDUCE_AMT), "元", "申请金额-批准金额"),
    ("核减率", (f"=ROUND((SUM({DS}!$S${D_FIRST}:$S${D_LAST})-SUM({DS}!$AO${D_FIRST}:$AO${D_LAST}))"
                f"/SUM({DS}!$S${D_FIRST}:$S${D_LAST}),6)",
                q6(REDUCE_AMT / TOTAL_AMT)), "比例", "核减金额÷申请金额"),
    ("申请现金占用合计", (f"=SUM({DS}!$U${D_FIRST}:$U${D_LAST})", TOTAL_CASH), "元",
     "申请金额×现金支付比例"),
    ("批准现金占用合计", (f"=SUM({DS}!$AQ${D_FIRST}:$AQ${D_LAST})", APPR_CASH_V), "元",
     "批准金额×现金支付比例"),
    ("申请体积合计", (f"=SUM({DS}!$T${D_FIRST}:$T${D_LAST})", TOTAL_VOL), "m³",
     "数量×单件体积"),
    ("批准体积合计", (f"=SUM({DS}!$AP${D_FIRST}:$AP${D_LAST})", APPR_VOL_V), "m³",
     "批准数量×单件体积"),
    ("效期不达标行数", (f"=COUNTIF({DS}!$W${D_FIRST}:$W${D_LAST},\"不达标\")", SHELF_FAIL_N),
     "行", "覆盖天数<要求覆盖天数，判阻断"),
    ("申请低于MOQ行数", (f"=SUMPRODUCT(({DS}!$J${D_FIRST}:$J${D_LAST}<{DS}!$L${D_FIRST}:$L${D_LAST})*1)",
                        MOQ_LT_N), "行", "申请数量<MOQ，进入补足可行性复核"),
    ("资源核减需调整行数", (f"=COUNTIFS({DS}!$AR${D_FIRST}:$AR${D_LAST},\"需调整\","
                           f"{DS}!$AJ${D_FIRST}:$AJ${D_LAST},\"<1\")", RES_ADJ_N),
     "行", "综合核减系数<1的需调整行"),
    ("系数未触发需调整行数", (f"=COUNTIFS({DS}!$AR${D_FIRST}:$AR${D_LAST},\"需调整\","
                            f"{DS}!$AJ${D_FIRST}:$AJ${D_LAST},\">=1\")", S1_ADJ_N),
     "行", "箱规取整或MOQ补足类需调整行"),
    ("含替代供应商建议行数", (f"=COUNTIF({DS}!$AT${D_FIRST}:$AT${D_LAST},\"*转由*\")", ALT_SUG_N),
     "行", "阻断原因含转由建议的行"),
    ("批准后超上限组数", (f"=COUNTIF('{PAIR_S}'!$L${P_FIRST}:$L${P_LAST},\"批准超限\")"
                        f"+COUNTIF('{WH_S}'!$I${W_FIRST}:$I${W_LAST},\"批准超限\")"
                        f"+COUNTIF('{CAT_S}'!$I${C_FIRST}:$I${C_LAST},\"批准超限\")"
                        f"+COUNTIF('{SUP_S}'!$I${U_FIRST}:$I${U_LAST},\"批准超限\")", 0),
     "组", "四组上限批准占用>1的组数，应=0"),
    ("产能组批准占用率峰值", (f"=MAX('{PAIR_S}'!$K${P_FIRST}:$K${P_LAST})", PAIR_K_MAX),
     "倍", "批准数量合计÷周产能上限最大值"),
    ("库位组批准占用率峰值", (f"=MAX('{WH_S}'!$H${W_FIRST}:$H${W_LAST})", WH_K_MAX),
     "倍", "批准体积合计÷可用库位最大值"),
    ("预算组批准占用率峰值", (f"=MAX('{CAT_S}'!$H${C_FIRST}:$H${C_LAST})", CAT_K_MAX),
     "倍", "批准金额合计÷月度预算最大值"),
    ("现金组批准占用率峰值", (f"=MAX('{SUP_S}'!$H${U_FIRST}:$H${U_LAST})", SUP_K_MAX),
     "倍", "批准现金合计÷月现金上限最大值"),
    ("全部闭合", (f"=IF(COUNTIF('{PAIR_S}'!$L${P_FIRST}:$L${P_LAST},\"批准超限\")"
                  f"+COUNTIF('{WH_S}'!$I${W_FIRST}:$I${W_LAST},\"批准超限\")"
                  f"+COUNTIF('{CAT_S}'!$I${C_FIRST}:$I${C_LAST},\"批准超限\")"
                  f"+COUNTIF('{SUP_S}'!$I${U_FIRST}:$I${U_LAST},\"批准超限\")=0,\"是\",\"否\")",
                  "是"), "判定", "批准占用全部≤上限即闭合"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {12, 18, 29, 30, 31, 32}:             # 占比/核减率/批准占用率峰值
                fmt = RATIO6_FMT
            elif isinstance(val[1], (int, float)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000:
                    fmt = NUM2_FMT
                elif abs(D(val[1])) < 1 and val[1] != 0:
                    fmt = RATIO6_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 二十一、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_补货候选单约束核验底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对公式单元格用缓存值复算关键勾稽
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2[DET]
ws_dv = wbv[DET]
ws_pv = wbv[PAIR_S]
ws_wv = wbv[WH_S]
ws_cv = wbv[CAT_S]
ws_uv = wbv[SUP_S]
ws_sv = wbv[SUM_S]
ws_pvv = wbv[PASS_S]
ws_av = wbv[ADJ_S]
ws_bv = wbv[BLK_S]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_ROWS:
    errors.append(f"明细行数 {n_rows} != {N_ROWS}")
sum_an = sum(D(ws_dv.cell(row=i, column=40).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_an - D(APPR_QTY_V)) > Decimal("0.005"):
    errors.append(f"批准数量合计 {sum_an} != {APPR_QTY_V}")
sum_ao = sum(D(ws_dv.cell(row=i, column=41).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_ao - D(APPR_AMT)) > Decimal("0.005"):
    errors.append(f"批准金额合计 {sum_ao} != {APPR_AMT}")
# 2) 判定分布
verdicts = {}
for i in range(D_FIRST, D_LAST + 1):
    v = ws_dv.cell(row=i, column=44).value
    verdicts[v] = verdicts.get(v, 0) + 1
if verdicts.get("通过") != len(V_PASS) or verdicts.get("需调整") != len(V_ADJ) \
        or verdicts.get("阻断") != len(V_BLK):
    errors.append(f"判定分布 {verdicts} != 通过{len(V_PASS)}/需调整{len(V_ADJ)}/阻断{len(V_BLK)}")
# 3) 批准占用不超上限（四组）
for i in range(P_FIRST, P_LAST + 1):
    cap = D(ws_pv.cell(row=i, column=5).value)
    ap = D(ws_pv.cell(row=i, column=8).value)
    if ap > cap + Decimal("0.005"):
        errors.append(f"产能组{i}批准{ap}>上限{cap}")
for i in range(W_FIRST, W_LAST + 1):
    cap = D(ws_wv.cell(row=i, column=3).value)
    ap = D(ws_wv.cell(row=i, column=6).value)
    if ap > cap + Decimal("0.0001"):
        errors.append(f"库位组{i}批准{ap}>上限{cap}")
for i in range(C_FIRST, C_LAST + 1):
    cap = D(ws_cv.cell(row=i, column=3).value)
    ap = D(ws_cv.cell(row=i, column=6).value)
    if ap > cap + Decimal("0.005"):
        errors.append(f"预算组{i}批准{ap}>上限{cap}")
for i in range(U_FIRST, U_LAST + 1):
    cap = D(ws_uv.cell(row=i, column=3).value)
    ap = D(ws_uv.cell(row=i, column=6).value)
    if ap > cap + Decimal("0.005"):
        errors.append(f"现金组{i}批准{ap}>上限{cap}")
# 4) 三类清单行数
n_pass = sum(1 for i in range(PA_FIRST, PA_LAST + 1) if ws_pvv.cell(row=i, column=1).value not in (None, ""))
n_adj = sum(1 for i in range(AJ_FIRST, AJ_LAST + 1) if ws_av.cell(row=i, column=1).value not in (None, ""))
n_blk = sum(1 for i in range(BK_FIRST, BK_LAST + 1) if ws_bv.cell(row=i, column=1).value not in (None, ""))
if n_pass != len(V_PASS) or n_adj != len(V_ADJ) or n_blk != len(V_BLK):
    errors.append(f"清单行数 通过{n_pass}/需调整{n_adj}/阻断{n_blk} 不符")
# 5) 总览关键值（B列）：行4=行数 B9=通过 B10=需调整 B11=阻断 B14=批准金额
sum_checks = [
    (4, 2, N_ROWS), (9, 2, len(V_PASS)), (10, 2, len(V_ADJ)), (11, 2, len(V_BLK)),
    (15, 2, APPR_QTY_V), (16, 2, APPR_AMT), (20, 2, APPR_CASH_V),
]
for rr, cc, exp in sum_checks:
    v = ws_sv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 二十二、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "base_date": BASE_DATE.isoformat(),
    "rows": N_ROWS,
    "skus": len(SKUS),
    "warehouses": len(WHS),
    "suppliers": len(SUPS),
    "categories": len(CATS),
    "supply_pairs": len(PAIR_CAP),
    "period": PERIOD_TXT,
    "total_qty": TOTAL_QTY,
    "total_amt": TOTAL_AMT,
    "total_cash": TOTAL_CASH,
    "total_vol": TOTAL_VOL,
    "approved_qty": APPR_QTY_V,
    "approved_amt": APPR_AMT,
    "approved_cash": APPR_CASH_V,
    "approved_vol": APPR_VOL_V,
    "reduce_amt": REDUCE_AMT,
    "verdicts": {"通过": len(V_PASS), "需调整": len(V_ADJ), "阻断": len(V_BLK)},
    "shelf_fail_rows": SHELF_FAIL_N,
    "moq_lt_rows": MOQ_LT_N,
    "resource_adjust_rows": RES_ADJ_N,
    "coef1_adjust_rows": S1_ADJ_N,
    "alt_suggestion_rows": ALT_SUG_N,
    "attachments": [
        "附件01_补货候选单约束核验任务总账.xlsx",
        "附件02_补货约束核验规则规范.xlsx",
        "附件03_候选补货行明细台账.xlsx",
        "附件04_SKU供应商与约束参数表.xlsx",
        "附件05_核验结果归集与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_补货候选单约束核验底稿.xlsx",
    "assertions": {
        "rows_eq_40": N_ROWS == 40,
        "verdicts_sum_40": len(V_PASS) + len(V_ADJ) + len(V_BLK) == N_ROWS,
        "pass_exists": len(V_PASS) >= 10,
        "adj_exists": len(V_ADJ) >= 10,
        "blk_exists": len(V_BLK) >= 5,
        "shelf_block_exists": SHELF_FAIL_N >= 4,
        "moq_adjust_exists": any(r["verdict"] == "需调整" and r["qty"] < r["moq"] for r in ROWS),
        "moq_block_exists": any(r["verdict"] == "阻断" and r["qty"] < r["moq"] for r in ROWS),
        "resource_block_exists": any("核减后可批" in r["reason"] for r in ROWS),
        "box_adjust_exists": any(r["verdict"] == "需调整" and r["s"] >= 1.0 and r["qty"] >= r["moq"]
                                 for r in ROWS),
        "alt_suggestion_exists": ALT_SUG_N >= 5,
        "boundary_shelf_row15": next(r for r in ROWS if r["seq"] == 15)["shelf_ok"] is True,
        "boundary_moq_pass_row39": next(r for r in ROWS if r["seq"] == 39)["verdict"] == "通过",
        "boundary_moq_adj_row34": next(r for r in ROWS if r["seq"] == 34)["n"] == 12,
        "approved_qty_eq_detail": abs(sum_an - D(APPR_QTY_V)) <= Decimal("0.005"),
        "approved_amt_eq_detail": abs(sum_ao - D(APPR_AMT)) <= Decimal("0.005"),
        "closure_all_within_caps": not errors,
        "cache_verify_clean": not cache_errors,
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb2.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
# 禁用品牌词扫描（xlsx 内部 XML 全量）
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
brand_hits = []
for _p in [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))
stats["assertions"]["banned_token_scan_clean"] = not brand_hits
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
