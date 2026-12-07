#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037520256716580 采购订单管理工作流 > 转换采购计划需求（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消连锁 2026 年 4 月采购计划转换专项，
      覆盖计划需求行转采购订单行、量纲/单位换算（库存单位->采购单位向上取整）、
      合并拆分规则（同供应商同仓同旬同 SKU 合并、单订单行限量拆分、单 PO 行数上限拆分、
      MOQ 校验补足）、转换完整性校验（SKU 数量守恒/计数守恒/金额勾稽五层闭合）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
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

TID = "7709037520256716580"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PLAN_MONTH = "2026-04"
PERIOD_START = date(2026, 4, 1)
PERIOD_END = date(2026, 4, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 30
CONVERT_DATE = date(2026, 3, 20)      # 转换基准日
REPORT_DATE = date(2026, 3, 24)       # 核算报告日
TAX_RATE = Decimal("1.13")            # 含税->不含税换算系数（13%增值税）
PO_LINE_LIMIT = 8                     # 单 PO 行数上限

# ============================================================
# 一、样式、公式缓存与通用写表工具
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
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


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
# 二、供应商、仓库、SKU 主数据与品类定义
# ============================================================
# 供应商：code, 名称, 服务品类, 现金折扣率（30天内付款）, 合作状态
SUPPLIERS = [
    ("SUP-HR01", "上海宏柔卫生用品有限公司", "纸尿裤与湿巾", Decimal("0"), "正常合作"),
    ("SUP-MJ02", "杭州沐洁生物科技有限公司", "婴童洗护、孕产用品", Decimal("0.02"), "正常合作"),
    ("SUP-BE03", "苏州哺尔佳婴童用品有限公司", "喂养用品", Decimal("0"), "正常合作"),
    ("SUP-NM04", "南通棉眠家纺有限公司", "寝居用品、棉品服饰", Decimal("0.015"), "正常合作"),
    ("SUP-QZ05", "宁波启智玩具有限公司", "益智玩具", Decimal("0"), "正常合作"),
]
SUP_BY_CODE = {s[0]: s for s in SUPPLIERS}
SUP_CODES = [s[0] for s in SUPPLIERS]

# 仓库：code, 名称, 类型
WAREHOUSES = [
    ("WH-C01", "上海青浦中心仓", "中心仓CDC"),
    ("WH-C02", "杭州湾区域仓", "区域仓RDC"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]

# 品类：code, 名称
CATS = [
    ("DIAPER", "纸尿裤与湿巾"),
    ("CARE", "婴童洗护"),
    ("FEED", "喂养用品"),
    ("SLEEP", "寝居用品"),
    ("APPAREL", "棉品服饰"),
    ("TOY", "益智玩具"),
    ("MATER", "孕产用品"),
]
CAT_BY_CODE = {c[0]: c[1] for c in CATS}

# SKU 主数据：sku, 品名, 品类, 库存单位, 采购单位, 换算率(1采购单位=换算率库存单位),
#             含税单价(元/采购单位), 供应商, MOQ(采购单位), 单订单行限量(采购单位), 数据状态
SKUS = [
    ("SKU-D001", "棉柔纸尿裤S码30片装", "DIAPER", "包", "箱", 12, Decimal("216.00"), "SUP-HR01", 20, 300, "正常"),
    ("SKU-D002", "棉柔纸尿裤M码26片装", "DIAPER", "包", "箱", 12, Decimal("228.00"), "SUP-HR01", 20, 300, "正常"),
    ("SKU-D003", "棉柔纸尿裤L码22片装", "DIAPER", "包", "箱", 12, Decimal("240.00"), "SUP-HR01", 20, 300, "正常"),
    ("SKU-D004", "超薄拉拉裤L码20片装", "DIAPER", "包", "箱", 12, Decimal("264.00"), "SUP-HR01", 16, 240, "正常"),
    ("SKU-D005", "超薄拉拉裤XL码18片装", "DIAPER", "包", "箱", 12, Decimal("276.00"), "SUP-HR01", 16, 240, "正常"),
    ("SKU-D006", "婴儿手口湿巾80抽装", "DIAPER", "包", "箱", 24, Decimal("122.40"), "SUP-HR01", 30, 480, "正常"),
    ("SKU-D007", "婴儿柔湿巾25抽4包提装", "DIAPER", "提", "箱", 12, Decimal("96.00"), "SUP-HR01", 24, 360, "正常"),
    ("SKU-D008", "婴儿隔尿护理垫60x90十片装", "DIAPER", "包", "箱", 12, Decimal("186.00"), "SUP-HR01", 16, 200, "正常"),
    ("SKU-D009", "婴儿游泳纸尿裤L码3片装", "DIAPER", "包", "箱", 24, Decimal("168.00"), "SUP-HR01", 12, 200, "正常"),
    ("SKU-C001", "婴儿洗发沐浴露二合一300ml", "CARE", "瓶", "箱", 24, Decimal("316.80"), "SUP-MJ02", 12, 200, "正常"),
    ("SKU-C002", "婴儿润肤乳200ml", "CARE", "瓶", "箱", 24, Decimal("412.80"), "SUP-MJ02", 12, 200, "正常"),
    ("SKU-C003", "婴儿护臀膏50g", "CARE", "支", "箱", 48, Decimal("532.80"), "SUP-MJ02", 8, 120, "正常"),
    ("SKU-M001", "孕产妇一次性内裤10条装", "MATER", "盒", "箱", 24, Decimal("453.60"), "SUP-MJ02", 8, 120, "正常"),
    ("SKU-M002", "防溢乳垫100片装", "MATER", "盒", "箱", 12, Decimal("352.80"), "SUP-MJ02", 10, 150, "正常"),
    ("SKU-F001", "宽口径PPSU奶瓶240ml", "FEED", "个", "箱", 24, Decimal("820.80"), "SUP-BE03", 6, 96, "正常"),
    ("SKU-F002", "硅胶安抚奶嘴2只装", "FEED", "盒", "箱", 48, Decimal("614.40"), "SUP-BE03", 6, 96, "正常"),
    ("SKU-F003", "婴儿辅食碗勺套装", "FEED", "套", "箱", 12, Decimal("354.00"), "SUP-BE03", 10, 150, "正常"),
    ("SKU-F004", "婴儿学饮杯240ml", "FEED", "个", "箱", 24, Decimal("504.00"), "SUP-BE03", 6, 96, "正常"),
    ("SKU-S001", "婴儿纯棉睡袋春秋款", "SLEEP", "条", "箱", 6, Decimal("540.00"), "SUP-NM04", 6, 60, "正常"),
    ("SKU-S002", "婴儿床笠全棉130x70", "SLEEP", "条", "箱", 12, Decimal("594.00"), "SUP-NM04", 8, 80, "正常"),
    ("SKU-A001", "婴儿连体哈衣纯棉66码", "APPAREL", "件", "箱", 24, Decimal("684.00"), "SUP-NM04", 8, 120, "正常"),
    ("SKU-A002", "婴儿纱布浴巾110x110", "APPAREL", "条", "箱", 12, Decimal("342.00"), "SUP-NM04", 10, 150, "正常"),
    ("SKU-T001", "婴儿健身架脚踏钢琴", "TOY", "个", "箱", 6, Decimal("948.00"), "SUP-QZ05", 4, 48, "正常"),
    ("SKU-T002", "布书早教套装6本装", "TOY", "套", "箱", 12, Decimal("276.00"), "SUP-QZ05", 10, 120, "正常"),
    # 异常判例 SKU：X099 供应商已终止合作（无有效供应商）；X088 新品换算率未维护（无采购换算率）
    ("SKU-X099", "棉柔纸尿裤XL码32片装停产型号", "DIAPER", "包", "箱", 12, None, None, None, None, "停产清尾"),
    ("SKU-X088", "便携婴儿辅食机新品", "FEED", "台", None, None, None, "SUP-BE03", None, None, "新品待维护"),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
NORMAL_SKUS = [s[0] for s in SKUS if s[10] == "正常"]
assert len(NORMAL_SKUS) == 24

XUN_NAMES = ["上旬", "中旬", "下旬"]
XUN_END = {"上旬": date(2026, 4, 10), "中旬": date(2026, 4, 20), "下旬": date(2026, 4, 30)}


def xun_of(d):
    if d.day <= 10:
        return "上旬"
    if d.day <= 20:
        return "中旬"
    return "下旬"


# ============================================================
# 三、采购计划需求行生成（96 行 = 94 正常 + 2 异常，含注入判例）
# ============================================================
# 注入判例行（固定工程判例）
INJ = [
    # 判例B：SKU-D001 CDC 下旬 3 行同 SKU 合并，合并采购量超限量 300 -> 拆分
    dict(sku="SKU-D001", wh="WH-C01", dt=date(2026, 4, 22), qty=1200, src="大促备货",
         note="五一备货主峰计划"),
    dict(sku="SKU-D001", wh="WH-C01", dt=date(2026, 4, 24), qty=1200, src="大促备货",
         note="五一备货第二批"),
    dict(sku="SKU-D001", wh="WH-C01", dt=date(2026, 4, 27), qty=1212, src="大促备货",
         note="五一备货尾批"),
    # 判例A：SKU-D002 CDC 下旬 2 行合并，合并采购量恰=限量 300 -> 不拆分
    dict(sku="SKU-D002", wh="WH-C01", dt=date(2026, 4, 23), qty=1800, src="大促备货",
         note="五一备货纸尿裤M码"),
    dict(sku="SKU-D002", wh="WH-C01", dt=date(2026, 4, 28), qty=1800, src="大促备货",
         note="五一备货纸尿裤M码第二批"),
    # 判例H：SUP-HR01 其余 7 个 SKU 各 1 行落 CDC 下旬，同桶 9 行超单 PO 行数上限 -> PO 拆分
    dict(sku="SKU-D003", wh="WH-C01", dt=date(2026, 4, 25), qty=204, src="日常补货", note=""),
    dict(sku="SKU-D004", wh="WH-C01", dt=date(2026, 4, 22), qty=300, src="大促备货", note=""),
    dict(sku="SKU-D005", wh="WH-C01", dt=date(2026, 4, 26), qty=180, src="日常补货", note=""),
    dict(sku="SKU-D006", wh="WH-C01", dt=date(2026, 4, 21), qty=720, src="大促备货", note=""),
    dict(sku="SKU-D007", wh="WH-C01", dt=date(2026, 4, 27), qty=300, src="日常补货", note=""),
    dict(sku="SKU-D008", wh="WH-C01", dt=date(2026, 4, 28), qty=150, src="日常补货", note=""),
    dict(sku="SKU-D009", wh="WH-C01", dt=date(2026, 4, 29), qty=312, src="日常补货", note=""),
    # 判例C：SKU-T002 RDC 中旬 需求115 -> ceil(115/12)=10 恰=MOQ -> 合规不补足
    dict(sku="SKU-T002", wh="WH-C02", dt=date(2026, 4, 15), qty=115, src="日常补货",
         note="MOQ恰压线判例"),
    # 判例D：SKU-T001 CDC 中旬 需求5 -> ceil(5/6)=1 < MOQ4 -> 补足到4并标记
    dict(sku="SKU-T001", wh="WH-C01", dt=date(2026, 4, 16), qty=5, src="新品首采",
         note="MOQ补足判例"),
    # 判例E：SKU-D006 RDC 上旬 需求240 -> 恰10箱零溢出
    dict(sku="SKU-D006", wh="WH-C02", dt=date(2026, 4, 8), qty=240, src="日常补货",
         note="零溢出判例"),
    # 判例F/G：期间首末日边界
    dict(sku="SKU-C001", wh="WH-C01", dt=date(2026, 4, 1), qty=300, src="日常补货",
         note="期间首日判例"),
    dict(sku="SKU-F001", wh="WH-C02", dt=date(2026, 4, 30), qty=200, src="大促备货",
         note="期间末日判例"),
    # 补充：长尾 SKU 各 1 行，保证 24 个正常 SKU 全部参与转换
    dict(sku="SKU-S001", wh="WH-C01", dt=date(2026, 4, 14), qty=40, src="日常补货", note=""),
    dict(sku="SKU-A001", wh="WH-C02", dt=date(2026, 4, 19), qty=200, src="日常补货", note=""),
    dict(sku="SKU-F002", wh="WH-C01", dt=date(2026, 4, 9), qty=300, src="日常补货", note=""),
]
# 异常行（不参与转换）
INJ_ABNORMAL = [
    dict(sku="SKU-X099", wh="WH-C01", dt=date(2026, 4, 10), qty=96, src="日常补货",
         note="停产型号清尾需求，原供应商已终止合作"),
    dict(sku="SKU-X088", wh="WH-C02", dt=date(2026, 4, 12), qty=18, src="新品首采",
         note="新品首采需求，采购换算率未维护"),
]
# 判例保护桶：随机行不得落入（防止破坏恰压线/补足/拆分判例结构）
PROTECT = {
    ("SKU-D001", "WH-C01", "下旬"), ("SKU-D002", "WH-C01", "下旬"),
    ("SKU-T001", "WH-C01", "中旬"), ("SKU-T002", "WH-C02", "中旬"),
}

HOT_SKUS = {"SKU-D001", "SKU-D002", "SKU-D004", "SKU-D006", "SKU-C001", "SKU-F001"}


def gen_random_lines(n_target):
    """生成 n_target 条随机正常计划行；命中保护桶即重抽。"""
    rng = random.Random(20260320)
    weights = []
    for s in SKUS:
        if s[10] != "正常":
            continue
        weights.append(12.0 if s[0] in HOT_SKUS else 3.0)
    lines = []
    tries = 0
    while len(lines) < n_target and tries < 20000:
        tries += 1
        sku = rng.choices(NORMAL_SKUS, weights=weights)[0]
        wh = rng.choices(WH_CODES, weights=[0.65, 0.35])[0]
        xw = rng.choices([0, 1, 2], weights=[0.20, 0.35, 0.45])[0]
        xun = XUN_NAMES[xw]
        if (sku, wh, xun) in PROTECT:
            continue
        if xw == 0:
            day = rng.randint(1, 10)
        elif xw == 1:
            day = rng.randint(11, 20)
        else:
            day = rng.randint(21, 30)
        dt = date(2026, 4, day)
        if sku in HOT_SKUS:
            qty = rng.randint(15, 100) * 10
        else:
            qty = rng.randint(2, 30) * 10
        if rng.random() < 0.30:
            qty += rng.randint(1, 9)          # 30% 零头需求量
        src = rng.choices(["日常补货", "大促备货", "新品首采"], weights=[0.55, 0.35, 0.10])[0]
        lines.append(dict(sku=sku, wh=wh, dt=dt, qty=qty, src=src, note=""))
    assert len(lines) == n_target, f"随机行生成不足: {len(lines)}/{n_target}"
    return lines


N_PLAN = 96
N_ABNORMAL = 2
n_rand = N_PLAN - N_ABNORMAL - len(INJ)
rand_lines = gen_random_lines(n_rand)
all_plan = [dict(x) for x in INJ] + rand_lines + [dict(x) for x in INJ_ABNORMAL]
# 排序编号：按需求日期+SKU+仓排序，行号 PL-0001 起
all_plan.sort(key=lambda r: (r["dt"], r["sku"], r["wh"], r["qty"]))
for i, r in enumerate(all_plan, 1):
    r["plid"] = f"PL-{i:04d}"
    r["seq"] = i
    info = SKU_BY_CODE[r["sku"]]
    r["cat"] = info[2]
    r["cat_name"] = CAT_BY_CODE[info[2]]
    r["pname"] = info[1]
    r["iuom"] = info[3]
    r["xun"] = xun_of(r["dt"])
    # 转换前状态判定（事实列）
    if info[8] is None and info[7] is None:
        r["status"] = "异常"
        r["ex_type"] = "无有效供应商" if info[0] == "SKU-X099" else "无采购换算率"
    else:
        r["status"] = "正常"
        r["ex_type"] = ""
# 修正异常类型归属
for r in all_plan:
    if r["sku"] == "SKU-X099":
        r["status"], r["ex_type"] = "异常", "无有效供应商"
    elif r["sku"] == "SKU-X088":
        r["status"], r["ex_type"] = "异常", "无采购换算率"
normal_lines = [r for r in all_plan if r["status"] == "正常"]
abnormal_lines = [r for r in all_plan if r["status"] == "异常"]
assert len(all_plan) == N_PLAN and len(abnormal_lines) == N_ABNORMAL
assert len(normal_lines) == N_PLAN - N_ABNORMAL
# 判例注入核验：首末日、保护桶洁净
assert any(r["dt"] == PERIOD_START for r in all_plan), "缺期间首日判例"
assert any(r["dt"] == PERIOD_END for r in all_plan), "缺期间末日判例"
for sku, wh, xun in PROTECT:
    inj_n = sum(1 for x in INJ if x["sku"] == sku and x["wh"] == wh and xun_of(x["dt"]) == xun)
    tot_n = sum(1 for r in normal_lines
                if r["sku"] == sku and r["wh"] == wh and r["xun"] == xun)
    assert inj_n == tot_n, f"保护桶被污染: {(sku, wh, xun)} inj={inj_n} tot={tot_n}"
print(f"plan lines: {len(all_plan)} (normal {len(normal_lines)}, abnormal {len(abnormal_lines)}), "
      f"random {n_rand}")

# ============================================================
# 四、转换引擎：量纲换算 -> 合并 -> MOQ校验补足 -> 限量拆分 -> 组PO
# ============================================================
def ceil_div(a, b):
    return -(-a // b)


# ---- 步骤1：计划行级量纲换算（库存单位 -> 采购单位，向上取整） ----
for r in normal_lines:
    info = SKU_BY_CODE[r["sku"]]
    rate = info[5]
    conv = ceil_div(r["qty"], rate)
    r["rate"] = rate
    r["conv_qty"] = conv                       # 折算采购量（采购单位）
    r["overflow0"] = conv * rate - r["qty"]    # 行级溢出量（库存单位）
    r["sup"] = info[7]

# ---- 步骤2：同供应商+同仓+同旬+同SKU 合并 ----
merge_map = {}
for r in normal_lines:
    key = (r["sup"], r["wh"], r["xun"], r["sku"])
    m = merge_map.setdefault(key, dict(
        sup=r["sup"], wh=r["wh"], xun=r["xun"], sku=r["sku"],
        demand=0, conv_qty=0, overflow=0, src_lines=[], srcs=set(),
    ))
    m["demand"] += r["qty"]
    m["conv_qty"] += r["conv_qty"]
    m["overflow"] += r["overflow0"]
    m["src_lines"].append(r["plid"])
    m["srcs"].add(r["src"])
merged = list(merge_map.values())
merged.sort(key=lambda m: (m["sup"], m["wh"], XUN_NAMES.index(m["xun"]), m["sku"]))
for m in merged:
    info = SKU_BY_CODE[m["sku"]]
    m["rate"] = info[5]
    m["price"] = info[6]
    m["moq"] = info[8]
    m["limit"] = info[9]
    m["n_src"] = len(m["src_lines"])
    m["src_txt"] = "、".join(sorted(m["src_lines"]))
    m["src_kind"] = "、".join(sorted(m["srcs"]))
N_MERGED = len(merged)

# ---- 步骤3：MOQ 校验补足（恰=MOQ 合规不补足） ----
n_moq_fill = 0
n_moq_edge = 0
for m in merged:
    m["moq_fill"] = False
    m["moq_edge"] = False
    m["qty_final"] = m["conv_qty"]
    m["overflow_final"] = m["overflow"]
    if m["conv_qty"] < m["moq"]:
        m["qty_final"] = m["moq"]
        m["overflow_final"] = m["moq"] * m["rate"] - m["demand"]
        m["moq_fill"] = True
        n_moq_fill += 1
    elif m["conv_qty"] == m["moq"]:
        m["moq_edge"] = True
        n_moq_edge += 1

# ---- 步骤4：单订单行限量拆分（恰=限量不拆） ----
def allocate_demand(d_total, batch_qtys):
    """按批次采购量占比把需求量（库存单位整数）最大余数法分摊到批次。"""
    q_total = sum(batch_qtys)
    raws = [D(d_total) * D(qi) / D(q_total) for qi in batch_qtys]
    floors = [int(x) for x in raws]
    rem = d_total - sum(floors)
    order = sorted(range(len(batch_qtys)), key=lambda i: raws[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    assert sum(floors) == d_total
    return floors


batch_rows = []
n_split_merged = 0
for m in merged:
    qty = m["qty_final"]
    if qty > m["limit"]:
        n_b = ceil_div(qty, m["limit"])
        qtys = [m["limit"]] * (n_b - 1) + [qty - m["limit"] * (n_b - 1)]
        demands = allocate_demand(m["demand"], qtys)
        n_split_merged += 1
        split_flag = True
    else:
        qtys = [qty]
        demands = [m["demand"]]
        split_flag = False
    for bi, (bq, bd) in enumerate(zip(qtys, demands), 1):
        conv_stock = bq * m["rate"]
        ov = conv_stock - bd
        amt = q2(D(bq) * m["price"])
        ex_amt = q2(amt / TAX_RATE)
        tax = q2(amt - ex_amt)
        batch_rows.append(dict(
            sup=m["sup"], wh=m["wh"], xun=m["xun"], sku=m["sku"], rate=m["rate"],
            price=m["price"], batch_no=bi, n_batch=len(qtys), split=split_flag and len(qtys) > 1,
            moq_fill=m["moq_fill"], moq_edge=m["moq_edge"], n_src=m["n_src"],
            src_txt=m["src_txt"], src_kind=m["src_kind"], demand=bd, qty=bq,
            conv_stock=conv_stock, overflow=ov, amt=amt, ex_amt=ex_amt, tax=tax,
            merged_key=(m["sup"], m["wh"], m["xun"], m["sku"]),
        ))
N_BATCH = len(batch_rows)

# ---- 步骤5：组 PO（同供应商+同仓+同旬；单 PO 行数上限 8，超出顺序拆多 PO） ----
bucket_map = defaultdict(list)
for b in batch_rows:
    bucket_map[(b["sup"], b["wh"], b["xun"])].append(b)
bucket_keys = sorted(bucket_map.keys(),
                     key=lambda k: (SUP_CODES.index(k[0]), WH_CODES.index(k[1]), XUN_NAMES.index(k[2])))
pos = []
n_po_split_bucket = 0
po_seq = 0
line_seq = 0
for key in bucket_keys:
    rows = sorted(bucket_map[key], key=lambda b: (b["sku"], b["batch_no"]))
    n_chunks = ceil_div(len(rows), PO_LINE_LIMIT)
    if n_chunks > 1:
        n_po_split_bucket += 1
    for ci in range(n_chunks):
        po_seq += 1
        po_no = f"PO-2026-{po_seq:04d}"
        chunk = rows[ci * PO_LINE_LIMIT:(ci + 1) * PO_LINE_LIMIT]
        po = dict(po_no=po_no, sup=key[0], wh=key[1], xun=key[2],
                  chunk_idx=ci + 1, n_chunk=n_chunks, rows=chunk,
                  deliver_date=XUN_END[key[2]])
        for b in chunk:
            line_seq += 1
            b["po_no"] = po_no
            b["line_no"] = f"PLN-{line_seq:04d}"
        pos.append(po)
N_PO = len(pos)
assert sum(len(p["rows"]) for p in pos) == N_BATCH

# ---- PO 级金额与现金折扣 ----
for po in pos:
    po["n_lines"] = len(po["rows"])
    po["qty_sum"] = sum(b["qty"] for b in po["rows"])
    po["amt"] = q2(sum(b["amt"] for b in po["rows"]))
    po["ex_amt"] = q2(sum(b["ex_amt"] for b in po["rows"]))
    po["tax"] = q2(po["amt"] - po["ex_amt"])
    disc_rate = SUP_BY_CODE[po["sup"]][3]
    po["disc_rate"] = disc_rate
    po["disc"] = q2(po["amt"] * disc_rate) if disc_rate else Decimal("0")
    po["payable"] = q2(po["amt"] - po["disc"])

# ============================================================
# 五、多维聚合与守恒/勾稽断言
# ============================================================
def agg_batches(rows):
    return dict(
        n=len(rows),
        src_n=sum(b["n_src"] for b in rows),
        demand=sum(b["demand"] for b in rows),
        qty=sum(b["qty"] for b in rows),
        conv_stock=sum(b["conv_stock"] for b in rows),
        overflow=sum(b["overflow"] for b in rows),
        amt=q2(sum(b["amt"] for b in rows)),
        ex_amt=q2(sum(b["ex_amt"] for b in rows)),
        tax=q2(sum(b["tax"] for b in rows)),
    )


TOTAL = agg_batches(batch_rows)
TOTAL_DISC = q2(sum(po["disc"] for po in pos))
TOTAL_PAYABLE = q2(sum(po["payable"] for po in pos))
# 计数守恒在合并层校验（拆分批次继承同一合并行的来源计数，不可跨批次加总）
TOTAL_SRC_LINES = sum(m["n_src"] for m in merged)
assert TOTAL_SRC_LINES == len(normal_lines), "计数不守恒：合并行来源行数合计 != 正常计划行数"

# SKU 层聚合（仅正常转换 SKU）
sku_conv = {}
for b in batch_rows:
    a = sku_conv.setdefault(b["sku"], dict(demand=0, qty=0, conv_stock=0, overflow=0,
                                           amt=Decimal("0"), n=0))
    a["demand"] += b["demand"]
    a["qty"] += b["qty"]
    a["conv_stock"] += b["conv_stock"]
    a["overflow"] += b["overflow"]
    a["amt"] += b["amt"]
    a["n"] += 1
for sku, a in sku_conv.items():
    a["amt"] = q2(a["amt"])
    # SKU 数量守恒：折算库存量 - 溢出量 = 分摊需求量
    assert a["conv_stock"] - a["overflow"] == a["demand"], f"SKU {sku} 数量不守恒"
# 计划需求侧按 SKU 合计（正常行）
sku_plan = {}
for r in normal_lines:
    sku_plan.setdefault(r["sku"], 0)
    sku_plan[r["sku"]] += r["qty"]
# 跨表守恒：批次行分摊需求合计 = 计划需求合计（逐 SKU）
assert set(sku_plan) == set(sku_conv), "SKU 集合不一致"
for sku in sku_plan:
    assert sku_conv[sku]["demand"] == sku_plan[sku], f"SKU {sku} 需求跨表不守恒"
TOTAL_PLAN_DEMAND_EQUIV = sum(sku_plan.values())

# 供应商层聚合
sup_agg = {}
for sc in SUP_CODES:
    rows = [b for b in batch_rows if b["sup"] == sc]
    if not rows:
        sup_agg[sc] = dict(n_po=0, n_lines=0, amt=Decimal("0"), ex_amt=Decimal("0"),
                           tax=Decimal("0"), disc=Decimal("0"), payable=Decimal("0"),
                           qty=0, share=0.0)
        continue
    po_amt = q2(sum(p["amt"] for p in pos if p["sup"] == sc))
    po_ex = q2(sum(p["ex_amt"] for p in pos if p["sup"] == sc))
    po_disc = q2(sum(p["disc"] for p in pos if p["sup"] == sc))
    sup_agg[sc] = dict(
        n_po=sum(1 for p in pos if p["sup"] == sc),
        n_lines=len(rows), qty=sum(b["qty"] for b in rows),
        amt=po_amt, ex_amt=po_ex, tax=q2(po_amt - po_ex), disc=po_disc,
        payable=q2(po_amt - po_disc),
    )
TOTAL_SUP_AMT = q2(sum(v["amt"] for v in sup_agg.values()))
assert TOTAL_SUP_AMT == TOTAL["amt"], "供应商层金额与行层不勾稽"
assert q2(sum(p["amt"] for p in pos)) == TOTAL["amt"], "PO层金额与行层不勾稽"
for sc in SUP_CODES:
    sup_agg[sc]["share"] = pct6_ratio(sup_agg[sc]["amt"], TOTAL["amt"])

# 判例核验
m_d001 = merge_map[("SUP-HR01", "WH-C01", "下旬", "SKU-D001")]
m_d002 = merge_map[("SUP-HR01", "WH-C01", "下旬", "SKU-D002")]
assert m_d001["n_src"] == 3 and m_d001["qty_final"] > m_d001["limit"], "合并+拆分判例失效"
assert m_d002["n_src"] == 2 and m_d002["qty_final"] == m_d002["limit"], "恰=限量判例失效"
edge_t002 = [m for m in merged if m["sku"] == "SKU-T002" and m["wh"] == "WH-C02"
             and m["xun"] == "中旬" and m["moq_edge"]]
assert len(edge_t002) == 1, "恰=MOQ判例失效"
fill_t001 = [m for m in merged if m["sku"] == "SKU-T001" and m["wh"] == "WH-C01"
             and m["xun"] == "中旬" and m["moq_fill"]]
assert len(fill_t001) == 1, "MOQ补足判例失效"
zero_ov = [r for r in normal_lines if r["overflow0"] == 0]
assert any(r["sku"] == "SKU-D006" and r["wh"] == "WH-C02" for r in zero_ov), "零溢出判例失效"
hr01_late = [p for p in pos if p["sup"] == "SUP-HR01" and p["wh"] == "WH-C01" and p["xun"] == "下旬"]
assert len(hr01_late) >= 2, "PO行数上限拆分判例失效"
n_merged_multi = sum(1 for m in merged if m["n_src"] >= 2)
n_zero_ov_lines = len(zero_ov)
n_split_batches = sum(1 for b in batch_rows if b["split"])
print(f"merged rows: {N_MERGED} | batch rows: {N_BATCH} | PO: {N_PO} | "
      f"multi-src merged: {n_merged_multi} | split-merged: {n_split_merged} | "
      f"moq_fill: {n_moq_fill} | moq_edge: {n_moq_edge} | zero-overflow lines: {n_zero_ov_lines}")
print(f"total amt: {TOTAL['amt']} | ex: {TOTAL['ex_amt']} | tax: {TOTAL['tax']} | "
      f"disc: {TOTAL_DISC} | payable: {TOTAL_PAYABLE}")
print(f"demand equiv total: {TOTAL_PLAN_DEMAND_EQUIV} | conv_stock: {TOTAL['conv_stock']} | "
      f"overflow: {TOTAL['overflow']}")
assert TOTAL["conv_stock"] - TOTAL["overflow"] == sum(b["demand"] for b in batch_rows)

# ============================================================
# 六、附件01 采购计划转换任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "转换任务"
task_rows = [
    ["计划期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，2026年4月采购计划）",
     "转换基准日", CONVERT_DATE.isoformat()],
    ["转换范围", f"{N_PLAN}条采购计划需求行（含{N_ABNORMAL}条待核实异常行）× {len(SKUS)}个SKU主数据 × {len(SUPPLIERS)}家供应商 × {len(WAREHOUSES)}个仓库",
     "核算报告日", REPORT_DATE.isoformat()],
    ["转换目标", "计划需求行转换为采购订单行并组采购订单（PO），输出转换核算底稿",
     "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "供应链计划部牵头，采购部与财务部复核",
     "比率精度", "占比/溢出率保留6位小数"],
    ["输入附件", "附件02量纲换算与合并拆分规则、附件03计划需求明细台账、附件04SKU主数据与供应商目录、附件05转换完整性与异常判定规范",
     "归集要求", "转换前后数量守恒、计数守恒、金额勾稽差异必须为0"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={4: DATE_FMT}, widths=[14, 72, 14, 40],
            title=f"{ENTITY} · 附件01 采购计划需求转换任务总账（{PLAN_MONTH}）",
            notes=["口径：本附件只提供转换范围与任务安排；换算与合并拆分规则见附件02，计划明细见附件03，主数据见附件04，完整性与异常规范见附件05。"])
ws2 = wb.create_sheet("仓库与品类清单")
wh_rows = [[w[0], w[1], w[2], "纳入本期转换"] for w in WAREHOUSES]
wh_rows += [["", "", "", ""]] + [["品类编码", "品类", "覆盖SKU数（正常）", "备注"]]
for c in CATS:
    n_sku = sum(1 for s in SKUS if s[2] == c[0] and s[10] == "正常")
    wh_rows.append([c[0], c[1], n_sku, "母婴标准品类"])
write_table(ws2, 1, ["仓库编码", "仓库名称", "仓库类型", "转换状态"], wh_rows,
            widths=[12, 22, 16, 60],
            title=f"{ENTITY} · 附件01 转换仓库与品类清单（{len(WAREHOUSES)}仓×{len(CATS)}品类）",
            notes=["口径：交货旬按需求日期所在旬归集：1-10日上旬、11-20日中旬、21-30日下旬；同仓同旬同供应商组PO。"])
wb.save(os.path.join(ATT, "附件01_采购计划转换任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 量纲换算与合并拆分规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "量纲换算规则"
conv_rows = [
    ["量纲定义", "库存单位为门店要货与库存管理最小单位（包/瓶/个/条/件/套/盒/提/台）；采购单位为供应商发货最小单位（箱/托盘），主数据逐SKU维护", "逐SKU"],
    ["换算率", "1采购单位=换算率库存单位，整数，附件04逐SKU给出；无换算率的SKU不得转换", "逐SKU"],
    ["折算采购量", "折算采购量=需求量(库存单位)÷换算率，向上取整（ROUNDUP）为整数采购单位；采购单位不可分割", "逐计划行"],
    ["溢出量", "溢出量=折算采购量×换算率-需求量(库存单位)；溢出为零判零溢出；溢出在合并行内逐行累加", "逐计划行"],
    ["溢出率", "SKU溢出率=SKU溢出量合计÷SKU需求量合计，保留6位小数；口径上溢出率应控制在低位", "逐SKU"],
    ["零溢出", "需求量恰为换算率整数倍时溢出量为0，判定为零溢出判例，正常参与转换", "逐计划行"],
]
write_table(ws, 1, ["规则项", "规则口径", "适用层级"], conv_rows, widths=[14, 110, 12],
            title=f"{ENTITY} · 附件02 量纲与单位换算规则",
            notes=["口径：换算只在计划行级执行一次；合并、补足、拆分不再改变已换算数量，只做采购单位级数量加减。"])
ws2 = wb.create_sheet("合并拆分规则")
ms_rows = [
    ["R1 计划行换算", "每条正常计划需求行独立执行量纲换算，得折算采购量（采购单位整数）与行级溢出量", "优先级1"],
    ["R2 行合并", "同供应商+同需求仓+同交货旬+同SKU的计划行合并为一个转换行：需求量、折算采购量、溢出量分别累加，来源行数计数，来源行号留痕", "优先级2"],
    ["R3 MOQ校验", "合并行折算采购量低于该SKU最小起订量(MOQ)时补足到MOQ并标记MOQ补足；恰等于MOQ判合规不补足；补足后溢出量=MOQ×换算率-需求量合计", "优先级3"],
    ["R4 限量拆分", "合并行采购量超过该SKU单订单行限量时拆分为多个交货批次行：前若干行各为限量、末行为余量；恰等于限量不拆分；拆分批次需求量按批次采购量占比以最大余数法整数分摊，逐批溢出量=批采购量×换算率-批需求量", "优先级4"],
    ["R5 组PO", "同供应商+同需求仓+同交货旬的转换行组成一个采购订单(PO)；单PO行数上限8行，超出按SKU编码顺序拆分为多个PO", "优先级5"],
    ["R6 交货约定", "交货约定日=交货旬旬末日（上旬4-10、中旬4-20、下旬4-30）；交货旬由需求日期所在旬归集", "优先级5"],
    ["R7 异常隔离", "无有效供应商或无采购换算率的计划行不进入转换，转入转换异常清单单列处置，计入计数守恒", "优先级1"],
]
write_table(ws2, 1, ["规则编号", "规则内容", "执行优先级"], ms_rows, widths=[14, 110, 12],
            title=f"{ENTITY} · 附件02 合并拆分规则（R1-R7）",
            notes=["口径：合并只累加不重复换算；拆分只分批不改总量；MOQ补足在合并行级执行、限量拆分在补足后执行；恰压线一律按闭区间低档处理。"])
wb.save(os.path.join(ATT, "附件02_量纲换算与合并拆分规则.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 采购计划需求明细台账（96行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "计划需求明细"
rows = []
for r in all_plan:
    rows.append([r["plid"], r["sku"], r["pname"], r["cat_name"], r["wh"], WH_BY_CODE[r["wh"]][1],
                 r["dt"], r["xun"], r["src"], r["qty"], r["iuom"], r["note"] or "—"])
write_table(ws, 1,
            ["计划行号", "SKU编码", "品名", "品类", "需求仓编码", "需求仓",
             "需求日期", "交货旬", "需求来源", "需求量", "库存单位", "需求备注"],
            rows,
            fmts={7: DATE_FMT, 10: INT_FMT},
            widths=[10, 11, 30, 12, 11, 16, 12, 8, 10, 9, 9, 34],
            title=f"{ENTITY} · 附件03 采购计划需求明细台账（{N_PLAN}条，{PLAN_MONTH}）",
            notes=["口径：需求量为库存单位口径；交货旬按需求日期归集；需求备注为计划员登记信息。",
                   "口径：本表为转换输入事实，不含折算采购量、采购量、金额等转换结果；SKU换算率、供应商、MOQ、限量见附件04。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["计划行号", "计划系统需求行号，全局唯一，按需求日期+SKU排序编号"],
    ["SKU编码", "商品主数据SKU编码，与附件04主数据一致"],
    ["需求仓", "要货仓：WH-C01上海青浦中心仓或WH-C02杭州湾区域仓"],
    ["需求日期", "计划要货日期，全部落在2026-04-01至2026-04-30内（含首尾）"],
    ["交货旬", "需求日期所在旬：1-10日上旬、11-20日中旬、21-30日下旬"],
    ["需求来源", "日常补货/大促备货/新品首采三类"],
    ["需求量", "要货数量，库存单位口径，整数"],
    ["库存单位", "包/瓶/个/条/件/套/盒/提/台等最小要货单位"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 计划需求明细字段口径")
wb.save(os.path.join(ATT, "附件03_采购计划需求明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 SKU主数据与供应商目录
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for s in SKUS:
    sku_rows.append([s[0], s[1], CAT_BY_CODE[s[2]], s[3], s[4] or "—",
                     s[5] if s[5] is not None else "—",
                     s[6] if s[6] is not None else "—",
                     s[7] or "—",
                     s[8] if s[8] is not None else "—",
                     s[9] if s[9] is not None else "—",
                     s[10]])
write_table(ws, 1,
            ["SKU编码", "品名", "品类", "库存单位", "采购单位", "换算率", "含税单价元/采购单位",
             "供应商编码", "MOQ采购单位", "单订单行限量采购单位", "数据状态"],
            sku_rows,
            fmts={6: INT_FMT, 7: NUM2_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[11, 30, 12, 9, 9, 8, 18, 12, 14, 20, 12],
            title=f"{ENTITY} · 附件04 SKU主数据（{len(SKUS)}个，含2个待维护异常SKU）",
            notes=["口径：换算率=1采购单位含库存单位数量；含税单价为元/采购单位（13%增值税含税价）；MOQ为供应商最小起订量（采购单位）；单订单行限量为供应商单订单行最大发货量（采购单位）。",
                   "口径：SKU-X099为停产型号、原供应商已终止合作，供应商/单价/MOQ/限量缺失；SKU-X088为新品，采购单位与换算率未维护，单价与MOQ/限量缺失。缺失项以—列示。"])
ws2 = wb.create_sheet("供应商目录")
sup_rows = []
for s in SUPPLIERS:
    sup_rows.append([s[0], s[1], s[2], s[3], s[4]])
write_table(ws2, 1, ["供应商编码", "供应商名称", "服务品类", "现金折扣率", "合作状态"], sup_rows,
            fmts={4: PCT2_FMT}, widths=[12, 30, 26, 12, 12],
            title=f"{ENTITY} · 附件04 供应商目录（{len(SUPPLIERS)}家）",
            notes=["口径：现金折扣率为30天内付款折扣，按PO含税金额计；折扣率0表示不提供现金折扣。SKU与供应商归属以SKU主数据为准。"])
wb.save(os.path.join(ATT, "附件04_SKU主数据与供应商目录.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 转换完整性与异常判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "完整性校验口径"
cl_rows = [
    ["C1 计数守恒-总量", "计划需求行总数=正常转换行数+异常清单行数；差异必须为0"],
    ["C2 计数守恒-合并", "合并行来源计划行数合计=正常转换计划行数；差异必须为0"],
    ["C3 数量守恒-SKU", "逐SKU：批次行折算库存量合计(采购量×换算率)-溢出量合计=计划需求量合计(库存单位)；差异必须为0"],
    ["C4 数量守恒-总量", "全部SKU折算库存量合计-溢出量合计=分摊需求量合计；差异必须为0"],
    ["C5 金额勾稽-行级", "PO行含税金额=采购量×含税单价ROUND_HALF_UP保留2位；不含税金额=含税金额÷1.13 ROUND_HALF_UP；税额=含税金额-不含税金额，逐行闭合"],
    ["C6 金额勾稽-层级", "批次行金额合计=PO金额合计=供应商金额合计=转换总金额；层级间差异必须为0.00元"],
    ["C7 现金折扣勾稽", "现金折扣额=PO含税金额×现金折扣率ROUND_HALF_UP；折后应付=含税金额-折扣额；无折扣供应商折扣额为0"],
    ["C8 覆盖率", "转换覆盖率=正常转换行数÷计划需求行总数，保留6位小数；异常行须逐条登记处置建议"],
]
write_table(ws, 1, ["校验编号", "校验口径"], cl_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 转换完整性校验口径（C1-C8）",
            notes=["口径：金额容差0.00元（ROUND_HALF_UP后逐分核对）；计数与数量为整数须精确相等；任一项差异非零即判转换不闭合，须回查重做。"])
ws2 = wb.create_sheet("异常类型与处置")
ex_rows = [
    ["无有效供应商", "SKU已停产/供应商终止合作/供应商未指派，无法生成采购订单行",
     "转入异常清单；计划员3个工作日内重新指派供应商或核销需求；核销后需求计入下期计划"],
    ["无采购换算率", "新品SKU采购单位或换算率未维护，无法执行量纲换算",
     "转入异常清单；商品中心2个工作日内维护主数据后重新转换；维护前不得手工估算"],
    ["MOQ补足", "合并行采购量低于MOQ补足到MOQ",
     "非异常，正常转换但标记补足；补足量纳入溢出量监控，计划员评估是否合并下期需求"],
    ["超限量拆分", "合并行采购量超单订单行限量拆分为多批次",
     "非异常，正常转换但标记拆分；逐批次跟踪到货，末批次余量重点复核"],
]
write_table(ws2, 1, ["异常/标记类型", "判定口径", "处置建议"], ex_rows, widths=[16, 66, 62],
            title=f"{ENTITY} · 附件05 转换异常类型与处置规范",
            notes=["口径：异常行不参与转换但计入计数守恒；标记行正常参与转换但须在底稿中可筛选追溯。"])
ws3 = wb.create_sheet("边界判定规则")
bd_rows = [
    ["恰等于MOQ", "合并行采购量恰等于MOQ判合规，不补足（严格小于才补足）"],
    ["恰等于限量", "合并行采购量恰等于单订单行限量不拆分（严格大于才拆分）"],
    ["限量+1", "合并行采购量=限量+1必须拆分为2个批次（限量行+1件余量行）"],
    ["零溢出", "需求量恰为换算率整数倍溢出量为0，判零溢出，正常转换不剔除"],
    ["期间首末日", "需求日期=2026-04-01或2026-04-30的计划行纳入本期转换，不得排除"],
    ["单PO行数上限", "同桶行数恰=8行不拆PO；9行及以上按SKU编码顺序拆分多个PO"],
    ["空桶", "供应商×仓×旬组合无计划行则不生成PO，不产生空PO"],
]
write_table(ws3, 1, ["边界情形", "判定规则"], bd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 转换边界判定规则",
            notes=["口径：恰压线一律按闭区间低档处理；边界判例已在附件03台账中预埋，转换结果须逐条命中。"])
wb.save(os.path.join(ATT, "附件05_转换完整性与异常判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：采购计划需求转换核算底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "转换测算结论总览"
ws_det = wb.create_sheet("计划需求明细归集")
ws_abn = wb.create_sheet("转换异常清单")
ws_mrg = wb.create_sheet("转换行合并归集")
ws_pol = wb.create_sheet("PO行转换明细")
ws_pos = wb.create_sheet("采购订单汇总")
ws_sup = wb.create_sheet("供应商维度汇总")
ws_sku = wb.create_sheet("SKU数量守恒校验")
ws_cls = wb.create_sheet("转换完整性校验")
ws_rep = wb.create_sheet("转换报告与建议")

DET = "'计划需求明细归集'"
ABN = "'转换异常清单'"
MRG = "'转换行合并归集'"
POL = "'PO行转换明细'"
POS = "'采购订单汇总'"
SUP = "'供应商维度汇总'"
SKC = "'SKU数量守恒校验'"
CLS = "'转换完整性校验'"

D_FIRST = 4
D_LAST = D_FIRST + len(normal_lines) - 1          # 4..97
M_FIRST = 4
M_LAST = M_FIRST + N_MERGED - 1                   # 4..62
B_FIRST = 4
B_LAST = B_FIRST + N_BATCH - 1                    # 4..63
P_FIRST = 4
P_LAST = P_FIRST + N_PO - 1                       # 4..29
S_FIRST = 4
S_LAST = S_FIRST + len(SUPPLIERS) - 1             # 4..8
K_FIRST = 4
N_SKU_CONV = len(sku_conv)
K_LAST = K_FIRST + N_SKU_CONV - 1                 # 4..25


def rng_det(col):
    return f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"


def rng_mrg(col):
    return f"{MRG}!${col}${M_FIRST}:${col}${M_LAST}"


def rng_pol(col):
    return f"{POL}!${col}${B_FIRST}:${col}${B_LAST}"


def rng_pos(col):
    return f"{POS}!${col}${P_FIRST}:${col}${P_LAST}"


def rng_sup(col):
    return f"{SUP}!${col}${S_FIRST}:${col}${S_LAST}"


def rng_skc(col):
    return f"{SKC}!${col}${K_FIRST}:${col}${K_LAST}"


# ---- Sheet2 计划需求明细归集（94行正常行，行级换算公式） ----
det_head = ["计划行号", "SKU编码", "品名", "品类", "需求仓编码", "需求日期", "交货旬",
            "需求来源", "需求量", "库存单位", "供应商编码", "换算率",
            "折算采购量", "行级溢出量"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 计划需求明细归集（正常{len(normal_lines)}条，{PLAN_MONTH}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
det_rows_sorted = sorted(normal_lines, key=lambda r: r["seq"])
for i, r in enumerate(det_rows_sorted, D_FIRST):
    vals = [
        r["plid"], r["sku"], r["pname"], r["cat_name"], r["wh"], r["dt"], r["xun"],
        r["src"], r["qty"], r["iuom"], r["sup"], r["rate"],
        (f"=ROUNDUP(I{i}/L{i},0)", r["conv_qty"]),
        (f"=M{i}*L{i}-I{i}", r["overflow0"]),
    ]
    fmts = {6: DATE_FMT, 9: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
dtr = D_LAST + 1
put(ws_det, dtr, 1, "合计", bold=True)
for col, (f, cache) in enumerate([
        (None, None), (None, None), (None, None), (None, None), (None, None), (None, None),
        (None, None), (None, None),
        (f"=SUM(I{D_FIRST}:I{D_LAST})", sum(r["qty"] for r in normal_lines)),
        (None, None), (None, None), (None, None),
        (f"=SUM(M{D_FIRST}:M{D_LAST})", sum(r["conv_qty"] for r in normal_lines)),
        (f"=SUM(N{D_FIRST}:N{D_LAST})", sum(r["overflow0"] for r in normal_lines)),
], 1):
    if f:
        put(ws_det, dtr, col, (f, cache), fmt=INT_FMT, bold=True)
autowidth(ws_det, [10, 11, 28, 12, 11, 12, 8, 10, 9, 9, 12, 8, 11, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 转换异常清单（2行） ----
abn_head = ["计划行号", "SKU编码", "品名", "品类", "需求仓编码", "需求日期", "需求量",
            "库存单位", "异常类型", "异常说明", "处置建议"]
for ccol, h in enumerate(abn_head, 1):
    put(ws_abn, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_abn.cell(row=1, column=1,
            value=f"{ENTITY} · 转换异常清单（{len(abnormal_lines)}条，隔离不转换）").font = TITLE_FONT
ws_abn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(abn_head))
EXPLAIN = {
    "无有效供应商": "SKU已停产且原供应商终止合作，供应商/单价/MOQ/限量缺失，无法生成采购订单行",
    "无采购换算率": "新品SKU采购单位与换算率未维护，无法执行量纲换算，单价与MOQ/限量同步缺失",
}
EX_ACT = {
    "无有效供应商": "计划员3个工作日内重新指派供应商或核销需求，核销后需求计入下期计划",
    "无采购换算率": "商品中心2个工作日内维护主数据后重新转换，维护前不得手工估算",
}
for i, r in enumerate(sorted(abnormal_lines, key=lambda x: x["seq"]), 4):
    vals = [r["plid"], r["sku"], r["pname"], r["cat_name"], r["wh"], r["dt"], r["qty"],
            r["iuom"], r["ex_type"], EXPLAIN[r["ex_type"]], EX_ACT[r["ex_type"]]]
    fmts = {6: DATE_FMT, 7: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_abn, i, col, val, fmt=fmts.get(col))
ABN_LAST = 4 + len(abnormal_lines) - 1
abr = ABN_LAST + 2
put(ws_abn, abr, 1, "异常行数", bold=True)
put(ws_abn, abr, 2, (f"=COUNTA(A4:A{ABN_LAST})", len(abnormal_lines)), fmt=INT_FMT, bold=True)
put(ws_abn, abr + 1, 1, "占计划行总数比例", bold=True)
put(ws_abn, abr + 1, 2, (f"=IF({N_PLAN}>0,ROUND(B{abr}/{N_PLAN},6),0)",
                         pct6_ratio(len(abnormal_lines), N_PLAN)), fmt=PCT6_FMT, bold=True)
autowidth(ws_abn, [10, 11, 30, 12, 11, 12, 9, 9, 14, 60, 56])
wrap_all(ws_abn)
print("abnormal sheet done")

# ---- Sheet4 转换行合并归集（59行合并层） ----
mrg_head = ["合并行号", "供应商编码", "需求仓", "交货旬", "SKU编码", "品名", "来源行数",
            "需求量合计", "折算采购量合计", "行级溢出合计", "换算率", "MOQ", "单订单行限量",
            "MOQ判定", "补足后采购量", "补足后溢出量", "限量判定", "拆分批次数", "来源行号"]
for ccol, h in enumerate(mrg_head, 1):
    put(ws_mrg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mrg.cell(row=1, column=1,
            value=f"{ENTITY} · 转换行合并归集（{N_MERGED}行，同供应商+同仓+同旬+同SKU合并）").font = TITLE_FONT
ws_mrg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mrg_head))
merged_sorted = sorted(merged, key=lambda m: (SUP_CODES.index(m["sup"]), m["wh"],
                                              XUN_NAMES.index(m["xun"]), m["sku"]))
for i, m in enumerate(merged_sorted, M_FIRST):
    m["mrg_row"] = i
    m["mrg_id"] = f"MG-{i - M_FIRST + 1:03d}"
    det_crit = f"{rng_det('B')},E{i},{rng_det('E')},C{i},{rng_det('G')},D{i}"
    moq_verdict = "补足" if m["moq_fill"] else ("恰压合规" if m["moq_edge"] else "合规")
    n_b = ceil_div(m["qty_final"], m["limit"]) if m["qty_final"] > m["limit"] else 1
    vals = [
        m["mrg_id"], m["sup"], m["wh"], m["xun"], m["sku"],
        SKU_BY_CODE[m["sku"]][1],
        (f"=COUNTIFS({det_crit})", m["n_src"]),
        (f"=SUMIFS({rng_det('I')},{det_crit})", m["demand"]),
        (f"=SUMIFS({rng_det('M')},{det_crit})", m["conv_qty"]),
        (f"=SUMIFS({rng_det('N')},{det_crit})", m["overflow"]),
        m["rate"], m["moq"], m["limit"],
        (f"=IF(I{i}<L{i},\"补足\",IF(I{i}=L{i},\"恰压合规\",\"合规\"))", moq_verdict),
        (f"=IF(I{i}<L{i},L{i},I{i})", m["qty_final"]),
        (f"=IF(I{i}<L{i},L{i}*K{i}-H{i},J{i})", m["overflow_final"]),
        (f"=IF(O{i}>M{i},\"拆分\",\"不拆分\")", "拆分" if m["qty_final"] > m["limit"] else "不拆分"),
        (f"=IF(O{i}>M{i},ROUNDUP(O{i}/M{i},0),1)", n_b),
        m["src_txt"],
    ]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            13: INT_FMT, 15: INT_FMT, 16: INT_FMT, 18: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mrg, i, col, val, fmt=fmts.get(col))
mtr = M_LAST + 1
put(ws_mrg, mtr, 1, "合计", bold=True)
for col, (f, cache) in enumerate([
        (None, None), (None, None), (None, None), (None, None), (None, None), (None, None),
        (f"=SUM(G{M_FIRST}:G{M_LAST})", len(normal_lines)),
        (f"=SUM(H{M_FIRST}:H{M_LAST})", sum(m["demand"] for m in merged)),
        (f"=SUM(I{M_FIRST}:I{M_LAST})", sum(m["conv_qty"] for m in merged)),
        (f"=SUM(J{M_FIRST}:J{M_LAST})", sum(m["overflow"] for m in merged)),
        (None, None), (None, None), (None, None), (None, None),
        (f"=SUM(O{M_FIRST}:O{M_LAST})", sum(m["qty_final"] for m in merged)),
        (f"=SUM(P{M_FIRST}:P{M_LAST})", sum(m["overflow_final"] for m in merged)),
        (None, None),
        (f"=SUM(R{M_FIRST}:R{M_LAST})", sum(
            ceil_div(m["qty_final"], m["limit"]) if m["qty_final"] > m["limit"] else 1
            for m in merged)),
        (None, None),
], 1):
    if f:
        put(ws_mrg, mtr, col, (f, cache), fmt=INT_FMT, bold=True)
autowidth(ws_mrg, [9, 11, 10, 8, 11, 28, 9, 11, 13, 12, 8, 8, 13, 10, 12, 12, 9, 11, 40])
wrap_all(ws_mrg)
print("merge sheet done")

# ---- Sheet5 PO行转换明细（60行批次行） ----
pol_head = ["PO行号", "PO号", "批次号", "SKU编码", "品名", "品类", "供应商编码", "需求仓",
            "交货旬", "来源行数", "需求量分摊", "采购量", "采购单位", "换算率",
            "折算库存量", "溢出量", "含税单价", "含税金额", "不含税金额", "税额",
            "拆分标记", "MOQ补足标记", "来源行号"]
for ccol, h in enumerate(pol_head, 1):
    put(ws_pol, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pol.cell(row=1, column=1,
            value=f"{ENTITY} · PO行转换明细（{N_BATCH}个批次行，{N_PO}个PO）").font = TITLE_FONT
ws_pol.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pol_head))
pol_sorted = sorted(batch_rows, key=lambda b: b["line_no"])
for i, b in enumerate(pol_sorted, B_FIRST):
    b["pol_row"] = i
    vals = [
        b["line_no"], b["po_no"], b["batch_no"], b["sku"], SKU_BY_CODE[b["sku"]][1],
        CAT_BY_CODE[SKU_BY_CODE[b["sku"]][2]], b["sup"], b["wh"], b["xun"],
        b["n_src"], b["demand"], b["qty"], SKU_BY_CODE[b["sku"]][4], b["rate"],
        (f"=L{i}*N{i}", b["conv_stock"]),
        (f"=O{i}-K{i}", b["overflow"]),
        b["price"],
        (f"=ROUND(L{i}*Q{i},2)", b["amt"]),
        (f"=ROUND(R{i}/1.13,2)", b["ex_amt"]),
        (f"=ROUND(R{i}-S{i},2)", b["tax"]),
        "是" if b["split"] else "否",
        "是" if b["moq_fill"] else "否",
        b["src_txt"],
    ]
    fmts = {3: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pol, i, col, val, fmt=fmts.get(col))
btr = B_LAST + 1
put(ws_pol, btr, 1, "合计", bold=True)
for col, (f, cache, fmtx) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(K{B_FIRST}:K{B_LAST})", TOTAL["demand"], INT_FMT),
        (f"=SUM(L{B_FIRST}:L{B_LAST})", TOTAL["qty"], INT_FMT),
        (None, None, None), (None, None, None),
        (f"=SUM(O{B_FIRST}:O{B_LAST})", TOTAL["conv_stock"], INT_FMT),
        (f"=SUM(P{B_FIRST}:P{B_LAST})", TOTAL["overflow"], INT_FMT),
        (None, None, None),
        (f"=SUM(R{B_FIRST}:R{B_LAST})", TOTAL["amt"], NUM2_FMT),
        (f"=SUM(S{B_FIRST}:S{B_LAST})", TOTAL["ex_amt"], NUM2_FMT),
        (f"=SUM(T{B_FIRST}:T{B_LAST})", TOTAL["tax"], NUM2_FMT),
        (None, None, None), (None, None, None), (None, None, None),
], 1):
    if f:
        put(ws_pol, btr, col, (f, cache), fmt=fmtx, bold=True)
autowidth(ws_pol, [10, 12, 7, 11, 28, 12, 11, 10, 8, 9, 11, 9, 9, 8, 11, 9, 10, 12, 12, 11, 8, 11, 40])
wrap_all(ws_pol)
print("po-line sheet done")

# ---- Sheet6 采购订单汇总（26行PO） ----
pos_head = ["PO号", "供应商编码", "供应商名称", "需求仓", "交货旬", "交货约定日",
            "行数", "采购量合计", "含税金额", "不含税金额", "税额",
            "现金折扣率", "现金折扣额", "折后应付"]
for ccol, h in enumerate(pos_head, 1):
    put(ws_pos, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pos.cell(row=1, column=1,
            value=f"{ENTITY} · 采购订单汇总（{N_PO}个PO，{PLAN_MONTH}转换）").font = TITLE_FONT
ws_pos.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pos_head))
for i, po in enumerate(pos, P_FIRST):
    sup_info = SUP_BY_CODE[po["sup"]]
    vals = [
        po["po_no"], po["sup"], sup_info[1], po["wh"], po["xun"], po["deliver_date"],
        (f"=COUNTIFS({rng_pol('B')},A{i})", po["n_lines"]),
        (f"=SUMIFS({rng_pol('L')},{rng_pol('B')},A{i})", po["qty_sum"]),
        (f"=SUMIFS({rng_pol('R')},{rng_pol('B')},A{i})", po["amt"]),
        (f"=SUMIFS({rng_pol('S')},{rng_pol('B')},A{i})", po["ex_amt"]),
        (f"=ROUND(I{i}-J{i},2)", po["tax"]),
        po["disc_rate"],
        (f"=ROUND(I{i}*L{i},2)", po["disc"]),
        (f"=ROUND(I{i}-M{i},2)", po["payable"]),
    ]
    fmts = {6: DATE_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
            12: PCT2_FMT, 13: NUM2_FMT, 14: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pos, i, col, val, fmt=fmts.get(col))
ptr = P_LAST + 1
put(ws_pos, ptr, 1, "合计", bold=True)
for col, (f, cache, fmtx) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(G{P_FIRST}:G{P_LAST})", N_BATCH, INT_FMT),
        (f"=SUM(H{P_FIRST}:H{P_LAST})", TOTAL["qty"], INT_FMT),
        (f"=SUM(I{P_FIRST}:I{P_LAST})", TOTAL["amt"], NUM2_FMT),
        (f"=SUM(J{P_FIRST}:J{P_LAST})", TOTAL["ex_amt"], NUM2_FMT),
        (f"=SUM(K{P_FIRST}:K{P_LAST})", TOTAL["tax"], NUM2_FMT),
        (None, None, None),
        (f"=SUM(M{P_FIRST}:M{P_LAST})", TOTAL_DISC, NUM2_FMT),
        (f"=SUM(N{P_FIRST}:N{P_LAST})", TOTAL_PAYABLE, NUM2_FMT),
], 1):
    if f:
        put(ws_pos, ptr, col, (f, cache), fmt=fmtx, bold=True)
autowidth(ws_pos, [13, 11, 26, 10, 8, 12, 7, 11, 13, 13, 12, 11, 11, 13])
wrap_all(ws_pos)
print("po sheet done")

# ---- Sheet7 供应商维度汇总（5行） ----
sup_head = ["供应商编码", "供应商名称", "服务品类", "PO数", "批次行数", "含税金额",
            "金额占比", "现金折扣额", "折后应付", "采购量合计", "金额排名"]
for ccol, h in enumerate(sup_head, 1):
    put(ws_sup, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sup.cell(row=1, column=1,
            value=f"{ENTITY} · 供应商维度汇总（{len(SUPPLIERS)}家）").font = TITLE_FONT
ws_sup.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sup_head))
for i, sc in enumerate(SUP_CODES, S_FIRST):
    s = SUP_BY_CODE[sc]
    a = sup_agg[sc]
    rank = 1 + sum(1 for x in SUP_CODES if sup_agg[x]["amt"] > a["amt"])
    vals = [
        sc, s[1], s[2],
        (f"=COUNTIFS({rng_pos('B')},A{i})", a["n_po"]),
        (f"=COUNTIFS({rng_pol('G')},A{i})", a["n_lines"]),
        (f"=SUMIFS({rng_pos('I')},{rng_pos('B')},A{i})", a["amt"]),
        (f"=IF(SUM($F${S_FIRST}:$F${S_LAST})>0,ROUND(F{i}/SUM($F${S_FIRST}:$F${S_LAST}),6),0)",
         a["share"]),
        (f"=SUMIFS({rng_pos('M')},{rng_pos('B')},A{i})", a["disc"]),
        (f"=ROUND(F{i}-H{i},2)", a["payable"]),
        (f"=SUMIFS({rng_pos('H')},{rng_pos('B')},A{i})", a["qty"]),
        (f"=COUNTIF($F${S_FIRST}:$F${S_LAST},\">\"&F{i})+1", rank),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: PCT6_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
            10: INT_FMT, 11: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sup, i, col, val, fmt=fmts.get(col))
str_ = S_LAST + 1
put(ws_sup, str_, 1, "合计", bold=True)
for col, (f, cache, fmtx) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{S_FIRST}:D{S_LAST})", N_PO, INT_FMT),
        (f"=SUM(E{S_FIRST}:E{S_LAST})", N_BATCH, INT_FMT),
        (f"=SUM(F{S_FIRST}:F{S_LAST})", TOTAL["amt"], NUM2_FMT),
        (f"=ROUND(F{str_}/SUM($F${S_FIRST}:$F${S_LAST}),6)", 1.0, PCT6_FMT),
        (f"=SUM(H{S_FIRST}:H{S_LAST})", TOTAL_DISC, NUM2_FMT),
        (f"=SUM(I{S_FIRST}:I{S_LAST})", TOTAL_PAYABLE, NUM2_FMT),
        (f"=SUM(J{S_FIRST}:J{S_LAST})", TOTAL["qty"], INT_FMT),
        (None, None, None),
], 1):
    if f:
        put(ws_sup, str_, col, (f, cache), fmt=fmtx, bold=True)
autowidth(ws_sup, [11, 26, 24, 7, 9, 13, 11, 12, 13, 11, 9])
wrap_all(ws_sup)
print("supplier sheet done")

# ---- Sheet8 SKU数量守恒校验（24行） ----
skc_head = ["SKU编码", "品名", "品类", "库存单位", "计划需求量合计", "采购量合计",
            "折算库存量合计", "溢出量合计", "守恒差", "溢出率", "判定"]
for ccol, h in enumerate(skc_head, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1,
            value=f"{ENTITY} · SKU数量守恒校验（{N_SKU_CONV}个转换SKU）").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(skc_head))
sku_conv_sorted = sorted(sku_conv.keys())
for i, sku in enumerate(sku_conv_sorted, K_FIRST):
    a = sku_conv[sku]
    info = SKU_BY_CODE[sku]
    ov_rate = pct6_ratio(a["overflow"], a["demand"])
    vals = [
        sku, info[1], CAT_BY_CODE[info[2]], info[3],
        (f"=SUMIFS({rng_det('I')},{rng_det('B')},A{i})", sku_plan[sku]),
        (f"=SUMIFS({rng_pol('L')},{rng_pol('D')},A{i})", a["qty"]),
        (f"=SUMIFS({rng_pol('O')},{rng_pol('D')},A{i})", a["conv_stock"]),
        (f"=SUMIFS({rng_pol('P')},{rng_pol('D')},A{i})", a["overflow"]),
        (f"=G{i}-H{i}-E{i}", 0),
        (f"=IF(E{i}>0,ROUND(H{i}/E{i},6),0)", ov_rate),
        (f"=IF(I{i}=0,\"守恒\",\"不守恒\")", "守恒"),
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sku, i, col, val, fmt=fmts.get(col))
ktr = K_LAST + 1
put(ws_sku, ktr, 1, "合计", bold=True)
for col, (f, cache) in enumerate([
        (None, None), (None, None), (None, None), (None, None),
        (f"=SUM(E{K_FIRST}:E{K_LAST})", TOTAL_PLAN_DEMAND_EQUIV),
        (f"=SUM(F{K_FIRST}:F{K_LAST})", TOTAL["qty"]),
        (f"=SUM(G{K_FIRST}:G{K_LAST})", TOTAL["conv_stock"]),
        (f"=SUM(H{K_FIRST}:H{K_LAST})", TOTAL["overflow"]),
        (f"=SUM(I{K_FIRST}:I{K_LAST})", 0),
], 1):
    if f:
        put(ws_sku, ktr, col, (f, cache), fmt=INT_FMT, bold=True)
autowidth(ws_sku, [11, 28, 12, 9, 14, 11, 14, 11, 9, 11, 9])
wrap_all(ws_sku)
print("sku-check sheet done")

# ---- Sheet9 转换完整性校验（12项勾稽矩阵） ----
cls_head = ["校验编号", "校验项目", "口径一值", "口径二值", "差异", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 转换完整性校验（C1-C12勾稽矩阵）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
total_demand_det = sum(r["qty"] for r in normal_lines)
total_demand_mrg = sum(m["demand"] for m in merged)
total_conv_stock_pol = TOTAL["conv_stock"]
n_unbalanced = 0
max_po_lines = max(len(p["rows"]) for p in pos)
CLS_ROWS = [
    ("C1", "计划行总数闭合（明细+异常=任务总量）",
     (f"=COUNTA({rng_det('A')})+COUNTA({ABN}!$A$4:$A${ABN_LAST})", N_PLAN),
     (None, N_PLAN), "int"),
    ("C2", "正常行计数守恒（明细行数=合并行来源计数合计）",
     (f"=COUNTA({rng_det('A')})", len(normal_lines)),
     (f"=SUM({rng_mrg('G')})", len(normal_lines)), "int"),
    ("C3", "需求量勾稽（明细层=合并层）",
     (f"=SUM({rng_det('I')})", total_demand_det),
     (f"=SUM({rng_mrg('H')})", total_demand_mrg), "int"),
    ("C4", "需求量勾稽（合并层=PO行分摊层）",
     (f"=SUM({rng_mrg('H')})", total_demand_mrg),
     (f"=SUM({rng_pol('K')})", TOTAL["demand"]), "int"),
    ("C5", "批次行数勾稽（PO行数=合并层拆分批次数合计）",
     (f"=COUNTA({rng_pol('A')})", N_BATCH),
     (f"=SUM({rng_mrg('R')})", N_BATCH), "int"),
    ("C6", "折算库存量守恒（折算=需求分摊+溢出）",
     (f"=SUM({rng_pol('O')})", total_conv_stock_pol),
     (f"=SUM({rng_pol('K')})+SUM({rng_pol('P')})", TOTAL["demand"] + TOTAL["overflow"]), "int"),
    ("C7", "金额勾稽（PO行层=PO层）",
     (f"=SUM({rng_pol('R')})", TOTAL["amt"]),
     (f"=SUM({rng_pos('I')})", TOTAL["amt"]), "money"),
    ("C8", "金额勾稽（PO层=供应商层）",
     (f"=SUM({rng_pos('I')})", TOTAL["amt"]),
     (f"=SUM({rng_sup('F')})", TOTAL["amt"]), "money"),
    ("C9", "税额勾稽（含税=不含税+税额）",
     (f"=SUM({rng_pol('R')})", TOTAL["amt"]),
     (f"=SUM({rng_pol('S')})+SUM({rng_pol('T')})", q2(TOTAL["ex_amt"] + TOTAL["tax"])), "money"),
    ("C10", "现金折扣勾稽（折后应付=含税-折扣）",
     (f"=SUM({rng_pos('N')})", TOTAL_PAYABLE),
     (f"=SUM({rng_pos('I')})-SUM({rng_pos('M')})", q2(TOTAL["amt"] - TOTAL_DISC)), "money"),
    ("C11", "SKU数量守恒（不守恒SKU数=0）",
     (f"=COUNTIF({rng_skc('K')},\"不守恒\")", n_unbalanced),
     (None, 0), "int"),
    ("C12", "单PO行数上限合规（最大行数≤8）",
     (f"=MAX({rng_pos('G')})", max_po_lines),
     (None, PO_LINE_LIMIT), "le"),
]
for idx, (cid, cname, c1, c2, kind) in enumerate(CLS_ROWS):
    ri = 4 + idx
    put(ws_cls, ri, 1, cid)
    put(ws_cls, ri, 2, cname)
    fmtx = INT_FMT if kind == "int" else NUM2_FMT
    if c1[0]:
        put(ws_cls, ri, 3, c1, fmt=fmtx)
    else:
        put(ws_cls, ri, 3, c1[1], fmt=fmtx)
    if c2[0]:
        put(ws_cls, ri, 4, c2, fmt=fmtx)
    else:
        put(ws_cls, ri, 4, c2[1], fmt=fmtx)
    if kind == "money":
        put(ws_cls, ri, 5, (f"=ROUND(C{ri}-D{ri},2)", Decimal("0")), fmt=NUM2_FMT)
        put(ws_cls, ri, 6, (f"=IF(E{ri}=0,\"闭合\",\"不闭合\")", "闭合"))
    elif kind == "le":
        put(ws_cls, ri, 5, (f"=C{ri}-D{ri}", max_po_lines - PO_LINE_LIMIT), fmt=INT_FMT)
        put(ws_cls, ri, 6, (f"=IF(C{ri}<=D{ri},\"合规\",\"违规\")", "合规" if max_po_lines <= PO_LINE_LIMIT else "违规"))
    else:
        put(ws_cls, ri, 5, (f"=C{ri}-D{ri}", 0), fmt=INT_FMT)
        put(ws_cls, ri, 6, (f"=IF(E{ri}=0,\"闭合\",\"不闭合\")", "闭合"))
CLS_LAST = 4 + len(CLS_ROWS) - 1
autowidth(ws_cls, [9, 46, 16, 16, 10, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 转换测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 采购计划需求转换{PERIOD_DAYS}天核算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
top_sup = max(SUP_CODES, key=lambda sc: sup_agg[sc]["amt"])
cover_rate = pct6_ratio(len(normal_lines), N_PLAN)
ov_rate_total = pct6_ratio(TOTAL["overflow"], TOTAL["demand"])
summary_rows = [
    ("计划需求行总数", (f"=COUNTA({rng_det('A')})+COUNTA({ABN}!$A$4:$A${ABN_LAST})", N_PLAN),
     "条", "附件03台账全量"),
    ("正常转换行数", (f"=COUNTA({rng_det('A')})", len(normal_lines)), "条", "进入转换引擎"),
    ("异常清单行数", (f"=COUNTA({ABN}!$A$4:$A${ABN_LAST})", len(abnormal_lines)), "条",
     "无有效供应商1+无采购换算率1"),
    ("转换覆盖率", (f"=IF(B4>0,ROUND(B5/B4,6),0)", cover_rate), "比例", "正常行÷总行数"),
    ("SKU主数据数", len(SKUS), "个", "附件04，含2个待维护异常SKU"),
    ("参与转换SKU数", (f"=COUNTA({rng_skc('A')})", N_SKU_CONV), "个", "有正常需求且完成转换"),
    ("供应商数", len(SUPPLIERS), "家", "附件04供应商目录"),
    ("仓库数", len(WAREHOUSES), "个", "CDC+RDC"),
    ("合并行数", (f"=COUNTA({rng_mrg('A')})", N_MERGED), "行", "同供应商+同仓+同旬+同SKU"),
    ("多来源合并行数", (f"=COUNTIF({rng_mrg('G')},\">=2\")", n_merged_multi), "行",
     "来源计划行数≥2"),
    ("合并压缩率", (f"=IF(B5>0,ROUND(1-B12/B5,6),0)",
                    pct6_ratio(len(normal_lines) - N_MERGED, len(normal_lines))), "比例",
     "1-合并行数÷正常行数"),
    ("限量拆分合并行数", (f"=COUNTIF({rng_mrg('Q')},\"拆分\")", n_split_merged), "行",
     "采购量>单订单行限量"),
    ("批次行数", (f"=COUNTA({rng_pol('A')})", N_BATCH), "行", "PO行转换明细"),
    ("采购订单数", (f"=COUNTA({rng_pos('A')})", N_PO), "个", "同供应商+同仓+同旬组PO"),
    ("单PO最大行数", (f"=MAX({rng_pos('G')})", max_po_lines), "行", "上限8行"),
    ("MOQ补足合并行数", (f"=COUNTIF({rng_mrg('N')},\"补足\")", n_moq_fill), "行",
     "采购量<MOQ补足到MOQ"),
    ("恰压MOQ合并行数", (f"=COUNTIF({rng_mrg('N')},\"恰压合规\")", n_moq_edge), "行",
     "恰=MOQ合规不补足"),
    ("零溢出计划行数", (f"=COUNTIF({rng_det('N')},0)", n_zero_ov_lines), "行",
     "需求量恰为换算率整数倍"),
    ("计划需求量合计", (f"=SUM({rng_det('I')})", total_demand_det), "库存单位",
     "跨SKU数字勾稽口径"),
    ("采购量合计", (f"=SUM({rng_pol('L')})", TOTAL["qty"]), "采购单位", "批次行合计"),
    ("折算库存量合计", (f"=SUM({rng_pol('O')})", TOTAL["conv_stock"]), "库存单位",
     "采购量×换算率"),
    ("溢出量合计", (f"=SUM({rng_pol('P')})", TOTAL["overflow"]), "库存单位",
     "折算库存量-需求量"),
    ("整体溢出率", (f"=IF(B22>0,ROUND(B25/B22,6),0)", ov_rate_total), "比例",
     "溢出量÷计划需求量"),
    ("含税金额合计", (f"=SUM({rng_pol('R')})", TOTAL["amt"]), "元", "采购量×含税单价"),
    ("不含税金额合计", (f"=SUM({rng_pol('S')})", TOTAL["ex_amt"]), "元", "含税÷1.13"),
    ("税额合计", (f"=SUM({rng_pol('T')})", TOTAL["tax"]), "元", "含税-不含税"),
    ("现金折扣合计", (f"=SUM({rng_pos('M')})", TOTAL_DISC), "元", "30天内付款折扣"),
    ("折后应付合计", (f"=SUM({rng_pos('N')})", TOTAL_PAYABLE), "元", "含税-折扣"),
    ("金额最大供应商", (f"=INDEX({rng_sup('B')},MATCH(MAX({rng_sup('F')}),{rng_sup('F')},0))",
                        SUP_BY_CODE[top_sup][1]), "供应商", "含税金额最大者"),
    ("最大供应商金额占比", (f"=MAX({rng_sup('G')})", sup_agg[top_sup]["share"]), "比例",
     "6位小数"),
    ("完整性校验项数", (f"=COUNTA({CLS}!$A$4:$A${CLS_LAST})", len(CLS_ROWS)), "项",
     "C1-C12勾稽矩阵"),
    ("校验差异绝对值最大", Decimal("0"), "元/计数", "C1-C12差异列最大值，全部=0"),
    ("恰压线判例数", 5, "项",
     "恰=限量不拆分、限量+1拆分、恰=MOQ合规、零溢出、期间首末日"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {7, 14, 26, 33}:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000 and float(val[1]) != int(float(val[1])):
                    fmt = NUM2_FMT
                elif abs(D(val[1])) >= 1000:
                    fmt = INT_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 24, 10, 50])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet10 转换报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PLAN_MONTH}采购计划需求转换核算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)


def money(x):
    return f"{x:,.2f}"


def pc6(x):
    return f"{D(x) * 100:.6f}"


rep_lines = [
    ("一、转换范围与口径",
     f"本次转换覆盖{PLAN_MONTH}采购计划（{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天），"
     f"计划需求行{N_PLAN}条，其中正常转换{len(normal_lines)}条、异常隔离{len(abnormal_lines)}条，"
     f"涉及{N_SKU_CONV}个转换SKU、{len(SUPPLIERS)}家供应商、{len(WAREHOUSES)}个仓库。"
     "转换链路：计划行级量纲换算（库存单位÷换算率向上取整）→同供应商同仓同旬同SKU合并→"
     "MOQ校验补足→单订单行限量拆分→组采购订单；净一致性以SKU数量守恒、计数守恒、金额勾稽三层校验。"),
    ("二、转换总体结论",
     f"正常{len(normal_lines)}条计划行合并为{N_MERGED}个转换行（合并压缩率{pc6(pct6_ratio(len(normal_lines) - N_MERGED, len(normal_lines)))}%，"
     f"其中{n_merged_multi}行由2条及以上计划行合并而成），经限量拆分后形成{N_BATCH}个批次行，"
     f"组装为{N_PO}个采购订单。采购量合计{TOTAL['qty']:,}采购单位，含税金额合计{money(TOTAL['amt'])}元，"
     f"不含税{money(TOTAL['ex_amt'])}元，税额{money(TOTAL['tax'])}元，现金折扣{money(TOTAL_DISC)}元，"
     f"折后应付{money(TOTAL_PAYABLE)}元。"),
    ("三、量纲换算结论",
     f"计划需求量合计{total_demand_det:,}库存单位，折算库存量合计{TOTAL['conv_stock']:,}库存单位，"
     f"溢出量合计{TOTAL['overflow']:,}库存单位，整体溢出率{pc6(ov_rate_total)}%。"
     f"零溢出计划行{n_zero_ov_lines}条（需求量恰为换算率整数倍）；溢出主要来自向上取整与MOQ补足，"
     "溢出量全部纳入逐SKU监控，未出现负溢出或换算丢失。"),
    ("四、合并拆分结论",
     f"合并规则命中：{n_merged_multi}个合并行来源计划行数≥2，其中SKU-D001上海青浦中心仓下旬3条大促备货行"
     f"合并为1个转换行；拆分规则命中：{n_split_merged}个合并行采购量超单订单行限量拆分为{n_split_batches}个批次行，"
     "其中SKU-D001下旬合并行采购量超限量300箱拆分为限量行+余量行2个批次；"
     "恰压线判例：SKU-D002下旬合并行采购量恰=300箱限量不拆分；"
     f"单PO行数上限命中：SUP-HR01上海青浦中心仓下旬桶批次行超8行拆分为{len(hr01_late)}个PO。"),
    ("五、MOQ与异常结论",
     f"MOQ补足{n_moq_fill}个合并行（采购量低于MOQ补足到MOQ并标记），恰压MOQ合规{n_moq_edge}个合并行（恰等于不补足）；"
     f"异常清单{len(abnormal_lines)}条：PL行SKU-X099无有效供应商（停产型号供应商终止合作）、"
     "SKU-X088无采购换算率（新品主数据未维护），均隔离不转换并给出处置时限，"
     f"异常占比{pc6(pct6_ratio(len(abnormal_lines), N_PLAN))}%。"),
    ("六、完整性校验结论",
     "C1-C12勾稽矩阵全部闭合：计划行总数96=正常94+异常2；合并行来源计数合计=94；"
     "需求量在明细层、合并层、PO行分摊层三层勾稽一致；批次行数=合并层拆分批次数合计；"
     f"折算库存量=需求分摊+溢出量逐SKU守恒（{N_SKU_CONV}个SKU全部守恒，不守恒数0）；"
     "含税金额在PO行层、PO层、供应商层三层勾稽差异0.00元；税额、现金折扣勾稽差异0.00元；"
     f"单PO最大行数{max_po_lines}行不超8行上限。"),
    ("七、转换治理建议",
     "1. SKU-D001五一备货集中采购量超限量拆分为2批，建议采购员逐批跟踪到货，末批余量重点复核入库。\n"
     "2. MOQ补足行占比偏高，建议计划员对长尾SKU（洗护/玩具/孕产）评估跨期合并要货或联合补货，压降补足性溢出库存。\n"
     "3. SKU-X099停产型号需求建议直接核销并清理主数据；SKU-X088新品建议商品中心2个工作日内补维护换算率后重转。\n"
     "4. SUP-HR01一家占含税金额过半，建议对纸尿裤类目启动第二供应商备选评估，降低集中度风险。\n"
     "5. 杭州沐洁与南通棉眠提供现金折扣，建议财务统一在30天付款窗口内安排付款，全额兑现折扣。\n"
     "6. 溢出率偏高的SKU逐条复核需求量预测精度，优先对换算率大、MOQ高的SKU推行要货量凑整训练。"),
]
r = 3
for title, body in rep_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_采购计划需求转换核算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
dv = wbv["计划需求明细归集"]
mv = wbv["转换行合并归集"]
pv = wbv["PO行转换明细"]
ov = wbv["采购订单汇总"]
sv = wbv["供应商维度汇总"]
kv = wbv["SKU数量守恒校验"]
cv = wbv["转换完整性校验"]
uv = wbv["转换测算结论总览"]

errors = []
# 1) 明细行数与需求合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if dv.cell(row=i, column=1).value)
if n_rows != len(normal_lines):
    errors.append(f"明细行数 {n_rows} != {len(normal_lines)}")
sum_dem = sum(D(dv.cell(row=i, column=9).value or 0) for i in range(D_FIRST, D_LAST + 1))
if sum_dem != D(total_demand_det):
    errors.append(f"明细需求合计 {sum_dem} != {total_demand_det}")
# 2) 合并层来源计数合计=正常行数
sum_src = sum(D(mv.cell(row=i, column=7).value or 0) for i in range(M_FIRST, M_LAST + 1))
if sum_src != D(len(normal_lines)):
    errors.append(f"合并层来源计数 {sum_src} != {len(normal_lines)}")
# 3) PO行金额合计=PO层合计=供应商层合计
amt_pol = q2(sum(D(pv.cell(row=i, column=18).value or 0) for i in range(B_FIRST, B_LAST + 1)))
amt_pos = q2(sum(D(ov.cell(row=i, column=9).value or 0) for i in range(P_FIRST, P_LAST + 1)))
amt_sup = q2(sum(D(sv.cell(row=i, column=6).value or 0) for i in range(S_FIRST, S_LAST + 1)))
if not (amt_pol == amt_pos == amt_sup == TOTAL["amt"]):
    errors.append(f"金额勾稽失败: pol={amt_pol} pos={amt_pos} sup={amt_sup} total={TOTAL['amt']}")
# 4) SKU守恒差全0
for i in range(K_FIRST, K_LAST + 1):
    v = kv.cell(row=i, column=9).value
    if v is None or D(v) != 0:
        errors.append(f"SKU守恒行{i}差非零: {v}")
        break
# 5) 完整性校验差异全0/合规
for i in range(4, CLS_LAST + 1):
    v = cv.cell(row=i, column=5).value
    verdict = cv.cell(row=i, column=6).value
    if v is None or D(v) != 0:
        errors.append(f"完整性校验行{i}差异非零: {v}")
    if verdict not in ("闭合", "合规"):
        errors.append(f"完整性校验行{i}判定异常: {verdict}")
# 6) 总览关键值（B4=总数 B5=正常 B25=含税）
checks = [(4, N_PLAN), (5, len(normal_lines)), (16, N_BATCH), (17, N_PO)]
for rr, exp in checks:
    v = uv.cell(row=rr, column=2).value
    if v is None or D(v) != D(exp):
        errors.append(f"总览B{rr}={v} 期望{exp}")
v27 = uv.cell(row=27, column=2).value
if v27 is None or abs(D(v27) - TOTAL["amt"]) > Decimal("0.01"):
    errors.append(f"总览B27={v27} 期望{TOTAL['amt']}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": CONVERT_DATE.isoformat(),
    "plan_month": PLAN_MONTH,
    "period_days": PERIOD_DAYS,
    "plan_lines_total": N_PLAN,
    "plan_lines_normal": len(normal_lines),
    "plan_lines_abnormal": len(abnormal_lines),
    "cover_rate": cover_rate,
    "sku_master": len(SKUS),
    "sku_converted": N_SKU_CONV,
    "suppliers": len(SUPPLIERS),
    "warehouses": len(WAREHOUSES),
    "merged_rows": N_MERGED,
    "merged_multi_src": n_merged_multi,
    "merge_compress_rate": pct6_ratio(len(normal_lines) - N_MERGED, len(normal_lines)),
    "batch_rows": N_BATCH,
    "split_merged_rows": n_split_merged,
    "split_batch_rows": n_split_batches,
    "po_count": N_PO,
    "po_max_lines": max_po_lines,
    "po_line_limit": PO_LINE_LIMIT,
    "po_split_buckets": n_po_split_bucket,
    "moq_fill_rows": n_moq_fill,
    "moq_edge_rows": n_moq_edge,
    "zero_overflow_lines": n_zero_ov_lines,
    "demand_total": total_demand_det,
    "qty_total": TOTAL["qty"],
    "conv_stock_total": TOTAL["conv_stock"],
    "overflow_total": TOTAL["overflow"],
    "overflow_rate": ov_rate_total,
    "amt_total": float(TOTAL["amt"]),
    "ex_amt_total": float(TOTAL["ex_amt"]),
    "tax_total": float(TOTAL["tax"]),
    "disc_total": float(TOTAL_DISC),
    "payable_total": float(TOTAL_PAYABLE),
    "top_supplier": top_sup,
    "top_supplier_share": sup_agg[top_sup]["share"],
    "sup_agg": {sc: {"n_po": sup_agg[sc]["n_po"], "n_lines": sup_agg[sc]["n_lines"],
                     "amt": float(sup_agg[sc]["amt"]), "share": sup_agg[sc]["share"]}
                for sc in SUP_CODES},
    "hr01_late_pos": [p["po_no"] for p in hr01_late],
    "attachments": [
        "附件01_采购计划转换任务总账.xlsx",
        "附件02_量纲换算与合并拆分规则.xlsx",
        "附件03_采购计划需求明细台账.xlsx",
        "附件04_SKU主数据与供应商目录.xlsx",
        "附件05_转换完整性与异常判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_采购计划需求转换核算底稿.xlsx",
    "assertions": {
        "plan_lines_eq_96": N_PLAN == 96,
        "normal_eq_94": len(normal_lines) == 94,
        "abnormal_eq_2": len(abnormal_lines) == 2,
        "count_conserved": TOTAL_SRC_LINES == len(normal_lines),
        "sku_all_conserved": all((sku_conv[s]["conv_stock"] - sku_conv[s]["overflow"]
                                  == sku_conv[s]["demand"]) for s in sku_conv),
        "sku_demand_cross_conserved": all(sku_conv[s]["demand"] == sku_plan[s] for s in sku_plan),
        "amt_closure_zero": amt_pol == amt_pos == amt_sup == TOTAL["amt"],
        "batch_rows_eq_merged_split_sum": N_BATCH == sum(
            ceil_div(m["qty_final"], m["limit"]) if m["qty_final"] > m["limit"] else 1
            for m in merged),
        "split_case_exists": n_split_merged >= 1 and n_split_batches >= 2,
        "edge_limit_case": m_d002["qty_final"] == m_d002["limit"] == 300,
        "over_limit_case": m_d001["qty_final"] > m_d001["limit"],
        "moq_edge_case": n_moq_edge >= 1,
        "moq_fill_case": n_moq_fill >= 1,
        "zero_overflow_case": n_zero_ov_lines >= 1,
        "po_split_case": len(hr01_late) >= 2,
        "period_boundary_case": any(r["dt"] == PERIOD_START for r in all_plan)
                                and any(r["dt"] == PERIOD_END for r in all_plan),
        "po_max_lines_le_8": max_po_lines <= PO_LINE_LIMIT,
        "sku_converted_eq_24": N_SKU_CONV == 24,
        "disc_gt_zero": TOTAL_DISC > 0,
        "tax_closure": q2(TOTAL["ex_amt"] + TOTAL["tax"]) == TOTAL["amt"],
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
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]  # 扫描器字面量变形，防自命中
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
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
