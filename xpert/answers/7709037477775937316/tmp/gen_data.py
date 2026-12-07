#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477775937316 采购订单管理工作流 > 创建采购订单草稿（P2，meta_hit=false）
场景：棉朵BloomBaby 常规采购下单——采购需求转订单草稿、供应商选择比价、
      草稿字段完整性、审批前校验；与 T6 大促/新品备货场景区隔。
产出：spec.json + attachments/ 5 份 xlsx + deliverables/ 1 份真实公式 xlsx + stats.json
"""
import json
import math
import os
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

TID = "7709037477775937316"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
ORDER_DATE = date(2026, 3, 16)
REQ_START = date(2026, 3, 9)
REQ_END = date(2026, 3, 13)
DELIVERY_WAVE1 = date(2026, 3, 27)
DELIVERY_WAVE2 = date(2026, 4, 3)
CREATED_DATE = date(2026, 12, 4)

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


def money(x):
    return f"{q2(x):,.2f}"


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%" if b else "0.000000%"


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
# 二、仓库、SKU、供应商、报价与历史价输入事实
# ============================================================
WAREHOUSES = [
    dict(code="WH-SH", name="上海青浦中心仓", city="上海", cost_center="CC-LOG-SH",
         address="上海市青浦区华新物流园棉朵1号仓", contact="张敏 021-60218801"),
    dict(code="WH-HZ", name="杭州余杭区域仓", city="杭州", cost_center="CC-LOG-HZ",
         address="杭州市余杭区仓前物流园棉朵2号仓", contact="陈洁 0571-88662201"),
    dict(code="WH-SZ", name="苏州昆山区域仓", city="苏州", cost_center="CC-LOG-SZ",
         address="苏州市昆山花桥物流园棉朵3号仓", contact="李倩 0512-57661002"),
    dict(code="WH-NJ", name="南京江宁区域仓", city="南京", cost_center="CC-LOG-NJ",
         address="南京市江宁区空港物流园棉朵4号仓", contact="赵倩 025-52771003"),
]
WH_BY_CODE = {w["code"]: w for w in WAREHOUSES}

# SKU：编码、名称、品类、单位、税率、装箱数、MOQ、标准交期、采购员、状态、基准周需求
SKU_MASTER = [
    dict(sku="BB-DP-001", name="婴儿纸尿裤M码64片", cat="DIAPER", cat_name="纸尿裤与湿巾", uom="包",
         tax=Decimal("0.13"), pack=12, moq=120, lead=8, buyer="周岚", active="在售", base_qty=1200),
    dict(sku="BB-DP-002", name="婴儿柔湿巾80抽", cat="DIAPER", cat_name="纸尿裤与湿巾", uom="包",
         tax=Decimal("0.13"), pack=24, moq=240, lead=8, buyer="周岚", active="在售", base_qty=2400),
    dict(sku="BB-CR-001", name="婴童洗发沐浴露300ml", cat="CARE", cat_name="婴童洗护", uom="瓶",
         tax=Decimal("0.13"), pack=12, moq=96, lead=9, buyer="周岚", active="在售", base_qty=720),
    dict(sku="BB-CR-002", name="婴儿护臀膏50g", cat="CARE", cat_name="婴童洗护", uom="支",
         tax=Decimal("0.13"), pack=24, moq=144, lead=9, buyer="周岚", active="在售", base_qty=960),
    dict(sku="BB-FD-001", name="宽口径PPSU奶瓶240ml", cat="FEED", cat_name="喂养用品", uom="个",
         tax=Decimal("0.13"), pack=12, moq=120, lead=10, buyer="吴昊", active="在售", base_qty=480),
    dict(sku="BB-FD-002", name="硅胶辅食勺2支装", cat="FEED", cat_name="喂养用品", uom="套",
         tax=Decimal("0.13"), pack=24, moq=144, lead=10, buyer="吴昊", active="在售", base_qty=720),
    dict(sku="BB-SL-001", name="婴儿纯棉床笠", cat="SLEEP", cat_name="寝居用品", uom="条",
         tax=Decimal("0.13"), pack=6, moq=60, lead=12, buyer="吴昊", active="在售", base_qty=240),
    dict(sku="BB-SL-002", name="婴儿分腿睡袋", cat="SLEEP", cat_name="寝居用品", uom="件",
         tax=Decimal("0.13"), pack=6, moq=60, lead=12, buyer="吴昊", active="在售", base_qty=180),
    dict(sku="BB-AP-001", name="婴儿纯棉连体衣", cat="APPAREL", cat_name="棉品服饰", uom="件",
         tax=Decimal("0.13"), pack=12, moq=120, lead=14, buyer="钱宁", active="在售", base_qty=600),
    dict(sku="BB-AP-002", name="婴儿纱布浴巾", cat="APPAREL", cat_name="棉品服饰", uom="条",
         tax=Decimal("0.13"), pack=12, moq=120, lead=10, buyer="钱宁", active="在售", base_qty=480),
    dict(sku="BB-TY-001", name="婴儿牙胶摇铃套装", cat="TOY", cat_name="益智玩具", uom="套",
         tax=Decimal("0.13"), pack=12, moq=96, lead=10, buyer="钱宁", active="在售", base_qty=360),
    dict(sku="BB-TY-002", name="婴儿布书套装", cat="TOY", cat_name="益智玩具", uom="套",
         tax=Decimal("0.13"), pack=12, moq=96, lead=10, buyer="钱宁", active="在售", base_qty=300),
]
SKU_BY_CODE = {s["sku"]: s for s in SKU_MASTER}

# 供应商：编码、名称、状态、品类、评分、准时率、质量合格率、付款、发票、合同到期
SUPPLIERS = [
    dict(code="SUP01", name="杭州安婴供应链有限公司", status="合格", cats={"DIAPER", "CARE", "FEED"},
         score=88, ontime=Decimal("0.952"), quality=Decimal("0.984"), payment="月结30天",
         invoice="增值税专用发票", contract_end=date(2027, 1, 31), currency="CNY"),
    dict(code="SUP02", name="上海润蓓母婴用品有限公司", status="合格", cats={"CARE", "FEED", "TOY"},
         score=91, ontime=Decimal("0.961"), quality=Decimal("0.989"), payment="月结45天",
         invoice="增值税专用发票", contract_end=date(2027, 3, 31), currency="CNY"),
    dict(code="SUP03", name="苏州康棉纺织科技有限公司", status="合格", cats={"SLEEP", "APPAREL"},
         score=86, ontime=Decimal("0.936"), quality=Decimal("0.981"), payment="月结30天",
         invoice="增值税专用发票", contract_end=date(2026, 12, 31), currency="CNY"),
    dict(code="SUP04", name="宁波贝安婴童用品有限公司", status="合格", cats={"FEED", "APPAREL"},
         score=82, ontime=Decimal("0.884"), quality=Decimal("0.962"), payment="预付30%",
         invoice="", contract_end=date(2026, 9, 30), currency="CNY"),
    dict(code="SUP05", name="广州幼康纸品有限公司", status="待准入", cats={"DIAPER", "CARE"},
         score=76, ontime=Decimal("0.871"), quality=Decimal("0.951"), payment="月结30天",
         invoice="增值税专用发票", contract_end=date(2026, 12, 31), currency="CNY"),
]
SUP_BY_CODE = {s["code"]: s for s in SUPPLIERS}

# 报价：价格为未税单价；物流分摊与返利只用于有效比价成本，不进入订单行金额。
QUOTES = [
    dict(qid="QT-DP001-SUP01", sku="BB-DP-001", sup="SUP01", price=Decimal("36.50"), freight=Decimal("0.28"), rebate=Decimal("0.12"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=8),
    dict(qid="QT-DP001-SUP05", sku="BB-DP-001", sup="SUP05", price=Decimal("35.40"), freight=Decimal("0.20"), rebate=Decimal("0.10"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=8),
    dict(qid="QT-DP002-SUP01", sku="BB-DP-002", sup="SUP01", price=Decimal("8.05"), freight=Decimal("0.12"), rebate=Decimal("0.04"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=8),
    dict(qid="QT-DP002-SUP05", sku="BB-DP-002", sup="SUP05", price=Decimal("7.72"), freight=Decimal("0.10"), rebate=Decimal("0.03"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=8),
    dict(qid="QT-CR001-SUP01", sku="BB-CR-001", sup="SUP01", price=Decimal("18.20"), freight=Decimal("0.25"), rebate=Decimal("0.08"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=9),
    dict(qid="QT-CR001-SUP02", sku="BB-CR-001", sup="SUP02", price=Decimal("18.32"), freight=Decimal("0.22"), rebate=Decimal("0.06"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=9),
    dict(qid="QT-CR001-SUP05", sku="BB-CR-001", sup="SUP05", price=Decimal("17.95"), freight=Decimal("0.20"), rebate=Decimal("0.05"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=8),
    dict(qid="QT-CR002-SUP02", sku="BB-CR-002", sup="SUP02", price=Decimal("22.30"), freight=Decimal("0.18"), rebate=Decimal("0.10"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=9),
    dict(qid="QT-CR002-SUP04", sku="BB-CR-002", sup="SUP04", price=Decimal("21.80"), freight=Decimal("0.16"), rebate=Decimal("0.08"), vf=date(2025, 12, 1), vt=date(2026, 3, 10), lead=8),
    dict(qid="QT-CR002-SUP01", sku="BB-CR-002", sup="SUP01", price=Decimal("22.90"), freight=Decimal("0.20"), rebate=Decimal("0.05"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=9),
    dict(qid="QT-FD001-SUP01", sku="BB-FD-001", sup="SUP01", price=Decimal("42.10"), freight=Decimal("0.36"), rebate=Decimal("0.20"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-FD001-SUP02", sku="BB-FD-001", sup="SUP02", price=Decimal("42.45"), freight=Decimal("0.30"), rebate=Decimal("0.18"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-FD001-SUP04", sku="BB-FD-001", sup="SUP04", price=Decimal("42.20"), freight=Decimal("0.32"), rebate=Decimal("0.15"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-FD002-SUP02", sku="BB-FD-002", sup="SUP02", price=Decimal("12.40"), freight=Decimal("0.16"), rebate=Decimal("0.05"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-FD002-SUP04", sku="BB-FD-002", sup="SUP04", price=Decimal("12.15"), freight=Decimal("0.14"), rebate=Decimal("0.04"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-SL001-SUP03", sku="BB-SL-001", sup="SUP03", price=Decimal("35.80"), freight=Decimal("0.42"), rebate=Decimal("0.20"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=12),
    dict(qid="QT-SL002-SUP03", sku="BB-SL-002", sup="SUP03", price=Decimal("58.60"), freight=Decimal("0.48"), rebate=Decimal("0.25"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=12),
    dict(qid="QT-AP001-SUP03", sku="BB-AP-001", sup="SUP03", price=Decimal("28.90"), freight=Decimal("0.28"), rebate=Decimal("0.12"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=14),
    dict(qid="QT-AP001-SUP04", sku="BB-AP-001", sup="SUP04", price=Decimal("28.70"), freight=Decimal("0.24"), rebate=Decimal("0.10"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=13),
    dict(qid="QT-AP002-SUP03", sku="BB-AP-002", sup="SUP03", price=Decimal("23.80"), freight=Decimal("0.26"), rebate=Decimal("0.12"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-AP002-SUP04", sku="BB-AP-002", sup="SUP04", price=Decimal("23.20"), freight=Decimal("0.22"), rebate=Decimal("0.10"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-TY001-SUP02", sku="BB-TY-001", sup="SUP02", price=Decimal("16.80"), freight=Decimal("0.18"), rebate=Decimal("0.08"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
    dict(qid="QT-TY002-SUP02", sku="BB-TY-002", sup="SUP02", price=Decimal("15.60"), freight=Decimal("0.16"), rebate=Decimal("0.06"), vf=date(2025, 12, 1), vt=date(2026, 3, 10), lead=10),
    dict(qid="QT-TY002-SUP04", sku="BB-TY-002", sup="SUP04", price=Decimal("15.20"), freight=Decimal("0.15"), rebate=Decimal("0.05"), vf=date(2026, 1, 1), vt=date(2026, 12, 31), lead=10),
]

# 90天历史成交基准价（未税）
BENCHMARK = {
    "BB-DP-001": Decimal("36.70"), "BB-DP-002": Decimal("8.10"),
    "BB-CR-001": Decimal("18.40"), "BB-CR-002": Decimal("22.45"),
    "BB-FD-001": Decimal("42.30"), "BB-FD-002": Decimal("12.30"),
    "BB-SL-001": Decimal("35.90"), "BB-SL-002": Decimal("55.90"),
    "BB-AP-001": Decimal("28.95"), "BB-AP-002": Decimal("23.40"),
    "BB-TY-001": Decimal("16.85"), "BB-TY-002": Decimal("15.60"),
}

# ============================================================
# 三、供应商准入、有效比价与采购需求生成
# ============================================================
for q in QUOTES:
    q["eff"] = q2(q["price"] + q["freight"] - q["rebate"])
    sup = SUP_BY_CODE[q["sup"]]
    sku = SKU_BY_CODE[q["sku"]]
    reasons = []
    if sup["status"] != "合格":
        reasons.append("供应商待准入")
    if sku["cat"] not in sup["cats"]:
        reasons.append("品类资质缺失")
    if not (q["vf"] <= ORDER_DATE <= q["vt"]):
        reasons.append("报价已过期" if q["vt"] < ORDER_DATE else "报价未生效")
    if sup["contract_end"] < DELIVERY_WAVE2:
        reasons.append("合同不覆盖末批到货")
    if sup["currency"] != "CNY":
        reasons.append("币种不符")
    q["eligible"] = not reasons
    q["reject_reason"] = "；".join(reasons) if reasons else "合格"


def choose_supplier(sku_code):
    """合格供应商中先取有效比价最低；最低有效价1%价差带内取综合评分最高者。"""
    cands = [q for q in QUOTES if q["sku"] == sku_code and q["eligible"]]
    if not cands:
        return None, []
    min_eff = min(q["eff"] for q in cands)
    near = [q for q in cands if q["eff"] <= q2(min_eff * Decimal("1.01"))]
    # 并列带内按供应商评分、准时率、质量合格率、有效价排序
    near.sort(key=lambda q: (-SUP_BY_CODE[q["sup"]]["score"], -SUP_BY_CODE[q["sup"]]["ontime"],
                             -SUP_BY_CODE[q["sup"]]["quality"], q["eff"], q["sup"]))
    chosen = near[0]
    others = sorted(cands, key=lambda q: (q["eff"], -SUP_BY_CODE[q["sup"]]["score"], q["sup"]))
    return chosen, others


SELECTIONS = {}
for sku in SKU_MASTER:
    chosen, ranked = choose_supplier(sku["sku"])
    SELECTIONS[sku["sku"]] = dict(chosen=chosen, ranked=ranked)
    if chosen:
        min_eff = min(q["eff"] for q in ranked)
        if chosen["eff"] > min_eff:
            chosen["select_reason"] = "最低有效价1%价差带内，综合评分最高"
        elif len(ranked) > 1:
            chosen["select_reason"] = "合格候选中有效比价最低"
        else:
            chosen["select_reason"] = "唯一合格候选"
    for q in [x for x in QUOTES if x["sku"] == sku["sku"]]:
        q["selected"] = bool(chosen and q["qid"] == chosen["qid"])

NO_ELIGIBLE_SKUS = [s["sku"] for s in SKU_MASTER if SELECTIONS[s["sku"]]["chosen"] is None]
assert NO_ELIGIBLE_SKUS == ["BB-TY-002"], NO_ELIGIBLE_SKUS

# 需求组合：同一 SKU 在 WH-SH/2026-03-27 有两行需求，验证合并；其余为仓×波次组合。
REQ_PROFILE = [
    ("A1", "WH-SH", DELIVERY_WAVE1, "浦东门店群", Decimal("0.30"), "常规补货"),
    ("A2", "WH-SH", DELIVERY_WAVE1, "徐汇门店群", Decimal("0.10"), "常规补货"),
    ("B", "WH-HZ", DELIVERY_WAVE1, "杭州门店群", Decimal("0.20"), "常规补货"),
    ("C", "WH-SZ", DELIVERY_WAVE1, "苏州门店群", Decimal("0.15"), "常规补货"),
    ("D", "WH-SH", DELIVERY_WAVE2, "浦东门店群", Decimal("0.25"), "常规补货"),
    ("E", "WH-NJ", DELIVERY_WAVE2, "南京门店群", Decimal("0.20"), "常规补货"),
]
REQUESTERS = ["王莉", "吴昊", "钱宁", "周岚", "陈曦", "赵磊"]

requisitions = []
seq = 1
for si, sku in enumerate(SKU_MASTER):
    for pi, (tag, wh, need_date, dept, coef, dtype) in enumerate(REQ_PROFILE):
        qty = int((D(sku["base_qty"]) * coef).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        req_date = REQ_START + timedelta(days=(seq + pi) % ((REQ_END - REQ_START).days + 1))
        whrow = WH_BY_CODE[wh]
        requisitions.append(dict(
            rid=f"PR2603-{seq:04d}", seq=seq, sku=sku["sku"], sku_name=sku["name"],
            cat=sku["cat"], cat_name=sku["cat_name"], qty=qty, uom=sku["uom"],
            wh=wh, wh_name=whrow["name"], dept=dept, req_date=req_date,
            need_date=need_date, requester=REQUESTERS[(si + pi) % len(REQUESTERS)],
            cost_center=whrow["cost_center"], demand_type=dtype, urgency="普通",
            status="已核准待转单",
        ))
        seq += 1
assert len(requisitions) == 72

# ============================================================
# 四、需求转订单草稿：无合规供应商暂缓；其余按供应商+SKU+仓+到货日合并
# ============================================================
for r in requisitions:
    chosen = SELECTIONS[r["sku"]]["chosen"]
    r["convert_status"] = "已转草稿" if chosen else "暂缓-无合规供应商"
    r["target_sup"] = chosen["sup"] if chosen else ""
    r["po_line"] = ""

converted_reqs = [r for r in requisitions if r["convert_status"] == "已转草稿"]
held_reqs = [r for r in requisitions if r["convert_status"] != "已转草稿"]
assert len(converted_reqs) == 66 and len(held_reqs) == 6

line_groups = {}
for r in converted_reqs:
    key = (r["target_sup"], r["sku"], r["wh"], r["need_date"])
    if key not in line_groups:
        line_groups[key] = dict(reqs=[], demand_qty=0)
    line_groups[key]["reqs"].append(r)
    line_groups[key]["demand_qty"] += r["qty"]
assert len(line_groups) == 55

# 排序保证同一供应商、到货日、仓库的订单行连续
line_keys = sorted(line_groups, key=lambda k: (k[0], k[3], k[2], k[1]))
order_keys = sorted({(k[0], k[2], k[3]) for k in line_keys}, key=lambda k: (k[0], k[2], k[1]))
order_no = {k: f"PO-D2603-{i:03d}" for i, k in enumerate(order_keys, 1)}
assert len(order_keys) == 20

order_lines = []
line_no_by_order = defaultdict(int)
for key in line_keys:
    sup_code, sku_code, wh_code, need_date = key
    grp = line_groups[key]
    sku = SKU_BY_CODE[sku_code]
    chosen = SELECTIONS[sku_code]["chosen"]
    sup = SUP_BY_CODE[sup_code]
    okey = (sup_code, wh_code, need_date)
    po = order_no[okey]
    line_no_by_order[po] += 1
    demand = grp["demand_qty"]
    moq = sku["moq"]
    pack = sku["pack"]
    purchase_qty = int(math.ceil(max(demand, moq) / pack) * pack)
    net = q2(D(purchase_qty) * chosen["price"])
    tax = q2(net * sku["tax"])
    gross = q2(net + tax)
    bench = BENCHMARK[sku_code]
    price_dev = q6(chosen["eff"] / bench - Decimal("1"))
    feasible = (need_date - ORDER_DATE).days >= chosen["lead"] + 1
    line = dict(
        po=po, line_no=line_no_by_order[po], sku=sku_code, sku_name=sku["name"],
        cat=sku["cat"], cat_name=sku["cat_name"], sup=sup_code, sup_name=sup["name"],
        wh=wh_code, wh_name=WH_BY_CODE[wh_code]["name"], need_date=need_date,
        req_count=len(grp["reqs"]), req_ids="、".join(x["rid"] for x in grp["reqs"]),
        demand_qty=demand, moq=moq, pack=pack, purchase_qty=purchase_qty, uom=sku["uom"],
        unit_price=chosen["price"], tax_rate=sku["tax"], net=net, tax=tax, gross=gross,
        benchmark=bench, price_dev=price_dev, qid=chosen["qid"], eff=chosen["eff"],
        lead=chosen["lead"], feasible=feasible, score=sup["score"],
        qty_ok=(purchase_qty >= moq and purchase_qty % pack == 0),
        adjusted=(purchase_qty > demand), perf_warning=(sup["score"] < 85),
        price_exception=(price_dev > Decimal("0.05")), select_reason=chosen["select_reason"],
    )
    order_lines.append(line)
    for rr in grp["reqs"]:
        rr["po_line"] = f"{po}-{line['line_no']:02d}"
assert len(order_lines) == 55

# 订单头与审批前校验
orders = []
for okey in order_keys:
    sup_code, wh_code, need_date = okey
    sup = SUP_BY_CODE[sup_code]
    wh = WH_BY_CODE[wh_code]
    lines = [x for x in order_lines if x["po"] == order_no[okey]]
    net = q2(sum(x["net"] for x in lines))
    tax = q2(sum(x["tax"] for x in lines))
    gross = q2(sum(x["gross"] for x in lines))
    if gross > Decimal("20000"):
        approval = "分管VP+供应链总监"
    elif gross > Decimal("12000"):
        approval = "供应链总监"
    else:
        approval = "采购经理"
    header = dict(
        po=order_no[okey], sup=sup_code, sup_name=sup["name"], wh=wh_code, wh_name=wh["name"],
        need_date=need_date, currency="CNY", payment=sup["payment"], invoice=sup["invoice"],
        buyer="周岚", cost_center=wh["cost_center"], address=wh["address"], contact=wh["contact"],
        line_count=len(lines), req_count=sum(x["req_count"] for x in lines),
        demand_qty=sum(x["demand_qty"] for x in lines), purchase_qty=sum(x["purchase_qty"] for x in lines),
        net=net, tax=tax, gross=gross, approval=approval, status="草稿待校验",
    )
    field_checks = {
        "供应商必填": bool(header["sup"]), "仓库必填": bool(header["wh"]),
        "到货日期必填": bool(header["need_date"]), "币种必填": bool(header["currency"]),
        "付款条款必填": bool(header["payment"]), "发票类型必填": bool(header["invoice"]),
        "采购员必填": bool(header["buyer"]), "成本中心必填": bool(header["cost_center"]),
        "收货地址必填": bool(header["address"]), "联系人必填": bool(header["contact"]),
        "行数有效": header["line_count"] > 0, "金额有效": header["gross"] > 0,
    }
    missing_cnt = sum(1 for v in field_checks.values() if not v)
    qty_ok_cnt = sum(1 for x in lines if x["qty_ok"])
    trace_ok_cnt = sum(1 for x in lines if x["req_ids"])
    infeasible_cnt = sum(1 for x in lines if not x["feasible"])
    price_exc_cnt = sum(1 for x in lines if x["price_exception"])
    perf_warn_cnt = sum(1 for x in lines if x["perf_warning"])
    amount_diff = q2(sum(x["gross"] for x in lines) - gross)
    hard_blocks = int(missing_cnt > 0) + int(infeasible_cnt > 0) + int(trace_ok_cnt != len(lines)) + int(amount_diff != 0)
    conclusion = "可提交审批" if hard_blocks == 0 else "阻断-需修正"
    causes = []
    if missing_cnt:
        causes.append("字段不完整")
    if infeasible_cnt:
        causes.append("交期不可行")
    if trace_ok_cnt != len(lines):
        causes.append("追溯缺失")
    if amount_diff != 0:
        causes.append("金额勾稽差")
    header.update(dict(lines=lines, field_checks=field_checks, missing_cnt=missing_cnt,
                       complete=(missing_cnt == 0), qty_ok_cnt=qty_ok_cnt,
                       trace_ok_cnt=trace_ok_cnt, infeasible_cnt=infeasible_cnt,
                       price_exc_cnt=price_exc_cnt, perf_warn_cnt=perf_warn_cnt,
                       amount_diff=amount_diff, hard_blocks=hard_blocks,
                       conclusion=conclusion, block_cause="、".join(causes) if causes else "无"))
    orders.append(header)
assert len(orders) == 20

# ============================================================
# 五、统计汇总与闭合断言
# ============================================================
TOTAL_REQ_LINES = len(requisitions)
TOTAL_REQ_QTY = sum(r["qty"] for r in requisitions)
CONVERTED_REQ_LINES = len(converted_reqs)
HELD_REQ_LINES = len(held_reqs)
CONVERTED_REQ_QTY = sum(r["qty"] for r in converted_reqs)
HELD_REQ_QTY = sum(r["qty"] for r in held_reqs)
PO_LINE_COUNT = len(order_lines)
PO_COUNT = len(orders)
TOTAL_DEMAND_QTY = sum(x["demand_qty"] for x in order_lines)
TOTAL_PURCHASE_QTY = sum(x["purchase_qty"] for x in order_lines)
QTY_EXCESS = TOTAL_PURCHASE_QTY - TOTAL_DEMAND_QTY
ADJUSTED_LINES = sum(1 for x in order_lines if x["adjusted"])
TOTAL_NET = q2(sum(x["net"] for x in order_lines))
TOTAL_TAX = q2(sum(x["tax"] for x in order_lines))
TOTAL_GROSS = q2(sum(x["gross"] for x in order_lines))
PASS_ORDERS = sum(1 for o in orders if o["conclusion"] == "可提交审批")
BLOCKED_ORDERS = PO_COUNT - PASS_ORDERS
INCOMPLETE_ORDERS = sum(1 for o in orders if not o["complete"])
INFEASIBLE_ORDERS = sum(1 for o in orders if o["infeasible_cnt"] > 0)
PRICE_EXCEPTION_LINES = sum(1 for x in order_lines if x["price_exception"])
PERF_WARNING_LINES = sum(1 for x in order_lines if x["perf_warning"])
TRACE_MISSING_LINES = sum(1 for x in order_lines if not x["req_ids"])
MAX_AMOUNT_DIFF = max((abs(o["amount_diff"]) for o in orders), default=Decimal("0"))
APPROVAL_COUNTS = {k: sum(1 for o in orders if o["approval"] == k)
                   for k in ["采购经理", "供应链总监", "分管VP+供应链总监"]}
SELECTED_SUPPLIERS = sorted({x["sup"] for x in order_lines})
QUOTE_ROWS = len(QUOTES)
ELIGIBLE_QUOTES = sum(1 for q in QUOTES if q["eligible"])
EXCLUDED_QUOTES = QUOTE_ROWS - ELIGIBLE_QUOTES
TIE_SELECTED_SKUS = sorted(sku for sku, v in SELECTIONS.items()
                           if v["chosen"] and v["chosen"]["select_reason"] == "最低有效价1%价差带内，综合评分最高")
SUP_ORDER_GROSS = {s: q2(sum(o["gross"] for o in orders if o["sup"] == s)) for s in SELECTED_SUPPLIERS}
SUP_LINE_COUNT = {s: sum(1 for x in order_lines if x["sup"] == s) for s in SELECTED_SUPPLIERS}
SUP_SKU_COUNT = {s: len({x["sku"] for x in order_lines if x["sup"] == s}) for s in SELECTED_SUPPLIERS}

assert TOTAL_REQ_LINES == 72
assert CONVERTED_REQ_LINES + HELD_REQ_LINES == TOTAL_REQ_LINES
assert CONVERTED_REQ_QTY + HELD_REQ_QTY == TOTAL_REQ_QTY
assert TOTAL_DEMAND_QTY == CONVERTED_REQ_QTY
assert sum(x["req_count"] for x in order_lines) == CONVERTED_REQ_LINES
assert sum(o["line_count"] for o in orders) == PO_LINE_COUNT
assert sum(o["req_count"] for o in orders) == CONVERTED_REQ_LINES
assert q2(sum(o["net"] for o in orders)) == TOTAL_NET
assert q2(sum(o["tax"] for o in orders)) == TOTAL_TAX
assert q2(sum(o["gross"] for o in orders)) == TOTAL_GROSS
assert MAX_AMOUNT_DIFF == Decimal("0.00")
assert PASS_ORDERS == 12 and BLOCKED_ORDERS == 8
assert INCOMPLETE_ORDERS == 5 and INFEASIBLE_ORDERS == 3
assert PRICE_EXCEPTION_LINES == 5 and PERF_WARNING_LINES == 10
assert ADJUSTED_LINES == 21 and QTY_EXCESS == 516
assert NO_ELIGIBLE_SKUS == ["BB-TY-002"]
print("orders:", PO_COUNT, "lines:", PO_LINE_COUNT, "gross:", TOTAL_GROSS,
      "pass/block:", PASS_ORDERS, BLOCKED_ORDERS)

# ============================================================
# 六、附件01 常规采购需求池（输入事实，不含转单结果）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "采购需求明细"
req_rows = []
for r in requisitions:
    req_rows.append([r["rid"], r["req_date"], r["demand_type"], r["wh"], r["wh_name"],
                     r["dept"], r["sku"], r["sku_name"], r["cat_name"], r["qty"], r["uom"],
                     r["need_date"], r["requester"], r["cost_center"], r["urgency"], r["status"]])
write_table(ws, 1,
            ["需求行号", "申请日期", "需求类型", "收货仓编码", "收货仓", "需求部门", "SKU", "SKU名称",
             "品类", "需求数量", "单位", "要求到货日期", "申请人", "成本中心", "紧急度", "需求状态"],
            req_rows,
            fmts={2: DATE_FMT, 10: INT_FMT, 12: DATE_FMT},
            widths=[13, 12, 12, 11, 18, 14, 12, 24, 14, 10, 8, 13, 10, 12, 9, 14],
            title=f"{ENTITY} · 附件01 常规采购需求池（{TOTAL_REQ_LINES}行，{REQ_START.isoformat()}~{REQ_END.isoformat()}）",
            notes=["口径：本附件仅提供已核准待转单的常规补货需求，不包含供应商选择、合并转单或审批校验结果。"])
ws2 = wb.create_sheet("字段口径")
field_rows = [
    ["需求行号", "采购需求池全局唯一编号；转单后必须保留追溯关系"],
    ["需求类型", "本批均为常规补货，不包含大促备货、新品首发或紧急插单"],
    ["需求数量", "门店群提报的最小销售单位需求，转单时按SKU规则合并"],
    ["要求到货日期", "需求方要求入仓日期；2026-03-27为第一补货波次，2026-04-03为第二补货波次"],
    ["成本中心", "按收货仓归集的物流成本中心"],
    ["需求状态", "附件截点时全部为已核准待转单"],
]
write_table(ws2, 1, ["字段", "口径说明"], field_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件01 采购需求字段口径")
wb.save(os.path.join(ATT, "附件01_常规采购需求池.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 SKU主数据与采购规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for s in SKU_MASTER:
    sku_rows.append([s["sku"], s["name"], s["cat"], s["cat_name"], s["uom"], s["tax"],
                     s["pack"], s["moq"], s["lead"], s["buyer"], s["active"], s["base_qty"]])
write_table(ws, 1,
            ["SKU", "SKU名称", "品类编码", "品类", "单位", "税率", "装箱数", "MOQ", "标准交期天",
             "采购员", "销售状态", "基准周需求"],
            sku_rows,
            fmts={6: PCT2_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 12: INT_FMT},
            widths=[12, 24, 10, 14, 8, 9, 9, 9, 11, 10, 10, 12],
            title=f"{ENTITY} · 附件02 SKU主数据与采购规则（{len(SKU_MASTER)}个SKU）",
            notes=["口径：装箱数与MOQ为常规采购转单约束；税率为增值税税率；标准交期用于审批前交期可行性校验。"])
ws2 = wb.create_sheet("采购规则")
rule_rows = [
    ["采购数量", "采购数量=向上装箱取整(MAX(合并需求数量, MOQ), 装箱数)"],
    ["税率口径", "报价为未税单价；订单行未税金额=采购数量×未税单价；税额=未税金额×税率"],
    ["单位口径", "全部SKU按最小销售单位采购，不做大促专列或新品首单加量"],
    ["状态约束", "仅在售SKU可自动转草稿；无合规供应商的SKU不得强行生成订单行"],
]
write_table(ws2, 1, ["规则", "口径说明"], rule_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件02 SKU采购规则")
wb.save(os.path.join(ATT, "附件02_SKU主数据与采购规则.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 供应商主数据与资质
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商主数据"
sup_rows = []
for s in SUPPLIERS:
    sup_rows.append([s["code"], s["name"], s["status"], "、".join(sorted(s["cats"])), s["score"],
                     s["ontime"], s["quality"], s["payment"], s["invoice"], s["contract_end"], s["currency"]])
write_table(ws, 1,
            ["供应商编码", "供应商名称", "准入状态", "资质品类", "综合评分", "准时交付率", "质量合格率",
             "付款条款", "发票类型", "合同到期日", "币种"],
            sup_rows,
            fmts={5: INT_FMT, 6: PCT2_FMT, 7: PCT2_FMT, 10: DATE_FMT},
            widths=[11, 26, 10, 22, 10, 11, 11, 12, 16, 12, 8],
            title=f"{ENTITY} · 附件03 供应商主数据与资质（{len(SUPPLIERS)}家）",
            notes=["口径：准入状态必须为合格且资质品类覆盖SKU品类，才允许进入自动比价；空白发票类型属于供应商主数据待补项。"])
ws2 = wb.create_sheet("品类资质矩阵")
mat_rows = []
cat_order = ["DIAPER", "CARE", "FEED", "SLEEP", "APPAREL", "TOY"]
for s in SUPPLIERS:
    mat_rows.append([s["code"], s["name"]] + ["具备" if c in s["cats"] else "不具备" for c in cat_order])
write_table(ws2, 1, ["供应商编码", "供应商名称"] + cat_order, mat_rows,
            widths=[11, 26, 10, 10, 10, 10, 10, 10],
            title=f"{ENTITY} · 附件03 供应商品类资质矩阵")
wb.save(os.path.join(ATT, "附件03_供应商主数据与资质.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 供应商报价与历史价格
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选报价明细"
quote_rows = []
for q in QUOTES:
    sku = SKU_BY_CODE[q["sku"]]
    quote_rows.append([q["qid"], q["sku"], sku["name"], sku["cat"], q["sup"], SUP_BY_CODE[q["sup"]]["name"],
                       q["price"], q["freight"], q["rebate"], q["vf"], q["vt"], q["lead"], "CNY"])
write_table(ws, 1,
            ["报价单号", "SKU", "SKU名称", "品类编码", "供应商编码", "供应商名称", "未税单价",
             "物流分摊", "返利抵扣", "报价生效日", "报价截止日", "承诺交期天", "币种"],
            quote_rows,
            fmts={7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 12: INT_FMT},
            widths=[18, 12, 24, 10, 11, 26, 11, 10, 10, 12, 12, 11, 8],
            title=f"{ENTITY} · 附件04 供应商候选报价明细（{len(QUOTES)}行）",
            notes=["口径：未税单价进入订单行金额；有效比价成本=未税单价+物流分摊-返利抵扣，仅用于供应商比选。"])
ws2 = wb.create_sheet("历史成交基准价")
bench_rows = []
for s in SKU_MASTER:
    bench_rows.append([s["sku"], s["name"], s["cat"], BENCHMARK[s["sku"]], "2025-12-15~2026-03-15", "未税"])
write_table(ws2, 1, ["SKU", "SKU名称", "品类编码", "90天基准价", "统计窗口", "价格口径"], bench_rows,
            fmts={4: NUM2_FMT}, widths=[12, 24, 10, 12, 26, 10],
            title=f"{ENTITY} · 附件04 历史成交基准价",
            notes=["口径：90天基准价为未税成交移动均价；价格例外以有效比价成本相对基准价衡量。"])
wb.save(os.path.join(ATT, "附件04_供应商报价与历史价格.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 草稿创建与审批校验规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "转换与分组规则"
conv_rows = [
    ["供应商准入", "供应商状态=合格、资质品类覆盖SKU品类、报价覆盖订单创建日、合同覆盖末批到货日、币种=CNY"],
    ["有效比价成本", "有效比价成本=未税单价+物流分摊-返利抵扣；先取合格候选最低有效价"],
    ["价差带择优", "最低有效价1%价差带内存在多家合格候选时，取综合评分最高者；评分相同再比较准时率与质量合格率"],
    ["需求合并", "按供应商+SKU+收货仓+要求到货日期合并需求行；来源需求行号必须全部保留"],
    ["采购数量", "采购数量=向上装箱取整(MAX(合并需求数量, MOQ), 装箱数)"],
    ["订单分组", "按供应商+收货仓+要求到货日期生成采购订单草稿；同组多SKU并入同一订单"],
    ["暂缓规则", "无合规供应商的SKU需求行暂缓，不得强行选择不合格供应商或过期报价"],
]
write_table(ws, 1, ["规则主题", "规则口径"], conv_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 采购需求转订单草稿规则",
            notes=["口径：本批为常规补货下单，不适用大促锁量、新品首单、紧急插单或分批到货专项规则。"])
ws2 = wb.create_sheet("必填字段清单")
mand_rows = [
    ["订单头", "供应商、仓库、要求到货日期、币种、付款条款、发票类型、采购员、成本中心、收货地址、联系人"],
    ["订单行", "SKU、来源需求行号、需求数量、MOQ、装箱数、采购数量、未税单价、税率、报价单号"],
    ["金额", "未税金额、税额、价税合计必须逐行计算并向订单头汇总"],
    ["追溯", "每条订单行必须能回溯至少一条采购需求行；合并行必须保留全部来源需求行号"],
]
write_table(ws2, 1, ["层级", "必填字段"], mand_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 采购订单草稿必填字段")
ws3 = wb.create_sheet("审批前校验规则")
val_rows = [
    ["字段完整性", "订单草稿12项必填/有效性检查缺失项数=0；发票类型等任一必填为空即阻断提交"],
    ["数量合规", "每个订单行采购数量≥MOQ且为装箱数整数倍；不合规即阻断"],
    ["金额勾稽", "订单行价税合计汇总与订单头价税合计差异必须=0.00元"],
    ["来源追溯", "订单行来源需求行号非空，且来源需求行数合计必须等于已转需求行数"],
    ["交期可行", "要求到货日期-订单创建日≥供应商承诺交期+1天收货缓冲；不满足即阻断"],
    ["价格例外", "有效比价成本相对90天基准价涨幅>5%为价格例外预警；≤8%可带预警提交，>8%阻断"],
    ["绩效预警", "中选供应商综合评分<85为绩效预警；预警不单独阻断，但审批意见必须披露"],
]
write_table(ws3, 1, ["校验主题", "判定口径"], val_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 审批前校验规则")
ws4 = wb.create_sheet("审批层级矩阵")
appr_rows = [
    ["价税合计≤12,000元", "采购经理", "常规补货标准审批"],
    ["12,000元<价税合计≤20,000元", "供应链总监", "金额中档升级审批"],
    ["价税合计>20,000元", "分管VP+供应链总监", "高金额双级审批"],
]
write_table(ws4, 1, ["金额区间", "审批层级", "说明"], appr_rows, widths=[28, 24, 54],
            title=f"{ENTITY} · 附件05 采购订单草稿审批层级矩阵")
wb.save(os.path.join(ATT, "附件05_草稿创建与审批校验规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：采购订单草稿创建与审批前校验底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "草稿创建结论总览"
ws_req = wb.create_sheet("采购需求转换明细")
ws_cmp = wb.create_sheet("供应商比价矩阵")
ws_ord = wb.create_sheet("采购订单草稿")
ws_lin = wb.create_sheet("订单草稿行明细")
ws_fld = wb.create_sheet("字段完整性校验")
ws_pre = wb.create_sheet("审批前校验")
ws_rep = wb.create_sheet("草稿创建报告与建议")

REQS = "'采购需求转换明细'"
CMP = "'供应商比价矩阵'"
ORD = "'采购订单草稿'"
LIN = "'订单草稿行明细'"
FLD = "'字段完整性校验'"
PRE = "'审批前校验'"
RQ_FIRST, RQ_LAST = 4, 4 + len(requisitions) - 1       # 4..75
RQ_TOTAL = RQ_LAST + 1
Q_FIRST, Q_LAST = 4, 4 + len(QUOTES) - 1               # 4..27
L_FIRST, L_LAST = 4, 4 + len(order_lines) - 1          # 4..58
O_FIRST, O_LAST = 4, 4 + len(orders) - 1               # 4..23
F_FIRST, F_LAST = O_FIRST, O_LAST
P_FIRST, P_LAST = O_FIRST, O_LAST
RR = lambda col: f"{REQS}!${col}${RQ_FIRST}:${col}${RQ_LAST}"
RL = lambda col: f"{LIN}!${col}${L_FIRST}:${col}${L_LAST}"
RO = lambda col: f"{ORD}!${col}${O_FIRST}:${col}${O_LAST}"
RF = lambda col: f"{FLD}!${col}${F_FIRST}:${col}${F_LAST}"
RP = lambda col: f"{PRE}!${col}${P_FIRST}:${col}${P_LAST}"

# ---- Sheet2 采购需求转换明细 ----
req_head = ["需求行号", "申请日期", "需求类型", "仓库编码", "仓库名称", "需求部门", "SKU", "SKU名称",
            "品类", "需求数量", "单位", "要求到货日期", "申请人", "成本中心", "转换状态",
            "目标供应商", "关联订单行", "说明"]
for ccol, h in enumerate(req_head, 1):
    put(ws_req, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_req.cell(row=1, column=1,
            value=f"{ENTITY} · 常规采购需求转订单草稿明细（{len(requisitions)}行）").font = TITLE_FONT
ws_req.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(req_head))
for ri, r in enumerate(requisitions, RQ_FIRST):
    note = "无合规供应商，暂缓转单" if r["convert_status"] != "已转草稿" else "已按供应商+SKU+仓+到货日合并"
    vals = [r["rid"], r["req_date"], r["demand_type"], r["wh"], r["wh_name"], r["dept"],
            r["sku"], r["sku_name"], r["cat_name"], r["qty"], r["uom"], r["need_date"],
            r["requester"], r["cost_center"], r["convert_status"], r["target_sup"], r["po_line"], note]
    fmts = {2: DATE_FMT, 10: INT_FMT, 12: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_req, ri, col, val, fmt=fmts.get(col))
put(ws_req, RQ_TOTAL, 1, "合计", bold=True)
put(ws_req, RQ_TOTAL, 10, (f"=SUM(J{RQ_FIRST}:J{RQ_LAST})", TOTAL_REQ_QTY), fmt=INT_FMT, bold=True)
put(ws_req, RQ_TOTAL, 15, (f"=COUNTIF(O{RQ_FIRST}:O{RQ_LAST},\"已转草稿\")&\"行已转/\"&COUNTIF(O{RQ_FIRST}:O{RQ_LAST},\"暂缓-无合规供应商\")&\"行暂缓\"",
                           f"{CONVERTED_REQ_LINES}行已转/{HELD_REQ_LINES}行暂缓"), bold=True)
autowidth(ws_req, [13, 12, 12, 10, 18, 14, 12, 24, 14, 10, 8, 13, 10, 12, 18, 11, 16, 34])
wrap_all(ws_req)
print("req sheet done")

# ---- Sheet3 供应商比价矩阵 ----
cmp_head = ["SKU", "SKU名称", "品类编码", "供应商编码", "供应商名称", "报价单号", "未税单价",
            "物流分摊", "返利抵扣", "有效比价成本", "供应商评分", "准时交付率", "质量合格率",
            "90天基准价", "报价截止日", "准入判定", "排除/准入原因", "对基准差异率", "比价结论"]
for ccol, h in enumerate(cmp_head, 1):
    put(ws_cmp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cmp.cell(row=1, column=1,
            value=f"{ENTITY} · 供应商准入与有效比价矩阵（{len(QUOTES)}个候选报价）").font = TITLE_FONT
ws_cmp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cmp_head))
for ri, q in enumerate(QUOTES, Q_FIRST):
    sku = SKU_BY_CODE[q["sku"]]
    sup = SUP_BY_CODE[q["sup"]]
    dev = q6(q["eff"] / BENCHMARK[q["sku"]] - Decimal("1"))
    if q["selected"]:
        conclusion = "中选"
    elif q["eligible"]:
        conclusion = "备选"
    else:
        conclusion = "排除"
    vals = [
        q["sku"], sku["name"], sku["cat"], q["sup"], sup["name"], q["qid"], q["price"],
        q["freight"], q["rebate"],
        (f"=ROUND(G{ri}+H{ri}-I{ri},2)", q["eff"]),
        sup["score"], sup["ontime"], sup["quality"], BENCHMARK[q["sku"]], q["vt"],
        "合格" if q["eligible"] else "排除", q["reject_reason"],
        (f"=IF(N{ri}>0,ROUND(J{ri}/N{ri}-1,6),0)", dev),
        conclusion,
    ]
    fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT,
            12: PCT2_FMT, 13: PCT2_FMT, 14: NUM2_FMT, 15: DATE_FMT, 18: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cmp, ri, col, val, fmt=fmts.get(col))
autowidth(ws_cmp, [12, 24, 10, 11, 26, 18, 11, 10, 10, 12, 10, 11, 11, 12, 12, 10, 24, 12, 10])
wrap_all(ws_cmp)
print("comparison sheet done")

# ---- Sheet5 订单草稿行明细 ----
lin_head = ["订单号", "订单行号", "SKU", "SKU名称", "品类编码", "供应商编码", "供应商名称",
            "仓库编码", "要求到货日期", "来源需求行数", "来源需求单号", "需求数量", "MOQ", "装箱数",
            "采购数量", "单位", "未税单价", "税率", "未税金额", "税额", "价税合计", "90天基准价",
            "有效价偏差率", "报价单号", "有效比价成本", "承诺交期天", "交期可行", "数量合规",
            "MOQ装箱调整", "供应商评分", "绩效预警", "选型说明"]
for ccol, h in enumerate(lin_head, 1):
    put(ws_lin, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_lin.cell(row=1, column=1,
            value=f"{ENTITY} · 采购订单草稿行明细（{len(order_lines)}行，合并自{CONVERTED_REQ_LINES}行需求）").font = TITLE_FONT
ws_lin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lin_head))
for ri, x in enumerate(order_lines, L_FIRST):
    vals = [
        x["po"], x["line_no"], x["sku"], x["sku_name"], x["cat"], x["sup"], x["sup_name"],
        x["wh"], x["need_date"], x["req_count"], x["req_ids"], x["demand_qty"], x["moq"], x["pack"],
        (f"=INT((MAX(L{ri},M{ri})+N{ri}-1)/N{ri})*N{ri}", x["purchase_qty"]),
        x["uom"], x["unit_price"], x["tax_rate"],
        (f"=ROUND(O{ri}*Q{ri},2)", x["net"]),
        (f"=ROUND(S{ri}*R{ri},2)", x["tax"]),
        (f"=ROUND(S{ri}+T{ri},2)", x["gross"]),
        x["benchmark"],
        (f"=IF(V{ri}>0,ROUND(Y{ri}/V{ri}-1,6),0)", x["price_dev"]),
        x["qid"], x["eff"], x["lead"],
        (f"=IF(I{ri}-DATE({ORDER_DATE.year},{ORDER_DATE.month},{ORDER_DATE.day})>=Z{ri}+1,\"可行\",\"不可行\")",
         "可行" if x["feasible"] else "不可行"),
        (f"=IF(AND(O{ri}>=M{ri},MOD(O{ri},N{ri})=0),\"合规\",\"不合规\")",
         "合规" if x["qty_ok"] else "不合规"),
        (f"=IF(O{ri}>L{ri},\"是\",\"否\")", "是" if x["adjusted"] else "否"),
        x["score"],
        (f"=IF(AD{ri}<85,\"是\",\"否\")", "是" if x["perf_warning"] else "否"),
        x["select_reason"],
    ]
    fmts = {2: INT_FMT, 9: DATE_FMT, 10: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
            15: INT_FMT, 17: NUM2_FMT, 18: PCT2_FMT, 19: NUM2_FMT, 20: NUM2_FMT,
            21: NUM2_FMT, 22: NUM2_FMT, 23: PCT6_FMT, 25: NUM2_FMT, 26: INT_FMT, 30: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_lin, ri, col, val, fmt=fmts.get(col))
L_TOTAL = L_LAST + 1
put(ws_lin, L_TOTAL, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (10, f"=SUM(J{L_FIRST}:J{L_LAST})", CONVERTED_REQ_LINES, INT_FMT),
    (12, f"=SUM(L{L_FIRST}:L{L_LAST})", TOTAL_DEMAND_QTY, INT_FMT),
    (15, f"=SUM(O{L_FIRST}:O{L_LAST})", TOTAL_PURCHASE_QTY, INT_FMT),
    (19, f"=SUM(S{L_FIRST}:S{L_LAST})", TOTAL_NET, NUM2_FMT),
    (20, f"=SUM(T{L_FIRST}:T{L_LAST})", TOTAL_TAX, NUM2_FMT),
    (21, f"=SUM(U{L_FIRST}:U{L_LAST})", TOTAL_GROSS, NUM2_FMT),
    (28, f"=COUNTIF(AB{L_FIRST}:AB{L_LAST},\"合规\")", sum(1 for x in order_lines if x["qty_ok"]), INT_FMT),
    (29, f"=COUNTIF(AC{L_FIRST}:AC{L_LAST},\"是\")", ADJUSTED_LINES, INT_FMT),
    (31, f"=COUNTIF(AE{L_FIRST}:AE{L_LAST},\"是\")", PERF_WARNING_LINES, INT_FMT),
]:
    put(ws_lin, L_TOTAL, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_lin, [13, 9, 12, 24, 10, 11, 26, 10, 13, 11, 30, 10, 9, 9, 10, 8,
                   11, 9, 12, 11, 12, 12, 12, 18, 12, 11, 10, 10, 13, 10, 10, 32])
wrap_all(ws_lin)
print("line sheet done")

# ---- Sheet4 采购订单草稿 ----
ord_head = ["订单号", "供应商编码", "供应商名称", "仓库编码", "仓库名称", "要求到货日期", "币种",
            "付款条款", "发票类型", "采购员", "成本中心", "收货地址", "联系人", "订单行数",
            "来源需求行数", "需求数量", "采购数量", "未税金额", "税额", "价税合计", "审批层级", "草稿状态"]
for ccol, h in enumerate(ord_head, 1):
    put(ws_ord, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ord.cell(row=1, column=1,
            value=f"{ENTITY} · 采购订单草稿（{len(orders)}份，常规补货）").font = TITLE_FONT
ws_ord.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ord_head))
for ri, o in enumerate(orders, O_FIRST):
    vals = [
        o["po"], o["sup"], o["sup_name"], o["wh"], o["wh_name"], o["need_date"], o["currency"],
        o["payment"], o["invoice"], o["buyer"], o["cost_center"], o["address"], o["contact"],
        (f"=COUNTIFS({RL('A')},A{ri})", o["line_count"]),
        (f"=SUMIFS({RL('J')},{RL('A')},A{ri})", o["req_count"]),
        (f"=SUMIFS({RL('L')},{RL('A')},A{ri})", o["demand_qty"]),
        (f"=SUMIFS({RL('O')},{RL('A')},A{ri})", o["purchase_qty"]),
        (f"=SUMIFS({RL('S')},{RL('A')},A{ri})", o["net"]),
        (f"=SUMIFS({RL('T')},{RL('A')},A{ri})", o["tax"]),
        (f"=SUMIFS({RL('U')},{RL('A')},A{ri})", o["gross"]),
        (f"=IF(T{ri}>20000,\"分管VP+供应链总监\",IF(T{ri}>12000,\"供应链总监\",\"采购经理\"))", o["approval"]),
        o["status"],
    ]
    fmts = {6: DATE_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT,
            18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ord, ri, col, val, fmt=fmts.get(col))
O_TOTAL = O_LAST + 1
put(ws_ord, O_TOTAL, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (14, f"=SUM(N{O_FIRST}:N{O_LAST})", PO_LINE_COUNT, INT_FMT),
    (15, f"=SUM(O{O_FIRST}:O{O_LAST})", CONVERTED_REQ_LINES, INT_FMT),
    (16, f"=SUM(P{O_FIRST}:P{O_LAST})", TOTAL_DEMAND_QTY, INT_FMT),
    (17, f"=SUM(Q{O_FIRST}:Q{O_LAST})", TOTAL_PURCHASE_QTY, INT_FMT),
    (18, f"=SUM(R{O_FIRST}:R{O_LAST})", TOTAL_NET, NUM2_FMT),
    (19, f"=SUM(S{O_FIRST}:S{O_LAST})", TOTAL_TAX, NUM2_FMT),
    (20, f"=SUM(T{O_FIRST}:T{O_LAST})", TOTAL_GROSS, NUM2_FMT),
]:
    put(ws_ord, O_TOTAL, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_ord, [13, 11, 26, 10, 18, 13, 8, 12, 16, 10, 12, 34, 22, 9, 12, 10, 10, 12, 11, 12, 20, 12])
wrap_all(ws_ord)
print("order sheet done")

# ---- Sheet6 字段完整性校验 ----
fld_head = ["订单号", "供应商必填", "仓库必填", "到货日期必填", "币种必填", "付款条款必填",
            "发票类型必填", "采购员必填", "成本中心必填", "收货地址必填", "联系人必填",
            "行数有效", "金额有效", "缺失项数", "完整性判定"]
for ccol, h in enumerate(fld_head, 1):
    put(ws_fld, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_fld.cell(row=1, column=1,
            value=f"{ENTITY} · 采购订单草稿字段完整性校验（{len(orders)}份×12项）").font = TITLE_FONT
ws_fld.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fld_head))
field_refs = [
    ("供应商必填", "B"), ("仓库必填", "D"), ("到货日期必填", "F"), ("币种必填", "G"),
    ("付款条款必填", "H"), ("发票类型必填", "I"), ("采购员必填", "J"), ("成本中心必填", "K"),
    ("收货地址必填", "L"), ("联系人必填", "M"),
]
for ri, o in enumerate(orders, F_FIRST):
    put(ws_fld, ri, 1, o["po"])
    for offset, (name, refcol) in enumerate(field_refs, 2):
        cache = "完整" if o["field_checks"][name] else "缺失"
        put(ws_fld, ri, offset,
            (f"=IF({ORD}!{refcol}{ri}<>\"\",\"完整\",\"缺失\")", cache))
    cache_line = "有效" if o["field_checks"]["行数有效"] else "缺失"
    cache_amt = "有效" if o["field_checks"]["金额有效"] else "缺失"
    put(ws_fld, ri, 12, (f"=IF({ORD}!N{ri}>0,\"有效\",\"缺失\")", cache_line))
    put(ws_fld, ri, 13, (f"=IF({ORD}!T{ri}>0,\"有效\",\"缺失\")", cache_amt))
    put(ws_fld, ri, 14, (f"=COUNTIF(B{ri}:M{ri},\"缺失\")", o["missing_cnt"]), fmt=INT_FMT)
    put(ws_fld, ri, 15, (f"=IF(N{ri}=0,\"完整\",\"不完整\")", "完整" if o["complete"] else "不完整"))
F_TOTAL = F_LAST + 1
put(ws_fld, F_TOTAL, 1, "合计", bold=True)
put(ws_fld, F_TOTAL, 14, (f"=SUM(N{F_FIRST}:N{F_LAST})", sum(o["missing_cnt"] for o in orders)), fmt=INT_FMT, bold=True)
put(ws_fld, F_TOTAL, 15, (f"=COUNTIF(O{F_FIRST}:O{F_LAST},\"完整\")&\"份完整/\"&COUNTIF(O{F_FIRST}:O{F_LAST},\"不完整\")&\"份不完整\"",
                          f"{sum(1 for o in orders if o['complete'])}份完整/{INCOMPLETE_ORDERS}份不完整"), bold=True)
autowidth(ws_fld, [13, 11, 11, 13, 10, 13, 13, 11, 13, 13, 11, 10, 10, 10, 12])
wrap_all(ws_fld)
print("field sheet done")

# ---- Sheet7 审批前校验 ----
pre_head = ["订单号", "供应商准入", "字段完整性", "数量合规行数", "订单行数", "数量合规率",
            "金额勾稽差", "来源追溯行数", "追溯完整", "交期不可行行数", "交期判定",
            "价格例外行数", "绩效预警行数", "硬性阻断项数", "审批前结论", "审批层级", "处理建议"]
for ccol, h in enumerate(pre_head, 1):
    put(ws_pre, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pre.cell(row=1, column=1,
            value=f"{ENTITY} · 采购订单草稿审批前校验（{len(orders)}份）").font = TITLE_FONT
ws_pre.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pre_head))
for ri, o in enumerate(orders, P_FIRST):
    if o["conclusion"] == "可提交审批" and o["price_exc_cnt"]:
        advice = "带价格例外说明提交审批"
    elif o["conclusion"] == "可提交审批":
        advice = "按审批层级提交"
    elif not o["complete"]:
        advice = "补全发票类型后重新校验"
    elif o["infeasible_cnt"]:
        advice = "调整到货日期或拆分校准交期"
    else:
        advice = "修正阻断项后重新校验"
    vals = [
        o["po"], "通过",
        (f"={FLD}!O{ri}", "完整" if o["complete"] else "不完整"),
        (f"=COUNTIFS({RL('A')},A{ri},{RL('AB')},\"合规\")", o["qty_ok_cnt"]),
        (f"=COUNTIFS({RL('A')},A{ri})", o["line_count"]),
        (f"=IF(E{ri}>0,ROUND(D{ri}/E{ri},6),0)", ratio6(o["qty_ok_cnt"], o["line_count"])),
        (f"=ROUND(SUMIFS({RL('U')},{RL('A')},A{ri})-{ORD}!T{ri},2)", o["amount_diff"]),
        (f"=COUNTIFS({RL('A')},A{ri},{RL('K')},\"<>\")", o["trace_ok_cnt"]),
        (f"=IF(H{ri}=E{ri},\"完整\",\"缺失\")", "完整" if o["trace_ok_cnt"] == o["line_count"] else "缺失"),
        (f"=COUNTIFS({RL('A')},A{ri},{RL('AA')},\"不可行\")", o["infeasible_cnt"]),
        (f"=IF(J{ri}=0,\"可行\",\"不可行\")", "可行" if o["infeasible_cnt"] == 0 else "不可行"),
        (f"=COUNTIFS({RL('A')},A{ri},{RL('W')},\">0.05\")", o["price_exc_cnt"]),
        (f"=COUNTIFS({RL('A')},A{ri},{RL('AE')},\"是\")", o["perf_warn_cnt"]),
        (f"=IF(C{ri}=\"不完整\",1,0)+IF(K{ri}=\"不可行\",1,0)+IF(I{ri}=\"缺失\",1,0)+IF(G{ri}<>0,1,0)", o["hard_blocks"]),
        (f"=IF(N{ri}=0,\"可提交审批\",\"阻断-需修正\")", o["conclusion"]),
        (f"={ORD}!U{ri}", o["approval"]),
        advice,
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT, 8: INT_FMT, 10: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pre, ri, col, val, fmt=fmts.get(col))
P_TOTAL = P_LAST + 1
put(ws_pre, P_TOTAL, 1, "合计", bold=True)
for col, formula, cache, fmt in [
    (4, f"=SUM(D{P_FIRST}:D{P_LAST})", sum(o["qty_ok_cnt"] for o in orders), INT_FMT),
    (5, f"=SUM(E{P_FIRST}:E{P_LAST})", PO_LINE_COUNT, INT_FMT),
    (7, f"=MAX(ABS(MIN(G{P_FIRST}:G{P_LAST})),ABS(MAX(G{P_FIRST}:G{P_LAST})))", Decimal("0"), NUM2_FMT),
    (8, f"=SUM(H{P_FIRST}:H{P_LAST})", sum(o["trace_ok_cnt"] for o in orders), INT_FMT),
    (10, f"=SUM(J{P_FIRST}:J{P_LAST})", sum(o["infeasible_cnt"] for o in orders), INT_FMT),
    (12, f"=SUM(L{P_FIRST}:L{P_LAST})", PRICE_EXCEPTION_LINES, INT_FMT),
    (13, f"=SUM(M{P_FIRST}:M{P_LAST})", PERF_WARNING_LINES, INT_FMT),
    (14, f"=SUM(N{P_FIRST}:N{P_LAST})", sum(o["hard_blocks"] for o in orders), INT_FMT),
    (15, f"=COUNTIF(O{P_FIRST}:O{P_LAST},\"可提交审批\")", PASS_ORDERS, INT_FMT),
]:
    put(ws_pre, P_TOTAL, col, (formula, cache), fmt=fmt, bold=True)
autowidth(ws_pre, [13, 11, 11, 12, 9, 11, 12, 12, 10, 14, 10, 12, 12, 13, 14, 20, 30])
wrap_all(ws_pre)
print("preapproval sheet done")

# ---- Sheet1 草稿创建结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 常规采购订单草稿创建结论总览（{ORDER_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
max_price_dev = max(x["price_dev"] for x in order_lines)
summary_rows = [
    ("采购需求行数", (f"=COUNTA({RR('A')})", TOTAL_REQ_LINES), "行", "附件01采购需求池"),
    ("采购需求总量", (f"=SUM({RR('J')})", TOTAL_REQ_QTY), "件/包/套", "含暂缓需求"),
    ("已转换需求行数", (f"=COUNTIF({RR('O')},\"已转草稿\")", CONVERTED_REQ_LINES), "行", "有合规供应商的需求"),
    ("暂缓需求行数", (f"=COUNTIF({RR('O')},\"暂缓-无合规供应商\")", HELD_REQ_LINES), "行", "BB-TY-002无合规供应商"),
    ("需求转换率", ("=IF(B4>0,ROUND(B6/B4,6),0)", ratio6(CONVERTED_REQ_LINES, TOTAL_REQ_LINES)), "比例", "已转换需求行÷全部需求行"),
    ("采购订单草稿数", (f"=COUNTA({RO('A')})", PO_COUNT), "份", "供应商+仓+到货日分组"),
    ("订单行数", (f"=COUNTA({RL('A')})", PO_LINE_COUNT), "行", "供应商+SKU+仓+到货日合并"),
    ("来源需求追溯行数", (f"=SUM({RL('J')})", CONVERTED_REQ_LINES), "行", "订单行来源需求数合计"),
    ("需求数量闭合", (f"=SUM({RL('L')})", TOTAL_DEMAND_QTY), "件/包/套", "已转需求数量=订单行需求数量"),
    ("采购数量合计", (f"=SUM({RL('O')})", TOTAL_PURCHASE_QTY), "件/包/套", "MOQ与装箱取整后"),
    ("MOQ/装箱调整行数", (f"=COUNTIF({RL('AC')},\"是\")", ADJUSTED_LINES), "行", "采购数量>需求数量"),
    ("装箱/MOQ溢量", ("=B13-B12", QTY_EXCESS), "件/包/套", "采购数量-需求数量"),
    ("未税金额合计", (f"=SUM({RL('S')})", TOTAL_NET), "元", "采购数量×未税单价"),
    ("税额合计", (f"=SUM({RL('T')})", TOTAL_TAX), "元", "未税金额×13%"),
    ("价税合计", (f"=SUM({RL('U')})", TOTAL_GROSS), "元", "未税金额+税额"),
    ("最大金额勾稽差", (f"=MAX(ABS(MIN({RP('G')})),ABS(MAX({RP('G')})))", Decimal("0")), "元", "订单行汇总 vs 订单头"),
    ("中选供应商数", len(SELECTED_SUPPLIERS), "家", "SUP01/SUP02/SUP03/SUP04"),
    ("候选报价行数", len(QUOTES), "行", "附件04候选报价"),
    ("合格候选报价数", ELIGIBLE_QUOTES, "行", "准入+品类+有效期+合同+币种"),
    ("排除候选报价数", EXCLUDED_QUOTES, "行", "待准入/资质缺失/过期"),
    ("无合规供应商SKU数", len(NO_ELIGIBLE_SKUS), "个", "BB-TY-002"),
    ("可提交审批订单数", (f"=COUNTIF({RP('O')},\"可提交审批\")", PASS_ORDERS), "份", "硬性阻断项数=0"),
    ("阻断订单数", (f"=COUNTIF({RP('O')},\"阻断-需修正\")", BLOCKED_ORDERS), "份", "字段或交期硬性阻断"),
    ("字段不完整订单数", (f"=COUNTIF({RP('C')},\"不完整\")", INCOMPLETE_ORDERS), "份", "SUP04发票类型缺失"),
    ("交期不可行订单数", (f"=COUNTIF({RP('K')},\"不可行\")", INFEASIBLE_ORDERS), "份", "SUP03首波交期不足"),
    ("价格例外行数", (f"=COUNTIF({RL('W')},\">0.05\")", PRICE_EXCEPTION_LINES), "行", "有效价比基准涨幅>5%"),
    ("绩效预警行数", (f"=COUNTIF({RL('AE')},\"是\")", PERF_WARNING_LINES), "行", "中选供应商评分<85"),
    ("采购经理审批订单数", (f"=COUNTIF({RO('U')},\"采购经理\")", APPROVAL_COUNTS["采购经理"]), "份", "价税合计≤12,000元"),
    ("供应链总监审批订单数", (f"=COUNTIF({RO('U')},\"供应链总监\")", APPROVAL_COUNTS["供应链总监"]), "份", "12,000元<价税合计≤20,000元"),
    ("VP双级审批订单数", (f"=COUNTIF({RO('U')},\"分管VP+供应链总监\")", APPROVAL_COUNTS["分管VP+供应链总监"]), "份", "价税合计>20,000元"),
    ("价差带择优SKU数", len(TIE_SELECTED_SKUS), "个", "1%价差带内综合评分最高"),
    ("最高价格例外偏差率", max_price_dev, "比例", "BB-SL-002有效价58.83÷基准55.90-1"),
    ("全部来源追溯完整", "是" if TRACE_MISSING_LINES == 0 else "否", "判定", "订单行来源需求单号非空"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2:
            if ri in {8, 35}:
                fmt = PCT6_FMT
            elif ri in {16, 17, 18, 19}:
                fmt = NUM2_FMT
            elif isinstance(val, tuple) and isinstance(val[1], (int, Decimal)):
                fmt = INT_FMT
            elif isinstance(val, (int, Decimal)):
                fmt = INT_FMT if float(val) == int(float(val)) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 12, 62])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 草稿创建报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 常规采购订单草稿创建报告（{ORDER_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
sl002_dev = next(x["price_dev"] for x in order_lines if x["sku"] == "BB-SL-002")
sup_summary = "；".join(
    f"{s} {SUP_BY_CODE[s]['name']}承制{SUP_SKU_COUNT[s]}个SKU/{SUP_LINE_COUNT[s]}行，价税合计{money(SUP_ORDER_GROSS[s])}元"
    for s in SELECTED_SUPPLIERS
)
report_lines = [
    ("一、任务边界",
     f"本次为{ENTITY}（{LEGAL_ENTITY}）常规采购补货下单，不采用大促锁量、新品首发、紧急插单或分批到货专项规则。"
     f"需求池共{TOTAL_REQ_LINES}行、{TOTAL_REQ_QTY}件/包/套，覆盖12个SKU、4个收货仓和两个常规到货波次。"),
    ("二、供应商选择与比价结论",
     f"候选报价{len(QUOTES)}行，其中合格候选{ELIGIBLE_QUOTES}行、排除{EXCLUDED_QUOTES}行。"
     "排除原因包括供应商待准入、品类资质缺失和报价过期。BB-CR-001、BB-FD-001、BB-AP-001触发最低有效价1%价差带规则，"
     "均选择综合评分更高供应商。BB-TY-002因唯一低价候选不具备TOY资质且另一报价过期，6行需求暂缓。"),
    ("三、订单草稿转换结果",
     f"{CONVERTED_REQ_LINES}行需求转为{PO_LINE_COUNT}行订单行，合并生成{PO_COUNT}份采购订单草稿；"
     f"订单行需求数量{TOTAL_DEMAND_QTY}，采购数量{TOTAL_PURCHASE_QTY}，MOQ/装箱调整{ADJUSTED_LINES}行、溢量{QTY_EXCESS}。"
     f"供应结构：{sup_summary}。"),
    ("四、金额与审批层级",
     f"订单未税金额{money(TOTAL_NET)}元、税额{money(TOTAL_TAX)}元、价税合计{money(TOTAL_GROSS)}元，订单行与订单头最大勾稽差0.00元。"
     f"审批层级分布：采购经理{APPROVAL_COUNTS['采购经理']}份、供应链总监{APPROVAL_COUNTS['供应链总监']}份、分管VP+供应链总监{APPROVAL_COUNTS['分管VP+供应链总监']}份。"),
    ("五、审批前校验结论",
     f"{PASS_ORDERS}份订单可提交审批，{BLOCKED_ORDERS}份阻断。阻断包括SUP04发票类型缺失导致{INCOMPLETE_ORDERS}份字段不完整，"
     f"以及SUP03首波订单受寝居/服饰交期与1天收货缓冲影响导致{INFEASIBLE_ORDERS}份交期不可行。"
     f"BB-SL-002有效价比90天基准高{q6(sl002_dev * 100):.6f}%，形成{PRICE_EXCEPTION_LINES}行价格例外预警；SUP04评分82形成{PERF_WARNING_LINES}行绩效预警。"),
    ("六、处置建议",
     "1. 对BB-TY-002重新发起合格供应商寻源或刷新过期报价，未准入前不得转单。\n"
     "2. SUP04补齐发票类型主数据后再提交其5份草稿，并把评分82的绩效预警写入审批意见。\n"
     "3. SUP03首波3份订单调整到货日或与供应商确认压缩交期；未修正前不得提交。\n"
     "4. BB-SL-002价格例外需附带涨价说明，复核寝居用品协议价。\n"
     "5. 21行MOQ/装箱溢量入库后纳入安全库存复核，避免常规补货被误用大促备货口径。"),
]
r = 3
for title, body in report_lines:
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
# 十二、保存交付物、公式缓存回读与语义复核
# ============================================================
DELIV_NAME = "棉朵BloomBaby_常规采购订单草稿创建底稿.xlsx"
deliv_path = os.path.join(DEL, DELIV_NAME)
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_req_v = wbv["采购需求转换明细"]
ws_lin_v = wbv["订单草稿行明细"]
ws_ord_v = wbv["采购订单草稿"]
ws_pre_v = wbv["审批前校验"]
ws_sum_v = wbv["草稿创建结论总览"]

errors = []
# 1) 需求层计数与数量闭合
n_req_rows = sum(1 for i in range(RQ_FIRST, RQ_LAST + 1) if ws_req_v.cell(row=i, column=1).value)
if n_req_rows != TOTAL_REQ_LINES:
    errors.append(f"需求行数 {n_req_rows} != {TOTAL_REQ_LINES}")
req_qty_cache = D(ws_req_v.cell(row=RQ_TOTAL, column=10).value or 0)
if req_qty_cache != D(TOTAL_REQ_QTY):
    errors.append(f"需求总量缓存 {req_qty_cache} != {TOTAL_REQ_QTY}")
# 2) 订单行层计数、数量与金额闭合
n_line_rows = sum(1 for i in range(L_FIRST, L_LAST + 1) if ws_lin_v.cell(row=i, column=1).value)
if n_line_rows != PO_LINE_COUNT:
    errors.append(f"订单行数 {n_line_rows} != {PO_LINE_COUNT}")
line_checks = [
    (10, CONVERTED_REQ_LINES, "来源需求行数"), (12, TOTAL_DEMAND_QTY, "需求数量"),
    (15, TOTAL_PURCHASE_QTY, "采购数量"), (19, TOTAL_NET, "未税金额"),
    (20, TOTAL_TAX, "税额"), (21, TOTAL_GROSS, "价税合计"),
]
for col, exp, name in line_checks:
    v = ws_lin_v.cell(row=L_TOTAL, column=col).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.005"):
        errors.append(f"订单行合计{name} {v} != {exp}")
# 3) 订单头层合计=订单行层合计
for col, exp, name in [(14, PO_LINE_COUNT, "订单行数"), (15, CONVERTED_REQ_LINES, "需求行数"),
                       (18, TOTAL_NET, "未税金额"), (19, TOTAL_TAX, "税额"), (20, TOTAL_GROSS, "价税合计")]:
    v = ws_ord_v.cell(row=O_TOTAL, column=col).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.005"):
        errors.append(f"订单头合计{name} {v} != {exp}")
# 4) 审批前校验：勾稽差全0、结论计数闭合
for i in range(P_FIRST, P_LAST + 1):
    v = ws_pre_v.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"审批前校验行{i}金额勾稽差非零: {v}")
        break
pass_cache = sum(1 for i in range(P_FIRST, P_LAST + 1)
                 if ws_pre_v.cell(row=i, column=15).value == "可提交审批")
if pass_cache != PASS_ORDERS:
    errors.append(f"可提交审批订单数 {pass_cache} != {PASS_ORDERS}")
# 5) 总览关键值（B4/B9/B16/B18/B25）
sum_checks = [(4, TOTAL_REQ_LINES), (9, PO_COUNT), (16, TOTAL_NET), (18, TOTAL_GROSS), (25, PASS_ORDERS)]
for rr, exp in sum_checks:
    v = ws_sum_v.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.005"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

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
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
print("formula nodes:", formula_nodes)

# ============================================================
# 十三、stats.json：数字实算、计数闭合与金额勾稽证据
# ============================================================
pass_by_sup = {s: sum(1 for o in orders if o["sup"] == s and o["conclusion"] == "可提交审批")
               for s in SELECTED_SUPPLIERS}
block_by_sup = {s: sum(1 for o in orders if o["sup"] == s and o["conclusion"] != "可提交审批")
                for s in SELECTED_SUPPLIERS}
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "scenario": "常规采购下单（非大促/新品备货）",
    "order_date": ORDER_DATE.isoformat(),
    "requisition_window": [REQ_START.isoformat(), REQ_END.isoformat()],
    "delivery_waves": [DELIVERY_WAVE1.isoformat(), DELIVERY_WAVE2.isoformat()],
    "input": {
        "requisition_lines": TOTAL_REQ_LINES,
        "requisition_qty": TOTAL_REQ_QTY,
        "sku_count": len(SKU_MASTER),
        "warehouse_count": len(WAREHOUSES),
        "supplier_master_count": len(SUPPLIERS),
        "quote_rows": QUOTE_ROWS,
        "eligible_quote_rows": ELIGIBLE_QUOTES,
        "excluded_quote_rows": EXCLUDED_QUOTES,
    },
    "conversion": {
        "converted_requisition_lines": CONVERTED_REQ_LINES,
        "held_requisition_lines": HELD_REQ_LINES,
        "converted_requisition_qty": CONVERTED_REQ_QTY,
        "held_requisition_qty": HELD_REQ_QTY,
        "conversion_rate": ratio6(CONVERTED_REQ_LINES, TOTAL_REQ_LINES),
        "po_count": PO_COUNT,
        "po_line_count": PO_LINE_COUNT,
        "demand_qty_in_po": TOTAL_DEMAND_QTY,
        "purchase_qty": TOTAL_PURCHASE_QTY,
        "moq_pack_excess_qty": QTY_EXCESS,
        "moq_pack_adjusted_lines": ADJUSTED_LINES,
        "no_eligible_supplier_skus": NO_ELIGIBLE_SKUS,
    },
    "amounts": {
        "net": float(TOTAL_NET),
        "tax": float(TOTAL_TAX),
        "gross": float(TOTAL_GROSS),
        "max_order_line_header_diff": float(MAX_AMOUNT_DIFF),
        "by_supplier_gross": {k: float(v) for k, v in SUP_ORDER_GROSS.items()},
    },
    "supplier_selection": {
        "selected_suppliers": SELECTED_SUPPLIERS,
        "selected_sku_count_by_supplier": SUP_SKU_COUNT,
        "po_line_count_by_supplier": SUP_LINE_COUNT,
        "tie_selected_skus": TIE_SELECTED_SKUS,
        "price_exception_lines": PRICE_EXCEPTION_LINES,
        "max_price_deviation": float(max_price_dev),
        "performance_warning_lines": PERF_WARNING_LINES,
    },
    "preapproval": {
        "pass_orders": PASS_ORDERS,
        "blocked_orders": BLOCKED_ORDERS,
        "pass_by_supplier": pass_by_sup,
        "blocked_by_supplier": block_by_sup,
        "incomplete_orders": INCOMPLETE_ORDERS,
        "delivery_infeasible_orders": INFEASIBLE_ORDERS,
        "trace_missing_lines": TRACE_MISSING_LINES,
        "approval_counts": APPROVAL_COUNTS,
    },
    "attachments": [
        "附件01_常规采购需求池.xlsx",
        "附件02_SKU主数据与采购规则.xlsx",
        "附件03_供应商主数据与资质.xlsx",
        "附件04_供应商报价与历史价格.xlsx",
        "附件05_草稿创建与审批校验规范.xlsx",
    ],
    "deliverable": DELIV_NAME,
    "assertions": {
        "req_lines_eq_72": TOTAL_REQ_LINES == 72,
        "converted_plus_held_eq_total": CONVERTED_REQ_LINES + HELD_REQ_LINES == TOTAL_REQ_LINES,
        "req_qty_closure": CONVERTED_REQ_QTY + HELD_REQ_QTY == TOTAL_REQ_QTY,
        "po_lines_eq_55": PO_LINE_COUNT == 55,
        "po_count_eq_20": PO_COUNT == 20,
        "source_trace_lines_eq_66": sum(x["req_count"] for x in order_lines) == 66,
        "po_demand_qty_eq_converted": TOTAL_DEMAND_QTY == CONVERTED_REQ_QTY,
        "purchase_qty_eq_10524": TOTAL_PURCHASE_QTY == 10524,
        "moq_pack_adjusted_lines_eq_21": ADJUSTED_LINES == 21,
        "amount_layer_closure": q2(sum(o["gross"] for o in orders)) == TOTAL_GROSS,
        "amount_diff_zero": MAX_AMOUNT_DIFF == Decimal("0.00"),
        "pass_eq_12_block_eq_8": PASS_ORDERS == 12 and BLOCKED_ORDERS == 8,
        "incomplete_eq_5": INCOMPLETE_ORDERS == 5,
        "delivery_infeasible_eq_3": INFEASIBLE_ORDERS == 3,
        "price_exception_lines_eq_5": PRICE_EXCEPTION_LINES == 5,
        "performance_warning_lines_eq_10": PERF_WARNING_LINES == 10,
        "no_eligible_sku_eq_ty002": NO_ELIGIBLE_SKUS == ["BB-TY-002"],
    },
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
}
assert all(stats["assertions"].values())

# 禁用品牌词扫描（xlsx 内部 XML 全量）
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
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

# ============================================================
# 十四、spec.json：提示词、理想步骤、golden response 与 rubrics
# ============================================================
conv_rate_txt = f"{ratio6(CONVERTED_REQ_LINES, TOTAL_REQ_LINES) * 100:.6f}%"
max_price_dev_txt = f"{q6(max_price_dev * 100):.6f}%"
sl002_dev_txt = f"{q6(sl002_dev * 100):.6f}%"
attachment_names = stats["attachments"]
attach_list = "；".join(attachment_names)

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）采购中心的资深采购运营专家。公司2026-03-09至2026-03-13已核准一批常规门店补货采购需求，订单创建日为2026-03-16。请仅依据附件01-05独立完成采购订单草稿创建与审批前校验，不要使用外部资料，也不要套用大促备货或新品首发规则。

必须完成的工作：
1. 读取附件01采购需求池，识别72行常规补货需求、4个收货仓、两个到货波次（2026-03-27与2026-04-03），保留需求行号级追溯。
2. 读取附件02 SKU主数据、附件03供应商资质、附件04候选报价与90天基准价、附件05转换和校验规范，建立供应商准入与有效比价口径：有效比价成本=未税单价+物流分摊-返利抵扣。
3. 对每个SKU执行供应商选择：供应商必须合格、品类资质覆盖、报价覆盖订单创建日、合同覆盖末批到货且币种为CNY；合格候选先比最低有效价，最低有效价1%价差带内取综合评分最高者；无合规供应商的需求行暂缓并说明原因。
4. 按供应商+SKU+收货仓+要求到货日期合并需求行，采购数量=向上装箱取整(MAX(合并需求数量,MOQ),装箱数)；再按供应商+收货仓+要求到货日期创建采购订单草稿。
5. 完整填写订单头与订单行字段：供应商、仓库、到货日期、币种、付款条款、发票类型、采购员、成本中心、收货地址、联系人、SKU、来源需求、数量、价格、税率、报价单号等。
6. 执行审批前校验：字段完整性、供应商准入、数量合规、金额勾稽、来源追溯、交期可行性、价格例外、绩效预警与审批层级判定；明确可提交审批与阻断原因。
7. 输出单一结构化Excel底稿，必须包含结论总览、需求转换明细、供应商比价矩阵、订单草稿、订单行明细、字段完整性校验、审批前校验、报告与建议，使用真实Excel公式并保留可回读缓存值。

交付要求：金额用Decimal+ROUND_HALF_UP保留2位，比例保留6位小数；订单行价税合计与订单头勾稽差必须为0.00元；来源需求行数、需求数量、采购数量、订单数、审批结论计数必须闭合。"""

long_attach1 = "5份附件分别承载72行常规采购需求、12个SKU的装箱/MOQ/税率/交期规则、5家供应商准入与品类资质、24行候选报价与90天基准价、转换分组/必填字段/审批校验规则。供应商选择必须跨附件关联需求、SKU约束、资质、报价有效期和历史价；字段完整性与审批前校验也必须引用规范附件，缺少任一附件都无法唯一复算中选供应商、采购数量、订单分组或阻断原因，因此必须作为长附件提供。"

steps = [
    "读取附件01采购需求池与附件02 SKU主数据，锁定72行常规补货需求、12个SKU、4个收货仓和两个到货波次，确认本任务不采用大促或新品备货口径。",
    "读取附件03供应商主数据与附件04报价/基准价，逐候选执行准入状态、品类资质、报价有效期、合同覆盖和币种校验，计算有效比价成本。",
    "按最低有效价和1%价差带综合评分择优规则选择供应商；识别待准入低价、过期报价、资质缺失与无合规供应商的边界判例。",
    "按供应商+SKU+收货仓+要求到货日期合并需求行，用MOQ和装箱数计算采购数量；按供应商+收货仓+到货日期生成采购订单草稿并保留来源需求行号。",
    "补齐订单头与订单行字段，逐行计算未税金额、税额、价税合计，并汇总到订单头。",
    "执行字段完整性、数量合规、金额勾稽、来源追溯、交期可行性、价格例外、绩效预警和审批层级判定，区分可提交审批与阻断订单。",
    "完成计数、数量、金额和追溯闭合校验，形成8表结构化Excel底稿，并用真实公式与OOXML缓存值支撑回读复算。",
]

golden = f"""《{ENTITY}_常规采购订单草稿创建底稿》目标结论

一、转换范围与总体结果
本次任务为常规采购补货下单，不适用大促锁量、新品首发或紧急插单规则。采购需求池共{TOTAL_REQ_LINES}行、{TOTAL_REQ_QTY}件/包/套，覆盖12个SKU、4个收货仓和2026-03-27/2026-04-03两个到货波次。{CONVERTED_REQ_LINES}行需求成功转为订单草稿，{HELD_REQ_LINES}行因BB-TY-002无合规供应商暂缓，需求转换率{conv_rate_txt}。已转需求数量{CONVERTED_REQ_QTY}，暂缓数量{HELD_REQ_QTY}，数量闭合差为0。

二、供应商选择与比价结论
候选报价共{len(QUOTES)}行，其中合格候选{ELIGIBLE_QUOTES}行、排除{EXCLUDED_QUOTES}行。排除项包括3行供应商待准入、1行单纯报价过期、1行单纯品类资质缺失、1行品类资质缺失且报价过期。BB-CR-001、BB-FD-001、BB-AP-001触发最低有效价1%价差带规则，均选择综合评分更高供应商。SUP01承制2个SKU，SUP02承制4个SKU，SUP03承制3个SKU，SUP04承制2个SKU；BB-TY-002无合规供应商。

三、订单草稿与金额
{CONVERTED_REQ_LINES}行需求合并为{PO_LINE_COUNT}行订单行，按供应商+收货仓+要求到货日期生成{PO_COUNT}份采购订单草稿。订单行需求数量{TOTAL_DEMAND_QTY}，采购数量{TOTAL_PURCHASE_QTY}，MOQ/装箱调整{ADJUSTED_LINES}行、溢量{QTY_EXCESS}。未税金额{money(TOTAL_NET)}元、税额{money(TOTAL_TAX)}元、价税合计{money(TOTAL_GROSS)}元，订单行与订单头最大金额勾稽差0.00元。供应结构：{sup_summary}。

四、字段完整性与审批前校验
20份草稿中，15份字段完整，SUP04因发票类型缺失导致{INCOMPLETE_ORDERS}份不完整；{INFEASIBLE_ORDERS}份SUP03首波订单因寝居/服饰承诺交期加1天收货缓冲超过可用天数判交期不可行。最终{PASS_ORDERS}份可提交审批，{BLOCKED_ORDERS}份阻断-需修正；SUP01通过5份、SUP02通过5份、SUP03通过2份、SUP04通过0份。审批层级为采购经理{APPROVAL_COUNTS['采购经理']}份、供应链总监{APPROVAL_COUNTS['供应链总监']}份、分管VP+供应链总监{APPROVAL_COUNTS['分管VP+供应链总监']}份。

五、风险与边界判例
BB-SL-002有效比价成本58.83元相对90天基准价55.90元高{sl002_dev_txt}，形成{PRICE_EXCEPTION_LINES}行价格例外预警；SUP04综合评分82形成{PERF_WARNING_LINES}行绩效预警。所有55行订单行均保留来源需求单号，来源追溯缺失0行；所有订单行数量均满足MOQ和装箱整数倍要求。交付物包含8张工作表、{formula_nodes}个真实公式单元格，OOXML缓存回读零误差，语义复核零误差。"""

long_attach2 = "理想回复附件是完整Excel采购订单草稿创建底稿，内含72行需求转换状态、24行候选报价比价、55行订单行、20份订单草稿、字段完整性与审批前校验证据，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐行追溯、SUMIFS/COUNTIFS核验、MOQ/装箱取整、税额勾稽和阻断原因定位，因此必须提供。"

rubrics = [
    [
        "采购需求范围识别与转换闭合",
        f"正确识别本批为常规补货采购，不含大促备货、新品首发或紧急插单；覆盖{TOTAL_REQ_LINES}行采购需求、12个SKU、4个收货仓、两个到货波次，逐行保留需求行号、仓库、SKU、数量、到货日期、申请人和成本中心。",
        "需求池是转单唯一事实来源；范围、期间、仓或需求类型识别错误会造成供应商选择、订单分组和审批校验全链路失真。",
        "附件01「采购需求明细」；附件02「SKU主数据」；交付物「采购需求转换明细」A-R列。",
        f"需求行数={TOTAL_REQ_LINES}；需求总量={TOTAL_REQ_QTY}；SKU=12；仓=4；到货波次=2；需求行索引误差=0。",
        "可按门店群拆分需求行，但每行只能归属于一个SKU、一个收货仓和一个要求到货日期；常规补货属性不得被改写为专项备货。",
        "漏读需求行、把申请日期当要求到货日期、把仓库编码当成本中心、将常规需求误判为大促/新品需求、只做汇总数不保留行号。",
    ],
    [
        "供应商准入与候选报价有效性核验",
        f"对{len(QUOTES)}行候选报价逐行核验供应商准入状态、品类资质、报价有效期、合同覆盖和币种；正确识别合格候选{ELIGIBLE_QUOTES}行、排除{EXCLUDED_QUOTES}行，其中3行待准入、1行单纯过期、1行单纯资质缺失、1行资质缺失且过期。",
        "准入与有效期是供应商选择的硬门槛；把待准入、过期或资质缺失报价纳入比价会产生不可执行订单。",
        "附件03「供应商主数据」「品类资质矩阵」；附件04「候选报价明细」；交付物「供应商比价矩阵」P-R列。",
        f"候选报价{len(QUOTES)}行；合格{ELIGIBLE_QUOTES}行；排除{EXCLUDED_QUOTES}行；误判数=0。",
        "排除原因可合并表述，但必须能逐项回溯到状态、资质、有效期、合同或币种；同一天多个原因可并列。",
        "只看价格不看准入、把2026-03-10已过期报价当有效、忽略TOY品类资质缺失、把待准入供应商作为自动中选对象。",
    ],
    [
        "有效比价与价差带择优执行",
        "正确计算有效比价成本=未税单价+物流分摊-返利抵扣；先取合格候选最低有效价，最低有效价1%价差带内有多家时选择综合评分最高者。BB-CR-001、BB-FD-001、BB-AP-001三SKU必须由价差带规则选中高分供应商。",
        "采购比价不是单纯最低名义价；物流分摊、返利和履约质量共同决定常规补货的可执行成本与供应稳定性。",
        "附件04「候选报价明细」；附件05「转换与分组规则」；交付物「供应商比价矩阵」J-R列。",
        "BB-CR-001选SUP02而非SUP01；BB-FD-001选SUP02；BB-AP-001选SUP03；价差带择优SKU数=3；有效价保留2位。",
        "若有效价并列，可用评分、准时率、质量合格率依次打破并列；但未进入1%价差带的高分供应商不得优先。",
        "用名义未税价直接排名、漏加物流分摊或漏减返利、把1%价差带理解成固定金额、低价候选排除后仍强行中选。",
    ],
    [
        "需求合并、暂缓与MOQ/装箱数量转换",
        f"按供应商+SKU+收货仓+要求到货日期合并需求行，{CONVERTED_REQ_LINES}行已转需求合并为{PO_LINE_COUNT}行订单行；BB-TY-002因无合规供应商暂缓{HELD_REQ_LINES}行；采购数量=向上装箱取整(MAX(合并需求数量,MOQ),装箱数)。",
        "合并粒度决定订单行数与供应商最小订货约束；暂缓不合规需求是防止虚假下单的关键控制。",
        "附件01「采购需求明细」；附件02「SKU主数据」；交付物「采购需求转换明细」「订单草稿行明细」J-O列。",
        f"已转需求{CONVERTED_REQ_LINES}行；暂缓{HELD_REQ_LINES}行；订单行{PO_LINE_COUNT}行；需求数量{TOTAL_DEMAND_QTY}；采购数量{TOTAL_PURCHASE_QTY}；调整{ADJUSTED_LINES}行；溢量{QTY_EXCESS}。",
        "同一供应商+SKU+仓+到货日可合并；不同仓或不同到货日不得合并；采购数量可大于需求数量但必须由MOQ/装箱规则解释。",
        "一行需求生成一行订单导致重复采购、跨仓或跨波次合并、漏掉WH-SH首波重复需求合并、不足MOQ不取整、无合规供应商仍下单。",
    ],
    [
        "采购订单草稿分组与字段完整性",
        f"按供应商+收货仓+要求到货日期创建{PO_COUNT}份采购订单草稿，正确填写供应商、仓库、到货日期、币种、付款条款、发票类型、采购员、成本中心、收货地址、联系人及订单行信息；识别SUP04发票类型缺失导致{INCOMPLETE_ORDERS}份订单不完整。",
        "草稿字段完整性决定订单能否进入审批；分组错误会破坏供应商结算、仓内收货和到货波次管理。",
        "附件03「供应商主数据」；附件05「必填字段清单」；交付物「采购订单草稿」「字段完整性校验」。",
        f"订单数={PO_COUNT}；分组键=供应商+仓+到货日；12项必填检查×20份；完整15份、不完整{INCOMPLETE_ORDERS}份；SUP04缺失项集中在发票类型。",
        "多SKU可并入同一订单；同一订单行数不同不影响分组正确性；发票类型缺失必须判不完整，不得用默认票种补齐。",
        "按SKU拆成过多订单、跨供应商合并、漏填成本中心或收货地址、把空白发票类型视为完整、只检查订单头不检查行数与金额有效性。",
    ],
    [
        "价格、税额与金额勾稽闭合",
        f"按未税单价×采购数量逐行计算未税金额，再按13%税率计算税额和价税合计；订单行汇总必须等于订单头。全批未税金额{money(TOTAL_NET)}元、税额{money(TOTAL_TAX)}元、价税合计{money(TOTAL_GROSS)}元，最大勾稽差0.00元。",
        "采购金额是审批层级和后续发票校验的基础；税额与价税合计不闭合会导致审批金额失真。",
        "附件02「SKU主数据」税率列；附件04「候选报价明细」；交付物「订单草稿行明细」Q-U列、「采购订单草稿」R-T列。",
        f"未税金额={money(TOTAL_NET)}元；税额={money(TOTAL_TAX)}元；价税合计={money(TOTAL_GROSS)}元；最大差异=0.00元；金额保留2位。",
        "税额可按订单行逐行ROUND_HALF_UP后汇总；不能把物流分摊或返利计入订单行金额，因为它们仅用于比价。",
        "把有效比价成本当订单单价、税额用总价倒挤、四舍五入规则不一致、只校验总金额不逐行展开、出现0.01元差仍判闭合。",
    ],
    [
        "审批前校验、阻断判定与审批层级",
        f"完整执行字段完整性、数量合规、金额勾稽、来源追溯、交期可行性、价格例外、绩效预警和审批层级校验；{PASS_ORDERS}份可提交审批，{BLOCKED_ORDERS}份阻断，其中{INCOMPLETE_ORDERS}份字段不完整、{INFEASIBLE_ORDERS}份交期不可行；审批层级为采购经理{APPROVAL_COUNTS['采购经理']}份、供应链总监{APPROVAL_COUNTS['供应链总监']}份、分管VP+供应链总监{APPROVAL_COUNTS['分管VP+供应链总监']}份。",
        "审批前校验是草稿与正式提交之间的控制闸；硬性阻断和软性预警必须区分，否则会错误放行或过度阻断。",
        "附件05「审批前校验规则」「审批层级矩阵」；交付物「审批前校验」A-Q列。",
        "通过/阻断=12/8；SUP01通过5、SUP02通过5、SUP03通过2、SUP04通过0；审批层级计数10/8/2；硬性阻断项数与原因一一对应。",
        "价格例外≤8%可作为预警提交，字段不完整和交期不可行必须阻断；审批层级按价税合计区间判定，边界值按附件05闭区间。",
        "把所有预警都阻断、把字段缺失当 warning 放行、只判金额不看交期、审批层级用未税金额而非价税合计、通过数与阻断数不闭合。",
    ],
    [
        "交期、价格例外与供应商绩效风险识别",
        f"正确识别SUP03首波{INFEASIBLE_ORDERS}份订单交期不可行；BB-SL-002有效比价成本58.83元相对基准55.90元高{sl002_dev_txt}，形成{PRICE_EXCEPTION_LINES}行价格例外；SUP04综合评分82低于85，形成{PERF_WARNING_LINES}行绩效预警。",
        "常规补货的价值不仅在低价，还在于按期入仓与供应稳定；交期、涨价和低绩效必须在提交审批前显性披露。",
        "附件03「供应商主数据」评分列；附件04「历史成交基准价」；附件05「审批前校验规则」；交付物「订单草稿行明细」W-AA列、「审批前校验」J-M列。",
        f"交期不可行订单={INFEASIBLE_ORDERS}份；价格例外行={PRICE_EXCEPTION_LINES}；最高偏差率={max_price_dev_txt}；绩效预警行={PERF_WARNING_LINES}；追溯缺失=0。",
        "交期判断可用自然日，但必须包含1天收货缓冲；价格例外用有效比价成本而非订单名义单价；绩效预警不单独阻断。",
        "忽略收货缓冲、用订单创建日到报价截止日替代到货 feasibility、用名义价算涨幅、把SUP04低评分直接淘汰或未披露。",
    ],
    [
        "交付物结构、真实公式与可复算性",
        f"交付物为单一xlsx，包含草稿创建结论总览、采购需求转换明细、供应商比价矩阵、采购订单草稿、订单草稿行明细、字段完整性校验、审批前校验、草稿创建报告与建议8张工作表；关键汇总、数量取整、金额、判定和闭合差异使用真实Excel公式并保留可回读缓存值，公式单元格{formula_nodes}个且缓存/语义复核零误差。",
        "结构化底稿是采购草稿可审计的唯一载体；公式化使需求追溯、合并、金额和审批结论能由附件独立复算。",
        f"交付物「{DELIV_NAME}」全部8表；tmp/stats.json「formula_verification」。",
        f"8表齐全；公式单元格{formula_nodes}个；缓存回读误差0；语义复核误差0；金额2位、比例6位。",
        "判定文字可用公式或常量但须与规则一致；汇总指标必须引用明细区或可审计来源；缓存值必须等于公式真实结果。",
        "只放静态结果无公式、公式引用错行错列、缓存缺失或与结果不符、缺少审批前校验表、比例小数位不足6位。",
    ],
    [
        "常规采购治理建议与场景区隔（加分项）",
        "在结论基础上给出可执行处置：BB-TY-002重新寻源或刷新报价、SUP04补齐发票类型并披露低绩效、SUP03首波订单调整到货日或确认压缩交期、BB-SL-002价格例外复核协议价、MOQ/装箱溢量纳入安全库存复核；明确本题是常规采购下单，与大促/新品备货批量锁量、紧急交期标记和分批到货专项场景区隔。",
        "高质量草稿创建不仅要算对，还要把阻断项转化为可执行修正路径；场景区隔防止误用专项备货规则抬高库存。",
        "交付物「草稿创建报告与建议」；附件05「转换与分组规则」常规口径说明。",
        f"建议覆盖暂缓{HELD_REQ_LINES}行、{INCOMPLETE_ORDERS}份字段阻断、{INFEASIBLE_ORDERS}份交期阻断、{PRICE_EXCEPTION_LINES}行价格例外和{ADJUSTED_LINES}行溢量；不虚构附件外事实。",
        "整改时限和责任人可合理建议，但不得改变已经执行的准入、比价、分组和审批规则；可补充内控建议。",
        "建议与校验结果脱节、把常规补货写成大促/新品备货、要求无合规供应商先下单、用加急或分批到货规则覆盖本题场景。",
    ],
]
assert len(rubrics) == 10
assert all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": "采购订单管理工作流",
    "s3": "创建采购订单草稿",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售采购运营、供应商管理、采购订单自动化与供应链内控经验，主导过常规补货需求转订单、供应商准入与有效比价、MOQ/装箱约束建模、订单字段完整性校验、审批前风险控制与Excel可审计底稿建设；熟悉采购需求追溯、税额勾稽、交期可行性和采购审批分层，能够把常规采购下单与大促/新品备货专项规则严格区隔。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": DELIV_NAME,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "采购运营与供应商管理专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十五、TASK.md 与 docs/tasks/<tid>.md
# ============================================================
created_txt = CREATED_DATE.isoformat()
task_md = f"""---
title: 创建采购订单草稿 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {created_txt}
updated: {created_txt}
owner: self
source: ai
---

# 创建采购订单草稿 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 创建采购订单草稿 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）采购中心：对2026-03-09至2026-03-13已核准的常规门店补货需求创建采购订单草稿。任务链路为采购需求转订单草稿→供应商准入与有效比价→MOQ/装箱数量转换→订单分组与字段完整性→审批前校验→8表结构化Excel底稿。本题与T6大促/新品备货下单专项场景区隔，不使用大促锁量、新品首发、紧急插单或分批到货规则。

meta 说明：本题为 wave_77 T3 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 输入规模：{TOTAL_REQ_LINES}行采购需求、{TOTAL_REQ_QTY}件/包/套、12个SKU、4个收货仓、5家供应商、{len(QUOTES)}行候选报价。
- 转换闭合：{CONVERTED_REQ_LINES}行已转草稿、{HELD_REQ_LINES}行暂缓（BB-TY-002无合规供应商），转换率{conv_rate_txt}。
- 订单结构：{PO_COUNT}份采购订单草稿、{PO_LINE_COUNT}行订单行；需求数量{TOTAL_DEMAND_QTY}、采购数量{TOTAL_PURCHASE_QTY}、MOQ/装箱调整{ADJUSTED_LINES}行、溢量{QTY_EXCESS}。
- 金额勾稽：未税金额{money(TOTAL_NET)}元、税额{money(TOTAL_TAX)}元、价税合计{money(TOTAL_GROSS)}元，订单行与订单头最大差异0.00元。
- 供应商：SUP01承制2个SKU/{SUP_LINE_COUNT['SUP01']}行，SUP02承制4个SKU/{SUP_LINE_COUNT['SUP02']}行，SUP03承制3个SKU/{SUP_LINE_COUNT['SUP03']}行，SUP04承制2个SKU/{SUP_LINE_COUNT['SUP04']}行；3个SKU触发1%价差带高分择优。
- 审批前校验：{PASS_ORDERS}份可提交审批、{BLOCKED_ORDERS}份阻断；{INCOMPLETE_ORDERS}份因SUP04发票类型缺失不完整，{INFEASIBLE_ORDERS}份SUP03首波交期不可行。
- 风险：BB-SL-002价格例外{PRICE_EXCEPTION_LINES}行（最高偏差{max_price_dev_txt}），SUP04绩效预警{PERF_WARNING_LINES}行；审批层级10/8/2（采购经理/供应链总监/VP双级）。
- 交付物公式：{formula_nodes}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{attach_list.replace('；', '、')}
- `deliverables/`（1）：{DELIV_NAME}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)

pass_sup_txt = "、".join(f"{s} {pass_by_sup[s]}份" for s in SELECTED_SUPPLIERS)
doc_md = f"""---
title: 创建采购订单草稿 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {created_txt}
updated: {created_txt}
owner: self
source: ai
---

# 创建采购订单草稿

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 创建采购订单草稿 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}常规采购下单：采购需求转订单草稿、供应商选择比价、草稿字段完整性、审批前校验 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是 wave_77 T3，聚焦**常规采购下单**。
- 与 T6「大促/新品备货下单」区隔：本题不使用大促锁量、新品首发批量备货、紧急交期标记或分批到货专项安排。
- 核心证据是72行常规采购需求、12个SKU采购规则、5家供应商资质、24行候选报价与审批校验规范。
- 转单口径：准入和报价有效性先行，有效比价成本=未税单价+物流分摊-返利抵扣；最低有效价1%价差带内综合评分最高者优先。
- 数量口径：按供应商+SKU+仓+到货日合并；采购数量=向上装箱取整(MAX(合并需求数量,MOQ),装箱数)。
- 审批前控制：字段完整性、数量合规、金额勾稽、来源追溯、交期、价格例外和绩效预警分层处理。

## 关键数字（tmp/stats.json 实算）

- 输入：{TOTAL_REQ_LINES}行需求、{TOTAL_REQ_QTY}件/包/套、12个SKU、4个仓、{len(QUOTES)}行报价（合格{ELIGIBLE_QUOTES}行/排除{EXCLUDED_QUOTES}行）。
- 转换：{CONVERTED_REQ_LINES}行已转、{HELD_REQ_LINES}行暂缓，转换率{conv_rate_txt}；{PO_LINE_COUNT}行订单行、{PO_COUNT}份订单草稿。
- 数量：需求数量{TOTAL_DEMAND_QTY}、采购数量{TOTAL_PURCHASE_QTY}、溢量{QTY_EXCESS}、调整{ADJUSTED_LINES}行。
- 金额：未税{money(TOTAL_NET)}元、税额{money(TOTAL_TAX)}元、价税合计{money(TOTAL_GROSS)}元，最大勾稽差0.00元。
- 比价：BB-CR-001、BB-FD-001、BB-AP-001触发价差带择优；BB-TY-002无合规供应商暂缓。
- 校验：{PASS_ORDERS}份可提交、{BLOCKED_ORDERS}份阻断；通过分布{pass_sup_txt}；字段不完整{INCOMPLETE_ORDERS}份、交期不可行{INFEASIBLE_ORDERS}份。
- 风险：价格例外{PRICE_EXCEPTION_LINES}行、绩效预警{PERF_WARNING_LINES}行；审批层级采购经理{APPROVAL_COUNTS['采购经理']}份/供应链总监{APPROVAL_COUNTS['供应链总监']}份/VP双级{APPROVAL_COUNTS['分管VP+供应链总监']}份。
- 公式质量：{formula_nodes}个公式单元格，OOXML缓存回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {'、'.join(attachment_names)} |
| `deliverables/`（GT） | {DELIV_NAME}（8表：草稿创建结论总览/采购需求转换明细/供应商比价矩阵/采购订单草稿/订单草稿行明细/字段完整性校验/审批前校验/草稿创建报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
"""
os.makedirs(os.path.join(ROOT, "docs", "tasks"), exist_ok=True)
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(doc_md)
print("TASK.md and docs task written")

# 文本资产禁词补充扫描
text_targets = [
    os.path.join(PKG, "TASK.md"),
    os.path.join(ROOT, "docs", "tasks", f"{TID}.md"),
    os.path.join(TMP, "spec.json"),
    os.path.join(TMP, "stats.json"),
]
text_hits = []
for p in text_targets:
    data = open(p, encoding="utf-8").read()
    for b in BANNED:
        if b in data:
            text_hits.append((p, b))
assert not text_hits, text_hits
print("ALL DONE")
