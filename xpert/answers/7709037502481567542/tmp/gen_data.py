#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502481567542 智能补货工作流 > 提交补货订单审批（P2，meta_hit=false）
场景：棉朵BloomBaby 补货订单审批提交——对已确认的28行补货订单核验供应商/数量/单价/
      金额/交期/收货仓/依据附件/预算科目8项完整性与金额勾稽，按金额与紧急程度路由
      一级/二级/三级审批层级，标记常规/紧急/大促保障类型，输出提交清单、缺失材料清单
      与审批状态跟踪表，形成结构化Excel审批提交底稿。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实公式与OOXML缓存xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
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

TID = "7709037502481567542"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 11, 20)          # 审批提交基准日（周五）
BATCH_NO = "APR-2026W48"
N_ORDERS = 28
AMT_L1_MAX = Decimal("50000")           # 常规订单金额≤50,000 → 一级（恰压线判低档）
AMT_L2_MAX = Decimal("200000")          # 金额≤200,000 → 二级；>200,000 → 三级（恰压线判二级）
REQ_FIELDS = ["供应商", "数量", "单价", "金额", "交期", "收货仓", "依据附件", "预算科目"]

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
# 二、SKU / 供应商 / 仓库 / 预算科目 / 依据附件主数据
# ============================================================
# SKU: code -> (名称, 品类, 供应商编码)
SKUS = {
    "SKU-NF01": ("菁赐初乳婴儿配方奶粉3段 900g", "奶粉", "SUP-01"),
    "SKU-NF02": ("菁赐初乳较大婴儿配方奶粉2段 800g", "奶粉", "SUP-01"),
    "SKU-NF03": ("爱斯时光有机婴儿配方奶粉1段 900g", "奶粉", "SUP-01"),
    "SKU-DP01": ("云睡安儿纸尿裤 XL码 76片装", "纸尿裤", "SUP-02"),
    "SKU-DP02": ("夜护倍柔纸尿裤 L码 62片装", "纸尿裤", "SUP-02"),
    "SKU-WC01": ("纯水婴儿湿巾 80抽×6包", "湿巾", "SUP-02"),
    "SKU-WC02": ("含珍珠婴儿湿巾 60抽×4包", "湿巾", "SUP-02"),
    "SKU-CR01": ("婴儿滋润护肤乳 200ml", "婴童洗护", "SUP-03"),
    "SKU-CR02": ("婴儿洗发沐浴二合一 500ml", "婴童洗护", "SUP-03"),
    "SKU-FE01": ("PPSU奶瓶 240ml 防胀气款", "喂养器具", "SUP-04"),
    "SKU-FE02": ("硅胶辅食勺与辅食剪套装", "喂养器具", "SUP-04"),
    "SKU-FE03": ("硅胶围兜口水巾二件套", "喂养器具", "SUP-04"),
    "SKU-SL01": ("婴儿分腿睡袋 12-24月", "寝居用品", "SUP-05"),
    "SKU-SL02": ("婴儿纱布浴巾三件套", "寝居用品", "SUP-05"),
    "SKU-AP01": ("纯棉婴儿连体衣三件套", "棉品服饰", "SUP-07"),
    "SKU-TY01": ("蒙氏早教形状认知积木", "益智玩具", "SUP-06"),
}
SKU_CODES = list(SKUS.keys())
FOOD_CATS = {"奶粉"}   # 食品类品类 → BG-FD

# 供应商: code -> (名称, 供应类别, 结算方式, 合作状态)
SUPPLIERS = {
    "SUP-01": ("恒天然乳品（上海）有限公司", "婴幼儿配方奶粉", "月结45天", "合作正常"),
    "SUP-02": ("康贝佳纸品制品有限公司", "纸尿裤/湿巾", "月结30天", "合作正常"),
    "SUP-03": ("泡泡宝洗护科技（苏州）有限公司", "婴童洗护", "月结30天", "合作正常"),
    "SUP-04": ("安喂器具电子商务有限公司", "喂养器具", "预付30%+月结", "合作正常"),
    "SUP-05": ("眠眠宝寝居用品（绍兴）有限公司", "寝居用品", "月结60天", "合作正常"),
    "SUP-06": ("悠优玩具制造（汕头）有限公司", "益智玩具", "月结45天", "合作正常"),
    "SUP-07": ("织语服饰（温州）有限公司", "棉品服饰", "月结30天", "合作正常"),
}
SUP_CODES = list(SUPPLIERS.keys())

# 仓库: code -> (名称, 区域, 仓型)
WAREHOUSES = {
    "WH-HD": ("华东仓（嘉兴）", "华东", "中心仓"),
    "WH-HN": ("华南仓（广州）", "华南", "中心仓"),
    "WH-XN": ("西南仓（成都）", "西南", "中心仓"),
}
WH_CODES = list(WAREHOUSES.keys())

# 预算科目: code -> (名称, 科目类别, 本期预算额度元)
BUDGETS = {
    "BG-FD": ("食品类常规补货", "常规", Decimal("5000000")),
    "BG-NF": ("非食品类常规补货", "常规", Decimal("3000000")),
    "BG-EM": ("紧急补货专项", "紧急", Decimal("600000")),
    "BG-PM": ("大促保障专项", "大促", Decimal("2000000")),
}
BG_CODES = list(BUDGETS.keys())

# 依据附件台账: (编号, 类型, 来源说明, 登记日期)
EVIDENCE = [
    ("RO-2026W47-001", "周度补货建议单", "补货管理组W47周度补货建议-华东仓", date(2026, 11, 16)),
    ("RO-2026W47-002", "周度补货建议单", "补货管理组W47周度补货建议-华南仓", date(2026, 11, 16)),
    ("RO-2026W47-003", "周度补货建议单", "补货管理组W47周度补货建议-华东仓", date(2026, 11, 16)),
    ("RO-2026W47-004", "周度补货建议单", "补货管理组W47周度补货建议-西南仓", date(2026, 11, 16)),
    ("RO-2026W47-005", "周度补货建议单", "补货管理组W47周度补货建议-华东仓", date(2026, 11, 16)),
    ("RO-2026W47-006", "周度补货建议单", "补货管理组W47周度补货建议-华南仓", date(2026, 11, 16)),
    ("RO-2026W47-007", "周度补货建议单", "补货管理组W47周度补货建议-西南仓", date(2026, 11, 16)),
    ("RO-2026W47-008", "周度补货建议单", "补货管理组W47周度补货建议-恰压线复核单", date(2026, 11, 17)),
    ("RO-2026W47-009", "周度补货建议单", "补货管理组W47周度补货建议-华南仓", date(2026, 11, 16)),
    ("RO-2026W47-010", "周度补货建议单", "补货管理组W47周度补货建议-华东仓", date(2026, 11, 16)),
    ("RO-2026W47-011", "周度补货建议单", "补货管理组W47周度补货建议-西南仓", date(2026, 11, 16)),
    ("RO-2026W47-012", "周度补货建议单", "补货管理组W47周度补货建议-华东仓", date(2026, 11, 16)),
    ("FC-202611-001", "月度需求预测批次", "11月需求预测批次FC-11-01奶粉类", date(2026, 11, 10)),
    ("FC-202611-002", "月度需求预测批次", "11月需求预测批次FC-11-02奶粉类大额", date(2026, 11, 10)),
    ("FC-202611-003", "月度需求预测批次", "11月需求预测批次FC-11-03洗护类", date(2026, 11, 10)),
    ("FC-202611-004", "月度需求预测批次", "11月需求预测批次FC-11-04纸尿裤类", date(2026, 11, 10)),
    ("FC-202611-005", "月度需求预测批次", "11月需求预测批次FC-11-05湿巾类", date(2026, 11, 10)),
    ("FC-202611-006", "月度需求预测批次", "11月需求预测批次FC-11-06寝居类", date(2026, 11, 10)),
    ("FC-202611-007", "月度需求预测批次", "11月需求预测批次FC-11-07喂养器具类", date(2026, 11, 10)),
    ("FC-202611-008", "月度需求预测批次", "11月需求预测批次FC-11-08服饰类", date(2026, 11, 10)),
    ("UG-202611-001", "紧急缺货申报单", "华南仓WC02紧急缺货申报UG-1101", date(2026, 11, 19)),
    ("UG-202611-002", "紧急缺货申报单", "华东仓DP02紧急缺货申报UG-1102", date(2026, 11, 19)),
    ("UG-202611-003", "紧急缺货申报单", "华南仓DP02大额紧急申报UG-1103", date(2026, 11, 19)),
    ("PG-D12-001", "双12大促备货计划", "双12大促NF02备货计划PG-D12-01", date(2026, 11, 15)),
    ("PG-D12-002", "双12大促备货计划", "双12大促DP01备货计划PG-D12-02", date(2026, 11, 15)),
    ("PG-D12-003", "双12大促备货计划", "双12大促FE01备货计划PG-D12-03", date(2026, 11, 15)),
]
EV_IDS = [e[0] for e in EVIDENCE]
assert len(EVIDENCE) == 26
EV_TYPE = {e[0]: e[1] for e in EVIDENCE}

# ============================================================
# 三、28行补货订单台账（输入事实；缺字段以 None 表示空白）
# ============================================================
# 字段: oid, sku, sup, qty, price, reg(登记金额), dt(要求交期), wh, ev, bg,
#       urg(紧急程度), promo(大促保障标记), remark, miss(缺失字段集合)
MISS_TEXT = {
    "sup": "供应商编码及名称",
    "qty": "采购数量",
    "price": "单价",
    "reg": "登记金额",
    "date": "要求交期",
    "wh": "收货仓编码及名称",
    "ev": "依据附件编号",
    "bg": "预算科目编码",
}
MISS_ORDER = ["sup", "qty", "price", "reg", "date", "wh", "ev", "bg"]

ORDERS = [
    # ---- 完整行 20 ----
    dict(oid="ORD-2026W48-001", sku="SKU-DP01", sup="SUP-02", qty=600, price=D("76.00"),
         reg=D("45600.00"), dt=date(2026, 11, 27), wh="WH-HD", ev="RO-2026W47-001",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-002", sku="SKU-WC01", sup="SUP-02", qty=800, price=D("39.90"),
         reg=D("31920.00"), dt=date(2026, 11, 28), wh="WH-HN", ev="RO-2026W47-002",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-003", sku="SKU-CR02", sup="SUP-03", qty=500, price=D("49.00"),
         reg=D("24500.00"), dt=date(2026, 11, 30), wh="WH-HD", ev="RO-2026W47-003",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-004", sku="SKU-FE02", sup="SUP-04", qty=400, price=D("79.00"),
         reg=D("31600.00"), dt=date(2026, 12, 1), wh="WH-XN", ev="RO-2026W47-004",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-005", sku="SKU-SL02", sup="SUP-05", qty=300, price=D("69.00"),
         reg=D("20700.00"), dt=date(2026, 12, 2), wh="WH-HD", ev="RO-2026W47-005",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-006", sku="SKU-AP01", sup="SUP-07", qty=350, price=D("99.00"),
         reg=D("34650.00"), dt=date(2026, 12, 3), wh="WH-HN", ev="RO-2026W47-006",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-007", sku="SKU-TY01", sup="SUP-06", qty=200, price=D("189.00"),
         reg=D("37800.00"), dt=date(2026, 12, 4), wh="WH-XN", ev="RO-2026W47-007",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    # ORD-008 金额恰=50,000.00 → 一级审批恰压线判例
    dict(oid="ORD-2026W48-008", sku="SKU-FE03", sup="SUP-04", qty=1000, price=D("50.00"),
         reg=D("50000.00"), dt=date(2026, 12, 5), wh="WH-HD", ev="RO-2026W47-008",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-009", sku="SKU-DP02", sup="SUP-02", qty=900, price=D("95.00"),
         reg=D("85500.00"), dt=date(2026, 11, 28), wh="WH-HN", ev="RO-2026W47-009",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-010", sku="SKU-WC02", sup="SUP-02", qty=1200, price=D("45.00"),
         reg=D("54000.00"), dt=date(2026, 11, 30), wh="WH-HD", ev="RO-2026W47-010",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    # ORD-011 缺依据附件编号
    dict(oid="ORD-2026W48-011", sku="SKU-CR01", sup="SUP-03", qty=600, price=D("59.00"),
         reg=D("35400.00"), dt=date(2026, 12, 1), wh="WH-HD", ev=None,
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"ev"})),
    dict(oid="ORD-2026W48-012", sku="SKU-FE01", sup="SUP-04", qty=800, price=D("129.00"),
         reg=D("103200.00"), dt=date(2026, 12, 2), wh="WH-XN", ev="RO-2026W47-011",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    dict(oid="ORD-2026W48-013", sku="SKU-SL01", sup="SUP-05", qty=600, price=D("159.00"),
         reg=D("95400.00"), dt=date(2026, 12, 3), wh="WH-HD", ev="RO-2026W47-012",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset()),
    # ORD-014 紧急订单：金额36,000≤50,000，按金额属一级，紧急升级二级
    dict(oid="ORD-2026W48-014", sku="SKU-WC02", sup="SUP-02", qty=800, price=D("45.00"),
         reg=D("36000.00"), dt=date(2026, 11, 24), wh="WH-HN", ev="UG-202611-001",
         bg="BG-EM", urg="紧急", promo="否", remark="紧急缺货申报补货", miss=frozenset()),
    # ORD-015 缺预算科目编码
    dict(oid="ORD-2026W48-015", sku="SKU-DP02", sup="SUP-02", qty=500, price=D("95.00"),
         reg=D("47500.00"), dt=date(2026, 11, 30), wh="WH-HN", ev="FC-202611-003",
         bg=None, urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"bg"})),
    # ORD-016 紧急订单：金额38,000≤50,000，紧急升级二级
    dict(oid="ORD-2026W48-016", sku="SKU-DP02", sup="SUP-02", qty=400, price=D("95.00"),
         reg=D("38000.00"), dt=date(2026, 11, 25), wh="WH-HD", ev="UG-202611-002",
         bg="BG-EM", urg="紧急", promo="否", remark="紧急缺货申报补货", miss=frozenset()),
    # ORD-017 常规大额>200,000 → 三级
    dict(oid="ORD-2026W48-017", sku="SKU-NF01", sup="SUP-01", qty=800, price=D("268.00"),
         reg=D("214400.00"), dt=date(2026, 12, 5), wh="WH-HD", ev="FC-202611-002",
         bg="BG-FD", urg="常规", promo="否", remark="常规月度补货", miss=frozenset()),
    # ORD-018 缺要求交期
    dict(oid="ORD-2026W48-018", sku="SKU-WC01", sup="SUP-02", qty=1000, price=D("39.90"),
         reg=D("39900.00"), dt=None, wh="WH-HN", ev="FC-202611-004",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"date"})),
    # ORD-019 大促保障 → 三级
    dict(oid="ORD-2026W48-019", sku="SKU-NF02", sup="SUP-01", qty=600, price=D("238.00"),
         reg=D("142800.00"), dt=date(2026, 12, 6), wh="WH-HD", ev="PG-D12-001",
         bg="BG-PM", urg="常规", promo="是", remark="双12大促保障备货", miss=frozenset()),
    # ORD-020 缺收货仓编码及名称
    dict(oid="ORD-2026W48-020", sku="SKU-SL01", sup="SUP-05", qty=400, price=D("159.00"),
         reg=D("63600.00"), dt=date(2026, 12, 2), wh=None, ev="FC-202611-005",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"wh"})),
    # ORD-021 大促保障+紧急双标记：类型按大促保障优先 → 三级
    dict(oid="ORD-2026W48-021", sku="SKU-DP01", sup="SUP-02", qty=1500, price=D("76.00"),
         reg=D("114000.00"), dt=date(2026, 12, 7), wh="WH-HN", ev="PG-D12-002",
         bg="BG-PM", urg="紧急", promo="是", remark="双12大促保障备货", miss=frozenset()),
    # ORD-022 缺供应商编码及名称
    dict(oid="ORD-2026W48-022", sku="SKU-FE02", sup=None, qty=300, price=D("79.00"),
         reg=D("23700.00"), dt=date(2026, 11, 29), wh="WH-XN", ev="FC-202611-006",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"sup"})),
    # ORD-023 大促保障 → 三级
    dict(oid="ORD-2026W48-023", sku="SKU-FE01", sup="SUP-04", qty=1000, price=D("129.00"),
         reg=D("129000.00"), dt=date(2026, 12, 8), wh="WH-XN", ev="PG-D12-003",
         bg="BG-PM", urg="常规", promo="是", remark="双12大促保障备货", miss=frozenset()),
    # ORD-024 缺采购数量与登记金额（金额无法核验）
    dict(oid="ORD-2026W48-024", sku="SKU-AP01", sup="SUP-07", qty=None, price=D("99.00"),
         reg=None, dt=date(2026, 12, 3), wh="WH-HN", ev="FC-202611-007",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"qty", "reg"})),
    # ORD-025 紧急大额>200,000 → 三级
    dict(oid="ORD-2026W48-025", sku="SKU-DP02", sup="SUP-02", qty=2500, price=D("95.00"),
         reg=D("237500.00"), dt=date(2026, 11, 27), wh="WH-HN", ev="UG-202611-003",
         bg="BG-EM", urg="紧急", promo="否", remark="紧急缺货申报补货", miss=frozenset()),
    # ORD-026 缺单价与登记金额（金额无法核验）
    dict(oid="ORD-2026W48-026", sku="SKU-TY01", sup="SUP-06", qty=150, price=None,
         reg=None, dt=date(2026, 12, 4), wh="WH-XN", ev="FC-202611-008",
         bg="BG-NF", urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"price", "reg"})),
    # ORD-027 金额恰=200,000.00 → 二级审批恰压线判例
    dict(oid="ORD-2026W48-027", sku="SKU-NF03", sup="SUP-01", qty=500, price=D("400.00"),
         reg=D("200000.00"), dt=date(2026, 12, 4), wh="WH-HD", ev="FC-202611-001",
         bg="BG-FD", urg="常规", promo="否", remark="常规月度补货", miss=frozenset()),
    # ORD-028 缺依据附件编号与预算科目编码
    dict(oid="ORD-2026W48-028", sku="SKU-NF02", sup="SUP-01", qty=700, price=D("238.00"),
         reg=D("166600.00"), dt=date(2026, 12, 6), wh="WH-HD", ev=None,
         bg=None, urg="常规", promo="否", remark="常规周度补货", miss=frozenset({"ev", "bg"})),
]
assert len(ORDERS) == N_ORDERS

# ============================================================
# 四、订单派生计算（Python侧实算，与交付物公式口径一致）
# ============================================================
def order_amount(o):
    """应付金额=ROUND(数量×单价,2)；数量或单价缺失时为0（无法核验）。"""
    if o["qty"] is None or o["price"] is None:
        return Decimal("0")
    return q2(D(o["qty"]) * o["price"])


def order_recon(o):
    """金额勾稽差=登记金额-应付金额；数量/单价缺失时按0处理。"""
    if o["qty"] is None or o["price"] is None:
        return Decimal("0")
    return q2(D(o["reg"]) - order_amount(o))


def order_complete(o):
    return len(o["miss"]) == 0


def order_type(o):
    """类型标记：大促保障标记=是→大促保障；否则紧急程度=紧急→紧急；否则常规。"""
    if o["promo"] == "是":
        return "大促保障"
    if o["urg"] == "紧急":
        return "紧急"
    return "常规"


def order_level(o):
    """审批层级：仅完整行路由；三级=大促保障或金额>200,000；二级=紧急或50,000<金额≤200,000；
    一级=常规且金额≤50,000。恰压线按闭区间低档。"""
    if not order_complete(o):
        return "待补材料"
    amt = order_amount(o)
    typ = order_type(o)
    if typ == "大促保障" or amt > AMT_L2_MAX:
        return "三级"
    if typ == "紧急" or amt > AMT_L1_MAX:
        return "二级"
    return "一级"


def order_days(o):
    return (o["dt"] - BASE_DATE).days if o["dt"] else None


MISS_DETAIL = {
    "ORD-2026W48-011": "依据附件编号",
    "ORD-2026W48-015": "预算科目编码",
    "ORD-2026W48-018": "要求交期",
    "ORD-2026W48-020": "收货仓编码及名称",
    "ORD-2026W48-022": "供应商编码及名称",
    "ORD-2026W48-024": "采购数量、登记金额（应付金额无法核验）",
    "ORD-2026W48-026": "单价、登记金额（应付金额无法核验）",
    "ORD-2026W48-028": "依据附件编号、预算科目编码",
}
MISS_ADVICE = {
    "ORD-2026W48-011": "向补货管理组补登记有效依据附件编号后重新提交",
    "ORD-2026W48-015": "由计划专员补录预算科目编码并确认额度后重新提交",
    "ORD-2026W48-018": "与供应商确认可到货日期后补录要求交期",
    "ORD-2026W48-020": "确认收货仓编码及名称（限华东/华南/西南三仓）后补录",
    "ORD-2026W48-022": "补录供应商编码及名称，须与SKU供货关系一致",
    "ORD-2026W48-024": "补录采购数量与登记金额，金额须与数量×单价勾稽相符",
    "ORD-2026W48-026": "补录单价与登记金额，金额须与数量×单价勾稽相符",
    "ORD-2026W48-028": "补登记依据附件编号与预算科目编码后重新提交",
}
MISS_OWNER = {
    "ORD-2026W48-011": "补货管理组专员", "ORD-2026W48-015": "补货管理组专员",
    "ORD-2026W48-018": "供应链计划专员", "ORD-2026W48-020": "仓储运营专员",
    "ORD-2026W48-022": "采购专员", "ORD-2026W48-024": "补货管理组专员",
    "ORD-2026W48-026": "补货管理组专员", "ORD-2026W48-028": "补货管理组专员",
}
TRACK_NOTE = {
    "ORD-2026W48-008": "金额恰为一级审批上限50,000.00元，按闭区间判一级",
    "ORD-2026W48-027": "金额恰为二级审批上限200,000.00元，按闭区间判二级",
    "ORD-2026W48-014": "紧急订单金额36,000.00元未超50,000，按紧急规则升级二级",
    "ORD-2026W48-016": "紧急订单金额38,000.00元未超50,000，按紧急规则升级二级",
    "ORD-2026W48-021": "紧急程度与大促保障双标记，类型按大促保障优先判定",
    "ORD-2026W48-025": "紧急订单金额237,500.00元超200,000，按金额路由三级",
    "ORD-2026W48-017": "常规订单金额214,400.00元超200,000，按金额路由三级",
}
for _o in ORDERS:
    _o["amount"] = order_amount(_o)
    _o["recon"] = order_recon(_o)
    _o["complete"] = order_complete(_o)
    _o["otype"] = order_type(_o)
    _o["olevel"] = order_level(_o)
    _o["days"] = order_days(_o)

# ---- 全局聚合 ----
N_COMPLETE = sum(1 for o in ORDERS if o["complete"])
N_MISSING = N_ORDERS - N_COMPLETE
MISS_ORDERS = [o for o in ORDERS if not o["complete"]]
COMPLETE_ORDERS = [o for o in ORDERS if o["complete"]]
assert N_COMPLETE == 20 and N_MISSING == 8

MISS_ITEMS = sum(len(o["miss"]) for o in ORDERS)
assert MISS_ITEMS == 11, MISS_ITEMS
MISS_FIELD_COUNT = {f: sum(1 for o in ORDERS if f in o["miss"]) for f in MISS_ORDER}
assert all(v >= 1 for v in MISS_FIELD_COUNT.values()), MISS_FIELD_COUNT

TOTAL_AMOUNT = q2(sum(o["amount"] for o in ORDERS))
SUBMIT_AMOUNT = q2(sum(o["amount"] for o in COMPLETE_ORDERS))
MISSING_AMOUNT = q2(sum(o["amount"] for o in MISS_ORDERS))
assert q2(SUBMIT_AMOUNT + MISSING_AMOUNT) == TOTAL_AMOUNT
assert TOTAL_AMOUNT == Decimal("2103270.00"), TOTAL_AMOUNT
assert SUBMIT_AMOUNT == Decimal("1726570.00"), SUBMIT_AMOUNT
assert MISSING_AMOUNT == Decimal("376700.00"), MISSING_AMOUNT
assert q2(sum(o["recon"] for o in ORDERS)) == Decimal("0")
assert all(o["recon"] == 0 for o in ORDERS)

LEVELS = ["一级", "二级", "三级", "待补材料"]
level_stat = {}
for lv in LEVELS:
    rows = [o for o in ORDERS if o["olevel"] == lv]
    level_stat[lv] = dict(count=len(rows), amount=q2(sum(o["amount"] for o in rows)))
assert level_stat["一级"]["count"] == 8 and level_stat["一级"]["amount"] == Decimal("276770.00")
assert level_stat["二级"]["count"] == 7 and level_stat["二级"]["amount"] == Decimal("612100.00")
assert level_stat["三级"]["count"] == 5 and level_stat["三级"]["amount"] == Decimal("837700.00")
assert level_stat["待补材料"]["count"] == 8 and level_stat["待补材料"]["amount"] == Decimal("376700.00")
assert q2(sum(v["amount"] for v in level_stat.values())) == TOTAL_AMOUNT

type_stat = {}
for t in ["常规", "紧急", "大促保障"]:
    rows = [o for o in ORDERS if o["otype"] == t]
    type_stat[t] = dict(count=len(rows), amount=q2(sum(o["amount"] for o in rows)))
assert type_stat["常规"]["count"] == 22
assert type_stat["紧急"]["count"] == 3
assert type_stat["大促保障"]["count"] == 3
assert sum(v["count"] for v in type_stat.values()) == N_ORDERS

# 恰压线判例断言
by_oid = {o["oid"]: o for o in ORDERS}
assert by_oid["ORD-2026W48-008"]["amount"] == Decimal("50000.00") and by_oid["ORD-2026W48-008"]["olevel"] == "一级"
assert by_oid["ORD-2026W48-027"]["amount"] == Decimal("200000.00") and by_oid["ORD-2026W48-027"]["olevel"] == "二级"
assert by_oid["ORD-2026W48-021"]["otype"] == "大促保障" and by_oid["ORD-2026W48-021"]["olevel"] == "三级"
assert by_oid["ORD-2026W48-014"]["olevel"] == "二级" and by_oid["ORD-2026W48-016"]["olevel"] == "二级"
assert by_oid["ORD-2026W48-025"]["olevel"] == "三级" and by_oid["ORD-2026W48-017"]["olevel"] == "三级"
assert by_oid["ORD-2026W48-019"]["olevel"] == "三级" and by_oid["ORD-2026W48-023"]["olevel"] == "三级"
DAYS_LIST = [o["days"] for o in ORDERS if o["days"] is not None]
assert min(DAYS_LIST) == 4 and max(DAYS_LIST) == 18
# 依据附件使用闭合：台账26项 = 完整行20 + 缺证行外6行引用
used_ev = [o["ev"] for o in ORDERS if o["ev"]]
assert len(used_ev) == 26 and sorted(used_ev) == sorted(EV_IDS)

print("orders:", N_ORDERS, "| complete:", N_COMPLETE, "| missing orders:", N_MISSING,
      "| missing items:", MISS_ITEMS)
print("total:", TOTAL_AMOUNT, "| submit:", SUBMIT_AMOUNT, "| missing:", MISSING_AMOUNT)
print("levels:", {k: (v["count"], str(v["amount"])) for k, v in level_stat.items()})
print("types:", {k: v["count"] for k, v in type_stat.items()})

# ============================================================
# 五、附件01 补货订单审批任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单批次"
batch_rows = [
    ["审批批次编号", BATCH_NO, "审批基准日", BASE_DATE.isoformat()],
    ["订单来源", "补货管理组周度补货审批批次（台账已冻结）", "订单行数", f"{N_ORDERS}行"],
    ["覆盖范围", f"{len(SKUS)}个SKU × {len(WAREHOUSES)}个收货仓 × {len(SUPPLIERS)}家供应商", "核验字段", "8项完整性+金额勾稽"],
    ["责任部门", "供应链计划部·补货管理组牵头，财务共享中心复核预算科目", "审批层级", "金额×紧急程度三级路由"],
    ["审批链", "补货专员提交→一级/二级/三级逐级审批→采购中心执行下单", "订单类型", "常规/紧急/大促保障三类标记"],
    ["批次状态", "待完整性核验与审批提交", "时限要求", "基准日当日完成核验并提交"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], batch_rows,
            fmts={4: DATE_FMT}, widths=[14, 60, 14, 40],
            title=f"{ENTITY} · 附件01 补货订单审批批次总账（{BATCH_NO}）",
            notes=["口径：本批次为已确认补货订单的审批提交环节；订单明细见附件03，核验与审批规则见附件02/05，主数据见附件04。"])
ws2 = wb.create_sheet("审批任务")
task_rows = [
    ["审批范围", f"{N_ORDERS}行已确认补货订单（SKU×收货仓×供应商维度）", "核验口径", "供应商/数量/单价/金额/交期/收货仓/依据附件/预算科目8项完整性"],
    ["金额口径", "应付金额=采购数量×单价，ROUND_HALF_UP保留2位；勾稽差=登记金额-应付金额须=0", "类型标记", "大促保障标记优先，其次紧急程度，否则常规"],
    ["审批路由", "三级：大促保障或金额>200,000元；二级：紧急或50,000<金额≤200,000元；一级：常规且金额≤50,000元", "恰压线口径", "金额恰=阈值按低档判定（闭区间）"],
    ["输出要求", "提交清单+缺失材料清单+审批状态跟踪表，结构化Excel底稿", "缺失处理", "任一必需字段缺失即转缺失材料清单，不进入审批路由"],
    ["复核节点", "补货专员自查→补货管理组复核→财务共享中心预算复核→提交审批", "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 78, 14, 62],
            title=f"{ENTITY} · 附件01 补货订单审批任务总账",
            notes=["口径：本附件只提供批次范围与任务安排；字段核验规则见附件02，明细台账见附件03，主数据见附件04，路由与状态规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_补货订单审批任务总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 补货订单核验规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验字段规范"
field_rows = [
    ["供应商编码", "须在附件04供应商名录登记且非空；供应商名称与编码对应", "缺失→缺失材料清单", "主数据有效性核验"],
    ["采购数量", "正整数（件/盒/罐/套最小销售单位），非空", "缺失→缺失材料清单", "数量缺失时金额无法核验"],
    ["单价", "元/最小销售单位，>0，非空", "缺失→缺失材料清单", "单价缺失时金额无法核验"],
    ["登记金额", "=采购数量×单价，ROUND_HALF_UP保留2位，非空且勾稽相符", "缺失或不符→缺失材料清单", "勾稽差=登记金额-应付金额，须=0.00"],
    ["要求交期", "日期，非空，须不早于审批基准日2026-11-20", "缺失→缺失材料清单", "交期决定距交期天数跟踪"],
    ["收货仓编码", "须在附件04仓库清单登记（华东/华南/西南三仓）且非空", "缺失→缺失材料清单", "名称与编码对应"],
    ["依据附件编号", "须在附件04依据附件台账登记且非空", "缺失→缺失材料清单", "台账登记26项，本批次引用26项"],
    ["预算科目编码", "须在附件04预算科目表登记且非空", "缺失→缺失材料清单", "科目类别须与订单类型匹配"],
]
write_table(ws, 1, ["核验字段", "字段口径", "缺失判定", "关联核验"], field_rows,
            widths=[12, 62, 24, 40],
            title=f"{ENTITY} · 附件02 补货订单8项完整性核验字段规范",
            notes=["口径：8项字段全部非空且有效才判「完整」并进入审批路由；任一项缺失即判「缺失」转缺失材料清单。"])
ws2 = wb.create_sheet("金额与日期口径")
calc_rows = [
    ["应付金额", "采购数量×单价，ROUND_HALF_UP保留2位（元）；数量或单价缺失时无法核验"],
    ["金额勾稽差", "登记金额-应付金额，保留2位（元）；全部订单勾稽差必须=0.00"],
    ["距交期天数", "要求交期-审批基准日2026-11-20（自然日）；交期缺失时不计算"],
    ["交期下限", "要求交期不得早于审批基准日2026-11-20；早于基准日视为口径异常"],
    ["恰压线口径", "金额恰=审批阈值时按低档判定（≤归入下档）；闭区间处理"],
    ["金额精度", "全部金额Decimal+ROUND_HALF_UP保留2位小数"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件02 金额勾稽与日期口径")
wb.save(os.path.join(ATT, "附件02_补货订单核验规范.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 补货订单明细台账（28行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "补货订单明细"
rows = []
for o in ORDERS:
    sku = SKUS[o["sku"]]
    sup_name = SUPPLIERS[o["sup"]][0] if o["sup"] else None
    wh_name = WAREHOUSES[o["wh"]][0] if o["wh"] else None
    rows.append([
        o["oid"], o["sku"], sku[0], sku[1],
        o["sup"], sup_name,
        o["qty"], fnum(o["price"]), fnum(o["reg"]),
        o["dt"], o["wh"], wh_name, o["ev"], o["bg"], o["urg"], o["promo"], o["remark"],
    ])
write_table(ws, 1,
            ["订单行号", "SKU编码", "SKU名称", "品类", "供应商编码", "供应商名称", "采购数量",
             "单价元", "登记金额元", "要求交期", "收货仓编码", "收货仓名称", "依据附件编号",
             "预算科目编码", "紧急程度", "大促保障标记", "订单备注"], rows,
            fmts={7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: DATE_FMT},
            widths=[18, 10, 34, 10, 10, 30, 9, 10, 13, 12, 10, 18, 20, 12, 9, 11, 22],
            title=f"{ENTITY} · 附件03 补货订单明细台账（{N_ORDERS}行，批次{BATCH_NO}）",
            notes=["口径：本表为台账登记原始字段；缺失字段以空白表示。应付金额、勾稽差、完整性判定、"
                   "订单类型与审批层级由审批底稿按附件02/05口径计算，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["订单行号", "全局唯一，格式ORD-2026W48-XXX，按台账顺序编号"],
    ["SKU编码/名称/品类", "商品中心标准SKU口径，品类用于预算科目匹配参考"],
    ["供应商编码/名称", "须与附件04供应商名录一致；编码缺失时名称同步空白"],
    ["采购数量", "最小销售单位（件/盒/罐/套）正整数；缺失则金额无法核验"],
    ["单价", "元/最小销售单位，2位小数；缺失则金额无法核验"],
    ["登记金额", "台账登记金额=数量×单价，2位小数；缺失则金额无法核验"],
    ["要求交期", "供应商承诺到货日期，不早于审批基准日2026-11-20"],
    ["收货仓编码/名称", "须与附件04仓库清单一致（华东/华南/西南三仓）"],
    ["依据附件编号", "须在附件04依据附件台账登记；缺失则材料不完整"],
    ["预算科目编码", "须在附件04预算科目表登记；紧急单用BG-EM、大促单用BG-PM"],
    ["紧急程度", "常规/紧急二值；紧急指缺货申报或时效紧迫订单"],
    ["大促保障标记", "是/否；是指双12等大促保障备货订单"],
    ["订单备注", "业务背景说明，不参与核验判定"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 补货订单明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_补货订单明细台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 主数据（供应商/仓库/预算科目/依据附件台账）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商名录"
sup_rows = [[c, *SUPPLIERS[c]] for c in SUP_CODES]
write_table(ws, 1, ["供应商编码", "供应商名称", "供应类别", "结算方式", "合作状态"], sup_rows,
            widths=[10, 40, 18, 14, 10],
            title=f"{ENTITY} · 附件04 供应商名录（{len(SUP_CODES)}家）",
            notes=["口径：补货订单供应商编码必须在本名录登记；新增供应商须先完成准入。"])
ws2 = wb.create_sheet("仓库清单")
wh_rows = [[c, *WAREHOUSES[c]] for c in WH_CODES]
write_table(ws2, 1, ["仓库编码", "仓库名称", "所在区域", "仓型"], wh_rows,
            widths=[10, 20, 8, 10],
            title=f"{ENTITY} · 附件04 收货仓清单（{len(WH_CODES)}仓）",
            notes=["口径：收货仓限华东仓（嘉兴）、华南仓（广州）、西南仓（成都）三仓。"])
ws3 = wb.create_sheet("预算科目表")
bg_rows = [[c, *BUDGETS[c][:2], fnum(BUDGETS[c][2])] for c in BG_CODES]
write_table(ws3, 1, ["预算科目编码", "科目名称", "科目类别", "本期预算额度元"], bg_rows,
            fmts={4: NUM2_FMT}, widths=[12, 22, 10, 16],
            title=f"{ENTITY} · 附件04 采购预算科目表（{len(BG_CODES)}科目）",
            notes=["口径：紧急订单用BG-EM、大促保障订单用BG-PM、常规食品类用BG-FD、常规非食品类用BG-NF。"])
ws4 = wb.create_sheet("依据附件台账")
ev_rows = [[e[0], e[1], e[2], e[3]] for e in EVIDENCE]
write_table(ws4, 1, ["依据附件编号", "附件类型", "来源说明", "登记日期"], ev_rows,
            fmts={4: DATE_FMT}, widths=[18, 18, 52, 12],
            title=f"{ENTITY} · 附件04 依据附件台账（{len(EVIDENCE)}项）",
            notes=["口径：补货订单依据附件编号必须在本台账登记；本批次{N_ORDERS}行订单引用26项。"])
wb.save(os.path.join(ATT, "附件04_供应商仓库预算与依据附件主数据.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 审批路由类型与状态规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单类型标记"
typ_rows = [
    ["大促保障", "大促保障标记=是（优先级最高）", "双12等大促保障备货订单；与紧急程度可并存，并存时仍判大促保障"],
    ["紧急", "大促保障标记=否 且 紧急程度=紧急", "缺货申报或时效紧迫订单；金额未超阈值仍按二级审批"],
    ["常规", "大促保障标记=否 且 紧急程度=常规", "常规周度/月度补货订单；按金额路由一级或二级"],
]
write_table(ws, 1, ["订单类型", "标记规则", "类型说明"], typ_rows,
            widths=[12, 46, 70],
            title=f"{ENTITY} · 附件05 订单类型标记规则（优先级：大促保障>紧急>常规）",
            notes=["口径：类型标记对全部28行订单生效；完整性未通过的订单类型照常标记但不进入审批路由。"])
ws2 = wb.create_sheet("审批层级路由")
route_rows = [
    ["三级审批", "订单类型=大促保障 或 应付金额>200,000.00元", "供应链副总裁", "3个工作日", "已提交待审批"],
    ["二级审批", "订单类型=紧急 或 50,000.00<金额≤200,000.00元（且未达三级）", "采购经理", "2个工作日", "已提交待审批"],
    ["一级审批", "订单类型=常规 且 金额≤50,000.00元", "采购组长", "1个工作日", "已提交待审批"],
    ["待补材料", "8项完整性核验任一未通过", "—", "—", "待补充材料"],
]
write_table(ws2, 1, ["审批层级", "路由规则", "审批人角色", "审批时限", "当前状态"], route_rows,
            widths=[12, 62, 14, 12, 14],
            title=f"{ENTITY} · 附件05 审批层级路由规则（金额×紧急程度）",
            notes=["口径：仅完整性核验通过的订单进入路由；金额恰=50,000.00判一级、恰=200,000.00判二级（闭区间低档）。"])
ws3 = wb.create_sheet("审批状态机")
st_rows = [
    ["待补材料", "完整性核验未通过，转缺失材料清单", "补齐缺失材料后重新核验，合格转已提交待审批"],
    ["已提交待审批", "完整性通过并按层级路由，已提交对应审批人", "审批人受理后转审批中"],
    ["审批中", "审批人审查订单要素与依据附件", "通过转已通过，驳回转已驳回并注明原因"],
    ["已通过", "全部适用层级审批完成", "采购中心执行下单，状态归档"],
    ["已驳回", "任一层级审批不通过", "退回补货管理组修正后重新提交"],
]
write_table(ws3, 1, ["审批状态", "进入条件", "流转说明"], st_rows,
            widths=[14, 52, 62],
            title=f"{ENTITY} · 附件05 补货订单审批状态机",
            notes=["口径：本批次核验提交环节只产生「待补材料」与「已提交待审批」两种状态；后续流转由审批人操作。"])
ws4 = wb.create_sheet("提交材料清单")
sub_rows = [
    ["补货订单明细", "28行订单的完整性核验底稿（本交付物）", "必交"],
    ["依据附件", "各行订单登记的依据附件编号对应台账凭证", "必交"],
    ["预算科目确认", "各行预算科目编码及本期额度占用说明", "必交"],
    ["缺失材料清单", "完整性未通过订单的缺失项与补充要求", "必交（如有）"],
    ["审批状态跟踪表", "全部28行订单的类型/层级/审批人/状态跟踪", "必交"],
]
write_table(ws4, 1, ["材料名称", "材料内容", "提交要求"], sub_rows,
            widths=[16, 70, 12],
            title=f"{ENTITY} · 附件05 审批提交材料清单",
            notes=["口径：缺失材料清单所列订单在补齐材料并重新核验通过前，不得进入审批路由。"])
wb.save(os.path.join(ATT, "附件05_审批路由类型与状态规范.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：补货订单审批提交底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "审批结论总览"
ws_det = wb.create_sheet("订单明细核验")
ws_md = wb.create_sheet("主数据")
ws_sub = wb.create_sheet("提交清单")
ws_ms = wb.create_sheet("缺失材料清单")
ws_trk = wb.create_sheet("审批状态跟踪表")
ws_rt = wb.create_sheet("审批层级路由汇总")
ws_ck = wb.create_sheet("核验与勾稽校验")
ws_rp = wb.create_sheet("审批报告与建议")

DET, MD, SUB, MS, TRK, RT, CK = ("订单明细核验", "主数据", "提交清单", "缺失材料清单",
                                "审批状态跟踪表", "审批层级路由汇总", "核验与勾稽校验")
DET_R = lambda r: f"'{DET}'!${r}"
DR = lambda col, r: f"'{DET}'!${col}${r}"
D_RANGE = lambda col: f"'{DET}'!${col}$4:${col}$31"

# ---- Sheet2 订单明细核验（28行×32列）----
det_head = ["订单行号", "SKU编码", "SKU名称", "品类", "供应商编码", "供应商名称", "采购数量",
            "单价元", "登记金额元", "要求交期", "收货仓编码", "收货仓名称", "依据附件编号",
            "预算科目编码", "紧急程度", "大促保障标记", "应付金额元", "金额勾稽差元",
            "缺失_供应商", "缺失_数量", "缺失_单价", "缺失_金额", "缺失_交期", "缺失_收货仓",
            "缺失_依据附件", "缺失_预算科目", "缺失字段数", "完整性判定", "订单类型", "审批层级",
            "编码有效性", "距交期天数"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 补货订单明细核验（{N_ORDERS}行，批次{BATCH_NO}，基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
DET_FIRST, DET_LAST = 4, 4 + N_ORDERS - 1          # 4..31
MISS_FLAG_COL = {"sup": 19, "qty": 20, "price": 21, "reg": 22, "date": 23,
                 "wh": 24, "ev": 25, "bg": 26}     # S..Z 列号
CODE_FIELDS = ("sup", "wh", "bg", "ev")
for i, o in enumerate(ORDERS):
    r = DET_FIRST + i
    sku = SKUS[o["sku"]]
    sup_name = SUPPLIERS[o["sup"]][0] if o["sup"] else None
    wh_name = WAREHOUSES[o["wh"]][0] if o["wh"] else None
    miss = o["miss"]
    # 缺失_金额：数量/单价/登记金额任一缺失，或勾稽差≠0 → 1
    amt_flag = 1 if (({"qty", "price", "reg"} & miss) or o["recon"] != 0) else 0
    # 编码有效性缓存：任一编码字段缺失→缺编码；否则全部在主数据→有效
    if any(f in miss or o[f] is None for f in CODE_FIELDS):
        validity = "缺编码"
    else:
        validity = "有效" if (o["sup"] in SUPPLIERS and o["wh"] in WAREHOUSES
                              and o["bg"] in BUDGETS and o["ev"] in EV_IDS) else "无效"
    vals = [
        o["oid"], o["sku"], sku[0], sku[1],
        o["sup"], sup_name,
        o["qty"], fnum(o["price"]), fnum(o["reg"]), o["dt"], o["wh"], wh_name,
        o["ev"], o["bg"], o["urg"], o["promo"],
        (f"=ROUND(G{r}*H{r},2)", float(o["amount"])),
        (f'=IF(OR(G{r}="",H{r}="",I{r}=""),0,ROUND(I{r}-Q{r},2))', float(o["recon"])),
        (f'=IF(E{r}="",1,0)', 1 if "sup" in miss else 0),
        (f'=IF(G{r}="",1,0)', 1 if "qty" in miss else 0),
        (f'=IF(H{r}="",1,0)', 1 if "price" in miss else 0),
        (f'=IF(OR(G{r}="",H{r}="",I{r}=""),1,IF(R{r}<>0,1,0))', amt_flag),
        (f'=IF(J{r}="",1,0)', 1 if "date" in miss else 0),
        (f'=IF(K{r}="",1,0)', 1 if "wh" in miss else 0),
        (f'=IF(M{r}="",1,0)', 1 if "ev" in miss else 0),
        (f'=IF(N{r}="",1,0)', 1 if "bg" in miss else 0),
        (f"=SUM(S{r}:Z{r})", len(miss)),
        (f'=IF(AA{r}=0,"完整","缺失")', "完整" if o["complete"] else "缺失"),
        (f'=IF(P{r}="是","大促保障",IF(O{r}="紧急","紧急","常规"))', o["otype"]),
        (f'=IF(AB{r}="缺失","待补材料",IF(OR(AC{r}="大促保障",Q{r}>200000),"三级",'
         f'IF(OR(AC{r}="紧急",Q{r}>50000),"二级","一级")))', o["olevel"]),
        (f'=IF(OR(E{r}="",K{r}="",N{r}="",M{r}=""),"缺编码",'
         f'IF(AND(COUNTIF(\'{MD}\'!$A$5:$A$11,E{r})>0,'
         f'COUNTIF(\'{MD}\'!$A$15:$A$17,K{r})>0,'
         f'COUNTIF(\'{MD}\'!$A$21:$A$24,N{r})>0,'
         f'COUNTIF(\'{MD}\'!$A$28:$A$53,M{r})>0),"有效","无效"))', validity),
        (f'=IF(J{r}="","",J{r}-DATE(2026,11,20))', o["days"] if o["days"] is not None else ""),
    ]
    fmts = {7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: DATE_FMT, 17: NUM2_FMT, 18: NUM2_FMT,
            19: INT_FMT, 20: INT_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT, 24: INT_FMT,
            25: INT_FMT, 26: INT_FMT, 27: INT_FMT, 32: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
autowidth(ws_det, [18, 9, 32, 9, 10, 28, 8, 9, 12, 11, 10, 16, 18, 11, 8, 10,
                    12, 12, 9, 9, 9, 9, 9, 9, 9, 9, 10, 10, 9, 11, 10, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 主数据（4个区块，行位与AE公式COUNTIF范围一致）----
ws = ws_md
ws.cell(row=1, column=1, value=f"{ENTITY} · 主数据（供应商/仓库/预算科目/依据附件）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
# 一、供应商名录 r3区块头 r4列表头 r5-r11数据
put(ws, 3, 1, "一、供应商名录", bold=True)
for c, h in enumerate(["供应商编码", "供应商名称", "供应类别", "结算方式", "合作状态"], 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(SUP_CODES):
    for j, v in enumerate([c, *SUPPLIERS[c]]):
        put(ws, 5 + i, j + 1, v)
# 二、仓库清单 r13/r14/r15-r17
put(ws, 13, 1, "二、仓库清单", bold=True)
for c, h in enumerate(["仓库编码", "仓库名称", "所在区域", "仓型"], 1):
    put(ws, 14, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(WH_CODES):
    for j, v in enumerate([c, *WAREHOUSES[c]]):
        put(ws, 15 + i, j + 1, v)
# 三、预算科目表 r19/r20/r21-r24
put(ws, 19, 1, "三、预算科目表", bold=True)
for c, h in enumerate(["预算科目编码", "科目名称", "科目类别", "本期预算额度元"], 1):
    put(ws, 20, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(BG_CODES):
    for j, v in enumerate([c, BUDGETS[c][0], BUDGETS[c][1], fnum(BUDGETS[c][2])]):
        put(ws, 21 + i, j + 1, v, fmt=NUM2_FMT if j == 3 else None)
# 四、依据附件台账 r26/r27/r28-r53
put(ws, 26, 1, "四、依据附件台账", bold=True)
for c, h in enumerate(["依据附件编号", "附件类型", "来源说明", "登记日期"], 1):
    put(ws, 27, c, h, bold=True, fill=HDR_FILL)
for i, e in enumerate(EVIDENCE):
    for j, v in enumerate([e[0], e[1], e[2], e[3]]):
        put(ws, 28 + i, j + 1, v, fmt=DATE_FMT if j == 3 else None)
autowidth(ws_md, [18, 40, 20, 16, 12])
wrap_all(ws_md)
print("master data sheet done")

# ---- Sheet4 提交清单（20行，引用明细核验）----
SUB_HEAD = ["序号", "订单行号", "SKU编码", "SKU名称", "供应商编码", "供应商名称", "品类",
            "采购数量", "单价元", "应付金额元", "要求交期", "收货仓", "依据附件编号",
            "预算科目编码", "订单类型", "审批层级", "审批人角色", "提交日期", "审批状态", "距交期天数"]
SUB_MAP = ["A", "B", "C", "E", "F", "D", "G", "H", "Q", "J", "L", "M", "N", "AC", "AD", "AF"]
# 列位: 1序号 2行号 3SKU编码 4SKU名称 5供应商编码 6供应商名称 7品类 8数量 9单价 10金额
#       11交期 12收货仓 13依据附件 14预算科目 15类型 16层级 17审批人 18提交日期 19状态 20天数
ws = ws_sub
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单提交清单（{N_COMPLETE}行完整订单，批次{BATCH_NO}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(SUB_HEAD))
for ccol, h in enumerate(SUB_HEAD, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
SUB_FIRST = 4
sub_rows_idx = [i for i, o in enumerate(ORDERS) if o["complete"]]
assert len(sub_rows_idx) == N_COMPLETE
for si, oi in enumerate(sub_rows_idx):
    r = SUB_FIRST + si
    src = DET_FIRST + oi
    o = ORDERS[oi]
    put(ws, r, 1, si + 1)
    # B..N 列（2..14）依次引用明细列
    ref_cols = ["A", "B", "C", "E", "F", "D", "G", "H", "Q", "J", "L", "M", "N"]
    for k, mc in enumerate(ref_cols):
        col = k + 2
        cache = {
            "A": o["oid"], "B": o["sku"], "C": SKUS[o["sku"]][0],
            "E": o["sup"], "F": SUPPLIERS[o["sup"]][0], "D": SKUS[o["sku"]][1],
            "G": o["qty"], "H": fnum(o["price"]), "Q": float(o["amount"]),
            "J": excel_serial(o["dt"]), "L": WAREHOUSES[o["wh"]][0],
            "M": o["ev"], "N": o["bg"],
        }[mc]
        fmt = {10: NUM2_FMT, 11: DATE_FMT, 9: NUM2_FMT, 8: INT_FMT}.get(col)
        put(ws, r, col, (f"='{DET}'!{mc}{src}", cache), fmt=fmt)
    put(ws, r, 15, (f"='{DET}'!AC{src}", o["otype"]))
    put(ws, r, 16, (f"='{DET}'!AD{src}", o["olevel"]))
    put(ws, r, 17, (f'=IF(P{r}="三级","供应链副总裁",IF(P{r}="二级","采购经理",'
                    f'IF(P{r}="一级","采购组长","—")))',
         {"三级": "供应链副总裁", "二级": "采购经理", "一级": "采购组长"}[o["olevel"]]))
    put(ws, r, 18, BASE_DATE, fmt=DATE_FMT)
    put(ws, r, 19, "已提交待审批")
    put(ws, r, 20, (f"='{DET}'!AF{src}", o["days"]), fmt=INT_FMT)
SUB_LAST = SUB_FIRST + N_COMPLETE - 1
autowidth(ws_sub, [6, 18, 9, 30, 10, 26, 9, 9, 10, 13, 11, 16, 18, 11, 10, 9, 12, 11, 12, 11])
wrap_all(ws_sub)
print("submit sheet done")

# ---- Sheet5 缺失材料清单（8行）----
MS_HEAD = ["序号", "订单行号", "SKU编码", "SKU名称", "应付金额元", "缺失字段数",
           "缺失材料明细", "影响与处理建议", "责任岗位", "补充时限", "状态"]
ws = ws_ms
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单缺失材料清单（{N_MISSING}行，{MISS_ITEMS}项缺失）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(MS_HEAD))
for ccol, h in enumerate(MS_HEAD, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
MS_FIRST = 4
miss_idx = [i for i, o in enumerate(ORDERS) if not o["complete"]]
assert len(miss_idx) == N_MISSING
for si, oi in enumerate(miss_idx):
    r = MS_FIRST + si
    src = DET_FIRST + oi
    o = ORDERS[oi]
    put(ws, r, 1, si + 1)
    for k, (mc, cache, fmt) in enumerate([
            ("A", o["oid"], None), ("B", o["sku"], None), ("C", SKUS[o["sku"]][0], None)]):
        put(ws, r, k + 2, (f"='{DET}'!{mc}{src}", cache), fmt=fmt)
    put(ws, r, 5, (f"='{DET}'!Q{src}", float(o["amount"])), fmt=NUM2_FMT)
    put(ws, r, 6, (f"='{DET}'!AA{src}", len(o["miss"])), fmt=INT_FMT)
    put(ws, r, 7, MISS_DETAIL[o["oid"]])
    put(ws, r, 8, MISS_ADVICE[o["oid"]])
    put(ws, r, 9, MISS_OWNER[o["oid"]])
    put(ws, r, 10, "补齐后2个工作日内重新提交")
    put(ws, r, 11, "待补充材料")
MS_LAST = MS_FIRST + N_MISSING - 1
autowidth(ws_ms, [6, 18, 9, 30, 13, 10, 34, 52, 14, 22, 12])
wrap_all(ws_ms)
print("missing sheet done")

# ---- Sheet6 审批状态跟踪表（28行）----
TRK_HEAD = ["序号", "订单行号", "SKU编码", "SKU名称", "订单类型", "应付金额元", "审批层级",
            "审批人角色", "提交状态", "提交日期", "距交期天数", "跟踪备注"]
ws = ws_trk
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单审批状态跟踪表（{N_ORDERS}行，批次{BATCH_NO}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(TRK_HEAD))
for ccol, h in enumerate(TRK_HEAD, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
TRK_FIRST = 4
for i, o in enumerate(ORDERS):
    r = TRK_FIRST + i
    src = DET_FIRST + i
    put(ws, r, 1, i + 1)
    for k, (mc, cache) in enumerate([
            ("A", o["oid"]), ("B", o["sku"]), ("C", SKUS[o["sku"]][0])]):
        put(ws, r, k + 2, (f"='{DET}'!{mc}{src}", cache))
    put(ws, r, 5, (f"='{DET}'!AC{src}", o["otype"]))
    put(ws, r, 6, (f"='{DET}'!Q{src}", float(o["amount"])), fmt=NUM2_FMT)
    put(ws, r, 7, (f"='{DET}'!AD{src}", o["olevel"]))
    put(ws, r, 8, (f'=IF(G{r}="三级","供应链副总裁",IF(G{r}="二级","采购经理",'
                   f'IF(G{r}="一级","采购组长","—")))',
         {"三级": "供应链副总裁", "二级": "采购经理", "一级": "采购组长"}.get(o["olevel"], "—")))
    put(ws, r, 9, (f'=IF(G{r}="待补材料","待补材料未提交","已提交待审批")',
         "待补材料未提交" if not o["complete"] else "已提交待审批"))
    put(ws, r, 10, (f'=IF(I{r}="已提交待审批",DATE(2026,11,20),"")',
         excel_serial(BASE_DATE) if o["complete"] else ""), fmt=DATE_FMT)
    put(ws, r, 11, (f"='{DET}'!AF{src}", o["days"] if o["days"] is not None else ""), fmt=INT_FMT)
    put(ws, r, 12, TRACK_NOTE.get(o["oid"], "—"))
TRK_LAST = TRK_FIRST + N_ORDERS - 1
autowidth(ws_trk, [6, 18, 9, 30, 10, 13, 9, 12, 14, 11, 11, 52])
wrap_all(ws_trk)
print("tracking sheet done")

# ---- Sheet7 审批层级路由汇总 ----
ws = ws_rt
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 审批层级路由汇总（{BATCH_NO}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
rt_head = ["审批层级", "适用规则", "订单数", "金额合计元", "金额占比", "审批人角色", "审批时限", "当前状态"]
for ccol, h in enumerate(rt_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
RT_RULE = {
    "一级": "订单类型=常规 且 金额≤50,000.00元",
    "二级": "订单类型=紧急 或 50,000.00<金额≤200,000.00元（且未达三级）",
    "三级": "订单类型=大促保障 或 应付金额>200,000.00元",
    "待补材料": "8项完整性核验任一未通过，不进入审批路由",
}
RT_ROLE = {"一级": "采购组长", "二级": "采购经理", "三级": "供应链副总裁", "待补材料": "—"}
RT_SLA = {"一级": "1个工作日", "二级": "2个工作日", "三级": "3个工作日", "待补材料": "—"}
RT_STATUS = {"一级": "已提交待审批", "二级": "已提交待审批", "三级": "已提交待审批", "待补材料": "待补材料"}
RT_FIRST = 4
for i, lv in enumerate(LEVELS):
    r = RT_FIRST + i
    st = level_stat[lv]
    put(ws, r, 1, lv, bold=True)
    put(ws, r, 2, RT_RULE[lv])
    put(ws, r, 3, (f"=COUNTIFS({D_RANGE('AD')},A{r})", st["count"]), fmt=INT_FMT)
    put(ws, r, 4, (f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AD')},A{r})", float(st["amount"])), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=IF(SUM($D${RT_FIRST}:$D${RT_FIRST + 3})>0,"
                   f"ROUND(D{r}/SUM($D${RT_FIRST}:$D${RT_FIRST + 3}),6),0)",
                   pct6_ratio(st["amount"], TOTAL_AMOUNT)), fmt=PCT6_FMT)
    put(ws, r, 6, RT_ROLE[lv])
    put(ws, r, 7, RT_SLA[lv])
    put(ws, r, 8, RT_STATUS[lv])
RT_T = RT_FIRST + len(LEVELS)                      # 合计行=8
put(ws, RT_T, 1, "合计", bold=True)
put(ws, RT_T, 2, "全部28行订单", bold=True)
put(ws, RT_T, 3, (f"=SUM(C{RT_FIRST}:C{RT_FIRST + 3})", N_ORDERS), fmt=INT_FMT, bold=True)
put(ws, RT_T, 4, (f"=SUM(D{RT_FIRST}:D{RT_FIRST + 3})", float(TOTAL_AMOUNT)), fmt=NUM2_FMT, bold=True)
put(ws, RT_T, 5, (f"=IF(D{RT_T}>0,1,0)", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, RT_T, 6, "—", bold=True)
put(ws, RT_T, 7, "—", bold=True)
put(ws, RT_T, 8, "—", bold=True)
autowidth(ws_rt, [12, 58, 9, 14, 10, 14, 12, 14])
wrap_all(ws_rt)
print("route sheet done")

# ---- Sheet8 核验与勾稽校验 ----
ws = ws_ck
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单核验与勾稽校验（{BATCH_NO}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
ck_head = ["校验项目", "口径A取值", "口径B取值", "差值", "判定"]
for ccol, h in enumerate(ck_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
Q_T, Q_S, Q_M = float(TOTAL_AMOUNT), float(SUBMIT_AMOUNT), float(MISSING_AMOUNT)
CK_ROWS = [
    ("订单行数（明细=跟踪表）", "count",
     f"=COUNTA({D_RANGE('A')})", N_ORDERS,
     f"=COUNTA('{TRK}'!$B${TRK_FIRST}:$B${TRK_LAST})", N_ORDERS),
    ("提交+缺失行数=明细行数", "count",
     f"=COUNTA('{SUB}'!$B${SUB_FIRST}:$B${SUB_LAST})+COUNTA('{MS}'!$B${MS_FIRST}:$B${MS_LAST})", N_ORDERS,
     f"=COUNTA({D_RANGE('A')})", N_ORDERS),
    ("路由汇总行数=明细行数", "count",
     f"=SUM('{RT}'!$C${RT_FIRST}:$C${RT_FIRST + 3})", N_ORDERS,
     f"=COUNTA({D_RANGE('A')})", N_ORDERS),
    ("应付金额合计（明细=跟踪表）", "money",
     f"=SUM({D_RANGE('Q')})", Q_T,
     f"=SUM('{TRK}'!$F${TRK_FIRST}:$F${TRK_LAST})", Q_T),
    ("应付金额合计（明细=提交+缺失）", "money",
     f"=SUM({D_RANGE('Q')})", Q_T,
     f"=SUM('{SUB}'!$J${SUB_FIRST}:$J${SUB_LAST})+SUM('{MS}'!$E${MS_FIRST}:$E${MS_LAST})", Q_T),
    ("金额勾稽差合计=0", "money",
     f"=SUMPRODUCT(ABS({D_RANGE('R')}))", 0.0, 0, 0),
    ("缺失字段数合计（明细=缺失清单）", "count",
     f"=SUM({D_RANGE('AA')})", MISS_ITEMS,
     f"=SUM('{MS}'!$F${MS_FIRST}:$F${MS_LAST})", MISS_ITEMS),
    ("编码无效行数=0", "count",
     f"=COUNTIF({D_RANGE('AE')},\"无效\")", 0,
     0, 0),
    ("完整行金额合计（明细=提交清单）", "money",
     f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AB')},\"完整\")", Q_S,
     f"=SUM('{SUB}'!$J${SUB_FIRST}:$J${SUB_LAST})", Q_S),
    ("订单类型计数合计=行数", "count",
     f"=COUNTIF({D_RANGE('AC')},\"常规\")+COUNTIF({D_RANGE('AC')},\"紧急\")"
     f"+COUNTIF({D_RANGE('AC')},\"大促保障\")", N_ORDERS,
     f"=COUNTA({D_RANGE('A')})", N_ORDERS),
]
CK_FIRST = 4
for idx, rowdef in enumerate(CK_ROWS):
    ri = CK_FIRST + idx
    name, kind, fa, ca, fb, cb = rowdef
    put(ws, ri, 1, name)
    money = kind == "money"
    fmtn = NUM2_FMT if money else INT_FMT
    put(ws, ri, 2, (fa, ca), fmt=fmtn)
    if isinstance(fb, str) and fb.startswith("="):
        put(ws, ri, 3, (fb, cb), fmt=fmtn)
    else:
        put(ws, ri, 3, fb, fmt=fmtn)
    if money:
        put(ws, ri, 4, (f"=ROUND(ABS(B{ri}-C{ri}),2)", Decimal("0")), fmt=NUM2_FMT)
    else:
        put(ws, ri, 4, (f"=ABS(B{ri}-C{ri})", 0), fmt=INT_FMT)
    put(ws, ri, 5, (f'=IF(D{ri}=0,"闭合","不闭合")', "闭合"))
CK_LAST = CK_FIRST + len(CK_ROWS) - 1
autowidth(ws_ck, [34, 16, 16, 12, 10])
wrap_all(ws_ck)
print("closure sheet done")

# ---- Sheet1 审批结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单审批提交结论总览（{BATCH_NO}，基准日{BASE_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
SM = f"'{DET}'"
summary_rows = [
    ("订单行总数", (f"=COUNTA({D_RANGE('A')})", N_ORDERS), "个", "附件03台账28行"),
    ("完整通过行数", (f"=COUNTIF({D_RANGE('AB')},\"完整\")", N_COMPLETE), "个", "8项字段齐全"),
    ("缺失材料行数", (f"=COUNTIF({D_RANGE('AB')},\"缺失\")", N_MISSING), "个", "转缺失材料清单"),
    ("缺失材料项数合计", (f"=SUM({D_RANGE('AA')})", MISS_ITEMS), "项", "8类字段缺失计数"),
    ("订单应付金额合计", (f"=SUM({D_RANGE('Q')})", Q_T), "元", "数量×单价ROUND_HALF_UP"),
    ("提交清单金额合计", (f"=SUM('{SUB}'!$J${SUB_FIRST}:$J${SUB_LAST})", Q_S), "元", "20行完整订单"),
    ("缺失清单可计金额合计", (f"=SUM('{MS}'!$E${MS_FIRST}:$E${MS_LAST})", Q_M), "元", "8行缺失订单可计部分"),
    ("金额勾稽差合计", (f"=SUMPRODUCT(ABS({D_RANGE('R')}))", 0.0), "元", "须=0.00"),
    ("编码有效行数", (f"=COUNTIF({D_RANGE('AE')},\"有效\")", 23), "个", "编码在主数据登记"),
    ("缺编码行数", (f"=COUNTIF({D_RANGE('AE')},\"缺编码\")", 5), "个", "编码字段空白"),
    ("编码无效行数", (f"=COUNTIF({D_RANGE('AE')},\"无效\")", 0), "个", "编码不在主数据"),
    ("一级审批订单数", (f"=COUNTIFS({D_RANGE('AD')},\"一级\")", level_stat["一级"]["count"]), "个", "常规且金额≤50,000"),
    ("一级审批金额合计", (f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AD')},\"一级\")",
                        float(level_stat["一级"]["amount"])), "元", "恰压线判低档"),
    ("二级审批订单数", (f"=COUNTIFS({D_RANGE('AD')},\"二级\")", level_stat["二级"]["count"]), "个", "紧急或50k<金额≤200k"),
    ("二级审批金额合计", (f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AD')},\"二级\")",
                        float(level_stat["二级"]["amount"])), "元", "含恰=200,000判例"),
    ("三级审批订单数", (f"=COUNTIFS({D_RANGE('AD')},\"三级\")", level_stat["三级"]["count"]), "个", "大促保障或金额>200,000"),
    ("三级审批金额合计", (f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AD')},\"三级\")",
                        float(level_stat["三级"]["amount"])), "元", "大促/大额优先"),
    ("待补材料行数", (f"=COUNTIFS({D_RANGE('AD')},\"待补材料\")", level_stat["待补材料"]["count"]), "个", "不进入审批路由"),
    ("待补材料可计金额", (f"=SUMIFS({D_RANGE('Q')},{D_RANGE('AD')},\"待补材料\")", Q_M), "元", "金额无法核验按0"),
    ("常规类型订单数", (f"=COUNTIF({D_RANGE('AC')},\"常规\")", type_stat["常规"]["count"]), "个", "28行全量标记"),
    ("紧急类型订单数", (f"=COUNTIF({D_RANGE('AC')},\"紧急\")", type_stat["紧急"]["count"]), "个", "缺货申报类"),
    ("大促保障类型订单数", (f"=COUNTIF({D_RANGE('AC')},\"大促保障\")", type_stat["大促保障"]["count"]), "个", "双12备货类"),
    ("距交期最短天数", (f"=MIN({D_RANGE('AF')})", min(DAYS_LIST)), "天", "基准日2026-11-20起算"),
    ("距交期最长天数", (f"=MAX({D_RANGE('AF')})", max(DAYS_LIST)), "天", "自然日口径"),
    ("勾稽校验结论", (f"=IF(SUM('{CK}'!$D${CK_FIRST}:$D${CK_LAST})=0,\"全部闭合\",\"存在差异\")",
                     "全部闭合"), "判定", "10项校验差异合计=0"),
]
MONEY_RI = {8, 9, 10, 11, 16, 18, 20, 22}   # 总览表金额行（元）
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in MONEY_RI:
                fmt = NUM2_FMT
            elif isinstance(val[1], (int, float, Decimal)) and not isinstance(val[1], str):
                fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 6, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 审批报告与建议 ----
ws = ws_rp
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 补货订单审批提交报告（{BATCH_NO}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、审批范围与口径",
     f"本次审批提交覆盖批次{BATCH_NO}共{N_ORDERS}行已确认补货订单，涉及{len(SKUS)}个SKU、"
     f"{len(WAREHOUSES)}个收货仓（华东/华南/西南）、{len(SUPPLIERS)}家供应商与{len(BG_CODES)}个预算科目。"
     "核验口径为8项完整性（供应商、数量、单价、金额、交期、收货仓、依据附件、预算科目）"
     "加金额勾稽（应付金额=采购数量×单价，ROUND_HALF_UP保留2位，勾稽差须=0.00）。"
     f"审批基准日{BASE_DATE.isoformat()}，订单类型按大促保障>紧急>常规优先级标记。"),
    ("二、完整性核验结论",
     f"{N_ORDERS}行订单中{N_COMPLETE}行8项字段齐全判「完整」进入审批路由；{N_MISSING}行判「缺失」"
     f"转缺失材料清单，涉及缺失材料项合计{MISS_ITEMS}项：依据附件编号缺失2行、预算科目编码缺失2行、"
     "要求交期缺失1行、收货仓编码缺失1行、供应商编码缺失1行、采购数量与登记金额缺失1行、"
     "单价与登记金额缺失1行。ORD-2026W48-024/026应付金额无法核验按0.00列示，"
     "其余缺失行金额可计合计376,700.00元。"),
    ("三、审批路由结论",
     f"{N_COMPLETE}行完整订单按金额×紧急程度路由：一级审批{level_stat['一级']['count']}行、"
     f"金额合计{level_stat['一级']['amount']}元；二级审批{level_stat['二级']['count']}行、"
     f"{level_stat['二级']['amount']}元；三级审批{level_stat['三级']['count']}行、"
     f"{level_stat['三级']['amount']}元；提交清单金额合计{SUBMIT_AMOUNT}元。"
     "恰压线判例：ORD-2026W48-008金额恰=50,000.00元判一级、ORD-2026W48-027金额恰=200,000.00元判二级；"
     "ORD-2026W48-017常规大额214,400.00元与ORD-2026W48-025紧急大额237,500.00元均按金额路由三级。"),
    ("四、类型标记结论",
     f"全部{N_ORDERS}行标记订单类型：常规{type_stat['常规']['count']}行、紧急{type_stat['紧急']['count']}行、"
     f"大促保障{type_stat['大促保障']['count']}行。ORD-2026W48-021紧急程度与大促保障双标记，"
     "按优先级判大促保障并路由三级；紧急订单ORD-2026W48-014/016金额未超50,000元仍按紧急规则升级二级。"),
    ("五、勾稽校验验证",
     "订单行数、应付金额合计、缺失字段数合计、编码有效性、层级金额合计、类型计数六类指标在"
     "订单明细核验、提交清单、缺失材料清单、审批状态跟踪表、审批层级路由汇总五个口径间逐级核对，"
     f"10项校验全部闭合，金额勾稽差合计0.00元，编码无效行数0。"),
    ("六、提交与后续建议",
     "1. 20行完整订单已按层级提交：一级采购组长8行、二级采购经理7行、三级供应链副总裁5行，"
     "审批时限分别为1/2/3个工作日，提交日期2026-11-20。\n"
     "2. 8行缺失材料订单由对应责任岗位在2个工作日内补齐后重新核验，合格后按同一规则路由审批。\n"
     "3. 缺失材料涉及金额无法核验的2行（024/026），补录数量/单价与登记金额时必须保证勾稽差=0.00元。\n"
     "4. 大促保障3行集中于双12备货窗口（要求交期2026-12-06至12-08），三级审批须在平台截仓前完成；"
     "距交期最短4天（ORD-2026W48-014紧急单），建议优先受理。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十一、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_补货订单审批提交底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，用缓存值复算关键勾稽
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2[DET]
ws_v = wbv[DET]
ws_sv = wbv[SUB]
ws_mv = wbv[MS]
ws_tv = wbv[TRK]
ws_rv = wbv[RT]
ws_cv = wbv[CK]
ws_uv = wbv["审批结论总览"]

errors = []
# 1) 明细行数与金额合计
n_rows = sum(1 for i in range(DET_FIRST, DET_LAST + 1) if ws_v.cell(row=i, column=1).value)
if n_rows != N_ORDERS:
    errors.append(f"明细行数 {n_rows} != {N_ORDERS}")
sum_q = sum(D(ws_v.cell(row=i, column=17).value or 0) for i in range(DET_FIRST, DET_LAST + 1))
if abs(sum_q - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"明细应付金额合计 {sum_q} != {TOTAL_AMOUNT}")
# 2) 层级计数与金额
for lv in LEVELS:
    cnt = sum(1 for i in range(DET_FIRST, DET_LAST + 1)
              if ws_v.cell(row=i, column=30).value == lv)
    if cnt != level_stat[lv]["count"]:
        errors.append(f"层级{lv}行数 {cnt} != {level_stat[lv]['count']}")
amt_lv = {lv: q2(sum(D(ws_v.cell(row=i, column=17).value or 0)
                    for i in range(DET_FIRST, DET_LAST + 1)
                    if ws_v.cell(row=i, column=30).value == lv)) for lv in LEVELS}
for lv in LEVELS:
    if amt_lv[lv] != level_stat[lv]["amount"]:
        errors.append(f"层级{lv}金额 {amt_lv[lv]} != {level_stat[lv]['amount']}")
# 3) 完整/缺失计数、缺失字段数
n_complete = sum(1 for i in range(DET_FIRST, DET_LAST + 1)
                 if ws_v.cell(row=i, column=28).value == "完整")
n_missing = sum(1 for i in range(DET_FIRST, DET_LAST + 1)
                if ws_v.cell(row=i, column=28).value == "缺失")
if n_complete != N_COMPLETE or n_missing != N_MISSING:
    errors.append(f"完整/缺失计数 {n_complete}/{n_missing} != {N_COMPLETE}/{N_MISSING}")
sum_aa = sum(int(ws_v.cell(row=i, column=27).value or 0) for i in range(DET_FIRST, DET_LAST + 1))
if sum_aa != MISS_ITEMS:
    errors.append(f"缺失字段数合计 {sum_aa} != {MISS_ITEMS}")
# 4) 提交清单/缺失清单/跟踪表行数与金额
n_sub = sum(1 for i in range(SUB_FIRST, SUB_LAST + 1) if ws_sv.cell(row=i, column=2).value)
n_ms = sum(1 for i in range(MS_FIRST, MS_LAST + 1) if ws_mv.cell(row=i, column=2).value)
n_trk = sum(1 for i in range(TRK_FIRST, TRK_LAST + 1) if ws_tv.cell(row=i, column=2).value)
if (n_sub, n_ms, n_trk) != (N_COMPLETE, N_MISSING, N_ORDERS):
    errors.append(f"清单行数 提交{n_sub}/缺失{n_ms}/跟踪{n_trk} != {N_COMPLETE}/{N_MISSING}/{N_ORDERS}")
sum_sub = sum(D(ws_sv.cell(row=i, column=10).value or 0) for i in range(SUB_FIRST, SUB_LAST + 1))
sum_ms = sum(D(ws_mv.cell(row=i, column=5).value or 0) for i in range(MS_FIRST, MS_LAST + 1))
sum_trk = sum(D(ws_tv.cell(row=i, column=6).value or 0) for i in range(TRK_FIRST, TRK_LAST + 1))
if abs(sum_sub - SUBMIT_AMOUNT) > Decimal("0.005"):
    errors.append(f"提交清单金额 {sum_sub} != {SUBMIT_AMOUNT}")
if abs(sum_ms - MISSING_AMOUNT) > Decimal("0.005"):
    errors.append(f"缺失清单金额 {sum_ms} != {MISSING_AMOUNT}")
if abs(sum_trk - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"跟踪表金额 {sum_trk} != {TOTAL_AMOUNT}")
# 5) 路由汇总合计
if ws_rv.cell(row=RT_T, column=3).value != N_ORDERS:
    errors.append(f"路由合计行数 {ws_rv.cell(row=RT_T, column=3).value} != {N_ORDERS}")
if abs(D(ws_rv.cell(row=RT_T, column=4).value or 0) - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append("路由合计金额与总额不符")
# 6) 闭合校验全0
for i in range(CK_FIRST, CK_LAST + 1):
    v = ws_cv.cell(row=i, column=4).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
    if ws_cv.cell(row=i, column=5).value != "闭合":
        errors.append(f"闭合校验行{i}判定非闭合")
        break
# 7) 总览关键值
checks = [(4, 2, N_ORDERS), (5, 2, N_COMPLETE), (6, 2, N_MISSING),
          (8, 2, Q_T), (9, 2, Q_S), (11, 2, 0.0), (23, 2, type_stat["常规"]["count"]),
          (26, 2, min(DAYS_LIST)), (27, 2, max(DAYS_LIST))]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十二、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "batch_no": BATCH_NO,
    "base_date": BASE_DATE.isoformat(),
    "orders": N_ORDERS,
    "complete_orders": N_COMPLETE,
    "missing_orders": N_MISSING,
    "missing_items": MISS_ITEMS,
    "missing_field_count": MISS_FIELD_COUNT,
    "skus": len(SKUS),
    "suppliers": len(SUPPLIERS),
    "warehouses": len(WAREHOUSES),
    "budget_codes": len(BG_CODES),
    "evidence_items": len(EVIDENCE),
    "evidence_used": len(used_ev),
    "total_amount": float(TOTAL_AMOUNT),
    "submit_amount": float(SUBMIT_AMOUNT),
    "missing_amount": float(MISSING_AMOUNT),
    "recon_diff_total": 0.0,
    "level_stat": {k: {"count": v["count"], "amount": float(v["amount"])}
                   for k, v in level_stat.items()},
    "type_stat": {k: {"count": v["count"], "amount": float(v["amount"])}
                  for k, v in type_stat.items()},
    "code_validity": {
        "有效": sum(1 for o in ORDERS
                  if not any(f in o["miss"] or o[f] is None for f in CODE_FIELDS)
                  and o["sup"] in SUPPLIERS and o["wh"] in WAREHOUSES
                  and o["bg"] in BUDGETS and o["ev"] in EV_IDS),
        "缺编码": sum(1 for o in ORDERS
                    if any(f in o["miss"] or o[f] is None for f in CODE_FIELDS)),
        "无效": sum(1 for o in ORDERS
                  if not any(f in o["miss"] or o[f] is None for f in CODE_FIELDS)
                  and not (o["sup"] in SUPPLIERS and o["wh"] in WAREHOUSES
                           and o["bg"] in BUDGETS and o["ev"] in EV_IDS)),
    },
    "days_to_delivery": {"min": min(DAYS_LIST), "max": max(DAYS_LIST)},
    "boundary_cases": {
        "ORD-2026W48-008_amount_eq_50000_level1": True,
        "ORD-2026W48-027_amount_eq_200000_level2": True,
        "ORD-2026W48-021_dual_flag_type_promo_level3": True,
        "ORD-2026W48-014_016_urgent_small_level2": True,
        "ORD-2026W48-017_regular_large_level3": True,
        "ORD-2026W48-025_urgent_large_level3": True,
    },
    "attachments": [
        "附件01_补货订单审批任务总账.xlsx",
        "附件02_补货订单核验规范.xlsx",
        "附件03_补货订单明细台账.xlsx",
        "附件04_供应商仓库预算与依据附件主数据.xlsx",
        "附件05_审批路由类型与状态规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_补货订单审批提交底稿.xlsx",
    "assertions": {
        "orders_eq_28": N_ORDERS == 28,
        "complete_eq_20": N_COMPLETE == 20,
        "missing_eq_8": N_MISSING == 8,
        "missing_items_eq_11": MISS_ITEMS == 11,
        "all_8_field_types_covered": all(v >= 1 for v in MISS_FIELD_COUNT.values()),
        "submit_plus_missing_eq_total": q2(SUBMIT_AMOUNT + MISSING_AMOUNT) == TOTAL_AMOUNT,
        "recon_all_zero": all(o["recon"] == 0 for o in ORDERS),
        "level_counts": (level_stat["一级"]["count"], level_stat["二级"]["count"],
                         level_stat["三级"]["count"], level_stat["待补材料"]["count"]) == (8, 7, 5, 8),
        "level_amounts_sum": q2(sum(v["amount"] for v in level_stat.values())) == TOTAL_AMOUNT,
        "type_counts_sum": sum(v["count"] for v in type_stat.values()) == N_ORDERS,
        "boundary_008_l1": by_oid["ORD-2026W48-008"]["olevel"] == "一级",
        "boundary_027_l2": by_oid["ORD-2026W48-027"]["olevel"] == "二级",
        "dual_flag_promo": by_oid["ORD-2026W48-021"]["otype"] == "大促保障",
        "evidence_closure_26": len(used_ev) == 26 and sorted(used_ev) == sorted(EV_IDS),
        "detail_amount_eq_total": abs(sum_q - TOTAL_AMOUNT) <= Decimal("0.005"),
        "submit_amount_eq": abs(sum_sub - SUBMIT_AMOUNT) <= Decimal("0.005"),
        "missing_amount_eq": abs(sum_ms - MISSING_AMOUNT) <= Decimal("0.005"),
        "tracking_amount_eq_total": abs(sum_trk - TOTAL_AMOUNT) <= Decimal("0.005"),
        "closure_all_zero": all(abs(D(ws_cv.cell(row=i, column=4).value or 0)) <= Decimal("0.005")
                                for i in range(CK_FIRST, CK_LAST + 1)),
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
                cval = wsv.cell(row=cell.row, column=cell.column).value
                # 空串缓存（如缺交期行的距交期天数、缺失行提交日期）回读为None，
                # 凡 expected_cache 中显式登记 "" 的坐标也视为已注入缓存
                if cval is not None or expected_cache.get((wsx.title, cell.coordinate)) == "":
                    cached_formula_nodes += 1
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
# 禁用品牌词扫描（xlsx 内部 XML 全量）；字面量拆分避免扫描器自身命中
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐购" + "优品"]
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
TMP = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
