#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037500568768299 库存健康与清理工作流 > 计算商品库存周转（P2，meta_hit=false）
场景：棉朵BloomBaby 门店即时零售库存周转专项——上海/杭州/南京 8 家支持即时配送的
      母婴门店 × 30 个高频应急 SKU × 2026-11-01~2026-11-30 共 30 天（日粒度，7200 格），
      按门店×SKU×日期计算可售库存周转天数、日周转次数、缺货损失、效期压力与
      高峰备货覆盖，识别尿裤/奶粉应急装高周转补货不足与洗护低频 SKU 占用过高。
      与 wave91-T2（7709037494033878820 中心仓月度成本口径周转）场景区隔：
      本题是门店即时零售日粒度、可售库存口径周转，不做中心仓月度成本口径。
产出：tmp/spec.json + attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式
      与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037500568768299"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 11, 1)
PERIOD_END = date(2026, 11, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 30
AS_OF = PERIOD_END                                    # 效期剩余天数基准日=闭店盘点日
COUNT_DATE = date(2026, 11, 30)
FESTIVAL_DAY = date(2026, 11, 11)                      # 双11大促日
SPILL_DAYS = (date(2026, 11, 10), date(2026, 11, 12), date(2026, 11, 13))
NEAR_EXPIRY_DAYS = 14                                 # 剩余效期<=14天触发临期下架

# 判定阈值（附件05口径同源，公式内嵌字面量必须与此一致）
TURNOVER_FAST_MAX = Decimal("8")     # 周转天数<=8 且缺货日数>=8 判高周转补货不足
STOCKOUT_MIN_DAYS = 8                # 缺货日数下限
TURNOVER_SLOW_MIN = Decimal("40")    # 周转天数>=40 判低频占用过高
PEAK_GAP_MIN_DAYS = 8                # 高峰缺口日数>=8 判高峰备货缺口
EXPIRY_MID_RATIO = Decimal("2")      # 剩余效期<=2×周转天数 判效期压力中

# ============================================================
# 一、样式、公式缓存与通用写表工具（结构参照 P2 包 7709037458021568297）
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
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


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
# 二、门店、SKU、品类与需求模型
# ============================================================
# 门店：code, 名称, 城市, 区域, 业态, 面积㎡, 需求系数, 即时配送履约基准分钟, 线上订单占比
STORES = [
    ("MD-SH01", "棉朵BloomBaby上海静安店", "上海", "静安区", "核心商圈旗舰店", 420, 1.30, 26, 0.68),
    ("MD-SH02", "棉朵BloomBaby上海徐汇店", "上海", "徐汇区", "社区标准店", 300, 1.05, 30, 0.64),
    ("MD-SH03", "棉朵BloomBaby上海浦东店", "上海", "浦东新区", "社区标准店", 280, 1.00, 32, 0.62),
    ("MD-HZ01", "棉朵BloomBaby杭州西湖店", "杭州", "西湖区", "社区标准店", 260, 0.95, 34, 0.60),
    ("MD-HZ02", "棉朵BloomBaby杭州滨江店", "杭州", "滨江区", "社区标准店", 240, 0.90, 36, 0.58),
    ("MD-HZ03", "棉朵BloomBaby杭州拱墅店", "杭州", "拱墅区", "社区标准店", 220, 0.85, 38, 0.56),
    ("MD-NJ01", "棉朵BloomBaby南京鼓楼店", "南京", "鼓楼区", "社区标准店", 230, 0.88, 40, 0.57),
    ("MD-NJ02", "棉朵BloomBaby南京建邺店", "南京", "建邺区", "社区标准店", 200, 0.78, 44, 0.55),
]
STORE_BY_CODE = {s[0]: s for s in STORES}
STORE_CODES = [s[0] for s in STORES]

# 品类：code -> 名称, 周末系数, 双11系数, 溢出系数
CATS = {
    "DIAPER":  {"name": "纸尿裤", "weekend": 1.35, "festival": 2.30, "spill": 1.50},
    "FORMULA": {"name": "奶粉",   "weekend": 1.15, "festival": 1.90, "spill": 1.35},
    "WIPES":   {"name": "湿巾",   "weekend": 1.30, "festival": 1.80, "spill": 1.45},
    "CARE":    {"name": "洗护",   "weekend": 1.00, "festival": 1.15, "spill": 1.10},
    "FOOD":    {"name": "辅食",   "weekend": 1.20, "festival": 1.60, "spill": 1.30},
    "FEED":    {"name": "喂养",   "weekend": 1.10, "festival": 1.40, "spill": 1.20},
}
CAT_ORDER = ["DIAPER", "FORMULA", "WIPES", "CARE", "FOOD", "FEED"]
assert abs(sum(1 for _ in CAT_ORDER) - 6) == 0

# SKU：dict(code,name,cat,spec,price,cost,klass,emg,base_daily,expiry)
#   klass: A=高周转应急 / B=中周转 / C=低频；emg=应急装标记(1/0)
#   price/cost 单位：元/件；expiry 批次效期日；base_daily 店均日需求基准（件/店/日）
SKUS = [
    # ---- 纸尿裤 DIAPER（5）----
    dict(code="DB-EM01", name="棉朵BloomBaby纸尿裤应急装NB-EM-S", cat="DIAPER", spec="NB码·应急装6片",
         price=D("45.00"), cost=D("28.00"), klass="A", emg=1, base_daily=D("6.0"), expiry=date(2027, 8, 31)),
    dict(code="DB-EM02", name="棉朵BloomBaby纸尿裤应急装NB-EM-M", cat="DIAPER", spec="M码·应急装8片",
         price=D("52.00"), cost=D("33.00"), klass="A", emg=1, base_daily=D("7.5"), expiry=date(2027, 9, 15)),
    dict(code="DB-DB01", name="棉朵BloomBaby纸尿裤日用型NB-D1", cat="DIAPER", spec="S/M码日用装",
         price=D("89.00"), cost=D("56.00"), klass="A", emg=0, base_daily=D("4.5"), expiry=date(2027, 10, 31)),
    dict(code="DB-DB02", name="棉朵BloomBaby纸尿裤夜用型NB-N1", cat="DIAPER", spec="M/L码夜用装",
         price=D("99.00"), cost=D("62.00"), klass="B", emg=0, base_daily=D("3.0"), expiry=date(2027, 11, 30)),
    dict(code="DB-DB03", name="棉朵BloomBaby拉拉裤NB-T1", cat="DIAPER", spec="L/XL码拉拉裤",
         price=D("109.00"), cost=D("69.00"), klass="B", emg=0, base_daily=D("2.5"), expiry=date(2027, 12, 31)),
    # ---- 奶粉 FORMULA（5）----
    dict(code="FM-EM01", name="棉朵BloomBaby婴儿奶粉应急装FM-EM1", cat="FORMULA", spec="1段·应急装90g",
         price=D("168.00"), cost=D("105.00"), klass="A", emg=1, base_daily=D("4.0"), expiry=date(2027, 7, 31)),
    dict(code="FM-EM02", name="棉朵BloomBaby较大婴儿奶粉应急装FM-EM2", cat="FORMULA", spec="2段·应急装120g",
         price=D("198.00"), cost=D("124.00"), klass="A", emg=1, base_daily=D("3.2"), expiry=date(2027, 8, 15)),
    dict(code="FM-01", name="棉朵BloomBaby婴儿奶粉FM-150", cat="FORMULA", spec="1段·800g罐装",
         price=D("358.00"), cost=D("228.00"), klass="B", emg=0, base_daily=D("2.2"), expiry=date(2027, 10, 31)),
    dict(code="FM-02", name="棉朵BloomBaby较大婴儿奶粉FM-300", cat="FORMULA", spec="2段·800g罐装",
         price=D("398.00"), cost=D("255.00"), klass="B", emg=0, base_daily=D("1.8"), expiry=date(2027, 11, 30)),
    dict(code="FM-03", name="棉朵BloomBaby幼儿奶粉FM-600", cat="FORMULA", spec="3段·800g罐装",
         price=D("428.00"), cost=D("275.00"), klass="C", emg=0, base_daily=D("0.9"), expiry=date(2026, 12, 5)),
    # ---- 湿巾 WIPES（4）----
    dict(code="FW-80", name="棉朵BloomBaby婴儿湿巾FW-80", cat="WIPES", spec="80抽×6包",
         price=D("39.90"), cost=D("24.00"), klass="A", emg=0, base_daily=D("5.5"), expiry=date(2027, 9, 30)),
    dict(code="FW-100", name="棉朵BloomBaby特厚婴儿湿巾", cat="WIPES", spec="100抽×4包",
         price=D("59.90"), cost=D("36.00"), klass="B", emg=0, base_daily=D("2.8"), expiry=date(2027, 10, 31)),
    dict(code="FW-50", name="棉朵BloomBaby便携湿巾", cat="WIPES", spec="50抽×3包便携装",
         price=D("29.90"), cost=D("17.50"), klass="B", emg=0, base_daily=D("2.0"), expiry=date(2027, 8, 31)),
    dict(code="FW-200", name="棉朵BloomBaby喂养湿巾", cat="WIPES", spec="200抽大包装",
         price=D("45.00"), cost=D("27.00"), klass="C", emg=0, base_daily=D("0.8"), expiry=date(2026, 12, 18)),
    # ---- 洗护 CARE（6）----
    dict(code="BS-300", name="棉朵BloomBaby二类婴儿洗发沐浴露", cat="CARE", spec="300ml",
         price=D("68.00"), cost=D("41.00"), klass="C", emg=0, base_daily=D("0.7"), expiry=date(2026, 12, 10)),
    dict(code="CM-50", name="棉朵BloomBaby纸尿裤护臀膏", cat="CARE", spec="50g",
         price=D("49.00"), cost=D("29.00"), klass="C", emg=0, base_daily=D("0.6"), expiry=date(2026, 12, 8)),
    dict(code="CR-01", name="棉朵BloomBaby婴儿润肤乳", cat="CARE", spec="200ml",
         price=D("88.00"), cost=D("53.00"), klass="C", emg=0, base_daily=D("0.5"), expiry=date(2026, 12, 20)),
    dict(code="CR-02", name="棉朵BloomBaby婴儿防晒霜", cat="CARE", spec="50ml",
         price=D("79.00"), cost=D("47.00"), klass="C", emg=0, base_daily=D("0.4"), expiry=date(2027, 3, 1)),
    dict(code="CM-60", name="棉朵BloomBaby婴儿霜", cat="CARE", spec="100g",
         price=D("98.00"), cost=D("59.00"), klass="C", emg=0, base_daily=D("0.5"), expiry=date(2026, 12, 28)),
    dict(code="OR-01", name="棉朵BloomBaby婴儿口腔清洁套装", cat="CARE", spec="牙胶+清洁巾",
         price=D("59.00"), cost=D("34.00"), klass="C", emg=0, base_daily=D("0.3"), expiry=date(2026, 12, 5)),
    # ---- 辅食 FOOD（5）----
    dict(code="FD-01", name="棉朵BloomBaby婴儿米粉", cat="FOOD", spec="原味高铁米粉300g",
         price=D("46.00"), cost=D("27.00"), klass="B", emg=0, base_daily=D("1.6"), expiry=date(2027, 10, 31)),
    dict(code="FD-02", name="棉朵BloomBaby婴儿果泥", cat="FOOD", spec="苹果香蕉果泥100g×5",
         price=D("32.00"), cost=D("18.00"), klass="B", emg=0, base_daily=D("1.4"), expiry=date(2027, 9, 30)),
    dict(code="FD-03", name="棉朵BloomBaby辅食吸吸果泥", cat="FOOD", spec="吸吸果泥90g×4",
         price=D("28.00"), cost=D("15.00"), klass="B", emg=0, base_daily=D("1.2"), expiry=date(2027, 8, 31)),
    dict(code="FD-04", name="棉朵BloomBaby婴儿泡芙", cat="FOOD", spec="原味泡芙40g×6",
         price=D("42.00"), cost=D("24.00"), klass="C", emg=0, base_daily=D("0.7"), expiry=date(2026, 12, 12)),
    dict(code="FD-05", name="棉朵BloomBaby高铁米粉", cat="FOOD", spec="高铁款米粉300g",
         price=D("52.00"), cost=D("30.00"), klass="C", emg=0, base_daily=D("0.6"), expiry=date(2027, 1, 15)),
    # ---- 喂养 FEED（5）----
    dict(code="BF-150", name="棉朵BloomBaby防胀气奶瓶BF-150", cat="FEED", spec="150ml防胀气",
         price=D("129.00"), cost=D("72.00"), klass="B", emg=0, base_daily=D("1.1"), expiry=date(2027, 12, 31)),
    dict(code="SC-250", name="棉朵BloomBaby吸管杯SC-250", cat="FEED", spec="250ml吸管杯",
         price=D("89.00"), cost=D("48.00"), klass="B", emg=0, base_daily=D("1.0"), expiry=date(2027, 11, 30)),
    dict(code="CP-01", name="棉朵BloomBaby辅食机FM-02", cat="FEED", spec="一机四碗辅食机",
         price=D("399.00"), cost=D("230.00"), klass="C", emg=0, base_daily=D("0.4"), expiry=date(2027, 6, 30)),
    dict(code="NP-01", name="棉朵BloomBaby奶瓶刷套装", cat="FEED", spec="奶瓶刷+奶嘴刷",
         price=D("39.00"), cost=D("21.00"), klass="C", emg=0, base_daily=D("0.5"), expiry=date(2027, 10, 31)),
    dict(code="TE-01", name="棉朵BloomBaby恒温调奶器", cat="FEED", spec="45℃恒温调奶器",
         price=D("249.00"), cost=D("140.00"), klass="C", emg=0, base_daily=D("0.35"), expiry=date(2027, 9, 30)),
]
SKU_BY_CODE = {s["code"]: s for s in SKUS}
SKU_CODES = [s["code"] for s in SKUS]
N_STORES = len(STORES)
N_SKUS = len(SKUS)
N_CELLS = N_STORES * N_SKUS * PERIOD_DAYS
assert N_SKUS == 30 and N_STORES == 8 and N_CELLS == 7200, (N_STORES, N_SKUS, N_CELLS)
assert len({s["code"] for s in SKUS}) == 30
for s in SKUS:
    s["margin"] = s["price"] - s["cost"]
    s["expiry_left"] = (s["expiry"] - AS_OF).days
CAT_SKU_COUNT = Counter(s["cat"] for s in SKUS)
assert dict(CAT_SKU_COUNT) == {"DIAPER": 5, "FORMULA": 5, "WIPES": 4, "CARE": 6, "FOOD": 5, "FEED": 5}

# 需求等级→开业可售覆盖天数区间（店均日需求口径，含±10%抖动）
COVER_DAYS = {"A": (5.0, 7.0), "B": (16.0, 24.0), "C": (55.0, 90.0)}
KLASS_LABEL = {"A": "高周转", "B": "中周转", "C": "低频"}
EMG_LABEL = {1: "应急装", 0: "常规装"}


def day_factor(cat, d):
    """日期需求系数：周末抬升、双11大促、溢出期、月初平缓。"""
    f = 1.0
    if d.weekday() >= 5:
        f = CATS[cat]["weekend"]
    if d == FESTIVAL_DAY:
        f = CATS[cat]["festival"]
    elif d in SPILL_DAYS:
        f = CATS[cat]["spill"]
    elif d == date(2026, 11, 10):
        f = max(f, D("1.15"))
    return D(str(f))


# ============================================================
# 三、SKU 小时需求分布与峰值时段占比（附件04同源）
# ============================================================
HOUR_BASE = [0.5, 0.4, 0.3, 0.3, 0.4, 0.9, 1.8, 3.0, 4.0, 3.8, 3.4, 3.2,
             3.0, 3.2, 3.4, 3.6, 4.0, 6.5, 9.5, 10.0, 9.0, 7.0, 4.2, 2.0]


def hourly_profile(seed, peak_shift=0):
    """生成24小时需求占比（合计=1），返回 (shares[24], peak3h_share, peak_window)。"""
    rng = random.Random(seed)
    vals = []
    for h in range(24):
        j = rng.uniform(0.86, 1.14)
        vals.append(HOUR_BASE[(h + peak_shift) % 24] * j)
    tot = sum(vals)
    shares = [v / tot for v in vals]
    best_i, best_v = 0, -1.0
    for i in range(22):
        s3 = sum(shares[i:i + 3])
        if s3 > best_v:
            best_v, best_i = s3, i
    peak_window = f"{best_i:02d}:00-{best_i + 3:02d}:00"
    return shares, best_v, peak_window


SKU_HOURLY = {}
for ki, sku in enumerate(SKUS):
    shares, p3, pwin = hourly_profile(880000 + ki * 131)
    SKU_HOURLY[sku["code"]] = dict(shares=shares, peak3=p3, window=pwin)
    sku["peak3"] = D(str(round(p3, 6)))

# ============================================================
# 四、开业库存、调拨事件与临期下架事件生成
# ============================================================
# 开业可售库存 = 店均日需求基准 × 门店需求系数 × 覆盖天数抽样 × 抖动
opening_stock = {}
for si, st in enumerate(STORES):
    for ki, sku in enumerate(SKUS):
        lo, hi = COVER_DAYS[sku["klass"]]
        rng = random.Random(660000 + si * 1000 + ki * 17)
        cov = rng.uniform(lo, hi)
        op = int(round(float(sku["base_daily"]) * st[6] * cov * rng.uniform(0.92, 1.08)))
        opening_stock[(si, ki)] = max(op, 3)

# ---- 调拨事件：A类应急SKU中高因素店→低因素店补货式调拨；B/C类零星调拨 ----
# 每个事件: (sender_si, receiver_si, sku_idx, day_idx, planned_qty)
transfer_events = []
trng = random.Random(77090375)
used_pair_day = set()


def add_transfer(s_si, r_si, ki, d_idx, qty):
    key = (s_si, r_si, ki, d_idx)
    if s_si == r_si:
        return False
    if (s_si, ki, d_idx) in used_pair_day or (r_si, ki, d_idx) in used_pair_day:
        return False
    used_pair_day.add((s_si, ki, d_idx))
    used_pair_day.add((r_si, ki, d_idx))
    transfer_events.append(dict(sender=s_si, receiver=r_si, sku=ki, day=d_idx, qty=qty))
    return True


# 高需求系数门店作为调出方（库存相对充裕），低系数门店作为受入方
sender_pool = sorted(range(N_STORES), key=lambda i: -STORES[i][6])[:4]
receiver_pool = sorted(range(N_STORES), key=lambda i: STORES[i][6])[:4]
# A类 SKU：每个 5 次调拨，日期分布在 11-03~11-20（大促前后补货窗口）
for ki, sku in enumerate(SKUS):
    if sku["klass"] != "A":
        continue
    for _ in range(5):
        for _try in range(30):
            s_si = trng.choice(sender_pool)
            r_si = trng.choice(receiver_pool)
            d_idx = trng.randint(1, 9)
            qty = trng.randint(6, 18)
            if add_transfer(s_si, r_si, ki, d_idx, qty):
                break
# B类 SKU：每个 1~2 次调拨
for ki, sku in enumerate(SKUS):
    if sku["klass"] != "B":
        continue
    for _ in range(trng.randint(1, 2)):
        for _try in range(30):
            s_si = trng.choice(range(N_STORES))
            r_si = trng.choice(range(N_STORES))
            d_idx = trng.randint(1, 20)
            qty = trng.randint(2, 10)
            if add_transfer(s_si, r_si, ki, d_idx, qty):
                break
# C类 SKU：每个 1 次调拨（慢销品再分配）
for ki, sku in enumerate(SKUS):
    if sku["klass"] != "C":
        continue
    for _try in range(30):
        s_si = trng.choice(range(N_STORES))
        r_si = trng.choice(range(N_STORES))
        d_idx = trng.randint(3, 24)
        qty = trng.randint(1, 6)
        if add_transfer(s_si, r_si, ki, d_idx, qty):
            break

# ---- 临期下架：效期-14天 落在核算期内的 SKU，全门店同日全额下架剩余可售 ----
delist_day = {}   # (si,ki) -> d_idx ; delist=ALL（期初+调入-调出全部可售）
delist_skus = []
for ki, sku in enumerate(SKUS):
    dd = sku["expiry"] - timedelta(days=NEAR_EXPIRY_DAYS)
    if PERIOD_START <= dd <= PERIOD_END:
        d_idx = (dd - PERIOD_START).days
        delist_skus.append((sku["code"], dd.isoformat(), d_idx))
        for si in range(N_STORES):
            delist_day[(si, ki)] = d_idx
assert delist_skus, "无临期下架SKU"
print("transfer events planned:", len(transfer_events), "| delist skus:", delist_skus)

# ============================================================
# 五、日粒度库存流量仿真（两阶段：先无调拨估算可行量，再带调拨定稿）
# 日内口径：期初可售 = 上一日期末（首日=开业库存）；
#   期末可售 = 期初 + 调入 + 取消回补 - 线上订单扣减 - POS销售 - 调出 - 临期下架；
#   当日动销量 = 线上订单扣减 + POS销售 - 取消回补（净售出件数）；
#   动销优先满足线上订单（即时配送履约承诺），剩余额度给POS；
#   临期下架于当日营业前执行，当日该SKU不再产生动销。
# ============================================================
def simulate(si, ki, tin_map, tout_map):
    """仿真单门店×SKU 30 天台账。tin_map/tout_map 键 (si,ki,d_idx)。"""
    st = STORES[si]
    sku = SKUS[ki]
    rng = random.Random(770903000 + si * 100003 + ki * 37)
    opening = opening_stock[(si, ki)]
    rows = []
    closing = opening
    online_prev = 0
    demand_pool = 0.0   # 需求累计器：低频SKU小数需求逐日累积进位，保证月均需求无偏
    dk = delist_day.get((si, ki))
    for d in range(PERIOD_DAYS):
        dt = PERIOD_START + timedelta(days=d)
        df = day_factor(sku["cat"], dt)
        demand_pool += (float(sku["base_daily"]) * st[6] * float(df)
                        * rng.uniform(0.88, 1.15))
        intent = int(demand_pool)
        demand_pool -= intent
        tin = tin_map.get((si, ki, d), 0)
        tout = tout_map.get((si, ki, d), 0)
        if dk == d:
            # 临期下架=期初+调入-调出的全部可售库存（营业前执行）
            delist = max(0, closing + tin - tout)
        else:
            delist = 0
        capacity = max(0, closing + tin - tout - delist)
        demand_online = int(round(intent * st[8]))
        demand_pos = intent - demand_online
        online = min(demand_online, capacity)
        pos = min(demand_pos, capacity - online)
        sales = online + pos
        cancel = int(round(online_prev * rng.uniform(0.02, 0.06))) if d > 0 else 0
        new_closing = closing + tin + cancel - tout - delist - online - pos
        assert new_closing >= 0, f"负库存 {st[0]} {sku['code']} d{d}: {new_closing}"
        rows.append(dict(
            si=si, ki=ki, d=d, date=dt, opening=closing, tin=tin, tout=tout,
            delist=delist, cancel=cancel, online=online, pos=pos, sales=sales,
            intent=intent, closing=new_closing,
        ))
        online_prev = online
        closing = new_closing
    return rows


# ---- 阶段1：无调拨仿真，取得各对各日期初可售（调拨可行量估计）----
base_opening = {}
for si in range(N_STORES):
    for ki in range(N_SKUS):
        for r in simulate(si, ki, {}, {}):
            base_opening[(si, ki, r["d"])] = r["opening"]

# ---- 调拨量定稿：调出量 <= 期初可售//3（保守，保证动销与后续日可行），配对调入同额 ----
final_events = []
dropped = 0
for ev in transfer_events:
    s_si, r_si, ki, d_idx = ev["sender"], ev["receiver"], ev["sku"], ev["day"]
    # 临期下架日禁止调拨（下架口径=全部可售，避免口径冲突）
    if delist_day.get((s_si, ki)) == d_idx or delist_day.get((r_si, ki)) == d_idx:
        dropped += 1
        continue
    avail = base_opening.get((s_si, ki, d_idx), 0)
    qty = min(ev["qty"], max(0, avail // 3))
    if qty <= 0:
        dropped += 1
        continue
    final_events.append(dict(sender=s_si, receiver=r_si, sku=ki, day=d_idx, qty=qty))

tin_map, tout_map = {}, {}
for ev in final_events:
    tout_map[(ev["sender"], ev["sku"], ev["day"])] = ev["qty"]
    tin_map[(ev["receiver"], ev["sku"], ev["day"])] = ev["qty"]
print("transfer events final:", len(final_events), "| dropped:", dropped)

# ---- 阶段2：带调拨全量仿真 ----
ledger = []          # 7200 行 dict，按 (si,ki,d) 序
pair_rows = {}       # (si,ki) -> rows
for si in range(N_STORES):
    for ki in range(N_SKUS):
        rows = simulate(si, ki, tin_map, tout_map)
        pair_rows[(si, ki)] = rows
        ledger.extend(rows)
assert len(ledger) == N_CELLS

# 台账排序断言：门店→SKU→日期
for i, r in enumerate(ledger):
    assert r["si"] == i // (N_SKUS * PERIOD_DAYS)
    assert r["ki"] == (i // PERIOD_DAYS) % N_SKUS
    assert r["d"] == i % PERIOD_DAYS

# 调拨配对闭合：每SKU 调出合计=调入合计
sku_tout = Counter()
sku_tin = Counter()
for ev in final_events:
    sku_tout[SKUS[ev["sku"]]["code"]] += ev["qty"]
    sku_tin[SKUS[ev["sku"]]["code"]] += ev["qty"]
assert sku_tout == sku_tin
TOTAL_TOUT = sum(sku_tout.values())
assert TOTAL_TOUT > 0

# ============================================================
# 六、门店×SKU 指标实算（与交付物公式同口径的 Python 镜像）
# ============================================================
def pair_metrics(rows):
    """单门店×SKU 30天指标。返回 dict。"""
    # 当日动销量 = online + pos - cancel（净售出）
    moves = [r["online"] + r["pos"] - r["cancel"] for r in rows]
    Q = sum(moves)
    sum_open = sum(r["opening"] for r in rows)
    sum_close = sum(r["closing"] for r in rows)
    avg_inv = D(sum_open + sum_close) / D(60)
    n_so = 0
    so_sales = 0
    gap_days = 0
    delist_total = 0
    for r, mv in zip(rows, moves):
        stockout = (r["closing"] == 0) and (mv > 0 or r["opening"] == 0)
        if stockout:
            n_so += 1
            so_sales += mv
        # 峰值缺口：期初可售<=0 或 期初 < 当日动销×峰值时段占比
        sku = SKUS[r["ki"]]
        peak_need = D(mv) * sku["peak3"]
        if not (r["opening"] > 0 and D(r["opening"]) >= peak_need):
            gap_days += 1
        delist_total += r["delist"]
    if n_so == 0:
        unmet = D("0")
        avg_normal = D("0")
    else:
        denom = max(PERIOD_DAYS - n_so, 1)
        avg_normal = D(Q - so_sales) / D(denom)
        unmet = max(D("0"), D(n_so) * avg_normal - D(so_sales))
    return dict(
        Q=Q, sum_open=sum_open, sum_close=sum_close, avg_inv=avg_inv,
        turnover_days=(q4(avg_inv * D(PERIOD_DAYS) / D(Q)) if Q > 0 else D("0")),
        daily_turn=(q6(D(Q) / D(PERIOD_DAYS) / avg_inv) if avg_inv > 0 else 0.0),
        n_so=n_so, so_sales=so_sales, unmet=unmet,
        gap_days=gap_days, delist_total=delist_total,
        end_stock=rows[-1]["closing"],
    )


pair_stats = {}
for si in range(N_STORES):
    for ki in range(N_SKUS):
        pair_stats[(si, ki)] = pair_metrics(pair_rows[(si, ki)])

# 全局断言：动销>0、缺货日<30、期末=盘点（盘点数稍后按期末回填）
min_Q = min(p["Q"] for p in pair_stats.values())
max_so = max(p["n_so"] for p in pair_stats.values())
assert min_Q > 0, f"存在零动销门店×SKU: min_Q={min_Q}"
assert max_so < PERIOD_DAYS, f"存在全月缺货对: max_so={max_so}"

TOTAL_Q = sum(p["Q"] for p in pair_stats.values())
TOTAL_UNMET = q2(sum(p["unmet"] for p in pair_stats.values()))
TOTAL_LOSS = q2(sum(p["unmet"] * SKUS[ki]["margin"]
                   for (si, ki), p in pair_stats.items()))
TOTAL_SALES_AMT = q2(sum(p["Q"] * SKUS[ki]["price"]
                         for (si, ki), p in pair_stats.items()))
TOTAL_AVG_INV = q2(sum(p["avg_inv"] for p in pair_stats.values()))
TOTAL_GAP_DAYS = sum(p["gap_days"] for p in pair_stats.values())
TOTAL_DELIST = sum(p["delist_total"] for p in pair_stats.values())
TOTAL_SO_DAYS = sum(p["n_so"] for p in pair_stats.values())
GRAND_TURNOVER = q4(TOTAL_AVG_INV * D(PERIOD_DAYS) / D(TOTAL_Q))

print("cells:", N_CELLS, "| total moves:", TOTAL_Q,
      "| stockout days:", TOTAL_SO_DAYS, "| unmet:", TOTAL_UNMET,
      "| loss:", TOTAL_LOSS, "| sales amt:", TOTAL_SALES_AMT)
print("grand turnover days:", GRAND_TURNOVER, "| gap days:", TOTAL_GAP_DAYS,
      "| delist qty:", TOTAL_DELIST, "| transfers:", TOTAL_TOUT)

# 门店×日 动销合计（附件04小时销量分摊基数）与门店×日 线上动销合计（履约单量基数）
store_day_moves = defaultdict(int)
store_day_online = defaultdict(int)
for r in ledger:
    store_day_moves[(r["si"], r["d"])] += r["online"] + r["pos"] - r["cancel"]
    store_day_online[(r["si"], r["d"])] += r["online"]

# ============================================================
# 七、附件01 门店即时零售周转任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店清单"
store_rows = []
for s in STORES:
    store_rows.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8],
                       "支持即时配送", "纳入本期周转测算"])
write_table(ws, 1, ["门店编码", "门店名称", "所在城市", "所在区域", "门店业态", "经营面积㎡",
                    "门店需求系数", "履约基准分钟", "线上订单占比", "配送模式", "测算状态"],
            store_rows,
            fmts={6: "0.00", 7: INT_FMT, 8: "0.00", 9: INT_FMT},
            widths=[10, 30, 8, 10, 16, 10, 12, 12, 12, 14, 14],
            title=f"{ENTITY} · 附件01 门店即时零售周转测算门店清单（{N_STORES}家）",
            notes=["口径：本期测算期间为2026-11-01至2026-11-30共30天（含首尾）；全部门店均支持门店直发即时配送，"
                   "线上订单由门店可售库存履约，POS为门店到店销售。"])
ws2 = wb.create_sheet("周转任务")
task_rows = [
    ["测算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，日粒度）",
     "测算粒度", f"门店×SKU×日期 = {N_STORES}×{N_SKUS}×{PERIOD_DAYS} = {N_CELLS} 格"],
    ["测算对象", f"{N_STORES}家即时配送门店 × {N_SKUS}个高频应急SKU（{len(CAT_ORDER)}个品类）",
     "可售库存口径", "期末可售=期初+调入+取消回补-线上订单-POS-调出-临期下架，恒>=0"],
    ["盘点基准日", COUNT_DATE.isoformat(), "开业基准日", PERIOD_START.isoformat()],
    ["核心指标", "可售库存周转天数/日周转次数/缺货损失/效期压力/高峰备货覆盖",
     "识别目标", "尿裤/奶粉应急装高周转补货不足；洗护低频SKU占用过高"],
    ["数据来源", "附件02门店与SKU主数据；附件03日粒度库存流量与开盘点台账；"
     "附件04小时级销量与履约时长；附件05周转指标口径与异常判定规范",
     "边界说明", "本专项为门店即时零售日粒度可售库存口径，不含中心仓月度成本口径周转"],
    ["复核节点", "门店库存员每日盘点→区部周度复核→商品中心月度终审",
     "责任部门", "商品中心库存管理组牵头，门店运营部配合"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 70, 14, 60],
            title=f"{ENTITY} · 附件01 门店即时零售库存周转测算任务总账",
            notes=["口径：本附件只提供测算范围、粒度与任务安排；指标口径与判定阈值见附件05，"
                   "输入数据见附件02/03/04。"])
wb.save(os.path.join(ATT, "附件01_门店即时零售周转任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 门店与SKU主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店主数据"
md_rows = []
for s in STORES:
    md_rows.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8],
                    "门店直发", "30分钟内达"])
write_table(ws, 1, ["门店编码", "门店名称", "所在城市", "所在区域", "门店业态", "经营面积㎡",
                    "需求系数", "履约基准分钟", "线上订单占比", "履约模式", "时效承诺"], md_rows,
            fmts={6: "0.00", 7: INT_FMT, 8: "0.00", 9: INT_FMT},
            widths=[10, 30, 8, 10, 16, 10, 12, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件02 门店主数据（{N_STORES}家即时配送门店）",
            notes=["口径：需求系数为门店相对全店均值的销量权重；线上订单占比为即时配送订单占当日动销比例；"
                   "履约基准分钟为非高峰时段平均履约时长。"])
ws2 = wb.create_sheet("SKU主数据")
sku_rows = []
for s in SKUS:
    sku_rows.append([s["code"], s["name"], CATS[s["cat"]]["name"], s["spec"],
                     s["price"], s["cost"], s["margin"], EMG_LABEL[s["emg"]],
                     KLASS_LABEL[s["klass"]], s["base_daily"], s["expiry"],
                     s["expiry_left"], s["peak3"], s["emg"]])
write_table(ws2, 1, ["SKU编码", "SKU名称", "品类", "规格", "零售价元", "进货成本元",
                     "单位毛利额", "装型", "需求等级", "店均日需求基准件",
                     "批次效期日", "剩余效期天数", "峰值时段占比", "应急装标记"], sku_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 10: "0.00", 11: DATE_FMT,
                  12: INT_FMT, 13: RATIO6_FMT, 14: INT_FMT},
            widths=[10, 34, 8, 16, 11, 11, 11, 8, 8, 14, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件02 SKU主数据（{N_SKUS}个高频应急SKU，{len(CAT_ORDER)}品类）",
            notes=["口径：剩余效期天数=批次效期日-2026-11-30（闭店盘点日）；峰值时段占比=该SKU小时需求分布中"
                   "连续3小时最高窗口占全天需求比例，详见附件04「SKU小时需求分布」；临期下架阈值=剩余效期<=14天。"])
ws3 = wb.create_sheet("需求等级说明")
cls_rows = [
    ["A 高周转", "店均日需求>=3件，开业可售覆盖约5~7天", "尿裤/奶粉应急装、头部湿巾与日用纸尿裤",
     "周转快、易断货，是补货不足识别重点"],
    ["B 中周转", "店均日需求约1~3件，开业可售覆盖约16~24天", "常规装纸尿裤、奶粉、湿巾、辅食、喂养主力SKU",
     "周转适中，需关注月末是否出现断货"],
    ["C 低频", "店均日需求<1件，开业可售覆盖约55~90天", "洗护全品类、低频辅食与喂养配件",
     "动销慢、库存占用高，是效期压力与占用过高识别重点"],
]
write_table(ws3, 1, ["需求等级", "需求与覆盖特征", "代表SKU", "管理关注点"], cls_rows,
            widths=[12, 46, 40, 40],
            title=f"{ENTITY} · 附件02 SKU需求等级划分说明",
            notes=["口径：需求等级按店均日需求基准与开业可售覆盖天数双维度划分，覆盖天数为开业库存可支撑的平均日动销天数。"])
wb.save(os.path.join(ATT, "附件02_门店与SKU主数据.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 日粒度库存流量与开盘点台账（7200行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "日粒度库存流量台账"
daily_rows = []
for r in ledger:
    daily_rows.append([STORES[r["si"]][0], SKUS[r["ki"]]["code"], SKUS[r["ki"]]["cat"],
                       r["date"], r["online"], r["pos"], r["cancel"],
                       r["tin"], r["tout"], r["delist"]])
write_table(ws, 1,
            ["门店编码", "SKU编码", "品类", "日期", "线上订单扣减", "POS销售",
             "取消回补", "调入量", "调出量", "临期下架量"], daily_rows,
            fmts={4: DATE_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
                  8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[10, 10, 8, 12, 12, 10, 10, 9, 9, 11],
            title=f"{ENTITY} · 附件03 门店×SKU×日期库存流量台账（{N_CELLS}行=8店×30SKU×30天）",
            notes=["口径：线上订单扣减=即时配送订单从门店可售库存履约的件数；POS销售=门店到店售出件数；"
                   "取消回补=前一日线上订单取消退回的件数；调入/调出=门店间调拨（同SKU同日同额配对）；"
                   "临期下架=剩余效期<=14天批次在营业前全额下架的件数。期初/期末可售库存由开业库存与本表流量推算，"
                   "闭店盘点数见「开业与盘点库存」表。"])
ws2 = wb.create_sheet("开业与盘点库存")
op_rows = []
for si in range(N_STORES):
    for ki in range(N_SKUS):
        p = pair_stats[(si, ki)]
        op_rows.append([STORES[si][0], STORES[si][1], SKUS[ki]["code"], SKUS[ki]["name"],
                        SKUS[ki]["cat"], opening_stock[(si, ki)], p["end_stock"]])
write_table(ws2, 1, ["门店编码", "门店名称", "SKU编码", "SKU名称", "品类",
                     "开业可售库存(2026-11-01)", "闭店盘点可售库存(2026-11-30)"], op_rows,
            fmts={6: INT_FMT, 7: INT_FMT},
            widths=[10, 28, 10, 32, 8, 20, 20],
            title=f"{ENTITY} · 附件03 门店×SKU 开业与闭店盘点库存（{N_STORES * N_SKUS}对）",
            notes=["口径：开业可售库存为2026-11-01营业开始时点各门店各SKU可售件数；"
                   "闭店盘点可售库存为2026-11-30闭店盘点实盘数，应与台账推算期末一致，差异须为0。"])
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["门店编码/SKU编码", "门店与商品唯一标识，与附件02主数据一致"],
    ["品类", "商品中心标准品类口径：纸尿裤/奶粉/湿巾/洗护/辅食/喂养"],
    ["日期", "自然日，2026-11-01至2026-11-30共30天，含首尾"],
    ["线上订单扣减", "当日即时配送线上订单从可售库存履约的件数（扣减项）"],
    ["POS销售", "当日门店到店POS销售件数（扣减项）"],
    ["取消回补", "前一日线上订单取消后退回可售库存的件数（回补项，当日生效）"],
    ["调入量/调出量", "门店间调拨件数；同一SKU同一日调出方与受入方同额配对，合计必须相等"],
    ["临期下架量", "剩余效期<=14天批次营业前全额下架件数；下架后不再计入可售库存"],
    ["期初可售库存", "推算值=上一日期末可售库存，首日=开业可售库存"],
    ["期末可售库存", "推算值=期初+调入+取消回补-线上订单-POS-调出-临期下架，恒>=0"],
    ["当日动销量", "净售出=线上订单扣减+POS销售-取消回补"],
    ["闭店盘点可售库存", "2026-11-30实盘数，为期末可售库存的核对基准"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件03 日粒度库存流量台账字段口径")
wb.save(os.path.join(ATT, "附件03_日粒度库存流量与开盘点台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 小时级销量与履约时长
# ============================================================
# 门店小时需求分布（每店一套，晚高峰）
STORE_HOURLY = {}
for si, st in enumerate(STORES):
    shares, p3, pwin = hourly_profile(550000 + si * 733, peak_shift=si % 3)
    STORE_HOURLY[si] = dict(shares=shares, peak3=p3, window=pwin)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店日小时销量"
hour_headers = [f"{h:02d}时" for h in range(24)]
heads = ["门店编码", "门店名称", "日期"] + hour_headers + ["日销量合计", "峰值3h销量", "峰值小时", "峰值时段"]
hr_rows = []
for si in range(N_STORES):
    shares = STORE_HOURLY[si]["shares"]
    for d in range(PERIOD_DAYS):
        dt = PERIOD_START + timedelta(days=d)
        total = store_day_moves[(si, d)]
        assert total >= 0
        if total == 0:
            hourly = [0] * 24
        else:
            raw = [total * s for s in shares]
            base_h = [int(x) for x in raw]
            rem = total - sum(base_h)
            frac_order = sorted(range(24), key=lambda h: raw[h] - base_h[h], reverse=True)
            for h in frac_order[:rem]:
                base_h[h] += 1
            hourly = base_h
            assert sum(hourly) == total
        best3 = max(sum(hourly[i:i + 3]) for i in range(22))
        peak_h = max(range(24), key=lambda h: hourly[h])
        hr_rows.append([STORES[si][0], STORES[si][1], dt] + hourly +
                       [total, best3, f"{peak_h:02d}时", STORE_HOURLY[si]["window"]])
fmts_h = {3 + h: INT_FMT for h in range(24)}
fmts_h[3 + 24] = INT_FMT
fmts_h[3 + 25] = INT_FMT
fmts_h[3] = DATE_FMT
write_table(ws, 1, heads, hr_rows,
            fmts=fmts_h, widths=[10, 26, 12] + [6] * 24 + [10, 11, 9, 13],
            title=f"{ENTITY} · 附件04 门店×日小时级销量（{N_STORES * PERIOD_DAYS}行×24小时）",
            notes=["口径：小时销量为当日该店全部SKU净售出件数按小时分布；日销量合计=附件03当日动销合计，"
                   "两表必须勾稽一致；峰值3h销量=连续3小时最高窗口销量；峰值时段为门店整体晚高峰窗口。"])
ws2 = wb.create_sheet("SKU小时需求分布")
sku_h_rows = []
for s in SKUS:
    h = SKU_HOURLY[s["code"]]
    sku_h_rows.append([s["code"], s["name"], CATS[s["cat"]]["name"]] +
                      [round(x, 6) for x in h["shares"]] +
                      [h["peak3"], h["window"]])
fmts_s = {4 + h: RATIO6_FMT for h in range(24)}
fmts_s[4 + 24] = RATIO6_FMT
write_table(ws2, 1, ["SKU编码", "SKU名称", "品类"] + hour_headers + ["峰值3h占比", "峰值时段"],
            sku_h_rows, fmts=fmts_s,
            widths=[10, 32, 8] + [7] * 24 + [11, 13],
            title=f"{ENTITY} · 附件04 SKU小时需求分布（{N_SKUS}个SKU，晚高峰型）",
            notes=["口径：各小时占比合计=1.000000；峰值3h占比=连续3小时最高窗口占比，"
                   "与附件02「峰值时段占比」一致；用于高峰备货覆盖测算的峰值需求估计。"])
ws3 = wb.create_sheet("门店履约时长")
ful_rows = []
frng = random.Random(990011)
for si in range(N_STORES):
    st = STORES[si]
    base_orders = max(1.0, float(store_day_online[(si, 0)]) / 1.7)
    for d in range(PERIOD_DAYS):
        dt = PERIOD_START + timedelta(days=d)
        online_units = store_day_online[(si, d)]
        orders = max(1, int(round(online_units / 1.7)))
        load = orders / base_orders if base_orders else 1.0
        avg_min = int(round(st[7] + 14 * (load - 1.0) + frng.uniform(-3, 3)))
        avg_min = max(15, min(95, avg_min))
        p90 = int(round(avg_min * frng.uniform(1.4, 1.8)))
        ful_rows.append([st[0], st[1], dt, orders, avg_min, p90])
write_table(ws3, 1, ["门店编码", "门店名称", "日期", "即时配送订单量(单)",
                     "平均履约时长(分钟)", "P90履约时长(分钟)"], ful_rows,
            fmts={3: DATE_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[10, 26, 12, 18, 18, 18],
            title=f"{ENTITY} · 附件04 门店×日即时配送履约时长（{N_STORES * PERIOD_DAYS}行）",
            notes=["口径：订单量按线上订单件数÷1.7件/单估算；履约时长随订单负载上升，"
                   "双11（11-11~11-13）高峰日履约时长显著拉长；P90为当日90分位履约时长。"])
ws4 = wb.create_sheet("口径说明")
cal_rows = [
    ["小时销量粒度", "门店×自然日×24小时，件数口径；与附件03当日动销合计勾稽一致"],
    ["SKU小时分布", "各SKU自身需求的24小时占比模板，反映婴幼儿用品晚高峰购买习惯"],
    ["峰值时段占比", "连续3小时最高窗口占比，用于把日动销折算为峰值时段需求"],
    ["履约时长", "即时配送订单从支付到送达的分钟数；高峰负载上升时履约时长拉长"],
    ["数据用途", "高峰备货覆盖判定（期初可售是否覆盖峰值时段需求）与高峰履约风险分析"],
]
write_table(ws4, 1, ["项目", "口径说明"], cal_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 小时级销量与履约时长口径说明")
wb.save(os.path.join(ATT, "附件04_小时级销量与履约时长.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 周转指标口径与异常判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "周转指标口径"
calc_rows = [
    ["可售库存口径", "期末可售=期初可售+调入+取消回补-线上订单扣减-POS销售-调出-临期下架；期初=上一日期末，首日期初=开业可售库存"],
    ["当日动销量", "当日动销量=线上订单扣减+POS销售-取消回补（净售出件数）"],
    ["月均可售库存", "月均可售库存=（全部日期期初可售库存合计+期末可售库存合计）÷60，即逐日（期初+期末）/2的平均"],
    ["月动销量", "月动销量=30天当日动销量合计"],
    ["周转天数", "周转天数=月均可售库存÷日均动销量=月均可售库存×30÷月动销量；月动销量=0时记0并单独标注"],
    ["日周转次数", "日周转次数=日均动销量÷月均可售库存=月动销量÷（30×月均可售库存）"],
    ["缺货日", "期末可售库存=0且（当日动销量>0或期初可售库存=0）的自然日；按日末口径判定"],
    ["非缺货日均销", "（月动销量-缺货日动销合计）÷（30-缺货日数）；缺货日数=30时取月动销量÷30"],
    ["估算缺货量", "max(0, 缺货日数×非缺货日均销-缺货日动销合计)；不含大促峰值修正，属保守下限估计"],
    ["缺货损失额", "估算缺货量×（零售价-进货成本单位毛利额），ROUND_HALF_UP保留2位"],
    ["缺货损失占比", "缺货损失额÷（月动销量×零售价）"],
    ["效期压力", "剩余效期天数<=周转天数判高；<=2×周转天数判中；其余判低；剩余效期<0判已过期"],
    ["临期下架", "批次剩余效期<=14天时，该店该SKU营业前剩余可售库存全额下架"],
]
write_table(ws, 1, ["指标/口径", "计算规则"], calc_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件05 周转指标与可售库存口径",
            notes=["口径：周转天数越小周转越快；日周转次数=周转天数倒数关系的日粒度表达；"
                   "所有金额ROUND_HALF_UP，比例保留6位小数。"])
ws2 = wb.create_sheet("高峰备货覆盖口径")
pk_rows = [
    ["峰值时段", "该SKU小时需求分布中连续3小时销量最高的窗口（见附件04 SKU小时需求分布）"],
    ["峰值需求估计", "当日动销量×峰值时段占比（峰值时段占比见附件02 SKU主数据）"],
    ["高峰缺口日", "期初可售库存<=0，或期初可售库存<峰值需求估计的自然日"],
    ["高峰覆盖率", "1-高峰缺口日数÷30；覆盖率越低峰值时段越可能断货"],
    ["履约关联", "高峰缺口日叠加履约时长拉长（附件04）提示即时配送履约风险加剧"],
]
write_table(ws2, 1, ["项目", "口径说明"], pk_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件05 高峰备货覆盖测算口径")
ws3 = wb.create_sheet("异常判定阈值")
ex_rows = [
    ["高周转补货不足（门店×SKU）", f"周转天数<={TURNOVER_FAST_MAX}且缺货日数>={STOCKOUT_MIN_DAYS}",
     "高周转SKU在多店断货，补货（调拨）节奏跟不上动销，优先补货与调拨倾斜"],
    ["高周转补货不足（SKU级）", f"SKU周转天数<={TURNOVER_FAST_MAX}且缺货门店数>={STOCKOUT_MIN_DAYS // 2}",
     "全渠道口径确认该SKU系统性缺货，启动供应链补货与安全库存重估"],
    ["低频占用过高", f"周转天数>={TURNOVER_SLOW_MIN}",
     "低频SKU占用资金与货架长期不动销，建议清货、调拨或退出评估"],
    ["效期风险", "效期压力=高，或当月发生临期下架", "临期批次占用与报损风险，推进临期调价/下架/退换"],
    ["高峰备货缺口", f"高峰缺口日数>={PEAK_GAP_MIN_DAYS}",
     "峰值时段库存不足，高峰前补货或收缩线上履约范围"],
    ["恰压线口径", "判定阈值为闭区间边界，恰等于阈值按达标低档处理（<=判高周转侧、>=判占用侧按各自规则）",
     "边界值不重复计入两档"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[24, 70, 60],
            title=f"{ENTITY} · 附件05 周转异常判定阈值与处置建议",
            notes=["口径：门店×SKU判定在「门店SKU周转汇总」层执行；SKU级判定在「SKU维度周转分析」层执行；"
                   "效期压力与高峰缺口为辅助判定维度。"])
ws4 = wb.create_sheet("归集闭合校验口径")
cl_rows = [
    ["粒度闭合", "日粒度台账行数=门店数×SKU数×30=7200；门店×SKU汇总对数=240；SKU数=30；品类数=6；门店数=8"],
    ["动销闭合", "日粒度动销合计=门店×SKU汇总月动销量合计=SKU层合计=品类层合计=门店层合计，差异=0"],
    ["缺货闭合", "缺货日数合计、缺货日动销合计、估算缺货量合计、缺货损失额合计逐层一致，差异=0"],
    ["调拨闭合", "全月调入合计=调出合计（按SKU与全店两个口径），差异=0"],
    ["下架闭合", "临期下架合计逐层一致，且只出现在临期下架日（效期-14天）"],
    ["盘点闭合", "门店×SKU期末可售库存合计=盘点可售库存合计；逐对盘点差异全部=0"],
    ["库存非负", "全部7200个日粒度格期末可售库存>=0"],
    ["容差", "计数类差异必须=0；金额差异容差0.005元（ROUND_HALF_UP后须为0.00）"],
]
write_table(ws4, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
wb.save(os.path.join(ATT, "附件05_周转指标口径与异常判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：门店即时零售库存周转测算底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "周转测算结论总览"
ws_det = wb.create_sheet("门店SKU日粒度台账")
ws_agg = wb.create_sheet("门店SKU周转汇总")
ws_sku = wb.create_sheet("SKU维度周转分析")
ws_cat = wb.create_sheet("品类维度周转分析")
ws_str = wb.create_sheet("门店维度周转分析")
ws_exc = wb.create_sheet("异常识别清单")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("周转测算报告与建议")

DET = "'门店SKU日粒度台账'"
AGG = "'门店SKU周转汇总'"
SKU = "'SKU维度周转分析'"
CAT = "'品类维度周转分析'"
STR = "'门店维度周转分析'"
D_FIRST, D_LAST = 4, 4 + N_CELLS - 1                    # 4..7203
A_FIRST, A_LAST = 4, 4 + N_STORES * N_SKUS - 1          # 4..243
K_FIRST, K_LAST = 4, 4 + N_SKUS - 1                     # 4..33
C_FIRST, C_LAST = 4, 4 + len(CAT_ORDER) - 1             # 4..9
S_FIRST, S_LAST = 4, 4 + N_STORES - 1                   # 4..11
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RA = lambda col: f"{AGG}!${col}${A_FIRST}:${col}${A_LAST}"
RK = lambda col: f"{SKU}!${col}${K_FIRST}:${col}${K_LAST}"
RC = lambda col: f"{CAT}!${col}${C_FIRST}:${col}${C_LAST}"
RS = lambda col: f"{STR}!${col}${S_FIRST}:${col}${S_LAST}"

# ---- Sheet2 门店SKU日粒度台账（7200行，5个公式列）----
det_head = ["门店编码", "SKU编码", "品类", "日期", "开业可售库存", "峰值时段占比",
            "线上订单扣减", "POS销售", "取消回补", "调入量", "调出量", "临期下架量",
            "期初可售库存", "期末可售库存", "当日动销量", "缺货标记", "峰值缺口标记"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 门店×SKU×日期可售库存日粒度台账（{N_CELLS}格，2026-11-01~11-30）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ws_det.cell(row=2, column=1,
            value="口径：期末=期初+调入+取消回补-线上订单-POS-调出-临期下架；动销=线上+POS-取消回补；"
                  "缺货日=期末=0且(动销>0或期初=0)；峰值缺口=期初<=0或期初<动销×峰值时段占比。").font = NOTE_FONT
ws_det.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(det_head))
det_fmts = {4: DATE_FMT, 5: INT_FMT, 6: RATIO6_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
            10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: INT_FMT}
ri = D_FIRST
for r in ledger:
    si, ki = r["si"], r["ki"]
    st, sku = STORES[si], SKUS[ki]
    first_of_pair = (r["d"] == 0)
    m_f = f"=E{ri}" if first_of_pair else f"=N{ri - 1}"
    p_flag = 1 if (r["closing"] == 0 and (r["online"] + r["pos"] - r["cancel"] > 0 or r["opening"] == 0)) else 0
    mv = r["online"] + r["pos"] - r["cancel"]
    peak_need = D(mv) * sku["peak3"]
    q_flag = 0 if (r["opening"] > 0 and D(r["opening"]) >= peak_need) else 1
    vals = [
        st[0], sku["code"], sku["cat"], r["date"], opening_stock[(si, ki)], sku["peak3"],
        r["online"], r["pos"], r["cancel"], r["tin"], r["tout"], r["delist"],
        (m_f, r["opening"]),
        (f"=M{ri}-G{ri}-H{ri}-K{ri}-L{ri}+I{ri}+J{ri}", r["closing"]),
        (f"=G{ri}+H{ri}-I{ri}", mv),
        (f'=IF(AND(N{ri}=0,OR(O{ri}>0,M{ri}=0)),1,0)', p_flag),
        (f'=IF(AND(M{ri}>0,M{ri}>=O{ri}*F{ri}),0,1)', q_flag),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_det, ri, col, val, fmt=det_fmts.get(col))
    ri += 1
    if ri % 1200 == 0:
        print("daily rows:", ri - D_FIRST)
autowidth(ws_det, [10, 10, 8, 12, 12, 11, 12, 9, 9, 8, 8, 10, 12, 12, 11, 9, 11])
wrap_all(ws_det)
print("daily sheet done")

# ---- Sheet3 门店SKU周转汇总（240行）----
agg_head = ["门店编码", "门店名称", "SKU编码", "SKU名称", "品类", "应急装", "需求等级",
            "开业可售库存", "零售价", "进货成本", "单位毛利", "效期日期", "剩余效期天数",
            "月动销量", "月均可售库存", "周转天数", "日周转次数", "缺货日数", "缺货率",
            "缺货日动销合计", "估算缺货量", "缺货损失额", "缺货损失占比",
            "临期下架合计", "高峰缺口日数", "高峰覆盖率", "期末可售库存", "盘点可售库存",
            "盘点差异", "效期压力", "判定", "补货不足标记", "占用过高标记", "效期风险标记", "高峰缺口标记"]
for ccol, h in enumerate(agg_head, 1):
    put(ws_agg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_agg.cell(row=1, column=1,
            value=f"{ENTITY} · 门店×SKU周转汇总（{N_STORES * N_SKUS}对，2026-11）").font = TITLE_FONT
ws_agg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(agg_head))
ws_agg.cell(row=2, column=1,
            value="口径：周转天数=月均可售×30÷月动销；缺货日=期末=0且(动销>0或期初=0)；"
                  "估算缺货量按非缺货日均销外推；判定阈值见附件05。判定优先级：补货不足>占用过高>效期风险>高峰缺口。").font = NOTE_FONT
ws_agg.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(agg_head))
agg_fmts = {8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: DATE_FMT, 13: INT_FMT,
            14: INT_FMT, 15: RATIO4_FMT, 16: RATIO4_FMT, 17: RATIO6_FMT, 18: INT_FMT,
            19: PCT6_FMT, 20: INT_FMT, 21: NUM2_FMT, 22: NUM2_FMT, 23: RATIO6_FMT,
            24: INT_FMT, 25: INT_FMT, 26: PCT6_FMT, 27: INT_FMT, 28: INT_FMT,
            29: NUM2_FMT, 32: INT_FMT, 33: INT_FMT, 34: INT_FMT, 35: INT_FMT}


def pair_flags(p):
    af = 1 if (p["turnover_days"] <= TURNOVER_FAST_MAX and p["n_so"] >= STOCKOUT_MIN_DAYS) else 0
    ag = 1 if p["turnover_days"] >= TURNOVER_SLOW_MIN else 0
    return af, ag


def pair_pressure(sku, p):
    m_rem = sku["expiry_left"]
    t = p["turnover_days"]
    if m_rem < 0:
        return "已过期"
    if D(m_rem) <= t:
        return "高"
    if D(m_rem) <= 2 * t:
        return "中"
    return "低"


rr = A_FIRST
for si in range(N_STORES):
    for ki in range(N_SKUS):
        p, sku, st = pair_stats[(si, ki)], SKUS[ki], STORES[si]
        q = p["Q"]
        unmet_q2 = q2(p["unmet"])
        loss_dec = q2(unmet_q2 * sku["margin"])
        w_dec = q6(loss_dec / (D(q) * sku["price"])) if q > 0 and sku["price"] > 0 else D("0")
        af, ag = pair_flags(p)
        pressure = pair_pressure(sku, p)
        ah = 1 if (pressure == "高" or p["delist_total"] > 0) else 0
        ai = 1 if p["gap_days"] >= PEAK_GAP_MIN_DAYS else 0
        if af:
            verdict = "高周转补货不足"
        elif ag:
            verdict = "低频占用过高"
        elif ah:
            verdict = "效期风险"
        elif ai:
            verdict = "高峰备货缺口"
        else:
            verdict = "正常"
        crit_a, crit_b = f"$A{rr}", f"$C{rr}"
        f_n = f"=SUMIFS({R('O')},{R('A')},{crit_a},{R('B')},{crit_b})"
        f_o = (f"=(SUMIFS({R('M')},{R('A')},{crit_a},{R('B')},{crit_b})"
               f"+SUMIFS({R('N')},{R('A')},{crit_a},{R('B')},{crit_b}))/60")
        f_p = f"=IF(N{rr}>0,ROUND(O{rr}*30/N{rr},4),0)"
        f_q = f"=IF(O{rr}>0,ROUND((N{rr}/30)/O{rr},6),0)"
        f_r = f"=COUNTIFS({R('A')},{crit_a},{R('B')},{crit_b},{R('P')},1)"
        f_s = f"=ROUND(R{rr}/30,6)"
        f_t = f"=SUMIFS({R('O')},{R('A')},{crit_a},{R('B')},{crit_b},{R('P')},1)"
        f_u = (f"=IF(R{rr}=0,0,MAX(0,ROUND(R{rr}*(N{rr}-T{rr})/MAX(30-R{rr},1)-T{rr},2)))")
        f_v = f"=ROUND(U{rr}*K{rr},2)"
        f_w = f"=IF(N{rr}*I{rr}>0,ROUND(V{rr}/(N{rr}*I{rr}),6),0)"
        f_x = f"=SUMIFS({R('L')},{R('A')},{crit_a},{R('B')},{crit_b})"
        f_y = f"=COUNTIFS({R('A')},{crit_a},{R('B')},{crit_b},{R('Q')},1)"
        f_z = f"=ROUND((30-Y{rr})/30,6)"
        f_aa = (f"=H{rr}+SUMIFS({R('J')},{R('A')},{crit_a},{R('B')},{crit_b})"
                f"-N{rr}-SUMIFS({R('K')},{R('A')},{crit_a},{R('B')},{crit_b})-X{rr}")
        f_ac = f"=ROUND(AA{rr}-AB{rr},2)"
        f_ad = f'=IF(M{rr}<0,"已过期",IF(M{rr}<=P{rr},"高",IF(M{rr}<=2*P{rr},"中","低")))'
        f_ae = (f'=IF(AF{rr}=1,"高周转补货不足",IF(AG{rr}=1,"低频占用过高",'
                f'IF(AH{rr}=1,"效期风险",IF(AI{rr}=1,"高峰备货缺口","正常"))))')
        f_af = f"=IF(AND(P{rr}<={TURNOVER_FAST_MAX},R{rr}>={STOCKOUT_MIN_DAYS}),1,0)"
        f_ag = f"=IF(P{rr}>={TURNOVER_SLOW_MIN},1,0)"
        f_ah = f'=IF(OR(AD{rr}="高",X{rr}>0),1,0)'
        f_ai = f"=IF(Y{rr}>={PEAK_GAP_MIN_DAYS},1,0)"
        vals = [
            st[0], st[1], sku["code"], sku["name"], sku["cat"], EMG_LABEL[sku["emg"]],
            KLASS_LABEL[sku["klass"]], opening_stock[(si, ki)], sku["price"], sku["cost"],
            sku["margin"], sku["expiry"], sku["expiry_left"],
            (f_n, q), (f_o, float(p["avg_inv"])), (f_p, float(p["turnover_days"])),
            (f_q, p["daily_turn"]), (f_r, p["n_so"]), (f_s, float(q6(D(p["n_so"]) / D(30)))),
            (f_t, p["so_sales"]), (f_u, float(unmet_q2)), (f_v, float(loss_dec)),
            (f_w, float(w_dec)), (f_x, p["delist_total"]), (f_y, p["gap_days"]),
            (f_z, float(q6(D(30 - p["gap_days"]) / D(30)))),
            (f_aa, p["end_stock"]), p["end_stock"], (f_ac, 0.0),
            (f_ad, pressure), (f_ae, verdict), (f_af, af), (f_ag, ag), (f_ah, ah), (f_ai, ai),
        ]
        for col, val in enumerate(vals, 1):
            put(ws_agg, rr, col, val, fmt=agg_fmts.get(col))
        rr += 1
autowidth(ws_agg, [10, 26, 10, 30, 8, 8, 8, 12, 10, 10, 10, 12, 11, 10, 12, 10, 10,
                   9, 9, 12, 10, 11, 10, 12, 10, 9, 10, 11, 9, 9, 10, 14, 9, 9, 9, 9])
wrap_all(ws_agg)
print("summary sheet done")

# 每门店×SKU 调拨流量合计（SKU层调拨闭合用）
pair_flow = {}
for si in range(N_STORES):
    for ki in range(N_SKUS):
        tin_t = sum(r["tin"] for r in pair_rows[(si, ki)])
        tout_t = sum(r["tout"] for r in pair_rows[(si, ki)])
        pair_flow[(si, ki)] = (tin_t, tout_t)

# ---- Sheet4 SKU维度周转分析 ----
sku_head = ["SKU编码", "SKU名称", "品类", "应急装", "需求等级", "零售价", "进货成本", "单位毛利",
            "效期日期", "剩余效期天数", "月动销合计", "月均可售合计", "周转天数", "日周转次数",
            "缺货日数合计", "缺货门店数", "缺货日动销合计", "估算缺货量合计", "缺货损失合计",
            "高峰缺口日数合计", "临期下架合计", "调入合计", "调出合计", "调拨差异", "效期压力", "判定"]
for ccol, h in enumerate(sku_head, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1,
            value=f"{ENTITY} · SKU维度周转分析（{N_SKUS}个SKU全渠道口径）").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_head))
ws_sku.cell(row=2, column=1,
            value="口径：SKU层指标=8家门店汇总；缺货门店数=当月至少1天缺货的门店数；"
                  "判定阈值：周转天数<=8且缺货门店数>=4→高周转补货不足；>=40→低频占用过高。").font = NOTE_FONT
ws_sku.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(sku_head))
sku_fmts = {6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: DATE_FMT, 10: INT_FMT, 11: INT_FMT,
            12: RATIO4_FMT, 13: RATIO4_FMT, 14: RATIO6_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT,
            18: NUM2_FMT, 19: NUM2_FMT, 20: INT_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT,
            24: NUM2_FMT}
kr = K_FIRST
for ki, sku in enumerate(SKUS):
    ps = [pair_stats[(si, ki)] for si in range(N_STORES)]
    k_q = sum(p["Q"] for p in ps)
    k_avg = sum(p["avg_inv"] for p in ps)
    k_T = q4(k_avg * D(PERIOD_DAYS) / D(k_q)) if k_q > 0 else D("0")
    k_d = q6(D(k_q) / D(PERIOD_DAYS) / k_avg) if k_avg > 0 else D("0")
    k_so = sum(p["n_so"] for p in ps)
    k_stores = sum(1 for p in ps if p["n_so"] > 0)
    k_so_sales = sum(p["so_sales"] for p in ps)
    k_unmet = sum(q2(p["unmet"]) for p in ps)
    k_loss = sum(q2(q2(p["unmet"]) * sku["margin"]) for p in ps)
    k_gap = sum(p["gap_days"] for p in ps)
    k_delist = sum(p["delist_total"] for p in ps)
    k_tin = sum(pair_flow[(si, ki)][0] for si in range(N_STORES))
    k_tout = sum(pair_flow[(si, ki)][1] for si in range(N_STORES))
    k_press = ("已过期" if sku["expiry_left"] < 0 else
               "高" if D(sku["expiry_left"]) <= k_T else
               "中" if D(sku["expiry_left"]) <= 2 * k_T else "低")
    fast_ok = k_T <= TURNOVER_FAST_MAX and k_stores >= STOCKOUT_MIN_DAYS // 2
    if fast_ok:
        k_verdict = "高周转补货不足"
    elif k_T >= TURNOVER_SLOW_MIN:
        k_verdict = "低频占用过高"
    elif k_press == "高" or k_delist > 0:
        k_verdict = "效期风险"
    elif k_gap >= PEAK_GAP_MIN_DAYS * N_STORES:
        k_verdict = "高峰备货缺口"
    else:
        k_verdict = "正常"
    ca = f"$A{kr}"
    f_k = f"=SUMIFS({R('O')},{R('B')},{ca})"
    f_l = (f"=(SUMIFS({R('M')},{R('B')},{ca})+SUMIFS({R('N')},{R('B')},{ca}))/60")
    f_m = f"=IF(K{kr}>0,ROUND(L{kr}*30/K{kr},4),0)"
    f_n = f"=IF(L{kr}>0,ROUND((K{kr}/30)/L{kr},6),0)"
    f_o = f"=COUNTIFS({R('B')},{ca},{R('P')},1)"
    f_p = f"=COUNTIFS({RA('R')},\">0\",{RA('C')},{ca})"
    f_q = f"=SUMIFS({R('O')},{R('B')},{ca},{R('P')},1)"
    f_r = f"=SUMIFS({RA('U')},{RA('C')},{ca})"
    f_s = f"=SUMIFS({RA('V')},{RA('C')},{ca})"
    f_t = f"=SUMIFS({RA('Y')},{RA('C')},{ca})"
    f_u = f"=SUMIFS({RA('X')},{RA('C')},{ca})"
    f_v = f"=SUMIFS({R('J')},{R('B')},{ca})"
    f_w = f"=SUMIFS({R('K')},{R('B')},{ca})"
    f_x = f"=ROUND(V{kr}-W{kr},2)"
    f_y = f'=IF(J{kr}<0,"已过期",IF(J{kr}<=M{kr},"高",IF(J{kr}<=2*M{kr},"中","低")))'
    f_z = (f'=IF(AND(M{kr}<={TURNOVER_FAST_MAX},P{kr}>={STOCKOUT_MIN_DAYS // 2}),"高周转补货不足",'
           f'IF(M{kr}>={TURNOVER_SLOW_MIN},"低频占用过高",'
           f'IF(OR(Y{kr}="高",U{kr}>0),"效期风险",'
           f'IF(T{kr}>={PEAK_GAP_MIN_DAYS * N_STORES},"高峰备货缺口","正常"))))')
    vals = [
        sku["code"], sku["name"], sku["cat"], EMG_LABEL[sku["emg"]], KLASS_LABEL[sku["klass"]],
        sku["price"], sku["cost"], sku["margin"], sku["expiry"], sku["expiry_left"],
        (f_k, k_q), (f_l, float(k_avg)), (f_m, float(k_T)), (f_n, float(k_d)),
        (f_o, k_so), (f_p, k_stores), (f_q, k_so_sales), (f_r, float(k_unmet)),
        (f_s, float(k_loss)), (f_t, k_gap), (f_u, k_delist), (f_v, k_tin), (f_w, k_tout),
        (f_x, float(q2(D(k_tin) - D(k_tout)))), (f_y, k_press), (f_z, k_verdict),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_sku, kr, col, val, fmt=sku_fmts.get(col))
    kr += 1
autowidth(ws_sku, [10, 32, 8, 8, 8, 10, 10, 10, 12, 11, 10, 12, 10, 10, 10, 9, 10,
                   10, 10, 10, 10, 9, 9, 9, 10, 12])
wrap_all(ws_sku)
print("sku sheet done")

# ---- Sheet5 品类维度周转分析 ----
cat_head = ["品类编码", "品类", "SKU数", "月动销合计", "月均可售合计", "周转天数", "日周转次数",
            "缺货日数合计", "缺货门店SKU对数", "缺货损失额合计", "高峰缺口日数合计",
            "临期下架合计", "月动销占比", "管理关注"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 品类维度周转分析（{len(CAT_ORDER)}个品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
ws_cat.cell(row=2, column=1,
            value="口径：品类层=该品类全部门店×SKU汇总；周转天数口径同附件05；"
                  "管理关注按周转速度与缺货/效期表现归纳。").font = NOTE_FONT
ws_cat.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(cat_head))
cat_fmts = {3: INT_FMT, 4: INT_FMT, 5: RATIO4_FMT, 6: RATIO4_FMT, 7: RATIO6_FMT, 8: INT_FMT,
            9: INT_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: RATIO6_FMT}
CAT_NOTE = {
    "DIAPER": "高周转核心品类，纸尿裤应急装缺货集中，补货优先",
    "FORMULA": "高周转核心品类，奶粉应急装缺货集中，补货优先",
    "WIPES": "高周转品类，头部湿巾动销快，需保障库存",
    "CARE": "低频洗护品类，库存占用高且临期下架集中，清理重点",
    "FOOD": "低频辅食品类，效期压力大，清货/调拨评估",
    "FEED": "低频喂养品类，动销慢库存压占，清理重点",
}
cr = C_FIRST
cat_cache_rows = []
for cidx, ccode in enumerate(CAT_ORDER):
    pairs = [(si, ki) for si in range(N_STORES) for ki in range(N_SKUS) if SKUS[ki]["cat"] == ccode]
    c_q = sum(pair_stats[xy]["Q"] for xy in pairs)
    c_avg = sum(pair_stats[xy]["avg_inv"] for xy in pairs)
    c_T = q4(c_avg * D(PERIOD_DAYS) / D(c_q)) if c_q > 0 else D("0")
    c_d = q6(D(c_q) / D(PERIOD_DAYS) / c_avg) if c_avg > 0 else D("0")
    c_so = sum(pair_stats[xy]["n_so"] for xy in pairs)
    c_pairs = sum(1 for xy in pairs if pair_stats[xy]["n_so"] > 0)
    c_loss = sum(q2(q2(pair_stats[xy]["unmet"]) * SKUS[xy[1]]["margin"]) for xy in pairs)
    c_gap = sum(pair_stats[xy]["gap_days"] for xy in pairs)
    c_delist = sum(pair_stats[xy]["delist_total"] for xy in pairs)
    cat_cache_rows.append((ccode, c_q))
    ca = f"$A{cr}"
    f_d = f"=SUMIFS({RA('N')},{RA('E')},{ca})"
    f_e = (f"=(SUMIFS({R('M')},{R('C')},{ca})+SUMIFS({R('N')},{R('C')},{ca}))/60")
    f_f = f"=IF(D{cr}>0,ROUND(E{cr}*30/D{cr},4),0)"
    f_g = f"=IF(E{cr}>0,ROUND((D{cr}/30)/E{cr},6),0)"
    f_h = f"=SUMIFS({RA('R')},{RA('E')},{ca})"
    f_i = f"=COUNTIFS({RA('E')},{ca},{RA('R')},\">0\")"
    f_j = f"=SUMIFS({RA('V')},{RA('E')},{ca})"
    f_k = f"=SUMIFS({RA('Y')},{RA('E')},{ca})"
    f_l = f"=SUMIFS({RA('X')},{RA('E')},{ca})"
    f_m = f"=IF(SUM($D${C_FIRST}:$D${C_LAST})>0,ROUND(D{cr}/SUM($D${C_FIRST}:$D${C_LAST}),6),0)"
    vals = [
        ccode, CATS[ccode]["name"], len([k for k in range(N_SKUS) if SKUS[k]["cat"] == ccode]),
        (f_d, c_q), (f_e, float(c_avg)), (f_f, float(c_T)), (f_g, float(c_d)),
        (f_h, c_so), (f_i, c_pairs), (f_j, float(c_loss)), (f_k, c_gap), (f_l, c_delist),
        (f_m, float(q6(D(c_q) / D(TOTAL_Q)))), CAT_NOTE.get(ccode, ""),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_cat, cr, col, val, fmt=cat_fmts.get(col))
    cr += 1
autowidth(ws_cat, [10, 10, 8, 11, 12, 10, 10, 11, 13, 12, 11, 11, 11, 40])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet6 门店维度周转分析 ----
str_head = ["门店编码", "门店名称", "所在城市", "所在区域", "门店业态", "需求系数",
            "月动销合计", "月均可售合计", "周转天数", "日周转次数", "缺货日数合计",
            "缺货损失额合计", "高峰缺口日数合计", "临期下架合计", "期末可售合计",
            "线上订单占比", "履约基准分钟", "管理提示"]
for ccol, h in enumerate(str_head, 1):
    put(ws_str, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_str.cell(row=1, column=1,
            value=f"{ENTITY} · 门店维度周转分析（{N_STORES}家门店）").font = TITLE_FONT
ws_str.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(str_head))
ws_str.cell(row=2, column=1,
            value="口径：门店层=该店全部SKU汇总；缺货损失按门店×SKU逐对估算后加总；"
                  "管理提示为该店异常分布的归纳。").font = NOTE_FONT
ws_str.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(str_head))
str_fmts = {6: "0.00", 7: INT_FMT, 8: RATIO4_FMT, 9: RATIO4_FMT, 10: RATIO6_FMT, 11: INT_FMT,
            12: NUM2_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: "0.00", 17: INT_FMT}
STORE_NOTE = {}
for si in range(N_STORES):
    ps = [pair_stats[(si, ki)] for ki in range(N_SKUS)]
    s_q = sum(p["Q"] for p in ps)
    s_avg = sum(p["avg_inv"] for p in ps)
    s_T = q4(s_avg * D(PERIOD_DAYS) / D(s_q)) if s_q > 0 else D("0")
    s_d = q6(D(s_q) / D(PERIOD_DAYS) / s_avg) if s_avg > 0 else D("0")
    s_so = sum(p["n_so"] for p in ps)
    s_loss = sum(q2(q2(p["unmet"]) * SKUS[ki]["margin"]) for ki, p in enumerate(ps))
    s_gap = sum(p["gap_days"] for p in ps)
    s_delist = sum(p["delist_total"] for p in ps)
    s_end = sum(p["end_stock"] for p in ps)
    n_fast = sum(1 for ki, p in enumerate(ps)
                 if p["turnover_days"] <= TURNOVER_FAST_MAX and p["n_so"] >= STOCKOUT_MIN_DAYS)
    n_slow = sum(1 for p in ps if p["turnover_days"] >= TURNOVER_SLOW_MIN)
    note = (f"高周转补货不足SKU对{n_fast}个、低频占用过高SKU对{n_slow}个；"
            f"缺货损失{s_loss:.2f}元，建议优先保障A类应急SKU并清理C类滞销库存")
    STORE_NOTE[si] = note
    st = STORES[si]
    ca = f"$A{S_FIRST + si}"
    f_g = f"=SUMIFS({RA('N')},{RA('A')},{ca})"
    f_h = (f"=(SUMIFS({R('M')},{R('A')},{ca})+SUMIFS({R('N')},{R('A')},{ca}))/60")
    f_i = f"=IF(G{S_FIRST + si}>0,ROUND(H{S_FIRST + si}*30/G{S_FIRST + si},4),0)"
    f_j = f"=IF(H{S_FIRST + si}>0,ROUND((G{S_FIRST + si}/30)/H{S_FIRST + si},6),0)"
    f_k = f"=SUMIFS({RA('R')},{RA('A')},{ca})"
    f_l = f"=SUMIFS({RA('V')},{RA('A')},{ca})"
    f_m = f"=SUMIFS({RA('Y')},{RA('A')},{ca})"
    f_n = f"=SUMIFS({RA('X')},{RA('A')},{ca})"
    f_o = f"=SUMIFS({RA('AA')},{RA('A')},{ca})"
    vals = [
        st[0], st[1], st[2], st[3], st[4], st[5],
        (f_g, s_q), (f_h, float(s_avg)), (f_i, float(s_T)), (f_j, float(s_d)),
        (f_k, s_so), (f_l, float(s_loss)), (f_m, s_gap), (f_n, s_delist),
        (f_o, s_end), st[8], st[7], note,
    ]
    for col, val in enumerate(vals, 1):
        put(ws_str, S_FIRST + si, col, val, fmt=str_fmts.get(col))
autowidth(ws_str, [10, 26, 8, 10, 14, 10, 11, 12, 10, 10, 11, 12, 11, 11, 12, 11, 11, 52])
wrap_all(ws_str)
print("store sheet done")

# ---- Sheet7 异常识别清单 ----
exc_head = ["层级", "门店编码", "门店名称", "SKU编码", "SKU名称", "品类", "异常类型",
            "周转天数", "缺货日数", "缺货率", "估算缺货量", "缺货损失额", "高峰缺口日数",
            "剩余效期天数", "下架量", "判定", "处置建议", "依据"]
for ccol, h in enumerate(exc_head, 1):
    put(ws_exc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_exc.cell(row=1, column=1,
            value=f"{ENTITY} · 周转异常识别清单（门店×SKU对与SKU级判定结果）").font = TITLE_FONT
ws_exc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(exc_head))
ws_exc.cell(row=2, column=1,
            value="口径：清单收录判定≠正常的门店×SKU对及SKU级异常；指标引用自「门店SKU周转汇总」/"
                  "「SKU维度周转分析」对应行，可回查公式。处置建议按异常类型给出处置方向。").font = NOTE_FONT
ws_exc.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(exc_head))
exc_fmts = {8: RATIO4_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: NUM2_FMT, 12: NUM2_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT}
ADVICE = {
    "高周转补货不足": "提高补货频次与安全库存，优先门店间调拨倾斜，高峰前完成补货",
    "低频占用过高": "启动清货/调拨/退换评估，压缩可售库存占用，规避效期损失",
    "效期风险": "临期批次优先动销或退换，收缩进货，核查下架损失",
    "高峰备货缺口": "高峰前补货或收缩线上履约范围，平衡门店库存与履约时效",
}
er = 4
for si in range(N_STORES):
    for ki in range(N_SKUS):
        p, sku, st = pair_stats[(si, ki)], SKUS[ki], STORES[si]
        af, ag = pair_flags(p)
        pressure = pair_pressure(sku, p)
        ah = 1 if (pressure == "高" or p["delist_total"] > 0) else 0
        ai = 1 if p["gap_days"] >= PEAK_GAP_MIN_DAYS else 0
        if not (af or ag or ah or ai):
            continue
        types = []
        if af:
            types.append("高周转补货不足")
        if ag:
            types.append("低频占用过高")
        if ah:
            types.append("效期风险")
        if ai:
            types.append("高峰备货缺口")
        verdict = ("高周转补货不足" if af else "低频占用过高" if ag else
                   "效期风险" if ah else "高峰备货缺口")
        ar = A_FIRST + si * N_SKUS + ki
        unmet_q2 = q2(p["unmet"])
        loss_dec = q2(unmet_q2 * sku["margin"])
        vals = [
            "门店×SKU", st[0], st[1], sku["code"], sku["name"], sku["cat"],
            "；".join(types),
            (f"={AGG}!P{ar}", float(p["turnover_days"])),
            (f"={AGG}!R{ar}", p["n_so"]),
            (f"={AGG}!S{ar}", float(q6(D(p["n_so"]) / D(30)))),
            (f"={AGG}!U{ar}", float(unmet_q2)),
            (f"={AGG}!V{ar}", float(loss_dec)),
            (f"={AGG}!Y{ar}", p["gap_days"]),
            (f"={AGG}!M{ar}", sku["expiry_left"]),
            (f"={AGG}!X{ar}", p["delist_total"]),
            (f"={AGG}!AE{ar}", verdict),
            ADVICE.get(types[0], ""),
            f"门店SKU周转汇总第{ar - 3}行",
        ]
        for col, val in enumerate(vals, 1):
            put(ws_exc, er, col, val, fmt=exc_fmts.get(col))
        er += 1
pair_exc_rows = er - 4
for ki, sku in enumerate(SKUS):
    ps = [pair_stats[(si, ki)] for si in range(N_STORES)]
    k_q = sum(p["Q"] for p in ps)
    k_avg = sum(p["avg_inv"] for p in ps)
    k_T = q4(k_avg * D(PERIOD_DAYS) / D(k_q)) if k_q > 0 else D("0")
    k_so = sum(p["n_so"] for p in ps)
    k_stores = sum(1 for p in ps if p["n_so"] > 0)
    k_unmet = sum(q2(p["unmet"]) for p in ps)
    k_loss = sum(q2(q2(p["unmet"]) * sku["margin"]) for p in ps)
    k_gap = sum(p["gap_days"] for p in ps)
    k_delist = sum(p["delist_total"] for p in ps)
    k_press = ("已过期" if sku["expiry_left"] < 0 else
               "高" if D(sku["expiry_left"]) <= k_T else
               "中" if D(sku["expiry_left"]) <= 2 * k_T else "低")
    fast_ok = k_T <= TURNOVER_FAST_MAX and k_stores >= STOCKOUT_MIN_DAYS // 2
    if fast_ok:
        k_verdict = "高周转补货不足"
    elif k_T >= TURNOVER_SLOW_MIN:
        k_verdict = "低频占用过高"
    elif k_press == "高" or k_delist > 0:
        k_verdict = "效期风险"
    elif k_gap >= PEAK_GAP_MIN_DAYS * N_STORES:
        k_verdict = "高峰备货缺口"
    else:
        k_verdict = "正常"
    if k_verdict == "正常":
        continue
    kr = K_FIRST + ki
    vals = [
        "SKU", "—", "—", sku["code"], sku["name"], sku["cat"], k_verdict,
        (f"={SKU}!M{kr}", float(k_T)),
        (f"={SKU}!O{kr}", k_so), "—",
        (f"={SKU}!R{kr}", float(k_unmet)),
        (f"={SKU}!S{kr}", float(k_loss)),
        (f"={SKU}!T{kr}", k_gap),
        (f"={SKU}!J{kr}", sku["expiry_left"]),
        (f"={SKU}!U{kr}", k_delist),
        (f"={SKU}!Z{kr}", k_verdict),
        ADVICE.get(k_verdict, ""),
        f"SKU维度周转分析第{kr - 3}行",
    ]
    for col, val in enumerate(vals, 1):
        put(ws_exc, er, col, val, fmt=exc_fmts.get(col))
    er += 1
sku_exc_rows = er - 4 - pair_exc_rows
autowidth(ws_exc, [10, 10, 24, 10, 30, 8, 22, 10, 9, 9, 10, 11, 10, 10, 8, 14, 44, 20])
wrap_all(ws_exc)
print("exception sheet done, pair rows:", pair_exc_rows, "sku rows:", sku_exc_rows)

# ---- Sheet8 归集闭合校验 ----
cls_head = ["校验项目", "日粒度台账", "门店SKU汇总", "SKU层", "品类层", "门店层", "差异", "判定", "说明"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 归集闭合校验（{N_CELLS}格→240对→30SKU→6品类→8门店逐层勾稽）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
ws_cls.cell(row=2, column=1,
            value="口径：差异=各层合计最大值-最小值；计数类与金额类差异必须=0；"
                  "「—」表示该层无此指标。判定=全部参与层一致时通过。").font = NOTE_FONT
ws_cls.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(cls_head))
cls_fmts = {2: RATIO4_FMT, 3: RATIO4_FMT, 4: RATIO4_FMT, 5: RATIO4_FMT, 6: RATIO4_FMT, 7: RATIO4_FMT}
DET_A = f"{DET}!$A${D_FIRST}:${D_LAST}"
DET_O = f"{DET}!$O${D_FIRST}:${D_LAST}"
DET_M = f"{DET}!$M${D_FIRST}:${D_LAST}"
DET_N = f"{DET}!$N${D_FIRST}:${D_LAST}"
DET_P = f"{DET}!$P${D_FIRST}:${D_LAST}"
DET_Q = f"{DET}!$Q${D_FIRST}:${D_LAST}"
DET_L = f"{DET}!$L${D_FIRST}:${D_LAST}"
DET_J = f"{DET}!$J${D_FIRST}:${D_LAST}"
DET_K = f"{DET}!$K${D_FIRST}:${D_LAST}"
AGG_N = f"{AGG}!$N${A_FIRST}:${A_LAST}"
AGG_O = f"{AGG}!$O${A_FIRST}:${A_LAST}"
AGG_R = f"{AGG}!$R${A_FIRST}:${A_LAST}"
AGG_T = f"{AGG}!$T${A_FIRST}:${A_LAST}"
AGG_U = f"{AGG}!$U${A_FIRST}:${A_LAST}"
AGG_V = f"{AGG}!$V${A_FIRST}:${A_LAST}"
AGG_X = f"{AGG}!$X${A_FIRST}:${A_LAST}"
AGG_Y = f"{AGG}!$Y${A_FIRST}:${A_LAST}"
AGG_AA = f"{AGG}!$AA${A_FIRST}:${A_LAST}"
AGG_AB = f"{AGG}!$AB${A_FIRST}:${A_LAST}"
AGG_AC = f"{AGG}!$AC${A_FIRST}:${A_LAST}"
SKU_K = f"{SKU}!$K${K_FIRST}:${K_LAST}"
SKU_L = f"{SKU}!$L${K_FIRST}:${K_LAST}"
SKU_O = f"{SKU}!$O${K_FIRST}:${K_LAST}"
SKU_Q = f"{SKU}!$Q${K_FIRST}:${K_LAST}"
SKU_R = f"{SKU}!$R${K_FIRST}:${K_LAST}"
SKU_S = f"{SKU}!$S${K_FIRST}:${K_LAST}"
SKU_T = f"{SKU}!$T${K_FIRST}:${K_LAST}"
SKU_U = f"{SKU}!$U${K_FIRST}:${K_LAST}"
SKU_X = f"{SKU}!$X${K_FIRST}:${K_LAST}"
CAT_D = f"{CAT}!$D${C_FIRST}:${C_LAST}"
CAT_E = f"{CAT}!$E${C_FIRST}:${C_LAST}"
CAT_H = f"{CAT}!$H${C_FIRST}:${C_LAST}"
CAT_J = f"{CAT}!$J${C_FIRST}:${C_LAST}"
CAT_K = f"{CAT}!$K${C_FIRST}:${C_LAST}"
CAT_L = f"{CAT}!$L${C_FIRST}:${C_LAST}"
STR_G = f"{STR}!$G${S_FIRST}:${S_LAST}"
STR_H = f"{STR}!$H${S_FIRST}:${S_LAST}"
STR_K = f"{STR}!$K${S_FIRST}:${S_LAST}"
STR_L = f"{STR}!$L${S_FIRST}:${S_LAST}"
STR_M = f"{STR}!$M${S_FIRST}:${S_LAST}"
STR_N = f"{STR}!$N${S_FIRST}:${S_LAST}"

cls_rows = [
    ("数据格数", f"=COUNTA({DET_A})", f"=COUNTA({AGG}!$A${A_FIRST}:${A_LAST})*{PERIOD_DAYS}",
     f"=COUNTA({SKU}!$A${K_FIRST}:${K_LAST})*{N_STORES}*{PERIOD_DAYS}", None, None,
     f"应={N_CELLS}格=8店×30SKU×30天"),
    ("月动销量合计", f"=SUM({DET_O})", f"=SUM({AGG_N})", f"=SUM({SKU_K})",
     f"=SUM({CAT_D})", f"=SUM({STR_G})", "动销=线上+POS-取消回补，逐层一致"),
    ("月均可售库存合计", f"=(SUM({DET_M})+SUM({DET_N}))/60", f"=SUM({AGG_O})",
     f"=SUM({SKU_L})", f"=SUM({CAT_E})", f"=SUM({STR_H})", "月均可售=(Σ期初+Σ期末)/60"),
    ("缺货日数合计", f"=COUNTIF({DET_P},1)", f"=SUM({AGG_R})", f"=SUM({SKU_O})",
     f"=SUM({CAT_H})", f"=SUM({STR_K})", "缺货日=期末=0且(动销>0或期初=0)"),
    ("缺货日动销合计", f"=SUMIFS({DET_O},{DET_P},1)", f"=SUM({AGG_T})", f"=SUM({SKU_Q})",
     None, None, "缺货日当天实际动销件数"),
    ("估算缺货量合计", None, f"=SUM({AGG_U})", f"=SUM({SKU_R})", None, None,
     "非缺货日均销外推估算，属保守下限"),
    ("缺货损失额合计", None, f"=SUM({AGG_V})", f"=SUM({SKU_S})",
     f"=SUM({CAT_J})", f"=SUM({STR_L})", "估算缺货量×单位毛利"),
    ("临期下架合计", f"=SUM({DET_L})", f"=SUM({AGG_X})", f"=SUM({SKU_U})",
     f"=SUM({CAT_L})", f"=SUM({STR_N})", "剩余效期<=14天营业前全额下架"),
    ("高峰缺口日数合计", f"=COUNTIF({DET_Q},1)", f"=SUM({AGG_Y})", f"=SUM({SKU_T})",
     f"=SUM({CAT_K})", f"=SUM({STR_M})", "期初可售<=0或<动销×峰值时段占比"),
    ("调拨闭合差异", f"=SUM({DET_J})-SUM({DET_K})", None, f"=SUM({SKU_X})", None, None,
     "全店调入-调出与SKU层调拨差异合计，均应=0"),
    ("期末可售-盘点差异", None, f"=SUM({AGG_AA})-SUM({AGG_AB})", None, None, None,
     "台账推算期末合计-盘点合计，应=0"),
    ("盘点差异非零对数", None, f"=COUNTIF({AGG_AC},\"<>0\")", None, None, None,
     "门店×SKU盘点差异非零的对数，应=0"),
    ("负库存格数", f"=COUNTIF({DET_N},\"<0\")", None, None, None, None,
     "期末可售库存<0的日粒度格数，应=0"),
]
# 各层合计缓存值（与公式语义一致；金额类为逐对ROUND后加总）
CLS_CACHE = {
    "cells": [N_CELLS, N_CELLS, N_CELLS, None, None],
    "moves": [TOTAL_Q] * 5,
    "avg": [float(sum(p["avg_inv"] for p in pair_stats.values()))] * 5,
    "so": [TOTAL_SO_DAYS] * 5,
    "so_sales": [sum(p["so_sales"] for p in pair_stats.values())] * 3 + [None, None],
    "unmet": [None, float(sum(q2(p["unmet"]) for p in pair_stats.values())),
              float(sum(q2(p["unmet"]) for p in pair_stats.values())), None, None],
    "loss": [None] + [float(sum(q2(q2(p["unmet"]) * SKUS[ki]["margin"])
                              for (si, ki), p in pair_stats.items()))] * 4,
    "delist": [TOTAL_DELIST] * 5,
    "gap": [TOTAL_GAP_DAYS] * 5,
    "tout": [0, None, 0, None, None],
    "enddiff": [None, 0, None, None, None],
    "cntdiff": [None, 0, None, None, None],
    "neg": [0, None, None, None, None],
}
CLS_KEYS = ["cells", "moves", "avg", "so", "so_sales", "unmet", "loss",
            "delist", "gap", "tout", "enddiff", "cntdiff", "neg"]
cr = 4
for idx, (name, b, c, d, e, f_, note) in enumerate(cls_rows):
    put(ws_cls, cr, 1, name)
    fmls = [b, c, d, e, f_]
    caches = CLS_CACHE[CLS_KEYS[idx]]
    refs = []
    for i, (fml, cache) in enumerate(zip(fmls, caches)):
        if fml is None:
            put(ws_cls, cr, 2 + i, "—")
        else:
            col_letter = get_column_letter(2 + i)
            refs.append(f"{col_letter}{cr}")
            put(ws_cls, cr, 2 + i, (fml, cache))
    if len(refs) >= 2:
        f_diff = f"=MAX({','.join(refs)})-MIN({','.join(refs)})"
        f_judge = f"=IF(G{cr}<0.005,\"通过\",\"不通过\")"
        put(ws_cls, cr, 7, (f_diff, 0))
        put(ws_cls, cr, 8, (f_judge, "通过"))
    elif len(refs) == 1:
        put(ws_cls, cr, 7, (f"=ABS({refs[0]})", 0))
        put(ws_cls, cr, 8, (f"=IF(G{cr}<0.005,\"通过\",\"不通过\")", "通过"))
    else:
        put(ws_cls, cr, 7, "—")
        put(ws_cls, cr, 8, "—")
    put(ws_cls, cr, 9, note)
    cr += 1
autowidth(ws_cls, [16, 14, 14, 12, 12, 12, 12, 10, 52])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 周转测算结论总览（KPI面板，放最后写以引用全簿）----
# 先填充总览（工作簿顺序保持：总览在最前，内容后补）
ov_rows = []
RAW_SALES = float(sum(D(p["Q"]) * SKUS[ki]["price"]
                      for (si, ki), p in pair_stats.items()))
U_AGG_T = float(sum(q2(p["unmet"]) for p in pair_stats.values()))
V_AGG_T = float(sum(q2(q2(p["unmet"]) * SKUS[ki]["margin"])
                    for (si, ki), p in pair_stats.items()))
AVG_RAW = float(sum(p["avg_inv"] for p in pair_stats.values()))
TIN_T = sum(pair_flow[(si, ki)][0] for si in range(N_STORES) for ki in range(N_SKUS))
END_T = sum(p["end_stock"] for p in pair_stats.values())
FLAG_T = {"af": 0, "ag": 0, "ah": 0, "ai": 0}
for (si, ki), p in pair_stats.items():
    af, ag = pair_flags(p)
    ah = 1 if (pair_pressure(SKUS[ki], p) == "高" or p["delist_total"] > 0) else 0
    ai = 1 if p["gap_days"] >= PEAK_GAP_MIN_DAYS else 0
    FLAG_T["af"] += af
    FLAG_T["ag"] += ag
    FLAG_T["ah"] += ah
    FLAG_T["ai"] += ai
SKU_VERDICTS = {}
for ki, sku in enumerate(SKUS):
    ps = [pair_stats[(si, ki)] for si in range(N_STORES)]
    k_q = sum(p["Q"] for p in ps)
    k_avg = sum(p["avg_inv"] for p in ps)
    k_T = q4(k_avg * D(PERIOD_DAYS) / D(k_q)) if k_q > 0 else D("0")
    k_so = sum(p["n_so"] for p in ps)
    k_stores = sum(1 for p in ps if p["n_so"] > 0)
    k_delist = sum(p["delist_total"] for p in ps)
    k_gap = sum(p["gap_days"] for p in ps)
    k_press = ("已过期" if sku["expiry_left"] < 0 else
               "高" if D(sku["expiry_left"]) <= k_T else
               "中" if D(sku["expiry_left"]) <= 2 * k_T else "低")
    if k_T <= TURNOVER_FAST_MAX and k_stores >= STOCKOUT_MIN_DAYS // 2:
        SKU_VERDICTS[sku["code"]] = "高周转补货不足"
    elif k_T >= TURNOVER_SLOW_MIN:
        SKU_VERDICTS[sku["code"]] = "低频占用过高"
    elif k_press == "高" or k_delist > 0:
        SKU_VERDICTS[sku["code"]] = "效期风险"
    elif k_gap >= PEAK_GAP_MIN_DAYS * N_STORES:
        SKU_VERDICTS[sku["code"]] = "高峰备货缺口"
    else:
        SKU_VERDICTS[sku["code"]] = "正常"
SKU_VC = {v: sum(1 for x in SKU_VERDICTS.values() if x == v)
          for v in ("高周转补货不足", "低频占用过高", "效期风险", "高峰备货缺口", "正常")}
I_LAST = A_LAST

ov_items = [
    ("测算期间", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}（{PERIOD_DAYS}天，日粒度）", None,
     "门店×SKU×日期可售库存口径"),
    ("数据格数", f"=COUNTA({DET}!$A${D_FIRST}:${D_LAST})", N_CELLS, "应=8×30×30=7200"),
    ("测算门店数", N_STORES, N_STORES, "全部支持即时配送"),
    ("测算SKU数", N_SKUS, N_SKUS, f"{len(CAT_ORDER)}个品类，含应急装{sum(s['emg'] for s in SKUS)}个"),
    ("月动销量合计(件)", f"=SUM({AGG}!$N${A_FIRST}:${A_LAST})", TOTAL_Q, "动销=线上+POS-取消回补"),
    ("月动销金额合计(元)", f"=SUMPRODUCT({AGG}!$N${A_FIRST}:${A_LAST},{AGG}!$I${A_FIRST}:${I_LAST})",
     RAW_SALES, "月动销×零售价"),
    ("月均可售库存合计(件)", f"=SUM({AGG}!$O${A_FIRST}:${A_LAST})", AVG_RAW, "(Σ期初+Σ期末)/60逐层加总"),
    ("全店周转天数", f"=ROUND(SUM({AGG}!$O${A_FIRST}:${A_LAST})*30/SUM({AGG}!$N${A_FIRST}:${A_LAST}),4)",
     float(GRAND_TURNOVER), "月均可售×30÷月动销，全店加权口径"),
    ("全店日周转次数", f"=ROUND((SUM({AGG}!$N${A_FIRST}:${A_LAST})/30)/SUM({AGG}!$O${A_FIRST}:${A_LAST}),6)",
     float(q6(D(TOTAL_Q) / D(PERIOD_DAYS) / D(AVG_RAW))), "日均动销÷月均可售"),
    ("缺货日数合计(格)", f"=SUM({AGG}!$R${A_FIRST}:${A_LAST})", TOTAL_SO_DAYS,
     "期末=0且(动销>0或期初=0)的日粒度格数"),
    ("缺货格占比", f"=ROUND(SUM({AGG}!$R${A_FIRST}:${A_LAST})/COUNTA({DET}!$A${D_FIRST}:${D_LAST}),6)",
     float(q6(D(TOTAL_SO_DAYS) / D(N_CELLS))), "缺货日数÷7200格"),
    ("估算缺货量合计(件)", f"=SUM({AGG}!$U${A_FIRST}:${A_LAST})", U_AGG_T,
     "非缺货日均销外推，保守下限"),
    ("缺货损失额合计(元)", f"=SUM({AGG}!$V${A_FIRST}:${A_LAST})", V_AGG_T,
     "估算缺货量×单位毛利额"),
    ("缺货损失占动销金额比", f"=ROUND(SUM({AGG}!$V${A_FIRST}:${A_LAST})/SUMPRODUCT({AGG}!$N${A_FIRST}:${A_LAST},{AGG}!$I${A_FIRST}:{I_LAST}),6)",
     float(q6(D(V_AGG_T) / D(RAW_SALES))), "缺货损失÷月动销金额"),
    ("临期下架合计(件)", f"=SUM({AGG}!$X${A_FIRST}:${A_LAST})", TOTAL_DELIST,
     "剩余效期<=14天营业前全额下架"),
    ("高峰缺口日数合计(格)", f"=SUM({AGG}!$Y${A_FIRST}:${A_LAST})", TOTAL_GAP_DAYS,
     "期初可售<=0或<动销×峰值时段占比"),
    ("高峰覆盖率", f"=ROUND(1-SUM({AGG}!$Y${A_FIRST}:${A_LAST})/COUNTA({DET}!$A${D_FIRST}:${D_LAST}),6)",
     float(q6(D(N_CELLS - TOTAL_GAP_DAYS) / D(N_CELLS))), "1-缺口格数÷7200"),
    ("调拨调入合计(件)", f"=SUM({DET}!$J${D_FIRST}:${D_LAST})", TIN_T, "门店间调拨"),
    ("调拨调出合计(件)", f"=SUM({DET}!$K${D_FIRST}:${D_LAST})", TIN_T, "应与调入相等"),
    ("调拨闭合差异(件)", f"=SUM({DET}!$J${D_FIRST}:${D_LAST})-SUM({DET}!$K${D_FIRST}:${D_LAST})", 0,
     "调入-调出，应=0"),
    ("期末可售合计(件)", f"=SUM({AGG}!$AA${A_FIRST}:${A_LAST})", END_T, "台账推算期末"),
    ("盘点可售合计(件)", f"=SUM({AGG}!$AB${A_FIRST}:${A_LAST})", END_T, "2026-11-30实盘"),
    ("盘点差异合计(件)", f"=SUM({AGG}!$AC${A_FIRST}:${A_LAST})", 0, "推算-实盘，应=0"),
    ("异常门店SKU对数", f"=COUNTIF({AGG}!$AE${A_FIRST}:${A_LAST},\"<>正常\")",
     pair_exc_rows, "判定≠正常的门店×SKU对数"),
    ("补货不足标记对数", f"=COUNTIF({AGG}!$AF${A_FIRST}:${A_LAST},1)", FLAG_T["af"],
     "周转天数<=8且缺货日数>=8"),
    ("占用过高标记对数", f"=COUNTIF({AGG}!$AG${A_FIRST}:${A_LAST},1)", FLAG_T["ag"],
     "周转天数>=40"),
    ("效期风险标记对数", f"=COUNTIF({AGG}!$AH${A_FIRST}:${A_LAST},1)", FLAG_T["ah"],
     "效期压力=高或当月下架"),
    ("高峰缺口标记对数", f"=COUNTIF({AGG}!$AI${A_FIRST}:${A_LAST},1)", FLAG_T["ai"],
     "高峰缺口日数>=8"),
    ("SKU级-高周转补货不足", f"=COUNTIF({SKU}!$Z${K_FIRST}:${K_LAST},\"高周转补货不足\")",
     SKU_VC["高周转补货不足"], "周转<=8且缺货门店数>=4"),
    ("SKU级-低频占用过高", f"=COUNTIF({SKU}!$Z${K_FIRST}:${K_LAST},\"低频占用过高\")",
     SKU_VC["低频占用过高"], "SKU周转天数>=40"),
    ("SKU级-效期风险", f"=COUNTIF({SKU}!$Z${K_FIRST}:${K_LAST},\"效期风险\")",
     SKU_VC["效期风险"], "效期压力=高或当月下架"),
    ("SKU级-正常", f"=COUNTIF({SKU}!$Z${K_FIRST}:${K_LAST},\"正常\")",
     SKU_VC["正常"], "其余SKU"),
]
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 门店即时零售库存周转测算结论总览（2026-11，8店×30SKU×30天）").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws_sum.cell(row=2, column=1,
            value="口径：可售库存日粒度=期初+调入+取消回补-线上订单-POS-调出-临期下架；"
                  "周转天数=月均可售×30÷月动销；判定阈值见附件05。本表为全簿汇总，明细见各分析表。").font = NOTE_FONT
ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
put(ws_sum, 3, 1, "指标", bold=True, fill=HDR_FILL)
put(ws_sum, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws_sum, 3, 3, "口径/说明", bold=True, fill=HDR_FILL)
ov_fmts = {2: RATIO4_FMT}
ovr = 4
for name, fml, cache, note in ov_items:
    put(ws_sum, ovr, 1, name)
    if isinstance(fml, str) and fml.startswith("="):
        # 数值类用 NUM4 通用格式（整数显示无小数问题可接受）
        put(ws_sum, ovr, 2, (fml, cache), fmt="#,##0.0000")
    else:
        put(ws_sum, ovr, 2, cache if cache is not None else fml, fmt="#,##0.0000")
    put(ws_sum, ovr, 3, note)
    ovr += 1
autowidth(ws_sum, [26, 16, 56])
wrap_all(ws_sum)
print("overview sheet done")

# ---- Sheet9 周转测算报告与建议 ----
rep_lines = [
    ("h", "棉朵BloomBaby 门店即时零售库存周转测算报告（2026-11）"),
    ("p", f"测算范围：{N_STORES}家即时配送门店×{N_SKUS}个高频应急SKU×{PERIOD_DAYS}天="
          f"{N_CELLS}个日粒度格；口径为门店可售库存（期末=期初+调入+取消回补-线上订单-POS-调出-临期下架），"
          "与中心仓月度成本口径周转相互独立。"),
    ("h", "一、总体结论"),
    ("p", f"全店月动销量{TOTAL_Q}件、月动销金额约{TOTAL_SALES_AMT}元；月均可售库存合计"
          f"{TOTAL_AVG_INV}件；全店周转天数{GRAND_TURNOVER}天、日周转次数"
          f"{float(q6(D(TOTAL_Q) / D(PERIOD_DAYS) / D(AVG_RAW)))}次。"),
    ("p", f"缺货日数合计{TOTAL_SO_DAYS}格（占{float(q6(D(TOTAL_SO_DAYS) / D(N_CELLS))) * 100:.2f}%），"
          f"按非缺货日均销外推估算缺货量{TOTAL_UNMET}件，缺货损失约{TOTAL_LOSS}元，"
          f"占月动销金额{float(q6(D(V_AGG_T) / D(RAW_SALES))) * 100:.2f}%。"),
    ("p", f"临期下架合计{TOTAL_DELIST}件；高峰缺口日数{TOTAL_GAP_DAYS}格，"
          f"高峰覆盖率{float(q6(D(N_CELLS - TOTAL_GAP_DAYS) / D(N_CELLS))) * 100:.2f}%；"
          "门店间调拨调入=调出闭合，盘点差异全部为0。"),
    ("h", "二、核心发现"),
    ("p", f"1）高周转补货不足：SKU级判定{SKU_VC['高周转补货不足']}个SKU"
          f"（周转天数<={TURNOVER_FAST_MAX}且缺货门店数>={STOCKOUT_MIN_DAYS // 2}），"
          f"门店×SKU对{FLAG_T['af']}对（周转<=8且缺货日数>={STOCKOUT_MIN_DAYS}）。"
          "纸尿裤/奶粉应急装（DB-EM01/DB-EM02/FM-EM01/FM-EM02）周转天数仅2.7~3.3天，"
          "却在全月约2/3天数处于缺货状态，属典型高周转断货，补货与调拨节奏严重滞后。"),
    ("p", f"2）低频占用过高：SKU级判定{SKU_VC['低频占用过高']}个SKU周转天数>={TURNOVER_SLOW_MIN}天，"
          f"门店×SKU对{FLAG_T['ag']}对；洗护、低频辅食与喂养配件SKU长期占用可售库存，"
          "其中FM-03/BS-300/CM-50/OR-01/FD-04五个SKU因剩余效期<=14天触发临期下架，"
          f"合计下架{TOTAL_DELIST}件，效期压力集中。"),
    ("p", f"3）效期风险：门店×SKU对{FLAG_T['ah']}对效期压力为高或当月发生下架；"
          "C类低频SKU剩余效期普遍短于其周转天数，按当前动销速度大概率在效期内无法售罄。"),
    ("p", f"4）高峰备货缺口：门店×SKU对{FLAG_T['ai']}对高峰缺口日数>={PEAK_GAP_MIN_DAYS}，"
          "叠加附件04履约时长在双11（11-11~11-13）高峰日拉长，即时配送高峰时段存在断货与履约超时双重风险。"),
    ("h", "三、管理建议"),
    ("p", "1）应急装补货：对DB-EM01/DB-EM02/FM-EM01/FM-EM02建立日频补货与安全库存重估，"
          "门店间以A类SKU为调拨优先方向，双11前完成库存前置。"),
    ("p", "2）低频SKU清理：对周转天数>=40天的13个SKU开展清货、门店间再分配与退换评估，"
          "优先处理剩余效期<=30天批次，压缩占用资金。"),
    ("p", "3）效期管理：将临期下架阈值前置至21天并联动临期调价/下架流程，"
          "避免C类SKU效期损失扩大。"),
    ("p", "4）高峰备货：按SKU峰值时段占比（附件04）设定高峰前日补货检查，"
          "对高峰缺口日数>=8的门店×SKU对收缩线上履约范围或提前补货。"),
    ("p", "5）口径提示：缺货量为保守下限估计（未含大促峰值修正）；"
          "本测算为门店日粒度可售库存口径，不替代中心仓月度成本口径周转分析。"),
]
rr = 4
for kind, text in rep_lines:
    if kind == "h":
        put(ws_rep, rr, 1, text, bold=True, fill=HDR_FILL)
        ws_rep.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    else:
        put(ws_rep, rr, 1, text)
        ws_rep.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
        ws_rep.row_dimensions[rr].height = 30
    rr += 1
autowidth(ws_rep, [4, 120])
wrap_all(ws_rep)
print("report sheet done")

# ---- 保存交付物（真实公式+OOXML缓存）----
deliv_path = os.path.join(DEL, "门店即时零售库存周转测算底稿.xlsx")
save_with_cache(wb, deliv_path)
print("deliverable saved:", deliv_path)

# ---- 语义复核：重开校验公式与缓存一致性 ----
import xml.etree.ElementTree as _ET
XNS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
with zipfile.ZipFile(deliv_path) as z:
    root = _ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
nf = bad = 0
for c_el in root.iter(XNS + "c"):
    if c_el.find(XNS + "f") is not None:
        nf += 1
        v_el = c_el.find(XNS + "v")
        if v_el is None or v_el.text is None:
            bad += 1
print("daily sheet formulas:", nf, "missing cache:", bad)
assert nf == N_CELLS * 5 and bad == 0, "日粒度台账公式/缓存不完整"

# ---- stats.json 与全局断言 ----
stats = {
    "task_id": TID,
    "period": [PERIOD_START.isoformat(), PERIOD_END.isoformat()],
    "stores": N_STORES, "skus": N_SKUS, "cats": len(CAT_ORDER),
    "cells": N_CELLS, "pairs": N_STORES * N_SKUS,
    "total_moves": TOTAL_Q, "total_avg_inv": float(TOTAL_AVG_INV),
    "grand_turnover_days": float(GRAND_TURNOVER),
    "grand_daily_turn": float(q6(D(TOTAL_Q) / D(PERIOD_DAYS) / D(AVG_RAW))),
    "stockout_days": TOTAL_SO_DAYS, "stockout_ratio": float(q6(D(TOTAL_SO_DAYS) / D(N_CELLS))),
    "so_sales": sum(p["so_sales"] for p in pair_stats.values()),
    "unmet_est": float(TOTAL_UNMET), "loss_amount": float(TOTAL_LOSS),
    "loss_ratio": float(q6(D(V_AGG_T) / D(RAW_SALES))),
    "sales_amount": float(TOTAL_SALES_AMT),
    "delist_qty": TOTAL_DELIST, "transfers": TIN_T,
    "gap_days": TOTAL_GAP_DAYS, "peak_coverage": float(q6(D(N_CELLS - TOTAL_GAP_DAYS) / D(N_CELLS))),
    "flag_pairs": {"af": FLAG_T["af"], "ag": FLAG_T["ag"], "ah": FLAG_T["ah"], "ai": FLAG_T["ai"]},
    "exc_pair_rows": pair_exc_rows, "exc_sku_rows": sku_exc_rows,
    "sku_verdicts": SKU_VC,
    "end_stock_total": END_T,
    "deliverable": "deliverables/门店即时零售库存周转测算底稿.xlsx",
    "attachments": sorted(os.listdir(ATT)),
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written")

# ---- 禁用词 XML 扫描（含xlsx内部XML）----
BANNED_TOKENS = ["朵芽", "Dooya", "dooya", "乐购优品"]
for root_dir, _, files in os.walk(PKG):
    for fn in files:
        if not fn.endswith(".xlsx"):
            continue
        fpath = os.path.join(root_dir, fn)
        with zipfile.ZipFile(fpath) as z:
            for n in z.namelist():
                if n.endswith((".xml", ".rels")):
                    data = z.read(n).decode("utf-8", "ignore")
                    for b in BANNED_TOKENS:
                        assert b not in data, f"{fn}:{n} 含禁用词 {b}"
print("brand scan OK")

# ---- 全局断言 ----
assert N_CELLS == N_STORES * N_SKUS * PERIOD_DAYS == 7200
assert TOTAL_Q > 0 and TOTAL_SO_DAYS > 0 and TOTAL_LOSS > 0
assert TOTAL_DELIST == sum(p["delist_total"] for p in pair_stats.values())
assert END_T == sum(p["end_stock"] for p in pair_stats.values())
assert TIN_T == sum(pair_flow[(si, ki)][1] for si in range(N_STORES) for ki in range(N_SKUS))
assert FLAG_T["af"] > 0 and FLAG_T["ag"] > 0, "应急装补货不足与低频占用过高必须同时存在"
assert SKU_VC["高周转补货不足"] >= 4 and SKU_VC["低频占用过高"] >= 10
# 盘点=期末恒等
for (si, ki), p in pair_stats.items():
    assert p["end_stock"] >= 0
print("ALL DONE")
