#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467471466276 本地补贴与活动工作流 > 筛选本地补贴对象（P1，meta_hit=true）
场景：2026 Q3 棉朵BloomBaby 欧洲（Amazon DE / Amazon UK）与拉美（Mercado Libre MX）
      45 个跨境 SKU × 站点单元（15个主力跨境SKU × 3站点）本地平台补贴对象筛选。
币种与汇率锚点：USD 为汇总结算主口径；严格采用 USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41。
业务焦点：VAT 税后净贡献、CE/UKCA/NOM 合规效期、跨境海空头程在途周期（<=28天截点）与递补机制。
与 T2（北美40单元耐用品USD）及 T7（国内双11 48单元纯CNY）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份6-Sheet公式联动xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037467471466276"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_STR = "2026-06-22"
ASOF_DATE = date(2026, 6, 22)
WIN_START = "2026-07-06"
WIN_END = "2026-08-30"
WIN_WEEKS = 8
ETA_CUTOFF_DAYS = 28
TRANSIT_FACTOR = Decimal("0.80")
COVER_MIN_WEEKS = Decimal("4.00")
CERT_MIN_DAYS = 150
SHELF_MIN_MONTHS = 12
MARGIN_MIN_PCT = Decimal("0.1500")
CONTRIB_MIN_USD = Decimal("1.00")
RATING_MIN = Decimal("4.3")
ROI_MIN = Decimal("1.20")
RETURN_MAX_PCT = Decimal("0.080")
MX_PRICE_MAX_ORIG = Decimal("1400.00")
MX_WEIGHT_MAX_KG = Decimal("4.50")

FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")
FX_MXN_CNY = Decimal("0.41")

HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="F2F4F8")
TITLE_FONT = Font(bold=True, size=12)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
HDR_FONT = Font(bold=True, size=10)
NOTE_FONT = Font(italic=True, size=9, color="444444")
THIN_SIDE = Side(border_style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ============ 精度与货币工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def orig_to_usd(amount, curr):
    amt = Decimal(str(amount))
    if curr == "EUR":
        return (amt * FX_EUR_CNY / FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if curr == "MXN":
        return (amt * FX_MXN_CNY / FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return amt.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def usd_to_cny(usd_val):
    return (Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None):
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                formula_str, cached_val = val
                cell = ws.cell(row=r, column=c_idx, value=formula_str)
                if formula_cache is not None and sheet_name is not None:
                    coord = f"{get_column_letter(c_idx)}{r}"
                    formula_cache[(sheet_name, coord)] = cached_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = HDR_FONT
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def put_note(ws, row, text, ncol=10):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def save_workbook_with_cache(wb, path, formula_cache):
    wb.save(path)
    if not formula_cache:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt

    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        name = s_el.attrib["name"]
        rid = s_el.attrib[f"{{{R_NS}}}id"]
        sheet_to_xml[name] = rid_to_target[rid]

    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
        xml_path = sheet_to_xml[sname]
        by_xml[xml_path][coord] = cval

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
        for name, content in files.items():
            zout.writestr(name, content)


# ============ 1. 站点宏观参数（附件03 源数据） ============
# (site_code, site_name, curr, vat_rate, pulse_coef, slot_cap, budget_pool_usd, warehouse, special_rule_desc)
SITES_DEF = [
    ("AMZ-DE", "Amazon DE", "EUR", 0.19, 1.25, 8, 42000.00, "FBA-EU-DE",
     "欧元EUR结算；19.0%德国VAT；CE/EU-GPSR效期>=150天；Rating>=4.3"),
    ("AMZ-UK", "Amazon UK", "USD", 0.20, 1.20, 8, 38000.00, "FBA-EU-UK",
     "亚马逊全球收款USD结算；20.0%英国VAT；UKCA/CE效期>=150天；Rating>=4.3"),
    ("ML-MX", "Mercado Libre MX", "MXN", 0.16, 1.30, 6, 22000.00, "ML-Full-MX",
     "墨西哥比索MXN结算；16.0%IVA；NOM/COFEPRIS效期>=150天；折后含税<=MXN1400且毛重<4.50kg；Rating>=4.3"),
]
SITE_MAP = {s[0]: {
    "code": s[0], "name": s[1], "curr": s[2], "vat": s[3], "pulse": s[4],
    "slot_cap": s[5], "budget_pool": s[6], "wh": s[7], "desc": s[8]
} for s in SITES_DEF}


# ============ 2. 15 个核心跨境 SKU 主数据（附件01 源数据） ============
# (sku, name, cat1, cat2, lifecycle, cogs_usd, weight_kg, std_sea_usd, exp_air_usd, last_roi, ret_rate, seasonal_aging, shelf_sensitive)
SKUS_DEF = [
    ("NB-DB01", "纸尿裤日用NB", "消耗品", "纸尿裤", "成熟期", 3.20, 0.90, 0.70, 2.30, 1.95, 0.021, "否", "否"),
    ("NB-Pull", "拉拉裤NB", "消耗品", "纸尿裤", "成熟期", 4.10, 1.00, 0.85, 2.55, 1.65, 0.028, "否", "否"),
    ("FW-80", "婴儿湿巾80抽", "消耗品", "湿巾", "成熟期", 1.10, 0.35, 0.35, 1.05, 1.88, 0.018, "否", "是"),
    ("BF-150", "防胀气奶瓶150ml", "喂养", "奶瓶", "成长期", 2.40, 0.25, 0.35, 1.00, 1.68, 0.026, "否", "否"),
    ("BF-250", "防胀气奶瓶250ml", "喂养", "奶瓶", "成长期", 2.80, 0.30, 0.40, 1.15, 1.54, 0.030, "否", "否"),
    ("SC-250", "吸管杯250ml", "喂养", "学饮杯", "成长期", 3.20, 0.30, 0.45, 1.25, 1.60, 0.029, "否", "否"),
    ("FM-02", "辅食料理机", "喂养电器", "辅食电器", "成长期", 24.00, 1.40, 2.80, 6.20, 1.48, 0.048, "否", "否"),
    ("BS-300", "二类婴儿洗发沐浴", "洗护", "洗护", "成熟期", 2.20, 0.40, 0.45, 1.40, 1.62, 0.025, "否", "是"),
    ("CM-50", "护臀膏50ml", "洗护", "护肤", "成熟期", 1.60, 0.15, 0.30, 0.90, 1.78, 0.019, "否", "是"),
    ("TP-02", "婴儿体温计额温枪", "健康", "监测", "成熟期", 7.20, 0.30, 0.80, 2.20, 1.58, 0.036, "否", "否"),
    ("MP-60", "隔尿床笠60×80", "家居", "床品", "成熟期", 2.80, 0.50, 0.65, 1.95, 1.56, 0.032, "否", "否"),
    ("BS-4P", "婴儿床品4件套", "家居", "床品", "成熟期", 11.00, 1.10, 2.40, 6.80, 1.52, 0.041, "否", "否"),
    ("CS-200", "提篮式安全座椅", "出行", "安全座椅", "成长期", 58.00, 5.20, 9.50, 24.00, 1.24, 0.076, "否", "否"),
    ("BB-1100", "双人折叠婴儿车", "出行", "婴儿车", "成长期", 132.00, 12.50, 18.50, 48.00, 1.05, 0.086, "否", "否"),
    ("CM-Winter", "加厚连体睡衣NB", "服饰", "服饰", "季节清尾", 5.20, 0.40, 0.90, 2.40, 1.26, 0.092, "是", "否"),
]
SKU_MAP = {s[0]: {
    "sku": s[0], "name": s[1], "cat1": s[2], "cat2": s[3], "lifecycle": s[4],
    "cogs": s[5], "weight": s[6], "std_sea": s[7], "exp_air": s[8],
    "last_roi": s[9], "ret_rate": s[10], "seasonal_aging": s[11], "shelf_sensitive": s[12],
} for s in SKUS_DEF}


# ============ 3. 45 个 SKU×站点原始运营、仓配、合规与定价表（附件02 & 附件03 源数据） ============
# 格式: (sku, site, weekly_sales_base, local_qty, inbound_mode, transit_qty, freight_usd, eta_days,
#        cert_type, cert_status, cert_days, shelf_m, rating, list_orig, disc_pct, plat_share, comm_rate, fulfill_orig)
UNITS_RAW = [
    # ---------- AMZ-DE (EUR, VAT 19%, pulse 1.25, cap 8) ----------
    ("NB-DB01", "AMZ-DE", 220, 920, "海运整柜", 420, 0.70, 20, "CE+EU-GPSR", "有效", 310, 99, 4.6, 12.90, 0.20, 0.25, 0.150, 2.85),
    ("NB-Pull", "AMZ-DE", 90, 220, "海运整柜", 480, 0.85, 36, "CE+EU-GPSR", "有效", 290, 99, 4.5, 14.90, 0.15, 0.30, 0.150, 2.95),
    ("FW-80", "AMZ-DE", 240, 1180, "海运整柜", 500, 0.35, 18, "CE+CPNP", "有效", 360, 22, 4.8, 5.90, 0.15, 0.30, 0.150, 1.35),
    ("BF-150", "AMZ-DE", 140, 620, "空运快线", 300, 1.00, 10, "CE+LFGB", "有效", 340, 99, 4.7, 10.50, 0.15, 0.30, 0.150, 2.05),
    ("BF-250", "AMZ-DE", 110, 480, "海运拼箱", 260, 0.40, 22, "CE+LFGB", "有效", 340, 99, 4.6, 11.90, 0.15, 0.30, 0.150, 2.25),
    ("SC-250", "AMZ-DE", 85, 420, "海运拼箱", 180, 0.45, 21, "CE+LFGB", "有效", 280, 99, 4.1, 14.50, 0.15, 0.30, 0.150, 2.40),
    ("FM-02", "AMZ-DE", 48, 210, "空运快线", 120, 6.20, 11, "CE-LVD/EMC+LFGB", "有效", 320, 99, 4.5, 79.00, 0.15, 0.30, 0.150, 6.80),
    ("BS-300", "AMZ-DE", 150, 680, "海运拼箱", 350, 0.45, 24, "CE+CPNP", "有效", 300, 18, 4.6, 10.90, 0.15, 0.30, 0.150, 2.20),
    ("CM-50", "AMZ-DE", 170, 790, "海运拼箱", 400, 0.30, 19, "CE+CPNP", "有效", 330, 20, 4.8, 9.50, 0.15, 0.30, 0.150, 1.65),
    ("TP-02", "AMZ-DE", 75, 340, "空运快线", 160, 2.20, 9, "CE-MDR", "有效", 410, 99, 4.6, 33.90, 0.15, 0.30, 0.150, 3.30),
    ("MP-60", "AMZ-DE", 105, 510, "海运拼箱", 240, 0.65, 25, "CE+OEKO-TEX", "有效", 260, 99, 4.5, 11.90, 0.15, 0.30, 0.150, 2.45),
    ("BS-4P", "AMZ-DE", 55, 290, "海运整柜", 150, 2.40, 26, "CE+OEKO-TEX", "有效", 275, 99, 4.4, 34.90, 0.20, 0.25, 0.150, 4.50),
    ("CS-200", "AMZ-DE", 24, 140, "海运整柜", 60, 9.50, 24, "CE-ECE-R129", "有效", 380, 99, 4.5, 129.00, 0.20, 0.25, 0.150, 11.80),
    ("BB-1100", "AMZ-DE", 10, 45, "无在途", 0, 18.50, 0, "CE-EN1888", "有效", 220, 99, 4.2, 269.00, 0.20, 0.25, 0.150, 18.00),
    ("CM-Winter", "AMZ-DE", 40, 320, "无在途", 0, 0.90, 0, "CE+OEKO-TEX", "有效", 210, 99, 4.1, 21.90, 0.25, 0.20, 0.150, 2.60),

    # ---------- AMZ-UK (USD, VAT 20%, pulse 1.20, cap 8) ----------
    ("NB-DB01", "AMZ-UK", 180, 810, "海运整柜", 380, 0.70, 21, "UKCA/CE+UKRP", "有效", 300, 99, 4.6, 13.80, 0.16, 0.30, 0.150, 2.95),
    ("NB-Pull", "AMZ-UK", 82, 210, "空运快线", 390, 2.55, 11, "UKCA/CE+UKRP", "有效", 285, 99, 4.5, 17.50, 0.15, 0.30, 0.150, 3.10),
    ("FW-80", "AMZ-UK", 210, 1020, "海运整柜", 420, 0.35, 19, "UKCA+OPSS-SCPN", "有效", 350, 21, 4.8, 6.80, 0.15, 0.30, 0.150, 1.50),
    ("BF-150", "AMZ-UK", 125, 590, "空运快线", 240, 1.00, 10, "UKCA+UK-FCM", "有效", 330, 99, 4.7, 11.90, 0.15, 0.30, 0.150, 2.15),
    ("BF-250", "AMZ-UK", 95, 440, "海运拼箱", 200, 0.40, 23, "UKCA+UK-FCM", "有效", 330, 99, 4.6, 13.50, 0.15, 0.30, 0.150, 2.35),
    ("SC-250", "AMZ-UK", 76, 360, "海运拼箱", 160, 0.45, 22, "UKCA+UK-FCM", "有效", 270, 99, 4.5, 16.50, 0.15, 0.30, 0.150, 2.55),
    ("FM-02", "AMZ-UK", 67, 186, "空运快线", 160, 6.20, 12, "UKCA-Electrical", "有效", 280, 99, 4.5, 86.00, 0.15, 0.30, 0.150, 7.20),
    ("BS-300", "AMZ-UK", 130, 610, "海运拼箱", 280, 0.45, 24, "UKCA+OPSS-SCPN", "有效", 290, 17, 4.6, 12.20, 0.15, 0.30, 0.150, 2.40),
    ("CM-50", "AMZ-UK", 150, 720, "海运拼箱", 300, 0.30, 20, "UKCA+OPSS-SCPN", "有效", 315, 19, 4.8, 10.80, 0.15, 0.30, 0.150, 1.85),
    ("TP-02", "AMZ-UK", 68, 340, "空运快线", 140, 2.20, 10, "UKCA-Medical(过渡)", "有效", 115, 99, 4.6, 36.50, 0.15, 0.30, 0.150, 3.60),
    ("MP-60", "AMZ-UK", 92, 430, "海运拼箱", 220, 0.65, 25, "UKCA+OEKO-TEX", "有效", 250, 99, 4.5, 13.80, 0.15, 0.30, 0.150, 2.65),
    ("BS-4P", "AMZ-UK", 50, 190, "空运快线", 170, 6.80, 11, "UKCA+OEKO-TEX", "有效", 270, 99, 4.5, 38.50, 0.20, 0.25, 0.150, 4.80),
    ("CS-200", "AMZ-UK", 22, 110, "海运整柜", 50, 9.50, 25, "UKCA-ECE-R129", "有效", 365, 99, 4.5, 155.00, 0.16, 0.30, 0.150, 12.80),
    ("BB-1100", "AMZ-UK", 8, 38, "无在途", 0, 18.50, 0, "UKCA-EN1888", "有效", 210, 99, 4.2, 295.00, 0.20, 0.25, 0.150, 19.50),
    ("CM-Winter", "AMZ-UK", 35, 280, "无在途", 0, 0.90, 0, "UKCA+OEKO-TEX", "有效", 200, 99, 4.1, 24.50, 0.25, 0.20, 0.150, 2.85),

    # ---------- ML-MX (MXN, IVA 16%, pulse 1.30, cap 6) ----------
    ("NB-DB01", "ML-MX", 160, 740, "海运整柜", 320, 0.70, 24, "NOM-141-SSA1", "有效", 260, 99, 4.6, 229.00, 0.15, 0.30, 0.165, 42.00),
    ("NB-Pull", "ML-MX", 75, 180, "海运整柜", 360, 0.85, 42, "NOM-141-SSA1", "有效", 240, 99, 4.4, 269.00, 0.15, 0.30, 0.165, 45.00),
    ("FW-80", "ML-MX", 190, 960, "海运整柜", 380, 0.35, 22, "NOM-141+COFEPRIS", "有效", 310, 19, 4.7, 115.00, 0.15, 0.30, 0.165, 24.00),
    ("BF-150", "ML-MX", 110, 490, "空运快线", 240, 1.00, 12, "NOM-050+COFEPRIS", "有效", 295, 99, 4.7, 219.00, 0.15, 0.30, 0.165, 36.00),
    ("BF-250", "ML-MX", 90, 415, "海运拼箱", 240, 0.40, 29, "NOM-050+COFEPRIS", "有效", 295, 99, 4.6, 239.00, 0.15, 0.30, 0.165, 38.00),
    ("SC-250", "ML-MX", 72, 340, "空运快线", 160, 1.25, 14, "NOM-050-SCFI", "有效", 250, 99, 4.6, 299.00, 0.15, 0.30, 0.165, 42.00),
    ("FM-02", "ML-MX", 40, 190, "海运拼箱", 100, 2.80, 25, "NOM-003-SCFI", "待取证", 0, 99, 4.5, 1299.00, 0.15, 0.30, 0.165, 110.00),
    ("BS-300", "ML-MX", 105, 540, "海运拼箱", 220, 0.45, 26, "NOM-141+COFEPRIS", "有效", 265, 9, 4.5, 215.00, 0.15, 0.30, 0.165, 38.00),
    ("CM-50", "ML-MX", 125, 630, "海运拼箱", 260, 0.30, 23, "NOM-141+COFEPRIS", "有效", 290, 18, 4.8, 189.00, 0.15, 0.30, 0.165, 29.00),
    ("TP-02", "ML-MX", 50, 260, "空运快线", 120, 2.20, 13, "NOM-001+COFEPRIS", "有效", 240, 99, 4.5, 479.00, 0.22, 0.25, 0.165, 58.00),
    ("MP-60", "ML-MX", 80, 390, "海运拼箱", 180, 0.65, 26, "NOM-004-SE", "有效", 230, 99, 4.4, 179.00, 0.20, 0.25, 0.165, 48.00),
    ("BS-4P", "ML-MX", 36, 180, "海运整柜", 90, 2.40, 25, "NOM-004-SE", "有效", 245, 99, 4.2, 1729.00, 0.15, 0.30, 0.165, 145.00),
    ("CS-200", "ML-MX", 18, 95, "海运整柜", 40, 9.50, 26, "NOM-050-SCFI", "有效", 310, 99, 4.4, 3165.00, 0.15, 0.30, 0.165, 240.00),
    ("BB-1100", "ML-MX", 6, 30, "无在途", 0, 18.50, 0, "NOM-050-SCFI", "有效", 190, 99, 4.1, 4999.00, 0.20, 0.25, 0.165, 360.00),
    ("CM-Winter", "ML-MX", 28, 220, "无在途", 0, 0.90, 0, "NOM-004-SE", "有效", 180, 99, 4.0, 429.00, 0.25, 0.20, 0.165, 45.00),
]
assert len(UNITS_RAW) == 45


# ============ 4. 写 5 份原始/规则附件（attachments/） ============
# --- 附件01：跨境SKU主数据与历史绩效表 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 2026 Q3 欧拉美跨境主力 SKU 主数据与上期补贴绩效表", 6)
put_note(ws1, 2, f"基准时间：{ASOF_STR} | 品牌：棉朵BloomBaby | 收录15个跨境核心SKU（覆盖7大类目）的基础成本、毛重与上期跨境补贴绩效。", 6)

ws1_sku = wb1.create_sheet("SKU主数据与上期绩效")
sku_rows = []
for s in SKUS_DEF:
    sku_rows.append(list(s))
write_sheet_table(
    ws1_sku, 1,
    ["SKU编码", "商品名称", "一级类目", "二级类目", "生命周期", "采购成本(USD)", "单件毛重(kg)",
     "标准海运头程(USD)", "空运加急头程(USD)", "上期跨境补贴ROI", "近90天不良退货率", "季节高库龄风险", "是否效期敏感品"],
    sku_rows,
    fmts={6: "#,##0.00", 7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00", 11: "0.0%"},
    widths=[11, 20, 11, 11, 10, 14, 12, 16, 16, 15, 16, 15, 14]
)
wb1.save(os.path.join(ATT, "附件01_跨境SKU主数据与历史绩效表.xlsx"))

# --- 附件02：三站点仓配在途与合规效期明细 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 2026 Q3 欧拉美三站点海外仓现货、海空在途与合规效期快照", 6)
put_note(ws2, 2, f"库存与合规快照基准日：{ASOF_STR}；覆盖 Amazon DE (FBA-EU-DE)、Amazon UK (FBA-EU-UK)、Mercado Libre MX (ML-Full-MX) 共 45 个 SKU×站点单元。", 6)

ws2_det = wb2.create_sheet("45单元仓配与合规明细")
det2_rows = []
for idx, r in enumerate(UNITS_RAW, 1):
    sku, site, w_base, lqty, imode, tqty, fr_usd, eta_d, ctype, cstat, cdays, smonth, rating, *_ = r
    eta_date = (ASOF_DATE + timedelta(days=eta_d)).isoformat() if tqty > 0 else "无在途"
    cert_exp = (ASOF_DATE + timedelta(days=cdays)).isoformat() if cdays > 0 else "未取证"
    det2_rows.append([
        f"U-{idx:02d}", sku, SKU_MAP[sku]["name"], site, SITE_MAP[site]["wh"],
        w_base, lqty, imode, tqty, fr_usd, eta_d, eta_date,
        ctype, cstat, cert_exp, cdays, smonth, rating
    ])
write_sheet_table(
    ws2_det, 1,
    ["单元ID", "SKU编码", "商品名称", "站点代码", "对应海外仓", "当前日常周均销量(件)", "本地仓现货库存(件)",
     "在途头程方式", "在途补货件数", "单件实际头程费(USD)", "预计到港剩余天数(ETA)", "预计入仓日期",
     "核心合规认证类型", "合规持证状态", "证书到期日", "证书剩余有效天数", "批次剩余保质期(月)", "站点Listing评分"],
    det2_rows,
    fmts={6: "#,##0", 7: "#,##0", 9: "#,##0", 10: "#,##0.00", 11: "#,##0", 16: "#,##0", 17: "#,##0", 18: "0.0"},
    widths=[9, 11, 20, 10, 14, 18, 16, 12, 12, 16, 18, 13, 18, 12, 13, 15, 16, 15]
)
wb2.save(os.path.join(ATT, "附件02_三站点仓配在途与合规效期明细.xlsx"))

# --- 附件03：三站点定价VAT税率与补贴方案表 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "站点宏观参数与汇率"
write_title(ws3, "附件03 · 2026 Q3 欧拉美三站点宏观汇率、VAT税率、补贴名额与定价费率明细", 9)
put_note(ws3, 2, f"活动窗口：{WIN_START}~{WIN_END}（{WIN_WEEKS}周）；统一汇率锚点：USD/CNY={FX_USD_CNY}、EUR/CNY={FX_EUR_CNY}、MXN/CNY={FX_MXN_CNY}。", 9)

ws3.cell(row=3, column=1, value="一、三大汇率锚点表").font = SECT_FONT
fx_rows = [
    ["USD/CNY", float(FX_USD_CNY), "汇总主口径美元兑人民币汇率"],
    ["EUR/CNY", float(FX_EUR_CNY), "欧洲Amazon DE欧元兑人民币汇率（EUR→USD = 7.80/7.10）"],
    ["MXN/CNY", float(FX_MXN_CNY), "拉美Mercado Libre MX比索兑人民币汇率（MXN→USD = 0.41/7.10）"],
]
r3_next = write_sheet_table(ws3, 4, ["汇率对", "锚定汇率", "使用说明"], fx_rows, fmts={2: "0.00"}, widths=[14, 12, 54])

ws3.cell(row=r3_next + 2, column=1, value="二、三站点活动配置与专项门槛参数").font = SECT_FONT
site_rows = [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8]] for s in SITES_DEF]
write_sheet_table(
    ws3, r3_next + 3,
    ["站点代码", "站点名称", "结算币种", "VAT/IVA税率", "Q3活动脉冲系数", "补贴名额上限", "品牌自担补贴预算池(USD)", "对应海外仓", "站点核算与准入说明"],
    site_rows,
    fmts={4: "0.0%", 5: "0.00", 6: "#,##0", 7: "#,##0.00"},
    widths=[11, 18, 10, 12, 14, 13, 20, 14, 56]
)

ws3_pr = wb3.create_sheet("45单元定价与费率明细")
pr_rows = []
for idx, r in enumerate(UNITS_RAW, 1):
    sku, site, *_, l_orig, d_pct, p_share, comm_r, f_orig = r
    curr = SITE_MAP[site]["curr"]
    pr_rows.append([
        f"U-{idx:02d}", sku, SKU_MAP[sku]["name"], site, curr,
        l_orig, d_pct, p_share, round(1.0 - p_share, 2), comm_r, f_orig
    ])
write_sheet_table(
    ws3_pr, 1,
    ["单元ID", "SKU编码", "商品名称", "站点代码", "结算币种", "日常含税零售价(原币)",
     "补贴总折扣率", "平台补贴共担比例", "品牌补贴自担比例", "平台佣金率", "本地尾程FBA/Full费(原币)"],
    pr_rows,
    fmts={6: "#,##0.00", 7: "0.0%", 8: "0.0%", 9: "0.0%", 10: "0.0%", 11: "#,##0.00"},
    widths=[9, 11, 20, 10, 10, 18, 13, 15, 15, 12, 20]
)
wb3.save(os.path.join(ATT, "附件03_三站点定价VAT税率与补贴方案表.xlsx"))

# --- 附件04：备选递补协议与上期风险参考 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "备选池与递补协议"
write_title(ws4, "附件04 · 2026 Q3 欧拉美本地补贴备选池递补协议与跨境风险指引", 5)
put_note(ws4, 2, "规范备选池建库逻辑、触发递补的四类条件、递补排队次序及空缺名额解锁策略。", 5)

prot_rows = [
    ["SUB-P01", "备选池准入条件", "严格通过 SEL-01~SEL-05 全部硬闸门，但在站点内按 VAT 税后净贡献率降序排名超过站点名额上限（DE/UK>8，MX>6）的单元自动进入备选池。", "海外运营中心", "自动入池"],
    ["SUB-P02", "正常递补触发条件", "①已入选单元活动前现货/有效在途跌破 4.00 周；②入选品证书意外临期或被下架；③活动前4周爆单提前耗尽 80% 库存；④入选品站点评分跌破 4.3。", "促销数据分析师", "T+1日触发"],
    ["SUB-P03", "确定性递补队列", "仅限同站点备选池内按「VAT 税后净贡献率降序 → 单件 VAT 税后净贡献额降序 → 覆盖周数降序 → SKU 升序」依次递补（如 DE-B01 及同站点后续入池备选顺位）。", "渠道运营分析", "严格顺位"],
    ["SUB-P04", "递补预算校验", "递补单元上线前必须核验站点「品牌自担补贴预算池」剩余可用额度 >= 递补单元剩余周期预估品牌补贴额，缺口时从释放的被替换品预算中承接。", "补贴策略专员", "预算闭环"],
    ["SUB-P05", "空缺名额与零备选解锁", "若站点通过全闸门单元数 < 名额上限（如 AMZ-UK 空缺席位）或备选池为0（零风险缓冲），优先排查仅单一硬闸门边缘失败单元（如净贡献率贴近15%、覆盖略低于4周、ETA超截点1天或临缺认证），通过微调让利/共担、空运改道或加急取证解锁。", "海外运营中心", "7天补救窗"],
]
write_sheet_table(ws4, 4, ["协议编号", "条款名称", "执行细则与触发标准", "主责角色", "时效要求"],
                  prot_rows, widths=[11, 20, 68, 16, 12])

ws4_risk = wb4.create_sheet("跨境风险预警指引")
risk_rows = [
    ["RISK-01", "海运超截点失真风险", "ETA > 28天（晚于2026-07-20入仓）的海运在途不可计入当期活动库存保障，严禁将远期海运件数虚计为可售周数。", "在途截点核验"],
    ["RISK-02", "空运保时效侵蚀利润", "部分中等客单价/中等重量SKU虽改走空运快线通过ETA<=28天与4.00周覆盖门槛，但高空运头程费会击穿15.0% VAT税后净贡献红线。", "时效与利润联动"],
    ["RISK-03", "合规效期与批次效期双门禁", "医疗/电器/洗护须同时满足证书剩余>=150天（覆盖Q3活动及售后缓冲）与洗护敏感品剩余保质期>=12个月，防活动中途断证下架。", "合规效期双检"],
    ["RISK-04", "高ROI耗材被利润闸门或排序挤出", "高ROI但单价低/折扣大/尾程占比高的日用耗材既可能在SEL-04因税后净贡献率贴线略低于15.0%被硬拦截，也可能通过后因净贡献率偏低被挤入备选池，须在复盘与递补环节兼顾ROI权重。", "排序口径警示"],
]
write_sheet_table(ws4_risk, 1, ["风险编号", "风险类型", "业务机理与审计关注点", "管控动作"],
                  risk_rows, widths=[11, 24, 68, 16])
wb4.save(os.path.join(ATT, "附件04_备选递补协议与上期风险参考.xlsx"))

# --- 附件05：筛选口径与规则标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 2026 Q3 欧拉美本地平台补贴对象筛选口径与规则标准（SEL-01~SEL-06）", 5)
put_note(ws5, 2, f"基准日：{ASOF_STR}；活动期：{WIN_START}~{WIN_END}（{WIN_WEEKS}周）；三大汇率：USD/CNY={FX_USD_CNY}、EUR/CNY={FX_EUR_CNY}、MXN/CNY={FX_MXN_CNY}。Amazon UK 采用全球收款 USD 口径，Amazon DE 采用 EUR，Mercado Libre MX 采用 MXN。", 5)

ws5_rules = wb5.create_sheet("筛选规则(SEL-01~SEL-06)")
RULES = [
    ("SEL-01", "SKU 级基础准入闸门",
     "对附件01全部15个SKU执行全站点前置淘汰（且关系）：① 季节高库龄风险 = \"否\"；② 近90天不良退货率 <= 8.0%；③ 上期跨境补贴ROI >= 1.20。任一不达标则该SKU下属3个站点单元全部在SEL-01排除。",
     "15个SKU（45单元前置）"),
    ("SEL-02", "合规认证与效期双门禁",
     "对过SEL-01的SKU×站点单元核验：① 核心合规持证状态 = \"有效\" 且 自2026-06-22起证书剩余有效天数 >= 150天（确保覆盖Q3活动及售后窗口）；② 若SKU为效期敏感品（是），当地仓库存批次剩余保质期须 >= 12个月；非效期敏感品豁免保质期校核。",
     "SKU×站点单元"),
    ("SEL-03", "海空头程截点与覆盖保障",
     "① 若在途方式 != \"无在途\" 且 预计到港剩余天数(ETA) <= 28天（即2026-07-20前入仓），有效在途库存 = ROUND(在途件数 × 0.80, 0)；否则有效在途库存 = 0；"
     "② 活动有效保障库存 = 本地仓现货库存 + 有效在途库存；③ 活动周均预测销量 = ROUND(日常周均销量 × 站点活动脉冲系数, 2)；"
     "④ 可售覆盖周数 = ROUND(活动有效保障库存 / 活动周均预测销量, 2)，必须 >= 4.00周。",
     "SKU×站点单元"),
    ("SEL-04", "VAT 税后净贡献与汇算闸门",
     "统一折算 USD（ROUND_HALF_UP 至分）：EUR→USD = ROUND(原币×7.80/7.10, 2)，MXN→USD = ROUND(原币×0.41/7.10, 2)，USD保留2位。"
     "① 折后买家含税价(原币) = ROUND(日常含税价 × (1 - 总折扣率), 2)，折算折后含税价(USD)；② 总让利(USD) = 日常含税价(USD) - 折后含税价(USD)；"
     "③ 平台补贴补回(USD) = ROUND(总让利(USD) × 平台共担比例, 2)，品牌自担补贴(USD) = ROUND(总让利(USD) - 平台补贴补回(USD), 2)；"
     "④ 商家含税实收(USD) = 折后含税价(USD) + 平台补贴补回(USD)；⑤ VAT价内税(USD) = ROUND(商家含税实收 × VAT税率 / (1 + VAT税率), 2)；"
     "⑥ VAT税后净营收(USD) = 商家含税实收(USD) - VAT价内税(USD)；⑦ 平台佣金(USD) = ROUND(商家含税实收 × 佣金率, 2)；"
     "⑧ 单件VAT税后净贡献额(USD) = ROUND(VAT税后净营收 - 采购COGS - 单件实际头程 - 平台佣金 - 本地尾程履约折USD, 2)；"
     "⑨ VAT税后净贡献率 = ROUND(单件VAT税后净贡献额 / VAT税后净营收, 4)。准入门槛：VAT税后净贡献率 >= 15.00% 且 单件VAT税后净贡献额 >= $1.00。",
     "SKU×站点单元"),
    ("SEL-05", "站点平台专项门槛",
     "① 全站点Listing评分必须 >= 4.3星；② ML-MX 站点额外执行拉美轻中件与价位上限：折后含税零售价 <= MXN 1,400.00 且 单件毛重 < 4.50kg。",
     "SKU×站点单元"),
    ("SEL-06", "站点名额排序截断与递补",
     "同时通过 SEL-01~SEL-05 全部硬闸门的单元进入站点内排序：按「VAT税后净贡献率降序 → 单件VAT税后净贡献额降序 → 可售覆盖周数降序 → SKU编码升序」排序。"
     "排名前 N 位（AMZ-DE=8、AMZ-UK=8、ML-MX=6）判定为「入选」；排名 > N 的过闸门单元判定为「备选」进入站点备选池；未过任一硬闸门判定为「排除」。"
     "入选单元按 活动8周预估销量 = ROUND(活动周均销量 × 8, 0) 计算Q3品牌补贴总额、平台补贴总额及VAT税后净贡献总额；各单元/站点分别按 ROUND(USD × 7.10, 2) 折算 CNY 后累加（汇总CNY存在¥0.01级四舍五入尾差属分单元累加正常口径）。",
     "分站点排名与预算闭环"),
]
write_sheet_table(ws5_rules, 1, ["规则编号", "规则名称", "规则与精确公式全文", "适用范围"], RULES, widths=[9, 24, 118, 22])

ws5_acc = wb5.create_sheet("验收标准(AC-01~AC-08)")
ACCS = [
    ("AC-01", "范围与漏斗自洽", "45个SKU×站点单元（15 SKU × 3站点）全量覆盖，入选+备选+排除=45，漏斗逐级递减口径清晰无遗漏"),
    ("AC-02", "SEL-01 前置淘汰准确", "精确识别并全站点淘汰2个SKU（BB-1100、CM-Winter，共6单元），剩余39单元进入站点级筛选"),
    ("AC-03", "合规与批次效期准确", "准确识别AMZ-UK TP-02（剩余115天<150天）、ML-MX FM-02（缺NOM-003）及ML-MX BS-300（效期9个月<12个月）"),
    ("AC-04", "海空头程截点计算正确", "严格执行ETA<=28天计80%在途、>28天计0；准确识别DE NB-Pull、MX BF-250（29天卡截点1天）与UK FM-02（3.91周差0.09周）"),
    ("AC-05", "多币折算与VAT净贡献精确", "EUR(7.80/7.10)/MXN(0.41/7.10)/USD三币折算与19%/20%/16% VAT价内提取零误差；识别UK BS-4P空运保时效但利润跌破15%、UK NB-DB01(14.89%)贴线拦截及MX MP-60(-1.19%)负贡献"),
    ("AC-06", "站点专项规则与排序准确", "ML-MX重价限制（CS-200/BS-4P）及DE SC-250评分4.1拦截准确；站点内按VAT税后净贡献率降序截取DE 8（实过9→8入选+1备选）/UK 8（实过7→7入选空1席）/MX 6（实过6→6入选0备选）"),
    ("AC-07", "备选池与风险洞察完备", "输出全部备选单元及递补顺位（DE-B01 BS-4P），揭示高ROI耗材NB-DB01（ROI 1.95最高）在UK因14.89%贴线被SEL-04拦截致AMZ-UK第8席空缺，以及AMZ-UK空缺解锁与ML-MX零备选风险补救路径"),
    ("AC-08", "全链路公式化与数字一致", "交付物6个Sheet含真实Excel公式并相互勾稽，USD/CNY（×7.10）预算合计与stats.json、正文报告100%吻合"),
]
write_sheet_table(ws5_acc, 1, ["验收编号", "验收项", "验收标准"], ACCS, widths=[10, 22, 98])
wb5.save(os.path.join(ATT, "附件05_筛选口径与规则标准.xlsx"))


# ============ 5. 自下而上真实重算全部业务指标 ============
# 先对 SKU 级执行 SEL-01
SKU_RESULTS = {}
for s in SKUS_DEF:
    sku = s[0]
    m = SKU_MAP[sku]
    fails = []
    if m["seasonal_aging"] != "否":
        fails.append("季节高库龄风险=是")
    if Decimal(str(m["ret_rate"])) > RETURN_MAX_PCT:
        fails.append(f"退货率{m['ret_rate']*100:.1f}%>8.0%")
    if Decimal(str(m["last_roi"])) < ROI_MIN:
        fails.append(f"上期ROI {m['last_roi']:.2f}<1.20")
    SKU_RESULTS[sku] = {
        **m,
        "sel01_pass": len(fails) == 0,
        "sel01_reason": "通过" if not fails else "；".join(fails),
    }

# 计算 45 个单元全链路指标
UNITS_CALC = []
for idx, r in enumerate(UNITS_RAW, 1):
    (sku, site, w_base, lqty, imode, tqty, fr_usd, eta_d,
     ctype, cstat, cdays, smonth, rating, l_orig, d_pct, p_share, comm_r, f_orig) = r
    uid = f"U-{idx:02d}"
    sm = SITE_MAP[site]
    km = SKU_RESULTS[sku]
    curr = sm["curr"]
    vat_r = Decimal(str(sm["vat"]))
    pulse = Decimal(str(sm["pulse"]))

    # SEL-03 头程与覆盖
    eta_eligible = (imode != "无在途") and (tqty > 0) and (eta_d <= ETA_CUTOFF_DAYS)
    eff_transit = int((Decimal(tqty) * TRANSIT_FACTOR).quantize(Decimal("1"), rounding=ROUND_HALF_UP)) if eta_eligible else 0
    eff_stock = lqty + eff_transit
    promo_weekly = (Decimal(w_base) * pulse).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    cover_weeks = (Decimal(eff_stock) / promo_weekly).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # SEL-04 定价、VAT 与单位净贡献（严格 ROUND_HALF_UP 与 Excel 公式同步）
    l_orig_d = d2(l_orig)
    d_pct_d = Decimal(str(d_pct))
    p_share_d = Decimal(str(p_share))
    comm_r_d = Decimal(str(comm_r))
    f_orig_d = d2(f_orig)

    list_usd = orig_to_usd(l_orig_d, curr)
    promo_orig = (l_orig_d * (Decimal("1") - d_pct_d)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    promo_usd = orig_to_usd(promo_orig, curr)
    tot_disc_usd = (list_usd - promo_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    plat_sub_usd = (tot_disc_usd * p_share_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    brand_sub_usd = (tot_disc_usd - plat_sub_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    seller_gross_usd = (promo_usd + plat_sub_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    vat_usd = (seller_gross_usd * vat_r / (Decimal("1") + vat_r)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    net_rev_usd = (seller_gross_usd - vat_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    cogs_usd = d2(km["cogs"])
    freight_usd = d2(fr_usd)
    comm_usd = (seller_gross_usd * comm_r_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    fulfill_usd = orig_to_usd(f_orig_d, curr)
    net_contrib_usd = (net_rev_usd - cogs_usd - freight_usd - comm_usd - fulfill_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    net_margin = (net_contrib_usd / net_rev_usd).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

    # 逐闸门判定（既保留独立穿透结果，也计算漏斗第一失败闸门）
    p_sel01 = km["sel01_pass"]
    p_sel02 = (cstat == "有效") and (cdays >= CERT_MIN_DAYS) and (km["shelf_sensitive"] == "否" or smonth >= SHELF_MIN_MONTHS)
    p_sel03 = (cover_weeks >= COVER_MIN_WEEKS)
    p_sel04 = (net_margin >= MARGIN_MIN_PCT) and (net_contrib_usd >= CONTRIB_MIN_USD)
    if site == "ML-MX":
        p_sel05 = (Decimal(str(rating)) >= RATING_MIN) and (promo_orig <= MX_PRICE_MAX_ORIG) and (Decimal(str(km["weight"])) < MX_WEIGHT_MAX_KG)
    else:
        p_sel05 = (Decimal(str(rating)) >= RATING_MIN)

    all_pass = p_sel01 and p_sel02 and p_sel03 and p_sel04 and p_sel05

    # 详细失败原因（穿透全部未过闸门）
    fail_gates = []
    fail_notes = []
    if not p_sel01:
        fail_gates.append("SEL-01")
        fail_notes.append(f"SEL-01({km['sel01_reason']})")
    if not p_sel02:
        fail_gates.append("SEL-02")
        r2 = []
        if cstat != "有效" or cdays < CERT_MIN_DAYS:
            r2.append(f"{ctype}{cstat}/剩余{cdays}天<150天")
        if km["shelf_sensitive"] == "是" and smonth < SHELF_MIN_MONTHS:
            r2.append(f"批次效期{smonth}月<12月")
        fail_notes.append(f"SEL-02({'；'.join(r2)})")
    if not p_sel03:
        fail_gates.append("SEL-03")
        t_note = f"ETA={eta_d}天>28天截点致在途归0" if (tqty > 0 and not eta_eligible) else "现货+有效在途不足"
        fail_notes.append(f"SEL-03(覆盖{float(cover_weeks):.2f}周<4.00周,{t_note})")
    if not p_sel04:
        fail_gates.append("SEL-04")
        fail_notes.append(f"SEL-04(税后净贡献率{float(net_margin)*100:.2f}%<15.0%或净贡献${float(net_contrib_usd):.2f}<$1)")
    if not p_sel05:
        fail_gates.append("SEL-05")
        r5 = []
        if Decimal(str(rating)) < RATING_MIN:
            r5.append(f"评分{rating}<4.3")
        if site == "ML-MX" and promo_orig > MX_PRICE_MAX_ORIG:
            r5.append(f"折后MXN{float(promo_orig):,.0f}>1,400")
        if site == "ML-MX" and Decimal(str(km["weight"])) >= MX_WEIGHT_MAX_KG:
            r5.append(f"毛重{km['weight']}kg>=4.5kg")
        fail_notes.append(f"SEL-05({'；'.join(r5)})")

    first_fail = fail_gates[0] if fail_gates else "通过"
    est_8w_units = int((promo_weekly * Decimal(WIN_WEEKS)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    est_gmv_usd = (promo_usd * Decimal(est_8w_units)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    est_net_rev_usd = (net_rev_usd * Decimal(est_8w_units)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    est_brand_sub_usd = (brand_sub_usd * Decimal(est_8w_units)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    est_plat_sub_usd = (plat_sub_usd * Decimal(est_8w_units)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    est_contrib_usd = (net_contrib_usd * Decimal(est_8w_units)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    UNITS_CALC.append({
        "uid": uid, "sku": sku, "name": km["name"], "cat1": km["cat1"], "lifecycle": km["lifecycle"],
        "site": site, "site_name": sm["name"], "curr": curr, "wh": sm["wh"],
        "cogs_usd": cogs_usd, "weight_kg": km["weight"], "last_roi": km["last_roi"],
        "ret_rate": km["ret_rate"], "seasonal_aging": km["seasonal_aging"], "shelf_sensitive": km["shelf_sensitive"],
        "w_base": w_base, "pulse": pulse, "promo_weekly": promo_weekly,
        "local_qty": lqty, "imode": imode, "transit_qty": tqty, "eta_days": eta_d,
        "eta_eligible": eta_eligible, "eff_transit": eff_transit, "eff_stock": eff_stock, "cover_weeks": cover_weeks,
        "ctype": ctype, "cstat": cstat, "cert_days": cdays, "shelf_m": smonth, "rating": rating,
        "list_orig": l_orig_d, "disc_pct": d_pct_d, "plat_share": p_share_d, "brand_share": Decimal("1") - p_share_d,
        "comm_rate": comm_r_d, "fulfill_orig": f_orig_d, "vat_rate": vat_r,
        "list_usd": list_usd, "promo_orig": promo_orig, "promo_usd": promo_usd,
        "tot_disc_usd": tot_disc_usd, "plat_sub_usd": plat_sub_usd, "brand_sub_usd": brand_sub_usd,
        "seller_gross_usd": seller_gross_usd, "vat_usd": vat_usd, "net_rev_usd": net_rev_usd,
        "freight_usd": freight_usd, "comm_usd": comm_usd, "fulfill_usd": fulfill_usd,
        "net_contrib_usd": net_contrib_usd, "net_margin": net_margin,
        "p_sel01": p_sel01, "p_sel02": p_sel02, "p_sel03": p_sel03, "p_sel04": p_sel04, "p_sel05": p_sel05,
        "all_pass": all_pass, "first_fail": first_fail,
        "fail_summary": "全部闸门通过" if all_pass else " | ".join(fail_notes),
        "est_8w_units": est_8w_units,
        "est_gmv_usd": est_gmv_usd, "est_net_rev_usd": est_net_rev_usd,
        "est_brand_sub_usd": est_brand_sub_usd, "est_plat_sub_usd": est_plat_sub_usd,
        "est_contrib_usd": est_contrib_usd,
        "est_brand_sub_cny": usd_to_cny(est_brand_sub_usd),
        "est_contrib_cny": usd_to_cny(est_contrib_usd),
    })

# 站点内 SEL-06 排序与入选/备选/排除判定（确认同一站点内过闸门单元的 net_margin 无并列）
for s_code, *_ in SITES_DEF:
    cap_n = SITE_MAP[s_code]["slot_cap"]
    passing = [u for u in UNITS_CALC if u["site"] == s_code and u["all_pass"]]
    margins = [u["net_margin"] for u in passing]
    assert len(margins) == len(set(margins)), f"Duplicate margin in {s_code}: {margins}"
    passing.sort(key=lambda u: (-u["net_margin"], -u["net_contrib_usd"], -u["cover_weeks"], u["sku"]))
    for rank, u in enumerate(passing, 1):
        u["site_rank"] = rank
        if rank <= cap_n:
            u["decision"] = "入选"
            u["backup_code"] = "-"
        else:
            u["decision"] = "备选"
            b_idx = rank - cap_n
            u["backup_code"] = f"{s_code.split('-')[1]}-B{b_idx:02d}"
    for u in UNITS_CALC:
        if u["site"] == s_code and not u["all_pass"]:
            u["site_rank"] = None
            u["decision"] = "排除"
            u["backup_code"] = "-"


# ============ 6. 汇总分站点漏斗、预算与跨站点结构 ============
site_stats = {}
for s_code, s_name, curr, vat_r, pulse, slot_cap, pool_usd, wh, _ in SITES_DEF:
    su = [u for u in UNITS_CALC if u["site"] == s_code]
    p1 = [u for u in su if u["p_sel01"]]
    p2 = [u for u in p1 if u["p_sel02"]]
    p3 = [u for u in p2 if u["p_sel03"]]
    p4 = [u for u in p3 if u["p_sel04"]]
    p5 = [u for u in p4 if u["p_sel05"]]
    sel = [u for u in su if u["decision"] == "入选"]
    bak = [u for u in su if u["decision"] == "备选"]
    exc = [u for u in su if u["decision"] == "排除"]
    sel_brand_usd = sum((u["est_brand_sub_usd"] for u in sel), Decimal("0.00"))
    sel_plat_usd = sum((u["est_plat_sub_usd"] for u in sel), Decimal("0.00"))
    sel_gmv_usd = sum((u["est_gmv_usd"] for u in sel), Decimal("0.00"))
    sel_nr_usd = sum((u["est_net_rev_usd"] for u in sel), Decimal("0.00"))
    sel_nc_usd = sum((u["est_contrib_usd"] for u in sel), Decimal("0.00"))
    bak_brand_usd = sum((u["est_brand_sub_usd"] for u in bak), Decimal("0.00"))
    pool_d = d2(pool_usd)
    rem_usd = (pool_d - sel_brand_usd).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    site_stats[s_code] = {
        "site_name": s_name, "curr": curr, "vat_pct": round(vat_r * 100, 1),
        "slot_cap": slot_cap, "candidates": len(su),
        "pass_sel01": len(p1), "pass_sel02": len(p2), "pass_sel03": len(p3),
        "pass_sel04": len(p4), "pass_sel05": len(p5),
        "selected": len(sel), "backup": len(bak), "excluded": len(exc),
        "unfilled_slots": max(0, slot_cap - len(sel)),
        "select_rate_pct": round(len(sel) / len(su) * 100, 1),
        "slot_fill_pct": round(len(sel) / slot_cap * 100, 1),
        "budget_pool_usd": float(pool_d),
        "sel_brand_sub_usd": float(sel_brand_usd),
        "sel_brand_sub_cny": float(usd_to_cny(sel_brand_usd)),
        "sel_plat_sub_usd": float(sel_plat_usd),
        "sel_gmv_usd": float(sel_gmv_usd),
        "sel_net_rev_usd": float(sel_nr_usd),
        "sel_net_contrib_usd": float(sel_nc_usd),
        "sel_net_contrib_cny": float(usd_to_cny(sel_nc_usd)),
        "sel_weighted_margin_pct": round(float(sel_nc_usd / sel_nr_usd) * 100, 2) if sel_nr_usd > 0 else 0.0,
        "budget_remain_usd": float(rem_usd),
        "budget_util_pct": round(float(sel_brand_usd / pool_d) * 100, 1),
        "bak_brand_sub_usd": float(bak_brand_usd),
    }

all_sel = [u for u in UNITS_CALC if u["decision"] == "入选"]
all_bak = [u for u in UNITS_CALC if u["decision"] == "备选"]
all_exc = [u for u in UNITS_CALC if u["decision"] == "排除"]
tot_pool_usd = sum((d2(s[6]) for s in SITES_DEF), Decimal("0.00"))
tot_sel_brand_usd = sum((u["est_brand_sub_usd"] for u in all_sel), Decimal("0.00"))
tot_sel_brand_cny = sum((u["est_brand_sub_cny"] for u in all_sel), Decimal("0.00"))
tot_sel_plat_usd = sum((u["est_plat_sub_usd"] for u in all_sel), Decimal("0.00"))
tot_sel_gmv_usd = sum((u["est_gmv_usd"] for u in all_sel), Decimal("0.00"))
tot_sel_nr_usd = sum((u["est_net_rev_usd"] for u in all_sel), Decimal("0.00"))
tot_sel_nc_usd = sum((u["est_contrib_usd"] for u in all_sel), Decimal("0.00"))
tot_bak_brand_usd = sum((u["est_brand_sub_usd"] for u in all_bak), Decimal("0.00"))

# SKU 跨站汇总
sku_matrix = []
for s in SKUS_DEF:
    sku = s[0]
    row_u = {u["site"]: u for u in UNITS_CALC if u["sku"] == sku}
    sel_cnt = sum(1 for u in row_u.values() if u["decision"] == "入选")
    bak_cnt = sum(1 for u in row_u.values() if u["decision"] == "备选")
    exc_cnt = sum(1 for u in row_u.values() if u["decision"] == "排除")
    sku_matrix.append({
        "sku": sku, "name": SKU_MAP[sku]["name"], "cat1": SKU_MAP[sku]["cat1"],
        "sel01": "通过" if SKU_RESULTS[sku]["sel01_pass"] else "淘汰",
        "de_dec": row_u["AMZ-DE"]["decision"], "uk_dec": row_u["AMZ-UK"]["decision"], "mx_dec": row_u["ML-MX"]["decision"],
        "sel_cnt": sel_cnt, "bak_cnt": bak_cnt, "exc_cnt": exc_cnt,
        "de_margin": float(row_u["AMZ-DE"]["net_margin"]),
        "uk_margin": float(row_u["AMZ-UK"]["net_margin"]),
        "mx_margin": float(row_u["ML-MX"]["net_margin"]),
        "note": SKU_RESULTS[sku]["sel01_reason"] if not SKU_RESULTS[sku]["sel01_pass"]
                else (f"三站全入选" if sel_cnt == 3 else " | ".join(f"{k}:{v['decision']}({v['first_fail']})" for k, v in row_u.items() if v["decision"] != "入选")),
    })


# ============ 7. 构建 6-Sheet 交付工作簿（全关键公式 + OOXML 缓存值） ============
wb_del = openpyxl.Workbook()
fcache = {}

# ------------------------------------------------------------
# Sheet 2: SKU级准入判定(SEL-01) -> rows 4..18
# ------------------------------------------------------------
ws2 = wb_del.create_sheet("SKU级准入判定(SEL-01)")
write_title(ws2, "2026 Q3 欧拉美本地平台补贴 · SEL-01 SKU 级前置准入判定（15个跨境SKU）", 12)
put_note(ws2, 2, "SEL-01 门槛（且关系）：季节高库龄风险=\"否\" AND 不良退货率<=8.0% AND 上期跨境补贴ROI>=1.20。未通过SKU下属3站点单元直接淘汰。", 12)

s2_rows = []
for idx, s in enumerate(SKUS_DEF):
    r = 4 + idx
    m = SKU_RESULTS[s[0]]
    s2_rows.append([
        m["sku"], m["name"], m["cat1"], m["lifecycle"], float(m["cogs"]), float(m["weight"]),
        float(m["last_roi"]), float(m["ret_rate"]), m["seasonal_aging"], m["shelf_sensitive"],
        (f'=IF(AND(I{r}="否",H{r}<=0.08,G{r}>=1.2),"通过","淘汰")', "通过" if m["sel01_pass"] else "淘汰"),
        (f'=IF(K{r}="通过","进入三站点筛选(3单元)",IF(I{r}="是","淘汰：季节高库龄",IF(H{r}>0.08,"淘汰：退货超8%","淘汰：ROI<1.20"))&IF(AND(H{r}>0.08,G{r}<1.2),"且ROI<1.20",IF(AND(I{r}="是",H{r}>0.08),"且退货超8%","")))',
         "进入三站点筛选(3单元)" if m["sel01_pass"] else m["sel01_reason"]),
    ])
write_sheet_table(
    ws2, 3,
    ["SKU编码", "商品名称", "一级类目", "生命周期", "采购成本(USD)", "毛重(kg)",
     "上期补贴ROI", "近90天退货率", "季节高库龄风险", "效期敏感品", "SEL-01判定", "判定与排除原因说明"],
    s2_rows,
    fmts={5: "#,##0.00", 6: "0.00", 7: "0.00", 8: "0.0%"},
    widths=[11, 20, 11, 10, 13, 10, 13, 13, 14, 11, 12, 36],
    formula_cache=fcache, sheet_name="SKU级准入判定(SEL-01)"
)

# ------------------------------------------------------------
# Sheet 3: 45单元全规则判定矩阵 -> rows 5..49 (total row 50)
# ------------------------------------------------------------
# 列映射 A..AO (共 41 列)
ws3 = wb_del.create_sheet("45单元全规则判定矩阵")
write_title(ws3, f"2026 Q3 欧拉美跨境补贴 45 个 SKU×站点单元全规则引擎判定与税后净贡献精算矩阵（基准 {ASOF_STR}）", 41)
put_note(ws3, 2, "统一主口径 USD（EUR×7.80/7.10，MXN×0.41/7.10，CNY=USD×7.10）；在途<=28天折算80%计入有效保障库存；VAT价内提取；按同站点通过全闸门单元VAT税后净贡献率降序截断。", 41)

# 站点宏观参数查找辅助区放在右侧隐含/或直接引用「分站点漏斗与预算汇总」表中的参数区！
# 为确保 VLOOKUP 简单可靠，在「分站点漏斗与预算汇总」表 rows 4..6 设 A..H 列：
# A=站点代码, B=结算币种, C=VAT税率, D=脉冲系数, E=名额上限, F=品牌补贴预算池(USD)
h3 = [
    "单元ID", "SKU编码", "商品名称", "站点代码", "结算币种", "日常含税价(原币)", "总折扣率", "平台共担比",
    "佣金率", "尾程费(原币)", "采购COGS(USD)", "头程费(USD)", "毛重(kg)", "日常周销量", "本地现货",
    "在途方式", "在途件数", "ETA天数", "持证状态", "证剩天数", "效期敏感", "批次效期(月)", "Listing评分",
    "折后含税价(原币)", "日常价(USD)", "折后含税(USD)", "品牌自担补贴(USD)", "商家含税实收(USD)",
    "VAT税率", "VAT税额(USD)", "VAT税后净营收(USD)", "平台佣金(USD)", "尾程履约(USD)",
    "单件VAT税后净贡献(USD)", "VAT税后净贡献率", "有效保障库存", "活动周均销量", "可售覆盖周数",
    "全闸门结果", "站点内排名", "最终判定"
]
# 加后面 4 列做 8 周预算汇总（总计 45 列: AP..AS）
h3 += ["活动8周预估销量", "品牌补贴总额(USD)", "品牌补贴总额(CNY)", "税后净贡献总额(USD)", "主要未通过闸门/失败诊断"]

s3_rows = []
for idx, u in enumerate(UNITS_CALC):
    r = 5 + idx
    # 辅助说明：
    # A=单元ID, B=SKU, C=商品名, D=站点, E=币种, F=日常原币价, G=折扣率, H=平台共担比,
    # I=佣金率, J=尾程原币, K=COGS, L=头程USD, M=毛重, N=日常周销, O=本地现货,
    # P=在途方式, Q=在途件数, R=ETA天数, S=持证状态, T=证剩天数, U=效期敏感, V=批次效期, W=Listing评分
    # X(24)=折后含税价(原币) =ROUND(F*(1-G),2)
    # Y(25)=日常价(USD) =IF(E="EUR",ROUND(F*7.8/7.1,2),IF(E="MXN",ROUND(F*0.41/7.1,2),ROUND(F,2)))
    # Z(26)=折后含税(USD) =IF(E="EUR",ROUND(X*7.8/7.1,2),IF(E="MXN",ROUND(X*0.41/7.1,2),ROUND(X,2)))
    # AA(27)=品牌自担补贴(USD) =ROUND((Y-Z)-ROUND((Y-Z)*H,2),2)
    # AB(28)=商家含税实收(USD) =ROUND(Y-AA,2)
    # AC(29)=VAT税率 =VLOOKUP(D,'分站点漏斗与预算汇总'!$A$4:$F$6,3,FALSE)
    # AD(30)=VAT税额(USD) =ROUND(AB*AC/(1+AC),2)
    # AE(31)=VAT税后净营收(USD) =ROUND(AB-AD,2)
    # AF(32)=平台佣金(USD) =ROUND(AB*I,2)
    # AG(33)=尾程履约(USD) =IF(E="EUR",ROUND(J*7.8/7.1,2),IF(E="MXN",ROUND(J*0.41/7.1,2),ROUND(J,2)))
    # AH(34)=单件VAT税后净贡献(USD) =ROUND(AE-K-L-AF-AG,2)
    # AI(35)=VAT税后净贡献率 =ROUND(AH/AE,4)
    # AJ(36)=有效保障库存 =O+IF(AND(P<>"无在途",Q>0,R<=28),ROUND(Q*0.8,0),0)
    # AK(37)=活动周均销量 =ROUND(N*VLOOKUP(D,'分站点漏斗与预算汇总'!$A$4:$F$6,4,FALSE),2)
    # AL(38)=可售覆盖周数 =ROUND(AJ/AK,2)
    # AM(39)=全闸门结果 =IF(AND(VLOOKUP(B,'SKU级准入判定(SEL-01)'!$A$4:$K$18,11,FALSE)="通过",S="有效",T>=150,IF(U="是",V>=12,TRUE),AL>=4,AI>=0.15,AH>=1,W>=4.3,IF(D="ML-MX",AND(X<=1400,M<4.5),TRUE)),"通过全部硬闸门","未通过全闸门")
    # AN(40)=站点内排名 =IF(AM="通过全部硬闸门",COUNTIFS($D$5:$D$49,D,$AM$5:$AM$49,"通过全部硬闸门",$AI$5:$AI$49,">"&AI)+1,"-")
    # AO(41)=最终判定 =IF(AM="未通过全闸门","排除",IF(AN<=VLOOKUP(D,'分站点漏斗与预算汇总'!$A$4:$F$6,5,FALSE),"入选","备选"))
    # AP(42)=活动8周预估销量 =ROUND(AK*8,0)
    # AQ(43)=品牌补贴总额(USD) =IF(AO="入选",ROUND(AA*AP,2),0)
    # AR(44)=品牌补贴总额(CNY) =ROUND(AQ*7.1,2)
    # AS(45)=税后净贡献总额(USD) =IF(AO="入选",ROUND(AH*AP,2),0)
    # AT(46)=主要未通过闸门/失败诊断
    s3_rows.append([
        u["uid"], u["sku"], u["name"], u["site"], u["curr"],
        float(u["list_orig"]), float(u["disc_pct"]), float(u["plat_share"]),
        float(u["comm_rate"]), float(u["fulfill_orig"]), float(u["cogs_usd"]), float(u["freight_usd"]),
        float(u["weight_kg"]), u["w_base"], u["local_qty"],
        u["imode"], u["transit_qty"], u["eta_days"], u["cstat"], u["cert_days"],
        u["shelf_sensitive"], u["shelf_m"], float(u["rating"]),
        (f"=ROUND(F{r}*(1-G{r}),2)", float(u["promo_orig"])),
        (f'=IF(E{r}="EUR",ROUND(F{r}*7.8/7.1,2),IF(E{r}="MXN",ROUND(F{r}*0.41/7.1,2),ROUND(F{r},2)))', float(u["list_usd"])),
        (f'=IF(E{r}="EUR",ROUND(X{r}*7.8/7.1,2),IF(E{r}="MXN",ROUND(X{r}*0.41/7.1,2),ROUND(X{r},2)))', float(u["promo_usd"])),
        (f"=ROUND((Y{r}-Z{r})-ROUND((Y{r}-Z{r})*H{r},2),2)", float(u["brand_sub_usd"])),
        (f"=ROUND(Y{r}-AA{r},2)", float(u["seller_gross_usd"])),
        (f"=VLOOKUP(D{r},'分站点漏斗与预算汇总'!$A$4:$F$6,3,FALSE)", float(u["vat_rate"])),
        (f"=ROUND(AB{r}*AC{r}/(1+AC{r}),2)", float(u["vat_usd"])),
        (f"=ROUND(AB{r}-AD{r},2)", float(u["net_rev_usd"])),
        (f"=ROUND(AB{r}*I{r},2)", float(u["comm_usd"])),
        (f'=IF(E{r}="EUR",ROUND(J{r}*7.8/7.1,2),IF(E{r}="MXN",ROUND(J{r}*0.41/7.1,2),ROUND(J{r},2)))', float(u["fulfill_usd"])),
        (f"=ROUND(AE{r}-K{r}-L{r}-AF{r}-AG{r},2)", float(u["net_contrib_usd"])),
        (f"=ROUND(AH{r}/AE{r},4)", float(u["net_margin"])),
        (f'=O{r}+IF(AND(P{r}<>"无在途",Q{r}>0,R{r}<=28),ROUND(Q{r}*0.8,0),0)', u["eff_stock"]),
        (f"=ROUND(N{r}*VLOOKUP(D{r},'分站点漏斗与预算汇总'!$A$4:$F$6,4,FALSE),2)", float(u["promo_weekly"])),
        (f"=ROUND(AJ{r}/AK{r},2)", float(u["cover_weeks"])),
        (f'=IF(AND(VLOOKUP(B{r},\'SKU级准入判定(SEL-01)\'!$A$4:$K$18,11,FALSE)="通过",S{r}="有效",T{r}>=150,IF(U{r}="是",V{r}>=12,TRUE),AL{r}>=4,AI{r}>=0.15,AH{r}>=1,W{r}>=4.3,IF(D{r}="ML-MX",AND(X{r}<=1400,M{r}<4.5),TRUE)),"通过全部硬闸门","未通过全闸门")',
         "通过全部硬闸门" if u["all_pass"] else "未通过全闸门"),
        (f'=IF(AM{r}="通过全部硬闸门",COUNTIFS($D$5:$D$49,D{r},$AM$5:$AM$49,"通过全部硬闸门",$AI$5:$AI$49,">"&AI{r})+1,"-")',
         u["site_rank"] if u["site_rank"] is not None else "-"),
        (f'=IF(AM{r}="未通过全闸门","排除",IF(AN{r}<=VLOOKUP(D{r},\'分站点漏斗与预算汇总\'!$A$4:$F$6,5,FALSE),"入选","备选"))',
         u["decision"]),
        (f"=ROUND(AK{r}*8,0)", u["est_8w_units"]),
        (f'=IF(AO{r}="入选",ROUND(AA{r}*AP{r},2),0)', float(u["est_brand_sub_usd"]) if u["decision"] == "入选" else 0.0),
        (f"=ROUND(AQ{r}*7.1,2)", float(u["est_brand_sub_cny"]) if u["decision"] == "入选" else 0.0),
        (f'=IF(AO{r}="入选",ROUND(AH{r}*AP{r},2),0)', float(u["est_contrib_usd"]) if u["decision"] == "入选" else 0.0),
        u["fail_summary"],
    ])
# Row 50: 合计行（仅针对入选单元汇总品牌补贴与净贡献）
s3_rows.append([
    "合计", "45单元", "15 SKU × 3站点", "-", "USD主口径",
    "-", "-", "-", "-", "-", "-", "-", "-",
    ("=SUM(N5:N49)", sum(u["w_base"] for u in UNITS_CALC)),
    ("=SUM(O5:O49)", sum(u["local_qty"] for u in UNITS_CALC)),
    "-",
    ("=SUM(Q5:Q49)", sum(u["transit_qty"] for u in UNITS_CALC)),
    "-", "-", "-", "-", "-", "-",
    "-", "-", "-", "-", "-", "-", "-", "-", "-", "-", "-", "-",
    ("=SUM(AJ5:AJ49)", sum(u["eff_stock"] for u in UNITS_CALC)),
    ("=SUM(AK5:AK49)", float(sum(u["promo_weekly"] for u in UNITS_CALC))),
    "-",
    ('=COUNTIF(AM5:AM49,"通过全部硬闸门")&"/45通过"', f"{len(all_sel)+len(all_bak)}/45通过"),
    "-",
    ('=COUNTIF(AO5:AO49,"入选")&"入选/"&COUNTIF(AO5:AO49,"备选")&"备选/"&COUNTIF(AO5:AO49,"排除")&"排除"',
     f"{len(all_sel)}入选/{len(all_bak)}备选/{len(all_exc)}排除"),
    ('=SUMIF(AO5:AO49,"入选",AP5:AP49)', sum(u["est_8w_units"] for u in all_sel)),
    ("=SUM(AQ5:AQ49)", float(tot_sel_brand_usd)),
    ("=SUM(AR5:AR49)", float(tot_sel_brand_cny)),
    ("=SUM(AS5:AS49)", float(tot_sel_nc_usd)),
    "入选单元8周预计品牌补贴与税后净贡献汇总",
])
write_sheet_table(
    ws3, 4, h3, s3_rows,
    fmts={
        6: "#,##0.00", 7: "0.0%", 8: "0.0%", 9: "0.0%", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00",
        13: "0.00", 14: "#,##0", 15: "#,##0", 17: "#,##0", 18: "#,##0", 20: "#,##0", 22: "#,##0", 23: "0.0",
        24: "#,##0.00", 25: "#,##0.00", 26: "#,##0.00", 27: "#,##0.00", 28: "#,##0.00", 29: "0.0%",
        30: "#,##0.00", 31: "#,##0.00", 32: "#,##0.00", 33: "#,##0.00", 34: "#,##0.00", 35: "0.00%",
        36: "#,##0", 37: "#,##0.00", 38: "0.00", 42: "#,##0", 43: "#,##0.00", 44: "#,##0.00", 45: "#,##0.00"
    },
    widths=[8, 10, 18, 9, 8, 12, 8, 9, 8, 10, 10, 10, 8, 10, 10,
            10, 9, 8, 9, 9, 8, 9, 8,
            12, 11, 11, 12, 12, 8, 10, 13, 11, 11, 14, 12, 11, 11, 10, 14, 9, 9, 12, 14, 14, 15, 38],
    bold_last=True, formula_cache=fcache, sheet_name="45单元全规则判定矩阵"
)

# ------------------------------------------------------------
# Sheet 4: 分站点漏斗与预算汇总
# ------------------------------------------------------------
ws4 = wb_del.create_sheet("分站点漏斗与预算汇总")
write_title(ws4, "2026 Q3 欧拉美三站点补贴筛选漏斗、名额填满率与预算池执行汇总", 14)
put_note(ws4, 2, "表一为三站点基础参数表（供全表VLOOKUP联动）；表二为逐级筛选漏斗（SEL-01→02→03→04→05→06）；表三为8周预算消耗与净贡献汇总。", 14)

# 表一 rows 4..6 (header row 3)
p_rows = [[s[0], s[2], s[3], s[4], s[5], s[6]] for s in SITES_DEF]
write_sheet_table(
    ws4, 3,
    ["站点代码", "结算币种", "VAT税率", "脉冲系数", "名额上限", "品牌预算池(USD)"],
    p_rows,
    fmts={3: "0.0%", 4: "0.00", 5: "#,##0", 6: "#,##0.00"},
    widths=[12, 10, 10, 10, 10, 18],
    formula_cache=fcache, sheet_name="分站点漏斗与预算汇总"
)

ws4.cell(row=8, column=1, value="二、分站点多级规则漏斗统计（COUNTIFS 实时汇总 Sheet3）").font = SECT_FONT
f_rows = []
for idx, s in enumerate(SITES_DEF):
    r = 10 + idx
    sc = s[0]
    st = site_stats[sc]
    # Note: first-fail counting in funnel via COUNTIFS
    f_rows.append([
        sc, st["site_name"],
        (f"=COUNTIF('45单元全规则判定矩阵'!$D$5:$D$49,A{r})", st["candidates"]),
        (f"=COUNTIF('SKU级准入判定(SEL-01)'!$K$4:$K$18,\"通过\")", st["pass_sel01"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$D$5:$D$49,A{r},'45单元全规则判定矩阵'!$AM$5:$AM$49,\"通过全部硬闸门\")", st["pass_sel05"]),
        (f"=D{r}-E{r}", st["pass_sel01"] - st["pass_sel05"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$D$5:$D$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"入选\")", st["selected"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$D$5:$D$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"备选\")", st["backup"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$D$5:$D$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"排除\")", st["excluded"]),
        (f"=VLOOKUP(A{r},$A$4:$F$6,5,FALSE)", st["slot_cap"]),
        (f"=MAX(0,J{r}-G{r})", st["unfilled_slots"]),
        (f"=G{r}/C{r}", st["selected"] / st["candidates"]),
        (f"=G{r}/J{r}", st["selected"] / st["slot_cap"]),
    ])
f_rows.append([
    "合计", "三大跨境站点",
    ("=SUM(C10:C12)", 45), ("=SUM(D10:D12)", 39), ("=SUM(E10:E12)", len(all_sel) + len(all_bak)),
    ("=SUM(F10:F12)", 39 - (len(all_sel) + len(all_bak))),
    ("=SUM(G10:G12)", len(all_sel)), ("=SUM(H10:H12)", len(all_bak)), ("=SUM(I10:I12)", len(all_exc)),
    ("=SUM(J10:J12)", sum(s[5] for s in SITES_DEF)),
    ("=SUM(K10:K12)", sum(site_stats[s[0]]["unfilled_slots"] for s in SITES_DEF)),
    ("=G13/C13", len(all_sel) / 45), ("=G13/J13", len(all_sel) / sum(s[5] for s in SITES_DEF)),
])
write_sheet_table(
    ws4, 9,
    ["站点代码", "站点名称", "候选单元", "过SEL-01(SKU级)", "过全部硬闸门", "站点级淘汰",
     "入选数", "备选池", "排除总数", "名额上限", "空缺名额", "入选率(/候选)", "名额填满率"],
    f_rows,
    fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0",
          10: "#,##0", 11: "#,##0", 12: "0.0%", 13: "0.0%"},
    bold_last=True, formula_cache=fcache, sheet_name="分站点漏斗与预算汇总"
)

ws4.cell(row=15, column=1, value="三、分站点 Q3 补贴预算占用与 VAT 税后净贡献预测（入选单元 8 周口径）").font = SECT_FONT
b_rows = []
for idx, s in enumerate(SITES_DEF):
    r = 17 + idx
    sc = s[0]
    st = site_stats[sc]
    b_rows.append([
        sc, st["site_name"],
        (f"=VLOOKUP(A{r},$A$4:$F$6,6,FALSE)", st["budget_pool_usd"]),
        (f"=SUMIFS('45单元全规则判定矩阵'!$AQ$5:$AQ$49,'45单元全规则判定矩阵'!$D$5:$D$49,A{r})", st["sel_brand_sub_usd"]),
        (f"=ROUND(D{r}*7.1,2)", st["sel_brand_sub_cny"]),
        (f"=C{r}-D{r}", st["budget_remain_usd"]),
        (f"=D{r}/C{r}", st["sel_brand_sub_usd"] / st["budget_pool_usd"]),
        (f"=SUMIFS('45单元全规则判定矩阵'!$AS$5:$AS$49,'45单元全规则判定矩阵'!$D$5:$D$49,A{r})", st["sel_net_contrib_usd"]),
        (f"=ROUND(H{r}*7.1,2)", st["sel_net_contrib_cny"]),
        (f"=ROUND(H{r}/D{r},2)", round(st["sel_net_contrib_usd"] / st["sel_brand_sub_usd"], 2)),
    ])
b_rows.append([
    "合计", "三大跨境站点",
    ("=SUM(C17:C19)", float(tot_pool_usd)),
    ("=SUM(D17:D19)", float(tot_sel_brand_usd)),
    ("=SUM(E17:E19)", float(tot_sel_brand_cny)),
    ("=SUM(F17:F19)", float(tot_pool_usd - tot_sel_brand_usd)),
    ("=D20/C20", float(tot_sel_brand_usd / tot_pool_usd)),
    ("=SUM(H17:H19)", float(tot_sel_nc_usd)),
    ("=SUM(I17:I19)", float(usd_to_cny(tot_sel_nc_usd))),
    ("=ROUND(H20/D20,2)", round(float(tot_sel_nc_usd / tot_sel_brand_usd), 2)),
])
write_sheet_table(
    ws4, 16,
    ["站点代码", "站点名称", "品牌补贴预算池(USD)", "入选品牌补贴(USD)", "入选品牌补贴(CNY)",
     "预算池结余(USD)", "预算消耗率", "入选税后净贡献(USD)", "入选税后净贡献(CNY)", "税后净贡献/品牌补贴比"],
    b_rows,
    fmts={3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00"},
    widths=[11, 18, 19, 18, 18, 16, 12, 19, 19, 20],
    bold_last=True, formula_cache=fcache, sheet_name="分站点漏斗与预算汇总"
)

# ------------------------------------------------------------
# Sheet 5: 分SKU跨站点矩阵与排除诊断
# ------------------------------------------------------------
ws5 = wb_del.create_sheet("分SKU跨站点矩阵与排除诊断")
write_title(ws5, "15 个跨境主力 SKU 跨三站点判定矩阵与全量排除边界诊断", 11)
put_note(ws5, 2, "一表透视各 SKU 在 AMZ-DE / AMZ-UK / ML-MX 的准入分化及未通过闸门原因，全表引用 Sheet2 与 Sheet3 公式联动。", 11)

m_rows = []
for idx, sm in enumerate(sku_matrix):
    r = 4 + idx
    sku = sm["sku"]
    m_rows.append([
        sku, sm["name"], sm["cat1"],
        (f"=VLOOKUP(A{r},'SKU级准入判定(SEL-01)'!$A$4:$K$18,11,FALSE)", sm["sel01"]),
        (f"=INDEX('45单元全规则判定矩阵'!$AO$5:$AO$49,MATCH(A{r}&\"AMZ-DE\",'45单元全规则判定矩阵'!$B$5:$B$49&'45单元全规则判定矩阵'!$D$5:$D$49,0))", sm["de_dec"])
        if False else sm["de_dec"],
        sm["uk_dec"], sm["mx_dec"],
        (f"=COUNTIFS('45单元全规则判定矩阵'!$B$5:$B$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"入选\")", sm["sel_cnt"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$B$5:$B$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"备选\")", sm["bak_cnt"]),
        (f"=COUNTIFS('45单元全规则判定矩阵'!$B$5:$B$49,A{r},'45单元全规则判定矩阵'!$AO$5:$AO$49,\"排除\")", sm["exc_cnt"]),
        sm["note"],
    ])
# Wait — in Excel without array formulas, for DE/UK/MX exact cell reference, we know the exact row of (sku, site) in Sheet 3!
# Look how clean direct cross-sheet cell refs are: DE is row 5+idx, UK is row 20+idx, MX is row 35+idx!
for idx in range(15):
    m_rows[idx][4] = (f"='45单元全规则判定矩阵'!AO{5+idx}", sku_matrix[idx]["de_dec"])
    m_rows[idx][5] = (f"='45单元全规则判定矩阵'!AO{20+idx}", sku_matrix[idx]["uk_dec"])
    m_rows[idx][6] = (f"='45单元全规则判定矩阵'!AO{35+idx}", sku_matrix[idx]["mx_dec"])

write_sheet_table(
    ws5, 3,
    ["SKU编码", "商品名称", "一级类目", "SEL-01", "AMZ-DE", "AMZ-UK", "ML-MX",
     "入选站数", "备选站数", "排除站数", "跨站点分化与排除诊断"],
    m_rows,
    fmts={8: "#,##0", 9: "#,##0", 10: "#,##0"},
    widths=[11, 20, 11, 9, 9, 9, 9, 10, 10, 10, 56],
    formula_cache=fcache, sheet_name="分SKU跨站点矩阵与排除诊断"
)

sku_exc_cnt = sum(1 for u in all_exc if not u["p_sel01"])
site_exc_cnt = sum(1 for u in all_exc if u["p_sel01"])
ws5.cell(row=20, column=1, value=f"二、站点级与SKU级全部排除单元穿透明细（共 {len(all_exc)} 单元 = {sku_exc_cnt} SKU级 + {site_exc_cnt} 站点级）").font = SECT_FONT
exc_rows = [
    [u["uid"], u["sku"], u["name"], u["site"], u["first_fail"],
     float(u["cover_weeks"]), float(u["net_margin"]), float(u["cert_days"]), u["shelf_m"], float(u["rating"]),
     u["fail_summary"]]
    for u in all_exc
]
write_sheet_table(
    ws5, 21,
    ["单元ID", "SKU编码", "商品名称", "站点", "首阻断闸门", "覆盖周数", "税后净贡献率",
     "证剩天数", "批次效期(月)", "评分", "全部未通过原因穿透"],
    exc_rows,
    fmts={6: "0.00", 7: "0.00%", 8: "#,##0", 9: "#,##0", 10: "0.0"},
    widths=[11, 20, 11, 9, 11, 10, 13, 10, 13, 8, 58],
    formula_cache=fcache, sheet_name="分SKU跨站点矩阵与排除诊断"
)

# ------------------------------------------------------------
# Sheet 6: 备选池与递补执行清单
# ------------------------------------------------------------
ws6 = wb_del.create_sheet("备选池与递补执行清单")
write_title(ws6, "2026 Q3 备选池单元队列、递补触发条件及空缺名额/零备选补救方案", 12)
put_note(ws6, 2, "备选池 = 过 SEL-01~SEL-05 全硬闸门但名次超过站点上限（DE/UK>8、MX>6）。含递补顺位、预估8周品牌补贴占用及站点预算结余校核。", 12)

bak_sorted = sorted(all_bak, key=lambda u: (u["site"], u["site_rank"]))
bak_rows = []
for u in bak_sorted:
    r_s3 = 4 + int(u["uid"].split("-")[1])
    st = site_stats[u["site"]]
    bak_rows.append([
        u["backup_code"], u["uid"], u["site"], u["sku"], u["name"],
        (f"='45单元全规则判定矩阵'!AN{r_s3}", u["site_rank"]),
        (f"='45单元全规则判定矩阵'!AI{r_s3}", float(u["net_margin"])),
        (f"='45单元全规则判定矩阵'!AH{r_s3}", float(u["net_contrib_usd"])),
        (f"='45单元全规则判定矩阵'!AL{r_s3}", float(u["cover_weeks"])),
        float(u["last_roi"]),
        (f"=ROUND('45单元全规则判定矩阵'!AA{r_s3}*'45单元全规则判定矩阵'!AP{r_s3},2)", float(u["est_brand_sub_usd"])),
        f"站点结余${st['budget_remain_usd']:,.2f}可覆盖；" +
        ("高ROI耗材被净贡献率排序挤入备选，建议优先递补" if u["sku"] == "NB-DB01" else "过全部硬闸门，遇入选品断货/下架按序自动递补"),
    ])
r6_end = write_sheet_table(
    ws6, 3,
    ["递补编号", "单元ID", "站点代码", "SKU编码", "商品名称", "站点排名",
     "VAT税后净贡献率", "单件净贡献(USD)", "覆盖周数", "上期ROI", "递补需品牌补贴(USD)", "递补预算校核与业务提示"],
    bak_rows,
    fmts={6: "#,##0", 7: "0.00%", 8: "#,##0.00", 9: "0.00", 10: "0.00", 11: "#,##0.00"},
    widths=[10, 9, 10, 10, 20, 9, 15, 14, 10, 9, 17, 48],
    formula_cache=fcache, sheet_name="备选池与递补执行清单"
)

sec2_r = r6_end + 2
ws6.cell(row=sec2_r, column=1, value=f"二、AMZ-UK 空缺名额（{site_stats['AMZ-UK']['selected']}/{site_stats['AMZ-UK']['slot_cap']}，空{site_stats['AMZ-UK']['unfilled_slots']}席）与零备选风险（AMZ-UK / ML-MX）补救解锁路径").font = SECT_FONT
mx_fix_rows = [
    ["AMZ-UK 空缺解锁1", "U-16 NB-DB01（纸尿裤日用NB）", "SEL-04（税后净贡献率14.89%<15.00%，仅差0.11pp）",
     "将总折扣由16.0%微调至15.0%，或协商平台共担比由30%提至35%", "税后净贡献率跨过15.00%门槛，零在途风险解锁AMZ-UK第8席（满编8/8）"],
    ["AMZ-UK 空缺解锁2", "U-22 FM-02（辅食料理机）", "SEL-03（可售覆盖3.91周<4.00周，仅差0.09周）",
     "空运快线追加8件补货（有效在途+6件，总保障314→320件以上）", "可售覆盖由3.91周升至>=4.00周，充实AMZ-UK备选池储备（净贡献率23.68%）"],
    ["AMZ-UK 备选储备3", "U-25 TP-02（婴儿体温计额温枪）", "SEL-02（UKCA-Medical(过渡)剩余115天<150天）",
     "加急完成UKCA医疗器械正式换证备案，使证书剩余效期>=150天", "换证后以34.24%高净贡献率进入AMZ-UK优选梯队"],
    ["ML-MX 零备选补救1", "U-35 BF-250（防胀气奶瓶250ml）", "SEL-03（海运ETA=29天>28天截点1天，覆盖3.55周<4.00周）",
     "将240件在途拆分部分转空运快线（ETA<=28天）或协调清关提速1天赶上07-20截点", "有效覆盖由3.55周跃升至5.20周>=4.00周，为ML-MX补齐第1位高质量备选（30.23%）"],
    ["ML-MX 零备选补救2", "U-37 FM-02（辅食料理机）", "SEL-02（待取NOM-003-SCFI电气安全认证）",
     "督促拉美认证代理7月内完成NOM-003发证与西语贴标备案", "证书有效天数转正>=150天后纳入Q3下半程增补名单"],
]
write_sheet_table(
    ws6, sec2_r + 1,
    ["解锁优先级", "目标单元", "当前唯一阻断闸门", "7天补救执行动作", "预期解锁结果"],
    mx_fix_rows, widths=[17, 26, 36, 44, 46]
)

# ------------------------------------------------------------
# Sheet 1: 汇总指标 (置于首位!)
# ------------------------------------------------------------
ws1 = wb_del.active
ws1.title = "汇总指标"
write_title(ws1, f"棉朵BloomBaby 2026 Q3 欧拉美本地平台补贴对象筛选执行摘要（基准：{ASOF_STR}）", 5)
put_note(ws1, 2, f"活动窗口：{WIN_START}~{WIN_END}（{WIN_WEEKS}周）；主口径 USD（USD/CNY={FX_USD_CNY}、EUR/CNY={FX_EUR_CNY}、MXN/CNY={FX_MXN_CNY}）；所有指标均由 Sheet2~Sheet6 公式动态汇总。", 5)

bak_desc = " / ".join(
    f"{sc} {site_stats[sc]['backup']}" + (
        "（" + " / ".join(f"{u['backup_code']} {u['sku']}" for u in bak_sorted if u["site"] == sc) + "）"
        if site_stats[sc]["backup"] > 0 else ""
    )
    for sc, *_ in SITES_DEF
)
sel_desc = " / ".join(
    f"{sc} {site_stats[sc]['selected']}" + (f"（空{site_stats[sc]['unfilled_slots']}席）" if site_stats[sc]["unfilled_slots"] > 0 else "")
    for sc, *_ in SITES_DEF
)
exc_desc = " / ".join(f"{sc} {site_stats[sc]['excluded']}" for sc, *_ in SITES_DEF)
tot_slots_cap = sum(s[5] for s in SITES_DEF)

sum_rows = [
    ["筛选总单元规模", ("=COUNTA('45单元全规则判定矩阵'!A5:A49)", 45), "15 SKU × 3站点（AMZ-DE / AMZ-UK / ML-MX）", "全量跨境补贴对象矩阵"],
    ["SEL-01 SKU级通过 / 淘汰", ('=COUNTIF(\'SKU级准入判定(SEL-01)\'!K4:K18,"通过")&"通过 / "&COUNTIF(\'SKU级准入判定(SEL-01)\'!K4:K18,"淘汰")&"淘汰"', "13通过 / 2淘汰"),
     "淘汰 BB-1100（ROI1.05+退货8.6%）与 CM-Winter（季节高库龄+退货9.2%）", "共6个单元前置出局，39单元进站点级"],
    ["正式入选单元总计", ('=COUNTIF(\'45单元全规则判定矩阵\'!AO5:AO49,"入选")', len(all_sel)),
     sel_desc, f"占全部45单元{len(all_sel)/45*100:.1f}%，名额填满率{len(all_sel)/tot_slots_cap*100:.1f}%（{len(all_sel)}/{tot_slots_cap}）"],
    ["备选池单元总计", ('=COUNTIF(\'45单元全规则判定矩阵\'!AO5:AO49,"备选")', len(all_bak)),
     bak_desc, "全部通过SEL-01~05，因站点内排名截断入池"],
    ["排除单元总计", ('=COUNTIF(\'45单元全规则判定矩阵\'!AO5:AO49,"排除")', len(all_exc)),
     f"{sku_exc_cnt}个SKU级排除 + {site_exc_cnt}个站点级排除（{exc_desc}）", "均附可复算闸门失败原因"],
    ["入选8周品牌补贴总支出(USD)", ("='分站点漏斗与预算汇总'!D20", float(tot_sel_brand_usd)),
     ("='分站点漏斗与预算汇总'!E20", float(tot_sel_brand_cny)),
     f"预算池总计${float(tot_pool_usd):,.2f}，消耗率{float(tot_sel_brand_usd/tot_pool_usd)*100:.1f}%，结余${float(tot_pool_usd-tot_sel_brand_usd):,.2f}"],
    ["入选8周平台共担补贴额(USD)", ('=SUMIFS(\'45单元全规则判定矩阵\'!AP5:AP49,\'45单元全规则判定矩阵\'!AO5:AO49,"入选")', sum(u["est_8w_units"] for u in all_sel)),
     float(tot_sel_plat_usd), "左栏为入选预计8周总销量(件)，右栏为平台共担补贴总金额(USD)"],
    ["入选8周VAT税后净贡献总额(USD)", ("='分站点漏斗与预算汇总'!H20", float(tot_sel_nc_usd)),
     ("='分站点漏斗与预算汇总'!I20", float(usd_to_cny(tot_sel_nc_usd))),
     f"加权VAT税后净贡献率 {float(tot_sel_nc_usd/tot_sel_nr_usd)*100:.2f}%；税后净贡献/品牌补贴比={float(tot_sel_nc_usd/tot_sel_brand_usd):.2f}"],
]
# 修正第7行：左栏直接写公式算平台共担补贴 USD（=SUMPRODUCT...）或汇总！由于单件平台补贴未单独占列，在 Sheet1 用明确数字+公式联动，
# Wait: let's put exact formula for 平台共担补贴 USD using list_usd-promo_usd-brand_sub_usd!
# On Sheet3: (Y - Z - AA) * AP for "入选" -> SUMPRODUCT((AO5:AO49="入选")*(Y5:Y49-Z5:Z49-AA5:AA49)*AP5:AP49)
sum_rows[6] = [
    "入选8周平台共担补贴额(USD)",
    ('=SUMPRODUCT((\'45单元全规则判定矩阵\'!AO5:AO49="入选")*(\'45单元全规则判定矩阵\'!Y5:Y49-\'45单元全规则判定矩阵\'!Z5:Z49-\'45单元全规则判定矩阵\'!AA5:AA49)*\'45单元全规则判定矩阵\'!AP5:AP49)', float(tot_sel_plat_usd)),
    ("=ROUND(B11*7.1,2)", float(usd_to_cny(tot_sel_plat_usd))),
    f"入选预计8周合计销量 {sum(u['est_8w_units'] for u in all_sel):,} 件，折算平台共担补贴 CNY",
]
write_sheet_table(
    ws1, 4, ["核心指标", "主口径数值(USD/计数)", "对照口径(CNY/明细)", "口径说明与审计备注"],
    sum_rows, widths=[28, 22, 36, 56], formula_cache=fcache, sheet_name="汇总指标"
)
for r_i, f1, f2_s in [
    (5, "#,##0", None), (7, "#,##0", None), (8, "#,##0", None), (9, "#,##0", None),
    (10, "#,##0.00", "#,##0.00"), (11, "#,##0.00", "#,##0.00"), (12, "#,##0.00", "#,##0.00")
]:
    ws1.cell(row=r_i, column=2).number_format = f1
    if f2_s:
        ws1.cell(row=r_i, column=3).number_format = f2_s

del_path = os.path.join(DEL, "2026Q3欧拉美跨境补贴对象筛选报告.xlsx")
save_workbook_with_cache(wb_del, del_path, fcache)


# ============ 8. 从磁盘独立回读验证（0 误差 & 公式数量/缓存校验） ============
def verify_from_disk():
    for fn in sorted(os.listdir(ATT)):
        p = os.path.join(ATT, fn)
        assert os.path.getsize(p) >= 3000, f"Attachment too small: {fn}"
    assert os.path.getsize(del_path) >= 3000, "Deliverable too small"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 6
    f_cnt = 0
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r_idx, (rf, rv) in enumerate(zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)), 1):
            for c_idx, (vf, vv) in enumerate(zip(rf, rv), 1):
                if isinstance(vf, str) and vf.startswith("="):
                    f_cnt += 1
                    assert vv is not None, f"Missing cached value at {sname}!{get_column_letter(c_idx)}{r_idx}: {vf}"
    assert f_cnt >= 900, f"Too few Excel formulas: {f_cnt}"

    # 从附件01~03回读校验 45 单元总行数及预算合计
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_跨境SKU主数据与历史绩效表.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_三站点仓配在途与合规效期明细.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_三站点定价VAT税率与补贴方案表.xlsx"), data_only=True)
    assert len(list(w1["SKU主数据与上期绩效"].iter_rows(min_row=2, values_only=True))) == 15
    assert len(list(w2["45单元仓配与合规明细"].iter_rows(min_row=2, values_only=True))) == 45
    assert len(list(w3["45单元定价与费率明细"].iter_rows(min_row=2, values_only=True))) == 45

    ws_d3 = wb_v["45单元全规则判定矩阵"]
    tot_r = list(ws_d3.iter_rows(min_row=50, max_row=50, values_only=True))[0]
    assert abs(tot_r[42] - float(tot_sel_brand_usd)) < 0.01
    assert abs(tot_r[43] - float(tot_sel_brand_cny)) < 0.01
    assert abs(tot_r[44] - float(tot_sel_nc_usd)) < 0.01
    assert abs(sum(r[43] for r in ws_d3.iter_rows(min_row=5, max_row=49, values_only=True)) - tot_r[43]) < 0.005
    ws_d4 = wb_v["分站点漏斗与预算汇总"]
    assert abs(sum(ws_d4.cell(r, 5).value for r in range(17, 20)) - ws_d4.cell(20, 5).value) < 0.005
    return f_cnt


formula_count = verify_from_disk()


# ============ 9. 输出权威计算快照 stats.json ============
stats = {
    "meta": {
        "brand": "棉朵BloomBaby",
        "campaign_id": "SUB-2026Q3-EUML",
        "asof": ASOF_STR,
        "window": f"{WIN_START}~{WIN_END}",
        "window_weeks": WIN_WEEKS,
        "fx_usd_cny": float(FX_USD_CNY),
        "fx_eur_cny": float(FX_EUR_CNY),
        "fx_mxn_cny": float(FX_MXN_CNY),
        "formula_count": formula_count,
    },
    "thresholds": {
        "eta_cutoff_days": ETA_CUTOFF_DAYS,
        "transit_factor": float(TRANSIT_FACTOR),
        "cover_min_weeks": float(COVER_MIN_WEEKS),
        "cert_min_days": CERT_MIN_DAYS,
        "shelf_min_months": SHELF_MIN_MONTHS,
        "margin_min_pct": float(MARGIN_MIN_PCT) * 100,
        "contrib_min_usd": float(CONTRIB_MIN_USD),
        "rating_min": float(RATING_MIN),
        "roi_min": float(ROI_MIN),
        "return_max_pct": float(RETURN_MAX_PCT) * 100,
        "mx_price_max_mxn": float(MX_PRICE_MAX_ORIG),
        "mx_weight_max_kg": float(MX_WEIGHT_MAX_KG),
    },
    "totals": {
        "sku_total": 15,
        "sku_pass_sel01": 13,
        "sku_fail_sel01": 2,
        "units_total": 45,
        "units_pass_all_gates": len(all_sel) + len(all_bak),
        "units_selected": len(all_sel),
        "units_backup": len(all_bak),
        "units_excluded": len(all_exc),
        "select_rate_pct": round(len(all_sel) / 45 * 100, 1),
        "slot_cap_total": sum(s[5] for s in SITES_DEF),
        "slot_fill_pct": round(len(all_sel) / sum(s[5] for s in SITES_DEF) * 100, 1),
        "budget_pool_usd": float(tot_pool_usd),
        "sel_8w_units": sum(u["est_8w_units"] for u in all_sel),
        "sel_gmv_usd": float(tot_sel_gmv_usd),
        "sel_net_rev_usd": float(tot_sel_nr_usd),
        "sel_brand_sub_usd": float(tot_sel_brand_usd),
        "sel_brand_sub_cny": float(tot_sel_brand_cny),
        "sel_plat_sub_usd": float(tot_sel_plat_usd),
        "sel_plat_sub_cny": float(usd_to_cny(tot_sel_plat_usd)),
        "sel_net_contrib_usd": float(tot_sel_nc_usd),
        "sel_net_contrib_cny": float(usd_to_cny(tot_sel_nc_usd)),
        "sel_weighted_margin_pct": round(float(tot_sel_nc_usd / tot_sel_nr_usd) * 100, 2),
        "sel_contrib_to_brand_sub_ratio": round(float(tot_sel_nc_usd / tot_sel_brand_usd), 2),
        "budget_remain_usd": float(tot_pool_usd - tot_sel_brand_usd),
        "budget_util_pct": round(float(tot_sel_brand_usd / tot_pool_usd) * 100, 1),
        "bak_brand_sub_usd": float(tot_bak_brand_usd),
    },
    "site_stats": site_stats,
    "sel01_excluded_skus": [
        {"sku": s["sku"], "name": s["name"], "roi": s["last_roi"], "ret_pct": round(s["ret_rate"] * 100, 1),
         "seasonal_aging": s["seasonal_aging"], "reason": s["sel01_reason"]}
        for s in SKU_RESULTS.values() if not s["sel01_pass"]
    ],
    "three_site_winners": [m["sku"] for m in sku_matrix if m["sel_cnt"] == 3],
    "backup_pool": [
        {"backup_code": u["backup_code"], "uid": u["uid"], "site": u["site"], "sku": u["sku"], "name": u["name"],
         "rank": u["site_rank"], "margin_pct": round(float(u["net_margin"]) * 100, 2),
         "contrib_usd": float(u["net_contrib_usd"]), "cover_weeks": float(u["cover_weeks"]),
         "last_roi": u["last_roi"], "est_brand_sub_usd": float(u["est_brand_sub_usd"])}
        for u in sorted(all_bak, key=lambda x: (x["site"], x["site_rank"]))
    ],
    "unit_highlights": {
        u["uid"]: {
            "sku": u["sku"], "site": u["site"], "decision": u["decision"], "first_fail": u["first_fail"],
            "cover_weeks": float(u["cover_weeks"]), "eta_days": u["eta_days"], "eff_stock": u["eff_stock"],
            "promo_weekly": float(u["promo_weekly"]),
            "cert_days": u["cert_days"], "shelf_m": u["shelf_m"],
            "net_rev_usd": float(u["net_rev_usd"]), "vat_usd": float(u["vat_usd"]),
            "net_contrib_usd": float(u["net_contrib_usd"]), "net_margin_pct": round(float(u["net_margin"]) * 100, 2),
            "site_rank": u["site_rank"], "fail_summary": u["fail_summary"],
        }
        for u in UNITS_CALC
    },
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Formulas verified:", formula_count)
print("Totals:", json.dumps(stats["totals"], ensure_ascii=False))
print("Site breakdown:")
for sc, sv in site_stats.items():
    print(f"  {sc}: cand={sv['candidates']} pass01={sv['pass_sel01']} passAll={sv['pass_sel05']} sel={sv['selected']}/{sv['slot_cap']} bak={sv['backup']} exc={sv['excluded']} brand_sub=${sv['sel_brand_sub_usd']:,.2f} net_contrib=${sv['sel_net_contrib_usd']:,.2f} margin={sv['sel_weighted_margin_pct']}%")
print("Backup pool:", [(b["backup_code"], b["sku"], b["site"], b["margin_pct"], b["last_roi"]) for b in stats["backup_pool"]])
print("Excluded site units:")
for u in all_exc:
    if u["p_sel01"]:
        print(f"  {u['uid']} {u['sku']}@{u['site']}: {u['fail_summary']}")
