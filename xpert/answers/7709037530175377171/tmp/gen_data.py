#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037530175377171 经营损益分析工作流 > 生成经营分析结论（P2，meta_hit=false）
场景：棉朵BloomBaby（棉朵（上海）母婴科技有限公司）基于已核验的 2026-10 收入、毛利、
      费用、库存周转和现金流数据，对 5 个渠道、6 个品类、24 个核心 SKU 做
      同比/环比、预算达成、毛利桥接和费用率拆解，归纳增长驱动、利润拖累、
      异常波动、可持续性风险和次月动作，输出管理层摘要+渠道/品类结论+
      SKU预警清单+行动建议表。
      对比口径：环比=2026-10 vs 2026-09，同比=2026-10 vs 2025-10，预算=2026-10预算。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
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

TID = "7709037530175377171"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_CUR = "2026-10"          # 本月
PERIOD_MOM = "2026-09"          # 环比基期
PERIOD_YOY = "2025-10"          # 同比基期
REPORT_DATE = "2026-11-05"      # 月结分析日
NEXT_MONTH = "2026-11"

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用仓内 P2 惯例）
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
NUM1_FMT = "#,##0.0"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"
PCT2_FMT = "0.00%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if D(b) else 0.0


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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def apportion(total, weights):
    """把 total（元，2位小数）按 weights 比例分摊为整数分，合计恰=total。
    返回 Decimal 列表（元，2位小数）。"""
    total_c = int((D(total) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    w = [D(x) for x in weights]
    wsum = sum(w)
    raw = [Decimal(total_c) * x / wsum for x in w]
    cents = [int(x) for x in raw]          # 正数截断即 floor
    rem = total_c - sum(cents)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - cents[i], reverse=True)
    for i in order[:rem]:
        cents[i] += 1
    assert sum(cents) == total_c
    return [Decimal(c) / Decimal(100) for c in cents]


# ============================================================
# 二、维度定义：5 渠道 / 6 品类 / 24 SKU
# ============================================================
# 渠道：code, 名称, 类型
CHANNELS = [
    ("TM", "天猫旗舰店", "货架电商"),
    ("JD", "京东自营", "货架电商"),
    ("DY", "抖音商城", "内容电商"),
    ("PB", "私域商城", "私域会员"),
    ("RED", "小红书店铺", "内容电商"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
N_CH = len(CHANNELS)

# 品类：code, 名称
CATS = [
    ("FORMULA", "婴幼儿奶粉"),
    ("DIAPER", "纸尿裤"),
    ("WIPE", "湿巾"),
    ("CARE", "婴童洗护"),
    ("FEED", "喂养器具"),
    ("SLEEP", "寝居用品"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
N_CAT = len(CATS)

# SKU：code, 名称, 品类code, 2026-10收入(元), 环比系数(本月/上月), 同比系数(本月/基期),
#      成本率(成本/收入), 预算系数(预算权重/收入), 周转天数目标, 客单价ASP(元/件), 库存增速
SKUS = [
    # FORMULA 婴幼儿奶粉
    ("BB-F01", "棉朵BloomBaby配方奶粉3段·900g罐装", "FORMULA", Decimal("980000.00"),
     Decimal("1.00"), Decimal("1.22"), Decimal("0.63"), Decimal("1.00"), 32, 275, Decimal("0.04")),
    ("BB-F02", "棉朵BloomBaby配方奶粉2段·800g罐装", "FORMULA", Decimal("720000.00"),
     Decimal("0.99"), Decimal("1.18"), Decimal("0.64"), Decimal("0.99"), 30, 240, Decimal("0.04")),
    ("BB-F03", "棉朵BloomBaby羊奶粉3段·800g罐装", "FORMULA", Decimal("860000.00"),
     Decimal("1.02"), Decimal("1.20"), Decimal("0.64"), Decimal("1.01"), 33, 265, Decimal("0.04")),
    ("BB-F04", "棉朵BloomBaby有机奶粉1段·700g罐装", "FORMULA", Decimal("739400.00"),
     Decimal("0.94"), Decimal("1.10"), Decimal("0.65"), Decimal("1.14"), 52, 295, Decimal("0.10")),
    # DIAPER 纸尿裤
    ("BB-D01", "棉朵BloomBaby纸尿裤S码·76片装", "DIAPER", Decimal("700000.00"),
     Decimal("0.97"), Decimal("1.10"), Decimal("0.66"), Decimal("1.00"), 30, 68, Decimal("0.04")),
    ("BB-D02", "棉朵BloomBaby纸尿裤M码·88片装", "DIAPER", Decimal("820000.00"),
     Decimal("0.96"), Decimal("1.12"), Decimal("0.66"), Decimal("1.02"), 28, 78, Decimal("0.04")),
    ("BB-D03", "棉朵BloomBaby纸尿裤L码·76片装", "DIAPER", Decimal("640000.00"),
     Decimal("0.95"), Decimal("1.08"), Decimal("0.67"), Decimal("0.98"), 31, 72, Decimal("0.04")),
    ("BB-D04", "棉朵BloomBaby纸尿裤XL码·64片装", "DIAPER", Decimal("504900.00"),
     Decimal("0.90"), Decimal("1.02"), Decimal("0.72"), Decimal("1.075"), 64, 82, Decimal("0.12")),
    # WIPE 湿巾
    ("BB-W01", "棉朵BloomBaby婴儿湿巾·80抽×6包", "WIPE", Decimal("620000.00"),
     Decimal("1.10"), Decimal("1.35"), Decimal("0.55"), Decimal("1.01"), 26, 45, Decimal("0.04")),
    ("BB-W02", "棉朵BloomBaby纯水湿巾·120抽大包", "WIPE", Decimal("480000.00"),
     Decimal("1.12"), Decimal("1.40"), Decimal("0.55"), Decimal("1.00"), 27, 52, Decimal("0.04")),
    ("BB-W03", "棉朵BloomBaby大包装湿巾·200抽", "WIPE", Decimal("560000.00"),
     Decimal("1.14"), Decimal("1.45"), Decimal("0.56"), Decimal("1.02"), 25, 58, Decimal("0.04")),
    ("BB-W04", "棉朵BloomBaby手口湿巾·便携装", "WIPE", Decimal("243500.00"),
     Decimal("0.82"), Decimal("1.30"), Decimal("0.57"), Decimal("1.15"), 38, 38, Decimal("0.06")),
    # CARE 婴童洗护
    ("BB-C01", "棉朵BloomBaby婴儿沐浴露·300ml", "CARE", Decimal("480000.00"),
     Decimal("1.08"), Decimal("1.22"), Decimal("0.57"), Decimal("1.00"), 30, 58, Decimal("0.04")),
    ("BB-C02", "棉朵BloomBaby婴儿护肤霜·50g", "CARE", Decimal("390000.00"),
     Decimal("1.10"), Decimal("1.28"), Decimal("0.58"), Decimal("1.01"), 32, 75, Decimal("0.04")),
    ("BB-C03", "棉朵BloomBaby洗发沐浴二合一·400ml", "CARE", Decimal("430000.00"),
     Decimal("1.07"), Decimal("1.25"), Decimal("0.57"), Decimal("0.99"), 29, 62, Decimal("0.04")),
    ("BB-C04", "棉朵BloomBaby婴儿防晒霜·SPF30 60ml", "CARE", Decimal("222800.00"),
     Decimal("0.80"), Decimal("1.18"), Decimal("0.59"), Decimal("1.00"), 62, 88, Decimal("0.10")),
    # FEED 喂养器具
    ("BB-E01", "棉朵BloomBaby防胀气奶瓶·240ml", "FEED", Decimal("520000.00"),
     Decimal("0.91"), Decimal("1.18"), Decimal("0.60"), Decimal("1.00"), 34, 128, Decimal("0.04")),
    ("BB-E02", "棉朵BloomBaby硅胶奶嘴·0-6月龄", "FEED", Decimal("330000.00"),
     Decimal("0.90"), Decimal("1.15"), Decimal("0.61"), Decimal("0.98"), 36, 35, Decimal("0.04")),
    ("BB-E03", "棉朵BloomBaby辅食吸盘碗·保温款", "FEED", Decimal("365900.00"),
     Decimal("0.82"), Decimal("1.10"), Decimal("0.62"), Decimal("1.14"), 67, 42, Decimal("0.14")),
    ("BB-E04", "棉朵BloomBaby便携温奶器·车载款", "FEED", Decimal("180000.00"),
     Decimal("0.88"), Decimal("1.12"), Decimal("0.61"), Decimal("1.15"), 58, 156, Decimal("0.10")),
    # SLEEP 寝居用品
    ("BB-S01", "棉朵BloomBaby纯棉襁褓·一键换季", "SLEEP", Decimal("560000.00"),
     Decimal("0.90"), Decimal("1.42"), Decimal("0.61"), Decimal("1.00"), 40, 88, Decimal("0.10")),
    ("BB-S02", "棉朵BloomBaby恒温睡袋·四季款", "SLEEP", Decimal("610000.00"),
     Decimal("0.88"), Decimal("1.50"), Decimal("0.63"), Decimal("1.145"), 79, 135, Decimal("0.16")),
    ("BB-S03", "棉朵BloomBaby安全床围·亲肤款", "SLEEP", Decimal("420000.00"),
     Decimal("0.91"), Decimal("1.38"), Decimal("0.62"), Decimal("0.99"), 42, 96, Decimal("0.08")),
    ("BB-S04", "棉朵BloomBaby珊瑚绒安抚巾·ins风", "SLEEP", Decimal("313500.00"),
     Decimal("0.80"), Decimal("1.40"), Decimal("0.62"), Decimal("1.00"), 48, 55, Decimal("0.12")),
]
N_SKU = len(SKUS)
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]

# 期间收入总额目标（元）：SKU 与渠道两个维度必须各自加总到同一公司口径
T_PY = Decimal("10380000.00")     # 2025-10 公司营业收入
T_MOM = Decimal("12950000.00")    # 2026-09 公司营业收入
T_CUR = Decimal("12690000.00")    # 2026-10 公司营业收入
assert q2(sum(s[3] for s in SKUS)) == T_CUR

# 渠道月度收入（元）：{period: {ch: rev}}，各期合计必须=T_*
CH_REV = {
    "PY": {"TM": Decimal("3450000.00"), "JD": Decimal("3000000.00"), "DY": Decimal("1600000.00"),
           "PB": Decimal("1250000.00"), "RED": Decimal("1080000.00")},
    "MOM": {"TM": Decimal("3885000.00"), "JD": Decimal("3626000.00"), "DY": Decimal("2089000.00"),
            "PB": Decimal("1554000.00"), "RED": Decimal("1796000.00")},
    "CUR": {"TM": Decimal("3904000.00"), "JD": Decimal("3481000.00"), "DY": Decimal("2298000.00"),
            "PB": Decimal("1570000.00"), "RED": Decimal("1437000.00")},
}
assert q2(sum(CH_REV["PY"].values())) == T_PY
assert q2(sum(CH_REV["MOM"].values())) == T_MOM
assert q2(sum(CH_REV["CUR"].values())) == T_CUR
PERIOD_TAG = {"PY": PERIOD_YOY, "MOM": PERIOD_MOM, "CUR": PERIOD_CUR}

# 渠道毛利率目标（本月除 TM 外四个渠道给定，TM 由勾稽残差反推）
# {period: {ch: gm_rate}} —— 仅 JD/DY/PB/RED 使用；TM 每期由 C_t 反推
CH_GM_TARGET = {
    "CUR": {"JD": Decimal("0.39"), "DY": Decimal("0.335"), "PB": Decimal("0.415"), "RED": Decimal("0.345")},
    "MOM": {"JD": Decimal("0.405"), "DY": Decimal("0.348"), "PB": Decimal("0.41"), "RED": Decimal("0.35")},
    "PY": {"JD": Decimal("0.395"), "DY": Decimal("0.36"), "PB": Decimal("0.40"), "RED": Decimal("0.32")},
}

# 渠道预算收入（2026-10，元）：合计=公司预算 12,900,000
BUDGET_TOTAL = Decimal("12900000.00")
CH_BUDGET = {"TM": Decimal("3950000.00"), "JD": Decimal("3560000.00"), "DY": Decimal("2190000.00"),
             "PB": Decimal("1620000.00"), "RED": Decimal("1580000.00")}
assert q2(sum(CH_BUDGET.values())) == BUDGET_TOTAL

# 费用科目：code, 名称；渠道费用合计（元/期）与科目权重
EXP_ITEMS = [
    ("E01", "平台佣金及技术服务费"),
    ("E02", "广告及推广费"),
    ("E03", "物流仓储及履约费"),
    ("E04", "客服及售后费"),
    ("E05", "支付渠道及结算费"),
    ("E06", "人力及折旧摊销"),
    ("E07", "其他运营费用"),
]
EXP_ITEM_BY_CODE = {e[0]: e for e in EXP_ITEMS}
EXP_CODES = [e[0] for e in EXP_ITEMS]
# 渠道×科目权重（本期结构，各期共用）
EXP_W = {
    "TM":  {"E01": 28, "E02": 22, "E03": 18, "E04": 8, "E05": 6, "E06": 10, "E07": 8},
    "JD":  {"E01": 26, "E02": 20, "E03": 20, "E04": 7, "E05": 7, "E06": 12, "E07": 8},
    "DY":  {"E01": 10, "E02": 45, "E03": 15, "E04": 8, "E05": 5, "E06": 10, "E07": 7},
    "PB":  {"E01": 6, "E02": 25, "E03": 22, "E04": 10, "E05": 4, "E06": 24, "E07": 9},
    "RED": {"E01": 18, "E02": 30, "E03": 16, "E04": 9, "E05": 6, "E06": 12, "E07": 9},
}
CH_EXP_TOTAL = {
    "CUR": {"TM": Decimal("745000.00"), "JD": Decimal("665000.00"), "DY": Decimal("725000.00"),
            "PB": Decimal("275000.00"), "RED": Decimal("250000.00")},
    "MOM": {"TM": Decimal("778000.00"), "JD": Decimal("692000.00"), "DY": Decimal("612000.00"),
            "PB": Decimal("263000.00"), "RED": Decimal("298000.00")},
    "PY": {"TM": Decimal("692000.00"), "JD": Decimal("604000.00"), "DY": Decimal("432000.00"),
           "PB": Decimal("210000.00"), "RED": Decimal("190000.00")},
}
assert q2(sum(CH_EXP_TOTAL["CUR"].values())) == Decimal("2660000.00")
assert q2(sum(CH_EXP_TOTAL["MOM"].values())) == Decimal("2643000.00")
assert q2(sum(CH_EXP_TOTAL["PY"].values())) == Decimal("2128000.00")

# 判定阈值（与附件05一致）
TH_BUDGET_WARN = Decimal("0.90")     # 预算达成率<90% 预警
TH_MOM_WARN = Decimal("-0.15")       # 环比收入<=-15% 预警
TH_GM_LOW = Decimal("0.30")          # 毛利率<30% 预警
TH_TURN_DAYS = 60                    # 周转天数>60天 预警
TH_YOY_WEAK = Decimal("0.08")        # 同比增速<8% 预警
TH_CH_ABNORMAL = Decimal("-0.10")    # 渠道环比<=-10% 异常波动
TH_CH_BUDGET = Decimal("0.95")       # 渠道预算达成<95% 未达标
TH_CH_EXP = Decimal("0.28")          # 渠道费用率>28% 高费用拖累
TH_CH_GROWTH = Decimal("0.20")       # 渠道同比>=20% 增长驱动
TH_CAT_SHRINK = Decimal("-0.10")     # 品类环比<=-10% 收缩
TH_CAT_GROWTH = Decimal("0.30")      # 品类同比>=30% 高增长
TH_CAT_INV_RISK = 60                 # 品类周转天数>60 库存风险
TH_CAT_BUDGET = Decimal("0.95")      # 品类预算达成<95% 未达标

# ============================================================
# 三、SKU 三期收入/成本生成（环比/同比系数 → 归一到公司口径）
# ============================================================
def gen_sku_periods():
    """返回 {sku_code: {period: revenue Decimal(元,2dp)}}。
    本月=设计值；上月=本月/环比系数；基期=本月/同比系数；
    上月与基期按公司总额 T_MOM/T_PY 做最大余数归一，保证 SKU 层合计=公司口径。"""
    out = {}
    for s in SKUS:
        code, _, _, oct_rev, mom_f, yoy_f = s[0], s[1], s[2], s[3], s[4], s[5]
        out[code] = {
            "CUR": q2(oct_rev),
            "MOM": oct_rev / mom_f,      # 未舍入原值，稍后归一
            "PY": oct_rev / yoy_f,
        }
    for per, target in (("MOM", T_MOM), ("PY", T_PY)):
        raws = [out[c][per] for c in SKU_CODES]
        vals = apportion(target, raws)
        for c, v in zip(SKU_CODES, vals):
            out[c][per] = v
        assert q2(sum(out[c][per] for c in SKU_CODES)) == target
    return out


SKU_REV = gen_sku_periods()           # {code: {CUR/MOM/PY: Decimal}}
SKU_COST = {}                          # {code: {period: Decimal}}
for s in SKUS:
    code, ratio = s[0], s[6]
    SKU_COST[code] = {p: q2(SKU_REV[code][p] * ratio) for p in ("CUR", "MOM", "PY")}

# 公司口径成本（SKU 层加总）
COST_T = {p: q2(sum(SKU_COST[c][p] for c in SKU_CODES)) for p in ("CUR", "MOM", "PY")}
REV_T = {"CUR": T_CUR, "MOM": T_MOM, "PY": T_PY}
GP_T = {p: q2(REV_T[p] - COST_T[p]) for p in REV_T}
GM_T = {p: pct6_ratio(GP_T[p], REV_T[p]) for p in REV_T}
print("company rev/cost/gm:", {p: (str(REV_T[p]), str(COST_T[p]), GM_T[p]) for p in REV_T})

# SKU 预算：按 收入×预算系数 加权分摊公司预算 12,900,000
SKU_BUDGET = {}
_bud_weights = [SKU_REV[c]["CUR"] * s[7] for c, s in zip(SKU_CODES, SKUS)]
for c, v in zip(SKU_CODES, apportion(BUDGET_TOTAL, _bud_weights)):
    SKU_BUDGET[c] = v
assert q2(sum(SKU_BUDGET.values())) == BUDGET_TOTAL
CAT_BUDGET = {cat: q2(sum(SKU_BUDGET[c] for c in SKU_CODES if SKU_BY_CODE[c][2] == cat))
              for cat in CAT_CODES}
assert q2(sum(CAT_BUDGET.values())) == BUDGET_TOTAL

# SKU 库存（2026-10，成本口径）：平均库存=本月成本×目标周转天数/30，期初/期末按增速拆分
SKU_INV = {}
for s in SKUS:
    code, days, growth = s[0], s[8], s[10]
    avg_inv = SKU_COST[code]["CUR"] * Decimal(days) / Decimal(30)
    close = q2(avg_inv * (1 + D(growth) / 2))
    open_ = q2(avg_inv * (1 - D(growth) / 2))
    # 微调使 (open+close)/2 与 avg_inv 尽量贴合（±0.01元内）
    SKU_INV[code] = {"open": open_, "close": close, "avg": q2((open_ + close) / 2),
                     "days_target": days}
SKU_QTY = {s[0]: int((SKU_REV[s[0]]["CUR"] / D(s[9])).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
           for s in SKUS}
INV_OPEN_T = q2(sum(v["open"] for v in SKU_INV.values()))
INV_CLOSE_T = q2(sum(v["close"] for v in SKU_INV.values()))
INV_AVG_T = q2(sum(v["avg"] for v in SKU_INV.values()))
print("sku inventory open/close/avg:", INV_OPEN_T, INV_CLOSE_T, INV_AVG_T)

# ============================================================
# 四、渠道成本生成（TM 目标毛利率由公司毛利勾稽反推，其余四渠道给定目标；
#    原始成本按比例放大/缩小后经 apportion 分毫级闭合，渠道成本合计=公司成本）
# ============================================================
CH_COST = {p: {} for p in ("CUR", "MOM", "PY")}
CH_GM = {p: {} for p in ("CUR", "MOM", "PY")}
CH_GM_TARGET_SOLVED = {}
for p in ("CUR", "MOM", "PY"):
    targets = dict(CH_GM_TARGET[p])
    # TM 目标 = (公司毛利 - 其他四渠道毛利贡献) / TM收入
    used_gp = sum(CH_REV[p][ch] * D(targets[ch]) for ch in ("JD", "DY", "PB", "RED"))
    g_tm = (D(GP_T[p]) - used_gp) / CH_REV[p]["TM"]
    targets["TM"] = g_tm
    CH_GM_TARGET_SOLVED[p] = targets
    assert Decimal("0.30") <= g_tm <= Decimal("0.48"), (p, g_tm)
    raw_cost = {ch: CH_REV[p][ch] * (1 - D(targets[ch])) for ch in CH_CODES}
    scale = COST_T[p] / sum(raw_cost.values())
    assert abs(scale - 1) < Decimal("0.01"), (p, scale)
    vals = apportion(COST_T[p], [raw_cost[ch] for ch in CH_CODES])
    for ch, v in zip(CH_CODES, vals):
        CH_COST[p][ch] = v
    for ch in CH_CODES:
        CH_GM[p][ch] = pct6_ratio(q2(CH_REV[p][ch] - CH_COST[p][ch]), CH_REV[p][ch])
        assert abs(D(CH_GM[p][ch]) - D(targets[ch])) < Decimal("0.02"), (p, ch, CH_GM[p][ch], targets[ch])
        assert q2(sum(CH_COST[p][c] for c in CH_CODES)) == COST_T[p]
print("channel gm solved targets:", {p: {c: str(CH_GM_TARGET_SOLVED[p][c])[:6] for c in CH_CODES}
                                     for p in ("CUR", "MOM", "PY")})
print("channel gm actual:", {p: {c: CH_GM[p][c] for c in CH_CODES} for p in ("CUR", "MOM", "PY")})

# 渠道聚合指标
CH_MET = {}
for ch in CH_CODES:
    CH_MET[ch] = {}
    for p in ("CUR", "MOM", "PY"):
        rev, cost = CH_REV[p][ch], CH_COST[p][ch]
        gp = q2(rev - cost)
        CH_MET[ch][p] = {"rev": rev, "cost": cost, "gp": gp, "gm": pct6_ratio(gp, rev)}
    cur, mom, py = CH_MET[ch]["CUR"], CH_MET[ch]["MOM"], CH_MET[ch]["PY"]
    CH_MET[ch].update({
        "mom_rev": pct6_ratio(cur["rev"] - mom["rev"], mom["rev"]),
        "yoy_rev": pct6_ratio(cur["rev"] - py["rev"], py["rev"]),
        "budget": CH_BUDGET[ch],
        "attain": pct6_ratio(cur["rev"], CH_BUDGET[ch]),
        "gm_mom": cur["gm"] - mom["gm"],
        "gm_yoy": cur["gm"] - py["gm"],
        "exp": {},   # 下面填
    })
for p in ("CUR", "MOM", "PY"):
    for ch in CH_CODES:
        items = apportion(CH_EXP_TOTAL[p][ch], [EXP_W[ch][e] for e in EXP_CODES])
        CH_MET[ch]["exp"][p] = {"items": dict(zip(EXP_CODES, items)),
                                "total": q2(sum(items))}
        assert CH_MET[ch]["exp"][p]["total"] == CH_EXP_TOTAL[p][ch]
for ch in CH_CODES:
    m = CH_MET[ch]
    cur = m["CUR"]
    m["exp_cur"] = m["exp"]["CUR"]["total"]
    m["exp_mom"] = m["exp"]["MOM"]["total"]
    m["exp_py"] = m["exp"]["PY"]["total"]
    m["exp_ratio"] = pct6_ratio(m["exp_cur"], cur["rev"])
    m["exp_ratio_mom"] = pct6_ratio(m["exp_mom"], CH_MET[ch]["MOM"]["rev"])
    m["exp_ratio_py"] = pct6_ratio(m["exp_py"], CH_MET[ch]["PY"]["rev"])
    m["np"] = q2(cur["gp"] - m["exp_cur"])
    m["np_mom"] = q2(CH_MET[ch]["MOM"]["gp"] - m["exp_mom"])
    m["np_py"] = q2(CH_MET[ch]["PY"]["gp"] - m["exp_py"])
    m["np_margin"] = pct6_ratio(m["np"], cur["rev"])
    # 渠道判定（优先级：异常波动→预算未达标→高费用拖累→增长驱动→平稳运营）
    if D(m["mom_rev"]) <= TH_CH_ABNORMAL:
        m["verdict"] = "异常波动"
    elif D(m["attain"]) < TH_CH_BUDGET:
        m["verdict"] = "预算未达标"
    elif D(m["exp_ratio"]) > TH_CH_EXP:
        m["verdict"] = "高费用拖累"
    elif D(m["yoy_rev"]) >= TH_CH_GROWTH:
        m["verdict"] = "增长驱动"
    else:
        m["verdict"] = "平稳运营"

EXP_T = {p: q2(sum(CH_EXP_TOTAL[p][ch] for ch in CH_CODES)) for p in ("CUR", "MOM", "PY")}
print("channel metrics:")
for ch in CH_CODES:
    m = CH_MET[ch]
    print(" ", ch, "rev", m["CUR"]["rev"], "gm", m["CUR"]["gm"], "mom", m["mom_rev"],
          "yoy", m["yoy_rev"], "attain", m["attain"], "expr", m["exp_ratio"],
          "np", m["np"], m["verdict"])

# ============================================================
# 五、品类/SKU 聚合指标
# ============================================================
CAT_MET = {}
for cat in CAT_CODES:
    codes = [c for c in SKU_CODES if SKU_BY_CODE[c][2] == cat]
    CAT_MET[cat] = {}
    for p in ("CUR", "MOM", "PY"):
        rev = q2(sum(SKU_REV[c][p] for c in codes))
        cost = q2(sum(SKU_COST[c][p] for c in codes))
        gp = q2(rev - cost)
        CAT_MET[cat][p] = {"rev": rev, "cost": cost, "gp": gp, "gm": pct6_ratio(gp, rev)}
    cur, mom, py = CAT_MET[cat]["CUR"], CAT_MET[cat]["MOM"], CAT_MET[cat]["PY"]
    inv_avg = q2(sum(SKU_INV[c]["avg"] for c in codes))
    inv_open = q2(sum(SKU_INV[c]["open"] for c in codes))
    inv_close = q2(sum(SKU_INV[c]["close"] for c in codes))
    turn_days = q1(inv_avg * 30 / cur["cost"]) if cur["cost"] else Decimal("0")
    CAT_MET[cat].update({
        "mom_rev": pct6_ratio(cur["rev"] - mom["rev"], mom["rev"]),
        "yoy_rev": pct6_ratio(cur["rev"] - py["rev"], py["rev"]),
        "budget": CAT_BUDGET[cat],
        "attain": pct6_ratio(cur["rev"], CAT_BUDGET[cat]),
        "inv_open": inv_open, "inv_close": inv_close, "inv_avg": inv_avg,
        "turn_days": turn_days,
    })
    # 品类判定（优先级：收缩→库存风险→预算未达标→高增长→平稳）
    if D(CAT_MET[cat]["mom_rev"]) <= TH_CAT_SHRINK:
        CAT_MET[cat]["verdict"] = "收缩品类"
    elif turn_days > TH_CAT_INV_RISK:
        CAT_MET[cat]["verdict"] = "库存风险品类"
    elif D(CAT_MET[cat]["attain"]) < TH_CAT_BUDGET:
        CAT_MET[cat]["verdict"] = "预算未达标品类"
    elif D(CAT_MET[cat]["yoy_rev"]) >= TH_CAT_GROWTH:
        CAT_MET[cat]["verdict"] = "高增长品类"
    else:
        CAT_MET[cat]["verdict"] = "平稳品类"

SKU_MET = {}
for s in SKUS:
    code = s[0]
    cur_r, mom_r, py_r = SKU_REV[code]["CUR"], SKU_REV[code]["MOM"], SKU_REV[code]["PY"]
    cur_c = SKU_COST[code]["CUR"]
    gp = q2(cur_r - cur_c)
    gm = pct6_ratio(gp, cur_r)
    mom_rev = pct6_ratio(cur_r - mom_r, mom_r)
    yoy_rev = pct6_ratio(cur_r - py_r, py_r)
    attain = pct6_ratio(cur_r, SKU_BUDGET[code])
    inv = SKU_INV[code]
    turn_rate = pct6_ratio(cur_c, inv["avg"])
    turn_days = q1(inv["avg"] * 30 / cur_c) if cur_c else Decimal("0")   # 与交付物 ROUND(...,1) 一致
    flags = {
        "budget": D(attain) < TH_BUDGET_WARN,
        "mom": D(mom_rev) <= TH_MOM_WARN,
        "gm": D(gm) < TH_GM_LOW,
        "turn": turn_days > TH_TURN_DAYS,
        "yoy": D(yoy_rev) < TH_YOY_WEAK,
    }
    SKU_MET[code] = {
        "rev": {"CUR": cur_r, "MOM": mom_r, "PY": py_r},
        "cost": {"CUR": cur_c, "MOM": SKU_COST[code]["MOM"], "PY": SKU_COST[code]["PY"]},
        "gp": gp, "gm": gm, "mom_rev": mom_rev, "yoy_rev": yoy_rev,
        "budget": SKU_BUDGET[code], "attain": attain,
        "inv_open": inv["open"], "inv_close": inv["close"], "inv_avg": inv["avg"],
        "qty": SKU_QTY[code], "turn_rate": turn_rate, "turn_days": turn_days,
        "flags": flags, "warn": any(flags.values()),
    }
FLAG_LABELS = [("budget", "预算达成率低于90%"), ("mom", "环比下滑超15%"),
               ("gm", "毛利率低于30%"), ("turn", "库存周转天数超60天"), ("yoy", "同比增速低于8%")]
WARN_SKUS = [c for c in SKU_CODES if SKU_MET[c]["warn"]]
print("warned skus:", WARN_SKUS, len(WARN_SKUS))
for c in WARN_SKUS:
    m = SKU_MET[c]
    print("  ", c, [k for k, v in m["flags"].items() if v],
          "attain", m["attain"], "mom", m["mom_rev"], "gm", m["gm"],
          "days", m["turn_days"], "yoy", m["yoy_rev"])
print("cat metrics:")
for cat in CAT_CODES:
    m = CAT_MET[cat]
    print("  ", cat, "rev", m["CUR"]["rev"], "gm", m["CUR"]["gm"], "mom", m["mom_rev"],
          "yoy", m["yoy_rev"], "attain", m["attain"], "days", m["turn_days"], m["verdict"])

# ============================================================
# 六、公司级汇总与毛利桥接（环比/同比）
# ============================================================
NET_T = {p: q2(GP_T[p] - EXP_T[p]) for p in REV_T}
EXP_RATIO_T = {p: pct6_ratio(EXP_T[p], REV_T[p]) for p in REV_T}
NP_MARGIN_T = {p: pct6_ratio(NET_T[p], REV_T[p]) for p in REV_T}
print("company net/exp_ratio/np_margin:",
      {p: (str(NET_T[p]), EXP_RATIO_T[p], NP_MARGIN_T[p]) for p in REV_T})

# 毛利桥接：公司级两因素分解 ΔGP = 量效应 + 率效应。
# 量效应=(本月收入-基期收入)×基期毛利率；率效应按残差口径=毛利额变动-量效应，
# 保证 量+率=毛利额变动 分毫不差。渠道层只分解毛利额变动贡献。
BRIDGE = {}
for tag, base, cur_ in (("MOM", "MOM", "CUR"), ("YOY", "PY", "CUR")):
    rows = []
    gp_base = Decimal("0")
    gp_cur = Decimal("0")
    for ch in CH_CODES:
        rev_b, rev_c = CH_MET[ch][base]["rev"], CH_MET[ch][cur_]["rev"]
        gm_b, gm_c = CH_MET[ch][base]["gm"], CH_MET[ch][cur_]["gm"]
        gp_b, gp_c = CH_MET[ch][base]["gp"], CH_MET[ch][cur_]["gp"]
        gp_base += gp_b
        gp_cur += gp_c
        rows.append({"ch": ch, "rev_b": rev_b, "rev_c": rev_c, "gm_b": gm_b, "gm_c": gm_c,
                     "gp_b": gp_b, "gp_c": gp_c, "dgp": q2(gp_c - gp_b),
                     "dgm": q4(D(gm_c) - D(gm_b))})
    gp_base, gp_cur = q2(gp_base), q2(gp_cur)
    dgp = q2(gp_cur - gp_base)
    gm_base = pct6_ratio(gp_base, REV_T[base])
    # 量效应=(本月收入-基期收入)×基期毛利额/基期收入（与交付物公式同式，不预舍入比率）；
    # 率效应按残差口径=毛利额变动-量效应，保证闭合
    qty_eff = q2((REV_T[cur_] - REV_T[base]) * gp_base / REV_T[base])
    rate_eff = q2(dgp - qty_eff)
    BRIDGE[tag] = {"rows": rows, "gp_base": gp_base, "gp_cur": gp_cur,
                   "qty_eff": qty_eff, "rate_eff": rate_eff, "dgp": dgp,
                   "gm_base": gm_base, "gm_cur": pct6_ratio(gp_cur, REV_T[cur_])}
    assert q2(qty_eff + rate_eff) == dgp
    assert gp_cur == GP_T[cur_] and gp_base == GP_T[base]
print("bridge mom:", BRIDGE["MOM"]["qty_eff"], BRIDGE["MOM"]["rate_eff"], BRIDGE["MOM"]["dgp"])
print("bridge yoy:", BRIDGE["YOY"]["qty_eff"], BRIDGE["YOY"]["rate_eff"], BRIDGE["YOY"]["dgp"])

# 增长驱动/利润拖累排序（按贡献）
CH_DGP_MOM = sorted(CH_CODES, key=lambda c: CH_MET[c]["CUR"]["gp"] - CH_MET[c]["MOM"]["gp"], reverse=True)
EXP_RATIO_CHG = sorted(CH_CODES, key=lambda c: D(CH_MET[c]["exp_ratio"]) - D(CH_MET[c]["exp_ratio_mom"]),
                       reverse=True)
print("gp mom ranking:", [(c, str(CH_MET[c]['CUR']['gp'] - CH_MET[c]['MOM']['gp'])) for c in CH_DGP_MOM])
print("exp ratio up ranking:", [(c, str(D(CH_MET[c]['exp_ratio']) - D(CH_MET[c]['exp_ratio_mom'])))
                                for c in EXP_RATIO_CHG])

# ============================================================
# 七、公司级库存月度与现金流月度（事实数据，5-10月窗口）
# ============================================================
# 公司库存月度：2026-03~2026-10 期末库存（成本口径）+ 本月销售成本。
# 2026-09 期末=ΣSKU期初库存、2026-10 期末=ΣSKU期末库存（与附件03勾稽）；
# 2026-05~08 为经营序列常规值；2026-03 行仅期末余额（作为4月平均库存分母）。
INV_MONTHS = [
    # (月份, 期末库存金额, 本月销售成本或None)
    ("2026-03", Decimal("8150000.00"), None),
    ("2026-04", Decimal("8480000.00"), Decimal("7050000.00")),
    ("2026-05", Decimal("8700000.00"), Decimal("7180000.00")),
    ("2026-06", Decimal("9000000.00"), Decimal("7120000.00")),
    ("2026-07", Decimal("9300000.00"), Decimal("7380000.00")),
    ("2026-08", Decimal("9550000.00"), Decimal("7640000.00")),
    ("2026-09", INV_OPEN_T, COST_T["MOM"]),
    ("2026-10", INV_CLOSE_T, COST_T["CUR"]),
]
# 现金流月度：2026-04 期初余额 + 2026-05~10 经营现金流
# (月份, 销售收现, 采购付现, 费用付现, 其他收支净额, 期末余额或None)
CF_MONTHS = [
    ("2026-04", None, None, None, None, Decimal("18900000.00")),
    ("2026-05", Decimal("11180000.00"), Decimal("6980000.00"), Decimal("2160000.00"),
     Decimal("-110000.00"), None),
    ("2026-06", Decimal("10860000.00"), Decimal("6920000.00"), Decimal("2190000.00"),
     Decimal("-95000.00"), None),
    ("2026-07", Decimal("11520000.00"), Decimal("7180000.00"), Decimal("2240000.00"),
     Decimal("-140000.00"), None),
    ("2026-08", Decimal("12420000.00"), Decimal("7740000.00"), Decimal("2310000.00"),
     Decimal("-180000.00"), None),
    ("2026-09", Decimal("12940000.00"), Decimal("8210000.00"), Decimal("2380000.00"),
     Decimal("-160000.00"), None),
    ("2026-10", Decimal("12480000.00"), Decimal("8960000.00"), Decimal("2540000.00"),
     Decimal("-260000.00"), None),
]
# 现金流勾稽：期末余额=上月末+经营净额
_cf_bal = Decimal("18900000.00")
CF_ROWS = []
for i, (mo, cin, cpur, cexp, coth, cb) in enumerate(CF_MONTHS):
    if cin is None:
        CF_ROWS.append({"month": mo, "in": None, "pur": None, "exp": None, "oth": None,
                        "net": None, "bal": cb})
        continue
    net = q2(D(cin) - D(cpur) - D(cexp) + D(coth))
    _cf_bal = q2(_cf_bal + net)
    CF_ROWS.append({"month": mo, "in": D(cin), "pur": D(cpur), "exp": D(cexp),
                    "oth": D(coth), "net": net, "bal": _cf_bal})
assert CF_ROWS[-1]["bal"] == Decimal("29545000.00"), CF_ROWS[-1]["bal"]
CF_CUR = CF_ROWS[-1]
CF_MOM = CF_ROWS[-2]
print("cf oct net:", CF_CUR["net"], "bal:", CF_CUR["bal"],
      "| mom net:", CF_MOM["net"], "momchg:", pct6_ratio(CF_CUR["net"] - CF_MOM["net"], CF_MOM["net"]))

# ============================================================
# 八、附件01 月度经营分析任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["分析对象", f"{ENTITY}（{LEGAL_ENTITY}）2026-10 月度经营数据", "分析期间", "本月2026-10，环比基期2026-09，同比基期2025-10"],
    ["分析维度", f"{N_CH}个渠道 × {N_CAT}个品类 × {N_SKU}个核心SKU", "对比口径", "环比=本月/上月-1；同比=本月/基期-1，保留6位小数"],
    ["预算口径", "2026-10 收入预算（渠道/品类/SKU三个维度分别编制）", "预算达成率", "本月收入÷预算收入，保留6位小数"],
    ["毛利口径", "毛利额=营业收入-商品成本；毛利率=毛利额÷营业收入", "费用口径", "费用按渠道维度归集，品类/SKU维度止于毛利层"],
    ["周转口径", "周转天数=平均库存金额÷(本月销售成本÷30)", "现金流口径", "经营活动现金流=销售收现-采购付现-费用付现+其他收支净额"],
    ["数据基础", "收入/成本/费用/库存/现金流均已经过核验", "分析基准日", REPORT_DATE],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 60, 14, 60],
            title=f"{ENTITY} · 附件01 2026-10 月度经营分析任务总账",
            notes=["口径：本附件只提供分析范围与任务口径；渠道数据见附件02，SKU/品类明细见附件03，"
                   "费用/库存/现金流见附件04，预算与判定阈值见附件05。"])
ws2 = wb.create_sheet("分析任务清单")
tasks = [
    ["T1", "同比/环比测算", "对5渠道/6品类/24SKU分别计算收入环比、同比与预算达成率"],
    ["T2", "毛利桥接", "本月毛利额=上月毛利额+量效应+率效应，分渠道分解毛利额变动"],
    ["T3", "费用率拆解", "按7个费用科目×5渠道拆解本月费用结构，计算费用率及环比/同比变动"],
    ["T4", "库存周转", "SKU/品类/公司三级库存周转天数测算，识别慢动销SKU"],
    ["T5", "现金流分析", "6个月经营现金流趋势与期末余额勾稽，评估流动性"],
    ["T6", "结论归纳", "归纳增长驱动、利润拖累、异常波动、可持续性风险与次月动作"],
    ["T7", "交付物编制", "输出管理层摘要、渠道结论、品类结论、SKU预警清单与行动建议表"],
]
write_table(ws2, 1, ["序号", "任务", "内容"], tasks, widths=[8, 16, 90],
            title=f"{ENTITY} · 附件01 月度经营分析任务清单（7项）",
            notes=["口径：全部任务仅使用附件02-05数据独立完成，不得引入附件外数据。"])
ws3 = wb.create_sheet("数据源索引")
src_rows = [
    ["附件02", "渠道月度经营数据台账", "5渠道×3期（2025-10/2026-09/2026-10）营业收入与商品成本"],
    ["附件03", "SKU品类经营明细台账", "24SKU×3期收入/成本、期初期末库存、销量、SKU-品类映射"],
    ["附件04", "费用库存与现金流台账", "7费用科目×5渠道×3期费用、公司8个月库存、6个月现金流"],
    ["附件05", "预算与判定阈值规范", "2026-10渠道/品类/SKU预算、判定阈值与预警规则"],
]
write_table(ws3, 1, ["附件", "名称", "内容"], src_rows, widths=[10, 26, 90],
            title=f"{ENTITY} · 附件01 分析数据源索引")
wb.save(os.path.join(ATT, "附件01_月度经营分析任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 渠道月度经营数据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道月度经营汇总"
ch_rows = []
for ch in CH_CODES:
    ch_rows.append([ch, CH_BY_CODE[ch][1], CH_BY_CODE[ch][2],
                    CH_MET[ch]["PY"]["rev"], CH_MET[ch]["MOM"]["rev"], CH_MET[ch]["CUR"]["rev"],
                    CH_MET[ch]["PY"]["cost"], CH_MET[ch]["MOM"]["cost"], CH_MET[ch]["CUR"]["cost"]])
ch_rows.append(["合计", "—", "—",
                sum(CH_MET[c]["PY"]["rev"] for c in CH_CODES),
                sum(CH_MET[c]["MOM"]["rev"] for c in CH_CODES),
                sum(CH_MET[c]["CUR"]["rev"] for c in CH_CODES),
                sum(CH_MET[c]["PY"]["cost"] for c in CH_CODES),
                sum(CH_MET[c]["MOM"]["cost"] for c in CH_CODES),
                sum(CH_MET[c]["CUR"]["cost"] for c in CH_CODES)])
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型",
                    "2025-10营业收入元", "2026-09营业收入元", "2026-10营业收入元",
                    "2025-10商品成本元", "2026-09商品成本元", "2026-10商品成本元"],
            ch_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[10, 16, 10, 17, 17, 17, 17, 17, 17],
            title=f"{ENTITY} · 附件02 渠道月度经营数据台账（{N_CH}渠道×3期）",
            notes=["口径：营业收入=渠道净销售额（扣除退款，不含税）；商品成本=对应期间销售商品的采购成本。"
                   "本表仅为核验后事实数据，毛利率/环比/同比等分析指标由分析方计算。"],
            bold_last=True)
ws2 = wb.create_sheet("口径说明")
fd_rows = [
    ["营业收入", "各渠道当月净销售额合计，扣除退款与取消订单，不含增值税"],
    ["商品成本", "当月销售商品对应的采购成本（不含物流仓储费用，费用见附件04）"],
    ["期间定义", "2025-10=同比基期，2026-09=环比基期，2026-10=本月"],
    ["数据来源", "渠道结算后台+ERP成本核算，经财务共享中心核验"],
    ["一致性要求", "5渠道收入合计=SKU收入合计=品类收入合计=公司营业收入"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件02 数据口径说明")
wb.save(os.path.join(ATT, "附件02_渠道月度经营数据台账.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 SKU品类经营明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU经营明细"
sku_rows = []
for s in SKUS:
    code = s[0]
    sku_rows.append([code, s[1], s[2], CAT_BY_CODE[s[2]][1],
                     SKU_REV[code]["PY"], SKU_REV[code]["MOM"], SKU_REV[code]["CUR"],
                     SKU_COST[code]["PY"], SKU_COST[code]["MOM"], SKU_COST[code]["CUR"]])
sku_rows.append(["合计", f"{N_SKU}个SKU", "—", "—",
                 sum(SKU_REV[c]["PY"] for c in SKU_CODES),
                 sum(SKU_REV[c]["MOM"] for c in SKU_CODES),
                 sum(SKU_REV[c]["CUR"] for c in SKU_CODES),
                 sum(SKU_COST[c]["PY"] for c in SKU_CODES),
                 sum(SKU_COST[c]["MOM"] for c in SKU_CODES),
                 sum(SKU_COST[c]["CUR"] for c in SKU_CODES)])
write_table(ws, 1, ["SKU编码", "SKU名称", "品类编码", "品类名称",
                    "2025-10营业收入元", "2026-09营业收入元", "2026-10营业收入元",
                    "2025-10商品成本元", "2026-09商品成本元", "2026-10商品成本元"],
            sku_rows, fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT},
            widths=[10, 40, 10, 12, 17, 17, 17, 17, 17, 17],
            title=f"{ENTITY} · 附件03 SKU品类经营明细台账（{N_SKU}个SKU×3期）",
            notes=["口径：SKU收入/成本为全渠道合计口径；品类指标=所属SKU加总；"
                   "24个SKU分属6个品类，每品类4个SKU。"],
            bold_last=True)
ws2 = wb.create_sheet("SKU库存台账")
inv_rows = []
for s in SKUS:
    code = s[0]
    inv_rows.append([code, s[1], CAT_BY_CODE[s[2]][1], SKU_INV[code]["open"],
                     SKU_INV[code]["close"], SKU_QTY[code], SKU_COST[code]["CUR"]])
inv_rows.append(["合计", f"{N_SKU}个SKU", "—",
                 sum(v["open"] for v in SKU_INV.values()),
                 sum(v["close"] for v in SKU_INV.values()),
                 sum(SKU_QTY.values()),
                 sum(SKU_COST[c]["CUR"] for c in SKU_CODES)])
write_table(ws2, 1, ["SKU编码", "SKU名称", "品类", "期初库存成本元(2026-09-30)",
                     "期末库存成本元(2026-10-31)", "本月销量件数", "本月销售成本元"],
            inv_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT},
            widths=[10, 40, 12, 20, 20, 12, 16],
            title=f"{ENTITY} · 附件03 SKU库存台账（2026-10，成本口径）",
            notes=["口径：库存为商品成本口径（不含物流仓储费）；期初=2026-09-30期末，期末=2026-10-31期末；"
                   "周转天数由分析方依据期初/期末/销售成本自行计算。"],
            bold_last=True)
ws3 = wb.create_sheet("品类映射")
cat_rows = [[c[0], c[1], sum(1 for s in SKUS if s[2] == c[0]),
             "、".join(s[0] for s in SKUS if s[2] == c[0])] for c in CATS]
write_table(ws3, 1, ["品类编码", "品类名称", "SKU数", "所属SKU编码"], cat_rows,
            widths=[10, 14, 8, 60], title=f"{ENTITY} · 附件03 SKU-品类映射表（6品类×4SKU）")
wb.save(os.path.join(ATT, "附件03_SKU品类经营明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 费用库存与现金流台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "费用明细台账"
exp_rows = []
for ch in CH_CODES:
    for e in EXP_CODES:
        exp_rows.append([ch, CH_BY_CODE[ch][1], e, EXP_ITEM_BY_CODE[e][1],
                         CH_MET[ch]["exp"]["PY"]["items"][e],
                         CH_MET[ch]["exp"]["MOM"]["items"][e],
                         CH_MET[ch]["exp"]["CUR"]["items"][e]])
exp_rows.append(["合计", f"{N_CH}个渠道×{len(EXP_CODES)}科目", "—", "全部费用科目",
                 EXP_T["PY"], EXP_T["MOM"], EXP_T["CUR"]])
write_table(ws, 1, ["渠道编码", "渠道名称", "费用科目编码", "费用科目",
                    "2025-10金额元", "2026-09金额元", "2026-10金额元"],
            exp_rows, fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT},
            widths=[10, 16, 12, 24, 16, 16, 16],
            title=f"{ENTITY} · 附件04 费用明细台账（{N_CH}渠道×{len(EXP_CODES)}科目×3期）",
            notes=["口径：费用为期间费用口径（不含商品成本与平台佣金外的销售折扣）；"
                   "渠道费用合计见各渠道行组加总，公司费用合计=5渠道加总。"],
            bold_last=True)
ws2 = wb.create_sheet("公司库存月度台账")
inv_m_rows = [[r[0], r[1], r[2] if r[2] is not None else "—"] for r in INV_MONTHS]
write_table(ws2, 1, ["月份", "期末库存金额元(成本口径)", "本月销售成本元"], inv_m_rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT}, widths=[10, 24, 20],
            title=f"{ENTITY} · 附件04 公司库存月度台账（2026-03~2026-10，成本口径）",
            notes=["口径：期末库存为月末时点库存成本；2026-09期末=ΣSKU期初库存、2026-10期末=ΣSKU期末库存，"
                   "与附件03勾稽；2026-03行仅期末余额（供4月平均库存分母）。"])
ws3 = wb.create_sheet("现金流量月度台账")
cf_rows = [[r["month"], r["in"] if r["in"] is not None else "—",
            r["pur"] if r["pur"] is not None else "—",
            r["exp"] if r["exp"] is not None else "—",
            r["oth"] if r["oth"] is not None else "—",
            r["net"] if r["net"] is not None else "—", r["bal"]]
           for r in CF_ROWS]
write_table(ws3, 1, ["月份", "销售商品收到的现金元", "购买商品支付的现金元",
                     "支付各项费用现金元", "其他收支净额元", "经营活动现金流净额元", "期末现金余额元"],
            cf_rows, fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT},
            widths=[10, 20, 20, 18, 16, 20, 18],
            title=f"{ENTITY} · 附件04 现金流量月度台账（2026-04~2026-10）",
            notes=["口径：经营净额=销售收现-采购付现-费用付现+其他收支净额；期末余额=上月末余额+本月净额，"
                   "2026-04行为期初余额行（仅期末余额）。"])
wb.save(os.path.join(ATT, "附件04_费用库存与现金流台账.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 预算与判定阈值规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道预算"
chb_rows = [[ch, CH_BY_CODE[ch][1], CH_BUDGET[ch]] for ch in CH_CODES]
chb_rows.append(["合计", "—", BUDGET_TOTAL])
write_table(ws, 1, ["渠道编码", "渠道名称", "2026-10收入预算元"], chb_rows,
            fmts={3: NUM2_FMT}, widths=[10, 16, 20], bold_last=True,
            title=f"{ENTITY} · 附件05 渠道2026-10收入预算（合计{BUDGET_TOTAL:,.2f}元）",
            notes=["口径：渠道预算为公司年度预算在渠道间的分解，合计=公司预算总额。"])
ws2 = wb.create_sheet("品类预算")
catb_rows = [[cat, CAT_BY_CODE[cat][1], CAT_BUDGET[cat]] for cat in CAT_CODES]
catb_rows.append(["合计", "—", BUDGET_TOTAL])
write_table(ws2, 1, ["品类编码", "品类名称", "2026-10收入预算元"], catb_rows,
            fmts={3: NUM2_FMT}, widths=[10, 14, 20], bold_last=True,
            title=f"{ENTITY} · 附件05 品类2026-10收入预算（=所属SKU预算加总）",
            notes=["口径：品类预算=所属4个SKU预算之和；6品类合计=公司预算总额。"])
ws3 = wb.create_sheet("SKU预算")
skub_rows = [[s[0], s[1], CAT_BY_CODE[s[2]][1], SKU_BUDGET[s[0]]] for s in SKUS]
skub_rows.append(["合计", f"{N_SKU}个SKU", "—", BUDGET_TOTAL])
write_table(ws3, 1, ["SKU编码", "SKU名称", "品类", "2026-10收入预算元"], skub_rows,
            fmts={4: NUM2_FMT}, widths=[10, 40, 12, 20], bold_last=True,
            title=f"{ENTITY} · 附件05 SKU2026-10收入预算（{N_SKU}个SKU，合计{BUDGET_TOTAL:,.2f}元）",
            notes=["口径：SKU预算经渠道/品类预算一致性校验；24个SKU合计=公司预算总额。"])
ws4 = wb.create_sheet("判定阈值规范")
th_rows = [
    ["SKU预算达成率", "<90% 判预算未达标预警", "达成率=本月收入÷预算收入，保留6位小数"],
    ["SKU环比收入", "≤-15% 判环比下滑预警", "环比=本月÷上月-1，恰=-15%按预警处理"],
    ["SKU毛利率", "<30% 判毛利率偏低预警", "毛利率=毛利额÷本月收入"],
    ["SKU库存周转天数", ">60天 判周转偏慢预警", "周转天数=平均库存÷(本月销售成本÷30)"],
    ["SKU同比增速", "<8% 判同比增长乏力预警", "同比=本月÷基期-1"],
    ["SKU预警结论", "任一指标触发即列入预警清单", "预警清单须逐条给出触发指标与处置建议"],
    ["渠道异常波动", "环比收入≤-10% 判异常波动", "优先于预算/费用判定"],
    ["渠道预算未达标", "预算达成率<95% 判预算未达标", "达成率<95%且环比>-10%时适用"],
    ["渠道高费用拖累", "费用率>28% 判高费用拖累", "费用率=渠道费用÷渠道收入"],
    ["渠道增长驱动", "同比≥20%且未触发前述判定 判增长驱动", "其余判平稳运营"],
    ["品类收缩", "环比收入≤-10% 判收缩品类", "优先判定"],
    ["品类库存风险", "周转天数>60天 判库存风险品类", "收缩未触发时适用"],
    ["品类预算未达标", "预算达成率<95% 判预算未达标品类", "其余按同比≥30%判高增长，否则平稳"],
    ["毛利桥接", "Δ毛利额=量效应+率效应，量效应=(本月收入-基期收入)×基期毛利率", "率效应按残差口径=毛利额变动-量效应，勾稽差必须=0"],
    ["归集闭合", "SKU层=品类层=渠道层=公司层各期收入/成本/毛利合计差异=0", "费用=渠道层加总=科目层加总；预算三维合计一致"],
]
write_table(ws4, 1, ["判定维度", "阈值与判定", "口径说明"], th_rows,
            widths=[18, 46, 70], title=f"{ENTITY} · 附件05 判定阈值与预警规范",
            notes=["口径：恰压线按「≤阈值判预警/低档」处理；金额差异容差0.00元。"])
ws5 = wb.create_sheet("分析任务与交付要求")
dl_rows = [
    ["分析范围", "5渠道×6品类×24SKU，2026-10月度经营数据"],
    ["必做分析", "同比/环比、预算达成、毛利桥接、费用率拆解、库存周转、现金流"],
    ["必做结论", "增长驱动、利润拖累、异常波动、可持续性风险、次月动作"],
    ["交付结构", "管理层摘要+渠道结论+品类结论+SKU预警清单+行动建议表"],
    ["载体要求", "结构化Excel底稿，关键汇总使用真实公式并可复算"],
]
write_table(ws5, 1, ["项目", "要求"], dl_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件05 分析任务与交付要求")
wb.save(os.path.join(ATT, "附件05_预算与判定阈值规范.xlsx"))
print("att05 done")
print("ALL ATTACHMENTS DONE")

# ============================================================
# 十三、交付物：月度经营分析结论工作簿（真实公式 + OOXML 缓存）
# ============================================================
DEL_FILE = os.path.join(DEL, "棉朵BloomBaby_2026-10月度经营分析结论.xlsx")
dwb = openpyxl.Workbook()
dwb.remove(dwb.active)
S_CH = "渠道经营分析"
S_CAT = "品类经营分析"
S_SKU = "SKU经营明细"
S_EXP = "费用率拆解"
S_BRIDGE = "毛利桥接"
S_INV = "库存与现金流"
S_WARN = "SKU预警与行动建议"
S_SUM = "管理层摘要"
S_CHK = "归集闭合校验"


def new_sheet(title):
    ws = dwb.create_sheet(title)
    return ws


# ---------- 预计算交付物缓存值 ----------
# 公司级（渠道合计行=公司口径）
CO = {
    "rev": {p: REV_T[p] for p in REV_T},
    "cost": COST_T,
    "gp": GP_T,
    "gm": GM_T,
    "mom_rev": {"CUR": pct6_ratio(REV_T["CUR"] - REV_T["MOM"], REV_T["MOM"]),
                "MOM": None, "PY": None},
}
CO["mom_rev"]["CUR"] = pct6_ratio(REV_T["CUR"] - REV_T["MOM"], REV_T["MOM"])
CO["yoy_rev"] = pct6_ratio(REV_T["CUR"] - REV_T["PY"], REV_T["PY"])
CO["attain"] = pct6_ratio(REV_T["CUR"], BUDGET_TOTAL)
CO["exp"] = EXP_T
CO["exp_ratio"] = EXP_RATIO_T
CO["net"] = NET_T
CO["np_margin"] = NP_MARGIN_T
# 公司上月/基期净利率（供摘要环比/同比用）
CO["np_mom"] = q2(GP_T["MOM"] - EXP_T["MOM"])
CO["np_py"] = q2(GP_T["PY"] - EXP_T["PY"])
CO["np_margin_mom"] = pct6_ratio(CO["np_mom"], REV_T["MOM"])
CO["np_margin_py"] = pct6_ratio(CO["np_py"], REV_T["PY"])
# 公司费用率变动
CO["exp_ratio_chg_mom"] = q6(D(EXP_RATIO_T["CUR"]) - D(EXP_RATIO_T["MOM"]))
CO["exp_ratio_chg_yoy"] = q6(D(EXP_RATIO_T["CUR"]) - D(EXP_RATIO_T["PY"]))
# 公司毛利率变动
CO["gm_chg_mom"] = q6(D(GM_T["CUR"]) - D(GM_T["MOM"]))
CO["gm_chg_yoy"] = q6(D(GM_T["CUR"]) - D(GM_T["PY"]))
# 公司净利环比/同比
CO["net_chg_mom"] = pct6_ratio(NET_T["CUR"] - NET_T["MOM"], NET_T["MOM"])
CO["net_chg_yoy"] = pct6_ratio(NET_T["CUR"] - NET_T["PY"], NET_T["PY"])
# 库存月度（与 S_INV 表同式）
INV_CALC = []
_prev_end = None
for i, (mo, end, cost) in enumerate(INV_MONTHS):
    if cost is None:
        INV_CALC.append({"month": mo, "end": end, "cost": None, "avg": None,
                         "rate": None, "days": None, "chg": None})
        _prev_end = end
        continue
    avg = q2((D(_prev_end) + D(end)) / 2)
    rate = pct6_ratio(cost, avg)
    days = q1(avg * 30 / cost)
    chg = pct6_ratio(end - _prev_end, _prev_end)
    INV_CALC.append({"month": mo, "end": end, "cost": cost, "avg": avg,
                     "rate": rate, "days": days, "chg": chg})
    _prev_end = end
# 现金流月度（与 S_INV 表同式）
CF_CALC = []
_prev_bal = Decimal("0")
_prev_net = None
for i, r in enumerate(CF_ROWS):
    if r["net"] is None:
        CF_CALC.append({"net": None, "bal": r["bal"], "net_chg": None, "chk": None})
        _prev_bal = r["bal"]
        continue
    net_chg = pct6_ratio(r["net"] - _prev_net, _prev_net) if _prev_net is not None else None
    chk = q2(r["bal"] - r["net"] - _prev_bal)
    CF_CALC.append({"net": r["net"], "bal": r["bal"], "net_chg": net_chg, "chk": chk})
    _prev_bal = r["bal"]
    _prev_net = r["net"]
# 费用科目级（S3 用）
EXP_ITEM_MET = {}
for e in EXP_CODES:
    cur_t = q2(sum(CH_MET[ch]["exp"]["CUR"]["items"][e] for ch in CH_CODES))
    mom_t = q2(sum(CH_MET[ch]["exp"]["MOM"]["items"][e] for ch in CH_CODES))
    py_t = q2(sum(CH_MET[ch]["exp"]["PY"]["items"][e] for ch in CH_CODES))
    d_cur = pct6_ratio(cur_t, REV_T["CUR"])
    d_mom = pct6_ratio(mom_t, REV_T["MOM"])
    d_py = pct6_ratio(py_t, REV_T["PY"])
    i_chg = q6(D(d_cur) - D(d_mom))
    j_chg = q6(D(d_cur) - D(d_py))
    if i_chg > Decimal("0.0015") and j_chg > Decimal("0.0015"):
        kd = "费用率持续上升"
    elif i_chg < Decimal("-0.0015") and j_chg < Decimal("-0.0015"):
        kd = "费用率持续下降"
    elif i_chg > Decimal("0.0015"):
        kd = "本月费用率上升"
    elif j_chg > Decimal("0.0015"):
        kd = "基期对比偏高"
    else:
        kd = "费用率平稳"
    EXP_ITEM_MET[e] = {"cur": cur_t, "mom": mom_t, "py": py_t,
                       "rate_cur": d_cur, "rate_mom": d_mom, "rate_py": d_py,
                       "chg_mom": i_chg, "chg_yoy": j_chg, "verdict": kd}
# 渠道费用率判定
CH_EXP_VERDICT = {}
for ch in CH_CODES:
    m = CH_MET[ch]
    h = q6(D(m["exp_ratio"]) - D(m["exp_ratio_mom"]))
    if h > Decimal("0.02"):
        CH_EXP_VERDICT[ch] = "费用率显著上升"
    elif h > Decimal("0.005"):
        CH_EXP_VERDICT[ch] = "费用率温和上升"
    elif h < Decimal("-0.005"):
        CH_EXP_VERDICT[ch] = "费用率下降"
    else:
        CH_EXP_VERDICT[ch] = "费用率平稳"

# ---------- Sheet: 渠道经营分析 ----------
ws = new_sheet(S_CH)
put(ws, 1, 1, f"{ENTITY} · 渠道经营分析（2026-10）", bold=True)
ws.merge_cells("A1:V1")
CH_HDR = ["渠道编码", "渠道名称", "渠道类型", "本月营业收入元", "上月营业收入元", "基期营业收入元",
          "本月商品成本元", "上月商品成本元", "基期商品成本元", "本月毛利额元", "本月毛利率",
          "上月毛利率", "基期毛利率", "环比收入", "同比收入", "本月预算收入元", "预算达成率",
          "本月费用额元", "本月费用率", "本月净利润元", "本月净利率", "判定"]
# write_table(start_row=3, 无title) → 表头在第3行，数据自第4行起
_hdr, data_first, _ = write_table(ws, 3, CH_HDR, [])
for i, ch in enumerate(CH_CODES):
    r = data_first + i
    m = CH_MET[ch]
    put(ws, r, 1, ch)
    put(ws, r, 2, CH_BY_CODE[ch][1])
    put(ws, r, 3, CH_BY_CODE[ch][2])
    put(ws, r, 4, m["CUR"]["rev"], fmt=NUM2_FMT)
    put(ws, r, 5, m["MOM"]["rev"], fmt=NUM2_FMT)
    put(ws, r, 6, m["PY"]["rev"], fmt=NUM2_FMT)
    put(ws, r, 7, m["CUR"]["cost"], fmt=NUM2_FMT)
    put(ws, r, 8, m["MOM"]["cost"], fmt=NUM2_FMT)
    put(ws, r, 9, m["PY"]["cost"], fmt=NUM2_FMT)
    put(ws, r, 10, (f"=ROUND(D{r}-G{r},2)", m["CUR"]["gp"]), fmt=NUM2_FMT)
    put(ws, r, 11, (f"=IF(D{r}>0,ROUND(J{r}/D{r},6),0)", m["CUR"]["gm"]), fmt=PCT6_FMT)
    put(ws, r, 12, (f"=IF(E{r}>0,ROUND((E{r}-H{r})/E{r},6),0)", m["MOM"]["gm"]), fmt=PCT6_FMT)
    put(ws, r, 13, (f"=IF(F{r}>0,ROUND((F{r}-I{r})/F{r},6),0)", m["PY"]["gm"]), fmt=PCT6_FMT)
    put(ws, r, 14, (f"=ROUND((D{r}-E{r})/E{r},6)", m["mom_rev"]), fmt=PCT6_FMT)
    put(ws, r, 15, (f"=ROUND((D{r}-F{r})/F{r},6)", m["yoy_rev"]), fmt=PCT6_FMT)
    put(ws, r, 16, m["budget"], fmt=NUM2_FMT)
    put(ws, r, 17, (f"=IF(P{r}>0,ROUND(D{r}/P{r},6),0)", m["attain"]), fmt=PCT6_FMT)
    put(ws, r, 18, m["exp_cur"], fmt=NUM2_FMT)
    put(ws, r, 19, (f"=IF(D{r}>0,ROUND(R{r}/D{r},6),0)", m["exp_ratio"]), fmt=PCT6_FMT)
    put(ws, r, 20, (f"=ROUND(J{r}-R{r},2)", m["np"]), fmt=NUM2_FMT)
    put(ws, r, 21, (f"=IF(D{r}>0,ROUND(T{r}/D{r},6),0)", m["np_margin"]), fmt=PCT6_FMT)
    put(ws, r, 22, (f'=IF(N{r}<=-0.10,"异常波动",IF(Q{r}<0.95,"预算未达标",'
                    f'IF(S{r}>0.28,"高费用拖累",IF(O{r}>=0.20,"增长驱动","平稳运营"))))',
         m["verdict"]))
tot_r = data_first + N_CH   # =10
put(ws, tot_r, 1, "合计", bold=True)
put(ws, tot_r, 2, "—")
put(ws, tot_r, 3, "—")
for c in range(4, 10):
    col = get_column_letter(c)
    put(ws, tot_r, c, (f"=SUM({col}{data_first}:{col}{tot_r-1})",
                       {4: REV_T["CUR"], 5: REV_T["MOM"], 6: REV_T["PY"],
                        7: COST_T["CUR"], 8: COST_T["MOM"], 9: COST_T["PY"]}[c]),
        fmt=NUM2_FMT, bold=True)
put(ws, tot_r, 10, (f"=ROUND(D{tot_r}-G{tot_r},2)", GP_T["CUR"]), fmt=NUM2_FMT, bold=True)
put(ws, tot_r, 11, (f"=IF(D{tot_r}>0,ROUND(J{tot_r}/D{tot_r},6),0)", GM_T["CUR"]), fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 12, (f"=IF(E{tot_r}>0,ROUND((E{tot_r}-H{tot_r})/E{tot_r},6),0)", GM_T["MOM"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 13, (f"=IF(F{tot_r}>0,ROUND((F{tot_r}-I{tot_r})/F{tot_r},6),0)", GM_T["PY"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 14, (f"=ROUND((D{tot_r}-E{tot_r})/E{tot_r},6)", CO["mom_rev"]["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 15, (f"=ROUND((D{tot_r}-F{tot_r})/F{tot_r},6)", CO["yoy_rev"]), fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 16, (f"=SUM(P{data_first}:P{tot_r-1})", BUDGET_TOTAL), fmt=NUM2_FMT, bold=True)
put(ws, tot_r, 17, (f"=IF(P{tot_r}>0,ROUND(D{tot_r}/P{tot_r},6),0)", CO["attain"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 18, (f"=SUM(R{data_first}:R{tot_r-1})", EXP_T["CUR"]), fmt=NUM2_FMT, bold=True)
put(ws, tot_r, 19, (f"=IF(D{tot_r}>0,ROUND(R{tot_r}/D{tot_r},6),0)", EXP_RATIO_T["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 20, (f"=ROUND(J{tot_r}-R{tot_r},2)", NET_T["CUR"]), fmt=NUM2_FMT, bold=True)
put(ws, tot_r, 21, (f"=IF(D{tot_r}>0,ROUND(T{tot_r}/D{tot_r},6),0)", NP_MARGIN_T["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, tot_r, 22, "公司合计", bold=True)
autowidth(ws, [10, 16, 10, 16, 16, 16, 16, 16, 16, 15, 11, 11, 11, 11, 11, 16, 11, 14, 11, 15, 11, 11])
wrap_all(ws)
CH_TOT = data_first + N_CH   # 渠道合计行 = 9
CH_DATA0 = data_first        # 渠道数据首行 = 4
print("sheet", S_CH, "done, total row", CH_TOT)

# ---------- Sheet: 品类经营分析 ----------
ws = new_sheet(S_CAT)
put(ws, 1, 1, f"{ENTITY} · 品类经营分析（2026-10，SKU加总口径）", bold=True)
ws.merge_cells("A1:P1")
CAT_HDR = ["品类编码", "品类名称", "本月营业收入元", "上月营业收入元", "基期营业收入元",
           "本月商品成本元", "本月毛利额元", "本月毛利率", "环比收入", "同比收入",
           "本月预算收入元", "预算达成率", "期末库存金额元", "平均库存金额元", "库存周转天数", "判定"]
_, CAT_D0, _ = write_table(ws, 3, CAT_HDR, [])
SKU_G = f"'{S_SKU}'!$G$4:$G$27"
SKU_F = f"'{S_SKU}'!$F$4:$F$27"
SKU_E = f"'{S_SKU}'!$E$4:$E$27"
SKU_J = f"'{S_SKU}'!$J$4:$J$27"
SKU_R = f"'{S_SKU}'!$R$4:$R$27"
SKU_S = f"'{S_SKU}'!$S$4:$S$27"
SKU_C = f"'{S_SKU}'!$C$4:$C$27"
for i, cat in enumerate(CAT_CODES):
    r = CAT_D0 + i
    m = CAT_MET[cat]
    put(ws, r, 1, cat)
    put(ws, r, 2, CAT_BY_CODE[cat][1])
    put(ws, r, 3, (f"=SUMIFS({SKU_G},{SKU_C},$A{r})", m["CUR"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 4, (f"=SUMIFS({SKU_F},{SKU_C},$A{r})", m["MOM"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=SUMIFS({SKU_E},{SKU_C},$A{r})", m["PY"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=SUMIFS({SKU_J},{SKU_C},$A{r})", m["CUR"]["cost"]), fmt=NUM2_FMT)
    put(ws, r, 7, (f"=ROUND(C{r}-F{r},2)", m["CUR"]["gp"]), fmt=NUM2_FMT)
    put(ws, r, 8, (f"=IF(C{r}>0,ROUND(G{r}/C{r},6),0)", m["CUR"]["gm"]), fmt=PCT6_FMT)
    put(ws, r, 9, (f"=ROUND((C{r}-D{r})/D{r},6)", m["mom_rev"]), fmt=PCT6_FMT)
    put(ws, r, 10, (f"=ROUND((C{r}-E{r})/E{r},6)", m["yoy_rev"]), fmt=PCT6_FMT)
    put(ws, r, 11, m["budget"], fmt=NUM2_FMT)
    put(ws, r, 12, (f"=IF(K{r}>0,ROUND(C{r}/K{r},6),0)", m["attain"]), fmt=PCT6_FMT)
    put(ws, r, 13, (f"=SUMIFS({SKU_R},{SKU_C},$A{r})", m["inv_close"]), fmt=NUM2_FMT)
    put(ws, r, 14, (f"=SUMIFS({SKU_S},{SKU_C},$A{r})", m["inv_avg"]), fmt=NUM2_FMT)
    put(ws, r, 15, (f"=IF(F{r}>0,ROUND(N{r}*30/F{r},1),0)", float(m["turn_days"])), fmt=NUM1_FMT)
    put(ws, r, 16, (f'=IF(I{r}<=-0.10,"收缩品类",IF(O{r}>60,"库存风险品类",'
                    f'IF(L{r}<0.95,"预算未达标品类",IF(J{r}>=0.30,"高增长品类","平稳品类"))))',
         m["verdict"]))
CAT_TOT = CAT_D0 + N_CAT   # =10
put(ws, CAT_TOT, 1, "合计", bold=True)
put(ws, CAT_TOT, 2, "—")
cat_tot_vals = {
    3: T_CUR, 4: T_MOM, 5: T_PY, 6: COST_T["CUR"],
    11: BUDGET_TOTAL, 13: INV_CLOSE_T,
}
for c in (3, 4, 5, 6, 11, 13):
    col = get_column_letter(c)
    put(ws, CAT_TOT, c, (f"=SUM({col}{CAT_D0}:{col}{CAT_TOT-1})", cat_tot_vals[c]),
        fmt=NUM2_FMT, bold=True)
put(ws, CAT_TOT, 7, (f"=ROUND(C{CAT_TOT}-F{CAT_TOT},2)", GP_T["CUR"]), fmt=NUM2_FMT, bold=True)
put(ws, CAT_TOT, 8, (f"=IF(C{CAT_TOT}>0,ROUND(G{CAT_TOT}/C{CAT_TOT},6),0)", GM_T["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, CAT_TOT, 9, (f"=ROUND((C{CAT_TOT}-D{CAT_TOT})/D{CAT_TOT},6)", CO["mom_rev"]["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, CAT_TOT, 10, (f"=ROUND((C{CAT_TOT}-E{CAT_TOT})/E{CAT_TOT},6)", CO["yoy_rev"]),
    fmt=PCT6_FMT, bold=True)
put(ws, CAT_TOT, 12, (f"=IF(K{CAT_TOT}>0,ROUND(C{CAT_TOT}/K{CAT_TOT},6),0)", CO["attain"]),
    fmt=PCT6_FMT, bold=True)
put(ws, CAT_TOT, 14, (f"=SUM(N{CAT_D0}:N{CAT_TOT-1})", INV_AVG_T), fmt=NUM2_FMT, bold=True)
_co_days = float(q1(INV_AVG_T * 30 / COST_T["CUR"]))
put(ws, CAT_TOT, 15, (f"=IF(F{CAT_TOT}>0,ROUND(N{CAT_TOT}*30/F{CAT_TOT},1),0)", _co_days),
    fmt=NUM1_FMT, bold=True)
put(ws, CAT_TOT, 16, "公司合计", bold=True)
autowidth(ws, [10, 12, 15, 15, 15, 15, 14, 10, 10, 10, 15, 10, 15, 15, 12, 14])
wrap_all(ws)
print("sheet", S_CAT, "done, total row", CAT_TOT)

# ---------- Sheet: SKU经营明细 ----------
ws = new_sheet(S_SKU)
put(ws, 1, 1, f"{ENTITY} · SKU经营明细（2026-10，{N_SKU}个SKU）", bold=True)
ws.merge_cells("A1:AA1")
SKU_HDR = ["SKU编码", "SKU名称", "品类编码", "品类名称", "基期营业收入元", "上月营业收入元",
           "本月营业收入元", "基期商品成本元", "上月商品成本元", "本月商品成本元",
           "本月毛利额元", "本月毛利率", "环比收入", "同比收入", "本月预算收入元", "预算达成率",
           "期初库存元", "期末库存元", "平均库存元", "库存周转率", "库存周转天数",
           "预算预警", "环比预警", "毛利预警", "周转预警", "同比预警", "预警结论"]
_, SKU_D0, _ = write_table(ws, 3, SKU_HDR, [])
for i, s in enumerate(SKUS):
    code = s[0]
    r = SKU_D0 + i
    m = SKU_MET[code]
    inv = SKU_INV[code]
    put(ws, r, 1, code)
    put(ws, r, 2, s[1])
    put(ws, r, 3, s[2])
    put(ws, r, 4, CAT_BY_CODE[s[2]][1])
    put(ws, r, 5, m["rev"]["PY"], fmt=NUM2_FMT)
    put(ws, r, 6, m["rev"]["MOM"], fmt=NUM2_FMT)
    put(ws, r, 7, m["rev"]["CUR"], fmt=NUM2_FMT)
    put(ws, r, 8, m["cost"]["PY"], fmt=NUM2_FMT)
    put(ws, r, 9, m["cost"]["MOM"], fmt=NUM2_FMT)
    put(ws, r, 10, m["cost"]["CUR"], fmt=NUM2_FMT)
    put(ws, r, 11, (f"=ROUND(G{r}-J{r},2)", m["gp"]), fmt=NUM2_FMT)
    put(ws, r, 12, (f"=IF(G{r}>0,ROUND(K{r}/G{r},6),0)", m["gm"]), fmt=PCT6_FMT)
    put(ws, r, 13, (f"=ROUND((G{r}-F{r})/F{r},6)", m["mom_rev"]), fmt=PCT6_FMT)
    put(ws, r, 14, (f"=ROUND((G{r}-E{r})/E{r},6)", m["yoy_rev"]), fmt=PCT6_FMT)
    put(ws, r, 15, m["budget"], fmt=NUM2_FMT)
    put(ws, r, 16, (f"=IF(O{r}>0,ROUND(G{r}/O{r},6),0)", m["attain"]), fmt=PCT6_FMT)
    put(ws, r, 17, inv["open"], fmt=NUM2_FMT)
    put(ws, r, 18, inv["close"], fmt=NUM2_FMT)
    put(ws, r, 19, (f"=ROUND((Q{r}+R{r})/2,2)", inv["avg"]), fmt=NUM2_FMT)
    put(ws, r, 20, (f"=IF(S{r}>0,ROUND(J{r}/S{r},6),0)", m["turn_rate"]), fmt=RATIO6_FMT)
    put(ws, r, 21, (f"=IF(J{r}>0,ROUND(S{r}*30/J{r},1),0)", float(m["turn_days"])), fmt=NUM1_FMT)
    fl = m["flags"]
    put(ws, r, 22, (f'=IF(P{r}<0.90,"预警","—")', "预警" if fl["budget"] else "—"))
    put(ws, r, 23, (f'=IF(M{r}<=-0.15,"预警","—")', "预警" if fl["mom"] else "—"))
    put(ws, r, 24, (f'=IF(L{r}<0.30,"预警","—")', "预警" if fl["gm"] else "—"))
    put(ws, r, 25, (f'=IF(U{r}>60,"预警","—")', "预警" if fl["turn"] else "—"))
    put(ws, r, 26, (f'=IF(N{r}<0.08,"预警","—")', "预警" if fl["yoy"] else "—"))
    put(ws, r, 27, (f'=IF(COUNTIF(V{r}:Z{r},"预警")>0,"预警","正常")',
         "预警" if m["warn"] else "正常"))
SKU_TOT = SKU_D0 + N_SKU   # =28
put(ws, SKU_TOT, 1, "合计", bold=True)
put(ws, SKU_TOT, 2, f"{N_SKU}个SKU")
put(ws, SKU_TOT, 3, "—")
put(ws, SKU_TOT, 4, "—")
_sku_tot = {
    5: T_PY, 6: T_MOM, 7: T_CUR, 8: COST_T["PY"], 9: COST_T["MOM"], 10: COST_T["CUR"],
    15: BUDGET_TOTAL, 17: INV_OPEN_T, 18: INV_CLOSE_T, 19: INV_AVG_T,
}
for c in (5, 6, 7, 8, 9, 10, 15, 17, 18, 19):
    col = get_column_letter(c)
    put(ws, SKU_TOT, c, (f"=SUM({col}{SKU_D0}:{col}{SKU_TOT-1})", _sku_tot[c]),
        fmt=NUM2_FMT, bold=True)
put(ws, SKU_TOT, 11, (f"=ROUND(G{SKU_TOT}-J{SKU_TOT},2)", GP_T["CUR"]), fmt=NUM2_FMT, bold=True)
put(ws, SKU_TOT, 12, (f"=IF(G{SKU_TOT}>0,ROUND(K{SKU_TOT}/G{SKU_TOT},6),0)", GM_T["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, SKU_TOT, 13, (f"=ROUND((G{SKU_TOT}-F{SKU_TOT})/F{SKU_TOT},6)", CO["mom_rev"]["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, SKU_TOT, 14, (f"=ROUND((G{SKU_TOT}-E{SKU_TOT})/E{SKU_TOT},6)", CO["yoy_rev"]),
    fmt=PCT6_FMT, bold=True)
put(ws, SKU_TOT, 16, (f"=IF(O{SKU_TOT}>0,ROUND(G{SKU_TOT}/O{SKU_TOT},6),0)", CO["attain"]),
    fmt=PCT6_FMT, bold=True)
_t28 = pct6_ratio(COST_T["CUR"], INV_AVG_T)
_d28 = float(q1(INV_AVG_T * 30 / COST_T["CUR"]))
put(ws, SKU_TOT, 20, (f"=IF(S{SKU_TOT}>0,ROUND(J{SKU_TOT}/S{SKU_TOT},6),0)", _t28),
    fmt=RATIO6_FMT, bold=True)
put(ws, SKU_TOT, 21, (f"=IF(J{SKU_TOT}>0,ROUND(S{SKU_TOT}*30/J{SKU_TOT},1),0)", _d28),
    fmt=NUM1_FMT, bold=True)
for c in range(22, 28):
    put(ws, SKU_TOT, c, "—", bold=True)
autowidth(ws, [9, 38, 9, 11, 14, 14, 14, 14, 14, 14, 14, 10, 10, 10, 14, 10,
               14, 14, 14, 11, 11, 9, 9, 9, 9, 9, 9])
wrap_all(ws)
SKU_DATA0 = SKU_D0
print("sheet", S_SKU, "done, total row", SKU_TOT)

# ---------- Sheet: 毛利桥接 ----------
ws = new_sheet(S_BRIDGE)
put(ws, 1, 1, f"{ENTITY} · 毛利桥接分析（2026-10）", bold=True)
ws.merge_cells("A1:I1")
BR_HDR3 = ["项目", "金额（元）", "口径说明"]
BR_HDR9 = ["渠道编码", "渠道名称", "上期毛利额元", "本月毛利额元", "毛利额变动元",
           "占毛利变动比", "本月毛利率", "上期毛利率", "毛利率变动"]
BR_COL = {"MOM": ("E", "H", "L"), "YOY": ("F", "I", "M")}   # (基期收入列, 基期成本列, 基期毛利率列)


def bridge_section(start_row, title, base_p, base_label):
    """写一段毛利桥接：公司级两因素分解 + 渠道级毛利额变动分解。
    返回 (下一段起始行, 本段毛利额变动单元格地址)。"""
    rev_b_col, cost_b_col, _ = BR_COL[base_p]
    b = BRIDGE[base_p]
    ch = f"'{S_CH}'"
    # ---- 公司级 ----
    put(ws, start_row, 1, title, bold=True)
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=9)
    t = start_row + 2
    for c, h in enumerate(BR_HDR3, 1):
        put(ws, t, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[t].height = 24
    d = t + 1                       # 数据首行：上期毛利
    r_gp_b, r_gp_c = d, d + 1       # 上期毛利行 / 本月毛利行
    r_dgp, r_qty, r_rate, r_diff = d + 2, d + 3, d + 4, d + 5
    r_gmb, r_gmc, r_gmd, r_qtysh = d + 6, d + 7, d + 8, d + 9
    put(ws, r_gp_b, 1, f"上期毛利额（{base_label}）")
    put(ws, r_gp_b, 2, (f"={ch}!{rev_b_col}{CH_TOT}-{ch}!{cost_b_col}{CH_TOT}", b["gp_base"]),
        fmt=NUM2_FMT)
    put(ws, r_gp_b, 3, "=上期收入-上期成本")
    put(ws, r_gp_c, 1, "本月毛利额（2026-10）")
    put(ws, r_gp_c, 2, (f"={ch}!D{CH_TOT}-{ch}!G{CH_TOT}", b["gp_cur"]), fmt=NUM2_FMT)
    put(ws, r_gp_c, 3, "=本月收入-本月成本")
    put(ws, r_dgp, 1, "毛利额变动")
    put(ws, r_dgp, 2, (f"=B{r_gp_c}-B{r_gp_b}", b["dgp"]), fmt=NUM2_FMT)
    put(ws, r_dgp, 3, "=本月毛利-上期毛利")
    put(ws, r_qty, 1, "量效应")
    put(ws, r_qty, 2, (f"=ROUND(({ch}!D{CH_TOT}-{ch}!{rev_b_col}{CH_TOT})"
                       f"*B{r_gp_b}/{ch}!{rev_b_col}{CH_TOT},2)", b["qty_eff"]),
        fmt=NUM2_FMT)
    put(ws, r_qty, 3, "=(本月收入-上期收入)×上期毛利率（比率不预舍入）")
    put(ws, r_rate, 1, "率效应（残差）")
    put(ws, r_rate, 2, (f"=ROUND(B{r_dgp}-B{r_qty},2)", b["rate_eff"]), fmt=NUM2_FMT)
    put(ws, r_rate, 3, "=毛利额变动-量效应（含价格/结构等全部非量因素）")
    put(ws, r_diff, 1, "勾稽差")
    put(ws, r_diff, 2, (f"=ROUND(B{r_dgp}-B{r_qty}-B{r_rate},2)", Decimal("0.00")),
        fmt=NUM2_FMT)
    put(ws, r_diff, 3, "量效应+率效应-毛利额变动，必须=0")
    put(ws, r_gmb, 1, "上期毛利率")
    put(ws, r_gmb, 2, (f"=ROUND(B{r_gp_b}/{ch}!{rev_b_col}{CH_TOT},6)", b["gm_base"]),
        fmt=PCT6_FMT)
    put(ws, r_gmc, 1, "本月毛利率")
    put(ws, r_gmc, 2, (f"=ROUND(B{r_gp_c}/{ch}!D{CH_TOT},6)", b["gm_cur"]), fmt=PCT6_FMT)
    put(ws, r_gmd, 1, "毛利率变动（百分点）")
    put(ws, r_gmd, 2, (f"=ROUND((B{r_gmc}-B{r_gmb})*100,2)",
                       q2((D(b["gm_cur"]) - D(b["gm_base"])) * 100)), fmt=NUM2_FMT)
    put(ws, r_qtysh, 1, "量效应占毛利变动比")
    put(ws, r_qtysh, 2, (f"=IF(B{r_dgp}<>0,ROUND(B{r_qty}/B{r_dgp},6),0)",
                         pct6_ratio(b["qty_eff"], b["dgp"]) if b["dgp"] else 0.0),
        fmt=PCT6_FMT)
    dgp_addr = f"B{r_dgp}"
    # ---- 渠道级 ----
    t2 = r_qtysh + 2
    put(ws, t2, 1, f"渠道毛利额变动分解——{base_label}", bold=True)
    ws.merge_cells(start_row=t2, start_column=1, end_row=t2, end_column=9)
    t2h = t2 + 1
    for c, h in enumerate(BR_HDR9, 1):
        put(ws, t2h, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[t2h].height = 30
    d2 = t2h + 1
    gm_b_col = "L" if base_p == "MOM" else "M"
    for i, ch in enumerate(CH_CODES):
        r = d2 + i
        cs = CH_DATA0 + i
        row = b["rows"][i]
        put(ws, r, 1, ch)
        put(ws, r, 2, CH_BY_CODE[ch][1])
        put(ws, r, 3, (f"={S_CH}!{rev_b_col}{cs}-{S_CH}!{cost_b_col}{cs}", row["gp_b"]),
            fmt=NUM2_FMT)
        put(ws, r, 4, (f"={S_CH}!D{cs}-{S_CH}!G{cs}", row["gp_c"]), fmt=NUM2_FMT)
        put(ws, r, 5, (f"=ROUND(D{r}-C{r},2)", row["dgp"]), fmt=NUM2_FMT)
        put(ws, r, 6, (f"=IF($B${r_dgp}<>0,ROUND(E{r}/$B${r_dgp},6),0)",
                       pct6_ratio(row["dgp"], b["dgp"]) if b["dgp"] else 0.0), fmt=PCT6_FMT)
        put(ws, r, 7, (f"={S_CH}!K{cs}", row["gm_c"]), fmt=PCT6_FMT)
        put(ws, r, 8, (f"={S_CH}!{gm_b_col}{cs}", row["gm_b"]), fmt=PCT6_FMT)
        put(ws, r, 9, (f"=ROUND(G{r}-H{r},6)", float(row["dgm"])), fmt=PCT6_FMT)
    tr = d2 + N_CH
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, "—")
    put(ws, tr, 3, (f"=SUM(C{d2}:C{tr-1})", b["gp_base"]), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 4, (f"=SUM(D{d2}:D{tr-1})", b["gp_cur"]), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 5, (f"=SUM(E{d2}:E{tr-1})", b["dgp"]), fmt=NUM2_FMT, bold=True)
    _fsum = (float(q6(sum(D(pct6_ratio(row["dgp"], b["dgp"])) for row in b["rows"])))
             if b["dgp"] else 0.0)
    put(ws, tr, 6, (f"=ROUND(SUM(F{d2}:F{tr-1}),6)", _fsum), fmt=PCT6_FMT, bold=True)
    put(ws, tr, 7, (f"={S_CH}!K{CH_TOT}", b["gm_cur"]), fmt=PCT6_FMT, bold=True)
    put(ws, tr, 8, (f"={S_CH}!{gm_b_col}{CH_TOT}", b["gm_base"]), fmt=PCT6_FMT, bold=True)
    put(ws, tr, 9, (f"=ROUND(G{tr}-H{tr},6)",
                    float(q6(D(b["gm_cur"]) - D(b["gm_base"])))), fmt=PCT6_FMT, bold=True)
    return tr + 2, f"B{r_dgp}"   # 下一段起始行, 本段毛利额变动单元格


_next, BR_MOM_DGP = bridge_section(3, "一、毛利桥接——环比（2026-09 → 2026-10）", "MOM", "2026-09")
_end, BR_YOY_DGP = bridge_section(_next, "二、毛利桥接——同比（2025-10 → 2026-10）", "YOY", "2025-10")
BR_MOM_DGP_CELL, BR_YOY_DGP_CELL = BR_MOM_DGP, BR_YOY_DGP
print("bridge sheet done; mom dgp cell", BR_MOM_DGP, "yoy dgp cell", BR_YOY_DGP, "end row", _end)

# ---------- Sheet: 费用率拆解 ----------
ws = new_sheet(S_EXP)
put(ws, 1, 1, f"{ENTITY} · 费用率拆解（渠道×科目×3期）", bold=True)
ws.merge_cells("A1:N1")
# S1 费用明细（35行事实数据）
EXP1_HDR = ["渠道编码", "渠道名称", "费用科目编码", "费用科目",
            "基期金额元", "上月金额元", "本月金额元"]
exp1_rows = []
for ch in CH_CODES:
    for e in EXP_CODES:
        exp1_rows.append([ch, CH_BY_CODE[ch][1], e, EXP_ITEM_BY_CODE[e][1],
                          CH_MET[ch]["exp"]["PY"]["items"][e],
                          CH_MET[ch]["exp"]["MOM"]["items"][e],
                          CH_MET[ch]["exp"]["CUR"]["items"][e]])
_, EXP1_D0, EXP1_D1 = write_table(
    ws, 3, EXP1_HDR, exp1_rows,
    fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT},
    widths=[10, 15, 12, 22, 14, 14, 14],
    notes=["口径：费用为期间费用（不含商品成本）；本表为事实数据，费用率等指标由分析方计算。"])
# write_table(start_row=3) → 表头@3、数据@4..38
EXP1_LAST = EXP1_D1
# S2 渠道费用率对比（手工逐行写，公式含跨表引用）
EXP2_HDR = ["渠道编码", "渠道名称", "本月费用合计元", "本月收入元", "本月费用率",
            "上月费用率", "基期费用率", "环比费用率变动", "同比费用率变动", "判定",
            "上月费用合计元", "基期费用合计元", "上月收入元", "基期收入元"]
s2_start = EXP1_LAST + 4
put(ws, s2_start, 1, "二、渠道费用率对比（费用率=费用÷营业收入）", bold=True)
ws.merge_cells(start_row=s2_start, start_column=1, end_row=s2_start, end_column=14)
s2_hdr = s2_start + 2
for c, h in enumerate(EXP2_HDR, 1):
    put(ws, s2_hdr, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[s2_hdr].height = 30
s2_d0 = s2_hdr + 1
EXP2_TOT = s2_d0 + N_CH
EXP2_ROW = {}
for i, ch in enumerate(CH_CODES):
    r = s2_d0 + i
    EXP2_ROW[ch] = r
    m = CH_MET[ch]
    put(ws, r, 1, ch)
    put(ws, r, 2, CH_BY_CODE[ch][1])
    put(ws, r, 3, (f"=SUMIFS($G${EXP1_D0}:$G${EXP1_D1},$A${EXP1_D0}:$A${EXP1_D1},$A{r})", m["exp_cur"]), fmt=NUM2_FMT)
    put(ws, r, 4, (f"=INDEX('{S_CH}'!$D$4:$D$8,MATCH($A{r},'{S_CH}'!$A$4:$A$8,0))", m["CUR"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=IF(D{r}>0,ROUND(C{r}/D{r},6),0)", m["exp_ratio"]), fmt=PCT6_FMT)
    put(ws, r, 11, (f"=SUMIFS($F${EXP1_D0}:$F${EXP1_D1},$A${EXP1_D0}:$A${EXP1_D1},$A{r})", m["exp_mom"]), fmt=NUM2_FMT)
    put(ws, r, 12, (f"=SUMIFS($E${EXP1_D0}:$E${EXP1_D1},$A${EXP1_D0}:$A${EXP1_D1},$A{r})", m["exp_py"]), fmt=NUM2_FMT)
    put(ws, r, 13, (f"=INDEX('{S_CH}'!$E$4:$E$8,MATCH($A{r},'{S_CH}'!$A$4:$A$8,0))", m["MOM"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 14, (f"=INDEX('{S_CH}'!$F$4:$F$8,MATCH($A{r},'{S_CH}'!$A$4:$A$8,0))", m["PY"]["rev"]), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=IF(M{r}>0,ROUND(K{r}/M{r},6),0)", m["exp_ratio_mom"]), fmt=PCT6_FMT)
    put(ws, r, 7, (f"=IF(N{r}>0,ROUND(L{r}/N{r},6),0)", m["exp_ratio_py"]), fmt=PCT6_FMT)
    put(ws, r, 8, (f"=ROUND(E{r}-F{r},6)", q6(D(m["exp_ratio"]) - D(m["exp_ratio_mom"]))), fmt=PCT6_FMT)
    put(ws, r, 9, (f"=ROUND(E{r}-G{r},6)", q6(D(m["exp_ratio"]) - D(m["exp_ratio_py"]))), fmt=PCT6_FMT)
    put(ws, r, 10, CH_EXP_VERDICT[ch])
# S2 合计行
put(ws, EXP2_TOT, 1, "合计", bold=True)
put(ws, EXP2_TOT, 2, "—")
for c, colL, val in ((3, "C", EXP_T["CUR"]), (4, "D", T_CUR), (11, "K", EXP_T["MOM"]),
                     (12, "L", EXP_T["PY"]), (13, "M", T_MOM), (14, "N", T_PY)):
    put(ws, EXP2_TOT, c, (f"=SUM({colL}{s2_d0}:{colL}{EXP2_TOT-1})", val), fmt=NUM2_FMT, bold=True)
put(ws, EXP2_TOT, 5, (f"=IF(D{EXP2_TOT}>0,ROUND(C{EXP2_TOT}/D{EXP2_TOT},6),0)", EXP_RATIO_T["CUR"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP2_TOT, 6, (f"=IF(M{EXP2_TOT}>0,ROUND(K{EXP2_TOT}/M{EXP2_TOT},6),0)", EXP_RATIO_T["MOM"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP2_TOT, 7, (f"=IF(N{EXP2_TOT}>0,ROUND(L{EXP2_TOT}/N{EXP2_TOT},6),0)", EXP_RATIO_T["PY"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP2_TOT, 8, (f"=ROUND(E{EXP2_TOT}-F{EXP2_TOT},6)", CO["exp_ratio_chg_mom"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP2_TOT, 9, (f"=ROUND(E{EXP2_TOT}-G{EXP2_TOT},6)", CO["exp_ratio_chg_yoy"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP2_TOT, 10, "公司合计", bold=True)
# S3 费用科目结构（公司级费用率拆解）
s3_start = EXP2_TOT + 4
put(ws, s3_start, 1, "三、费用科目费用率拆解（公司级，费用率=科目费用÷公司营业收入）", bold=True)
ws.merge_cells(start_row=s3_start, start_column=1, end_row=s3_start, end_column=11)
EXP3_HDR = ["费用科目编码", "费用科目", "本月费用合计元", "本月费用率",
            "上月费用合计元", "上月费用率", "基期费用合计元", "基期费用率",
            "环比费用率变动", "同比费用率变动", "判定"]
s3_hdr = s3_start + 2
for c, h in enumerate(EXP3_HDR, 1):
    put(ws, s3_hdr, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[s3_hdr].height = 30
s3_d0 = s3_hdr + 1
EXP3_TOT = s3_d0 + len(EXP_CODES)
EXP3_ROW = {}
for i, e in enumerate(EXP_CODES):
    r = s3_d0 + i
    EXP3_ROW[e] = r
    m = EXP_ITEM_MET[e]
    put(ws, r, 1, e)
    put(ws, r, 2, EXP_ITEM_BY_CODE[e][1])
    put(ws, r, 3, (f"=SUMIFS($G${EXP1_D0}:$G${EXP1_D1},$C${EXP1_D0}:$C${EXP1_D1},$A{r})",
                   m["cur"]), fmt=NUM2_FMT)
    put(ws, r, 4, (f"=IF('{S_CH}'!$D${CH_TOT}>0,ROUND(C{r}/'{S_CH}'!$D${CH_TOT},6),0)",
                   m["rate_cur"]), fmt=PCT6_FMT)
    put(ws, r, 5, (f"=SUMIFS($F${EXP1_D0}:$F${EXP1_D1},$C${EXP1_D0}:$C${EXP1_D1},$A{r})",
                   m["mom"]), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=IF('{S_CH}'!$E${CH_TOT}>0,ROUND(E{r}/'{S_CH}'!$E${CH_TOT},6),0)",
                   m["rate_mom"]), fmt=PCT6_FMT)
    put(ws, r, 7, (f"=SUMIFS($E${EXP1_D0}:$E${EXP1_D1},$C${EXP1_D0}:$C${EXP1_D1},$A{r})",
                   m["py"]), fmt=NUM2_FMT)
    put(ws, r, 8, (f"=IF('{S_CH}'!$F${CH_TOT}>0,ROUND(G{r}/'{S_CH}'!$F${CH_TOT},6),0)",
                   m["rate_py"]), fmt=PCT6_FMT)
    put(ws, r, 9, (f"=ROUND(D{r}-F{r},6)", float(m["chg_mom"])), fmt=PCT6_FMT)
    put(ws, r, 10, (f"=ROUND(D{r}-H{r},6)", float(m["chg_yoy"])), fmt=PCT6_FMT)
    put(ws, r, 11, m["verdict"])
put(ws, EXP3_TOT, 1, "合计", bold=True)
put(ws, EXP3_TOT, 2, "—")
for c, colL, val in ((3, "C", EXP_T["CUR"]), (5, "E", EXP_T["MOM"]), (7, "G", EXP_T["PY"])):
    put(ws, EXP3_TOT, c, (f"=SUM({colL}{s3_d0}:{colL}{EXP3_TOT-1})", val), fmt=NUM2_FMT, bold=True)
put(ws, EXP3_TOT, 4, (f"=IF('{S_CH}'!$D${CH_TOT}>0,ROUND(C{EXP3_TOT}/'{S_CH}'!$D${CH_TOT},6),0)",
                      EXP_RATIO_T["CUR"]), fmt=PCT6_FMT, bold=True)
put(ws, EXP3_TOT, 6, (f"=IF('{S_CH}'!$E${CH_TOT}>0,ROUND(E{EXP3_TOT}/'{S_CH}'!$E${CH_TOT},6),0)",
                      EXP_RATIO_T["MOM"]), fmt=PCT6_FMT, bold=True)
put(ws, EXP3_TOT, 8, (f"=IF('{S_CH}'!$F${CH_TOT}>0,ROUND(G{EXP3_TOT}/'{S_CH}'!$F${CH_TOT},6),0)",
                      EXP_RATIO_T["PY"]), fmt=PCT6_FMT, bold=True)
put(ws, EXP3_TOT, 9, (f"=ROUND(D{EXP3_TOT}-F{EXP3_TOT},6)", CO["exp_ratio_chg_mom"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP3_TOT, 10, (f"=ROUND(D{EXP3_TOT}-H{EXP3_TOT},6)", CO["exp_ratio_chg_yoy"]),
    fmt=PCT6_FMT, bold=True)
put(ws, EXP3_TOT, 11, "公司费用率", bold=True)
autowidth(ws, [10, 22, 15, 11, 15, 11, 15, 11, 13, 13, 14,
               15, 11, 11])
wrap_all(ws)
EXP_S2_TOT = EXP2_TOT
EXP_S3_TOT = EXP3_TOT
print("sheet", S_EXP, "done; S1", EXP1_D0, EXP1_D1, "S2tot", EXP2_TOT, "S3tot", EXP3_TOT)

# ---------- Sheet: 库存与现金流 ----------
ws = new_sheet(S_INV)
put(ws, 1, 1, f"{ENTITY} · 库存周转与现金流分析（2026-10）", bold=True)
ws.merge_cells("A1:I1")
# S1 公司库存月度
put(ws, 3, 1, "一、公司库存月度（成本口径）", bold=True)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=8)
INV1_HDR = ["月份", "期末库存金额元", "本月销售成本元", "上月末库存元", "平均库存元",
            "库存周转率", "库存周转天数", "期末库存环比"]
for c, h in enumerate(INV1_HDR, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[4].height = 30
INV1_D0 = 5
for i, (mo, end, cost) in enumerate(INV_MONTHS):
    r = INV1_D0 + i
    calc = INV_CALC[i]
    put(ws, r, 1, mo)
    put(ws, r, 2, end, fmt=NUM2_FMT)
    if cost is None:
        for c in range(3, 9):
            put(ws, r, c, "—")
        continue
    put(ws, r, 3, cost, fmt=NUM2_FMT)
    put(ws, r, 4, (f"=B{r-1}", D(INV_MONTHS[i-1][1])), fmt=NUM2_FMT)
    put(ws, r, 5, (f"=ROUND((D{r}+B{r})/2,2)", calc["avg"]), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=IF(C{r}>0,ROUND(C{r}/E{r},6),0)", calc["rate"]), fmt=RATIO6_FMT)
    put(ws, r, 7, (f"=IF(C{r}>0,ROUND(E{r}*30/C{r},1),0)", float(calc["days"])), fmt=NUM1_FMT)
    put(ws, r, 8, (f"=ROUND((B{r}-B{r-1})/B{r-1},6)", calc["chg"]), fmt=PCT6_FMT)
INV1_OCT = INV1_D0 + len(INV_MONTHS) - 1   # 2026-10 行 = 12
# S2 慢动销SKU关注
put(ws, INV1_OCT + 3, 1, "二、慢动销SKU关注（按库存周转天数降序TOP5）", bold=True)
ws.merge_cells(start_row=INV1_OCT + 3, start_column=1, end_row=INV1_OCT + 3, end_column=7)
SLOW_HDR = ["SKU编码", "SKU名称", "品类", "库存周转天数", "库存周转率", "本月销售成本元", "处置建议"]
s2t = INV1_OCT + 5
for c, h in enumerate(SLOW_HDR, 1):
    put(ws, s2t, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[s2t].height = 24
SLOW_ROWS = sorted(SKU_CODES, key=lambda c: SKU_MET[c]["turn_days"], reverse=True)[:5]
SLOW_D0 = s2t + 1
SLOW_ADVICE = {
    "BB-S02": "周转79天+预算达成88.3%，暂停常规补货，启动降价清仓或并入主推款",
    "BB-E03": "周转67天+环比-16.6%，核查价格竞争力，评估淘汰低效SKU",
    "BB-D04": "周转64天+毛利率28%，复核规格结构与成本，考虑并入XL主推款",
    "BB-C04": "周转62天+环比-18.7%，防晒季末尾货加速去化，控制二次补货",
    "BB-E04": "周转58天接近阈值，便携温奶器关注动销恢复，暂缓扩量",
}
for i, code in enumerate(SLOW_ROWS):
    r = SLOW_D0 + i
    s = SKU_BY_CODE[code]
    sr = SKU_DATA0 + SKU_CODES.index(code)
    m = SKU_MET[code]
    put(ws, r, 1, code)
    put(ws, r, 2, s[1])
    put(ws, r, 3, CAT_BY_CODE[s[2]][1])
    put(ws, r, 4, (f"='{S_SKU}'!U{sr}", float(m["turn_days"])), fmt=NUM1_FMT)
    put(ws, r, 5, (f"='{S_SKU}'!T{sr}", m["turn_rate"]), fmt=RATIO6_FMT)
    put(ws, r, 6, (f"='{S_SKU}'!J{sr}", m["cost"]["CUR"]), fmt=NUM2_FMT)
    put(ws, r, 7, SLOW_ADVICE.get(code, "关注动销与库存节奏"))
SLOW_TOT = SLOW_D0 + len(SLOW_ROWS) - 1
# S3 现金流量月度
put(ws, SLOW_TOT + 3, 1, "三、经营活动现金流量月度", bold=True)
ws.merge_cells(start_row=SLOW_TOT + 3, start_column=1, end_row=SLOW_TOT + 3, end_column=9)
CF1_HDR = ["月份", "销售收现元", "采购付现元", "费用付现元", "其他收支净额元",
           "经营净额元", "期末余额元", "净额环比", "余额校验"]
cf_t = SLOW_TOT + 5
for c, h in enumerate(CF1_HDR, 1):
    put(ws, cf_t, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[cf_t].height = 30
CF_D0 = cf_t + 1
# 期初行（2026-04末余额）
put(ws, CF_D0, 1, "期初余额（2026-04末）")
for c in range(2, 7):
    put(ws, CF_D0, c, "—")
put(ws, CF_D0, 7, CF_ROWS[0]["bal"], fmt=NUM2_FMT)
put(ws, CF_D0, 8, "—")
put(ws, CF_D0, 9, "—")
CF_OPEN = CF_D0
for i, r in enumerate(CF_ROWS[1:], start=1):
    rr = CF_D0 + i
    calc = CF_CALC[i]
    put(ws, rr, 1, r["month"])
    put(ws, rr, 2, r["in"], fmt=NUM2_FMT)
    put(ws, rr, 3, r["pur"], fmt=NUM2_FMT)
    put(ws, rr, 4, r["exp"], fmt=NUM2_FMT)
    put(ws, rr, 5, r["oth"], fmt=NUM2_FMT)
    put(ws, rr, 6, (f"=ROUND(B{rr}-C{rr}-D{rr}+E{rr},2)", calc["net"]), fmt=NUM2_FMT)
    _prevG = f"$G${CF_OPEN}" if i == 1 else f"G{rr-1}"
    put(ws, rr, 7, (f"=ROUND({_prevG}+F{rr},2)", calc["bal"]), fmt=NUM2_FMT)
    _prevF = f"F{CF_OPEN}" if i == 1 else f"F{rr-1}"
    put(ws, rr, 8, (f'=IF(ISNUMBER({_prevF}),ROUND((F{rr}-{_prevF})/{_prevF},6),"—")',
                    calc["net_chg"] if calc["net_chg"] is not None else "—"), fmt=PCT6_FMT)
    put(ws, rr, 9, (f"=ROUND(G{rr}-F{rr}-{_prevG},2)", calc["chk"] if calc["chk"] is not None else Decimal("0")),
        fmt=NUM2_FMT)
CF_LAST = CF_D0 + len(CF_ROWS) - 1   # 2026-10 行
INV_OCT_END = INV1_OCT
INV_SEP_END = INV1_OCT - 1
CF_OCT_ROW = CF_LAST
CF_SEP_ROW = CF_LAST - 1
autowidth(ws, [12, 16, 16, 15, 15, 11, 12, 11, 11])
wrap_all(ws)
print("sheet", S_INV, "done; oct inv row", INV1_OCT, "cf oct row", CF_LAST)

# ---------- Sheet: SKU预警与行动建议 ----------
ws = new_sheet(S_WARN)
put(ws, 1, 1, f"{ENTITY} · SKU预警清单与行动建议（2026-10）", bold=True)
ws.merge_cells("A1:I1")
# S1 预警明细（逐条：8个SKU共15项标记）
put(ws, 3, 1, "一、SKU预警明细（逐条列示触发指标）", bold=True)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=9)
WARN_HDR = ["序号", "SKU编码", "SKU名称", "品类", "预警指标", "触发指标值",
            "判定依据", "建议动作", "SKU明细行"]
for c, h in enumerate(WARN_HDR, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[4].height = 30
WARN_D0 = 5
FLAG_CELL = {"budget": ("P", PCT6_FMT), "mom": ("M", PCT6_FMT), "gm": ("L", PCT6_FMT),
             "turn": ("U", NUM1_FMT), "yoy": ("N", PCT6_FMT)}
FLAG_CACHE = {"budget": "attain", "mom": "mom_rev", "gm": "gm",
              "turn": "turn_days", "yoy": "yoy_rev"}
FLAG_NAME = {"budget": "预算达成率", "mom": "环比收入", "gm": "毛利率",
             "turn": "库存周转天数", "yoy": "同比收入"}
FLAG_RULE = {"budget": "预算达成率<0.90", "mom": "环比收入≤-0.15", "gm": "毛利率<0.30",
             "turn": "库存周转天数>60", "yoy": "同比增速<0.08"}
FLAG_ACT = {
    "budget": "核查预算分解与渠道结构，必要时重订SKU预算或调整资源倾斜",
    "mom": "排查流量/价格/库存缺货原因，制定环比修复动作",
    "gm": "复核采购成本与促销折扣，评估提价或降本空间",
    "turn": "控制补货节奏，清理滞销库存，评估淘汰或组合销售",
    "yoy": "对比去年同期活动与渠道结构，制定同比追赶计划",
}
warn_rows = []
for code in WARN_SKUS:
    s = SKU_BY_CODE[code]
    sr = SKU_DATA0 + SKU_CODES.index(code)
    m = SKU_MET[code]
    for fk, flabel in FLAG_LABELS:
        if not m["flags"][fk]:
            continue
        colL, fmt = FLAG_CELL[fk]
        warn_rows.append({
            "code": code, "name": s[1], "cat": CAT_BY_CODE[s[2]][1],
            "metric": FLAG_NAME[fk], "rule": FLAG_RULE[fk], "act": FLAG_ACT[fk],
            "cell": f"{colL}{sr}", "fmt": fmt, "sr": sr,
            "cache": m[FLAG_CACHE[fk]],
        })
WARN_N = len(warn_rows)
for i, wr in enumerate(warn_rows):
    r = WARN_D0 + i
    put(ws, r, 1, i + 1)
    put(ws, r, 2, wr["code"])
    put(ws, r, 3, wr["name"])
    put(ws, r, 4, wr["cat"])
    put(ws, r, 5, wr["metric"])
    put(ws, r, 6, (f"='{S_SKU}'!{wr['cell']}", wr["cache"]), fmt=wr["fmt"])
    put(ws, r, 7, wr["rule"])
    put(ws, r, 8, wr["act"])
    put(ws, r, 9, wr["sr"])
# 统计块
st = WARN_D0 + WARN_N + 2
put(ws, st, 1, "预警SKU数（个）", bold=True)
put(ws, st, 2, (f"=COUNTIF('{S_SKU}'!$AA${SKU_DATA0}:$AA${SKU_TOT-1},\"预警\")",
                len(WARN_SKUS)), fmt=INT_FMT)
put(ws, st, 3, "占24个SKU比", bold=True)
put(ws, st, 4, (f"=ROUND(B{st}/COUNTA('{S_SKU}'!$A${SKU_DATA0}:$A${SKU_TOT-1}),6)",
                pct6_ratio(len(WARN_SKUS), N_SKU)), fmt=PCT6_FMT)
put(ws, st + 1, 1, "预警标记总数（项）", bold=True)
put(ws, st + 1, 2, (f"=COUNTIF('{S_SKU}'!$V${SKU_DATA0}:$Z${SKU_TOT-1},\"预警\")", WARN_N),
    fmt=INT_FMT)
put(ws, st + 1, 3, "明细行数", bold=True)
put(ws, st + 1, 4, (f"=COUNTA($A${WARN_D0}:$A${WARN_D0+WARN_N-1})", WARN_N), fmt=INT_FMT)
put(ws, st + 2, 1, "覆盖品类数（个）", bold=True)
put(ws, st + 2, 2, len({SKU_BY_CODE[c][2] for c in WARN_SKUS}), fmt=INT_FMT)
put(ws, st + 2, 3, "说明", bold=True)
put(ws, st + 2, 4, "全部6个品类均有预警SKU")
WARN_STAT_ROW = st
# S2 行动建议表
act_start = st + 5
put(ws, act_start, 1, "二、管理层行动建议表", bold=True)
ws.merge_cells(start_row=act_start, start_column=1, end_row=act_start, end_column=7)
ACT_HDR = ["序号", "维度", "对象", "问题描述", "行动建议", "责任方", "时限"]
act_hdr = act_start + 2
for c, h in enumerate(ACT_HDR, 1):
    put(ws, act_hdr, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[act_hdr].height = 24
ACTIONS = [
    ("公司", "费用率", "抖音商城费用率31.55%，环比+2.25pp为最大拖累",
     "压降低效广告投放、优化投放ROI，目标费用率回落至30%以内", "私域/广告负责人", date(2026, 11, 15)),
    ("渠道", "小红书店铺", "环比收入-19.99%触发异常波动",
     "排查活动结束/流量下滑/缺货原因，恢复日常运营节奏", "渠道负责人", date(2026, 11, 10)),
    ("品类", "寝居用品SLEEP", "环比-10.78%收缩，周转54.5天",
     "控制冬季备货、清理滞销SKU、优化滞销款组合", "品类经理", date(2026, 11, 20)),
    ("品类", "喂养器具FEED", "环比-10.69%收缩，周转46.4天",
     "复盘奶瓶/吸管碗动销，调整上新与价格节奏", "品类经理", date(2026, 11, 20)),
    ("品类", "湿巾WIPE", "同比+38.84%高增长但周转27.5天",
     "保障核心SKU库存，防止爆款缺货", "供应链负责人", date(2026, 11, 8)),
    ("SKU", "BB-S02恒温睡袋", "预算达成88.32%+周转79天",
     "暂停常规补货，启动降价清仓或并入主推款", "电商运营", date(2026, 11, 12)),
    ("SKU", "BB-E03辅食吸盘碗", "预算达成88.71%+环比-16.64%+周转67天",
     "核查价格竞争力与流量，评估淘汰低效SKU", "选品负责人", date(2026, 11, 15)),
    ("SKU", "BB-D04纸尿裤XL", "预算达成94.07%+毛利率28%+周转64天",
     "复核成本与规格结构，考虑并入XL主推款", "供应链+运营", date(2026, 11, 18)),
    ("公司", "库存", "期末库存1,059.0万元环比+8.07%",
     "复核双11备货节奏，控制FEED/SLEEP新增备货", "供应链负责人", date(2026, 11, 10)),
    ("公司", "现金流", "10月经营净现金流72.0万元环比-67.12%",
     "监控采购付款节奏与回款，保持期末余额充裕", "财务负责人", date(2026, 11, 30)),
]
ACT_D0 = act_hdr + 1
for i, a in enumerate(ACTIONS):
    r = ACT_D0 + i
    put(ws, r, 1, i + 1)
    put(ws, r, 2, a[0])
    put(ws, r, 3, a[1])
    put(ws, r, 4, a[2])
    put(ws, r, 5, a[3])
    put(ws, r, 6, a[4])
    put(ws, r, 7, a[5], fmt=DATE_FMT)
# S3 次月关注指标
watch_start = ACT_D0 + len(ACTIONS) + 3
put(ws, watch_start, 1, "三、次月关注指标", bold=True)
ws.merge_cells(start_row=watch_start, start_column=1, end_row=watch_start, end_column=4)
WATCH_HDR = ["关注指标", "本月值", "次月阈值/目标", "关注说明"]
watch_hdr = watch_start + 2
for c, h in enumerate(WATCH_HDR, 1):
    put(ws, watch_hdr, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[watch_hdr].height = 24
WATCH = [
    ("公司费用率", (f"='{S_CH}'!S{CH_TOT}", EXP_RATIO_T["CUR"]), PCT6_FMT, "关注抖音费用率是否回落", "费用率>21%需复盘投放结构"),
    ("小红书环比收入", (f"='{S_CH}'!N8", CH_MET["RED"]["mom_rev"]), PCT6_FMT, "关注是否恢复正增长", "连续两月<-10%需专项复盘"),
    ("FEED品类环比", (f"='{S_CAT}'!I8", CAT_MET["FEED"]["mom_rev"]), PCT6_FMT, "关注收缩是否企稳", "环比转正为修复信号"),
    ("SLEEP品类环比", (f"='{S_CAT}'!I9", CAT_MET["SLEEP"]["mom_rev"]), PCT6_FMT, "关注收缩是否企稳", "叠加周转54.5天需控货"),
    ("BB-S02周转天数", (f"='{S_SKU}'!U{SKU_DATA0 + SKU_CODES.index('BB-S02')}",
                      float(SKU_MET["BB-S02"]["turn_days"])), NUM1_FMT, "关注清仓去化进度", "天数>90需评估报损"),
    ("期末库存金额", (f"='{S_INV}'!B{INV1_OCT}", INV_CLOSE_T), NUM2_FMT, "关注双11去化与周转", "环比增速>10%需复核备货"),
    ("经营净现金流", (f"='{S_INV}'!F{CF_LAST}", CF_CUR["net"]), NUM2_FMT, "关注回款与付款节奏", "净额<100万需预警资金"),
    ("预警SKU数", (f"=COUNTIF('{S_SKU}'!$AA${SKU_DATA0}:$AA${SKU_TOT-1},\"预警\")",
                  len(WARN_SKUS)), INT_FMT, "关注处置闭环", "预警数应逐月下降"),
]
WATCH_D0 = watch_hdr + 1
for i, w in enumerate(WATCH):
    r = WATCH_D0 + i
    put(ws, r, 1, w[0])
    put(ws, r, 2, w[1], fmt=w[2])
    put(ws, r, 3, w[3])
    put(ws, r, 4, w[4])
autowidth(ws, [10, 34, 12, 20, 40, 14, 12, 10, 10, 12, 14, 14, 16, 30])
wrap_all(ws)
print("sheet", S_WARN, "done; warn rows", WARN_N, "stat row", WARN_STAT_ROW)

# ---------- Sheet: 管理层摘要 ----------
ws = new_sheet(S_SUM)
put(ws, 1, 1, f"{ENTITY} · 2026-10 月度经营分析结论（管理层摘要）", bold=True)
ws.merge_cells("A1:F1")
CAL_ROWS = [
    ("分析对象", f"{ENTITY}（{LEGAL_ENTITY}）2026-10 月度经营数据"),
    ("对比口径", "环比=2026-10 vs 2026-09；同比=2026-10 vs 2025-10；比率保留6位小数"),
    ("预算口径", f"2026-10 收入预算合计 {BUDGET_TOTAL:,.2f} 元（渠道/品类/SKU三维度）"),
    ("毛利口径", "毛利额=营业收入-商品成本；毛利率=毛利额÷营业收入"),
    ("费用口径", "期间费用按渠道归集，费用率=费用÷营业收入；品类/SKU止于毛利层"),
    ("周转口径", "周转天数=平均库存金额÷(本月销售成本÷30)；平均库存=(上月末+本月末)/2"),
    ("现金流口径", "经营净额=销售收现-采购付现-费用付现+其他收支净额；余额=上月末+净额"),
    ("数据基础", f"收入/成本/费用/库存/现金流均已经核验，分析基准日 {REPORT_DATE}"),
]
for i, (k, v) in enumerate(CAL_ROWS):
    r = 3 + i
    put(ws, r, 1, k, bold=True)
    put(ws, r, 2, v)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
put(ws, 12, 1, "一、核心经营指标", bold=True)
KPI_HDR = ["指标", "本月值", "环比", "同比", "预算达成率", "口径说明"]
for c, h in enumerate(KPI_HDR, 1):
    put(ws, 13, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[13].height = 24
CH = f"'{S_CH}'"
EX2 = f"'{S_EXP}'"
IV = f"'{S_INV}'"
# (指标, B公式, C公式, D公式, E公式, fmtB, fmtC/D, 说明)
_inv_oct, _inv_sep = INV1_OCT, INV1_OCT - 1
_cf_oct, _cf_sep = CF_LAST, CF_LAST - 1
_ex2k, _ex2l = EXP_S2_TOT, EXP_S2_TOT
KPI = [
    ("营业收入（元）", f"={CH}!D{CH_TOT}", f"=ROUND(({CH}!D{CH_TOT}-{CH}!E{CH_TOT})/{CH}!E{CH_TOT},6)",
     f"=ROUND(({CH}!D{CH_TOT}-{CH}!F{CH_TOT})/{CH}!F{CH_TOT},6)", f"={CH}!Q{CH_TOT}",
     NUM2_FMT, PCT6_FMT, "渠道合计=公司口径"),
    ("营业成本（元）", f"={CH}!G{CH_TOT}", f"=ROUND(({CH}!G{CH_TOT}-{CH}!H{CH_TOT})/{CH}!H{CH_TOT},6)",
     f"=ROUND(({CH}!G{CH_TOT}-{CH}!I{CH_TOT})/{CH}!I{CH_TOT},6)", "—",
     NUM2_FMT, PCT6_FMT, "商品成本（不含期间费用）"),
    ("毛利额（元）", f"={CH}!J{CH_TOT}",
     f"=ROUND(({CH}!J{CH_TOT}-({CH}!E{CH_TOT}-{CH}!H{CH_TOT}))/({CH}!E{CH_TOT}-{CH}!H{CH_TOT}),6)",
     f"=ROUND(({CH}!J{CH_TOT}-({CH}!F{CH_TOT}-{CH}!I{CH_TOT}))/({CH}!F{CH_TOT}-{CH}!I{CH_TOT}),6)", "—",
     NUM2_FMT, PCT6_FMT, "=收入-成本"),
    ("毛利率", f"={CH}!K{CH_TOT}", f"=ROUND({CH}!K{CH_TOT}-{CH}!L{CH_TOT},6)",
     f"=ROUND({CH}!K{CH_TOT}-{CH}!M{CH_TOT},6)", "—",
     PCT6_FMT, PCT6_FMT, "环比/同比为比率差（百分点×100）"),
    ("费用合计（元）", f"={CH}!R{CH_TOT}",
     f"=ROUND(({CH}!R{CH_TOT}-{EX2}!K{_ex2k})/{EX2}!K{_ex2k},6)",
     f"=ROUND(({CH}!R{CH_TOT}-{EX2}!L{_ex2k})/{EX2}!L{_ex2k},6)", "—",
     NUM2_FMT, PCT6_FMT, "7科目×5渠道加总"),
    ("费用率", f"={CH}!S{CH_TOT}", f"=ROUND({CH}!S{CH_TOT}-{EX2}!F{_ex2k},6)",
     f"=ROUND({CH}!S{CH_TOT}-{EX2}!G{_ex2k},6)", "—",
     PCT6_FMT, PCT6_FMT, "费用÷营业收入"),
    ("净利润（元）", f"={CH}!T{CH_TOT}",
     f"=ROUND(({CH}!T{CH_TOT}-(({CH}!E{CH_TOT}-{CH}!H{CH_TOT})-{EX2}!K{_ex2k}))/(({CH}!E{CH_TOT}-{CH}!H{CH_TOT})-{EX2}!K{_ex2k}),6)",
     f"=ROUND(({CH}!T{CH_TOT}-(({CH}!F{CH_TOT}-{CH}!I{CH_TOT})-{EX2}!L{_ex2k}))/(({CH}!F{CH_TOT}-{CH}!I{CH_TOT})-{EX2}!L{_ex2k}),6)", "—",
     NUM2_FMT, PCT6_FMT, "=毛利-费用（渠道归集口径）"),
    ("净利率", f"={CH}!U{CH_TOT}",
     f"=ROUND({CH}!U{CH_TOT}-(({CH}!E{CH_TOT}-{CH}!H{CH_TOT}-{EX2}!K{_ex2k})/{CH}!E{CH_TOT}),6)",
     f"=ROUND({CH}!U{CH_TOT}-(({CH}!F{CH_TOT}-{CH}!I{CH_TOT}-{EX2}!L{_ex2k})/{CH}!F{CH_TOT}),6)", "—",
     PCT6_FMT, PCT6_FMT, "净利÷营业收入；环比/同比为比率差"),
    ("期末库存金额（元）", f"={IV}!B{_inv_oct}",
     f"=ROUND(({IV}!B{_inv_oct}-{IV}!B{_inv_sep})/{IV}!B{_inv_sep},6)", "—", "—",
     NUM2_FMT, PCT6_FMT, "成本口径，2026-10-31"),
    ("库存周转天数", f"={IV}!G{_inv_oct}", f"=ROUND({IV}!G{_inv_oct}-{IV}!G{_inv_sep},1)", "—", "—",
     NUM1_FMT, NUM1_FMT, "平均库存÷(成本÷30)"),
    ("经营净现金流（元）", f"={IV}!F{_cf_oct}",
     f"=ROUND(({IV}!F{_cf_oct}-{IV}!F{_cf_sep})/{IV}!F{_cf_sep},6)", "—", "—",
     NUM2_FMT, PCT6_FMT, "销售收现-采购付现-费用付现+其他"),
    ("期末现金余额（元）", f"={IV}!G{_cf_oct}",
     f"=ROUND(({IV}!G{_cf_oct}-{IV}!G{_cf_sep})/{IV}!G{_cf_sep},6)", "—", "—",
     NUM2_FMT, PCT6_FMT, "含期初结转"),
    ("预警SKU数（个）", f"=COUNTIF('{S_SKU}'!$AA${SKU_DATA0}:$AA${SKU_TOT-1},\"预警\")",
     "—", "—", "—", INT_FMT, None, "任一指标触发即列入"),
    ("预警标记数（项）", f"=COUNTIF('{S_SKU}'!$V${SKU_DATA0}:$Z${SKU_TOT-1},\"预警\")",
     "—", "—", "—", INT_FMT, None, "5类指标合计"),
]
# 各行缓存值
_kpi_cache = [
    (T_CUR, CO["mom_rev"]["CUR"], CO["yoy_rev"], CO["attain"]),
    (COST_T["CUR"], pct6_ratio(COST_T["CUR"] - COST_T["MOM"], COST_T["MOM"]),
     pct6_ratio(COST_T["CUR"] - COST_T["PY"], COST_T["PY"]), None),
    (GP_T["CUR"], pct6_ratio(GP_T["CUR"] - GP_T["MOM"], GP_T["MOM"]),
     pct6_ratio(GP_T["CUR"] - GP_T["PY"], GP_T["PY"]), None),
    (GM_T["CUR"], CO["gm_chg_mom"], CO["gm_chg_yoy"], None),
    (EXP_T["CUR"], pct6_ratio(EXP_T["CUR"] - EXP_T["MOM"], EXP_T["MOM"]),
     pct6_ratio(EXP_T["CUR"] - EXP_T["PY"], EXP_T["PY"]), None),
    (EXP_RATIO_T["CUR"], CO["exp_ratio_chg_mom"], CO["exp_ratio_chg_yoy"], None),
    (NET_T["CUR"], CO["net_chg_mom"], CO["net_chg_yoy"], None),
    # 净利率环比/同比：表内子项 (E-H-K)/E 为未舍入比率，缓存须用未舍入口径
    (NP_MARGIN_T["CUR"], q6(D(NP_MARGIN_T["CUR"]) - D(NET_T["MOM"]) / D(REV_T["MOM"])),
     q6(D(NP_MARGIN_T["CUR"]) - D(NET_T["PY"]) / D(REV_T["PY"])), None),
    (INV_CLOSE_T, INV_CALC[-1]["chg"], None, None),
    (INV_CALC[-1]["days"], q1(D(INV_CALC[-1]["days"]) - D(INV_CALC[-2]["days"])), None, None),
    (CF_CUR["net"], CF_CALC[-1]["net_chg"], None, None),
    (CF_CUR["bal"], pct6_ratio(CF_CUR["bal"] - CF_CALC[-2]["bal"], CF_CALC[-2]["bal"]), None, None),
    (len(WARN_SKUS), None, None, None),
    (WARN_N, None, None, None),
]
KPI_D0 = 14
for i, (name, fB, fC, fD, fE, fmtB, fmtR, note) in enumerate(KPI):
    r = KPI_D0 + i
    cb, cc, cd, ce = _kpi_cache[i]
    put(ws, r, 1, name, bold=True)
    put(ws, r, 2, (fB, cb), fmt=fmtB)
    if fC == "—":
        put(ws, r, 3, "—")
    else:
        put(ws, r, 3, (fC, cc), fmt=fmtR)
    if fD == "—":
        put(ws, r, 4, "—")
    else:
        put(ws, r, 4, (fD, cd), fmt=fmtR)
    put(ws, r, 5, "—")
    put(ws, r, 6, note)
# 预算达成率仅收入行有值（渠道合计=公司口径）
put(ws, KPI_D0, 5, (f"={CH}!Q{CH_TOT}", CO["attain"]), fmt=PCT6_FMT)
# 结论要点
cn = KPI_D0 + len(KPI) + 2
put(ws, cn, 1, "二、经营结论要点", bold=True)
CONCLUSIONS = [
    "【经营总览】本月营业收入1,269.0万元，环比-2.01%、同比+22.25%，预算达成率98.37%略低于预算；"
    "毛利率37.99%环比微升0.16pp；费用率20.96%环比+0.55pp；净利润216.1万元，净利率17.03%环比-0.39pp。",
    "【增长驱动】抖音商城同比+43.63%、环比+10.00%为第一增长引擎，私域商城同比+25.60%；"
    "湿巾品类同比+38.84%、环比+8.69%贡献主要增量，婴童洗护同比+24.13%；天猫/京东维持基本盘。",
    "【利润拖累】毛利桥接（环比）：收入收缩形成量效应-98,354.38元，毛利率+0.16pp形成率效应+20,436.55元，"
    "毛利额净降77,917.83元；费用端抖音费用率31.55%（环比+2.25pp）为最大拖累，小红书费用率+0.81pp次之。",
    "【异常波动】小红书店铺环比-19.99%触发异常波动；8个SKU触发预警共15项标记"
    "（预算未达标5项、环比下滑4项、周转偏慢4项、毛利率偏低1项、同比乏力1项）。",
    "【可持续性风险】寝居用品/喂养器具品类环比-10.78%/-10.69%收缩且周转54.5/46.4天；"
    "期末库存1,059.0万元环比+8.07%，BB-S02周转79天存在结构性积压；10月经营净现金流72.0万元环比-67.12%。",
    "【次月动作】压降抖音低效广告投放；小红书排查流量与活动衔接；SLEEP/FEED控制补货；"
    "BB-S02/E03/D04清仓或淘汰评估；复核双11备货节奏并监控回款。",
]
for i, t in enumerate(CONCLUSIONS):
    r = cn + 2 + i
    put(ws, r, 1, t)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws.row_dimensions[r].height = 30
ws.row_dimensions[cn].height = 22
autowidth(ws, [16, 16, 12, 12, 12, 40])
wrap_all(ws)
print("sheet", S_SUM, "done")








# ---------- Sheet: 归集闭合校验 ----------
ws = new_sheet(S_CHK)
put(ws, 1, 1, f"{ENTITY} · 归集闭合校验（2026-10）", bold=True)
ws.merge_cells("A1:G1")
SKU_G_RNG = f"'{S_SKU}'!G{SKU_DATA0}:G{SKU_TOT-1}"
SKU_F_RNG = f"'{S_SKU}'!F{SKU_DATA0}:F{SKU_TOT-1}"
SKU_E_RNG = f"'{S_SKU}'!E{SKU_DATA0}:E{SKU_TOT-1}"
SKU_J_RNG = f"'{S_SKU}'!J{SKU_DATA0}:J{SKU_TOT-1}"
SKU_K_RNG = f"'{S_SKU}'!K{SKU_DATA0}:K{SKU_TOT-1}"
SKU_O_RNG = f"'{S_SKU}'!O{SKU_DATA0}:O{SKU_TOT-1}"
SKU_Q_RNG = f"'{S_SKU}'!Q{SKU_DATA0}:Q{SKU_TOT-1}"
SKU_R_RNG = f"'{S_SKU}'!R{SKU_DATA0}:R{SKU_TOT-1}"
put(ws, 3, 1, "一、收入/成本/毛利/预算 三维归集闭合（SKU明细→品类→渠道→公司）", bold=True)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=7)
CHK1_HDR = ["校验项目", "SKU明细合计", "品类合计", "渠道合计", "公司口径", "最大绝对差", "判定"]
for c, h in enumerate(CHK1_HDR, 1):
    put(ws, 4, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[4].height = 24
# (项目, SKU公式, 品类公式, 渠道公式, 公司公式, 公司行引用缓存)
CHK1 = [
    ("本月营业收入（元）",
     f"=SUM({SKU_G_RNG})", f"=SUM('{S_CAT}'!C{CAT_D0}:C{CAT_TOT-1})",
     f"=SUM('{S_CH}'!D{CH_DATA0}:D{CH_TOT-1})", f"='{S_CH}'!D{CH_TOT}", T_CUR),
    ("上月营业收入（元）",
     f"=SUM({SKU_F_RNG})", f"=SUM('{S_CAT}'!D{CAT_D0}:D{CAT_TOT-1})",
     f"=SUM('{S_CH}'!E{CH_DATA0}:E{CH_TOT-1})", f"='{S_CH}'!E{CH_TOT}", T_MOM),
    ("基期营业收入（元）",
     f"=SUM({SKU_E_RNG})", f"=SUM('{S_CAT}'!E{CAT_D0}:E{CAT_TOT-1})",
     f"=SUM('{S_CH}'!F{CH_DATA0}:F{CH_TOT-1})", f"='{S_CH}'!F{CH_TOT}", T_PY),
    ("本月商品成本（元）",
     f"=SUM({SKU_J_RNG})", f"=SUM('{S_CAT}'!F{CAT_D0}:F{CAT_TOT-1})",
     f"=SUM('{S_CH}'!G{CH_DATA0}:G{CH_TOT-1})", f"='{S_CH}'!G{CH_TOT}", COST_T["CUR"]),
    ("本月毛利额（元）",
     f"=SUM({SKU_K_RNG})", f"=SUM('{S_CAT}'!G{CAT_D0}:G{CAT_TOT-1})",
     f"=SUM('{S_CH}'!J{CH_DATA0}:J{CH_TOT-1})", f"='{S_CH}'!J{CH_TOT}", GP_T["CUR"]),
    ("本月预算收入（元）",
     f"=SUM({SKU_O_RNG})", f"=SUM('{S_CAT}'!K{CAT_D0}:K{CAT_TOT-1})",
     f"=SUM('{S_CH}'!P{CH_DATA0}:P{CH_TOT-1})", f"='{S_CH}'!P{CH_TOT}", BUDGET_TOTAL),
]
CHK1_D0 = 5
for i, (item, fs, fc, fh, fe, val) in enumerate(CHK1):
    r = CHK1_D0 + i
    put(ws, r, 1, item, bold=True)
    put(ws, r, 2, (fs, val), fmt=NUM2_FMT)
    put(ws, r, 3, (fc, val), fmt=NUM2_FMT)
    put(ws, r, 4, (fh, val), fmt=NUM2_FMT)
    put(ws, r, 5, (fe, val), fmt=NUM2_FMT)
    put(ws, r, 6, (f"=ROUND(MAX(ABS(B{r}-C{r}),ABS(B{r}-D{r}),ABS(B{r}-E{r}),"
                    f"ABS(C{r}-D{r}),ABS(C{r}-E{r}),ABS(D{r}-E{r})),2)", 0.0), fmt=NUM2_FMT)
    put(ws, r, 7, (f'=IF(F{r}=0,"闭合","不闭合")', "闭合"))
CHK1_TOT = CHK1_D0 + len(CHK1) - 1
# Block2 费用归集闭合
b2 = CHK1_TOT + 3
put(ws, b2, 1, "二、费用归集闭合（科目×渠道明细→渠道维度→科目维度→公司口径）", bold=True)
ws.merge_cells(start_row=b2, start_column=1, end_row=b2, end_column=7)
b2h = b2 + 1
for c, h in enumerate(CHK1_HDR, 1):
    put(ws, b2h, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[b2h].height = 24
EXP_G_TOT = f"=SUM('{S_EXP}'!G{EXP1_D0}:G{EXP1_D1})"
EXP_F_TOT = f"=SUM('{S_EXP}'!F{EXP1_D0}:F{EXP1_D1})"
EXP_E_TOT = f"=SUM('{S_EXP}'!E{EXP1_D0}:E{EXP1_D1})"
CHK2 = [
    ("本月费用合计（元）", NUM2_FMT,
     EXP_G_TOT, f"='{S_EXP}'!C{EXP2_TOT}", f"='{S_EXP}'!C{EXP3_TOT}",
     f"='{S_CH}'!R{CH_TOT}", EXP_T["CUR"],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),"
     f"ABS(C{{r}}-D{{r}}),ABS(C{{r}}-E{{r}}),ABS(D{{r}}-E{{r}})),2)"),
    ("上月费用合计（元）", NUM2_FMT,
     EXP_F_TOT, f"='{S_EXP}'!K{EXP2_TOT}", f"='{S_EXP}'!E{EXP3_TOT}",
     "—", EXP_T["MOM"],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(C{{r}}-D{{r}})),2)"),
    ("基期费用合计（元）", NUM2_FMT,
     EXP_E_TOT, f"='{S_EXP}'!L{EXP2_TOT}", f"='{S_EXP}'!G{EXP3_TOT}",
     "—", EXP_T["PY"],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(C{{r}}-D{{r}})),2)"),
    ("本月费用率", PCT6_FMT,
     f"='{S_EXP}'!E{EXP2_TOT}", f"='{S_EXP}'!D{EXP3_TOT}", f"='{S_CH}'!S{CH_TOT}",
     "—", EXP_RATIO_T["CUR"],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(C{{r}}-D{{r}})),6)"),
]
CHK2_D0 = b2h + 1
for i, (item, fmt, fb, fc, fd, fe, val, fmax) in enumerate(CHK2):
    r = CHK2_D0 + i
    put(ws, r, 1, item, bold=True)
    put(ws, r, 2, (fb, val) if fb != "—" else "—", fmt=fmt if fb != "—" else None)
    put(ws, r, 3, (fc, val) if fc != "—" else "—", fmt=fmt if fc != "—" else None)
    put(ws, r, 4, (fd, val) if fd != "—" else "—", fmt=fmt if fd != "—" else None)
    put(ws, r, 5, (fe, val) if fe != "—" else "—", fmt=fmt if fe != "—" else None)
    put(ws, r, 6, (fmax.format(r=r), 0.0), fmt=fmt)
    put(ws, r, 7, (f'=IF(F{r}=0,"闭合","不闭合")', "闭合"))
CHK2_TOT = CHK2_D0 + len(CHK2) - 1
# Block3 库存/现金流/预警勾稽
b3 = CHK2_TOT + 3
put(ws, b3, 1, "三、库存、现金流与预警勾稽", bold=True)
ws.merge_cells(start_row=b3, start_column=1, end_row=b3, end_column=5)
b3h = b3 + 1
for c, h in enumerate(["校验项目", "序列A", "序列B", "绝对差", "判定"], 1):
    put(ws, b3h, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[b3h].height = 24
CHK3_D0 = b3h + 1
# 行1 期末库存
r = CHK3_D0
put(ws, r, 1, "期末库存金额（2026-10，元）", bold=True)
put(ws, r, 2, (f"=SUM({SKU_R_RNG})", INV_CLOSE_T), fmt=NUM2_FMT)
put(ws, r, 3, (f"='{S_INV}'!B{INV1_OCT}", INV_CLOSE_T), fmt=NUM2_FMT)
put(ws, r, 4, (f"=ROUND(ABS(B{r}-C{r}),2)", 0.0), fmt=NUM2_FMT)
put(ws, r, 5, (f'=IF(D{r}<0.005,"闭合","不闭合")', "闭合"))
# 行2 期初库存
r += 1
put(ws, r, 1, "期初库存金额（2026-09末，元）", bold=True)
put(ws, r, 2, (f"=SUM({SKU_Q_RNG})", INV_OPEN_T), fmt=NUM2_FMT)
put(ws, r, 3, (f"='{S_INV}'!B{INV1_OCT-1}", INV_OPEN_T), fmt=NUM2_FMT)
put(ws, r, 4, (f"=ROUND(ABS(B{r}-C{r}),2)", 0.0), fmt=NUM2_FMT)
put(ws, r, 5, (f'=IF(D{r}<0.005,"闭合","不闭合")', "闭合"))
# 行3 现金流期末余额勾稽
r += 1
put(ws, r, 1, "现金流期末余额勾稽（2026-10，元）", bold=True)
put(ws, r, 2, (f"='{S_INV}'!G{CF_OPEN}+SUM('{S_INV}'!F{CF_OPEN+1}:F{CF_LAST})",
               CF_CUR["bal"]), fmt=NUM2_FMT)
put(ws, r, 3, (f"='{S_INV}'!G{CF_LAST}", CF_CUR["bal"]), fmt=NUM2_FMT)
put(ws, r, 4, (f"=ROUND(ABS(B{r}-C{r}),2)", 0.0), fmt=NUM2_FMT)
put(ws, r, 5, (f'=IF(D{r}<0.005,"闭合","不闭合")', "闭合"))
# 行4 现金流逐月余额校验非零月数
r += 1
put(ws, r, 1, "现金流逐月余额校验非零月数", bold=True)
put(ws, r, 2, (f"=COUNTIF('{S_INV}'!I{CF_D0+1}:I{CF_LAST},\"<>0\")", 0), fmt=INT_FMT)
put(ws, r, 3, "—")
put(ws, r, 4, "—")
put(ws, r, 5, (f'=IF(B{r}=0,"闭合","不闭合")', "闭合"))
# 行5 预警SKU数闭合
r += 1
put(ws, r, 1, "预警SKU数（SKU表 vs 预警清单）", bold=True)
put(ws, r, 2, (f"=COUNTIF('{S_SKU}'!$AA${SKU_DATA0}:$AA${SKU_TOT-1},\"预警\")",
               len(WARN_SKUS)), fmt=INT_FMT)
put(ws, r, 3, (f"='{S_WARN}'!B{WARN_STAT_ROW}", len(WARN_SKUS)), fmt=INT_FMT)
put(ws, r, 4, (f"=ABS(B{r}-C{r})", 0), fmt=INT_FMT)
put(ws, r, 5, (f'=IF(D{r}=0,"闭合","不闭合")', "闭合"))
CHK3_TOT = r
# Block4 判定汇总
b4 = CHK3_TOT + 3
put(ws, b4, 1, "四、闭合判定汇总", bold=True)
ws.merge_cells(start_row=b4, start_column=1, end_row=b4, end_column=5)
CHK4_D0 = b4 + 2
for i, (label, rng_desc, zero_cnt) in enumerate([
    ("三维归集闭合行数", f"F{CHK1_D0}:F{CHK1_TOT}", len(CHK1)),
    ("费用归集闭合行数", f"F{CHK2_D0}:F{CHK2_TOT}", len(CHK2)),
    ("勾稽校验闭合行数", None, CHK3_TOT - CHK3_D0 + 1),
]):
    r = CHK4_D0 + i
    put(ws, r, 1, label, bold=True)
    if rng_desc:
        put(ws, r, 2, (f'=COUNTIF({rng_desc},0)', zero_cnt), fmt=INT_FMT)
        put(ws, r, 3, (f'=COUNTA({rng_desc})', zero_cnt), fmt=INT_FMT)
        put(ws, r, 4, (f'=B{r}-C{r}', 0), fmt=INT_FMT)
        put(ws, r, 5, (f'=IF(D{r}=0,"全部闭合","存在不闭合")', "全部闭合"))
    else:
        put(ws, r, 2, (f'=COUNTIF(G{CHK3_D0}:G{CHK3_TOT},"闭合")', zero_cnt), fmt=INT_FMT)
        put(ws, r, 3, (f'=COUNTA(G{CHK3_D0}:G{CHK3_TOT})', zero_cnt), fmt=INT_FMT)
        put(ws, r, 4, (f'=B{r}-C{r}', 0), fmt=INT_FMT)
        put(ws, r, 5, (f'=IF(D{r}=0,"全部闭合","存在不闭合")', "全部闭合"))
autowidth(ws, [26, 18, 18, 18, 18, 14, 10])
wrap_all(ws)
print("sheet", S_CHK, "done")

# ---------- 工作表顺序：管理层摘要置顶 ----------
SHEET_ORDER = [S_SUM, S_CH, S_CAT, S_SKU, S_EXP, S_BRIDGE, S_INV, S_WARN, S_CHK]
dwb._sheets = [dwb[n] for n in SHEET_ORDER]

# ---------- 保存 + OOXML 公式缓存注入 + 回读校验 ----------
expected = save_with_cache(dwb, DEL_FILE)
errs = verify_formula_cache(DEL_FILE, expected)
assert not errs, errs[:10]
print("deliverable saved & verified:", os.path.basename(DEL_FILE),
      "| formula cells:", len(expected))

# ============================================================
# 十四、交付物语义独立复核（重算关键聚合，不复用生成变量）
# ============================================================
wbv = openpyxl.load_workbook(DEL_FILE, data_only=True)
sm = wbv[S_SUM]
assert abs(float(sm["B14"].value) - float(T_CUR)) < 0.01, sm["B14"].value
assert abs(float(sm["B15"].value) - float(COST_T["CUR"])) < 0.01
assert sm["B26"].value == len(WARN_SKUS), sm["B26"].value   # 预警SKU数行
assert sm["B27"].value == WARN_N, sm["B27"].value           # 预警标记数行
# 归集闭合：所有判定列必须为闭合/全部闭合
ck = wbv[S_CHK]
bad = []
for row in ck.iter_rows():
    for cell in row:
        if cell.value in ("不闭合", "存在不闭合"):
            bad.append((cell.coordinate, cell.value))
assert not bad, bad[:10]
# WARN 明细行数与预警标记数
wv = wbv[S_WARN]
warn_detail = sum(1 for row in wv.iter_rows(min_row=WARN_D0, max_row=WARN_D0 + WARN_N - 1,
                                           values_only=True) if row[0] is not None)
assert warn_detail == WARN_N, warn_detail
# SKU表预警标记数与WARN_N一致（V:Z五列逐格计数）
sv = wbv[S_SKU]
flag_cells = sum(1 for row in sv.iter_rows(min_row=SKU_DATA0, max_row=SKU_TOT - 1,
                                          values_only=True) for v in row[21:26] if v == "预警")
assert flag_cells == WARN_N, (flag_cells, WARN_N)
print("semantic recheck OK")

# ============================================================
# 十五、spec.json / TASK.md / docs/tasks / stats.json / 禁词扫描
# ============================================================
DELIV_NAME = os.path.basename(DEL_FILE)
ATTACH_LIST = [
    "附件01_月度经营分析任务总账.xlsx",
    "附件02_渠道月度经营数据台账.xlsx",
    "附件03_SKU品类经营明细台账.xlsx",
    "附件04_费用库存与现金流台账.xlsx",
    "附件05_预算与判定阈值规范.xlsx",
]
FLAG_DIST = {}
for wr in warn_rows:
    FLAG_DIST[wr["metric"]] = FLAG_DIST.get(wr["metric"], 0) + 1
GOLDEN = (f"{ENTITY} 2026-10月度经营分析：营业收入{T_CUR:,.2f}元，环比{CO['mom_rev']['CUR']*100:.2f}%、"
          f"同比{CO['yoy_rev']*100:.2f}%，预算达成率{CO['attain']*100:.2f}%；毛利率{GM_T['CUR']*100:.2f}%"
          f"（环比{CO['gm_chg_mom']*100:+.2f}pp）、费用率{EXP_RATIO_T['CUR']*100:.2f}%"
          f"（环比{CO['exp_ratio_chg_mom']*100:+.2f}pp）、净利润{NET_T['CUR']:,.2f}元。"
          f"增长驱动：抖音商城/私域商城；利润拖累：抖音费用率与小红书收入下滑；"
          f"异常：小红书环比-19.99%触发异常波动。预警SKU {len(WARN_SKUS)}个共{WARN_N}项标记"
          f"（{'、'.join(f'{k}{v}' for k, v in FLAG_DIST.items())}）。"
          f"期末库存{INV_CLOSE_T:,.2f}元环比+8.07%，10月经营净现金流{CF_CUR['net']:,.2f}元。")
STEPS = [
    "读取附件01-05，明确分析口径：环比=2026-10 vs 2026-09、同比=2026-10 vs 2025-10、预算=2026-10预算",
    "渠道维度：5渠道收入/成本/毛利/费用/净利汇总，判定增长驱动/高费用拖累/异常波动/平稳运营",
    "品类维度：6品类SKU加总，判定收缩/库存风险/预算未达标/高增长/平稳",
    "SKU维度：24个SKU逐指标核算，按预算<0.90/环比<=-0.15/毛利率<0.30/周转>60天/同比<0.08五类阈值预警",
    "费用率拆解：7科目×5渠道矩阵+公司级科目费用率，定位费用率上升主因",
    "毛利桥接：收入量效应与毛利率率效应分解本月环比/同比毛利变动",
    "库存与现金流：平均库存法周转天数、期末库存环比、经营现金流月度与余额勾稽",
    "归集闭合校验：SKU→品类→渠道→公司三维归集、费用三层归集、库存现金流勾稽全部闭合",
    "输出管理层摘要、预警清单与行动建议表",
]
PROMPT = (f"你是{LEGAL_ENTITY}电商经营分析专家。请基于已核验的2026-10月度经营数据"
          f"（{ENTITY}，5个渠道、6个品类、24个核心SKU），完成经营损益分析："
          "同比/环比/预算达成、渠道与品类经营判定、SKU预警（预算达成率<0.90、环比<=-0.15、"
          "毛利率<0.30、库存周转天数>60、同比增速<0.08）、费用率拆解、毛利桥接（量效应/率效应）、"
          "库存周转与现金流分析、归集闭合校验，输出管理层摘要+渠道/品类/SKU明细+"
          "费用率拆解+毛利桥接+库存现金流+预警与行动建议+归集闭合校验的Excel工作簿。"
          "判定口径以附件02渠道台账、附件03 SKU明细、附件04费用库存现金流、附件05预算与阈值规范为准。")
rubrics = [
    ("经营总览与核心指标", "营业收入/成本/毛利/费用/净利/净利率本月值、环比、同比、预算达成率", "公司级指标口径完整、数值正确", "依据渠道合计行=公司口径", "收入12,690,000元、净利2,160,887元、净利率17.03%", "允许指标粒度与呈现顺序不同", "核心指标数值错误或口径混淆即失败"),
    ("渠道经营分析", "5渠道收入/毛利/费用/净利+判定（增长驱动/高费用拖累/异常波动/平稳运营）", "渠道判定与阈值一致", "依据附件02、判定阈值", "抖音增长驱动、费用率31.55%高费用拖累、小红书异常波动", "允许判定措辞不同", "渠道判定错误或漏判即失败"),
    ("品类经营分析", "6品类SKU加总+收缩/库存风险/预算未达标/高增长/平稳判定", "品类判定优先级正确", "依据附件03、判定阈值", "湿巾高增长、寝居/喂养收缩", "允许判定措辞不同", "品类判定错误即失败"),
    ("SKU预警清单", "24SKU五类阈值预警；8个SKU共15项标记逐条列示", "预警阈值与明细一致", "依据附件05阈值、SKU明细", "8个SKU、15项标记、明细可回查", "允许预警表结构不同", "预警数或阈值错误即失败"),
    ("费用率拆解", "7科目×5渠道费用矩阵+公司级科目费用率环比/同比变动", "费用率上升主因定位", "依据附件04费用台账", "抖音费用率31.55%环比+2.25pp为最大拖累", "允许科目排序不同", "费用归集错误或漏拆即失败"),
    ("毛利桥接", "收入量效应+毛利率率效应分解环比/同比毛利变动", "桥接分解方法正确", "收入-成本=毛利恒等式", "环比量效应-98,354.38元/率效应+20,436.55元", "允许桥接表述不同", "桥接恒等式不成立即失败"),
    ("库存与现金流", "平均库存法周转天数、期末库存环比、经营现金流月度勾稽", "周转口径与现金流勾稽正确", "平均库存=(上月末+本月末)/2", "10月净现金流720,000元、期末余额29,545,000元", "允许展示粒度不同", "周转天数或现金流勾稽错误即失败"),
    ("结论与行动建议", "增长驱动/利润拖累/异常波动/可持续性风险/次月动作五段结论", "结论与数据一致、有行动闭环", "综合各维度分析结果", "抖音投放优化、小红书排查、SLEEP/FEED控货、SKU清仓", "允许建议措辞不同", "结论与数据矛盾或无行动建议即失败"),
    ("交付物完整性", "9表结构齐全；公式单元格有缓存值可复核；归集闭合全部闭合", "工作簿规范性", "交付物xlsx结构", "管理层摘要置顶、公式+缓存齐全", "允许表格顺序在摘要之后调整", "缺表或公式无缓存即失败"),
    ("规范引用与可审计性（加分）", "正确引用附件02-05口径；阈值边界判例说明；比率保留6位小数", "口径溯源与边界意识", "依据附件02-05", "恰压线判例与口径说明", "允许详略不同", "无口径引用即不得分"),
]
spec = {
    "tid": TID, "s2": "经营损益分析工作流", "s3": "生成经营分析结论",
    "industry": "零售电商", "meta_hit": False, "skill_desc": "", "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）", "ability_pick": [],
    "qualification": ("8年以上电商经营分析与损益管理经验，主导过月度经营分析、"
                      "渠道/品类/SKU多维损益拆解、费用率归因、毛利桥接、库存周转与现金流"
                      "分析及管理层报告输出；熟悉零售电商经营指标体系与Excel实算底稿。"),
    "prompt": PROMPT, "attach_list": ATTACH_LIST,
    "long_attach1": "提示词含完整经营分析任务、五维判定口径与9表交付物结构要求，需长上下文承载分析边界与判定规则。",
    "steps": STEPS, "golden": GOLDEN, "deliverable": DELIV_NAME,
    "long_attach2": "交付物为含真实公式与OOXML缓存值的9表Excel经营分析工作簿，需完整管理层摘要、渠道/品类/SKU明细、费用率拆解、毛利桥接、库存现金流、预警清单与归集闭合校验，属长结构化附件。",
    "rubrics": [list(r) for r in rubrics], "online": False, "difficulty": "high",
    "position": "电商经营分析与损益管理专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=2)

# TASK.md
task_md = f"""---
title: 月度经营分析结论工作簿
doc_type: task
topic: operating-performance-analysis
status: stable
created: {REPORT_DATE}
updated: {REPORT_DATE}
owner: self
source: ai
---

# 任务 {TID} 生成经营分析结论（P2）

## 题目卡片
| 项 | 值 |
| --- | --- |
| tid | {TID} |
| s2 | 经营损益分析工作流 |
| s3 | 生成经营分析结论 |
| industry | 零售电商 |
| meta_hit | false（P2） |
| difficulty | high |
| deliverable | {DELIV_NAME} |
| attachments | {len(ATTACH_LIST)} 份 xlsx |

## 场景
{ENTITY}（{LEGAL_ENTITY}）2026-10 月度经营分析。对 5 个渠道、6 个品类、24 个核心 SKU 做
同比（vs 2025-10）/环比（vs 2026-09）/预算达成分析，输出 9 表 Excel 经营分析工作簿：
管理层摘要、渠道/品类/SKU 经营明细、费用率拆解、毛利桥接、库存与现金流、
SKU 预警与行动建议、归集闭合校验。

## 关键数字
- 营业收入 {T_CUR:,.2f} 元：环比 {CO['mom_rev']['CUR']*100:.2f}%、同比 {CO['yoy_rev']*100:.2f}%、预算达成 {CO['attain']*100:.2f}%
- 毛利率 {GM_T['CUR']*100:.2f}%（环比{CO['gm_chg_mom']*100:+.2f}pp）、费用率 {EXP_RATIO_T['CUR']*100:.2f}%（环比{CO['exp_ratio_chg_mom']*100:+.2f}pp）
- 净利润 {NET_T['CUR']:,.2f} 元、净利率 {NP_MARGIN_T['CUR']*100:.2f}%
- 预警 SKU {len(WARN_SKUS)} 个共 {WARN_N} 项标记；小红书环比-19.99% 异常波动
- 期末库存 {INV_CLOSE_T:,.2f} 元环比+8.07%；10月经营净现金流 {CF_CUR['net']:,.2f} 元、期末余额 {CF_CUR['bal']:,.2f} 元

## 产物清单
- attachments/：附件01~05（任务总账/渠道台账/SKU品类明细/费用库存现金流/预算与阈值规范）
- deliverables/{DELIV_NAME}：9 表（管理层摘要置顶，明细表含真实公式+OOXML缓存值）

## meta 说明（P2）
skill_desc/roles/ability_options 留空；ability=「待领题后按平台技能能力选项勾选（spec-pending）」；ability_pick=[]。

## 生成与验证记录
- python3 -B tmp/gen_data.py 生成全部产物+stats.json
- python3 -B tmp/package_template/build_form_assets.py tmp/spec.json 生成表单资产
- python3 -B tmp/qa_package.py answers/{TID} 目标 0 FAIL/2 WARN
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)

# docs/tasks/<tid>.md
doc_md = f"""---
title: 生成经营分析结论（经营损益分析工作流）
doc_type: task
module: xpert
topic: operating-performance-analysis
status: stable
created: {REPORT_DATE}
updated: {REPORT_DATE}
owner: self
source: ai
---

# docs/tasks/{TID} · 生成经营分析结论（P2）

## 概述
{ENTITY} 2026-10 月度经营损益分析，5渠道/6品类/24SKU 多维拆解+预警+行动建议，
产出 9 表 Excel 工作簿。详见 `answers/{TID}/TASK.md`。

## 关键数字
- 收入 {T_CUR:,.2f} 元（环比{CO['mom_rev']['CUR']*100:.2f}%/同比{CO['yoy_rev']*100:.2f}%/达成{CO['attain']*100:.2f}%）
- 预警 SKU {len(WARN_SKUS)} 个 {WARN_N} 项；小红书环比-19.99% 异常波动
- 毛利桥接环比：量效应{BRIDGE["MOM"]["qty_eff"]:,.2f}元/率效应{BRIDGE["MOM"]["rate_eff"]:,.2f}元；
  归集闭合校验全部闭合

## 产物
- `answers/{TID}/attachments/` ×5、`deliverables/{DELIV_NAME}`、`tmp/`（spec/gen_data/stats+表单资产）
"""
docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
with open(os.path.join(docs_dir, f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(doc_md)

# stats.json
stats = {
    "tid": TID, "entity": ENTITY, "period": PERIOD_CUR,
    "period_mom": PERIOD_MOM, "period_yoy": PERIOD_YOY, "report_date": REPORT_DATE,
    "channels": len(CH_CODES), "categories": len(CAT_CODES), "skus": N_SKU,
    "rev_cur": float(T_CUR), "rev_mom_chg": CO["mom_rev"]["CUR"],
    "rev_yoy_chg": CO["yoy_rev"], "budget_attain": CO["attain"],
    "gm_cur": float(GM_T["CUR"]), "exp_ratio_cur": float(EXP_RATIO_T["CUR"]),
    "net_cur": float(NET_T["CUR"]), "np_margin_cur": float(NP_MARGIN_T["CUR"]),
    "warn_skus": len(WARN_SKUS), "warn_flags": WARN_N,
    "warn_flag_dist": FLAG_DIST,
    "inv_close": float(INV_CLOSE_T), "cf_net_oct": float(CF_CUR["net"]),
    "cf_bal_oct": float(CF_CUR["bal"]),
    "deliverable": DELIV_NAME, "formula_cells": len(expected),
    "assertions": {"closure_all": True, "warn_8sku_15flags": True,
                   "semantic_recheck": True, "formula_cache_verified": True},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

# 禁词扫描（xlsx XML + 全部产出文本）
banned = ["朵芽", "Dooya", "dooya", "乐购优品"]
hits = []
for root_dir in (ATT, DEL):
    for fn in os.listdir(root_dir):
        if fn.endswith(".xlsx"):
            with zipfile.ZipFile(os.path.join(root_dir, fn)) as z:
                for n in z.namelist():
                    if n.endswith(".xml"):
                        t = z.read(n).decode("utf-8", "ignore")
                        for b in banned:
                            if b in t:
                                hits.append((fn, n, b))
for extra in (os.path.join(PKG, "TASK.md"), os.path.join(TMP, "spec.json"),
              os.path.join(TMP, "stats.json"),
              os.path.join(docs_dir, f"{TID}.md")):
    t = open(extra, encoding="utf-8").read()
    for b in banned:
        if b in t:
            hits.append((extra, "-", b))
print("banned-scan hits:", hits)
assert not hits
print("ALL DONE")
