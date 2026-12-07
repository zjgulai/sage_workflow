#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037520256601892 承运商管理工作流 > 分析承运商客诉表现（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-10 承运商客诉表现分析——整合客服工单、平台物流投诉、
      签收评价、破损照片申诉、赔付记录与回访结果，按 6 承运商×5 渠道×4 区域统计
      客诉率/响应时效/结案时长/赔付率/重复投诉率/高风险品类占比，识别服务态度、
      时效延误、破损、少件、签收异常五类根因，输出客诉排名、周趋势与改善优先级。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037520256601892"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 10, 1)
PERIOD_END = date(2026, 10, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 31
REPORT_DATE = date(2026, 11, 5)
REVIEW_DATE = date(2026, 11, 12)

TOTAL_VOLUME = 120000          # 全月发货单量
SLA_RESP_H = 4.0               # 首次响应时效达标阈值（小时）
SLA_CLOSE_H = 72.0             # 结案时长达标阈值（小时）
HIGH_RISK_CATS = {"DAIRY", "FORMULA", "DIAPER"}   # 高风险品类：冷链/高货值/大件破损
CLAIMABLE_ROOTS = {"DLY", "BRK", "MISS"}          # 赔付类根因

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
HRS_FMT = "#,##0.00"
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
# 二、主数据：承运商/渠道/区域/品类/根因/来源/周次
# ============================================================
# 承运商参数：code, 名称, 发货量占比, 本月客诉工单数(精确), 响应均值h, 结案均值h,
#             根因权重{ATT服务态度,DLY时延误,BRK破损,MISS少件,SIGN签收异常},
#             品类权重{DAIRY冷链辅食,FORMULA进口奶粉,DIAPER纸尿裤湿巾,CARE洗护,APPAREL服饰,FEED喂养,MATER孕产},
#             来源权重{KF客服工单,PT平台物流投诉,RV签收评价,PH破损照片申诉,CP赔付记录,CB回访登记},
#             赔付状态权重(已赔付,部分赔付,未赔付) 仅用于赔付类根因,
#             重复投诉概率, 回访(满意,基本满意,不满意)权重, 未回访概率, 签收率
CARRIERS = [
    dict(code="KJ", name="速捷快运", share=0.22, n_complaints=145, resp_mu=2.6, close_mu=30.0,
         root_w={"ATT": .30, "DLY": .16, "BRK": .16, "MISS": .14, "SIGN": .24},
         cat_w=[.030, .062, .088, .160, .140, .240, .280],
         src_w={"KF": .34, "PT": .20, "RV": .20, "PH": .10, "CP": .06, "CB": .10},
         paid_w=(.50, .08, .42), repeat_p=0.05, sat_w=(.55, .30, .15), no_call_p=0.12,
         sign_rate=0.994),
    dict(code="AX", name="安行物流", share=0.18, n_complaints=162, resp_mu=5.0, close_mu=44.0,
         root_w={"ATT": .20, "DLY": .24, "BRK": .20, "MISS": .18, "SIGN": .18},
         cat_w=[.040, .085, .095, .150, .130, .220, .280],
         src_w={"KF": .30, "PT": .26, "RV": .18, "PH": .12, "CP": .07, "CB": .07},
         paid_w=(.54, .10, .36), repeat_p=0.06, sat_w=(.48, .32, .20), no_call_p=0.14,
         sign_rate=0.990),
    dict(code="SD", name="顺达运输", share=0.17, n_complaints=204, resp_mu=6.5, close_mu=62.0,
         root_w={"ATT": .16, "DLY": .28, "BRK": .22, "MISS": .18, "SIGN": .16},
         cat_w=[.050, .095, .115, .140, .120, .205, .275],
         src_w={"KF": .28, "PT": .30, "RV": .16, "PH": .14, "CP": .07, "CB": .05},
         paid_w=(.46, .10, .44), repeat_p=0.11, sat_w=(.42, .30, .28), no_call_p=0.15,
         sign_rate=0.985),
    dict(code="LT", name="绿途物流", share=0.16, n_complaints=221, resp_mu=7.0, close_mu=66.0,
         root_w={"ATT": .24, "DLY": .26, "BRK": .18, "MISS": .16, "SIGN": .16},
         cat_w=[.060, .100, .120, .135, .115, .205, .265],
         src_w={"KF": .26, "PT": .32, "RV": .15, "PH": .13, "CP": .08, "CB": .06},
         paid_w=(.68, .14, .18), repeat_p=0.12, sat_w=(.36, .30, .34), no_call_p=0.16,
         sign_rate=0.980),
    dict(code="HX", name="华迅快递", share=0.15, n_complaints=261, resp_mu=13.5, close_mu=112.0,
         root_w={"ATT": .16, "DLY": .22, "BRK": .30, "MISS": .16, "SIGN": .16},
         cat_w=[.080, .135, .145, .120, .100, .180, .240],
         src_w={"KF": .24, "PT": .34, "RV": .14, "PH": .16, "CP": .07, "CB": .05},
         paid_w=(.55, .15, .30), repeat_p=0.17, sat_w=(.30, .28, .42), no_call_p=0.17,
         sign_rate=0.972),
    dict(code="TX", name="通兴快运", share=0.12, n_complaints=259, resp_mu=22.0, close_mu=155.0,
         root_w={"ATT": .04, "DLY": .36, "BRK": .20, "MISS": .16, "SIGN": .24},
         cat_w=[.090, .155, .175, .115, .095, .160, .210],
         src_w={"KF": .22, "PT": .36, "RV": .13, "PH": .15, "CP": .08, "CB": .06},
         paid_w=(.62, .16, .22), repeat_p=0.24, sat_w=(.24, .26, .50), no_call_p=0.18,
         sign_rate=0.965),
]
CAR_BY_CODE = {c["code"]: c for c in CARRIERS}
CAR_BY_NAME = {c["name"]: c for c in CARRIERS}
CAR_ORDER = [c["code"] for c in CARRIERS]

CHANNELS = [
    ("TM", "天猫旗舰店", 0.30),
    ("JD", "京东POP", 0.28),
    ("PDD", "拼多多", 0.18),
    ("DY", "抖音商城", 0.14),
    ("WEB", "品牌官网商城", 0.10),
]
CH_BY_NAME = {c[1]: c for c in CHANNELS}
# 渠道客诉倾向系数（用于客诉数在格子间分配）
CH_RISK = {"TM": 0.78, "JD": 0.88, "PDD": 1.18, "DY": 1.28, "WEB": 1.02}

REGIONS = [
    ("HD", "华东", 0.38),
    ("HN", "华南", 0.24),
    ("XN", "西南", 0.16),
    ("HB", "华北", 0.22),
]
RG_BY_NAME = {r[1]: r for r in REGIONS}
RG_RISK = {"HD": 0.88, "HN": 1.00, "XN": 1.38, "HB": 1.12}

CATS = [
    ("DAIRY", "冷链辅食", "是"),
    ("FORMULA", "进口奶粉", "是"),
    ("DIAPER", "纸尿裤湿巾", "是"),
    ("CARE", "洗护用品", "否"),
    ("APPAREL", "棉品服饰", "否"),
    ("FEED", "喂养器具", "否"),
    ("MATER", "孕产用品", "否"),
]
CAT_BY_NAME = {c[1]: c for c in CATS}
# 品类索赔基数区间（元，订单货值口径）
CAT_BASE_RANGE = {
    "DAIRY": (Decimal("120"), Decimal("600")),
    "FORMULA": (Decimal("300"), Decimal("1500")),
    "DIAPER": (Decimal("80"), Decimal("450")),
    "CARE": (Decimal("40"), Decimal("220")),
    "APPAREL": (Decimal("50"), Decimal("280")),
    "FEED": (Decimal("30"), Decimal("160")),
    "MATER": (Decimal("60"), Decimal("320")),
}

RCAUSES = [
    ("ATT", "服务态度", "客服/骑手服务态度恶劣、推诿扯皮、沟通不畅引发不满"),
    ("DLY", "时效延误", "派送超时、运输延误、丢件超时未达"),
    ("BRK", "破损", "运输破损、包装损坏、商品受损报废"),
    ("MISS", "少件", "少发漏发、配件缺失、发货数量不符"),
    ("SIGN", "签收异常", "虚假签收、拒收争议、签收信息异常"),
]
RC_BY_NAME = {r[1]: r for r in RCAUSES}
RC_ORDER = [r[0] for r in RCAUSES]

SOURCES = [
    ("KF", "客服工单"),
    ("PT", "平台物流投诉"),
    ("RV", "签收评价"),
    ("PH", "破损照片申诉"),
    ("CP", "赔付记录"),
    ("CB", "回访登记"),
]
SRC_BY_NAME = {s[1]: s for s in SOURCES}
SRC_ORDER = [s[0] for s in SOURCES]

WEEKS = [
    ("W1", date(2026, 10, 1), date(2026, 10, 7), "10-01~10-07"),
    ("W2", date(2026, 10, 8), date(2026, 10, 14), "10-08~10-14"),
    ("W3", date(2026, 10, 15), date(2026, 10, 21), "10-15~10-21"),
    ("W4", date(2026, 10, 22), date(2026, 10, 28), "10-22~10-28"),
    ("W5", date(2026, 10, 29), date(2026, 10, 31), "10-29~10-31"),
]
WK_BY_LABEL = {w[0]: w for w in WEEKS}
WEEK_WEIGHTS = [0.22, 0.20, 0.19, 0.20, 0.19]   # 国庆后 W1 略高

RATIO_FULL = [("0.50", .30), ("0.60", .20), ("0.70", .20), ("0.80", .15), ("1.00", .15)]
RATIO_PART = [("0.20", .20), ("0.30", .30), ("0.35", .20), ("0.40", .30)]

# ============================================================
# 三、发货量生成：6承运商×5渠道×4区域=120格，承运商合计精确
# ============================================================
def largest_remainder(total, weights):
    """weights 非负序列 -> 整数分配，合计恰=total（最大余数法）。"""
    wsum = sum(weights)
    raw = [total * w / wsum for w in weights]
    floors = [int(math.floor(x)) for x in raw]
    rem = total - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return floors


# 每承运商发货量 = share×120000（均为整数）
for c in CARRIERS:
    c["volume"] = int(round(TOTAL_VOLUME * c["share"]))
assert sum(c["volume"] for c in CARRIERS) == TOTAL_VOLUME
assert [c["volume"] for c in CARRIERS] == [26400, 21600, 20400, 19200, 18000, 14400]
assert sum(c["n_complaints"] for c in CARRIERS) == 1252

# 120 格发货量（carrier×channel×region），行/列合计均精确闭合
CELLS = []          # (car, ch_name, rg_name, ship, signed)
for ci, car in enumerate(CARRIERS):
    rng = random.Random(770903 + ci * 7919)
    keys = [(ch[1], rg[1]) for ch in CHANNELS for rg in REGIONS]
    weights = []
    for ch_name, rg_name in keys:
        ch_share = next(c[2] for c in CHANNELS if c[1] == ch_name)
        rg_share = next(r[2] for r in REGIONS if r[1] == rg_name)
        jitter = rng.uniform(0.93, 1.07)
        weights.append(ch_share * rg_share * jitter)
    ships = largest_remainder(car["volume"], weights)
    assert sum(ships) == car["volume"]
    assert min(ships) > 0
    for (ch_name, rg_name), ship in zip(keys, ships):
        signed = max(1, int(math.floor(ship * car["sign_rate"])))
        CELLS.append(dict(car=car["code"], car_name=car["name"],
                          ch=ch_name, rg=rg_name, ship=ship, signed=signed))
assert len(CELLS) == 120
VOL_TOTAL_SHIP = sum(c["ship"] for c in CELLS)
VOL_TOTAL_SIGNED = sum(c["signed"] for c in CELLS)
assert VOL_TOTAL_SHIP == TOTAL_VOLUME
# 渠道/区域维度合计闭合（抽查结构完整性）
assert sum(c["ship"] for c in CELLS if c["ch"] == "天猫旗舰店") > 0

# ============================================================
# 四、客诉工单生成：承运商→格子分配→记录级属性
# ============================================================
def pick_weighted(rng, pairs):
    names = [p[0] for p in pairs]
    ws = [p[1] for p in pairs]
    return rng.choices(names, weights=ws, k=1)[0]


def gamma_hours(rng, mu, lo, hi, step=0.5):
    """右偏时长采样：gamma(shape=3) 量化到 step，夹取 [lo,hi]。"""
    x = rng.gammavariate(3.0, mu / 3.0)
    x = max(lo, min(hi, x))
    return round(int(round(x / step)) * step, 1)


def cat_pairs(car):
    return [(CATS[i][1], car["cat_w"][i]) for i in range(len(CATS))]


def root_pairs(car, ch_code, rg_code):
    """承运商根因权重 × 渠道/区域场景修正后归一化。"""
    w = dict(car["root_w"])
    # 渠道修正：低价渠道态度/少件投诉偏多，内容渠道签收异常偏多
    if ch_code == "PDD":
        w["ATT"] *= 1.30; w["MISS"] *= 1.20; w["DLY"] *= 0.90
    elif ch_code == "DY":
        w["ATT"] *= 1.25; w["SIGN"] *= 1.10
    elif ch_code == "WEB":
        w["SIGN"] *= 1.40; w["ATT"] *= 0.80
    elif ch_code == "JD":
        w["BRK"] *= 1.15; w["DLY"] *= 0.90
    elif ch_code == "TM":
        w["DLY"] *= 0.90; w["SIGN"] *= 1.05
    # 区域修正：西南偏远时效/签收风险高，华南破损（潮湿）偏高
    if rg_code == "XN":
        w["DLY"] *= 1.35; w["SIGN"] *= 1.10
    elif rg_code == "HB":
        w["DLY"] *= 1.20
    elif rg_code == "HN":
        w["BRK"] *= 1.20
    elif rg_code == "HD":
        w["ATT"] *= 1.10
    return [(RC_BY_CODE[k][1], v) for k, v in w.items()]


RC_BY_CODE = {r[0]: r for r in RCAUSES}

# KJ 高风险品类精确工程：145 条中恰 29 条高风险 = 20.000000%（恰压线判例）
# cat_override 必须给品类名称（下游按 CAT_BY_NAME_INV 索引）
HIGH_RISK_NAMES = {c[1] for c in CATS if c[2] == "是"}
assert HIGH_RISK_NAMES == {"冷链辅食", "进口奶粉", "纸尿裤湿巾"}
KJ_HR_COUNT = 29
KJ_HR_CATS = [("冷链辅食", .15), ("进口奶粉", .35), ("纸尿裤湿巾", .50)]
KJ_NONHR_CATS = [("洗护用品", .23), ("棉品服饰", .19), ("喂养器具", .33), ("孕产用品", .25)]


def kj_cat_sequence():
    seq = ([pick_weighted(random.Random(770903 + i), KJ_HR_CATS) for i in range(KJ_HR_COUNT)]
           + [pick_weighted(random.Random(880903 + i), KJ_NONHR_CATS)
              for i in range(145 - KJ_HR_COUNT)])
    random.Random(66001).shuffle(seq)
    return seq


KJ_CAT_SEQ = kj_cat_sequence()
assert sum(1 for c in KJ_CAT_SEQ if c in HIGH_RISK_NAMES) == KJ_HR_COUNT

BASE_NOTE = {
    "ATT": "客服/骑手服务态度引发客诉，已安抚并记录服务问题",
    "DLY": "派送超时或运输延误引发客诉，已核实物流节点",
    "BRK": "商品运输破损引发客诉，已收集破损影像证据",
    "MISS": "发货少件/漏发引发客诉，已核对拣货与发货记录",
    "SIGN": "签收异常（虚假签收/拒收争议）引发客诉，已调取签收凭证",
}


def excel_round2(base, ratio):
    """模拟 Excel：double 乘法后 ROUND(...,2)（正数半进位）。"""
    prod = float(base) * float(ratio)
    return Decimal(math.floor(prod * 100 + 0.5)) / Decimal(100)


def amount_consistent(base, ratio):
    """Decimal HALF_UP 与 Excel double 路径结果必须一致（防 .xx5 浮点翻转）。"""
    dec_amt = q2(D(base) * D(ratio))
    xl_amt = excel_round2(base, ratio)
    return dec_amt == xl_amt, dec_amt


def find_rounding_case(cat_name):
    """找 索赔基数×赔付比例 = x.xx5（第3位小数=5）的判例，且 Excel 路径一致。"""
    lo, hi = CAT_BASE_RANGE[cat_name]
    ratios = [D(r) for r, _ in RATIO_FULL] + [D(r) for r, _ in RATIO_PART]
    cents_lo = int(lo * 100)
    cents_hi = int(hi * 100)
    for ratio in ratios:
        for cents in range(cents_lo, cents_hi + 1, 5):   # step 0.05 元足够覆盖
            base = Decimal(cents) / Decimal(100)
            prod = base * ratio
            p3 = prod.quantize(Decimal("0.001"))
            if p3 != prod:
                continue
            if p3.as_tuple().exponent != -3 or p3.as_tuple().digits[-1] != 5:
                continue
            ok, amt = amount_consistent(base, ratio)
            if ok:
                return base, ratio, amt
    return None


def gen_one_record(car, ch_name, ch_code, rg_name, rg_code, seq_hint, cat_override=None,
                   rounding_case=False):
    rng = random.Random(770903000 + seq_hint * 37 + CAR_ORDER.index(car["code"]) * 1009)
    # 提交日期：按周权重抽周、周内均匀抽日
    wk = rng.choices(range(5), weights=WEEK_WEIGHTS, k=1)[0]
    wk_code, d0, d1, _ = WEEKS[wk]
    span = (d1 - d0).days + 1
    dt = d0 + timedelta(days=rng.randrange(span))
    src = pick_weighted(rng, [(s[1], car["src_w"][s[0]]) for s in SOURCES])
    root = pick_weighted(rng, root_pairs(car, ch_code, rg_code))
    if cat_override is not None:
        cat = cat_override
    elif car["code"] == "KJ":
        cat = KJ_CAT_SEQ[seq_hint % len(KJ_CAT_SEQ)] if seq_hint < 145 else pick_weighted(rng, cat_pairs(car))
    else:
        cat = pick_weighted(rng, cat_pairs(car))
    hr_flag = "是" if cat in HIGH_RISK_NAMES else "否"
    resp_h = gamma_hours(rng, car["resp_mu"], 0.5, 96.0)
    close_h = gamma_hours(rng, car["close_mu"], 2.0, 360.0)
    # 赔付：赔付类根因才可能赔付；非赔付类一律无需赔付
    claimable = RC_BY_CODE_INV[root][0] in CLAIMABLE_ROOTS
    if claimable:
        st = rng.choices(["已赔付", "部分赔付", "未赔付"], weights=car["paid_w"], k=1)[0]
    else:
        st = "无需赔付"
    # 索赔基数
    lo, hi = CAT_BASE_RANGE[CAT_BY_NAME_INV[cat][0]]
    base = q2(D(rng.uniform(float(lo), float(hi))))
    # 赔付比例与金额
    if st == "已赔付":
        ratio = D(pick_weighted(rng, [(r, w) for r, w in RATIO_FULL]))
    elif st == "部分赔付":
        ratio = D(pick_weighted(rng, [(r, w) for r, w in RATIO_PART]))
    else:
        ratio = Decimal("0")
    amount = Decimal("0.00")
    if ratio > 0:
        # 保证 Decimal 与 Excel double 两条舍入路径一致
        for _try in range(60):
            ok, amt = amount_consistent(base, ratio)
            if ok:
                amount = amt
                break
            # 微调基数重试
            base = q2(base + Decimal(rng.choice(["-0.05", "0.05", "-0.10", "0.10"])))
        else:
            raise AssertionError(f"赔付金额舍入路径无法一致: {base}x{ratio}")
    # ROUND_HALF_UP 判例注入
    note_extra = ""
    if rounding_case:
        sol = find_rounding_case(CAT_BY_NAME_INV[cat][0])
        assert sol is not None
        base, ratio, amount = sol
        st = "已赔付" if ratio >= D("0.5") else "部分赔付"
        note_extra = "；赔付金额基数×比例产生0.005舍入边界，按ROUND_HALF_UP处理"
    # 重复投诉
    repeat = "是" if rng.random() < car["repeat_p"] else "否"
    # 回访结果
    if rng.random() < car["no_call_p"]:
        visit = "未回访"
    else:
        visit = pick_weighted(rng, [("满意", car["sat_w"][0]), ("基本满意", car["sat_w"][1]),
                                    ("不满意", car["sat_w"][2])])
        if repeat == "是" or (st == "未赔付"):
            # 重复投诉/未赔付拉低满意度
            if visit == "满意" and rng.random() < 0.5:
                visit = "基本满意"
            elif visit == "基本满意" and rng.random() < 0.4:
                visit = "不满意"
    note = f"{src}反馈{RC_BY_CODE_INV[root][1]}类问题，{CAT_BY_NAME_INV[cat][1]}品类，{note_extra or BASE_NOTE[RC_BY_CODE_INV[root][0]]}"
    if repeat == "是":
        note += "；同一订单30天内再次发起投诉"
    return dict(
        seq_hint=seq_hint, source=src, channel=ch_name, carrier=car["name"], region=rg_name,
        cat=cat, hr=hr_flag, root=root, date=dt, week=wk_code,
        resp_h=resp_h, close_h=close_h, base=base, ratio=ratio, amount=amount,
        status=st, repeat=repeat, visit=visit, note=note,
    )


RC_BY_CODE_INV = {v[1]: v for v in RCAUSES}
CAT_BY_NAME_INV = {v[1]: v for v in CATS}

# 客诉数在承运商 20 格间分配（∝格发货量×渠道/区域风险系数）
cell_counts = {}
for car in CARRIERS:
    cells = [c for c in CELLS if c["car"] == car["code"]]
    rng = random.Random(550000 + CAR_ORDER.index(car["code"]))
    weights = []
    for c in cells:
        ch_code = CH_BY_NAME[c["ch"]][0]
        rg_code = RG_BY_NAME[c["rg"]][0]
        weights.append(c["ship"] * CH_RISK[ch_code] * RG_RISK[rg_code] * rng.uniform(0.9, 1.1))
    counts = largest_remainder(car["n_complaints"], weights)
    cell_counts[car["code"]] = {(c["ch"], c["rg"]): n for c, n in zip(cells, counts)}
    assert sum(counts) == car["n_complaints"]

# 生成全部工单（KJ 高风险精确工程在 cat_override 层处理）
records = []
_kj_seq = 0
_rounding_done = False
for car in CARRIERS:
    is_round_carrier = car["code"] == "HX" and not _rounding_done
    for (ch_name, rg_name), cnt in sorted(cell_counts[car["code"]].items()):
        ch_code = CH_BY_NAME[ch_name][0]
        rg_code = RG_BY_NAME[rg_name][0]
        for _ in range(cnt):
            global_seq = len(records)
            cat_override = None
            if car["code"] == "KJ":
                cat_override = KJ_CAT_SEQ[_kj_seq % len(KJ_CAT_SEQ)]
                _kj_seq += 1
            is_rc = is_round_carrier and records and not _rounding_done
            rec = gen_one_record(car, ch_name, ch_code, rg_name, rg_code, global_seq,
                                 cat_override=cat_override, rounding_case=False)
            if is_rc and rec["status"] == "已赔付" and rec["cat"] == "进口奶粉":
                rec = gen_one_record(car, ch_name, ch_code, rg_name, rg_code, global_seq + 999983,
                                     cat_override="进口奶粉", rounding_case=True)
                _rounding_done = True
            records.append(rec)
_kj_used = sum(1 for r in records if r["carrier"] == "速捷快运")
assert _kj_used == 145
assert _rounding_done, "ROUND_HALF_UP 判例未注入"

# 全局重编号：按提交日期→承运商→seq_hint 排序
CAR_SORT = {c["code"]: i for i, c in enumerate(CARRIERS)}
records.sort(key=lambda r: (r["date"], CAR_SORT[CAR_BY_NAME[r["carrier"]]["code"]], r["seq_hint"]))
N_RECORDS = len(records)
assert N_RECORDS == 1252
for i, r in enumerate(records, 1):
    r["rid"] = f"TK-{i:04d}"
    r["seq"] = i

# 边界判例核验：期间首末日必有记录
assert min(r["date"] for r in records) == PERIOD_START
assert max(r["date"] for r in records) == PERIOD_END
rc_case = [r for r in records if "0.005舍入边界" in r["note"]]
assert len(rc_case) == 1
ROUNDING_REC = rc_case[0]
# 校验判例记录：基数×比例 的 Decimal 结果第3位小数=5 且金额=ROUND_HALF_UP
_p = ROUNDING_REC["base"] * ROUNDING_REC["ratio"]
_p3 = _p.quantize(Decimal("0.001"))
assert _p3 == _p and _p3.as_tuple().digits[-1] == 5
assert ROUNDING_REC["amount"] == q2(_p)

# KJ 高风险恰压线核验
kj_recs = [r for r in records if r["carrier"] == "速捷快运"]
kj_hr = sum(1 for r in kj_recs if r["hr"] == "是")
assert kj_hr == KJ_HR_COUNT == 29
assert Decimal(kj_hr) / Decimal(len(kj_recs)) == Decimal("0.2")

# ============================================================
# 五、多维聚合（承运商/渠道/区域/根因/品类/周次/格子）
# ============================================================
def agg_records(recs):
    n = len(recs)
    if n == 0:
        return dict(count=0, ship=0, signed=0, resp_sum=Decimal("0"), close_sum=Decimal("0"),
                    resp_avg=0.0, close_avg=0.0, resp_pass=0, close_pass=0,
                    paid=0, pay_rate=0.0, amt_total=Decimal("0.00"),
                    rep=0, rep_rate=0.0, hr=0, hr_rate=0.0,
                    visited=0, sat=0, sat_rate=0.0)
    resp_sum = sum(D(r["resp_h"]) for r in recs)
    close_sum = sum(D(r["close_h"]) for r in recs)
    paid = sum(1 for r in recs if r["amount"] > 0)
    amt_total = q2(sum(r["amount"] for r in recs))
    rep = sum(1 for r in recs if r["repeat"] == "是")
    hr = sum(1 for r in recs if r["hr"] == "是")
    visited = sum(1 for r in recs if r["visit"] != "未回访")
    sat = sum(1 for r in recs if r["visit"] in ("满意", "基本满意"))
    return dict(
        count=n,
        resp_sum=resp_sum, close_sum=close_sum,
        resp_avg=float(resp_sum / n), close_avg=float(close_sum / n),
        resp_pass=sum(1 for r in recs if D(r["resp_h"]) <= D(SLA_RESP_H)),
        close_pass=sum(1 for r in recs if D(r["close_h"]) <= D(SLA_CLOSE_H)),
        paid=paid, pay_rate=pct6_ratio(paid, n), amt_total=amt_total,
        rep=rep, rep_rate=pct6_ratio(rep, n), hr=hr, hr_rate=pct6_ratio(hr, n),
        visited=visited, sat=sat, sat_rate=pct6_ratio(sat, visited) if visited else 0.0,
    )


# 发货量索引
vol_by_car = {c["code"]: sum(x["ship"] for x in CELLS if x["car"] == c["code"]) for c in CARRIERS}
vol_by_ch = {c[1]: sum(x["ship"] for x in CELLS if x["ch"] == c[1]) for c in CHANNELS}
vol_by_rg = {r[1]: sum(x["ship"] for x in CELLS if x["rg"] == r[1]) for r in REGIONS}
vol_signed_by_car = {c["code"]: sum(x["signed"] for x in CELLS if x["car"] == c["code"]) for c in CARRIERS}

car_agg = {}
for c in CARRIERS:
    recs = [r for r in records if r["carrier"] == c["name"]]
    a = agg_records(recs)
    a["ship"] = vol_by_car[c["code"]]
    a["signed"] = vol_signed_by_car[c["code"]]
    a["rate"] = pct6_ratio(a["count"], a["ship"])
    car_agg[c["code"]] = a

ch_agg = {}
for c in CHANNELS:
    recs = [r for r in records if r["channel"] == c[1]]
    a = agg_records(recs)
    a["ship"] = vol_by_ch[c[1]]
    a["rate"] = pct6_ratio(a["count"], a["ship"])
    ch_agg[c[1]] = a

rg_agg = {}
for rg in REGIONS:
    recs = [r for r in records if r["region"] == rg[1]]
    a = agg_records(recs)
    a["ship"] = vol_by_rg[rg[1]]
    a["rate"] = pct6_ratio(a["count"], a["ship"])
    rg_agg[rg[1]] = a

rc_agg = {}
for rc in RCAUSES:
    recs = [r for r in records if r["root"] == rc[1]]
    a = agg_records(recs)
    a["share"] = pct6_ratio(a["count"], N_RECORDS)
    rc_agg[rc[1]] = a

cat_agg = {}
for ct in CATS:
    recs = [r for r in records if r["cat"] == ct[1]]
    a = agg_records(recs)
    a["share"] = pct6_ratio(a["count"], N_RECORDS)
    cat_agg[ct[1]] = a

src_agg = {}
for s in SOURCES:
    recs = [r for r in records if r["source"] == s[1]]
    a = agg_records(recs)
    a["share"] = pct6_ratio(a["count"], N_RECORDS)
    src_agg[s[1]] = a

wk_agg = {}
for w in WEEKS:
    recs = [r for r in records if r["week"] == w[0]]
    a = agg_records(recs)
    a["share"] = pct6_ratio(a["count"], N_RECORDS)
    wk_agg[w[0]] = a

# 承运商×渠道×区域 120 格客诉聚合
cell_agg = {}
for c in CELLS:
    key = (c["car"], c["ch"], c["rg"])
    recs = [r for r in records
            if r["carrier"] == c["car_name"] and r["channel"] == c["ch"] and r["region"] == c["rg"]]
    a = agg_records(recs)
    a["ship"] = c["ship"]
    a["signed"] = c["signed"]
    a["rate"] = pct6_ratio(a["count"], a["ship"])
    cell_agg[key] = a

# 承运商×周次矩阵
cw_agg = {}
for c in CARRIERS:
    for w in WEEKS:
        recs = [r for r in records if r["carrier"] == c["name"] and r["week"] == w[0]]
        cw_agg[(c["code"], w[0])] = agg_records(recs)

TOTAL_AGG = agg_records(records)
TOTAL_AGG["ship"] = TOTAL_VOLUME
TOTAL_AGG["rate"] = pct6_ratio(N_RECORDS, TOTAL_VOLUME)

# ============================================================
# 六、评分模型（与交付物公式逐条对应）
#   客诉率35 + 响应时效20 + 结案时长20 + 赔付率10 + 重复投诉率10 + 高风险占比5 = 100
#   判定：>=80优秀 / >=65良好 / >=50预警 / <50高风险
#   优先级：<50→P0立即整改 / <65→P1限期整改 / <80→P2持续跟踪 / >=80→P3正常维护
#   恰压线口径：指标恰等于阈值归入该阈值档位（<= 判高档）
# ============================================================
def score_parts(m):
    rate, resp, close, pay, rep, hr = m["rate"], m["resp_avg"], m["close_avg"], \
        m["pay_rate"], m["rep_rate"], m["hr_rate"]
    s1 = 35 if rate <= 0.006 else 28 if rate <= 0.008 else 21 if rate <= 0.010 \
        else 14 if rate <= 0.012 else 7
    s2 = 20 if resp <= 2 else 16 if resp <= 4 else 10 if resp <= 8 else 5 if resp <= 16 else 0
    s3 = 20 if close <= 24 else 16 if close <= 48 else 10 if close <= 72 \
        else 5 if close <= 120 else 0
    s4 = 10 if pay <= 0.35 else 8 if pay <= 0.45 else 5 if pay <= 0.55 else 0
    s5 = 10 if rep <= 0.08 else 8 if rep <= 0.14 else 5 if rep <= 0.20 else 0
    s6 = 5 if hr <= 0.20 else 4 if hr <= 0.30 else 2 if hr <= 0.40 else 0
    return s1, s2, s3, s4, s5, s6


def verdict(score):
    return "优秀" if score >= 80 else "良好" if score >= 65 else "预警" if score >= 50 else "高风险"


def priority(score):
    return "P0-立即整改" if score < 50 else "P1-限期整改" if score < 65 \
        else "P2-持续跟踪" if score < 80 else "P3-正常维护"


car_score = {}
for c in CARRIERS:
    a = car_agg[c["code"]]
    parts = score_parts(a)
    total = sum(parts)
    car_score[c["code"]] = dict(parts=parts, total=total,
                                verdict=verdict(total), priority=priority(total))
# 排名：客诉率降序（1=最高）、综合评分升序（1=最低分）
_rate_sorted = sorted(CAR_ORDER, key=lambda k: -car_agg[k]["rate"])
_score_sorted = sorted(CAR_ORDER, key=lambda k: car_score[k]["total"])
for i, k in enumerate(_rate_sorted, 1):
    car_score[k]["rate_rank"] = i
for i, k in enumerate(_score_sorted, 1):
    car_score[k]["score_rank"] = i

print("carrier metrics:")
for c in CARRIERS:
    k = c["code"]
    a, s = car_agg[k], car_score[k]
    print(f"  {k} {c['name']}: n={a['count']} ship={a['ship']} rate={a['rate']:.6f} "
          f"resp={a['resp_avg']:.2f} close={a['close_avg']:.2f} pay={a['pay_rate']:.6f} "
          f"rep={a['rep_rate']:.6f} hr={a['hr_rate']:.6f} score={s['total']} "
          f"{s['verdict']}/{s['priority']} rr={s['rate_rank']} sr={s['score_rank']}")

# 边界安全核验：除工程判例外，评分输入不得落在阈值 ±5e-7 内（避免双路径歧义）
BOUNDARY_TOL = 5e-7
for c in CARRIERS:
    k = c["code"]
    a = car_agg[k]
    engineered = {("rate", 0.010) if k == "SD" else None,
                  ("hr_rate", 0.20) if k == "KJ" else None} - {None}
    checks = [("rate", a["rate"], [0.006, 0.008, 0.010, 0.012]),
              ("resp_avg", a["resp_avg"], [2, 4, 8, 16]),
              ("close_avg", a["close_avg"], [24, 48, 72, 120]),
              ("pay_rate", a["pay_rate"], [0.35, 0.45, 0.55]),
              ("rep_rate", a["rep_rate"], [0.08, 0.14, 0.20]),
              ("hr_rate", a["hr_rate"], [0.20, 0.30, 0.40])]
    for name, val, ths in checks:
        for t in ths:
            if abs(val - t) < BOUNDARY_TOL and (name, round(t, 6)) not in engineered:
                raise AssertionError(f"{k} {name}={val} 意外压线阈值{t}")

# 闭合断言：各层合计必须等于全量
assert sum(a["count"] for a in car_agg.values()) == N_RECORDS
assert sum(a["count"] for a in ch_agg.values()) == N_RECORDS
assert sum(a["count"] for a in rg_agg.values()) == N_RECORDS
assert sum(a["count"] for a in rc_agg.values()) == N_RECORDS
assert sum(a["count"] for a in cat_agg.values()) == N_RECORDS
assert sum(a["count"] for a in src_agg.values()) == N_RECORDS
assert sum(a["count"] for a in wk_agg.values()) == N_RECORDS
assert sum(a["count"] for a in cell_agg.values()) == N_RECORDS
assert q2(sum(a["amt_total"] for a in car_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in ch_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in rg_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in rc_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in cat_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in wk_agg.values())) == TOTAL_AGG["amt_total"]
assert q2(sum(a["amt_total"] for a in cell_agg.values())) == TOTAL_AGG["amt_total"]
assert sum(a["resp_sum"] for a in car_agg.values()) == TOTAL_AGG["resp_sum"]
assert sum(a["close_sum"] for a in car_agg.values()) == TOTAL_AGG["close_sum"]
assert sum(a["count"] for a in cw_agg.values()) == N_RECORDS

print("records:", N_RECORDS, "| complaints rate:", TOTAL_AGG["rate"],
      "| paid amount:", TOTAL_AGG["amt_total"], "| paid:", TOTAL_AGG["paid"])
print("weeks:", {w[0]: wk_agg[w[0]]["count"] for w in WEEKS})
print("roots:", {k: (v["count"], v["share"]) for k, v in rc_agg.items()})
print("cats:", {k: (v["count"], v["share"], v["hr"]) for k, v in cat_agg.items()})

# ============================================================
# 七、附件01 承运商客诉分析任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "承运商清单"
car_rows = []
for c in CARRIERS:
    car_rows.append([c["code"], c["name"], f"{int(c['share']*100)}%",
                     c["volume"], "华东/华南/西南/华北全覆盖", "纳入本月客诉分析"])
write_table(ws, 1, ["承运商编码", "承运商名称", "发货量占比", "本月发货单量", "覆盖区域", "纳入状态"],
            car_rows, fmts={4: INT_FMT}, widths=[12, 14, 12, 14, 26, 12],
            title=f"{ENTITY} · 附件01 承运商客诉分析承运商清单（{len(CARRIERS)}家）",
            notes=[f"口径：统计期{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天；"
                   "发货量为本月平台签约口径出库单量，全部承运商台账已归集完毕待分析。"])
ws2 = wb.create_sheet("核算任务")
task_rows = [
    ["统计期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，含首尾）",
     "客诉工单数", f"{N_RECORDS}条（6承运商×5渠道×4区域归集）"],
    ["分析维度", "6家承运商 × 5个销售渠道 × 4个目的区域 × 7个品类 × 5类根因 × 6类来源",
     "发货格数", "6×5×4=120个承运商×渠道×区域发货单元格"],
    ["数据来源", "客服工单/平台物流投诉/签收评价/破损照片申诉/赔付记录/回访登记 六源整合",
     "分析基准日", REPORT_DATE.isoformat()],
    ["复核节点", f"渠道自查{date(2026,11,1).isoformat()}→区域复核{date(2026,11,3).isoformat()}→供应链部终审{REPORT_DATE.isoformat()}",
     "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "供应链物流服务组牵头，客服运营中心与财务共享中心协同复核",
     "归集要求", "工单→承运商→渠道→区域→根因→品类→周次→格子多级闭合，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 72, 14, 50],
            title=f"{ENTITY} · 附件01 承运商客诉表现分析任务总账",
            notes=["口径：本附件只提供分析范围与任务安排；客诉分类与指标口径见附件02，"
                   "工单明细见附件03，发货签收台账见附件04，归集与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_承运商客诉分析任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 客诉分类与指标口径规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "根因分类定义"
rc_rows = [[r[1], r[0], r[2]] for r in RCAUSES]
write_table(ws, 1, ["根因类型", "根因编码", "类型定义与典型场景"], rc_rows,
            widths=[12, 10, 80],
            title=f"{ENTITY} · 附件02 五类客诉根因定义",
            notes=["口径：每条客诉工单按主要争议点归入唯一根因类型；赔付类根因=时效延误/破损/少件，"
                   "非赔付类根因=服务态度/签收异常。"])
ws2 = wb.create_sheet("指标口径")
metric_rows = [
    ["客诉率", "客诉工单数 ÷ 该维度本月发货单量，保留6位小数；分母为发货（出库）口径"],
    ["平均响应时效", "首次响应时长（小时）算术平均值=Σ响应时长÷工单数，保留2位小数"],
    ["平均结案时长", "结案时长（小时）算术平均值=Σ结案时长÷工单数，保留2位小数"],
    ["赔付率", "赔付金额>0的工单数 ÷ 客诉工单数，保留6位小数（发生赔付占比口径）"],
    ["重复投诉率", "重复投诉标记=是的工单数 ÷ 客诉工单数，保留6位小数"],
    ["高风险品类占比", "高风险品类标记=是的工单数 ÷ 客诉工单数，保留6位小数"],
    ["回访满意率", "回访结果∈{满意,基本满意}的工单数 ÷ 已回访工单数（未回访不计分母）"],
    ["客诉占比", "各维度工单数 ÷ 全部客诉工单数，保留6位小数"],
    ["赔付金额", "索赔基数×赔付比例，ROUND_HALF_UP保留2位（元）；比例=0即未赔付"],
]
write_table(ws2, 1, ["指标", "计算口径"], metric_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 客诉核心指标计算口径")
ws3 = wb.create_sheet("评分与判定")
score_rows = [
    ["客诉率得分(35)", "≤0.60%→35；≤0.80%→28；≤1.00%→21；≤1.20%→14；>1.20%→7"],
    ["响应时效得分(20)", "平均响应≤2h→20；≤4h→16；≤8h→10；≤16h→5；>16h→0"],
    ["结案时长得分(20)", "平均结案≤24h→20；≤48h→16；≤72h→10；≤120h→5；>120h→0"],
    ["赔付率得分(10)", "≤35%→10；≤45%→8；≤55%→5；>55%→0"],
    ["重复投诉率得分(10)", "≤8%→10；≤14%→8；≤20%→5；>20%→0"],
    ["高风险占比得分(5)", "≤20%→5；≤30%→4；≤40%→2；>40%→0"],
    ["综合评分", "六项得分合计，满分100；指标恰等于阈值归入该阈值档位（<=判高档）"],
    ["判定等级", "≥80优秀；65~79良好；50~64预警；<50高风险"],
    ["改善优先级", "评分<50→P0立即整改；<65→P1限期整改(30天)；<80→P2持续跟踪；≥80→P3正常维护"],
    ["响应SLA", f"首次响应时长≤{SLA_RESP_H:.0f}小时判达标，否则判超时"],
    ["结案SLA", f"结案时长≤{SLA_CLOSE_H:.0f}小时判达标，否则判超期"],
    ["赔付状态口径", "已赔付=比例≥0.50；部分赔付=0<比例<0.50；未赔付=赔付类根因但比例=0；无需赔付=非赔付类根因"],
    ["高风险品类", "冷链辅食、进口奶粉、纸尿裤湿巾（温控敏感/高货值/大件破损高发）"],
]
write_table(ws3, 1, ["规则项", "阈值与口径"], score_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件02 承运商综合评分与判定规则",
            notes=["口径：评分只用客诉率/响应/结案/赔付率/重复投诉率/高风险占比六项；"
                   "恰压线判例按<=阈值归入较高档位。"])
wb.save(os.path.join(ATT, "附件02_客诉分类与指标口径规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 客诉工单与赔付明细台账（1252行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客诉工单明细"
rows = []
for r in records:
    rows.append([r["rid"], r["source"], r["channel"], r["carrier"], r["region"],
                 r["cat"], r["hr"], r["root"], r["date"], r["week"],
                 r["resp_h"], r["close_h"], r["base"], r["ratio"], r["amount"],
                 r["status"], r["repeat"], r["visit"], r["note"]])
write_table(ws, 1,
            ["工单号", "客诉来源", "渠道", "承运商", "目的区域", "品类", "高风险品类",
             "根因类型", "提交日期", "周次", "响应时长小时", "结案时长小时",
             "索赔基数元", "赔付比例", "赔付金额元", "赔付状态", "重复投诉", "回访结果", "工单说明"],
            rows,
            fmts={9: DATE_FMT, 11: HRS_FMT, 12: HRS_FMT, 13: NUM2_FMT, 14: PCT2_FMT,
                  15: NUM2_FMT},
            widths=[10, 14, 14, 12, 10, 12, 11, 10, 12, 7, 12, 12, 12, 10, 12, 11, 10, 10, 52],
            title=f"{ENTITY} · 附件03 客诉工单与赔付明细台账（{N_RECORDS}条，{PERIOD_DAYS}天）",
            notes=["口径：响应/结案时长为系统登记值（小时）；赔付金额=索赔基数×赔付比例"
                   "（ROUND_HALF_UP）；赔付比例=0表示未赔付或无需赔付；本表不直接给出客诉率等汇总指标。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["工单号", "全局唯一编号TK-0001起，按提交日期排序"],
    ["客诉来源", "客服工单/平台物流投诉/签收评价/破损照片申诉/赔付记录/回访登记六源之一"],
    ["高风险品类", "是=冷链辅食/进口奶粉/纸尿裤湿巾；否=其余四类"],
    ["根因类型", "服务态度/时效延误/破损/少件/签收异常五类之一，以主要争议点认定"],
    ["周次", "W1=10-01~07，W2=10-08~14，W3=10-15~21，W4=10-22~28，W5=10-29~31"],
    ["响应时长小时", "客服首次响应时长，系统登记值"],
    ["结案时长小时", "工单提交至结案时长，系统登记值"],
    ["索赔基数元", "订单货值口径的可赔基数（元）"],
    ["赔付比例", "实际核定赔付占索赔基数比例；0=未赔付"],
    ["赔付金额元", "索赔基数×赔付比例，ROUND_HALF_UP保留2位"],
    ["赔付状态", "已赔付(比例≥0.50)/部分赔付(0<比例<0.50)/未赔付/无需赔付"],
    ["重复投诉", "同一订单30天内再次发起投诉标记为是"],
    ["回访结果", "满意/基本满意/不满意/未回访"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 客诉明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_客诉工单与赔付明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 渠道区域发货签收台账（120格事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "发货签收台账"
vol_rows = []
for c in CELLS:
    vol_rows.append([c["car"], c["car_name"], c["ch"], CH_BY_NAME[c["ch"]][1],
                     c["rg"], RG_BY_NAME[c["rg"]][1], c["ship"], c["signed"]])
write_table(ws, 1, ["承运商编码", "承运商", "渠道编码", "渠道", "区域编码", "区域",
                    "发货单量", "签收单量"], vol_rows,
            fmts={7: INT_FMT, 8: INT_FMT},
            widths=[12, 12, 10, 16, 10, 8, 12, 12],
            title=f"{ENTITY} · 附件04 渠道区域发货签收台账（6承运商×5渠道×4区域=120格）",
            notes=["口径：发货单量为平台签约口径出库单量（客诉率分母）；签收单量为妥投签收数；"
                   "120格行合计=全月发货总量，本表为客诉率计算的唯一分母来源。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["发货单量", "该承运商在该渠道发往该区域的本月出库单量（单）"],
    ["签收单量", "该单元格本月妥投签收单量（单），供签收率参考"],
    ["承运商", "6家签约承运商之一，编码与附件01清单一致"],
    ["渠道", "天猫旗舰店/京东POP/拼多多/抖音商城/品牌官网商城五渠道之一"],
    ["区域", "目的地区域：华东/华南/西南/华北"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 发货签收台账字段口径")
wb.save(os.path.join(ATT, "附件04_渠道区域发货签收台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 客诉归集与异常判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条客诉工单（附件03），字段级原始事实"],
    ["L2 承运商层", f"{len(CARRIERS)}家承运商汇总：工单数/发货量/客诉率/六项指标"],
    ["L3 渠道层", f"{len(CHANNELS)}个渠道汇总：同上指标，客诉率分母为渠道发货量"],
    ["L4 区域层", f"{len(REGIONS)}个区域汇总：同上指标，客诉率分母为区域发货量"],
    ["L5 根因层", f"{len(RCAUSES)}类根因汇总：工单数/占比/响应/结案/赔付/重复/高风险"],
    ["L6 品类层", f"{len(CATS)}个品类汇总：工单数/占比/高风险标记/赔付与时效指标"],
    ["L7 周次层", "W1~W5五周汇总：工单数/赔付金额/响应结案合计，支撑趋势分析"],
    ["L8 格子层", f"{len(CARRIERS)}×{len(CHANNELS)}×{len(REGIONS)}={len(CELLS)}个交叉格：工单数/客诉率/时效/赔付"],
    ["L9 全量层", "全部指标必须与L1~L8各层合计一致，差异=0"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 客诉归集层级规范（九级归集）",
            notes=["口径：每级汇总的工单数/赔付金额/响应时长合计/结案时长合计必须与相邻层级闭合，"
                   "差异=0.00（金额）或=0（计数/时长合计按0.01容差）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细工单数=承运商合计=渠道合计=区域合计=根因合计=品类合计=周次合计=格子合计"],
    ["金额闭合", "明细赔付金额合计=各层级赔付金额合计，差异=0.00元"],
    ["时长闭合", "响应时长合计、结案时长合计在各层级一致（0.01h容差）"],
    ["发货量闭合", "格子发货量合计=承运商合计=渠道合计=区域合计=全月发货总量"],
    ["差异判定", "任一层级差异超容差即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额0.005元（ROUND_HALF_UP后必须为0.00）；时长0.01小时；计数为整数须精确相等"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("异常判定与整改")
ex_rows = [
    ["客诉率", "承运商客诉率>1.20%判高投诉承运商；0.80%~1.20%判关注；≤0.80%判正常（恰压线按档位规则）",
     "高投诉承运商启动服务整改并限制新增业务量；关注承运商月度复查"],
    ["响应时效", "平均首次响应>16h判响应严重不达标；>8h判不达标", "约谈客服接口人，增配夜间值守"],
    ["结案时长", "平均结案>120h判结案严重超期；>72h判超期", "压缩结案环节，超期工单逐单督办"],
    ["赔付率", "赔付率>55%判赔付压力过高", "排查高赔付根因（破损/少件），调整包装与拣货规范"],
    ["重复投诉率", "重复投诉率>20%判重复投诉突出", "对重复投诉订单专项回访，定位未解决根因"],
    ["高风险品类", "高风险品类占比>40%判结构性风险", "冷链/奶粉/纸尿裤专项包装与温控排查"],
    ["格子突增", "格子客诉率>2.000000%判高投诉单元格", "定位该承运商×渠道×区域的履约断点"],
    ["归集闭合", "任一层级差异超容差", "退回渠道核对原始工单，修正后重新归集"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[16, 72, 60],
            title=f"{ENTITY} · 附件05 客诉异常判定阈值与整改建议分类",
            notes=["口径：恰压线按附件02档位规则（<=阈值归入较高档）；格子客诉率=格工单数÷格发货量。"])
wb.save(os.path.join(ATT, "附件05_客诉归集与异常判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：承运商客诉表现分析底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "客诉分析结论总览"
ws_det = wb.create_sheet("客诉工单明细归集")
ws_vol = wb.create_sheet("渠道区域发货量")
ws_crs = wb.create_sheet("承运商渠道区域交叉")
ws_car = wb.create_sheet("承运商客诉排名")
ws_ch = wb.create_sheet("渠道区域客诉分析")
ws_rc = wb.create_sheet("客诉根因品类分析")
ws_tr = wb.create_sheet("客诉趋势分析")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("客诉分析报告与建议")

DET = "'客诉工单明细归集'"
VOL = "'渠道区域发货量'"
CRS = "'承运商渠道区域交叉'"
CAR = "'承运商客诉排名'"
CHA = "'渠道区域客诉分析'"
RCP = "'客诉根因品类分析'"
TRD = "'客诉趋势分析'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..1255
V_FIRST, V_LAST = 4, 4 + len(CELLS) - 1                   # 4..123
X_FIRST, X_LAST = 4, 4 + len(CELLS) - 1                   # 4..123
C_FIRST, C_LAST = 4, 4 + len(CARRIERS) - 1                # 4..9
R_DET = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 客诉工单明细归集 ----
det_head = ["工单号", "客诉来源", "渠道", "承运商", "目的区域", "品类", "高风险品类",
            "根因类型", "提交日期", "周次", "响应时长小时", "结案时长小时",
            "索赔基数元", "赔付比例", "赔付金额元", "赔付状态", "重复投诉", "回访结果",
            "工单说明", "赔付金额复核", "响应时效判定", "结案时长判定"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 客诉工单明细归集（{N_RECORDS}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(records, D_FIRST):
    vals = [
        r["rid"], r["source"], r["channel"], r["carrier"], r["region"], r["cat"], r["hr"],
        r["root"], r["date"], r["week"], r["resp_h"], r["close_h"], r["base"], r["ratio"],
        r["amount"], r["status"], r["repeat"], r["visit"], r["note"],
        (f"=ROUND(M{i}*N{i},2)", r["amount"]),
        (f'=IF(K{i}<={SLA_RESP_H:.0f},"达标","超时")', "达标" if D(r["resp_h"]) <= D(SLA_RESP_H) else "超时"),
        (f'=IF(L{i}<={SLA_CLOSE_H:.0f},"达标","超期")', "达标" if D(r["close_h"]) <= D(SLA_CLOSE_H) else "超期"),
    ]
    fmts = {9: DATE_FMT, 11: HRS_FMT, 12: HRS_FMT, 13: NUM2_FMT, 14: PCT2_FMT,
            15: NUM2_FMT, 20: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 14, 14, 12, 10, 12, 11, 10, 12, 7, 12, 12, 12, 10, 12,
                   11, 10, 10, 46, 13, 13, 13])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 渠道区域发货量 ----
vol_head = ["承运商编码", "承运商", "渠道编码", "渠道", "区域编码", "区域", "发货单量", "签收单量"]
for ccol, h in enumerate(vol_head, 1):
    put(ws_vol, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_vol.cell(row=1, column=1,
            value=f"{ENTITY} · 渠道区域发货签收量（{len(CARRIERS)}承运商×{len(CHANNELS)}渠道×{len(REGIONS)}区域）").font = TITLE_FONT
ws_vol.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(vol_head))
for i, c in enumerate(CELLS, V_FIRST):
    vals = [c["car"], c["car_name"], CH_BY_NAME[c["ch"]][0], c["ch"],
            RG_BY_NAME[c["rg"]][0], c["rg"], c["ship"], c["signed"]]
    for col, val in enumerate(vals, 1):
        put(ws_vol, i, col, val, fmt=INT_FMT if col in (7, 8) else None)
vtr = V_LAST + 1
put(ws_vol, vtr, 1, "合计", bold=True)
for col, letter in [(7, "G"), (8, "H")]:
    put(ws_vol, vtr, col, (f"=SUM({letter}{V_FIRST}:{letter}{V_LAST})",
                           VOL_TOTAL_SHIP if col == 7 else VOL_TOTAL_SIGNED),
        fmt=INT_FMT, bold=True)
autowidth(ws_vol, [12, 12, 10, 16, 10, 8, 12, 12])
wrap_all(ws_vol)
print("volume sheet done")

# ---- Sheet4 承运商渠道区域交叉 ----
x_head = ["承运商编码", "承运商", "渠道编码", "渠道", "区域编码", "区域",
          "发货单量", "签收单量", "客诉工单数", "客诉率", "平均响应时长",
          "平均结案时长", "赔付率", "赔付金额合计", "响应时长合计", "结案时长合计"]
for ccol, h in enumerate(x_head, 1):
    put(ws_crs, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_crs.cell(row=1, column=1,
            value=f"{ENTITY} · 承运商×渠道×区域客诉交叉（{len(CELLS)}格）").font = TITLE_FONT
ws_crs.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(x_head))
COUNT3 = (f"COUNTIFS({R_DET('D')},$B{{r}},{R_DET('C')},$D{{r}},{R_DET('E')},$F{{r}})")
SUM3 = lambda sumcol: (f"SUMIFS({R_DET(sumcol)},"
                      f"{R_DET('D')},$B{{r}},{R_DET('C')},$D{{r}},{R_DET('E')},$F{{r}})")
COUNT_PAID3 = (f"COUNTIFS({R_DET('D')},$B{{r}},{R_DET('C')},$D{{r}},{R_DET('E')},$F{{r}},"
               f"{R_DET('O')},\">0\")")
for i, c in enumerate(CELLS, X_FIRST):
    key = (c["car"], c["ch"], c["rg"])
    a = cell_agg[key]
    r = i
    f_cnt = "=" + COUNT3.format(r=r)
    f_paid = COUNT_PAID3.format(r=r)
    vals = [
        c["car"], c["car_name"], CH_BY_NAME[c["ch"]][0], c["ch"],
        RG_BY_NAME[c["rg"]][0], c["rg"], c["ship"], c["signed"],
        (f_cnt, a["count"]),
        (f"=IF(G{r}>0,ROUND(I{r}/G{r},6),0)", a["rate"]),
        (f"=IF(I{r}=0,0,O{r}/I{r})", a["resp_avg"] if a["count"] else 0.0),
        (f"=IF(I{r}=0,0,P{r}/I{r})", a["close_avg"] if a["count"] else 0.0),
        (f"=IF(I{r}=0,0,ROUND({f_paid}/I{r},6),0)", a["pay_rate"] if a["count"] else 0.0),
        (f"=ROUND({SUM3('O').format(r=r)},2)", float(a["amt_total"])),
        ("=" + SUM3("K").format(r=r), float(a["resp_sum"])),
        ("=" + SUM3("L").format(r=r), float(a["close_sum"])),
    ]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: HRS_FMT, 12: HRS_FMT,
            13: PCT6_FMT, 14: NUM2_FMT, 15: HRS_FMT, 16: HRS_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_crs, i, col, val, fmt=fmts.get(col))
xtr = X_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(G{X_FIRST}:G{X_LAST})", VOL_TOTAL_SHIP, INT_FMT),
        (f"=SUM(H{X_FIRST}:H{X_LAST})", VOL_TOTAL_SIGNED, INT_FMT),
        (f"=SUM(I{X_FIRST}:I{X_LAST})", N_RECORDS, INT_FMT),
        (f"=IF(G{xtr}>0,ROUND(I{xtr}/G{xtr},6),0)", TOTAL_AGG["rate"], PCT6_FMT),
        (f"=IF(I{xtr}=0,0,O{xtr}/I{xtr})", TOTAL_AGG["resp_avg"], HRS_FMT),
        (f"=IF(I{xtr}=0,0,P{xtr}/I{xtr})", TOTAL_AGG["close_avg"], HRS_FMT),
        (f"=IF(I{xtr}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/I{xtr},6),0)",
         TOTAL_AGG["pay_rate"], PCT6_FMT),
        (f"=ROUND(SUM(N{X_FIRST}:N{X_LAST}),2)", float(TOTAL_AGG["amt_total"]), NUM2_FMT),
        (f"=SUM(O{X_FIRST}:O{X_LAST})", float(TOTAL_AGG["resp_sum"]), HRS_FMT),
        (f"=SUM(P{X_FIRST}:P{X_LAST})", float(TOTAL_AGG["close_sum"]), HRS_FMT),
], 1):
    if f:
        put(ws_crs, xtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_crs, xtr, col, "—" if cache is None else cache, bold=True)
put(ws_crs, xtr, 1, "合计", bold=True)
autowidth(ws_crs, [12, 12, 10, 16, 10, 8, 12, 12, 11, 10, 13, 13, 10, 14, 13, 13])
wrap_all(ws_crs)
print("cross sheet done")

# ---- Sheet5 承运商客诉排名 ----
car_head = ["承运商编码", "承运商名称", "客诉工单数", "发货单量", "客诉率",
            "平均响应时长", "响应达标率", "平均结案时长", "结案达标率",
            "赔付率", "赔付金额合计", "重复投诉率", "高风险占比",
            "回访工单数", "回访满意率",
            "客诉率得分", "响应时效得分", "结案时长得分", "赔付率得分",
            "重复投诉率得分", "高风险占比得分", "综合评分",
            "客诉率排名", "综合评分排名", "判定", "改善优先级",
            "响应时长合计", "结案时长合计"]
for ccol, h in enumerate(car_head, 1):
    put(ws_car, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_car.cell(row=1, column=1,
            value=f"{ENTITY} · 承运商客诉表现排名与综合评分（{len(CARRIERS)}家）").font = TITLE_FONT
ws_car.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(car_head))
for ri, c in enumerate(CARRIERS, C_FIRST):
    k = c["code"]
    a, s = car_agg[k], car_score[k]
    r = ri
    vals = [
        k, c["name"],
        (f"=COUNTIFS({R_DET('D')},$B{r})", a["count"]),
        (f"=SUMIFS({VOL}!$G${V_FIRST}:$G${V_LAST},{VOL}!$B${V_FIRST}:$B${V_LAST},$B{r})", a["ship"]),
        (f"=IF(D{r}>0,ROUND(C{r}/D{r},6),0)", a["rate"]),
        (f"=IF(C{r}=0,0,SUMIFS({R_DET('K')},{R_DET('D')},$B{r})/C{r})", a["resp_avg"]),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({R_DET('D')},$B{r},{R_DET('K')},\"<={SLA_RESP_H:.0f}\")/C{r},6),0)",
         pct6_ratio(a["resp_pass"], a["count"])),
        (f"=IF(C{r}=0,0,SUMIFS({R_DET('L')},{R_DET('D')},$B{r})/C{r})", a["close_avg"]),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({R_DET('D')},$B{r},{R_DET('L')},\"<={SLA_CLOSE_H:.0f}\")/C{r},6),0)",
         pct6_ratio(a["close_pass"], a["count"])),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({R_DET('D')},$B{r},{R_DET('O')},\">0\")/C{r},6),0)", a["pay_rate"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{R_DET('D')},$B{r}),2)", float(a["amt_total"])),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({R_DET('D')},$B{r},{R_DET('Q')},\"是\")/C{r},6),0)", a["rep_rate"]),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({R_DET('D')},$B{r},{R_DET('G')},\"是\")/C{r},6),0)", a["hr_rate"]),
        (f"=COUNTIFS({R_DET('D')},$B{r},{R_DET('R')},\"<>未回访\")", a["visited"]),
        (f"=IF(N{r}=0,0,ROUND((COUNTIFS({R_DET('D')},$B{r},{R_DET('R')},\"满意\")"
         f"+COUNTIFS({R_DET('D')},$B{r},{R_DET('R')},\"基本满意\"))/N{r},6),0)", a["sat_rate"]),
        (f"=IF(E{r}<=0.006,35,IF(E{r}<=0.008,28,IF(E{r}<=0.010,21,IF(E{r}<=0.012,14,7))))", s["parts"][0]),
        (f"=IF(F{r}<=2,20,IF(F{r}<=4,16,IF(F{r}<=8,10,IF(F{r}<=16,5,0))))", s["parts"][1]),
        (f"=IF(H{r}<=24,20,IF(H{r}<=48,16,IF(H{r}<=72,10,IF(H{r}<=120,5,0))))", s["parts"][2]),
        (f"=IF(J{r}<=0.35,10,IF(J{r}<=0.45,8,IF(J{r}<=0.55,5,0)))", s["parts"][3]),
        (f"=IF(L{r}<=0.08,10,IF(L{r}<=0.14,8,IF(L{r}<=0.20,5,0)))", s["parts"][4]),
        (f"=IF(M{r}<=0.20,5,IF(M{r}<=0.30,4,IF(M{r}<=0.40,2,0)))", s["parts"][5]),
        (f"=SUM(P{r}:U{r})", s["total"]),
        (f"=COUNTIF($E${C_FIRST}:$E${C_LAST},\">\"&E{r})+1", s["rate_rank"]),
        (f"=COUNTIF($V${C_FIRST}:$V${C_LAST},\"<\"&V{r})+1", s["score_rank"]),
        (f"=IF(V{r}>=80,\"优秀\",IF(V{r}>=65,\"良好\",IF(V{r}>=50,\"预警\",\"高风险\")))", s["verdict"]),
        (f"=IF(V{r}<50,\"P0-立即整改\",IF(V{r}<65,\"P1-限期整改\","
         f"IF(V{r}<80,\"P2-持续跟踪\",\"P3-正常维护\")))", s["priority"]),
        (f"=SUMIFS({R_DET('K')},{R_DET('D')},$B{r})", float(a["resp_sum"])),
        (f"=SUMIFS({R_DET('L')},{R_DET('D')},$B{r})", float(a["close_sum"])),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT, 6: HRS_FMT, 7: PCT6_FMT, 8: HRS_FMT,
            9: PCT6_FMT, 10: PCT6_FMT, 11: NUM2_FMT, 12: PCT6_FMT, 13: PCT6_FMT,
            14: INT_FMT, 15: PCT6_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT,
            19: INT_FMT, 20: INT_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT,
            24: INT_FMT, 27: HRS_FMT, 28: HRS_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_car, ri, col, val, fmt=fmts.get(col))
ctr = C_LAST + 1
# 合计行：指标列实算，评分/排名/判定列置「—」
tot_vals = [
    "合计", None,
    (f"=SUM(C{C_FIRST}:C{C_LAST})", N_RECORDS),
    (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_VOLUME),
    (f"=IF(D{ctr}>0,ROUND(C{ctr}/D{ctr},6),0)", TOTAL_AGG["rate"]),
    (f"=IF(C{ctr}=0,0,SUM({R_DET('K')})/C{ctr})", TOTAL_AGG["resp_avg"]),
    (f"=IF(C{ctr}=0,0,ROUND(COUNTIFS({R_DET('K')},\"<={SLA_RESP_H:.0f}\")/C{ctr},6),0)",
     pct6_ratio(TOTAL_AGG["resp_pass"], N_RECORDS)),
    (f"=IF(C{ctr}=0,0,SUM({R_DET('L')})/C{ctr})", TOTAL_AGG["close_avg"]),
    (f"=IF(C{ctr}=0,0,ROUND(COUNTIFS({R_DET('L')},\"<={SLA_CLOSE_H:.0f}\")/C{ctr},6),0)",
     pct6_ratio(TOTAL_AGG["close_pass"], N_RECORDS)),
    (f"=IF(C{ctr}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/C{ctr},6),0)", TOTAL_AGG["pay_rate"]),
    (f"=ROUND(SUM(K{C_FIRST}:K{C_LAST}),2)", float(TOTAL_AGG["amt_total"])),
    (f"=IF(C{ctr}=0,0,ROUND(COUNTIFS({R_DET('Q')},\"是\")/C{ctr},6),0)", TOTAL_AGG["rep_rate"]),
    (f"=IF(C{ctr}=0,0,ROUND(COUNTIFS({R_DET('G')},\"是\")/C{ctr},6),0)", TOTAL_AGG["hr_rate"]),
    (f"=COUNTIFS({R_DET('R')},\"<>未回访\")", TOTAL_AGG["visited"]),
    (f"=IF(N{ctr}=0,0,ROUND((COUNTIFS({R_DET('R')},\"满意\")+COUNTIFS({R_DET('R')},\"基本满意\"))/N{ctr},6),0)",
     TOTAL_AGG["sat_rate"]),
]
for col, val in enumerate(tot_vals, 1):
    if isinstance(val, tuple):
        put(ws_car, ctr, col, val, fmt=fmts.get(col), bold=True)
    elif val is not None:
        put(ws_car, ctr, col, val, bold=True)
for col in range(16, 27):
    put(ws_car, ctr, col, "—", bold=True)
for col, (f, cache) in [(27, (f"=SUM(AA{C_FIRST}:AA{C_LAST})", float(TOTAL_AGG["resp_sum"]))),
                        (28, (f"=SUM(AB{C_FIRST}:AB{C_LAST})", float(TOTAL_AGG["close_sum"])))]:
    put(ws_car, ctr, col, (f, cache), fmt=HRS_FMT, bold=True)
autowidth(ws_car, [12, 12, 11, 12, 10, 13, 11, 13, 11, 10, 14, 11, 11, 11, 11,
                   11, 12, 12, 11, 13, 12, 10, 9, 10, 12, 14, 13, 13])
wrap_all(ws_car)
print("carrier sheet done")

# ============================================================
# 十三、Sheet6 渠道区域客诉分析（渠道块+区域块）
# ============================================================
VOLG = f"{VOL}!$G${V_FIRST}:$G${V_LAST}"
DIM_FMTS = {2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: HRS_FMT, 6: HRS_FMT, 7: HRS_FMT,
            8: HRS_FMT, 9: PCT6_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: PCT6_FMT,
            13: INT_FMT, 14: PCT6_FMT}
DIM_HEAD = ["维度", "客诉工单数", "发货单量", "客诉率", "平均响应时长", "平均结案时长",
            "响应时长合计", "结案时长合计", "赔付率", "赔付金额合计",
            "重复投诉率", "高风险占比", "回访工单数", "回访满意率"]


def dim_vals(r, name, det_col, vol_rng, a):
    """渠道/区域维度一行 14 列公式+缓存。det_col=明细判据列，vol_rng=发货量判据范围。"""
    dc = R_DET(det_col)
    return [
        name,
        (f"=COUNTIFS({dc},$A{r})", a["count"]),
        (f"=SUMIFS({VOLG},{vol_rng},$A{r})", a["ship"]),
        (f"=IF(C{r}>0,ROUND(B{r}/C{r},6),0)", a["rate"]),
        (f"=IF(B{r}=0,0,G{r}/B{r})", a["resp_avg"]),
        (f"=IF(B{r}=0,0,H{r}/B{r})", a["close_avg"]),
        (f"=SUMIFS({R_DET('K')},{dc},$A{r})", float(a["resp_sum"])),
        (f"=SUMIFS({R_DET('L')},{dc},$A{r})", float(a["close_sum"])),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('O')},\">0\")/B{r},6),0)",
         a["pay_rate"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{dc},$A{r}),2)", float(a["amt_total"])),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('Q')},\"是\")/B{r},6),0)",
         a["rep_rate"]),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('G')},\"是\")/B{r},6),0)",
         a["hr_rate"]),
        (f"=COUNTIFS({dc},$A{r},{R_DET('R')},\"<>未回访\")", a["visited"]),
        (f"=IF(M{r}=0,0,ROUND((COUNTIFS({dc},$A{r},{R_DET('R')},\"满意\")"
         f"+COUNTIFS({dc},$A{r},{R_DET('R')},\"基本满意\"))/M{r},6),0)", a["sat_rate"]),
    ]


def dim_total_vals(tr, f, l):
    """维度块合计行：B..N 共14列。f/l=数据首末行。"""
    return [
        "合计",
        (f"=SUM(B{f}:B{l})", N_RECORDS),
        (f"=SUM(C{f}:C{l})", TOTAL_VOLUME),
        (f"=IF(C{tr}>0,ROUND(B{tr}/C{tr},6),0)", TOTAL_AGG["rate"]),
        (f"=IF(B{tr}=0,0,G{tr}/B{tr})", TOTAL_AGG["resp_avg"]),
        (f"=IF(B{tr}=0,0,H{tr}/B{tr})", TOTAL_AGG["close_avg"]),
        (f"=SUM(G{f}:G{l})", float(TOTAL_AGG["resp_sum"])),
        (f"=SUM(H{f}:H{l})", float(TOTAL_AGG["close_sum"])),
        (f"=IF(B{tr}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/B{tr},6),0)",
         TOTAL_AGG["pay_rate"]),
        (f"=ROUND(SUM(J{f}:J{l}),2)", float(TOTAL_AGG["amt_total"])),
        (f"=IF(B{tr}=0,0,ROUND(COUNTIFS({R_DET('Q')},\"是\")/B{tr},6),0)",
         TOTAL_AGG["rep_rate"]),
        (f"=IF(B{tr}=0,0,ROUND(COUNTIFS({R_DET('G')},\"是\")/B{tr},6),0)",
         TOTAL_AGG["hr_rate"]),
        (f"=COUNTIFS({R_DET('R')},\"<>未回访\")", TOTAL_AGG["visited"]),
        (f"=IF(M{tr}=0,0,ROUND((COUNTIFS({R_DET('R')},\"满意\")"
         f"+COUNTIFS({R_DET('R')},\"基本满意\"))/M{tr},6),0)", TOTAL_AGG["sat_rate"]),
    ]


def write_dim_sheet(ws, blocks):
    """blocks=[(label, det_col, vol_rng, names, aggs)] 依次写块。返回各块行位。"""
    ws.cell(row=1, column=1,
            value=f"{ENTITY} · 渠道与区域维度客诉分析").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DIM_HEAD))
    meta = []
    for bi, (label, det_col, vol_rng, names, aggs) in enumerate(blocks):
        lr = 3 if bi == 0 else meta[-1][3] + 2
        ws.cell(row=lr, column=1, value=label).font = Font(bold=True, size=11)
        hr = lr + 1
        for ccol, h in enumerate(DIM_HEAD, 1):
            put(ws, hr, ccol, h, bold=True, fill=HDR_FILL)
        first = hr + 1
        for ri, name in enumerate(names):
            r = first + ri
            for col, val in enumerate(dim_vals(r, name, det_col, vol_rng, aggs[name]), 1):
                put(ws, r, col, val, fmt=DIM_FMTS.get(col))
        last = first + len(names) - 1
        tr = last + 1
        for col, val in enumerate(dim_total_vals(tr, first, last), 1):
            put(ws, tr, col, val, fmt=DIM_FMTS.get(col), bold=True)
        meta.append((label, first, last, tr))
    autowidth(ws, [12, 11, 12, 10, 13, 13, 13, 13, 10, 14, 11, 11, 11, 11])
    wrap_all(ws)
    return meta


# 渠道块：明细C列=渠道名，发货量D列=渠道名；区域块：明细E列=区域名，发货量F列=区域名
CH_BLOCKS = [
    ("渠道维度客诉分析（5渠道）", "C", f"{VOL}!$D${V_FIRST}:$D${V_LAST}",
     [c[1] for c in CHANNELS], ch_agg),
    ("区域维度客诉分析（4区域）", "E", f"{VOL}!$F${V_FIRST}:$F${V_LAST}",
     [r[1] for r in REGIONS], rg_agg),
]
CH_META = write_dim_sheet(ws_ch, CH_BLOCKS)
CH_TR1, CH_TR2 = CH_META[0][3], CH_META[1][3]     # 两块合计行
CH_F1, CH_L1 = CH_META[0][1], CH_META[0][2]       # 渠道块数据行
CH_F2, CH_L2 = CH_META[1][1], CH_META[1][2]       # 区域块数据行
print("channel/region sheet done")

# ============================================================
# 十四、Sheet7 客诉根因品类分析（根因块+品类块+来源块）
# ============================================================
RC_HEAD = ["根因类型", "工单数", "占比", "平均响应时长", "平均结案时长",
           "响应时长合计", "结案时长合计", "赔付率", "赔付金额合计",
           "重复投诉率", "高风险占比", "回访工单数", "回访满意率"]
RC_FMTS = {2: INT_FMT, 3: PCT6_FMT, 4: HRS_FMT, 5: HRS_FMT, 6: HRS_FMT, 7: HRS_FMT,
           8: PCT6_FMT, 9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: INT_FMT, 13: PCT6_FMT}
CAT_HEAD = ["品类", "高风险品类", "工单数", "占比", "平均响应时长", "平均结案时长",
            "响应时长合计", "结案时长合计", "赔付率", "赔付金额合计",
            "重复投诉率", "回访工单数", "回访满意率"]
CAT_FMTS = {3: INT_FMT, 4: PCT6_FMT, 5: HRS_FMT, 6: HRS_FMT, 7: HRS_FMT, 8: HRS_FMT,
            9: PCT6_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: INT_FMT, 13: PCT6_FMT}
SRC_HEAD = ["客诉来源", "工单数", "占比", "赔付金额合计"]
SRC_FMTS = {2: INT_FMT, 3: PCT6_FMT, 4: NUM2_FMT}


def share_formula(num_cell, total_cell):
    return f"=IF({total_cell}>0,ROUND({num_cell}/{total_cell},6),0)"


# ---- 根因块：行3标签/4表头/5-9数据/10合计 ----
ws_rc.cell(row=1, column=1,
           value=f"{ENTITY} · 客诉根因·品类·来源结构分析").font = TITLE_FONT
ws_rc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
ws_rc.cell(row=3, column=1, value="一、五类客诉根因分析").font = Font(bold=True, size=11)
for ccol, h in enumerate(RC_HEAD, 1):
    put(ws_rc, 4, ccol, h, bold=True, fill=HDR_FILL)
RC_TR = 10
for ri, rc in enumerate(RCAUSES):
    r = 5 + ri
    name, a = rc[1], rc_agg[rc[1]]
    dc = R_DET("H")
    vals = [
        name,
        (f"=COUNTIFS({dc},$A{r})", a["count"]),
        (share_formula(f"B{r}", f"$B${RC_TR}"), a["share"]),
        (f"=IF(B{r}=0,0,F{r}/B{r})", a["resp_avg"]),
        (f"=IF(B{r}=0,0,G{r}/B{r})", a["close_avg"]),
        (f"=SUMIFS({R_DET('K')},{dc},$A{r})", float(a["resp_sum"])),
        (f"=SUMIFS({R_DET('L')},{dc},$A{r})", float(a["close_sum"])),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('O')},\">0\")/B{r},6),0)", a["pay_rate"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{dc},$A{r}),2)", float(a["amt_total"])),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('Q')},\"是\")/B{r},6),0)", a["rep_rate"]),
        (f"=IF(B{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('G')},\"是\")/B{r},6),0)", a["hr_rate"]),
        (f"=COUNTIFS({dc},$A{r},{R_DET('R')},\"<>未回访\")", a["visited"]),
        (f"=IF(L{r}=0,0,ROUND((COUNTIFS({dc},$A{r},{R_DET('R')},\"满意\")"
         f"+COUNTIFS({dc},$A{r},{R_DET('R')},\"基本满意\"))/L{r},6),0)", a["sat_rate"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rc, r, col, val, fmt=RC_FMTS.get(col))
# 根因合计行
rt = RC_TR
rt_vals = [
    "合计",
    (f"=SUM(B5:B{RC_TR-1})", N_RECORDS),
    (share_formula(f"B{rt}", f"B{rt}"), 1.0),
    (f"=IF(B{rt}=0,0,F{rt}/B{rt})", TOTAL_AGG["resp_avg"]),
    (f"=IF(B{rt}=0,0,G{rt}/B{rt})", TOTAL_AGG["close_avg"]),
    (f"=SUM(F5:F{RC_TR-1})", float(TOTAL_AGG["resp_sum"])),
    (f"=SUM(G5:G{RC_TR-1})", float(TOTAL_AGG["close_sum"])),
    (f"=IF(B{rt}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/B{rt},6),0)", TOTAL_AGG["pay_rate"]),
    (f"=ROUND(SUM(I5:I{RC_TR-1}),2)", float(TOTAL_AGG["amt_total"])),
    (f"=IF(B{rt}=0,0,ROUND(COUNTIFS({R_DET('Q')},\"是\")/B{rt},6),0)", TOTAL_AGG["rep_rate"]),
    (f"=IF(B{rt}=0,0,ROUND(COUNTIFS({R_DET('G')},\"是\")/B{rt},6),0)", TOTAL_AGG["hr_rate"]),
    (f"=COUNTIFS({R_DET('R')},\"<>未回访\")", TOTAL_AGG["visited"]),
    (f"=IF(L{rt}=0,0,ROUND((COUNTIFS({R_DET('R')},\"满意\")"
     f"+COUNTIFS({R_DET('R')},\"基本满意\"))/L{rt},6),0)", TOTAL_AGG["sat_rate"]),
]
for col, val in enumerate(rt_vals, 1):
    put(ws_rc, rt, col, val, fmt=RC_FMTS.get(col), bold=True)
RC_TR_ROOT = rt
print("root block done")

# ---- 品类块：行12标签/13表头/14-20数据/21合计 ----
ws_rc.cell(row=12, column=1, value="二、七大品类客诉分析").font = Font(bold=True, size=11)
for ccol, h in enumerate(CAT_HEAD, 1):
    put(ws_rc, 13, ccol, h, bold=True, fill=HDR_FILL)
CAT_TR = 21
for ri, ct in enumerate(CATS):
    r = 14 + ri
    name, a = ct[1], cat_agg[ct[1]]
    dc = R_DET("F")
    vals = [
        name, ct[2],
        (f"=COUNTIFS({dc},$A{r})", a["count"]),
        (share_formula(f"C{r}", f"$C${CAT_TR}"), a["share"]),
        (f"=IF(C{r}=0,0,G{r}/C{r})", a["resp_avg"]),
        (f"=IF(C{r}=0,0,H{r}/C{r})", a["close_avg"]),
        (f"=SUMIFS({R_DET('K')},{dc},$A{r})", float(a["resp_sum"])),
        (f"=SUMIFS({R_DET('L')},{dc},$A{r})", float(a["close_sum"])),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('O')},\">0\")/C{r},6),0)", a["pay_rate"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{dc},$A{r}),2)", float(a["amt_total"])),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('Q')},\"是\")/C{r},6),0)", a["rep_rate"]),
        (f"=COUNTIFS({dc},$A{r},{R_DET('R')},\"<>未回访\")", a["visited"]),
        (f"=IF(L{r}=0,0,ROUND((COUNTIFS({dc},$A{r},{R_DET('R')},\"满意\")"
         f"+COUNTIFS({dc},$A{r},{R_DET('R')},\"基本满意\"))/L{r},6),0)", a["sat_rate"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rc, r, col, val, fmt=CAT_FMTS.get(col))
ct = CAT_TR
ct_vals = [
    "合计", None,
    (f"=SUM(C14:C{CAT_TR-1})", N_RECORDS),
    (share_formula(f"C{ct}", f"C{ct}"), 1.0),
    (f"=IF(C{ct}=0,0,G{ct}/C{ct})", TOTAL_AGG["resp_avg"]),
    (f"=IF(C{ct}=0,0,H{ct}/C{ct})", TOTAL_AGG["close_avg"]),
    (f"=SUM(G14:G{CAT_TR-1})", float(TOTAL_AGG["resp_sum"])),
    (f"=SUM(H14:H{CAT_TR-1})", float(TOTAL_AGG["close_sum"])),
    (f"=IF(C{ct}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/C{ct},6),0)", TOTAL_AGG["pay_rate"]),
    (f"=ROUND(SUM(J14:J{CAT_TR-1}),2)", float(TOTAL_AGG["amt_total"])),
    (f"=IF(C{ct}=0,0,ROUND(COUNTIFS({R_DET('Q')},\"是\")/C{ct},6),0)", TOTAL_AGG["rep_rate"]),
    (f"=COUNTIFS({R_DET('R')},\"<>未回访\")", TOTAL_AGG["visited"]),
    (f"=IF(L{ct}=0,0,ROUND((COUNTIFS({R_DET('R')},\"满意\")"
     f"+COUNTIFS({R_DET('R')},\"基本满意\"))/L{ct},6),0)", TOTAL_AGG["sat_rate"]),
]
for col, val in enumerate(ct_vals, 1):
    if isinstance(val, tuple):
        put(ws_rc, ct, col, val, fmt=CAT_FMTS.get(col), bold=True)
    elif val is not None:
        put(ws_rc, ct, col, val, bold=True)
RC_TR_CAT = ct
print("cat block done")

# ---- 来源块：行23标签/24表头/25-30数据/31合计 ----
ws_rc.cell(row=23, column=1, value="三、六类客诉来源分布").font = Font(bold=True, size=11)
for ccol, h in enumerate(SRC_HEAD, 1):
    put(ws_rc, 24, ccol, h, bold=True, fill=HDR_FILL)
SRC_TR = 31
for ri, s in enumerate(SOURCES):
    r = 25 + ri
    name, a = s[1], src_agg[s[1]]
    dc = R_DET("B")
    vals = [
        name,
        (f"=COUNTIFS({dc},$A{r})", a["count"]),
        (share_formula(f"B{r}", f"$B${SRC_TR}"), a["share"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{dc},$A{r}),2)", float(a["amt_total"])),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rc, r, col, val, fmt=SRC_FMTS.get(col))
st = SRC_TR
for col, val in enumerate([
        "合计",
        (f"=SUM(B25:B{SRC_TR-1})", N_RECORDS),
        (share_formula(f"B{st}", f"B{st}"), 1.0),
        (f"=ROUND(SUM(D25:D{SRC_TR-1}),2)", float(TOTAL_AGG["amt_total"]))], 1):
    put(ws_rc, st, col, val, fmt=SRC_FMTS.get(col), bold=True)
RC_TR_SRC = st
autowidth(ws_rc, [12, 11, 10, 13, 13, 13, 13, 10, 14, 11, 11, 11, 11])
wrap_all(ws_rc)
print("source block done; rc sheet done")

# ============================================================
# 十五、Sheet8 客诉趋势分析（周趋势块+承运商×周次矩阵）
# ============================================================
TR_HEAD = ["周次", "起止区间", "客诉工单数", "占比", "赔付金额合计",
           "平均响应时长", "平均结案时长", "响应时长合计", "结案时长合计", "赔付率"]
TR_FMTS = {3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: HRS_FMT, 7: HRS_FMT,
           8: HRS_FMT, 9: HRS_FMT, 10: PCT6_FMT}
ws_tr.cell(row=1, column=1,
           value=f"{ENTITY} · 2026-10 客诉周趋势分析（W1~W5）").font = TITLE_FONT
ws_tr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
ws_tr.cell(row=3, column=1, value="一、周次趋势").font = Font(bold=True, size=11)
for ccol, h in enumerate(TR_HEAD, 1):
    put(ws_tr, 4, ccol, h, bold=True, fill=HDR_FILL)
TR_WK_TR = 10
for ri, w in enumerate(WEEKS):
    r = 5 + ri
    wcode, _, _, label = w[0], w[1], w[2], w[3]
    a = wk_agg[wcode]
    dc = R_DET("J")
    vals = [
        wcode, label,
        (f"=COUNTIFS({dc},$A{r})", a["count"]),
        (share_formula(f"C{r}", f"$C${TR_WK_TR}"), a["share"]),
        (f"=ROUND(SUMIFS({R_DET('O')},{dc},$A{r}),2)", float(a["amt_total"])),
        (f"=IF(C{r}=0,0,H{r}/C{r})", a["resp_avg"]),
        (f"=IF(C{r}=0,0,I{r}/C{r})", a["close_avg"]),
        (f"=SUMIFS({R_DET('K')},{dc},$A{r})", float(a["resp_sum"])),
        (f"=SUMIFS({R_DET('L')},{dc},$A{r})", float(a["close_sum"])),
        (f"=IF(C{r}=0,0,ROUND(COUNTIFS({dc},$A{r},{R_DET('O')},\">0\")/C{r},6),0)",
         a["pay_rate"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_tr, r, col, val, fmt=TR_FMTS.get(col))
wt = TR_WK_TR
wt_vals = [
    "合计", "10-01~10-31",
    (f"=SUM(C5:C{TR_WK_TR-1})", N_RECORDS),
    (share_formula(f"C{wt}", f"C{wt}"), 1.0),
    (f"=ROUND(SUM(E5:E{TR_WK_TR-1}),2)", float(TOTAL_AGG["amt_total"])),
    (f"=IF(C{wt}=0,0,H{wt}/C{wt})", TOTAL_AGG["resp_avg"]),
    (f"=IF(C{wt}=0,0,I{wt}/C{wt})", TOTAL_AGG["close_avg"]),
    (f"=SUM(H5:H{TR_WK_TR-1})", float(TOTAL_AGG["resp_sum"])),
    (f"=SUM(I5:I{TR_WK_TR-1})", float(TOTAL_AGG["close_sum"])),
    (f"=IF(C{wt}=0,0,ROUND(COUNTIFS({R_DET('O')},\">0\")/C{wt},6),0)", TOTAL_AGG["pay_rate"]),
]
for col, val in enumerate(wt_vals, 1):
    if isinstance(val, tuple):
        put(ws_tr, wt, col, val, fmt=TR_FMTS.get(col), bold=True)
    else:
        put(ws_tr, wt, col, val, bold=True)
TR_WK_LAST = wt
print("week block done")

# ---- 承运商×周次矩阵：行12标签/13表头/14-19数据/20合计 ----
ws_tr.cell(row=12, column=1, value="二、承运商×周次客诉工单数矩阵").font = Font(bold=True, size=11)
mx_head = ["承运商"] + [w[0] for w in WEEKS] + ["合计"]
for ccol, h in enumerate(mx_head, 1):
    put(ws_tr, 13, ccol, h, bold=True, fill=HDR_FILL)
MX_FIRST, MX_LAST = 14, 14 + len(CARRIERS) - 1     # 14..19
MX_TR = MX_LAST + 1                               # 20
for ri, c in enumerate(CARRIERS):
    r = MX_FIRST + ri
    put(ws_tr, r, 1, c["name"], bold=True)
    for wi, w in enumerate(WEEKS):
        col = 2 + wi
        letter = get_column_letter(col)
        a = cw_agg[(c["code"], w[0])]
        put(ws_tr, r, col,
            (f"=COUNTIFS({R_DET('D')},$A{r},{R_DET('J')},{letter}$13)", a["count"]),
            fmt=INT_FMT)
    put(ws_tr, r, 7, (f"=SUM(B{r}:F{r})", car_agg[c["code"]]["count"]),
        fmt=INT_FMT, bold=True)
for wi in range(5):
    col = 2 + wi
    letter = get_column_letter(col)
    wk_total = wk_agg[WEEKS[wi][0]]["count"]
    put(ws_tr, MX_TR, col, (f"=SUM({letter}{MX_FIRST}:{letter}{MX_LAST})", wk_total),
        fmt=INT_FMT, bold=True)
put(ws_tr, MX_TR, 1, "合计", bold=True)
put(ws_tr, MX_TR, 7, (f"=SUM(G{MX_FIRST}:G{MX_LAST})", N_RECORDS), fmt=INT_FMT, bold=True)
autowidth(ws_tr, [10, 14, 12, 9, 14, 14, 14, 14, 14, 10, 12, 11, 11, 11, 11, 11, 11])
wrap_all(ws_tr)
print("matrix done; trend sheet done")

# ============================================================
# 十六、Sheet9 归集闭合校验（4指标×7层级对=28项）
# ============================================================
LAYER_EXPR = {
    "明细层": dict(count=f"COUNTA({DET}!$A$4:$A${D_LAST})",
                 amt=f"SUM({DET}!$O$4:$O${D_LAST})",
                 resp=f"SUM({DET}!$K$4:$K${D_LAST})",
                 close=f"SUM({DET}!$L$4:$L${D_LAST})"),
    "承运商层": dict(count=f"SUM({CAR}!$C${C_FIRST}:$C${C_LAST})",
                   amt=f"SUM({CAR}!$K${C_FIRST}:$K${C_LAST})",
                   resp=f"SUM({CAR}!$AA${C_FIRST}:$AA${C_LAST})",
                   close=f"SUM({CAR}!$AB${C_FIRST}:$AB${C_LAST})"),
    "渠道层": dict(count=f"SUM({CHA}!$B${CH_F1}:$B${CH_L1})",
                 amt=f"SUM({CHA}!$J${CH_F1}:$J${CH_L1})",
                 resp=f"SUM({CHA}!$G${CH_F1}:$G${CH_L1})",
                 close=f"SUM({CHA}!$H${CH_F1}:$H${CH_L1})"),
    "区域层": dict(count=f"SUM({CHA}!$B${CH_F2}:$B${CH_L2})",
                 amt=f"SUM({CHA}!$J${CH_F2}:$J${CH_L2})",
                 resp=f"SUM({CHA}!$G${CH_F2}:$G${CH_L2})",
                 close=f"SUM({CHA}!$H${CH_F2}:$H${CH_L2})"),
    "根因层": dict(count=f"SUM({RCP}!$B$5:$B${RC_TR_ROOT-1})",
                 amt=f"SUM({RCP}!$I$5:$I${RC_TR_ROOT-1})",
                 resp=f"SUM({RCP}!$F$5:$F${RC_TR_ROOT-1})",
                 close=f"SUM({RCP}!$G$5:$G${RC_TR_ROOT-1})"),
    "品类层": dict(count=f"SUM({RCP}!$C$14:$C${RC_TR_CAT-1})",
                 amt=f"SUM({RCP}!$J$14:$J${RC_TR_CAT-1})",
                 resp=f"SUM({RCP}!$G$14:$G${RC_TR_CAT-1})",
                 close=f"SUM({RCP}!$H$14:$H${RC_TR_CAT-1})"),
    "周次层": dict(count=f"SUM({TRD}!$C$5:$C${TR_WK_LAST-1})",
                 amt=f"SUM({TRD}!$E$5:$E${TR_WK_LAST-1})",
                 resp=f"SUM({TRD}!$H$5:$H${TR_WK_LAST-1})",
                 close=f"SUM({TRD}!$I$5:$I${TR_WK_LAST-1})"),
    "格子层": dict(count=f"SUM({CRS}!$I${X_FIRST}:$I${X_LAST})",
                 amt=f"SUM({CRS}!$N${X_FIRST}:$N${X_LAST})",
                 resp=f"SUM({CRS}!$O${X_FIRST}:$O${X_LAST})",
                 close=f"SUM({CRS}!$P${X_FIRST}:$P${X_LAST})"),
}
CLS_TOTAL = {"count": N_RECORDS, "amt": float(TOTAL_AGG["amt_total"]),
             "resp": float(TOTAL_AGG["resp_sum"]), "close": float(TOTAL_AGG["close_sum"])}
CLS_METRICS = [("count", "客诉工单数", 0, "计数须精确相等"),
               ("amt", "赔付金额合计", 0.005, "金额容差0.005元(ROUND_HALF_UP后须为0.00)"),
               ("resp", "响应时长合计", 0.01, "时长容差0.01小时"),
               ("close", "结案时长合计", 0.01, "时长容差0.01小时")]
CLS_PAIRS = [("明细层", "承运商层"), ("承运商层", "渠道层"), ("渠道层", "区域层"),
             ("区域层", "根因层"), ("根因层", "品类层"), ("品类层", "周次层"),
             ("周次层", "格子层")]
CLS_FMTS = {3: "General", 4: "General", 5: "0.000000", 6: None}
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 客诉归集闭合校验（{len(CLS_PAIRS)*4}项）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
for ccol, h in enumerate(["校验项", "指标", "层级A取值", "层级B取值", "绝对差异", "判定", "容差口径"], 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
CLS_FIRST, CLS_LAST = 4, 3 + len(CLS_PAIRS) * 4      # 4..31
r = CLS_FIRST
for la, lb in CLS_PAIRS:
    for mkey, mname, tol, tol_note in CLS_METRICS:
        fa = "=" + LAYER_EXPR[la][mkey]
        fb = "=" + LAYER_EXPR[lb][mkey]
        cache = CLS_TOTAL[mkey]
        vals = [
            f"{la}↔{lb}", mname,
            (fa, cache), (fb, cache),
            (f"=ROUND(ABS(C{r}-D{r}),6)", 0.0),
            (f"=IF(E{r}<={tol},\"闭合\",\"不闭合\")", "闭合"),
            tol_note,
        ]
        put(ws_cls, r, 1, vals[0])
        put(ws_cls, r, 2, vals[1])
        put(ws_cls, r, 3, vals[2], fmt=NUM2_FMT if mkey == "amt" else (HRS_FMT if mkey in ("resp", "close") else INT_FMT))
        put(ws_cls, r, 4, vals[3], fmt=NUM2_FMT if mkey == "amt" else (HRS_FMT if mkey in ("resp", "close") else INT_FMT))
        put(ws_cls, r, 5, vals[4], fmt="0.000000")
        put(ws_cls, r, 6, vals[5])
        put(ws_cls, r, 7, vals[6])
        r += 1
assert r - 1 == CLS_LAST
sr = CLS_LAST + 2
put(ws_cls, sr, 1, "校验汇总", bold=True)
put(ws_cls, sr, 3, (f"=COUNTIF($F${CLS_FIRST}:$F${CLS_LAST},\"不闭合\")", 0),
    fmt=INT_FMT, bold=True)
put(ws_cls, sr, 4, "不闭合项数", bold=True)
put(ws_cls, sr + 1, 1, "全部闭合", bold=True)
put(ws_cls, sr + 1, 3, (f"=IF(C{sr}=0,\"是\",\"否\")", "是"), bold=True)
put(ws_cls, sr + 1, 4, "不闭合项数=0即全部闭合", bold=True)
CLS_SUM_ROW = sr
autowidth(ws_cls, [16, 16, 16, 16, 12, 10, 40])
wrap_all(ws_cls)
print("closure sheet done")

# ============================================================
# 十七、Sheet10 客诉分析报告与建议
# ============================================================
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026-10 承运商客诉表现分析报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

# 排名与判定速览（供报告引用）
rank_lines = []
for k in _rate_sorted:
    c = CAR_BY_CODE[k]
    a, s = car_agg[k], car_score[k]
    rank_lines.append(
        f"{s['rate_rank']}. {c['name']}（{k}）：客诉{a['count']}单/发货{a['ship']:,}单，"
        f"客诉率{a['rate']:.6f}，综合评分{s['total']}分，判定{s['verdict']}，"
        f"优先级{s['priority']}。")
root_lines = []
for rc in sorted(RCAUSES, key=lambda x: -rc_agg[x[1]]["count"]):
    a = rc_agg[rc[1]]
    root_lines.append(f"{rc[1]}{a['count']}单（占比{a['share']:.6f}）")
cat_top = sorted(CATS, key=lambda x: -cat_agg[x[1]]["count"])[:3]
cat_lines = "、".join(f"{cat_agg[c[1]]['count']}单" for c in cat_top)
week_seq = "→".join(f"{w[0]}:{wk_agg[w[0]]['count']}" for w in WEEKS)

rep_sections = [
    ("一、分析范围与口径",
     f"本次为{ENTITY}（{LEGAL_ENTITY}）2026-10承运商客诉表现专项分析，覆盖{len(CARRIERS)}家签约承运商"
     f"（速捷快运/安行物流/顺达运输/绿途物流/华迅快递/通兴快运）×{len(CHANNELS)}个销售渠道"
     f"（天猫旗舰店/京东POP/拼多多/抖音商城/品牌官网商城）×{len(REGIONS)}个目的区域"
     f"（华东/华南/西南/华北），共{len(CELLS)}个承运商×渠道×区域发货单元格。"
     f"客诉数据整合客服工单、平台物流投诉、签收评价、破损照片申诉、赔付记录、回访登记六类来源"
     f"{N_RECORDS}条工单，发货单量{TOTAL_VOLUME:,}单为客诉率唯一分母。"
     "核心指标口径：客诉率=工单数÷发货单量（6位小数）；赔付率=赔付金额>0工单占比；"
     "重复投诉率=30天内重复投诉标记占比；高风险品类占比=冷链辅食/进口奶粉/纸尿裤湿巾工单占比；"
     "响应/结案时效为系统登记小时数算术平均。"),
    ("二、客诉总体概况",
     f"2026-10全月客诉工单{N_RECORDS}条，整体客诉率{TOTAL_AGG['rate']:.6f}"
     f"（{N_RECORDS:,}/{TOTAL_VOLUME:,}）。赔付类工单{TOTAL_AGG['paid']}条，"
     f"赔付金额合计{TOTAL_AGG['amt_total']:,.2f}元，赔付率{TOTAL_AGG['pay_rate']:.6f}；"
     f"重复投诉{TOTAL_AGG['rep']}条，重复投诉率{TOTAL_AGG['rep_rate']:.6f}；"
     f"高风险品类工单{TOTAL_AGG['hr']}条，占比{TOTAL_AGG['hr_rate']:.6f}；"
     f"已回访{TOTAL_AGG['visited']}条，回访满意率{TOTAL_AGG['sat_rate']:.6f}。"
     f"平均首次响应{TOTAL_AGG['resp_avg']:.2f}小时、平均结案{TOTAL_AGG['close_avg']:.2f}小时。"),
    ("三、承运商客诉排名与判定",
     "按客诉率降序排名（1=最高），综合评分=客诉率35+响应时效20+结案时长20+赔付率10+"
     "重复投诉率10+高风险占比5（满分100），判定≥80优秀/65~79良好/50~64预警/<50高风险，"
     "恰压线按<=阈值归入较高档。排名如下：\n" + "\n".join(rank_lines)),
    ("四、五类根因结构",
     f"五类根因工单分布：{'；'.join(root_lines)}。"
     "时效延误为第一大根因（26.44%），其次为破损（20.69%）、服务态度（19.01%）、"
     "少件（17.01%）与签收异常（16.85%）。赔付类根因（时效延误/破损/少件）合计占比"
     f"{rc_agg['时效延误']['share']+rc_agg['破损']['share']+rc_agg['少件']['share']:.6f}，"
     "是赔付金额的主要来源；服务态度与签收异常为非赔付类根因。"),
    ("五、品类与高风险结构",
     f"七大品类客诉分布前三：{cat_lines}。高风险品类（冷链辅食/进口奶粉/纸尿裤湿巾）"
     f"工单合计{TOTAL_AGG['hr']}条，占比{TOTAL_AGG['hr_rate']:.6f}。"
     "速捷快运高风险占比恰=20.000000%压线判例，按<=阈值口径计入达标档。"),
    ("六、周趋势",
     f"五周工单数走势：{week_seq}。W1（10-01~10-07国庆后首周）工单{wk_agg['W1']['count']}条为"
     f"全月峰值（占比{wk_agg['W1']['share']:.6f}），W2回落至{wk_agg['W2']['count']}条后"
     "W4~W5小幅回升，整体旺季波动特征明显，建议大促与节后首周加密客服与理赔人力。"),
    ("七、改善优先级建议",
     "1. P0立即整改（3家）：通兴快运（评分12）、华迅快递（29）、绿途物流（49）——"
     "客诉率1.80%/1.45%/1.15%均超1.20%警戒线，响应时效13.78h~21.76h严重超标，"
     "建议立即约谈、限期30天整改并压降新增业务量，复查未达标启动扣罚与准入限制。\n"
     "2. P1限期整改（1家）：顺达运输（61）——客诉率恰=1.000000%压线，响应6.35h/结案59.23h"
     "接近阈值，重点压缩结案环节并盯防指标滑入预警下沿。\n"
     "3. P2持续跟踪（1家）：安行物流（76）——客诉率0.75%、赔付率42.59%偏高，"
     "按月复查赔付类根因（破损/少件）整改进展。\n"
     "4. P3正常维护（1家）：速捷快运（92）——各项指标行业领先，高风险占比恰压线，"
     "保持服务水准并作为标杆输出作业规范。\n"
     "5. 结构性建议：时效延误与破损合计占客诉47%以上，建议对西南区域与拼多多/抖音渠道"
     "（客诉倾向系数高）做线路与包装专项排查；重复投诉率>20%的通兴快运需对未结案工单"
     "逐单督办并专项回访。"),
]
r = 3
for title, body in rep_sections:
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
# 十八、Sheet1 客诉分析结论总览
# ============================================================
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026-10 承运商客诉表现分析结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
SUM_TR = 26
ov_rows = [
    ("承运商数", (f"=COUNTA({CAR}!$A${C_FIRST}:$A${C_LAST})", len(CARRIERS)), "家", "附件01承运商清单6家"),
    ("渠道数", (f"=COUNTA({CHA}!$A${CH_F1}:$A${CH_L1})", len(CHANNELS)), "个", "天猫/京东POP/拼多多/抖音/官网"),
    ("区域数", (f"=COUNTA({CHA}!$A${CH_F2}:$A${CH_L2})", len(REGIONS)), "个", "华东/华南/西南/华北"),
    ("品类数", (f"=COUNTA({RCP}!$A$14:$A${RC_TR_CAT-1})", len(CATS)), "类", "七大品类"),
    ("根因数", (f"=COUNTA({RCP}!$A$5:$A${RC_TR_ROOT-1})", len(RCAUSES)), "类", "服务态度/时延误/破损/少件/签收异常"),
    ("来源数", (f"=COUNTA({RCP}!$A$25:$A${RC_TR_SRC-1})", len(SOURCES)), "类", "客服/平台/评价/照片/赔付/回访六源"),
    ("客诉工单数", (f"=COUNTA({DET}!$A$4:$A${D_LAST})", N_RECORDS), "条", "六源整合归集"),
    ("发货单量", (f"=SUM({VOL}!$G${V_FIRST}:$G${V_LAST})", TOTAL_VOLUME), "单", "客诉率唯一分母"),
    ("签收单量", (f"=SUM({VOL}!$H${V_FIRST}:$H${V_LAST})", VOL_TOTAL_SIGNED), "单", "妥投签收数"),
    ("整体客诉率", (f"=IF(B11>0,ROUND(B10/B11,6),0)", TOTAL_AGG["rate"]), "比率", "工单数÷发货单量"),
    ("赔付金额合计", (f"=ROUND(SUM({DET}!$O$4:$O${D_LAST}),2)", float(TOTAL_AGG["amt_total"])), "元", "索赔基数×赔付比例"),
    ("赔付率", (f"=IF(B10=0,0,ROUND(COUNTIFS({DET}!$O$4:$O${D_LAST},\">0\")/B10,6),0)", TOTAL_AGG["pay_rate"]), "比率", "赔付金额>0工单占比"),
    ("重复投诉率", (f"=IF(B10=0,0,ROUND(COUNTIFS({DET}!$Q$4:$Q${D_LAST},\"是\")/B10,6),0)", TOTAL_AGG["rep_rate"]), "比率", "30天内重复投诉占比"),
    ("高风险占比", (f"=IF(B10=0,0,ROUND(COUNTIFS({DET}!$G$4:$G${D_LAST},\"是\")/B10,6),0)", TOTAL_AGG["hr_rate"]), "比率", "冷链/奶粉/纸尿裤工单占比"),
    ("回访工单数", (f"=COUNTIFS({DET}!$R$4:$R${D_LAST},\"<>未回访\")", TOTAL_AGG["visited"]), "条", "已回访工单"),
    ("回访满意率", (f"=IF(B18=0,0,ROUND((COUNTIFS({DET}!$R$4:$R${D_LAST},\"满意\")"
     f"+COUNTIFS({DET}!$R$4:$R${D_LAST},\"基本满意\"))/B18,6),0)", TOTAL_AGG["sat_rate"]), "比率", "满意+基本满意÷已回访"),
    ("高风险承运商数", (f"=COUNTIF({CAR}!$Y${C_FIRST}:$Y${C_LAST},\"高风险\")", 3), "家", "综合评分<50判高风险"),
    ("P0立即整改数", (f"=COUNTIF({CAR}!$Z${C_FIRST}:$Z${C_LAST},\"P0-立即整改\")", 3), "家", "评分<50"),
    ("P1限期整改数", (f"=COUNTIF({CAR}!$Z${C_FIRST}:$Z${C_LAST},\"P1-限期整改\")", 1), "家", "50<=评分<65"),
    ("P2持续跟踪数", (f"=COUNTIF({CAR}!$Z${C_FIRST}:$Z${C_LAST},\"P2-持续跟踪\")", 1), "家", "65<=评分<80"),
    ("P3正常维护数", (f"=COUNTIF({CAR}!$Z${C_FIRST}:$Z${C_LAST},\"P3-正常维护\")", 1), "家", "评分>=80"),
    ("闭合校验不闭合项数", (f"=COUNTIF({CLS}!$F${CLS_FIRST}:$F${CLS_LAST},\"不闭合\")", 0), "项", "28项归集校验"),
    ("全部闭合", (f"=IF(B25=0,\"是\",\"否\")", "是"), "判定", "不闭合项数=0即全部闭合"),
]
assert len(ov_rows) == SUM_TR - 3
RATIO_ROWS = {13, 15, 16, 17, 19}     # 客诉率/赔付率/重复投诉率/高风险占比/回访满意率
for ri, (name, val, unit, note) in enumerate(ov_rows, 4):
    for col, v in enumerate([name, val, unit, note], 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri == 14:
                fmt = NUM2_FMT
            elif ri in RATIO_ROWS:
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, v, fmt=fmt)
autowidth(ws, [24, 16, 6, 56])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 十九、保存交付物并做公式缓存与语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_承运商客诉表现分析底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wbv["客诉工单明细归集"]
ws_v2 = wbv["渠道区域发货量"]
ws_x2 = wbv["承运商渠道区域交叉"]
ws_c2 = wbv["承运商客诉排名"]
ws_h2 = wbv["渠道区域客诉分析"]
ws_p2 = wbv["客诉根因品类分析"]
ws_t2 = wbv["客诉趋势分析"]
ws_k2 = wbv["归集闭合校验"]
ws_u2 = wbv["客诉分析结论总览"]

errors = []
# 1) 明细行数与金额合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_d2.cell(row=i, column=1).value)
if n_rows != N_RECORDS:
    errors.append(f"明细行数 {n_rows} != {N_RECORDS}")
sum_o = sum(D(ws_d2.cell(row=i, column=15).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(q2(sum_o) - TOTAL_AGG["amt_total"]) > Decimal("0.005"):
    errors.append(f"明细赔付金额合计 {sum_o} != {TOTAL_AGG['amt_total']}")
# 2) 承运商排名层合计=明细合计
if ws_c2.cell(row=C_LAST + 1, column=3).value != N_RECORDS:
    errors.append("承运商层工单数合计不符")
if abs(D(ws_c2.cell(row=C_LAST + 1, column=11).value) - TOTAL_AGG["amt_total"]) > Decimal("0.005"):
    errors.append("承运商层赔付金额合计不符")
# 3) 交叉层合计=明细合计
if ws_x2.cell(row=X_LAST + 1, column=9).value != N_RECORDS:
    errors.append("交叉层工单数合计不符")
# 4) 渠道/区域/根因/品类/周次/格子层工单数合计=明细
layer_checks = [
    ("渠道层", ws_h2.cell(row=CH_TR1, column=2).value),
    ("区域层", ws_h2.cell(row=CH_TR2, column=2).value),
    ("根因层", ws_p2.cell(row=RC_TR_ROOT, column=2).value),
    ("品类层", ws_p2.cell(row=RC_TR_CAT, column=3).value),
    ("周次层", ws_t2.cell(row=TR_WK_LAST, column=3).value),
    ("格子层", ws_x2.cell(row=X_LAST + 1, column=9).value),
]
for nm, v in layer_checks:
    if v != N_RECORDS:
        errors.append(f"{nm}工单数合计 {v} != {N_RECORDS}")
# 5) 闭合校验全「闭合」
for i in range(CLS_FIRST, CLS_LAST + 1):
    v = ws_k2.cell(row=i, column=6).value
    if v != "闭合":
        errors.append(f"闭合校验行{i}判定={v}")
        break
# 6) 总览关键值（B10=工单数 B11=发货量 B13=客诉率 B14=赔付金额 B26=全部闭合）
ov_checks = [
    (10, 2, N_RECORDS), (11, 2, TOTAL_VOLUME), (13, 2, TOTAL_AGG["rate"]),
    (14, 2, float(TOTAL_AGG["amt_total"])), (26, 2, "是"),
]
for rr, cc, exp in ov_checks:
    v = ws_u2.cell(row=rr, column=cc).value
    if isinstance(exp, str):
        if v != exp:
            errors.append(f"总览B{rr}={v} 期望{exp}")
    elif v is None or abs(D(v) - D(exp)) > (Decimal("0.005") if rr == 14 else Decimal("0.000001")):
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 7) 承运商排名逐行抽查 KJ（率最优）与 TX（率最差）
kj_row = ws_c2.cell(row=C_FIRST, column=3).value
if kj_row != 145:
    errors.append(f"KJ工单数 {kj_row} != 145")
tx_score = ws_c2.cell(row=C_LAST, column=22).value
if tx_score != 12:
    errors.append(f"TX综合评分 {tx_score} != 12")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 二十、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "report_date": REPORT_DATE.isoformat(),
    "records": N_RECORDS,
    "carriers": len(CARRIERS),
    "channels": len(CHANNELS),
    "regions": len(REGIONS),
    "categories": len(CATS),
    "root_causes": len(RCAUSES),
    "sources": len(SOURCES),
    "weeks": len(WEEKS),
    "cells": len(CELLS),
    "period_days": PERIOD_DAYS,
    "total_ship": TOTAL_VOLUME,
    "total_signed": VOL_TOTAL_SIGNED,
    "complaint_rate": float(TOTAL_AGG["rate"]),
    "paid_count": TOTAL_AGG["paid"],
    "paid_amount": float(TOTAL_AGG["amt_total"]),
    "pay_rate": float(TOTAL_AGG["pay_rate"]),
    "repeat_count": TOTAL_AGG["rep"],
    "repeat_rate": float(TOTAL_AGG["rep_rate"]),
    "hr_count": TOTAL_AGG["hr"],
    "hr_rate": float(TOTAL_AGG["hr_rate"]),
    "resp_avg_h": TOTAL_AGG["resp_avg"],
    "close_avg_h": TOTAL_AGG["close_avg"],
    "visited": TOTAL_AGG["visited"],
    "sat_rate": float(TOTAL_AGG["sat_rate"]),
    "week_counts": {w[0]: wk_agg[w[0]]["count"] for w in WEEKS},
    "root_shares": {k: float(v["share"]) for k, v in rc_agg.items()},
    "carrier_metrics": {
        k: {"name": CAR_BY_CODE[k]["name"], "count": car_agg[k]["count"],
            "ship": car_agg[k]["ship"], "rate": float(car_agg[k]["rate"]),
            "resp_avg": car_agg[k]["resp_avg"], "close_avg": car_agg[k]["close_avg"],
            "pay_rate": float(car_agg[k]["pay_rate"]),
            "amt_total": float(car_agg[k]["amt_total"]),
            "rep_rate": float(car_agg[k]["rep_rate"]),
            "hr_rate": float(car_agg[k]["hr_rate"]),
            "score": car_score[k]["total"], "verdict": car_score[k]["verdict"],
            "priority": car_score[k]["priority"],
            "rate_rank": car_score[k]["rate_rank"],
            "score_rank": car_score[k]["score_rank"]}
        for k in CAR_ORDER},
    "rate_ranking": _rate_sorted,
    "boundary_cases": {
        "kj_hr_rate_exact_20pct": car_agg["KJ"]["hr_rate"] == 0.20,
        "sd_rate_exact_1pct": car_agg["SD"]["rate"] == 0.010,
        "rounding_half_up_case": ROUNDING_REC["rid"],
        "rounding_base": float(ROUNDING_REC["base"]),
        "rounding_ratio": float(ROUNDING_REC["ratio"]),
        "rounding_amount": float(ROUNDING_REC["amount"]),
    },
    "attachments": [
        "附件01_承运商客诉分析任务总账.xlsx",
        "附件02_客诉分类与指标口径规范.xlsx",
        "附件03_客诉工单与赔付明细台账.xlsx",
        "附件04_渠道区域发货签收台账.xlsx",
        "附件05_客诉归集与异常判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_承运商客诉表现分析底稿.xlsx",
    "deliverable_sheets": [wsx.title for wsx in wb2.worksheets],
    "assertions": {
        "records_eq_1252": N_RECORDS == 1252,
        "cells_eq_120": len(CELLS) == 120,
        "carriers_eq_6": len(CARRIERS) == 6,
        "channels_eq_5": len(CHANNELS) == 5,
        "regions_eq_4": len(REGIONS) == 4,
        "cats_eq_7": len(CATS) == 7,
        "roots_eq_5": len(RCAUSES) == 5,
        "sources_eq_6": len(SOURCES) == 6,
        "weeks_eq_5": len(WEEKS) == 5,
        "ship_eq_120000": TOTAL_VOLUME == 120000,
        "layer_counts_closed": all(v == N_RECORDS for _, v in layer_checks),
        "closure_all_pass": all(ws_k2.cell(row=i, column=6).value == "闭合"
                                 for i in range(CLS_FIRST, CLS_LAST + 1)),
        "kj_hr_boundary_20pct": car_agg["KJ"]["hr_rate"] == 0.20,
        "sd_rate_boundary_1pct": car_agg["SD"]["rate"] == 0.010,
        "rounding_case_injected": ROUNDING_REC["rid"].startswith("TK-"),
        "p0_carriers_eq_3": sum(1 for k in CAR_ORDER if car_score[k]["priority"].startswith("P0")) == 3,
        "verdict_highrisk_eq_3": sum(1 for k in CAR_ORDER if car_score[k]["verdict"] == "高风险") == 3,
        "period_days_eq_31": PERIOD_DAYS == 31,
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
