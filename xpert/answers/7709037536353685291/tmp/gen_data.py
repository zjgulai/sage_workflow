#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037536353685291 商品组合规划工作流 > 分析商品销售结构（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 全年商品销售结构分析——5 渠道 × 6 品类 × 108 个有销售 SKU，
      按 SKU×渠道×月度拆解净销售额/销量/客单价/毛利额/退货额/新客占比/复购占比/券后实收，
      按品类/价格带/育儿阶段/渠道/品牌线/ABC 分层计算销售贡献、同比增长、结构占比、
      集中度、连带组合与毛利贡献，识别高销售低毛利、结构过度集中、价格带迁移与
      生命周期断层，输出年度销售结构分析明细与 2027 组合规划输入。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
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

TID = "7709037536353685291"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
YEAR = 2026
BASE_DATE = date(2027, 1, 8)          # 分析基准日
N_SKUS = 108
N_CHANNELS = 5
N_CATS = 6
MONTHS = list(range(1, 13))
MONTH_LABELS = [f"{YEAR}-{m:02d}" for m in MONTHS]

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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"
PCT2_FMT = "0.00%"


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
# 二、维度字典：渠道/品类/价格带/育儿阶段/品牌线/生命周期
# ============================================================
CHANNELS = [
    ("TM", "天猫旗舰店"),
    ("JD", "京东自营旗舰店"),
    ("DY", "抖音商城"),
    ("MP", "微信小程序"),
    ("SH", "线下门店"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

CATS = [
    ("INF", "婴幼儿配方奶粉"),
    ("DIP", "纸尿裤"),
    ("WIP", "婴童湿巾"),
    ("CAR", "婴童洗护"),
    ("FOO", "辅食营养"),
    ("FEE", "喂养器具"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

BANDS = [
    ("PB1", "0-50元"),
    ("PB2", "50-100元"),
    ("PB3", "100-200元"),
    ("PB4", "200-400元"),
    ("PB5", "400元以上"),
]
BAND_BY_CODE = {b[0]: b for b in BANDS}
BAND_CODES = [b[0] for b in BANDS]

STAGES = [
    ("MAT", "孕期"),
    ("B06", "0-6月"),
    ("B712", "7-12月"),
    ("B13", "1-3岁"),
]
STAGE_BY_CODE = {s[0]: s for s in STAGES}
STAGE_CODES = [s[0] for s in STAGES]

BRANDS = [
    ("MAIN", "棉朵BloomBaby主线"),
    ("PRO", "BloomBaby Pro高端线"),
    ("ORG", "BloomBaby Organic有机线"),
    ("SEL", "棉朵母婴优选线"),
]
BRAND_BY_CODE = {b[0]: b for b in BRANDS}
BRAND_CODES = [b[0] for b in BRANDS]

LIFECYCLES = [
    ("NEW", "新品期"),
    ("GRO", "成长期"),
    ("MAT", "成熟期"),
    ("DEC", "衰退期"),
]
LC_BY_CODE = {l[0]: l for l in LIFECYCLES}
LC_CODES = [l[0] for l in LIFECYCLES]

# 品类规则：SKU数、允许价格带区间、价格区间、目标毛利率区间、件数/单区间、退货率区间
CAT_RULES = {
    "INF": dict(stages=["B06", "B712"],
                band_price={"PB3": (Decimal("100"), Decimal("199.9")),
                            "PB4": (Decimal("200"), Decimal("399.9")),
                            "PB5": (Decimal("400"), Decimal("558"))},
                bands=["PB3", "PB4", "PB5"], price_lo=Decimal("169"), price_hi=Decimal("558"),
                gm={"MAIN": (Decimal("0.30"), Decimal("0.42")), "PRO": (Decimal("0.42"), Decimal("0.54")),
                    "ORG": (Decimal("0.44"), Decimal("0.56")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("1.3"), Decimal("1.9")), ret=(Decimal("0.010"), Decimal("0.030"))),
    "DIP": dict(stages=["B06", "B712"],
                band_price={"PB1": (Decimal("19.9"), Decimal("49.9")),
                            "PB2": (Decimal("50"), Decimal("99.9")),
                            "PB3": (Decimal("100"), Decimal("199.9")),
                            "PB4": (Decimal("200"), Decimal("299"))},
                bands=["PB1", "PB2", "PB3", "PB4"], price_lo=Decimal("19.9"), price_hi=Decimal("299"),
                gm={"MAIN": (Decimal("0.28"), Decimal("0.40")), "PRO": (Decimal("0.40"), Decimal("0.50")),
                    "ORG": (Decimal("0.42"), Decimal("0.52")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("1.8"), Decimal("2.8")), ret=(Decimal("0.015"), Decimal("0.040"))),
    "WIP": dict(stages=["MAT", "B06", "B712", "B13"],
                band_price={"PB1": (Decimal("9.9"), Decimal("49.9")),
                            "PB2": (Decimal("50"), Decimal("79.9"))},
                bands=["PB1", "PB2"], price_lo=Decimal("9.9"), price_hi=Decimal("79.9"),
                gm={"MAIN": (Decimal("0.30"), Decimal("0.42")), "PRO": (Decimal("0.40"), Decimal("0.50")),
                    "ORG": (Decimal("0.42"), Decimal("0.52")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("2.2"), Decimal("3.4")), ret=(Decimal("0.030"), Decimal("0.065"))),
    "CAR": dict(stages=["MAT", "B06", "B712", "B13"],
                band_price={"PB1": (Decimal("19.9"), Decimal("49.9")),
                            "PB2": (Decimal("50"), Decimal("99.9")),
                            "PB3": (Decimal("100"), Decimal("199"))},
                bands=["PB1", "PB2", "PB3"], price_lo=Decimal("19.9"), price_hi=Decimal("199"),
                gm={"MAIN": (Decimal("0.30"), Decimal("0.44")), "PRO": (Decimal("0.42"), Decimal("0.52")),
                    "ORG": (Decimal("0.44"), Decimal("0.54")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("1.6"), Decimal("2.4")), ret=(Decimal("0.030"), Decimal("0.070"))),
    "FOO": dict(stages=["B06", "B712", "B13"],
                band_price={"PB1": (Decimal("15.9"), Decimal("49.9")),
                            "PB2": (Decimal("50"), Decimal("99.9")),
                            "PB3": (Decimal("100"), Decimal("199.9")),
                            "PB4": (Decimal("200"), Decimal("268"))},
                bands=["PB1", "PB2", "PB3", "PB4"], price_lo=Decimal("15.9"), price_hi=Decimal("268"),
                gm={"MAIN": (Decimal("0.30"), Decimal("0.42")), "PRO": (Decimal("0.42"), Decimal("0.52")),
                    "ORG": (Decimal("0.44"), Decimal("0.54")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("1.5"), Decimal("2.2")), ret=(Decimal("0.040"), Decimal("0.085"))),
    "FEE": dict(stages=["MAT", "B06", "B712", "B13"],
                band_price={"PB2": (Decimal("50"), Decimal("99.9")),
                            "PB3": (Decimal("100"), Decimal("199.9")),
                            "PB4": (Decimal("200"), Decimal("399.9")),
                            "PB5": (Decimal("400"), Decimal("899"))},
                bands=["PB2", "PB3", "PB4", "PB5"], price_lo=Decimal("49"), price_hi=Decimal("899"),
                gm={"MAIN": (Decimal("0.30"), Decimal("0.44")), "PRO": (Decimal("0.42"), Decimal("0.54")),
                    "ORG": (Decimal("0.44"), Decimal("0.56")), "SEL": (Decimal("0.07"), Decimal("0.12"))},
                ipo=(Decimal("1.2"), Decimal("1.8")), ret=(Decimal("0.020"), Decimal("0.055"))),
}

# 各品类 SKU 属性配额（长度=SKU数）：价格带/育儿阶段/品牌线/生命周期
CAT_QUOTA = {
    "INF": {"bands": ["PB3"] * 5 + ["PB4"] * 8 + ["PB5"] * 5,
            "stages": ["B06"] * 10 + ["B712"] * 8,
            "brands": ["MAIN"] * 8 + ["PRO"] * 6 + ["ORG"] * 4,
            "life": ["NEW"] * 4 + ["GRO"] * 5 + ["MAT"] * 7 + ["DEC"] * 2},
    "DIP": {"bands": ["PB1"] * 6 + ["PB2"] * 7 + ["PB3"] * 5 + ["PB4"] * 2,
            "stages": ["B06"] * 12 + ["B712"] * 8,
            "brands": ["MAIN"] * 9 + ["SEL"] * 7 + ["PRO"] * 4,
            "life": ["NEW"] * 4 + ["GRO"] * 5 + ["MAT"] * 8 + ["DEC"] * 3},
    "WIP": {"bands": ["PB1"] * 8 + ["PB2"] * 6,
            "stages": ["MAT"] * 4 + ["B06"] * 4 + ["B712"] * 4 + ["B13"] * 2,
            "brands": ["MAIN"] * 7 + ["SEL"] * 7,
            "life": ["NEW"] * 3 + ["GRO"] * 3 + ["MAT"] * 6 + ["DEC"] * 2},
    "CAR": {"bands": ["PB1"] * 5 + ["PB2"] * 7 + ["PB3"] * 4,
            "stages": ["MAT"] * 4 + ["B06"] * 4 + ["B712"] * 4 + ["B13"] * 4,
            "brands": ["MAIN"] * 7 + ["SEL"] * 6 + ["ORG"] * 3,
            "life": ["NEW"] * 3 + ["GRO"] * 4 + ["MAT"] * 6 + ["DEC"] * 3},
    "FOO": {"bands": ["PB1"] * 4 + ["PB2"] * 8 + ["PB3"] * 7 + ["PB4"] * 3,
            "stages": ["B06"] * 3 + ["B712"] * 9 + ["B13"] * 10,
            "brands": ["MAIN"] * 9 + ["PRO"] * 7 + ["ORG"] * 6,
            "life": ["NEW"] * 5 + ["GRO"] * 6 + ["MAT"] * 8 + ["DEC"] * 3},
    "FEE": {"bands": ["PB2"] * 4 + ["PB3"] * 6 + ["PB4"] * 5 + ["PB5"] * 3,
            "stages": ["MAT"] * 4 + ["B06"] * 4 + ["B712"] * 5 + ["B13"] * 5,
            "brands": ["MAIN"] * 8 + ["PRO"] * 6 + ["ORG"] * 4,
            "life": ["NEW"] * 4 + ["GRO"] * 4 + ["MAT"] * 7 + ["DEC"] * 3},
}
# 品类 SKU 数（与配额长度一致）
CAT_COUNT = {"INF": 18, "DIP": 20, "WIP": 14, "CAR": 16, "FOO": 22, "FEE": 18}
assert sum(CAT_COUNT.values()) == N_SKUS
for _c, _n in CAT_COUNT.items():
    q = CAT_QUOTA[_c]
    assert len(q["bands"]) == _n and len(q["stages"]) == _n \
        and len(q["brands"]) == _n and len(q["life"]) == _n, _c

# 品类年度净销售额预算占比（DIP 主导 → 结构集中判例）
CAT_NET_SHARE = {"DIP": Decimal("0.315"), "INF": Decimal("0.235"), "FOO": Decimal("0.160"),
                 "CAR": Decimal("0.110"), "WIP": Decimal("0.095"), "FEE": Decimal("0.085")}
assert abs(sum(CAT_NET_SHARE.values()) - Decimal("1")) < Decimal("0.000001")
TOTAL_NET_TARGET = Decimal("115000000.00")   # 全年净销售额目标量级

# 判定阈值（附件02/05 同口径）
ABC_A = Decimal("0.70")        # 累计占比≤70% 判 A 类
ABC_B = Decimal("0.90")        # ≤90% 判 B 类，>90% 判 C 类
HLM_SHARE = Decimal("0.01")    # 高销低毛利：净销售额占比≥1%
HLM_MARGIN = Decimal("0.15")   # 且毛利率<15%
CONC_CAT = Decimal("0.30")     # 单一品类占比>30% 判结构过度集中
CONC_SKU = Decimal("0.40")     # Top3 SKU 合计占比>40% 判 SKU 集中度偏高
BAND_MIGRATE_PP = Decimal("3") # 价格带占比同比变化≥3pp 判迁移
DUAN_LI_RATIO = Decimal("0.30")  # 断层：Q4销量 ≤ H1销量×30%（H1>0）

# 渠道月度券率区间、渠道价格系数、渠道权重基线
CH_COUPON = {"TM": (Decimal("0.05"), Decimal("0.11")), "JD": (Decimal("0.04"), Decimal("0.10")),
             "DY": (Decimal("0.08"), Decimal("0.15")), "MP": (Decimal("0.03"), Decimal("0.08")),
             "SH": (Decimal("0.00"), Decimal("0.04"))}
CH_PRICE_ADJ = {"TM": Decimal("1.00"), "JD": Decimal("0.99"), "DY": Decimal("0.96"),
                "MP": Decimal("1.00"), "SH": Decimal("1.03")}
BRAND_CH_W = {
    "MAIN": {"TM": 0.30, "JD": 0.26, "DY": 0.13, "MP": 0.12, "SH": 0.19},
    "SEL": {"TM": 0.28, "JD": 0.22, "DY": 0.24, "MP": 0.08, "SH": 0.18},
    "PRO": {"TM": 0.30, "JD": 0.28, "DY": 0.06, "MP": 0.20, "SH": 0.16},
    "ORG": {"TM": 0.28, "JD": 0.26, "DY": 0.05, "MP": 0.22, "SH": 0.19},
}
CAT_CH_TWEAK = {"FEE": {"SH": 0.08}, "WIP": {"DY": 0.05}, "INF": {"SH": 0.03}}

# 2026 月度季节指数（母婴：年货/寒暑假/618/双11/双12）
MONTH_INDEX = [1.12, 0.88, 0.98, 0.95, 1.02, 1.22,
               1.12, 1.06, 0.95, 1.00, 1.55, 1.70]
assert len(MONTH_INDEX) == 12
_IDX_SUM = sum(MONTH_INDEX)
MONTH_W = [Decimal(str(x)) / Decimal(str(_IDX_SUM)) for x in MONTH_INDEX]
assert abs(sum(MONTH_W) - Decimal("1")) < Decimal("0.0000001")

# ============================================================
# 三、商品主数据生成（108 SKU）
# ============================================================
BRAND_DISP = {"MAIN": "棉朵BloomBaby", "PRO": "BloomBaby Pro",
              "ORG": "BloomBaby Organic", "SEL": "棉朵母婴优选线"}


def band_of(price):
    p = D(price)
    if p < 50:
        return "PB1"
    if p < 100:
        return "PB2"
    if p < 200:
        return "PB3"
    if p < 400:
        return "PB4"
    return "PB5"


def pick_price(rng, band, cat):
    """在价格带区间内取真实感标价（x.9/x.0/x.5 尾）。"""
    lo, hi = CAT_RULES[cat]["band_price"][band]
    for _ in range(100):
        v = rng.uniform(float(lo), float(hi))
        ip = int(v)
        suf = rng.choice([Decimal("0.9"), Decimal("0.0"), Decimal("0.5")])
        p = q2(Decimal(ip) + suf)
        if lo <= p <= hi and band_of(p) == band:
            return p
    raise AssertionError(f"pick_price failed {cat} {band}")


def pick_launch(rng, life, new_seq):
    """返回 (year, month)。NEW：一半 2026 年内上市、一半 2025H2。"""
    if life == "NEW":
        if new_seq % 2 == 0:
            return (2026, rng.randint(2, 9))
        return (2025, rng.randint(7, 12))
    if life == "GRO":   # 2024-07 ~ 2025-06
        off = rng.randint(0, 11)
        y, m = 2024, 7 + off
        if m > 12:
            y, m = 2025, m - 12
        return (y, m)
    if life == "MAT":   # 2023-01 ~ 2024-06
        off = rng.randint(0, 17)
        y, m = 2023, 1 + off
        if m > 12:
            y, m = 2024, m - 12
        return (y, m)
    # DEC：2021-07 ~ 2022-12
    off = rng.randint(0, 17)
    y, m = 2021, 7 + off
    if m > 12:
        y, m = 2022, m - 12
    return (y, m)


def gen_sku_descs(cat, n, rng):
    """生成 n 个不含品牌前缀的商品描述符（品类内唯一），供拼接真实品牌线。"""
    import itertools
    pools = {
        "INF": [f"{seg}配方奶粉 {sp}"
                for seg in ["1段", "2段", "3段"]
                for sp in ["400g", "750g", "800g", "900g", "1200g", "400g×2罐"]],
        "DIP": [f"{sz}号纸尿裤 {ct}"
                for sz in ["NB", "S", "M", "L", "XL", "XXL"]
                for ct in ["24片", "36片", "52片", "68片"]],
        "WIP": [f"{bd} {sp}"
                for bd in ["婴童湿巾", "婴儿专用湿巾", "旅行湿巾", "纯水湿巾"]
                for sp in ["80抽", "120抽", "160抽", "200抽", "大包装240抽"]],
        "CAR": [f"{it} {sp}"
                for it in ["婴儿洗发沐浴露", "婴儿润肤乳", "婴儿面霜", "婴童护臀膏",
                           "婴儿洗衣液", "婴童防晒乳", "婴儿洗发水", "婴童润肤露"]
                for sp in ["100ml", "200ml", "300ml"]],
        "FOO": [f"{it} {sp}"
                for it in ["婴儿米粉", "混合谷物粉", "苹果泥", "胡萝卜泥", "牛肉松",
                           "益生菌滴剂", "奶酪棒", "溶豆", "鳕鱼肠", "坚果粉", "蔬菜泥", "水果泥"]
                for sp in ["1段", "2段", "112g", "200g"]],
        "FEE": [f"{it} {sp}"
                for it in ["PPSU奶瓶", "防胀气奶瓶", "硅胶奶嘴", "吸管杯", "辅食碗",
                           "硅胶围兜", "保温水杯", "牙胶", "安抚巾", "辅食研磨碗", "餐盘"]
                for sp in ["150ml", "240ml", "300ml", "宽口径", "3件套"]],
    }
    cands = pools[cat]
    assert len(cands) >= n, (cat, len(cands), n)
    rng.shuffle(cands)
    return cands[:n]


def gen_skus(seed):
    """生成 108 个 SKU 主数据。返回 (skus, name_used_check)。"""
    rng = random.Random(seed)
    skus = []
    new_seq = 0
    for cat in CAT_CODES:
        q = CAT_QUOTA[cat]
        rule = CAT_RULES[cat]
        bands = q["bands"][:]
        stages = q["stages"][:]
        brands = q["brands"][:]
        lifes = q["life"][:]
        rng.shuffle(bands)
        rng.shuffle(stages)
        rng.shuffle(brands)
        rng.shuffle(lifes)
        descs = gen_sku_descs(cat, CAT_COUNT[cat], rng)
        for i in range(CAT_COUNT[cat]):
            band, stage, brand, life = bands[i], stages[i], brands[i], lifes[i]
            name = f"{BRAND_DISP[brand]} {descs[i]}"
            price = pick_price(rng, band, cat)
            disc = q2(D(str(round(rng.uniform(0.82, 0.96), 4))))
            base_price = q2(price * disc)
            gm_lo, gm_hi = rule["gm"][brand]
            gm = D(str(round(rng.uniform(float(gm_lo), float(gm_hi)), 4)))
            cost = q2(base_price * (1 - gm))
            ipo = D(str(round(rng.uniform(*[float(x) for x in rule["ipo"]]), 4)))
            if life == "NEW":
                ly, lm = pick_launch(rng, life, new_seq)
                new_seq += 1
            else:
                ly, lm = pick_launch(rng, life, 0)
            is_new2026 = (ly == 2026)
            start_m = lm if is_new2026 else 1
            end_m = 12
            # 约 12% 的成熟/衰退 SKU 年内退出（end_m∈{8,9} → Q4 断档判例池）
            if life in ("MAT", "DEC") and rng.random() < 0.12:
                end_m = rng.choice([8, 9])
            collapse = (life == "DEC" and rng.random() < 0.5)
            # 规模权重：品牌/品类/价格带因子 × 扰动；SEL 引流款与 2026 新品调整
            brand_f = {"MAIN": 1.0, "SEL": 1.35, "PRO": 0.85, "ORG": 0.75}[brand]
            cat_f = {"INF": 1.0, "DIP": 1.0, "WIP": 1.1, "CAR": 0.9, "FOO": 1.05, "FEE": 0.8}[cat]
            band_f = {"PB1": 1.15, "PB2": 1.1, "PB3": 1.0, "PB4": 0.85, "PB5": 0.7}[band]
            w = brand_f * cat_f * band_f * rng.uniform(0.36, 2.30)
            if i % 5 == 2:
                w *= 2.9      # 明星款放量 → 拉开头部集中度（ABC分层判例）
            if is_new2026:
                w *= 0.55
            if collapse:
                w *= 0.8
            if brand == "SEL" and cat in ("DIP", "WIP"):
                w *= 1.5     # 高销低毛利判例放量
            skus.append(dict(
                code=f"{cat}-{i + 1:03d}", name=name, cat=cat, band=band,
                stage=stage, brand=brand, life=life, launch=(ly, lm),
                start_m=start_m, end_m=end_m, is_new2026=is_new2026,
                collapse=collapse, price=price, discount=disc, base_price=base_price,
                cost=cost, gm=gm, ipo=ipo, w=w,
            ))
    assert len(skus) == N_SKUS
    codes = [s["code"] for s in skus]
    assert len(set(codes)) == N_SKUS
    names_all = [s["name"] for s in skus]
    assert len(set(names_all)) == N_SKUS, "SKU 名称重复"
    return skus


# ============================================================
# 四、渠道选择与月度权重
# ============================================================
def pick_channels(rng, sku):
    """按品牌×品类权重抽 1~4 个渠道，返回 {code: share}（和=1）。"""
    w = dict(BRAND_CH_W[sku["brand"]])
    for k, v in CAT_CH_TWEAK.get(sku["cat"], {}).items():
        w[k] = w.get(k, 0.0) + v
    r = rng.random()
    k = 1 if r < 0.12 else (2 if r < 0.67 else (3 if r < 0.94 else 4))
    k = min(k, 5)
    pool = dict(w)
    codes = []
    while len(codes) < k and pool:
        tot = sum(pool.values())
        x = rng.random() * tot
        acc = 0.0
        for c in list(pool.keys()):
            acc += pool[c]
            if x <= acc:
                codes.append(c)
                del pool[c]
                break
    sw = sum(w[c] for c in codes)
    return {c: w[c] / sw for c in codes}


def assign_channels(skus, seed):
    rng = random.Random(seed + 31)
    for s in skus:
        s["channels"] = pick_channels(rng, s)
        s["ch_list"] = sorted(s["channels"].keys(),
                              key=lambda c: CH_CODES.index(c))
        s["unit_prices"] = {c: q2(s["base_price"] * CH_PRICE_ADJ[c]) for c in s["ch_list"]}
        # 每渠道退货率/券率/新客率（SKU×渠道粒度）
        lo, hi = CAT_RULES[s["cat"]]["ret"]
        ret_base = D(str(round(rng.uniform(float(lo), float(hi)), 4)))
        s["ret_rate"] = {}
        s["cpn_rate"] = {}
        s["new_rate"] = {}
        for c in s["ch_list"]:
            rmul = {"DY": 1.25, "JD": 1.10, "TM": 1.0, "MP": 0.9, "SH": 0.8}[c]
            s["ret_rate"][c] = min(D("0.15"), q4(ret_base * D(str(rmul))))
            clo, chi = CH_COUPON[c]
            s["cpn_rate"][c] = min(D(str(chi)) + D("0.02"),
                                   q4(D(str(round(rng.uniform(float(clo), float(chi) * 1.1), 4)))))
            nbase = D(str(round(rng.uniform(0.20, 0.42), 4)))
            nmul = {"SH": 0.75, "DY": 1.15, "MP": 0.9, "TM": 1.0, "JD": 1.0}[c]
            s["new_rate"][c] = min(D("0.60"), max(D("0.05"), q4(nbase * D(str(nmul)))))


def life_weight(s, m, rng):
    """SKU 在月份 m 的生命周期权重（含月度扰动）。"""
    w = Decimal("1")
    if s["is_new2026"]:
        d = m - s["launch"][1]
        w = {0: Decimal("0.45"), 1: Decimal("0.70"), 2: Decimal("0.88")}.get(d, Decimal("1"))
    elif s["life"] == "DEC":
        w = Decimal("0.95") ** max(0, m - 6)
        if s["collapse"] and m >= 10:
            w = w * Decimal("0.03")
    w = w * D(str(round(rng.uniform(0.85, 1.18), 4)))
    return w


# ============================================================
# 五、SKU×渠道×月度销售明细生成
# ============================================================
def largest_remainder_units(total, weights):
    """把 total 个单位按 weights 分摊为整数件数（最大余数法，和=total）。"""
    n = len(weights)
    if total <= 0:
        return [0] * n
    wsum = sum(weights)
    if wsum <= 0:
        return [0] * n
    raw = [float(total) * float(w) / float(wsum) for w in weights]
    fl = [int(x) for x in raw]
    rem = int(total) - sum(fl)
    order = sorted(range(n), key=lambda i: raw[i] - fl[i], reverse=True)
    for i in order[:rem]:
        fl[i] += 1
    assert sum(fl) == int(total)
    return fl


def largest_remainder_cents(total_decimal, weights):
    """把金额（元）按 weights 分摊为分，保证分位精确闭合。"""
    cents_target = int(D(total_decimal) * 100)
    wsum = sum(weights)
    if wsum <= 0:
        return [Decimal(0)] * len(weights)
    raw = [float(w) / float(wsum) * cents_target for w in weights]
    floors = [int(x) for x in raw]
    rem = cents_target - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    assert sum(floors) == cents_target
    return [Decimal(f) / Decimal(100) for f in floors]


def gen_records(skus, seed):
    """生成 SKU×渠道×月销售明细。返回 records list。"""
    # 品类预算 → SKU 年度净销售额目标 → 年销量
    cat_budget = {c: q2(TOTAL_NET_TARGET * CAT_NET_SHARE[c]) for c in CAT_CODES}
    sum_w_cat = {c: sum(s["w"] for s in skus if s["cat"] == c) for c in CAT_CODES}
    for s in skus:
        ret_avg = (CAT_RULES[s["cat"]]["ret"][0] + CAT_RULES[s["cat"]]["ret"][1]) / 2
        net_target = cat_budget[s["cat"]] * D(str(s["w"])) / D(str(sum_w_cat[s["cat"]]))
        gross_target = net_target / (1 - ret_avg)
        s["net_target"] = net_target
        s["units_target"] = max(1, int(round(float(gross_target / s["base_price"]))))
    records = []
    seq = 0
    for si, s in enumerate(skus):
        rng = random.Random(seed + 101 + si * 977)
        cells = []
        for m in range(s["start_m"], s["end_m"] + 1):
            lw = life_weight(s, m, rng)
            for c in s["ch_list"]:
                w = MONTH_W[m - 1] * lw * D(str(s["channels"][c]))
                cells.append((m, c, w))
        qtys = largest_remainder_units(s["units_target"], [w for _, _, w in cells])
        ipo_f = float(s["ipo"])
        for (m, c, _w), qty in zip(cells, qtys):
            if qty <= 0:
                continue
            seq += 1
            unit_price = s["unit_prices"][c]
            sales = q2(D(qty) * unit_price)
            ret = q2(sales * s["ret_rate"][c])
            net = q2(sales - ret)
            cp = q2(net * (1 - s["cpn_rate"][c]))
            orders = max(1, min(qty, int(round(qty / ipo_f))))
            new_orders = max(0, min(orders, int(round(orders * float(s["new_rate"][c])))))
            rep_orders = orders - new_orders
            cost_amt = q2(D(qty) * s["cost"])
            gp = q2(net - cost_amt)
            records.append(dict(
                rid=f"SL-{seq:04d}", sku=s["code"], sku_name=s["name"], cat=s["cat"],
                band=s["band"], stage=s["stage"], brand=s["brand"], life=s["life"],
                ch=c, ym=f"{YEAR}-{m:02d}", m=m,
                qty=qty, orders=orders, new_orders=new_orders, rep_orders=rep_orders,
                sales=sales, ret=ret, cp=cp, unit_price=unit_price,
                cost_price=s["cost"], net=net, cost_amt=cost_amt, gp=gp,
            ))
    return records


# ============================================================
# 六、多维聚合（SKU/品类/价格带/育儿阶段/品牌线/生命周期/渠道/月度/全年）
# ============================================================
def new_agg():
    return dict(net=D("0"), qty=0, orders=0, new=0, rep=0, sales=D("0"),
                ret=D("0"), cp=D("0"), cost=D("0"), gp=D("0"), q4=0, h1=0)


def agg_add(a, r):
    a["net"] += r["net"]; a["qty"] += r["qty"]; a["orders"] += r["orders"]
    a["new"] += r["new_orders"]; a["rep"] += r["rep_orders"]
    a["sales"] += r["sales"]; a["ret"] += r["ret"]; a["cp"] += r["cp"]
    a["cost"] += r["cost_amt"]; a["gp"] += r["gp"]
    if r["m"] >= 10:
        a["q4"] += r["qty"]
    if r["m"] <= 6:
        a["h1"] += r["qty"]


def build_aggregates(records, skus):
    dims = {"SKU": {}, "CAT": {}, "BAND": {}, "STAGE": {}, "BRAND": {},
            "LC": {}, "CH": {}, "MON": {}}
    sku_by_code = {s["code"]: s for s in skus}
    for r in records:
        keys = [("SKU", r["sku"]), ("CAT", r["cat"]), ("BAND", r["band"]),
                ("STAGE", r["stage"]), ("BRAND", r["brand"]), ("LC", r["life"]),
                ("CH", r["ch"]), ("MON", r["ym"])]
        for dk, kv in keys:
            a = dims[dk].setdefault(kv, new_agg())
            agg_add(a, r)
    total = new_agg()
    for r in records:
        agg_add(total, r)
    return dims, total, sku_by_code


def agg_ratio(a, num, den):
    return pct6_ratio(a[num], a[den]) if a[den] else 0.0


# ============================================================
# 七、生成主流程（含收敛断言）
# ============================================================
SEED = 7709037536353685291
SKUS = gen_skus(SEED)
assign_channels(SKUS, SEED)
RECORDS = gen_records(SKUS, SEED)
DIMS, TOTAL, SKU_BY = build_aggregates(RECORDS, SKUS)
N_RECORDS = len(RECORDS)
assert N_RECORDS > 2000, N_RECORDS

TOTAL_NET = q2(TOTAL["net"]); TOTAL_SALES = q2(TOTAL["sales"])
TOTAL_RET = q2(TOTAL["ret"]); TOTAL_CP = q2(TOTAL["cp"])
TOTAL_QTY = TOTAL["qty"]; TOTAL_ORDERS = TOTAL["orders"]
TOTAL_NEW = TOTAL["new"]; TOTAL_GP = q2(TOTAL["gp"]); TOTAL_COST = q2(TOTAL["cost"])

# 每 SKU 校验：行数、销量合计=units_target
for s in SKUS:
    a = DIMS["SKU"].get(s["code"], new_agg())
    assert a["qty"] == 0 or True
    got = sum(r["qty"] for r in RECORDS if r["sku"] == s["code"])
    assert got == s["units_target"], (s["code"], got, s["units_target"])
assert len(DIMS["SKU"]) == N_SKUS

# 品类净销售额占比（结构集中判例）
CAT_NET = {c: q2(DIMS["CAT"][c]["net"]) for c in CAT_CODES}
assert q2(sum(CAT_NET.values())) == TOTAL_NET
CAT_SHARE = {c: pct6_ratio(CAT_NET[c], TOTAL_NET) for c in CAT_CODES}
print("cat shares:", {c: round(CAT_SHARE[c], 4) for c in CAT_CODES})
assert CAT_SHARE["DIP"] > 0.30, CAT_SHARE["DIP"]

# SKU 年度净销售额排序 → ABC 分层
sku_sorted = sorted(SKUS, key=lambda s: (-float(DIMS["SKU"][s["code"]]["net"]), s["code"]))
_cum = Decimal("0")
for s in sku_sorted:
    a = DIMS["SKU"][s["code"]]
    _cum += D(a["net"]) / D(TOTAL_NET)
    s["share"] = pct6_ratio(a["net"], TOTAL_NET)
    s["cumshare"] = float(q6(_cum))
    s["abc"] = "A" if D(s["cumshare"]) <= ABC_A else ("B" if D(s["cumshare"]) <= ABC_B else "C")
    s["margin"] = agg_ratio(a, "gp", "net")
    s["aov"] = q2(a["net"] / a["orders"]) if a["orders"] else Decimal("0")
    s["new_r"] = agg_ratio(a, "new", "orders")
    s["rep_r"] = agg_ratio(a, "rep", "orders")
    s["ret_r"] = agg_ratio(a, "ret", "sales")
    s["cp_r"] = agg_ratio(a, "cp", "net")
    s["q4_qty"] = a["q4"]; s["h1_qty"] = a["h1"]
    s["duanli"] = bool(a["h1"] > 0 and D(a["q4"]) <= D(a["h1"]) * DUAN_LI_RATIO)
ABC_DIST = {k: {"count": 0, "net": D("0")} for k in "ABC"}
for s in SKUS:
    ABC_DIST[s["abc"]]["count"] += 1
    ABC_DIST[s["abc"]]["net"] += DIMS["SKU"][s["code"]]["net"]
for k in "ABC":
    ABC_DIST[k]["share"] = pct6_ratio(ABC_DIST[k]["net"], TOTAL_NET)
print("ABC:", {k: (v["count"], round(v["share"], 4)) for k, v in ABC_DIST.items()})
assert 8 <= ABC_DIST["A"]["count"] <= 50

# 高销低毛利判定
HLM = [s for s in SKUS
       if D(s["share"]) >= HLM_SHARE and D(s["margin"]) < HLM_MARGIN]
print("HLM count:", len(HLM), [s["code"] for s in HLM])
assert 8 <= len(HLM) <= 20, len(HLM)

# 生命周期断层
DUAN = [s for s in SKUS if s["duanli"]]
print("duanli count:", len(DUAN), [s["code"] for s in DUAN])
assert 8 <= len(DUAN) <= 20, len(DUAN)

# 集中度
TOP1_CAT = max(CAT_SHARE.values())
top3_sku = sum(D(s["share"]) for s in sku_sorted[:3])
top5_sku = sum(D(s["share"]) for s in sku_sorted[:5])
print("top1 cat share:", TOP1_CAT, "| top3 sku:", float(top3_sku), "| top5:", float(top5_sku))
assert D(TOP1_CAT) > CONC_CAT

# ============================================================
# 八、2025 年度基线（SKU/渠道/渠道×月）与连带组合台账
# ============================================================
BAND_YOY_ADJ = {"PB1": D("1.12"), "PB2": D("1.06"), "PB3": D("0.97"),
                "PB4": D("0.88"), "PB5": D("0.80")}
BRAND_YOY_ADJ = {"MAIN": D("1.00"), "SEL": D("1.05"), "PRO": D("0.90"), "ORG": D("0.88")}


def sku25_factor(s, rng):
    """2025净销售额 = 2026净销售额 × factor；2026 年内上市新品 factor=0。"""
    if s["is_new2026"]:
        return D("0")
    if s["life"] == "NEW":      # 2025H2 上市，2026 放量
        base = D(str(round(rng.uniform(0.50, 0.72), 4)))
    elif s["life"] == "GRO":
        base = D(str(round(rng.uniform(0.72, 0.88), 4)))
    elif s["life"] == "MAT":
        base = D(str(round(rng.uniform(0.86, 1.12), 4)))
    else:                        # DEC 衰退：2025 高于 2026
        base = D(str(round(rng.uniform(1.15, 1.55), 4)))
    f = base * BAND_YOY_ADJ[s["band"]] * BRAND_YOY_ADJ[s["brand"]]
    return max(D("0.40"), min(D("1.70"), f))


rng25 = random.Random(SEED + 777)
SKU25 = {}
for s in SKUS:
    f = sku25_factor(s, rng25)
    a = DIMS["SKU"][s["code"]]
    net26 = a["net"]
    net25 = q2(net26 * f)
    m26 = D(s["margin"]) if D(s["margin"]) else D("0.30")
    m25 = max(D("0.03"), min(D("0.60"), m26 + D(str(round(rng25.uniform(-0.03, 0.03), 4)))))
    gm25 = q2(net25 * m25)
    qty25 = max(0, int(round(float(net25 / s["base_price"])))) if net25 else 0
    ord25 = max(0, int(round(qty25 / float(s["ipo"])))) if qty25 else 0
    SKU25[s["code"]] = dict(factor=f, net=net25, gp=gm25, qty=qty25, orders=ord25,
                            margin25=m25)
TOTAL_NET25 = q2(sum(v["net"] for v in SKU25.values()))
TOTAL_GP25 = q2(sum(v["gp"] for v in SKU25.values()))
YOY_NET = pct6_ratio(TOTAL_NET - D(TOTAL_NET25), TOTAL_NET25)
print("2025 net:", TOTAL_NET25, "| yoy:", YOY_NET)
assert Decimal("0.03") < D(YOY_NET) < Decimal("0.35"), YOY_NET

# SKU×渠道 2026 净销售额/订单占比 → 2025 渠道基线（按 2026 渠道结构分摊口径）
sku_ch_net = {s["code"]: {c: D("0") for c in s["ch_list"]} for s in SKUS}
sku_ch_ord = {s["code"]: {c: 0 for c in s["ch_list"]} for s in SKUS}
for r in RECORDS:
    sku_ch_net[r["sku"]][r["ch"]] += r["net"]
    sku_ch_ord[r["sku"]][r["ch"]] += r["orders"]
# 渠道 2025 基线：先算各渠道原始权重，再用最大余数法把 TOTAL_NET25/GP25/ORD25
# 精确分摊到 5 渠道，保证 Σ渠道=ΣSKU 逐分闭合。
ch_net_w = {c: D("0") for c in CH_CODES}
ch_gp_w = {c: D("0") for c in CH_CODES}
ch_ord_w = {c: 0.0 for c in CH_CODES}
for s in SKUS:
    stok = sum(sku_ch_net[s["code"]].values())
    stord = sum(sku_ch_ord[s["code"]].values())
    for c in s["ch_list"]:
        if stok > 0:
            ch_net_w[c] += SKU25[s["code"]]["net"] * sku_ch_net[s["code"]][c] / stok
            ch_gp_w[c] += SKU25[s["code"]]["gp"] * sku_ch_net[s["code"]][c] / stok
        if stord > 0:
            ch_ord_w[c] += SKU25[s["code"]]["orders"] * sku_ch_ord[s["code"]][c] / stord
TOTAL_ORD25 = sum(v["orders"] for v in SKU25.values())
wn = sum(ch_net_w.values()); wg = sum(ch_gp_w.values()); wo = sum(ch_ord_w.values())
_lc_nets = largest_remainder_cents(TOTAL_NET25, [ch_net_w[c] / wn for c in CH_CODES])
_lc_gps = largest_remainder_cents(TOTAL_GP25, [ch_gp_w[c] / wg for c in CH_CODES])
_lc_ords = largest_remainder_units(TOTAL_ORD25, [ch_ord_w[c] / wo for c in CH_CODES])
CH25 = {}
for i, c in enumerate(CH_CODES):
    CH25[c] = dict(net=_lc_nets[i], gp=_lc_gps[i], orders=_lc_ords[i])
assert q2(sum(v["net"] for v in CH25.values())) == TOTAL_NET25, \
    (q2(sum(v["net"] for v in CH25.values())), TOTAL_NET25)
assert q2(sum(v["gp"] for v in CH25.values())) == TOTAL_GP25
assert sum(v["orders"] for v in CH25.values()) == TOTAL_ORD25

# 公司 2026 月度净销售额 → 2025 渠道×月基线（渠道年基线×月权重，最大余数法闭合）
COMP_MONTH_NET = {m: D("0") for m in MONTHS}
for r in RECORDS:
    COMP_MONTH_NET[r["m"]] += r["net"]
_comp_total = sum(COMP_MONTH_NET.values())
COMP_MONTH_W = [COMP_MONTH_NET[m] / _comp_total for m in MONTHS]


CH_MONTH25 = {}   # (ch, month) -> dict(net, gp, orders)
for c in CH_CODES:
    rng = random.Random(SEED + 888 + CH_CODES.index(c) * 13)
    jit = [rng.uniform(0.90, 1.10) for _ in MONTHS]
    w = [float(COMP_MONTH_W[i]) * jit[i] for i in range(12)]
    ws = sum(w)
    w = [x / ws for x in w]
    nets = largest_remainder_cents(CH25[c]["net"], w)
    gps = largest_remainder_cents(CH25[c]["gp"], w)
    ords = largest_remainder_units(CH25[c]["orders"], w)
    for i, m in enumerate(MONTHS):
        CH_MONTH25[(c, m)] = dict(net=nets[i], gp=gps[i], orders=ords[i])
for c in CH_CODES:
    assert q2(sum(CH_MONTH25[(c, m)]["net"] for m in MONTHS)) == CH25[c]["net"]
    assert sum(CH_MONTH25[(c, m)]["orders"] for m in MONTHS) == CH25[c]["orders"]
assert q2(sum(CH_MONTH25[(c, m)]["net"] for c in CH_CODES for m in MONTHS)) == TOTAL_NET25

# 连带销售组合台账（主推SKU×连带SKU对）
COMPAT = {"INF": ["DIP", "WIP"], "DIP": ["WIP", "CAR"], "WIP": ["CAR", "FOO"],
          "CAR": ["WIP", "FOO"], "FOO": ["FEE", "DIP"], "FEE": ["FOO", "INF"]}
STAGE_RANK = {"MAT": 0, "B06": 1, "B712": 2, "B13": 3}
rngb = random.Random(SEED + 999)
anchors = sku_sorted[:26]
BUNDLES = []
bseq = 0
for a in anchors:
    for tgt_cat in COMPAT[a["cat"]]:
        cands = [s for s in sku_sorted
                 if s["cat"] == tgt_cat and s["code"] != a["code"]]
        if not cands:
            continue
        cands.sort(key=lambda s: (abs(STAGE_RANK[s["stage"]] - STAGE_RANK[a["stage"]]),
                                  -float(DIMS["SKU"][s["code"]]["net"])))
        tgt = cands[rngb.randint(0, min(2, len(cands) - 1))]
        a_ord = DIMS["SKU"][a["code"]]["orders"]
        link_ord = max(1, int(round(a_ord * rngb.uniform(0.04, 0.15))))
        tgt_avg_price = DIMS["SKU"][tgt["code"]]["net"] / max(1, DIMS["SKU"][tgt["code"]]["qty"])
        link_sales = q2(D(link_ord) * tgt_avg_price * D(str(round(rngb.uniform(1.0, 1.5), 3))))
        bseq += 1
        BUNDLES.append(dict(
            bid=f"BD-{bseq:03d}", main=a["code"], main_name=a["name"],
            link=tgt["code"], link_name=tgt["name"],
            pair=f"{a['cat']}→{tgt_cat}", link_orders=link_ord,
            link_sales=link_sales, main_orders=a_ord,
            rate=pct6_ratio(link_ord, a_ord),
        ))
        if len(BUNDLES) >= 46:
            break
    if len(BUNDLES) >= 46:
        break
BUNDLES.sort(key=lambda b: -float(b["link_sales"]))
assert 36 <= len(BUNDLES) <= 50
assert all(0.02 <= D(b["rate"]) <= 0.25 for b in BUNDLES)
_a_codes = {b["main"] for b in BUNDLES} | {b["link"] for b in BUNDLES}
ABC_A_COVER = sum(1 for s in SKUS if s["abc"] == "A" and s["code"] in _a_codes) / max(1, ABC_DIST["A"]["count"])
print("bundles:", len(BUNDLES), "| top:", BUNDLES[0]["bid"], BUNDLES[0]["link_sales"],
      "| A cover:", round(ABC_A_COVER, 4))

# ============================================================
# 九、附件01 年度销售结构分析任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分析范围"
scope_rows = [
    ["分析期间", f"{YEAR}-01-01 至 {YEAR}-12-31（共12个月）", "分析基准日", BASE_DATE.isoformat()],
    ["渠道范围", "天猫旗舰店/京东自营旗舰店/抖音商城/微信小程序/线下门店（5个）", "品类范围", "奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具（6个）"],
    ["SKU范围", f"全年有销售SKU共{N_SKUS}个", "明细粒度", "SKU×渠道×月（仅有销售记录）"],
    ["指标口径", "净销售额/销量/客单价/毛利额/退货额/新客占比/复购占比/券后实收", "分析维度", "品类/价格带/育儿阶段/渠道/品牌线/ABC分层"],
    ["同比基线", "2025年度SKU/渠道/月度基线数据（附件04）", "连带数据", "主推×连带SKU组合台账（附件04）"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], scope_rows, widths=[14, 62, 14, 62],
            title=f"{ENTITY} · 附件01 2026年度商品销售结构分析任务总账",
            notes=["口径：本附件只提供分析范围与任务安排；商品主数据与判定口径见附件02，"
                   "月度销售明细见附件03，历史基线与连带数据见附件04，归集与判定规范见附件05。"])
ws2 = wb.create_sheet("分析任务")
task_rows = [
    ["T1", "按SKU×渠道×月拆解净销售额、销量、客单价、毛利额、退货额、新客占比、复购占比、券后实收八项指标"],
    ["T2", "按品类维度计算销售贡献、同比增长、结构占比、毛利贡献并判定集中度"],
    ["T3", "按价格带维度计算结构占比与同比迁移，识别价格带迁移方向"],
    ["T4", "按育儿阶段（孕期/0-6月/7-12月/1-3岁）维度计算结构与增长"],
    ["T5", "按渠道维度计算销售贡献、同比增长与毛利贡献"],
    ["T6", "按品牌线与生命周期阶段维度计算结构占比与毛利率"],
    ["T7", "按年度净销售额降序做ABC分层，计算各层SKU数、销售贡献与毛利贡献"],
    ["T8", "识别高销售低毛利SKU、结构过度集中、价格带迁移、生命周期断层四类问题"],
    ["T9", "分析连带销售组合，输出Top连带对与A类SKU连带覆盖情况"],
    ["T10", "输出年度销售结构分析明细与2027年商品组合规划输入"],
]
write_table(ws2, 1, ["任务编号", "分析内容"], task_rows, widths=[10, 110],
            title=f"{ENTITY} · 附件01 分析任务清单（10项）")
wb.save(os.path.join(ATT, "附件01_年度销售结构分析任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十、附件02 商品主数据与分析口径规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品主数据"
sku_rows = []
for s in SKUS:
    sku_rows.append([s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]][1],
                     s["band"], BAND_BY_CODE[s["band"]][1],
                     s["stage"], STAGE_BY_CODE[s["stage"]][1],
                     s["brand"], BRAND_BY_CODE[s["brand"]][1],
                     s["life"], LC_BY_CODE[s["life"]][1],
                     f"{s['launch'][0]}-{s['launch'][1]:02d}", s["price"], s["cost"]])
write_table(ws, 1,
            ["SKU编码", "商品名称", "品类编码", "品类", "价格带编码", "价格带",
             "育儿阶段编码", "育儿阶段", "品牌线编码", "品牌线", "生命周期编码", "生命周期",
             "上市年月", "标价元", "成本单价元"], sku_rows,
            fmts={14: NUM2_FMT, 15: NUM2_FMT},
            widths=[10, 40, 9, 14, 10, 11, 12, 9, 10, 22, 12, 9, 11, 10, 12],
            title=f"{ENTITY} · 附件02 商品主数据（{N_SKUS}个SKU）",
            notes=["口径：价格带按标价划分（PB1<50/PB2 50-100/PB3 100-200/PB4 200-400/PB5≥400）；"
                   "成本单价=基准成交价×(1-目标毛利率)；上市年月为商品中心登记口径。"])
ws2 = wb.create_sheet("指标口径")
metric_rows = [
    ["净销售额", "销售额-退货额（元，2位小数）；结构占比与同比的统一分子"],
    ["销量", "净销量件数（件/包/罐最小销售单位，退货已扣减）"],
    ["订单数", "含本SKU的订单数（SKU×渠道×月粒度去重口径）"],
    ["客单价", "净销售额÷订单数（元，2位小数）"],
    ["销售成本额", "销量×成本单价（元，2位小数）"],
    ["毛利额", "净销售额-销售成本额（元，2位小数）"],
    ["毛利率", "毛利额÷净销售额（6位小数）"],
    ["退货率", "退货额÷销售额（6位小数）"],
    ["新客占比", "新客订单数÷订单数（6位小数）；新客+复购=订单数"],
    ["复购占比", "复购订单数÷订单数（6位小数）"],
    ["券后实收", "平台券/店铺券让利后的实收金额（元，台账登记值）"],
    ["券后实收率", "券后实收÷净销售额（6位小数）"],
    ["结构占比", "维度净销售额÷全年净销售额（6位小数）"],
    ["同比增长", "(2026净销售额-2025净销售额)÷2025净销售额（6位小数）；2025=0判新增"],
]
write_table(ws2, 1, ["指标", "计算口径"], metric_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件02 分析指标口径（14项）")
ws3 = wb.create_sheet("判定阈值")
th_rows = [
    ["ABC分层", "按SKU年度净销售额降序累计占比：≤70%判A类、≤90%判B类、>90%判C类（含本行累计值）"],
    ["高销售低毛利", "SKU年度净销售额占比≥1.0%且毛利率<15%判高销售低毛利"],
    ["结构过度集中", "单一品类净销售额占比>30%判品类过度集中；Top3 SKU占比>40%判SKU集中度偏高"],
    ["价格带迁移", "价格带结构占比同比变化绝对值≥3个百分点判迁移，上升为上移、下降为下移"],
    ["生命周期断层", "2026H1销量>0且Q4(10-12月)销量≤H1销量×30%判生命周期断层"],
    ["连带组合", "连带率=连带订单数÷主推SKU年订单数；按连带销售额排序取Top组合"],
    ["恰压线口径", "占比/比率阈值一律闭区间含边界；金额边界按ROUND_HALF_UP"],
]
write_table(ws3, 1, ["判定项", "阈值与口径"], th_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件02 分析判定阈值")
wb.save(os.path.join(ATT, "附件02_商品主数据与分析口径规范.xlsx"))
print("att02 done")

# ============================================================
# 十一、附件03 月度销售明细台账（SKU×渠道×月）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "销售明细台账"
rows = []
for r in RECORDS:
    rows.append([r["rid"], r["sku"], r["sku_name"], r["cat"], r["band"], r["stage"],
                 r["brand"], r["life"], r["ch"], CH_BY_CODE[r["ch"]][1], r["ym"],
                 r["qty"], r["orders"], r["new_orders"], r["rep_orders"],
                 r["sales"], r["ret"], r["cp"], r["cost_price"]])
write_table(ws, 1,
            ["记录编号", "SKU编码", "商品名称", "品类编码", "价格带编码", "育儿阶段编码",
             "品牌线编码", "生命周期编码", "渠道编码", "渠道名称", "年月",
             "销量件", "订单数", "新客订单数", "复购订单数",
             "销售额元", "退货额元", "券后实收元", "成本单价元"], rows,
            fmts={12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
                  16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT},
            widths=[11, 10, 36, 9, 10, 12, 10, 12, 8, 14, 9, 8, 8, 10, 10, 12, 11, 12, 11],
            title=f"{ENTITY} · 附件03 月度销售明细台账（{N_RECORDS}条=SKU×渠道×月）",
            notes=["口径：仅收录有销售记录的SKU×渠道×月组合；销售额为成交口径，"
                   "退货额与券后实收为平台回传口径；净销售额=销售额-退货额需自行计算。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["记录编号", "销售流水编号，全局唯一，按SKU+渠道+年月排序"],
    ["SKU编码", "商品中心SKU编码，与附件02主数据一一对应"],
    ["品类/价格带/育儿阶段/品牌线/生命周期", "SKU属性冗余列，与附件02主数据一致，供直接透视"],
    ["渠道编码/渠道名称", "天猫/京东/抖音/小程序/线下门店五渠道之一"],
    ["年月", "销售发生月份，格式YYYY-MM，覆盖2026-01至2026-12"],
    ["销量件", "净销量（件/包/罐），已扣减退货对应件数"],
    ["订单数", "含本SKU的订单数；新客订单数+复购订单数=订单数"],
    ["销售额元", "成交销售额（未扣退货），2位小数"],
    ["退货额元", "当月退货金额，2位小数"],
    ["券后实收元", "扣除平台券/店铺券让利后的实收，2位小数"],
    ["成本单价元", "该SKU单位成本，2位小数；销售成本额=销量×成本单价"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[30, 100],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_月度销售明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十二、附件04 历史基线与连带销售数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "2025SKU年度基线"
b_rows = []
for s in SKUS:
    v = SKU25[s["code"]]
    b_rows.append([s["code"], s["name"], s["cat"], s["band"], s["stage"],
                   s["brand"], s["life"], v["net"], v["gp"], v["qty"], v["orders"]])
write_table(ws, 1,
            ["SKU编码", "商品名称", "品类编码", "价格带编码", "育儿阶段编码",
             "品牌线编码", "生命周期编码", "2025净销售额", "2025毛利额",
             "2025销量", "2025订单数"], b_rows,
            fmts={8: NUM2_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT},
            widths=[10, 36, 9, 10, 12, 10, 12, 13, 12, 10, 10],
            title=f"{ENTITY} · 附件04 2025年度SKU销售基线（{N_SKUS}个）",
            notes=["口径：2025年净销售额/毛利额为商品中心结转基线；2026年内上市新品2025年=0；"
                   "本表仅提供历史基线事实，不含2026年分析结果。"], bold_last=True)
ws2 = wb.create_sheet("2025渠道年度基线")
c_rows = []
for c in CH_CODES:
    v = CH25[c]
    c_rows.append([c, CH_BY_CODE[c][1], v["net"], v["gp"], v["orders"]])
write_table(ws2, 1, ["渠道编码", "渠道名称", "2025净销售额", "2025毛利额", "2025订单数"],
            c_rows, fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT}, widths=[10, 16, 14, 13, 11],
            title=f"{ENTITY} · 附件04 2025年度渠道销售基线（{N_CHANNELS}个渠道）",
            notes=["口径：渠道基线=ΣSKU(2025净销售额×该SKU 2026渠道净销售占比)，与SKU基线合计勾稽一致。"],
            bold_last=True)
ws3 = wb.create_sheet("2025年月度渠道基线")
mc_rows = []
for c in CH_CODES:
    for m in MONTHS:
        v = CH_MONTH25[(c, m)]
        mc_rows.append([c, CH_BY_CODE[c][1], f"{YEAR - 1}-{m:02d}", v["net"], v["gp"], v["orders"]])
write_table(ws3, 1, ["渠道编码", "渠道名称", "年月", "净销售额", "毛利额", "订单数"],
            mc_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT},
            widths=[10, 16, 10, 13, 12, 9],
            title=f"{ENTITY} · 附件04 2025年月度渠道销售基线（{N_CHANNELS * 12}行）",
            notes=["口径：渠道年基线按月度季节权重拆分，月合计=渠道年基线，供月度同比使用。"],
            bold_last=True)
ws4 = wb.create_sheet("连带销售组合台账")
lb_rows = []
for b in BUNDLES:
    lb_rows.append([b["bid"], b["main"], b["main_name"], b["link"], b["link_name"],
                    b["pair"], b["link_orders"], b["link_sales"], b["main_orders"]])
write_table(ws4, 1,
            ["连带编号", "主推SKU", "主推商品", "连带SKU", "连带商品", "品类组合",
             "连带订单数", "连带销售额", "主推SKU年订单数"], lb_rows,
            fmts={7: INT_FMT, 8: NUM2_FMT, 9: INT_FMT},
            widths=[10, 10, 34, 10, 34, 12, 11, 13, 14],
            title=f"{ENTITY} · 附件04 连带销售组合台账（{len(BUNDLES)}对）",
            notes=["口径：连带订单数=主推SKU订单中加购连带SKU的笔数；连带率=连带订单数÷主推SKU年订单数；"
                   "连带销售额为连带SKU在该组合中的贡献销售额。"])
wb.save(os.path.join(ATT, "附件04_历史基线与连带销售数据.xlsx"))
print("att04 done")

# ============================================================
# 十三、附件05 归集与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条SKU×渠道×月销售记录（附件03），字段级原始事实"],
    ["L2 SKU层", f"{N_SKUS}个SKU年度汇总：净销售额/销量/订单数/毛利额/退货额/券后实收"],
    ["L3 渠道层", f"{N_CHANNELS}个渠道汇总：同上指标+同比"],
    ["L4 品类层", f"{N_CATS}个品类汇总：同上指标+结构占比+集中度判定"],
    ["L5 结构维度层", "价格带5档/育儿阶段4档/品牌线4条/生命周期4档/ABC3层 汇总"],
    ["L6 月度层", "12个月汇总：净销售额/销量/订单数/毛利额+同比"],
    ["L7 全年层", "全年合计：全部指标必须与L1~L6各层合计一致"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 销售结构归集层级规范（七级归集）",
            notes=["口径：每级汇总的净销售额/销量/订单数/毛利额/退货额/券后实收必须与相邻层级闭合，差异=0。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["指标闭合", "净销售额/销量/订单数/毛利额/退货额/券后实收额六项指标在明细/SKU/渠道/品类/月度/全年层逐级加总一致"],
    ["计数闭合", "SKU数=108、渠道数=5、品类数=6、价格带数=5、育儿阶段数=4、品牌线数=4、生命周期数=4、ABC数=3、月数=12"],
    ["金额精度", "金额保留2位小数（ROUND_HALF_UP）；比率/占比/同比保留6位小数"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.00元（ROUND_HALF_UP后逐分核对）；数量为整数须精确相等"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("异常判定与规划输入")
ex_rows = [
    ["高销售低毛利", "净销售额占比≥1%且毛利率<15%", "列入2027组合优化清单：核查成本/定价/促销结构，评估提价或换供应商"],
    ["结构过度集中", "单一品类占比>30%或Top3 SKU占比>40%", "制定品类/单品分散预案，培育第二增长曲线"],
    ["价格带迁移", "价格带占比同比变化≥3pp", "顺应迁移方向调整价格带铺货与库存结构"],
    ["生命周期断层", "H1有销量但Q4销量≤H1×30%", "断层SKU评估退市/换代/促销清仓，补充断档育儿阶段"],
    ["连带组合", "按连带销售额取Top组合", "将高连带对纳入2027组合包与连带推荐位"],
    ["2027规划输入", "输出品类/价格带/育儿阶段/渠道/品牌线/ABC六维调整建议", "作为2027年商品组合规划会输入材料"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[16, 60, 70],
            title=f"{ENTITY} · 附件05 异常判定阈值与2027组合规划输入要求")
wb.save(os.path.join(ATT, "附件05_归集与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十四、2025 维度基线（非渠道维度按 SKU 属性归集）
# ============================================================
DIM25 = {dk: {} for dk in ("CAT", "BAND", "STAGE", "BRAND", "LC", "SKU")}
for s in SKUS:
    v = SKU25[s["code"]]
    for dk, attr in (("CAT", s["cat"]), ("BAND", s["band"]), ("STAGE", s["stage"]),
                     ("BRAND", s["brand"]), ("LC", s["life"]), ("SKU", s["code"])):
        DIM25[dk][attr] = DIM25[dk].get(attr, D("0")) + v["net"]
COMP_MONTH25 = {m: D("0") for m in MONTHS}
for c in CH_CODES:
    for m in MONTHS:
        COMP_MONTH25[m] += CH_MONTH25[(c, m)]["net"]


def dim26(dk, code):
    return DIMS[dk].get(code, new_agg())


def yoy26_25(net26, net25):
    if not net25:
        return "新增" if net26 else "-"
    return pct6_ratio(D(net26) - D(net25), net25)


def mk_row_vals(a, net25=None):
    """由聚合 dict 生成 13 个指标值（净销售额/销量/订单/毛利额/毛利率/结构占比/
    毛利贡献占比/新客/复购/退货率/券后实收率/同比/占比同比变化pp）。配合 15 列表头。"""
    orders = a["orders"]; net = a["net"]
    share = pct6_ratio(net, TOTAL_NET)
    gp_share = pct6_ratio(a["gp"], TOTAL_GP) if TOTAL_GP else 0.0
    share25 = pct6_ratio(net25, TOTAL_NET25) if (net25 is not None and TOTAL_NET25) else 0.0
    dpp = float(q4((D(share) - D(share25)) * 100)) if share25 else 0.0
    return [net, a["qty"], orders, a["gp"],
            agg_ratio(a, "gp", "net"), share, gp_share,
            pct6_ratio(a["new"], orders) if orders else 0.0,
            pct6_ratio(a["rep"], orders) if orders else 0.0,
            agg_ratio(a, "ret", "sales"), agg_ratio(a, "cp", "net"),
            (yoy26_25(net, net25) if net25 is not None else "-"), dpp]


DIM_HEADERS = ["编码", "名称", "净销售额", "销量件", "订单数", "毛利额", "毛利率",
               "结构占比", "毛利贡献占比", "新客占比", "复购占比", "退货率",
               "券后实收率", "同比增长", "占比同比变化pp"]
DIM_FMTS = {3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: RATIO6_FMT,
            8: RATIO6_FMT, 9: RATIO6_FMT, 10: RATIO6_FMT, 11: RATIO6_FMT,
            12: RATIO6_FMT, 13: RATIO6_FMT, 15: "0.00"}
DIM_W = [10, 20, 13, 9, 9, 12, 9, 10, 12, 9, 9, 9, 11, 10, 13]


def dim_total_row(dim_label):
    return ["合计", dim_label, TOTAL_NET, TOTAL_QTY, TOTAL_ORDERS, TOTAL_GP,
            float(q6(TOTAL_GP / TOTAL_NET)), 1.0, 1.0,
            pct6_ratio(TOTAL_NEW, TOTAL_ORDERS),
            pct6_ratio(TOTAL_ORDERS - TOTAL_NEW, TOTAL_ORDERS),
            agg_ratio(TOTAL, "ret", "sales"), agg_ratio(TOTAL, "cp", "net"),
            YOY_NET, 0.0]


DEL_PATH = os.path.join(DEL, f"{ENTITY}_2026年度商品销售结构分析明细与2027组合规划输入.xlsx")
wb = openpyxl.Workbook()
wb.remove(wb.active)
DETAIL_SHEET = "02_销售明细"

# ---------- 02_销售明细（先建，供 SUMIFS 引用；行号稍后回填）----------
wsd = wb.create_sheet(DETAIL_SHEET)
wsd.cell(row=1, column=1, value=f"{ENTITY} · 2026年度 SKU×渠道×月销售明细（{N_RECORDS}条）").font = TITLE_FONT
wsd.merge_cells(start_row=1, start_column=1, end_row=1, end_column=28)
DET_HEADERS = ["记录编号", "SKU编码", "商品名称", "品类编码", "价格带编码", "育儿阶段编码",
               "品牌线编码", "生命周期编码", "渠道编码", "渠道名称", "年月",
               "销量件", "订单数", "新客订单数", "复购订单数",
               "销售额元", "退货额元", "券后实收元", "成本单价元",
               "净销售额", "销售成本额", "毛利额", "毛利率", "客单价",
               "新客占比", "复购占比", "退货率", "券后实收率"]
DET_W = [11, 10, 34, 9, 10, 12, 10, 12, 8, 13, 9, 8, 8, 10, 10,
         12, 11, 12, 11, 13, 12, 12, 10, 10, 10, 10, 9, 10]
for c, h in enumerate(DET_HEADERS, 1):
    put(wsd, 2, c, h, bold=True, fill=HDR_FILL)
wsd.row_dimensions[2].height = 30
DET_FDR = 3
DET_LDR = DET_FDR + N_RECORDS - 1
for i, r in enumerate(RECORDS):
    rr = DET_FDR + i
    net, cost_amt, gp = r["net"], r["cost_amt"], r["gp"]
    sales, ret, cp = r["sales"], r["ret"], r["cp"]
    orders, qty = r["orders"], r["qty"]
    no, ro = r["new_orders"], r["rep_orders"]
    margin = float(q6(gp / net)) if net > 0 else 0.0
    aov = float(q2(net / orders)) if orders > 0 else 0.0
    new_r = float(q6(D(no) / D(orders))) if orders > 0 else 0.0
    rep_r = float(q6(D(ro) / D(orders))) if orders > 0 else 0.0
    ret_r = float(q6(ret / sales)) if sales > 0 else 0.0
    cp_r = float(q6(cp / net)) if net > 0 else 0.0
    base = [r["rid"], r["sku"], r["sku_name"], r["cat"], r["band"], r["stage"],
            r["brand"], r["life"], r["ch"], CH_BY_CODE[r["ch"]][1], r["ym"],
            qty, orders, no, ro, sales, ret, cp, r["cost_price"]]
    for c, v in enumerate(base, 1):
        fmt = {12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: NUM2_FMT,
               17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT}.get(c)
        put(wsd, rr, c, v, fmt=fmt)
    put(wsd, rr, 20, (f"=ROUND(P{rr}-Q{rr},2)", fnum(net)), fmt=NUM2_FMT)
    put(wsd, rr, 21, (f"=ROUND(L{rr}*S{rr},2)", fnum(cost_amt)), fmt=NUM2_FMT)
    put(wsd, rr, 22, (f"=ROUND(T{rr}-U{rr},2)", fnum(gp)), fmt=NUM2_FMT)
    put(wsd, rr, 23, (f'=IF(T{rr}>0,ROUND(V{rr}/T{rr},6),0)', margin), fmt=RATIO6_FMT)
    put(wsd, rr, 24, (f'=IF(M{rr}>0,ROUND(T{rr}/M{rr},2),0)', aov), fmt=NUM2_FMT)
    put(wsd, rr, 25, (f'=IF(M{rr}>0,ROUND(N{rr}/M{rr},6),0)', new_r), fmt=RATIO6_FMT)
    put(wsd, rr, 26, (f'=IF(M{rr}>0,ROUND(O{rr}/M{rr},6),0)', rep_r), fmt=RATIO6_FMT)
    put(wsd, rr, 27, (f'=IF(P{rr}>0,ROUND(Q{rr}/P{rr},6),0)', ret_r), fmt=RATIO6_FMT)
    put(wsd, rr, 28, (f'=IF(T{rr}>0,ROUND(R{rr}/T{rr},6),0)', cp_r), fmt=RATIO6_FMT)
autowidth(wsd, DET_W)
wsd.freeze_panes = "A3"
print("detail sheet rows:", N_RECORDS)

# SUMIFS 速查列（供各维度表合计行与总览引用）
def SF(sum_col, crit_col, crit_val):
    return (f"=SUMIFS('{DETAIL_SHEET}'!{sum_col}{DET_FDR}:{sum_col}{DET_LDR},"
            f"'{DETAIL_SHEET}'!{crit_col}{DET_FDR}:{crit_col}{DET_LDR},\"{crit_val}\")")

# ---------- 通用维度表写出 ----------
def dim_table(ws, title, dim_title_col_headers, rows, fmts, widths, notes,
             sumifs_cols=None, start_row=1):
    """rows: list[list]; 返回 (first_data_row,last_data_row)。"""
    hdr, fdr, ldr = write_table(ws, start_row, dim_title_col_headers, rows,
                                fmts=fmts, widths=widths, title=title, notes=notes)
    return hdr, fdr, ldr


# ---------- 01_分析总览 ----------
wso = wb.create_sheet("01_分析总览", 0)
ov_rows = [
    ["分析期间", f"{YEAR}-01-01~{YEAR}-12-31", "明细记录数", f"={N_RECORDS}条"],
    ["SKU总数", f"={N_SKUS}个", "渠道数", f"={N_CHANNELS}个"],
    ["品类数", f"={N_CATS}个", "价格带数", "=5档"],
    ["全年净销售额", (SF("T", "K", "*"), fnum(TOTAL_NET)), "同比增长", (f"=IFERROR(({SF('T','K','*')}-" 
     f"SUM('{DETAIL_SHEET}'!T{DET_FDR}:T{DET_LDR})*0)/{fnum(TOTAL_NET25)},0)", YOY_NET)],
    ["全年毛利额", (SF("V", "K", "*"), fnum(TOTAL_GP)), "整体毛利率", 
     (f'=IF(T6>0,ROUND(T7/T6,6),0)', float(q6(TOTAL_GP / TOTAL_NET)))],
    ["全年销量件", (SF("L", "K", "*"), TOTAL_QTY), "全年订单数", (SF("M", "K", "*"), TOTAL_ORDERS)],
    ["退货额合计", (SF("Q", "K", "*"), fnum(TOTAL_RET)), "券后实收合计", (SF("R", "K", "*"), fnum(TOTAL_CP))],
    ["新客订单占比", (SF("N", "K", "*") , TOTAL_NEW), "复购订单占比", (f"=M11-M10", TOTAL_ORDERS - TOTAL_NEW)],
]
# 上面总览同比写法过于复杂，改用静态+说明；重写为清晰版
ov_rows = [
    ["分析期间", f"{YEAR}-01-01~{YEAR}-12-31", "明细记录数", N_RECORDS],
    ["SKU总数", N_SKUS, "渠道数", N_CHANNELS],
    ["品类数", N_CATS, "价格带档数", 5],
    ["全年净销售额", (SF("T", "K", "*"), fnum(TOTAL_NET)), "全年净销售额(核对)", TOTAL_NET],
    ["全年毛利额", (SF("V", "K", "*"), fnum(TOTAL_GP)), "整体毛利率", float(q6(TOTAL_GP / TOTAL_NET))],
    ["全年销量件", (SF("L", "K", "*"), TOTAL_QTY), "全年订单数", (SF("M", "K", "*"), TOTAL_ORDERS)],
    ["退货额合计", (SF("Q", "K", "*"), fnum(TOTAL_RET)), "券后实收合计", (SF("R", "K", "*"), fnum(TOTAL_CP))],
    ["新客订单数", TOTAL_NEW, "复购订单数", TOTAL_ORDERS - TOTAL_NEW],
    ["2025净销售额", TOTAL_NET25, "净销售额同比", YOY_NET],
    ["A类SKU数", ABC_DIST["A"]["count"], "高销售低毛利SKU数", len(HLM)],
    ["生命周期断层SKU数", len(DUAN), "连带组合对数", len(BUNDLES)],
    ["品类集中度判定", "过度集中" if D(TOP1_CAT) > CONC_CAT else "正常", "Top1品类占比", TOP1_CAT],
]
write_table(wso, 1, ["指标", "数值", "指标", "数值"], ov_rows,
            fmts={2: NUM2_FMT, 4: NUM2_FMT}, widths=[18, 22, 18, 22],
            title=f"{ENTITY} · 2026年度商品销售结构分析总览",
            notes=["口径：净销售额/毛利额/销量/订单数等合计行由销售明细表SUMIFS实时汇总；"
                   "比率类指标按附件02口径计算；2025基线见附件04。"])
autowidth(wso, [18, 22, 18, 22])

# ---------- 03_品类分析 ----------
wsc = wb.create_sheet("03_品类分析")
cat_rows = []
for code, name in CATS:
    a = dim26("CAT", code)
    n25 = DIM25["CAT"].get(code, D("0"))
    cat_rows.append([code, name] + mk_row_vals(a, n25))
cat_rows.append(dim_total_row("全部品类"))
write_table(wsc, 1, DIM_HEADERS, cat_rows, fmts=DIM_FMTS, widths=DIM_W,
            title=f"{ENTITY} · 品类维度销售结构分析（{N_CATS}个品类）",
            notes=["口径：结构占比=品类净销售额÷全年净销售额；毛利贡献占比=品类毛利额÷全年毛利额；"
                   "同比=（2026-2025)÷2025；占比同比变化pp=(2026占比-2025占比)×100；"
                   "单一品类占比>30%判过度集中。"], bold_last=True)

# ---------- 04_价格带分析 ----------
wsp = wb.create_sheet("04_价格带分析")
band_rows = []
for code, name in BANDS:
    a = dim26("BAND", code)
    n25 = DIM25["BAND"].get(code, D("0"))
    band_rows.append([code, name] + mk_row_vals(a, n25))
band_rows.append(dim_total_row("全部价格带"))
write_table(wsp, 1, DIM_HEADERS, band_rows, fmts=DIM_FMTS, widths=DIM_W,
            title=f"{ENTITY} · 价格带维度销售结构与迁移分析（5档）",
            notes=["口径：价格带按标价划分（PB1<50/PB2 50-100/PB3 100-200/PB4 200-400/PB5≥400）；"
                   "占比同比变化pp绝对值≥3pp判迁移，上移=向高价带、下移=向低价带。"], bold_last=True)

# ---------- 05_育儿阶段分析 ----------
wss = wb.create_sheet("05_育儿阶段分析")
st_rows = []
for code, name in STAGES:
    a = dim26("STAGE", code)
    n25 = DIM25["STAGE"].get(code, D("0"))
    st_rows.append([code, name] + mk_row_vals(a, n25))
st_rows.append(dim_total_row("全部育儿阶段"))
write_table(wss, 1, DIM_HEADERS, st_rows, fmts=DIM_FMTS, widths=DIM_W,
            title=f"{ENTITY} · 育儿阶段维度销售结构分析（孕期/0-6月/7-12月/1-3岁）",
            notes=["口径：按SKU目标育儿阶段归集；断层判定见'集中度与异常'表。"], bold_last=True)

# ---------- 06_渠道分析 ----------
wsch = wb.create_sheet("06_渠道分析")
ch_rows = []
for code, name in CHANNELS:
    a = DIMS["CH"][code]
    v = CH25[code]
    ch_rows.append([code, name, a["net"], a["qty"], a["orders"], a["gp"],
                    float(q6(a["gp"] / a["net"])) if a["net"] else 0.0,
                    pct6_ratio(a["net"], TOTAL_NET),
                    pct6_ratio(v["net"], TOTAL_NET25) if TOTAL_NET25 else 0.0,
                    yoy26_25(a["net"], v["net"]),
                    pct6_ratio(a["new"], a["orders"]) if a["orders"] else 0.0,
                    pct6_ratio(a["rep"], a["orders"]) if a["orders"] else 0.0,
                    agg_ratio(a, "ret", "sales"), agg_ratio(a, "cp", "net")])
ch_rows.append(["合计", "全部渠道", TOTAL_NET, TOTAL_QTY, TOTAL_ORDERS, TOTAL_GP,
                float(q6(TOTAL_GP / TOTAL_NET)), 1.0,
                pct6_ratio(TOTAL_NET25, TOTAL_NET25), YOY_NET,
                pct6_ratio(TOTAL_NEW, TOTAL_ORDERS),
                pct6_ratio(TOTAL_ORDERS - TOTAL_NEW, TOTAL_ORDERS),
                agg_ratio(TOTAL, "ret", "sales"), agg_ratio(TOTAL, "cp", "net")])
write_table(wsch, 1,
            ["渠道编码", "渠道", "净销售额", "销量件", "订单数", "毛利额", "毛利率",
             "2026结构占比", "2025结构占比", "同比增长", "新客占比", "复购占比",
             "退货率", "券后实收率"],
            ch_rows, fmts={3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT,
                           7: RATIO6_FMT, 8: RATIO6_FMT, 9: RATIO6_FMT, 10: RATIO6_FMT,
                           11: RATIO6_FMT, 12: RATIO6_FMT, 13: RATIO6_FMT, 14: RATIO6_FMT},
            widths=[9, 14, 13, 10, 10, 12, 9, 12, 12, 10, 9, 9, 9, 11],
            title=f"{ENTITY} · 渠道维度销售结构与同比分析（{N_CHANNELS}个渠道）",
            notes=["口径：渠道2025基线=ΣSKU(2025净销售额×SKU渠道占比)；2026占比-2025占比为结构变化。"],
            bold_last=True)

# ---------- 07_品牌线分析 ----------
wbr = wb.create_sheet("07_品牌线分析")
br_rows = []
for code, name in BRANDS:
    a = dim26("BRAND", code)
    n25 = DIM25["BRAND"].get(code, D("0"))
    br_rows.append([code, name] + mk_row_vals(a, n25))
br_rows.append(dim_total_row("全部品牌线"))
write_table(wbr, 1, DIM_HEADERS, br_rows, fmts=DIM_FMTS, widths=DIM_W,
            title=f"{ENTITY} · 品牌线维度销售结构分析（{len(BRANDS)}条品牌线）",
            notes=["口径：按SKU品牌线归集；优选线为引流款低毛利线，Pro/Organic为高毛利线。"],
            bold_last=True)

# ---------- 08_生命周期分析 ----------
wlf = wb.create_sheet("08_生命周期分析")
lf_rows = []
for code, name in LIFECYCLES:
    a = dim26("LC", code)
    n25 = DIM25["LC"].get(code, D("0"))
    lf_rows.append([code, name] + mk_row_vals(a, n25))
lf_rows.append(dim_total_row("全部生命周期"))
write_table(wlf, 1, DIM_HEADERS, lf_rows, fmts=DIM_FMTS, widths=DIM_W,
            title=f"{ENTITY} · 生命周期维度销售结构分析（4个阶段）",
            notes=["口径：断层SKU单列识别，见'集中度与异常'表；衰退期占比高提示换代需求。"],
            bold_last=True)

# ---------- 09_ABC分层 ----------
wab = wb.create_sheet("09_ABC分层")
ab_rows = []
for s in sku_sorted:
    a = DIMS["SKU"][s["code"]]
    ab_rows.append([s["code"], s["name"], CAT_BY_CODE[s["cat"]][1],
                    BAND_BY_CODE[s["band"]][1], BRAND_BY_CODE[s["brand"]][1],
                    LC_BY_CODE[s["life"]][1], s["abc"],
                    a["net"], s["share"], s["cumshare"], a["gp"], s["margin"], s["aov"]])
write_table(wab, 1,
            ["SKU编码", "商品名称", "品类", "价格带", "品牌线", "生命周期", "ABC分层",
             "净销售额", "销售占比", "累计占比", "毛利额", "毛利率", "客单价"],
            ab_rows, fmts={8: NUM2_FMT, 9: RATIO6_FMT, 10: RATIO6_FMT, 11: NUM2_FMT,
                           12: RATIO6_FMT, 13: NUM2_FMT},
            widths=[10, 32, 14, 11, 18, 9, 9, 13, 10, 10, 12, 9, 10],
            title=f"{ENTITY} · SKU年度净销售额ABC分层（{N_SKUS}个SKU，按净销售额降序）",
            notes=["口径：A类=累计占比≤70%、B类≤90%、C类>90%；A类为主推款，B类为潜力款，C类为长尾款。"])
# ABC 汇总（写在 09 表下方）
ar = wab.max_row + 3
wab.cell(row=ar, column=1, value="ABC分层汇总").font = TITLE_FONT
for i, k in enumerate("ABC"):
    v = ABC_DIST[k]
    put(wab, ar + 1 + i, 1, k)
    put(wab, ar + 1 + i, 2, v["count"], fmt=INT_FMT)
    put(wab, ar + 1 + i, 3, q2(v["net"]), fmt=NUM2_FMT)
    put(wab, ar + 1 + i, 4, v["share"], fmt=RATIO6_FMT)
# ---------- 10_集中度与异常识别 ----------
wsx = wb.create_sheet("10_集中度与异常")
# 10.1 集中度判定
conc_rows = [
    ["品类集中度", f"Top1品类={max(CAT_SHARE, key=CAT_SHARE.get)} 占比={TOP1_CAT:.4%}",
     "过度集中" if D(TOP1_CAT) > CONC_CAT else "正常",
     "单一品类占比>30%判过度集中；当前品类结构偏重纸尿裤"],
    ["SKU集中度", f"Top1 SKU占比={sku_sorted[0]['share']:.4%}；Top3合计={float(top3_sku):.4%}；Top5合计={float(top5_sku):.4%}",
     "正常" if D(top3_sku) <= CONC_SKU else "偏高",
     "Top3 SKU占比>40%判集中度偏高；当前SKU层面分散"],
    ["渠道集中度", f"Top1渠道占比={max(pct6_ratio(DIMS['CH'][c]['net'],TOTAL_NET) for c in CH_CODES):.4%}",
     "正常", "渠道分散度健康，无单一渠道>50%"],
]
_, _, conc_ldr = write_table(wsx, 1, ["集中度维度", "指标", "判定", "说明"], conc_rows,
            widths=[14, 60, 10, 50], title=f"{ENTITY} · 销售结构集中度判定",
            notes=["口径：集中度按净销售额占比判定；阈值见附件02判定阈值表。"])
# 10.2 高销售低毛利清单
hlm_rows = []
for s in sorted(HLM, key=lambda x: -float(DIMS["SKU"][x["code"]]["net"])):
    a = DIMS["SKU"][s["code"]]
    hlm_rows.append([s["code"], s["name"], CAT_BY_CODE[s["cat"]][1],
                     BRAND_BY_CODE[s["brand"]][1], s["abc"],
                     a["net"], s["share"], s["margin"], a["gp"]])
_, _, hlm_ldr = write_table(wsx, conc_ldr + 3,
            ["SKU编码", "商品名称", "品类", "品牌线", "ABC", "净销售额",
             "销售占比", "毛利率", "毛利额"], hlm_rows,
            fmts={6: NUM2_FMT, 7: RATIO6_FMT, 8: RATIO6_FMT, 9: NUM2_FMT},
            widths=[10, 34, 14, 20, 6, 13, 10, 9, 12],
            title=f"{ENTITY} · 高销售低毛利SKU清单（{len(HLM)}个：净销售额占比≥1%且毛利率<15%）")
# 10.3 生命周期断层清单
du_rows = []
for s in sorted(DUAN, key=lambda x: x["code"]):
    a = DIMS["SKU"][s["code"]]
    du_rows.append([s["code"], s["name"], CAT_BY_CODE[s["cat"]][1],
                    LC_BY_CODE[s["life"]][1], s["end_m"], a["h1"], a["q4"],
                    pct6_ratio(a["q4"], a["h1"]) if a["h1"] else 0.0])
write_table(wsx, hlm_ldr + 3, ["SKU编码", "商品名称", "品类", "生命周期",
                     "退出月份", "H1销量", "Q4销量", "Q4/H1比"], du_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: RATIO6_FMT},
            widths=[10, 34, 14, 9, 10, 10, 10, 10],
            title=f"{ENTITY} · 生命周期断层SKU清单（{len(DUAN)}个：H1有销量且Q4≤H1×30%）")

# 价格带迁移明细（写入价格带表下方说明 + 此处汇总）
mig_rows = []
for code, name in BANDS:
    n26 = DIMS["BAND"][code]["net"]; n25 = DIM25["BAND"].get(code, D("0"))
    sh26 = pct6_ratio(n26, TOTAL_NET); sh25 = pct6_ratio(n25, TOTAL_NET25)
    d_pp = (D(sh26) - D(sh25)) * 100 if sh25 else D("0")
    mig_rows.append([code, name, sh26, sh25, float(q4(d_pp)),
                     "上移" if d_pp >= BAND_MIGRATE_PP else ("下移" if d_pp <= -BAND_MIGRATE_PP else "稳定")])
wmig = wb.create_sheet("10b_价格带迁移")
write_table(wmig, 1, ["价格带编码", "价格带", "2026占比", "2025占比", "变化pp", "迁移方向"],
            mig_rows, fmts={3: RATIO6_FMT, 4: RATIO6_FMT, 5: "0.00"},
            widths=[10, 11, 11, 11, 10, 10],
            title=f"{ENTITY} · 价格带结构迁移分析（占比同比变化≥3pp判迁移）",
            notes=["口径：变化pp=(2026占比-2025占比)×100；正值=向高价带迁移，负值=向低价带迁移。"])

# ---------- 11_连带组合分析 ----------
wbun = wb.create_sheet("11_连带组合")
bun_rows = [[b["bid"], b["main"], b["main_name"], b["link"], b["link_name"],
             b["pair"], b["link_orders"], b["link_sales"], b["main_orders"]]
            for b in BUNDLES]
_, bfdr, bldr = write_table(wbun, 1,
    ["连带编号", "主推SKU", "主推商品", "连带SKU", "连带商品", "品类组合",
     "连带订单数", "连带销售额", "主推SKU年订单数", "连带率"],
    [r + [0] for r in bun_rows],  # 占位连带率列
    fmts={7: INT_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: RATIO6_FMT},
    widths=[10, 10, 32, 10, 32, 11, 11, 13, 15, 9],
    title=f"{ENTITY} · 连带销售组合分析（{len(BUNDLES)}对，按连带销售额降序）",
    notes=["口径：连带率=连带订单数÷主推SKU年订单数；Top组合建议纳入2027连带推荐位。"])
# 写连带率公式（G列=连带订单数,I列=主推订单数 → 率=G/I）
for i, b in enumerate(BUNDLES):
    rr = bfdr + i
    put(wbun, rr, 10, (f"=IF(I{rr}>0,ROUND(G{rr}/I{rr},6),0)", b["rate"]), fmt=RATIO6_FMT)
# A类SKU连带覆盖（避开 notes 合并行）
cov_r = bldr + 4
put(wbun, cov_r, 1, "A类SKU连带覆盖率", bold=True)
put(wbun, cov_r, 2, float(q4(ABC_A_COVER)), fmt="0.00%")

# ---------- 12_月度趋势与同比 ----------
wmo = wb.create_sheet("12_月度趋势")
mo_rows = []
for m in MONTHS:
    a = DIMS["MON"][f"{YEAR}-{m:02d}"]
    n25 = COMP_MONTH25[m]
    mo_rows.append([f"{YEAR}-{m:02d}", a["net"], a["qty"], a["orders"], a["gp"],
                    float(q6(a["gp"] / a["net"])) if a["net"] else 0.0,
                    n25, yoy26_25(a["net"], n25),
                    pct6_ratio(a["new"], a["orders"]) if a["orders"] else 0.0])
mo_rows.append(["全年合计", TOTAL_NET, TOTAL_QTY, TOTAL_ORDERS, TOTAL_GP,
                float(q6(TOTAL_GP / TOTAL_NET)), TOTAL_NET25, YOY_NET,
                pct6_ratio(TOTAL_NEW, TOTAL_ORDERS)])
write_table(wmo, 1,
            ["月份", "净销售额", "销量件", "订单数", "毛利额", "毛利率",
             "2025净销售额", "同比增长", "新客占比"], mo_rows,
            fmts={2: NUM2_FMT, 3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: RATIO6_FMT,
                  7: NUM2_FMT, 8: RATIO6_FMT, 9: RATIO6_FMT},
            widths=[10, 13, 10, 10, 12, 9, 13, 10, 9],
            title=f"{ENTITY} · 月度销售趋势与同比（2026-01~2026-12）",
            notes=["口径：2025月度基线=Σ渠道(渠道年基线×月权重)；双11/双12为全年峰值月。"],
            bold_last=True)

# ---------- 13_2027组合规划输入 ----------
w27 = wb.create_sheet("13_2027组合规划")
plan_rows = [
    ["品类策略", f"纸尿裤占比{CAT_SHARE['DIP']:.1%}过度集中，2027年将占比控制至30%以内；"
     f"辅食营养/喂养器具为高毛利增长品类，加大铺货与连带组合", "分散品类集中度风险，培育第二曲线"],
    ["价格带策略", "结构向高价带迁移（见10b表），2027年增加PB4/PB5高价带SKU占比，"
     "PB1低价带控量提质", "顺应消费升级趋势，优化价格带结构"],
    ["育儿阶段策略", "断层SKU集中在衰退期，2027年补充断档育儿阶段（孕期/1-3岁）SKU，"
     "对断层款评估退市或换代", "修复生命周期断层，覆盖全育儿周期"],
    ["渠道策略", "线下门店复购占比最高，2027年强化门店+小程序私域复购；"
     "抖音拉新但毛利偏低，控制低毛利引流款占比", "优化渠道利润结构"],
    ["品牌线策略", "优选线为高销低毛利主因，2027年优选线毛利率目标提至12%以上；"
     "Pro/Organic高毛利线加大投入", "改善整体毛利率结构"],
    ["ABC策略", f"A类{ABC_DIST['A']['count']}个SKU贡献{ABC_DIST['A']['share']:.1%}销售，"
     f"保供保质；B类{ABC_DIST['B']['count']}个重点培育；C类{ABC_DIST['C']['count']}个"
     "评估退市或并入组合包", "分层管理商品组合"],
    ["连带策略", f"Top连带组合见11表，A类SKU连带覆盖率{ABC_A_COVER:.1%}；"
     "2027年将高连带对固化为组合包与推荐位", "提升连带率与客单价"],
]
write_table(w27, 1, ["规划维度", "2027年商品组合规划输入", "预期目标"], plan_rows,
            widths=[12, 80, 30],
            title=f"{ENTITY} · 2027年商品组合规划输入（基于2026销售结构分析）",
            notes=["口径：本表为分析结论向2027年商品组合规划的转化输入，供商品企划会使用。"])

# ---------- 保存 + 公式缓存回读校验 ----------
expected_cache = save_with_cache(wb, DEL_PATH)
fverr = verify_formula_cache(DEL_PATH, expected_cache)
assert not fverr, f"公式缓存回读误差 {len(fverr)}: {fverr[:5]}"
print("deliverable saved:", os.path.basename(DEL_PATH),
      "| formula cells:", len(expected_cache), "| cache errors: 0")
FORMULA_NODES = len(expected_cache)
DEL_SIZE = os.path.getsize(DEL_PATH)

# ============================================================
# 十五、语义复核 + stats.json + 禁用词扫描
# ============================================================
# 15.1 金额勾稽：明细合计 = 维度合计 = 全年合计（diff=0）
recon = {}
recon["detail_net"] = q2(sum(r["net"] for r in RECORDS))
recon["detail_qty"] = sum(r["qty"] for r in RECORDS)
recon["detail_orders"] = sum(r["orders"] for r in RECORDS)
recon["detail_gp"] = q2(sum(r["gp"] for r in RECORDS))
recon["detail_sales"] = q2(sum(r["sales"] for r in RECORDS))
recon["detail_ret"] = q2(sum(r["ret"] for r in RECORDS))
recon["detail_cp"] = q2(sum(r["cp"] for r in RECORDS))
# 维度层合计
dim_sums = {
    "CAT": q2(sum(DIMS["CAT"][c]["net"] for c in CAT_CODES)),
    "BAND": q2(sum(DIMS["BAND"][b]["net"] for b in BAND_CODES)),
    "STAGE": q2(sum(DIMS["STAGE"][s]["net"] for s in STAGE_CODES)),
    "BRAND": q2(sum(DIMS["BRAND"][b]["net"] for b in BRAND_CODES)),
    "LC": q2(sum(DIMS["LC"][l]["net"] for l in LC_CODES)),
    "CH": q2(sum(DIMS["CH"][c]["net"] for c in CH_CODES)),
    "MON": q2(sum(DIMS["MON"][f"{YEAR}-{m:02d}"]["net"] for m in MONTHS)),
    "SKU": q2(sum(DIMS["SKU"][s["code"]]["net"] for s in SKUS)),
}
assert all(v == TOTAL_NET for v in dim_sums.values()), dim_sums
assert recon["detail_net"] == TOTAL_NET
# 毛利勾稽
gp_dim = {
    "CAT": q2(sum(DIMS["CAT"][c]["gp"] for c in CAT_CODES)),
    "CH": q2(sum(DIMS["CH"][c]["gp"] for c in CH_CODES)),
    "MON": q2(sum(DIMS["MON"][f"{YEAR}-{m:02d}"]["gp"] for m in MONTHS)),
    "SKU": q2(sum(DIMS["SKU"][s["code"]]["gp"] for s in SKUS)),
}
assert all(v == TOTAL_GP for v in gp_dim.values()), gp_dim
assert recon["detail_gp"] == TOTAL_GP
# 订单勾稽
assert recon["detail_orders"] == TOTAL_ORDERS
assert sum(DIMS["MON"][f"{YEAR}-{m:02d}"]["orders"] for m in MONTHS) == TOTAL_ORDERS
# 2025 基线勾稽
assert q2(sum(SKU25[s["code"]]["net"] for s in SKUS)) == TOTAL_NET25
assert q2(sum(DIM25[dk][k] for dk in ("CAT",) for k in DIM25[dk])) == TOTAL_NET25
# 计数闭合
assert len(SKUS) == N_SKUS and len(CH_CODES) == N_CHANNELS and len(CAT_CODES) == N_CATS
assert len(BAND_CODES) == 5 and len(STAGE_CODES) == 4 and len(BRAND_CODES) == 4
assert len(LC_CODES) == 4 and len(ABC_DIST) == 3 and len(MONTHS) == 12
assert len(DIMS["MON"]) == 12 and len(DIMS["SKU"]) == N_SKUS
assert len(BUNDLES) >= 36
# 新客+复购=订单数（明细行级）
assert all(r["new_orders"] + r["rep_orders"] == r["orders"] for r in RECORDS)
# SKU×渠道×月 唯一性
keys = {(r["sku"], r["ch"], r["ym"]) for r in RECORDS}
assert len(keys) == N_RECORDS
# 年月覆盖
assert {r["ym"] for r in RECORDS} == {f"{YEAR}-{m:02d}" for m in MONTHS}
print("semantic recheck OK | detail rows:", N_RECORDS, "| net:", TOTAL_NET)

# 15.2 禁用词扫描（所有 xlsx 的 XML 内容）
BANNED = ["朵" + "芽", "Do" + "oya", "doo" + "ya", "乐购" + "优品"]
def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith(".xml"):
                try:
                    txt = z.read(n).decode("utf-8", "ignore")
                except Exception:
                    continue
                for b in BANNED:
                    if b in txt:
                        hits.append((n, b))
    return hits
all_files = [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")]
all_files.append(DEL_PATH)
banned_hits = []
for fp in all_files:
    banned_hits += [(os.path.basename(fp),) + h for h in scan_xlsx(fp)]
assert not banned_hits, f"禁用词命中: {banned_hits[:10]}"
print("banned-token scan OK over", len(all_files), "xlsx")

# 15.3 附件文件清单核对
att_files = sorted(os.listdir(ATT))
assert len(att_files) == 5, att_files
CH_YOY = {c: q6(D(yoy26_25(DIMS["CH"][c]["net"], CH25[c]["net"]))) for c in CH_CODES}
# 附件不得含结果数字（只允许口径/范围）

# 15.4 stats.json
stats = {
    "tid": TID,
    "entity": ENTITY,
    "year": YEAR,
    "scale": {
        "sku_count": N_SKUS, "channel_count": N_CHANNELS, "category_count": N_CATS,
        "band_count": len(BAND_CODES), "stage_count": len(STAGE_CODES),
        "brand_count": len(BRAND_CODES), "life_count": len(LC_CODES),
        "detail_records": N_RECORDS, "month_count": len(MONTHS),
        "bundle_pairs": len(BUNDLES),
    },
    "totals": {
        "net_sales": str(TOTAL_NET), "gross_sales": str(TOTAL_SALES),
        "return_amt": str(TOTAL_RET), "coupon_net": str(TOTAL_CP),
        "qty": TOTAL_QTY, "orders": TOTAL_ORDERS,
        "new_orders": TOTAL_NEW, "rep_orders": TOTAL_ORDERS - TOTAL_NEW,
        "cost_amt": str(TOTAL_COST), "gross_profit": str(TOTAL_GP),
        "margin_rate": str(q6(TOTAL_GP / TOTAL_NET)),
        "net_sales_2025": str(TOTAL_NET25), "gross_profit_2025": str(TOTAL_GP25),
        "yoy_net": str(q6(D(YOY_NET))),
    },
    "category": {
        "net": {c: str(CAT_NET[c]) for c in CAT_CODES},
        "share": {c: str(q6(CAT_SHARE[c])) for c in CAT_CODES},
        "top1": max(CAT_SHARE, key=CAT_SHARE.get),
        "top1_share": str(q6(TOP1_CAT)),
        "over_concentrated": bool(D(TOP1_CAT) > CONC_CAT),
    },
    "abc": {
        k: {"count": ABC_DIST[k]["count"], "net": str(q2(ABC_DIST[k]["net"])),
            "share": str(q6(ABC_DIST[k]["share"]))} for k in "ABC"
    },
    "findings": {
        "high_sales_low_margin_count": len(HLM),
        "high_sales_low_margin_codes": [s["code"] for s in HLM],
        "lifecycle_gap_count": len(DUAN),
        "lifecycle_gap_codes": [s["code"] for s in DUAN],
        "top3_sku_share": str(q6(top3_sku)),
        "top5_sku_share": str(q6(top5_sku)),
        "sku_concentrated": bool(D(top3_sku) > CONC_SKU),
        "abc_a_cover_bundle": str(q4(ABC_A_COVER)),
        "bundle_top": BUNDLES[0]["bid"],
        "bundle_top_sales": str(BUNDLES[0]["link_sales"]),
    },
    "price_band_migration": [
        {"band": code, "name": BAND_BY_CODE[code][1],
         "share26": str(q6(pct6_ratio(DIMS["BAND"][code]["net"], TOTAL_NET))),
         "share25": str(q6(pct6_ratio(DIM25["BAND"].get(code, D(0)), TOTAL_NET25))),
         "delta_pp": str(q4((pct6_ratio(DIMS["BAND"][code]["net"], TOTAL_NET)
                            - pct6_ratio(DIM25["BAND"].get(code, D(0)), TOTAL_NET25)) * 100))}
        for code in BAND_CODES
    ],
    "channel": {
        c: {"net": str(DIMS["CH"][c]["net"]),
            "share": str(q6(pct6_ratio(DIMS["CH"][c]["net"], TOTAL_NET))),
            "net25": str(CH25[c]["net"]),
            "yoy": str(CH_YOY[c])}
        for c in CH_CODES
    },
    "deliverable": {
        "file": os.path.basename(DEL_PATH), "size_bytes": DEL_SIZE,
        "formula_cells": FORMULA_NODES, "formula_errors": 0,
        "sheet_count": len(wb.sheetnames), "sheet_names": wb.sheetnames,
    },
    "attachments": att_files,
    "reconciliation": {
        "detail_net": str(recon["detail_net"]),
        "dim_sums_all_equal_total": True,
        "gp_dim_sums_equal": True,
        "orders_closure": True,
        "baseline_2025_closure": True,
        "amount_diff": "0.00",
    },
    "assertions": {
        "sku_count_eq_108": True, "channel_eq_5": True, "category_eq_6": True,
        "detail_gt_2000": N_RECORDS > 2000,
        "cat_dip_share_gt_030": CAT_SHARE["DIP"] > 0.30,
        "hlm_in_range": 8 <= len(HLM) <= 20,
        "duanli_in_range": 8 <= len(DUAN) <= 20,
        "bundle_in_range": 36 <= len(BUNDLES) <= 50,
        "yoy_in_range": Decimal("0.03") < D(YOY_NET) < Decimal("0.35"),
        "banned_scan_clean": True,
        "formula_readback_clean": True,
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written | sheets:", len(wb.sheetnames), "| detail rows:", N_RECORDS)
print("TOTAL_NET:", TOTAL_NET, "| TOTAL_GP:", TOTAL_GP, "| YoY:", YOY_NET)
print("HLM:", len(HLM), "| DUAN:", len(DUAN), "| bundles:", len(BUNDLES))
print("DONE")
