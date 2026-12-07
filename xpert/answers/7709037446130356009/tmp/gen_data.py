#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446130356009 年度预算与滚动预测工作流 > 汇总业务预算假设（P2，meta_hit=false）
场景：棉朵BloomBaby 2027 年度预算基线假设首轮全量汇总——5渠道×6品类=30个假设单元格，
      汇总多部门多版本原始提交，统一口径（年度粒度/CNY/元/不含税）、去重合并、
      版本-置信-部门序裁决，标记冲突/缺失/低置信/粒度降级/口径归一，
      输出年度基线假设主表、渠道/品类汇总、去重合并明细、差异说明与闭合校验底稿。
      本题不承接滚动修订（滚动预测假设更新属姊妹题 T3 场景）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037446130356009"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BUDGET_YEAR = 2027
BASE_YEAR = 2026
SUBMIT_START = date(2026, 11, 2)
SUBMIT_END = date(2026, 11, 20)
AGG_DEADLINE = date(2026, 11, 27)
REVIEW_DATE = date(2026, 12, 4)
REPORT_DATE = date(2026, 12, 11)
TAX_RATE = Decimal("0.13")          # 母婴商品增值税率：含税→不含税 ÷1.13
UNIT_WAN = Decimal("10000")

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
PCT0_FMT = "0%"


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


def clamp(x, lo, hi):
    return max(D(lo), min(D(hi), D(x)))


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
# 二、渠道、品类、部门与单元格基数矩阵
# ============================================================
# 责任部门：code, 名称, 权威序（数值小者优先，仅用于同置信度裁决）
DEPTS = [
    ("FIN", "财务部", 1),
    ("CHOPS", "渠道运营部", 2),
    ("PROD", "商品部", 3),
    ("MKT", "营销部", 4),
    ("SC", "供应链部", 5),
    ("DATA", "数据分析部", 6),
]
DEPT_NAME = {d[0]: d[1] for d in DEPTS}
DEPT_PRIO = {d[0]: d[2] for d in DEPTS}
CONF_RANK = {"高": 3, "中": 2, "低": 1}

# 渠道：code, 名称, 2026年GMV基数(元), 转化率基准, 广告费率基准, GMV增长基准,
#       复购率加成, 客单价系数, 毛利率调整, 物流费率调整, 周转系数, 上新系数
CHANNELS = [
    ("TM", "天猫",   Decimal("520000000"), Decimal("0.0320"), Decimal("0.105"), Decimal("0.140"),
     Decimal("0.020"), Decimal("1.00"), Decimal("0.010"), Decimal("0.000"), Decimal("1.00"), Decimal("1.00")),
    ("JD", "京东",   Decimal("310000000"), Decimal("0.0280"), Decimal("0.088"), Decimal("0.110"),
     Decimal("0.030"), Decimal("1.02"), Decimal("-0.010"), Decimal("-0.004"), Decimal("0.95"), Decimal("0.95")),
    ("DY", "抖音",   Decimal("280000000"), Decimal("0.0450"), Decimal("0.145"), Decimal("0.220"),
     Decimal("-0.010"), Decimal("0.94"), Decimal("-0.020"), Decimal("0.006"), Decimal("1.08"), Decimal("1.15")),
    ("XC", "小程序", Decimal("180000000"), Decimal("0.0580"), Decimal("0.062"), Decimal("0.160"),
     Decimal("0.060"), Decimal("1.00"), Decimal("0.015"), Decimal("-0.002"), Decimal("0.92"), Decimal("0.90")),
    ("XH", "小红书", Decimal("120000000"), Decimal("0.0240"), Decimal("0.118"), Decimal("0.190"),
     Decimal("0.010"), Decimal("1.08"), Decimal("0.020"), Decimal("0.003"), Decimal("1.05"), Decimal("1.10")),
]
CH = {c[0]: c for c in CHANNELS}
CH_ORDER = [c[0] for c in CHANNELS]
TOTAL_GMV_2026 = q2(sum(c[2] for c in CHANNELS))
assert TOTAL_GMV_2026 == Decimal("1410000000"), TOTAL_GMV_2026

# 品类：code, 名称, 客单价基准, 复购率基准, 毛利率基准, 物流费率基准, 周转天数基准,
#       年上新次数基准, 增长调整, 转化率系数, 广告费率系数
CATS = [
    ("PWD", "奶粉",       Decimal("268"), Decimal("0.46"), Decimal("0.33"), Decimal("0.065"), Decimal("82"), Decimal("5"),
     Decimal("0.010"), Decimal("1.00"), Decimal("0.90")),
    ("DIA", "纸尿裤",     Decimal("186"), Decimal("0.50"), Decimal("0.27"), Decimal("0.072"), Decimal("68"), Decimal("7"),
     Decimal("0.005"), Decimal("1.05"), Decimal("0.85")),
    ("WIP", "湿巾",       Decimal("59"),  Decimal("0.36"), Decimal("0.46"), Decimal("0.045"), Decimal("52"), Decimal("9"),
     Decimal("-0.005"), Decimal("0.90"), Decimal("1.10")),
    ("CAR", "洗护",       Decimal("92"),  Decimal("0.32"), Decimal("0.54"), Decimal("0.048"), Decimal("66"), Decimal("6"),
     Decimal("0.015"), Decimal("0.85"), Decimal("1.00")),
    ("FOD", "辅食",       Decimal("76"),  Decimal("0.34"), Decimal("0.41"), Decimal("0.052"), Decimal("58"), Decimal("11"),
     Decimal("0.020"), Decimal("1.15"), Decimal("1.25")),
    ("FED", "喂养器具",   Decimal("158"), Decimal("0.26"), Decimal("0.39"), Decimal("0.061"), Decimal("88"), Decimal("4"),
     Decimal("-0.010"), Decimal("0.80"), Decimal("1.15")),
]
CAT = {c[0]: c for c in CATS}
CAT_ORDER = [c[0] for c in CATS]
CAT_NAME = {c[0]: c[1] for c in CATS}
CH_NAME = {c[0]: c[1] for c in CHANNELS}

# 渠道内品类权重（每渠道合计=1，按渠道经营结构差异化）
CH_CAT_W = {
    "TM": {"PWD": D("0.22"), "DIA": D("0.20"), "WIP": D("0.10"), "CAR": D("0.14"), "FOD": D("0.14"), "FED": D("0.20")},
    "JD": {"PWD": D("0.25"), "DIA": D("0.24"), "WIP": D("0.08"), "CAR": D("0.11"), "FOD": D("0.12"), "FED": D("0.20")},
    "DY": {"PWD": D("0.15"), "DIA": D("0.18"), "WIP": D("0.12"), "CAR": D("0.10"), "FOD": D("0.28"), "FED": D("0.17")},
    "XC": {"PWD": D("0.20"), "DIA": D("0.22"), "WIP": D("0.14"), "CAR": D("0.16"), "FOD": D("0.12"), "FED": D("0.16")},
    "XH": {"PWD": D("0.12"), "DIA": D("0.12"), "WIP": D("0.10"), "CAR": D("0.18"), "FOD": D("0.10"), "FED": D("0.38")},
}
for ch in CH_ORDER:
    assert abs(sum(CH_CAT_W[ch].values()) - D("1")) < D("0.000001"), ch

# 口径默认值（缺失字段补齐依据，正式值见附件04）
CAT_DEFAULT_MARGIN = {c[0]: c[4] for c in CATS}     # 品类默认毛利率
CAT_DEFAULT_LOGI = {c[0]: c[5] for c in CATS}       # 品类默认物流费率
CAT_DEFAULT_TURN = {c[0]: int(c[6]) for c in CATS}   # 品类默认库存周转天数
CH_DEFAULT_AD = {c[0]: c[4] for c in CHANNELS}      # 渠道默认广告费率
# 无默认值字段：GMV增长率/客单价/转化率/复购率/年上新次数 —— 缺失即「待补」
NO_DEFAULT_FIELDS = {"growth", "aov", "conv", "rep", "new"}

BUSINESS_FIELDS = ["base", "growth", "aov", "conv", "rep", "margin", "ad", "logi", "new", "turn"]
FIELD_LABEL = {
    "base": "2026年基数", "growth": "GMV增长率", "aov": "客单价", "conv": "转化率",
    "rep": "复购率", "margin": "毛利率", "ad": "广告费率", "logi": "物流费率",
    "new": "年上新次数", "turn": "库存周转目标",
}

# ============================================================
# 三、单元格基数（万元整数，最大余数法保证渠道合计=渠道总基数）
# ============================================================
UNIT_BASE = Decimal("10000")


def build_cell_bases():
    """每格 2026 GMV 基数：渠道总基数×品类权重，取整到万元（10000元）级。"""
    bases = {}
    for ch in CH_ORDER:
        total = CH[ch][2]
        total_units = int(total / UNIT_BASE)
        raws = []
        for cat in CAT_ORDER:
            raw_units = D(total) * CH_CAT_W[ch][cat] / UNIT_BASE
            raws.append((cat, raw_units))
        floors = {cat: int(raw) for cat, raw in raws}
        rem = total_units - sum(floors.values())
        order = sorted(raws, key=lambda kv: kv[1] - int(kv[1]), reverse=True)
        for cat, _ in order[:rem]:
            floors[cat] += 1
        for cat in CAT_ORDER:
            bases[(ch, cat)] = Decimal(floors[cat]) * UNIT_BASE
        assert sum(bases[(ch, cat)] for cat in CAT_ORDER) == total, ch
    assert sum(bases.values()) == TOTAL_GMV_2026
    return bases


CELL_BASE = build_cell_bases()
CELLS = [(ch, cat) for ch in CH_ORDER for cat in CAT_ORDER]
assert len(CELLS) == 30

# ============================================================
# 四、单元格规范值（canonical）生成：渠道画像×品类画像+确定性扰动
# ============================================================
# CHANNELS 列序: code,name,gmv2026,conv,ad,growth,repb,aovf,margin_adj,logi_adj,turn_f,new_f
# CATS   列序: code,name,aov,rep,margin,logi,turn,new,gadj,convf,adf


def canon_values(ch, cat):
    """返回 dict：base/growth/aov/conv/rep/margin/ad/logi/new/turn（Decimal/int）。"""
    c = CH[ch]
    k = CAT[cat]
    rng = random.Random(7709000 + CH_ORDER.index(ch) * 131 + CAT_ORDER.index(cat) * 977)
    u = lambda a, b: D(str(round(rng.uniform(a, b), 6)))
    out = {}
    out["base"] = CELL_BASE[(ch, cat)]
    out["growth"] = q6(clamp(D(c[5]) + D(k[8]) + u(-0.015, 0.015), "0.06", "0.30"))
    out["aov"] = q2(clamp(D(k[2]) * D(c[7]) * u(0.97, 1.03), "10", "2000"))
    out["conv"] = q6(clamp(D(c[3]) * D(k[9]) * u(0.95, 1.05), "0.005", "0.25"))
    out["rep"] = q6(clamp(D(k[3]) + D(c[6]) + u(-0.02, 0.02), "0.10", "0.70"))
    out["margin"] = q6(clamp(D(k[4]) + D(c[8]) + u(-0.015, 0.015), "0.12", "0.70"))
    out["ad"] = q6(clamp(D(c[4]) * D(k[10]) + u(-0.008, 0.008), "0.02", "0.25"))
    out["logi"] = q6(clamp(D(k[5]) + D(c[9]) + u(-0.006, 0.006), "0.015", "0.15"))
    out["new"] = int(max(1, min(24, round(float(D(k[7]) * D(c[11])) + rng.uniform(-0.6, 0.6)))))
    out["turn"] = int(max(25, min(130, round(float(D(k[6]) * D(c[10])) + rng.uniform(-4, 4)))))
    return out


# ============================================================
# 五、特殊单元格计划（判例工程）
# ============================================================
# missing: 全部提交缺该字段；conf_all: 全部提交置信=低；no_default: 无常规三方提交；
# prod_jitter/prod_conf: 商品部高置信偏离值；extras: 追加提交（dict 列表）
V11_CHANNELS = {"TM", "DY"}   # 渠道运营部对天猫/抖音出 V1.1 修订版


def _jitter_vals(base, fields):
    """基于 canonical 值做小幅偏离（用于冲突/修订提交）。"""
    v = dict(base)
    for f, delta in fields.items():
        if f in ("new", "turn"):
            v[f] = int(v[f]) + int(delta)
        elif f == "base":
            v[f] = v[f]
        else:
            v[f] = q6(D(v[f]) + D(delta))
    return v


def _rev11_vals(base):
    """渠道运营 V1.1 修订值：增长率+2pp、广告费率+8%。"""
    v = dict(base)
    v["growth"] = q6(clamp(D(v["growth"]) + D("0.02"), "0.06", "0.30"))
    v["ad"] = q6(clamp(D(v["ad"]) * D("1.08"), "0.02", "0.25"))
    return v


SPECIALS = {
    ("XC", "CAR"): {"missing": {"turn"}},
    ("TM", "FED"): {"missing": {"margin"}},
    ("JD", "WIP"): {"missing": {"ad"}},
    ("XH", "FOD"): {"missing": {"new"}},
    ("TM", "DIA"): {"conf_all": "低"},
    ("DY", "FED"): {"conf_all": "低"},
    ("XH", "FED"): {"no_default": True},
    ("JD", "DIA"): {"prod_unit": "万元",
                    "extras": [
                        {"dept": "MKT", "ver": "V1.0", "gran": "年度", "ccy": "USD", "unit": "元",
                         "tax": "不含税", "conf": "中", "jitter": {"growth": "0.01", "ad": "0.012"}},
                        {"dept": "SC", "ver": "V1.0", "gran": "年度", "ccy": "CNY", "unit": "元",
                         "tax": "不含税", "conf": "高", "jitter": {"turn": -12, "logi": "0.008"}},
                    ]},
    ("DY", "WIP"): {"extras": [
        {"dept": "MKT", "ver": "V1.0", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "含税", "conf": "中", "jitter": {}},
    ]},
    ("TM", "PWD"): {"extras": [
        {"dept": "MKT", "ver": "V1.1", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "高",
         "jitter": {"growth": "0.01", "ad": "0.018", "rep": "0.01"}},
    ]},
    ("XC", "PWD"): {"extras": [
        {"dept": "MKT", "ver": "V1.1", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {"ad": "0.024", "rep": "0.02"}},
        {"dept": "SC", "ver": "V1.1", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {"turn": -10, "logi": "0.005"}},
    ]},
    ("DY", "PWD"): {"extras": [
        {"dept": "SC", "ver": "V1.0", "gran": "季度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {"growth": "-0.03"}},
    ]},
    ("XC", "FOD"): {"extras": [
        {"dept": "MKT", "ver": "V1.0", "gran": "月度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {"conv": "0.004"}},
    ]},
    ("JD", "FOD"): {"prod_jitter": True, "prod_conf": "高",
                    "prod_jitter_fields": {"growth": "0.025", "margin": "0.020", "ad": "0.006"}},
    ("JD", "FED"): {"prod_jitter": True, "prod_conf": "高",
                    "prod_jitter_fields": {"growth": "0.022", "margin": "0.018", "conv": "-0.002"}},
    ("XC", "DIA"): {"prod_jitter": True, "prod_conf": "高",
                    "prod_jitter_fields": {"growth": "0.028", "margin": "0.022", "rep": "0.015"}},
    ("XH", "PWD"): {"prod_jitter": True, "prod_conf": "高",
                    "prod_jitter_fields": {"growth": "0.024", "margin": "0.019", "logi": "-0.004"}},
    ("JD", "CAR"): {"extras": [
        {"dept": "DATA", "ver": "V1.0", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {}, "basis_tag": "复核确认"},
    ]},
    ("XH", "WIP"): {"extras": [
        {"dept": "DATA", "ver": "V1.0", "gran": "年度", "ccy": "CNY", "unit": "元",
         "tax": "不含税", "conf": "中", "jitter": {}, "basis_tag": "复核确认"},
    ]},
}

# XH-FED（小红书×喂养器具）无常规三方提交：仅供应链季度+数据分析月度（降级判例）
XH_FED_EXTRA = [
    {"dept": "SC", "ver": "V1.0", "gran": "季度", "ccy": "CNY", "unit": "元",
     "tax": "不含税", "conf": "中", "jitter": {"turn": -6}},
    {"dept": "DATA", "ver": "V1.0", "gran": "月度", "ccy": "CNY", "unit": "元",
     "tax": "不含税", "conf": "中", "jitter": {"turn": 5, "new": 1}},
]

# ============================================================
# 六、原始提交台账生成
# ============================================================
BASIS_TPL = {
    "FIN": "财务预算编制口径，基于{base_year}年1-11月实际GMV与年度目标分解",
    "CHOPS": "渠道运营计划与大促节奏测算，结合{ch_name}{cat_name}流量与转化趋势",
    "PROD": "商品企划与品类策略，基于{ch_name}{cat_name}竞品对标与上新计划",
    "MKT": "营销投放与拉新预算测算，基于{ch_name}{cat_name}ROI目标",
    "SC": "供应链与库存计划，基于{ch_name}{cat_name}周转与缺货风险",
    "DATA": "数据复核提交，基于经营驾驶舱{ch_name}{cat_name}指标",
}


def make_rec(seq_hint, dept, ch, cat, ver, gran, ccy, unit, tax, conf, vals, basis_extra=""):
    c = canon_values(ch, cat)
    v = dict(c)
    v.update(vals)  # vals 覆盖 canonical（jitter/修订值）
    # 缺失字段置 None
    sp = SPECIALS.get((ch, cat), {})
    for f in sp.get("missing", set()):
        v[f] = None
    # 单位/币种/税率对提交值的影响（仅影响 base 展示口径）
    base_raw = v["base"]
    if unit == "万元":
        base_raw = q2(base_raw / UNIT_WAN)
    if tax == "含税":
        base_raw = q2(base_raw * (D("1") + TAX_RATE))
    if ccy == "USD":
        base_raw = q2(base_raw / D("7.20"))
    tpl = BASIS_TPL[dept]
    basis = tpl.format(base_year=BASE_YEAR, ch_name=CH_NAME[ch], cat_name=CAT_NAME[cat])
    if basis_extra:
        basis += "；" + basis_extra
    if ver != "V1.0":
        basis += f"；{ver}修订稿"
    return {
        "dept": dept, "ch": ch, "cat": cat, "ver": ver, "gran": gran,
        "ccy": ccy, "unit": unit, "tax": tax, "conf": conf,
        "vals": v, "base_raw": base_raw, "basis": basis,
    }


def gen_records():
    """生成全部原始提交（未编号）。返回 list[rec]。"""
    recs = []
    for ch, cat in CELLS:
        sp = SPECIALS.get((ch, cat), {})
        canon = canon_values(ch, cat)
        conf_default = sp.get("conf_all", "中")
        if not sp.get("no_default"):
            # 财务部 V1.0 基准提交
            vals = dict(canon)
            if sp.get("prod_jitter"):
                pass
            recs.append(make_rec(None, "FIN", ch, cat, "V1.0", "年度", "CNY", "元", "不含税",
                                 conf_default, vals))
            # 渠道运营部：天猫/抖音 V1.1 修订，其余 V1.0 与财务一致（去重判例）
            if ch in V11_CHANNELS:
                recs.append(make_rec(None, "CHOPS", ch, cat, "V1.1", "年度", "CNY", "元",
                                     "不含税", conf_default, _rev11_vals(canon)))
            else:
                recs.append(make_rec(None, "CHOPS", ch, cat, "V1.0", "年度", "CNY", "元",
                                     "不含税", conf_default, dict(canon)))
            # 商品部 V1.0：常规与财务一致；判例格高置信偏离
            if sp.get("prod_jitter"):
                pv = _jitter_vals(canon, sp["prod_jitter_fields"])
                recs.append(make_rec(None, "PROD", ch, cat, "V1.0", "年度", "CNY", "元",
                                     "不含税", sp.get("prod_conf", "中"), pv))
            else:
                unit = sp.get("prod_unit", "元")
                recs.append(make_rec(None, "PROD", ch, cat, "V1.0", "年度", "CNY", unit,
                                     "不含税", conf_default, dict(canon)))
        # 追加提交
        for ex in sp.get("extras", []):
            ev = _jitter_vals(canon, ex.get("jitter", {}))
            recs.append(make_rec(None, ex["dept"], ch, cat, ex["ver"], ex["gran"], ex["ccy"],
                                 ex["unit"], ex["tax"], ex["conf"], ev,
                                 basis_extra=ex.get("basis_tag", "")))
    # XH-FED 降级判例：无常规三方，仅季度+月度
    ch, cat = "XH", "FED"
    canon = canon_values(ch, cat)
    for ex in XH_FED_EXTRA:
        ev = _jitter_vals(canon, ex.get("jitter", {}))
        recs.append(make_rec(None, ex["dept"], ch, cat, ex["ver"], ex["gran"], ex["ccy"],
                             ex["unit"], ex["tax"], ex["conf"], ev))
    # 排序：渠道序→品类序→部门权威序→版本序，保证台账按单元格聚集
    recs.sort(key=lambda r: (CH_ORDER.index(r["ch"]), CAT_ORDER.index(r["cat"]),
                             DEPT_PRIO[r["dept"]], r["ver"]))
    for i, r in enumerate(recs, 1):
        r["rid"] = f"AS-{BUDGET_YEAR}-{i:04d}"
    return recs


RAW = gen_records()
N_RAW = len(RAW)

# ============================================================
# 七、口径归一与池过滤
# ============================================================
def normalize_base(rec):
    """返回 (归一化基数Decimal|None, 归一化标记list)。USD 直接剔除。"""
    flags = []
    if rec["ccy"] != "CNY":
        return None, ["币种不符"]
    base = D(rec["base_raw"])
    if rec["unit"] == "万元":
        base = base * UNIT_WAN
        flags.append("金额单位归一")
    if rec["tax"] == "含税":
        base = q2(base / (D("1") + TAX_RATE))
        flags.append("税率口径归一")
    return q2(base), flags


def ver_key(v):
    try:
        return tuple(int(x) for x in v.lstrip("Vv").split("."))
    except Exception:
        return (0,)


def tuple_key(vals, gran):
    return tuple(vals.get(f) for f in BUSINESS_FIELDS) + (gran,)


# 归一化每条记录：nvals = 归一化口径下的业务值（base 替换为归一化基数）
for r in RAW:
    nb, nf = normalize_base(r)
    r["nbase"] = nb
    r["norm_flags"] = nf
    r["nvals"] = dict(r["vals"])
    r["nvals"]["base"] = nb

# ============================================================
# 八、分组去重、版本/置信/部门序裁决、缺失补齐、标记
# ============================================================
DEFAULT_FILL = {
    "margin": lambda ch, cat: q6(CAT_DEFAULT_MARGIN[cat]),
    "ad": lambda ch, cat: q6(CH_DEFAULT_AD[ch]),
    "logi": lambda ch, cat: q6(CAT_DEFAULT_LOGI[cat]),
    "turn": lambda ch, cat: int(CAT_DEFAULT_TURN[cat]),
}

CELL_RESULT = {}   # (ch,cat) -> dict(采纳组, 标记等)
ISSUES = []        # 差异说明条目

for ch, cat in CELLS:
    cell_recs = [r for r in RAW if r["ch"] == ch and r["cat"] == cat]
    # 1) 币种剔除
    cny_recs = []
    for r in cell_recs:
        if r["ccy"] != "CNY":
            r["mark"] = "剔除-币种"
            r["group"] = None
            ISSUES.append({
                "type": "币种剔除", "cell": (ch, cat), "field": "币种/基数",
                "orig": f"{r['rid']} {DEPT_NAME[r['dept']]} 提交币种={r['ccy']}，基数原值={r['base_raw']}",
                "concl": "币种非CNY，不参与年度基线合并，退回提交部门更正",
                "rule": "附件05§2.1 币种口径", "dept": r["dept"], "rid": r["rid"],
            })
        else:
            cny_recs.append(r)
    # 2) 粒度池：存在年度记录则非年度剔除；否则降级池
    annual = [r for r in cny_recs if r["gran"] == "年度"]
    downgraded = not annual
    pool = cny_recs if downgraded else annual
    for r in cny_recs:
        if r["gran"] != "年度":
            if downgraded:
                pass  # 降级池成员，稍后统一裁决
            else:
                r["mark"] = "剔除-粒度不符"
                r["group"] = None
                ISSUES.append({
                    "type": "粒度剔除", "cell": (ch, cat), "field": "时间粒度",
                    "orig": f"{r['rid']} {DEPT_NAME[r['dept']]} 粒度={r['gran']}，版本={r['ver']}",
                    "concl": "该单元格存在年度粒度记录，非年度粒度不进入基线合并",
                    "rule": "附件05§2.2 时间粒度口径", "dept": r["dept"], "rid": r["rid"],
                })
    # 3) 归并组：业务值元组（10字段+粒度）相同即合并；组版本/置信取成员最优
    groups = {}
    for r in pool:
        key = tuple_key(r["nvals"], r["gran"])
        groups.setdefault(key, []).append(r)
    glist = []
    for key, members in groups.items():
        vmax = max(members, key=lambda r: ver_key(r["ver"]))["ver"]
        vmax_set = [r for r in members if r["ver"] == vmax]
        cmax = max(CONF_RANK[r["conf"]] for r in vmax_set)
        top = [r for r in vmax_set if CONF_RANK[r["conf"]] == cmax]
        rep = min(top, key=lambda r: (DEPT_PRIO[r["dept"]], r["rid"]))
        glist.append({"key": key, "members": members, "rep": rep,
                      "ver": vmax, "conf": rep["conf"], "conf_rank": cmax})
    vmax_all = max(ver_key(g["ver"]) for g in glist)
    vmax_str = next(g["ver"] for g in glist if ver_key(g["ver"]) == vmax_all)
    cand = [g for g in glist if ver_key(g["ver"]) == vmax_all]
    losers_ver = [g for g in glist if ver_key(g["ver"]) != vmax_all]
    for g in losers_ver:
        for m in g["members"]:
            m["group"] = g
            m["mark"] = "版本落选" if m is g["rep"] else "合并重复"
        ISSUES.append({
            "type": "版本落选", "cell": (ch, cat), "field": "版本号",
            "orig": f"{g['rep']['rid']} {DEPT_NAME[g['rep']['dept']]} 版本={g['ver']} 置信={g['conf']}",
            "concl": f"存在更高版本{vmax_str}提交，{g['ver']}组不进入采纳",
            "rule": "附件05§3.1 版本优先", "dept": g["rep"]["dept"], "rid": g["rep"]["rid"],
        })
    # 4) 候选组裁决
    conflict = False
    if downgraded:
        # 降级池：不做同值冲突裁决，按 版本→置信→部门序→编号 取最优单条
        def _down_key(r):
            vk = ver_key(r["ver"])
            return tuple(-x for x in vk) + (-CONF_RANK[r["conf"]], DEPT_PRIO[r["dept"]], r["rid"])
        best = min(pool, key=_down_key)
        bkey = tuple_key(best["nvals"], best["gran"])
        for g in cand:
            for m in g["members"]:
                m["group"] = g
                if m is best:
                    m["mark"] = "降级采纳"
                elif tuple_key(m["nvals"], m["gran"]) == bkey:
                    m["mark"] = "合并重复"
                else:
                    m["mark"] = "剔除-粒度不符"
                    ISSUES.append({
                        "type": "粒度剔除", "cell": (ch, cat), "field": "时间粒度",
                        "orig": f"{m['rid']} {DEPT_NAME[m['dept']]} 粒度={m['gran']}，版本={m['ver']}",
                        "concl": "单元格无年度记录进入降级池，非最优粒度记录剔除",
                        "rule": "附件05§2.2 降级条款", "dept": m["dept"], "rid": m["rid"],
                    })
        adopted_vals = dict(best["nvals"])
        meta = {"ver": best["ver"], "conf": best["conf"], "dept": best["dept"],
                "rid": best["rid"], "basis": best["basis"], "gran": best["gran"]}
        CELL_RESULT[(ch, cat)] = {
            "vals": adopted_vals, "meta": meta, "conflict": False, "downgraded": True,
            "norm_cell": any(any(f in ("金额单位归一", "税率口径归一") for f in r["norm_flags"])
                            for r in cell_recs), "winner_group": None,
        }
        ISSUES.append({
            "type": "粒度降级", "cell": (ch, cat), "field": "时间粒度",
            "orig": f"{best['rid']} {DEPT_NAME[best['dept']]} 粒度={best['gran']} 版本={best['ver']}",
            "concl": f"该单元格无年度粒度提交，降级采纳{best['gran']}记录并加注粒度降级标记",
            "rule": "附件05§2.2 降级条款", "dept": best["dept"], "rid": best["rid"],
        })
    else:
        conflict = len(cand) > 1
        if conflict:
            winner = sorted(cand, key=lambda g: (-g["conf_rank"], DEPT_PRIO[g["rep"]["dept"]],
                                                 g["rep"]["rid"]))[0]
            for g in cand:
                for m in g["members"]:
                    m["group"] = g
                    if g is winner:
                        m["mark"] = "采纳" if m is g["rep"] else "合并重复"
                    else:
                        m["mark"] = "冲突落选" if m is g["rep"] else "合并重复"
            diff_fields = []
            for fi, f in enumerate(BUSINESS_FIELDS):
                wv = winner["key"][fi]
                if any(g["key"][fi] != wv for g in cand if g is not winner):
                    diff_fields.append(FIELD_LABEL[f])
            CELL_RESULT[(ch, cat)] = {"conflict": True, "downgraded": False}
            ISSUES.append({
                "type": "冲突裁决", "cell": (ch, cat), "field": "、".join(diff_fields),
                "orig": "；".join(f"{g['rep']['rid']}({DEPT_NAME[g['rep']['dept']]} {g['conf']}置信)" for g in cand),
                "concl": f"同版本多值冲突，按置信等级→部门权威序采纳{winner['rep']['rid']}"
                         f"({DEPT_NAME[winner['rep']['dept']]} {winner['conf']}置信，版本{winner['ver']})",
                "rule": "附件05§3.2 冲突裁决", "dept": winner["rep"]["dept"],
                "rid": winner["rep"]["rid"], "winner": winner, "cands": cand,
            })
            win_g = winner
        else:
            win_g = cand[0]
            for m in win_g["members"]:
                m["group"] = win_g
                m["mark"] = "采纳" if m is win_g["rep"] else "合并重复"
            CELL_RESULT[(ch, cat)] = {"conflict": False, "downgraded": False}
        rep = win_g["rep"]
        adopted_vals = dict(rep["nvals"])
        meta = {"ver": win_g["ver"], "conf": win_g["conf"], "dept": rep["dept"],
                "rid": rep["rid"], "basis": rep["basis"], "gran": rep["gran"]}
        CELL_RESULT[(ch, cat)].update({
            "vals": adopted_vals, "meta": meta,
            "norm_cell": any(any(f in ("金额单位归一", "税率口径归一") for f in r["norm_flags"])
                            for r in cell_recs),
            "winner_group": win_g,
        })
    # 5) 缺失字段补齐/待补（降级与正常池共用）
    res = CELL_RESULT[(ch, cat)]
    meta = res["meta"]
    miss_fill, miss_pending = [], []
    for f in BUSINESS_FIELDS:
        if res["vals"].get(f) is None:
            if f in DEFAULT_FILL:
                res["vals"][f] = DEFAULT_FILL[f](ch, cat)
                miss_fill.append(f)
                ISSUES.append({
                    "type": "缺失补齐", "cell": (ch, cat), "field": FIELD_LABEL[f],
                    "orig": f"{meta['rid']} 采纳组{FIELD_LABEL[f]}为空",
                    "concl": f"按口径默认值补齐：{FIELD_LABEL[f]}={res['vals'][f]}（附件04默认表）",
                    "rule": "附件05§4.1 缺失默认补齐", "dept": meta["dept"], "rid": meta["rid"],
                })
            else:
                miss_pending.append(f)
                ISSUES.append({
                    "type": "待补", "cell": (ch, cat), "field": FIELD_LABEL[f],
                    "orig": f"{meta['rid']} 采纳组{FIELD_LABEL[f]}为空",
                    "concl": f"{FIELD_LABEL[f]}无统一默认口径，标记待补，暂不参与汇总合计",
                    "rule": "附件05§4.2 无默认即待补", "dept": meta["dept"], "rid": meta["rid"],
                })
    res["miss_fill"] = miss_fill
    res["miss_pending"] = miss_pending
    # 6) 低置信标记
    low_conf = CONF_RANK[meta["conf"]] <= CONF_RANK["低"]
    if low_conf:
        ISSUES.append({
            "type": "低置信", "cell": (ch, cat), "field": "置信等级",
            "orig": f"{meta['rid']} 采纳记录置信={meta['conf']}",
            "concl": "采纳假设置信等级为低，主表加注低置信标记，提交部门需补充依据复核",
            "rule": "附件05§5 置信标记", "dept": meta["dept"], "rid": meta["rid"],
        })
    # 7) 口径归一标记（该单元格存在被归一记录；币种剔除不算归一）
    def _has_norm(rr):
        return any(f in ("金额单位归一", "税率口径归一") for f in rr["norm_flags"])
    if any(_has_norm(r) for r in cell_recs):
        for r in [r for r in cell_recs if _has_norm(r)]:
            ISSUES.append({
                "type": "口径归一", "cell": (ch, cat), "field": "单位/税率口径",
                "orig": f"{r['rid']} {DEPT_NAME[r['dept']]} 单位={r['unit']} 税率口径={r['tax']}",
                "concl": "按附件02口径归一为元/不含税后参与合并：" + "、".join(r["norm_flags"]),
                "rule": "附件05§2.3 口径归一", "dept": r["dept"], "rid": r["rid"],
            })
    # 8) 综合标记
    flags = []
    if res["conflict"]:
        flags.append("冲突已裁决")
    if miss_fill:
        flags.append("缺失-默认补齐")
    if miss_pending:
        flags.append("待补")
    if low_conf:
        flags.append("低置信")
    if res["downgraded"]:
        flags.append("粒度降级")
    if res["norm_cell"]:
        flags.append("口径归一")
    if any(r.get("mark") and r["mark"].startswith("剔除") for r in cell_recs):
        flags.append("剔除记录")
    res["flags"] = "；".join(flags) if flags else "—"

# ============================================================
# 九、多维聚合（渠道/品类/公司）与闭合断言
# ============================================================
RATE_FIELDS = ["growth", "conv", "rep", "margin", "ad", "logi"]
RATE_LABEL = {"growth": "GMV增长率", "conv": "转化率", "rep": "复购率",
              "margin": "毛利率", "ad": "广告费率", "logi": "物流费率"}


def gmv27(base, growth):
    return q2(D(base) * (D("1") + D(growth)))


def weighted(vals_rows, field, num_fmt_round):
    """按2026基数加权平均；返回 ROUND 后 Decimal。"""
    num = sum(D(r["vals"]["base"]) * D(r["vals"][field]) for r in vals_rows)
    den = sum(D(r["vals"]["base"]) for r in vals_rows)
    if den == 0:
        return D("0")
    return num_fmt_round(num / den)


def agg_dim(dim_code, dim_list):
    """dim_code: 'ch'/'cat'；返回 {code: agg}。"""
    out = {}
    for code in dim_list:
        rows = []
        for ch, cat in CELLS:
            if (ch if dim_code == "ch" else cat) == code:
                res = CELL_RESULT[(ch, cat)]
                rows.append({"ch": ch, "cat": cat, "vals": res["vals"], "res": res})
        base_sum = q2(sum(D(r["vals"]["base"]) for r in rows))
        gmv_sum = q2(sum(gmv27(r["vals"]["base"], r["vals"]["growth"]) for r in rows))
        new_vals = [r["vals"]["new"] for r in rows if r["vals"].get("new") is not None]
        agg = {
            "cells": len(rows),
            "base": base_sum,
            "gmv27": gmv_sum,
            "growth_impl": q6(gmv_sum / base_sum - D("1")) if base_sum else D("0"),
            "aov": q2(weighted(rows, "aov", q2)),
            "new_sum": sum(int(x) for x in new_vals),
            "new_pending": len(rows) - len(new_vals),
        }
        for f in RATE_FIELDS:
            agg[f] = q6(weighted(rows, f, q6))
        agg["turn"] = q2(weighted(rows, "turn", lambda x: x.quantize(D("0.1"), rounding=ROUND_HALF_UP)))
        out[code] = agg
    return out


CH_AGG = agg_dim("ch", CH_ORDER)
CAT_AGG = agg_dim("cat", CAT_ORDER)

# 公司级
ALL_ROWS = [{"ch": ch, "cat": cat, "vals": CELL_RESULT[(ch, cat)]["vals"],
             "res": CELL_RESULT[(ch, cat)]} for ch, cat in CELLS]
CO_BASE = q2(sum(D(r["vals"]["base"]) for r in ALL_ROWS))
CO_GMV27 = q2(sum(gmv27(r["vals"]["base"], r["vals"]["growth"]) for r in ALL_ROWS))
CO = {
    "cells": len(ALL_ROWS),
    "base": CO_BASE,
    "gmv27": CO_GMV27,
    "growth_impl": q6(CO_GMV27 / CO_BASE - D("1")),
    "aov": q2(weighted(ALL_ROWS, "aov", q2)),
    "new_sum": sum(int(r["vals"]["new"]) for r in ALL_ROWS if r["vals"].get("new") is not None),
    "new_pending": sum(1 for r in ALL_ROWS if r["vals"].get("new") is None),
}
for f in RATE_FIELDS:
    CO[f] = q6(weighted(ALL_ROWS, f, q6))
CO["turn"] = q2(weighted(ALL_ROWS, "turn", lambda x: x.quantize(D("0.1"), rounding=ROUND_HALF_UP)))

# 闭合断言：标记覆盖、分维合计、金额勾稽
assert all(r.get("mark") for r in RAW), "存在未标记记录"
MARKS = {"采纳", "降级采纳", "合并重复", "冲突落选", "版本落选", "剔除-币种", "剔除-粒度不符"}
assert all(r["mark"] in MARKS for r in RAW)
for ch, cat in CELLS:
    recs = [r for r in RAW if r["ch"] == ch and r["cat"] == cat]
    adopted = [r for r in recs if r["mark"] in ("采纳", "降级采纳")]
    assert len(adopted) == 1, (ch, cat, len(adopted))
    # 采纳记录的归一化基数必须等于该格 canonical 基数
    assert adopted[0]["nbase"] == CELL_BASE[(ch, cat)], (ch, cat, adopted[0]["nbase"])
# 金额勾稽差=0
for ch in CH_ORDER:
    assert CH_AGG[ch]["base"] == CH[ch][2], (ch, CH_AGG[ch]["base"], CH[ch][2])
for cat in CAT_ORDER:
    cat_base = q2(sum(D(CELL_RESULT[(ch, cat)]["vals"]["base"]) for ch in CH_ORDER))
    assert cat_base == q2(sum(CELL_BASE[(ch, cat)] for ch in CH_ORDER))
    # 品类合计基数 = 各渠道该品类基数之和（无独立渠道总基数约束，内部一致即可）
assert CO_BASE == TOTAL_GMV_2026
assert q2(sum(a["base"] for a in CH_AGG.values())) == CO_BASE
assert q2(sum(a["base"] for a in CAT_AGG.values())) == CO_BASE
assert q2(sum(a["gmv27"] for a in CH_AGG.values())) == CO_GMV27
assert q2(sum(a["gmv27"] for a in CAT_AGG.values())) == CO_GMV27
# 计数闭合
N_ADOPT = sum(1 for r in RAW if r["mark"] in ("采纳", "降级采纳"))
N_DUP = sum(1 for r in RAW if r["mark"] == "合并重复")
N_CONF_LOSE = sum(1 for r in RAW if r["mark"] == "冲突落选")
N_VER_LOSE = sum(1 for r in RAW if r["mark"] == "版本落选")
N_EXC = sum(1 for r in RAW if r["mark"].startswith("剔除"))
assert N_ADOPT == 30 and N_RAW == N_ADOPT + N_DUP + N_CONF_LOSE + N_VER_LOSE + N_EXC

CONFLICT_CELLS = [k for k in CELLS if CELL_RESULT[k]["conflict"]]
LOW_CONF_CELLS = [k for k in CELLS if CONF_RANK[CELL_RESULT[k]["meta"]["conf"]] <= CONF_RANK["低"]]
MISSING_FILL = [(k, CELL_RESULT[k]["miss_fill"]) for k in CELLS if CELL_RESULT[k]["miss_fill"]]
PENDING_CELLS = [k for k in CELLS if CELL_RESULT[k]["miss_pending"]]
DOWN_CELLS = [k for k in CELLS if CELL_RESULT[k]["downgraded"]]
NORM_CELLS = [k for k in CELLS if CELL_RESULT[k]["norm_cell"]]
EXCLUDED_RECS = [r for r in RAW if r["mark"].startswith("剔除")]
NORM_RECS = [r for r in RAW
             if any(f in ("金额单位归一", "税率口径归一") for f in r["norm_flags"])]

print("raw_records:", N_RAW, "| adopted:", N_ADOPT, "| dup:", N_DUP,
      "| conflict_loser:", N_CONF_LOSE, "| version_loser:", N_VER_LOSE, "| excluded:", N_EXC)
print("conflict_cells:", len(CONFLICT_CELLS), CONFLICT_CELLS)
print("low_conf:", LOW_CONF_CELLS, "| missing_fill:", MISSING_FILL,
      "| pending:", PENDING_CELLS, "| downgraded:", DOWN_CELLS, "| norm_cells:", NORM_CELLS)
print("co_base:", CO_BASE, "| co_gmv27:", CO_GMV27, "| implied_growth:", CO["growth_impl"])
print("co weighted: aov", CO["aov"], "margin", CO["margin"], "ad", CO["ad"],
      "conv", CO["conv"], "rep", CO["rep"], "logi", CO["logi"], "turn", CO["turn"],
      "new", CO["new_sum"], "pending_new", CO["new_pending"])

# ============================================================
# 十、附件01 年度预算假设汇总任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道清单"
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[2], CH_AGG[c[0]]["cells"],
                    f"{SUBMIT_START.isoformat()}~{SUBMIT_END.isoformat()}", "纳入本次基线汇总"])
write_table(ws, 1, ["渠道编码", "渠道名称", "2026年GMV基数（元）", "品类单元格数",
                    "假设提交窗口", "汇总状态"], ch_rows,
            fmts={3: INT_FMT, 4: INT_FMT}, widths=[10, 12, 18, 12, 24, 14],
            title=f"{ENTITY} · 附件01 年度预算假设汇总渠道清单（{len(CHANNELS)}个渠道）",
            notes=["口径：渠道2026年GMV基数为经营驾驶舱确认口径（不含税、人民币元）；"
                   "本附件只提供汇总范围与任务安排，不含各部门提交明细与合并结果。"])
ws2 = wb.create_sheet("汇总任务")
task_rows = [
    ["预算周期", f"{BUDGET_YEAR}-01-01 至 {BUDGET_YEAR}-12-31（年度）", "基线版本", "首轮全量基线 V1.0，不含滚动修订"],
    ["汇总范围", f"{len(CHANNELS)}渠道 × {len(CATS)}品类 = {len(CELLS)}个假设单元格", "责任部门", "财务/渠道运营/商品/营销/供应链/数据分析6家"],
    ["假设字段", "假设编号/责任部门/渠道/品类/时间粒度/版本号/2026基数/GMV增长率/客单价/转化率/复购率/毛利率/广告费率/物流费率/年上新次数/库存周转目标/单位/币种/税率口径/置信等级/假设依据", "提交窗口", f"{SUBMIT_START.isoformat()} 至 {SUBMIT_END.isoformat()}"],
    ["归集截止", AGG_DEADLINE.isoformat(), "复核节点", f"部门复核{date(2026,11,30).isoformat()}→财务终审{REVIEW_DATE.isoformat()}"],
    ["统一口径", "金额=人民币元（不含税）、币种=CNY、时间粒度=年度、比率=小数比率、置信=高/中/低", "报告基准日", REPORT_DATE.isoformat()],
    ["验收要求", "去重合并后每单元格唯一采纳假设；冲突/缺失/低置信/粒度/口径差异全部标记并写入差异说明；汇总勾稽差=0", "边界说明", "本任务为年度预算首轮全量基线汇总，不承接滚动预测修订"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[12, 78, 12, 46],
            title=f"{ENTITY} · 附件01 {BUDGET_YEAR}年度预算基线假设汇总任务总账",
            notes=["口径：滚动预测假设修订（双12后Q1滚动预测）不属于本任务范围，由滚动预测工作流另行处理。"])
wb.save(os.path.join(ATT, "附件01_年度预算假设汇总任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十一、附件02 预算假设字段规范与口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "字段规范"
fd_rows = [
    ["假设编号", "提交方自编的假设唯一编号，全局唯一，汇总时重新统一编号", "文本"],
    ["责任部门", "提交部门：财务部/渠道运营部/商品部/营销部/供应链部/数据分析部", "枚举"],
    ["渠道", "天猫/京东/抖音/小程序/小红书 五选一", "枚举"],
    ["品类", "奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具 六选一", "枚举"],
    ["时间粒度", "年度/季度/月度；年度基线只认年度粒度", "枚举"],
    ["版本号", "Vx.y 形式；同一单元格多版本按版本号降序取最新", "文本"],
    ["2026年基数", "该单元格 2026 年 GMV 基数，统一为不含税人民币元", "金额(元)"],
    ["GMV增长率", "2027 年度 GMV 相对 2026 基数的增长率，小数比率", "比率"],
    ["客单价", "单笔订单平均成交金额（元，不含税）", "金额(元)"],
    ["转化率", "流量至成交的转化比率，小数比率", "比率"],
    ["复购率", "年度复购用户占比，小数比率", "比率"],
    ["毛利率", "毛利额÷销售额，小数比率", "比率"],
    ["广告费率", "广告消耗÷GMV，小数比率", "比率"],
    ["物流费率", "仓配履约成本÷GMV，小数比率", "比率"],
    ["年上新次数", "2027 年计划上新批次次数（次/年，整数）", "整数"],
    ["库存周转目标", "目标库存周转天数（天，整数）", "整数"],
    ["金额单位", "提交基数的金额单位：元/万元", "枚举"],
    ["币种", "提交币种：仅接受 CNY", "枚举"],
    ["税率口径", "不含税/含税；统一归一为不含税", "枚举"],
    ["置信等级", "高/中/低，反映提交方对该假设的把握", "枚举"],
    ["假设依据", "假设来源与测算说明（会议纪要/历史数据/预算口径）", "文本"],
]
write_table(ws, 1, ["字段", "字段规范", "取值类型"], fd_rows, widths=[14, 100, 10],
            title=f"{ENTITY} · 附件02 业务预算假设字段规范（{len(fd_rows)}字段）",
            notes=["口径：比率字段统一以小数比率存储（如15.32%记为0.1532）；金额统一为人民币元；"
                   "缺失字段以空值提交，不得用0或估算值冒充。"])
ws2 = wb.create_sheet("统一口径")
rule_rows = [
    ["金额单位", "统一为人民币元（元）；万元提交按×10000归一", "附件05§2.3"],
    ["币种", "仅接受 CNY；其他币种记录剔除并退回更正", "附件05§2.1"],
    ["税率口径", "统一为不含税；含税提交按 ÷1.13 归一（增值税率13%）", "附件05§2.3"],
    ["时间粒度", "年度基线仅接受年度粒度；季度/月度默认剔除，无年度记录时降级采纳并标记", "附件05§2.2"],
    ["比率精度", "比率字段保留6位小数；金额保留2位小数；周转/上新为整数", "附件02字段规范"],
    ["置信等级", "高>中>低；低置信采纳假设必须加注标记并回写差异说明", "附件05§5"],
    ["默认补齐", "毛利率/广告费率/物流费率/库存周转目标缺失时按附件04默认值补齐；GMV增长率/客单价/转化率/复购率/年上新次数无默认值，缺失即待补", "附件05§4"],
    ["去重键", "渠道+品类+归一化后全部业务字段值+时间粒度 相同即同一假设组，重复提交合并计数", "附件05§3.0"],
    ["裁决顺序", "版本号降序 → 置信等级降序 → 部门权威序（财务>渠道运营>商品>营销>供应链>数据分析）→ 假设编号升序", "附件05§3.2"],
]
write_table(ws2, 1, ["口径主题", "统一口径规则", "条款位置"], rule_rows, widths=[14, 110, 14],
            title=f"{ENTITY} · 附件02 预算假设统一口径规则",
            notes=["口径：以上规则为汇总唯一口径，任何提交值与本表冲突时以本表为准。"])
wb.save(os.path.join(ATT, "附件02_预算假设字段规范与口径.xlsx"))
print("att02 done")

# ============================================================
# 十二、附件03 业务预算假设原始提交台账（全部原始提交，未合并）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原始提交台账"
rows = []
for r in RAW:
    v = r["vals"]
    rows.append([r["rid"], DEPT_NAME[r["dept"]], CH_NAME[r["ch"]], CAT_NAME[r["cat"]],
                 r["gran"], r["ver"], r["base_raw"], v["growth"], v["aov"], v["conv"],
                 v["rep"], v["margin"], v["ad"], v["logi"], v["new"], v["turn"],
                 r["unit"], r["ccy"], r["tax"], r["conf"], r["basis"]])
write_table(ws, 1,
            ["假设编号", "责任部门", "渠道", "品类", "时间粒度", "版本号", "2026年基数",
             "GMV增长率", "客单价", "转化率", "复购率", "毛利率", "广告费率", "物流费率",
             "年上新次数", "库存周转目标", "金额单位", "币种", "税率口径", "置信等级", "假设依据"],
            rows,
            fmts={7: NUM2_FMT, 8: PCT2_FMT, 9: NUM2_FMT, 10: PCT2_FMT, 11: PCT2_FMT,
                  12: PCT2_FMT, 13: PCT2_FMT, 14: PCT2_FMT, 15: INT_FMT, 16: INT_FMT},
            widths=[13, 12, 8, 10, 9, 8, 15, 10, 9, 9, 9, 9, 9, 9, 10, 12, 9, 7, 9, 8, 60],
            title=f"{ENTITY} · 附件03 {BUDGET_YEAR}年度预算假设原始提交台账（{N_RAW}条）",
            notes=["口径：本表为各部门原始提交明文，含重复、冲突、缺失、非标口径记录；"
                   "2026年基数按提交方所填单位/币种/税率口径原样登记，未做归一；"
                   "空值表示该字段未提交。合并与采纳结果见交付物底稿。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["假设编号", "提交方自编编号，汇总时统一重编 AS-2027-XXXX"],
    ["责任部门", "提交部门，权威序：财务>渠道运营>商品>营销>供应链>数据分析"],
    ["时间粒度", "年度/季度/月度；年度基线只认年度"],
    ["版本号", "Vx.y 形式，同单元格多版本取最新"],
    ["2026年基数", "该单元格上年 GMV 基数，按提交口径原样登记（可能为万元/含税/外币）"],
    ["比率字段", "GMV增长率/转化率/复购率/毛利率/广告费率/物流费率，均为小数比率"],
    ["年上新次数", "2027 年计划上新批次次数（次/年）"],
    ["库存周转目标", "目标库存周转天数（天）"],
    ["金额单位/币种/税率口径", "提交口径声明：元或万元；CNY 或其他币种；不含税或含税"],
    ["置信等级", "高/中/低，提交方自评把握"],
    ["假设依据", "假设来源说明，可回查会议纪要或测算底稿"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 原始提交台账字段口径")
wb.save(os.path.join(ATT, "附件03_业务预算假设原始提交台账.xlsx"))
print("att03 done")

# ============================================================
# 十三、附件04 渠道品类基数与经营参考数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道基数"
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[2], CH_DEFAULT_AD[c[0]], "纳入2027年度预算基线"])
write_table(ws, 1, ["渠道编码", "渠道名称", "2026年GMV基数（元，不含税）", "渠道默认广告费率",
                    "备注"], ch_rows,
            fmts={3: INT_FMT, 4: PCT2_FMT}, widths=[10, 12, 20, 14, 20],
            title=f"{ENTITY} · 附件04 渠道经营基数（2026年，不含税人民币元）",
            notes=["口径：渠道默认广告费率为缺失广告费率假设的补齐基准；"
                   "渠道GMV基数合计=1,410,000,000元。"])
ws2 = wb.create_sheet("品类默认参数")
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], CAT_DEFAULT_MARGIN[c[0]], CAT_DEFAULT_LOGI[c[0]],
                     CAT_DEFAULT_TURN[c[0]], "缺失字段补齐基准"])
write_table(ws2, 1, ["品类编码", "品类", "品类默认毛利率", "品类默认物流费率",
                     "品类默认库存周转天数", "用途"], cat_rows,
            fmts={3: PCT2_FMT, 4: PCT2_FMT, 5: INT_FMT}, widths=[10, 12, 14, 14, 16, 14],
            title=f"{ENTITY} · 附件04 品类默认参数（缺失补齐基准）",
            notes=["口径：品类默认毛利率/物流费率/库存周转天数用于缺失字段补齐；"
                   "年上新次数、GMV增长率、客单价、转化率、复购率无统一默认值，缺失即待补。"])
ws3 = wb.create_sheet("品类结构权重")
w_rows = []
for c in CHANNELS:
    row = [c[0], c[1]]
    for cat in CAT_ORDER:
        row.append(CH_CAT_W[c[0]][cat])
    row.append(D("1"))
    w_rows.append(row)
write_table(ws3, 1, ["渠道编码", "渠道名称"] + [CAT_NAME[k] for k in CAT_ORDER] + ["合计"],
            w_rows, fmts={i: PCT0_FMT for i in range(3, 10)},
            widths=[10, 12] + [9] * 7,
            title=f"{ENTITY} · 附件04 渠道内品类GMV结构权重（2026年）",
            notes=["口径：权重用于渠道总基数向品类单元格分解；各渠道权重合计=100%。"])
ws4 = wb.create_sheet("口径参数")
param_rows = [
    ["增值税率", TAX_RATE, "含税→不含税除数=1.13，仅作用于2026年基数"],
    ["汇率参考", "USD/CNY=7.20", "仅用于识别外币提交，不做自动换算（外币剔除）"],
    ["预算年度", BUDGET_YEAR, "2027-01-01至2027-12-31"],
    ["基数年度", BASE_YEAR, "2026年实际口径"],
    ["金额单位基准", "元", "万元提交×10000归一"],
    ["币种基准", "CNY", "其他币种剔除"],
    ["税率口径基准", "不含税", "含税÷1.13归一"],
    ["时间粒度基准", "年度", "季度/月度默认剔除或降级"],
]
write_table(ws4, 1, ["参数", "取值", "说明"], param_rows, widths=[16, 14, 70],
            title=f"{ENTITY} · 附件04 预算假设口径参数",
            notes=["口径：本表参数为汇总唯一口径来源，修改须经财务预算管理委员会批准。"])
wb.save(os.path.join(ATT, "附件04_渠道品类基数与经营参考数据.xlsx"))
print("att04 done")

# ============================================================
# 十四、附件05 假设去重合并与校验判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归并流程"
flow_rows = [
    ["S1 口径预处理", "币种≠CNY剔除；金额单位万元×10000归一；税率口径含税÷1.13归一为不含税；时间粒度非年度进入粒度判定", "剔除/归一标记"],
    ["S2 粒度判定", "单元格存在年度记录→非年度记录剔除；无年度记录→进入降级池，按版本→置信→部门序取最优一条，其余剔除", "粒度降级/剔除标记"],
    ["S3 归并分组", "按 渠道+品类+归一化业务值(10字段)+粒度 分组；组内版本取最大、置信取最高、代表取置信最高→部门序小→编号小；组内重复成员合并计数", "归并组"],
    ["S4 版本筛选", "仅保留最高版本归并组；低版本组整体落选（组代表记版本落选，成员记合并重复）", "版本落选"],
    ["S5 候选裁决", "最高版本组>1时判冲突：按 置信等级降序→部门权威序（财务>渠道运营>商品>营销>供应链>数据分析）→假设编号升序 取唯一采纳；落选组代表记冲突落选，差异字段写入差异说明", "冲突裁决"],
    ["S6 缺失处理", "采纳组字段为空：毛利率/广告费率/物流费率/库存周转目标按附件04默认值补齐；GMV增长率/客单价/转化率/复购率/年上新次数无默认值，标记待补", "缺失补齐/待补"],
    ["S7 标记输出", "综合标记=冲突已裁决/缺失-默认补齐/待补/低置信/粒度降级/口径归一/剔除记录 的组合", "主表标记列"],
]
write_table(ws, 1, ["步骤", "处理规则", "输出标记"], flow_rows, widths=[14, 110, 18],
            title=f"{ENTITY} · 附件05 假设去重合并七步流程",
            notes=["口径：本流程为年度预算基线假设汇总的唯一合并规则；滚动预测修订不适用本流程。"])
ws2 = wb.create_sheet("标记与阈值")
mk_rows = [
    ["冲突已裁决", "同一单元格最高版本组内存在≥2个不同业务值组", "按置信→部门序裁决唯一采纳，落选组与差异字段记入差异说明"],
    ["缺失-默认补齐", "采纳组毛利率/广告费率/物流费率/库存周转目标为空", "按附件04品类/渠道默认值补齐并记录"],
    ["待补", "采纳组GMV增长率/客单价/转化率/复购率/年上新次数为空", "无默认口径，主表标待补，不参与对应汇总项"],
    ["低置信", "采纳组置信等级=低", "加注标记并要求提交部门补充依据"],
    ["粒度降级", "单元格无年度粒度记录，降级采纳季度/月度记录", "主表加注粒度降级，假设按降级口径使用"],
    ["口径归一", "单元格存在万元/含税等非标口径提交并完成归一", "加注口径归一，差异说明记录归一明细"],
    ["剔除记录", "单元格存在币种/粒度不符被剔除记录", "差异说明逐条记录剔除原因"],
]
write_table(ws2, 1, ["标记", "触发条件", "处置要求"], mk_rows, widths=[16, 60, 70],
            title=f"{ENTITY} · 附件05 假设标记定义与处置阈值")
ws3 = wb.create_sheet("汇总口径")
sm_rows = [
    ["渠道汇总", "单元格数=COUNTIFS；基数/2027GMV=SUMIFS；隐含增长率=2027GMV÷2026基数-1", "按渠道分组"],
    ["品类汇总", "同渠道汇总口径，按品类分组", "按品类分组"],
    ["加权平均", "客单价/转化率/复购率/毛利率/广告费率/物流费率/库存周转天数=Σ(单元格2026基数×指标值)÷Σ单元格2026基数", "基数加权"],
    ["合计项", "年上新次数=SUMIFS（文本待补格自动剔除）；金额/比率/天数同口径", "待补格不计入"],
    ["闭合校验", "主表单元格数=渠道格数和=品类格数和=30；基数/2027GMV三层合计差=0；每格提交数=采纳组+冲突落选+版本落选+合并重复+剔除", "差异必须为0"],
    ["差异说明", "冲突裁决/缺失补齐/待补/低置信/粒度降级/口径归一/币种剔除/粒度剔除/版本落选逐条登记", "一条问题一行"],
]
write_table(ws3, 1, ["汇总主题", "汇总口径", "备注"], sm_rows, widths=[14, 100, 30],
            title=f"{ENTITY} · 附件05 汇总口径与闭合校验要求",
            notes=["口径：待补格仅影响其所在指标的合计（如年上新次数），不影响其他指标汇总。"])
wb.save(os.path.join(ATT, "附件05_假设去重合并与校验判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十五、统计与断言（先于交付物落盘，供后续引用）
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "budget_year": BUDGET_YEAR,
    "cells": len(CELLS),
    "channels": len(CHANNELS),
    "categories": len(CATS),
    "departments": len(DEPTS),
    "raw_records": N_RAW,
    "adopted_records": N_ADOPT,
    "dedup_merged_records": N_DUP,
    "conflict_cells": len(CONFLICT_CELLS),
    "conflict_loser_records": N_CONF_LOSE,
    "version_loser_records": N_VER_LOSE,
    "excluded_records": N_EXC,
    "excluded_currency": sum(1 for r in EXCLUDED_RECS if r["mark"] == "剔除-币种"),
    "excluded_granularity": sum(1 for r in EXCLUDED_RECS if r["mark"] == "剔除-粒度不符"),
    "caliber_normalized_records": len(NORM_RECS),
    "downgraded_cells": DOWN_CELLS,
    "low_conf_cells": [f"{ch}-{cat}" for ch, cat in LOW_CONF_CELLS],
    "missing_filled": sum(len(v) for _, v in MISSING_FILL),
    "pending_fields": sum(len(CELL_RESULT[k]["miss_pending"]) for k in PENDING_CELLS),
    "sum_2026_base": float(CO_BASE),
    "sum_2027_gmv": float(CO_GMV27),
    "implied_growth": float(CO["growth_impl"]),
    "weighted_aov": float(CO["aov"]),
    "weighted_margin": float(CO["margin"]),
    "weighted_ad_rate": float(CO["ad"]),
    "weighted_turn": float(CO["turn"]),
    "new_count_total": CO["new_sum"],
    "new_pending_cells": CO["new_pending"],
    "issues_count": len(ISSUES),
    "attachments": [
        "附件01_年度预算假设汇总任务总账.xlsx",
        "附件02_预算假设字段规范与口径.xlsx",
        "附件03_业务预算假设原始提交台账.xlsx",
        "附件04_渠道品类基数与经营参考数据.xlsx",
        "附件05_假设去重合并与校验判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_2027年度预算基线假设汇总底稿.xlsx",
}
print("stats pre-stage done; issues:", len(ISSUES))

# ============================================================
# 十六、交付物：2027年度预算基线假设汇总底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_mst = wb.active
ws_mst.title = "基线假设主表"
ws_ch = wb.create_sheet("渠道汇总")
ws_ct = wb.create_sheet("品类汇总")
ws_ix = wb.create_sheet("提交索引")
ws_mg = wb.create_sheet("去重合并明细")
ws_is = wb.create_sheet("差异说明")
ws_rp = wb.create_sheet("校验与报告")

MST, CHS, CAS, IDX, MRG, ISS, RPT = ("基线假设主表", "渠道汇总", "品类汇总",
                                     "提交索引", "去重合并明细", "差异说明", "校验与报告")
M_FIRST, M_LAST = 4, 4 + len(CELLS) - 1          # 主表 4..33
IDX_FIRST = 4
IDX_LAST = 4 + N_RAW - 1                          # 索引 4..4+N_RAW-1
MRG_FIRST, MRG_LAST = 4, 4 + len(CELLS) - 1
ISS_FIRST = 4
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS) - 1      # 渠道汇总 4..8，合计9
CT_FIRST, CT_LAST = 4, 4 + len(CATS) - 1          # 品类汇总 4..9，合计10

# ---- 归并组号分配：每格内按 版本降序→置信降序→部门序→编号 ----
for ch, cat in CELLS:
    seen = {}
    for r in RAW:
        if r["ch"] == ch and r["cat"] == cat and r.get("group") is not None:
            seen.setdefault(id(r["group"]), r["group"])
    glist = list(seen.values())
    glist.sort(key=lambda g: (tuple(-x for x in ver_key(g["ver"])), -g["conf_rank"],
                              DEPT_PRIO[g["rep"]["dept"]], g["rep"]["rid"]))
    for i, g in enumerate(glist, 1):
        for m in g["members"]:
            m["group_no"] = f"{ch}-{cat}-G{i}"
    for r in RAW:
        if r["ch"] == ch and r["cat"] == cat and r.get("group") is None:
            r["group_no"] = "—"

# ---- Sheet1 基线假设主表 ----
mst_head = ["渠道", "品类", "2026年GMV基数（元）", "GMV增长率", "客单价（元）", "转化率",
            "复购率", "毛利率", "广告费率", "物流费率", "年上新次数（次）", "库存周转目标（天）",
            "2027预算GMV（元）", "综合标记", "采纳版本号", "置信等级", "假设依据", "采纳假设编号"]
for ccol, h in enumerate(mst_head, 1):
    put(ws_mst, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mst.cell(row=1, column=1,
            value=f"{ENTITY} · {BUDGET_YEAR}年度预算基线假设主表（{len(CELLS)}单元格，首轮全量基线）").font = TITLE_FONT
ws_mst.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mst_head))
for ri, (ch, cat) in enumerate(CELLS, M_FIRST):
    res = CELL_RESULT[(ch, cat)]
    v = res["vals"]
    meta = res["meta"]
    g27 = gmv27(v["base"], v["growth"])
    new_val = v["new"] if v.get("new") is not None else "待补"
    vals = [
        CH_NAME[ch], CAT_NAME[cat], int(v["base"]), v["growth"], v["aov"], v["conv"],
        v["rep"], v["margin"], v["ad"], v["logi"], new_val, v["turn"],
        (f"=ROUND(C{ri}*(1+D{ri}),2)", g27),
        res["flags"], meta["ver"], meta["conf"], meta["basis"], meta["rid"],
    ]
    fmts = {3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 7: PCT6_FMT,
            8: PCT6_FMT, 9: PCT6_FMT, 10: PCT6_FMT, 11: INT_FMT, 12: INT_FMT,
            13: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mst, ri, col, val, fmt=fmts.get(col))
# 主表合计行
tr = M_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{M_FIRST}:C{M_LAST})", CO_BASE, INT_FMT),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(M{M_FIRST}:M{M_LAST})", CO_GMV27, NUM2_FMT),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
], 1):
    if f:
        put(ws_mst, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_mst, tr, col, "", bold=True)
put(ws_mst, tr, 1, "合计", bold=True)
autowidth(ws_mst, [10, 10, 16, 10, 10, 9, 9, 9, 9, 9, 11, 12, 16, 22, 9, 8, 56, 13])
wrap_all(ws_mst)
print("master sheet done")

# ---- Sheet2/3 汇总表（渠道/品类）----
def write_rollup(ws, dim_name, dim_list, aggs, crit_master_col, total_cache):
    head = [dim_name, "单元格数", "2026GMV基数合计（元）", "2027预算GMV合计（元）", "隐含GMV增长率",
            "加权客单价（元）", "加权转化率", "加权复购率", "加权毛利率", "加权广告费率",
            "加权物流费率", "年上新次数合计（次）", "加权库存周转天数（天）", "备注"]
    for ccol, h in enumerate(head, 1):
        put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws.cell(row=1, column=1,
            value=f"{ENTITY} · {dim_name}预算假设汇总（{len(dim_list)}个{dim_name}）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    # 行区间常量
    last = 4 + len(dim_list) - 1
    tot = last + 1
    mfirst = f"'基线假设主表'!${crit_master_col}$4:${crit_master_col}$33"
    for ri, code in enumerate(dim_list, 4):
        a = aggs[code]
        cname = CH_NAME[code] if dim_name == "渠道" else CAT_NAME[code]
        crit = f"$A{ri}"
        cnt_f = (f"=COUNTIFS({mfirst},$A{ri})")
        base_f = (f"=SUMIFS('基线假设主表'!$C$4:$C$33,{mfirst},$A{ri})")
        gmv_f = (f"=SUMIFS('基线假设主表'!$M$4:$M$33,{mfirst},$A{ri})")
        grow_f = f"=IF(C{ri}>0,ROUND(D{ri}/C{ri}-1,6),0)"
        def wcol(mcol, rnd):
            return (f"=IF(C{ri}>0,ROUND(SUMPRODUCT(({mfirst}=$A{ri})*"
                    f"'基线假设主表'!$C$4:$C$33*'基线假设主表'!${mcol}$4:${mcol}$33)/C{ri},{rnd}),0)")
        new_f = (f"=SUMIFS('基线假设主表'!$K$4:$K$33,{mfirst},$A{ri})")
        vals = [
            cname,
            (cnt_f, a["cells"]),
            (base_f, a["base"]),
            (gmv_f, a["gmv27"]),
            (grow_f, a["growth_impl"]),
            (wcol("E", 2), a["aov"]),
            (wcol("F", 6), a["conv"]),
            (wcol("G", 6), a["rep"]),
            (wcol("H", 6), a["margin"]),
            (wcol("I", 6), a["ad"]),
            (wcol("J", 6), a["logi"]),
            (new_f, a["new_sum"]),
            (wcol("L", 1), a["turn"]),
            "含待补格" if a["new_pending"] else "",
        ]
        fmts = {2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: NUM2_FMT,
                7: PCT6_FMT, 8: PCT6_FMT, 9: PCT6_FMT, 10: PCT6_FMT, 11: PCT6_FMT,
                12: INT_FMT, 13: "#,##0.0"}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
    # 合计行
    t = total_cache
    tvals = [
        "合计",
        (f"=SUM(B4:B{last})", t["cells"]),
        (f"=SUM(C4:C{last})", t["base"]),
        (f"=SUM(D4:D{last})", t["gmv27"]),
        (f"=IF(C{tot}>0,ROUND(D{tot}/C{tot}-1,6),0)", t["growth_impl"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$E$4:$E$33)/C{tot},2),0)", t["aov"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$F$4:$F$33)/C{tot},6),0)", t["conv"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$G$4:$G$33)/C{tot},6),0)", t["rep"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$H$4:$H$33)/C{tot},6),0)", t["margin"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$I$4:$I$33)/C{tot},6),0)", t["ad"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$J$4:$J$33)/C{tot},6),0)", t["logi"]),
        (f"=SUM(L4:L{last})", t["new_sum"]),
        (f"=IF(C{tot}>0,ROUND(SUMPRODUCT('基线假设主表'!$C$4:$C$33*'基线假设主表'!$L$4:$L$33)/C{tot},1),0)", t["turn"]),
        "待补格不计入" if t["new_pending"] else "",
    ]
    tfmts = {2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: NUM2_FMT,
             7: PCT6_FMT, 8: PCT6_FMT, 9: PCT6_FMT, 10: PCT6_FMT, 11: PCT6_FMT,
             12: INT_FMT, 13: "#,##0.0"}
    for col, val in enumerate(tvals, 1):
        put(ws, tot, col, val, fmt=tfmts.get(col), bold=True)
    autowidth(ws, [10, 10, 16, 16, 12, 12, 10, 10, 10, 11, 11, 14, 14, 14])
    wrap_all(ws)


write_rollup(ws_ch, "渠道", CH_ORDER, CH_AGG, "A", CO)
print("channel rollup done")
write_rollup(ws_ct, "品类", CAT_ORDER, CAT_AGG, "B", CO)
print("category rollup done")

# ---- Sheet4 提交索引 ----
ix_head = ["假设编号", "责任部门", "渠道", "品类", "版本号", "时间粒度", "币种", "金额单位",
           "税率口径", "置信等级", "归一化2026基数（元）", "处理标记", "归并组号", "口径备注"]
for ccol, h in enumerate(ix_head, 1):
    put(ws_ix, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ix.cell(row=1, column=1,
           value=f"{ENTITY} · {BUDGET_YEAR}年度预算假设提交索引（{N_RAW}条，含处理标记）").font = TITLE_FONT
ws_ix.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ix_head))
for i, r in enumerate(RAW, IDX_FIRST):
    nb = r["nbase"]
    if nb is not None:
        k_val, k_fmt = int(nb), INT_FMT
    else:
        k_val, k_fmt = r["base_raw"], NUM2_FMT
    note = ""
    if r["ccy"] != "CNY":
        note = f"{r['ccy']}原币未归一"
    elif any(f in ("金额单位归一", "税率口径归一") for f in r["norm_flags"]):
        note = "、".join(r["norm_flags"])
    vals = [r["rid"], DEPT_NAME[r["dept"]], CH_NAME[r["ch"]], CAT_NAME[r["cat"]],
            r["ver"], r["gran"], r["ccy"], r["unit"], r["tax"], r["conf"],
            k_val, r["mark"], r.get("group_no", "—"), note]
    fmts = {3: None, 11: k_fmt}
    for col, val in enumerate(vals, 1):
        put(ws_ix, i, col, val, fmt=fmts.get(col))
autowidth(ws_ix, [13, 12, 10, 10, 8, 9, 7, 9, 9, 8, 16, 12, 14, 20])
wrap_all(ws_ix)
print("index sheet done")

# ---- Sheet5 去重合并明细 ----
mg_head = ["渠道", "品类", "原始提交数", "归并组数", "采纳组数", "合并重复条数",
           "冲突落选组数", "版本落选组数", "剔除条数", "闭合校验", "综合标记",
           "采纳版本号", "采纳假设编号"]
for ccol, h in enumerate(mg_head, 1):
    put(ws_mg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mg.cell(row=1, column=1,
           value=f"{ENTITY} · {BUDGET_YEAR}年度预算假设去重合并明细（{len(CELLS)}单元格）").font = TITLE_FONT
ws_mg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mg_head))
IDXR = f"'提交索引'!$C${IDX_FIRST}:$C${IDX_LAST}"
IDXR2 = f"'提交索引'!$D${IDX_FIRST}:$D${IDX_LAST}"
IDXL = f"'提交索引'!$L${IDX_FIRST}:$L${IDX_LAST}"
for ri, (ch, cat) in enumerate(CELLS, MRG_FIRST):
    mst_row = M_FIRST + CELLS.index((ch, cat))
    crit3 = (f"COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"采纳\")"
             f"+COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"降级采纳\")")
    vals = [
        CH_NAME[ch], CAT_NAME[cat],
        (f"=COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri})", None),
        (f"={crit3}+COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"冲突落选\")"
         f"+COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"版本落选\")", None),
        (f"={crit3}", None),
        (f"=COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"合并重复\")", None),
        (f"=COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"冲突落选\")", None),
        (f"=COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"版本落选\")", None),
        (f"=COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"剔除-币种\")"
         f"+COUNTIFS({IDXR},$A{ri},{IDXR2},$B{ri},{IDXL},\"剔除-粒度不符\")", None),
        (f'=IF(C{ri}=E{ri}+F{ri}+G{ri}+H{ri}+I{ri},"闭合","不闭合")', "闭合"),
        (f"='基线假设主表'!N{mst_row}", CELL_RESULT[(ch, cat)]["flags"]),
        (f"='基线假设主表'!O{mst_row}", CELL_RESULT[(ch, cat)]["meta"]["ver"]),
        (f"='基线假设主表'!R{mst_row}", CELL_RESULT[(ch, cat)]["meta"]["rid"]),
    ]
    # 计算各列缓存
    recs = [r for r in RAW if r["ch"] == ch and r["cat"] == cat]
    marks = [r["mark"] for r in recs]
    exp = {
        3: len(recs),
        4: sum(1 for r in recs if r.get("group") is not None and r["mark"] in
               ("采纳", "降级采纳", "冲突落选", "版本落选")),
        5: sum(1 for m in marks if m in ("采纳", "降级采纳")),
        6: marks.count("合并重复"),
        7: marks.count("冲突落选"),
        8: marks.count("版本落选"),
        9: sum(1 for m in marks if m.startswith("剔除")),
    }
    # 闭合核对（python侧）：提交数 = 采纳组+合并重复+冲突落选+版本落选+剔除
    assert exp[3] == exp[5] + exp[6] + exp[7] + exp[8] + exp[9], (ch, cat, exp)
    for col, val in enumerate(vals, 1):
        if isinstance(val, tuple):
            f, cache = val
            if cache is None and col in exp:
                cache = exp[col]
            put(ws_mg, ri, col, (f, cache), fmt=INT_FMT if col in (3, 4, 5, 6, 7, 8, 9) else None)
        else:
            put(ws_mg, ri, col, val)
autowidth(ws_mg, [10, 10, 10, 10, 10, 12, 12, 12, 10, 10, 24, 10, 13])
wrap_all(ws_mg)
print("merge detail sheet done")

# ---- Sheet6 差异说明 ----
TYPE_ORDER = ["币种剔除", "粒度剔除", "粒度降级", "版本落选", "冲突裁决",
              "缺失补齐", "待补", "低置信", "口径归一"]
CH_IX = {c: i for i, c in enumerate(CH_ORDER)}
CAT_IX = {c: i for i, c in enumerate(CAT_ORDER)}
ISSUES_SORTED = sorted(
    ISSUES,
    key=lambda x: (TYPE_ORDER.index(x["type"]), CH_IX[x["cell"][0]],
                   CAT_IX[x["cell"][1]], x.get("rid", "")))
iss_head = ["序号", "问题类型", "对象（渠道×品类）", "涉及字段或记录",
            "原始值或提交方", "处理结论", "依据条款"]
for ccol, h in enumerate(iss_head, 1):
    put(ws_is, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_is.cell(row=1, column=1,
           value=f"{ENTITY} · {BUDGET_YEAR}年度预算基线假设差异说明（{len(ISSUES_SORTED)}条）").font = TITLE_FONT
ws_is.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(iss_head))
for i, iss in enumerate(ISSUES_SORTED, ISS_FIRST):
    ch, cat = iss["cell"]
    vals = [i - ISS_FIRST + 1, iss["type"], f"{CH_NAME[ch]}×{CAT_NAME[cat]}",
            iss["field"], iss["orig"], iss["concl"], iss["rule"]]
    for col, val in enumerate(vals, 1):
        put(ws_is, i, col, val)
ISS_LAST = ISS_FIRST + len(ISSUES_SORTED) - 1
autowidth(ws_is, [6, 12, 16, 22, 52, 56, 18])
wrap_all(ws_is)
print("issues sheet done:", len(ISSUES_SORTED))

# ---- Sheet7 校验与报告 ----
ws_rp.cell(row=1, column=1,
           value=f"{ENTITY} · {LEGAL_ENTITY} · {BUDGET_YEAR}年度预算基线假设汇总校验与报告").font = TITLE_FONT
ws_rp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)

def section(row, text, ncol=6):
    ws_rp.cell(row=row, column=1, value=text).font = Font(bold=True, size=11, color="1F4E78")
    ws_rp.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


# 一、归集闭合校验
section(3, "一、归集闭合校验")
for ccol, h in enumerate(["校验项目", "实测值", "期望值", "差异", "判定"], 1):
    put(ws_rp, 4, ccol, h, bold=True, fill=HDR_FILL)
IDX_LAST_F = IDX_LAST
checks = [
    ("主表假设单元格数", f"=COUNTA('基线假设主表'!$A${M_FIRST}:$A${M_LAST})", len(CELLS)),
    ("渠道汇总格数合计", "=SUM('渠道汇总'!$B$4:$B$8)", len(CELLS)),
    ("品类汇总格数合计", "=SUM('品类汇总'!$B$4:$B$9)", len(CELLS)),
    ("提交索引记录数", f"=COUNTA('提交索引'!$A${IDX_FIRST}:$A${IDX_LAST_F})", N_RAW),
    ("去重合并明细行数", f"=COUNTA('去重合并明细'!$A${MRG_FIRST}:$A${MRG_LAST})", len(CELLS)),
    ("差异说明登记条数", f"=COUNTA('差异说明'!$A${ISS_FIRST}:$A${ISS_LAST})", len(ISSUES_SORTED)),
    ("合并明细不闭合格数", f"=COUNTIF('去重合并明细'!$J${MRG_FIRST}:$J${MRG_LAST},\"不闭合\")", 0),
]
for i, (name, formula, expect) in enumerate(checks):
    r = 5 + i
    put(ws_rp, r, 1, name)
    put(ws_rp, r, 2, (formula, expect), fmt=INT_FMT)
    put(ws_rp, r, 3, expect, fmt=INT_FMT)
    put(ws_rp, r, 4, (f"=ABS(B{r}-C{r})", 0), fmt=INT_FMT)
    put(ws_rp, r, 5, (f'=IF(D{r}=0,"通过","不通过")', "通过"))
# 二、金额勾稽
section(14, "二、金额勾稽（主表=渠道汇总=品类汇总）")
for ccol, h in enumerate(["项目", "主表合计", "渠道汇总合计", "品类汇总合计",
                          "最大绝对差", "判定"], 1):
    put(ws_rp, 15, ccol, h, bold=True, fill=HDR_FILL)
money_checks = [
    ("2026年GMV基数合计（元）",
     ("=SUM('基线假设主表'!$C$4:$C$33)", CO_BASE),
     ("=SUM('渠道汇总'!$C$4:$C$8)", CO_BASE),
     ("=SUM('品类汇总'!$C$4:$C$9)", CO_BASE)),
    ("2027预算GMV合计（元）",
     ("=SUM('基线假设主表'!$M$4:$M$33)", CO_GMV27),
     ("=SUM('渠道汇总'!$D$4:$D$8)", CO_GMV27),
     ("=SUM('品类汇总'!$D$4:$D$9)", CO_GMV27)),
]
for i, (name, b, c, d) in enumerate(money_checks):
    r = 16 + i
    put(ws_rp, r, 1, name)
    put(ws_rp, r, 2, (b[0], b[1]), fmt=NUM2_FMT)
    put(ws_rp, r, 3, (c[0], c[1]), fmt=NUM2_FMT)
    put(ws_rp, r, 4, (d[0], d[1]), fmt=NUM2_FMT)
    put(ws_rp, r, 5, (f"=ROUND(MAX(ABS(B{r}-C{r}),ABS(B{r}-D{r}),ABS(C{r}-D{r})),2)", 0), fmt=NUM2_FMT)
    put(ws_rp, r, 6, (f'=IF(E{r}=0,"通过","不通过")', "通过"))
# 三、标记统计
section(19, "三、综合标记统计（按主表标记列）")
for ccol, h in enumerate(["标记类型", "单元格数", "口径说明"], 1):
    put(ws_rp, 20, ccol, h, bold=True, fill=HDR_FILL)
FLAG_STATS = [
    ("冲突已裁决", "*冲突已裁决*", "同版本多值冲突经置信等级→部门权威序裁决唯一采纳"),
    ("缺失-默认补齐", "*缺失-默认补齐*", "采纳组缺失字段按附件04默认值补齐"),
    ("待补", "*待补*", "无统一默认口径字段缺失，暂不参与对应汇总项"),
    ("低置信", "*低置信*", "采纳假设置信等级=低，加注复核"),
    ("粒度降级", "*粒度降级*", "无年度粒度记录，降级采纳季度/月度记录"),
    ("口径归一", "*口径归一*", "万元/含税等非标口径提交已归一为元/不含税"),
    ("剔除记录", "*剔除记录*", "币种/粒度不符记录已从合并池剔除"),
]
for i, (name, pat, note) in enumerate(FLAG_STATS):
    r = 21 + i
    cnt = sum(1 for k in CELLS if pat.strip("*") in CELL_RESULT[k]["flags"])
    put(ws_rp, r, 1, name)
    put(ws_rp, r, 2, (f"=COUNTIF('基线假设主表'!$N${M_FIRST}:$N${M_LAST},\"{pat}\")", cnt), fmt=INT_FMT)
    put(ws_rp, r, 3, note)
# 四、核算报告
section(29, "四、核算报告")
flag_cnt = {n: sum(1 for k in CELLS if n in CELL_RESULT[k]["flags"]) for n, _, _ in FLAG_STATS}
narr = [
    f"报告基准日：{REPORT_DATE.isoformat()}；编制：{LEGAL_ENTITY} 预算管理组。",
    f"汇总范围：{BUDGET_YEAR}年度预算基线首轮全量假设，{len(CHANNELS)}个渠道×{len(CATS)}个品类"
    f"={len(CELLS)}个假设单元格，时间粒度=年度，币种=CNY，金额单位=元，税率口径=不含税。",
    f"原始提交{N_RAW}条，经口径归一、粒度判定、归并分组、版本-置信-部门序裁决后，"
    f"每单元格唯一采纳{N_ADOPT}条；去重合并{N_DUP}条、冲突落选{N_CONF_LOSE}条、"
    f"版本落选{N_VER_LOSE}条、剔除{N_EXC}条（币种{stats['excluded_currency']}、粒度{stats['excluded_granularity']}）。",
    f"标记情况：冲突已裁决{flag_cnt['冲突已裁决']}格、缺失-默认补齐{flag_cnt['缺失-默认补齐']}格、"
    f"待补{flag_cnt['待补']}格、低置信{flag_cnt['低置信']}格、粒度降级{flag_cnt['粒度降级']}格、"
    f"口径归一{flag_cnt['口径归一']}格、含剔除记录{flag_cnt['剔除记录']}格；差异说明共{len(ISSUES_SORTED)}条。",
    f"金额勾稽：2026年GMV基数合计{int(CO_BASE):,}元，2027预算GMV合计{int(CO_GMV27):,}元，"
    f"隐含GMV增长率{float(CO['growth_impl']):.2%}；主表、渠道汇总、品类汇总三层合计差=0。",
    f"边界说明：本底稿为{BUDGET_YEAR}年度预算基线首轮全量汇总，不承接滚动预测修订；"
    "双12之后Q1滚动预测假设更新由滚动预测工作流另行处理，与本任务无数据交集。",
]
for i, line in enumerate(narr):
    r = 30 + i
    ws_rp.cell(row=r, column=1, value=line)
    ws_rp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws_rp.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
autowidth(ws_rp, [30, 18, 18, 18, 14, 10])
wrap_all(ws_rp)

# ---- 保存交付物：注入 OOXML 公式缓存并回读校验 ----
deliv_name = "棉朵BloomBaby_2027年度预算基线假设汇总底稿.xlsx"
deliv_path = os.path.join(DEL, deliv_name)
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
if cache_errors:
    for e in cache_errors[:50]:
        print("CACHE-ERR:", e)
    raise SystemExit(f"公式缓存回读失败 {len(cache_errors)} 处")

# 语义复核：data_only 读回关键合计
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
wv_mst = wbv["基线假设主表"]
wv_ch = wbv["渠道汇总"]
wv_mg = wbv["去重合并明细"]
wv_ix = wbv["提交索引"]
semantic = {
    "master_rows": sum(1 for r in range(M_FIRST, M_LAST + 1) if wv_mst.cell(r, 1).value),
    "master_base_sum": float(sum(wv_mst.cell(r, 3).value or 0 for r in range(M_FIRST, M_LAST + 1))),
    "master_gmv27_sum": float(sum(wv_mst.cell(r, 13).value or 0 for r in range(M_FIRST, M_LAST + 1))),
    "channel_cells_sum": sum(wv_ch.cell(r, 2).value or 0 for r in range(4, 9)),
    "merge_not_closed": sum(1 for r in range(MRG_FIRST, MRG_LAST + 1)
                            if wv_mg.cell(r, 10).value == "不闭合"),
    "index_rows": sum(1 for r in range(IDX_FIRST, IDX_LAST + 1) if wv_ix.cell(r, 1).value),
}
assert semantic["master_rows"] == 30, semantic
assert abs(semantic["master_base_sum"] - float(CO_BASE)) < 0.01, semantic
assert abs(semantic["master_gmv27_sum"] - float(CO_GMV27)) < 0.01, semantic
assert semantic["channel_cells_sum"] == 30, semantic
assert semantic["merge_not_closed"] == 0, semantic
assert semantic["index_rows"] == N_RAW, semantic

# ---- 统计与禁词扫描 ----
stats.update({
    "formula_cells": len(expected_cache),
    "formula_cache_errors": 0,
    "semantic": semantic,
    "deliverable_file": deliv_name,
    "deliverable_path": deliv_path,
    "issues_rows": len(ISSUES_SORTED),
    "flag_cell_counts": flag_cnt,
})
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

# 禁词清单字面量变形，避免扫描器自身命中红线词
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
scan_targets = []
for d in (ATT, DEL):
    for fn in sorted(os.listdir(d)):
        if fn.endswith(".xlsx"):
            scan_targets.append(os.path.join(d, fn))
scan_targets.append(os.path.join(TMP, "stats.json"))
# 注：gen_data.py 自身含禁词清单定义，不作为扫描对象；禁词红线针对产出物内容
banned_hits = []
for path in scan_targets:
    with open(path, "rb") as f:
        blob = f.read()
    for w in BANNED:
        if w.encode("utf-8") in blob:
            banned_hits.append((path, w))
assert not banned_hits, banned_hits

print("deliverable saved:", deliv_path)
print("formula cells:", len(expected_cache), "| cache errors:", len(cache_errors))
print("semantic:", semantic)
print("issues rows:", len(ISSUES_SORTED), "| stats.json written")
print("banned scan: clean on", len(scan_targets), "files")
print("ALL DONE")

