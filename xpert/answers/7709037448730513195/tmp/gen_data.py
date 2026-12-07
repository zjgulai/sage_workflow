#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037448730513195 年度预算与滚动预测工作流 > 汇总业务预算假设（P2，meta_hit=false）
场景：棉朵BloomBaby 双12后 2027 Q1 滚动预测假设修订——基于 2026-12 双12 实际销售、
      券补贴、广告消耗、缺货和退货表现，对 2027 Q1 年货节、春季上新、会员私域增长和
      平台流量变化进行假设更新；只汇总变化假设并与年度基线版本对照，输出 Q1 滚动预测
      假设增量包（与 T2 年度基线首轮汇总区隔：本题是事件后滚动修订，不重建全年基线）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/stats.json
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

TID = "7709037448730513195"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BL_VERSION = "BL-2027-01"          # 2027 年度预算基线假设版本
RC_VERSION = "FC-2027Q1-R1"        # 2027 Q1 滚动预测修订版本
BL_EFFECT = date(2026, 11, 20)
D12_START = date(2026, 12, 8)
D12_END = date(2026, 12, 12)
DATA_CUTOFF = date(2026, 12, 15)
APP_START = date(2026, 12, 16)
APP_END = date(2026, 12, 22)
RC_EFFECT = date(2027, 1, 1)
Q1_MONTHS = ["2027-01", "2027-02", "2027-03"]
COMPANY_2026_GMV = Decimal("230000000.00")   # 2026 全年 GMV 目标锚点（实算分摊）

# 显著偏差阈值：|偏差率|>=10% 判显著（恰=10% 判显著，闭区间下沿）
DEV_SIGNIFICANT = Decimal("0.10")
# Q1 影响测算口径参数（与附件05一致）
SKU_Q1_OUTPUT = Decimal("120000.00")   # 春季上新单SKU月均GMV产出（元）
ELASTIC_REBUY = Decimal("0.8")         # 会员复购率→GMV 传导系数
ELASTIC_TRAFFIC = Decimal("0.6")       # 平台流量增长率→GMV 传导系数
ELASTIC_NEW = Decimal("1.0")           # 上新GMV占比→GMV 传导系数
MIX_PRIVATE_PREMIUM = Decimal("0.06")  # 私域渗透率每+1pp 的毛利溢价（6pp）
MIX_CHANNEL_PREMIUM = Decimal("0.02")  # 年货节渠道占比每+1pp 的毛利差（2pp）

# ============================================================
# 一、样式、公式缓存与通用写表工具（结构参照既有答案包）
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
NUM4_FMT = "#,##0.0000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"
PCT4_FMT = "0.0000%"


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
# 二、渠道、品类、假设域定义
# ============================================================
# 渠道：code, 名称, 2026 GMV 权重
CHANNELS = [
    ("TM", "天猫", Decimal("0.30")),
    ("JD", "京东", Decimal("0.25")),
    ("DY", "抖音", Decimal("0.23")),
    ("XC", "小程序", Decimal("0.12")),
    ("XHS", "小红书", Decimal("0.10")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
assert abs(sum(c[2] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")

# 品类：code, 名称, 2026 GMV 权重（公司口径）
CATS = [
    ("NP", "奶粉", Decimal("0.27")),
    ("MK", "纸尿裤", Decimal("0.22")),
    ("SJ", "湿巾", Decimal("0.14")),
    ("XH", "洗护", Decimal("0.12")),
    ("FS", "辅食", Decimal("0.14")),
    ("YQ", "喂养器具", Decimal("0.11")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 品类毛利率（用于 Q1 影响毛利折算；公司毛利率=加权平均，后由实算回填）
CAT_MARGIN = {
    "NP": Decimal("0.42"), "MK": Decimal("0.40"), "SJ": Decimal("0.46"),
    "XH": Decimal("0.44"), "FS": Decimal("0.45"), "YQ": Decimal("0.38"),
}
COMPANY_MARGIN = q4(sum(D(CAT_BY_CODE[c][2]) * CAT_MARGIN[c] for c in CAT_CODES))

# 假设域：code -> 名称/单位/适用范围/观测指标/影响测算模式
# scope: channel | category | company
# mode : growth(增长率相对变动) neg_rate(率升→GMV降) cost(费用率) mix_priv mix_chan
#        elastic_k(弹性系数) peak(系数比值) sku(SKU数×单产出)
DOMAINS = {
    "G_CH":    dict(name="渠道GMV增长率假设", unit="%", scope="channel",
                    metric="双12月GMV环比增速", mode="growth"),
    "G_CT":    dict(name="品类GMV增长率假设", unit="%", scope="category",
                    metric="双12月GMV环比增速", mode="growth"),
    "R_COUPON": dict(name="券补贴费率假设", unit="%", scope="channel",
                     metric="双12券补贴费率", mode="cost"),
    "R_AD":    dict(name="广告费率假设", unit="%", scope="channel",
                    metric="双12广告费率", mode="cost"),
    "R_RETURN": dict(name="退货率假设", unit="%", scope="category",
                     metric="双12退货率", mode="neg_rate"),
    "R_OOS":   dict(name="缺货率假设", unit="%", scope="category",
                    metric="双12缺货率", mode="neg_rate"),
    "M_SHARE": dict(name="私域GMV渗透率假设", unit="%", scope="channel",
                    metric="双12私域GMV占比", mode="mix_priv"),
    "M_REBUY": dict(name="会员复购率假设", unit="%", scope="company",
                    metric="双12会员复购率", mode="elastic", k=ELASTIC_REBUY),
    "T_GROW":  dict(name="平台流量增长率假设", unit="%", scope="channel",
                    metric="双12访客环比增速", mode="elastic", k=ELASTIC_TRAFFIC),
    "N_SHARE": dict(name="年货节GMV占比假设", unit="%", scope="channel",
                    metric="双12渠道GMV占比", mode="mix_chan"),
    "N_PEAK":  dict(name="年货节峰值系数假设", unit="倍", scope="company",
                    metric="双12爆发系数", mode="peak"),
    "W_SKU":   dict(name="春季上新SKU数假设", unit="个", scope="category",
                    metric="双12上新SKU数", mode="sku"),
    "W_SHARE": dict(name="上新GMV占比假设", unit="%", scope="company",
                    metric="双12上新GMV占比", mode="elastic", k=ELASTIC_NEW),
}
DOM_CODES = list(DOMAINS.keys())
assert len(DOM_CODES) == 13

# 假设域 → 基线适用范围集合（channel域取全部渠道，category域取全部品类，company域取公司）
def scope_list(dom):
    sc = DOMAINS[dom]["scope"]
    if sc == "channel":
        return [("channel", c) for c in CH_CODES]
    if sc == "category":
        return [("category", c) for c in CAT_CODES]
    return [("company", "ALL")]

# 域 → 责任部门
DOM_DEPT = {
    "G_CH": "渠道运营部", "G_CT": "商品中心", "R_COUPON": "营销中心",
    "R_AD": "媒介投放组", "R_RETURN": "供应链中心", "R_OOS": "供应链中心",
    "M_SHARE": "会员运营部", "M_REBUY": "会员运营部", "T_GROW": "渠道运营部",
    "N_SHARE": "渠道运营部", "N_PEAK": "财务部·FP&A", "W_SKU": "商品中心",
    "W_SHARE": "商品中心",
}
# 域 → 置信等级基线
DOM_CONF = {
    "G_CH": "高", "G_CT": "高", "R_COUPON": "高", "R_AD": "中", "R_RETURN": "高",
    "R_OOS": "中", "M_SHARE": "中", "M_REBUY": "中", "T_GROW": "中",
    "N_SHARE": "中", "N_PEAK": "高", "W_SKU": "中", "W_SHARE": "低",
}

# 2027 基线假设值（原假设值）——按 域×范围 查表
BASE_VAL = {
    # 渠道增长率 2027
    ("G_CH", "TM"): D("0.16"), ("G_CH", "JD"): D("0.14"), ("G_CH", "DY"): D("0.28"),
    ("G_CH", "XC"): D("0.22"), ("G_CH", "XHS"): D("0.35"),
    # 品类增长率 2027
    ("G_CT", "NP"): D("0.10"), ("G_CT", "MK"): D("0.12"), ("G_CT", "SJ"): D("0.15"),
    ("G_CT", "XH"): D("0.13"), ("G_CT", "FS"): D("0.25"), ("G_CT", "YQ"): D("0.18"),
    # 券补贴费率
    ("R_COUPON", "TM"): D("0.06"), ("R_COUPON", "JD"): D("0.05"), ("R_COUPON", "DY"): D("0.10"),
    ("R_COUPON", "XC"): D("0.04"), ("R_COUPON", "XHS"): D("0.07"),
    # 广告费率
    ("R_AD", "TM"): D("0.08"), ("R_AD", "JD"): D("0.07"), ("R_AD", "DY"): D("0.14"),
    ("R_AD", "XC"): D("0.03"), ("R_AD", "XHS"): D("0.12"),
    # 退货率
    ("R_RETURN", "NP"): D("0.020"), ("R_RETURN", "MK"): D("0.035"), ("R_RETURN", "SJ"): D("0.050"),
    ("R_RETURN", "XH"): D("0.040"), ("R_RETURN", "FS"): D("0.045"), ("R_RETURN", "YQ"): D("0.060"),
    # 缺货率
    ("R_OOS", "NP"): D("0.015"), ("R_OOS", "MK"): D("0.020"), ("R_OOS", "SJ"): D("0.030"),
    ("R_OOS", "XH"): D("0.025"), ("R_OOS", "FS"): D("0.035"), ("R_OOS", "YQ"): D("0.030"),
    # 私域渗透率
    ("M_SHARE", "TM"): D("0.28"), ("M_SHARE", "JD"): D("0.25"), ("M_SHARE", "DY"): D("0.18"),
    ("M_SHARE", "XC"): D("0.88"), ("M_SHARE", "XHS"): D("0.15"),
    # 会员复购率（公司）
    ("M_REBUY", "ALL"): D("0.32"),
    # 流量增长率
    ("T_GROW", "TM"): D("0.06"), ("T_GROW", "JD"): D("0.05"), ("T_GROW", "DY"): D("0.18"),
    ("T_GROW", "XC"): D("0.10"), ("T_GROW", "XHS"): D("0.22"),
    # 年货节GMV占比
    ("N_SHARE", "TM"): D("0.22"), ("N_SHARE", "JD"): D("0.20"), ("N_SHARE", "DY"): D("0.15"),
    ("N_SHARE", "XC"): D("0.18"), ("N_SHARE", "XHS"): D("0.12"),
    # 年货节峰值系数（公司）
    ("N_PEAK", "ALL"): D("2.10"),
    # 春季上新SKU数（品类）
    ("W_SKU", "NP"): D("8"), ("W_SKU", "MK"): D("6"), ("W_SKU", "SJ"): D("10"),
    ("W_SKU", "XH"): D("8"), ("W_SKU", "FS"): D("12"), ("W_SKU", "YQ"): D("5"),
    # 上新GMV占比（公司）
    ("W_SHARE", "ALL"): D("0.18"),
}
# 基线假设行：57 行 = Σ 域×范围
BASE_ROWS = []
_seq = 0
for dom in DOM_CODES:
    for stype, code in scope_list(dom):
        _seq += 1
        scope_ch = code if stype == "channel" else ("ALL" if stype == "company" else "ALL")
        scope_ct = code if stype == "category" else "ALL"
        name = f"{CH_BY_CODE[code][1] if stype=='channel' else (CAT_BY_CODE[code][1] if stype=='category' else '全公司')}·{DOMAINS[dom]['name']}"
        BASE_ROWS.append(dict(
            aid=f"AS-{_seq:03d}", dom=dom, name=name, stype=stype, scope=code,
            ch=scope_ch, cat=scope_ct,
            orig=BASE_VAL[(dom, code)], unit=DOMAINS[dom]["unit"],
            conf=DOM_CONF[dom], dept=DOM_DEPT[dom],
        ))
assert len(BASE_ROWS) == 57
BASE_BY_AID = {r["aid"]: r for r in BASE_ROWS}
_STYPE_MAP = {"channel": "CH", "category": "CT", "company": "CO"}
BASE_BY_KEY = {(r["dom"], _STYPE_MAP[r["stype"]], r["scope"]): r for r in BASE_ROWS}

# ============================================================
# 三、2026 双12 实际数据生成（渠道×品类 30 格）
# ============================================================
# 2026 年渠道×品类 GMV：公司总量 × 渠道权重 × 品类渠道内权重（最大余数法分摊到分）
def allocate(total, weights):
    """total(Decimal,2dp) 按 weights 分摊，返回与 weights 等长的 Decimal 列表，合计=total。"""
    cents = int(total * 100)
    wsum = sum(weights)
    raw = [Decimal(cents) * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = cents - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return [Decimal(f) / Decimal(100) for f in floors]


def cat_weights_for_channel(si, rng):
    """渠道 si 的品类权重：公司品类权重 × 抖动，归一化。"""
    ws = []
    for c in CATS:
        jitter = Decimal(str(round(rng.uniform(0.90, 1.10), 4)))
        ws.append(c[2] * jitter)
    s = sum(ws)
    return [w / s for w in ws]


# 每渠道品类权重（固定种子，保证可复现）
CH_CAT_W = {}
for si in range(len(CHANNELS)):
    rng = random.Random(20261208 + si * 131)
    CH_CAT_W[si] = cat_weights_for_channel(si, rng)

# 公司×渠道×品类 2026 年度 GMV 矩阵
cell2026 = {}
_flat_w = []
for si in range(len(CHANNELS)):
    for ci in range(len(CATS)):
        _flat_w.append(CHANNELS[si][2] * CH_CAT_W[si][ci])
_alloc = allocate(COMPANY_2026_GMV, _flat_w)
_idx = 0
for si in range(len(CHANNELS)):
    for ci in range(len(CATS)):
        cell2026[(si, ci)] = _alloc[_idx]
        _idx += 1
assert q2(sum(cell2026.values())) == COMPANY_2026_GMV
for si in range(len(CHANNELS)):
    assert q2(sum(cell2026[(si, ci)] for ci in range(len(CATS)))) == q2(
        COMPANY_2026_GMV * CHANNELS[si][2])

# 2026 月度权重：渠道月度形状 × 品类季节因子，归一化到 12 个月和=1
MONTH_RAW = {
    # 渠道: [1..12月] 原始权重（年货节1-2月、618 6月、双11 11月、双12 12月）
    "TM":  [9, 10, 7, 8, 7, 6, 5, 5, 6, 7, 15, 15],
    "JD":  [9, 10, 7, 8, 7, 6, 5, 5, 6, 7, 15, 15],
    "DY":  [8, 9, 7, 8, 7, 6, 6, 6, 7, 8, 13, 15],
    "XC":  [10, 11, 8, 8, 7, 6, 5, 5, 6, 7, 13, 14],
    "XHS": [7, 8, 7, 8, 7, 6, 6, 6, 7, 8, 14, 16],
}
SEASON_RAW = {
    # 品类: 季节因子（相对均值1，12个月和=12）
    "NP":  [1.15, 1.10, 0.95, 0.90, 0.90, 0.85, 0.85, 0.85, 0.90, 0.95, 1.20, 1.40],
    "MK":  [1.10, 1.05, 0.95, 0.95, 0.90, 0.90, 0.90, 0.90, 0.95, 1.00, 1.15, 1.25],
    "SJ":  [0.90, 0.95, 1.00, 1.05, 1.10, 1.15, 1.30, 1.30, 1.10, 0.95, 0.90, 0.85],
    "XH":  [0.95, 1.00, 1.00, 1.05, 1.10, 1.10, 1.15, 1.15, 1.05, 0.95, 0.95, 0.90],
    "FS":  [1.20, 1.15, 1.00, 0.90, 0.85, 0.80, 0.80, 0.85, 0.95, 1.05, 1.15, 1.20],
    "YQ":  [0.90, 0.95, 1.00, 1.05, 1.10, 1.10, 1.10, 1.10, 1.00, 0.95, 0.95, 0.90],
}
MONTH_W = {}
for code, raw in MONTH_RAW.items():
    s = sum(Decimal(str(x)) for x in raw)
    MONTH_W[code] = [Decimal(str(x)) / s for x in raw]
SEASON_W = {}
for code, raw in SEASON_RAW.items():
    s = sum(Decimal(str(x)) for x in raw)
    SEASON_W[code] = [Decimal(str(x)) / s * 12 for x in raw]   # 均值=1

# 2027 基线月度权重（与 2026 实际略有差异，体现预算假设）
MONTH_RAW_27 = {
    "TM":  [10, 11, 8, 8, 7, 6, 5, 5, 6, 7, 14, 13],
    "JD":  [10, 11, 8, 8, 7, 6, 5, 5, 6, 7, 14, 13],
    "DY":  [9, 10, 8, 8, 7, 6, 6, 6, 7, 8, 12, 13],
    "XC":  [11, 12, 9, 8, 7, 6, 5, 5, 6, 7, 12, 12],
    "XHS": [8, 9, 8, 8, 7, 6, 6, 6, 7, 8, 13, 14],
}
SEASON_RAW_27 = {
    "NP":  [1.18, 1.12, 0.95, 0.90, 0.90, 0.85, 0.85, 0.85, 0.90, 0.95, 1.15, 1.35],
    "MK":  [1.12, 1.06, 0.95, 0.95, 0.90, 0.90, 0.90, 0.90, 0.95, 1.00, 1.12, 1.20],
    "SJ":  [0.88, 0.95, 1.00, 1.05, 1.10, 1.15, 1.30, 1.30, 1.10, 0.95, 0.90, 0.85],
    "XH":  [0.95, 1.00, 1.00, 1.05, 1.10, 1.10, 1.15, 1.15, 1.05, 0.95, 0.95, 0.90],
    "FS":  [1.22, 1.16, 1.00, 0.90, 0.85, 0.80, 0.80, 0.85, 0.95, 1.05, 1.12, 1.18],
    "YQ":  [0.90, 0.95, 1.00, 1.05, 1.10, 1.10, 1.10, 1.10, 1.00, 0.95, 0.95, 0.90],
}
MONTH_W_27 = {}
for code, raw in MONTH_RAW_27.items():
    s = sum(Decimal(str(x)) for x in raw)
    MONTH_W_27[code] = [Decimal(str(x)) / s for x in raw]
SEASON_W_27 = {}
for code, raw in SEASON_RAW_27.items():
    s = sum(Decimal(str(x)) for x in raw)
    SEASON_W_27[code] = [Decimal(str(x)) / s * 12 for x in raw]


def cell_month_weight(mw, sw, m):
    """格级第 m 月(0-11) GMV 权重 = 渠道月权重×品类季节因子 归一化。"""
    raw = [mw[i] * sw[i] for i in range(12)]
    s = sum(raw)
    return raw[m] / s


# 每格 2026 年 11/12 月 GMV 与 1-11 月累计（YTD11 = 年度 − 12月）
cell_gmv11, cell_gmv12, cell_ytd11 = {}, {}, {}
for si in range(len(CHANNELS)):
    for ci in range(len(CATS)):
        annual = cell2026[(si, ci)]
        w11 = cell_month_weight(MONTH_W[CHANNELS[si][0]], SEASON_W[CATS[ci][0]], 10)
        w12 = cell_month_weight(MONTH_W[CHANNELS[si][0]], SEASON_W[CATS[ci][0]], 11)
        g12 = q2(annual * w12)
        cell_gmv12[(si, ci)] = g12
        cell_gmv11[(si, ci)] = q2(annual * w11)
        cell_ytd11[(si, ci)] = q2(annual - g12)
        assert cell_ytd11[(si, ci)] > 0

# 双12 期间运营指标实际值（每格）
# 基础费率/率（双12口径，含渠道/品类差异与扰动）
BASE_ACT = {
    "coupon": {"TM": D("0.085"), "JD": D("0.075"), "DY": D("0.135"), "XC": D("0.055"), "XHS": D("0.095")},
    "ad":     {"TM": D("0.105"), "JD": D("0.095"), "DY": D("0.175"), "XC": D("0.045"), "XHS": D("0.155")},
    "return": {"NP": D("0.024"), "MK": D("0.040"), "SJ": D("0.058"), "XH": D("0.046"), "FS": D("0.052"), "YQ": D("0.068")},
    "oos":    {"NP": D("0.018"), "MK": D("0.024"), "SJ": D("0.036"), "XH": D("0.030"), "FS": D("0.042"), "YQ": D("0.036")},
    "member": {"TM": D("0.34"), "JD": D("0.30"), "DY": D("0.22"), "XC": D("0.94"), "XHS": D("0.20")},
    "rebuy":  D("0.33"),
    "newsh":  D("0.16"),
}
# 双12 故事性冲击：渠道/品类级放大系数（让部分 scope 指标显著偏离参照）
SHOCK = {
    "coupon": {"DY": D("1.30"), "XHS": D("0.92")},
    "ad":     {"DY": D("1.25"), "XC": D("0.85")},
    "return": {"YQ": D("1.35"), "SJ": D("1.15")},
    "oos":    {"FS": D("1.40"), "MK": D("0.80")},
    "member": {"XC": D("1.05"), "DY": D("1.18")},
    "rebuy":  {"ALL": D("1.10")},
    "newsh":  {"FS": D("1.30"), "NP": D("0.90")},
    "traffic": {"DY": D("1.45"), "XHS": D("1.20"), "XC": D("0.90")},
    "mom":    {"DY": D("1.30"), "XHS": D("1.15"), "XC": D("0.92")},
}

cells = []
for si in range(len(CHANNELS)):
    ch = CHANNELS[si][0]
    for ci in range(len(CATS)):
        ct = CATS[ci][0]
        rng = random.Random(770903 + si * 1009 + ci * 37)
        gmv11 = cell_gmv11[(si, ci)]
        gmv12 = cell_gmv12[(si, ci)]
        ytd11 = cell_ytd11[(si, ci)]
        # 费率类：渠道基准 × 品类微调 × 故事冲击 × 抖动
        coupon_rate = q6(BASE_ACT["coupon"][ch] * D(str(round(rng.uniform(0.94, 1.06), 4)))
                         * SHOCK["coupon"].get(ch, D("1")))
        ad_rate = q6(BASE_ACT["ad"][ch] * D(str(round(rng.uniform(0.94, 1.06), 4)))
                     * SHOCK["ad"].get(ch, D("1")))
        return_rate = q6(BASE_ACT["return"][ct] * D(str(round(rng.uniform(0.92, 1.08), 4)))
                         * SHOCK["return"].get(ct, D("1")))
        oos_rate = q6(BASE_ACT["oos"][ct] * D(str(round(rng.uniform(0.92, 1.08), 4)))
                      * SHOCK["oos"].get(ct, D("1")))
        member_share = q6(BASE_ACT["member"][ch] * D(str(round(rng.uniform(0.95, 1.05), 4)))
                          * SHOCK["member"].get(ch, D("1")))
        member_share = min(member_share, D("0.97"))
        rebuy_rate = q6(BASE_ACT["rebuy"] * D(str(round(rng.uniform(0.90, 1.10), 4)))
                        * SHOCK["rebuy"].get("ALL", D("1")))
        new_share = q6(BASE_ACT["newsh"] * D(str(round(rng.uniform(0.90, 1.10), 4)))
                       * SHOCK["newsh"].get(ct, D("1")))
        # GMV 侧：双12 环比增速（渠道冲击）与访客/订单推导
        mom = D(str(round(rng.uniform(-0.05, 0.55), 4))) * SHOCK["mom"].get(ch, D("1"))
        visitors12 = int(gmv12 / D(str(round(rng.uniform(430, 560), 0))))
        traffic_g = D(str(round(rng.uniform(0.02, 0.30), 4))) * SHOCK["traffic"].get(ch, D("1"))
        visitors11 = max(1, int(Decimal(visitors12) / (1 + traffic_g)))
        orders12 = int(gmv12 / D(str(round(rng.uniform(360, 430), 0))))
        # 上新SKU数：品类基数 × 渠道系数（FS 品类全渠道合计需可控，后工程校准）
        new_sku_base = {"NP": (2, 5), "MK": (2, 4), "SJ": (3, 6), "XH": (2, 5),
                        "FS": (3, 7), "YQ": (1, 4)}[ct]
        new_sku = rng.randint(*new_sku_base)
        if rng.random() < 0.3:
            new_sku += rng.randint(1, 3)
        cells.append(dict(
            si=si, ci=ci, ch=ch, ct=ct, gmv11=gmv11, gmv12=gmv12, ytd11=ytd11,
            coupon_rate=coupon_rate, ad_rate=ad_rate, return_rate=return_rate,
            oos_rate=oos_rate, member_share=member_share, rebuy_rate=rebuy_rate,
            new_share=new_share, mom=mom, visitors11=visitors11, visitors12=visitors12,
            orders12=orders12, new_sku=new_sku,
        ))
N_CELLS = len(cells)
assert N_CELLS == 30

# 金额列：券补贴/广告按金额存（率=金额/GMV12 可复算）
for c in cells:
    c["coupon_amt"] = q2(c["gmv12"] * c["coupon_rate"])
    c["ad_amt"] = q2(c["gmv12"] * c["ad_rate"])
    c["new_gmv"] = q2(c["gmv12"] * c["new_share"])
    c["member_gmv"] = q2(c["gmv12"] * c["member_share"])
    c["return_amt"] = q2(c["gmv12"] * c["return_rate"])
    c["oos_amt"] = q2(c["gmv12"] * c["oos_rate"])

# 上新SKU数工程化：按品类把双12上新SKU总量分配到5渠道（FS 品类精确命中恰压线判例合计=44）
def allocate_int(total, weights):
    """整数 total 按 weights 最大余数法分配，返回整数列表，合计=total。"""
    wsum = sum(weights)
    raw = [Decimal(total) * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = total - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return floors


NEW_SKU_TOTAL = {"NP": 27, "MK": 20, "SJ": 33, "XH": 24, "FS": 44, "YQ": 16}
for ct in CAT_CODES:
    members = [c for c in cells if c["ct"] == ct]
    weights = [D(c["gmv12"]) for c in members]
    parts = allocate_int(NEW_SKU_TOTAL[ct], weights)
    for c, p in zip(members, parts):
        c["new_sku"] = p
    assert sum(c["new_sku"] for c in members) == NEW_SKU_TOTAL[ct]

# ============================================================
# 四、范围汇总与双12观测指标（12 范围 × 13 域）
# ============================================================
# 范围键：CH:xx / CT:xx / CO；观测指标与 DOMAINS.metric 对应
SCOPES = ([("CH", c) for c in CH_CODES]
          + [("CT", c) for c in CAT_CODES] + [("CO", "ALL")])


def scope_cells(stype, code):
    if stype == "CH":
        si = CH_CODES.index(code)
        return [c for c in cells if c["si"] == si]
    if stype == "CT":
        ci = CAT_CODES.index(code)
        return [c for c in cells if c["ci"] == ci]
    return cells


def wavg_rate(recs, rate_key, weight_key):
    num = sum(D(r[rate_key]) * D(r[weight_key]) for r in recs)
    den = sum(D(r[weight_key]) for r in recs)
    return q6(num / den) if den else Decimal("0")


def scope_metric(stype, code, dom):
    """返回该范围在该假设域观测指标下的双12实际值。"""
    recs = scope_cells(stype, code)
    gm12 = sum(D(r["gmv12"]) for r in recs)
    if dom in ("G_CH", "G_CT"):
        gm11 = sum(D(r["gmv11"]) for r in recs)
        return q6(gm12 / gm11 - 1) if gm11 else Decimal("0")
    if dom == "R_COUPON":
        return q6(sum(D(r["coupon_amt"]) for r in recs) / gm12) if gm12 else Decimal("0")
    if dom == "R_AD":
        return q6(sum(D(r["ad_amt"]) for r in recs) / gm12) if gm12 else Decimal("0")
    if dom == "R_RETURN":
        return wavg_rate(recs, "return_rate", "gmv12")
    if dom == "R_OOS":
        return wavg_rate(recs, "oos_rate", "gmv12")
    if dom == "M_SHARE":
        return q6(sum(D(r["member_gmv"]) for r in recs) / gm12) if gm12 else Decimal("0")
    if dom == "M_REBUY":
        mg = sum(D(r["member_gmv"]) for r in recs)
        return wavg_rate(recs, "rebuy_rate", "member_gmv") if mg else Decimal("0")
    if dom == "T_GROW":
        v12 = sum(D(r["visitors12"]) for r in recs)
        v11 = sum(D(r["visitors11"]) for r in recs)
        return q6(v12 / v11 - 1) if v11 else Decimal("0")
    if dom == "N_SHARE":
        comp12 = sum(D(r["gmv12"]) for r in cells)
        return q6(gm12 / comp12) if comp12 else Decimal("0")
    if dom == "N_PEAK":
        ytd = sum(D(r["ytd11"]) for r in recs)
        return q4(gm12 / (ytd / 11)) if ytd else Decimal("0")
    if dom == "W_SKU":
        return Decimal(sum(r["new_sku"] for r in recs))
    if dom == "W_SHARE":
        return q6(sum(D(r["new_gmv"]) for r in recs) / gm12) if gm12 else Decimal("0")
    raise AssertionError(dom)


# 实际指标矩阵：ACTUAL[(stype,code,dom)] = Decimal
ACTUAL = {}
for stype, code in SCOPES:
    for dom in DOM_CODES:
        ACTUAL[(stype, code, dom)] = scope_metric(stype, code, dom)

# 范围键（用于底表/台账 MATCH）
def scope_key(stype, code):
    return {"CH": "CH:" + code, "CT": "CT:" + code, "CO": "CO"}[stype]

SCOPE_KEY = {(s, c): scope_key(s, c) for s, c in SCOPES}
# 基线行 → (stype, scope_code) 归一化
for r in BASE_ROWS:
    r["sk"] = scope_key("CH" if r["stype"] == "channel" else ("CT" if r["stype"] == "category" else "CO"),
                        r["scope"])

print("cells:", N_CELLS, "| scopes:", len(SCOPES), "| baseline:", len(BASE_ROWS))
_gmv11_t = q2(sum(D(c['gmv11']) for c in cells))
_gmv12_t = q2(sum(D(c['gmv12']) for c in cells))
_ytd11_t = q2(sum(D(c['ytd11']) for c in cells))
print("company 2026: Nov", _gmv11_t, "Dec", _gmv12_t, "YTD11", _ytd11_t,
      "annual", q2(_ytd11_t + _gmv12_t))

# ============================================================
# 五、假设修订申请台账（56 条：34 纳入 + 22 剔除）
# ============================================================
# spec 元组: (dom, scope, month, dev, status, version, retro, revspec, reason_tag, counter, new)
#   revspec: ("rel", factor) 修订=原值×(1+dev×factor)；("abs", v) 显式；("keep",) 维持原值
#   scope: channel/cat 代码或 "ALL"；new=True 时为新增假设（无基线对照）
APP_SPECS = [
    # ---- 纳入：已通过 + FC-2027Q1-R1 + 影响月份∈Q1 + 修订值≠原值 ----
    ("G_CH", "TM", "2027-01", D("0.22"), "已通过", RC_VERSION, True,  ("rel", D("0.60")), "base", False, False),
    ("G_CH", "DY", "2027-02", D("0.38"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("G_CH", "XHS", "2027Q1", D("0.30"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("G_CT", "NP", "2027-02", D("0.18"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("G_CT", "FS", "2027-01", D("0.42"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("G_CT", "SJ", "2027-03", D("-0.08"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("R_COUPON", "TM", "2027-01", D("0.30"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("R_COUPON", "DY", "2027Q1", D("0.45"), "已通过", RC_VERSION, True,  ("rel", D("0.50")), "base", False, False),
    ("R_COUPON", "XC", "2027-02", D("-0.15"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("R_AD", "JD", "2027-03", D("0.15"), "已通过", RC_VERSION, False, ("rel", D("-0.60")), "counter", True, False),
    ("R_AD", "DY", "2027-01", D("0.40"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("R_AD", "XHS", "2027Q1", D("0.28"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("R_RETURN", "MK", "2027-02", D("0.28"), "已通过", RC_VERSION, False, ("rel", D("0.55")), "base", False, False),
    ("R_RETURN", "SJ", "2027-01", D("0.35"), "已通过", RC_VERSION, False, ("rel", D("0.50")), "base", False, False),
    ("R_RETURN", "YQ", "2027Q1", D("0.45"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("R_OOS", "FS", "2027-01", D("0.50"), "已通过", RC_VERSION, True,  ("rel", D("0.60")), "base", False, False),
    ("R_OOS", "MK", "2027-03", D("-0.20"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("R_OOS", "NP", "2027-02", D("0.12"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("M_SHARE", "XC", "2027Q1", D("0.08"), "已通过", RC_VERSION, False, ("rel", D("0.70")), "base", False, False),
    ("M_SHARE", "DY", "2027-01", D("0.22"), "已通过", RC_VERSION, False, ("rel", D("0.55")), "base", False, False),
    ("M_SHARE", "TM", "2027-02", D("0.10"), "已通过", RC_VERSION, False, ("rel", D("-0.50")), "counter", True, False),
    ("M_REBUY", "ALL", "2027Q1", D("0.25"), "已通过", RC_VERSION, False, ("rel", D("0.55")), "base", False, False),
    ("T_GROW", "DY", "2027-01", D("0.55"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("T_GROW", "XHS", "2027Q1", D("0.30"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("T_GROW", "TM", "2027-03", D("0.12"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("N_SHARE", "TM", "2027-01", D("0.20"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("N_SHARE", "DY", "2027Q1", D("0.25"), "已通过", RC_VERSION, True,  ("rel", D("0.55")), "base", False, False),
    ("N_PEAK", "ALL", "2027-01", D("0.30"), "已通过", RC_VERSION, True,  ("rel", D("0.50")), "base", False, False),
    ("W_SKU", "FS", "2027-02", D("0.10"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "boundary", False, False),
    ("W_SKU", "NP", "2027-01", D("0.35"), "已通过", RC_VERSION, False, ("rel", D("0.50")), "base", False, False),
    ("W_SHARE", "ALL", "2027Q1", D("0.20"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    # ---- 新增假设（无基线对照，原假设值=0）----
    ("R_COUPON", "XC", "2027-02", None, "已通过", RC_VERSION, False, ("abs", D("0.05")), "new", False, True),
    ("N_SHARE", "DY", "2027-01", None, "已通过", RC_VERSION, True,  ("abs", D("0.10")), "new", False, True),
    ("W_SKU", "MK", "2027-03", None, "已通过", RC_VERSION, False, ("abs", D("4")), "new", False, True),
    # ---- 剔除：待审批（7）----
    ("G_CH", "JD", "2027-01", D("0.18"), "待审批", "待定", False, ("rel", D("0.60")), "base", False, False),
    ("R_RETURN", "XH", "2027-02", D("0.20"), "待审批", "待定", False, ("rel", D("0.55")), "base", False, False),
    ("T_GROW", "XC", "2027-01", D("0.15"), "待审批", "待定", False, ("rel", D("0.60")), "base", False, False),
    ("W_SKU", "MK", "2027-01", D("0.25"), "待审批", "待定", False, ("rel", D("0.55")), "base", False, False),
    ("N_SHARE", "JD", "2027-02", D("0.12"), "待审批", "待定", True,  ("rel", D("0.60")), "base", False, False),
    ("R_OOS", "YQ", "2027-03", D("0.18"), "待审批", "待定", False, ("rel", D("0.60")), "base", False, False),
    ("G_CT", "XH", "2027-02", D("0.16"), "待审批", "待定", False, ("rel", D("0.60")), "base", False, False),
    # ---- 剔除：已驳回（5）----
    ("G_CT", "MK", "2027-01", D("0.04"), "已驳回", "—", False, ("rel", D("0.60")), "base", False, False),
    ("R_COUPON", "XHS", "2027Q1", D("0.35"), "已驳回", "—", False, ("rel", D("0.55")), "base", False, False),
    ("R_AD", "TM", "2027-02", D("0.22"), "已驳回", "—", True,  ("rel", D("0.60")), "base", False, False),
    ("M_SHARE", "XHS", "2027-01", D("0.18"), "已驳回", "—", False, ("rel", D("0.55")), "base", False, False),
    ("T_GROW", "JD", "2027-01", D("0.25"), "已驳回", "—", False, ("rel", D("0.60")), "base", False, False),
    # ---- 剔除：已通过但影响月份不在 2027Q1（5）----
    ("G_CH", "JD", "2027-04", D("0.18"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("R_COUPON", "JD", "2027-06", D("0.12"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("G_CT", "YQ", "2027-05", D("0.15"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("T_GROW", "XC", "2027-04", D("0.15"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    ("N_SHARE", "XC", "2027-11", D("0.10"), "已通过", RC_VERSION, False, ("rel", D("0.60")), "base", False, False),
    # ---- 剔除：复核后维持原假设、无实质变化（3）----
    ("R_RETURN", "NP", "2027-02", D("0.06"), "已通过", RC_VERSION, False, ("keep",), "keep_small", False, False),
    ("R_OOS", "SJ", "2027-01", D("0.15"), "已通过", RC_VERSION, False, ("keep",), "keep_pulse", False, False),
    ("G_CT", "MK", "2027-03", D("0.04"), "已通过", RC_VERSION, False, ("keep",), "keep_small", False, False),
    # ---- 剔除：生效版本不符（2，历史版本 R0）----
    ("G_CH", "XC", "2027-01", D("0.20"), "已通过", "FC-2027Q1-R0", False, ("rel", D("0.60")), "base", False, False),
    ("N_SHARE", "XHS", "2027-02", D("0.14"), "已通过", "FC-2027Q1-R0", False, ("rel", D("0.60")), "base", False, False),
]
N_APPS = len(APP_SPECS)
assert N_APPS == 56, N_APPS

REASON_TXT = {
    "base": None,  # 按域默认
    "counter": None,
    "boundary": "双12该品类上新SKU数恰超预算参照10.000000%，达显著偏差阈值下沿，按≥阈值判显著并触发修订",
    "new": None,
    "keep_small": "双12复核偏差在±10%容忍带内，判定为正常波动，维持原假设不修订",
    "keep_pulse": "双12为大促脉冲偏差，年货节常态化后预计回归，维持原假设不修订",
}
DOM_REASON = {
    "G_CH": "双12该渠道GMV爆发强度偏离预算，年货节备货与大促节奏前置，Q1增长假设需校准",
    "G_CT": "双12该品类动销偏离预算，年货节与春季上新结构变化传导至Q1",
    "R_COUPON": "双12券核销与补贴费率偏离预算，Q1年货节券策略需重新定价",
    "R_AD": "双12广告消耗与投放效率偏离预算，Q1流量成本假设需校准",
    "R_RETURN": "双12退货率偏离预算，年货节礼品属性与品质反馈传导至Q1退货假设",
    "R_OOS": "双12缺货率偏离预算，年货节备货与供应链响应传导至Q1缺货假设",
    "M_SHARE": "双12私域渗透偏离预算，会员日与企微触达传导至Q1私域假设",
    "M_REBUY": "双12会员复购偏离预算，年货节会员召回策略传导至Q1复购假设",
    "T_GROW": "双12平台流量增速偏离预算，年货节流量竞争格局传导至Q1流量假设",
    "N_SHARE": "双12大促GMV占比结构偏离预算，年货节渠道结构假设需校准",
    "N_PEAK": "双12爆发系数偏离预算，年货节峰值强度假设需校准",
    "W_SKU": "双12上新节奏与SKU效率偏离预算，春季上新计划需校准",
    "W_SHARE": "双12上新GMV贡献偏离预算，春季上新结构假设需校准",
}
NEW_REASON = {
    ("R_COUPON", "XC"): "双12小程序会员日券核销率与复购联动超预期，新增年货节会员日专项券率假设",
    ("N_SHARE", "DY"): "双12抖音店播GMV翻倍且占比抬升，新增抖音年货节GMV占比专项假设",
    ("W_SKU", "MK"): "双12纸尿裤上新动销验证良好，新增Q1纸尿裤专项上新SKU假设",
}
COUNTER_REASON = {
    ("R_AD", "JD"): "双12京东广告消耗超预算但ROI下滑，Q1反向压降广告费率假设",
    ("M_SHARE", "TM"): "双12天猫私域大促透支后劲，Q1私域渗透假设反向小幅下调",
}


def scope_label(stype, code):
    if stype == "CO":
        return "全公司30格聚合"
    if stype == "CH":
        return f"{CH_BY_CODE[code][1]}渠道5品类聚合"
    return f"{CAT_BY_CODE[code][1]}品类5渠道聚合"


def app_stype_scope(dom, scope):
    st = DOMAINS[dom]["scope"]
    if st == "company":
        return "CO", "ALL"
    if st == "channel":
        return "CH", scope
    return "CT", scope


def metric_prec(dom):
    if DOMAINS[dom]["unit"] == "个":
        return 0
    if DOMAINS[dom]["unit"] == "倍":
        return 4
    return 6


def round_metric(dom, v):
    p = metric_prec(dom)
    if p == 0:
        return int(Decimal(v).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return Decimal(v).quantize(Decimal(1).scaleb(-p), rounding=ROUND_HALF_UP)


# 参照表：REF[(stype,code,dom)] = actual/(1+dev)；无申请组合用 ±4% 噪声
# 约束：同一 (stype,scode,dom) 的偏差 dev 是双12事实、必须全局唯一
_app_dev = {}
for spec in APP_SPECS:
    dom, scope, month, dev, status, version, retro, revspec, rtag, counter, isnew = spec
    if isnew:
        continue
    stype, scode = app_stype_scope(dom, scope)
    key = (stype, scode, dom)
    if key in _app_dev:
        assert _app_dev[key] == dev, (key, _app_dev[key], dev, month)
    _app_dev[key] = dev

REF = {}
_ref_seed = 0
for stype, code in SCOPES:
    for dom in DOM_CODES:
        key = (stype, code, dom)
        actual = ACTUAL[key]
        dev = _app_dev.get(key)
        if dev is None:
            _ref_seed += 1
            rng = random.Random(7709031 + _ref_seed * 37)
            dev = D(str(round(rng.uniform(-0.04, 0.04), 4)))
        ref = actual / (1 + dev)
        # 增长类指标实际值可为负（非年货品类12月环比下滑），ref 与 actual 同号，
        # dev_rate=(actual-ref)/ref 恒等于 dev；仅当 actual=0 时 ref 退化需兜底
        if actual == 0:
            ref = Decimal("0")
        REF[key] = round_metric(dom, ref)
        assert REF[key] != 0 or actual == 0

# 修订申请记录生成
APPS = []
for i, spec in enumerate(APP_SPECS, 1):
    (dom, scope, month, dev, status, version, retro, revspec, rtag, counter, isnew) = spec
    stype, scode = app_stype_scope(dom, scope)
    sk = scope_key(stype, scode)
    base = None if isnew else BASE_BY_KEY[(dom, stype, scode)]
    orig = Decimal("0") if isnew else base["orig"]
    # 修订值
    if revspec[0] == "keep":
        rev = orig
    elif revspec[0] == "abs":
        rev = revspec[1]
    else:
        factor = revspec[1]
        rev = orig * (1 + dev * factor)
        # 修订值按单位精度取整
        if DOMAINS[dom]["unit"] == "%":
            rev = q4(rev)
        elif DOMAINS[dom]["unit"] == "倍":
            rev = q2(rev)
        else:
            rev = int(rev.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            rev = Decimal(rev)
    if isnew:
        aid = f"AS-NEW-{i:02d}"
        name = f"{scope_label(stype, scode).split('聚合')[0].rstrip('5品类').rstrip('渠道').rstrip('品类')}·{DOMAINS[dom]['name']}（专项）"
        name = f"{CH_BY_CODE[scope][1] if stype=='CH' else (CAT_BY_CODE[scope][1] if stype=='CT' else '全公司')}·{DOMAINS[dom]['name']}·专项"
        actual_v = ref_v = dev_v = dev_rate = None
        reason = NEW_REASON[(dom, scope)]
    else:
        aid = base["aid"]
        name = base["name"]
        actual_v = ACTUAL[(stype, scode, dom)]
        ref_v = REF[(stype, scode, dom)]
        dev_v = actual_v - ref_v
        dev_rate = q6(dev_v / ref_v) if ref_v else Decimal("0")
        if rtag == "boundary":
            reason = REASON_TXT["boundary"]
        elif rtag == "keep_small":
            reason = REASON_TXT["keep_small"]
        elif rtag == "keep_pulse":
            reason = REASON_TXT["keep_pulse"]
        elif counter and (dom, scope) in COUNTER_REASON:
            reason = COUNTER_REASON[(dom, scope)]
        else:
            reason = DOM_REASON[dom]
    # 证据来源
    if isnew:
        ev = "附件02双12实际经营数据台账（专项假设证据，详见偏差原因）"
    else:
        ev = f"附件02·双12实际{DOMAINS[dom]['metric']}（{scope_label(stype, scode)}）；偏差分析底稿{aid}"
    dept = DOM_DEPT[dom]
    app_date = APP_START.fromordinal(APP_START.toordinal() + (i - 1) * 2 % 7)
    APPS.append(dict(
        rid=f"REV-{i:04d}", aid=aid, isnew=isnew, dom=dom, dom_name=DOMAINS[dom]["name"],
        name=name, stype=stype, scode=scode, sk=sk, scope_label=scope_label(stype, scode),
        ch=(scode if stype == "CH" else "ALL"), cat=(scode if stype == "CT" else "ALL"),
        month=month, orig=orig, unit=DOMAINS[dom]["unit"], rev=rev,
        actual=actual_v, ref=ref_v, dev=dev_v, dev_rate=dev_rate,
        reason=reason, evidence=ev, status=status, version=version,
        retro="是" if retro else "否", dept=dept, app_date=app_date,
        counter=bool(counter), rtag=rtag,
    ))

N_INCLUDED = sum(1 for a in APPS if a["status"] == "已通过" and a["version"] == RC_VERSION
                 and a["month"] in Q1_MONTHS + ["2027Q1"] and a["rev"] != a["orig"])
N_EXCLUDED = N_APPS - N_INCLUDED
print("apps:", N_APPS, "included:", N_INCLUDED, "excluded:", N_EXCLUDED)

# 计数闭合断言：纳入=已通过∩R1∩Q1∩有变化
_incl = [a for a in APPS if a["status"] == "已通过" and a["version"] == RC_VERSION
         and a["month"] in Q1_MONTHS + ["2027Q1"] and a["rev"] != a["orig"]]
assert len(_incl) == 34, len(_incl)
# 剔除原因分布断言
from collections import Counter as _C
def _verdict(a):
    if a["status"] == "待审批":
        return "剔除-待审批"
    if a["status"] == "已驳回":
        return "剔除-已驳回"
    if a["version"] != RC_VERSION:
        return "剔除-生效版本不符"
    if not (a["month"] in Q1_MONTHS + ["2027Q1"]):
        return "剔除-非2027Q1"
    if a["rev"] == a["orig"]:
        return "剔除-无实质变化"
    return "纳入"
_vc = _C(_verdict(a) for a in APPS)
print("verdicts:", dict(_vc))
assert _vc["纳入"] == 34 and _vc["剔除-待审批"] == 7 and _vc["剔除-已驳回"] == 5
assert _vc["剔除-非2027Q1"] == 5 and _vc["剔除-无实质变化"] == 3
assert _vc["剔除-生效版本不符"] == 2
# 偏差率与目标 dev 一致性（非新增、非 keep 语义行）
for a in APPS:
    if a["isnew"]:
        continue
    spec_dev = next(s[3] for s in APP_SPECS if s[0] == a["dom"] and s[1] == a["scode"]
                    and s[2] == a["month"])
    if a["rtag"] == "boundary":
        assert a["dev_rate"] == Decimal("0.1"), (a["rid"], a["dev_rate"])
        assert a["actual"] == 44 and a["ref"] == 40
    else:
        assert abs(a["dev_rate"] - spec_dev) < Decimal("0.005"), (a["rid"], a["dev_rate"], spec_dev)
# 显著性分布
_sig = sum(1 for a in APPS if a["dev_rate"] is not None and abs(a["dev_rate"]) >= DEV_SIGNIFICANT)
_retro_incl = sum(1 for a in _incl if a["retro"] == "是")
_new_incl = sum(1 for a in _incl if a["isnew"])
print("significant:", _sig, "| retro incl:", _retro_incl, "| new incl:", _new_incl)

# ============================================================
# 六、2027 基线 GMV：年度格矩阵 + Q1 月度分解
# ============================================================
# 格年增速 = 50%×渠道增长假设 + 50%×品类增长假设（基线口径）
cell2027 = {}
for si in range(len(CHANNELS)):
    for ci in range(len(CATS)):
        g = (BASE_VAL[("G_CH", CHANNELS[si][0])] + BASE_VAL[("G_CT", CATS[ci][0])]) / 2
        cell2027[(si, ci)] = q2(cell2026[(si, ci)] * (1 + g))
CH2027 = {si: q2(sum(cell2027[(si, ci)] for ci in range(len(CATS)))) for si in range(5)}
CT2027 = {ci: q2(sum(cell2027[(si, ci)] for si in range(5))) for ci in range(6)}
CO2027 = q2(sum(cell2027.values()))
assert q2(sum(CH2027.values())) == CO2027
assert q2(sum(CT2027.values())) == CO2027
for si in range(5):
    assert q2(sum(cell2027[(si, ci)] for ci in range(6))) == CH2027[si]

# Q1 月度分解：cell_annual × 月权重（2027 口径），仅取 1-3 月
Q1_IDX = [0, 1, 2]
q1_cells = {}   # (si,ci,m) -> Decimal GMV
for si in range(5):
    for ci in range(6):
        annual = cell2027[(si, ci)]
        mw = MONTH_W_27[CHANNELS[si][0]]
        sw = SEASON_W_27[CATS[ci][0]]
        raw = [mw[i] * sw[i] for i in range(12)]
        s = sum(raw)
        for m in Q1_IDX:
            q1_cells[(si, ci, m)] = q2(annual * raw[m] / s)
Q1_CELL_SUM = {}
for si in range(5):
    for ci in range(6):
        Q1_CELL_SUM[(si, ci)] = q2(sum(q1_cells[(si, ci, m)] for m in Q1_IDX))
        assert Q1_CELL_SUM[(si, ci)] < cell2027[(si, ci)]
# 汇总层：渠道×月 / 品类×月 / 公司×月 / 渠道×品类×Q1
Q1_CH_M = {(si, m): q2(sum(q1_cells[(si, ci, m)] for ci in range(6))) for si in range(5) for m in Q1_IDX}
Q1_CT_M = {(ci, m): q2(sum(q1_cells[(si, ci, m)] for si in range(5))) for ci in range(6) for m in Q1_IDX}
Q1_CO_M = {m: q2(sum(q1_cells[(si, ci, m)] for si in range(5) for ci in range(6))) for m in Q1_IDX}
Q1_TOTAL = q2(sum(Q1_CO_M.values()))
assert q2(sum(Q1_CH_M.values())) == Q1_TOTAL
assert q2(sum(Q1_CT_M.values())) == Q1_TOTAL
assert q2(sum(Q1_CELL_SUM.values())) == Q1_TOTAL
Q1_SHARE = q4(Q1_TOTAL / CO2027)
print("2027 annual:", CO2027, "| Q1 total:", Q1_TOTAL, "| Q1 share:", Q1_SHARE)

# ============================================================
# 七、附件01 2027年度预算基线假设总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "基线假设明细"
bh = ["假设编号", "假设域", "假设名称", "适用渠道", "适用品类", "假设口径期间",
      "原假设值", "单位", "置信等级", "责任部门", "基线版本", "生效日期", "核算状态"]
rows = []
for r in BASE_ROWS:
    ch_name = CH_BY_CODE[r["ch"]][1] if r["ch"] != "ALL" else "全部渠道"
    ct_name = CAT_BY_CODE[r["cat"]][1] if r["cat"] != "ALL" else "全部品类"
    rows.append([r["aid"], r["dom"], r["name"], ch_name, ct_name, "2027全年",
                 float(r["orig"]), r["unit"], r["conf"], r["dept"],
                 BL_VERSION, BL_EFFECT.isoformat(), "已生效·年度基线"])
write_table(ws, 1, bh, rows,
            fmts={7: NUM4_FMT}, widths=[10, 9, 34, 10, 10, 12, 11, 7, 9, 14, 14, 12, 16],
            title=f"{ENTITY} · 附件01 2027年度预算基线假设总账（{len(BASE_ROWS)}条，版本{BL_VERSION}）",
            notes=["口径：本表为2027年度预算首轮基线假设，生效版本BL-2027-01（2026-11-20生效）；"
                   "2027Q1滚动预测修订须以本表原假设值为对照基准，不得重建全年基线。",
                   "单位：比率类为小数（0.16=16%），倍数类为系数，个数类为整数。"])
ws2 = wb.create_sheet("双12预算参照")
rh = ["范围键", "范围类型", "范围名称"] + [DOMAINS[d]["name"] for d in DOM_CODES]
rrows = []
for stype, code in SCOPES:
    nm = (CH_BY_CODE[code][1] if stype == "CH" else (CAT_BY_CODE[code][1] if stype == "CT" else "全公司"))
    vals = []
    for dom in DOM_CODES:
        v = REF[(stype, code, dom)]
        vals.append(float(v) if DOMAINS[dom]["unit"] != "个" else int(v))
    rrows.append([scope_key(stype, code), {"CH": "渠道", "CT": "品类", "CO": "公司"}[stype], nm] + vals)
write_table(ws2, 1, rh, rrows,
            fmts={i: (INT_FMT if DOMAINS[d]["unit"] == "个" else NUM6_FMT if False else "0.000000")
                  for i, d in enumerate(DOM_CODES, 4)},
            widths=[10, 9, 12] + [15] * 13,
            title=f"{ENTITY} · 附件01 双12预算参照指标（与附件02实际同口径，12范围×13观测指标）",
            notes=["口径：参照值为2026年双12大促（2026-12-08~12-12）预算口径的同指标预算值；"
                   "实际偏差=附件02聚合实际值-本表参照值，偏差率=偏差÷参照值。"])
ws3 = wb.create_sheet("年度GMV基线")
ah = ["渠道编码", "渠道", "品类编码", "品类", "2027年度GMV预算元", "占公司比重"]
arows = []
for si in range(5):
    for ci in range(6):
        arows.append([CHANNELS[si][0], CHANNELS[si][1], CATS[ci][0], CATS[ci][1],
                      float(cell2027[(si, ci)]), float(q6(cell2027[(si, ci)] / CO2027))])
write_table(ws3, 1, ah, arows, fmts={5: NUM2_FMT, 6: "0.000000"},
            widths=[10, 10, 10, 12, 18, 12], bold_last=False,
            title=f"{ENTITY} · 附件01 2027年度GMV基线（渠道×品类30格，合计{float(CO2027):,.2f}元）",
            notes=["口径：格年增速=50%×渠道增长假设+50%×品类增长假设；2026年格基数=附件02双12台账"
                   "1-11月累计+12月GMV推得的年度口径。Q1月度分解见附件04。"])
ws4 = wb.create_sheet("版本与口径")
vrows = [
    ["基线版本", BL_VERSION, "生效日期", BL_EFFECT.isoformat(), "编制依据", "2026年1-11月实际+双12预算+2027增长目标"],
    ["滚动修订版本", RC_VERSION, "生效日期", RC_EFFECT.isoformat(), "触发事件", "2026-12双12实际经营数据归集（截止2026-12-15）"],
    ["修订范围", "仅2027Q1（2027-01~2027-03）", "排除范围", "2027Q2及以后月份修订转入下期滚动包"],
    ["纳入口径", "审批状态=已通过 且 生效版本=FC-2027Q1-R1 且 影响月份∈2027Q1 且 修订值≠原假设值", "剔除口径", "待审批/已驳回/版本不符/非Q1/无实质变化"],
    ["偏差显著性", "|偏差率|≥10%判显著偏差（恰=10%判显著）", "回溯标记", "是=需回溯修正已锁定月份预测，否=仅前瞻生效"],
    ["金额精度", "Decimal+ROUND_HALF_UP，金额2位小数", "比率精度", "6位小数（百分数口径见各表）"],
]
write_table(ws4, 1, ["项目", "内容", "项目", "内容"], vrows, widths=[14, 60, 14, 60],
            title=f"{ENTITY} · 附件01 版本沿革与修订口径")
wb.save(os.path.join(ATT, "附件01_2027年度预算基线假设总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 双12实际经营数据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道品类双12实际"
ch2 = ["渠道编码", "渠道", "品类编码", "品类", "2026-11月GMV元", "2026-12月GMV元",
       "2026年1-11月累计GMV元", "券补贴金额元", "广告消耗元", "退货率", "缺货率",
       "访客数11月", "访客数12月", "订单数12月", "上新SKU数12月", "上新GMV元",
       "会员GMV元", "会员复购率"]
rows = []
for c in cells:
    rows.append([c["ch"], CH_BY_CODE[c["ch"]][1], c["ct"], CAT_BY_CODE[c["ct"]][1],
                 float(c["gmv11"]), float(c["gmv12"]), float(c["ytd11"]),
                 float(c["coupon_amt"]), float(c["ad_amt"]),
                 float(c["return_rate"]), float(c["oos_rate"]),
                 c["visitors11"], c["visitors12"], c["orders12"], c["new_sku"],
                 float(c["new_gmv"]), float(c["member_gmv"]), float(c["rebuy_rate"])])
write_table(ws, 1, ch2, rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
                  10: PCT6_FMT, 11: PCT6_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
                  15: INT_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: PCT6_FMT},
            widths=[9, 10, 9, 12, 15, 15, 17, 13, 12, 10, 10, 11, 11, 11, 12, 12, 13, 11],
            title=f"{ENTITY} · 附件02 双12实际经营数据台账（{N_CELLS}格=5渠道×6品类，2026-12-08~12-12）",
            notes=["口径：GMV为成交口径；券补贴/广告为12月费用发生额；退货率=退货金额÷GMV；"
                   "缺货率=缺货损失金额÷GMV；会员GMV=会员归因成交；上新SKU数为12月期间新增SKU数。"])
ws2 = wb.create_sheet("渠道双12汇总")
srows = []
for si in range(5):
    recs = [c for c in cells if c["si"] == si]
    g11 = q2(sum(D(c["gmv11"]) for c in recs)); g12 = q2(sum(D(c["gmv12"]) for c in recs))
    y11 = q2(sum(D(c["ytd11"]) for c in recs))
    srows.append([CHANNELS[si][0], CHANNELS[si][1], float(g11), float(g12), float(y11),
                  float(q2(sum(D(c["coupon_amt"]) for c in recs))),
                  float(q2(sum(D(c["ad_amt"]) for c in recs))),
                  float(q6(sum(D(c["visitors12"]) for c in recs) / sum(D(c["visitors11"]) for c in recs) - 1)),
                  float(q6(g12 / (y11 / 11))),
                  float(q6(g12 / _gmv12_t))])
srows.append(["CO", "全公司", float(_gmv11_t), float(_gmv12_t), float(_ytd11_t),
              float(q2(sum(D(c["coupon_amt"]) for c in cells))),
              float(q2(sum(D(c["ad_amt"]) for c in cells))),
              float(q6(sum(D(c["visitors12"]) for c in cells) / sum(D(c["visitors11"]) for c in cells) - 1)),
              float(q6(_gmv12_t / (_ytd11_t / 11))), 1.0])
write_table(ws2, 1, ["渠道编码", "渠道", "11月GMV元", "12月GMV元", "1-11月累计GMV元",
                     "券补贴金额元", "广告消耗元", "访客环比增速", "爆发系数", "双12GMV占比"],
            srows, fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
                         8: "0.000000", 9: "0.0000", 10: "0.000000"},
            widths=[9, 10, 15, 15, 17, 15, 13, 12, 10, 12], bold_last=True,
            title=f"{ENTITY} · 附件02 渠道双12汇总（含全公司合计行）",
            notes=["口径：爆发系数=12月GMV÷(1-11月累计÷11)；双12GMV占比=该渠道12月GMV÷全公司12月GMV；"
                   "访客环比增速=12月访客÷11月访客-1。"])
ws3 = wb.create_sheet("公司双12汇总")
comp_rows = [
    ["全公司12月GMV元", float(_gmv12_t)], ["全公司11月GMV元", float(_gmv11_t)],
    ["全公司1-11月累计GMV元", float(_ytd11_t)],
    ["全公司12月订单数", int(sum(c["orders12"] for c in cells))],
    ["全公司12月访客数", int(sum(c["visitors12"] for c in cells))],
    ["全公司12月上新SKU数", int(sum(c["new_sku"] for c in cells))],
    ["会员复购率（会员GMV加权）", float(wavg_rate(cells, "rebuy_rate", "member_gmv"))],
    ["私域GMV占比", float(q6(sum(D(c["member_gmv"]) for c in cells) / _gmv12_t))],
    ["上新GMV占比", float(q6(sum(D(c["new_gmv"]) for c in cells) / _gmv12_t))],
    ["券补贴费率", float(q6(sum(D(c["coupon_amt"]) for c in cells) / _gmv12_t))],
    ["广告费率", float(q6(sum(D(c["ad_amt"]) for c in cells) / _gmv12_t))],
    ["退货率（GMV加权）", float(wavg_rate(cells, "return_rate", "gmv12"))],
    ["缺货率（GMV加权）", float(wavg_rate(cells, "oos_rate", "gmv12"))],
]
write_table(ws3, 1, ["公司级双12指标", "数值"], comp_rows,
            fmts={2: "0.000000"}, widths=[30, 18],
            title=f"{ENTITY} · 附件02 公司双12汇总指标",
            notes=["口径：加权率=Σ(率×权重)÷Σ权重；私域GMV占比=会员GMV÷12月GMV；"
                   "爆发系数=12月GMV÷(1-11月累计÷11)。"])
wb.save(os.path.join(ATT, "附件02_2026双12实际经营数据台账.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 假设修订申请台账（56 条输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "修订申请明细"
ah = ["修订单号", "假设编号", "假设域", "假设名称", "适用渠道", "适用品类", "影响月份",
      "原假设值", "单位", "双12实际值", "双12参照值", "实际偏差", "偏差率", "偏差原因",
      "修订值", "证据来源", "审批状态", "生效版本", "回溯标记", "申请部门", "申请日期", "备注"]
arows = []
for a in APPS:
    ch_name = CH_BY_CODE[a["ch"]][1] if a["ch"] != "ALL" else "全部渠道"
    ct_name = CAT_BY_CODE[a["cat"]][1] if a["cat"] != "ALL" else "全部品类"
    note = "新增假设（年度基线无对应条目）" if a["isnew"] else ("反向修订（偏差为正、修订为负）" if a["counter"] else "")
    if a["rtag"] == "boundary":
        note = (note + "；" if note else "") + "恰压线判例：偏差率恰=10%"
    arows.append([a["rid"], a["aid"], a["dom"], a["dom_name"] + "·" + a["name"].split("·")[-1]
                  if False else a["name"], ch_name, ct_name, a["month"],
                  float(a["orig"]), a["unit"],
                  ("—" if a["isnew"] else float(a["actual"])),
                  ("—" if a["isnew"] else float(a["ref"])),
                  ("—" if a["isnew"] else float(a["dev"])),
                  ("—" if a["isnew"] else float(a["dev_rate"])),
                  a["reason"], float(a["rev"]), a["evidence"], a["status"],
                  a["version"], a["retro"], a["dept"], a["app_date"].isoformat(), note])
write_table(ws, 1, ah, arows,
            fmts={8: NUM4_FMT, 10: "0.000000", 11: "0.000000", 12: "0.000000", 13: "0.000000",
                  15: NUM4_FMT, 21: DATE_FMT},
            widths=[10, 10, 9, 36, 10, 10, 10, 10, 7, 11, 11, 10, 10, 52, 10, 44, 9, 14, 9, 12, 12, 26],
            title=f"{ENTITY} · 附件03 假设修订申请台账（{N_APPS}条，2026-12-16~12-22申报）",
            notes=["口径：双12实际值=附件02同口径聚合值；双12参照值=附件01双12预算参照；"
                   "实际偏差=实际值-参照值；偏差率=偏差÷参照值；修订值为申请的2027Q1新假设值。",
                   "新增假设行（假设编号AS-NEW-*）年度基线无对应条目，原假设值按0处理、偏差字段以—表示。"])
ws2 = wb.create_sheet("字段口径")
fd = [
    ["修订单号", "渠道/品类/职能部门提交的修订申请单号，全局唯一"],
    ["假设编号", "对应附件01基线假设编号AS-###；新增假设为AS-NEW-##"],
    ["影响月份", "修订作用的月份：2027-01/02/03单月，2027Q1表示Q1三个月，其他为Q1外月份"],
    ["原假设值", "年度基线BL-2027-01中该假设的原值（新增假设为0）"],
    ["双12实际值", "按假设域观测指标口径对附件02聚合的双12实际值"],
    ["双12参照值", "附件01双12预算参照表同口径预算值"],
    ["实际偏差", "双12实际值-双12参照值（比率为小数差额）"],
    ["偏差率", "实际偏差÷双12参照值；|偏差率|≥10%判显著"],
    ["修订值", "申请修订后的2027Q1假设新值（维持原值的申请修订值=原假设值）"],
    ["审批状态", "已通过/待审批/已驳回；纳入增量包仅认已通过"],
    ["生效版本", "已通过修订的生效版本号；本次滚动修订版为FC-2027Q1-R1"],
    ["回溯标记", "是=需回溯修正已锁定月份预测，否=仅前瞻生效"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd, widths=[14, 110],
            title=f"{ENTITY} · 附件03 修订申请台账字段口径")
wb.save(os.path.join(ATT, "附件03_假设修订申请台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 2027Q1 基线GMV月度分解
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道品类月度分解"
q1h = ["渠道编码", "渠道", "品类编码", "品类", "2027-01基线GMV元", "2027-02基线GMV元",
       "2027-03基线GMV元", "Q1合计元"]
q1rows = []
for si in range(5):
    for ci in range(6):
        q1rows.append([CHANNELS[si][0], CHANNELS[si][1], CATS[ci][0], CATS[ci][1],
                       float(q1_cells[(si, ci, 0)]), float(q1_cells[(si, ci, 1)]),
                       float(q1_cells[(si, ci, 2)]), float(Q1_CELL_SUM[(si, ci)])])
write_table(ws, 1, q1h, q1rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[9, 10, 9, 12, 15, 15, 15, 15], bold_last=False,
            title=f"{ENTITY} · 附件04 2027Q1基线GMV月度分解（5渠道×6品类×3月=90格）",
            notes=["口径：Q1月度GMV=格年度基线×归一化月权重（渠道月度形状×品类季节因子）；"
                   "Q1合计行合计必须等于90格加总，渠道/品类/公司各层合计闭合。"])
ws2 = wb.create_sheet("渠道月度汇总")
mrows = []
for si in range(5):
    mrows.append([CHANNELS[si][0], CHANNELS[si][1],
                  float(Q1_CH_M[(si, 0)]), float(Q1_CH_M[(si, 1)]), float(Q1_CH_M[(si, 2)]),
                  float(q2(Q1_CH_M[(si, 0)] + Q1_CH_M[(si, 1)] + Q1_CH_M[(si, 2)]))])
mrows.append(["CO", "全公司", float(Q1_CO_M[0]), float(Q1_CO_M[1]), float(Q1_CO_M[2]), float(Q1_TOTAL)])
write_table(ws2, 1, ["渠道编码", "渠道", "2027-01基线GMV元", "2027-02基线GMV元",
                     "2027-03基线GMV元", "Q1合计元"], mrows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT},
            widths=[9, 10, 16, 16, 16, 16], bold_last=True,
            title=f"{ENTITY} · 附件04 渠道Q1月度GMV汇总")
ws3 = wb.create_sheet("品类月度汇总")
crows = []
for ci in range(6):
    crows.append([CATS[ci][0], CATS[ci][1],
                  float(Q1_CT_M[(ci, 0)]), float(Q1_CT_M[(ci, 1)]), float(Q1_CT_M[(ci, 2)]),
                  float(q2(Q1_CT_M[(ci, 0)] + Q1_CT_M[(ci, 1)] + Q1_CT_M[(ci, 2)]))])
crows.append(["CO", "全公司", float(Q1_CO_M[0]), float(Q1_CO_M[1]), float(Q1_CO_M[2]), float(Q1_TOTAL)])
write_table(ws3, 1, ["品类编码", "品类", "2027-01基线GMV元", "2027-02基线GMV元",
                     "2027-03基线GMV元", "Q1合计元"], crows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT},
            widths=[9, 12, 16, 16, 16, 16], bold_last=True,
            title=f"{ENTITY} · 附件04 品类Q1月度GMV汇总")
wb.save(os.path.join(ATT, "附件04_2027Q1基线GMV月度分解.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 假设修订与Q1影响测算规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "假设域字典"
dh = ["假设域代码", "假设名称", "单位", "适用范围", "双12观测指标口径", "影响测算模式", "传导系数/口径"]
drows = [
    ["G_CH", "渠道GMV增长率假设", "%", "渠道", "渠道12月GMV÷11月GMV-1（环比增速）", "growth", "影响GMV=基数×(修订-原值)÷(1+原值)"],
    ["G_CT", "品类GMV增长率假设", "%", "品类", "品类12月GMV÷11月GMV-1（环比增速）", "growth", "同G_CH"],
    ["R_COUPON", "券补贴费率假设", "%", "渠道", "Σ券补贴金额÷Σ12月GMV", "cost", "影响利润=-基数×(修订-原值)，不影响GMV"],
    ["R_AD", "广告费率假设", "%", "渠道", "Σ广告消耗÷Σ12月GMV", "cost", "同R_COUPON"],
    ["R_RETURN", "退货率假设", "%", "品类", "Σ(退货率×GMV)÷ΣGMV", "neg_rate", "影响GMV=-基数×(修订-原值)，毛利=GMV×品类毛利率"],
    ["R_OOS", "缺货率假设", "%", "品类", "Σ(缺货率×GMV)÷ΣGMV", "neg_rate", "同R_RETURN"],
    ["M_SHARE", "私域GMV渗透率假设", "%", "渠道", "Σ会员GMV÷Σ12月GMV", "mix_priv", "GMV影响=0（结构转移）；影响利润=基数×Δ×6pp私域溢价"],
    ["M_REBUY", "会员复购率假设", "%", "公司", "Σ(复购率×会员GMV)÷Σ会员GMV", "elastic", "影响GMV=基数×Δ×0.8"],
    ["T_GROW", "平台流量增长率假设", "%", "渠道", "Σ访客12月÷Σ访客11月-1", "elastic", "影响GMV=基数×Δ×0.6"],
    ["N_SHARE", "年货节GMV占比假设", "%", "渠道", "该渠道12月GMV÷全公司12月GMV", "mix_chan", "GMV影响=0（结构转移）；影响利润=基数×Δ×2pp渠道毛利差"],
    ["N_PEAK", "年货节峰值系数假设", "倍", "公司", "12月GMV÷(1-11月累计÷11)", "peak", "影响GMV=基数×(修订-原值)÷原值"],
    ["W_SKU", "春季上新SKU数假设", "个", "品类", "Σ上新SKU数（双12期间）", "sku", "影响GMV=ΔSKU数×120,000元/个（Q1月均产出口径）"],
    ["W_SHARE", "上新GMV占比假设", "%", "公司", "Σ上新GMV÷Σ12月GMV", "elastic", "影响GMV=基数×Δ×1.0"],
]
write_table(ws, 1, dh, drows, widths=[11, 22, 7, 8, 40, 10, 52],
            title=f"{ENTITY} · 附件05 假设域字典与观测/测算口径（13域）",
            notes=["口径：观测指标用于双12偏差复核；影响测算模式决定Q1影响GMV/利润公式；"
                   "growth/peak模式对原值为0的新增假设按修订值全额计影响。"])
ws2 = wb.create_sheet("纳入剔除规则")
rr = [
    ["纳入条件1", "审批状态=已通过（待审批、已驳回一律剔除）"],
    ["纳入条件2", "生效版本=FC-2027Q1-R1（R0历史版本、待定版本剔除）"],
    ["纳入条件3", "影响月份∈{2027-01,2027-02,2027-03,2027Q1}（Q2及以后剔除，转下期滚动包）"],
    ["纳入条件4", "修订值≠原假设值（复核维持原值的申请剔除，计入无实质变化）"],
    ["剔除原因优先级", "待审批→已驳回→生效版本不符→非2027Q1→无实质变化，逐级判定"],
    ["新增假设", "假设编号AS-NEW-*无年度基线对照，原假设值按0计，纳入判定同上"],
    ["恰压线", "偏差率恰=±10%按≥阈值判显著；金额/比率边界按闭区间处理"],
]
write_table(ws2, 1, ["规则", "口径"], rr, widths=[18, 110],
            title=f"{ENTITY} · 附件05 增量包纳入与剔除规则")
ws3 = wb.create_sheet("影响测算参数")
pr = [
    ["参数", "取值", "口径"],
    ["Q1基线GMV", "附件04渠道品类月度分解", "影响基数=适用渠道×适用品类×影响月份的基线GMV合计"],
    ["单SKU月产出", "120,000元/个", "W_SKU域影响GMV=ΔSKU数×120,000；按影响月数均摊到各月"],
    ["复购率传导系数", "0.8", "M_REBUY：影响GMV=基数×Δ×0.8"],
    ["流量传导系数", "0.6", "T_GROW：影响GMV=基数×Δ×0.6"],
    ["上新占比传导系数", "1.0", "W_SHARE：影响GMV=基数×Δ×1.0"],
    ["私域溢价系数", "6pp", "M_SHARE：影响利润=基数×Δ×0.06（GMV影响=0）"],
    ["渠道占比溢价系数", "2pp", "N_SHARE：影响利润=基数×Δ×0.02（GMV影响=0）"],
    ["品类毛利率", "附件05·品类毛利率表", "NP0.42/MK0.40/SJ0.46/XH0.44/FS0.45/YQ0.38；全部品类用公司毛利率0.42"],
    ["影响利润口径", "cost域=基数×(原值-修订值)", "R_COUPON/R_AD费用率上升→利润减少"],
]
write_table(ws3, 1, ["参数", "取值", "口径"], pr, widths=[18, 40, 80],
            title=f"{ENTITY} · 附件05 Q1影响测算参数")
ws4 = wb.create_sheet("版本与闭合")
vr = [
    ["基线版本", BL_VERSION, "滚动修订版本", RC_VERSION],
    ["版本对照", "增量包每行标注 基线版本→修订版本 变化", "回溯标记", "是=回溯修正已锁定月份，否=前瞻"],
    ["计数闭合", "申请总数=纳入数+剔除数（分原因合计）", "金额勾稽", "Q1影响GMV合计=分渠道=分品类=分域=分月"],
    ["基线闭合", "渠道×品类格合计=渠道合计=品类合计=公司合计", "月份闭合", "单月合计=Q1合计=格级合计"],
]
write_table(ws4, 1, ["项目", "内容", "项目", "内容"], vr, widths=[14, 60, 14, 60],
            title=f"{ENTITY} · 附件05 版本对照与闭合校验口径")
wb.save(os.path.join(ATT, "附件05_假设修订与Q1影响测算规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：2027Q1滚动预测假设增量包（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_ov = wb.active
ws_ov.title = "增量包总览"
ws_m = wb.create_sheet("双12实际指标底表")
ws_b = wb.create_sheet("基线GMV分解")
ws_x = wb.create_sheet("影响基数辅助")
ws_l = wb.create_sheet("申请与筛选台账")
ws_d = wb.create_sheet("假设增量明细")
ws_p = wb.create_sheet("Q1影响测算")
ws_c = wb.create_sheet("年度基线对照")
ws_r = wb.create_sheet("滚动修订报告")

INCL = _incl  # 34 条纳入
# 底表行列区间
M_FIRST, M_LAST = 4, 4 + len(SCOPES) - 1            # 4..15
B_FIRST, B_LAST = 4, 4 + len(CHANNELS) * len(CATS) * 3 - 1  # 4..93
X_FIRST = 4
# 影响基数辅助行：纳入应用按月展开
aux_rows = []   # (app, month_str)
for a in INCL:
    months = Q1_MONTHS if a["month"] == "2027Q1" else [a["month"]]
    for m in months:
        aux_rows.append((a, m))
X_LAST = X_FIRST + len(aux_rows) - 1               # 4..55
D_FIRST, D_LAST = 4, 4 + len(INCL) - 1             # 4..37
L_FIRST, L_LAST = 4, 4 + len(APPS) - 1             # 4..59

# ---- Sheet 双12实际指标底表 ----
for ccol, h in enumerate(["范围键", "范围类型", "范围名称"] + DOM_CODES, 1):
    put(ws_m, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_m.cell(row=1, column=1,
          value=f"{ENTITY} · 双12实际指标底表（12范围×13假设域观测指标）").font = TITLE_FONT
ws_m.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
for ri, (stype, code) in enumerate(SCOPES, M_FIRST):
    nm = (CH_BY_CODE[code][1] if stype == "CH"
          else (CAT_BY_CODE[code][1] if stype == "CT" else "全公司"))
    put(ws_m, ri, 1, SCOPE_KEY[(stype, code)])
    put(ws_m, ri, 2, {"CH": "渠道", "CT": "品类", "CO": "公司"}[stype])
    put(ws_m, ri, 3, nm)
    for dj, dom in enumerate(DOM_CODES, 4):
        v = ACTUAL[(stype, code, dom)]
        fmt = INT_FMT if DOMAINS[dom]["unit"] == "个" else (NUM4_FMT if DOMAINS[dom]["unit"] == "倍" else "0.000000")
        put(ws_m, ri, dj, float(v), fmt=fmt)
autowidth(ws_m, [10, 9, 12] + [13] * 13)
wrap_all(ws_m)
print("metric base sheet done")

# ---- Sheet 基线GMV分解 ----
for ccol, h in enumerate(["渠道编码", "渠道", "品类编码", "品类", "影响月份", "基线GMV元"], 1):
    put(ws_b, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_b.cell(row=1, column=1,
          value=f"{ENTITY} · 2027Q1基线GMV月度分解（5渠道×6品类×3月）").font = TITLE_FONT
ws_b.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
ri = B_FIRST
for si in range(5):
    for ci in range(6):
        for m in Q1_IDX:
            put(ws_b, ri, 1, CHANNELS[si][0])
            put(ws_b, ri, 2, CHANNELS[si][1])
            put(ws_b, ri, 3, CATS[ci][0])
            put(ws_b, ri, 4, CATS[ci][1])
            put(ws_b, ri, 5, Q1_MONTHS[m])
            put(ws_b, ri, 6, float(q1_cells[(si, ci, m)]), fmt=NUM2_FMT)
            ri += 1
assert ri - 1 == B_LAST
btr = B_LAST + 1
put(ws_b, btr, 1, "合计", bold=True)
put(ws_b, btr, 6, (f"=SUM(F{B_FIRST}:F{B_LAST})", Q1_TOTAL), fmt=NUM2_FMT, bold=True)
autowidth(ws_b, [9, 10, 9, 12, 11, 15])
wrap_all(ws_b)
print("gmv base sheet done")

# ---- Sheet Q1影响测算（先建参数区，供辅助表引用）----
ws_p.cell(row=1, column=1,
          value=f"{ENTITY} · 2027Q1滚动预测假设影响测算").font = TITLE_FONT
ws_p.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
put(ws_p, 3, 1, "公司毛利率")
put(ws_p, 3, 2, float(COMPANY_MARGIN), fmt="0.00%")
put(ws_p, 4, 4, "品类编码", bold=True, fill=HDR_FILL)
put(ws_p, 4, 5, "品类毛利率", bold=True, fill=HDR_FILL)
for i, c in enumerate(CATS):
    put(ws_p, 5 + i, 4, c[0])
    put(ws_p, 5 + i, 5, float(CAT_MARGIN[c[0]]), fmt="0.00%")
put(ws_p, 12, 1, "单SKU月产出（元/个）")
put(ws_p, 12, 2, float(SKU_Q1_OUTPUT), fmt=NUM2_FMT)
put(ws_p, 13, 1, "复购率传导系数")
put(ws_p, 13, 2, float(ELASTIC_REBUY), fmt="0.0")
put(ws_p, 14, 1, "流量传导系数")
put(ws_p, 14, 2, float(ELASTIC_TRAFFIC), fmt="0.0")
put(ws_p, 15, 1, "上新占比传导系数")
put(ws_p, 15, 2, float(ELASTIC_NEW), fmt="0.0")
put(ws_p, 16, 1, "私域溢价系数（pp→小数）")
put(ws_p, 16, 2, float(MIX_PRIVATE_PREMIUM), fmt="0.00%")
put(ws_p, 17, 1, "渠道占比溢价系数（pp→小数）")
put(ws_p, 17, 2, float(MIX_CHANNEL_PREMIUM), fmt="0.00%")
put(ws_p, 18, 1, "Q1基线GMV合计（元）")
put(ws_p, 18, 2, (f"=SUM(基线GMV分解!$F${B_FIRST}:$F${B_LAST})", Q1_TOTAL), fmt=NUM2_FMT)
print("params done")

# ---- Sheet 影响基数辅助 ----
for ccol, h in enumerate(["修订单号", "假设域", "适用渠道", "适用品类", "影响月份",
                          "基线GMV元", "原值", "修订值", "品类毛利率", "影响GMV元", "影响利润元", "月数"], 1):
    put(ws_x, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_x.cell(row=1, column=1, value=f"{ENTITY} · 影响基数辅助（纳入修订×影响月展开）").font = TITLE_FONT
ws_x.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
aux_calc = {}
for ri, (a, m) in enumerate(aux_rows, X_FIRST):
    put(ws_x, ri, 1, a["rid"])
    put(ws_x, ri, 2, a["dom"])
    put(ws_x, ri, 3, a["ch"])
    put(ws_x, ri, 4, a["cat"])
    put(ws_x, ri, 5, m)
    # 基线GMV：四种范围组合
    ch_, ct_ = a["ch"], a["cat"]
    F_rng = f"基线GMV分解!$F${B_FIRST}:$F${B_LAST}"
    if ch_ != "ALL" and ct_ != "ALL":
        f_base = (f"=SUMIFS({F_rng},基线GMV分解!$A${B_FIRST}:$A${B_LAST},$C{ri},"
                  f"基线GMV分解!$C${B_FIRST}:$C${B_LAST},$D{ri},"
                  f"基线GMV分解!$E${B_FIRST}:$E${B_LAST},$E{ri})")
    elif ch_ == "ALL" and ct_ != "ALL":
        f_base = (f"=SUMIFS({F_rng},基线GMV分解!$C${B_FIRST}:$C${B_LAST},$D{ri},"
                  f"基线GMV分解!$E${B_FIRST}:$E${B_LAST},$E{ri})")
    elif ch_ != "ALL" and ct_ == "ALL":
        f_base = (f"=SUMIFS({F_rng},基线GMV分解!$A${B_FIRST}:$A${B_LAST},$C{ri},"
                  f"基线GMV分解!$E${B_FIRST}:$E${B_LAST},$E{ri})")
    else:
        f_base = f"=SUMIFS({F_rng},基线GMV分解!$E${B_FIRST}:$E${B_LAST},$E{ri})"
    # 该月基线GMV缓存值
    mi = Q1_MONTHS.index(m)
    if ch_ != "ALL" and ct_ != "ALL":
        base_cache = q1_cells[(CH_CODES.index(ch_), CAT_CODES.index(ct_), mi)]
    elif ch_ == "ALL" and ct_ != "ALL":
        base_cache = Q1_CT_M[(CAT_CODES.index(ct_), mi)]
    elif ch_ != "ALL" and ct_ == "ALL":
        base_cache = Q1_CH_M[(CH_CODES.index(ch_), mi)]
    else:
        base_cache = Q1_CO_M[mi]
    put(ws_x, ri, 6, (f_base, base_cache), fmt=NUM2_FMT)
    put(ws_x, ri, 7, float(a["orig"]), fmt="0.000000")
    put(ws_x, ri, 8, float(a["rev"]), fmt="0.000000")
    # 毛利率：品类=ALL→公司毛利率，否则品类表
    f_mgn = (f"=IF($D{ri}=\"ALL\",Q1影响测算!$B$3,"
             f"INDEX(Q1影响测算!$E$5:$E$10,MATCH($D{ri},Q1影响测算!$D$5:$D$10,0)))")
    mgn_cache = COMPANY_MARGIN if a["cat"] == "ALL" else CAT_MARGIN[a["cat"]]
    put(ws_x, ri, 9, (f_mgn, float(mgn_cache)), fmt="0.00%")
    # 影响GMV/利润：按域模式生成公式
    mode = DOMAINS[a["dom"]]["mode"]
    nmon = 3 if a["month"] == "2027Q1" else 1
    if mode == "growth":
        f_g = f"=F{ri}*(H{ri}-G{ri})/(1+MAX(G{ri},0.000001))"
        f_p = f"=J{ri}*I{ri}"
    elif mode == "peak":
        f_g = f"=F{ri}*(H{ri}-G{ri})/MAX(G{ri},0.000001)"
        f_p = f"=J{ri}*I{ri}"
    elif mode == "neg_rate":
        f_g = f"=-F{ri}*(H{ri}-G{ri})"
        f_p = f"=J{ri}*I{ri}"
    elif mode == "cost":
        f_g = "=0"
        f_p = f"=F{ri}*(G{ri}-H{ri})"
    elif mode == "mix_priv":
        f_g = "=0"
        f_p = f"=F{ri}*(H{ri}-G{ri})*Q1影响测算!$B$16"
    elif mode == "mix_chan":
        f_g = "=0"
        f_p = f"=F{ri}*(H{ri}-G{ri})*Q1影响测算!$B$17"
    elif mode == "elastic":
        kcell = {"M_REBUY": "$B$13", "T_GROW": "$B$14", "W_SHARE": "$B$15"}[a["dom"]]
        f_g = f"=F{ri}*(H{ri}-G{ri})*Q1影响测算!{kcell}"
        f_p = f"=J{ri}*I{ri}"
    elif mode == "sku":
        f_g = f"=(H{ri}-G{ri})*Q1影响测算!$B$12/$L{ri}"
        f_p = f"=J{ri}*I{ri}"
    else:
        raise AssertionError(mode)
    # 计算缓存值（与 Python 口径一致）
    d = a["rev"] - a["orig"]
    if mode == "growth":
        g_cache = base_cache * d / (1 + max(a["orig"], D("0.000001")))
    elif mode == "peak":
        g_cache = base_cache * d / max(a["orig"], D("0.000001"))
    elif mode == "neg_rate":
        g_cache = -base_cache * d
    elif mode == "cost":
        g_cache = Decimal("0")
    elif mode in ("mix_priv", "mix_chan"):
        g_cache = Decimal("0")
    elif mode == "elastic":
        g_cache = base_cache * d * DOMAINS[a["dom"]]["k"]
    elif mode == "sku":
        g_cache = d * SKU_Q1_OUTPUT / nmon
    if mode == "growth" or mode == "peak" or mode == "neg_rate" or mode == "elastic" or mode == "sku":
        p_cache = g_cache * mgn_cache
    elif mode == "cost":
        p_cache = base_cache * (a["orig"] - a["rev"])
    elif mode == "mix_priv":
        p_cache = base_cache * d * MIX_PRIVATE_PREMIUM
    elif mode == "mix_chan":
        p_cache = base_cache * d * MIX_CHANNEL_PREMIUM
    put(ws_x, ri, 10, (f_g, float(q2(g_cache))), fmt=NUM2_FMT)
    put(ws_x, ri, 11, (f_p, float(q2(p_cache))), fmt=NUM2_FMT)
    put(ws_x, ri, 12, nmon, fmt=INT_FMT)
    aux_calc.setdefault(a["rid"], []).append((base_cache, q2(g_cache), q2(p_cache)))
autowidth(ws_x, [10, 9, 9, 9, 11, 14, 10, 10, 10, 13, 13, 7])
wrap_all(ws_x)
print("aux sheet done")

# ---- Sheet 申请与筛选台账（全部56条申请+判定公式）----
L_HEAD = ["修订单号", "假设编号", "假设域", "假设名称", "适用渠道", "适用品类", "影响月份",
          "原假设值", "单位", "底表键", "双12实际值", "双12参照值", "实际偏差", "偏差率",
          "偏差显著性", "偏差原因", "修订值", "证据来源", "审批状态", "生效版本",
          "回溯标记", "申请部门", "申请日期", "是否Q1", "纳入判定", "剔除原因"]
for ccol, h in enumerate(L_HEAD, 1):
    put(ws_l, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_l.cell(row=1, column=1,
          value=f"{ENTITY} · 假设修订申请与增量包筛选台账（{N_APPS}条）").font = TITLE_FONT
ws_l.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(L_HEAD))
for ri, a in enumerate(APPS, L_FIRST):
    ch_name = CH_BY_CODE[a["ch"]][1] if a["ch"] != "ALL" else "全部渠道"
    ct_name = CAT_BY_CODE[a["cat"]][1] if a["cat"] != "ALL" else "全部品类"
    isnew = "是" if a["isnew"] else "否"
    put(ws_l, ri, 1, a["rid"])
    put(ws_l, ri, 2, a["aid"])
    put(ws_l, ri, 3, a["dom"])
    put(ws_l, ri, 4, a["name"])
    put(ws_l, ri, 5, ch_name)
    put(ws_l, ri, 6, ct_name)
    put(ws_l, ri, 7, a["month"])
    put(ws_l, ri, 8, float(a["orig"]), fmt="0.000000")
    put(ws_l, ri, 9, a["unit"])
    put(ws_l, ri, 10, a["sk"])
    # K 双12实际值：INDEX/MATCH 底表（新增→"—"）
    f_act = (f'=IF(LEFT($B{ri},6)="AS-NEW","—",INDEX(双12实际指标底表!$D${M_FIRST}:$P${M_LAST},'
             f'MATCH($J{ri},双12实际指标底表!$A${M_FIRST}:$A${M_LAST},0),'
             f'MATCH($C{ri},双12实际指标底表!$D$3:$P$3,0)))')
    if a["isnew"]:
        put(ws_l, ri, 11, "—")
    else:
        put(ws_l, ri, 11, (f_act, float(a["actual"])),
            fmt=INT_FMT if DOMAINS[a["dom"]]["unit"] == "个" else ("0.0000" if DOMAINS[a["dom"]]["unit"] == "倍" else "0.000000"))
    put(ws_l, ri, 12, ("—" if a["isnew"] else float(a["ref"])),
        fmt="0.000000" if not a["isnew"] else None)
    put(ws_l, ri, 13, (f'=IF(LEFT($B{ri},6)="AS-NEW","—",$K{ri}-$L{ri})',
                       "—" if a["isnew"] else float(a["dev"])), fmt="0.000000")
    put(ws_l, ri, 14, (f'=IF(LEFT($B{ri},6)="AS-NEW","—",$M{ri}/$L{ri})',
                       "—" if a["isnew"] else float(a["dev_rate"])), fmt="0.000000")
    put(ws_l, ri, 15, (f'=IF(LEFT($B{ri},6)="AS-NEW","—",IF(ABS($N{ri})>=0.1,"显著","轻微"))',
                       "—" if a["isnew"] else ("显著" if abs(a["dev_rate"]) >= DEV_SIGNIFICANT else "轻微")))
    put(ws_l, ri, 16, a["reason"])
    put(ws_l, ri, 17, float(a["rev"]), fmt="0.000000")
    put(ws_l, ri, 18, a["evidence"])
    put(ws_l, ri, 19, a["status"])
    put(ws_l, ri, 20, a["version"])
    put(ws_l, ri, 21, a["retro"])
    put(ws_l, ri, 22, a["dept"])
    put(ws_l, ri, 23, a["app_date"].isoformat(), fmt=DATE_FMT)
    q1f = f'=IF(OR($G{ri}="2027-01",$G{ri}="2027-02",$G{ri}="2027-03",$G{ri}="2027Q1"),1,0)'
    q1c = 1 if (a["month"] in Q1_MONTHS + ["2027Q1"]) else 0
    put(ws_l, ri, 24, (q1f, q1c), fmt=INT_FMT)
    verdict = _verdict(a)
    ycache = "纳入" if verdict == "纳入" else "剔除"
    f_y = (f'=IF($S{ri}="待审批","剔除",IF($S{ri}="已驳回","剔除",'
           f'IF($T{ri}<>"{RC_VERSION}","剔除",IF($X{ri}=0,"剔除",'
           f'IF($Q{ri}<>$H{ri},"纳入","剔除")))))')
    put(ws_l, ri, 25, (f_y, ycache))
    reason_map = {"纳入": "—", "剔除-待审批": "待审批", "剔除-已驳回": "已驳回",
                  "剔除-生效版本不符": "生效版本不符", "剔除-非2027Q1": "非2027Q1",
                  "剔除-无实质变化": "无实质变化"}
    zcache = reason_map[verdict]
    f_z = (f'=IF($Y{ri}="纳入","—",IF($S{ri}="待审批","待审批",'
           f'IF($S{ri}="已驳回","已驳回",IF($T{ri}<>"{RC_VERSION}","生效版本不符",'
           f'IF($X{ri}=0,"非2027Q1","无实质变化")))))')
    put(ws_l, ri, 26, (f_z, zcache))
autowidth(ws_l, [10, 10, 8, 32, 9, 9, 10, 10, 7, 9, 10, 10, 10, 9, 9, 46, 9, 40, 9, 14, 9, 11, 11, 8, 9, 13])
wrap_all(ws_l)
print("ledger sheet done")

# ---- Sheet 假设增量明细（34条纳入）----
def _app_month_bases(a):
    return [t[0] for t in aux_calc[a["rid"]]]


def _app_impact_vals(a):
    rows = aux_calc[a["rid"]]
    return [t[1] for t in rows], [t[2] for t in rows]


D_HEAD = ["修订单号", "假设编号", "假设域", "假设名称", "适用渠道", "适用品类", "影响月份",
          "原假设值", "单位", "修订值", "Δ值", "双12实际值", "双12参照值", "实际偏差",
          "偏差率", "偏差原因", "证据来源", "审批状态", "生效版本", "回溯标记",
          "影响基数元", "影响GMV元", "影响利润元", "偏差显著性"]
for ccol, h in enumerate(D_HEAD, 1):
    put(ws_d, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_d.cell(row=1, column=1,
          value=f"{ENTITY} · 2027Q1滚动预测假设增量明细（{len(INCL)}条）").font = TITLE_FONT
ws_d.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(D_HEAD))
for ri, a in enumerate(INCL, D_FIRST):
    ch_name = CH_BY_CODE[a["ch"]][1] if a["ch"] != "ALL" else "全部渠道"
    ct_name = CAT_BY_CODE[a["cat"]][1] if a["cat"] != "ALL" else "全部品类"
    put(ws_d, ri, 1, a["rid"])
    put(ws_d, ri, 2, a["aid"])
    put(ws_d, ri, 3, a["dom"])
    put(ws_d, ri, 4, a["name"])
    put(ws_d, ri, 5, ch_name)
    put(ws_d, ri, 6, ct_name)
    put(ws_d, ri, 7, a["month"])
    put(ws_d, ri, 8, float(a["orig"]), fmt="0.000000")
    put(ws_d, ri, 9, a["unit"])
    put(ws_d, ri, 10, float(a["rev"]), fmt="0.000000")
    put(ws_d, ri, 11, (f"=J{ri}-H{ri}", float(a["rev"] - a["orig"])), fmt="0.000000")
    put(ws_d, ri, 12, ("—" if a["isnew"] else float(a["actual"])),
        fmt="0.000000" if not a["isnew"] else None)
    put(ws_d, ri, 13, ("—" if a["isnew"] else float(a["ref"])),
        fmt="0.000000" if not a["isnew"] else None)
    put(ws_d, ri, 14, (f'=IF(OR(L{ri}="—",M{ri}="—"),"—",L{ri}-M{ri})',
                       "—" if a["isnew"] else float(a["dev"])), fmt="0.000000")
    put(ws_d, ri, 15, (f'=IF(OR(L{ri}="—",M{ri}="—"),"—",N{ri}/M{ri})',
                       "—" if a["isnew"] else float(a["dev_rate"])), fmt="0.000000")
    put(ws_d, ri, 16, a["reason"])
    put(ws_d, ri, 17, a["evidence"])
    put(ws_d, ri, 18, a["status"])
    put(ws_d, ri, 19, a["version"])
    put(ws_d, ri, 20, a["retro"])
    put(ws_d, ri, 21, (f"=SUMIF(影响基数辅助!$A${X_FIRST}:$A${X_LAST},$A{ri},"
                       f"影响基数辅助!$F${X_FIRST}:$F${X_LAST})",
                       float(q2(sum(_app_month_bases(a))))), fmt=NUM2_FMT)
    put(ws_d, ri, 22, (f"=SUMIF(影响基数辅助!$A${X_FIRST}:$A${X_LAST},$A{ri},"
                       f"影响基数辅助!$J${X_FIRST}:$J${X_LAST})",
                       float(q2(sum(_app_impact_vals(a)[0])))), fmt=NUM2_FMT)
    put(ws_d, ri, 23, (f"=SUMIF(影响基数辅助!$A${X_FIRST}:$A${X_LAST},$A{ri},"
                       f"影响基数辅助!$K${X_FIRST}:$K${X_LAST})",
                       float(q2(sum(_app_impact_vals(a)[1])))), fmt=NUM2_FMT)
    put(ws_d, ri, 24, (f'=IF(LEFT($B{ri},6)="AS-NEW","—",IF(ABS($O{ri})>=0.1,"显著","轻微"))',
                       "—" if a["isnew"] else ("显著" if abs(a["dev_rate"]) >= DEV_SIGNIFICANT else "轻微")))
autowidth(ws_d, [10, 10, 8, 30, 9, 9, 10, 10, 7, 10, 9, 10, 10, 10, 9, 44, 38, 9, 14, 9, 13, 13, 13, 10])
wrap_all(ws_d)
print("detail sheet done")

# ---- Q1影响测算 汇总块 ----
def _agg_block(ws, start_row, title, items, crit_col):
    """items: [(criteria_value, label, cache_g, cache_p)]；crit_col=假设增量明细列字母。"""
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=11)
    for ccol, h in enumerate(["维度键", "名称", "影响GMV元", "影响利润元", "占Q1基线GMV比重"], 1):
        put(ws, start_row + 1, ccol, h, bold=True, fill=HDR_FILL)
    rr = start_row + 2
    for crit, nm, cg, cp in items:
        put(ws, rr, 1, crit)
        put(ws, rr, 2, nm)
        put(ws, rr, 3, (f'=SUMIFS(假设增量明细!$V${D_FIRST}:$V${D_LAST},'
                        f'假设增量明细!${crit_col}${D_FIRST}:假设增量明细!${crit_col}${D_LAST},"{crit}")',
                        cg), fmt=NUM2_FMT)
        put(ws, rr, 4, (f'=SUMIFS(假设增量明细!$W${D_FIRST}:$W${D_LAST},'
                        f'假设增量明细!${crit_col}${D_FIRST}:假设增量明细!${crit_col}${D_LAST},"{crit}")',
                        cp), fmt=NUM2_FMT)
        put(ws, rr, 5, (f"=IF($B$18>0,C{rr}/$B$18,0)", float(q6(D(cg) / Q1_TOTAL))), fmt="0.000000")
        rr += 1
    tr = rr
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, "—", bold=True)
    put(ws, tr, 3, (f"=SUM(C{start_row+2}:C{tr-1})", float(q2(sum(D(x[2]) for x in items)))), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 4, (f"=SUM(D{start_row+2}:D{tr-1})", float(q2(sum(D(x[3]) for x in items)))), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 5, (f"=IF($B$18>0,C{tr}/$B$18,0)", float(q6(D(sum(D(x[2]) for x in items)) / Q1_TOTAL))), fmt="0.000000", bold=True)
    return tr


# 渠道块：criteria=适用渠道名称（detail E 列存名称）
ch_items = [(CH_BY_CODE[c[0]][1], CH_BY_CODE[c[0]][1], None, None) for c in CHANNELS]
app_ch_g = defaultdict(lambda: Decimal("0")); app_ch_p = defaultdict(lambda: Decimal("0"))
for a in INCL:
    if a["ch"] == "ALL":
        continue
    for (_, g, p) in aux_calc[a["rid"]]:
        app_ch_g[a["ch"]] += g
        app_ch_p[a["ch"]] += p
for i, c in enumerate(CHANNELS):
    code = c[0]
    ch_items[i] = (CH_BY_CODE[code][1], CH_BY_CODE[code][1],
                   float(q2(app_ch_g[code])), float(q2(app_ch_p[code])))
all_g = sum(g for a in INCL if a["ch"] == "ALL" for (_, g, _) in aux_calc[a["rid"]])
all_p = sum(p for a in INCL if a["ch"] == "ALL" for (_, _, p) in aux_calc[a["rid"]])
ch_items.append(("全部渠道", "公司级假设（全部渠道）", float(q2(all_g)), float(q2(all_p))))
ch_tr = _agg_block(ws_p, 20, "按渠道汇总（影响GMV/利润）", ch_items, "E")

# 品类块
ct_items = [(CAT_BY_CODE[c[0]][1], CAT_BY_CODE[c[0]][1], None, None) for c in CATS]
app_ct_g = defaultdict(lambda: Decimal("0")); app_ct_p = defaultdict(lambda: Decimal("0"))
for a in INCL:
    if a["cat"] == "ALL":
        continue
    for (_, g, p) in aux_calc[a["rid"]]:
        app_ct_g[a["cat"]] += g
        app_ct_p[a["cat"]] += p
for i, c in enumerate(CATS):
    code = c[0]
    ct_items[i] = (CAT_BY_CODE[code][1], CAT_BY_CODE[code][1],
                   float(q2(app_ct_g[code])), float(q2(app_ct_p[code])))
allg_ct = sum(g for a in INCL if a["cat"] == "ALL" for (_, g, _) in aux_calc[a["rid"]])
allp_ct = sum(p for a in INCL if a["cat"] == "ALL" for (_, _, p) in aux_calc[a["rid"]])
ct_items.append(("全部品类", "公司级假设（全部品类）", float(q2(allg_ct)), float(q2(allp_ct))))
ct_tr = _agg_block(ws_p, ch_tr + 2, "按品类汇总（影响GMV/利润）", ct_items, "F")

# 域块
dom_g = defaultdict(lambda: Decimal("0")); dom_p = defaultdict(lambda: Decimal("0"))
for a in INCL:
    for (_, g, p) in aux_calc[a["rid"]]:
        dom_g[a["dom"]] += g
        dom_p[a["dom"]] += p
dom_items = [(d, DOMAINS[d]["name"], float(q2(dom_g[d])), float(q2(dom_p[d]))) for d in DOM_CODES]
dom_tr = _agg_block(ws_p, ct_tr + 2, "按假设域汇总（影响GMV/利润）", dom_items, "C")

# 月份块：从 aux_calc 按月份聚合
mon_g = {m: Decimal("0") for m in Q1_MONTHS}
mon_p = {m: Decimal("0") for m in Q1_MONTHS}
rid_months = {}
for a, m in aux_rows:
    rid_months.setdefault(a["rid"], []).append(m)
for a in INCL:
    ms = rid_months[a["rid"]]
    for m, (_, g, p) in zip(ms, aux_calc[a["rid"]]):
        mon_g[m] += g
        mon_p[m] += p
mon_block = [(m, m, float(q2(mon_g[m])), float(q2(mon_p[m]))) for m in Q1_MONTHS]
# 月份块单独写（criteria 在辅助表 E 列）
mon_start = dom_tr + 2
ws_p.cell(row=mon_start, column=1, value="按影响月份汇总（影响GMV/利润）").font = Font(bold=True, size=11)
for ccol, h in enumerate(["影响月份", "名称", "影响GMV元", "影响利润元", "占Q1基线GMV比重"], 1):
    put(ws_p, mon_start + 1, ccol, h, bold=True, fill=HDR_FILL)
for i, (m, nm, cg, cp) in enumerate(mon_block):
    rr = mon_start + 2 + i
    put(ws_p, rr, 1, m)
    put(ws_p, rr, 2, nm)
    put(ws_p, rr, 3, (f'=SUMIFS(影响基数辅助!$J${X_FIRST}:$J${X_LAST},影响基数辅助!$E${X_FIRST}:$E${X_LAST},"{m}")', cg), fmt=NUM2_FMT)
    put(ws_p, rr, 4, (f'=SUMIFS(影响基数辅助!$K${X_FIRST}:$K${X_LAST},影响基数辅助!$E${X_FIRST}:$E${X_LAST},"{m}")', cp), fmt=NUM2_FMT)
    put(ws_p, rr, 5, (f"=IF($B$18>0,C{rr}/$B$18,0)", float(q6(D(cg) / Q1_TOTAL))), fmt="0.000000")
mon_tr = mon_start + 2 + len(mon_block)
put(ws_p, mon_tr, 1, "合计", bold=True)
put(ws_p, mon_tr, 3, (f"=SUM(C{mon_start+2}:C{mon_tr-1})", float(q2(sum(D(x[2]) for x in mon_block)))), fmt=NUM2_FMT, bold=True)
put(ws_p, mon_tr, 4, (f"=SUM(D{mon_start+2}:D{mon_tr-1})", float(q2(sum(D(x[3]) for x in mon_block)))), fmt=NUM2_FMT, bold=True)
put(ws_p, mon_tr, 5, (f"=IF($B$18>0,C{mon_tr}/$B$18,0)", float(q6(D(sum(D(x[2]) for x in mon_block)) / Q1_TOTAL))), fmt="0.000000", bold=True)
autowidth(ws_p, [16, 20, 15, 15, 16, 14, 14, 14])
wrap_all(ws_p)
print("impact sheet done")

# ---- Sheet 年度基线对照（34条纳入，逐条基线→修订）----
ws_c.cell(row=1, column=1,
          value=f"{ENTITY} · 2027Q1滚动预测假设增量 · 年度基线版本对照").font = TITLE_FONT
ws_c.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
C_HEAD = ["修订单号", "假设编号", "假设域", "假设名称", "适用渠道", "适用品类", "影响月份",
          "基线版本", "原假设值", "修订版本", "修订值", "绝对变动", "相对变动",
          "回溯标记", "生效日期"]
for ccol, h in enumerate(C_HEAD, 1):
    put(ws_c, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, a in enumerate(INCL, 4):
    ch_name = CH_BY_CODE[a["ch"]][1] if a["ch"] != "ALL" else "全部渠道"
    ct_name = CAT_BY_CODE[a["cat"]][1] if a["cat"] != "ALL" else "全部品类"
    put(ws_c, ri, 1, a["rid"])
    put(ws_c, ri, 2, a["aid"])
    put(ws_c, ri, 3, a["dom"])
    put(ws_c, ri, 4, a["name"])
    put(ws_c, ri, 5, ch_name)
    put(ws_c, ri, 6, ct_name)
    put(ws_c, ri, 7, a["month"])
    put(ws_c, ri, 8, BL_VERSION)
    put(ws_c, ri, 9, float(a["orig"]), fmt="0.000000")
    put(ws_c, ri, 10, RC_VERSION)
    put(ws_c, ri, 11, float(a["rev"]), fmt="0.000000")
    put(ws_c, ri, 12, (f"=K{ri}-I{ri}", float(a["rev"] - a["orig"])), fmt="0.000000")
    put(ws_c, ri, 13, (f"=IF(MAX(ABS(I{ri}),0.000001)>0,M{ri}/I{ri},0)",
                       float(q6((a["rev"] - a["orig"]) / a["orig"])) if a["orig"] != 0 else 0.0),
        fmt="0.000000")
    put(ws_c, ri, 14, a["retro"])
    put(ws_c, ri, 15, RC_EFFECT.isoformat(), fmt=DATE_FMT)
c_last = 3 + len(INCL)
ctr = c_last + 1
put(ws_c, ctr, 1, "合计", bold=True)
put(ws_c, ctr, 12, (f"=SUM(L4:L{c_last})", float(q2(sum(a["rev"] - a["orig"] for a in INCL)))), fmt="0.000000", bold=True)
put(ws_c, ctr, 13, (f"=IF(MAX(ABS(I4),0.000001)>0,L{ctr}/I4,0)", 0.0), fmt="0.000000", bold=True)
autowidth(ws_c, [10, 10, 8, 30, 9, 9, 10, 12, 10, 14, 10, 10, 10, 9, 11])
wrap_all(ws_c)
print("baseline compare sheet done")

# ---- Sheet 滚动修订报告 ----
ws_r.cell(row=1, column=1,
          value=f"{ENTITY} · 2027Q1滚动预测假设修订报告（双12后）").font = TITLE_FONT
ws_r.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
TOT_G_ALL = q2(sum(g for rows in aux_calc.values() for (_, g, _) in rows))
TOT_P_ALL = q2(sum(p for rows in aux_calc.values() for (_, _, p) in rows))
report_lines = [
    ("一、修订背景", True),
    (f"2026年双12（{D12_START.isoformat()}~{D12_END.isoformat()}）实际经营数据已于{DATA_CUTOFF.isoformat()}归集完毕。"
     f"本次滚动修订以年度基线版本{BL_VERSION}（{BL_EFFECT.isoformat()}生效）为对照基准，"
     f"仅针对2027Q1（2027-01~2027-03）滚动预测窗口内的假设做增量修订，"
     f"输出修订版本{RC_VERSION}（{RC_EFFECT.isoformat()}生效）。2027Q2及以后月份的修订申请转入下期滚动包，本包不予纳入。", False),
    ("二、双12实际 vs 预算偏差概览", True),
    (f"双12期间全公司12月GMV {float(_gmv12_t):,.2f}元，11月GMV {float(_gmv11_t):,.2f}元，"
     f"1-11月累计 {float(_ytd11_t):,.2f}元；爆发系数（12月GMV÷月均基数）与年货节峰值假设出现显著偏差。"
     f"{N_APPS}条修订申请中，{_sig}条双12偏差率达到显著阈值（|偏差率|≥10%），"
     f"按纳入规则（已通过∩{RC_VERSION}∩2027Q1∩修订值≠原值）最终纳入{len(INCL)}条、剔除{N_APPS-len(INCL)}条。", False),
    ("三、纳入与剔除明细", True),
    (f"纳入{len(INCL)}条：覆盖渠道增长、品类增长、券补贴、广告、退货、缺货、私域渗透、会员复购、"
     f"平台流量、年货节占比、峰值系数、春季上新SKU与上新占比共13个假设域；"
     f"其中新增专项假设{_new_incl}条（AS-NEW-*，年度基线无对应条目，原假设值按0处理）；"
     f"回溯标记=是的修订{_retro_incl}条，需回溯修正已锁定月份预测。", False),
    (f"剔除{N_APPS-len(INCL)}条，按原因分布：待审批{_vc['剔除-待审批']}条、已驳回{_vc['剔除-已驳回']}条、"
     f"生效版本不符{_vc['剔除-生效版本不符']}条（历史版本{BL_VERSION.replace('BL','FC').replace('-2027','-2027Q1')[:-2]}R0）、"
     f"非2027Q1{_vc['剔除-非2027Q1']}条、无实质变化{_vc['剔除-无实质变化']}条。", False),
    ("四、Q1影响测算结果", True),
    (f"纳入修订对2027Q1基线GMV的合计影响为 {float(TOT_G_ALL):,.2f}元"
     f"（占Q1基线GMV {float(Q1_TOTAL):,.2f}元的 {float(q6(TOT_G_ALL / Q1_TOTAL))*100:.4f}%），"
     f"对Q1毛利的合计影响为 {float(TOT_P_ALL):,.2f}元。"
     f"影响按渠道、品类、假设域、影响月份四个维度交叉汇总，见「Q1影响测算」表；"
     f"分渠道/品类/域/月份各层合计与总计闭合。", False),
    ("五、版本对照与口径声明", True),
    (f"本增量包每条修订均标注 基线版本{BL_VERSION}→修订版本{RC_VERSION} 的变化；"
     f"原假设值一律取自附件01年度基线总账，双12实际值与参照值取自附件01参照表与附件02台账同口径聚合；"
     f"金额精度Decimal+ROUND_HALF_UP（2位小数），比率6位小数；"
     f"本包为滚动修订增量，不重建全年基线，与T2年度基线首轮汇总场景区隔。", False),
]
rrow = 3
for txt, is_head in report_lines:
    c = ws_r.cell(row=rrow, column=1, value=txt)
    c.font = Font(bold=True, size=11, color="1F4E78") if is_head else Font(size=10)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws_r.merge_cells(start_row=rrow, start_column=1, end_row=rrow, end_column=2)
    ws_r.row_dimensions[rrow].height = 30 if is_head else 60
    rrow += 1
ws_r.column_dimensions["A"].width = 110
print("report sheet done")

# ---- Sheet 增量包总览（先放最后，汇总引用）----
ws_ov.cell(row=1, column=1,
           value=f"{ENTITY} · 2027Q1滚动预测假设增量包 · 总览").font = TITLE_FONT
ws_ov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws_ov, 3, 1, "项目", bold=True, fill=HDR_FILL)
put(ws_ov, 3, 2, "数值", bold=True, fill=HDR_FILL)
put(ws_ov, 3, 3, "口径/说明", bold=True, fill=HDR_FILL)
# ov_rows: (key, value, fmt, note)；value 可为 (公式,缓存) 元组或纯文本/数值
_INT_KEYS = {"修订申请总数", "纳入增量条数", "剔除条数", "剔除-待审批", "剔除-已驳回",
             "剔除-生效版本不符", "剔除-非2027Q1", "剔除-无实质变化", "显著偏差申请数",
             "新增假设数", "回溯修订数"}
ov_rows = [
    ("年度基线版本", BL_VERSION, None, "附件01·BL-2027-01（2026-11-20生效）"),
    ("滚动修订版本", RC_VERSION, None, "本包输出版本（2027-01-01生效）"),
    ("修订窗口", "2027Q1", None, "2027-01~2027-03；Q2及以后转下期滚动包"),
    ("修订申请总数", (f"=COUNTA(申请与筛选台账!$A${L_FIRST}:$A${L_LAST})", N_APPS), INT_FMT,
     "附件03修订申请台账全量"),
    ("纳入增量条数", (f'=COUNTIF(申请与筛选台账!$Y${L_FIRST}:$Y${L_LAST},"纳入")', len(INCL)), INT_FMT,
     "已通过∩R1∩Q1∩修订值≠原值"),
    ("剔除条数", (f'=COUNTIF(申请与筛选台账!$Y${L_FIRST}:$Y${L_LAST},"剔除")', N_APPS - len(INCL)), INT_FMT,
     "待审批/已驳回/版本不符/非Q1/无实质变化"),
    ("剔除-待审批", (f'=COUNTIF(申请与筛选台账!$Z${L_FIRST}:$Z${L_LAST},"待审批")', _vc["剔除-待审批"]), INT_FMT, "—"),
    ("剔除-已驳回", (f'=COUNTIF(申请与筛选台账!$Z${L_FIRST}:$Z${L_LAST},"已驳回")', _vc["剔除-已驳回"]), INT_FMT, "—"),
    ("剔除-生效版本不符", (f'=COUNTIF(申请与筛选台账!$Z${L_FIRST}:$Z${L_LAST},"生效版本不符")', _vc["剔除-生效版本不符"]), INT_FMT, "—"),
    ("剔除-非2027Q1", (f'=COUNTIF(申请与筛选台账!$Z${L_FIRST}:$Z${L_LAST},"非2027Q1")', _vc["剔除-非2027Q1"]), INT_FMT, "—"),
    ("剔除-无实质变化", (f'=COUNTIF(申请与筛选台账!$Z${L_FIRST}:$Z${L_LAST},"无实质变化")', _vc["剔除-无实质变化"]), INT_FMT, "—"),
    ("显著偏差申请数", (f'=COUNTIF(申请与筛选台账!$O${L_FIRST}:$O${L_LAST},"显著")', _sig), INT_FMT,
     "|偏差率|≥10%（恰=10%判显著）"),
    ("新增假设数", (f'=COUNTIF(假设增量明细!$B${D_FIRST}:$B${D_LAST},"AS-NEW*")', _new_incl), INT_FMT,
     "年度基线无对应条目，原假设值按0"),
    ("回溯修订数", (f'=COUNTIF(假设增量明细!$T${D_FIRST}:$T${D_LAST},"是")', _retro_incl), INT_FMT,
     "需回溯修正已锁定月份预测"),
    ("2027Q1基线GMV合计（元）", (f"=SUM(基线GMV分解!$F${B_FIRST}:$F${B_LAST})", Q1_TOTAL), NUM2_FMT,
     "5渠道×6品类×3月=90格加总"),
    ("Q1影响GMV合计（元）", (f"=SUM(假设增量明细!$V${D_FIRST}:$V${D_LAST})", TOT_G_ALL), NUM2_FMT,
     "纳入修订对Q1基线GMV净影响"),
    ("Q1影响利润合计（元）", (f"=SUM(假设增量明细!$W${D_FIRST}:$W${D_LAST})", TOT_P_ALL), NUM2_FMT,
     "按品类毛利率/费用率/溢价口径折算"),
    ("影响GMV占Q1基线比重", ("=SHARE_PH", float(q6(TOT_G_ALL / Q1_TOTAL))), "0.000000",
     "影响GMV÷Q1基线GMV"),
]
for i, (k, v, fmt, note) in enumerate(ov_rows):
    rr = 4 + i
    put(ws_ov, rr, 1, k)
    put(ws_ov, rr, 2, v, fmt=fmt)
    put(ws_ov, rr, 3, note)
# 占比行公式：基线GMV=ov_rows[14]→row18，影响GMV=ov_rows[15]→row19，占比=ov_rows[17]→row21
share_row = 4 + 17
base_row = 4 + 14
gmv_row = 4 + 15
assert ov_rows[14][0] == "2027Q1基线GMV合计（元）" and ov_rows[15][0] == "Q1影响GMV合计（元）"
ws_ov.cell(row=share_row, column=2).value = f"=IF(B{base_row}>0,B{gmv_row}/B{base_row},0)"
autowidth(ws_ov, [26, 20, 60])
wrap_all(ws_ov)
print("overview sheet done")

# ============================================================
# 十三、保存交付物 + OOXML 缓存注入 + 语义复核
# ============================================================
DELIV = os.path.join(DEL, "棉朵BloomBaby_2027Q1滚动预测假设增量包.xlsx")
expected = save_with_cache(wb, DELIV)
errs = verify_formula_cache(DELIV, expected)
assert not errs, errs[:10]
print("deliverable saved & cache verified, formulas:", len(expected))

# 语义复核：数据口径重算比对
def close(a, b, tol=0.02):
    return abs(float(a) - float(b)) <= tol

wbv = openpyxl.load_workbook(DELIV, data_only=True)
ws_v = wbv["假设增量明细"]
detail_gmv = sum(ws_v.cell(row=r, column=22).value or 0 for r in range(D_FIRST, D_LAST + 1))
detail_prf = sum(ws_v.cell(row=r, column=23).value or 0 for r in range(D_FIRST, D_LAST + 1))
assert close(detail_gmv, TOT_G_ALL), (detail_gmv, TOT_G_ALL)
assert close(detail_prf, TOT_P_ALL), (detail_prf, TOT_P_ALL)
# 台账判定分布
ws_l2 = wbv["申请与筛选台账"]
verd = {}
for r in range(L_FIRST, L_LAST + 1):
    verd[ws_l2.cell(row=r, column=25).value] = verd.get(ws_l2.cell(row=r, column=25).value, 0) + 1
assert verd.get("纳入") == 34 and verd.get("剔除") == 22, verd
# 渠道/品类/域/月份闭合
ws_p2 = wbv["Q1影响测算"]
# 找合计行：按渠道块在 row 20 起
ch_total_row = None
for r in range(20, 40):
    if ws_p2.cell(row=r, column=1).value == "合计":
        ch_total_row = r
        break
assert ch_total_row is not None
assert close(ws_p2.cell(row=ch_total_row, column=3).value, TOT_G_ALL, 0.05)
assert close(ws_p2.cell(row=ch_total_row, column=4).value, TOT_P_ALL, 0.05)
# 月份合计闭合
mon_total = None
for r in range(50, 75):
    if ws_p2.cell(row=r, column=1).value == "合计" and ws_p2.cell(row=r - 1, column=1).value in Q1_MONTHS:
        mon_total = r
# 兜底：找最后一个合计
cands = [r for r in range(50, 80) if ws_p2.cell(row=r, column=1).value == "合计"]
mon_total = cands[-1] if cands else None
assert mon_total and close(ws_p2.cell(row=mon_total, column=3).value, TOT_G_ALL, 0.05), mon_total
# 基线GMV分解合计=Q1_TOTAL
ws_b2 = wbv["基线GMV分解"]
assert close(ws_b2.cell(row=B_LAST + 1, column=6).value, Q1_TOTAL, 0.05)
print("semantic recheck passed")

# ============================================================
# 十四、stats.json + 禁词扫描
# ============================================================
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
banned_hits = []
for fn in os.listdir(ATT) + os.listdir(DEL):
    p = os.path.join(ATT if fn in os.listdir(ATT) else DEL, fn)
    if not fn.endswith(".xlsx"):
        continue
    with zipfile.ZipFile(p) as z:
        for name in z.namelist():
            if name.endswith(".xml"):
                data = z.read(name).decode("utf-8", "ignore")
                for w in BANNED:
                    if w in data:
                        banned_hits.append((fn, name, w))
assert not banned_hits, banned_hits

stats = {
    "tid": TID,
    "entity": ENTITY,
    "baseline_version": BL_VERSION,
    "rolling_version": RC_VERSION,
    "n_apps": N_APPS,
    "n_included": len(INCL),
    "n_excluded": N_APPS - len(INCL),
    "verdict_counts": dict(_vc),
    "significant_apps": _sig,
    "retro_included": _retro_incl,
    "new_included": _new_incl,
    "q1_baseline_gmv": float(Q1_TOTAL),
    "q1_impact_gmv": float(TOT_G_ALL),
    "q1_impact_profit": float(TOT_P_ALL),
    "impact_gmv_share": float(q6(TOT_G_ALL / Q1_TOTAL)),
    "company_2027_gmv": float(CO2027),
    "q1_share_of_annual": float(Q1_SHARE),
    "double12_gmv_dec": float(_gmv12_t),
    "double12_gmv_nov": float(_gmv11_t),
    "double12_ytd11": float(_ytd11_t),
    "deliverable": os.path.basename(DELIV),
    "formula_cells": len(expected),
    "banned_hits": banned_hits,
    "assertions": {
        "apps_total_56": N_APPS == 56,
        "included_34": len(INCL) == 34,
        "excluded_22": N_APPS - len(INCL) == 22,
        "verdict_sum": sum(_vc.values()) == N_APPS,
        "channel_close": q2(sum(CH2027.values())) == CO2027,
        "cat_close": q2(sum(CT2027.values())) == CO2027,
        "q1_close": q2(sum(Q1_CH_M.values())) == Q1_TOTAL == q2(sum(Q1_CT_M.values())) == q2(sum(Q1_CO_M.values())),
        "cell_close": all(q2(sum(cell2027[(si, ci)] for ci in range(6))) == CH2027[si] for si in range(5)),
        "detail_impact_close": close(detail_gmv, TOT_G_ALL) and close(detail_prf, TOT_P_ALL),
        "month_impact_close": mon_total is not None and close(ws_p2.cell(row=mon_total, column=3).value, TOT_G_ALL, 0.05),
        "banned_zero": len(banned_hits) == 0,
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written")
print("ALL DONE")
