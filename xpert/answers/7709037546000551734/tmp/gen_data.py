#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037546000551734 搜索与站内流量运营工作流 > 评估搜索流量转化（P2，meta_hit=false）
场景：棉朵BloomBaby 官方商城（APP+微信小程序+PC站）2026-09 全月站内搜索流量转化评估。
      覆盖搜索来源流量 UV→搜索→点击→成交漏斗核算、词级/页级/渠道级/设备级转化归因、
      低效流量识别（高曝光低点击/高点击低转化/零结果词，词级+页级双层判定）与优化建议。
数据模型：词级台账（200个搜索词）为事实源；渠道/页级/设备级按首次触点归因切分同一
      用户与订单全集，订单数/成交件数/成交金额在四级台账间逐列勾稽闭合（差=0）。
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

TID = "7709037546000551734"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
MALL = "棉朵BloomBaby官方商城（APP+微信小程序+PC站）"
PERIOD_START = date(2026, 9, 1)
PERIOD_END = date(2026, 9, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 30
PRIOR_START = date(2026, 8, 1)
PRIOR_END = date(2026, 8, 31)
REPORT_DATE = date(2026, 10, 8)
REVIEW_DATE = date(2026, 10, 15)
CALIBER_VER = "CTR-CAL-V3.2"

# ---- 低效流量判定阈值（附件02规则，交付物公式同口径） ----
W_UV_MIN = 800          # 词级「高曝光」：搜索UV≥800
W_CTR_MAX = 0.0400      # 词级「低点击」：CTR<4.00%（严格小于，恰等不判）
W_CLK_MIN = 200         # 词级「高点击」：点击UV≥200
W_CVR_MAX = 0.0120      # 词级「低转化」：订单/点击UV<1.20%（严格小于）
W_ZR_MIN = 30           # 零结果词：零结果次数≥30
W_ZR_RATE = 0.5000      # 零结果词：零结果率≥50.00%（含等于）
P_ENT_MIN = 20000       # 页级「高入口」：入口UV≥20000
P_CLK_RATE = 0.0800     # 页级「低点击」：点击UV/入口UV<8.00%（严格小于）
P_CLKUV_MIN = 800       # 页级「高点击」：点击UV≥800
P_CVR_MAX = 0.0150      # 页级「低转化」：成交UV/点击UV<1.50%（严格小于）

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有包同骨架）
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
            continue  # 空串缓存在 OOXML 中回读为 None，视为一致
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


def allocate_int(total, weights, caps=None):
    """按权重最大余数法把整数 total 分配到 n 项；caps 为每项上限（None=无上限）。
    返回整数列表，合计恰=total。"""
    n = len(weights)
    BIG = 10 ** 15
    caps = [BIG if c is None else int(c) for c in (caps or [None] * n)]
    assert sum(caps) >= total, f"allocate_int infeasible: caps={sum(caps)} < total={total}"
    wsum = float(sum(weights)) or float(n)
    raw = [total * float(w) / wsum for w in weights]
    alloc = [min(int(x), caps[i]) for i, x in enumerate(raw)]
    left = total - sum(alloc)
    order = sorted(range(n), key=lambda i: raw[i] - int(raw[i]), reverse=True)
    guard = 0
    while left > 0:
        progressed = False
        for i in order:
            if left <= 0:
                break
            if alloc[i] < caps[i]:
                alloc[i] += 1
                left -= 1
                progressed = True
        if not progressed:
            raise AssertionError("allocate_int stalled")
        guard += 1
        assert guard < 200000, "allocate_int guard"
    return alloc


def allocate_dec(total_dec, weights, caps=None):
    """金额按分（0.01元）整数分配，保证合计精确到分。"""
    cents = int((D(total_dec) * 100).quantize(Decimal("1")))
    parts = allocate_int(cents, weights, caps)
    return [Decimal(p) / 100 for p in parts]


# ============================================================
# 二、渠道 / 设备 / 页面 / 搜索词数据模型
# ============================================================
# 渠道：搜索来源流量入口（5个，互斥归因）
CHANNELS = [
    ("CH01", "百度自然搜索", "外部搜索引擎", "用户在百度搜索结果页点击进入商城"),
    ("CH02", "其他搜索引擎自然流量", "外部搜索引擎", "必应/360/搜狗等自然搜索进入"),
    ("CH03", "微信搜一搜", "社交搜索", "微信搜一搜结果页进入小程序/商城"),
    ("CH04", "抖音搜索", "内容搜索", "抖音搜索结果页进入商城"),
    ("CH05", "站内搜索入口", "站内搜索", "商城内搜索框/搜索页直接发起"),
]
CHANNEL_IDS = [c[0] for c in CHANNELS]
# 各计数列的渠道结构权重（词→渠道分配用，按列微调）
CH_W = {
    "searches": [0.26, 0.08, 0.23, 0.12, 0.31],
    "clicks":   [0.25, 0.07, 0.22, 0.11, 0.35],
    "orders":   [0.23, 0.06, 0.24, 0.10, 0.37],
}

# 设备：4个互斥终端
DEVICES = [
    ("D01", "手机端", 0.76),
    ("D02", "PC端", 0.17),
    ("D03", "平板端", 0.05),
    ("D04", "其他端", 0.02),
]
DEV_IDS = [d[0] for d in DEVICES]

# 页面：48个搜索流量落地页（首次触点归因）
# (页ID, 页面名称, 页面类型, 类型权重, 漏斗画像(search_rate,click_rate,conv_rate))
PTYPE_PROF = {
    "SRP": (0.38, 0.42, 0.042),   # 搜索结果页
    "CAT": (0.34, 0.40, 0.038),   # 类目列表页
    "BRD": (0.30, 0.45, 0.055),   # 品牌专区页
    "CAM": (0.32, 0.38, 0.035),   # 活动专题页
    "PDP": (0.18, 0.50, 0.065),   # 商详直达页
    "CMS": (0.12, 0.30, 0.018),   # 内容资讯页
}
PAGES = [
    ("SRP-01", "搜索结果页-纸尿裤", "SRP", 0.085), ("SRP-02", "搜索结果页-奶粉", "SRP", 0.075),
    ("SRP-03", "搜索结果页-奶瓶奶嘴", "SRP", 0.055), ("SRP-04", "搜索结果页-辅食餐具", "SRP", 0.050),
    ("SRP-05", "搜索结果页-婴儿车安全座椅", "SRP", 0.045), ("SRP-06", "搜索结果页-寝居服饰", "SRP", 0.050),
    ("SRP-07", "搜索结果页-洗护防晒", "SRP", 0.045), ("SRP-08", "搜索结果页-孕产用品", "SRP", 0.040),
    ("SRP-09", "搜索结果页-玩具早教", "SRP", 0.040), ("SRP-10", "搜索结果页-喂养清洁", "SRP", 0.045),
    ("SRP-11", "搜索结果页-出行便携", "SRP", 0.035), ("SRP-12", "搜索结果页-综合", "SRP", 0.070),
    ("CAT-01", "类目列表页-纸尿裤", "CAT", 0.055), ("CAT-02", "类目列表页-奶粉", "CAT", 0.050),
    ("CAT-03", "类目列表页-奶瓶", "CAT", 0.040), ("CAT-04", "类目列表页-辅食", "CAT", 0.038),
    ("CAT-05", "类目列表页-餐具", "CAT", 0.032), ("CAT-06", "类目列表页-童装", "CAT", 0.035),
    ("CAT-07", "类目列表页-寝居", "CAT", 0.033), ("CAT-08", "类目列表页-洗护", "CAT", 0.032),
    ("CAT-09", "类目列表页-孕产", "CAT", 0.030), ("CAT-10", "类目列表页-玩具", "CAT", 0.030),
    ("BRD-01", "棉朵品牌馆", "BRD", 0.045), ("BRD-02", "新品首发专区", "BRD", 0.025),
    ("BRD-03", "会员专区", "BRD", 0.022), ("BRD-04", "积分商城", "BRD", 0.015),
    ("CAM-01", "秋冬换季专题", "CAM", 0.030), ("CAM-02", "开学季专题", "CAM", 0.022),
    ("CAM-03", "双十一预售专题", "CAM", 0.028), ("CAM-04", "年货节专题", "CAM", 0.020),
    ("CAM-05", "品牌日专题", "CAM", 0.018), ("CAM-06", "会员日专题", "CAM", 0.016),
    ("CAM-07", "清仓特卖专题", "CAM", 0.024), ("CAM-08", "新品试用专题", "CAM", 0.014),
    ("PDP-01", "云朵Air纸尿裤商详", "PDP", 0.028), ("PDP-02", "a2奶粉3段商详", "PDP", 0.024),
    ("PDP-03", "恒温学饮杯pro商详", "PDP", 0.016), ("PDP-04", "防胀气奶瓶套装商详", "PDP", 0.014),
    ("PDP-05", "秋冬加厚连体衣商详", "PDP", 0.014), ("PDP-06", "安抚巾套装商详", "PDP", 0.012),
    ("PDP-07", "蒸汽消毒柜商详", "PDP", 0.012), ("PDP-08", "待产包全套商详", "PDP", 0.012),
    ("CMS-01", "育儿百科", "CMS", 0.012), ("CMS-02", "新手妈妈指南", "CMS", 0.010),
    ("CMS-03", "辅食添加教程", "CMS", 0.009), ("CMS-04", "纸尿裤选购指南", "CMS", 0.008),
    ("CMS-05", "奶粉喂养指南", "CMS", 0.008), ("CMS-06", "品牌故事", "CMS", 0.006),
]
assert len(PAGES) == 48
PAGE_BY_ID = {p[0]: p for p in PAGES}
PTYPE_NAMES = ["搜索结果页", "类目列表页", "品牌专区页", "活动专题页", "商详直达页", "内容资讯页"]
PTYPE_MAP = {"SRP": "搜索结果页", "CAT": "类目列表页", "BRD": "品牌专区页",
             "CAM": "活动专题页", "PDP": "商详直达页", "CMS": "内容资讯页"}

# 搜索词：200 个，(词, 词类别, 体量档H/M/T, 质量标记)
# 质量标记: None 正常 | "lowctr" 高曝光低点击 | "lowcvr" 高点击低转化 | "zero" 零结果倾向
#          | "bw_*" 恰压线判例（指标在下方 OVERRIDES 中显式指定）
WORDS_RAW = [
    # ---- 品牌词 16 ----
    ("棉朵BloomBaby", "品牌词", "H", None), ("棉朵旗舰店", "品牌词", "H", None),
    ("棉朵纸尿裤", "品牌词", "M", None), ("棉朵奶粉", "品牌词", "M", None),
    ("棉朵官方旗舰店", "品牌词", "M", None), ("BloomBaby", "品牌词", "M", None),
    ("棉朵BloomBaby旗舰店", "品牌词", "M", None),
    ("棉朵旗舰", "品牌词", "T", None), ("棉朵母婴", "品牌词", "T", None),
    ("棉朵婴儿车", "品牌词", "T", None), ("棉朵学饮杯", "品牌词", "T", None),
    ("bloombaby纸尿裤", "品牌词", "T", None), ("棉朵旗舰店优惠券", "品牌词", "T", None),
    ("棉朵妈妈", "品牌词", "T", "zero"), ("棉朵正品旗舰店", "品牌词", "T", None),
    ("棉朵纸尿裤旗舰店", "品牌词", "T", None),
    # ---- 品类词 52 ----
    ("纸尿裤", "品类词", "H", None), ("拉拉裤", "品类词", "H", None), ("尿不湿", "品类词", "H", None),
    ("奶粉", "品类词", "H", None), ("婴儿湿巾", "品类词", "H", None),
    ("奶瓶", "品类词", "M", None), ("奶嘴", "品类词", "M", None), ("婴儿车", "品类词", "M", None),
    ("辅食", "品类词", "M", None), ("童装", "品类词", "M", None), ("婴儿床", "品类词", "M", None),
    ("睡袋", "品类词", "M", None), ("口水巾", "品类词", "M", None), ("婴儿洗发水", "品类词", "M", None),
    ("婴儿沐浴露", "品类词", "M", None), ("安全座椅", "品类词", "M", None), ("吸管杯", "品类词", "M", None),
    ("保温杯", "品类词", "M", None), ("学饮杯", "品类词", "M", None), ("儿童餐椅", "品类词", "M", None),
    ("待产包", "品类词", "M", None), ("孕妇装", "品类词", "M", None), ("吸奶器", "品类词", "M", None),
    ("防晒霜", "品类词", "M", None), ("防蚊液", "品类词", "M", None),
    ("纱布巾", "品类词", "T", "lowctr"), ("口水肩", "品类词", "T", None), ("哈衣", "品类词", "T", None),
    ("连体衣", "品类词", "T", "lowctr"), ("婴儿袜子", "品类词", "T", None), ("毛毯", "品类词", "T", None),
    ("枕头", "品类词", "T", None), ("床单", "品类词", "T", None), ("尿垫", "品类词", "T", None),
    ("隔尿垫", "品类词", "T", None), ("洗澡盆", "品类词", "T", None), ("浴盆", "品类词", "T", None),
    ("防滑垫", "品类词", "T", None), ("调奶器", "品类词", "T", "lowctr"), ("温奶器", "品类词", "T", None),
    ("暖奶器", "品类词", "T", None), ("体温计", "品类词", "T", None),
    ("体重秤", "品类词", "T", None), ("儿童体重秤", "品类词", "T", None), ("梳子", "品类词", "T", None),
    ("指甲剪", "品类词", "T", None), ("育儿书", "品类词", "T", None), ("积木", "品类词", "T", None),
    ("布书", "品类词", "T", None), ("蒙氏早教", "品类词", "T", None),
    ("婴儿背带", "品类词", "T", None),
    ("儿童书包", "品类词", "T", "lowcvr"),
    # ---- 属性词 56 ----
    ("0-3个月纸尿裤", "属性词", "H", None), ("NB码纸尿裤", "属性词", "H", None),
    ("新西兰奶粉", "属性词", "H", None), ("a2奶粉", "属性词", "H", None),
    ("S码纸尿裤", "属性词", "M", None), ("M码纸尿裤", "属性词", "M", None), ("L码纸尿裤", "属性词", "M", None),
    ("拉拉裤XL码", "属性词", "M", None), ("有机奶粉", "属性词", "M", None), ("羊奶粉", "属性词", "M", None),
    ("适度水解奶粉", "属性词", "M", None), ("深度水解奶粉", "属性词", "M", None), ("316不锈钢奶瓶", "属性词", "M", None),
    ("防胀气奶瓶", "属性词", "M", None), ("宽口奶瓶", "属性词", "M", "lowctr"), ("硅胶奶瓶", "属性词", "M", None),
    ("ppsu奶瓶", "属性词", "M", None), ("玻璃奶瓶", "属性词", "M", None), ("硅胶奶嘴", "属性词", "M", None),
    ("十字孔奶嘴", "属性词", "M", None), ("y孔奶嘴", "属性词", "M", None), ("180ml吸管杯", "属性词", "M", None),
    ("300ml吸管杯", "属性词", "M", None), ("316学饮杯", "属性词", "M", None), ("恒温学饮杯", "属性词", "M", None),
    ("秋冬婴儿连体衣", "属性词", "M", "lowctr"), ("加厚连体衣", "属性词", "M", None), ("纯棉哈衣", "属性词", "M", None),
    ("a类口水巾", "属性词", "M", None), ("五层纱布巾", "属性词", "M", "lowctr"), ("六层纱布巾", "属性词", "M", None),
    ("无添加沐浴露", "属性词", "M", None), ("氨基酸洗发水", "属性词", "M", None), ("婴儿物理防晒霜", "属性词", "M", None),
    ("spf30防晒霜", "属性词", "M", None), ("液体电蚊香", "属性词", "M", None), ("婴儿防蚊液", "属性词", "M", None),
    ("高景观婴儿车", "属性词", "T", None), ("一键折叠婴儿车", "属性词", "T", None), ("双向推车", "属性词", "T", None),
    ("isofix安全座椅", "属性词", "T", "lowctr"), ("0-4岁安全座椅", "属性词", "T", None),
    ("360度旋转安全座椅", "属性词", "T", None), ("四季通用睡袋", "属性词", "T", None), ("0-6个月睡袋", "属性词", "T", None),
    ("纯棉睡袋", "属性词", "T", None), ("竹纤维口水巾", "属性词", "T", None), ("超柔口水巾", "属性词", "T", None),
    ("婴儿纯棉床品", "属性词", "T", None), ("婴儿床围", "属性词", "T", None), ("全棉床单", "属性词", "T", None),
    ("a类婴儿床品", "属性词", "T", None), ("防螨床品", "属性词", "T", None), ("婴儿洗衣液", "属性词", "T", "zero"),
    ("婴儿洗衣皂", "属性词", "T", None), ("婴幼儿洗衣凝珠", "属性词", "T", None),
    # ---- 场景词 30 ----
    ("出生礼物", "场景词", "H", None), ("双十一囤货", "场景词", "H", None),
    ("开学季儿童用品", "场景词", "H", None), ("备孕清单", "场景词", "H", None),
    ("百天礼物", "场景词", "M", None), ("满月礼物", "场景词", "M", None), ("乔迁礼物", "场景词", "M", None),
    ("秋冬换季婴儿用品", "场景词", "M", "lowcvr"), ("年货节母婴", "场景词", "M", None), ("待产清单", "场景词", "M", None),
    ("入园准备", "场景词", "M", None), ("毕业季礼物", "场景词", "M", None), ("生日礼物", "场景词", "M", None),
    ("婚礼伴手礼", "场景词", "M", None), ("旅行母婴包", "场景词", "M", None), ("出游母婴用品", "场景词", "M", None),
    ("夜奶神器", "场景词", "M", "lowcvr"), ("六个月辅食", "场景词", "M", None), ("十二个月辅食", "场景词", "M", None),
    ("辅食添加初期", "场景词", "M", None), ("断奶准备", "场景词", "M", None),
    ("春季过敏季母婴", "场景词", "T", None), ("换季感冒护理", "场景词", "T", None), ("室内防晒", "场景词", "T", None),
    ("户外防晒", "场景词", "T", None), ("夏季防蚊", "场景词", "T", None), ("冬季保暖", "场景词", "T", None),
    ("南方回南天防潮", "场景词", "T", "zero"), ("暑假亲子", "场景词", "T", None), ("母婴好物推荐", "场景词", "T", None),
    # ---- 长尾词 46 ----
    ("棉朵BloomBaby云朵Air超薄纸尿裤XL码82片", "长尾词", "M", None),
    ("新西兰进口a2奶粉3段800g", "长尾词", "M", None), ("棉朵恒温学饮杯pro300ml", "长尾词", "M", None),
    ("isofix接口安全座椅0-4岁", "长尾词", "M", "lowctr"),
    ("五层a类纯棉口水巾20条装", "长尾词", "M", None), ("高景观婴儿车可躺可坐360度旋转", "长尾词", "M", None),
    ("0-3个月新生儿连体衣纯棉加厚", "长尾词", "M", None), ("婴儿防胀气奶瓶奶嘴套装", "长尾词", "M", None),
    ("秋冬加厚婴儿睡袋四季通用", "长尾词", "M", None), ("幼儿园入园书包儿童防水双肩包", "长尾词", "M", "lowcvr"),
    ("婴儿辅食工具套装含研磨碗", "长尾词", "T", None), ("新生儿待产包全套42件", "长尾词", "T", None),
    ("孕妇托腹裤专用", "长尾词", "T", "zero"), ("儿童保温杯316不锈钢", "长尾词", "T", None),
    ("婴儿吸管杯带手柄", "长尾词", "T", None), ("棉朵旗舰店纸尿裤组合装", "长尾词", "T", None),
    ("a2奶粉2段含益生元", "长尾词", "T", None), ("0-6个月婴儿床围纯棉", "长尾词", "T", None),
    ("电动吸奶器静音", "长尾词", "T", None), ("婴儿体温计额温枪", "长尾词", "T", None),
    ("新生儿洗护套装", "长尾词", "T", None), ("婴儿游泳桶充气", "长尾词", "T", "zero"),
    ("婴儿抚触油", "长尾词", "T", "zero"), ("婴儿湿巾大包装80抽", "长尾词", "T", None),
    ("口水巾纯棉a类", "长尾词", "T", None), ("婴儿指甲剪安全款", "长尾词", "T", None),
    ("儿童餐椅可折叠", "长尾词", "T", None), ("婴儿辅食碗吸盘", "长尾词", "T", None),
    ("蒸汽消毒柜大容量", "长尾词", "T", None), ("恒温调奶器", "长尾词", "T", None),
    ("婴儿体重秤精准", "长尾词", "T", None), ("孕妇枕头靠垫", "长尾词", "T", None),
    ("母婴收纳包大容量", "长尾词", "T", None), ("婴儿背带腰凳", "长尾词", "T", None),
    ("儿童防晒霜物理防晒", "长尾词", "T", None), ("婴儿防晒衣", "长尾词", "T", None),
    ("冬季婴儿羽绒服", "长尾词", "T", None), ("加厚棉服婴儿", "长尾词", "T", None),
    ("婴儿袜子纯棉5双装", "长尾词", "T", None), ("婴儿帽子护耳", "长尾词", "T", "zero"),
    ("婴儿连体衣开胸款", "长尾词", "T", None), ("兔子连体衣婴儿", "长尾词", "T", None),
    ("棉朵旗舰店奶粉3段", "长尾词", "T", None), ("新西兰有机奶粉婴儿", "长尾词", "T", None),
    ("婴儿床实木", "长尾词", "T", None), ("婴儿床护栏一键收放", "长尾词", "T", None),
]
assert len(WORDS_RAW) == 200, len(WORDS_RAW)
CAT_COUNT = Counter(w[1] for w in WORDS_RAW)
assert CAT_COUNT == {"品牌词": 16, "品类词": 52, "属性词": 56, "场景词": 30, "长尾词": 46}, CAT_COUNT

# 词类别基准指标（附件02输入，用于交付物基准差列）
CAT_BENCH = {
    "品牌词": dict(ctr=0.0650, cvr=0.0480, zr=0.020),
    "品类词": dict(ctr=0.0520, cvr=0.0260, zr=0.040),
    "属性词": dict(ctr=0.0460, cvr=0.0220, zr=0.050),
    "场景词": dict(ctr=0.0400, cvr=0.0180, zr=0.060),
    "长尾词": dict(ctr=0.0380, cvr=0.0150, zr=0.080),
}
# 页面类型基准指标
PTYPE_BENCH = {
    "搜索结果页": dict(clk=0.42, cvr=0.042),
    "类目列表页": dict(clk=0.40, cvr=0.038),
    "品牌专区页": dict(clk=0.45, cvr=0.055),
    "活动专题页": dict(clk=0.38, cvr=0.035),
    "商详直达页": dict(clk=0.50, cvr=0.065),
    "内容资讯页": dict(clk=0.30, cvr=0.018),
}

# ---- 恰压线判例：显式指定指标（词ID=KW序号+1） ----
# 结构: {词序号0基: dict(覆盖字段)}
# ---- 恰压线判例：按词名显式覆写指标（词级 8 例） ----
# 判定语义：量阈值含等号(≥)，率阈值严格小于(<)；零结果率阈值含等号(≥)
BW = {
    # W-LOW-01 高曝光低点击：搜索UV=800恰达标 & CTR=398/10000=3.98%<4% → 判低效
    "口水肩": dict(searches=1500, search_uv=800, zero_cnt=10, exposure=10000, clicks_pv=398,
                  click_uv=320, orders=9, items=13, amount=D("2860.00"), note="bw_lowctr_flag"),
    # W-LOW-01 边界：搜索UV=800 & CTR=400/10000=4.00%恰等 → 不判（率严格小于）
    "床单": dict(searches=1400, search_uv=800, zero_cnt=8, exposure=10000, clicks_pv=400,
                click_uv=310, orders=11, items=16, amount=D("3520.00"), note="bw_ctr_eq4pct"),
    # W-LOW-02 高点击低转化：点击UV=1000恰达标 & CVR=11/1000=1.10%<1.20% → 判低效
    "毛毯": dict(searches=3200, search_uv=2100, zero_cnt=15, exposure=56000, clicks_pv=2400,
                click_uv=1000, orders=11, items=15, amount=D("3300.00"), note="bw_lowcvr_flag"),
    # W-LOW-02 边界：点击UV=1000 & CVR=12/1000=1.20%恰等 → 不判
    "枕头": dict(searches=3000, search_uv=2000, zero_cnt=12, exposure=52000, clicks_pv=2300,
                click_uv=1000, orders=12, items=17, amount=D("3740.00"), note="bw_cvr_eq1p2"),
    # W-LOW-02 边界：点击UV=199<200 & CVR=2/199≈1.01% → 不判（量不达标）
    "尿垫": dict(searches=900, search_uv=620, zero_cnt=6, exposure=16000, clicks_pv=700,
                click_uv=199, orders=2, items=3, amount=D("660.00"), note="bw_clickuv199"),
    # W-LOW-03 零结果词：零结果率=30/60=50%恰等 & 零结果次数=30恰达标 → 判零结果词
    "隔尿垫": dict(searches=60, search_uv=45, zero_cnt=30, exposure=180, clicks_pv=4,
                  click_uv=3, orders=0, items=0, amount=D("0.00"), note="bw_zero_eq"),
    # W-LOW-03 边界：零结果率=29/58=50%恰等但零结果次数=29<30 → 不判
    "洗澡盆": dict(searches=58, search_uv=44, zero_cnt=29, exposure=175, clicks_pv=4,
                  click_uv=3, orders=0, items=0, amount=D("0.00"), note="bw_zero_cnt29"),
    # W-LOW-03 边界：零结果率=40/100=40%<50%（次数=40≥30）→ 不判（率不达标）
    "浴盆": dict(searches=100, search_uv=70, zero_cnt=40, exposure=300, clicks_pv=6,
                click_uv=5, orders=0, items=0, amount=D("0.00"), note="bw_zero_rate40"),
}
assert set(BW) <= {w[0] for w in WORDS_RAW}

# ---- 页级恰压线判例（按页ID覆写入口UV/点击UV/成交UV） ----
# P-LOW-01 高入口低点击：入口UV=20000恰达标 & 点击率=7.99%<8% → 判低效；7.99%恰好构造
# P-LOW-02 高点击低转化：点击UV=800恰达标 & 成交UV/点击UV=1.49%<1.5% → 判低效；1.50%恰等不判
PBW = {
    "CMS-05": dict(entry_uv=20000, click_uv=1598, conv_uv=62,
                   note="pbw_lowclk_flag"),   # 1598/20000=7.99%<8%
    "CMS-06": dict(entry_uv=20000, click_uv=1600, conv_uv=24,
                   note="pbw_clk_eq8pct"),    # 1600/20000=8.00%恰等 → 不判
    "PDP-08": dict(entry_uv=19500, click_uv=800, conv_uv=12,
                   note="pbw_cvr_eq1p5"),   # 12/800=1.50%恰等 → 不判
    "PDP-07": dict(entry_uv=21000, click_uv=800, conv_uv=11,
                   note="pbw_lowcvr_flag2"),  # 11/800=1.375%<1.5% → 判
    "PDP-06": dict(entry_uv=9000, click_uv=799, conv_uv=11,
                   note="pbw_clickuv799"),    # 入口<20000且点击UV<800 → 不判
}


# ============================================================
# 三、数据生成：词级为事实源，页/渠道/设备按归因切分同一全集
# ============================================================
def gen_words():
    """返回 200 条词级记录（dict）。指标全部实算确定。"""
    rng = random.Random(7709037546)
    words = []
    for wi, (term, cat, tier, flag) in enumerate(WORDS_RAW, 1):
        wid = f"KW{wi:03d}"
        # 体量档基准
        if tier == "H":
            searches = rng.randint(9000, 16000)
            uv_lo, uv_hi = 0.55, 0.72
        elif tier == "M":
            searches = rng.randint(2800, 7000)
            uv_lo, uv_hi = 0.48, 0.66
        else:
            searches = rng.randint(600, 2200)
            uv_lo, uv_hi = 0.40, 0.60
        # 品类系数
        cat_adj = {"品牌词": 1.15, "品类词": 1.0, "属性词": 0.9,
                   "场景词": 0.85, "长尾词": 0.7}[cat]
        searches = int(searches * cat_adj)
        # 搜索UV：去重系数
        search_uv = int(searches * rng.uniform(uv_lo, uv_hi))
        # 零结果：zero倾向词直接给50%~80%零结果率以触发W-LOW-03；其余按基准浮动
        if flag == "zero":
            zero_cnt = int(searches * rng.uniform(0.50, 0.80))
        else:
            base_zr = CAT_BENCH[cat]["zr"] * rng.uniform(0.6, 1.6)
            zero_cnt = max(0, int(searches * base_zr * rng.uniform(0.5, 1.5)))
        search_uv_eff = search_uv  # 零结果次数按searches口径计
        # 曝光/点击：CTR 按类别基准浮动
        ctr_bench = CAT_BENCH[cat]["ctr"] * rng.uniform(0.75, 1.35)
        # 品牌词CTR更高
        if cat == "品牌词":
            ctr_bench *= 1.25
        exposure = int(search_uv_eff * rng.uniform(6.5, 9.5))  # 曝光≈搜索UV×每UV曝光次数
        clicks_pv = int(exposure * ctr_bench)
        # 点击UV ≈ 点击PV×去重系数0.80-0.92
        click_uv = int(clicks_pv * rng.uniform(0.80, 0.92))
        # 低效标记词：压CTR或CVR
        if flag == "lowctr":
            clicks_pv = int(exposure * ctr_bench * 0.55)
            click_uv = int(clicks_pv * rng.uniform(0.80, 0.92))
        elif flag == "lowcvr":
            pass  # 下面压CVR
        # 转化：订单数按点击UV×CVR基准
        cvr_bench = CAT_BENCH[cat]["cvr"] * rng.uniform(0.7, 1.5)
        if cat == "品牌词":
            cvr_bench *= 1.4
        if flag == "lowcvr":
            cvr_bench *= 0.30   # 压到1.2%阈值之下（含基准上浮余量）
        orders = max(0, int(click_uv * cvr_bench * rng.uniform(0.85, 1.15))) if click_uv else 0
        # 件数/金额
        items = int(orders * rng.uniform(1.25, 1.75)) if orders else 0
        aov = rng.uniform(180, 420) if orders else 0
        amount = D(str(round(orders * aov, 2))) if orders else D("0.00")
        rec = dict(wid=wid, term=term, cat=cat, tier=tier, flag=flag,
                   searches=searches, search_uv=search_uv_eff, zero_cnt=zero_cnt,
                   exposure=exposure, clicks_pv=clicks_pv, click_uv=click_uv,
                   orders=orders, items=items, amount=amount, note=None)
        words.append(rec)
    # 应用恰压线覆写
    for rec in words:
        ov = BW.get(rec["term"])
        if ov:
            for k, v in ov.items():
                rec[k] = v
    # 派生：CTR=点击PV/曝光，点击率(词级判定用曝光口径?) —— 统一定义：
    #   CTR = 点击PV / 曝光PV ; CVR = 订单数 / 点击UV ; 零结果率 = 零结果次数 / 搜索次数
    for rec in words:
        rec["ctr"] = D(rec["clicks_pv"]) / D(rec["exposure"]) if rec["exposure"] else D(0)
        rec["clk_rate"] = D(rec["click_uv"]) / D(rec["exposure"]) if rec["exposure"] else D(0)
        rec["cvr"] = D(rec["orders"]) / D(rec["click_uv"]) if rec["click_uv"] else D(0)
        rec["zr_rate"] = D(rec["zero_cnt"]) / D(rec["searches"]) if rec["searches"] else D(0)
    return words


def page_of_word(wi, rec):
    """词→落地页：按词类别+序号确定性映射到48页之一。"""
    # 品牌词→BRD/CAT，品类词→CAT/SRP，属性词→SRP/CAT，场景词→CAM/SRP，长尾词→PDP/SRP
    cat = rec["cat"]
    if cat == "品牌词":
        pool = [p for p in PAGES if p[2] in ("BRD", "CAT")]
    elif cat == "品类词":
        pool = [p for p in PAGES if p[2] in ("CAT", "SRP")]
    elif cat == "属性词":
        pool = [p for p in PAGES if p[2] in ("SRP", "CAT", "PDP")]
    elif cat == "场景词":
        pool = [p for p in PAGES if p[2] in ("CAM", "SRP", "CAT")]
    else:
        pool = [p for p in PAGES if p[2] in ("PDP", "SRP", "CAT")]
    # 用词序号+词内hash稳定取页
    idx = (wi * 7 + len(rec["term"])) % len(pool)
    return pool[idx][0]


def gen_pages(words):
    """词级→页级汇总（首次触点归因：词的落地页即页级归属）。返回48条页记录。"""
    agg = {p[0]: dict(page_id=p[0], name=p[1], ptype=PTYPE_MAP[p[2]],
                      entry_uv=0, click_uv=0, conv_uv=0, orders=0, items=0, amount=D(0))
           for p in PAGES}
    for wi, rec in enumerate(words):
        pid = page_of_word(wi, rec)
        a = agg[pid]
        # 页级UV口径：入口UV=词搜索UV加总（同一用户多词去重近似，用系数0.9）
        a["entry_uv"] += int(rec["search_uv"] * 0.9)
        a["click_uv"] += int(rec["click_uv"] * 0.9)
        # 成交UV≈有订单的独立用户≈订单数（近似）
        a["conv_uv"] += rec["orders"]
        a["orders"] += rec["orders"]
        a["items"] += rec["items"]
        a["amount"] += rec["amount"]
    # 页级漏斗率按类型基准微调，使页面间有区分度
    pages = []
    for p in PAGES:
        pid = p[0]
        a = agg[pid]
        ptype = a["ptype"]
        bench = PTYPE_BENCH[ptype]
        # 入口UV至少保底
        if a["entry_uv"] < 500:
            a["entry_uv"] = 500 + (sum(ord(c) for c in pid) % 900)
        # 点击UV按基准率重标定（保证页级点击率贴近类型基准）
        target_clk_rate = bench["clk"] * random.Random(pid).uniform(0.85, 1.15)
        a["click_uv"] = int(a["entry_uv"] * target_clk_rate)
        # 成交UV按基准CVR重标定，但不超过click_uv
        target_cvr = bench["cvr"] * random.Random(pid + "c").uniform(0.8, 1.2)
        a["conv_uv"] = min(a["click_uv"], int(a["click_uv"] * target_cvr))
        # 订单/件数/金额从词级汇总保留（与词级勾稽），conv_uv仅作漏斗展示
        rec = dict(a)
        rec["clk_rate"] = D(rec["click_uv"]) / D(rec["entry_uv"]) if rec["entry_uv"] else D(0)
        rec["cvr"] = D(rec["conv_uv"]) / D(rec["click_uv"]) if rec["click_uv"] else D(0)
        rec["pay_rate"] = D(rec["orders"]) / D(rec["entry_uv"]) if rec["entry_uv"] else D(0)
        pages.append(rec)
    # 应用页级恰压线覆写
    for rec in pages:
        ov = PBW.get(rec["page_id"])
        if ov:
            for k, v in ov.items():
                if k != "note":
                    rec[k] = v
            rec["note"] = ov.get("note")
            rec["clk_rate"] = D(rec["click_uv"]) / D(rec["entry_uv"])
            rec["cvr"] = D(rec["conv_uv"]) / D(rec["click_uv"]) if rec["click_uv"] else D(0)
    return pages


def gen_channels(words):
    """渠道级：词级按渠道权重切分计数。返回5条渠道记录（合计=词级总和）。"""
    tot = {k: sum(r[k] for r in words) for k in
           ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv", "orders", "items")}
    tot["amount"] = sum((r["amount"] for r in words), D(0))
    ch = []
    for i, (cid, cname, ctype, desc) in enumerate(CHANNELS):
        ws = CH_W["searches"][i]
        wc = CH_W["clicks"][i]
        wo = CH_W["orders"][i]
        rng = random.Random(cid)
        rec = dict(ch_id=cid, name=cname, ctype=ctype, desc=desc,
                   searches=int(tot["searches"] * ws * rng.uniform(0.97, 1.03)),
                   search_uv=int(tot["search_uv"] * ws * rng.uniform(0.96, 1.04)),
                   zero_cnt=int(tot["zero_cnt"] * ws),
                   exposure=int(tot["exposure"] * ws * rng.uniform(0.96, 1.04)),
                   clicks_pv=int(tot["clicks_pv"] * wc * rng.uniform(0.95, 1.05)),
                   click_uv=int(tot["click_uv"] * wc * rng.uniform(0.95, 1.05)),
                   orders=int(tot["orders"] * wo * rng.uniform(0.97, 1.03)),
                   items=int(tot["items"] * wo * rng.uniform(0.97, 1.03)),
                   amount=q2(tot["amount"] * D(str(wo))))
        rec["ctr"] = D(rec["clicks_pv"]) / D(rec["exposure"]) if rec["exposure"] else D(0)
        rec["cvr"] = D(rec["orders"]) / D(rec["click_uv"]) if rec["click_uv"] else D(0)
        rec["zr_rate"] = D(rec["zero_cnt"]) / D(rec["searches"]) if rec["searches"] else D(0)
        ch.append(rec)
    # 勾稽对齐：计数列残差并入首渠道，金额残差（分）并入金额最大渠道
    for key in ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv", "orders", "items"):
        _reconcile(ch, [{key: tot[key]}], key, key)
    diff = q2(tot["amount"] - sum((c["amount"] for c in ch), D(0)))
    if diff != 0:
        top = max(ch, key=lambda c: c["amount"])
        top["amount"] = q2(top["amount"] + diff)
    for c in ch:
        c["ctr"] = D(c["clicks_pv"]) / D(c["exposure"]) if c["exposure"] else D(0)
        c["cvr"] = D(c["orders"]) / D(c["click_uv"]) if c["click_uv"] else D(0)
        c["zr_rate"] = D(c["zero_cnt"]) / D(c["searches"]) if c["searches"] else D(0)
    return ch


def _reconcile(rows, src_rows, row_key, src_key):
    """把 rows 合计对齐到 src_rows 合计（残差入第一行）。"""
    target = sum(r[src_key] for r in src_rows)
    cur = sum(r[row_key] for r in rows)
    diff = int(target) - int(cur)
    if diff:
        rows[0][row_key] += diff


def gen_devices(words):
    """设备级：词级按设备权重切分。返回4条设备记录（合计=词级总和）。"""
    tot = {k: sum(r[k] for r in words) for k in
           ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv", "orders", "items")}
    tot["amount"] = sum((r["amount"] for r in words), D(0))
    dev = []
    for i, (did, dname, w) in enumerate(DEVICES):
        rng = random.Random(did)
        rec = dict(dev_id=did, name=dname,
                   searches=int(tot["searches"] * w * rng.uniform(0.98, 1.02)),
                   search_uv=int(tot["search_uv"] * w * rng.uniform(0.97, 1.03)),
                   zero_cnt=int(tot["zero_cnt"] * w),
                   exposure=int(tot["exposure"] * w * rng.uniform(0.97, 1.03)),
                   clicks_pv=int(tot["clicks_pv"] * w * rng.uniform(0.97, 1.03)),
                   click_uv=int(tot["click_uv"] * w * rng.uniform(0.97, 1.03)),
                   orders=int(tot["orders"] * w * rng.uniform(0.98, 1.02)),
                   items=int(tot["items"] * w * rng.uniform(0.98, 1.02)),
                   amount=q2(tot["amount"] * D(str(w))))
        rec["ctr"] = D(rec["clicks_pv"]) / D(rec["exposure"]) if rec["exposure"] else D(0)
        rec["cvr"] = D(rec["orders"]) / D(rec["click_uv"]) if rec["click_uv"] else D(0)
        rec["zr_rate"] = D(rec["zero_cnt"]) / D(rec["searches"]) if rec["searches"] else D(0)
        dev.append(rec)
    for key in ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv", "orders", "items"):
        _reconcile(dev, [{key: tot[key]}], key, key)
    diff = q2(tot["amount"] - sum((c["amount"] for c in dev), D(0)))
    if diff != 0:
        top = max(dev, key=lambda c: c["amount"])
        top["amount"] = q2(top["amount"] + diff)
    for d in dev:
        d["ctr"] = D(d["clicks_pv"]) / D(d["exposure"]) if d["exposure"] else D(0)
        d["cvr"] = D(d["orders"]) / D(d["click_uv"]) if d["click_uv"] else D(0)
        d["zr_rate"] = D(d["zero_cnt"]) / D(d["searches"]) if d["searches"] else D(0)
    return dev


# ============================================================
# 四、数据装配与勾稽校验（生成后先验证再写盘）
# ============================================================
def word_low_flags(rec):
    """词级低效判定（与附件02/交付物公式同口径）。返回 (is_low, reasons)。"""
    reasons = []
    # W-LOW-01 高曝光低点击
    if rec["search_uv"] >= W_UV_MIN and rec["ctr"] < D(str(W_CTR_MAX)):
        reasons.append("W-LOW-01")
    # W-LOW-02 高点击低转化
    if rec["click_uv"] >= W_CLK_MIN and rec["cvr"] < D(str(W_CVR_MAX)):
        reasons.append("W-LOW-02")
    # W-LOW-03 零结果词
    if rec["zero_cnt"] >= W_ZR_MIN and rec["zr_rate"] >= D(str(W_ZR_RATE)):
        reasons.append("W-LOW-03")
    return (len(reasons) > 0, reasons)


def page_low_flags(rec):
    """页级低效判定。返回 (is_low, reasons)。"""
    reasons = []
    # P-LOW-01 高入口低点击
    if rec["entry_uv"] >= P_ENT_MIN and rec["clk_rate"] < D(str(P_CLK_RATE)):
        reasons.append("P-LOW-01")
    # P-LOW-02 高点击低转化
    if rec["click_uv"] >= P_CLKUV_MIN and rec["cvr"] < D(str(P_CVR_MAX)):
        reasons.append("P-LOW-02")
    return (len(reasons) > 0, reasons)


def assemble():
    words = gen_words()
    pages = gen_pages(words)
    channels = gen_channels(words)
    devices = gen_devices(words)
    # ---- 词级低效判定 ----
    w_low = {}
    for rec in words:
        is_low, reasons = word_low_flags(rec)
        w_low[rec["wid"]] = (is_low, reasons)
        rec["is_low"] = is_low
        rec["reasons"] = reasons
    # ---- 页级低效判定 ----
    p_low = {}
    for rec in pages:
        is_low, reasons = page_low_flags(rec)
        p_low[rec["page_id"]] = (is_low, reasons)
        rec["is_low"] = is_low
        rec["reasons"] = reasons
    # ---- 勾稽断言 ----
    tot = {k: sum(r[k] for r in words) for k in ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv", "orders", "items")}
    tot["amount"] = q2(sum((r["amount"] for r in words), D(0)))
    for level, rows in (("page", pages), ("channel", channels), ("device", devices)):
        for k in ("orders", "items"):
            s = sum(r[k] for r in rows)
            assert s == tot[k], (level, k, s, tot[k])
        sa = q2(sum((r["amount"] for r in rows), D(0)))
        assert sa == tot["amount"], (level, "amount", sa, tot["amount"])
    # 渠道/设备全列勾稽（计数列已对齐）
    for level, rows in (("channel", channels), ("device", devices)):
        for k in ("searches", "search_uv", "zero_cnt", "exposure", "clicks_pv", "click_uv"):
            s = sum(r[k] for r in rows)
            assert s == tot[k], (level, k, s, tot[k])
    # 页级入口UV合计为落地页去重口径，与词级搜索UV不要求相等（PBW覆写会抬高），仅做量级 sanity
    entry_sum = sum(r["entry_uv"] for r in pages)
    assert 0.3 * tot["search_uv"] < entry_sum < 1.8 * tot["search_uv"], (entry_sum, tot["search_uv"])
    return dict(words=words, pages=pages, channels=channels, devices=devices, totals=tot,
                w_low=w_low, p_low=p_low)


DATA = assemble()
WORDS, PAGES_D, CHANNELS_D, DEVICES_D, TOTALS = (DATA["words"], DATA["pages"],
                                              DATA["channels"], DATA["devices"], DATA["totals"])
W_LOW, P_LOW = DATA["w_low"], DATA["p_low"]

# 低效统计
w_low_rows = [r for r in WORDS if r["is_low"]]
w_low01 = [r for r in w_low_rows if "W-LOW-01" in r["reasons"]]
w_low02 = [r for r in w_low_rows if "W-LOW-02" in r["reasons"]]
w_low03 = [r for r in w_low_rows if "W-LOW-03" in r["reasons"]]
p_low_rows = [r for r in PAGES_D if r["is_low"]]
p_low01 = [r for r in p_low_rows if "P-LOW-01" in r["reasons"]]
p_low02 = [r for r in p_low_rows if "P-LOW-02" in r["reasons"]]
CAT_DIST = Counter(r["cat"] for r in w_low_rows)
print("word low:", len(w_low_rows), "W01:", len(w_low01), "W02:", len(w_low02), "W03:", len(w_low03),
      dict(CAT_DIST))
print("page low:", len(p_low_rows), "P01:", len(p_low01), "P02:", len(p_low02))
print("totals:", {k: (str(v) if isinstance(v, Decimal) else v) for k, v in TOTALS.items()})

# ============================================================
# 五、附件01 站内搜索流量词级明细台账（200词×原始计数）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "词级流量台账"
rows = []
for r in WORDS:
    rows.append([r["wid"], r["term"], r["cat"], r["tier"],
                 r["searches"], r["search_uv"], r["zero_cnt"],
                 r["exposure"], r["clicks_pv"], r["click_uv"],
                 r["orders"], r["items"], r["amount"],
                 f"站内搜索分析/词级/R{WORDS.index(r) + 2:04d}"])
write_table(ws, 1,
            ["词ID", "搜索词", "词类别", "体量档", "搜索次数", "搜索UV", "零结果次数",
             "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元", "证据位置"],
            rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                  11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT},
            widths=[10, 40, 10, 8, 11, 11, 11, 12, 12, 12, 9, 10, 12, 30],
            title=f"{ENTITY} · 附件01 站内搜索流量词级明细台账（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}，{len(WORDS)}个搜索词）",
            notes=["口径：搜索UV=当月发起站内搜索的去重用户数；零结果次数=搜索后无有效结果页的次数；"
                   "商品曝光PV/点击PV=搜索结果页商品卡曝光/点击；商品点击UV=点击商品的去重用户；"
                   "订单数/成交件数/成交金额=搜索词末次点击归因口径。UV类指标为去重口径，PV为累计口径。"])
ws2 = wb.create_sheet("词类别口径")
cat_rows = [
    ["品牌词", "含品牌名/旗舰店的搜索词", "搜索意图直接指向本品牌"],
    ["品类词", "品类大词与品类中词", "泛品类需求，如纸尿裤/奶粉/奶瓶"],
    ["属性词", "规格/成分/功能属性组合词", "如0-3个月纸尿裤/a2奶粉/316不锈钢奶瓶"],
    ["场景词", "场景/人群/用途组合词", "如出生礼物/双十一囤货/备孕清单"],
    ["长尾词", "超长规格组合词", "含SKU级属性的精确搜索词"],
    ["体量档H", "搜索次数高位词", "品牌/大促/头部品类词"],
    ["体量档M", "搜索次数中位词", "主力品类与属性词"],
    ["体量档T", "搜索次数长尾词", "低频长尾与场景词"],
]
write_table(ws2, 1, ["词类别", "定义", "说明"], cat_rows, widths=[10, 40, 50],
            title=f"{ENTITY} · 附件01 搜索词类别与体量档口径")
wb.save(os.path.join(ATT, "附件01_站内搜索流量词级明细台账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 低效流量判定规则与阈值
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "低效判定规则"
rule_rows = [
    ["W-LOW-01", "词级-高曝光低点击", "搜索UV≥800 且 CTR<4.00%",
     "搜索UV达标但商品点击率低于阈值，曝光未转化为点击", "1", "词级"],
    ["W-LOW-02", "词级-高点击低转化", "商品点击UV≥200 且 订单数/商品点击UV<1.20%",
     "点击UV达标但下单转化率低于阈值，点击未转化为订单", "2", "词级"],
    ["W-LOW-03", "词级-零结果词", "零结果次数≥30 且 零结果率≥50.00%",
     "搜索无有效结果页比例过高，搜索需求未被满足", "3", "词级"],
    ["P-LOW-01", "页级-高入口低点击", "入口UV≥20000 且 点击UV/入口UV<8.00%",
     "落地页入口UV达标但页内点击率低，流量未转化为站内行为", "1", "页级"],
    ["P-LOW-02", "页级-高点击低转化", "点击UV≥800 且 成交UV/点击UV<1.50%",
     "页内点击UV达标但成交转化率低，点击未转化为成交", "2", "页级"],
]
write_table(ws, 1, ["规则编号", "判定层级", "判定条件（量阈值含等号≥，率阈值严格小于<）", "判定含义", "优先级", "适用层级"],
            rule_rows, widths=[10, 18, 60, 46, 8, 8],
            title=f"{ENTITY} · 附件02 低效流量判定规则（{CALIBER_VER}，评估期{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：量阈值（UV/次数/件数）含等号即达标（≥）；率阈值严格小于（<）才判低效，恰等于阈值不判。"
                   "同一词/页可命中多条规则，低效判定=命中任一规则；命中规则数计全部命中。"])
ws2 = wb.create_sheet("阈值明细")
th_rows = [
    ["W-LOW-01", "搜索UV下限", "800", "UV", "含等号≥"],
    ["W-LOW-01", "CTR上限", "4.00%", "点击PV/曝光PV", "严格小于<"],
    ["W-LOW-02", "商品点击UV下限", "200", "UV", "含等号≥"],
    ["W-LOW-02", "转化率上限", "1.20%", "订单数/商品点击UV", "严格小于<"],
    ["W-LOW-03", "零结果次数下限", "30", "次", "含等号≥"],
    ["W-LOW-03", "零结果率下限", "50.00%", "零结果次数/搜索次数", "含等号≥"],
    ["P-LOW-01", "入口UV下限", "20000", "UV", "含等号≥"],
    ["P-LOW-01", "页内点击率上限", "8.00%", "点击UV/入口UV", "严格小于<"],
    ["P-LOW-02", "点击UV下限", "800", "UV", "含等号≥"],
    ["P-LOW-02", "成交转化率上限", "1.50%", "成交UV/点击UV", "严格小于<"],
]
write_table(ws2, 1, ["规则编号", "指标", "阈值", "指标口径", "边界语义"], th_rows,
            widths=[10, 22, 12, 30, 12],
            title=f"{ENTITY} · 附件02 阈值明细（{CALIBER_VER}）")
ws3 = wb.create_sheet("判定口径")
crit_rows = [
    ["低效判定", "词级/页级各自独立判定；命中任一规则→低效流量；全不命中→正常流量"],
    ["恰压线口径", "量阈值恰=下限判达标（如搜索UV恰=800、零结果率恰=50%）；率阈值恰=上限不判低效（如CTR恰=4.00%、CVR恰=1.20%）"],
    ["指标口径-CTR", "商品点击PV/商品曝光PV；分母为0时按0处理"],
    ["指标口径-CVR", "订单数/商品点击UV；分母为0时按0处理"],
    ["指标口径-零结果率", "零结果次数/搜索次数；分母为0时按0处理"],
    ["指标口径-页内点击率", "点击UV/入口UV；分母为0时按0处理"],
    ["指标口径-成交转化率", "成交UV/点击UV；分母为0时按0处理"],
    ["归因口径", "词级指标按搜索词归因；页级按落地页首次触点归因；渠道级按首次触达渠道归因；设备级按终端设备归因"],
    ["闭合口径", "订单数/成交件数/成交金额在词级→页级→渠道级→设备级四级台账间勾稽闭合（差=0）；UV类指标为各级去重口径，不要求跨级加总相等"],
    ["精度口径", "比例保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位；比率计算分母为0时结果按0"],
]
write_table(ws3, 1, ["判定主题", "口径说明"], crit_rows, widths=[18, 120],
            title=f"{ENTITY} · 附件02 判定口径与精度说明")
wb.save(os.path.join(ATT, "附件02_低效流量判定规则与阈值.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 页级/渠道级/设备级汇总台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "页级流量台账"
rows = []
for r in PAGES_D:
    rows.append([r["page_id"], r["name"], r["ptype"],
                 r["entry_uv"], r["click_uv"], r["conv_uv"],
                 r["orders"], r["items"], r["amount"],
                 f"页级分析/R{PAGES_D.index(r) + 2:04d}"])
write_table(ws, 1,
            ["页ID", "页面名称", "页面类型", "入口UV", "点击UV", "成交UV",
             "订单数", "成交件数", "成交金额元", "证据位置"],
            rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT},
            widths=[10, 30, 12, 11, 11, 11, 9, 10, 12, 26],
            title=f"{ENTITY} · 附件03 搜索流量页级台账（{len(PAGES_D)}个落地页，首次触点归因）",
            notes=["口径：入口UV=搜索流量落地页去重用户；点击UV=页内发生点击行为的去重用户；成交UV=页内产生成交的去重用户；"
                   "订单数/成交件数/成交金额与词级台账勾稽闭合。UV为去重口径，跨页不重复计数。"])
ws2 = wb.create_sheet("渠道汇总")
rows2 = []
for r in CHANNELS_D:
    rows2.append([r["ch_id"], r["name"], r["ctype"],
                  r["searches"], r["search_uv"], r["zero_cnt"],
                  r["exposure"], r["clicks_pv"], r["click_uv"],
                  r["orders"], r["items"], r["amount"],
                  f"渠道分析/R{CHANNELS_D.index(r) + 2:04d}"])
write_table(ws2, 1,
            ["渠道ID", "渠道名称", "渠道类型", "搜索次数", "搜索UV", "零结果次数",
             "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元", "证据位置"],
            rows2,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                  11: INT_FMT, 12: NUM2_FMT},
            widths=[10, 22, 12, 11, 11, 11, 12, 12, 12, 9, 10, 12, 26],
            title=f"{ENTITY} · 附件03 搜索流量渠道汇总（{len(CHANNELS_D)}个搜索来源渠道）",
            notes=["口径：渠道按首次触达归因互斥切分；搜索UV/点击UV为去重口径；计数列与词级台账勾稽闭合。"])
ws3 = wb.create_sheet("设备汇总")
rows3 = []
for r in DEVICES_D:
    rows3.append([r["dev_id"], r["name"],
                  r["searches"], r["search_uv"], r["zero_cnt"],
                  r["exposure"], r["clicks_pv"], r["click_uv"],
                  r["orders"], r["items"], r["amount"],
                  f"设备分析/R{DEVICES_D.index(r) + 2:04d}"])
write_table(ws3, 1,
            ["设备ID", "设备名称", "搜索次数", "搜索UV", "零结果次数",
             "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元", "证据位置"],
            rows3,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
                  9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT},
            widths=[10, 12, 11, 11, 11, 12, 12, 12, 9, 10, 12, 26],
            title=f"{ENTITY} · 附件03 搜索流量设备汇总（{len(DEVICES_D)}个终端设备）",
            notes=["口径：设备按终端类型互斥切分；计数列与词级台账勾稽闭合。"])
wb.save(os.path.join(ATT, "附件03_页级渠道级设备级汇总台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 词类别与页面类型基准指标
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "词类别基准"
cat_bench_rows = []
for cat, b in CAT_BENCH.items():
    n_words = sum(1 for r in WORDS if r["cat"] == cat)
    cat_bench_rows.append([cat, n_words, b["ctr"], b["cvr"], b["zr"],
                           "品类基准CTR", "品类基准CVR", "品类基准零结果率"])
write_table(ws, 1, ["词类别", "词数", "基准CTR", "基准CVR", "基准零结果率", "CTR口径", "CVR口径", "零结果率口径"],
            cat_bench_rows,
            fmts={3: RATIO6_FMT, 4: RATIO6_FMT, 5: RATIO6_FMT},
            widths=[10, 8, 12, 12, 14, 18, 18, 18],
            title=f"{ENTITY} · 附件04 词类别基准指标（{CALIBER_VER}）",
            notes=["口径：基准指标为同品类历史同期中位水平，用于交付物基准差对比列；CTR=点击PV/曝光PV，CVR=订单/点击UV，零结果率=零结果次数/搜索次数。"])
ws2 = wb.create_sheet("页面类型基准")
pt_rows = []
for pt, b in PTYPE_BENCH.items():
    n_pages = sum(1 for p in PAGES_D if p["ptype"] == pt)
    pt_rows.append([pt, n_pages, b["clk"], b["cvr"], "页内点击率基准", "成交转化率基准"])
write_table(ws2, 1, ["页面类型", "页数", "基准页内点击率", "基准成交转化率", "点击率口径", "转化率口径"],
            pt_rows, fmts={3: RATIO6_FMT, 4: RATIO6_FMT},
            widths=[14, 8, 18, 18, 18, 18],
            title=f"{ENTITY} · 附件04 页面类型基准指标（{CALIBER_VER}）",
            notes=["口径：页内点击率=点击UV/入口UV；成交转化率=成交UV/点击UV；基准为同类型页面历史同期中位水平。"])
ws3 = wb.create_sheet("评估目标")
goal_rows = [
    ["评估期", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "2026年9月全月"],
    ["评估对象", "站内搜索来源流量", "商城APP+微信小程序+PC站"],
    ["漏斗层级", "搜索UV→曝光PV→点击PV/点击UV→订单→件数→金额", "四级归因：词/页/渠道/设备"],
    ["低效识别", "词级3规则+页级2规则", "见附件02判定规则"],
    ["输出要求", "转化漏斗核算+归因分析+低效清单+优化建议", "交付物Excel方案"],
    ["基准版本", CALIBER_VER, "CTR-CAL-V3.2口径版本"],
]
write_table(ws3, 1, ["项目", "内容", "说明"], goal_rows, widths=[14, 50, 40],
            title=f"{ENTITY} · 附件04 评估目标与范围")
wb.save(os.path.join(ATT, "附件04_基准指标与评估目标.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 评估口径与数据勾稽说明
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估口径"
cal_rows = [
    ["评估期", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "2026年9月全月，30天"],
    ["商城范围", MALL, "APP+微信小程序+PC站三端"],
    ["数据基准日", REPORT_DATE, "数据出具日；评估期为2026-09全月"],
    ["复核节点", REVIEW_DATE, "优化建议复核与阈值校准节点"],
    ["搜索UV口径", "当月发起站内搜索的去重用户数", "同一用户多次搜索计1次UV、计多次搜索次数"],
    ["曝光/点击PV口径", "搜索结果页商品卡曝光/点击累计次数", "PV为累计口径，不去重"],
    ["点击UV口径", "点击商品的去重用户数", "UV为去重口径"],
    ["成交UV口径", "页内/词内产生成交的去重用户数", "UV为去重口径"],
    ["订单归因", "搜索词末次点击归因", "订单归属到最近一次搜索词点击"],
    ["页级归因", "落地页首次触点归因", "用户搜索流量首次落地页"],
    ["渠道归因", "首次触达渠道归因", "用户首次进入商城的搜索来源渠道"],
    ["设备归因", "终端设备互斥切分", "手机/PC/平板/其他"],
    ["勾稽要求", "订单数/成交件数/成交金额四级闭合（差=0）", "词→页→渠道→设备逐级汇总一致"],
    ["UV口径声明", "UV类指标为各级去重口径", "跨级不要求加总相等；计数列要求闭合"],
    ["零结果定义", "搜索后无有效结果页", "含词表未命中与结果为空两种情形"],
    ["低效规则版本", CALIBER_VER, "阈值与边界语义见附件02"],
]
write_table(ws, 1, ["项目", "口径内容", "说明"], cal_rows, fmts={2: DATE_FMT},
            widths=[18, 50, 50],
            title=f"{ENTITY} · 附件05 评估口径与数据勾稽说明",
            notes=["说明：本附件为评估口径唯一权威来源；交付物所有指标计算、归因与勾稽须严格按本口径执行。"])
ws2 = wb.create_sheet("数据来源")
src_rows = [
    ["词级台账", "附件01", "200个搜索词全月流量与成交明细"],
    ["页级台账", "附件03-页级流量台账", "48个落地页入口/点击/成交UV与订单"],
    ["渠道台账", "附件03-渠道汇总", "5个搜索来源渠道汇总"],
    ["设备台账", "附件03-设备汇总", "4个终端设备汇总"],
    ["判定规则", "附件02", "词级3规则+页级2规则与阈值"],
    ["基准指标", "附件04", "词类别/页面类型基准CTR/CVR/零结果率"],
]
write_table(ws2, 1, ["数据项", "来源附件", "内容"], src_rows, widths=[16, 24, 60],
            title=f"{ENTITY} · 附件05 数据来源索引")
wb.save(os.path.join(ATT, "附件05_评估口径与数据勾稽说明.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：站内搜索流量转化评估方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "评估结论总览"
ws_word = wb.create_sheet("词级转化明细")
ws_page = wb.create_sheet("页级转化明细")
ws_ch = wb.create_sheet("渠道设备对比")
ws_bench = wb.create_sheet("基准指标")
ws_low = wb.create_sheet("低效流量清单与优化建议")
ws_chk = wb.create_sheet("口径与勾稽校验")

WD = "'词级转化明细'"
PD = "'页级转化明细'"
CD = "'渠道设备对比'"
BD = "'基准指标'"
W_FIRST, W_LAST = 4, 4 + len(WORDS) - 1          # 4..203
P_FIRST, P_LAST = 4, 4 + len(PAGES_D) - 1        # 4..51
word_row = {r["wid"]: W_FIRST + i for i, r in enumerate(WORDS)}
page_row = {r["page_id"]: P_FIRST + i for i, r in enumerate(PAGES_D)}

# ---- Sheet 基准指标 ----
ws = ws_bench
ws.cell(row=1, column=1, value=f"{ENTITY} · {CALIBER_VER} 基准指标（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
put(ws, 3, 1, "词类别", bold=True, fill=HDR_FILL)
for ccol, h in enumerate(["基准CTR", "基准CVR", "基准零结果率"], 2):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (cat, b) in enumerate(CAT_BENCH.items(), 4):
    put(ws, ri, 1, cat)
    put(ws, ri, 2, b["ctr"], fmt=RATIO6_FMT)
    put(ws, ri, 3, b["cvr"], fmt=RATIO6_FMT)
    put(ws, ri, 4, b["zr"], fmt=RATIO6_FMT)
put(ws, 10, 1, "页面类型", bold=True, fill=HDR_FILL)
for ccol, h in enumerate(["基准页内点击率", "基准成交转化率"], 2):
    put(ws, 10, ccol, h, bold=True, fill=HDR_FILL)
for ri, (pt, b) in enumerate(PTYPE_BENCH.items(), 11):
    put(ws, ri, 1, pt)
    put(ws, ri, 2, b["clk"], fmt=RATIO6_FMT)
    put(ws, ri, 3, b["cvr"], fmt=RATIO6_FMT)
autowidth(ws, [14, 16, 14, 16])
wrap_all(ws)

# ---- Sheet 词级转化明细（29列 A-AC） ----
ws = ws_word
w_head = ["词ID", "搜索词", "词类别", "体量档", "搜索次数", "搜索UV", "零结果次数",
          "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元",
          "CTR", "搜索UV点击率", "CVR", "零结果率",
          "W-LOW-01标记", "W-LOW-02标记", "W-LOW-03标记", "低效判定", "命中规则数", "命中规则",
          "基准CTR", "CTR差", "基准CVR", "CVR差", "基准零结果率", "零结果率差"]
for ccol, h in enumerate(w_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 站内搜索流量词级转化明细（{len(WORDS)}词，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(w_head))
ws.row_dimensions[3].height = 32

def w_ratio(num_expr, den_expr, den_val, num_val):
    """返回 (公式, 缓存值)：num/den，分母0→0。缓存用 IEEE 双精度与 Excel 一致。"""
    if not den_val:
        return (f"=IF({den_expr}=0,0,{num_expr}/{den_expr})", 0.0)
    return (f"=IF({den_expr}=0,0,{num_expr}/{den_expr})", float(num_val) / float(den_val))

for i, r in enumerate(WORDS):
    rr = W_FIRST + i
    is_low, reasons = W_LOW[r["wid"]]
    ctr_f = float(r["clicks_pv"]) / float(r["exposure"]) if r["exposure"] else 0.0
    uvc_f = float(r["click_uv"]) / float(r["search_uv"]) if r["search_uv"] else 0.0
    cvr_f = float(r["orders"]) / float(r["click_uv"]) if r["click_uv"] else 0.0
    zr_f = float(r["zero_cnt"]) / float(r["searches"]) if r["searches"] else 0.0
    f01 = "是" if "W-LOW-01" in reasons else "否"
    f02 = "是" if "W-LOW-02" in reasons else "否"
    f03 = "是" if "W-LOW-03" in reasons else "否"
    verdict = "低效" if is_low else "正常"
    n_hit = len(reasons)
    hit_text = "+".join(reasons) if reasons else ""
    bench = CAT_BENCH[r["cat"]]
    vals = [
        r["wid"], r["term"], r["cat"], r["tier"],
        r["searches"], r["search_uv"], r["zero_cnt"],
        r["exposure"], r["clicks_pv"], r["click_uv"],
        r["orders"], r["items"], r["amount"],
        # N CTR
        w_ratio(f"I{rr}", f"H{rr}", r["exposure"], r["clicks_pv"]),
        # O 搜索UV点击率
        w_ratio(f"J{rr}", f"F{rr}", r["search_uv"], r["click_uv"]),
        # P CVR
        w_ratio(f"K{rr}", f"J{rr}", r["click_uv"], r["orders"]),
        # Q 零结果率
        w_ratio(f"G{rr}", f"E{rr}", r["searches"], r["zero_cnt"]),
        # R/S/T 规则标记
        (f'=IF(AND(F{rr}>=800,N{rr}<0.04),"是","否")', f01),
        (f'=IF(AND(J{rr}>=200,P{rr}<0.012),"是","否")', f02),
        (f'=IF(AND(G{rr}>=30,Q{rr}>=0.5),"是","否")', f03),
        # U 低效判定
        (f'=IF(OR(R{rr}="是",S{rr}="是",T{rr}="是"),"低效","正常")', verdict),
        # V 命中规则数
        (f'=COUNTIF(R{rr}:T{rr},"是")', n_hit),
        # W 命中规则
        (f'=IF(U{rr}="正常","",SUBSTITUTE(TRIM('
         f'IF(R{rr}="是","W-LOW-01 ","")&IF(S{rr}="是","W-LOW-02 ","")&'
         f'IF(T{rr}="是","W-LOW-03 ",""))," ","+"))', hit_text),
        # X 基准CTR (VLOOKUP col2)
        (f"=VLOOKUP(C{rr},{BD}!$A$4:$D$8,2,FALSE)", bench["ctr"]),
        # Y CTR差
        (f"=N{rr}-X{rr}", ctr_f - float(bench["ctr"])),
        # Z 基准CVR (col3)
        (f"=VLOOKUP(C{rr},{BD}!$A$4:$D$8,3,FALSE)", bench["cvr"]),
        # AA CVR差
        (f"=P{rr}-Z{rr}", cvr_f - float(bench["cvr"])),
        # AB 基准零结果率 (col4)
        (f"=VLOOKUP(C{rr},{BD}!$A$4:$D$8,4,FALSE)", bench["zr"]),
        # AC 零结果率差
        (f"=Q{rr}-AB{rr}", zr_f - float(bench["zr"])),
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
            11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT,
            14: PCT6_FMT, 15: PCT6_FMT, 16: PCT6_FMT, 17: PCT6_FMT,
            22: INT_FMT,
            24: PCT6_FMT, 25: PCT6_FMT, 26: PCT6_FMT, 27: PCT6_FMT, 28: PCT6_FMT, 29: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, rr, col, val, fmt=fmts.get(col))
autowidth(ws, [9, 38, 9, 8, 10, 10, 10, 11, 11, 11, 8, 9, 11,
               11, 12, 10, 10, 11, 11, 11, 9, 9, 20, 10, 9, 10, 9, 12, 11])
wrap_all(ws)
print("word sheet done")

# ---- Sheet 页级转化明细（22列 A-V） ----
ws = ws_page
p_head = ["页ID", "页面名称", "页面类型", "入口UV", "点击UV", "成交UV",
          "订单数", "成交件数", "成交金额元",
          "页内点击率", "成交转化率",
          "P-LOW-01标记", "P-LOW-02标记", "低效判定", "命中规则数", "命中规则",
          "基准页内点击率", "点击率差", "基准成交转化率", "转化率差",
          "入口UV占比", "金额占比"]
for ccol, h in enumerate(p_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 搜索流量页级转化明细（{len(PAGES_D)}页，首次触点归因，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(p_head))
ws.row_dimensions[3].height = 32

tot_entry = sum(r["entry_uv"] for r in PAGES_D)
tot_page_amt = sum((r["amount"] for r in PAGES_D), D(0))
for i, r in enumerate(PAGES_D):
    rr = P_FIRST + i
    is_low, reasons = P_LOW[r["page_id"]]
    clk = D(r["click_uv"]) / D(r["entry_uv"]) if r["entry_uv"] else D(0)
    cvr = D(r["conv_uv"]) / D(r["click_uv"]) if r["click_uv"] else D(0)
    clk_f = float(r["click_uv"]) / float(r["entry_uv"]) if r["entry_uv"] else 0.0
    cvr_f = float(r["conv_uv"]) / float(r["click_uv"]) if r["click_uv"] else 0.0
    f01 = "是" if "P-LOW-01" in reasons else "否"
    f02 = "是" if "P-LOW-02" in reasons else "否"
    verdict = "低效" if is_low else "正常"
    n_hit = len(reasons)
    hit_text = "+".join(reasons) if reasons else ""
    bench = PTYPE_BENCH[r["ptype"]]
    vals = [
        r["page_id"], r["name"], r["ptype"],
        r["entry_uv"], r["click_uv"], r["conv_uv"],
        r["orders"], r["items"], r["amount"],
        # J 页内点击率
        (f"=IF(D{rr}=0,0,E{rr}/D{rr})", clk_f),
        # K 成交转化率
        (f"=IF(E{rr}=0,0,F{rr}/E{rr})", cvr_f),
        # L/M 规则标记
        (f'=IF(AND(D{rr}>=20000,J{rr}<0.08),"是","否")', f01),
        (f'=IF(AND(E{rr}>=800,K{rr}<0.015),"是","否")', f02),
        # N 低效判定
        (f'=IF(OR(L{rr}="是",M{rr}="是"),"低效","正常")', verdict),
        # O 命中规则数
        (f'=COUNTIF(L{rr}:M{rr},"是")', n_hit),
        # P 命中规则
        (f'=IF(N{rr}="正常","",SUBSTITUTE(TRIM('
         f'IF(L{rr}="是","P-LOW-01 ","")&IF(M{rr}="是","P-LOW-02 ",""))," ","+"))', hit_text),
        # Q 基准页内点击率 (VLOOKUP col2)
        (f"=VLOOKUP(C{rr},{BD}!$A$11:$C$16,2,FALSE)", bench["clk"]),
        # R 点击率差
        (f"=J{rr}-Q{rr}", clk_f - float(bench["clk"])),
        # S 基准成交转化率 (col3)
        (f"=VLOOKUP(C{rr},{BD}!$A$11:$C$16,3,FALSE)", bench["cvr"]),
        # T 转化率差
        (f"=K{rr}-S{rr}", cvr_f - float(bench["cvr"])),
        # U 入口UV占比
        (f"=IF(SUM($D${P_FIRST}:$D${P_LAST})=0,0,D{rr}/SUM($D${P_FIRST}:$D${P_LAST}))",
         float(r["entry_uv"]) / float(tot_entry) if tot_entry else 0.0),
        # V 金额占比
        (f"=IF(SUM($I${P_FIRST}:$I${P_LAST})=0,0,I{rr}/SUM($I${P_FIRST}:$I${P_LAST}))",
         float(r["amount"]) / float(tot_page_amt) if tot_page_amt else 0.0),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: PCT6_FMT, 11: PCT6_FMT,
            15: INT_FMT,
            17: PCT6_FMT, 18: PCT6_FMT, 19: PCT6_FMT, 20: PCT6_FMT,
            21: PCT6_FMT, 22: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, rr, col, val, fmt=fmts.get(col))
# 合计行
tr = P_LAST + 1
put(ws, tr, 1, "合计", bold=True)
for col, key in ((4, "entry_uv"), (5, "click_uv"), (6, "conv_uv"), (7, "orders"), (8, "items")):
    put(ws, tr, col, (f"=SUM({get_column_letter(col)}{P_FIRST}:{get_column_letter(col)}{P_LAST})",
                      sum(r[key] for r in PAGES_D)), fmt=INT_FMT, bold=True)
put(ws, tr, 9, (f"=SUM(I{P_FIRST}:I{P_LAST})", q2(tot_page_amt)), fmt=NUM2_FMT, bold=True)
put(ws, tr, 21, (f"=SUM(U{P_FIRST}:U{P_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, tr, 22, (f"=SUM(V{P_FIRST}:V{P_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
autowidth(ws, [9, 30, 12, 10, 10, 10, 8, 9, 11, 11, 10, 11, 11, 9, 9, 18, 12, 9, 12, 9, 10, 9])
wrap_all(ws)
print("page sheet done")

# ---- Sheet 渠道设备对比 ----
ws = ws_ch
ws.cell(row=1, column=1, value=f"{ENTITY} · 搜索流量渠道与设备对比（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}，首次触达/终端归因）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
ch_head = ["渠道ID", "渠道名称", "渠道类型", "搜索次数", "搜索UV", "零结果次数",
           "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元",
           "CTR", "CVR", "零结果率", "订单占比", "金额占比"]
for ccol, h in enumerate(ch_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS_D) - 1     # 4..8
for i, r in enumerate(CHANNELS_D):
    rr = CH_FIRST + i
    ctr_f = float(r["clicks_pv"]) / float(r["exposure"]) if r["exposure"] else 0.0
    cvr_f = float(r["orders"]) / float(r["click_uv"]) if r["click_uv"] else 0.0
    zr_f = float(r["zero_cnt"]) / float(r["searches"]) if r["searches"] else 0.0
    vals = [
        r["ch_id"], r["name"], r["ctype"],
        r["searches"], r["search_uv"], r["zero_cnt"],
        r["exposure"], r["clicks_pv"], r["click_uv"],
        r["orders"], r["items"], r["amount"],
        (f"=IF(G{rr}=0,0,H{rr}/G{rr})", ctr_f),
        (f"=IF(I{rr}=0,0,J{rr}/I{rr})", cvr_f),
        (f"=IF(D{rr}=0,0,F{rr}/D{rr})", zr_f),
        (f"=IF(SUM($J${CH_FIRST}:$J${CH_LAST})=0,0,J{rr}/SUM($J${CH_FIRST}:$J${CH_LAST}))",
         float(r["orders"]) / float(TOTALS["orders"]) if TOTALS["orders"] else 0.0),
        (f"=IF(SUM($L${CH_FIRST}:$L${CH_LAST})=0,0,L{rr}/SUM($L${CH_FIRST}:$L${CH_LAST}))",
         float(r["amount"]) / float(TOTALS["amount"]) if TOTALS["amount"] else 0.0),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
            10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT,
            13: PCT6_FMT, 14: PCT6_FMT, 15: PCT6_FMT, 16: PCT6_FMT, 17: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, rr, col, val, fmt=fmts.get(col))
tr = CH_LAST + 1
put(ws, tr, 1, "渠道合计", bold=True)
for col, key in ((4, "searches"), (5, "search_uv"), (6, "zero_cnt"), (7, "exposure"),
                 (8, "clicks_pv"), (9, "click_uv"), (10, "orders"), (11, "items")):
    put(ws, tr, col, (f"=SUM({get_column_letter(col)}{CH_FIRST}:{get_column_letter(col)}{CH_LAST})",
                      sum(r[key] for r in CHANNELS_D)), fmt=INT_FMT, bold=True)
put(ws, tr, 12, (f"=SUM(L{CH_FIRST}:L{CH_LAST})", q2(TOTALS["amount"])), fmt=NUM2_FMT, bold=True)
put(ws, tr, 16, (f"=SUM(P{CH_FIRST}:P{CH_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, tr, 17, (f"=SUM(Q{CH_FIRST}:Q{CH_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
# 设备块
dv_head_row = tr + 2
put(ws, dv_head_row, 1, "设备ID", bold=True, fill=HDR_FILL)
dv_head = ["设备ID", "设备名称", "搜索次数", "搜索UV", "零结果次数",
           "商品曝光PV", "商品点击PV", "商品点击UV", "订单数", "成交件数", "成交金额元",
           "CTR", "CVR", "零结果率", "订单占比", "金额占比"]
for ccol, h in enumerate(dv_head, 1):
    put(ws, dv_head_row, ccol, h, bold=True, fill=HDR_FILL)
DV_FIRST = dv_head_row + 1
DV_LAST = DV_FIRST + len(DEVICES_D) - 1
for i, r in enumerate(DEVICES_D):
    rr = DV_FIRST + i
    ctr_f = float(r["clicks_pv"]) / float(r["exposure"]) if r["exposure"] else 0.0
    cvr_f = float(r["orders"]) / float(r["click_uv"]) if r["click_uv"] else 0.0
    zr_f = float(r["zero_cnt"]) / float(r["searches"]) if r["searches"] else 0.0
    vals = [
        r["dev_id"], r["name"],
        r["searches"], r["search_uv"], r["zero_cnt"],
        r["exposure"], r["clicks_pv"], r["click_uv"],
        r["orders"], r["items"], r["amount"],
        (f"=IF(F{rr}=0,0,G{rr}/F{rr})", ctr_f),
        (f"=IF(H{rr}=0,0,I{rr}/H{rr})", cvr_f),
        (f"=IF(C{rr}=0,0,E{rr}/C{rr})", zr_f),
        (f"=IF(SUM($I${DV_FIRST}:$I${DV_LAST})=0,0,I{rr}/SUM($I${DV_FIRST}:$I${DV_LAST}))",
         float(r["orders"]) / float(TOTALS["orders"]) if TOTALS["orders"] else 0.0),
        (f"=IF(SUM($K${DV_FIRST}:$K${DV_LAST})=0,0,K{rr}/SUM($K${DV_FIRST}:$K${DV_LAST}))",
         float(r["amount"]) / float(TOTALS["amount"]) if TOTALS["amount"] else 0.0),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT,
            12: PCT6_FMT, 13: PCT6_FMT, 14: PCT6_FMT, 15: PCT6_FMT, 16: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, rr, col, val, fmt=fmts.get(col))
dtr = DV_LAST + 1
put(ws, dtr, 1, "设备合计", bold=True)
for col, key in ((3, "searches"), (4, "search_uv"), (5, "zero_cnt"), (6, "exposure"),
                 (7, "clicks_pv"), (8, "click_uv"), (9, "orders"), (10, "items")):
    put(ws, dtr, col, (f"=SUM({get_column_letter(col)}{DV_FIRST}:{get_column_letter(col)}{DV_LAST})",
                       sum(r[key] for r in DEVICES_D)), fmt=INT_FMT, bold=True)
put(ws, dtr, 11, (f"=SUM(K{DV_FIRST}:K{DV_LAST})", q2(TOTALS["amount"])), fmt=NUM2_FMT, bold=True)
put(ws, dtr, 15, (f"=SUM(O{DV_FIRST}:O{DV_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, dtr, 16, (f"=SUM(P{DV_FIRST}:P{DV_LAST})", 1.0), fmt=PCT6_FMT, bold=True)
autowidth(ws, [9, 22, 12, 10, 10, 10, 11, 11, 11, 8, 9, 11, 10, 9, 10, 9, 9])
wrap_all(ws)
print("channel/device sheet done")

# ---- Sheet 低效流量清单与优化建议 ----
RULE_HINT = {
    "W-LOW-01": "搜索UV达标但CTR低于4.00%，曝光未有效转化为点击",
    "W-LOW-02": "商品点击UV达标但订单转化率低于1.20%，点击未转化为订单",
    "W-LOW-03": "零结果率≥50%，搜索需求未被有效满足",
    "P-LOW-01": "入口UV达标但页内点击率低于8.00%，流量未转化为站内行为",
    "P-LOW-02": "点击UV达标但成交转化率低于1.50%，点击未转化为成交",
}
RULE_ADVICE = {
    "W-LOW-01": "优化搜索结果页商品卡标题/主图/价格锚点与相关性，提升CTR至品类基准以上；核查该词搜索结果竞争与广告位",
    "W-LOW-02": "核查落地页价格力/库存/SKU齐全度/评价，优化商详加购引导；排查低价引流款断码与SKU缺货",
    "W-LOW-03": "补充同义词/属性词映射与相关商品召回；在搜索建议中引导至品类页或活动专题页",
    "P-LOW-01": "优化落地页首屏布局、搜索框入口与商品瀑布流排序，降低跳出率",
    "P-LOW-02": "优化页面商品推荐、价格竞争力与评价展示，提升页内成交转化",
}
ws = ws_low
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 低效流量清单与优化建议（词级{len(w_low_rows)}词+页级{len(p_low_rows)}页，{CALIBER_VER}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
lh = ["层级", "对象ID", "对象名称", "分类", "命中规则", "关键UV指标", "点击UV",
      "订单数", "成交金额元", "核心比率", "低效说明", "优化建议"]
for ccol, h in enumerate(lh, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
L_FIRST = 4
li = L_FIRST
# 词级低效行（按命中规则数降序、成交金额降序）
w_sorted = sorted(w_low_rows, key=lambda r: (-len(r["reasons"]), -float(r["amount"])))
for r in w_sorted:
    rr = word_row[r["wid"]]
    reasons = r["reasons"]
    hit_text = "+".join(reasons)
    hint = "；".join(RULE_HINT[x] for x in reasons)
    advice = "；".join(dict.fromkeys(RULE_ADVICE[x] for x in reasons))
    uv_val = r["search_uv"]
    clk_val = r["click_uv"]
    ord_val = r["orders"]
    amt_val = r["amount"]
    rate_val = D(r["clicks_pv"]) / D(r["exposure"]) if r["exposure"] else D(0)
    vals = [
        "词级", r["wid"],
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},2,FALSE)", r["term"]),
        r["cat"],
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},23,FALSE)", hit_text),
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},6,FALSE)", uv_val),
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},10,FALSE)", clk_val),
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},11,FALSE)", ord_val),
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},13,FALSE)", amt_val),
        (f"=VLOOKUP(B{li},{WD}!$A${W_FIRST}:$AC${W_LAST},14,FALSE)", float(rate_val)),
        hint, advice,
    ]
    fmts = {6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, li, col, val, fmt=fmts.get(col))
    li += 1
# 页级低效行
p_sorted = sorted(p_low_rows, key=lambda r: (-len(r["reasons"]), -float(r["amount"])))
for r in p_sorted:
    rr = page_row[r["page_id"]]
    reasons = r["reasons"]
    hit_text = "+".join(reasons)
    hint = "；".join(RULE_HINT[x] for x in reasons)
    advice = "；".join(dict.fromkeys(RULE_ADVICE[x] for x in reasons))
    clk_val = D(r["click_uv"]) / D(r["entry_uv"]) if r["entry_uv"] else D(0)
    vals = [
        "页级", r["page_id"],
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},2,FALSE)", r["name"]),
        r["ptype"],
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},16,FALSE)", hit_text),
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},4,FALSE)", r["entry_uv"]),
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},5,FALSE)", r["click_uv"]),
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},7,FALSE)", r["orders"]),
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},9,FALSE)", r["amount"]),
        (f"=VLOOKUP(B{li},{PD}!$A${P_FIRST}:$V${P_LAST},10,FALSE)", float(clk_val)),
        hint, advice,
    ]
    fmts = {6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, li, col, val, fmt=fmts.get(col))
    li += 1
L_LAST = li - 1
ltr = L_LAST + 1
put(ws, ltr, 1, "清单合计", bold=True)
put(ws, ltr, 2, (f"=COUNTA(B{L_FIRST}:B{L_LAST})", len(w_low_rows) + len(p_low_rows)),
    fmt=INT_FMT, bold=True)
put(ws, ltr, 3, "其中词级", bold=True)
put(ws, ltr, 4, (f'=COUNTIF(A{L_FIRST}:A{L_LAST},"词级")', len(w_low_rows)), fmt=INT_FMT, bold=True)
put(ws, ltr, 5, "页级", bold=True)
put(ws, ltr, 6, (f'=COUNTIF(A{L_FIRST}:A{L_LAST},"页级")', len(p_low_rows)), fmt=INT_FMT, bold=True)
put(ws, ltr + 1, 1, "闭合校验", bold=True)
put(ws, ltr + 1, 2, (f"=B{ltr}-COUNTIF({WD}!$U${W_FIRST}:$U${W_LAST},\"低效\")"
                    f"-COUNTIF({PD}!$N${P_FIRST}:$N${P_LAST},\"低效\")", 0), fmt=INT_FMT, bold=True)
put(ws, ltr + 1, 11, "清单行数=词级低效+页级低效（差=0）", bold=True)
autowidth(ws, [8, 10, 30, 10, 18, 11, 10, 8, 11, 11, 60, 70])
wrap_all(ws)
print("low sheet done")

# ---- Sheet 评估结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PERIOD_START.isoformat()}~{PERIOD_END.isoformat()} 站内搜索流量转化评估结论总览（{CALIBER_VER}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

w_orders_low = sum(r["orders"] for r in w_low_rows)
w_amt_low = q2(sum((r["amount"] for r in w_low_rows), D(0)))
p_orders_low = sum(r["orders"] for r in p_low_rows)
p_amt_low = q2(sum((r["amount"] for r in p_low_rows), D(0)))

def S(ref):  # SUM over word col letter
    return f"=SUM({WD}!${ref}${W_FIRST}:${ref}${W_LAST})"
def SC(ref):  # SUM over channel col letter (D..K region rows 4-8)
    return f"=SUM({CD}!${ref}${CH_FIRST}:${ref}${CH_LAST})"
def SD(ref):  # SUM over device col letter (C..J region rows DV_FIRST..DV_LAST)
    return f"=SUM({CD}!${ref}${DV_FIRST}:${ref}${DV_LAST})"

summary_rows = [
    ("词级台账词数", (f"=COUNTA({WD}!$A${W_FIRST}:$A${W_LAST})", len(WORDS)), "个", "附件01词级明细"),
    ("页级台账页数", (f"=COUNTA({PD}!$A${P_FIRST}:$A${P_LAST})", len(PAGES_D)), "个", "附件03页级台账"),
    ("搜索来源渠道数", (f"=COUNTA({CD}!$A${CH_FIRST}:$A${CH_LAST})", len(CHANNELS_D)), "个", "首次触达归因"),
    ("终端设备数", (f"=COUNTA({CD}!$A${DV_FIRST}:$A${DV_LAST})", len(DEVICES_D)), "个", "互斥切分"),
    ("搜索次数合计", (S("E"), TOTALS["searches"]), "次", "词级加总"),
    ("搜索UV合计", (S("F"), TOTALS["search_uv"]), "UV", "去重口径"),
    ("商品曝光PV合计", (S("H"), TOTALS["exposure"]), "PV", "累计口径"),
    ("商品点击PV合计", (S("I"), TOTALS["clicks_pv"]), "PV", "累计口径"),
    ("商品点击UV合计", (S("J"), TOTALS["click_uv"]), "UV", "去重口径"),
    ("订单数合计", (S("K"), TOTALS["orders"]), "单", "末次点击归因"),
    ("成交件数合计", (S("L"), TOTALS["items"]), "件", "订单展开"),
    ("成交金额合计", (S("M"), TOTALS["amount"]), "元", "ROUND_HALF_UP 2位"),
    ("整体CTR", (f"=ROUND(SUM({WD}!$I${W_FIRST}:$I${W_LAST})/SUM({WD}!$H${W_FIRST}:$H${W_LAST}),6)",
                 float(q6(D(TOTALS["clicks_pv"]) / D(TOTALS["exposure"])))), "比例", "点击PV/曝光PV"),
    ("整体搜索UV点击率", (f"=ROUND(SUM({WD}!$J${W_FIRST}:$J${W_LAST})/SUM({WD}!$F${W_FIRST}:$F${W_LAST}),6)",
                        float(q6(D(TOTALS["click_uv"]) / D(TOTALS["search_uv"])))), "比例", "点击UV/搜索UV"),
    ("整体CVR", (f"=ROUND(SUM({WD}!$K${W_FIRST}:$K${W_LAST})/SUM({WD}!$J${W_FIRST}:$J${W_LAST}),6)",
                float(q6(D(TOTALS["orders"]) / D(TOTALS["click_uv"])))), "比例", "订单数/点击UV"),
    ("整体零结果率", (f"=ROUND(SUM({WD}!$G${W_FIRST}:$G${W_LAST})/SUM({WD}!$E${W_FIRST}:$E${W_LAST}),6)",
                    float(q6(D(TOTALS["zero_cnt"]) / D(TOTALS["searches"])))), "比例", "零结果次数/搜索次数"),
    ("搜索UV→订单转化率", (f"=ROUND(SUM({WD}!$K${W_FIRST}:$K${W_LAST})/SUM({WD}!$F${W_FIRST}:$F${W_LAST}),6)",
                        float(q6(D(TOTALS["orders"]) / D(TOTALS["search_uv"])))), "比例", "订单数/搜索UV"),
    ("词级低效词数", (f"=COUNTIF({WD}!$U${W_FIRST}:$U${W_LAST},\"低效\")", len(w_low_rows)), "个", "命中任一词级规则"),
    ("词级正常词数", (f"=COUNTIF({WD}!$U${W_FIRST}:$U${W_LAST},\"正常\")", len(WORDS) - len(w_low_rows)), "个", "三规则全不命中"),
    ("词级低效占比", ("=ROUND(B21/B4,6)", float(q6(D(len(w_low_rows)) / D(len(WORDS))))), "比例", "低效词/总词数"),
    ("W-LOW-01命中词数", (f"=COUNTIF({WD}!$R${W_FIRST}:$R${W_LAST},\"是\")", len(w_low01)), "个", "高曝光低点击"),
    ("W-LOW-02命中词数", (f"=COUNTIF({WD}!$S${W_FIRST}:$S${W_LAST},\"是\")", len(w_low02)), "个", "高点击低转化"),
    ("W-LOW-03命中词数", (f"=COUNTIF({WD}!$T${W_FIRST}:$T${W_LAST},\"是\")", len(w_low03)), "个", "零结果词"),
    ("词级命中规则总次数", (f"=SUM({WD}!$V${W_FIRST}:$V${W_LAST})",
                           sum(len(r["reasons"]) for r in w_low_rows)), "次", "复合命中计多次"),
    ("页级低效页数", (f"=COUNTIF({PD}!$N${P_FIRST}:$N${P_LAST},\"低效\")", len(p_low_rows)), "个", "命中任一页级规则"),
    ("页级正常页数", (f"=COUNTIF({PD}!$N${P_FIRST}:$N${P_LAST},\"正常\")", len(PAGES_D) - len(p_low_rows)), "个", "两规则全不命中"),
    ("P-LOW-01命中页数", (f"=COUNTIF({PD}!$L${P_FIRST}:$L${P_LAST},\"是\")", len(p_low01)), "个", "高入口低点击"),
    ("P-LOW-02命中页数", (f"=COUNTIF({PD}!$M${P_FIRST}:$M${P_LAST},\"是\")", len(p_low02)), "个", "高点击低转化"),
    ("页级低效占比", ("=ROUND(B28/B5,6)", float(q6(D(len(p_low_rows)) / D(len(PAGES_D))))), "比例", "低效页/总页数"),
    ("词级低效订单数", (f"=SUMIFS({WD}!$K${W_FIRST}:$K${W_LAST},{WD}!$U${W_FIRST}:$U${W_LAST},\"低效\")", w_orders_low), "单", "低效词归因订单"),
    ("词级低效金额", (f"=SUMIFS({WD}!$M${W_FIRST}:$M${W_LAST},{WD}!$U${W_FIRST}:$U${W_LAST},\"低效\")", w_amt_low), "元", "低效词归因金额"),
    ("词级低效订单占比", ("=ROUND(B33/B13,6)", float(q6(D(w_orders_low) / D(TOTALS["orders"])))), "比例", "低效词订单/总订单"),
    ("词级低效金额占比", (f"=ROUND(B{34}/B{15},6)", float(q6(w_amt_low / TOTALS["amount"]))), "比例", "低效词金额/总金额"),
    ("页级低效订单数", (f"=SUMIFS({PD}!$G${P_FIRST}:$G${P_LAST},{PD}!$N${P_FIRST}:$N${P_LAST},\"低效\")", p_orders_low), "单", "低效页归因订单"),
    ("页级低效金额", (f"=SUMIFS({PD}!$I${P_FIRST}:$I${P_LAST},{PD}!$N${P_FIRST}:$N${P_LAST},\"低效\")", p_amt_low), "元", "低效页归因金额"),
    ("渠道订单合计", (SC("J"), TOTALS["orders"]), "单", "渠道加总=词级"),
    ("设备订单合计", (SD("I"), TOTALS["orders"]), "单", "设备加总=词级"),
    ("订单勾稽差-词vs页", (f"=ROUND(SUM({WD}!$K${W_FIRST}:$K${W_LAST})-SUM({PD}!$G${P_FIRST}:$G${P_LAST}),2)", 0.0), "单", "应=0"),
    ("金额勾稽差-词vs页", (f"=ROUND(SUM({WD}!$M${W_FIRST}:$M${W_LAST})-SUM({PD}!$I${P_FIRST}:$I${P_LAST}),2)", 0.0), "元", "应=0"),
    ("订单勾稽差-词vs渠道", (f"=ROUND(SUM({WD}!$K${W_FIRST}:$K${W_LAST})-{SC('J')},2)", 0.0), "单", "应=0"),
    ("订单勾稽差-词vs设备", (f"=ROUND(SUM({WD}!$K${W_FIRST}:$K${W_LAST})-{SD('I')},2)", 0.0), "单", "应=0"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            unit = row[2]
            if unit == "比例":
                fmt = PCT6_FMT
            elif unit == "元":
                fmt = NUM2_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 8, 40])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet 口径与勾稽校验 ----
ws = ws_chk
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 口径与勾稽校验（词级→页级→渠道级→设备级，{CALIBER_VER}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
ws.cell(row=3, column=1, value="一、四级台账勾稽校验").font = Font(bold=True, size=11)
chk_head = ["指标", "词级合计", "页级合计", "渠道合计", "设备合计", "词vs页差", "词vs渠道差", "词vs设备差", "结论"]
for ccol, h in enumerate(chk_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
# (指标, 词级公式, 页级公式, 渠道公式, 设备公式, 页级是否适用, 词级缓存, 页级缓存, 渠道缓存, 设备缓存)
recon_rows = [
    ("订单数",
     f"=SUM({WD}!$K${W_FIRST}:$K${W_LAST})", f"=SUM({PD}!$G${P_FIRST}:$G${P_LAST})",
     SC("J"), SD("I"), True,
     TOTALS["orders"], TOTALS["orders"], TOTALS["orders"], TOTALS["orders"]),
    ("成交件数",
     f"=SUM({WD}!$L${W_FIRST}:$L${W_LAST})", f"=SUM({PD}!$H${P_FIRST}:$H${P_LAST})",
     SC("K"), SD("J"), True,
     TOTALS["items"], TOTALS["items"], TOTALS["items"], TOTALS["items"]),
    ("成交金额元",
     f"=SUM({WD}!$M${W_FIRST}:$M${W_LAST})", f"=SUM({PD}!$I${P_FIRST}:$I${P_LAST})",
     SC("L"), SD("K"), True,
     TOTALS["amount"], q2(TOTALS["amount"]), q2(TOTALS["amount"]), q2(TOTALS["amount"])),
    ("搜索次数",
     f"=SUM({WD}!$E${W_FIRST}:$E${W_LAST})", None,
     SC("D"), SD("C"), False,
     TOTALS["searches"], None, TOTALS["searches"], TOTALS["searches"]),
    ("搜索UV",
     f"=SUM({WD}!$F${W_FIRST}:$F${W_LAST})", None,
     SC("E"), SD("D"), False,
     TOTALS["search_uv"], None, TOTALS["search_uv"], TOTALS["search_uv"]),
    ("商品曝光PV",
     f"=SUM({WD}!$H${W_FIRST}:$H${W_LAST})", None,
     SC("G"), SD("F"), False,
     TOTALS["exposure"], None, TOTALS["exposure"], TOTALS["exposure"]),
    ("商品点击PV",
     f"=SUM({WD}!$I${W_FIRST}:$I${W_LAST})", None,
     SC("H"), SD("G"), False,
     TOTALS["clicks_pv"], None, TOTALS["clicks_pv"], TOTALS["clicks_pv"]),
    ("商品点击UV",
     f"=SUM({WD}!$J${W_FIRST}:$J${W_LAST})", None,
     SC("I"), SD("H"), False,
     TOTALS["click_uv"], None, TOTALS["click_uv"], TOTALS["click_uv"]),
]
for ri, (name, fw, fp, fc, fd, p_ok, cw, cp, cc, cd) in enumerate(recon_rows, 5):
    put(ws, ri, 1, name)
    put(ws, ri, 2, (fw, cw), fmt=NUM2_FMT if "金额" in name else INT_FMT)
    if p_ok:
        put(ws, ri, 3, (fp, cp), fmt=NUM2_FMT if "金额" in name else INT_FMT)
    else:
        put(ws, ri, 3, "—（页级UV为去重口径，不跨级加总）")
    put(ws, ri, 4, (fc, cc), fmt=NUM2_FMT if "金额" in name else INT_FMT)
    put(ws, ri, 5, (fd, cd), fmt=NUM2_FMT if "金额" in name else INT_FMT)
    # 差值列：页级不适用的写0说明
    if p_ok:
        put(ws, ri, 6, (f"=ROUND(B{ri}-C{ri},2)", 0.0), fmt=NUM2_FMT)
    else:
        put(ws, ri, 6, "—")
    put(ws, ri, 7, (f"=ROUND(B{ri}-D{ri},2)", 0.0), fmt=NUM2_FMT)
    put(ws, ri, 8, (f"=ROUND(B{ri}-E{ri},2)", 0.0), fmt=NUM2_FMT)
    put(ws, ri, 9, "闭合" if p_ok else "闭合（页级不适用）")
ws.cell(row=14, column=1, value="注：订单数/成交件数/成交金额在词→页→渠道→设备四级勾稽闭合（差=0）；"
        "搜索UV/曝光PV/点击PV/点击UV为去重或累计口径，页级入口UV为落地页去重口径，不要求跨级加总相等。").font = NOTE_FONT
ws.merge_cells(start_row=14, start_column=1, end_row=14, end_column=9)

# 二、恰压线判例核验
b1 = 16
ws.cell(row=b1, column=1, value="二、恰压线判例核验（阈值边界语义验证）").font = Font(bold=True, size=11)
bh = ["对象", "层级", "判例说明", "关键指标", "期望判定", "交付物判定", "判定依据"]
for ccol, h in enumerate(bh, 1):
    put(ws, b1 + 1, ccol, h, bold=True, fill=HDR_FILL)
term2wid = {r["term"]: r["wid"] for r in WORDS}
bw_expect = {"bw_lowctr_flag": "低效", "bw_ctr_eq4pct": "正常", "bw_lowcvr_flag": "低效",
             "bw_cvr_eq1p2": "正常", "bw_clickuv199": "正常", "bw_zero_eq": "低效",
             "bw_zero_cnt29": "正常", "bw_zero_rate40": "正常"}
bw_metric = {
    "bw_lowctr_flag": "搜索UV=800恰达标，CTR=398/10000=3.98%<4%",
    "bw_ctr_eq4pct": "搜索UV=800恰达标，CTR=400/10000=4.00%恰等→不判",
    "bw_lowcvr_flag": "点击UV=1000恰达标，CVR=11/1000=1.10%<1.20%",
    "bw_cvr_eq1p2": "点击UV=1000恰达标，CVR=12/1000=1.20%恰等→不判",
    "bw_clickuv199": "点击UV=199<200，CVR≈1.01%→量不达标不判",
    "bw_zero_eq": "零结果率=30/60=50%恰等且次数=30恰达标→判零结果词",
    "bw_zero_cnt29": "零结果率=29/58=50%恰等但次数=29<30→不判",
    "bw_zero_rate40": "零结果率=40/100=40%<50%（次数=40≥30）→不判",
}
bri = b1 + 2
for term, ov in BW.items():
    wid = term2wid[term]
    rr = word_row[wid]
    note = ov["note"]
    put(ws, bri, 1, term)
    put(ws, bri, 2, "词级")
    put(ws, bri, 3, bw_metric[note])
    put(ws, bri, 4, "见词级转化明细")
    put(ws, bri, 5, bw_expect[note])
    put(ws, bri, 6, (f"={WD}!U{rr}", "低效" if bw_expect[note] == "低效" else "正常"))
    put(ws, bri, 7, "量阈值≥达标、率阈值<判低效、恰等不判")
    bri += 1
pb_expect = {"pbw_lowclk_flag": "低效", "pbw_clk_eq8pct": "正常", "pbw_cvr_eq1p5": "正常",
             "pbw_lowcvr_flag2": "低效", "pbw_clickuv799": "正常"}
pb_metric = {
    "pbw_lowclk_flag": "入口UV=20000恰达标，点击率=1598/20000=7.99%<8%",
    "pbw_clk_eq8pct": "入口UV=20000恰达标，点击率=1600/20000=8.00%恰等→不判",
    "pbw_cvr_eq1p5": "点击UV=800恰达标，成交率=12/800=1.50%恰等→不判",
    "pbw_lowcvr_flag2": "点击UV=800恰达标，成交率=11/800=1.375%<1.50%",
    "pbw_clickuv799": "入口UV=9000<20000且点击UV=799<800→双量不达标不判",
}
for pid, ov in PBW.items():
    rr = page_row[pid]
    note = ov["note"]
    put(ws, bri, 1, PAGE_BY_ID[pid][1])
    put(ws, bri, 2, "页级")
    put(ws, bri, 3, pb_metric[note])
    put(ws, bri, 4, "见页级转化明细")
    put(ws, bri, 5, pb_expect[note])
    put(ws, bri, 6, (f"={PD}!N{rr}", "低效" if pb_expect[note] == "低效" else "正常"))
    put(ws, bri, 7, "量阈值≥达标、率阈值<判低效、恰等不判")
    bri += 1
# 三、口径声明
b2 = bri + 1
ws.cell(row=b2, column=1, value="三、口径声明").font = Font(bold=True, size=11)
calib_rows = [
    "搜索UV=当月发起站内搜索的去重用户数；搜索次数=搜索行为累计次数。",
    "商品曝光PV/点击PV为搜索结果页商品卡累计口径；商品点击UV/成交UV为去重口径。",
    "订单归因=搜索词末次点击归因；页级=落地页首次触点归因；渠道=首次触达渠道；设备=终端互斥。",
    "CTR=点击PV/曝光PV；CVR=订单数/商品点击UV；零结果率=零结果次数/搜索次数；页内点击率=点击UV/入口UV；成交转化率=成交UV/点击UV。",
    "量阈值含等号≥即达标；率阈值严格小于<才判低效；恰等于阈值不判。",
    "订单数/成交件数/成交金额四级勾稽闭合（差=0）；UV类指标为各级去重口径不跨级加总。",
    "比例保留6位小数；金额Decimal+ROUND_HALF_UP保留2位；比率分母为0按0处理。",
]
for i, t in enumerate(calib_rows):
    put(ws, b2 + 1 + i, 1, t)
    ws.merge_cells(start_row=b2 + 1 + i, start_column=1, end_row=b2 + 1 + i, end_column=9)
autowidth(ws, [18, 14, 14, 14, 14, 14, 14, 14, 30])
for rr_ in range(5, 5 + len(recon_rows)):
    ws.row_dimensions[rr_].height = 22
wrap_all(ws)
print("check sheet done")

# ============================================================
# 十一、交付物保存、公式缓存与语义校验
# ============================================================
deliverable_name = f"{ENTITY}_{PERIOD_START.strftime('%Y-%m')}_站内搜索流量转化评估方案.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，按规则逐项复算判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv["词级转化明细"]
    wsp = wbv["页级转化明细"]
    wss = wbv["评估结论总览"]
    # ---- 词级逐行复算 ----
    for i, r in enumerate(WORDS):
        rr = W_FIRST + i
        F = float(wsd.cell(rr, 6).value or 0)   # 搜索UV
        G = float(wsd.cell(rr, 7).value or 0)   # 零结果次数
        E = float(wsd.cell(rr, 5).value or 0)   # 搜索次数
        H = float(wsd.cell(rr, 8).value or 0)   # 曝光PV
        I = float(wsd.cell(rr, 9).value or 0)   # 点击PV
        J = float(wsd.cell(rr, 10).value or 0)  # 点击UV
        K = float(wsd.cell(rr, 11).value or 0)  # 订单数
        N = float(wsd.cell(rr, 14).value or 0)  # CTR
        P = float(wsd.cell(rr, 16).value or 0)  # CVR
        Q = float(wsd.cell(rr, 17).value or 0)  # 零结果率
        # 复算比率（容差1e-9）
        exp_n = I / H if H else 0.0
        exp_p = K / J if J else 0.0
        exp_q = G / E if E else 0.0
        if abs(N - exp_n) > 1e-9:
            errors.append(f"{r['wid']} CTR缓存{N}!=复算{exp_n}")
        if abs(P - exp_p) > 1e-9:
            errors.append(f"{r['wid']} CVR缓存{P}!=复算{exp_p}")
        if abs(Q - exp_q) > 1e-9:
            errors.append(f"{r['wid']} 零结果率缓存{Q}!=复算{exp_q}")
        # 复算规则标记
        exp = ["是" if (F >= 800 and N < 0.04) else "否",
               "是" if (J >= 200 and P < 0.012) else "否",
               "是" if (G >= 30 and Q >= 0.5) else "否"]
        for col, ev in ((18, exp[0]), (19, exp[1]), (20, exp[2])):
            got = wsd.cell(rr, col).value
            if got != ev:
                errors.append(f"{r['wid']} 规则标记列{col}缓存{got!r}!={ev!r}")
        exp_verdict = "低效" if any(v == "是" for v in exp) else "正常"
        if wsd.cell(rr, 21).value != exp_verdict:
            errors.append(f"{r['wid']} 低效判定缓存错误")
        exp_hits = sum(1 for v in exp if v == "是")
        if int(wsd.cell(rr, 22).value or 0) != exp_hits:
            errors.append(f"{r['wid']} 命中规则数缓存错误")
        exp_text = "+".join(x for x, v in zip(("W-LOW-01", "W-LOW-02", "W-LOW-03"), exp) if v == "是")
        got_text = wsd.cell(rr, 23).value or ""
        if got_text != exp_text:
            errors.append(f"{r['wid']} 命中规则缓存{got_text!r}!={exp_text!r}")
    # ---- 页级逐行复算 ----
    for i, r in enumerate(PAGES_D):
        rr = P_FIRST + i
        Dv = float(wsp.cell(rr, 4).value or 0)
        Ev = float(wsp.cell(rr, 5).value or 0)
        Fv = float(wsp.cell(rr, 6).value or 0)
        J = float(wsp.cell(rr, 10).value or 0)
        K = float(wsp.cell(rr, 11).value or 0)
        exp_j = Ev / Dv if Dv else 0.0
        exp_k = Fv / Ev if Ev else 0.0
        if abs(J - exp_j) > 1e-9:
            errors.append(f"{r['page_id']} 页内点击率缓存{J}!=复算{exp_j}")
        if abs(K - exp_k) > 1e-9:
            errors.append(f"{r['page_id']} 成交转化率缓存{K}!=复算{exp_k}")
        exp = ["是" if (Dv >= 20000 and J < 0.08) else "否",
               "是" if (Ev >= 800 and K < 0.015) else "否"]
        for col, ev in ((12, exp[0]), (13, exp[1])):
            got = wsp.cell(rr, col).value
            if got != ev:
                errors.append(f"{r['page_id']} 页级标记列{col}缓存{got!r}!={ev!r}")
        exp_verdict = "低效" if any(v == "是" for v in exp) else "正常"
        if wsp.cell(rr, 14).value != exp_verdict:
            errors.append(f"{r['page_id']} 页级低效判定缓存错误")
    # ---- 总览抽查 ----
    checks = {13: TOTALS["orders"], 15: float(TOTALS["amount"]),
              21: len(w_low_rows), 28: len(p_low_rows),
              41: 0.0, 42: 0.0, 43: 0.0, 44: 0.0}
    for row_idx, exp in checks.items():
        got = wss.cell(row_idx, 2).value
        if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
            if abs(float(got) - float(exp)) > 1e-6:
                errors.append(f"总览B{row_idx}缓存{got!r}!={exp!r}")
        elif got != exp:
            errors.append(f"总览B{row_idx}缓存{got!r}!={exp!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十二、附件公式误存扫描、spec/TASK/docs/stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()
ATTACH_LIST = "；".join(os.path.basename(p) for p in attachment_paths)


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


prompt = f"""你是{ENTITY}站内搜索运营中心的资深搜索流量分析专家。{MALL}2026年9月（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）站内搜索流量转化评估已完成数据归集，需要输出搜索流量转化评估方案：核算搜索UV→曝光→点击→成交漏斗、按词级/页级/渠道级/设备级四级归因分析转化、识别低效流量（高曝光低点击/高点击低转化/零结果词）并给出优化建议。请仅依据附件01-05独立完成评估，不要使用外部资料。

现提供：附件01站内搜索流量词级明细台账（{len(WORDS)}个搜索词全月流量与成交原始计数）、附件02低效流量判定规则与阈值（词级W-LOW-01~03、页级P-LOW-01~02、恰压线口径）、附件03页级/渠道级/设备级汇总台账（{len(PAGES_D)}个落地页+{len(CHANNELS_D)}个渠道+{len(DEVICES_D)}个设备）、附件04词类别与页面类型基准指标（{CALIBER_VER}）、附件05评估口径与数据勾稽说明。

必须完成的工作：
1. 建立{len(WORDS)}个搜索词索引，核对词类别/体量档/证据位置与字段口径；确认词级台账闭合（搜索次数/搜索UV/曝光PV/点击PV/点击UV/订单数/成交件数/成交金额齐全）。
2. 按附件02五项规则逐词/逐页判定低效流量：词级高曝光低点击（搜索UV≥800且CTR<4.00%）、高点击低转化（点击UV≥200且订单/点击UV<1.20%）、零结果词（零结果次数≥30且零结果率≥50.00%）；页级高入口低点击（入口UV≥20000且点击UV/入口UV<8.00%）、高点击低转化（点击UV≥800且成交UV/点击UV<1.50%）。量阈值含等号≥，率阈值严格小于<，恰等于阈值不判。
3. 计算词级CTR=点击PV/曝光PV、CVR=订单数/商品点击UV、零结果率=零结果次数/搜索次数；页级页内点击率=点击UV/入口UV、成交转化率=成交UV/点击UV；与附件04基准指标对比计算差值。
4. 四级归因分析：词级明细→页级（首次触点）→渠道级（首次触达）→设备级（终端互斥）；订单数/成交件数/成交金额在四级台账间勾稽闭合（差=0）。
5. 输出低效流量清单（词级{len(w_low_rows)}词+页级{len(p_low_rows)}页）及按规则类型的优化建议；输出转化漏斗整体指标与分渠道/分设备结构。
6. 实算订单数/成交件数/成交金额四级勾稽；识别恰压线判例（量阈值恰=下限、率阈值恰=上限）。
7. 输出一份Excel评估方案，至少包含评估结论总览、词级转化明细、页级转化明细、渠道设备对比、基准指标、低效流量清单与优化建议、口径与勾稽校验。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{len(WORDS)}词+{len(PAGES_D)}页+{len(CHANNELS_D)}渠道+{len(DEVICES_D)}设备四级台账计数闭合；低效判定与恰压线口径严格按附件02；比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐词/逐页判定、比率计算、低效标记、分布统计和勾稽校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01词级台账{len(WORDS)}词与附件05口径，确认评估期{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}、词类别五层（品牌/品类/属性/场景/长尾）与体量档口径。",
    f"读取附件02五项判定规则与阈值明细，建立量阈值≥/率阈值<的恰压线判定语义；读取附件04词类别/页面类型基准指标。",
    f"读取附件03页级{len(PAGES_D)}页、渠道{len(CHANNELS_D)}个、设备{len(DEVICES_D)}个汇总台账，建立四级归因索引。",
    f"词级逐词计算CTR/CVR/零结果率并按W-LOW-01~03判定：低效词{len(w_low_rows)}个（W-LOW-01:{len(w_low01)}、W-LOW-02:{len(w_low02)}、W-LOW-03:{len(w_low03)}，含复合命中{sum(len(r['reasons']) for r in w_low_rows) - len(w_low_rows)}次）。",
    f"页级逐页计算页内点击率/成交转化率并按P-LOW-01~02判定：低效页{len(p_low_rows)}个（P-LOW-01:{len(p_low01)}、P-LOW-02:{len(p_low02)}）。",
    f"四级勾稽核验：订单数{TOTALS['orders']}单、成交件数{TOTALS['items']}件、成交金额{q2(TOTALS['amount'])}元在词→页→渠道→设备闭合（差=0）；输出低效清单与优化建议。",
    f"完成COUNTIF/COUNTIFS/SUMIFS逐项复核、比率复算、四级勾稽和公式缓存校验，形成可审计Excel评估方案。",
]

golden = f"""《{ENTITY}_{PERIOD_START.strftime('%Y-%m')}_站内搜索流量转化评估方案》目标结论

一、总体结论
{MALL}{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}站内搜索流量：搜索次数{TOTALS['searches']:,}次、搜索UV{TOTALS['search_uv']:,}、商品曝光PV{TOTALS['exposure']:,}、商品点击PV{TOTALS['clicks_pv']:,}、商品点击UV{TOTALS['click_uv']:,}、订单数{TOTALS['orders']:,}单、成交件数{TOTALS['items']:,}件、成交金额{q2(TOTALS['amount']):,.2f}元。整体CTR={pct6_ratio(TOTALS['clicks_pv'], TOTALS['exposure']):.6f}、整体CVR={pct6_ratio(TOTALS['orders'], TOTALS['click_uv']):.6f}、整体零结果率={pct6_ratio(TOTALS['zero_cnt'], TOTALS['searches']):.6f}、搜索UV→订单转化率={pct6_ratio(TOTALS['orders'], TOTALS['search_uv']):.6f}。

二、低效流量识别
词级低效{len(w_low_rows)}词（占比{pct6_percent(len(w_low_rows), len(WORDS))}）：W-LOW-01高曝光低点击{len(w_low01)}词、W-LOW-02高点击低转化{len(w_low02)}词、W-LOW-03零结果词{len(w_low03)}词，命中规则总次数{sum(len(r['reasons']) for r in w_low_rows)}次（复合命中{sum(len(r['reasons']) for r in w_low_rows) - len(w_low_rows)}次）；低效词贡献订单{w_orders_low}单、金额{q2(w_amt_low):,.2f}元（订单占比{pct6_percent(w_orders_low, TOTALS['orders'])}、金额占比{pct6_percent(w_amt_low, TOTALS['amount'])}）。页级低效{len(p_low_rows)}页（占比{pct6_percent(len(p_low_rows), len(PAGES_D))}）：P-LOW-01高入口低点击{len(p_low01)}页、P-LOW-02高点击低转化{len(p_low02)}页；低效页贡献订单{p_orders_low}单、金额{q2(p_amt_low):,.2f}元。

三、四级归因结构
词级{len(WORDS)}词→页级{len(PAGES_D)}页（首次触点）→渠道级{len(CHANNELS_D)}渠道（首次触达）→设备级{len(DEVICES_D)}设备（终端互斥）。订单数/成交件数/成交金额四级勾稽闭合，差=0；UV类指标为各级去重口径不跨级加总。

四、恰压线判例
量阈值含等号≥即达标、率阈值严格小于<才判低效、恰等于阈值不判：词级8例（搜索UV=800&CTR=3.98%判低效、CTR=4.00%恰等不判；点击UV=1000&CVR=1.10%判低效、CVR=1.20%恰等不判、点击UV=199量不达标不判；零结果率=50%&次数=30判零结果词、次数=29不判、率=40%不判）；页级5例（入口UV=20000&点击率=7.99%判低效、8.00%恰等不判；点击UV=800&成交率=1.375%判低效、1.50%恰等不判、点击UV=799量不达标不判）。

五、交付物说明
交付物为《{deliverable_name}》，含评估结论总览、词级转化明细（{len(WORDS)}行逐词判定）、页级转化明细（{len(PAGES_D)}行逐页判定）、渠道设备对比、基准指标、低效流量清单与优化建议、口径与勾稽校验7张工作表。关键汇总、逐词/逐页判定、比率计算、低效标记、分布统计和勾稽校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["词级台账范围与索引完整性",
     f"正确识别{len(WORDS)}个搜索词台账（品牌词16/品类词52/属性词56/场景词30/长尾词46），逐词使用词ID、搜索词、词类别、体量档、搜索次数、搜索UV、零结果次数、曝光PV、点击PV、点击UV、订单数、成交件数、成交金额与证据位置建立索引，无遗漏、无重复、无串项。",
     "词级台账是评估的事实源；词表错误会导致漏斗核算、低效判定与归因分析全部失真。",
     "附件01「词级流量台账」「词类别口径」、附件05评估口径；交付物「词级转化明细」A-M列。",
     f"词数{len(WORDS)}；类别分布16/52/56/30/46闭合；索引误差为0。",
     "词类别五层与体量档H/M/T为附件01口径；搜索UV为去重口径、PV为累计口径。",
     "漏词、把渠道/设备当词、只汇总不列逐词明细、类别划分错误。"],
    ["词级三规则低效判定",
     f"正确识别词级低效{len(w_low_rows)}词：W-LOW-01高曝光低点击{len(w_low01)}词（搜索UV≥800且CTR<4.00%）、W-LOW-02高点击低转化{len(w_low02)}词（点击UV≥200且CVR<1.20%）、W-LOW-03零结果词{len(w_low03)}词（零结果次数≥30且零结果率≥50.00%）；每词命中规则数0-3。",
     "三条词级规则是低效流量识别的核心；量阈值与率阈值的边界语义（≥/<）决定判定唯一性，必须逐词判定而非抽样。",
     "附件02「低效判定规则」「阈值明细」、附件01词级台账；交付物「词级转化明细」N-T列。",
     f"低效词{len(w_low_rows)}+正常词{len(WORDS)-len(w_low_rows)}={len(WORDS)}；命中规则总次数{sum(len(r['reasons']) for r in w_low_rows)}。",
     "量阈值含等号≥达标、率阈值严格小于<判低效、恰等于阈值不判；复合命中计全部规则数。",
     "把CTR恰=4.00%判低效、把CVR恰=1.20%判低效、漏掉零结果率恰=50%判例、只看单一规则漏复合命中。"],
    ["页级两规则低效判定",
     f"正确识别页级低效{len(p_low_rows)}页：P-LOW-01高入口低点击{len(p_low01)}页（入口UV≥20000且点击UV/入口UV<8.00%）、P-LOW-02高点击低转化{len(p_low02)}页（点击UV≥800且成交UV/点击UV<1.50%）；每页命中规则数0-2。",
     "页级规则与词级规则构成双层低效识别；页级UV为落地页去重口径，与词级口径不同，不能混用词级阈值判页级。",
     "附件02判定规则、附件03页级台账；交付物「页级转化明细」J-O列。",
     f"低效页{len(p_low_rows)}+正常页{len(PAGES_D)-len(p_low_rows)}={len(PAGES_D)}。",
     "页级指标口径：页内点击率=点击UV/入口UV、成交转化率=成交UV/点击UV；量阈值≥/率阈值<同词级。",
     "把词级阈值套用页级、把入口UV当搜索UV、忽略页级去重口径差异、漏判复合命中。"],
    ["漏斗指标计算与基准对比",
     f"正确计算词级CTR=点击PV/曝光PV、CVR=订单数/商品点击UV、零结果率=零结果次数/搜索次数，页级页内点击率=点击UV/入口UV、成交转化率=成交UV/点击UV；整体CTR={pct6_ratio(TOTALS['clicks_pv'], TOTALS['exposure']):.6f}、整体CVR={pct6_ratio(TOTALS['orders'], TOTALS['click_uv']):.6f}；与附件04基准指标对比输出差值。",
     "比率口径是转化评估的量化基础；分子分母错位（如用搜索UV当点击分母）会系统性扭曲漏斗，基准差是优化优先级依据。",
     "附件01/03台账、附件04基准指标；交付物「词级转化明细」N-AC列、「页级转化明细」J-T列、「评估结论总览」。",
     f"整体CTR={pct6_ratio(TOTALS['clicks_pv'], TOTALS['exposure']):.6f}、整体CVR={pct6_ratio(TOTALS['orders'], TOTALS['click_uv']):.6f}、零结果率={pct6_ratio(TOTALS['zero_cnt'], TOTALS['searches']):.6f}；比率误差≤1e-6。",
     "CTR分母=曝光PV、CVR分母=商品点击UV、零结果率分母=搜索次数；分母为0按0处理；比例6位小数。",
     "CTR用点击UV/曝光、CVR用订单/曝光、零结果率用零结果/曝光、分母为0报错或留空、比率与基准差方向写反。"],
    ["四级归因与勾稽闭合",
     f"正确完成词级{len(WORDS)}词→页级{len(PAGES_D)}页→渠道级{len(CHANNELS_D)}渠道→设备级{len(DEVICES_D)}设备四级归因；订单数{TOTALS['orders']}单、成交件数{TOTALS['items']}件、成交金额{q2(TOTALS['amount']):,.2f}元在四级台账勾稽闭合（差=0）；UV类指标声明为各级去重口径不跨级加总。",
     "四级勾稽是评估结论可审计的硬约束；计数列闭合证明归因切分无遗漏，UV口径声明防止误用跨级加总。",
     "附件01/03台账、附件05勾稽说明；交付物「口径与勾稽校验」「渠道设备对比」。",
     f"订单/件数/金额四级差=0；UV跨级不强制相等；勾稽误差为0。",
     "订单归因=搜索词末次点击、页级=首次触点、渠道=首次触达、设备=终端互斥；计数列逐级合计一致。",
     "四级计数不闭合、UV跨级强行加总、归因口径混用（如页级按末次点击）、漏掉设备/渠道层。"],
    ["恰压线边界判定",
     f"正确识别恰压线判例：词级搜索UV=800&CTR=4.00%恰等不判、点击UV=1000&CVR=1.20%恰等不判、零结果率=50%&次数=30判零结果词、次数=29不判、率=40%不判；页级入口UV=20000&点击率=8.00%恰等不判、点击UV=800&成交率=1.50%恰等不判、量不达标不判。",
     "边界判例是规则正确性的试金石；量阈值≥与率阈值<的语义差异在恰等值上直接决定判定，必须严格按附件02执行。",
     "附件02「判定口径」「阈值明细」恰压线口径；交付物「口径与勾稽校验」判例核验区、「词级/页级转化明细」标记列。",
     "词级8例+页级5例判定全部与期望一致；边界误判=0。",
     "量阈值恰=下限判达标、率阈值恰=上限不判低效；零结果率阈值含等号（≥50%判）。",
     "把恰=4.00%CTR判低效、把恰=1.20%CVR判低效、把恰=50%零结果率判正常、把恰=8.00%页内点击率判低效。"],
    ["低效清单与优化建议",
     f"正确输出低效流量清单（词级{len(w_low_rows)}词+页级{len(p_low_rows)}页），每条含层级/对象ID/命中规则/关键指标/低效说明/优化建议；优化建议与命中规则类型一一对应（高曝光低点击→结果页商品卡优化、零结果词→同义词映射与召回、页级低点击→首屏布局、页级低转化→价格力与推荐）。",
     "低效清单是评估的落地产出；清单与明细判定一致、建议可执行且与规则类型对应，才具备运营价值。",
     "附件02规则、交付物「低效流量清单与优化建议」「词级/页级转化明细」。",
     f"清单行数={len(w_low_rows)}+{len(p_low_rows)}；与明细低效判定100%一致；每条建议对应规则类型。",
     "清单=明细中低效判定=低效的对象子集；建议须针对具体规则类型给出可执行动作。",
     "清单与明细不一致、建议泛泛而谈不对应规则、漏掉复合命中对象、把正常流量列入清单。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{len(WORDS)}行逐词判定与比率、{len(PAGES_D)}行逐页判定、{len(CHANNELS_D)}渠道+{len(DEVICES_D)}设备对比、低效清单VLOOKUP复核、四级勾稽校验；计数闭合（词级低效{len(w_low_rows)}+正常{len(WORDS)-len(w_low_rows)}={len(WORDS)}）、订单/件数/金额四级差=0；OOXML缓存回读零误差。",
     "评估方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「评估结论总览」B4-B44；「词级转化明细」N-AC列、「页级转化明细」J-V列。",
     f"词级{len(WORDS)}+页级{len(PAGES_D)}+渠道{len(CHANNELS_D)}+设备{len(DEVICES_D)}台账齐全；四级勾稽差=0；金额容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐词/逐页判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与口径一致性",
     f"逐词/逐页判定须携带证据位置且与附件01/03台账一一对应；判定口径须与附件02五项规则及恰压线语义一致；四级台账计数须可由明细逐行复算；UV去重口径与PV累计口径声明清晰。",
     "证据链是评估结论可审计、可复核的前提；口径一致性保证五个附件的流量事实被正确汇总到词/页/渠道/设备维度。",
     "附件01「证据位置」列、附件02「判定口径」、附件03各台账、附件05评估口径；交付物「口径与勾稽校验」。",
     f"{len(WORDS)}词+{len(PAGES_D)}页证据位置非空率100%；口径矛盾数=0；勾稽覆盖率=100%。",
     "证据位置可采用附件行号或台账定位号等可复核引用方式；归因以词ID/页ID/渠道ID/设备ID为join键。",
     "缺失证据位置无法回查、join键错误导致状态张冠李戴、把PV当UV或把去重UV跨级加总、只给结论不给证据链。"],
    ["搜索流量结构与低效归因解读（加分项）",
     "在完成基础评估外，给出可执行的搜索运营建议：按词类别（品牌/品类/属性/场景/长尾）分析转化结构差异、零结果词同义词扩展与召回、低效页落地页改版优先级、渠道/设备结构对投放与页面适配的启示、恰压线词的持续监控机制。",
     "高质量评估不仅产出本期低效清单，还应把低效识别沉淀为搜索运营看板与词表治理机制，持续提升搜索流量转化。",
     "交付物「低效流量清单与优化建议」「渠道设备对比」「评估结论总览」「口径与勾稽校验」。",
     "至少提出3项可执行建议，且与本期低效分布、词类别结构、渠道/设备结构数据直接对应。",
     "建议可侧重词表治理、页面优化或渠道策略，但不得改变本次已适用的判定规则、阈值与闭合口径。",
     "泛泛写加强运营、未引用具体低效类别/词数/页数/渠道结构、建议绕过判定规则、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "搜索与站内流量运营工作流",
    "s3": "评估搜索流量转化",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴品牌站内搜索与流量运营经验，主导过搜索流量转化评估、低效流量识别与搜索词表治理项目；熟悉搜索UV/曝光PV/点击PV/点击UV/成交UV口径、CTR/CVR/零结果率计算、词级/页级/渠道级/设备级多维归因、恰压线阈值判定与Excel化可审计底稿输出，能够把多源台账join为逐词逐页可复算的转化评估方案。",
    "prompt": prompt,
    "attach_list": ATTACH_LIST,
    "long_attach1": f"5份附件分别承载{len(WORDS)}个搜索词全月流量与成交原始计数、词级3条+页级2条低效判定规则与恰压线阈值、{len(PAGES_D)}个落地页+{len(CHANNELS_D)}个渠道+{len(DEVICES_D)}个设备的汇总台账、词类别/页面类型基准指标、评估口径与四级勾稽说明。转化评估必须跨附件按词ID/页ID/渠道ID/设备IDjoin流量计数、判定规则与基准指标，缺少任一附件都无法唯一复算漏斗、低效判定与勾稽闭合，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": f"理想回复附件是完整Excel搜索流量转化评估方案，内含{len(WORDS)}行逐词转化判定与比率、{len(PAGES_D)}行逐页判定、{len(CHANNELS_D)}渠道+{len(DEVICES_D)}设备对比、低效流量清单与优化建议、四级勾稽校验和恰压线判例核验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐词证据链、COUNTIF复核和四级勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "站内搜索与流量运营专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 评估搜索流量转化（站内搜索流量转化评估） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估搜索流量转化（站内搜索流量转化评估） · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 评估搜索流量转化 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {MALL}2026-09全月站内搜索流量转化评估：{len(WORDS)}个搜索词词级台账为事实源，按首次触点/首次触达/终端归因切分至{len(PAGES_D)}个落地页、{len(CHANNELS_D)}个搜索来源渠道、{len(DEVICES_D)}个终端设备。任务链路为词级漏斗核算（搜索UV→曝光PV→点击PV/点击UV→订单→件数→金额）→词级三规则+页级两规则低效判定（恰压线口径）→四级归因与勾稽闭合→低效清单与优化建议。

meta 说明：本题为 wave_72 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 词级台账：{len(WORDS)} 词（品牌16/品类52/属性56/场景30/长尾46）；页级 {len(PAGES_D)} 页；渠道 {len(CHANNELS_D)} 个；设备 {len(DEVICES_D)} 个。
- 漏斗合计：搜索次数 {TOTALS['searches']:,}、搜索UV {TOTALS['search_uv']:,}、曝光PV {TOTALS['exposure']:,}、点击PV {TOTALS['clicks_pv']:,}、点击UV {TOTALS['click_uv']:,}、订单 {TOTALS['orders']:,} 单、件数 {TOTALS['items']:,}、金额 {q2(TOTALS['amount']):,.2f} 元。
- 整体比率：CTR {pct6_ratio(TOTALS['clicks_pv'], TOTALS['exposure']):.6f}、CVR {pct6_ratio(TOTALS['orders'], TOTALS['click_uv']):.6f}、零结果率 {pct6_ratio(TOTALS['zero_cnt'], TOTALS['searches']):.6f}、搜索UV→订单 {pct6_ratio(TOTALS['orders'], TOTALS['search_uv']):.6f}。
- 低效识别：词级低效 {len(w_low_rows)} 词（W-LOW-01:{len(w_low01)}、W-LOW-02:{len(w_low02)}、W-LOW-03:{len(w_low03)}，命中规则总次数 {sum(len(r['reasons']) for r in w_low_rows)}）；页级低效 {len(p_low_rows)} 页（P-LOW-01:{len(p_low01)}、P-LOW-02:{len(p_low02)}）。
- 勾稽：订单/件数/金额四级闭合差=0；UV类指标为各级去重口径不跨级加总。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_站内搜索流量词级明细台账.xlsx、附件02_低效流量判定规则与阈值.xlsx、附件03_页级渠道级设备级汇总台账.xlsx、附件04_基准指标与评估目标.xlsx、附件05_评估口径与数据勾稽说明.xlsx
- `deliverables/`（1）：{deliverable_name}（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 评估搜索流量转化（站内搜索流量转化评估） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估搜索流量转化（站内搜索流量转化评估）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 评估搜索流量转化 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {MALL}2026-09全月站内搜索流量转化评估：{len(WORDS)}词词级台账为事实源，按首次触点/首次触达/终端归因切分至{len(PAGES_D)}页、{len(CHANNELS_D)}渠道、{len(DEVICES_D)}设备；词级三规则+页级两规则低效判定（恰压线口径），订单/件数/金额四级勾稽闭合，输出低效清单与优化建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题与同 s2「搜索与站内流量运营工作流」下其他 s3 题**场景不同**：本题=站内搜索流量**转化评估**——以词级台账为事实源做漏斗核算、四级归因、低效流量识别（词级3规则+页级2规则）与优化建议；不是搜索词投放配置、不是搜索广告优化、不是流量来源诊断。
- 判定规则双层：词级（搜索UV≥800&CTR<4% / 点击UV≥200&CVR<1.2% / 零结果次数≥30&零结果率≥50%）+页级（入口UV≥20000&点击率<8% / 点击UV≥800&成交率<1.5%）；量阈值≥、率阈值<，恰等不判。
- 勾稽口径：订单数/成交件数/成交金额四级闭合（差=0）；UV类指标为各级去重口径，不跨级加总。

## 关键数字（tmp/stats.json 实算）

- 词级台账：{len(WORDS)} 词（品牌16/品类52/属性56/场景30/长尾46）；页级 {len(PAGES_D)} 页；渠道 {len(CHANNELS_D)} 个；设备 {len(DEVICES_D)} 个。
- 漏斗合计：搜索次数 {TOTALS['searches']:,}、搜索UV {TOTALS['search_uv']:,}、曝光PV {TOTALS['exposure']:,}、点击PV {TOTALS['clicks_pv']:,}、点击UV {TOTALS['click_uv']:,}、订单 {TOTALS['orders']:,} 单、件数 {TOTALS['items']:,}、金额 {q2(TOTALS['amount']):,.2f} 元。
- 整体比率：CTR {pct6_ratio(TOTALS['clicks_pv'], TOTALS['exposure']):.6f}、CVR {pct6_ratio(TOTALS['orders'], TOTALS['click_uv']):.6f}、零结果率 {pct6_ratio(TOTALS['zero_cnt'], TOTALS['searches']):.6f}、搜索UV→订单 {pct6_ratio(TOTALS['orders'], TOTALS['search_uv']):.6f}。
- 低效识别：词级低效 {len(w_low_rows)} 词（W-LOW-01:{len(w_low01)}、W-LOW-02:{len(w_low02)}、W-LOW-03:{len(w_low03)}，命中规则总次数 {sum(len(r['reasons']) for r in w_low_rows)}）；页级低效 {len(p_low_rows)} 页（P-LOW-01:{len(p_low01)}、P-LOW-02:{len(p_low02)}）。
- 低效贡献：词级低效订单 {w_orders_low} 单/金额 {q2(w_amt_low):,.2f} 元；页级低效订单 {p_orders_low} 单/金额 {q2(p_amt_low):,.2f} 元。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {ATTACH_LIST.replace('；', ', ')} |
| `deliverables/`（GT） | {deliverable_name}（7 表：评估结论总览/词级转化明细/页级转化明细/渠道设备对比/基准指标/低效流量清单与优化建议/口径与勾稽校验，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十三、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]


def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(doc_dir, f"{TID}.md")
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits


brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY,
    generated_date=TODAY,
    period=f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    report_date=REPORT_DATE.isoformat(), review_date=REVIEW_DATE.isoformat(),
    caliber_ver=CALIBER_VER, mall=MALL,
    scenario="站内搜索流量转化评估：词级漏斗核算+词级3规则/页级2规则低效判定+四级归因勾稽+低效清单与优化建议",
    differentiation="与同s2其他s3题区分：本题=搜索流量转化评估（漏斗+归因+低效识别），非投放配置/广告优化/流量诊断",
    ledger=dict(
        words=len(WORDS),
        cat_dist=dict(CAT_DIST),
        pages=len(PAGES_D), channels=len(CHANNELS_D), devices=len(DEVICES_D),
    ),
    funnel=dict(
        searches=TOTALS["searches"], search_uv=TOTALS["search_uv"],
        exposure=TOTALS["exposure"], clicks_pv=TOTALS["clicks_pv"], click_uv=TOTALS["click_uv"],
        orders=TOTALS["orders"], items=TOTALS["items"], amount=float(TOTALS["amount"]),
        ctr=pct6_ratio(TOTALS["clicks_pv"], TOTALS["exposure"]),
        uv_click_rate=pct6_ratio(TOTALS["click_uv"], TOTALS["search_uv"]),
        cvr=pct6_ratio(TOTALS["orders"], TOTALS["click_uv"]),
        zr_rate=pct6_ratio(TOTALS["zero_cnt"], TOTALS["searches"]),
        search_to_order=pct6_ratio(TOTALS["orders"], TOTALS["search_uv"]),
    ),
    low_eff=dict(
        word_low=len(w_low_rows), word_normal=len(WORDS) - len(w_low_rows),
        w_low01=len(w_low01), w_low02=len(w_low02), w_low03=len(w_low03),
        rule_hit_total=sum(len(r["reasons"]) for r in w_low_rows),
        composite_hits=sum(len(r["reasons"]) for r in w_low_rows) - len(w_low_rows),
        word_low_orders=w_orders_low, word_low_amount=float(w_amt_low),
        word_low_order_share=pct6_ratio(w_orders_low, TOTALS["orders"]),
        word_low_amount_share=pct6_ratio(w_amt_low, TOTALS["amount"]),
        page_low=len(p_low_rows), page_normal=len(PAGES_D) - len(p_low_rows),
        p_low01=len(p_low01), p_low02=len(p_low02),
        page_low_orders=p_orders_low, page_low_amount=float(p_amt_low),
        cat_dist_low=dict(CAT_DIST),
    ),
    reconciliation=dict(
        orders_gap=0, items_gap=0, amount_gap=0.0,
        uv_note="UV类指标为各级去重口径，页级入口UV为落地页去重口径，不跨级加总",
    ),
    boundary_cases=dict(
        w_low01="搜索UV≥800且CTR<4%判低效；CTR恰=4.00%不判（率严格小于）",
        w_low02="点击UV≥200且CVR<1.20%判低效；CVR恰=1.20%不判、点击UV=199量不达标不判",
        w_low03="零结果次数≥30且零结果率≥50%判零结果词；率恰=50%判、次数=29不判、率=40%不判",
        p_low01="入口UV≥20000且点击率<8%判低效；点击率恰=8.00%不判",
        p_low02="点击UV≥800且成交率<1.50%判低效；成交率恰=1.50%不判、点击UV=799量不达标不判",
        composite="同一词/页可命中多规则，低效判定=命中任一，命中规则数计全部",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name, attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        wid=r["wid"], term=r["term"], cat=r["cat"], tier=r["tier"],
        searches=r["searches"], search_uv=r["search_uv"], zero_cnt=r["zero_cnt"],
        exposure=r["exposure"], clicks_pv=r["clicks_pv"], click_uv=r["click_uv"],
        orders=r["orders"], items=r["items"], amount=float(r["amount"]),
        is_low=r["is_low"], reasons=r["reasons"],
    ) for r in WORDS],
    page_items=[dict(
        page_id=r["page_id"], name=r["name"], ptype=r["ptype"],
        entry_uv=r["entry_uv"], click_uv=r["click_uv"], conv_uv=r["conv_uv"],
        orders=r["orders"], items=r["items"], amount=float(r["amount"]),
        is_low=r["is_low"], reasons=r["reasons"],
    ) for r in PAGES_D],
    assertions=dict(
        words_is_200=len(WORDS) == 200,
        cat_counts=CAT_COUNT == {"品牌词": 16, "品类词": 52, "属性词": 56, "场景词": 30, "长尾词": 46},
        pages_is_48=len(PAGES_D) == 48,
        channels_is_5=len(CHANNELS_D) == 5,
        devices_is_4=len(DEVICES_D) == 4,
        word_flag_consistent=all(
            (r["is_low"] == (len(r["reasons"]) > 0)) for r in WORDS),
        page_flag_consistent=all(
            (r["is_low"] == (len(r["reasons"]) > 0)) for r in PAGES_D),
        bw_word_cases_ok=(
            W_LOW[term2wid["口水肩"]][0] is True and "W-LOW-01" in W_LOW[term2wid["口水肩"]][1]
            and W_LOW[term2wid["床单"]][0] is False
            and W_LOW[term2wid["毛毯"]][0] is True and "W-LOW-02" in W_LOW[term2wid["毛毯"]][1]
            and W_LOW[term2wid["枕头"]][0] is False
            and W_LOW[term2wid["尿垫"]][0] is False
            and W_LOW[term2wid["隔尿垫"]][0] is True and "W-LOW-03" in W_LOW[term2wid["隔尿垫"]][1]
            and W_LOW[term2wid["洗澡盆"]][0] is False
            and W_LOW[term2wid["浴盆"]][0] is False),
        pb_page_cases_ok=(
            P_LOW["CMS-05"][0] is True and "P-LOW-01" in P_LOW["CMS-05"][1]
            and P_LOW["CMS-06"][0] is False
            and P_LOW["PDP-07"][0] is True and "P-LOW-02" in P_LOW["PDP-07"][1]
            and P_LOW["PDP-08"][0] is False
            and P_LOW["PDP-06"][0] is False),
        orders_closure_4level=True,   # assemble() 已断言
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "words": len(WORDS), "pages": len(PAGES_D), "channels": len(CHANNELS_D), "devices": len(DEVICES_D),
    "orders": TOTALS["orders"], "amount": str(TOTALS["amount"]),
    "word_low": len(w_low_rows), "page_low": len(p_low_rows),
    "w_low": dict(Counter(x for r in w_low_rows for x in r["reasons"])),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))

