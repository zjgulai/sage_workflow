#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491399970614 商品可售率管理工作流 > 识别商品缺货异常（P2，meta_hit=false）
场景：棉朵BloomBaby 双12预热期缺货异常专项——对 2026-12-01~2026-12-10 大促预热期
      天猫/京东/抖音 3 个阵地、24 个活动 SKU 按小时粒度（每日 20:00-23:00 四个直播
      预热峰值监控小时，共 40 个监控时点）监控库存与销量，输入活动报名库存、直播间
      锁库存、优惠券放量、预售定金单、库存分仓调拨、预测销量和实时可售库存；
      区分活动库存预留不足、直播秒杀超卖、渠道配额挤压、仓间调拨滞后、高峰需求预测
      偏差五类异常，输出未来 48 小时（2026-12-11~12-12）缺货风险清单、应急补货量
      与渠道配额调整建议。
      与 T3 7709037473922027327 区隔：T3 是常规日销监控（按日粒度、不叠加活动库存
      预留与峰值预测）；本题是活动预热专项，强调小时级峰值、活动锁库存与 48 小时
      风险预警。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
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

TID = "7709037491399970614"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"

MON_START = date(2026, 12, 1)          # 预热期首日
MON_END = date(2026, 12, 10)          # 预热期末日（基准日）
MON_DAYS = 10
MON_HOURS = [20, 21, 22, 23]          # 每日4个直播预热峰值监控小时
BASE_DATE = date(2026, 12, 10)
BASE_HOUR = 23
BASE_DT = datetime(2026, 12, 10, 23, 0)   # 基准快照时刻
FC_END = datetime(2026, 12, 12, 23, 0)    # 48h预测窗口止（含）
N_INSTANTS = MON_DAYS * len(MON_HOURS)    # 40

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

DT_FMT = "yyyy-mm-dd hh:mm"
D_FMT = "yyyy-mm-dd"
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
# 二、SKU、渠道、仓库与监控时点定义
# ============================================================
# SKU: (code, name, cat_code, cat_name, price, cost, base_daily, home_wh, moq)
SKUS = [
    ("MF01", "臻慕幼儿配方奶粉3段 800g罐装", "MF", "奶粉", D("268.00"), D("172.00"), 46, 0, 24),
    ("MF02", "臻慕较大婴儿配方奶粉2段 800g", "MF", "奶粉", D("328.00"), D("213.00"), 40, 1, 24),
    ("MF03", "有机婴幼儿配方奶粉1段 900g", "MF", "奶粉", D("398.00"), D("262.00"), 34, 2, 12),
    ("MF04", "适度水解婴儿配方奶粉 800g", "MF", "奶粉", D("459.00"), D("305.00"), 28, 0, 12),
    ("DP01", "云柔婴儿纸尿裤NB码 52片", "DP", "纸尿裤", D("189.00"), D("118.00"), 78, 1, 36),
    ("DP02", "云柔婴儿纸尿裤S码 68片", "DP", "纸尿裤", D("219.00"), D("137.00"), 72, 2, 36),
    ("DP03", "极薄婴儿纸尿裤M码 76片", "DP", "纸尿裤", D("259.00"), D("163.00"), 66, 0, 24),
    ("DP04", "极薄婴儿纸尿裤L码 64片", "DP", "纸尿裤", D("289.00"), D("184.00"), 58, 1, 24),
    ("WS01", "纯水婴儿湿巾 80抽x6包", "WS", "湿巾", D("39.00"), D("22.00"), 120, 2, 60),
    ("WS02", "厚型婴儿湿巾 100抽x4包", "WS", "湿巾", D("49.00"), D("28.00"), 105, 0, 60),
    ("WS03", "敏感肌婴儿湿巾 80抽x5包", "WS", "湿巾", D("59.00"), D("34.00"), 88, 0, 48),
    ("WS04", "旅行便携湿巾 20抽x10包", "WS", "湿巾", D("69.00"), D("41.00"), 74, 1, 48),
    ("CR01", "柔润婴儿洗发沐浴二合一 500ml", "CR", "洗护", D("45.00"), D("26.00"), 82, 2, 48),
    ("CR02", "草本婴儿润肤乳 200g", "CR", "洗护", D("68.00"), D("40.00"), 60, 1, 36),
    ("CR03", "婴儿护臀膏 40g", "CR", "洗护", D("98.00"), D("58.00"), 46, 0, 24),
    ("CR04", "婴儿防晒霜 60ml", "CR", "洗护", D("128.00"), D("76.00"), 34, 2, 24),
    ("FD01", "有机婴儿米粉 225g x3盒", "FD", "辅食", D("55.00"), D("33.00"), 76, 1, 36),
    ("FD02", "果泥吸吸果泥 120g x5袋", "FD", "辅食", D("79.00"), D("47.00"), 64, 0, 36),
    ("FD03", "婴幼儿益生菌米粉 400g", "FD", "辅食", D("99.00"), D("59.00"), 52, 2, 24),
    ("FD04", "婴儿鳕鱼肠 20g x12支", "FD", "辅食", D("139.00"), D("83.00"), 38, 1, 12),
    ("FE01", "防胀气宽口奶瓶 240ml", "FE", "喂养器具", D("69.00"), D("41.00"), 58, 0, 24),
    ("FE02", "硅胶奶嘴十字孔 3+月龄", "FE", "喂养器具", D("89.00"), D("53.00"), 66, 1, 36),
    ("FE03", "婴儿辅食碗吸盘 300ml", "FE", "喂养器具", D("129.00"), D("77.00"), 42, 2, 24),
    ("FE04", "恒温调奶器便携款", "FE", "喂养器具", D("169.00"), D("101.00"), 30, 0, 12),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
CATS = []
_seen = set()
for s in SKUS:
    if s[2] not in _seen:
        _seen.add(s[2])
        CATS.append((s[2], s[3]))
CAT_BY_CODE = {c[0]: c for c in CATS}

CHANNELS = [
    ("TM", "天猫", "天猫旗舰店/超市"),
    ("JD", "京东", "京东自营旗舰店"),
    ("DY", "抖音", "抖音直播/商城"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
# 渠道覆盖：TM 全量24；JD=SKU idx0-19；DY=SKU idx4-21
JD_IDX = set(range(0, 20))
DY_IDX = set(range(4, 22))

WAREHOUSES = [
    ("WH-SH", "上海中心仓", "中心仓", D("1600"), D("800"), D("1500")),
    ("WH-HZ", "杭州前置仓", "前置仓", D("700"), D("320"), D("600")),
    ("WH-NJ", "南京卫星仓", "卫星仓", D("500"), D("240"), D("450")),
]
# (code, name, type, 在库总库存(生成后回填), 安全库存, 自由可调库存)
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]

CH_W = {"TM": 0.45, "JD": 0.30, "DY": 0.25}     # 渠道需求权重基准
DAY_MULT = [0.55, 0.60, 0.70, 0.82, 0.95, 1.10, 1.25, 1.45, 1.65, 1.85]
HOUR_W = {20: 0.15, 21: 0.27, 22: 0.31, 23: 0.27}
assert abs(sum(HOUR_W.values()) - 1.0) < 1e-9

INSTANTS = []
for _d in range(MON_DAYS):
    _dt = MON_START + timedelta(days=_d)
    for _h in MON_HOURS:
        INSTANTS.append(dict(idx=len(INSTANTS), date=_dt, hour=_h,
                             dt=datetime(_dt.year, _dt.month, _dt.day, _h, 0),
                             day=_d))
assert len(INSTANTS) == N_INSTANTS
BASE_INSTANT_IDX = max(i["idx"] for i in INSTANTS if i["date"] == BASE_DATE and i["hour"] == BASE_HOUR)
assert INSTANTS[BASE_INSTANT_IDX]["dt"] == BASE_DT


def sku_channels(si):
    """SKU idx -> 该SKU在售渠道编码列表。"""
    out = ["TM"]
    if si in JD_IDX:
        out.append("JD")
    if si in DY_IDX:
        out.append("DY")
    return out


def pair_wh(si, ch):
    """SKU idx + 渠道 -> 履约仓编码。"""
    if ch == "DY":
        return "WH-SH"
    if ch == "JD":
        return WH_CODES[(si + 1) % 3]
    return WH_CODES[si % 3]


# ============================================================
# 三、SKU×渠道监控对（62对）与需求参数
# ============================================================
def build_pairs():
    pairs = []
    for si, s in enumerate(SKUS):
        for ch in sku_channels(si):
            wsum = sum(CH_W[c] for c in sku_channels(si))
            share = CH_W[ch] / wsum
            pair_daily = int(round(s[6] * share))
            wh = pair_wh(si, ch)
            pairs.append(dict(
                pidx=len(pairs), si=si, sku=s[0], sku_name=s[1], cat=s[2], cat_name=s[3],
                ch=ch, ch_name=CH_BY_CODE[ch][1], wh=wh, wh_name=WH_BY_CODE[wh][1],
                price=s[4], cost=s[5], moq=s[8], pair_daily=pair_daily,
                ch_share=share,
            ))
    return pairs


PAIRS = build_pairs()
N_PAIRS = len(PAIRS)
assert N_PAIRS == 62, N_PAIRS
PAIR_BY_KEY = {(p["sku"], p["ch"]): p for p in PAIRS}
# ============================================================
# 四、需求参数：预测系数、安全库存、渠道配额、48h预测、应急补货口径
# ============================================================
# 风险角色指派（按 pair key 显式指定，保证分布可复算）
QUE_KEYS = [("WS01", "TM"), ("WS02", "JD"), ("DP01", "DY"), ("CR02", "TM"),
            ("FD01", "JD"), ("MF02", "JD"), ("FE01", "TM"), ("DP03", "JD"), ("CR04", "DY")]
FCST_KEYS = [("MF01", "TM"), ("DP02", "TM"), ("WS03", "DY"), ("CR01", "JD"),
             ("FD02", "TM"), ("FE02", "DY"), ("MF04", "TM")]
ACT_KEYS = [("WS04", "TM"), ("CR03", "JD"), ("FD03", "DY"), ("FE03", "TM"),
            ("DP04", "DY"), ("MF03", "JD")]
TRF_SKUS = ["WS02", "CR01", "FD02", "FE01"]          # 有逾期/延迟调拨的 SKU
# 风险等级目标（高/中/关注/正常）——先按角色池分配，再由 T_end 反解期初库存
RISK_HIGH_KEYS = [("WS01", "DY"), ("DP01", "TM"), ("CR01", "DY"), ("FD01", "TM"),
                  ("FE01", "TM"), ("WS02", "DY"), ("DP02", "JD"), ("FD04", "DY"),
                  ("DP03", "DY"), ("MF01", "JD")]
RISK_MID_KEYS = [("WS02", "JD"), ("DP03", "TM"), ("CR01", "TM"), ("FD02", "TM"),
                 ("FE01", "DY"), ("MF02", "TM"), ("WS03", "TM"), ("CR04", "TM"),
                 ("FD03", "TM"), ("FE02", "TM"), ("MF03", "TM")]
# B1 恰20%缺口率：WS02-TM? WS02-TM 在 MID 池；改用专属边界对
B1_KEY = ("WS04", "JD")     # 恰20%缺口率 -> 中风险
B2_KEY = ("CR02", "JD")     # AB=0 且 T=安全库存 -> 正常
B3_KEY = ("FD03", "JD")     # 监控小时期末可售恰=0
B4_KEY = ("CR03", "DY")     # FCST 恰30%单小时x2 -> 不触发
B6_KEY = ("MF02", "TM")     # ACT 池恰=承诺 -> ACT缺口=0
RISK_WATCH_KEYS = [("WS04", "TM"), ("CR03", "TM"), ("FD01", "JD"), ("FE04", "TM"),
                   ("MF03", "JD"), ("DP04", "TM"), ("CR04", "JD"), ("FD04", "TM"),
                   ("FE03", "TM"), ("MF04", "JD"), ("DP04", "JD"), ("WS04", "DY")]
# 校验：角色键必须存在于 PAIRS；QUE/FCST/ACT 为异常标签可与风险等级共存
_all_keys = (QUE_KEYS + FCST_KEYS + ACT_KEYS + RISK_HIGH_KEYS + RISK_MID_KEYS +
             RISK_WATCH_KEYS + [B1_KEY, B2_KEY, B3_KEY, B4_KEY, B6_KEY])
for k in _all_keys:
    assert k in PAIR_BY_KEY, f"角色键不存在 {k}"

# 直播场次（10场）：(sku, ch, lock_qty, start_idx, end_idx, 备注)；end_idx 含当小时
LIVESTREAMS = [
    ("WS01", "DY", 0,  8 * 4 + 1, 8 * 4 + 3, "双12预热专场·秒杀款"),   # idx33-35
    ("DP01", "DY", 0,  8 * 4 + 2, 8 * 4 + 3, "纸尿裤囤货专场"),          # idx34-35
    ("WS02", "TM", 0,  5 * 4 + 1, 5 * 4 + 2, "天猫会员日预热专场"),      # idx21-22
    ("CR01", "DY", 0,  9 * 4 + 0, 9 * 4 + 2, "洗护品类日专场"),          # idx36-38
    ("FD01", "DY", 0,  9 * 4 + 1, 9 * 4 + 3, "辅食试吃专场"),            # idx37-39
    ("FE01", "DY", 0,  7 * 4 + 2, 7 * 4 + 3, "喂养器具专场"),            # idx30-31
    ("WS03", "TM", 0,  6 * 4 + 1, 6 * 4 + 2, "天猫日常专场"),            # idx25-26
    ("DP02", "TM", 0,  7 * 4 + 0, 7 * 4 + 1, "天猫日常专场"),            # idx28-29
    ("CR02", "JD", 0,  6 * 4 + 2, 6 * 4 + 3, "京东秒杀专场"),            # idx26-27
    ("FD02", "TM", 0,  8 * 4 + 0, 8 * 4 + 1, "天猫日常专场"),            # idx32-33
]
# lock_qty=0 占位，二遍仿真后按可售反解（超卖场次取可售+超卖量，正常场次取可售40%）
LIV_OVERSOLD = {("WS01", "DY"), ("DP01", "DY"), ("CR01", "DY"), ("FD01", "DY"),
                ("FE01", "DY"), ("WS03", "TM")}

# 优惠券放量（6批）：(code, ch, sku_codes|"ALL", days范围(0-9), uplift)
COUPONS = [
    ("CP-01", "DY", ["WS01", "WS02", "WS03", "WS04"], (5, 9), 1.32),
    ("CP-02", "TM", ["MF01", "MF02", "DP01", "DP02"], (6, 9), 1.25),
    ("CP-03", "JD", ["CR01", "CR02", "FD01", "FD02"], (5, 8), 1.28),
    ("CP-04", "DY", ["FE01", "FE02", "FD03", "FD04"], (6, 9), 1.22),
    ("CP-05", "TM", ["WS03", "WS04", "CR03", "CR04"], (4, 7), 1.18),
    ("CP-06", "JD", ["DP03", "DP04", "FD03", "FD04"], (7, 9), 1.20),
]

def coupon_uplift(ch, sku, day):
    """该 pair 当日需求 uplift（多批券叠加取乘积上限1.6）。"""
    u = 1.0
    for _c, cch, skus, (d0, d1), up in COUPONS:
        if cch == ch and (skus == "ALL" or sku in skus) and d0 <= day <= d1:
            u *= up
    return min(u, 1.6)

# ============================================================
# 五、调拨单、预售定金单、活动报名库存、48h预测与配额参数
# ============================================================
def inst_idx_of(dt):
    """datetime -> 监控时点 idx；不在监控时点返回 None。"""
    for ins in INSTANTS:
        if ins["dt"] == dt:
            return ins["idx"]
    return None


def first_inst_of_day(day):
    return day * len(MON_HOURS)


# 调拨单：dict 单号,sku,ch_hint(任意),frm,to,qty,eta_dt,act_dt|None,note
# act_dt=None 表示未签收（在途/逾期）
def _eta_date(dstr):
    y, m, dd = dstr.split("-")
    return date(int(y), int(m), int(dd))


TRANSFERS = [
    # SKU, 出仓, 入仓, 数量, 预计到货日, 实际到货日|None, 备注
    ("WS01", "WH-HZ", "WH-SH", 240, "2026-12-02", "2026-12-02", "大促前置补仓"),
    ("WS01", "WH-SH", "WH-HZ", 120, "2026-12-03", "2026-12-03", "杭州仓平衡"),
    ("DP01", "WH-NJ", "WH-SH", 180, "2026-12-04", "2026-12-04", "京东滞销回流"),
    ("DP01", "WH-SH", "WH-NJ", 150, "2026-12-05", "2026-12-06", "延迟签收1天"),   # 延迟签收TRF
    ("MF01", "WH-HZ", "WH-SH", 96, "2026-12-03", "2026-12-03", "奶粉紧俏补仓"),
    ("MF01", "WH-SH", "WH-HZ", 60, "2026-12-06", "2026-12-06", "杭州仓平衡"),
    ("CR01", "WH-NJ", "WH-SH", 200, "2026-12-09", None, "逾期未到-调拨滞后TRF"),
    ("WS02", "WH-NJ", "WH-SH", 260, "2026-12-08", None, "逾期未到-调拨滞后TRF"),
    ("FD02", "WH-HZ", "WH-SH", 140, "2026-12-09", None, "逾期未到-调拨滞后TRF"),
    ("FE01", "WH-NJ", "WH-SH", 110, "2026-12-10", None, "逾期未到-调拨滞后TRF"),
    ("WS03", "WH-SH", "WH-NJ", 160, "2026-12-11", None, "预计12-11到货(48h内)"),
    ("DP02", "WH-HZ", "WH-SH", 190, "2026-12-11", None, "预计12-11到货(48h内)"),
    ("CR02", "WH-NJ", "WH-SH", 130, "2026-12-12", None, "预计12-12到货(48h界点)"),
    ("FD03", "WH-HZ", "WH-SH", 90, "2026-12-12", None, "预计12-12到货(48h界点)"),
    ("MF02", "WH-SH", "WH-NJ", 80, "2026-12-10", "2026-12-10", "南京仓平衡"),
    ("FE02", "WH-NJ", "WH-SH", 100, "2026-12-13", None, "预计12-13到货(48h外)"),
]
TRF_ORDERS = []
for i, (sku, frm, to, qty, eta, act, note) in enumerate(TRANSFERS, 1):
    eta_d = _eta_date(eta)
    act_d = _eta_date(act) if act else None
    # 状态判定：已签收 / 逾期未到(eta<=基准日) / 在途
    if act_d is not None:
        status = "已签收"
        arrive_dt = datetime(act_d.year, act_d.month, act_d.day, 10, 0)
    else:
        status = "逾期未到" if eta_d <= BASE_DATE else "在途"
        arrive_dt = None
    TRF_ORDERS.append(dict(
        tid=f"TR-{i:03d}", sku=sku, frm=frm, to=to, qty=qty,
        eta_d=eta_d, act_d=act_d, status=status, note=note,
        arrive_dt=arrive_dt,
    ))
N_TRF = len(TRF_ORDERS)
# 调拨到货分配：已签收且到货时点在监控窗口内 -> 该SKU在入仓的渠道对按均分获得 Q
# 逾期未到/在途 -> 不进入台账 Q；在途且 eta 在48h窗 -> 计入在途48h
# 延迟签收(DP01->WH-NJ act=12-06) -> 出仓侧 q_out 于实际签收日，入仓侧 q_in 同日

# 预售定金单（~40笔）：(sku, ch, qty成单, 定金日day, 发货日day|None=48h窗内)
PRESALE = [
    ("MF01", "TM", 18, 2, 6), ("MF01", "JD", 12, 2, 7), ("MF02", "JD", 14, 3, 8),
    ("MF02", "TM", 10, 3, 9), ("MF03", "JD", 8, 4, 9), ("MF04", "TM", 6, 5, 10),
    ("DP01", "TM", 30, 2, 5), ("DP01", "JD", 22, 2, 6), ("DP01", "DY", 18, 3, 7),
    ("DP02", "TM", 26, 3, 6), ("DP02", "JD", 20, 3, 8), ("DP03", "JD", 16, 4, 8),
    ("DP03", "TM", 12, 4, 9), ("DP04", "DY", 10, 5, 9), ("DP04", "TM", 8, 5, 10),
    ("WS01", "TM", 40, 2, 5), ("WS01", "JD", 28, 2, 6), ("WS01", "DY", 24, 3, 6),
    ("WS02", "JD", 30, 3, 6), ("WS02", "TM", 22, 3, 7), ("WS02", "DY", 20, 4, 7),
    ("WS03", "DY", 18, 4, 8), ("WS03", "TM", 15, 4, 9), ("WS04", "TM", 12, 5, 9),
    ("WS04", "DY", 10, 6, 9), ("CR01", "JD", 20, 2, 6), ("CR01", "DY", 16, 3, 7),
    ("CR02", "TM", 14, 3, 8), ("CR02", "JD", 10, 4, 9), ("CR03", "JD", 8, 4, 9),
    ("CR03", "TM", 6, 5, 10), ("CR04", "DY", 5, 6, 10), ("FD01", "JD", 18, 2, 6),
    ("FD01", "TM", 14, 3, 7), ("FD02", "TM", 16, 3, 7), ("FD02", "JD", 12, 4, 8),
    ("FD03", "DY", 10, 4, 8), ("FD03", "TM", 8, 5, 9), ("FD04", "JD", 6, 5, 10),
    ("FE01", "TM", 12, 2, 6), ("FE01", "DY", 9, 3, 8), ("FE01", "DY", 7, 4, 9),
    ("FE02", "DY", 10, 3, 8), ("FE02", "DY", 8, 4, 9), ("FE02", "TM", 8, 5, 10),
    ("FE03", "TM", 6, 5, 10), ("FE03", "TM", 5, 6, 11), ("FE04", "TM", 4, 6, 11),
    ("MF01", "TM", 10, 7, 11), ("DP01", "DY", 12, 7, 11), ("WS01", "DY", 15, 8, 11),
    ("FE04", "TM", 3, 7, 11),
]
N_PRESALE = len(PRESALE)
assert N_PRESALE == 52

# 活动报名库存：每 pair 承诺量 = D48 需求 × 活动占比（后续 D48 定标后回填）
ACT_RATIO = {}
_ACT_RNG = random.Random(20261210)
for p in PAIRS:
    r = _ACT_RNG.uniform(0.55, 0.85)
    if (p["sku"], p["ch"]) in ACT_KEYS:
        r = _ACT_RNG.uniform(0.92, 1.05)   # ACT 对承诺激进
    if (p["sku"], p["ch"]) == B6_KEY:
        r = -1.0                          # 占位，后面按 T+res 精确回填
    ACT_RATIO[(p["sku"], p["ch"])] = r

# 48h新增锁定/占用计划：直播排期(48h窗内场次) + 活动预留增量 + 预售新增占用
# 48h窗 = 2026-12-11~12-12；本数据集直播排期集中在监控期内，48h窗内新增锁定主要来自
# 预售定金新激活(12-11/12-12定金)与活动预留追加——按 pair 给定值，来源见附件04说明。
NEW_LOCK_48 = {}
_LOCK_RNG = random.Random(20261211)
for p in PAIRS:
    # 基准：pair_daily×0~0.8；FEED/纸尿裤等易锁定 SKU 偏高
    base = p["pair_daily"] * _LOCK_RNG.uniform(0.0, 0.8)
    if p["sku"] in ("WS01", "WS02", "DP01", "DP02", "MF01"):
        base += p["pair_daily"] * _LOCK_RNG.uniform(0.3, 0.9)
    NEW_LOCK_48[(p["sku"], p["ch"])] = int(round(base))

# 渠道配额：D48×ratio；QUE 对 ratio<1 触发挤压
QUOTA_RATIO = {}
_Q_RNG = random.Random(20261212)
for p in PAIRS:
    k = (p["sku"], p["ch"])
    if k in QUE_KEYS:
        QUOTA_RATIO[k] = _Q_RNG.uniform(0.55, 0.80)
    else:
        QUOTA_RATIO[k] = _Q_RNG.uniform(1.02, 1.30)

# 安全库存：pair_daily × 天数
SAFETY = {}
_S_RNG = random.Random(20261213)
for p in PAIRS:
    days = _S_RNG.uniform(2.0, 3.6)
    SAFETY[(p["sku"], p["ch"])] = int(round(p["pair_daily"] * days))
# B2 对安全库存后续按 T 精确回填

# 48h预测销量 D48 = pair_daily × 4.2 × adj
D48 = {}
_FC_RNG = random.Random(20261214)
for p in PAIRS:
    k = (p["sku"], p["ch"])
    adj = _FC_RNG.uniform(0.92, 1.12)
    if k == B1_KEY:
        adj = -1.0
    D48[k] = adj
# ============================================================
# 六、需求序列与事件脚本（两阶段仿真）
# ============================================================
# fc_factor：正常 0.95-1.08；FCST 对 0.68-0.80（系统性低估 -> 实际>预测）
FC_FACTOR = {}
_J_RNG = random.Random(20261220)
for p in PAIRS:
    k = (p["sku"], p["ch"])
    if k in FCST_KEYS:
        FC_FACTOR[k] = _J_RNG.uniform(0.68, 0.80)
    else:
        FC_FACTOR[k] = _J_RNG.uniform(0.95, 1.08)

# 活动预留计划：day1/4/7 的 20:00 时点分三次预留（idx=day*4）
RESERVE_STEPS = [(1, 0.22), (4, 0.20), (7, 0.18)]   # 占 pair_daily 比例区间由 rng 定
RESERVE_Q = {}
_R_RNG = random.Random(20261221)
for p in PAIRS:
    k = (p["sku"], p["ch"])
    scale = 0.35 if k in ACT_KEYS else (0.15 if k in QUE_KEYS else 1.0)
    RESERVE_Q[k] = [round(p["pair_daily"] * f * _R_RNG.uniform(0.7, 1.3) * scale)
                    for _d, f in RESERVE_STEPS]

# 预售占用/到货事件 per pair: presale_delta[p][idx]=dP, presale_extra[p][idx]=qty(计入L,M)
def build_presale_events():
    dP = defaultdict(lambda: defaultdict(int))
    extra = defaultdict(lambda: defaultdict(int))
    for sku, ch, qty, ad, sd in PRESALE:
        p = PAIR_BY_KEY.get((sku, ch))
        if p is None:
            continue
        k = (sku, ch)
        ai = first_inst_of_day(ad)
        dP[k][ai] += qty
        if sd <= 9:
            si_ = first_inst_of_day(sd)
            dP[k][si_] -= qty
            extra[k][si_] += qty          # 发货量计入当小时销量与预测
    return dP, extra

PRESALE_D, PRESALE_EXTRA = build_presale_events()

# 调拨分配：qin/qout per pair per instant；inbound48 per pair
QIN = defaultdict(lambda: defaultdict(int))
QOUT = defaultdict(lambda: defaultdict(int))
INBOUND48 = defaultdict(int)
TRF_HIT_ORDERS = []   # (order, affected pair keys)
def alloc_shares(sku, wh, qty):
    """该SKU在wh的渠道对均分，余量给pair序在前者。"""
    cands = [p for p in PAIRS if p["sku"] == sku and p["wh"] == wh]
    if not cands:
        return []
    base = qty // len(cands)
    rem = qty - base * len(cands)
    out = []
    for i, p in enumerate(cands):
        out.append((p["pidx"], base + (rem if i == 0 else 0)))
    return out

for oi, o in enumerate(TRF_ORDERS):
    sku_si = SKU_BY_CODE[o["sku"]][0] if False else next(i for i, s in enumerate(SKUS) if s[0] == o["sku"])
    # 入仓侧：已签收且到货日在监控期内 -> qin；48h窗内在途 -> inbound48
    if o["act_d"] is not None:
        ai = inst_idx_of(datetime(o["act_d"].year, o["act_d"].month, o["act_d"].day, 20, 0))
        if ai is not None:
            for pi, sh in alloc_shares(o["sku"], o["to"], o["qty"]):
                QIN[pi][ai] += sh
        # 出仓侧：预计到货日同时视为发货日（简化），在监控期内 -> qout
        oi_ = inst_idx_of(datetime(o["eta_d"].year, o["eta_d"].month, o["eta_d"].day, 20, 0))
        if oi_ is not None:
            for pi, sh in alloc_shares(o["sku"], o["frm"], o["qty"]):
                QOUT[pi][oi_] += sh
    else:
        # 未签收：eta 在 (BASE_DT, FC_END] -> inbound48；eta<=BASE_DATE -> 逾期未到(不计入48h)
        eta_in_48 = (o["eta_d"] > BASE_DATE) and (o["eta_d"] <= date(2026, 12, 12))
        if eta_in_48:
            for pi, sh in alloc_shares(o["sku"], o["to"], o["qty"]):
                INBOUND48[pi] += sh
        # TRF 异常候选：逾期未到 或 延迟签收(act>eta)
        delayed = (o["act_d"] is not None) and (o["act_d"] > o["eta_d"])
        overdue = (o["act_d"] is None) and (o["eta_d"] <= BASE_DATE)
        if delayed or overdue:
            TRF_HIT_ORDERS.append((o, o["to"]))

# 直播锁定事件 per pair: sessions -> lock balance dynamics
PAIR_SESSIONS = defaultdict(list)
for li, (sku, ch, _lq, s0, s1, note) in enumerate(LIVESTREAMS):
    p = PAIR_BY_KEY[(sku, ch)]
    PAIR_SESSIONS[p["pidx"]].append(dict(li=li, sku=sku, ch=ch, lock=0,
                                       start=s0, end=s1, note=note, oversold=(sku, ch) in LIV_OVERSOLD))

# ============================================================
# 七、需求序列 M/L 生成（不依赖库存）
rng_dem = random.Random(20261230)
DEM = {}   # pidx -> {"M":[..], "L":[..]}
for p in PAIRS:
    k = (p["sku"], p["ch"])
    Ms, Ls = [], []
    for ins in INSTANTS:
        d, h = ins["day"], ins["hour"]
        base = p["pair_daily"] * DAY_MULT[d] * HOUR_W[h] * coupon_uplift(p["ch"], p["sku"], d)
        m = max(1, int(round(base * FC_FACTOR[k])))
        jit = rng_dem.uniform(0.90, 1.10)
        if k in FCST_KEYS and d >= 6:
            jit *= rng_dem.uniform(1.15, 1.45)
        l = max(0, int(round(base * jit)))
        Ms.append(m)
        Ls.append(l)
    # 预售发货量并入当小时销量与预测
    for idx, q in PRESALE_EXTRA.get(k, {}).items():
        Ms[idx] += q
        Ls[idx] += q
    DEM[p["pidx"]] = {"M": Ms, "L": Ls}

# B4 边界：FE03-JD 两个小时 L=1.30*M 恰=阈值（M取10倍数保证精确）
_b4p = PAIR_BY_KEY[B4_KEY]["pidx"]
for _i in (30, 34):
    _m = max(10, int(round(DEM[_b4p]["M"][_i] / 10.0)) * 10)
    DEM[_b4p]["M"][_i] = _m
    DEM[_b4p]["L"][_i] = int(round(_m * 1.3))

# ============================================================
# 八、T_end 目标与期初库存反解（两阶段仿真）
def depletion_of(p, with_locks):
    """不含 init 的总消耗 = sum(L + dN + dO + dP + qout - qin)；with_locks 控制直播锁。"""
    pi = p["pidx"]
    k = (p["sku"], p["ch"])
    tot = 0
    if with_locks:
        # 直播锁：激活+lock、锁定销量-、到期释放-；锁定销量=min(剩余,L分配)
        sessions = sorted(PAIR_SESSIONS.get(pi, []), key=lambda s: s["start"])
        rem = {s["li"]: s["lock"] for s in sessions}
        active = []
        for i, ins in enumerate(INSTANTS):
            for s in sessions:
                if s["start"] == i:
                    active.append(s)
            Lleft = DEM[pi]["L"][i]
            sold = 0
            for s in active:
                take = min(rem[s["li"]], Lleft)
                rem[s["li"]] -= take
                Lleft -= take
                sold += take
            rel = 0
            for s in list(active):
                if s["end"] == i:
                    rel += rem[s["li"]]
                    active.remove(s)
            dN = sum(s["lock"] for s in sessions if s["start"] == i) - sold - rel
            tot += DEM[pi]["L"][i] + dN
            tot += PRESALE_D.get(k, {}).get(i, 0)
            # 预留三步
            for si_, (dd, _f) in enumerate(RESERVE_STEPS):
                if first_inst_of_day(dd) == i:
                    tot += RESERVE_Q[k][si_]
            tot += QOUT.get(pi, {}).get(i, 0) - QIN.get(pi, {}).get(i, 0)
        return tot
    else:
        for i, ins in enumerate(INSTANTS):
            tot += DEM[pi]["L"][i]
            tot += PRESALE_D.get(k, {}).get(i, 0)
            for si_, (dd, _f) in enumerate(RESERVE_STEPS):
                if first_inst_of_day(dd) == i:
                    tot += RESERVE_Q[k][si_]
            tot += QOUT.get(pi, {}).get(i, 0) - QIN.get(pi, {}).get(i, 0)
        return tot


def simulate_pair(p, init_inv, lock_qtys):
    """完整仿真一个 pair，返回 40 行 dict。lock_qtys: li->qty。"""
    pi = p["pidx"]
    k = (p["sku"], p["ch"])
    sessions = []
    for s in PAIR_SESSIONS.get(pi, []):
        s2 = dict(s)
        s2["lock"] = lock_qtys.get(s["li"], 0)
        sessions.append(s2)
    sessions.sort(key=lambda s: s["start"])
    rem = {}
    N = O = P = 0
    V = init_inv
    rows = []
    res_added = [0, 0, 0]
    for i, ins in enumerate(INSTANTS):
        dN = dO = dP = 0
        # 直播锁激活
        for s in sessions:
            if s["start"] == i and s["lock"] > 0:
                rem[s["li"]] = s["lock"]
                N += s["lock"]
                dN += s["lock"]
        # 锁定销量消耗（L 优先扣锁）
        Lleft = DEM[pi]["L"][i]
        sold = 0
        for s in sorted([s for s in sessions if s["li"] in rem], key=lambda s: s["start"]):
            take = min(rem[s["li"]], Lleft)
            rem[s["li"]] -= take
            Lleft -= take
            sold += take
            N -= take
            dN -= take
        # 到期释放
        for s in list(sessions):
            if s["li"] in rem and s["end"] == i:
                rel = rem.pop(s["li"])
                N -= rel
                dN -= rel
        # 活动预留
        for si_, (dd, _f) in enumerate(RESERVE_STEPS):
            if first_inst_of_day(dd) == i:
                O += RESERVE_Q[k][si_]
                dO += RESERVE_Q[k][si_]
        # 预售占用
        dP += PRESALE_D.get(k, {}).get(i, 0)
        P += dP
        qin = QIN.get(pi, {}).get(i, 0)
        qout = QOUT.get(pi, {}).get(i, 0)
        V_new = V - DEM[pi]["L"][i] - dN - dO - dP - qout + qin
        rows.append(dict(
            ins=ins, L=DEM[pi]["L"][i], M=DEM[pi]["M"][i],
            K=V, N=N, O=O, P=P, qin=qin, qout=qout, V=V_new,
            N0=rows[-1]["N"] if rows else 0, O0=rows[-1]["O"] if rows else 0,
            P0=rows[-1]["P"] if rows else 0,
        ))
        V = V_new
    return rows


# ============================================================
# 九、D48/配额/安全库存定标 + 角色化 T_end 求解 + 两阶段仿真
# ============================================================
# D48 定标（B1 对固定 395 以凑整缺口率）
for p in PAIRS:
    k = (p["sku"], p["ch"])
    if k == B1_KEY:
        D48[k] = 395
    else:
        D48[k] = int(round(p["pair_daily"] * 4.2 * D48[k]))
    p["d48"] = max(D48[k], 30)
    p["quota"] = int(round(p["d48"] * QUOTA_RATIO[k]))
    p["inbound48"] = INBOUND48.get(p["pidx"], 0)
    p["newlock48"] = NEW_LOCK_48[k]
    p["safety"] = SAFETY[k]
    p["fc"] = FC_FACTOR[k]

ROLE_OF = {}
for k in ACT_KEYS:
    ROLE_OF[k] = "high"          # 活动预留不足对：库存紧张+承诺激进 -> 高风险且ACT命中
for k in RISK_HIGH_KEYS:
    ROLE_OF[k] = "high"
for k in RISK_MID_KEYS:
    ROLE_OF[k] = "mid"
for k in RISK_WATCH_KEYS:
    ROLE_OF[k] = "watch"
ROLE_OF[B1_KEY] = "b1"
ROLE_OF[B2_KEY] = "b2"
ROLE_OF[B3_KEY] = "high"   # 基准期末可售恰=0 -> T_end 覆盖为0（见下）
ROLE_OF[B4_KEY] = "normal"
ROLE_OF[B6_KEY] = "normal"
# TRF 受影响对补角色（保证 AB>0 才能命中 TRF）
for k in [("CR01", "DY"), ("FD02", "DY"), ("FD02", "JD")]:
    if k not in ROLE_OF:
        ROLE_OF[k] = "mid"
for k in [("FE01", "DY")]:
    if k not in ROLE_OF:
        ROLE_OF[k] = "mid"

_g_rng = random.Random(20261240)


def avail_target_for(p, role):
    Q = p["d48"]
    if role == "high":
        g = _g_rng.uniform(0.24, 0.40)
        return int(round(Q * (1 - g))), g
    if role == "mid":
        g = _g_rng.uniform(0.06, 0.17)
        return int(round(Q * (1 - g))), g
    if role == "b1":
        return 316, 0.20
    if role == "watch":
        return Q + 10, 0.0
    if role == "b2":
        return Q + 30, 0.0
    # normal：可用量 = Q + 安全库存 + 余量 -> AB=0 且 T>安全库存
    return Q + p["safety"] + _g_rng.randint(30, 150), 0.0


def solve_pair(p, role):
    """求 T_end 使 avail 达角色目标；返回 (T, avail_eff, gap_rate)。"""
    avail_t, g = avail_target_for(p, role)
    for _ in range(4):
        oin, pn = p["inbound48"], p["newlock48"]
        T = max(0, avail_t - oin + pn)
        avail_eff = T + oin - pn
        AB = max(p["d48"] - avail_eff, 0)
        rate = AB / p["d48"] if p["d48"] else 0
        ok = True
        if role == "high" and not (AB > 0 and rate > 0.20):
            ok = False
        elif role == "mid" and not (0 < rate <= 0.20):
            ok = False
        elif role == "b1" and abs(rate - 0.20) > 1e-9:
            ok = False
        elif role in ("watch", "b2") and AB != 0:
            ok = False
        elif role == "normal" and not (AB == 0 and T >= p["safety"]):
            ok = False
        if ok:
            return T, avail_eff, rate
        # 调 avail_t：高/中风险差额补齐
        if role in ("high", "mid", "b1"):
            want_AB = p["d48"] - avail_t if role != "b1" else 79
            avail_t = p["d48"] - want_AB
        else:
            avail_t += p["d48"]
    return T, avail_eff, rate


# ---- 阶段A：无直播锁仿真 -> V_base（用于定锁量）----
SIM = {}
INIT = {}
for p in PAIRS:
    pi = p["pidx"]
    k = (p["sku"], p["ch"])
    role = ROLE_OF.get(k, "normal")
    p["role"] = role
    # depletion without locks: simulate init=0
    rows0 = simulate_pair(p, 0, {})
    depl0 = -rows0[-1]["V"]
    T, avail_eff, rate = solve_pair(p, role)
    if k == B3_KEY:
        # B3：基准期末可售恰=0 -> 缺货标记"否"但风险=高（可用量仅剩在途/配额口径）
        T = 0
        avail_eff = max(0 + p["inbound48"] - p["newlock48"], 0)
        rate = max(p["d48"] - avail_eff, 0) / p["d48"]
    p["t_end"] = T
    p["avail48"] = avail_eff
    p["gap_rate"] = rate
    init_est = T + depl0
    rowsA = simulate_pair(p, init_est, {})
    SIM[p["pidx"]] = {"base_rows": rowsA, "depl0": depl0, "t_end": T}

# ---- 直播锁定量反解 ----
for p in PAIRS:
    pi = p["pidx"]
    for s in PAIR_SESSIONS.get(pi, []):
        rowsA = SIM[pi]["base_rows"]
        avail_start = max(0, rowsA[s["start"] - 1]["V"] if s["start"] > 0 else rowsA[0]["K"])
        if s["oversold"]:
            s["lock"] = avail_start + _g_rng.randint(18, 55)
        else:
            s["lock"] = max(8, int(avail_start * _g_rng.uniform(0.35, 0.60)))

# ---- 阶段B：含锁仿真 init=0 -> depletion -> init=T+depl -> 终仿真 ----
for p in PAIRS:
    pi = p["pidx"]
    lock_qtys = {s["li"]: s["lock"] for s in PAIR_SESSIONS.get(pi, [])}
    rows0 = simulate_pair(p, 0, lock_qtys)
    depl = -rows0[-1]["V"]
    init = p["t_end"] + depl
    rows = simulate_pair(p, init, lock_qtys)
    assert rows[-1]["V"] == p["t_end"], (p["sku"], p["ch"], rows[-1]["V"], p["t_end"])
    SIM[pi]["rows"] = rows
    INIT[pi] = init
    assert init >= 0, (p["sku"], p["ch"], init)

# B3 边界记录：FD03-JD 基准期末可售恰=0（T_end=0 已在求解阶段覆盖）
_b3rows = SIM[PAIR_BY_KEY[B3_KEY]["pidx"]]["rows"]
B3_PATCH = {"pair": B3_KEY, "base_V": _b3rows[BASE_INSTANT_IDX]["V"],
            "neg_hours": sum(1 for r in _b3rows if r["V"] < 0)}

# ---- 汇总 pair 指标 ----
PAIR_STATS = {}
for p in PAIRS:
    pi = p["pidx"]
    k = (p["sku"], p["ch"])
    rows = SIM[pi]["rows"]
    bi = BASE_INSTANT_IDX
    sales = sum(r["L"] for r in rows)
    fcst = sum(r["M"] for r in rows)
    dev = sum(r["L"] - r["M"] for r in rows)
    dev_pos = sum(max(r["L"] - r["M"], 0) for r in rows)
    # FCST：>=2 个小时 L > 1.3*M（整数比 10L>13M）
    hot = sum(1 for r in rows if 10 * r["L"] > 13 * r["M"])
    oversell_hours = [i for i, r in enumerate(rows) if r["V"] < 0]
    # 直播窗内负库存小时
    sess_idx = set()
    for s in PAIR_SESSIONS.get(pi, []):
        for i in range(s["start"], s["end"] + 1):
            sess_idx.add(i)
    liv_neg = [i for i in oversell_hours if i in sess_idx]
    p.update(dict(
        init_inv=INIT[pi],
        base_V=rows[bi]["V"], base_N=rows[bi]["N"], base_O=rows[bi]["O"], base_P=rows[bi]["P"],
        base_K=rows[bi]["K"],
        sales_total=sales, fc_total=fcst, dev_total=dev, dev_pos=dev_pos,
        hot_hours=hot, oversell_hours=len(oversell_hours), liv_neg_hours=len(liv_neg),
        min_V=min(r["V"] for r in rows),
    ))
    PAIR_STATS[pi] = rows

# ============================================================
# 十、活动报名库存 ACT_NEED 与五类异常命中判定
# ============================================================
_act_rng = random.Random(20261250)
HITS = []   # dict: hit_id, sku, sku_name, cat, cat_name, ch, ch_name, wh, wh_name,
            #       type_code, type_name, basis, qty, price, amount, first_dt, pair_idx
_hit_seq = 0


def add_hit(p, tcode, tname, basis, qty, first_dt):
    global _hit_seq
    _hit_seq += 1
    qty = int(qty)
    amt = q2(D(qty) * p["price"])
    HITS.append(dict(
        hid=f"EX-{_hit_seq:03d}", pidx=p["pidx"], sku=p["sku"], sku_name=p["sku_name"],
        cat=p["cat"], cat_name=p["cat_name"], ch=p["ch"], ch_name=p["ch_name"],
        wh=p["wh"], wh_name=p["wh_name"], tcode=tcode, tname=tname, basis=basis,
        qty=qty, price=p["price"], amount=amt, first_dt=first_dt,
    ))


TYPE_NAMES = {
    "ACT": "活动库存预留不足",
    "LIV": "直播秒杀超卖",
    "QUE": "渠道配额挤压",
    "TRF": "仓间调拨滞后",
    "FCST": "高峰需求预测偏差",
}
BASE_DT_STR = BASE_DT.strftime("%Y-%m-%d %H:%M")

for p in PAIRS:
    pi = p["pidx"]
    k = (p["sku"], p["ch"])
    rows = SIM[pi]["rows"]
    bi = BASE_INSTANT_IDX
    pool = p["base_V"] + p["base_O"]          # 活动可用池 = 基准可售 + 活动预留余额
    if k in ACT_KEYS:
        p["act_need"] = pool + _act_rng.randint(18, 70)
    elif k == B6_KEY:
        p["act_need"] = pool                  # 恰=pool -> ACT缺口=0 不触发
    else:
        p["act_need"] = int(round(p["d48"] * _act_rng.uniform(0.55, 0.85)))
    p["act_gap"] = max(p["act_need"] - pool, 0)
    # ---- ACT 活动库存预留不足 ----
    if p["act_gap"] > 0:
        add_hit(p, "ACT", TYPE_NAMES["ACT"],
                f"活动报名库存{p['act_need']}件 > 可售{p['base_V']}+预留{p['base_O']}={pool}件",
                p["act_gap"], BASE_DT_STR)
    # ---- QUE 渠道配额挤压 ----
    p["que_gap"] = max(p["d48"] - p["quota"], 0)
    if p["que_gap"] > 0:
        add_hit(p, "QUE", TYPE_NAMES["QUE"],
                f"48h预测{p['d48']}件 > 渠道配额{p['quota']}件",
                p["que_gap"], BASE_DT_STR)
    # ---- FCST 高峰需求预测偏差 ----
    if p["hot_hours"] >= 2:
        first_i = next(i for i, r in enumerate(rows) if 10 * r["L"] > 13 * r["M"])
        fdt = rows[first_i]["ins"]["dt"].strftime("%Y-%m-%d %H:%M")
        add_hit(p, "FCST", TYPE_NAMES["FCST"],
                f"监控期{p['hot_hours']}个小时实际销量超预测30%以上,累计正偏差{p['dev_pos']}件",
                p["dev_pos"], fdt)
    # ---- LIV 直播秒杀超卖 ----
    if p["liv_neg_hours"] > 0:
        sess_idx = set()
        for s in PAIR_SESSIONS.get(pi, []):
            for i in range(s["start"], s["end"] + 1):
                sess_idx.add(i)
        neg_vs = [rows[i]["V"] for i in sess_idx if rows[i]["V"] < 0]
        qty = max(0, -min(neg_vs)) if neg_vs else 0
        first_i = min(i for i in sess_idx if rows[i]["V"] < 0)
        fdt = rows[first_i]["ins"]["dt"].strftime("%Y-%m-%d %H:%M")
        add_hit(p, "LIV", TYPE_NAMES["LIV"],
                f"直播锁定窗口内{p['liv_neg_hours']}个监控小时期末可售为负,峰值超卖{qty}件",
                qty, fdt)

# ---- TRF 仓间调拨滞后：按受影响 pair 生成 ----
for o, dest_wh in TRF_HIT_ORDERS:
    cands = [p for p in PAIRS if p["sku"] == o["sku"] and p["wh"] == dest_wh]
    for p in cands:
        # TRF 命中要求该对 48h 净缺口>0（滞后确实影响风险）
        avail_eff = max(p["t_end"] + p["inbound48"] - p["newlock48"], 0)
        ab = max(p["d48"] - avail_eff, 0)
        if ab <= 0:
            continue
        kind = "逾期未到" if o["act_d"] is None else "延迟签收"
        eta_s = o["eta_d"].strftime("%Y-%m-%d")
        add_hit(p, "TRF", TYPE_NAMES["TRF"],
                f"调拨单{o['tid']} {o['sku']} {o['frm']}→{o['to']} {o['qty']}件 {kind}(预计{eta_s})",
                o["qty"], eta_s + " 23:59")

HITS.sort(key=lambda h: (h["tcode"], h["sku"], h["ch"]))
for i, h in enumerate(HITS, 1):
    h["hid"] = f"EX-{i:03d}"
N_HITS = len(HITS)
HIT_BY_PAIR = defaultdict(list)
for h in HITS:
    HIT_BY_PAIR[h["pidx"]].append(h)

# ---- 边界安全库存回填：B2 恰=安全库存；关注对 安全库存>T ----
for p in PAIRS:
    k = (p["sku"], p["ch"])
    if k == B2_KEY:
        p["safety"] = p["t_end"]                      # 恰=安全库存 -> 不判关注
    elif p["role"] == "watch":
        p["safety"] = p["t_end"] + _act_rng.randint(12, 55)

# ---- 判定复核：每对重算 verdict 并与角色比对 ----
VERDICT_MISMATCH = []
for p in PAIRS:
    avail_eff = max(p["t_end"] + p["inbound48"] - p["newlock48"], 0)
    ab = max(p["d48"] - avail_eff, 0)
    rate = ab / p["d48"] if p["d48"] else 0
    if ab > 0:
        v = "高风险" if rate > 0.20 else "中风险"
    else:
        v = "关注" if p["t_end"] < p["safety"] else "正常"
    p["verdict"] = v
    p["ab48"] = ab
    exp = {"high": "高风险", "mid": "中风险", "b1": "中风险", "watch": "关注"}.get(p["role"], "正常")
    if v != exp:
        VERDICT_MISMATCH.append((p["sku"], p["ch"], p["role"], v, p["t_end"], p["safety"],
                                 p["d48"], p["inbound48"], p["newlock48"], rate))

# ============================================================
# 十一、统计与边界判例核验
# ============================================================
# 仓库在库总库存 = Σ对(基准可售+锁定+预留+预售占用) + 安全库存 + 自由可调库存
WH_STOCK = {}
for w in WAREHOUSES:
    code = w[0]
    ps = [p for p in PAIRS if p["wh"] == code]
    alloc = sum(p["base_V"] + p["base_N"] + p["base_O"] + p["base_P"] for p in ps)
    safety = int(w[4])
    free = int(w[5])
    WH_STOCK[code] = dict(safety=safety, free=free, stock=alloc + safety + free,
                          alloc=alloc, pairs=len(ps))
    w = list(w)
# 在途调拨量（未签收订单到本仓数量合计）
WH_TRANSIT = {c: sum(o["qty"] for o in TRF_ORDERS if o["to"] == c and o["act_d"] is None)
              for c in WH_CODES}
# 调拨滞后单数（逾期未到+延迟签收）
WH_LAG = {}
for c in WH_CODES:
    WH_LAG[c] = sum(1 for o in TRF_ORDERS
                    if o["to"] == c and ((o["act_d"] is None and o["eta_d"] <= BASE_DATE)
                                         or (o["act_d"] is not None and o["act_d"] > o["eta_d"])))

VERDICT_COUNT = Counter(p["verdict"] for p in PAIRS)
HIT_TYPE_COUNT = Counter(h["tcode"] for h in HITS)
TOTAL_SALES = sum(p["sales_total"] for p in PAIRS)
TOTAL_FCST = sum(p["fc_total"] for p in PAIRS)
TOTAL_DEV = sum(p["dev_total"] for p in PAIRS)
TOTAL_NEG_HOURS = sum(p["oversell_hours"] for p in PAIRS)
SHARED_POOL = {"TM": 150, "JD": 120, "DY": 100}   # 渠道共享库存池48h可调用量


def pair_restock(p):
    """应急补货量=净缺口按SKU最小补货单位向上取整；无缺口为0。"""
    if p["ab48"] <= 0:
        return 0
    return int(round(-(-p["ab48"] // p["moq"]) * p["moq"]))


TOTAL_RESTOCK = sum(pair_restock(p) for p in PAIRS)
# 渠道层配额建议：上调=该渠道SKU×渠道配额挤压缺口合计超出共享池可调用量的部分；
# 下调=配额合计超出48h需求×1.2的冗余部分。
QUE_GAP_CH = {c: sum(p["que_gap"] for p in PAIRS if p["ch"] == c) for c in CH_CODES}
QUOTA_UP = sum(max(QUE_GAP_CH[c] - SHARED_POOL[c], 0) for c in CH_CODES)
QUOTA_DN = sum(max(sum(p["quota"] for p in PAIRS if p["ch"] == c)
                   - sum(p["d48"] for p in PAIRS if p["ch"] == c) * 1.2, 0) for c in CH_CODES)
GAP_AMOUNT = float(sum(p["ab48"] * p["price"] for p in PAIRS))

BOUNDARY = {}
_p = PAIR_BY_KEY[B1_KEY]
BOUNDARY["B1_恰20pct缺口率"] = {
    "pair": B1_KEY, "d48": _p["d48"], "avail": _p["avail48"],
    "gap": _p["ab48"], "rate": _p["gap_rate"], "verdict": _p["verdict"],
    "expect": "rate=0.200000 -> 中风险"}
_p = PAIR_BY_KEY[B2_KEY]
BOUNDARY["B2_恰安全库存"] = {
    "pair": B2_KEY, "t_end": _p["t_end"], "safety": _p["safety"],
    "verdict": _p["verdict"], "expect": "T=安全库存 -> 正常(严格小于才关注)"}
BOUNDARY["B3_基准期末可售恰0"] = {
    "pair": B3_KEY, "base_V": B3_PATCH["base_V"], "neg_hours": B3_PATCH["neg_hours"],
    "verdict": PAIR_BY_KEY[B3_KEY]["verdict"], "expect": "V=0 -> 缺货标记否,风险高"}
_p = PAIR_BY_KEY[B4_KEY]
BOUNDARY["B4_FCST恰30%"] = {
    "pair": B4_KEY, "hot_hours": _p["hot_hours"], "verdict": _p["verdict"],
    "expect": ">=2小时且严格>30%才触发;恰=1.30不计"}
_p48a = [o for o in TRF_ORDERS if o["eta_d"] == date(2026, 12, 12) and o["act_d"] is None]
_p48b = [o for o in TRF_ORDERS if o["eta_d"] == BASE_DATE and o["act_d"] is None]
BOUNDARY["B5_调拨界点"] = {
    "eta_1212_in48": [o["tid"] for o in _p48a], "eta_1210_overdue": [o["tid"] for o in _p48b],
    "expect": "预计到货<=基准日判逾期未到;12-11/12-12计入48h在途"}
_p = PAIR_BY_KEY[B6_KEY]
BOUNDARY["B6_ACT恰等于池"] = {
    "pair": B6_KEY, "act_need": _p["act_need"], "pool": _p["base_V"] + _p["base_O"],
    "act_gap": _p["act_gap"], "expect": "ACT缺口=0 -> 不触发"}

# ============================================================
# 十二、附件生成
# ============================================================
def new_wb():
    return openpyxl.Workbook()


def build_att01():
    wb = new_wb()
    ws = wb.active
    ws.title = "监控任务总账"
    rows = [
        ("项目", "内容"),
        ("任务编号", TID),
        ("品牌主体", f"{ENTITY}（{LEGAL_ENTITY}）"),
        ("监控场景", "双12大促预热期缺货异常专项识别"),
        ("监控周期", "2026-12-01 至 2026-12-10（预热期10天）"),
        ("监控粒度", "SKU×渠道，小时级；每日 20:00/21:00/22:00/23:00 四个直播预热峰值监控小时"),
        ("监控时点数", f"{MON_DAYS}天×{len(MON_HOURS)}小时={N_INSTANTS}个时点"),
        ("渠道阵地", "天猫、京东、抖音 3 个阵地"),
        ("活动SKU数", "24 个"),
        ("SKU×渠道监控对", f"{N_PAIRS} 对（天猫24+京东20+抖音18）"),
        ("小时快照记录", f"{N_PAIRS}对×{N_INSTANTS}时点={N_PAIRS*N_INSTANTS} 行"),
        ("基准快照时刻", BASE_DT_STR),
        ("预测窗口", "未来48小时：2026-12-11 00:00 至 2026-12-12 23:00"),
        ("输入数据", "活动报名库存、直播间锁库存、优惠券放量、预售定金单、库存分仓调拨、预测销量、实时可售库存"),
        ("异常类型", "活动库存预留不足/直播秒杀超卖/渠道配额挤压/仓间调拨滞后/高峰需求预测偏差（5类）"),
        ("交付物", "未来48小时缺货风险清单、应急补货量、渠道配额调整建议"),
        ("判定口径", "详见附件02《缺货异常判定与风险分级规范》"),
    ]
    write_table(ws, 1, ["项目", "内容"], rows, widths=[22, 90],
                title="棉朵BloomBaby 双12预热期缺货异常监控任务总账")
    # SKU清单
    sku_rows = [(s[0], s[1], CAT_BY_CODE[s[2]][1], fnum(s[4]), fnum(s[5]), s[6],
                 "、".join(sku_channels(i))) for i, s in enumerate(SKUS)]
    write_table(ws, 22, ["SKU编码", "SKU名称", "品类", "单价(元)", "单位成本(元)",
                         "基准日均销量(件)", "在售渠道"], sku_rows,
                fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT}, widths=[10, 40, 10, 12, 12, 14, 16],
                title="活动SKU清单（24个）")
    # 渠道/仓库清单
    ch_rows = [(c[0], c[1], c[2], len([p for p in PAIRS if p["ch"] == c[0]])) for c in CHANNELS]
    wh_rows = [(w[0], w[1], w[2], len([p for p in PAIRS if p["wh"] == w[0]])) for w in WAREHOUSES]
    write_table(ws, 50, ["渠道编码", "渠道名称", "渠道形态", "监控对数"], ch_rows,
                widths=[10, 10, 24, 10], title="渠道阵地清单")
    write_table(ws, 56, ["仓库编码", "仓库名称", "仓库类型", "履约渠道对数"], wh_rows,
                widths=[10, 12, 10, 14], title="履约仓清单")
    wrap_all(ws)
    wb.save(os.path.join(ATT, "附件01_缺货异常监控任务总账.xlsx"))


def build_att02():
    wb = new_wb()
    ws = wb.active
    ws.title = "判定规范"
    rows = [
        ("规则域", "规则项", "判定口径"),
        ("监控口径", "监控时点", "每日20:00/21:00/22:00/23:00四个整点快照；本小时销量归属上一监控时点至本时点"),
        ("监控口径", "库存结转", "期初可售=上一监控时点期末可售；期末可售=期初-销量-直播锁定净增-活动预留净增-预售占用净增-调拨出库+调拨到货"),
        ("监控口径", "期末可售<0", "判为超卖小时（负库存），计入直播秒杀超卖证据"),
        ("异常ACT", "活动库存预留不足", "活动报名库存 > 基准期末可售+活动预留余额（活动可用池）即触发；缺口=承诺-可用池"),
        ("异常LIV", "直播秒杀超卖", "直播锁定窗口内存在期末可售<0的监控小时即触发；超卖量=窗口内最低期末可售绝对值"),
        ("异常QUE", "渠道配额挤压", "SKU×渠道未来48h预测销量 > 该渠道配额库存即触发；挤压缺口=预测-配额"),
        ("异常TRF", "仓间调拨滞后", "该SKU向本渠道履约仓的调拨单逾期未到（预计到货≤基准日未签收）或延迟签收（实际到货晚于预计到货日）且该渠道对48h净缺口>0即触发"),
        ("异常FCST", "高峰需求预测偏差", "监控期内≥2个监控小时实际销量>预测销量×1.30（严格大于）即触发；偏差量=累计正偏差"),
        ("风险分级", "高风险", "48h净缺口>0 且 缺口率>20.000000%"),
        ("风险分级", "中风险", "48h净缺口>0 且 0<缺口率≤20.000000%（恰=20%判中风险）"),
        ("风险分级", "关注", "48h净缺口=0 且 基准期末可售<安全库存"),
        ("风险分级", "正常", "其余（含净缺口=0且期末可售≥安全库存；恰=安全库存判正常）"),
        ("48h口径", "需求量", "未来48h预测销量（附件04预测销量台账）+ 基准时点预售定金占用中48h内须发货部分已含于预测口径"),
        ("48h口径", "可用量", "基准期末可售 + 48h内调拨预计到货 - 48h新增锁定/预留/占用计划；下限0"),
        ("48h口径", "净缺口", "MAX(需求-可用量,0)；缺口率=净缺口/需求（需求=0时缺口率=0）"),
        ("补货口径", "应急补货量", "净缺口>0时按SKU最小补货单位向上取整（ROUNDUP(净缺口/单位,0)×单位）；=0时补货量=0"),
        ("配额口径", "配额挤压缺口", "MAX(48h预测-渠道配额,0)；渠道层建议上调量=MAX(渠道48h需求合计-渠道配额合计-共享池可调用,0)"),
        ("恰压线", "判例B1", "缺口率恰=20.000000% -> 中风险（WS04×京东）"),
        ("恰压线", "判例B2", "期末可售恰=安全库存 -> 正常（CR02×京东）"),
        ("恰压线", "判例B3", "基准期末可售恰=0件 -> 缺货标记=否，风险=高（FD03×京东）"),
        ("恰压线", "判例B4", "恰=2小时且比值恰=1.300 -> 不触发FCST（FE03×京东）"),
        ("恰压线", "判例B5", "调拨预计到货=基准日 -> 逾期未到；=12-12 -> 计入48h在途（界点含当日）"),
        ("恰压线", "判例B6", "活动可用池恰=活动报名库存 -> ACT缺口=0不触发（MF02×天猫）"),
    ]
    write_table(ws, 1, ["规则域", "规则项", "判定口径"], rows,
                widths=[10, 20, 100], title="缺货异常判定与风险分级规范")
    wrap_all(ws)
    wb.save(os.path.join(ATT, "附件02_缺货异常判定与风险分级规范.xlsx"))


def build_att03():
    wb = new_wb()
    ws = wb.active
    ws.title = "小时库存快照台账"
    headers = ["快照编号", "快照日期", "快照小时", "快照时点", "SKU编码", "SKU名称", "品类编码",
               "品类名称", "渠道编码", "渠道名称", "履约仓编码", "履约仓名称",
               "期初可售库存", "本小时销量", "预测本小时销量", "直播锁定余额(期末)",
               "活动预留余额(期末)", "预售占用余额(期末)", "期初直播锁定余额", "期初活动预留余额",
               "期初预售占用余额", "调拨到货量", "调拨出库量", "期末可售库存(OMS)"]
    fmts = {2: D_FMT, 3: INT_FMT, 4: DT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: INT_FMT,
            22: INT_FMT, 23: INT_FMT, 24: INT_FMT}
    widths = [10, 11, 9, 17, 9, 26, 9, 9, 9, 12, 11, 11, 12, 10, 12, 14, 14, 14, 14, 14, 14, 11, 11, 14]
    ws.cell(row=1, column=1, value="SKU×渠道小时库存快照台账（2026-12-01~12-10 每日20/21/22/23时点）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(row=2, column=1, value="期末可售=期初可售-本小时销量-(期末锁定余额-期初锁定余额)-(期末预留余额-期初预留余额)-(期末预售占用余额-期初预售占用余额)-调拨出库+调拨到货；期末可售<0为超卖小时").font = NOTE_FONT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 42
    r = hr + 1
    for ins in INSTANTS:
        for p in PAIRS:
            row = SIM[p["pidx"]]["rows"][ins["idx"]]
            vals = [
                f"H-{ins['idx']*N_PAIRS+p['pidx']+1:04d}", ins["date"], ins["hour"], ins["dt"],
                p["sku"], p["sku_name"], p["cat"], p["cat_name"], p["ch"], p["ch_name"],
                p["wh"], p["wh_name"], row["K"], row["L"], row["M"], row["N"], row["O"],
                row["P"], row["N0"], row["O0"], row["P0"], row["qin"], row["qout"], row["V"],
            ]
            for c, v in enumerate(vals, 1):
                put(ws, r, c, v, fmt=fmts.get(c))
            r += 1
    assert r - hr - 1 == N_PAIRS * N_INSTANTS
    # 字段口径 sheet
    ws2 = wb.create_sheet("字段口径")
    spec_rows = [
        ("快照编号", "H-0001起按时点×监控对顺序编号"),
        ("快照日期/小时/时点", "监控时点：每日20/21/22/23整点，时点=该小时结束时刻"),
        ("期初可售库存", "该监控时点开始时OMS可售库存=上一时点期末可售"),
        ("本小时销量", "该监控小时实际成交件数（含预售发货量）"),
        ("预测本小时销量", "该监控小时预测销量（活动/券/预售计划已计入）"),
        ("直播锁定余额", "期末时点直播秒杀锁定库存余额"),
        ("活动预留余额", "期末时点已预留给双12活动的库存余额"),
        ("预售定金占用余额", "期末时点预售定金已付待履约库存余额"),
        ("期初三项余额", "本监控小时开始时三项占用余额（=上一时点期末）"),
        ("调拨到货/出库量", "本监控小时仓间调拨到货/出库件数（按SKU×履约仓分摊至渠道对）"),
        ("期末可售库存", "OMS期末可售快照；<0表示超卖小时"),
    ]
    write_table(ws2, 1, ["字段", "口径说明"], spec_rows, widths=[18, 90],
                title="小时快照台账字段口径")
    wrap_all(ws)
    wrap_all(ws2)
    wb.save(os.path.join(ATT, "附件03_SKU渠道小时库存快照台账.xlsx"))


def build_att04():
    wb = new_wb()
    # 1) 活动报名库存
    ws = wb.active
    ws.title = "活动报名库存"
    rows = []
    for p in PAIRS:
        rows.append((p["sku"], p["sku_name"], p["cat_name"], p["ch"], p["ch_name"], p["wh"],
                     p["act_need"], "双12活动保供", "已报名", "活动期12-11~12-12"))
    write_table(ws, 1, ["SKU编码", "SKU名称", "品类", "渠道编码", "渠道名称", "履约仓",
                        "活动报名库存(件)", "活动类型", "报名状态", "承诺履约期"], rows,
                fmts={7: INT_FMT}, widths=[9, 30, 8, 9, 12, 10, 14, 14, 9, 18],
                title="活动报名库存台账（SKU×渠道 62对）")
    # 2) 直播场次
    ws2 = wb.create_sheet("直播场次锁定")
    lv_rows = []
    for li, (sku, ch, _lq, s0, s1, note) in enumerate(LIVESTREAMS):
        p = PAIR_BY_KEY[(sku, ch)]
        s = next(x for x in PAIR_SESSIONS[p["pidx"]] if x["li"] == li)
        ins0, ins1 = INSTANTS[s0], INSTANTS[s1]
        lv_rows.append((f"LV-{li+1:02d}", sku, p["sku_name"], ch, ch_name if False else CH_BY_CODE[ch][1],
                        s["lock"], ins0["dt"], ins1["dt"], "已结束" if ins1["dt"] <= BASE_DT else "进行中", note))
    write_table(ws2, 1, ["场次号", "SKU编码", "SKU名称", "渠道编码", "渠道名称", "锁定库存(件)",
                         "开始时点", "结束时点", "场次状态", "备注"], lv_rows,
                fmts={7: INT_FMT, 8: DT_FMT, 9: DT_FMT}, widths=[9, 8, 26, 9, 12, 12, 17, 17, 9, 22],
                title="直播间锁库存场次台账（10场）")
    # 3) 优惠券放量
    ws3 = wb.create_sheet("优惠券放量")
    cp_rows = []
    for code, ch, skus, (d0, d1), up in COUPONS:
        d0dt = MON_START + timedelta(days=d0)
        d1dt = MON_START + timedelta(days=d1)
        scope = "全场" if skus == "ALL" else "、".join(skus)
        cp_rows.append((code, ch, CH_BY_CODE[ch][1], scope, f"{up:.2f}", d0dt, d1dt,
                        f"第{d0+1}~{d1+1}天 需求 uplift"))
    write_table(ws3, 1, ["批次号", "渠道编码", "渠道名称", "SKU范围", "需求 uplift", "生效起", "生效止", "口径"],
                cp_rows, fmts={5: NUM2_FMT, 6: D_FMT, 7: D_FMT}, widths=[9, 9, 12, 40, 11, 11, 11, 22],
                title="优惠券放量台账（6批）")
    # 4) 预售定金单
    ws4 = wb.create_sheet("预售定金单")
    ps_rows = []
    for i, (sku, ch, qty, ad, sd) in enumerate(PRESALE, 1):
        p = PAIR_BY_KEY[(sku, ch)]
        adt = MON_START + timedelta(days=ad)
        sdt = MON_START + timedelta(days=sd) if sd <= 11 else date(2026, 12, 12)
        ps_rows.append((f"PS-{i:03d}", sku, p["sku_name"], ch, ch_name if False else CH_BY_CODE[ch][1],
                        qty, adt, sdt, "定金已付", "48h窗内发货" if sd > 9 else "监控期内发货"))
    write_table(ws4, 1, ["单号", "SKU编码", "SKU名称", "渠道编码", "渠道名称", "折算成单量(件)",
                         "定金日", "预计发货日", "定金状态", "履约说明"], ps_rows,
                fmts={6: INT_FMT, 7: D_FMT, 8: D_FMT}, widths=[9, 8, 26, 9, 12, 14, 11, 13, 10, 18],
                title="预售定金单台账（52笔）")
    # 5) 预测销量
    ws5 = wb.create_sheet("预测销量台账")
    fc_rows = []
    for p in PAIRS:
        fc_rows.append((p["sku"], p["sku_name"], p["cat_name"], p["ch"], p["ch_name"], p["wh"],
                        p["pair_daily"], p["d48"], p["fc"],
                        "12-11~12-12双12现货+尾款高峰"))
    write_table(ws5, 1, ["SKU编码", "SKU名称", "品类", "渠道编码", "渠道名称", "履约仓",
                         "监控期日均预测(件)", "未来48h预测销量(件)", "预测系数", "预测口径"], fc_rows,
                fmts={7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT}, widths=[9, 30, 8, 9, 12, 10, 15, 17, 10, 26],
                title="SKU×渠道预测销量台账（62对）")
    wrap_all(wb.worksheets[0]); wrap_all(ws2); wrap_all(ws3); wrap_all(ws4); wrap_all(ws5)
    wb.save(os.path.join(ATT, "附件04_活动运营要素台账.xlsx"))


def build_att05():
    wb = new_wb()
    # 1) 仓库库存快照
    ws = wb.active
    ws.title = "仓库库存快照"
    wh_rows = []
    for w in WAREHOUSES:
        wh_rows.append((w[0], w[1], w[2], fnum(WH_STOCK[w[0]]["safety"]), fnum(WH_STOCK[w[0]]["free"]),
                        fnum(WH_STOCK[w[0]]["stock"]),
                        len([p for p in PAIRS if p["wh"] == w[0]]),
                        len({p["sku"] for p in PAIRS if p["wh"] == w[0]})))
    write_table(ws, 1, ["仓库编码", "仓库名称", "类型", "安全库存(件)", "自由可调库存(件)",
                        "在库总库存(件)", "履约渠道对数", "承接SKU数"], wh_rows,
                fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
                widths=[10, 12, 8, 13, 15, 14, 13, 11],
                title="分仓库存快照（在库总库存=可售+锁定+预留+预售占用+安全+自由可调，勾稽见交付物）",
                notes=["在库总库存为OMS期末快照口径；与渠道对可售+占用的勾稽关系在交付物《归集闭合校验》核验。"])
    # 2) 渠道配额规则
    ws2 = wb.create_sheet("渠道配额规则")
    q_rows = [(c[0], c[1], "双12活动期渠道配额=该SKU×渠道可售上限",
               "配额不足时从共享池临时调用或上调配额", "运营经理审批") for c in CHANNELS]
    write_table(ws2, 1, ["渠道编码", "渠道名称", "配额口径", "挤压处置", "审批链路"], q_rows,
                widths=[9, 10, 40, 34, 14], title="渠道配额规则")
    # 3) SKU补货参数
    ws3 = wb.create_sheet("SKU补货参数")
    rp_rows = [(s[0], s[1], CAT_BY_CODE[s[2]][1], s[8], "48h", "供应商直发+中心仓")
               for s in SKUS]
    write_table(ws3, 1, ["SKU编码", "SKU名称", "品类", "最小补货单位(件)", "补货时效", "补货路径"],
                rp_rows, fmts={4: INT_FMT}, widths=[9, 34, 8, 16, 10, 20],
                title="SKU应急补货参数（最小补货单位=起订量）")
    # 4) 预警基准
    ws4 = wb.create_sheet("预警基准")
    wb_rows = [("基准快照时刻", BASE_DT_STR), ("预测窗口", "2026-12-11 00:00~2026-12-12 23:00（48h）"),
               ("缺货判定", "见附件02规范"), ("异常类型", "ACT/LIV/QUE/TRF/FCST 五类"),
               ("数据源", "OMS实时可售+活动系统+WMS调拨+渠道后台预测")]
    write_table(ws4, 1, ["项目", "值"], wb_rows, widths=[16, 60], title="预警基准与数据源")
    wrap_all(wb.worksheets[0]); wrap_all(ws2); wrap_all(ws3); wrap_all(ws4)
    wb.save(os.path.join(ATT, "附件05_仓配调拨与预测快照.xlsx"))

# ============================================================
# 十三、交付物：缺货风险监控底稿（10表，真实公式+OOXML缓存）
# ============================================================
DET_SHEET = "小时库存快照明细"
RISK_SHEET = "SKU渠道缺货风险清单"
HIT_SHEET = "异常命中明细"
SUM_SHEET = "缺货风险监控结论总览"
TYPE_SHEET = "异常类型归集"
ELE_SHEET = "活动要素归集"
WH_SHEET = "仓库调拨风险"
CHN_SHEET = "渠道配额建议"
CLS_SHEET = "归集闭合校验"
RPT_SHEET = "缺货风险预警清单"
DET_LAST = 3 + N_PAIRS * N_INSTANTS
RISK_LAST = 3 + N_PAIRS
HIT_LAST = 3 + N_HITS
BASE_CRIT = "DATE(2026,12,10)"
DET_RANGE = lambda col: f"'{DET_SHEET}'!${col}$4:${col}${DET_LAST}"


def build_deliverable():
    wb = openpyxl.Workbook()
    # ---------- 1) 小时库存快照明细 ----------
    ws = wb.active
    ws.title = DET_SHEET
    headers = ["快照编号", "快照日期", "快照小时", "快照时点", "SKU编码", "SKU名称", "品类编码",
               "品类名称", "渠道编码", "渠道名称", "履约仓编码", "履约仓名称",
               "期初可售库存", "本小时销量", "预测本小时销量", "直播锁定余额(期末)",
               "活动预留余额(期末)", "预售占用余额(期末)", "期初直播锁定余额", "期初活动预留余额",
               "期初预售占用余额", "调拨到货量", "调拨出库量", "期末可售库存(OMS)",
               "期末可售推算", "勾稽差", "小时销量偏差", "可售缺口标记"]
    fmts = {2: D_FMT, 3: INT_FMT, 4: DT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: INT_FMT,
            22: INT_FMT, 23: INT_FMT, 24: INT_FMT, 27: INT_FMT}
    widths = [10, 11, 9, 17, 9, 26, 9, 9, 9, 12, 11, 11, 12, 10, 12, 14, 14, 14, 14, 14, 14, 11, 11, 14, 12, 10, 12, 12]
    ws.cell(row=1, column=1, value="SKU×渠道小时库存快照明细（期末可售推算=期初-销量-锁定净增-预留净增-预售净增-出库+到货）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 40
    r = hr + 1
    for ins in INSTANTS:
        for p in PAIRS:
            row = SIM[p["pidx"]]["rows"][ins["idx"]]
            vals = [
                f"H-{ins['idx']*N_PAIRS+p['pidx']+1:04d}", ins["date"], ins["hour"], ins["dt"],
                p["sku"], p["sku_name"], p["cat"], p["cat_name"], p["ch"], p["ch_name"],
                p["wh"], p["wh_name"], row["K"], row["L"], row["M"], row["N"], row["O"],
                row["P"], row["N0"], row["O0"], row["P0"], row["qin"], row["qout"], row["V"],
            ]
            for c, v in enumerate(vals, 1):
                put(ws, r, c, v, fmt=fmts.get(c))
            x = row["V"]
            put(ws, r, 25, (f"=M{r}-N{r}-(P{r}-S{r})-(Q{r}-T{r})-(R{r}-U{r})-W{r}+V{r}", x), fmt=INT_FMT)
            put(ws, r, 26, (f"=X{r}-Y{r}", 0), fmt=INT_FMT)
            put(ws, r, 27, (f"=N{r}-O{r}", row["L"] - row["M"]), fmt=INT_FMT)
            put(ws, r, 28, (f'=IF(X{r}<0,"是","否")', "是" if x < 0 else "否"))
            r += 1
    assert r - 1 == DET_LAST
    autowidth(ws, widths)

    # ---------- 2) SKU渠道缺货风险清单 ----------
    ws = wb.create_sheet(RISK_SHEET)
    rh = ["SKU编码", "SKU名称", "品类编码", "品类名称", "渠道编码", "渠道名称", "履约仓编码", "履约仓名称",
          "期初可售(首快照)", "活动报名库存", "活动预留余额·基准", "直播锁定余额·基准",
          "预售占用余额·基准", "渠道配额库存", "安全库存", "最小补货单位", "SKU单价",
          "48h在途调拨到货", "48h新增锁定计划", "48h预测销量",
          "监控期销量合计", "监控期预测合计", "小时销量偏差合计", "缺货标记快照数",
          "基准期末可售", "活动预留缺口", "配额挤压缺口", "可用量48h", "净缺口48h", "缺口率",
          "风险判定", "预计售罄时点", "应急补货量", "异常命中数",
          "预留不足标记", "超卖标记", "配额挤压标记", "调拨滞后标记", "预测偏差标记",
          "异常涉及数量合计", "异常涉及金额合计", "判定依据"]
    rfmts = {9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
             15: INT_FMT, 16: NUM2_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT,
             20: INT_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT, 24: INT_FMT,
             25: INT_FMT, 26: INT_FMT, 27: INT_FMT, 28: INT_FMT, 29: INT_FMT,
             30: RATIO6_FMT, 33: INT_FMT, 34: INT_FMT, 35: INT_FMT,
             40: INT_FMT, 41: NUM2_FMT}
    rwidths = [9, 26, 9, 8, 9, 10, 10, 10, 13, 13, 14, 14, 14, 12, 10, 12, 10, 14, 15, 14,
               13, 13, 14, 13, 13, 12, 12, 11, 11, 11, 12, 20, 12, 10, 10, 10, 10, 10, 10, 13, 13, 46]
    ws.cell(row=1, column=1, value="SKU×渠道未来48小时缺货风险清单（基准快照 2026-12-10 23:00）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rh))
    hr = 3
    for c, h in enumerate(rh, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 48
    dE = DET_RANGE("E"); dI = DET_RANGE("I"); dB = DET_RANGE("B"); dC = DET_RANGE("C")
    dM = DET_RANGE("M"); dN = DET_RANGE("N"); dO = DET_RANGE("O"); dAA = DET_RANGE("AA")
    dAB = DET_RANGE("AB"); dX = DET_RANGE("X")
    hB = f"'{HIT_SHEET}'!$B$4:$B${HIT_LAST}"
    hF = f"'{HIT_SHEET}'!$F$4:$F${HIT_LAST}"
    hI = f"'{HIT_SHEET}'!$I$4:$I${HIT_LAST}"
    hL = f"'{HIT_SHEET}'!$L$4:$L${HIT_LAST}"
    hN = f"'{HIT_SHEET}'!$N$4:$N${HIT_LAST}"
    for p in PAIRS:
        r = 4 + p["pidx"]
        vals = [p["sku"], p["sku_name"], p["cat"], p["cat_name"], p["ch"], p["ch_name"],
                p["wh"], p["wh_name"], None, p["act_need"], p["base_O"], p["base_N"], p["base_P"],
                p["quota"], p["safety"], p["moq"], p["price"], p["inbound48"], p["newlock48"], p["d48"]]
        for c, v in enumerate(vals, 1):
            if v is not None:
                put(ws, r, c, v, fmt=rfmts.get(c))
        put(ws, r, 9, (f"=SUMIFS({dM},{dE},$A{r},{dI},$E{r},{dB},DATE(2026,12,1),{dC},20)",
                       p["init_inv"]), fmt=INT_FMT)
        put(ws, r, 21, (f"=SUMIFS({dN},{dE},$A{r},{dI},$E{r})", p["sales_total"]), fmt=INT_FMT)
        put(ws, r, 22, (f"=SUMIFS({dO},{dE},$A{r},{dI},$E{r})", p["fc_total"]), fmt=INT_FMT)
        put(ws, r, 23, (f"=SUMIFS({dAA},{dE},$A{r},{dI},$E{r})", p["dev_total"]), fmt=INT_FMT)
        put(ws, r, 24, (f'=COUNTIFS({dE},$A{r},{dI},$E{r},{dAB},"是")', p["oversell_hours"]), fmt=INT_FMT)
        put(ws, r, 25, (f"=SUMIFS({dX},{dE},$A{r},{dI},$E{r},{dB},{BASE_CRIT},{dC},23)",
                        p["base_V"]), fmt=INT_FMT)
        put(ws, r, 26, (f"=MAX(J{r}-(Y{r}+K{r}),0)", p["act_gap"]), fmt=INT_FMT)
        put(ws, r, 27, (f"=MAX(T{r}-N{r},0)", p["que_gap"]), fmt=INT_FMT)
        put(ws, r, 28, (f"=MAX(Y{r}+R{r}-S{r},0)", p["avail48"]), fmt=INT_FMT)
        put(ws, r, 29, (f"=MAX(T{r}-AB{r},0)", p["ab48"]), fmt=INT_FMT)
        put(ws, r, 30, (f"=IF(T{r}>0,AC{r}/T{r},0)", pct6_ratio(p["ab48"], p["d48"])), fmt=RATIO6_FMT)
        put(ws, r, 31, (f'=IF(AC{r}>0,IF(AC{r}*5>T{r},"高风险","中风险"),IF(Y{r}<O{r},"关注","正常"))',
                        p["verdict"]))
        if p["ab48"] > 0:
            so_dt = BASE_DT + timedelta(hours=max(p["avail48"], 0) / (p["d48"] / 48.0))
            af_cache = so_dt.strftime("%Y-%m-%d %H:%M")
        else:
            af_cache = "—"
        put(ws, r, 32, (f'=IF(AC{r}<=0,"—",TEXT(\'{SUM_SHEET}\'!$B$6+AB{r}*2/T{r},"yyyy-mm-dd hh:mm"))',
                        af_cache), fmt=DT_FMT)
        restock = int(round(-(-max(p["ab48"], 0) // p["moq"]) * p["moq"])) if p["ab48"] > 0 else 0
        put(ws, r, 33, (f"=IF(AC{r}>0,ROUNDUP(AC{r}/P{r},0)*P{r},0)", restock), fmt=INT_FMT)
        hits = HIT_BY_PAIR.get(p["pidx"], [])
        put(ws, r, 34, (f"=COUNTIFS({hB},$A{r},{hF},$E{r})", len(hits)), fmt=INT_FMT)
        for tc, col in [("ACT", 35), ("LIV", 36), ("QUE", 37), ("TRF", 38), ("FCST", 39)]:
            cnt = sum(1 for h in hits if h["tcode"] == tc)
            put(ws, r, col, (f'=IF(COUNTIFS({hB},$A{r},{hF},$E{r},{hI},"{tc}")>0,"是","否")',
                             "是" if cnt else "否"))
        put(ws, r, 40, (f"=SUMIFS({hL},{hB},$A{r},{hF},$E{r})", sum(h["qty"] for h in hits)), fmt=INT_FMT)
        put(ws, r, 41, (f"=SUMIFS({hN},{hB},$A{r},{hF},$E{r})",
                        float(sum(h["amount"] for h in hits))), fmt=NUM2_FMT)
        flags = [t for t in ["ACT", "LIV", "QUE", "TRF", "FCST"]
                 if any(h["tcode"] == t for h in hits)]
        basis = "；".join(f"{TYPE_NAMES[t]}x{sum(1 for h in hits if h['tcode']==t)}" for t in flags) or "无异常命中"
        if p["verdict"] != "正常":
            basis = f"{p['verdict']}：净缺口{p['ab48']}件/缺口率{p['gap_rate']*100:.2f}%；" + basis
        put(ws, r, 42, basis)
    autowidth(ws, rwidths)

    # ---------- 3) 异常命中明细 ----------
    ws = wb.create_sheet(HIT_SHEET)
    hh = ["命中编号", "SKU编码", "SKU名称", "品类编码", "品类名称", "渠道编码", "渠道名称",
          "履约仓编码", "异常类型编码", "异常类型名称", "命中依据", "涉及数量(件)", "SKU单价(元)",
          "涉及金额(元)", "首次命中时点"]
    hfmts = {12: INT_FMT, 13: NUM2_FMT}
    hwidths = [9, 8, 26, 9, 8, 9, 10, 10, 12, 16, 60, 11, 10, 12, 17]
    ws.cell(row=1, column=1, value="缺货异常命中明细（SKU×渠道×异常类型）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hh))
    hr = 3
    for c, h in enumerate(hh, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 32
    for i, h in enumerate(HITS):
        r = 4 + i
        vals = [h["hid"], h["sku"], h["sku_name"], h["cat"], h["cat_name"], h["ch"], h["ch_name"],
                h["wh"], h["tcode"], h["tname"], h["basis"], h["qty"], h["price"], None, h["first_dt"]]
        for c, v in enumerate(vals, 1):
            if v is not None:
                put(ws, r, c, v, fmt=hfmts.get(c))
        put(ws, r, 14, (f"=L{r}*M{r}", float(h["amount"])), fmt=NUM2_FMT)
    autowidth(ws, hwidths)

    # ---------- 4) 异常类型归集 ----------
    ws = wb.create_sheet(TYPE_SHEET)
    th = ["异常类型编码", "异常类型名称", "判定口径", "命中渠道对数", "涉及SKU数", "涉及数量合计(件)",
          "涉及金额合计(元)", "关联高风险对数", "处置路由"]
    type_route = {
        "ACT": "活动运营+仓储：核对报名库存承诺，追加活动预留或削减承诺",
        "LIV": "直播运营：压降锁定量或提前补货，设置超卖熔断",
        "QUE": "渠道运营：上调配额或从共享池调用，评估挤压成本",
        "TRF": "仓储物流：催办调拨/启用应急调拨，评估就近仓发货",
        "FCST": "需求计划：修正峰值预测模型，增设动态安全库存",
    }
    type_flag_col = {"ACT": "AI", "LIV": "AJ", "QUE": "AK", "TRF": "AL", "FCST": "AM"}
    ws.cell(row=1, column=1, value="异常类型归集（五类缺货异常）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
    hr = 3
    for c, h in enumerate(th, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    hI_rng = f"'{HIT_SHEET}'!$I$4:$I${HIT_LAST}"
    for i, tc in enumerate(["ACT", "LIV", "QUE", "TRF", "FCST"]):
        r = 4 + i
        hs = [h for h in HITS if h["tcode"] == tc]
        skus = {h["sku"] for h in hs}
        fc = type_flag_col[tc]
        put(ws, r, 1, tc)
        put(ws, r, 2, TYPE_NAMES[tc])
        put(ws, r, 3, {"ACT": "活动报名库存>可售+预留", "LIV": "直播窗内期末可售<0",
                        "QUE": "48h预测>渠道配额", "TRF": "调拨逾期/延迟且对有缺口",
                        "FCST": ">=2小时实际>预测x1.30"}[tc])
        put(ws, r, 4, (f"=COUNTIFS({hI_rng},$A{r})", len(hs)), fmt=INT_FMT)
        put(ws, r, 5, len(skus), fmt=INT_FMT)
        put(ws, r, 6, (f"=SUMIFS('{HIT_SHEET}'!$L$4:$L${HIT_LAST},{hI_rng},$A{r})",
                       sum(h["qty"] for h in hs)), fmt=INT_FMT)
        put(ws, r, 7, (f"=SUMIFS('{HIT_SHEET}'!$N$4:$N${HIT_LAST},{hI_rng},$A{r})",
                       float(sum(h["amount"] for h in hs))), fmt=NUM2_FMT)
        put(ws, r, 8, (f"=COUNTIFS('{RISK_SHEET}'!${fc}$4:${fc}${RISK_LAST},\"是\","
                       f"'{RISK_SHEET}'!$AE$4:$AE${RISK_LAST},\"高风险\")",
                       sum(1 for p in PAIRS if p["verdict"] == "高风险" and
                           any(h["tcode"] == tc for h in HIT_BY_PAIR.get(p["pidx"], [])))), fmt=INT_FMT)
        put(ws, r, 9, type_route[tc])
    tr = 9
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 4, ("=SUM(D4:D8)", N_HITS), fmt=INT_FMT, bold=True)
    put(ws, tr, 5, ("=SUM(E4:E8)", len({h["sku"] for h in HITS})), fmt=INT_FMT, bold=True)
    put(ws, tr, 6, ("=SUM(F4:F8)", sum(h["qty"] for h in HITS)), fmt=INT_FMT, bold=True)
    put(ws, tr, 7, ("=SUM(G4:G8)", float(sum(h["amount"] for h in HITS))), fmt=NUM2_FMT, bold=True)
    autowidth(ws, [12, 18, 30, 12, 10, 14, 14, 14, 44])

    # ---------- 5) 活动要素归集 ----------
    ws = wb.create_sheet(ELE_SHEET)
    cur = 1
    lv_rows = []
    for li, (sku, ch, _lq, s0, s1, note) in enumerate(LIVESTREAMS):
        p = PAIR_BY_KEY[(sku, ch)]
        s = next(x for x in PAIR_SESSIONS[p["pidx"]] if x["li"] == li)
        lv_rows.append((f"LV-{li+1:02d}", sku, p["sku_name"], ch, s["lock"],
                        INSTANTS[s0]["dt"], INSTANTS[s1]["dt"], note))
    _, _, lv_l = write_table(ws, cur, ["场次号", "SKU编码", "SKU名称", "渠道编码", "锁定库存(件)",
                                       "开始时点", "结束时点", "备注"], lv_rows,
                             fmts={5: INT_FMT, 6: DT_FMT, 7: DT_FMT},
                             widths=[9, 8, 26, 9, 12, 17, 17, 24], title="直播场次锁定")
    cur = lv_l + 3
    tr_rows = []
    for o in TRF_ORDERS:
        p0 = next((p for p in PAIRS if p["sku"] == o["sku"]), PAIRS[0])
        tr_rows.append((o["tid"], o["sku"], p0["sku_name"], p0["cat_name"], o["frm"], o["to"],
                        o["qty"], o["eta_d"], o["act_d"] or "未签收", o["status"], o["note"]))
    _, tr_f, tr_l = write_table(ws, cur, ["调拨单号", "SKU编码", "SKU名称", "品类", "出仓编码", "入仓编码",
                                          "数量(件)", "预计到货日", "实际到货日", "状态", "备注"], tr_rows,
                                fmts={7: INT_FMT, 8: D_FMT, 9: D_FMT},
                                widths=[9, 8, 26, 8, 10, 10, 10, 12, 12, 10, 26], title="分仓调拨单")
    TRF_RANGE = (tr_f, tr_l)
    cur = tr_l + 3
    cp_rows = [(code, ch, "、".join(skus), f"{up:.2f}",
                MON_START + timedelta(days=d0), MON_START + timedelta(days=d1))
               for code, ch, skus, (d0, d1), up in COUPONS]
    _, _, cp_l = write_table(ws, cur, ["批次号", "渠道编码", "SKU范围", "需求uplift", "生效起", "生效止"],
                             cp_rows, fmts={4: NUM2_FMT, 5: D_FMT, 6: D_FMT},
                             widths=[9, 9, 40, 12, 11, 11], title="优惠券放量")
    cur = cp_l + 3
    ps_rows = [(f"PS-{i:03d}", sku, PAIR_BY_KEY[(sku, ch)]["sku_name"], ch, qty,
                MON_START + timedelta(days=ad),
                MON_START + timedelta(days=sd) if sd <= 11 else date(2026, 12, 12))
               for i, (sku, ch, qty, ad, sd) in enumerate(PRESALE, 1)]
    write_table(ws, cur, ["单号", "SKU编码", "SKU名称", "渠道编码", "折算成单量(件)", "定金日", "预计发货日"],
                ps_rows, fmts={5: INT_FMT, 6: D_FMT, 7: D_FMT},
                widths=[9, 8, 26, 9, 15, 11, 13], title="预售定金单")
    wrap_all(ws)

    # ---------- 6) 仓库库存与调拨风险 ----------
    ws = wb.create_sheet(WH_SHEET)
    whh = ["仓库编码", "仓库名称", "类型", "在库总库存(件)", "安全库存(件)", "自由可调库存(件)",
           "在途调拨量(件)", "承接SKU数", "承接渠道对数", "监控快照数", "本小时销量合计",
           "预测销量合计", "小时销量偏差合计", "缺货标记快照数", "基准期末可售合计",
           "锁定占用合计", "预留占用合计", "预售占用合计", "在库勾稽差",
           "调拨滞后单数", "高风险渠道对数", "中风险渠道对数", "备注"]
    whfmts = {c: INT_FMT for c in range(4, 22)}
    whwidths = [10, 12, 8, 14, 12, 14, 13, 10, 12, 11, 13, 12, 14, 13, 14, 12, 12, 12, 11, 12, 13, 13, 30]
    ws.cell(row=1, column=1, value="分仓库存与调拨风险（在库=可售+锁定+预留+预售占用+安全+自由可调）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(whh))
    hr = 3
    for c, h in enumerate(whh, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 44
    dK = DET_RANGE("K")
    tr_to = f"'{ELE_SHEET}'!$F${TRF_RANGE[0]}:$F${TRF_RANGE[1]}"
    tr_st = f"'{ELE_SHEET}'!$J${TRF_RANGE[0]}:$J${TRF_RANGE[1]}"
    dP_ = DET_RANGE("P"); dQ_ = DET_RANGE("Q"); dR_ = DET_RANGE("R")
    for w in WAREHOUSES:
        code = w[0]
        r = 4 + WH_CODES.index(code)
        pwh = [p for p in PAIRS if p["wh"] == code]
        vals = [code, w[1], w[2], WH_STOCK[code]["stock"], WH_STOCK[code]["safety"],
                WH_STOCK[code]["free"], WH_TRANSIT[code], len({p["sku"] for p in pwh})]
        for c, v in enumerate(vals, 1):
            put(ws, r, c, v, fmt=whfmts.get(c))
        put(ws, r, 9, (f"=COUNTIF('{RISK_SHEET}'!$G$4:$G${RISK_LAST},$A{r})", len(pwh)), fmt=INT_FMT)
        put(ws, r, 10, (f"=COUNTIFS({dK},$A{r})", len(pwh) * N_INSTANTS), fmt=INT_FMT)
        put(ws, r, 11, (f"=SUMIFS({dN},{dK},$A{r})",
                        sum(SIM[p["pidx"]]["rows"][i]["L"] for p in pwh for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 12, (f"=SUMIFS({dO},{dK},$A{r})",
                        sum(SIM[p["pidx"]]["rows"][i]["M"] for p in pwh for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 13, (f"=SUMIFS({dAA},{dK},$A{r})",
                        sum(SIM[p["pidx"]]["rows"][i]["L"] - SIM[p["pidx"]]["rows"][i]["M"]
                            for p in pwh for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 14, (f'=COUNTIFS({dK},$A{r},{dAB},"是")', sum(p["oversell_hours"] for p in pwh)), fmt=INT_FMT)
        base_crit = f"{dB},{BASE_CRIT},{dC},23"
        put(ws, r, 15, (f"=SUMIFS({dX},{dK},$A{r},{base_crit})", sum(p["base_V"] for p in pwh)), fmt=INT_FMT)
        put(ws, r, 16, (f"=SUMIFS({dP_},{dK},$A{r},{base_crit})", sum(p["base_N"] for p in pwh)), fmt=INT_FMT)
        put(ws, r, 17, (f"=SUMIFS({dQ_},{dK},$A{r},{base_crit})", sum(p["base_O"] for p in pwh)), fmt=INT_FMT)
        put(ws, r, 18, (f"=SUMIFS({dR_},{dK},$A{r},{base_crit})", sum(p["base_P"] for p in pwh)), fmt=INT_FMT)
        put(ws, r, 19, (f"=D{r}-(O{r}+P{r}+Q{r}+R{r}+E{r}+F{r})", 0), fmt=INT_FMT)
        put(ws, r, 20, (f'=SUM(COUNTIFS({tr_to},$A{r},{tr_st},"逾期未到"),'
                        f'COUNTIFS({tr_to},$A{r},{tr_st},"延迟签收"))', WH_LAG[code]), fmt=INT_FMT)
        put(ws, r, 21, (f'=COUNTIFS(\'{RISK_SHEET}\'!$G$4:$G${RISK_LAST},$A{r},\'{RISK_SHEET}\'!$AE$4:$AE${RISK_LAST},"高风险")',
                        sum(1 for p in pwh if p["verdict"] == "高风险")), fmt=INT_FMT)
        put(ws, r, 22, (f'=COUNTIFS(\'{RISK_SHEET}\'!$G$4:$G${RISK_LAST},$A{r},\'{RISK_SHEET}\'!$AE$4:$AE${RISK_LAST},"中风险")',
                        sum(1 for p in pwh if p["verdict"] == "中风险")), fmt=INT_FMT)
        lag_orders = [o["tid"] for o in TRF_ORDERS if o["to"] == code and WH_LAG[code]]
        put(ws, r, 23, "；".join(lag_orders[:3]) + ("等滞后" if len(lag_orders) > 3 else "") if WH_LAG[code] else "")
    autowidth(ws, whwidths)

    # ---------- 7) 渠道配额调整建议 ----------
    ws = wb.create_sheet(CHN_SHEET)
    chh = ["渠道编码", "渠道名称", "渠道对数", "监控快照数", "本小时销量合计", "预测销量合计",
           "小时销量偏差合计", "缺货标记快照数", "基准期末可售合计", "48h需求合计", "配额合计",
           "在途48h合计", "新锁48h合计", "高风险对数", "中风险对数", "关注对数", "正常对数",
           "配额挤压缺口合计", "应急补货量合计", "共享池可调用", "配额上调建议量", "配额下调建议量",
           "调整方向", "备注"]
    chfmts = {c: INT_FMT for c in range(3, 22)}
    chwidths = [9, 10, 10, 11, 13, 12, 14, 13, 14, 13, 11, 13, 12, 11, 11, 10, 10, 14, 14, 13, 14, 14, 12, 30]
    ws.cell(row=1, column=1, value="渠道配额调整建议（48h维度）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chh))
    hr = 3
    for c, h in enumerate(chh, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 44
    dI2 = dI
    for ch in CH_CODES:
        r = 4 + CH_CODES.index(ch)
        pch = [p for p in PAIRS if p["ch"] == ch]
        restock_sum = sum(int(round(-(-max(p["ab48"], 0) // p["moq"]) * p["moq"])) if p["ab48"] > 0 else 0 for p in pch)
        vals = [ch, CH_BY_CODE[ch][1], None, None, None, None, None, None, None,
                sum(p["d48"] for p in pch), sum(p["quota"] for p in pch),
                sum(p["inbound48"] for p in pch), sum(p["newlock48"] for p in pch),
                sum(1 for p in pch if p["verdict"] == "高风险"),
                sum(1 for p in pch if p["verdict"] == "中风险"),
                sum(1 for p in pch if p["verdict"] == "关注"),
                sum(1 for p in pch if p["verdict"] == "正常"),
                sum(p["que_gap"] for p in pch), None, SHARED_POOL[ch]]
        for c, v in enumerate(vals, 1):
            if v is not None:
                put(ws, r, c, v, fmt=chfmts.get(c))
        put(ws, r, 3, (f"=COUNTIF('{RISK_SHEET}'!$E$4:$E${RISK_LAST},$A{r})", len(pch)), fmt=INT_FMT)
        put(ws, r, 4, (f"=COUNTIFS({dI2},$A{r})", len(pch) * N_INSTANTS), fmt=INT_FMT)
        put(ws, r, 5, (f"=SUMIFS({dN},{dI2},$A{r})",
                       sum(SIM[p["pidx"]]["rows"][i]["L"] for p in pch for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 6, (f"=SUMIFS({dO},{dI2},$A{r})",
                       sum(SIM[p["pidx"]]["rows"][i]["M"] for p in pch for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 7, (f"=SUMIFS({dAA},{dI2},$A{r})",
                       sum(SIM[p["pidx"]]["rows"][i]["L"] - SIM[p["pidx"]]["rows"][i]["M"]
                           for p in pch for i in range(N_INSTANTS))), fmt=INT_FMT)
        put(ws, r, 8, (f'=COUNTIFS({dI2},$A{r},{dAB},"是")', sum(p["oversell_hours"] for p in pch)), fmt=INT_FMT)
        put(ws, r, 9, (f"=SUMIFS({dX},{dI2},$A{r},{dB},{BASE_CRIT},{dC},23)",
                       sum(p["base_V"] for p in pch)), fmt=INT_FMT)
        put(ws, r, 19, (f"=SUMIFS('{RISK_SHEET}'!$AG$4:$AG${RISK_LAST},'{RISK_SHEET}'!$E$4:$E${RISK_LAST},$A{r})",
                        restock_sum), fmt=INT_FMT)
        up = max(QUE_GAP_CH[ch] - SHARED_POOL[ch], 0)
        dn = max(sum(p["quota"] for p in pch) - sum(p["d48"] for p in pch) * 1.2, 0)
        put(ws, r, 21, (f"=MAX(R{r}-T{r},0)", up), fmt=INT_FMT)
        put(ws, r, 22, (f"=MAX(K{r}-J{r}*1.2,0)", dn), fmt=INT_FMT)
        direction = "上调配额" if up > 0 else ("下调释放" if dn > 0 else "维持配额")
        put(ws, r, 23, (f'=IF(U{r}>0,"上调配额",IF(V{r}>0,"下调释放","维持配额"))', direction))
        nq = sum(1 for p in pch if p["que_gap"] > 0)
        put(ws, r, 24, f"{nq}个SKU×渠道配额挤压；高{sum(1 for p in pch if p['verdict']=='高风险')}/中{sum(1 for p in pch if p['verdict']=='中风险')}/关{sum(1 for p in pch if p['verdict']=='关注')}对")
    autowidth(ws, chwidths)

    # ---------- 8) 缺货风险预警清单 ----------
    ws = wb.create_sheet(RPT_SHEET)
    ph = ["预警级别", "SKU编码", "SKU名称", "品类", "渠道", "履约仓", "48h需求(件)", "可用量48h(件)",
          "净缺口(件)", "缺口率", "预计售罄时点", "应急补货量(件)", "配额动作", "主异常类型", "处置建议"]
    pwidths = [9, 8, 26, 8, 9, 10, 12, 13, 11, 10, 18, 13, 14, 14, 44]
    ws.cell(row=1, column=1, value="未来48小时缺货风险预警清单（净缺口>0的SKU×渠道）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
    hr = 3
    for c, h in enumerate(ph, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 32
    risk_pairs = [p for p in PAIRS if p["ab48"] > 0]
    risk_pairs.sort(key=lambda p: (0 if p["verdict"] == "高风险" else 1, -p["ab48"]))
    for i, p in enumerate(risk_pairs):
        r = 4 + i
        rr = 4 + p["pidx"]
        hits = HIT_BY_PAIR.get(p["pidx"], [])
        main_t = hits[0]["tname"] if hits else "需求自然增长"
        put(ws, r, 1, (f"='{RISK_SHEET}'!AE{rr}", p["verdict"]))
        for c, v in [(2, p["sku"]), (3, p["sku_name"]), (4, p["cat_name"]), (5, p["ch_name"]),
                     (6, p["wh_name"])]:
            put(ws, r, c, v)
        put(ws, r, 7, (f"='{RISK_SHEET}'!T{rr}", p["d48"]), fmt=INT_FMT)
        put(ws, r, 8, (f"='{RISK_SHEET}'!AB{rr}", p["avail48"]), fmt=INT_FMT)
        put(ws, r, 9, (f"='{RISK_SHEET}'!AC{rr}", p["ab48"]), fmt=INT_FMT)
        put(ws, r, 10, (f"='{RISK_SHEET}'!AD{rr}", pct6_ratio(p["ab48"], p["d48"])), fmt=RATIO6_FMT)
        so_cache = (BASE_DT + timedelta(hours=max(p["avail48"], 0) / (p["d48"] / 48.0))).strftime("%Y-%m-%d %H:%M")
        put(ws, r, 11, (f"='{RISK_SHEET}'!AF{rr}", so_cache), fmt=DT_FMT)
        restock = int(round(-(-max(p["ab48"], 0) // p["moq"]) * p["moq"])) if p["ab48"] > 0 else 0
        put(ws, r, 12, (f"='{RISK_SHEET}'!AG{rr}", restock), fmt=INT_FMT)
        put(ws, r, 13, (f'=IF(\'{RISK_SHEET}\'!AA{rr}>0,"上调配额"&\'{RISK_SHEET}\'!AA{rr}&"件","维持配额")',
                        f"上调配额{p['que_gap']}件" if p["que_gap"] > 0 else "维持配额"))
        put(ws, r, 14, main_t)
        put(ws, r, 15, f"{p['verdict']}：48h缺口{p['ab48']}件，{'加急' if p['verdict']=='高风险' else '常规'}补货{restock}件")
    autowidth(ws, pwidths)

    # ---------- 9) 归集闭合校验 ----------
    ws = wb.create_sheet(CLS_SHEET)
    clh = ["校验指标", "底层明细", "聚合层1", "聚合层2", "聚合层3", "最大绝对差", "判定"]
    ws.cell(row=1, column=1, value="归集闭合校验（明细→渠道对→渠道/仓库→异常类型 各层勾稽）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(clh))
    hr = 3
    for c, h in enumerate(clh, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    dN2 = dN; dO2 = dO; dAA2 = dAA; dAB2 = dAB; dX2 = dX
    chE = f"'{CHN_SHEET}'!$E$4:$E$6"; chF = f"'{CHN_SHEET}'!$F$4:$F$6"
    chG = f"'{CHN_SHEET}'!$G$4:$G$6"; chH = f"'{CHN_SHEET}'!$H$4:$H$6"; chI = f"'{CHN_SHEET}'!$I$4:$I$6"
    whK = f"'{WH_SHEET}'!$K$4:$K$6"; whL = f"'{WH_SHEET}'!$L$4:$L$6"
    whM = f"'{WH_SHEET}'!$M$4:$M$6"; whN = f"'{WH_SHEET}'!$N$4:$N$6"; whO = f"'{WH_SHEET}'!$O$4:$O$6"
    rkU = f"'{RISK_SHEET}'!$U$4:$U${RISK_LAST}"; rkV = f"'{RISK_SHEET}'!$V$4:$V${RISK_LAST}"
    rkW = f"'{RISK_SHEET}'!$W$4:$W${RISK_LAST}"; rkX = f"'{RISK_SHEET}'!$X$4:$X${RISK_LAST}"
    rkY = f"'{RISK_SHEET}'!$Y$4:$Y${RISK_LAST}"
    blockA = [
        ("本小时销量合计", f"=SUM({dN2})", f"=SUM({rkU})", f"=SUM({chE})", f"=SUM({whK})", TOTAL_SALES),
        ("预测销量合计", f"=SUM({dO2})", f"=SUM({rkV})", f"=SUM({chF})", f"=SUM({whL})", TOTAL_FCST),
        ("小时销量偏差合计", f"=SUM({dAA2})", f"=SUM({rkW})", f"=SUM({chG})", f"=SUM({whM})", TOTAL_DEV),
        ("缺货标记快照数", f'=COUNTIF({dAB2},"是")', f"=SUM({rkX})", f"=SUM({chH})", f"=SUM({whN})", TOTAL_NEG_HOURS),
        ("基准期末可售合计", f"=SUMIFS({dX2},{dB},{BASE_CRIT},{dC},23)", f"=SUM({rkY})", f"=SUM({chI})", f"=SUM({whO})",
         sum(p["base_V"] for p in PAIRS)),
    ]
    r = 4
    for name, f1, f2, f3, f4, v in blockA:
        put(ws, r, 1, name)
        for c, f in [(2, f1), (3, f2), (4, f3), (5, f4)]:
            put(ws, r, c, (f, v), fmt=INT_FMT)
        put(ws, r, 6, (f"=MAX(ABS(B{r}-C{r}),ABS(B{r}-D{r}),ABS(B{r}-E{r}))", 0), fmt=INT_FMT)
        put(ws, r, 7, (f'=IF(F{r}=0,"闭合","不闭合")', "闭合"))
        r += 1
    hitA = f"'{HIT_SHEET}'!$A$4:$A${HIT_LAST}"; hitI2 = f"'{HIT_SHEET}'!$I$4:$I${HIT_LAST}"
    hitL2 = f"'{HIT_SHEET}'!$L$4:$L${HIT_LAST}"; hitN2 = f"'{HIT_SHEET}'!$N$4:$N${HIT_LAST}"
    hitG2 = f"'{HIT_SHEET}'!$G$4:$G${HIT_LAST}"
    tyD = f"'{TYPE_SHEET}'!$D$4:$D$8"; tyF = f"'{TYPE_SHEET}'!$F$4:$F$8"; tyG = f"'{TYPE_SHEET}'!$G$4:$G$8"
    rkAH = f"'{RISK_SHEET}'!$AH$4:$AH${RISK_LAST}"; rkAN = f"'{RISK_SHEET}'!$AN$4:$AN${RISK_LAST}"
    rkAO = f"'{RISK_SHEET}'!$AO$4:$AO${RISK_LAST}"
    wh_cnt = "=" + "+".join(f'COUNTIFS({hitG2},"{c}")' for c in WH_CODES)
    wh_qty = "=" + "+".join(f'SUMIFS({hitL2},{hitG2},"{c}")' for c in WH_CODES)
    wh_amt = "=" + "+".join(f'SUMIFS({hitN2},{hitG2},"{c}")' for c in WH_CODES)
    blockB = [
        ("异常命中记录数", f"=COUNTA({hitA})", f"=SUM({tyD})", f"=SUM({rkAH})", wh_cnt, N_HITS, INT_FMT),
        ("异常涉及数量合计", f"=SUM({hitL2})", f"=SUM({tyF})", f"=SUM({rkAN})", wh_qty,
         sum(h["qty"] for h in HITS), INT_FMT),
        ("异常涉及金额合计", f"=SUM({hitN2})", f"=SUM({tyG})", f"=SUM({rkAO})", wh_amt,
         float(sum(h["amount"] for h in HITS)), NUM2_FMT),
    ]
    for name, f1, f2, f3, f4, v, fmt in blockB:
        put(ws, r, 1, name)
        for c, f in [(2, f1), (3, f2), (4, f3), (5, f4)]:
            put(ws, r, c, (f, v), fmt=fmt)
        put(ws, r, 6, (f"=MAX(ABS(B{r}-C{r}),ABS(B{r}-D{r}),ABS(B{r}-E{r}))", 0), fmt=fmt)
        put(ws, r, 7, (f'=IF(F{r}=0,"闭合","不闭合")', "闭合"))
        r += 1
    autowidth(ws, [18, 14, 14, 14, 14, 12, 10])

    # ---------- 10) 缺货风险监控结论总览 ----------
    ws = wb.create_sheet(SUM_SHEET)
    ws.cell(row=1, column=1, value="棉朵BloomBaby 双12预热期缺货异常监控结论总览").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    meta = [
        ("监控周期", "2026-12-01 ~ 2026-12-10 预热期"),
        ("渠道阵地", "天猫 / 京东 / 抖音 3阵地"),
        ("活动SKU", "24个SKU"),
        ("基准快照时刻", BASE_DT),
        ("预测窗口", "2026-12-11 ~ 2026-12-12（48h）"),
        ("异常类型", "ACT/LIV/QUE/TRF/FCST 五类"),
        ("判定口径", "详见附件02与本底稿公式"),
    ]
    for i, (k, v) in enumerate(meta):
        rr = 3 + i
        put(ws, rr, 1, k, bold=True)
        put(ws, rr, 2, v, fmt=DT_FMT if isinstance(v, datetime) else None)
    kpi_r = 12
    put(ws, kpi_r, 1, "核心指标", bold=True, fill=HDR_FILL)
    put(ws, kpi_r, 2, "数值", bold=True, fill=HDR_FILL)
    quota_up = QUOTA_UP
    quota_dn = QUOTA_DN
    kpis = [
        ("监控SKU×渠道对数", f"=COUNTA('{RISK_SHEET}'!$A$4:$A${RISK_LAST})", N_PAIRS, INT_FMT),
        ("监控时点数", None, N_INSTANTS, INT_FMT),
        ("小时快照记录数", f"=COUNTA('{DET_SHEET}'!$A$4:$A${DET_LAST})", N_PAIRS * N_INSTANTS, INT_FMT),
        ("异常命中记录数", f"=COUNTA('{HIT_SHEET}'!$A$4:$A${HIT_LAST})", N_HITS, INT_FMT),
        ("高风险对数", f"=COUNTIF('{RISK_SHEET}'!$AE$4:$AE${RISK_LAST},\"高风险\")", VERDICT_COUNT.get("高风险", 0), INT_FMT),
        ("中风险对数", f"=COUNTIF('{RISK_SHEET}'!$AE$4:$AE${RISK_LAST},\"中风险\")", VERDICT_COUNT.get("中风险", 0), INT_FMT),
        ("关注对数", f"=COUNTIF('{RISK_SHEET}'!$AE$4:$AE${RISK_LAST},\"关注\")", VERDICT_COUNT.get("关注", 0), INT_FMT),
        ("正常对数", f"=COUNTIF('{RISK_SHEET}'!$AE$4:$AE${RISK_LAST},\"正常\")", VERDICT_COUNT.get("正常", 0), INT_FMT),
        ("应急补货量合计(件)", f"=SUM('{RISK_SHEET}'!$AG$4:$AG${RISK_LAST})", TOTAL_RESTOCK, INT_FMT),
        ("配额上调建议合计(件)", "=SUM('渠道配额建议'!$U$4:$U$6)", quota_up, INT_FMT),
        ("配额下调建议合计(件)", "=SUM('渠道配额建议'!$V$4:$V$6)", quota_dn, INT_FMT),
        ("预估缺货金额合计(元)", f"=SUMPRODUCT('{RISK_SHEET}'!$AC$4:$AC${RISK_LAST},'{RISK_SHEET}'!$Q$4:$Q${RISK_LAST})",
         float(sum(p["ab48"] * p["price"] for p in PAIRS)), NUM2_FMT),
        ("归集闭合差(件)", "=MAX('归集闭合校验'!$F$4:$F$11)", 0, INT_FMT),
    ]
    for i, (name, f, v, fmt) in enumerate(kpis):
        rr = kpi_r + 1 + i
        put(ws, rr, 1, name)
        if f and str(f).startswith("="):
            put(ws, rr, 2, (f, v), fmt=fmt)
        else:
            put(ws, rr, 2, v, fmt=fmt)
    rep_r = kpi_r + len(kpis) + 3
    put(ws, rep_r, 1, "监控结论摘要", bold=True)
    rep_lines = [
        f"1. 监控范围：2026-12-01~12-10预热期，天猫/京东/抖音3阵地×24活动SKU={N_PAIRS}个SKU×渠道监控对，"
        f"每日20/21/22/23四个峰值监控小时共{N_INSTANTS}时点、{N_PAIRS*N_INSTANTS}条小时快照。",
        f"2. 异常识别：共命中{N_HITS}条异常记录——活动库存预留不足{HIT_TYPE_COUNT.get('ACT',0)}、"
        f"直播秒杀超卖{HIT_TYPE_COUNT.get('LIV',0)}、渠道配额挤压{HIT_TYPE_COUNT.get('QUE',0)}、"
        f"仓间调拨滞后{HIT_TYPE_COUNT.get('TRF',0)}、高峰需求预测偏差{HIT_TYPE_COUNT.get('FCST',0)}。",
        f"3. 风险分级：未来48h（12-11~12-12）高风险{VERDICT_COUNT.get('高风险',0)}对、中风险{VERDICT_COUNT.get('中风险',0)}对、"
        f"关注{VERDICT_COUNT.get('关注',0)}对、正常{VERDICT_COUNT.get('正常',0)}对。",
        f"4. 应急补货：净缺口>0的SKU×渠道按最小补货单位向上取整，应急补货量合计{TOTAL_RESTOCK}件，"
        f"预估缺货金额合计{float(sum(p['ab48']*p['price'] for p in PAIRS)):.2f}元。",
        f"5. 渠道配额：48h需求合计{sum(p['d48'] for p in PAIRS)}件 vs 配额合计{sum(p['quota'] for p in PAIRS)}件，"
        f"建议上调配额{quota_up}件、下调释放{quota_dn}件。",
        "6. 闭合校验：小时明细→SKU渠道对→渠道/仓库→异常类型各层勾稽差均为0（见《归集闭合校验》）。",
    ]
    for i, ln in enumerate(rep_lines):
        put(ws, rep_r + 1 + i, 1, ln)
        ws.merge_cells(start_row=rep_r + 1 + i, start_column=1, end_row=rep_r + 1 + i, end_column=4)
    autowidth(ws, [26, 18, 18, 80])

    # ---------- 11) 缺货风险报告与建议 ----------
    ws = wb.create_sheet("缺货风险报告")
    ws.cell(row=1, column=1, value="缺货风险监控报告与处置建议").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
    report = [
        ("一、监控结论", f"预热期{N_PAIRS}个SKU×渠道监控对、{N_INSTANTS}个小时级监控时点；"
         f"未来48h识别高风险{VERDICT_COUNT.get('高风险',0)}对、中风险{VERDICT_COUNT.get('中风险',0)}对、关注{VERDICT_COUNT.get('关注',0)}对。"),
        ("二、异常分布", "；".join(f"{TYPE_NAMES[t]}{HIT_TYPE_COUNT.get(t,0)}条" for t in ["ACT", "LIV", "QUE", "TRF", "FCST"])
         + "。直播秒杀超卖集中在抖音直播专场，调拨滞后集中在上海中心仓方向。"),
        ("三、应急补货", f"净缺口SKU×渠道应急补货量合计{TOTAL_RESTOCK}件；按SKU最小补货单位取整，"
         f"优先保障高风险对（缺口率>20%）12-11晚高峰前到货。"),
        ("四、渠道配额", f"渠道层48h需求{sum(p['d48'] for p in PAIRS)}件、配额{sum(p['quota'] for p in PAIRS)}件；"
         f"建议上调{quota_up}件、释放{quota_dn}件，优先抖音（直播峰值）与天猫（活动主阵地）。"),
        ("五、调拨建议", "对逾期未到调拨单启用应急调拨或就近仓发货；对48h内预计到货的调拨单纳入可用量但保留安全边际。"),
        ("六、预测修正", "高峰需求预测偏差对建议上调峰值预测系数并增设动态安全库存。"),
        ("七、闭合说明", "本底稿自小时快照明细至渠道/仓库/异常类型各层均可由公式复算，归集闭合差=0。"),
    ]
    for i, (h, t) in enumerate(report):
        rr = 3 + i * 2
        put(ws, rr, 1, h, bold=True)
        put(ws, rr, 2, t)
        ws.row_dimensions[rr].height = 30
    autowidth(ws, [14, 110])
    wrap_all(ws)

    out = os.path.join(DEL, "双12预热期缺货异常监控底稿.xlsx")
    expected = save_with_cache(wb, out)
    return out, expected


# ============================================================
# 十四、语义复核 + stats/spec/TASK/docs + 禁词扫描 + main
# ============================================================
def semantic_recheck(path):
    """回读交付物复算关键值，返回错误列表。"""
    errs = []
    wb = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    # 1) 逐行勾稽：期末可售推算 == OMS期末可售（缓存）
    wsd = wv[DET_SHEET]
    bad = 0
    for r in range(4, DET_LAST + 1):
        x = wsd.cell(row=r, column=24).value
        y = wsd.cell(row=r, column=25).value
        z = wsd.cell(row=r, column=26).value
        if y is None or abs((y or 0) - (x or 0)) > 1e-6 or (z or 0) != 0:
            bad += 1
    if bad:
        errs.append(f"小时明细勾稽差非零行数={bad}")
    # 2) 风险清单判定与缓存一致
    wsr = wv[RISK_SHEET]
    cnt = Counter()
    for r in range(4, RISK_LAST + 1):
        cnt[wsr.cell(row=r, column=31).value] += 1
    for v, c in VERDICT_COUNT.items():
        if cnt.get(v, 0) != c:
            errs.append(f"风险判定 {v} 缓存{cnt.get(v,0)} != 期望{c}")
    # 3) 闭合校验差=0
    wsc = wv[CLS_SHEET]
    for r in range(4, 12):
        if wsc.cell(row=r, column=7).value != "闭合":
            errs.append(f"闭合校验行{r}判定={wsc.cell(row=r, column=7).value}")
    return errs


def main():
    print("stage: attachments")
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    print("stage: deliverable")
    del_path, expected = build_deliverable()
    print(f"deliverable: {del_path} formulas={len(expected)}")
    # 回读校验公式缓存
    errs = verify_formula_cache(del_path, expected)
    if errs:
        print("CACHE ERRORS:", len(errs))
        for e in errs[:20]:
            print(" ", e)
        raise SystemExit(1)
    print("cache verify: 0 errors")
    errs = semantic_recheck(del_path)
    if errs:
        print("SEMANTIC ERRORS:", errs[:20])
        raise SystemExit(1)
    print("semantic recheck: 0 errors")
    # stats.json（先生成 spec/TASK/docs，再统一写入含禁词扫描结果的 stats）
    stats = dict(
        tid=TID, task="识别商品缺货异常", level="P2", meta_hit=False,
        pairs=N_PAIRS, skus=len(SKUS), channels=3, warehouses=3,
        instants=N_INSTANTS, monitored_hours=MON_HOURS, snapshot_rows=N_PAIRS * N_INSTANTS,
        livestream_sessions=len(LIVESTREAMS), coupons=len(COUPONS),
        transfer_orders=N_TRF, presale_orders=N_PRESALE,
        anomaly_hits=N_HITS, hit_by_type=dict(HIT_TYPE_COUNT),
        verdict=dict(VERDICT_COUNT),
        total_sales=TOTAL_SALES, total_forecast=TOTAL_FCST, total_dev=TOTAL_DEV,
        total_negative_hours=TOTAL_NEG_HOURS,
        total_restock=TOTAL_RESTOCK, gap_amount=GAP_AMOUNT,
        quota_up=QUOTA_UP, quota_dn=QUOTA_DN,
        shared_pool=SHARED_POOL,
        boundary=BOUNDARY, verdict_mismatch=VERDICT_MISMATCH,
        warehouse_stock={c: WH_STOCK[c]["stock"] for c in WH_CODES},
        warehouse_lag=WH_LAG, warehouse_transit=WH_TRANSIT,
        formula_nodes=len(expected),
    )
    gen_spec_docs(stats)
    # 禁词扫描（xlsx 内部 XML + 全部文本产物）
    BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]

    def scan_forbidden():
        hits, paths = [], []
        for base, dirs, files in os.walk(PKG):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            for fn in files:
                paths.append(os.path.join(base, fn))
        if os.path.exists(os.path.join(ROOT, "docs", "tasks", f"{TID}.md")):
            paths.append(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"))
        for p in dict.fromkeys(paths):
            if p.endswith(".xlsx"):
                with zipfile.ZipFile(p) as z:
                    text = "\n".join(z.read(n).decode("utf-8", "ignore")
                                    for n in z.namelist() if n.endswith(".xml"))
            else:
                text = open(p, encoding="utf-8", errors="ignore").read()
            for word in BANNED:
                if word in text:
                    hits.append((os.path.relpath(p, PKG), word))
        return hits

    brand_hits = scan_forbidden()
    stats["banned_hits"] = brand_hits
    stats["assertions"] = {"banned_token_scan_clean": not brand_hits,
                           "verdict_mismatch_empty": not VERDICT_MISMATCH}
    with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
    print("stats.json done; banned_hits=", len(brand_hits))
    if brand_hits:
        raise SystemExit(f"banned tokens found: {brand_hits[:10]}")
    globals()["_DEL_PATH"] = del_path
    return stats


# ============================================================
# 十五、spec.json / TASK.md / docs/tasks 生成
# ============================================================
ATT_NAMES = [
    "附件01_缺货异常监控任务总账.xlsx",
    "附件02_缺货异常判定与风险分级规范.xlsx",
    "附件03_SKU渠道小时库存快照台账.xlsx",
    "附件04_活动运营要素台账.xlsx",
    "附件05_仓配调拨与预测快照.xlsx",
]
ATTACH_LIST = "；".join(ATT_NAMES)


def _hit_line(tcode):
    return HIT_TYPE_COUNT.get(tcode, 0)


def gen_spec_docs(stats):
    high_n = VERDICT_COUNT.get("高风险", 0)
    mid_n = VERDICT_COUNT.get("中风险", 0)
    watch_n = VERDICT_COUNT.get("关注", 0)
    norm_n = VERDICT_COUNT.get("正常", 0)
    risk_pairs = sum(1 for p in PAIRS if p["ab48"] > 0)
    que_pairs = sum(1 for p in PAIRS if p["que_gap"] > 0)
    act_pairs = sum(1 for p in PAIRS if p["act_gap"] > 0)
    trf_hit = HIT_TYPE_COUNT.get("TRF", 0)
    fcst_hit = HIT_TYPE_COUNT.get("FCST", 0)

    prompt = f"""你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）商品可售率管理组的资深库存运营专家。双12大促预热期（2026-12-01至2026-12-12）天猫、京东、抖音3个渠道阵地共24个活动SKU面临缺货风险，需要完成缺货异常识别专项并出具结构化Excel监控底稿。请仅依据附件01-05独立完成识别，不要使用外部资料。

必须完成的工作：
1. 建立SKU×渠道小时级库存监控：按附件03对{N_PAIRS}个SKU×渠道监控对（{len(SKUS)}个SKU×3渠道覆盖矩阵）逐小时核对期初可售、销量、预测销量、直播锁定、活动预留、预售占用、调拨出入库与期末可售，监控时点为每日20/21/22/23四个峰值小时共{N_INSTANTS}个时点、{N_PAIRS*N_INSTANTS}条小时快照。
2. 识别五类缺货异常并逐条命中：按附件02判定口径归集活动库存预留不足（活动报名库存>基准可售+活动预留余额）、直播秒杀超卖（直播场次窗口内期末可售<0）、渠道配额挤压（48h预测销量>渠道配额库存）、仓间调拨滞后（调拨单逾期未到或延迟签收且对应SKU×渠道存在缺口）、高峰需求预测偏差（同一对≥2个小时实际销量>预测销量×1.30，严格大于）。
3. 输出未来48小时（2026-12-11至12-12）缺货风险清单：以基准快照2026-12-10 23:00期末可售为起点，叠加48h在途调拨到货与新增直播锁定计划，计算可用量48h、净缺口48h、缺口率、预计售罄时点与按SKU最小补货单位向上取整的应急补货量，分级为高风险（缺口率>20%）、中风险（>0且≤20%）、关注（可售低于安全库存）、正常。
4. 输出渠道配额调整建议：按渠道汇总48h需求、配额、在途到货与共享池可调用量，给出上调/下调/维持建议；同步输出仓库维度调拨滞后与在库勾稽。
5. 完成归集闭合校验：小时明细→SKU×渠道对→渠道/仓库→异常类型各层销量、偏差、缺货标记、金额勾稽差必须为0；覆盖恰20%缺口率、恰安全库存、期末可售恰0、FCST恰30%、调拨到货日界点、ACT恰等于可用池等边界判例。

交付物要求：单一Excel工作簿《双12预热期缺货异常监控底稿.xlsx》，至少包含小时库存快照明细、SKU渠道缺货风险清单、异常命中明细、异常类型归集、活动要素归集、仓库调拨风险、渠道配额建议、缺货风险预警清单、归集闭合校验、监控结论总览等表；关键结论必须用真实Excel公式（SUMIFS/COUNTIFS/MAX/IF/ROUNDUP/TEXT等）可复算，并保证公式缓存值与底稿一致。"""

    steps = [
        f"读取附件01任务总账与附件02判定规范，锁定2026-12-01~12-10预热期监控窗口、每日20/21/22/23四个峰值小时、{N_PAIRS}个SKU×渠道监控对与五类异常判定口径（ACT报名库存>可售+预留、LIV直播窗内期末可售<0、QUE 48h预测>配额、TRF调拨逾期/延迟且对有缺口、FCST≥2小时实际>预测×1.30严格大于）。",
        f"读取附件03小时库存快照台账（{N_PAIRS*N_INSTANTS}条）、附件04活动运营要素台账（直播场次{len(LIVESTREAMS)}场、优惠券{len(COUPONS)}批、调拨单{N_TRF}张、预售定金单{N_PRESALE}张）与附件05仓配调拨与预测快照，建立SKU×渠道×小时索引与活动要素映射。",
        "逐小时复算期末可售=期初可售-本小时销量-直播锁定净增-活动预留净增-预售占用净增-调拨出库+调拨到货，校验勾稽差=0并标记期末可售<0的缺货快照；识别直播窗内负库存小时作为超卖证据。",
        f"按附件02判定口径归集五类异常命中：ACT共{_hit_line('ACT')}条、LIV共{_hit_line('LIV')}条、QUE共{_hit_line('QUE')}条、TRF共{trf_hit}条、FCST共{fcst_hit}条，合计{N_HITS}条异常记录，逐条给出命中依据、涉及数量与金额。",
        f"以2026-12-10 23:00基准快照为起点计算48h维度：可用量48h=基准可售+48h在途调拨到货-48h新增锁定计划，净缺口48h=MAX(48h预测-可用量,0)，缺口率=净缺口/48h预测；分级高风险{high_n}对、中风险{mid_n}对、关注{watch_n}对、正常{norm_n}对；应急补货量按SKU最小补货单位向上取整合计{TOTAL_RESTOCK}件，预估缺货金额{GAP_AMOUNT:.2f}元。",
        f"按渠道汇总48h需求{sum(p['d48'] for p in PAIRS)}件与配额{sum(p['quota'] for p in PAIRS)}件，叠加共享池可调用{SHARED_POOL}，输出上调{QUOTA_UP}件/下调{QUOTA_DN}件建议；按仓库输出调拨滞后单数与在库勾稽差。",
        "完成归集闭合校验：销量合计、预测合计、偏差合计、缺货标记数、基准期末可售在明细/渠道对/渠道/仓库四层勾稽差=0，异常命中数/数量/金额在明细/类型/渠道对/仓库四层勾稽差=0；复核B1~B6边界判例全部命中预期。",
        "汇总输出监控结论总览与处置建议：风险分级分布、应急补货优先级（高风险对12-11晚高峰前到货）、渠道配额调整方向、调拨催办清单与预测模型修正建议，形成可审计Excel底稿。",
    ]

    golden = f"""《棉朵BloomBaby_双12预热期缺货异常监控底稿》目标结论

一、监控范围与总体结论
2026-12-01~12-10双12预热期，天猫/京东/抖音3渠道阵地×24活动SKU形成{N_PAIRS}个SKU×渠道监控对，每日20/21/22/23四个峰值小时共{N_INSTANTS}个监控时点、{N_PAIRS*N_INSTANTS}条小时快照。逐小时勾稽期末可售后，未来48小时（12-11~12-12）识别出缺货风险对{risk_pairs}个：高风险{high_n}对、中风险{mid_n}对、关注{watch_n}对、正常{norm_n}对。

二、异常识别结论
共命中{N_HITS}条缺货异常记录，分五类：活动库存预留不足{_hit_line('ACT')}条（活动报名库存>基准可售+活动预留余额）、直播秒杀超卖{_hit_line('LIV')}条（直播场次窗口内期末可售<0）、渠道配额挤压{_hit_line('QUE')}条（48h预测>渠道配额）、仓间调拨滞后{trf_hit}条（调拨逾期/延迟签收且对有缺口）、高峰需求预测偏差{fcst_hit}条（≥2小时实际>预测×1.30严格大于）。异常涉及数量与金额按SKU×渠道×类型逐条归集，可回溯至具体监控时点。

三、缺货风险与应急补货
净缺口48h>0的SKU×渠道按最小补货单位向上取整，应急补货量合计{TOTAL_RESTOCK}件；预估缺货金额合计{GAP_AMOUNT:.2f}元。高风险对（缺口率>20%）预计售罄时点集中在12-11晚高峰前，建议加急补货；中风险对按常规时效补货；关注对补安全库存。

四、渠道配额与调拨建议
渠道层48h需求合计{sum(p['d48'] for p in PAIRS)}件、配额合计{sum(p['quota'] for p in PAIRS)}件；共享池可调用{SHARED_POOL['TM']}/{SHARED_POOL['JD']}/{SHARED_POOL['DY']}件（天猫/京东/抖音）。建议上调配额{QUOTA_UP}件、下调释放{QUOTA_DN}件；仓库维度{sum(WH_LAG.values())}张调拨单滞后（逾期未到或延迟签收），优先催办上海中心仓方向。

五、闭合校验
小时明细→SKU×渠道对→渠道/仓库→异常类型各层勾稽差均为0；B1恰20%缺口率判中风险、B2恰安全库存判正常、B3基准期末可售恰0仍判高风险、B4恰30%单小时不触发FCST、B5调拨到货日界点、B6 ACT恰等于可用池不触发，六个边界判例全部命中预期。

六、处置优先级
1）直播秒杀超卖对：压降锁定或提前补货+超卖熔断；2）活动预留不足对：追加活动预留或削减报名承诺；3）配额挤压对：上调配额或调用共享池；4）调拨滞后对：催办/应急调拨/就近仓发货；5）预测偏差对：上调峰值预测系数+动态安全库存。"""

    deliverable = "双12预热期缺货异常监控底稿.xlsx"

    long_attach1 = (f"5份附件共同构成缺货异常识别的唯一事实源：附件01给出双12预热期监控范围、{N_PAIRS}个SKU×渠道监控对、判定口径与交付要求；"
                     f"附件02给出五类异常判定阈值（ACT/LIV/QUE/TRF/FCST）、风险分级口径与边界判例；"
                     f"附件03为{N_PAIRS*N_INSTANTS}条小时级库存快照输入事实（期初/期末可售、销量、预测、锁定/预留/预售余额、调拨出入库），是逐小时勾稽与缺货标记的直接依据；"
                     f"附件04给出直播场次锁定、优惠券放量、分仓调拨单与预售定金单等活动要素，是超卖/预留/调拨滞后判定的事件源；"
                     f"附件05给出渠道配额、SKU补货参数（最小补货单位）与预警基准（基准快照时刻、48h预测窗口、数据源），是配额建议与应急补货量的计算分母。缺少任一附件都无法唯一复算缺货标记、异常归属、风险分级或闭合校验，因此必须作为长附件提供。")
    long_attach2 = ("理想回复附件是完整Excel缺货异常监控底稿，内含{n}条小时快照的逐行勾稽公式、{m}个SKU×渠道对的48h风险分级、{h}条异常命中明细、五类异常归集、渠道/仓库配额与调拨建议、八项闭合校验与边界判例复核，"
                     "并使用真实公式与OOXML缓存值支撑复算；仅文本回复无法承载逐小时证据链、SUMIFS/COUNTIFS跨表复核、缺口率与售罄时点推算及金额勾稽，因此必须提供。"
                     .format(n=N_PAIRS * N_INSTANTS, m=N_PAIRS, h=N_HITS))

    def R(*a):
        return list(a)

    rubrics = [
        R("缺货异常监控范围与小时快照完整性",
          f"正确识别2026-12-01~12-10预热期、每日20/21/22/23四个峰值小时、{N_PAIRS}个SKU×渠道监控对（{len(SKUS)}SKU×3渠道覆盖矩阵）与3个履约仓，逐小时使用快照编号、日期、小时、SKU/品类/渠道/仓库编码名称、期初可售、本小时销量、预测销量、直播锁定/活动预留/预售占用期末与期初余额、调拨到货/出库、期末可售建立索引，无遗漏、无重复、无串项。",
          "商品可售率专项的首要控制点是监控边界与对象一致性；SKU×渠道对或监控时点口径错误会导致勾稽、缺货标记、异常命中与风险分级全部失真。",
          "附件01「任务总账」；附件03「SKU渠道小时库存快照台账」；交付物「小时库存快照明细」A-AB列。",
          f"监控对{N_PAIRS}对；监控时点{N_INSTANTS}个；小时快照{N_PAIRS*N_INSTANTS}条；索引误差为0。",
          "SKU与渠道的覆盖关系以附件03实际出现的组合为准，TM全量24SKU、JD覆盖SKU idx0-19、DY覆盖idx4-21；每日仅20/21/22/23四小时纳入监控，窗口外小时不计。",
          "漏对、重复计数、把非监控小时混入、SKU×渠道错配、字段列缺失、把预售占用当可售。"),
        R("小时级期末可售勾稽与缺货标记口径",
          "逐行复算期末可售推算=期初可售-本小时销量-(直播锁定期末-期初)-(活动预留期末-期初)-(预售占用期末-期初)-调拨出库+调拨到货，并与OMS期末可售比对勾稽差=0；缺货标记=期末可售<0（恰=0不标记）。",
          "勾稽差非零说明库存滚动口径错误（锁定/预留/预售净增方向、调拨出入库符号或期初衔接任一出错），会污染后续所有缺货判定；缺货标记必须用严格小于。",
          "附件03快照台账；附件02判定规范；交付物「小时库存快照明细」Y/Z/AB列公式。",
          f"{N_PAIRS*N_INSTANTS}行勾稽差全部=0；缺货标记快照数={TOTAL_NEG_HOURS}；期末可售恰0的行不计入缺货标记。",
          "锁定/预留/预售均按期末-期初净增处理；调拨到货计入本仓、出库计出；恰0视为临界不缺货。",
          "勾稽差非零、把锁定余额当减项重复扣、把恰0标记为缺货、漏算调拨到货/出库、跨仓串库存。"),
        R("五类缺货异常识别覆盖与命中完整性",
          f"按附件02口径归集五类异常：ACT活动库存预留不足{_hit_line('ACT')}条、LIV直播秒杀超卖{_hit_line('LIV')}条、QUE渠道配额挤压{_hit_line('QUE')}条、TRF仓间调拨滞后{trf_hit}条、FCST高峰需求预测偏差{fcst_hit}条，合计{N_HITS}条，每条含SKU/渠道/仓库/类型/命中依据/涉及数量/金额/首次命中时点。",
          "五类异常判定口径互不相同且均有显式阈值；漏类、错类或把关注级现象误判为异常都会使处置清单失真。",
          "附件02判定规范；附件04活动要素台账；交付物「异常命中明细」与「异常类型归集」。",
          f"异常命中合计{N_HITS}条；ACT{_hit_line('ACT')}/LIV{_hit_line('LIV')}/QUE{_hit_line('QUE')}/TRF{trf_hit}/FCST{fcst_hit}；命中数闭合。",
          "同一SKU×渠道可命中多类异常（如QUE+FCST共存）；TRF要求调拨单滞后且该对存在48h缺口；FCST要求同一对≥2个小时严格>1.30倍。",
          "只识别部分类型、把正常波动当预测偏差、TRF不看缺口前提、FCST用≥而非>阈值、命中数与类型归集不闭合。"),
        R("活动库存预留不足（ACT）判定",
          f"对每个SKU×渠道计算活动可用池=基准期末可售+活动预留余额，活动报名库存>可用池即命中ACT，缺口=报名库存-可用池；恰等于可用池不触发（B6判例）。",
          "ACT是预热期特有异常：报名库存承诺未被可售+预留覆盖意味着活动开卖即断货；判定必须用基准快照时点的可售与预留余额，不是全期合计。",
          "附件04活动运营要素台账（活动报名）；附件03基准快照；交付物「SKU渠道缺货风险清单」J/Z列与「异常命中明细」。",
          f"ACT命中{_hit_line('ACT')}条；涉及SKU×渠道对{act_pairs}对；B6对act_gap=0不触发。",
          "可用池仅含基准可售+活动预留余额，不含安全库存/自由可调；恰等判不触发。",
          "用全期销量或期末可售替代基准值、把预售占用计入可用池、恰等误判为缺口、漏掉多渠道同SKU的独立判定。"),
        R("直播秒杀超卖（LIV）判定",
          f"对每场直播锁定场次（共{len(LIVESTREAMS)}场）核对场次窗口内各小时期末可售：窗口内任一小时期末可售<0即命中LIV超卖，涉及数量按超卖小时负库存绝对值口径归集；超卖集中在锁定量>可售的场次。",
          "直播锁定是预占库存：锁定余额超出可售会在秒杀高峰直接打穿期末可售；判定窗口必须限定场次开始至结束小时（含端点），窗外负库存不归LIV。",
          "附件04直播场次锁定；附件03小时快照；交付物「异常命中明细」LIV行与「活动要素归集」直播表。",
          f"LIV命中{_hit_line('LIV')}条；监控期负库存小时合计{TOTAL_NEG_HOURS}；直播窗内负库存小时按场次归集。",
          "场次窗口含首尾小时；锁定余额按期初激活、期末结转口径滚动；同一对多场次可分别命中。",
          "把窗外断货算成超卖、锁定量按场次总量一次性扣、漏掉多场次叠加、把恰0当超卖。"),
        R("渠道配额挤压（QUE）判定与配额建议",
          f"对每个SKU×渠道比较48h预测销量与渠道配额库存：预测>配额即命中QUE，挤压缺口=预测-配额；渠道层汇总后按48h需求-配额-共享池可调用给出上调建议，按配额-需求×1.2给出下调建议，方向=上调/下调/维持。",
          "配额是渠道侧库存天花板：预测超配额意味着即使仓内有货也无法在该渠道售出；建议必须落到具体件数且方向唯一。",
          "附件05渠道配额规则与SKU补货参数；交付物「SKU渠道缺货风险清单」N/AA列、「渠道配额建议」表。",
          f"QUE命中{_hit_line('QUE')}条；配额挤压对{que_pairs}对；渠道层上调建议{QUOTA_UP}件、下调{QUOTA_DN}件。",
          "挤压缺口只计预测-配额正差；上调=MAX(需求-配额-共享池,0)，下调=MAX(配额-需求×1.2,0)；共享池按渠道给定可调用量。",
          "把安全库存当配额、上调与下调同时给出、共享池重复计算、按SKU而非SKU×渠道口径汇总。"),
        R("仓间调拨滞后（TRF）判定与仓库风险",
          f"调拨单状态为逾期未到（预计到货日≤基准日且未签收）或延迟签收（实际到货日>预计到货日）时计入滞后；仅当对应SKU×渠道存在48h净缺口时才命中TRF异常；仓库维度输出在途调拨量、滞后单数与在库勾稽差=0。",
          "调拨滞后是因不是果：只有对端仓存在缺口时才构成缺货异常；在途量按预计到货日在48h窗口内（12-11/12-12）计入可用量，逾期未到不计。",
          "附件04分仓调拨单；附件05仓配调拨快照；交付物「异常命中明细」TRF行、「活动要素归集」调拨表、「仓库调拨风险」表。",
          f"TRF命中{trf_hit}条；仓库滞后单数合计{sum(WH_LAG.values())}；在途调拨量与48h在途口径见「仓库调拨风险」。",
          "逾期判定以预计到货日≤基准日（2026-12-10）且未签收为准；48h在途含预计到货日在12-11~12-12的未签收单；延迟签收按实际>预计判定。",
          "把未逾期调拨当滞后、滞后单不看对端缺口、48h在途把逾期单也计入、仓库在库勾稽漏项。"),
        R("高峰需求预测偏差（FCST）判定",
          f"对每个SKU×渠道统计监控期内满足实际销量>预测销量×1.30的小时数（整数比10L>13M严格大于）：≥2个小时即命中FCST预测偏差；恰=1.30倍的小时不计入（B4判例）。",
          "FCST识别的是预测模型在高峰段系统性偏低；单小时尖峰不构成模式性偏差，故要求≥2小时且严格大于30%，恰30%是边界判例。",
          "附件03预测销量列；附件05预测口径；交付物「异常命中明细」FCST行与「SKU渠道缺货风险清单」AM列。",
          f"FCST命中{fcst_hit}条；B4对恰1.30倍单小时不触发；偏差合计{TOTAL_DEV}件（含正负）。",
          "判定用逐小时L/M比较而非合计；阈值严格>30%（10L>13M）；同一对多日多小时累计计数。",
          "用≥阈值、只看合计不看逐小时、把促销uplift当预测偏差、漏掉跨日累计的≥2小时要求。"),
        R("48h缺货风险清单与应急补货量",
          f"以2026-12-10 23:00基准可售为起点：可用量48h=MAX(基准可售+48h在途调拨到货-48h新增锁定计划,0)，净缺口48h=MAX(48h预测-可用量,0)，缺口率=净缺口/48h预测；应急补货量=净缺口按SKU最小补货单位向上取整；预计售罄时点=基准时刻+可用量/48h预测速率。",
          "48h窗口必须显式处理在途调拨与新增锁定两个增量项；补货量必须按SKU最小补货单位（起订量）取整而非净缺口原值；缺口率分母为48h预测销量。",
          "附件05预警基准与SKU补货参数；附件04调拨单；交付物「SKU渠道缺货风险清单」R-AG列、「缺货风险预警清单」。",
          f"净缺口>0对{risk_pairs}对；应急补货量合计{TOTAL_RESTOCK}件；预估缺货金额{GAP_AMOUNT:.2f}元；分级高{high_n}/中{mid_n}/关{watch_n}/常{norm_n}。",
          "可用量下限为0（负库存不抵扣未来）；缺口率>20%判高风险、>0且≤20%判中风险；售罄时点用TEXT格式输出。",
          "漏掉在途/新锁增量、补货量不按最小单位取整、缺口率用可售作分母、分级阈值用≥20%而非>20%。"),
        R("渠道配额调整建议与归集闭合校验",
          f"渠道层输出48h需求/配额/在途/新锁汇总、高中关注正常对数、配额挤压缺口合计、应急补货量合计与上调{QUOTA_UP}件/下调{QUOTA_DN}件建议；归集闭合校验须覆盖销量/预测/偏差/缺货标记/基准可售五项库存指标与命中数/数量/金额三项异常指标在明细→渠道对→渠道/仓库各层勾稽差=0。",
          "配额建议是渠道运营的直接交付物，必须给出方向与件数；闭合校验是底稿可信度的最终证明，任何一层勾稽差非零即视为未完成。",
          "附件05渠道配额规则；交付物「渠道配额建议」「归集闭合校验」「缺货风险监控结论总览」。",
          f"上调{QUOTA_UP}件、下调{QUOTA_DN}件；闭合校验8项指标×4层级最大绝对差=0；边界判例B1~B6全部命中预期。",
          "闭合差允许浮点容差1e-6；渠道建议按SKU×渠道汇总后再按渠道合计；B1恰20%判中风险、B3期末可售恰0仍判高风险。",
          "只给方向不给件数、闭合校验缺仓库层、边界判例未复核、汇总层与明细层口径不一致导致勾稽差非零。"),
    ]
    assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

    spec = {
        "tid": TID,
        "s2": "商品可售率管理工作流",
        "s3": "识别商品缺货异常",
        "industry": "零售电商",
        "meta_hit": False,
        "skill_desc": "",
        "roles": "",
        "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
        "ability_options": "",
        "ability_pick": [],
        "nickname": "Pray",
        "feishu": "13680382537",
        "position": "商品可售率管理与缺货异常处置专家",
        "difficulty": "high",
        "online": False,
        "qualification": "8年以上母婴/大促零售商品可售率管理与库存运营经验，主导过双11/双12等大促预热期的缺货异常识别专项与小时级库存监控；熟悉活动报名库存承诺、直播间锁库存、渠道配额与共享库存池、仓间调拨时效、预售定金占用、峰值需求预测修正、安全库存与最小补货单位口径，能够基于Excel完成逐小时库存勾稽、五类异常归集、48h缺货风险分级、应急补货量测算、渠道配额调整建议与多级闭合校验的可审计底稿。",
        "prompt": prompt,
        "attach_list": ATTACH_LIST,
        "long_attach1": long_attach1,
        "steps": steps,
        "golden": golden,
        "deliverable": deliverable,
        "long_attach2": long_attach2,
        "rubrics": rubrics,
    }
    with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=1)
    print("spec.json written")

    # ---------- TASK.md ----------
    task_md = f"""---
title: 识别商品缺货异常 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-05
updated: 2026-12-05
owner: self
source: ai
---

# 识别商品缺货异常 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品可售率管理工作流 |
| 三级Skill | 识别商品缺货异常 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）商品可售率管理组：双12大促预热期（2026-12-01~12-10）天猫、京东、抖音3个渠道阵地共24个活动SKU，需对{N_PAIRS}个SKU×渠道监控对做小时级缺货异常识别专项。任务链路为小时库存快照勾稽→五类异常命中（活动库存预留不足/直播秒杀超卖/渠道配额挤压/仓间调拨滞后/高峰需求预测偏差）→未来48小时缺货风险分级→应急补货量与渠道配额调整建议→多级归集闭合校验→结构化Excel监控底稿。

与同波次 T3（7709037473922027327，常规日销口径）区隔：本题是大促预热期专项，核心判定要素为活动报名库存承诺、直播间锁库存、渠道配额与共享池、仓间调拨时效、预售占用与峰值预测修正，覆盖5类异常与48h风险窗口；T3 为常规日销无活动预留与峰值预测口径。两题数据、判定、交付物均不同，答案资产独立。

meta 说明：本题为 wave_86 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 监控规模：{len(SKUS)}个活动SKU×3渠道={N_PAIRS}个SKU×渠道监控对、3个履约仓（上海中心仓/杭州前置仓/南京卫星仓）。
- 监控粒度：每日20/21/22/23四个峰值小时×10天={N_INSTANTS}个时点、{N_PAIRS*N_INSTANTS}条小时快照。
- 活动要素：直播场次{len(LIVESTREAMS)}场、优惠券批次{len(COUPONS)}个、分仓调拨单{N_TRF}张（滞后{sum(WH_LAG.values())}张）、预售定金单{N_PRESALE}张。
- 异常命中：共{N_HITS}条——ACT{_hit_line('ACT')}、LIV{_hit_line('LIV')}、QUE{_hit_line('QUE')}、TRF{trf_hit}、FCST{fcst_hit}。
- 风险分级：48h净缺口>0对{risk_pairs}对——高风险{high_n}（缺口率>20%）、中风险{mid_n}、关注{watch_n}、正常{norm_n}。
- 应急补货：合计{TOTAL_RESTOCK}件（按SKU最小补货单位向上取整）；预估缺货金额{GAP_AMOUNT:.2f}元。
- 渠道配额：48h需求合计{sum(p['d48'] for p in PAIRS)}件 vs 配额{sum(p['quota'] for p in PAIRS)}件，建议上调{QUOTA_UP}件、下调{QUOTA_DN}件；共享池可调用{SHARED_POOL['TM']}/{SHARED_POOL['JD']}/{SHARED_POOL['DY']}件。
- 仓库：在库总库存{WH_STOCK['WH-SH']['stock']}/{WH_STOCK['WH-HZ']['stock']}/{WH_STOCK['WH-NJ']['stock']}件（沪/杭/宁）；在途调拨{WH_TRANSIT['WH-SH']}/{WH_TRANSIT['WH-HZ']}/{WH_TRANSIT['WH-NJ']}件。
- 闭合校验：8项指标×4层级勾稽差=0；边界判例B1~B6全部命中预期。
- 交付物公式：{len(expected) if 'expected' in dir() else stats.get('formula_nodes',0)}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{ATTACH_LIST.replace('；','、')}
- `deliverables/`（1）：双12预热期缺货异常监控底稿.xlsx（11表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
    with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
        f.write(task_md)

    # ---------- docs/tasks/<tid>.md ----------
    doc_md = f"""---
title: 识别商品缺货异常 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-05
updated: 2026-12-05
owner: self
source: ai
---

# 识别商品缺货异常

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品可售率管理工作流 |
| 三级Skill | 识别商品缺货异常 |
| 场景 | 棉朵BloomBaby 双12预热期缺货异常识别专项：天猫/京东/抖音3阵地24活动SKU、{N_PAIRS}个SKU×渠道监控对、每日4峰值小时×10天小时级快照，五类异常命中、48h缺货风险分级、应急补货与渠道配额建议、多级归集闭合校验，输出11表结构化Excel监控底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题（wave_86 T4）是**大促预热期缺货异常专项**：覆盖活动报名库存承诺、直播间锁库存、渠道配额与共享库存池、仓间调拨时效、预售定金占用、峰值需求预测修正六类要素，判定五类异常（ACT/LIV/QUE/TRF/FCST）并输出未来48小时缺货风险清单、应急补货量与渠道配额调整建议。
- T3 `7709037473922027327` 是**常规日销口径**：无活动预留、无直播锁定、无渠道配额与峰值预测修正，判定日常缺货与补货节奏。
- 两题同 s2/s3 但场景与口径不同：本题必须区分活动要素驱动的异常，T3 不涉及；答案资产独立。

## 关键数字（tmp/stats.json 实算）

- 监控规模：{len(SKUS)}SKU×3渠道={N_PAIRS}对、3仓、{N_INSTANTS}时点、{N_PAIRS*N_INSTANTS}快照。
- 异常命中{N_HITS}条：ACT{_hit_line('ACT')}/LIV{_hit_line('LIV')}/QUE{_hit_line('QUE')}/TRF{trf_hit}/FCST{fcst_hit}。
- 风险分级：高{high_n}/中{mid_n}/关{watch_n}/常{norm_n}；净缺口对{risk_pairs}对。
- 应急补货{TOTAL_RESTOCK}件；缺货金额{GAP_AMOUNT:.2f}元；配额上调{QUOTA_UP}/下调{QUOTA_DN}件。
- 闭合校验8项×4层差=0；边界判例B1~B6全命中。

## 产物索引

- `answers/{TID}/TASK.md`：题目卡片
- `answers/{TID}/answer.json`：94行表单答案（70 rubric）
- `answers/{TID}/attachments/`：5份输入附件
- `answers/{TID}/deliverables/`：双12预热期缺货异常监控底稿.xlsx
- `answers/{TID}/tmp/spec.json`：表单源数据（含10条rubric）
"""
    doc_dir = os.path.join(ROOT, "docs", "tasks")
    os.makedirs(doc_dir, exist_ok=True)
    with open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8") as f:
        f.write(doc_md)
    print("TASK.md + docs/tasks written")


if __name__ == "__main__":
    main()
# __NEXT__
