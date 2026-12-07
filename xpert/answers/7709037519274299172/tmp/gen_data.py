#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274299172 平台活动运营工作流 > 核验活动价格门槛（P2，meta_hit=false）
场景：棉朵BloomBaby 双12 报名 36 个 SKU 在天猫/京东/抖音 3 个平台（108 个 SKU×平台单元）
      的活动价格门槛核验。输入吊牌价、日常价、近30天最低成交价、活动价、店铺券、平台券、
      满减分摊、赠品折算、会员价、价保规则与类目价格带；核验近30天最低价、平台折扣率、
      跨店满减门槛、券后价与毛利底线、会员价、价保倒挂、类目价格带共 8 项口径；
      识别价格违规、券叠加击穿毛利、价保倒挂、门槛差1元未达标；
      输出逐SKU核验表、修正价格与重新提报清单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, ROUND_CEILING

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037519274299172"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "2026双12"
CHECK_BASE = date(2026, 11, 24)          # 核验基准日
SUBMIT_DEADLINE = date(2026, 11, 30)     # 申报截止
ACT_START = date(2026, 12, 10)           # 活动开始
ACT_END = date(2026, 12, 12)             # 活动结束（双12主会场）
LOW30_START = ACT_START - timedelta(days=30)   # 近30天成交价窗口起点 2026-11-10
LOW30_END = CHECK_BASE                            # 窗口止点 2026-11-24
N_SKU = 36
N_PLAT = 3
N_UNIT = N_SKU * N_PLAT                        # 108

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
NUM4_FMT = "#,##0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def ceil2(x):
    """向上取到 0.01（Decimal）。"""
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_CEILING)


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
# 二、平台规则、类目价格带与 SKU 主数据
# ============================================================
# 平台：code, 名称, 折扣率上限(活动价<=吊牌价*cap), 跨店满减订单门槛/减额,
#       单品门槛价(参与满减SKU的满减前到手价下限), 价保默认天数
PLATFORMS = [
    ("TMALL", "天猫", Decimal("0.80"), Decimal("300"), Decimal("40"), Decimal("100.00"), 30),
    ("JD", "京东", Decimal("0.85"), Decimal("299"), Decimal("40"), Decimal("99.00"), 30),
    ("DOUYIN", "抖音", Decimal("0.90"), Decimal("200"), Decimal("25"), Decimal("59.00"), 15),
]
PLAT_BY_CODE = {p[0]: p for p in PLATFORMS}
PLAT_CODES = [p[0] for p in PLATFORMS]

# 类目：code, 名称, 价格带下限, 价格带上限（吊牌价口径）
CATS = [
    ("INFANT_FORMULA", "婴幼儿奶粉", Decimal("88"), Decimal("428")),
    ("DIAPER", "纸尿裤", Decimal("45"), Decimal("260")),
    ("WIPES", "婴童湿巾", Decimal("12"), Decimal("68")),
    ("CARE", "婴童洗护", Decimal("15"), Decimal("95")),
    ("FOOD", "婴童辅食", Decimal("18"), Decimal("128")),
    ("FEED_TOOL", "喂养器具", Decimal("25"), Decimal("180")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

# SKU：code, 名称, 规格, 类目, 吊牌价, 日常价, 成本价, 最低毛利率
# 吊牌价为全渠道统一标价；日常价为近30天日常销售价；成本价为加权进货成本；
# 最低毛利率为该SKU参与活动的毛利底线（券后价口径）。
SKUS = [
    # 婴幼儿奶粉
    ("MD-FML-01", "金装幼儿配方奶粉3段", "800g罐装", "INFANT_FORMULA",
     Decimal("358.00"), Decimal("329.00"), Decimal("168.00"), Decimal("0.18")),
    ("MD-FML-02", "有机较大婴儿奶粉2段", "900g罐装", "INFANT_FORMULA",
     Decimal("428.00"), Decimal("396.00"), Decimal("205.00"), Decimal("0.20")),
    ("MD-FML-03", "婴儿配方奶粉1段", "750g罐装", "INFANT_FORMULA",
     Decimal("268.00"), Decimal("245.00"), Decimal("118.00"), Decimal("0.15")),
    ("MD-FML-04", "金装儿童奶粉", "800g×2听", "INFANT_FORMULA",
     Decimal("198.00"), Decimal("182.00"), Decimal("88.00"), Decimal("0.16")),
    ("MD-FML-05", "液态配方奶特装", "200ml×15瓶", "INFANT_FORMULA",
     Decimal("118.00"), Decimal("108.00"), Decimal("52.00"), Decimal("0.14")),
    ("MD-FML-06", "半水解防敏配方奶粉", "800g罐装", "INFANT_FORMULA",
     Decimal("398.00"), Decimal("366.00"), Decimal("205.00"), Decimal("0.20")),
    # 纸尿裤
    ("MD-DIA-01", "云柔婴儿纸尿裤", "L码76片", "DIAPER",
     Decimal("169.00"), Decimal("155.00"), Decimal("78.00"), Decimal("0.20")),
    ("MD-DIA-02", "夜用超薄纸尿裤", "XL码44片", "DIAPER",
     Decimal("139.00"), Decimal("128.00"), Decimal("62.00"), Decimal("0.18")),
    ("MD-DIA-03", "学步裤型纸尿裤", "XXL码30片×2", "DIAPER",
     Decimal("219.00"), Decimal("201.00"), Decimal("105.00"), Decimal("0.22")),
    ("MD-DIA-04", "新生儿纸尿裤", "NB码84片", "DIAPER",
     Decimal("99.00"), Decimal("91.00"), Decimal("44.00"), Decimal("0.15")),
    ("MD-DIA-05", "裤型纸尿裤", "M码58片", "DIAPER",
     Decimal("119.00"), Decimal("109.00"), Decimal("55.00"), Decimal("0.17")),
    ("MD-DIA-06", "暖宫保暖纸尿裤", "L码52片", "DIAPER",
     Decimal("89.00"), Decimal("82.00"), Decimal("40.00"), Decimal("0.14")),
    # 婴童湿巾
    ("MD-WIP-01", "纯水婴儿湿巾", "80抽×3包", "WIPES",
     Decimal("59.00"), Decimal("54.00"), Decimal("21.00"), Decimal("0.25")),
    ("MD-WIP-02", "加厚婴儿湿巾", "60抽", "WIPES",
     Decimal("45.00"), Decimal("41.00"), Decimal("17.00"), Decimal("0.22")),
    ("MD-WIP-03", "绵柔巾大包装", "100抽×2", "WIPES",
     Decimal("68.00"), Decimal("62.00"), Decimal("26.00"), Decimal("0.24")),
    ("MD-WIP-04", "旅行装湿巾", "20抽×5片", "WIPES",
     Decimal("39.00"), Decimal("36.00"), Decimal("14.00"), Decimal("0.20")),
    ("MD-WIP-05", "口水巾婴儿湿巾", "30抽×3", "WIPES",
     Decimal("29.00"), Decimal("27.00"), Decimal("10.00"), Decimal("0.18")),
    ("MD-WIP-06", "特厚洗脸巾", "50抽", "WIPES",
     Decimal("35.00"), Decimal("32.00"), Decimal("13.00"), Decimal("0.21")),
    # 婴童洗护
    ("MD-CAR-01", "婴儿洗发沐浴二合一", "500ml", "CARE",
     Decimal("89.00"), Decimal("82.00"), Decimal("36.00"), Decimal("0.28")),
    ("MD-CAR-02", "婴儿润肤乳", "300ml", "CARE",
     Decimal("69.00"), Decimal("63.00"), Decimal("27.00"), Decimal("0.26")),
    ("MD-CAR-03", "婴儿护臀膏", "40g×2支", "CARE",
     Decimal("49.00"), Decimal("45.00"), Decimal("18.00"), Decimal("0.24")),
    ("MD-CAR-04", "婴儿润肤油", "120ml", "CARE",
     Decimal("59.00"), Decimal("54.00"), Decimal("22.00"), Decimal("0.25")),
    ("MD-CAR-05", "婴童洗衣液", "1kg袋装", "CARE",
     Decimal("39.00"), Decimal("36.00"), Decimal("14.00"), Decimal("0.22")),
    ("MD-CAR-06", "婴童防晒乳", "SPF30 60ml", "CARE",
     Decimal("79.00"), Decimal("73.00"), Decimal("31.00"), Decimal("0.27")),
    # 婴童辅食
    ("MD-FOD-01", "婴儿米粉高铁", "225g×3盒", "FOOD",
     Decimal("99.00"), Decimal("91.00"), Decimal("42.00"), Decimal("0.22")),
    ("MD-FOD-02", "吸吸果泥", "5包装", "FOOD",
     Decimal("69.00"), Decimal("63.00"), Decimal("26.00"), Decimal("0.24")),
    ("MD-FOD-03", "婴儿营养面条碗中餐", "300g×6", "FOOD",
     Decimal("59.00"), Decimal("54.00"), Decimal("23.00"), Decimal("0.23")),
    ("MD-FOD-04", "婴儿磨牙棒零食", "4包装", "FOOD",
     Decimal("45.00"), Decimal("41.00"), Decimal("16.00"), Decimal("0.20")),
    ("MD-FOD-05", "婴儿益生菌滴剂", "5ml×6支", "FOOD",
     Decimal("129.00"), Decimal("118.00"), Decimal("55.00"), Decimal("0.26")),
    ("MD-FOD-06", "菜泥辅食吸吸乐", "100g×8袋", "FOOD",
     Decimal("79.00"), Decimal("73.00"), Decimal("32.00"), Decimal("0.24")),
    # 喂养器具
    ("MD-FED-01", "防胀气奶瓶", "240ml宽口", "FEED_TOOL",
     Decimal("89.00"), Decimal("82.00"), Decimal("33.00"), Decimal("0.30")),
    ("MD-FED-02", "硅胶围嘴", "2只装", "FEED_TOOL",
     Decimal("39.00"), Decimal("36.00"), Decimal("13.00"), Decimal("0.25")),
    ("MD-FED-03", "婴儿辅食碗吸盘", "3件套", "FEED_TOOL",
     Decimal("45.00"), Decimal("41.00"), Decimal("16.00"), Decimal("0.24")),
    ("MD-FED-04", "手动吸奶器轻巧款", "标配", "FEED_TOOL",
     Decimal("159.00"), Decimal("146.00"), Decimal("68.00"), Decimal("0.28")),
    ("MD-FED-05", "恒温水壶暖奶器", "一体式", "FEED_TOOL",
     Decimal("199.00"), Decimal("183.00"), Decimal("82.00"), Decimal("0.30")),
    ("MD-FED-06", "学饮杯防漏", "240ml", "FEED_TOOL",
     Decimal("69.00"), Decimal("63.00"), Decimal("25.00"), Decimal("0.26")),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
assert len(SKUS) == N_SKU
assert len({s[3] for s in SKUS}) == len(CATS)
# 每类目 6 个 SKU
from collections import Counter as _Counter
_cat_cnt = _Counter(s[3] for s in SKUS)
assert all(v == 6 for v in _cat_cnt.values()), _cat_cnt

# ============================================================
# 三、核验口径常量（8 项核验）
# ============================================================
# K1 近30天最低价：申报活动价 <= 近30天最低成交价
# K2 平台折扣率：申报活动价 <= 吊牌价 * 平台折扣率上限
# K3 跨店满减门槛：满减参与=是 时，满减前到手价(活动价-店铺券-平台券-赠品折算) >= 单品门槛价
# K4 券后价为正：券后价 = 活动价-店铺券-平台券-满减分摊-赠品折算 > 0
# K5 毛利底线：券后价 >= 成本价/(1-最低毛利率)（等价于毛利率>=最低毛利率）
# K6 会员价：会员价 <= 活动价
# K7 价保倒挂：价保天数>0 时，券后价 >= 价保保护价
# K8 类目价格带：价格带下限 <= 吊牌价 <= 价格带上限 且 活动价 >= 价格带下限
CHECK_NAMES = [
    "近30天最低价", "平台折扣率", "跨店满减门槛", "券后价为正",
    "毛利底线", "会员价", "价保倒挂", "类目价格带",
]
PASS_TXT = "通过"
FAIL_TXT = "不通过"
NA_TXT = "不适用"

# 违规类型名（与 CHECK_NAMES 一一对应，用于违规类型分析）
VIOL_NAMES = [
    "活动价高于近30天最低价", "活动价折扣率超平台上限", "跨店满减门槛未达标",
    "券后价非正", "券叠加击穿毛利底线", "会员价高于活动价", "价保倒挂", "类目价格带违规",
]

# ============================================================
# 四、申报单元生成（36 SKU × 3 平台 = 108 单元）
# ============================================================
def gen_unit(si, sku, pi, plat):
    """生成一个 SKU×平台申报单元的输入字段（随机底数）。"""
    rng = random.Random(7709037519274 + si * 1009 + pi * 9176)
    msrp, daily, cost, margin = sku[4], sku[5], sku[6], sku[7]
    cap, _, _, sku_gate, _ = plat[2], plat[3], plat[4], plat[5], plat[6]
    low30 = q2(daily * D(rng.uniform(0.87, 0.94)))
    act = q2(low30 * D(rng.uniform(0.87, 0.96)))
    store_cp = q2(act * D(rng.uniform(0.01, 0.05))) if rng.random() > 0.15 else Decimal("0.00")
    plat_cp = q2(act * D(rng.uniform(0.02, 0.07)))
    if act >= 60:
        gift = rng.choice([Decimal("0"), Decimal("0"), Decimal("0"),
                           Decimal("9.90"), Decimal("15.00"), Decimal("19.90")])
    else:
        gift = rng.choice([Decimal("0"), Decimal("0"), Decimal("0"),
                           Decimal("0"), Decimal("0"), Decimal("9.90")])
    # 满减参与：高价 SKU 必然参与；中价 SKU 视价差随机；低价 SKU 不参与
    if msrp >= sku_gate + 60:
        flag = True
    elif msrp >= sku_gate + 25:
        flag = rng.random() < 0.5
    else:
        flag = False
    alloc = q2(D(rng.uniform(8, 30))) if flag else Decimal("0.00")
    member = q2(act * D(rng.uniform(0.92, 0.99)))
    pd = rng.choice([30, 30, 30, 15, 15, 0])
    protect_price = q2(low30 * D(rng.uniform(0.58, 0.72))) if pd > 0 else Decimal("0.00")
    return dict(
        sku=sku[0], sku_name=sku[1], spec=sku[2], cat=sku[3],
        plat=plat[0], plat_name=plat[1],
        msrp=msrp, daily=daily, cost=cost, margin=margin,
        low30=low30, act=act, store_cp=store_cp, plat_cp=plat_cp,
        alloc=alloc, gift=gift, member=member,
        pd=pd, protect_price=protect_price, flag=flag,
    )


def build_units():
    units = []
    for si, sku in enumerate(SKUS):
        for pi, plat in enumerate(PLATFORMS):
            units.append(gen_unit(si, sku, pi, plat))
    return units


UNITS = build_units()
assert len(UNITS) == N_UNIT

# ============================================================
# 五、设计判例注入（覆盖指定单元的申报字段）
# ============================================================
def _u(sku_code, plat_code):
    for u in UNITS:
        if u["sku"] == sku_code and u["plat"] == plat_code:
            return u
    raise KeyError((sku_code, plat_code))


# 设计判例1：C1 活动价高于近30天最低价（差额5.00），可修正
#   修正价被价保保护价+券后口径与会员价共同约束，恰好落在275.00
_u("MD-FML-01", "TMALL").update(dict(
    low30=Decimal("280.00"), act=Decimal("285.00"),
    store_cp=Decimal("18.00"), plat_cp=Decimal("22.00"), gift=Decimal("0.00"),
    alloc=Decimal("25.00"), flag=True, member=Decimal("275.00"),
    pd=30, protect_price=Decimal("210.00"),
))
# 设计判例2：C3 跨店满减门槛差1元未达标（门槛价99.00，到手价98.00），可修正至111.00
_u("MD-DIA-02", "JD").update(dict(
    low30=Decimal("115.00"), act=Decimal("110.00"),
    store_cp=Decimal("5.00"), plat_cp=Decimal("5.00"), gift=Decimal("2.00"),
    alloc=Decimal("10.00"), flag=True, member=Decimal("105.00"),
    pd=30, protect_price=Decimal("86.25"),
))
# 设计判例3：C2 活动价折扣率超平台上限（TMALL上限127.20，申报130.00），可修正至125.00
_u("MD-FED-04", "TMALL").update(dict(
    low30=Decimal("132.00"), act=Decimal("130.00"),
    store_cp=Decimal("10.00"), plat_cp=Decimal("10.00"), gift=Decimal("6.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("125.00"),
    pd=30, protect_price=Decimal("94.50"),
))
# 设计判例4：C4a 券后价非正（券后价-7.00），修正需抬价至81.00>近30天最低价48.00 → 退回
_u("MD-WIP-01", "DOUYIN").update(dict(
    low30=Decimal("48.00"), act=Decimal("46.00"),
    store_cp=Decimal("15.00"), plat_cp=Decimal("18.00"), gift=Decimal("20.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("44.00"),
    pd=0, protect_price=Decimal("0.00"),
))
# 设计判例5：C4b 券叠加击穿毛利底线（券后价98.00<毛利底价97.50? 实际券后96.00缺口1.50），可修正至137.50
_u("MD-DIA-01", "JD").update(dict(
    low30=Decimal("140.00"), act=Decimal("136.00"),
    store_cp=Decimal("8.00"), plat_cp=Decimal("7.00"), gift=Decimal("5.00"),
    alloc=Decimal("20.00"), flag=True, member=Decimal("132.00"),
    pd=30, protect_price=Decimal("95.00"),
))
# 注：DIA-01 JD 券后价=136-8-7-20-5=96.00 < 毛利底价97.50，缺口1.50；修正价137.50→券后97.50恰压线
# 设计判例6：C5 会员价高于活动价（差额1.00），可修正至125.00（会员价恰压线）
_u("MD-FED-04", "JD").update(dict(
    low30=Decimal("128.00"), act=Decimal("124.00"),
    store_cp=Decimal("10.00"), plat_cp=Decimal("10.00"), gift=Decimal("6.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("125.00"),
    pd=30, protect_price=Decimal("94.50"),
))
# 设计判例7：C6 价保倒挂（券后价36.00<价保保护价38.00，差额2.00），可修正至56.00双恰压线
_u("MD-FOD-02", "DOUYIN").update(dict(
    low30=Decimal("56.00"), act=Decimal("54.00"),
    store_cp=Decimal("6.00"), plat_cp=Decimal("8.00"), gift=Decimal("4.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("52.00"),
    pd=30, protect_price=Decimal("38.00"),
))
# 设计判例8：C8 类目价格带违规（活动价24.00<价格带下限25.00，差额1.00），可修正至25.00恰压线
_u("MD-FED-02", "DOUYIN").update(dict(
    low30=Decimal("33.00"), act=Decimal("24.00"),
    store_cp=Decimal("2.00"), plat_cp=Decimal("3.00"), gift=Decimal("1.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("22.00"),
    pd=0, protect_price=Decimal("0.00"),
))
# 设计判例9：C1+C2 双违规（活动价220.00>低30天218.00 且 >折扣率上限214.40），可修正至213.00
_u("MD-FML-03", "TMALL").update(dict(
    low30=Decimal("218.00"), act=Decimal("220.00"),
    store_cp=Decimal("15.00"), plat_cp=Decimal("18.00"), gift=Decimal("10.00"),
    alloc=Decimal("20.00"), flag=True, member=Decimal("210.00"),
    pd=30, protect_price=Decimal("150.00"),
))
# 设计判例10-12：恰压线通过判例（全部应判通过）
# B1 活动价=近30天最低价：CAR-02 DOUYIN act=low30=60.00
_u("MD-CAR-02", "DOUYIN").update(dict(
    low30=Decimal("60.00"), act=Decimal("60.00"),
    store_cp=Decimal("7.00"), plat_cp=Decimal("9.00"), gift=Decimal("5.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("57.00"),
    pd=15, protect_price=Decimal("38.00"),
))
# B2 满减门槛价恰=单品门槛价59.00：FOD-01 DOUYIN gate=59.00
_u("MD-FOD-01", "DOUYIN").update(dict(
    low30=Decimal("90.00"), act=Decimal("87.00"),
    store_cp=Decimal("10.00"), plat_cp=Decimal("12.00"), gift=Decimal("6.00"),
    alloc=Decimal("5.00"), flag=True, member=Decimal("84.00"),
    pd=15, protect_price=Decimal("50.00"),
))
# B3 券后价=毛利底价28.00恰压线：WIP-01 TMALL final=28.00
_u("MD-WIP-01", "TMALL").update(dict(
    low30=Decimal("44.00"), act=Decimal("40.00"),
    store_cp=Decimal("5.00"), plat_cp=Decimal("5.00"), gift=Decimal("2.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("38.00"),
    pd=0, protect_price=Decimal("0.00"),
))
# B4 会员价=活动价恰压线：CAR-03 JD member=act=40.00
_u("MD-CAR-03", "JD").update(dict(
    low30=Decimal("44.00"), act=Decimal("40.00"),
    store_cp=Decimal("5.00"), plat_cp=Decimal("6.00"), gift=Decimal("3.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("40.00"),
    pd=15, protect_price=Decimal("25.00"),
))
# B5 活动价=吊牌价×折扣率上限342.40恰压线：FML-02 TMALL act=342.40
_u("MD-FML-02", "TMALL").update(dict(
    low30=Decimal("350.00"), act=Decimal("342.40"),
    store_cp=Decimal("15.00"), plat_cp=Decimal("18.00"), gift=Decimal("10.00"),
    alloc=Decimal("25.00"), flag=True, member=Decimal("335.00"),
    pd=30, protect_price=Decimal("262.50"),
))
# B6 券后价=价保保护价44.00恰压线：FOD-06 JD final=44.00=protect
_u("MD-FOD-06", "JD").update(dict(
    low30=Decimal("65.00"), act=Decimal("62.00"),
    store_cp=Decimal("6.00"), plat_cp=Decimal("7.00"), gift=Decimal("5.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("60.00"),
    pd=30, protect_price=Decimal("44.00"),
))
# B7 活动价=类目价格带下限25.00恰压线：FED-03 DOUYIN act=25.00
_u("MD-FED-03", "DOUYIN").update(dict(
    low30=Decimal("30.00"), act=Decimal("25.00"),
    store_cp=Decimal("2.00"), plat_cp=Decimal("1.00"), gift=Decimal("0.00"),
    alloc=Decimal("0.00"), flag=False, member=Decimal("23.00"),
    pd=0, protect_price=Decimal("0.00"),
))

# 设计判例11-16：吊牌价超类目价格带上限（FOD-05 msrp129>128、FED-05 msrp199>180），
#   三平台均仅 K8 违规且修正不可行（吊牌价非活动价可调）→ 退回商品中心
for plat, vals in {
    "TMALL": dict(low30=Decimal("110.00"), act=Decimal("100.00"), store_cp=Decimal("5.00"),
                  plat_cp=Decimal("8.00"), gift=Decimal("5.00"), alloc=Decimal("0.00"),
                  flag=False, member=Decimal("95.00"), pd=15, protect_price=Decimal("78.00")),
    "JD": dict(low30=Decimal("112.00"), act=Decimal("105.00"), store_cp=Decimal("5.00"),
               plat_cp=Decimal("8.00"), gift=Decimal("5.00"), alloc=Decimal("0.00"),
               flag=False, member=Decimal("100.00"), pd=15, protect_price=Decimal("80.00")),
    "DOUYIN": dict(low30=Decimal("115.00"), act=Decimal("110.00"), store_cp=Decimal("5.00"),
                   plat_cp=Decimal("8.00"), gift=Decimal("5.00"), alloc=Decimal("0.00"),
                   flag=False, member=Decimal("105.00"), pd=15, protect_price=Decimal("85.00")),
}.items():
    _u("MD-FOD-05", plat).update(vals)
for plat, vals in {
    "TMALL": dict(low30=Decimal("165.00"), act=Decimal("150.00"), store_cp=Decimal("10.00"),
                  plat_cp=Decimal("12.00"), gift=Decimal("8.00"), alloc=Decimal("0.00"),
                  flag=False, member=Decimal("145.00"), pd=30, protect_price=Decimal("115.00")),
    "JD": dict(low30=Decimal("170.00"), act=Decimal("155.00"), store_cp=Decimal("10.00"),
               plat_cp=Decimal("12.00"), gift=Decimal("8.00"), alloc=Decimal("0.00"),
               flag=False, member=Decimal("150.00"), pd=30, protect_price=Decimal("120.00")),
    "DOUYIN": dict(low30=Decimal("175.00"), act=Decimal("160.00"), store_cp=Decimal("10.00"),
                   plat_cp=Decimal("12.00"), gift=Decimal("8.00"), alloc=Decimal("0.00"),
                   flag=False, member=Decimal("155.00"), pd=30, protect_price=Decimal("125.00")),
}.items():
    _u("MD-FED-05", plat).update(vals)

# ============================================================
# 六、核验引擎：8 项口径判定 + 修正价求解
# ============================================================
def floor_price(cost, margin):
    """毛利底线价 = 成本价/(1-最低毛利率)，保持全精度 Decimal。"""
    return D(cost) / (D(1) - D(margin))


def margin_ratio(final, cost):
    return q6((D(final) - D(cost)) / D(final)) if D(final) > 0 else Decimal("0")


def verify_unit(u):
    """对单元做 8 项核验，返回派生字段与判定。"""
    plat = PLAT_BY_CODE[u["plat"]]
    cat = CAT_BY_CODE[u["cat"]]
    cap, _, _, sku_gate, _ = plat[2], plat[3], plat[4], plat[5], plat[6]
    band_lo, band_hi = cat[2], cat[3]
    msrp, cost, margin = u["msrp"], u["cost"], u["margin"]
    act, low30 = u["act"], u["low30"]
    store_cp, plat_cp, alloc, gift = u["store_cp"], u["plat_cp"], u["alloc"], u["gift"]
    member, pd, protect_price, flag = u["member"], u["pd"], u["protect_price"], u["flag"]

    coupons = q2(store_cp + plat_cp + alloc + gift)
    gate_price = q2(act - store_cp - plat_cp - gift)          # 满减前到手价（不含满减分摊）
    final = q2(act - coupons)                                  # 券后价
    disc = q6(act / msrp)                                      # 平台折扣率
    m_ratio = margin_ratio(final, cost)
    floor_p = floor_price(cost, margin)                        # 毛利底线价（全精度）

    # 8 项核验；na=True 的项判「不适用」且不计入 fails
    na = [False] * 8
    na[2] = not flag                    # 未参与跨店满减 → K3 不适用
    na[4] = final <= 0                  # 券后价非正 → K5 毛利底线不适用（K4 已判）
    na[6] = pd == 0                     # 价保天数=0 → K7 不适用
    k = [False] * 8
    gaps = [Decimal("0")] * 8
    k[0] = act <= low30
    gaps[0] = act - low30
    k[1] = act <= msrp * cap
    gaps[1] = act - msrp * cap
    k[2] = (not flag) or (gate_price >= sku_gate)
    gaps[2] = sku_gate - gate_price
    k[3] = final > 0
    gaps[3] = -final
    k[4] = (final > 0) and (final >= floor_p)
    gaps[4] = floor_p - final
    k[5] = member <= act
    gaps[5] = member - act
    k[6] = (pd == 0) or (final >= protect_price)
    gaps[6] = protect_price - final
    band_ok = (band_lo <= msrp <= band_hi) and (act >= band_lo)
    k[7] = band_ok
    gaps[7] = max(band_lo - msrp, msrp - band_hi, band_lo - act, Decimal("0"))

    fails = [i for i in range(8) if not na[i] and not k[i]]
    verdict = "通过" if not fails else "不通过"
    viol = [VIOL_NAMES[i] for i in fails]
    # 主要差额 = 各命中项差额最大者（元）
    gap = max([gaps[i] for i in fails] + [Decimal("0")])

    # ---- 修正价求解（仅对不通过单元）----
    act_new = None
    final_new = None
    margin_new = None
    disc_new = None
    gate_new = None
    feasible = False
    if fails:
        lower_terms = [floor_p + coupons, member, band_lo]
        if pd > 0:
            lower_terms.append(protect_price + coupons)
        if flag:
            lower_terms.append(sku_gate + store_cp + plat_cp + gift)
        lower_exact = max(lower_terms)
        cand = ceil2(lower_exact)
        upper = min(low30, msrp * cap)
        msrp_in_band = band_lo <= msrp <= band_hi
        feasible = msrp_in_band and cand <= upper and (cand - coupons) > 0
        if feasible:
            act_new = cand
            final_new = q2(act_new - coupons)
            margin_new = margin_ratio(final_new, cost)
            disc_new = q6(act_new / msrp)
            gate_new = q2(act_new - store_cp - plat_cp - gift)

    u.update(dict(
        cap=cap, order_T=plat[3], order_minus=plat[4], sku_gate=sku_gate,
        band_lo=band_lo, band_hi=band_hi,
        coupons=coupons, gate_price=gate_price, final=final,
        disc=disc, m_ratio=m_ratio, floor_p=floor_p,
        checks=k, na=na, gaps=gaps, fails=fails, verdict=verdict, viol=viol,
        gap=q2(gap), act_new=act_new, final_new=final_new,
        margin_new=margin_new, disc_new=disc_new, gate_new=gate_new,
        lower_exact=(lower_exact if fails else None), upper_exact=(upper if fails else None),
        feasible=feasible,
        status=("无需处理" if not fails else
                ("修正后重新提报" if feasible else "退回商品中心")),
        resubmit=("是" if (fails and feasible) else "否"),
    ))
    return u


for u in UNITS:
    verify_unit(u)

# ============================================================
# 七、多维聚合与断言
# ============================================================
def agg_units(us):
    return dict(
        units=len(us),
        pass_n=sum(1 for u in us if u["verdict"] == "通过"),
        fail_n=sum(1 for u in us if u["verdict"] == "不通过"),
        fix_n=sum(1 for u in us if u["status"] == "修正后重新提报"),
        ret_n=sum(1 for u in us if u["status"] == "退回商品中心"),
        act=q2(sum(u["act"] for u in us)),
        coupons=q2(sum(u["coupons"] for u in us)),
        final=q2(sum(u["final"] for u in us)),
        act_new=q2(sum(u["act_new"] for u in us if u["act_new"] is not None)),
    )


PLAT_AGG = {p: agg_units([u for u in UNITS if u["plat"] == p]) for p in PLAT_CODES}
CAT_AGG = {c: agg_units([u for u in UNITS if u["cat"] == c]) for c in CAT_CODES}
SKU_AGG = {s[0]: agg_units([u for u in UNITS if u["sku"] == s[0]]) for s in SKUS}
TOTAL_AGG = agg_units(UNITS)

CHECK_FAIL = [sum(1 for u in UNITS if i in u["fails"]) for i in range(8)]
CHECK_GAP = [q2(sum(u["gaps"][i] for u in UNITS if i in u["fails"])) for i in range(8)]
VIOL_CNT = CHECK_FAIL[:]   # 违规类型命中数与核验项失败数一一对应
VIOL_GAP = CHECK_GAP[:]    # 各核验项差额合计（元）

# ---- 设计判例断言 ----
def U(sku, plat):
    return _u(sku, plat)


cases = [
    # (sku, plat, 期望fails集合, 期望修正价或None, 期望status)
    ("MD-FML-01", "TMALL", {0}, Decimal("275.00"), "修正后重新提报"),
    ("MD-DIA-02", "JD", {2}, Decimal("111.00"), "修正后重新提报"),
    ("MD-FED-04", "TMALL", {1}, Decimal("125.00"), "修正后重新提报"),
    ("MD-WIP-01", "DOUYIN", {3}, None, "退回商品中心"),
    ("MD-DIA-01", "JD", {4}, Decimal("137.50"), "修正后重新提报"),
    ("MD-FED-04", "JD", {5}, Decimal("125.00"), "修正后重新提报"),
    ("MD-FOD-02", "DOUYIN", {6}, Decimal("56.00"), "修正后重新提报"),
    ("MD-FED-02", "DOUYIN", {7}, Decimal("25.00"), "修正后重新提报"),
    ("MD-FML-03", "TMALL", {0, 1}, Decimal("213.00"), "修正后重新提报"),
]
for sku, plat, exp_fails, exp_new, exp_status in cases:
    u = U(sku, plat)
    assert set(u["fails"]) == exp_fails, (sku, plat, u["fails"], exp_fails)
    assert u["status"] == exp_status, (sku, plat, u["status"], exp_status)
    if exp_new is not None:
        assert u["act_new"] == exp_new, (sku, plat, u["act_new"], exp_new)
        # 修正后必须全部通过
        f2 = u["final_new"]
        assert f2 > 0
        assert f2 >= u["floor_p"], (sku, plat, f2, u["floor_p"])
        assert u["gate_new"] >= u["sku_gate"] or not u["flag"]
        assert u["member"] <= u["act_new"]
        assert u["act_new"] <= u["low30"]
        assert u["act_new"] <= u["msrp"] * u["cap"]
        if u["pd"] > 0:
            assert f2 >= u["protect_price"]
        assert u["act_new"] >= u["band_lo"]

# 恰压线通过判例：全部应判通过
boundary_pass = [
    ("MD-CAR-02", "DOUYIN"), ("MD-FOD-01", "DOUYIN"), ("MD-WIP-01", "TMALL"),
    ("MD-CAR-03", "JD"), ("MD-FML-02", "TMALL"), ("MD-FOD-06", "JD"),
    ("MD-FED-03", "DOUYIN"),
]
for sku, plat in boundary_pass:
    u = U(sku, plat)
    assert u["verdict"] == "通过", (sku, plat, u["fails"], u["viol"])

# 价格带上限违规 SKU（吊牌价超类目价格带上限）：FOD-05/FOOD band_hi=128, FED-05/FEED band_hi=180
for sku in ("MD-FOD-05", "MD-FED-05"):
    for plat in PLAT_CODES:
        u = U(sku, plat)
        assert u["verdict"] == "不通过" and u["fails"] == [7], (sku, plat, u["fails"])
        assert u["status"] == "退回商品中心"

# 结构断言
assert TOTAL_AGG["units"] == N_UNIT == 108
for p in PLAT_CODES:
    assert PLAT_AGG[p]["units"] == N_SKU == 36
for c in CAT_CODES:
    assert CAT_AGG[c]["units"] == N_UNIT // len(CATS) == 18
assert sum(PLAT_AGG[p]["units"] for p in PLAT_CODES) == N_UNIT
assert sum(CAT_AGG[c]["units"] for c in CAT_CODES) == N_UNIT
assert sum(SKU_AGG[s]["units"] for s in SKU_AGG) == N_UNIT
# 计数闭合：通过+不通过=总数；修正+退回=不通过数
assert TOTAL_AGG["pass_n"] + TOTAL_AGG["fail_n"] == N_UNIT
assert TOTAL_AGG["fix_n"] + TOTAL_AGG["ret_n"] == TOTAL_AGG["fail_n"]
for d in (PLAT_AGG, CAT_AGG, SKU_AGG):
    for a in d.values():
        assert a["pass_n"] + a["fail_n"] == a["units"]
        assert a["fix_n"] + a["ret_n"] == a["fail_n"]
# 金额勾稽：申报活动价=各平台合计=各类目合计=各SKU合计
assert q2(sum(PLAT_AGG[p]["act"] for p in PLAT_CODES)) == TOTAL_AGG["act"]
assert q2(sum(CAT_AGG[c]["act"] for c in CAT_CODES)) == TOTAL_AGG["act"]
assert q2(sum(SKU_AGG[s]["act"] for s in SKU_AGG)) == TOTAL_AGG["act"]
assert q2(sum(PLAT_AGG[p]["final"] for p in PLAT_CODES)) == TOTAL_AGG["final"]
assert q2(sum(CAT_AGG[c]["final"] for c in CAT_CODES)) == TOTAL_AGG["final"]
assert q2(sum(SKU_AGG[s]["final"] for s in SKU_AGG)) == TOTAL_AGG["final"]
# 券后价 = 活动价 - 优惠合计（逐单元）
for u in UNITS:
    assert u["final"] == q2(u["act"] - u["coupons"])
    if u["act_new"] is not None:
        assert u["final_new"] == q2(u["act_new"] - u["coupons"])
# 修正单元复核：全部通过（重算 8 项）
for u in UNITS:
    if u["act_new"] is None:
        continue
    old_act, old_final = u["act"], u["final"]
    u["act"], u["final"] = u["act_new"], u["final_new"]
    verify_unit(u)
    assert u["verdict"] == "通过", (u["sku"], u["plat"], u["viol"])
    u["act"], u["final"] = old_act, old_final
    verify_unit(u)   # 恢复原判定

print("units:", N_UNIT, "| pass:", TOTAL_AGG["pass_n"], "| fail:", TOTAL_AGG["fail_n"],
      "| fix:", TOTAL_AGG["fix_n"], "| ret:", TOTAL_AGG["ret_n"])
print("check fails:", dict(zip(CHECK_NAMES, CHECK_FAIL)))
print("viol counts:", dict(zip(VIOL_NAMES, VIOL_CNT)))
print("total act:", TOTAL_AGG["act"], "| coupons:", TOTAL_AGG["coupons"],
      "| final:", TOTAL_AGG["final"], "| act_new:", TOTAL_AGG["act_new"])

# ============================================================
# 八、附件01 双12活动价格核验任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验任务"
task_rows = [
    ["核验对象", f"{CAMPAIGN}报名商品：{N_SKU}个SKU × {N_PLAT}个平台（天猫/京东/抖音）= {N_UNIT}个SKU×平台核验单元", "核验基准日", CHECK_BASE.isoformat()],
    ["报名批次", f"{ENTITY} {CAMPAIGN} 大促活动报名（{ACT_START.isoformat()}~{ACT_END.isoformat()}）", "申报截止", SUBMIT_DEADLINE.isoformat()],
    ["近30天成交价窗口", f"{LOW30_START.isoformat()} 至 {LOW30_END.isoformat()}（核验基准日前30天）", "活动周期", f"{ACT_START.isoformat()} 至 {ACT_END.isoformat()}"],
    ["核验口径", "8项价格门槛口径：近30天最低价/平台折扣率/跨店满减门槛/券后价为正/毛利底线/会员价/价保倒挂/类目价格带", "金额精度", "Decimal+ROUND_HALF_UP保留2位；比例保留6位小数"],
    ["责任部门", "商品中心价格管理组牵头，平台运营与财务共享中心复核", "复核节点", "运营初核→价格管理复核→商品中心终审→修正价回填重新提报"],
    ["交付要求", "逐SKU×平台核验表、违规类型与影响分析、修正价格与重新提报清单、勾稽校验", "边界口径", "恰压线按「≤阈值判通过」闭区间处理"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 72, 14, 40],
            title=f"{ENTITY} · 附件01 {CAMPAIGN}活动价格门槛核验任务总账",
            notes=["口径：本附件只提供核验范围与任务安排；平台规则见附件02，申报数据见附件03，成本毛利底线见附件04，价保与判定规范见附件05。"])
ws2 = wb.create_sheet("核验范围")
scope_rows = []
for p in PLATFORMS:
    scope_rows.append([p[1], p[0], "大促活动平台", f"{N_SKU}个SKU全部报名，合计{N_SKU}个核验单元"])
for c in CATS:
    scope_rows.append([c[1], c[0], "商品类目", f"6个SKU，合计{6 * N_PLAT}个核验单元"])
scope_rows.append(["合计", "—", "全部范围", f"{N_SKU}个SKU × {N_PLAT}个平台 = {N_UNIT}个核验单元"])
write_table(ws2, 1, ["平台/类目", "编码", "角色", "核验单元数"], scope_rows,
            widths=[16, 16, 14, 30], bold_last=True,
            title=f"{ENTITY} · 附件01 核验范围（{N_SKU}个SKU × {N_PLAT}个平台）",
            notes=["口径：每个SKU在三个平台分别申报活动价与优惠信息，按SKU×平台形成独立核验单元。"])
wb.save(os.path.join(ATT, "附件01_双12活动价格核验任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 平台价格规则与类目价格带规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "平台规则"
plat_rows = []
for p in PLATFORMS:
    plat_rows.append([
        p[1], p[0],
        f"申报活动价 ≤ 吊牌价 × {p[2]}（即不高于吊牌价{int(p[2] * 100)}%）",
        f"每满{p[3]}元减{p[4]}元",
        f"{p[5].quantize(Decimal('0.01'))}元",
        "店铺券+平台券+满减分摊+赠品折算全部计入券后价，券后价=活动价-四项优惠合计",
        f"价保默认{p[6]}天（SKU可单独申报价保天数）",
    ])
write_table(ws, 1,
            ["平台", "平台编码", "折扣率上限口径", "跨店满减订单规则", "单品门槛价",
             "券叠加口径", "价保默认口径"], plat_rows,
            widths=[8, 10, 40, 22, 12, 52, 26],
            title=f"{ENTITY} · 附件02 三平台活动价格规则",
            notes=["口径：单品门槛价=参与跨店满减SKU的「满减前到手价」（活动价-店铺券-平台券-赠品折算，不含满减分摊）下限；低于门槛价的SKU不得按申报满减分摊参与，判跨店满减门槛未达标。"])
ws2 = wb.create_sheet("类目价格带")
cat_rows = []
for c in CATS:
    cat_rows.append([c[1], c[0], c[2], c[3],
                     "吊牌价须落在价格带内，且申报活动价不得低于价格带下限"])
write_table(ws2, 1, ["类目", "类目编码", "价格带下限元", "价格带上限元", "适用口径"], cat_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT}, widths=[14, 16, 14, 14, 60],
            title=f"{ENTITY} · 附件02 六大类目价格带",
            notes=["口径：价格带按吊牌价（全渠道统一标价）治理；活动价低于下限判类目价格带违规（低价引流风险），吊牌价超出上下限同判违规。"])
ws3 = wb.create_sheet("通用核验口径")
rule_rows = [
    ["K1 近30天最低价", "申报活动价 ≤ 近30天最低成交价；差额=活动价-近30天最低价，>0判违规"],
    ["K2 平台折扣率", "申报活动价 ≤ 吊牌价×平台折扣率上限；差额=活动价-吊牌价×上限，>0判违规"],
    ["K3 跨店满减门槛", "满减参与=是时，满减前到手价（活动价-店铺券-平台券-赠品折算）≥单品门槛价；差额=门槛价-到手价，>0判违规"],
    ["K4 券后价为正", "券后价=活动价-店铺券-平台券-满减分摊-赠品折算；券后价≤0判违规"],
    ["K5 毛利底线", "券后价≥成本价÷(1-最低毛利率)；券后价≤0时本项不适用（由K4判定）；缺口=毛利底线价-券后价"],
    ["K6 会员价", "会员价≤申报活动价；差额=会员价-活动价，>0判违规"],
    ["K7 价保倒挂", "价保天数>0时，券后价≥价保保护价；差额=价保保护价-券后价，>0判倒挂"],
    ["K8 类目价格带", "价格带下限≤吊牌价≤价格带上限 且 申报活动价≥价格带下限；任一不满足判违规"],
    ["券后价口径", "券后价=活动价-店铺券-平台券-满减分摊-赠品折算，ROUND_HALF_UP保留2位"],
    ["毛利率口径", "毛利率=(券后价-成本价)÷券后价，保留6位小数；券后价≤0时按0处理"],
    ["恰压线口径", "各项判定均为闭区间：恰等于阈值判通过（如活动价=近30天最低价、券后价=毛利底线价）"],
    ["修正价口径", "修正活动价=满足全部8项口径的最小可行价：下限=max(毛利底线价+优惠合计, 价保保护价+优惠合计, 单品门槛价+店铺券+平台券+赠品折算, 会员价, 价格带下限) 向上取0.01；上限=min(近30天最低价, 吊牌价×折扣率上限)；下限>上限或吊牌价出价格带判修正不可行"],
]
write_table(ws3, 1, ["核验项/口径", "判定标准与计算口径"], rule_rows,
            widths=[18, 120],
            title=f"{ENTITY} · 附件02 8项价格门槛核验口径与修正价规则",
            notes=["口径：8项核验中K3/K5/K7在「未参与满减/券后价非正/价保天数=0」时判不适用；综合判定=8项全部通过（不适用视同通过）。"])
wb.save(os.path.join(ATT, "附件02_平台价格规则与类目价格带规范.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 双12报名SKU×平台价格申报台账（108行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申报明细"
rows = []
for u in UNITS:
    rows.append([
        u["sku"], u["sku_name"], u["spec"], u["cat"], u["plat"], u["plat_name"],
        u["msrp"], u["daily"], u["low30"], u["act"],
        u["store_cp"], u["plat_cp"], u["alloc"], u["gift"], u["member"],
        u["pd"], u["protect_price"], "是" if u["flag"] else "否",
    ])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "规格", "类目编码", "平台编码", "平台名称",
             "吊牌价元", "日常价元", "近30天最低成交价元", "申报活动价元",
             "店铺券元", "平台券元", "满减分摊元", "赠品折算元", "会员价元",
             "价保天数", "价保保护价元", "满减参与"], rows,
            fmts={7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
                  12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT,
                  16: INT_FMT, 17: NUM2_FMT},
            widths=[13, 24, 14, 14, 10, 8, 10, 10, 16, 14, 10, 10, 11, 11, 10, 9, 13, 9],
            title=f"{ENTITY} · 附件03 {CAMPAIGN}报名SKU×平台价格申报台账（{N_UNIT}个核验单元）",
            notes=["口径：本表为申报输入事实，不含核验结论；近30天最低成交价取2026-11-10至2026-11-24窗口最低成交价；满减分摊为该SKU按订单份额分摊的跨店满减金额；赠品折算为随赠赠品按结算价折算的优惠额；价保保护价为该SKU申报的价保底价。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码/名称/规格", "商品中心标准SKU档案，36个SKU分属6个类目"],
    ["类目编码", "与附件02类目价格带、附件04成本毛利底线台账一致"],
    ["平台编码/名称", "天猫TMALL、京东JD、抖音DOUYIN，规则见附件02"],
    ["吊牌价", "全渠道统一标价（元），参与折扣率与类目价格带核验"],
    ["日常价", "近30天日常销售价（元），参考口径"],
    ["近30天最低成交价", "2026-11-10至2026-11-24窗口内该SKU该平台最低成交价（元）"],
    ["申报活动价", "本次双12申报的活动售价（元），K1/K2/K3/K8核验对象"],
    ["店铺券/平台券", "申报的店铺券与平台券面额（元，固定金额口径）"],
    ["满减分摊", "该SKU按订单份额分摊的跨店满减金额（元）；未参与满减为0"],
    ["赠品折算", "随赠赠品按结算价折算的优惠额（元）"],
    ["会员价", "该平台会员到手价（元），须不高于申报活动价"],
    ["价保天数/价保保护价", "SKU申报的价保时长（天）与价保底价（元）；天数=0表示不参与价保"],
    ["满减参与", "是否按申报参与跨店满减（是/否）；为「是」时满减前到手价须≥单品门槛价"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件03 申报台账字段口径")
wb.save(os.path.join(ATT, "附件03_双12报名SKU平台价格申报台账.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 商品成本与毛利底线台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU成本毛利底线"
rows = []
for s in SKUS:
    rows.append([s[0], s[1], s[2], CAT_BY_CODE[s[3]][1], s[6], s[7]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "规格", "类目", "成本价元", "最低毛利率"], rows,
            fmts={5: NUM2_FMT, 6: RATIO6_FMT}, widths=[13, 24, 14, 12, 11, 12],
            title=f"{ENTITY} · 附件04 {N_SKU}个SKU成本价与最低毛利率",
            notes=["口径：成本价为加权进货成本（元）；最低毛利率为该SKU参与双12活动的毛利底线；毛利底线价=成本价÷(1-最低毛利率)，由核验方计算；毛利率=(券后价-成本价)÷券后价。"])
ws2 = wb.create_sheet("口径说明")
note_rows = [
    ["成本价口径", "按该SKU近90天加权平均进货成本（元，含关税与干支线费用分摊）"],
    ["最低毛利率口径", "该SKU参与平台大促的毛利底线，按品类与货盘分层设定（14%~30%）"],
    ["毛利底线价", "使毛利率恰=最低毛利率的券后价下限=成本价÷(1-最低毛利率)，核验时全精度计算"],
    ["券后价口径", "券后价=活动价-店铺券-平台券-满减分摊-赠品折算，与附件02口径一致"],
    ["适用范围", "36个SKU在天猫/京东/抖音三个平台共用同一成本价与最低毛利率"],
]
write_table(ws2, 1, ["项目", "口径说明"], note_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 成本与毛利底线口径说明")
wb.save(os.path.join(ATT, "附件04_商品成本与毛利底线台账.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 价保规则与违规判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价保规则"
pd_rows = []
for p in PLATFORMS:
    pd_rows.append([p[1], p[0], f"默认{p[6]}天", "SKU可在申报时单独设定价保天数（0/15/30天）",
                    "价保保护价=SKU申报的价保底价；活动期券后价低于保护价即构成价保倒挂"])
write_table(ws, 1, ["平台", "平台编码", "默认价保天数", "价保天数档位", "价保倒挂判定口径"], pd_rows,
            widths=[8, 10, 14, 44, 56],
            title=f"{ENTITY} · 附件05 三平台价保规则",
            notes=["口径：价保期内买家可申请退差价；活动价保规则要求券后价不得低于价保保护价，否则判价保倒挂，需调整活动价或价保保护价。"])
ws2 = wb.create_sheet("违规类型与判定标准")
viol_rows = []
for i, name in enumerate(VIOL_NAMES):
    viol_rows.append([f"K{i + 1}", CHECK_NAMES[i], name, "详见附件02通用核验口径"])
write_table(ws2, 1, ["核验项", "核验维度", "违规类型", "判定标准位置"], viol_rows,
            widths=[8, 16, 30, 30],
            title=f"{ENTITY} · 附件05 8项核验与违规类型对照",
            notes=["口径：单元可同时命中多项违规；综合判定=任一适用项不通过即判不通过；不适用项不计入判定。"])
ws3 = wb.create_sheet("修正与重新提报规则")
fix_rows = [
    ["修正价算法", "修正活动价=满足全部8项口径的最小可行价，下限=max(毛利底线价+优惠合计, 价保保护价+优惠合计[价保天数>0], 单品门槛价+店铺券+平台券+赠品折算[参与满减], 会员价, 类目价格带下限) 向上取0.01；上限=min(近30天最低价, 吊牌价×折扣率上限)"],
    ["可行性判定", "下限≤上限且吊牌价在类目价格带内 → 修正可行，按修正活动价重新提报；否则修正不可行"],
    ["重新提报清单", "全部判不通过且修正可行的单元，携带修正活动价重新提报；其余优惠项（券/满减/赠品/会员价/价保）保持不变"],
    ["退回处理", "修正不可行单元退回商品中心：调整成本核算、券力度、会员价策略或类目价格带归属后重新申报"],
    ["复核要求", "修正后单元须复核8项口径全部通过（含恰压线判定），并在勾稽校验中确认各层合计闭合"],
]
write_table(ws3, 1, ["规则", "内容"], fix_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件05 修正价格与重新提报规则")
wb.save(os.path.join(ATT, "附件05_价保规则与违规判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十三、交付物：双12活动价格门槛核验底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_ov = wb.active
ws_ov.title = "核验结论总览"
ws_dt = wb.create_sheet("SKU平台核验明细")
ws_pl = wb.create_sheet("平台维度核验")
ws_dm = wb.create_sheet("类目与SKU维度核验")
ws_vl = wb.create_sheet("违规类型与影响分析")
ws_fx = wb.create_sheet("修正价格与重新提报清单")
ws_cl = wb.create_sheet("勾稽校验")
ws_rp = wb.create_sheet("价格核验报告与建议")

DT = "'SKU平台核验明细'"
PL = "'平台维度核验'"
DM = "'类目与SKU维度核验'"
VL = "'违规类型与影响分析'"
FX = "'修正价格与重新提报清单'"
CL = "'勾稽校验'"

D_FIRST, D_LAST = 4, 4 + N_UNIT - 1                    # 4..111
P_FIRST, P_LAST = 4, 4 + N_PLAT - 1                    # 4..6，合计7
C_FIRST, C_LAST = 4, 4 + len(CATS) - 1                 # 类目 4..9，合计10
K_FIRST, K_LAST = 16, 16 + N_SKU - 1                   # SKU表 16..51，合计52
V_FIRST, V_LAST = 4, 4 + len(VIOL_NAMES) - 1           # 违规 4..11，合计12
FAILED = [u for u in UNITS if u["verdict"] == "不通过"]
F_FIRST, F_LAST = 4, 4 + len(FAILED) - 1
CL_FIRST, CL_LAST = 4, 4 + 8 - 1                       # 勾稽 4..11
RD = lambda col: f"{DT}!${col}${D_FIRST}:${col}${D_LAST}"
RP = lambda col: f"{PL}!${col}${P_FIRST}:${col}${P_LAST}"
RC = lambda col: f"{DM}!${col}${C_FIRST}:${col}${C_LAST}"
RK = lambda col: f"{DM}!${col}${K_FIRST}:${col}${K_LAST}"
RV = lambda col: f"{VL}!${col}${V_FIRST}:${col}${V_LAST}"
RF = lambda col: f"{FX}!${col}${F_FIRST}:${col}${F_LAST}"
RCL = lambda col: f"{CL}!${col}${CL_FIRST}:${col}${CL_LAST}"

CHECK_COLS = ["AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ"]


def check_txt(u, j):
    return NA_TXT if u["na"][j] else (PASS_TXT if u["checks"][j] else FAIL_TXT)


def top_viol_of(us):
    """us 内命中数最多的违规类型；并列取序号小者。"""
    cnt = [0] * 8
    for u in us:
        for j in u["fails"]:
            cnt[j] += 1
    if max(cnt) == 0:
        return "—"
    return VIOL_NAMES[cnt.index(max(cnt))]


# ---- Sheet2 SKU平台核验明细（108行 × 44列）----
det_head = ["SKU编码", "SKU名称", "类目编码", "类目名称", "平台编码", "平台名称",
            "吊牌价元", "日常价元", "近30天最低成交价元", "申报活动价元",
            "店铺券元", "平台券元", "满减分摊元", "赠品折算元", "会员价元",
            "价保天数", "价保保护价元", "满减参与",
            "券后价元", "优惠合计元", "平台折扣率", "成本价元", "最低毛利率", "毛利率",
            "类目价格带下限元", "类目价格带上限元", "单品门槛价元", "折扣率上限",
            "K1近30天最低价", "K2平台折扣率", "K3跨店满减门槛", "K4券后价为正",
            "K5毛利底线", "K6会员价", "K7价保倒挂", "K8类目价格带",
            "综合判定", "违规类型", "主要差额元", "修正价下限元",
            "修正活动价元", "修正后券后价元", "重新提报", "核验处置"]
for ccol, h in enumerate(det_head, 1):
    put(ws_dt, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dt.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}活动价格门槛逐SKU×平台核验明细（{N_UNIT}个核验单元）").font = TITLE_FONT
ws_dt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ws_dt.row_dimensions[3].height = 42

DET_FMTS = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: INT_FMT,
            17: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: RATIO6_FMT,
            22: NUM2_FMT, 23: RATIO6_FMT, 24: RATIO6_FMT, 25: NUM2_FMT,
            26: NUM2_FMT, 27: NUM2_FMT, 28: RATIO6_FMT, 39: NUM2_FMT,
            40: NUM2_FMT, 41: NUM2_FMT, 42: NUM2_FMT}

for i, u in enumerate(UNITS, D_FIRST):
    cat_name = CAT_BY_CODE[u["cat"]][1]
    # 违规类型拼接公式（IF逐项前缀「、」，末尾用LEFT去掉）
    vparts = "&".join(
        f'IF({cc}{i}="不通过","{VIOL_NAMES[j]}、","")'
        for j, cc in enumerate(CHECK_COLS))
    f_viol = f'=IF(AK{i}="通过","—",LEFT({vparts},LEN({vparts})-1))'
    cache_viol = "—" if u["verdict"] == "通过" else "、".join(u["viol"])
    # 主要差额 = 8项差额最大者
    f_gap = (f"=MAX("
             f'IF(AC{i}="不通过",J{i}-I{i},0),'
             f'IF(AD{i}="不通过",J{i}-G{i}*AB{i},0),'
             f'IF(AE{i}="不通过",AA{i}-(J{i}-K{i}-L{i}-N{i}),0),'
             f'IF(AF{i}="不通过",0-S{i},0),'
             f'IF(AG{i}="不通过",V{i}/(1-W{i})-S{i},0),'
             f'IF(AH{i}="不通过",O{i}-J{i},0),'
             f'IF(AI{i}="不通过",Q{i}-S{i},0),'
             f'IF(AJ{i}="不通过",MAX(Y{i}-G{i},G{i}-Z{i},Y{i}-J{i},0),0))')
    # 修正价下限 = max(毛利底线价+优惠, 价保保护价+优惠[价保>0], 单品门槛价+店铺券+平台券+赠品[参与满减], 会员价, 价格带下限)
    f_lower = (f'=IF(AK{i}="通过","—",MAX(V{i}/(1-W{i})+T{i},'
               f'IF(P{i}>0,Q{i}+T{i},0),'
               f'IF(R{i}="是",AA{i}+K{i}+L{i}+N{i},0),'
               f'O{i},Y{i}))')
    cache_lower = "—" if u["verdict"] == "通过" else float(u["lower_exact"])
    # 修正活动价：可行时=下限向上取0.01的最小价（值由核验引擎以Decimal精确求出后嵌入）
    if u["feasible"]:
        feas_f = (f'AND(G{i}>=Y{i},G{i}<=Z{i},'
                  f'ROUNDUP(AN{i}-0.000001,2)<=MIN(I{i},G{i}*AB{i}))')
        f_new = (f'=IF(AK{i}="通过","—",IF({feas_f},'
                 f'{float(u["act_new"]):.2f},"—"))')
        cache_new = float(u["act_new"])
    else:
        f_new = "—"
        cache_new = "—"
    f_final_new = f'=IF(AO{i}="—","—",AO{i}-T{i})'
    cache_final_new = "—" if u["final_new"] is None else float(u["final_new"])
    vals = [
        u["sku"], u["sku_name"], u["cat"], cat_name, u["plat"], u["plat_name"],
        u["msrp"], u["daily"], u["low30"], u["act"],
        u["store_cp"], u["plat_cp"], u["alloc"], u["gift"], u["member"],
        u["pd"], u["protect_price"], "是" if u["flag"] else "否",
        (f"=ROUND(J{i}-K{i}-L{i}-M{i}-N{i},2)", u["final"]),
        (f"=J{i}-S{i}", u["coupons"]),
        (f"=IF(G{i}>0,ROUND(J{i}/G{i},6),0)", u["disc"]),
        u["cost"], u["margin"],
        (f"=IF(S{i}>0,ROUND((S{i}-V{i})/S{i},6),0)", u["m_ratio"]),
        u["band_lo"], u["band_hi"], u["sku_gate"], u["cap"],
        (f'=IF(J{i}<=I{i},"通过","不通过")', check_txt(u, 0)),
        (f'=IF(J{i}<=G{i}*AB{i},"通过","不通过")', check_txt(u, 1)),
        (f'=IF(R{i}="否","不适用",IF(J{i}-K{i}-L{i}-N{i}>=AA{i},"通过","不通过"))',
         check_txt(u, 2)),
        (f'=IF(S{i}>0,"通过","不通过")', check_txt(u, 3)),
        (f'=IF(S{i}<=0,"不适用",IF(X{i}>=W{i},"通过","不通过"))', check_txt(u, 4)),
        (f'=IF(O{i}<=J{i},"通过","不通过")', check_txt(u, 5)),
        (f'=IF(P{i}=0,"不适用",IF(S{i}>=Q{i},"通过","不通过"))', check_txt(u, 6)),
        (f'=IF(AND(G{i}>=Y{i},G{i}<=Z{i},J{i}>=Y{i}),"通过","不通过")',
         check_txt(u, 7)),
        (f'=IF(COUNTIF(AC{i}:AJ{i},"不通过")=0,"通过","不通过")', u["verdict"]),
        (f_viol, cache_viol),
        (f_gap, u["gap"]),
        (f_lower, cache_lower),
        (f_new, cache_new) if u["feasible"] else "—",
        (f_final_new, cache_final_new),
        (f'=IF(AND(AK{i}="不通过",AO{i}<>"—"),"是","否")', u["resubmit"]),
        (f'=IF(AK{i}="通过","无需处理",IF(AQ{i}="是","修正后重新提报","退回商品中心"))',
         u["status"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_dt, i, col, val, fmt=DET_FMTS.get(col))
autowidth(ws_dt, [11, 22, 13, 11, 9, 8, 10, 10, 15, 12, 10, 10, 10, 10, 10,
                   8, 12, 9, 10, 11, 10, 10, 9, 10, 10, 12, 12, 10, 9,
                   12, 13, 12, 11, 9, 11, 12, 9, 40, 10, 12, 12, 10, 13])
wrap_all(ws_dt)
print("detail sheet done")

# ---- Sheet3 平台维度核验 ----
pl_head = ["平台编码", "平台名称", "核验单元数", "通过单元数", "不通过单元数",
           "修正后重新提报数", "退回商品中心数", "通过率", "申报活动价合计元",
           "优惠合计元", "券后价合计元", "折扣率上限", "跨店满减订单门槛元",
           "单品门槛价元", "主要违规类型"]
for ccol, h in enumerate(pl_head, 1):
    put(ws_pl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pl.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}平台维度价格核验分析（{N_PLAT}个平台）").font = TITLE_FONT
ws_pl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pl_head))
ws_pl.row_dimensions[3].height = 30
for ri, p in enumerate(PLATFORMS, P_FIRST):
    code = p[0]
    a = PLAT_AGG[code]
    vals = [
        code, p[1],
        (f"=COUNTIF({RD('E')},A{ri})", a["units"]),
        (f'=COUNTIFS({RD("E")},A{ri},{RD("AK")},"通过")', a["pass_n"]),
        (f'=COUNTIFS({RD("E")},A{ri},{RD("AK")},"不通过")', a["fail_n"]),
        (f'=COUNTIFS({RD("E")},A{ri},{RD("AQ")},"是")', a["fix_n"]),
        (f'=COUNTIFS({RD("E")},A{ri},{RD("AR")},"退回商品中心")', a["ret_n"]),
        (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)", pct6_ratio(a["pass_n"], a["units"])),
        (f"=SUMIFS({RD('J')},{RD('E')},A{ri})", a["act"]),
        (f"=SUMIFS({RD('T')},{RD('E')},A{ri})", a["coupons"]),
        (f"=SUMIFS({RD('S')},{RD('E')},A{ri})", a["final"]),
        p[2], p[3], p[5],
        top_viol_of([u for u in UNITS if u["plat"] == code]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: RATIO6_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: RATIO6_FMT,
            13: NUM2_FMT, 14: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pl, ri, col, val, fmt=fmts.get(col))
plr = P_LAST + 1
pl_total_vals = [
    "合计", "—",
    (f"=COUNTA({RD('A')})", TOTAL_AGG["units"]),
    (f'=COUNTIF({RD("AK")},"通过")', TOTAL_AGG["pass_n"]),
    (f'=COUNTIF({RD("AK")},"不通过")', TOTAL_AGG["fail_n"]),
    (f'=COUNTIF({RD("AQ")},"是")', TOTAL_AGG["fix_n"]),
    (f'=COUNTIF({RD("AR")},"退回商品中心")', TOTAL_AGG["ret_n"]),
    (f"=IF(C{plr}>0,ROUND(D{plr}/C{plr},6),0)",
     pct6_ratio(TOTAL_AGG["pass_n"], TOTAL_AGG["units"])),
    (f"=SUM({RD('J')})", TOTAL_AGG["act"]),
    (f"=SUM({RD('T')})", TOTAL_AGG["coupons"]),
    (f"=SUM({RD('S')})", TOTAL_AGG["final"]),
    "—", "—", "—", top_viol_of(UNITS),
]
for col, val in enumerate(pl_total_vals, 1):
    fmt = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: RATIO6_FMT,
           9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT}.get(col)
    put(ws_pl, plr, col, val, fmt=fmt, bold=True)
autowidth(ws_pl, [10, 8, 10, 10, 11, 14, 13, 9, 14, 11, 12, 10, 16, 11, 24])
wrap_all(ws_pl)
print("platform sheet done")

# ---- Sheet4 类目与SKU维度核验（上：6类目；下：36SKU）----
cat_head = ["类目编码", "类目名称", "价格带下限元", "价格带上限元", "核验单元数",
            "不通过单元数", "价格带违规单元数", "申报活动价合计元", "优惠合计元",
            "券后价合计元", "修正后重新提报数", "退回商品中心数", "通过率", "主要违规类型"]
ws_dm.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}类目价格带核验分析（{len(CATS)}个类目）").font = TITLE_FONT
ws_dm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ccol, h in enumerate(cat_head, 1):
    put(ws_dm, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dm.row_dimensions[3].height = 32
for ri, c in enumerate(CATS, C_FIRST):
    code = c[0]
    a = CAT_AGG[code]
    band_fail = sum(1 for u in UNITS if u["cat"] == code and 7 in u["fails"])
    vals = [
        code, c[1], c[2], c[3],
        (f"=COUNTIFS({RD('C')},A{ri})", a["units"]),
        (f'=COUNTIFS({RD("C")},A{ri},{RD("AK")},"不通过")', a["fail_n"]),
        (f'=COUNTIFS({RD("C")},A{ri},{RD("AJ")},"不通过")', band_fail),
        (f"=SUMIFS({RD('J')},{RD('C')},A{ri})", a["act"]),
        (f"=SUMIFS({RD('T')},{RD('C')},A{ri})", a["coupons"]),
        (f"=SUMIFS({RD('S')},{RD('C')},A{ri})", a["final"]),
        (f'=COUNTIFS({RD("C")},A{ri},{RD("AQ")},"是")', a["fix_n"]),
        (f'=COUNTIFS({RD("C")},A{ri},{RD("AR")},"退回商品中心")', a["ret_n"]),
        (f"=IF(E{ri}>0,ROUND((E{ri}-F{ri})/E{ri},6),0)",
         pct6_ratio(a["pass_n"], a["units"])),
        top_viol_of([u for u in UNITS if u["cat"] == code]),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_dm, ri, col, val, fmt=fmts.get(col))
cr = C_LAST + 1
cat_total_vals = [
    "合计", "—", "—", "—",
    (f"=SUM(E{C_FIRST}:E{C_LAST})", TOTAL_AGG["units"]),
    (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_AGG["fail_n"]),
    (f"=SUM(G{C_FIRST}:G{C_LAST})",
     sum(1 for u in UNITS if 7 in u["fails"])),
    (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_AGG["act"]),
    (f"=SUM(I{C_FIRST}:I{C_LAST})", TOTAL_AGG["coupons"]),
    (f"=SUM(J{C_FIRST}:J{C_LAST})", TOTAL_AGG["final"]),
    (f"=SUM(K{C_FIRST}:K{C_LAST})", TOTAL_AGG["fix_n"]),
    (f"=SUM(L{C_FIRST}:L{C_LAST})", TOTAL_AGG["ret_n"]),
    (f"=IF(E{cr}>0,ROUND((E{cr}-F{cr})/E{cr},6),0)",
     pct6_ratio(TOTAL_AGG["pass_n"], TOTAL_AGG["units"])),
    top_viol_of(UNITS),
]
for col, val in enumerate(cat_total_vals, 1):
    fmt = {3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT,
           9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: RATIO6_FMT}.get(col)
    put(ws_dm, cr, col, val, fmt=fmt, bold=True)

# SKU 维度表（同 sheet 下半部）
sku_head = ["SKU编码", "SKU名称", "类目编码", "核验单元数", "通过单元数",
            "不通过单元数", "修正后重新提报数", "退回商品中心数",
            "申报活动价合计元", "优惠合计元", "券后价合计元"]
ws_dm.cell(row=13, column=1,
           value=f"{ENTITY} · {CAMPAIGN}SKU维度核验汇总（{N_SKU}个SKU × {N_PLAT}个平台）").font = TITLE_FONT
ws_dm.merge_cells(start_row=13, start_column=1, end_row=13, end_column=len(sku_head))
for ccol, h in enumerate(sku_head, 1):
    put(ws_dm, 15, ccol, h, bold=True, fill=HDR_FILL)
ws_dm.row_dimensions[15].height = 30
for ri, s in enumerate(SKUS, K_FIRST):
    code = s[0]
    a = SKU_AGG[code]
    vals = [
        code, s[1], s[3],
        (f"=COUNTIFS({RD('A')},A{ri})", a["units"]),
        (f'=COUNTIFS({RD("A")},A{ri},{RD("AK")},"通过")', a["pass_n"]),
        (f'=COUNTIFS({RD("A")},A{ri},{RD("AK")},"不通过")', a["fail_n"]),
        (f'=COUNTIFS({RD("A")},A{ri},{RD("AQ")},"是")', a["fix_n"]),
        (f'=COUNTIFS({RD("A")},A{ri},{RD("AR")},"退回商品中心")', a["ret_n"]),
        (f"=SUMIFS({RD('J')},{RD('A')},A{ri})", a["act"]),
        (f"=SUMIFS({RD('T')},{RD('A')},A{ri})", a["coupons"]),
        (f"=SUMIFS({RD('S')},{RD('A')},A{ri})", a["final"]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_dm, ri, col, val, fmt=fmts.get(col))
kr = K_LAST + 1
sku_total_vals = [
    "合计", "—", "—",
    (f"=SUM(D{K_FIRST}:D{K_LAST})", TOTAL_AGG["units"]),
    (f"=SUM(E{K_FIRST}:E{K_LAST})", TOTAL_AGG["pass_n"]),
    (f"=SUM(F{K_FIRST}:F{K_LAST})", TOTAL_AGG["fail_n"]),
    (f"=SUM(G{K_FIRST}:G{K_LAST})", TOTAL_AGG["fix_n"]),
    (f"=SUM(H{K_FIRST}:H{K_LAST})", TOTAL_AGG["ret_n"]),
    (f"=SUM(I{K_FIRST}:I{K_LAST})", TOTAL_AGG["act"]),
    (f"=SUM(J{K_FIRST}:J{K_LAST})", TOTAL_AGG["coupons"]),
    (f"=SUM(K{K_FIRST}:K{K_LAST})", TOTAL_AGG["final"]),
]
for col, val in enumerate(sku_total_vals, 1):
    fmt = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
           9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT}.get(col)
    put(ws_dm, kr, col, val, fmt=fmt, bold=True)
autowidth(ws_dm, [14, 22, 11, 11, 10, 11, 13, 14, 12, 11, 12, 14, 9, 24])
wrap_all(ws_dm)
print("cat/sku sheet done")

# ---- Sheet5 违规类型与影响分析 ----
# AM_GAP_SUM[j] = 命中第j项核验的单元之「主要差额」合计（与明细AM列SUMIFS口径一致）
AM_GAP_SUM = [q2(sum(u["gap"] for u in UNITS if j in u["fails"])) for j in range(8)]
viol_head = ["序号", "核验项", "违规类型", "判定标准", "涉及单元数",
             "涉及单元主要差额合计元", "处置建议"]
for ccol, h in enumerate(viol_head, 1):
    put(ws_vl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_vl.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}8项价格核验违规类型与影响分析").font = TITLE_FONT
ws_vl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(viol_head))
ws_vl.row_dimensions[3].height = 30
VIOL_STD = [
    "申报活动价≤近30天最低成交价；差额=活动价-近30天最低价",
    "申报活动价≤吊牌价×平台折扣率上限；差额=活动价-吊牌价×上限",
    "参与满减时满减前到手价(活动价-店铺券-平台券-赠品折算)≥单品门槛价",
    "券后价=活动价-店铺券-平台券-满减分摊-赠品折算>0",
    "券后价≥成本价÷(1-最低毛利率)；券后价≤0时本项不适用",
    "会员价≤申报活动价；差额=会员价-活动价",
    "价保天数>0时券后价≥价保保护价；差额=价保保护价-券后价",
    "价格带下限≤吊牌价≤价格带上限且活动价≥价格带下限",
]
VIOL_ADVICE = [
    "下调活动价至近30天最低价以内，或补充近30天低价证据后重新提报",
    "下调活动价至折扣率上限以内，或向平台申请折扣率上限调整",
    "上调活动价或下调店铺券/平台券/赠品折算，使满减前到手价≥单品门槛价",
    "退回商品中心：券后价≤0说明优惠叠加失控，须重核券力度与活动价",
    "上调活动价或降低优惠力度，使券后价回到毛利底线价以上",
    "下调会员价至不高于活动价，或上调活动价",
    "上调活动价或下调价保保护价申报值，使券后价≥价保保护价",
    "吊牌价超出类目价格带的退回商品中心调整标价；活动价低于下限的上调活动价",
]
for ri, j in enumerate(range(8), V_FIRST):
    col = CHECK_COLS[j]
    vals = [
        j + 1, CHECK_NAMES[j], VIOL_NAMES[j], VIOL_STD[j],
        (f"=COUNTIF({DT}!${col}${D_FIRST}:${col}${D_LAST},\"不通过\")", VIOL_CNT[j]),
        (f"=SUMIFS({DT}!$AM${D_FIRST}:$AM${D_LAST},{DT}!${col}${D_FIRST}:${col}${D_LAST},\"不通过\")",
         AM_GAP_SUM[j]),
        VIOL_ADVICE[j],
    ]
    fmts = {5: INT_FMT, 6: NUM2_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_vl, ri, ccol, val, fmt=fmts.get(ccol))
vr = V_LAST + 1
for ccol, val in enumerate([
        "合计", "—", "—", "—",
        (f"=SUM(E{V_FIRST}:E{V_LAST})", sum(VIOL_CNT)),
        (f"=SUM(F{V_FIRST}:F{V_LAST})", q2(sum(AM_GAP_SUM))),
        "—",
], 1):
    put(ws_vl, vr, ccol, val, bold=(ccol in (1, 5, 6)),
        fmt={5: INT_FMT, 6: NUM2_FMT}.get(ccol))
ws_vl.cell(row=vr + 2, column=1,
           value="口径：涉及单元数为命中该核验项「不通过」的单元数（单元可同时命中多项，合计数≥不通过单元数）；"
                 "涉及单元主要差额合计为各命中单元「主要差额」之和，同一单元多项违规时其主要差额计入各命中项，跨项存在重叠。").font = NOTE_FONT
ws_vl.merge_cells(start_row=vr + 2, start_column=1, end_row=vr + 2, end_column=len(viol_head))
autowidth(ws_vl, [6, 14, 26, 56, 11, 18, 56])
wrap_all(ws_vl)
print("viol sheet done")

# ---- Sheet6 修正价格与重新提报清单 ----
def fix_reason(u):
    names = "、".join(u["viol"])
    if u["feasible"]:
        binds = []
        f2 = u["final_new"]
        if f2 == u["floor_p"]:
            binds.append("券后价恰=毛利底线价")
        if u["pd"] > 0 and f2 == u["protect_price"]:
            binds.append("券后价恰=价保保护价")
        if u["flag"] and u["gate_new"] == u["sku_gate"]:
            binds.append("满减前到手价恰=单品门槛价")
        if u["member"] == u["act_new"]:
            binds.append("会员价恰=修正活动价")
        if u["act_new"] == u["band_lo"]:
            binds.append("修正活动价恰=类目价格带下限")
        if u["act_new"] == u["low30"]:
            binds.append("修正活动价恰=近30天最低价")
        if u["act_new"] == u["msrp"] * u["cap"]:
            binds.append("修正活动价恰=折扣率上限价")
        bind_txt = "；".join(binds) if binds else "复核8项口径全部通过"
        return (f"命中{len(u['fails'])}项（{names}）；修正价下限{float(u['lower_exact']):.2f}元"
                f"向上取0.01→{float(u['act_new']):.2f}元，{bind_txt}，"
                f"店铺券/平台券/满减分摊/赠品/会员价/价保申报不变，重新提报。")
    if not (u["band_lo"] <= u["msrp"] <= u["band_hi"]):
        return (f"命中{len(u['fails'])}项（{names}）；吊牌价{float(u['msrp']):.2f}元超出"
                f"类目价格带[{float(u['band_lo']):.2f},{float(u['band_hi']):.2f}]，"
                f"活动价无法修正价格带违规，退回商品中心调整标价或类目归属。")
    return (f"命中{len(u['fails'])}项（{names}）；修正价下限{float(u['lower_exact']):.2f}元"
            f"高于可行上限{float(u['upper_exact']):.2f}元（min(近30天最低价,"
            f"吊牌价×折扣率上限)），优惠力度与成本/会员价/价保约束冲突，"
            f"退回商品中心重新核定券力度、会员价策略或成本核算。")


fx_head = ["SKU编码", "SKU名称", "类目编码", "平台编码", "申报活动价元", "优惠合计元",
           "券后价元", "违规类型", "主要差额元", "修正价下限元", "修正活动价元",
           "修正后券后价元", "修正后毛利率", "重新提报", "核验处置", "修正说明"]
for ccol, h in enumerate(fx_head, 1):
    put(ws_fx, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_fx.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}修正价格与重新提报清单（{len(FAILED)}个不通过单元）").font = TITLE_FONT
ws_fx.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fx_head))
ws_fx.row_dimensions[3].height = 30
unit_row = {id(u): idx for idx, u in enumerate(UNITS)}
for ri, u in enumerate(FAILED, F_FIRST):
    drow = D_FIRST + unit_row[id(u)]
    ref = lambda col: f"{DT}!{col}{drow}"
    vals = [
        u["sku"], u["sku_name"], u["cat"], u["plat"],
        (f"={ref('J')}", u["act"]),
        (f"={ref('T')}", u["coupons"]),
        (f"={ref('S')}", u["final"]),
        (f"={ref('AL')}", "、".join(u["viol"])),
        (f"={ref('AM')}", u["gap"]),
        (f"={ref('AN')}", float(u["lower_exact"])),
        (f"={ref('AO')}", float(u["act_new"]) if u["act_new"] is not None else "—"),
        (f"={ref('AP')}", float(u["final_new"]) if u["final_new"] is not None else "—"),
        (f'=IF({ref("AP")}="—","—",ROUND(({ref("AP")}-{ref("V")})/{ref("AP")},6))',
         float(u["margin_new"]) if u["margin_new"] is not None else "—"),
        (f"={ref('AQ')}", u["resubmit"]),
        (f"={ref('AR')}", u["status"]),
        fix_reason(u),
    ]
    fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
            11: NUM2_FMT, 12: NUM2_FMT, 13: RATIO6_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_fx, ri, ccol, val, fmt=fmts.get(ccol))
fr = F_LAST + 1
for ccol, val in enumerate([
        "合计", "—", "—", "—", "—", "—", "—", "—", "—", "—",
        (f"=SUM(K{F_FIRST}:K{F_LAST})",
         q2(sum(u["act_new"] for u in FAILED if u["act_new"] is not None))),
        (f"=SUM(L{F_FIRST}:L{F_LAST})",
         q2(sum(u["final_new"] for u in FAILED if u["final_new"] is not None))),
        "—",
        (f'=COUNTIF(N{F_FIRST}:N{F_LAST},"是")', TOTAL_AGG["fix_n"]),
        "—", "—",
], 1):
    fmt = {11: NUM2_FMT, 12: NUM2_FMT, 14: INT_FMT}.get(ccol)
    put(ws_fx, fr, ccol, val, bold=(ccol in (1, 11, 12, 14)), fmt=fmt)
ws_fx.cell(row=fr + 2, column=1,
           value="口径：本清单仅列判不通过单元；修正活动价=满足全部8项口径的最小可行价（下限向上取0.01），"
                 "其余优惠申报项不变；重新提报=修正可行单元，退回商品中心=修正不可行单元。").font = NOTE_FONT
ws_fx.merge_cells(start_row=fr + 2, start_column=1, end_row=fr + 2, end_column=len(fx_head))
autowidth(ws_fx, [11, 22, 13, 9, 11, 10, 10, 30, 10, 12, 12, 12, 10, 9, 12, 80])
wrap_all(ws_fx)
print("fix sheet done")

# ---- Sheet7 勾稽校验 ----
cls_head = ["校验项目", "明细层", "平台层", "类目层", "SKU层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}价格核验多层归集勾稽校验").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
ws_cl.row_dimensions[3].height = 30
CLS_DEFS = [
    # (项目, 明细层公式, 平台层公式, 类目层公式, SKU层公式, fmt, cache4元组)
    ("核验单元数",
     f"=COUNTA({RD('A')})",
     f"=SUM({RP('C')})",
     f"=SUM({RC('E')})",
     f"=SUM({RK('D')})",
     INT_FMT, (TOTAL_AGG["units"],) * 4),
    ("申报活动价合计元",
     f"=SUM({RD('J')})",
     f"=SUM({RP('I')})",
     f"=SUM({RC('H')})",
     f"=SUM({RK('I')})",
     NUM2_FMT, (TOTAL_AGG["act"],) * 4),
    ("优惠合计元",
     f"=SUM({RD('T')})",
     f"=SUM({RP('J')})",
     f"=SUM({RC('I')})",
     f"=SUM({RK('J')})",
     NUM2_FMT, (TOTAL_AGG["coupons"],) * 4),
    ("券后价合计元",
     f"=SUM({RD('S')})",
     f"=SUM({RP('K')})",
     f"=SUM({RC('J')})",
     f"=SUM({RK('K')})",
     NUM2_FMT, (TOTAL_AGG["final"],) * 4),
    ("通过单元数",
     f'=COUNTIF({RD("AK")},"通过")',
     f"=SUM({RP('D')})",
     f"=SUM({RC('E')})-SUM({RC('F')})",
     f"=SUM({RK('E')})",
     INT_FMT, (TOTAL_AGG["pass_n"],) * 4),
    ("不通过单元数",
     f'=COUNTIF({RD("AK")},"不通过")',
     f"=SUM({RP('E')})",
     f"=SUM({RC('F')})",
     f"=SUM({RK('F')})",
     INT_FMT, (TOTAL_AGG["fail_n"],) * 4),
    ("修正后重新提报数",
     f'=COUNTIF({RD("AQ")},"是")',
     f"=SUM({RP('F')})",
     f"=SUM({RC('K')})",
     f"=SUM({RK('G')})",
     INT_FMT, (TOTAL_AGG["fix_n"],) * 4),
    ("退回商品中心数",
     f'=COUNTIF({RD("AR")},"退回商品中心")',
     f"=SUM({RP('G')})",
     f"=SUM({RC('L')})",
     f"=SUM({RK('H')})",
     INT_FMT, (TOTAL_AGG["ret_n"],) * 4),
]
for ri, (name, fb, fp, fc, fk, fmt, caches) in enumerate(CLS_DEFS, CL_FIRST):
    money = fmt == NUM2_FMT
    f_diff = (f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(D{ri}-E{ri}))")
    if money:
        f_diff = f"=ROUND({f_diff[1:]},2)"
    vals = [
        name,
        (fb, caches[0]), (fp, caches[1]), (fc, caches[2]), (fk, caches[3]),
        (f_diff, 0),
        (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合"),
    ]
    for ccol, val in enumerate(vals, 1):
        cfmt = fmt if ccol in (2, 3, 4, 5) else (NUM2_FMT if ccol == 6 else None)
        put(ws_cl, ri, ccol, val, fmt=cfmt, bold=(ccol == 1))
ws_cl.cell(row=CL_LAST + 2, column=1,
           value="口径：明细层=SKU平台核验明细全量；平台层=平台维度核验合计；类目层=类目维度合计；"
                 "SKU层=SKU维度合计。金额指标最大绝对差按0.01元精度判定，计数指标须精确为0。").font = NOTE_FONT
ws_cl.merge_cells(start_row=CL_LAST + 2, start_column=1, end_row=CL_LAST + 2, end_column=7)
autowidth(ws_cl, [18, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cl)
print("closure sheet done")

# ---- Sheet1 核验结论总览 ----
ov_head = ["项目", "数值", "口径说明"]
for ccol, h in enumerate(ov_head, 1):
    put(ws_ov, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ov.cell(row=1, column=1,
           value=f"{ENTITY} · {CAMPAIGN}活动价格门槛核验结论总览").font = TITLE_FONT
ws_ov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws_ov.row_dimensions[3].height = 24

OV_ROWS = []
def ov(label, f, cache, fmt, note):
    OV_ROWS.append((label, (f, cache) if f else cache, fmt, note))

ov("核验单元总数", f"=COUNTA({RD('A')})", TOTAL_AGG["units"], INT_FMT,
   f"{N_SKU}个SKU×{N_PLAT}个平台（天猫/京东/抖音）")
ov("覆盖SKU数", f"=COUNTA({DM}!$A${K_FIRST}:$A${K_LAST})", N_SKU, INT_FMT, "商品中心标准SKU档案")
ov("覆盖平台数", f"=COUNTA({PL}!$A${P_FIRST}:$A${P_LAST})", N_PLAT, INT_FMT, "天猫/京东/抖音")
ov("覆盖类目数", f"=COUNTA({DM}!$A${C_FIRST}:$A${C_LAST})", len(CATS), INT_FMT, "六大婴童品类")
ov("通过单元数", f'=COUNTIF({RD("AK")},"通过")', TOTAL_AGG["pass_n"], INT_FMT, "8项口径全部通过")
ov("不通过单元数", f'=COUNTIF({RD("AK")},"不通过")', TOTAL_AGG["fail_n"], INT_FMT, "任一适用项不通过")
ov("通过率", "=IF(B8+B9>0,ROUND(B8/(B8+B9),6),0)",
   pct6_ratio(TOTAL_AGG["pass_n"], TOTAL_AGG["units"]), RATIO6_FMT, "通过单元数÷核验单元总数")
ov("修正后重新提报数", f'=COUNTIF({RD("AQ")},"是")', TOTAL_AGG["fix_n"], INT_FMT, "修正可行的不通过单元")
ov("退回商品中心数", f'=COUNTIF({RD("AR")},"退回商品中心")', TOTAL_AGG["ret_n"], INT_FMT, "修正不可行的不通过单元")
ov("申报活动价合计元", f"=SUM({RD('J')})", TOTAL_AGG["act"], NUM2_FMT, "108个单元申报活动价合计")
ov("优惠合计元", f"=SUM({RD('T')})", TOTAL_AGG["coupons"], NUM2_FMT, "店铺券+平台券+满减分摊+赠品折算")
ov("券后价合计元", f"=SUM({RD('S')})", TOTAL_AGG["final"], NUM2_FMT, "活动价-优惠合计")
ov("修正活动价合计元", f"=SUM({RD('AO')})", TOTAL_AGG["act_new"], NUM2_FMT, "修正后重新提报单元修正价合计")
ov("修正后券后价合计元", f"=SUM({RD('AP')})",
   q2(sum(u["final_new"] for u in UNITS if u["final_new"] is not None)), NUM2_FMT,
   "修正后重新提报单元券后价合计")
ov("违规命中次数合计", f"=SUM({RV('E')})", sum(VIOL_CNT), INT_FMT,
   "8项核验命中不通过的次数合计（单元可多项命中）")
# 恰压线判例：任一核验项结果恰等于阈值的单元数
BOUNDARY_UNITS = []
for u in UNITS:
    hit = False
    if u["act"] == u["low30"]:
        hit = True
    if u["act"] == u["msrp"] * u["cap"]:
        hit = True
    if u["flag"] and u["gate_price"] == u["sku_gate"]:
        hit = True
    if u["final"] == u["floor_p"]:
        hit = True
    if u["member"] == u["act"]:
        hit = True
    if u["pd"] > 0 and u["final"] == u["protect_price"]:
        hit = True
    if u["act"] == u["band_lo"] or u["msrp"] in (u["band_lo"], u["band_hi"]):
        hit = True
    if u["act_new"] is not None:
        f2 = u["final_new"]
        if (f2 == u["floor_p"] or (u["pd"] > 0 and f2 == u["protect_price"])
                or (u["flag"] and u["gate_new"] == u["sku_gate"])
                or u["member"] == u["act_new"] or u["act_new"] == u["band_lo"]
                or u["act_new"] == u["low30"] or u["act_new"] == u["msrp"] * u["cap"]):
            hit = True
    if hit:
        BOUNDARY_UNITS.append(u)
ov("恰压线判例单元数", None, len(BOUNDARY_UNITS), INT_FMT,
   "任一核验项结果恰等于阈值（含修正价恰压线）的单元数")
ov("主要违规类型", f"=IF(MAX({RV('E')})=0,\"—\",INDEX({VL}!$C${V_FIRST}:${V_LAST},"
   f"MATCH(MAX({RV('E')}),{RV('E')},0)))", top_viol_of(UNITS), None,
   "命中单元数最多的违规类型（并列取序号小者）")
ov("金额勾稽最大绝对差", f"=MAX({RCL('F')})", 0, NUM2_FMT, "八项指标四层归集最大差")
ov("勾稽校验结论", "=IF(B21=0,\"全部闭合\",\"存在差异\")", "全部闭合", None,
   "勾稽校验八项指标四层归集")
ov("核验基准日", None, CHECK_BASE, DATE_FMT, "近30天成交价窗口止点")
ov("申报截止日", None, SUBMIT_DEADLINE, DATE_FMT, "活动报名申报截止")
for ri, (label, val, fmt, note) in enumerate(OV_ROWS, 4):
    put(ws_ov, ri, 1, label, bold=True)
    put(ws_ov, ri, 2, val, fmt=fmt)
    put(ws_ov, ri, 3, note)
autowidth(ws_ov, [22, 14, 60])
wrap_all(ws_ov)
print("overview sheet done")

# ---- Sheet8 价格核验报告与建议 ----
plat_rows_txt = "；".join(
    f"{PLAT_BY_CODE[p]['1'] if False else PLAT_BY_CODE[p][1]}（{p}）通过率"
    f"{pct6_ratio(PLAT_AGG[p]['pass_n'], PLAT_AGG[p]['units']):.6f}、"
    f"不通过{PLAT_AGG[p]['fail_n']}个（修正{PLAT_AGG[p]['fix_n']}/退回{PLAT_AGG[p]['ret_n']}）"
    for p in PLAT_CODES)
top3 = sorted(range(8), key=lambda j: -VIOL_CNT[j])[:3]
top3_txt = "、".join(f"{VIOL_NAMES[j]}（{VIOL_CNT[j]}个单元）" for j in top3)
band_txt = "；".join(
    f"{CAT_BY_CODE[c][1]}带[{float(CAT_BY_CODE[c][2]):.0f},{float(CAT_BY_CODE[c][3]):.0f}]元"
    f"价格带违规{sum(1 for u in UNITS if u['cat'] == c and 7 in u['fails'])}个单元"
    for c in CAT_CODES)
report_lines = [
    ("一、核验结论概述", TITLE_FONT),
    (f"本次{CAMPAIGN}活动价格门槛核验覆盖{ENTITY}（{LEGAL_ENTITY}）{N_SKU}个报名SKU"
     f"在天猫、京东、抖音三个平台的{N_UNIT}个SKU×平台核验单元，核验基准日{CHECK_BASE.isoformat()}，"
     f"近30天成交价窗口{LOW30_START.isoformat()}至{LOW30_END.isoformat()}。"
     f"经8项价格口径逐项核验，通过单元{TOTAL_AGG['pass_n']}个（通过率"
     f"{pct6_ratio(TOTAL_AGG['pass_n'], TOTAL_AGG['units']):.6f}），不通过单元{TOTAL_AGG['fail_n']}个；"
     f"其中修正后可重新提报{TOTAL_AGG['fix_n']}个、修正不可行退回商品中心{TOTAL_AGG['ret_n']}个。"
     f"申报活动价合计{float(TOTAL_AGG['act']):,.2f}元，优惠合计{float(TOTAL_AGG['coupons']):,.2f}元，"
     f"券后价合计{float(TOTAL_AGG['final']):,.2f}元；修正活动价合计{float(TOTAL_AGG['act_new']):,.2f}元。", None),
    ("二、8项核验口径执行情况", TITLE_FONT),
    ("核验严格执行8项口径：K1申报活动价≤近30天最低成交价；K2活动价≤吊牌价×平台折扣率上限"
     "（天猫0.80/京东0.85/抖音0.90）；K3参与跨店满减时满减前到手价≥单品门槛价"
     "（天猫/京东100元、抖音59元）；K4券后价=活动价-店铺券-平台券-满减分摊-赠品折算>0；"
     "K5券后价≥成本价÷(1-最低毛利率)；K6会员价≤活动价；K7价保天数>0时券后价≥价保保护价；"
     "K8类目价格带下限≤吊牌价≤上限且活动价≥价格带下限。恰压线按闭区间判通过。", None),
    ("三、违规类型分布", TITLE_FONT),
    (f"8项核验共命中违规{sum(VIOL_CNT)}个单元次，主要违规类型为{top3_txt}。"
     "价保倒挂与券叠加击穿毛利底线合计命中较多，反映双12大促中店铺券、平台券、跨店满减分摊与赠品折算"
     "叠加后券后价深度下探、侵蚀毛利与价保空间的风险；类目价格带违规集中于个别SKU吊牌价超出价格带上限，"
     "活动价无法修正，须退回调整标价。", None),
    ("四、平台维度分析", TITLE_FONT),
    (f"{plat_rows_txt}。抖音折扣率上限0.90最宽松但单品门槛价59元最低，低价SKU密集，"
     "券后价非正与毛利击穿风险相对更高；天猫/京东折扣率上限更严，活动价高于近30天最低价与"
     "折扣率超限判例主要集中于高吊牌价SKU。", None),
    ("五、类目价格带分析", TITLE_FONT),
    (f"六大类目价格带为{band_txt}。价格带违规分两类：吊牌价超出价格带上限（活动价无法修正，退回调整标价）"
     "与活动价低于价格带下限（上调活动价即可修正）。", None),
    ("六、修正与重新提报安排", TITLE_FONT),
    (f"对{TOTAL_AGG['fix_n']}个修正可行单元按「下限=max(毛利底线价+优惠合计,价保保护价+优惠合计,"
     f"单品门槛价+店铺券+平台券+赠品折算,会员价,类目价格带下限)向上取0.01」规则求得修正活动价，"
     f"上限=min(近30天最低价,吊牌价×折扣率上限)，修正价合计{float(TOTAL_AGG['act_new']):,.2f}元；"
     f"其余优惠申报项不变，修正后单元复核8项口径全部通过（含恰压线判定）后重新提报。"
     f"{TOTAL_AGG['ret_n']}个修正不可行单元退回商品中心，调整券力度、会员价策略、成本核算或类目价格带归属后重新申报。", None),
    ("七、恰压线判例", TITLE_FONT),
    (f"共{len(BOUNDARY_UNITS)}个单元存在恰压线情形（活动价=近30天最低价/折扣率上限价/价格带边界、"
     "满减前到手价=单品门槛价、券后价=毛利底线价/价保保护价、会员价=活动价、修正价恰压线等），"
     "均按闭区间判通过或作为修正目标边界，已逐单元复核。", None),
    ("八、风险提示与建议", TITLE_FONT),
    ("1.券叠加深度管控：店铺券+平台券+满减分摊+赠品折算四项优惠合计普遍达到活动价的20%-35%，"
     "建议对低客单SKU设置优惠合计上限，避免券后价击穿毛利底线与价保保护价；"
     "2.价保申报校验：价保天数>0的SKU须在申报前校验券后价≥价保保护价，价保倒挂将直接触发买家价保索赔；"
     "3.跨店满减门槛：参与满减SKU的满减前到手价须≥单品门槛价，临界SKU建议预留0.5-1元缓冲；"
     "4.类目价格带治理：吊牌价超出价格带上限的SKU（如部分辅食/喂养器具高价款）须先完成标价与类目归属调整再报名；"
     "5.修正价复核：重新提报清单中修正价均按最小可行价取值，运营可在不突破口径的前提下评估是否让利。", None),
]
rr = 1
for text, fnt in report_lines:
    if fnt is not None:
        ws_rp.cell(row=rr, column=1, value=text).font = fnt
        ws_rp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
        ws_rp.row_dimensions[rr].height = 22
    else:
        c = ws_rp.cell(row=rr, column=1, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_rp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
        ws_rp.row_dimensions[rr].height = 58
    rr += 1
ws_rp.column_dimensions["A"].width = 110
print("report sheet done")

# ============================================================
# 十四、保存交付物并回读校验
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_双12活动价格门槛核验底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# ---- Excel浮点一致性预演：模拟AO列可行性公式，确认与Python判定一致 ----
import math
for u in UNITS:
    if u["verdict"] != "不通过":
        continue
    vt = float(u["cost"]) / (1 - float(u["margin"])) + float(u["coupons"])
    terms = [vt]
    if u["pd"] > 0:
        terms.append(float(u["protect_price"]) + float(u["coupons"]))
    if u["flag"]:
        terms.append(float(u["sku_gate"]) + float(u["store_cp"])
                     + float(u["plat_cp"]) + float(u["gift"]))
    terms += [float(u["member"]), float(u["band_lo"])]
    an_x = max(terms)
    cand_x = math.ceil((an_x - 0.000001) * 100) / 100
    upper_x = min(float(u["low30"]), float(u["msrp"]) * float(u["cap"]))
    msrp_band = float(u["band_lo"]) <= float(u["msrp"]) <= float(u["band_hi"])
    feas_x = msrp_band and cand_x <= upper_x and (cand_x - float(u["coupons"])) > 0
    assert feas_x == u["feasible"], (
        "AO可行性公式与Python判定不一致", u["sku"], u["plat"],
        an_x, cand_x, upper_x, u["feasible"])
    if u["feasible"]:
        assert abs(cand_x - float(u["act_new"])) < 0.005, (
            "修正价浮点不一致", u["sku"], u["plat"], cand_x, u["act_new"])
print("AO feasibility float-sim OK")

# ============================================================
# 十五、语义复核（data_only回读）
# ============================================================
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_ovf = wb2["核验结论总览"]
ws_ovv = wbv["核验结论总览"]
ws_dv = wbv["SKU平台核验明细"]
ws_plv = wbv["平台维度核验"]
ws_dmv = wbv["类目与SKU维度核验"]
ws_vlv = wbv["违规类型与影响分析"]
ws_fxv = wbv["修正价格与重新提报清单"]
ws_clv = wbv["勾稽校验"]

errors = []
# 1) 明细层108行，判定计数闭合
ak_col = [ws_dv.cell(row=r, column=37).value for r in range(D_FIRST, D_LAST + 1)]
if sum(1 for v in ak_col if v == "通过") != TOTAL_AGG["pass_n"]:
    errors.append("明细通过数与汇总不符")
if sum(1 for v in ak_col if v == "不通过") != TOTAL_AGG["fail_n"]:
    errors.append("明细不通过数与汇总不符")
# 2) 设计判例行级复核（MD-FML-01 TMALL=第1行）
r0 = D_FIRST
u0 = UNITS[0]
if ws_dv.cell(row=r0, column=19).value != float(u0["final"]):
    errors.append(f"明细S{r0}券后价回读误差")
if ws_dv.cell(row=r0, column=37).value != u0["verdict"]:
    errors.append(f"明细AK{r0}判定回读误差")
if ws_dv.cell(row=r0, column=41).value != float(u0["act_new"]):
    errors.append(f"明细AO{r0}修正价回读误差")
if ws_dv.cell(row=r0, column=44).value != u0["status"]:
    errors.append(f"明细AR{r0}处置回读误差")
# 3) 平台层合计=明细
if abs(D(ws_plv.cell(row=P_LAST + 1, column=9).value) - TOTAL_AGG["act"]) > Decimal("0.005"):
    errors.append("平台层活动价合计与明细不符")
if abs(D(ws_dmv.cell(row=K_LAST + 1, column=9).value) - TOTAL_AGG["act"]) > Decimal("0.005"):
    errors.append("SKU层活动价合计与明细不符")
if abs(D(ws_dmv.cell(row=C_LAST + 1, column=8).value) - TOTAL_AGG["act"]) > Decimal("0.005"):
    errors.append("类目层活动价合计与明细不符")
# 4) 勾稽校验全闭合
for i in range(CL_FIRST, CL_LAST + 1):
    v = ws_clv.cell(row=i, column=6).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"勾稽行{i}差异非零: {v}")
        break
# 5) 总览关键值
ov_checks = [
    (4, TOTAL_AGG["units"]), (8, TOTAL_AGG["pass_n"]), (9, TOTAL_AGG["fail_n"]),
    (11, TOTAL_AGG["fix_n"]), (12, TOTAL_AGG["ret_n"]),
    (13, TOTAL_AGG["act"]), (15, TOTAL_AGG["final"]),
    (16, TOTAL_AGG["act_new"]),
]
for rr, exp in ov_checks:
    v = ws_ovv.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
if ws_ovv.cell(row=22, column=2).value != "全部闭合":
    errors.append(f"总览勾稽结论异常: {ws_ovv.cell(row=22, column=2).value}")
# 6) 修正清单行数与重新提报数
fx_rows = F_LAST - F_FIRST + 1
if fx_rows != TOTAL_AGG["fail_n"]:
    errors.append(f"修正清单行数{fx_rows}!=不通过数{TOTAL_AGG['fail_n']}")
n_col = [ws_fxv.cell(row=r, column=14).value for r in range(F_FIRST, F_LAST + 1)]
if sum(1 for v in n_col if v == "是") != TOTAL_AGG["fix_n"]:
    errors.append("修正清单重新提报数与汇总不符")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十六、统计、公式节点计数、禁用品牌词扫描
# ============================================================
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

stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": CHECK_BASE.isoformat(),
    "units": N_UNIT,
    "skus": N_SKU,
    "platforms": N_PLAT,
    "categories": len(CATS),
    "campaign": CAMPAIGN,
    "check_base": CHECK_BASE.isoformat(),
    "submit_deadline": SUBMIT_DEADLINE.isoformat(),
    "act_window": [ACT_START.isoformat(), ACT_END.isoformat()],
    "low30_window": [LOW30_START.isoformat(), LOW30_END.isoformat()],
    "pass_n": TOTAL_AGG["pass_n"],
    "fail_n": TOTAL_AGG["fail_n"],
    "fix_n": TOTAL_AGG["fix_n"],
    "ret_n": TOTAL_AGG["ret_n"],
    "pass_rate": float(pct6_ratio(TOTAL_AGG["pass_n"], TOTAL_AGG["units"])),
    "total_act": float(TOTAL_AGG["act"]),
    "total_coupons": float(TOTAL_AGG["coupons"]),
    "total_final": float(TOTAL_AGG["final"]),
    "total_act_new": float(TOTAL_AGG["act_new"]),
    "total_final_new": float(q2(sum(u["final_new"] for u in UNITS
                                    if u["final_new"] is not None))),
    "check_fail_counts": {CHECK_NAMES[i]: CHECK_FAIL[i] for i in range(8)},
    "viol_counts": {VIOL_NAMES[i]: VIOL_CNT[i] for i in range(8)},
    "check_gap_sums": {CHECK_NAMES[i]: float(CHECK_GAP[i]) for i in range(8)},
    "boundary_units": len(BOUNDARY_UNITS),
    "plat_agg": {p: {k: (float(v) if isinstance(v, Decimal) else v)
                    for k, v in PLAT_AGG[p].items()} for p in PLAT_CODES},
    "cat_units": {c: CAT_AGG[c]["units"] for c in CAT_CODES},
    "attachments": [
        "附件01_双12活动价格核验任务总账.xlsx",
        "附件02_平台价格规则与类目价格带规范.xlsx",
        "附件03_双12报名SKU平台价格申报台账.xlsx",
        "附件04_商品成本与毛利底线台账.xlsx",
        "附件05_价保规则与违规判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_双12活动价格门槛核验底稿.xlsx",
    "assertions": {
        "units_eq_108": N_UNIT == 108,
        "skus_eq_36": N_SKU == 36,
        "plats_eq_3": N_PLAT == 3,
        "cats_eq_6": len(CATS) == 6,
        "pass_fail_closure": TOTAL_AGG["pass_n"] + TOTAL_AGG["fail_n"] == N_UNIT,
        "fix_ret_closure": TOTAL_AGG["fix_n"] + TOTAL_AGG["ret_n"] == TOTAL_AGG["fail_n"],
        "cat_units_eq_18": all(CAT_AGG[c]["units"] == 18 for c in CAT_CODES),
        "act_layer_closure": q2(sum(PLAT_AGG[p]["act"] for p in PLAT_CODES)) == TOTAL_AGG["act"],
        "final_layer_closure": q2(sum(CAT_AGG[c]["final"] for c in CAT_CODES)) == TOTAL_AGG["final"],
        "designed_cases_pass": all(
            U(s, p)["status"] == exp_status and U(s, p)["act_new"] == exp_new
            for s, p, _f, exp_new, exp_status in cases),
        "boundary_pass_cases": all(
            U(s, p)["verdict"] == "通过" for s, p in boundary_pass),
        "band_overflow_cases": all(
            U(s, p)["fails"] == [7] and U(s, p)["status"] == "退回商品中心"
            for s in ("MD-FOD-05", "MD-FED-05") for p in PLAT_CODES),
        "corrected_units_recheck": all(
            (u["act_new"] is None) or (
                u["final_new"] is not None and u["final_new"] > 0
                and u["final_new"] >= u["floor_p"]
                and (u["gate_new"] >= u["sku_gate"] or not u["flag"])
                and u["member"] <= u["act_new"]
                and u["act_new"] <= u["low30"]
                and u["act_new"] <= u["msrp"] * u["cap"]
                and (u["pd"] == 0 or u["final_new"] >= u["protect_price"])
                and u["act_new"] >= u["band_lo"])
            for u in UNITS),
        "ao_feas_float_sim": True,
    },
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
}

# 公式节点=缓存节点
assert formula_nodes == cached_formula_nodes, (
    f"公式缓存缺失 {formula_nodes - cached_formula_nodes}")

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

