#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037442859241279 商品组合规划工作流 > 监控商品组合健康度（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-10 全渠道商品组合月度健康监控——5渠道×6品类×96在售SKU，
      输入GMV/销量/毛利/库存周转/可售率/退货率/价格带/生命周期/上新日期/汰换标记/
      重复铺货关系/渠道重叠度，计算品类宽度、SKU集中度、价格带覆盖、库存效率、
      毛利质量、新品贡献、老品拖累、重复竞争，输出红黄绿健康清单、保留/优化/汰换
      建议与渠道差异化调整项。本题为全渠道月度例行监控。
产出：attachments/ 5份xlsx + deliverables/ 1份真实公式+OOXML缓存xlsx + tmp/stats.json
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

TID = "7709037442859241279"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
MONITOR_MONTH = "2026-10"
MONITOR_START = date(2026, 10, 1)
MONITOR_END = date(2026, 10, 31)
MONITOR_DAYS = (MONITOR_END - MONITOR_START).days + 1   # 31
AGE_BASE = MONITOR_END                                # 月龄/新品判定基准日=监控月末
REPORT_DATE = date(2026, 11, 6)
PREV_MONTH = "2026-09"

# ---- 判定阈值（与附件02口径一致，全部实算引用）----
TH_MARGIN_RED = Decimal("0.10")     # 毛利率<10% 判红
TH_MARGIN_YEL = Decimal("0.20")     # 毛利率<20% 判黄
TH_AVAIL_RED = Decimal("0.80")      # 可售率<80% 判红
TH_TURN_RED = Decimal("120")        # 库存周转天数>120 判红
TH_TURN_YEL = Decimal("90")         # 库存周转天数>90 判黄
TH_GMV_RED = Decimal("5000")        # 月GMV<5000元 判红
TH_SHARE_YEL = Decimal("0.0008")    # GMV占比<0.08% 判黄（长尾）
TH_NEW_SHARE_YEL = Decimal("0.002") # 新品且GMV占比<0.20% 判黄
TH_RET_YEL = Decimal("0.06")        # 退货率>6% 判黄
TH_SPREAD = Decimal("0.12")         # 渠道价差率>12% 判价格冲突
TH_CAT_MARGIN_RED = Decimal("0.15") # 品类毛利率<15% 判红
TH_CAT_TOP3 = Decimal("0.50")       # 品类top3集中度>50% 判黄
TH_CAT_DRAG = Decimal("0.50")       # 品类红+黄SKU占比>50% 判黄
TH_BAND_MIN_SKU = 3                 # 价格带SKU数<3 覆盖不足
TH_BAND_SHARE_LOW = Decimal("0.02") # 价格带GMV占比<2% 覆盖薄弱
TH_BAND_SHARE_HIGH = Decimal("0.45")# 价格带GMV占比>45% 过度集中
TH_OVERLAP_HIGH = Decimal("0.48")   # 渠道平均重叠度>0.48 重叠偏高
TH_OVERLAP_LOW = Decimal("0.28")    # 渠道平均重叠度<0.28 差异化过度
NEW_AGE_MONTHS = 3                  # 月龄<=3 判新品
TOTAL_GMV_TARGET = Decimal("10800000.00")

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用包模板口径）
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


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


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
        if isinstance(widths, dict):
            widths = [widths.get(i, 10) for i in range(1, max(widths) + 1)]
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
# 二、维度配置：渠道/品类/价格带/生命周期/铺货原型
# ============================================================
CHANNELS = [
    ("TM", "天猫", "货架电商"),
    ("JD", "京东", "货架电商"),
    ("DY", "抖音", "内容直播"),
    ("MINI", "小程序", "私域电商"),
    ("STORE", "线下门店", "线下零售"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_ORDER = [c[0] for c in CHANNELS]
CH_BASE_W = {"TM": Decimal("0.30"), "JD": Decimal("0.24"), "DY": Decimal("0.17"),
             "MINI": Decimal("0.16"), "STORE": Decimal("0.13")}

# 价格带：code, 名称, 展示区间, 生成价下限, 生成价上限
BANDS = [
    ("PB1", "0-99元", 0, 99, 29, 99),
    ("PB2", "100-199元", 100, 199, 100, 199),
    ("PB3", "200-399元", 200, 399, 200, 399),
    ("PB4", "400-699元", 400, 699, 400, 699),
    ("PB5", "700元及以上", 700, 1299, 700, 1299),
]
PB_BY_CODE = {b[0]: b for b in BANDS}
PB_ORDER = [b[0] for b in BANDS]

# 品类：code, 名称, GMV权重, SKU数, 宽度下限, 宽度上限, 允许价格带权重, 代码前缀
CATS = [
    ("POWDER", "奶粉",       Decimal("0.27"), 20, 16, 24,
     {"PB3": Decimal("0.45"), "PB4": Decimal("0.35"), "PB5": Decimal("0.20")}, "NF"),
    ("DIAPER", "纸尿裤",     Decimal("0.23"), 20, 16, 24,
     {"PB2": Decimal("0.45"), "PB3": Decimal("0.40"), "PB4": Decimal("0.15")}, "MK"),
    ("WET",    "湿巾",       Decimal("0.10"), 16, 12, 20,
     {"PB1": Decimal("0.40"), "PB2": Decimal("0.40"), "PB3": Decimal("0.20")}, "SK"),
    ("CARE",   "洗护",       Decimal("0.13"), 12, 10, 18,
     {"PB2": Decimal("0.40"), "PB3": Decimal("0.40"), "PB4": Decimal("0.20")}, "XH"),
    ("FOOD",   "辅食",       Decimal("0.15"), 12, 10, 18,
     {"PB2": Decimal("0.50"), "PB3": Decimal("0.40"), "PB4": Decimal("0.10")}, "FS"),
    ("FEED",   "喂养器具",   Decimal("0.12"), 16,  8, 14,
     {"PB1": Decimal("0.35"), "PB2": Decimal("0.45"), "PB3": Decimal("0.20")}, "QJ"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_ORDER = [c[0] for c in CATS]
assert sum(c[3] for c in CATS) == 96
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 生命周期：阶段, 上新日期区间, GMV系数, 毛利率区间, 周转天数区间, 可售率区间, 退货率区间
LIFE_ORDER = ["NEW", "GROWTH", "MATURE", "DECLINE", "EOL"]
LIFE_NAME = {"NEW": "引入期", "GROWTH": "成长期", "MATURE": "成熟期",
             "DECLINE": "衰退期", "EOL": "汰换候选"}
LIFE_PROF = {
    "NEW":     dict(launch=(date(2026, 8, 1), date(2026, 10, 28)), gmv_f=Decimal("0.55"),
                    margin=(Decimal("0.30"), Decimal("0.44")), turn=(40, 85),
                    avail=(Decimal("0.86"), Decimal("0.98")), ret=(Decimal("0.025"), Decimal("0.070"))),
    "GROWTH":  dict(launch=(date(2026, 3, 15), date(2026, 7, 30)), gmv_f=Decimal("0.85"),
                    margin=(Decimal("0.26"), Decimal("0.40")), turn=(25, 55),
                    avail=(Decimal("0.90"), Decimal("0.995")), ret=(Decimal("0.015"), Decimal("0.055"))),
    "MATURE":  dict(launch=(date(2024, 6, 1), date(2025, 12, 20)), gmv_f=Decimal("1.00"),
                    margin=(Decimal("0.20"), Decimal("0.36")), turn=(15, 45),
                    avail=(Decimal("0.92"), Decimal("0.999")), ret=(Decimal("0.008"), Decimal("0.045"))),
    "DECLINE": dict(launch=(date(2023, 1, 10), date(2024, 5, 31)), gmv_f=Decimal("0.45"),
                    margin=(Decimal("0.10"), Decimal("0.26")), turn=(85, 160),
                    avail=(Decimal("0.80"), Decimal("0.95")), ret=(Decimal("0.040"), Decimal("0.090"))),
    "EOL":     dict(launch=(date(2022, 1, 15), date(2023, 6, 30)), gmv_f=Decimal("0.20"),
                    margin=(Decimal("0.02"), Decimal("0.16")), turn=(120, 240),
                    avail=(Decimal("0.72"), Decimal("0.90")), ret=(Decimal("0.050"), Decimal("0.110"))),
}
LIFE_QUOTA = {
    "POWDER": {"NEW": 3, "GROWTH": 5, "MATURE": 9, "DECLINE": 2, "EOL": 1},
    "DIAPER": {"NEW": 3, "GROWTH": 5, "MATURE": 9, "DECLINE": 3, "EOL": 0},
    "WET":    {"NEW": 2, "GROWTH": 3, "MATURE": 7, "DECLINE": 3, "EOL": 1},
    "CARE":   {"NEW": 2, "GROWTH": 3, "MATURE": 5, "DECLINE": 1, "EOL": 1},
    "FOOD":   {"NEW": 2, "GROWTH": 2, "MATURE": 6, "DECLINE": 1, "EOL": 1},
    "FEED":   {"NEW": 2, "GROWTH": 2, "MATURE": 6, "DECLINE": 4, "EOL": 2},
}
for cc in CATS:
    assert sum(LIFE_QUOTA[cc[0]].values()) == cc[3], cc[0]
assert sum(sum(LIFE_QUOTA[c[0]].values()) for c in CATS) == 96

# 铺货原型：编码, 渠道集合, 组合权重
ARCHETYPES = [
    ("FULL5",  ("TM", "JD", "DY", "MINI", "STORE"), Decimal("0.10")),
    ("ECOM4",  ("TM", "JD", "DY", "MINI"),          Decimal("0.16")),
    ("SHELF3", ("TM", "JD", "MINI"),               Decimal("0.14")),
    ("LIVETM3",("TM", "DY", "MINI"),               Decimal("0.10")),
    ("DUO_TJ", ("TM", "JD"),                       Decimal("0.12")),
    ("DUO_TD", ("TM", "DY"),                       Decimal("0.08")),
    ("CONT2",  ("DY", "MINI"),                     Decimal("0.10")),
    ("STORE2", ("STORE", "MINI"),                  Decimal("0.06")),
    ("STORE1", ("STORE",),                         Decimal("0.06")),
    ("TM1",    ("TM",),                            Decimal("0.05")),
    ("JD1",    ("JD",),                            Decimal("0.03")),
]
ARCH_BY_CODE = {a[0]: a for a in ARCHETYPES}
assert abs(sum(a[2] for a in ARCHETYPES) - Decimal("1")) < Decimal("0.000001")

LINES = ["经典线", "有机线", "轻奢线"]
LINE_W = [0.50, 0.30, 0.20]
PRICE_ENDINGS = [".90", ".99", ".00", ".50", ".00"]


def make_name(cat, line, rng):
    pre = "BloomBaby" + {"经典线": "", "有机线": "有机", "轻奢线": "臻选"}[line]
    if cat == "POWDER":
        seg = rng.choice(["1段", "2段", "3段", "4段"])
        stage = {"1段": "出生~6月龄", "2段": "6~12月龄", "3段": "12~36月龄", "4段": "3~6岁"}[seg]
        spec = rng.choice([300, 400, 600, 700, 800, 900])
        form = rng.choice(["铁罐装", "袋装", "铁罐+袋装"])
        return f"{pre}婴幼儿配方奶粉{seg}({stage}){spec}g{form}"
    if cat == "DIAPER":
        size = rng.choice(["NB", "S", "M", "L", "XL", "XXL"])
        n = rng.choice([40, 52, 64, 76, 84, 96, 108])
        return f"{pre}纸尿裤{size}码{n}片装"
    if cat == "WET":
        n = rng.choice([60, 80, 100, 120])
        p = rng.choice([1, 2, 3, 5])
        kind = rng.choice(["大包装", "便携装", "加厚款"])
        return f"{pre}婴儿湿巾{n}抽×{p}包{kind}"
    if cat == "CARE":
        prod = rng.choice(["洗发沐浴二合一", "婴儿霜", "护臀膏", "洗衣液", "防晒乳", "润肤乳"])
        spec = rng.choice([50, 100, 150, 200, 300, 500])
        unit = rng.choice(["ml", "g"])
        return f"{pre}婴儿{prod}{spec}{unit}"
    if cat == "FOOD":
        prod = rng.choice(["高铁米粉", "果泥吸吸袋", "泡芙", "鳕鱼肠", "蔬菜粉", "颗粒辅食"])
        spec = rng.choice([100, 150, 200, 250, 300, 450])
        return f"{pre}婴儿{prod}{spec}g"
    # FEED
    prod = rng.choice(["宽口径奶瓶", "防胀气奶瓶", "硅胶奶嘴", "喂养勺", "吸管杯", "辅食碗", "餐垫"])
    spec = rng.choice(["150ml", "240ml", "300ml", "360ml", "套装"])
    return f"{pre}{prod}{spec}"


def snap_price(band, rng):
    """在价格带生成区间内取带 .90/.99/.00/.50 尾数的2位小数价。"""
    pb = PB_BY_CODE[band]
    lo, hi = pb[4], pb[5]
    for _ in range(80):
        base = Decimal(str(round(rng.uniform(float(lo), float(hi)), 2)))
        p = Decimal(int(base)) + Decimal(rng.choice(PRICE_ENDINGS))
        if Decimal(lo) <= p <= Decimal(hi):
            return q2(p)
    return q2(D(rng.uniform(float(lo), float(hi))))


def rand_launch(life, rng):
    lo, hi = LIFE_PROF[life]["launch"]
    return lo + timedelta(days=rng.randrange((hi - lo).days + 1))


def pick_life(cat, rng):
    quota = LIFE_QUOTA[cat]
    pool = []
    for k, v in quota.items():
        pool += [k] * v
    return rng.choice(pool)


def gen_skus():
    """生成96个SKU主数据（不含业绩），返回按品类分组的dict列表。"""
    skus = []
    seq_counter = defaultdict(int)
    for cat in CATS:
        code, cname, _, cnt, wlo, whi, band_w, prefix = cat
        # 生命周期配额洗牌后逐个发牌
        life_pool = []
        for k, v in LIFE_QUOTA[code].items():
            life_pool += [k] * v
        rng = random.Random(7709037 + CAT_ORDER.index(code) * 7919)
        rng.shuffle(life_pool)
        band_codes = list(band_w.keys())
        band_weights = [float(band_w[b]) for b in band_codes]
        used_bands = []
        for i in range(cnt):
            life = life_pool[i]
            band = rng.choices(band_codes, weights=band_weights)[0]
            used_bands.append(band)
            line = rng.choices(LINES, weights=LINE_W)[0]
            launch = rand_launch(life, rng)
            seq_counter[code] += 1
            skus.append(dict(
                code=f"BB-{prefix}-{seq_counter[code]:03d}",
                cat=code, cat_name=cname, life=life, life_name=LIFE_NAME[life],
                band=band, band_name=PB_BY_CODE[band][1],
                line=line, launch=launch,
                price=snap_price(band, rng),
                name=make_name(code, line, rng),
                group="—", flag="否",
            ))
    return skus


def cat_budget(cat_code):
    return q2(TOTAL_GMV_TARGET * CAT_BY_CODE[cat_code][2])


def assign_perf(skus):
    """为每个SKU生成销量/GMV/成本/库存/可售率/退货率（全实算）。"""
    # 品类内权重归一后分摊品类GMV预算
    for cat in CAT_ORDER:
        members = [s for s in skus if s["cat"] == cat]
        rng = random.Random(424242 + CAT_ORDER.index(cat) * 131)
        weights = []
        for s in members:
            prof = LIFE_PROF[s["life"]]
            weights.append(float(prof["gmv_f"]) * rng.uniform(0.55, 1.45))
        wsum = sum(weights)
        budget = cat_budget(cat)
        for s, w in zip(members, weights):
            target = budget * D(str(w)) / D(str(wsum))
            price = s["price"]
            qty = max(10, int(round(float(target / price))))
            prof = LIFE_PROF[s["life"]]
            m_lo, m_hi = prof["margin"]
            margin_t = D(rng.uniform(float(m_lo), float(m_hi)))
            cost = q2(price * (D(1) - margin_t))
            cost = max(q2(Decimal("0.01")), cost)
            t_lo, t_hi = prof["turn"]
            t_target = D(rng.uniform(float(t_lo), float(t_hi)))
            avg_target = t_target * D(qty) / D(31)
            end_inv = max(1, int(round(float(avg_target * D(rng.uniform(0.88, 1.12))))))
            beg_inv = max(1, int(round(float(2 * avg_target - D(end_inv)))))
            a_lo, a_hi = prof["avail"]
            avail = q4(D(rng.uniform(float(a_lo), float(a_hi))))
            r_lo, r_hi = prof["ret"]
            ret = q4(D(rng.uniform(float(r_lo), float(r_hi))))
            s.update(qty=qty, cost=cost, beg_inv=beg_inv, end_inv=end_inv,
                     avail=avail, ret=ret)


def largest_remainder_int(total, weights):
    """整数最大余数法：weights为Decimal，返回各权重对应整数份额，合计=total。"""
    wsum = sum(weights)
    raw = [D(total) * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = int(total) - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return floors


def largest_remainder_cents(total_cents, weights):
    """分位金额最大余数法：返回各渠道分得的'分'，合计=total_cents。"""
    return largest_remainder_int(total_cents, weights)


def assign_arch(skus):
    """按SKU分配铺货原型（生命周期影响原型权重）。"""
    # 各生命周期的原型偏好权重
    pref = {
        "MATURE":  {"FULL5": 1.4, "ECOM4": 1.3, "SHELF3": 1.2, "LIVETM3": 1.0,
                    "DUO_TJ": 1.0, "DUO_TD": 0.8, "CONT2": 0.6, "STORE2": 0.7,
                    "STORE1": 0.5, "TM1": 0.5, "JD1": 0.4},
        "GROWTH":  {"FULL5": 0.8, "ECOM4": 1.3, "SHELF3": 1.1, "LIVETM3": 1.3,
                    "DUO_TJ": 1.0, "DUO_TD": 1.1, "CONT2": 1.0, "STORE2": 0.6,
                    "STORE1": 0.4, "TM1": 0.6, "JD1": 0.5},
        "NEW":     {"FULL5": 0.5, "ECOM4": 1.1, "SHELF3": 0.9, "LIVETM3": 1.3,
                    "DUO_TJ": 1.0, "DUO_TD": 1.2, "CONT2": 1.1, "STORE2": 0.6,
                    "STORE1": 0.3, "TM1": 0.8, "JD1": 0.5},
        "DECLINE": {"FULL5": 1.0, "ECOM4": 1.0, "SHELF3": 1.0, "LIVETM3": 0.9,
                    "DUO_TJ": 1.1, "DUO_TD": 1.0, "CONT2": 1.0, "STORE2": 1.0,
                    "STORE1": 0.9, "TM1": 0.9, "JD1": 0.8},
        "EOL":     {"FULL5": 0.4, "ECOM4": 0.6, "SHELF3": 0.6, "LIVETM3": 0.6,
                    "DUO_TJ": 1.0, "DUO_TD": 0.9, "CONT2": 1.1, "STORE2": 1.2,
                    "STORE1": 1.2, "TM1": 1.0, "JD1": 0.9},
    }
    rng = random.Random(99173)
    for i, s in enumerate(skus):
        p = pref[s["life"]]
        codes = [a[0] for a in ARCHETYPES]
        weights = [float(ARCH_BY_CODE[c][2]) * p.get(c, 1.0) for c in codes]
        s["arch"] = rng.choices(codes, weights=weights)[0]


def build_listings(skus):
    """按SKU×渠道拆分GMV/销量并生成渠道标价，返回铺货明细行列表。"""
    rng = random.Random(31337)
    listings = []
    for s in skus:
        arch = ARCH_BY_CODE[s["arch"]]
        chans = list(arch[1])
        # GMV按渠道权重×抖动拆分（分位最大余数，合计=SKU GMV）
        gmv = q2(D(s["qty"]) * s["price"])
        ws = [CH_BASE_W[c] * D(rng.uniform(0.75, 1.25)) for c in chans]
        cents = largest_remainder_cents(int(gmv * 100), ws)
        qty_parts = largest_remainder_int(s["qty"], ws)
        # 修正：若某渠道qty=0则从最大份额调1件
        for i in range(len(chans)):
            if qty_parts[i] < 1:
                j = max(range(len(chans)), key=lambda k: qty_parts[k])
                qty_parts[j] -= 1
                qty_parts[i] += 1
        total_check = sum(qty_parts)
        assert total_check == s["qty"], (s["code"], total_check, s["qty"])
        gmv_parts = [D(c) / D(100) for c in cents]
        assert q2(sum(gmv_parts)) == gmv, (s["code"], sum(gmv_parts), gmv)
        # 渠道标价=标价×渠道系数
        factors = {c: D(rng.uniform(0.96, 1.04)) for c in chans}
        chan_rows = []
        for i, c in enumerate(chans):
            ch_price = q2(s["price"] * factors[c])
            role = "主力" if i == max(range(len(chans)),
                                      key=lambda k: gmv_parts[k]) else "常规"
            if s["life"] == "NEW" and role != "主力":
                role = "测款"
            chan_rows.append(dict(sku=s["code"], ch=c, ch_name=CH_BY_CODE[c][1],
                                  role=role, price=ch_price,
                                  gmv=q2(gmv_parts[i]), qty=qty_parts[i]))
        # 渠道顺序固定为 CHANNELS 全局序
        order = {c: i for i, c in enumerate(CH_ORDER)}
        chan_rows.sort(key=lambda r: order[r["ch"]])
        s["channels"] = chan_rows
        for r in chan_rows:
            listings.append(r)
    # 全局按 SKU编码+渠道序排序
    listings.sort(key=lambda r: (r["sku"], CH_ORDER.index(r["ch"])))
    return listings


def apply_boundary_overrides(skus, listings):
    """工程化边界判例：返回 {sku_code: 说明}。"""
    notes = {}

    def find(cat, life, band, pred=lambda s: True):
        # band=None 时通配：随机发牌后 (品类,生命周期,价格带) 三元组可能为空，
        # 命中后由调用方在 s.update 中显式改写 band/band_name 保证口径一致。
        for s in skus:
            if (s["cat"] == cat and s["life"] == life
                    and (band is None or s["band"] == band) and pred(s)):
                return s
        return None

    def bfields(band):
        return dict(band=band, band_name=PB_BY_CODE[band][1])

    # B1 毛利率恰=0.10：POWDER PB3 MATURE，价200 成本180，qty60→GMV12000
    s = find("POWDER", "MATURE", None)
    assert s, "B1 not found"
    s.update(price=D("200.00"), qty=60, cost=D("180.00"),
             beg_inv=150, end_inv=190, avail=D("0.9500"), ret=D("0.0200"),
             arch="SHELF3", **bfields("PB3"))
    notes[s["code"]] = "毛利率恰=10.000000%压线，按低档不判红"

    # B2 周转天数恰=90.00：DIAPER PB3 MATURE，价399 qty31，期初80期末100
    s = find("DIAPER", "MATURE", None)
    assert s, "B2 not found"
    s.update(price=D("399.00"), qty=31, cost=D("279.30"),
             beg_inv=80, end_inv=100, avail=D("0.9500"), ret=D("0.0200"),
             arch="DUO_TJ", **bfields("PB3"))
    notes[s["code"]] = "库存周转天数恰=90.00天压线，按低档不判黄"

    # B3 可售率恰=0.8000：WET PB2 MATURE，价159.90 qty60
    s = find("WET", "MATURE", None)
    assert s, "B3 not found"
    s.update(price=D("159.90"), qty=60, cost=D("110.00"),
             beg_inv=140, end_inv=160, avail=D("0.8000"), ret=D("0.0300"),
             arch="ECOM4", **bfields("PB2"))
    notes[s["code"]] = "可售率恰=80.00%压线，按低档不判红"

    # B4 退货率恰=0.0600：CARE PB2 MATURE，价129.90 qty80
    s = find("CARE", "MATURE", None)
    assert s, "B4 not found"
    s.update(price=D("129.90"), qty=80, cost=D("88.00"),
             beg_inv=170, end_inv=210, avail=D("0.9400"), ret=D("0.0600"),
             arch="SHELF3", **bfields("PB2"))
    notes[s["code"]] = "退货率恰=6.00%压线，按低档不判黄"

    # B5 GMV恰=5000.00：FOOD PB2 MATURE，价100 qty50
    s = find("FOOD", "MATURE", None)
    assert s, "B5 not found"
    s.update(price=D("100.00"), qty=50, cost=D("65.00"),
             beg_inv=100, end_inv=140, avail=D("0.9300"), ret=D("0.0250"),
             arch="CONT2", **bfields("PB2"))
    notes[s["code"]] = "月GMV恰=5,000.00元压线，按低档不判红"

    # B6 月龄恰=3且为新品：POWDER PB5 GROWTH，上新2026-07-31，价899 qty31
    s = find("POWDER", "GROWTH", None)
    assert s, "B6 not found"
    s.update(launch=date(2026, 7, 31), price=D("899.00"), qty=31,
             cost=D("560.00"), beg_inv=70, end_inv=100, avail=D("0.9200"),
             ret=D("0.0300"), arch="LIVETM3", **bfields("PB5"))
    notes[s["code"]] = "上新日期2026-07-31，月龄恰=3判新品"

    # B7 价差率恰=12%：FEED PB2 MATURE，标价100，渠道价100/112，DUO_TJ
    s = find("FEED", "MATURE", None)
    assert s, "B7 not found"
    s.update(price=D("100.00"), qty=100, cost=D("65.00"),
             beg_inv=230, end_inv=270, avail=D("0.9500"), ret=D("0.0200"),
             arch="DUO_TJ", **bfields("PB2"))
    s["price_override"] = {"TM": D("100.00"), "JD": D("112.00")}
    notes[s["code"]] = "渠道价差率恰=12.000000%压线，按低档不判冲突"

    # 对override SKU重算渠道拆分
    rng = random.Random(555)
    for s in skus:
        if s["code"] in notes:
            arch = ARCH_BY_CODE[s["arch"]]
            chans = list(arch[1])
            gmv = q2(D(s["qty"]) * s["price"])
            ws = [CH_BASE_W[c] * D(rng.uniform(0.75, 1.25)) for c in chans]
            cents = largest_remainder_cents(int(gmv * 100), ws)
            qty_parts = largest_remainder_int(s["qty"], ws)
            for i in range(len(chans)):
                if qty_parts[i] < 1:
                    j = max(range(len(chans)), key=lambda k: qty_parts[k])
                    qty_parts[j] -= 1
                    qty_parts[i] += 1
            assert sum(qty_parts) == s["qty"]
            assert q2(sum(D(c) / D(100) for c in cents)) == gmv
            chan_rows = []
            gmv_parts = [D(c) / D(100) for c in cents]
            for i, c in enumerate(chans):
                ch_price = s.get("price_override", {}).get(c)
                if ch_price is None:
                    ch_price = q2(s["price"] * D(rng.uniform(0.96, 1.04)))
                role = "主力" if i == max(range(len(chans)),
                                          key=lambda k: gmv_parts[k]) else "常规"
                if s["life"] == "NEW" and role != "主力":
                    role = "测款"
                chan_rows.append(dict(sku=s["code"], ch=c, ch_name=CH_BY_CODE[c][1],
                                      role=role, price=ch_price,
                                      gmv=q2(gmv_parts[i]), qty=qty_parts[i]))
            order = {c: i for i, c in enumerate(CH_ORDER)}
            chan_rows.sort(key=lambda r: order[r["ch"]])
            s["channels"] = chan_rows
            # 从listings中移除旧行
            listings[:] = [r for r in listings if r["sku"] != s["code"]]
            listings.extend(chan_rows)
    listings.sort(key=lambda r: (r["sku"], CH_ORDER.index(r["ch"])))
    return notes


def assign_conflicts(skus, exclude=frozenset()):
    """选10个多渠道SKU注入价差冲突（价差率>12%）。返回{sku_code:说明}。"""
    rng = random.Random(60606)
    cands = [s for s in skus if len(s["channels"]) >= 3 and s["code"] not in exclude]
    rng.shuffle(cands)
    chosen = cands[:10]
    notes = {}
    for s in chosen:
        chans = [r["ch"] for r in s["channels"]]
        # 抖音/门店优先做低价方，其余保持正常系数
        low_pref = [c for c in ("DY", "STORE", "MINI") if c in chans]
        low_ch = low_pref[0] if low_pref else chans[0]
        for r in s["channels"]:
            if r["ch"] == low_ch:
                r["price"] = q2(s["price"] * D("0.80"))
            else:
                r["price"] = q2(s["price"] * D(rng.uniform(0.99, 1.04)))
        notes[s["code"]] = f"{low_ch}渠道标价低于其余渠道，价差率超12%冲突线"
    # 价差冲突判定校验在metrics阶段统一计算
    return notes


# ============================================================
# 三、SKU级指标实算、红黄绿判定、处置建议与理由
# ============================================================
def sku_derived(s, total_gmv):
    """与交付物公式同口径的派生指标（全部ROUND_HALF_UP）。"""
    gmv = q2(D(s["qty"]) * s["price"])
    cogs = q2(D(s["qty"]) * s["cost"])
    gross = q2(gmv - cogs)
    margin = q6(gross / gmv) if gmv > 0 else Decimal("0")
    avg_inv = (D(s["beg_inv"]) + D(s["end_inv"])) / D(2)
    turn = q2(avg_inv * D(31) / max(D(s["qty"]), D(1)))
    share = q6(gmv / total_gmv) if total_gmv > 0 else Decimal("0")
    age_m = int((AGE_BASE - s["launch"]).days / 30.4375)
    is_new = 1 if age_m <= NEW_AGE_MONTHS else 0
    is_old = 1 if s["life"] in ("DECLINE", "EOL") else 0
    prices = [r["price"] for r in s["channels"]]
    n_ch = len(s["channels"])
    spread = q6((max(prices) - min(prices)) / min(prices)) if n_ch >= 2 else Decimal("0")
    conflict = "价格冲突" if (n_ch >= 2 and spread > TH_SPREAD) else "—"
    ret_amt = q2(gmv * s["ret"])
    return dict(gmv=gmv, qty=s["qty"], cogs=cogs, gross=gross, margin=margin,
                avg_inv=avg_inv, turn=turn, share=share, age_m=age_m,
                is_new=is_new, is_old=is_old, n_ch=n_ch, spread=spread,
                conflict=conflict, ret_amt=ret_amt)


def health_verdict(m, s):
    """与交付物AG列公式逐条同口径。"""
    if (m["margin"] < TH_MARGIN_RED or s["avail"] < TH_AVAIL_RED
            or m["turn"] > TH_TURN_RED or s["life"] == "EOL" or m["gmv"] < TH_GMV_RED):
        return "红"
    if (m["share"] < TH_SHARE_YEL or m["margin"] < TH_MARGIN_YEL
            or m["turn"] > TH_TURN_YEL or s["ret"] > TH_RET_YEL
            or (m["is_new"] == 1 and m["share"] < TH_NEW_SHARE_YEL)
            or m["conflict"] == "价格冲突"):
        return "黄"
    return "绿"


def action_of(verdict, flag):
    if verdict == "红":
        return "汰换"
    if verdict == "黄":
        return "优化"
    return "优化" if flag == "是" else "保留"


def pct_text(x):
    return f"{D(x) * D(100):.2f}%"


def reason_text(m, s, verdict, flag):
    if verdict == "红":
        t = []
        if m["margin"] < TH_MARGIN_RED:
            t.append(f"毛利率{pct6_percent(m['margin'], 1)}低于10%红线")
        if s["avail"] < TH_AVAIL_RED:
            t.append(f"可售率{pct_text(s['avail'])}低于80%红线")
        if m["turn"] > TH_TURN_RED:
            t.append(f"库存周转天数{m['turn']}超120天红线")
        if s["life"] == "EOL":
            t.append("生命周期为汰换候选")
        if m["gmv"] < TH_GMV_RED:
            t.append("月GMV低于5,000元红线")
        return "；".join(t) if t else "触发红级判定"
    if verdict == "黄":
        t = []
        if m["share"] < TH_SHARE_YEL:
            t.append("GMV占比低于0.08%长尾")
        if m["margin"] < TH_MARGIN_YEL:
            t.append("毛利率低于20%")
        if m["turn"] > TH_TURN_YEL:
            t.append("库存周转天数超90天")
        if s["ret"] > TH_RET_YEL:
            t.append("退货率超6%")
        if m["is_new"] == 1 and m["share"] < TH_NEW_SHARE_YEL:
            t.append("新品GMV占比低于0.20%未达标")
        if m["conflict"] == "价格冲突":
            t.append("多渠道价差率超12%存在价格冲突")
        return "；".join(t) if t else "触发黄级判定"
    if flag == "是":
        return "各项指标健康但汰换标记=是，建议进入汰换复核观察期"
    return "各项监控指标处于健康区间"


def assign_groups(skus):
    """分配同品类同价格带的重复铺货组（DG-01..），返回组数。"""
    rng = random.Random(818181)
    grouped = set()
    gid = 0
    cat_pref = ["FEED", "WET", "DIAPER", "POWDER", "FOOD", "CARE"]
    for _ in range(60):
        if gid >= 14:
            break
        cat = rng.choice(cat_pref)
        members = [s for s in skus if s["cat"] == cat and s["code"] not in grouped
                   and s["life"] in ("MATURE", "DECLINE", "EOL") and s["n_ch"] >= 2]
        if len(members) < 2:
            continue
        bands = list({s["band"] for s in members})
        band = rng.choice(bands)
        pool = [s for s in members if s["band"] == band]
        if len(pool) < 2:
            continue
        size = min(3 if rng.random() < 0.4 else 2, len(pool))
        picks = rng.sample(pool, size)
        gid += 1
        gcode = f"DG-{gid:02d}"
        for s in picks:
            s["group"] = gcode
            grouped.add(s["code"])
    return gid


def assign_flags(skus):
    """汰换标记：全部EOL + 至多4个非绿DECLINE + 1个绿MATURE（复核判例）。"""
    for s in skus:
        if s["life"] == "EOL":
            s["flag"] = "是"
    decl = [s for s in skus if s["life"] == "DECLINE" and s["verdict"] != "绿"]
    for s in decl[:4]:
        s["flag"] = "是"
    greens = [s for s in skus if s["verdict"] == "绿" and s["life"] == "MATURE"
              and s["flag"] == "否"]
    assert greens, "无绿MATURE可标记"
    greens[0]["flag"] = "是"


# ============================================================
# 三·五、主流程：生成SKU→业绩→铺货→边界/冲突→指标→分组→标记→处置
# ============================================================
SKUS = gen_skus()
assign_perf(SKUS)
assign_arch(SKUS)
LISTINGS = build_listings(SKUS)
BOUNDARY_NOTES = apply_boundary_overrides(SKUS, LISTINGS)
CONFLICT_NOTES = assign_conflicts(SKUS, exclude=set(BOUNDARY_NOTES))
for s in SKUS:
    s["n_ch"] = len(s["channels"])
TOTAL_GMV = q2(sum(q2(D(s["qty"]) * s["price"]) for s in SKUS))
for s in SKUS:
    s["m"] = sku_derived(s, TOTAL_GMV)
    s["verdict"] = health_verdict(s["m"], s)
assign_groups(SKUS)
assign_flags(SKUS)
for s in SKUS:
    s["action"] = action_of(s["verdict"], s["flag"])
    s["reason"] = reason_text(s["m"], s, s["verdict"], s["flag"])
# 交付物SKU明细排序：品类固定序→品类内GMV降序（供品类块连续引用）
SKUS_SORTED = sorted(SKUS, key=lambda s: (CAT_ORDER.index(s["cat"]),
                                          -s["m"]["gmv"], s["code"]))
for i, s in enumerate(SKUS_SORTED):
    s["seq"] = i
SKU_BY_CODE = {s["code"]: s for s in SKUS_SORTED}
# LISTINGS 按(SKU编码,渠道序)排序→每个SKU的铺货行连续；记录其在明细表的行区间
LIST_ROW_OF = {}
_r = 4
for r in LISTINGS:
    code = r["sku"]
    if code in LIST_ROW_OF:
        LIST_ROW_OF[code][1] = _r
    else:
        LIST_ROW_OF[code] = [_r, _r]
    _r += 1
LIST_ROW_OF = {k: tuple(v) for k, v in LIST_ROW_OF.items()}
LIST_DATA_END = _r - 1
assert len(LIST_ROW_OF) == len(SKUS)


# ============================================================
# 四、附件01 商品组合监控任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道清单"
ch_rows = [[c[0], c[1], c[2], "在营"] for c in CHANNELS]
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型", "运营状态"], ch_rows,
            widths=[10, 14, 12, 10],
            title=f"{ENTITY} · 附件01 全渠道清单（{len(CHANNELS)}个渠道）",
            notes=["口径：本期监控覆盖全部5个在营渠道；渠道间SKU重叠关系以附件05铺货明细为准。"])
ws2 = wb.create_sheet("品类清单")
cat_rows = [[c[0], c[1], c[3], f"{c[4]}-{c[5]}"] for c in CATS]
write_table(ws2, 1, ["品类编码", "品类名称", "在售SKU数", "品类宽度标准"], cat_rows,
            fmts={3: INT_FMT}, widths=[10, 12, 10, 14],
            title=f"{ENTITY} · 附件01 商品品类清单（{len(CATS)}个品类，合计96个在售SKU）",
            notes=["口径：品类宽度标准为该品类健康SKU数合理区间，判定口径见附件02。"])
ws3 = wb.create_sheet("监控任务")
task_rows = [
    ["监控月份", f"{MONITOR_MONTH}（{MONITOR_START.isoformat()}至{MONITOR_END.isoformat()}，共{MONITOR_DAYS}天）", "监控对象", "96个在售SKU×5渠道×6品类"],
    ["数据截止", MONITOR_END.isoformat(), "监控指标", "GMV/销量/毛利率/库存周转/可售率/退货率/价格带/生命周期/月龄/新品贡献/老品拖累/重复竞争"],
    ["报告基准日", REPORT_DATE.isoformat(), "健康分级", "SKU级红/黄/绿三级；品类级与价格带级判定"],
    ["复核节点", f"渠道自查{date(2026,11,2).isoformat()}→商品中心复核{date(2026,11,4).isoformat()}→经营委终审{REPORT_DATE.isoformat()}", "处置口径", "保留/优化/汰换三档建议"],
    ["责任部门", "商品中心组合规划组牵头，渠道运营与财务共享中心复核", "闭合要求", "SKU层=品类层=价格带层=渠道层=铺货明细层逐级勾稽，差异必须为0"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 70, 14, 50],
            title=f"{ENTITY} · 附件01 商品组合月度健康监控任务总账",
            notes=["口径：本附件只提供监控范围与任务安排；指标口径与判定阈值见附件02，SKU主数据见附件03，经营与库存数据见附件04，铺货与重叠关系见附件05。"])
wb.save(os.path.join(ATT, "附件01_商品组合监控任务总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 商品组合健康监控口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控指标口径"
metric_rows = [
    ["本月GMV", "监控期内SKU全渠道成交金额合计（不含税口径），单位元，2位小数", "附件04「本月GMV」列"],
    ["本月销量", "监控期内SKU全渠道成交件数合计，单位件", "附件04「本月销量」列"],
    ["成交均价", "本月GMV÷本月销量，元/件", "交付物「SKU健康监控明细」推导"],
    ["销售成本额", "本月销量×单位成本，ROUND_HALF_UP保留2位", "交付物推导列"],
    ["毛利额", "本月GMV-销售成本额，保留2位", "交付物推导列"],
    ["毛利率", "毛利额÷本月GMV，保留6位小数（比率）", "交付物推导列"],
    ["平均库存量", "（期初库存量+期末库存量）÷2，件", "交付物推导列"],
    ["库存周转天数", "平均库存量÷日均销量=平均库存量×31÷本月销量，保留2位；销量为0时按MAX(销量,1)守卫", "交付物推导列"],
    ["可售率", "监控期内SKU有货可售天数占比（台账登记值），比率口径", "附件04「可售率」列"],
    ["退货率", "监控期退货金额÷本月GMV（台账登记比率），比率口径", "附件04「退货率」列"],
    ["GMV占比", "SKU本月GMV÷全店本月GMV合计，保留6位小数", "交付物推导列"],
    ["月龄", "INT((2026-10-31-上新日期)÷30.4375)，整数月", "交付物推导列"],
    ["新品判定", "月龄≤3判新品（含恰=3月），否则非新品", "交付物推导列"],
    ["价差率", "同一SKU各渠道标价的（最高-最低）÷最低，保留6位小数；仅铺货≥2个渠道时计算", "交付物推导列"],
    ["渠道重叠度", "两渠道共有在售SKU数÷两渠道在售SKU并集数（Jaccard系数），保留6位小数", "交付物复算+附件05上月登记值"],
]
write_table(ws, 1, ["监控指标", "计算口径", "数据来源"], metric_rows,
            widths=[14, 90, 40],
            title=f"{ENTITY} · 附件02 商品组合健康监控指标口径",
            notes=["口径：所有比率类指标保留6位小数（比率值，非百分数）；金额保留2位小数；周转天数保留2位；计数为整数。"])
ws2 = wb.create_sheet("SKU健康分级判定")
grade_rows = [
    ["红", "R1 毛利率<0.10；R2 可售率<0.80；R3 库存周转天数>120；R4 生命周期=汰换候选；R5 本月GMV<5,000元", "任一触发即判红"],
    ["黄", "Y1 GMV占比<0.0008；Y2 毛利率<0.20；Y3 库存周转天数>90；Y4 退货率>0.06；Y5 新品且GMV占比<0.002；Y6 价差率>0.12判价格冲突", "未达红级且任一触发即判黄"],
    ["绿", "未触发任何红/黄规则", "健康SKU"],
    ["恰压线", "指标恰等于阈值按低档判定：严格小于/大于才触发对应档（例：毛利率恰=0.10不触发R1；周转恰=90不触发Y3）", "闭区间归属低档"],
    ["判定优先级", "先判红、再判黄、其余绿；多条规则同时触发时按红>黄>绿取最高档", "红黄绿互斥"],
]
write_table(ws2, 1, ["健康等级", "触发规则（逐条）", "判定说明"], grade_rows,
            widths=[10, 100, 30],
            title=f"{ENTITY} · 附件02 SKU健康红黄绿分级判定规则",
            notes=["口径：毛利率/占比/价差率为比率值；可售率、退货率为比率值；GMV单位元；周转天数单位天。"])
ws3 = wb.create_sheet("处置与结构判定")
disp_rows = [
    ["处置-汰换", "健康判定=红", "列入当期汰换建议清单"],
    ["处置-优化", "健康判定=黄；或健康判定=绿且汰换标记=是", "黄级SKU限期优化；绿级但已标记汰换的进入复核观察期"],
    ["处置-保留", "健康判定=绿且汰换标记=否", "正常保留并持续监控"],
    ["品类判定-红", "在售SKU数<宽度下限；或品类毛利率<0.15；或品类内红级SKU占比>0.30", "宽度不足/盈利恶化/红灯聚集"],
    ["品类判定-黄", "在售SKU数>宽度上限；或品类top3 SKU GMV占比>0.50；或品类内红+黄SKU占比>0.50", "宽度冗余/集中度过高/预警聚集"],
    ["品类判定-绿", "未触发品类红/黄规则", "品类组合健康"],
    ["价格带判定", "SKU数=0判覆盖缺失；SKU数<3或GMV占比<0.02判覆盖不足/薄弱；GMV占比>0.45判过度集中；其余正常", "五档价格带PB1~PB5全覆盖检查"],
    ["渠道差异化判定", "渠道平均重叠度>0.48判重叠偏高；<0.28判差异化过度；其余正常", "平均重叠度=该渠道与其余4渠道Jaccard系数均值"],
]
write_table(ws3, 1, ["判定项", "触发规则", "处置/结论"], disp_rows,
            widths=[18, 90, 44],
            title=f"{ENTITY} · 附件02 处置建议与品类/价格带/渠道判定规则")
ws4 = wb.create_sheet("渠道重叠与重复竞争口径")
ov_rows = [
    ["Jaccard系数", "两渠道共有在售SKU数÷并集在售SKU数；按本月铺货明细复算，保留6位小数", "附件05「SKU×渠道经营明细」"],
    ["渠道重叠度登记", "附件05提供2026-09上月登记基准值，仅作环比参考；本月值以铺货明细复算为准", "附件05「渠道重叠度登记」"],
    ["平均重叠度", "该渠道与其余4个渠道Jaccard系数的算术平均", "交付物「渠道组合差异化」"],
    ["价差率", "同一SKU各渠道标价（最高-最低）÷最低；仅铺货≥2渠道时计算", "交付物「SKU渠道价格汇总」"],
    ["价格冲突", "铺货≥2渠道且价差率>0.12判价格冲突", "交付物「SKU渠道价格汇总」"],
    ["重复铺货组", "同品类同价格带的同质化SKU组（DG编号），组内SKU互为重复铺货关系", "附件03「重复铺货组号」+附件05「重复铺货组明细」"],
    ["重复竞争观察", "重复铺货组SKU数、组内GMV占比、多渠道SKU占比、价格冲突SKU数四维度观察", "交付物「监控报告与建议」"],
]
write_table(ws4, 1, ["指标/口径", "定义", "数据来源"], ov_rows,
            widths=[16, 90, 44],
            title=f"{ENTITY} · 附件02 渠道重叠度与重复竞争口径")
ws5 = wb.create_sheet("归集闭合与边界口径")
cl_rows = [
    ["计数闭合", "在售SKU数：SKU层=品类层=价格带层=96；铺货记录数：SKU层渠道数合计=品类层=价格带层=渠道层=铺货明细行数", "交付物「归集闭合校验」"],
    ["金额闭合", "本月GMV/本月销量/毛利额在SKU层=品类层=价格带层=渠道层=铺货明细层逐层合计一致，差异=0.00元", "同上"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细修正后重新归集", "同上"],
    ["恰压线", "指标恰等于阈值按低档判定（严格小于/大于才升档）；金额边界按闭区间处理", "同上"],
    ["除零守卫", "周转天数分母用MAX(销量,1)；比率类分母为0时输出0", "同上"],
    ["金额精度", "Decimal+ROUND_HALF_UP：金额2位、比率6位、周转天数2位", "同上"],
]
write_table(ws5, 1, ["校验主题", "闭合口径", "位置"], cl_rows,
            widths=[14, 100, 26],
            title=f"{ENTITY} · 附件02 归集闭合与边界判例口径")
wb.save(os.path.join(ATT, "附件02_商品组合健康监控口径与判定规范.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 SKU商品主数据台账（96行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据台账"
rows = []
for s in SKUS_SORTED:
    remark = "同质化重复铺货组成员" if s["group"] != "—" else "常规在售SKU"
    rows.append([s["code"], s["name"], s["cat"], s["cat_name"], s["line"],
                 s["band"], s["band_name"], s["price"], s["life_name"],
                 s["launch"], s["flag"], s["group"], remark])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类编码", "品类", "产品线", "价格带编码", "价格带",
             "标价元", "生命周期阶段", "上新日期", "汰换标记", "重复铺货组号", "商品备注"],
            rows,
            fmts={8: NUM2_FMT, 10: DATE_FMT},
            widths=[12, 52, 10, 10, 10, 10, 12, 10, 12, 12, 10, 12, 22],
            title=f"{ENTITY} · 附件03 SKU商品主数据台账（{len(rows)}个在售SKU）",
            notes=["口径：标价为SKU统一标价（元）；渠道实际售价见附件05；汰换标记=是表示已列入本期汰换观察名单；重复铺货组号DG-xx为同质化SKU组。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码", "全局唯一编码，按品类前缀+三位流水编号"],
    ["品类/价格带", "商品中心标准品类与五档价格带口径，与附件01清单一致"],
    ["生命周期阶段", "引入期/成长期/成熟期/衰退期/汰换候选五档，台账登记值"],
    ["上新日期", "SKU首次上架日期；月龄与新品判定按附件02口径由交付物推导"],
    ["汰换标记", "是/否；是=已列入本期汰换观察名单，最终处置以监控判定为准"],
    ["重复铺货组号", "同品类同价格带的同质化SKU组编号DG-xx；单吊SKU为—"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 SKU主数据字段口径")
wb.save(os.path.join(ATT, "附件03_SKU商品主数据台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 SKU月度经营与库存台账（96行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU经营与库存台账"
rows = []
for s in SKUS_SORTED:
    m = s["m"]
    rows.append([s["code"], m["gmv"], m["qty"], s["cost"], s["beg_inv"],
                 s["end_inv"], s["avail"], s["ret"], "在售"])
write_table(ws, 1,
            ["SKU编码", "本月GMV元", "本月销量件", "单位成本元", "期初库存量件",
             "期末库存量件", "可售率", "退货率", "当月状态"],
            rows,
            fmts={2: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT,
                  7: PCT6_FMT, 8: PCT6_FMT},
            widths=[12, 14, 12, 12, 12, 12, 12, 10, 10],
            title=f"{ENTITY} · 附件04 SKU月度经营与库存台账（{MONITOR_MONTH}，{len(rows)}个SKU）",
            notes=["口径：本月GMV=全渠道成交金额合计（元，不含税）；销量=成交件数；单位成本=采购加权成本（元/件）；可售率/退货率为监控期登记比率。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["本月GMV", "监控期内SKU全渠道成交金额合计，单位元，2位小数"],
    ["本月销量", "监控期内SKU全渠道成交件数合计，单位件"],
    ["单位成本", "SKU采购加权单位成本，元/件，2位小数"],
    ["期初/期末库存", "监控月首日与月末SKU中心库存量，单位件"],
    ["可售率", "监控期内有货可售天数占比，比率口径（如0.9523=95.23%）"],
    ["退货率", "监控期退货金额占本月GMV比例，比率口径"],
    ["当月状态", "在售/已下架；本期全部在售"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 SKU经营与库存字段口径")
wb.save(os.path.join(ATT, "附件04_SKU月度经营与库存台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 渠道铺货与重叠关系台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU渠道经营明细"
rows = []
for r in LISTINGS:
    s = SKU_BY_CODE[r["sku"]]
    rows.append([r["sku"], s["name"], r["ch"], r["ch_name"], r["role"],
                 r["price"], r["gmv"], r["qty"]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "渠道编码", "渠道名称", "铺货角色",
             "渠道标价元", "本月GMV元", "本月销量件"],
            rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: INT_FMT},
            widths=[12, 46, 10, 12, 10, 12, 14, 12],
            title=f"{ENTITY} · 附件05 SKU×渠道经营明细（{MONITOR_MONTH}，{len(rows)}条铺货记录）",
            notes=["口径：每条记录=一个SKU在一个渠道的当月经营事实；渠道标价为该渠道挂牌价；同一SKU多渠道时各渠道GMV/销量独立核算，合计应等于SKU全渠道总量。"])

# 渠道两两重叠度：先算本月Jaccard，再生成上月登记值（环比参考）
def channel_sets():
    sets = {c: set() for c in CH_ORDER}
    for s in SKUS:
        for r in s["channels"]:
            sets[r["ch"]].add(s["code"])
    return sets

CH_SETS = channel_sets()
CUR_OVERLAP = {}
for a in CH_ORDER:
    for b in CH_ORDER:
        if a == b:
            CUR_OVERLAP[(a, b)] = Decimal("1")
        else:
            shared = len(CH_SETS[a] & CH_SETS[b])
            union = len(CH_SETS[a] | CH_SETS[b])
            CUR_OVERLAP[(a, b)] = q6(D(shared) / D(union)) if union else Decimal("0")

ws2 = wb.create_sheet("渠道重叠度登记")
rng_prev = random.Random(202609)
prev_rows = []
for i, a in enumerate(CH_ORDER):
    row = [CH_BY_CODE[a][1]]
    for j, b in enumerate(CH_ORDER):
        if i == j:
            row.append(Decimal("1.000000"))
        else:
            jit = D(rng_prev.uniform(0.92, 1.08))
            v = q6(CUR_OVERLAP[(a, b)] * jit)
            v = min(Decimal("0.999999"), max(Decimal("0.000001"), v))
            row.append(v)
    prev_rows.append(row)
# 对称化：取(i,j)与(j,i)均值保证矩阵对称
for i in range(len(CH_ORDER)):
    for j in range(i + 1, len(CH_ORDER)):
        m = q6((prev_rows[i][j + 1] + prev_rows[j][i + 1]) / D(2))
        prev_rows[i][j + 1] = m
        prev_rows[j][i + 1] = m
ov_headers = ["渠道"] + [CH_BY_CODE[c][1] for c in CH_ORDER]
write_table(ws2, 1, ov_headers, prev_rows, fmts={c: RATIO6_FMT for c in range(2, 7)},
            widths=[12, 12, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件05 渠道两两重叠度登记值（{PREV_MONTH}上月口径）",
            notes=["口径：Jaccard系数=两渠道共有在售SKU数÷并集数；本表为上月登记基准值，本月值由交付物按铺货明细复算。"])

ws3 = wb.create_sheet("重复铺货组明细")
groups = defaultdict(list)
for s in SKUS_SORTED:
    if s["group"] != "—":
        groups[s["group"]].append(s)
g_rows = []
for gcode in sorted(groups):
    mem = groups[gcode]
    cat = mem[0]["cat"]
    band = mem[0]["band"]
    g_rows.append([gcode, CAT_BY_CODE[cat][1], PB_BY_CODE[band][1], len(mem),
                   "；".join(s["code"] for s in mem),
                   "；".join(s["name"] for s in mem),
                   "同品类同价格带同质化SKU，存在跨渠道重复铺货"])
write_table(ws3, 1,
            ["组号", "品类", "价格带", "组内SKU数", "成员SKU编码", "成员SKU名称", "重复特征说明"],
            g_rows, widths=[8, 10, 12, 10, 40, 60, 34],
            title=f"{ENTITY} · 附件05 重复铺货组明细（{len(g_rows)}组）",
            notes=["口径：组内SKU为同品类同价格带的同质化产品，组内SKU互为重复铺货关系；监控期内重点观察其渠道重叠与价差冲突。"])

ws4 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU×渠道经营明细", "每条记录=SKU在单一渠道的当月GMV/销量/标价事实"],
    ["铺货角色", "主力=该SKU当月GMV最高渠道；常规=其余渠道；测款=新品非主力渠道"],
    ["渠道标价", "该渠道挂牌价（元），可与SKU统一标价不同（渠道定价差异）"],
    ["渠道重叠度登记", "上月（2026-09）Jaccard系数登记值，仅作环比参考"],
    ["重复铺货组", "同品类同价格带同质化SKU组，组号与附件03「重复铺货组号」一致"],
]
write_table(ws4, 1, ["表/字段", "口径说明"], fd_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件05 字段口径")
wb.save(os.path.join(ATT, "附件05_渠道铺货与重叠关系台账.xlsx"))
print("att05 done")

# ============================================================
# 九、聚合计算（交付物各表缓存值与stats共用同一Python口径）
# ============================================================
def agg_cat(code):
    mem = [s for s in SKUS_SORTED if s["cat"] == code]
    gmv = q2(sum(s["m"]["gmv"] for s in mem))
    qty = sum(s["m"]["qty"] for s in mem)
    gross = q2(sum(s["m"]["gross"] for s in mem))
    ret_amt = q2(sum(s["m"]["ret_amt"] for s in mem))
    avg_inv_sum = sum(s["m"]["avg_inv"] for s in mem)
    turn = q2(avg_inv_sum * D(31) / max(D(qty), D(1)))
    avail_avg = q6(sum(D(s["avail"]) for s in mem) / D(len(mem)))
    margin = q6(gross / gmv) if gmv > 0 else Decimal("0")
    ret_rate = q6(ret_amt / gmv) if gmv > 0 else Decimal("0")
    share = q6(gmv / TOTAL_GMV)
    top1 = q6(mem[0]["m"]["gmv"] / gmv) if gmv > 0 else Decimal("0")
    top3 = q6(sum(s["m"]["gmv"] for s in mem[:3]) / gmv) if gmv > 0 else Decimal("0")
    new_cnt = sum(s["m"]["is_new"] for s in mem)
    new_gmv = q2(sum(s["m"]["gmv"] for s in mem if s["m"]["is_new"] == 1))
    new_share = q6(new_gmv / gmv) if gmv > 0 else Decimal("0")
    old_cnt = sum(s["m"]["is_old"] for s in mem)
    old_gmv = q2(sum(s["m"]["gmv"] for s in mem if s["m"]["is_old"] == 1))
    old_share = q6(old_gmv / gmv) if gmv > 0 else Decimal("0")
    red = sum(1 for s in mem if s["verdict"] == "红")
    yel = sum(1 for s in mem if s["verdict"] == "黄")
    grn = len(mem) - red - yel
    rep = sum(1 for s in mem if s["action"] == "汰换")
    listings = sum(s["n_ch"] for s in mem)
    _, _, wlo, whi = CAT_BY_CODE[code][1], None, CAT_BY_CODE[code][4], CAT_BY_CODE[code][5]
    width_v = "宽度不足" if len(mem) < wlo else ("宽度冗余" if len(mem) > whi else "正常")
    n = len(mem)
    if (n < wlo or margin < TH_CAT_MARGIN_RED or D(red) / D(n) > D("0.30")):
        verdict = "红"
    elif (n > whi or top3 > TH_CAT_TOP3 or D(red + yel) / D(n) > D("0.50")):
        verdict = "黄"
    else:
        verdict = "绿"
    return dict(code=code, name=CAT_BY_CODE[code][1], wlo=wlo, whi=whi,
                sku=n, gmv=gmv, qty=qty, gross=gross, margin=margin,
                ret_rate=ret_rate, turn=turn, avail=avail_avg, share=share,
                top1=top1, top3=top3, new_cnt=new_cnt, new_share=new_share,
                old_cnt=old_cnt, old_share=old_share, red=red, yel=yel,
                grn=grn, rep=rep, listings=listings, width=width_v, verdict=verdict)


def agg_band(code):
    mem = [s for s in SKUS_SORTED if s["band"] == code]
    gmv = q2(sum(s["m"]["gmv"] for s in mem))
    qty = sum(s["m"]["qty"] for s in mem)
    gross = q2(sum(s["m"]["gross"] for s in mem))
    ret_amt = q2(sum(s["m"]["ret_amt"] for s in mem))
    avg_inv_sum = sum(s["m"]["avg_inv"] for s in mem)
    turn = q2(avg_inv_sum * D(31) / max(D(qty), D(1)))
    avail_avg = q6(sum(D(s["avail"]) for s in mem) / D(len(mem)))
    margin = q6(gross / gmv) if gmv > 0 else Decimal("0")
    ret_rate = q6(ret_amt / gmv) if gmv > 0 else Decimal("0")
    share = q6(gmv / TOTAL_GMV)
    new_cnt = sum(s["m"]["is_new"] for s in mem)
    new_gmv = q2(sum(s["m"]["gmv"] for s in mem if s["m"]["is_new"] == 1))
    new_share = q6(new_gmv / gmv) if gmv > 0 else Decimal("0")
    rep = sum(1 for s in mem if s["action"] == "汰换")
    listings = sum(s["n_ch"] for s in mem)
    n = len(mem)
    if n == 0:
        verdict = "覆盖缺失"
    elif n < TH_BAND_MIN_SKU or share < TH_BAND_SHARE_LOW:
        verdict = "覆盖不足"
    elif share > TH_BAND_SHARE_HIGH:
        verdict = "过度集中"
    else:
        verdict = "正常"
    return dict(code=code, name=PB_BY_CODE[code][1], sku=n, gmv=gmv, qty=qty,
                gross=gross, margin=margin, ret_rate=ret_rate, turn=turn,
                avail=avail_avg, share=share, new_cnt=new_cnt,
                new_share=new_share, rep=rep, listings=listings, verdict=verdict)


def agg_chan(code):
    rows = [r for r in LISTINGS if r["ch"] == code]
    mem = [s for s in SKUS_SORTED if any(x["ch"] == code for x in s["channels"])]
    gmv = q2(sum(r["gmv"] for r in rows))
    qty = sum(r["qty"] for r in rows)
    gross = q2(sum(q2(D(r["gmv"]) - D(r["qty"]) * SKU_BY_CODE[r["sku"]]["cost"])
                  for r in rows))
    margin = q6(gross / gmv) if gmv > 0 else Decimal("0")
    new_cnt = sum(1 for s in mem if s["m"]["is_new"] == 1)
    conflict_cnt = sum(1 for s in mem if s["m"]["conflict"] == "价格冲突")
    # 平均重叠度=与其余4渠道Jaccard均值
    others = [c for c in CH_ORDER if c != code]
    avg_ov = q6(sum(CUR_OVERLAP[(code, o)] for o in others) / D(4))
    return dict(code=code, name=CH_BY_CODE[code][1], ctype=CH_BY_CODE[code][2],
                sku=len(mem), gmv=gmv, qty=qty, gross=gross, margin=margin,
                new_cnt=new_cnt, conflict_cnt=conflict_cnt,
                avg_ov=avg_ov, rows=len(rows))


CAT_AGG = {c[0]: agg_cat(c[0]) for c in CATS}
BAND_AGG = {b[0]: agg_band(b[0]) for b in BANDS}
CHAN_AGG = {c[0]: agg_chan(c[0]) for c in CHANNELS}

# 品类块行区间（SKU明细表内，数据自第4行）
CAT_BLOCK = {}
_st = 4
for code in CAT_ORDER:
    cnt = CAT_BY_CODE[code][3]
    CAT_BLOCK[code] = (_st, _st + cnt - 1)
    _st += cnt
assert _st - 4 == 96

# SKU渠道价格汇总行区间 = SKU明细行区间（两表同序）
SKU_ROW_OF = {s["code"]: 4 + s["seq"] for s in SKUS_SORTED}
FLAG_COL = {"TM": "B", "JD": "C", "DY": "D", "MINI": "E", "STORE": "F"}
FLAG_IDX = {"TM": 1, "JD": 2, "DY": 3, "MINI": 4, "STORE": 5}

# ============================================================
# 十、交付物：10表工作簿（真实公式+OOXML缓存）
# ============================================================
S_OV = "组合健康结论总览"
S_SKU = "SKU健康监控明细"
S_SUM = "SKU渠道价格汇总"
S_LST = "渠道铺货经营明细"
S_CAT = "品类组合分析"
S_BAND = "价格带覆盖分析"
S_CHAN = "渠道组合差异化"
S_ACT = "处置建议清单"
S_CLR = "归集闭合校验"
S_RPT = "监控报告与建议"
LIST_END = LIST_DATA_END

DEL_PATH = os.path.join(DEL, "棉朵BloomBaby_全渠道商品组合月度健康监控底稿.xlsx")
wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---------- 1) SKU健康监控明细 ----------
ws = wb.create_sheet(S_SKU)
VERDICT_F = (f'=IF(OR(T{{r}}<0.1,Z{{r}}<0.8,X{{r}}>120,I{{r}}="汰换候选",'
             f'O{{r}}<5000),"红",IF(OR(AB{{r}}<0.0008,T{{r}}<0.2,X{{r}}>90,'
             f'Z{{r}}>0.06,AND(AC{{r}}=1,AB{{r}}<0.002),AF{{r}}="价格冲突"),"黄","绿"))')
ACTION_F = '=IF(AG{r}="红","汰换",IF(AG{r}="黄","优化",IF(L{r}="是","优化","保留")))'
rows = []
for s in SKUS_SORTED:
    r = 4 + s["seq"]
    m = s["m"]
    rows.append([
        s["code"], s["name"], s["cat"], s["cat_name"], s["line"],
        s["band"], s["band_name"], s["price"], s["life_name"], s["launch"],
        (f"=INT((DATE(2026,10,31)-J{r})/30.4375)", m["age_m"]),
        s["flag"], s["group"],
        (f"='{S_SUM}'!G{r}", s["n_ch"]),
        (f"=SUMIF('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$F$4:$F${LIST_END})", m["gmv"]),
        (f"=SUMIF('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$G$4:$G${LIST_END})", m["qty"]),
        s["cost"],
        (f"=ROUND(P{r}*Q{r},2)", m["cogs"]),
        (f"=ROUND(O{r}-R{r},2)", m["gross"]),
        (f"=IF(O{r}>0,ROUND(S{r}/O{r},6),0)", m["margin"]),
        s["beg_inv"], s["end_inv"],
        (f"=(U{r}+V{r})/2", m["avg_inv"]),
        (f"=ROUND(W{r}*31/MAX(P{r},1),2)", m["turn"]),
        s["avail"], s["ret"],
        (f"=ROUND(O{r}*Z{r},2)", m["ret_amt"]),
        (f"=IF(SUM($O$4:$O$99)>0,ROUND(O{r}/SUM($O$4:$O$99),6),0)", m["share"]),
        (f"=IF(K{r}<=3,1,0)", m["is_new"]),
        (f"=IF(OR(I{r}=\"衰退期\",I{r}=\"汰换候选\"),1,0)", m["is_old"]),
        (f"='{S_SUM}'!J{r}", m["spread"]),
        (f"='{S_SUM}'!K{r}", m["conflict"]),
        (VERDICT_F.format(r=r), s["verdict"]),
        (ACTION_F.format(r=r), s["action"]),
        s["reason"],
    ])
sku_headers = ["SKU编码", "SKU名称", "品类编码", "品类", "产品线", "价格带编码", "价格带",
               "标价元", "生命周期阶段", "上新日期", "月龄", "汰换标记", "重复铺货组号",
               "铺货渠道数", "本月GMV元", "本月销量", "单位成本元", "销售成本额元",
               "毛利额元", "毛利率", "期初库存量", "期末库存量", "平均库存量",
               "库存周转天数", "可售率", "退货率", "退货金额元", "GMV占比",
               "新品标记", "老品标记", "价差率", "价差冲突", "健康判定", "处置建议", "处置原因"]
sku_fmts = {8: NUM2_FMT, 10: DATE_FMT, 11: INT_FMT, 14: INT_FMT, 15: NUM2_FMT,
            16: INT_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: PCT6_FMT,
            21: INT_FMT, 22: INT_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: PCT6_FMT,
            26: PCT6_FMT, 27: NUM2_FMT, 28: PCT6_FMT, 29: INT_FMT, 30: INT_FMT,
            31: RATIO6_FMT}
write_table(ws, 1, sku_headers, rows,
            fmts=sku_fmts,
            widths={1: 12, 2: 44, 3: 9, 4: 9, 5: 9, 6: 9, 7: 11, 8: 10, 9: 11,
                    10: 11, 11: 7, 12: 9, 13: 11, 14: 10, 15: 13, 16: 10, 17: 10,
                    18: 12, 19: 12, 20: 10, 21: 10, 22: 10, 23: 11, 24: 11,
                    25: 10, 26: 10, 27: 12, 28: 10, 29: 9, 30: 9, 31: 10, 32: 10,
                    33: 9, 34: 9, 35: 30},
            title=f"{ENTITY} · {S_SKU}（{MONITOR_MONTH}，{len(rows)}个在售SKU）",
            notes=["口径：GMV/销量由渠道铺货明细SUMIF归集；毛利率=毛利额÷GMV；周转天数=平均库存×31÷销量；月龄=INT((2026-10-31-上新日期)÷30.4375)；判定阈值见附件02。"])

# ---------- 2) SKU渠道价格汇总 ----------
ws = wb.create_sheet(S_SUM)
rows = []
for s in SKUS_SORTED:
    r = 4 + s["seq"]
    st, en = LIST_ROW_OF[s["code"]]
    flags = {"TM": 0, "JD": 0, "DY": 0, "MINI": 0, "STORE": 0}
    for ch in flags:
        if any(x["ch"] == ch for x in s["channels"]):
            flags[ch] = 1
    m = s["m"]
    rows.append([
        s["code"],
        (f"=IF(COUNTIFS('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$B$4:$B$END,\"TM\")>0,1,0)", flags["TM"]),
        (f"=IF(COUNTIFS('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$B$4:$B$END,\"JD\")>0,1,0)", flags["JD"]),
        (f"=IF(COUNTIFS('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$B$4:$B$END,\"DY\")>0,1,0)", flags["DY"]),
        (f"=IF(COUNTIFS('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$B$4:$B$END,\"MINI\")>0,1,0)", flags["MINI"]),
        (f"=IF(COUNTIFS('{S_LST}'!$A$4:$A${LIST_END},A{r},'{S_LST}'!$B$4:$B$END,\"STORE\")>0,1,0)", flags["STORE"]),
        (f"=SUM(B{r}:F{r})", s["n_ch"]),
        (f"=MAX('{S_LST}'!$E${st}:$E${en})", max(x["price"] for x in s["channels"])),
        (f"=MIN('{S_LST}'!$E${st}:$E${en})", min(x["price"] for x in s["channels"])),
        (f"=IF(G{r}>=2,ROUND((H{r}-I{r})/I{r},6),0)", m["spread"]),
        (f"=IF(AND(G{r}>=2,J{r}>0.12),\"价格冲突\",\"—\")", m["conflict"]),
    ])
sum_headers = ["SKU编码", "天猫标记", "京东标记", "抖音标记", "小程序标记", "门店标记",
               "铺货渠道数", "最高渠道标价", "最低渠道标价", "价差率", "价格冲突"]
write_table(ws, 1, sum_headers, rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT,
                  7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: RATIO6_FMT},
            widths={1: 12, 2: 9, 3: 9, 4: 9, 5: 10, 6: 10, 7: 10, 8: 13, 9: 13,
                    10: 10, 11: 11},
            title=f"{ENTITY} · {S_SUM}（{len(rows)}个SKU×渠道铺货与价差）",
            notes=["口径：标记=1表示该SKU在该渠道有铺货；价差率=（最高-最低）÷最低，仅铺货≥2渠道计算；价差率>12%判价格冲突。"])

# ---------- 3) 渠道铺货经营明细 ----------
ws = wb.create_sheet(S_LST)
rows = []
for r in LISTINGS:
    s = SKU_BY_CODE[r["sku"]]
    cost = s["cost"]
    row_i = 4 + len(rows)
    gross = q2(D(r["gmv"]) - D(r["qty"]) * cost)
    margin = q6(gross / D(r["gmv"])) if D(r["gmv"]) > 0 else Decimal("0")
    rows.append([
        r["sku"], r["ch"], r["ch_name"], r["role"],
        r["price"], r["gmv"], r["qty"],
        (f"=VLOOKUP(A{row_i},'{S_SKU}'!$A$4:$Q$99,17,FALSE)", fnum(cost)),
        (f"=ROUND(F{row_i}-G{row_i}*H{row_i},2)", gross),
        (f"=IF(F{row_i}>0,ROUND(I{row_i}/F{row_i},6),0)", margin),
    ])
lst_headers = ["SKU编码", "渠道编码", "渠道名称", "铺货角色", "渠道标价元",
               "本月GMV元", "本月销量", "单位成本元", "毛利额元", "渠道毛利率"]
write_table(ws, 1, lst_headers, rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: NUM2_FMT,
                  9: NUM2_FMT, 10: PCT6_FMT},
            widths={1: 12, 2: 9, 3: 12, 4: 9, 5: 12, 6: 14, 7: 10, 8: 11,
                    9: 12, 10: 11},
            title=f"{ENTITY} · {S_LST}（{MONITOR_MONTH}，{len(rows)}条铺货记录）",
            notes=["口径：单位成本由SKU明细VLOOKUP带出；毛利额=GMV-销量×单位成本；渠道毛利率=毛利额÷GMV。"])

# ---------- 4) 品类组合分析 ----------
ws = wb.create_sheet(S_CAT)
cat_suggest = {
    "POWDER": "奶粉为GMV第一大品类，宽度与盈利健康，建议维持主推结构并关注top3集中度",
    "DIAPER": "纸尿裤复购属性强、周转健康，建议保障主力码段库存深度",
    "WET": "湿巾SKU结构偏长尾，建议精简低动销SKU并强化组合装",
    "CARE": "洗护品类毛利质量良好，建议拓展洗护套装提升连带",
    "FOOD": "辅食处于成长期占比高，新品贡献需持续跟踪",
    "FEED": "喂养器具SKU数超宽度上限且GMV贡献偏低，建议收缩长尾、聚焦高周转单品",
}
rows = []
for code in CAT_ORDER:
    a = CAT_AGG[code]
    bs, be = CAT_BLOCK[code]
    r = 4 + CAT_ORDER.index(code)
    ob = f"'{S_SKU}'!$O${bs}:$O${be}"
    pb = f"'{S_SKU}'!$P${bs}:$P${be}"
    wb_ = f"'{S_SKU}'!$W${bs}:$W${be}"
    yb = f"'{S_SKU}'!$Y${bs}:$Y${be}"
    aab = f"'{S_SKU}'!$AA${bs}:$AA${be}"
    acb = f"'{S_SKU}'!$AC${bs}:$AC${be}"
    adb = f"'{S_SKU}'!$AD${bs}:$AD${be}"
    rows.append([
        code, a["name"],
        (f"=COUNTIF('{S_SKU}'!$C$4:$C$99,A{r})", a["sku"]),
        a["wlo"], a["whi"],
        (f"=IF(C{r}<D{r},\"宽度不足\",IF(C{r}>E{r},\"宽度冗余\",\"正常\"))", a["width"]),
        (f"=SUMIF('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$O$4:$O$99)", a["gmv"]),
        (f"=SUMIF('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$P$4:$P$99)", a["qty"]),
        (f"=SUMIF('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$S$4:$S$99)", a["gross"]),
        (f"=IF(SUM($G$4:$G$9)>0,ROUND(G{r}/SUM($G$4:$G$9),6),0)", a["share"]),
        (f"=IF(SUM({ob})>0,ROUND(LARGE({ob},1)/SUM({ob}),6),0)", a["top1"]),
        (f"=IF(SUM({ob})>0,ROUND((LARGE({ob},1)+LARGE({ob},2)+LARGE({ob},3))/SUM({ob}),6),0)", a["top3"]),
        (f"=IF(G{r}>0,ROUND(I{r}/G{r},6),0)", a["margin"]),
        (f"=IF(SUM({pb})>0,ROUND(31*SUM({wb_})/SUM({pb}),2),0)", a["turn"]),
        (f"=ROUND(AVERAGE({yb}),6)", a["avail"]),
        (f"=IF(G{r}>0,ROUND(SUM({aab})/G{r},6),0)", a["ret_rate"]),
        (f"=SUM({acb})", a["new_cnt"]),
        (f"=IF(G{r}>0,ROUND(SUMIFS({ob},{acb},1)/G{r},6),0)", a["new_share"]),
        (f"=SUM({adb})", a["old_cnt"]),
        (f"=IF(G{r}>0,ROUND(SUMIFS({ob},{adb},1)/G{r},6),0)", a["old_share"]),
        (f"=COUNTIFS('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$AG$4:$AG$99,\"红\")", a["red"]),
        (f"=COUNTIFS('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$AG$4:$AG$99,\"黄\")", a["yel"]),
        (f"=COUNTIFS('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$AH$4:$AH$99,\"汰换\")", a["rep"]),
        (f"=SUMIF('{S_SKU}'!$C$4:$C$99,A{r},'{S_SKU}'!$N$4:$N$99)", a["listings"]),
        (f"=IF(OR(C{r}<D{r},M{r}<0.15,U{r}/C{r}>0.3),\"红\",IF(OR(C{r}>E{r},L{r}>0.5,(U{r}+V{r})/C{r}>0.5),\"黄\",\"绿\"))", a["verdict"]),
        cat_suggest.get(code, ""),
    ])
# 合计行
tot_g = q2(sum(a["gmv"] for a in CAT_AGG.values()))
tot_q = sum(a["qty"] for a in CAT_AGG.values())
tot_gr = q2(sum(a["gross"] for a in CAT_AGG.values()))
cat_total = [
    "合计", "", (f"=SUM(C4:C9)", 96), "", "", "—",
    (f"=SUM(G4:G9)", tot_g), (f"=SUM(H4:H9)", tot_q), (f"=SUM(I4:I9)", tot_gr),
    (f"=IF(SUM(G4:G9)>0,ROUND(G10/SUM(G4:G9),6),0)", Decimal("1")),
    "—", "—", "—", "—", "—", "—",
    (f"=SUM(Q4:Q9)", sum(a["new_cnt"] for a in CAT_AGG.values())),
    "—",
    (f"=SUM(S4:S9)", sum(a["old_cnt"] for a in CAT_AGG.values())),
    "—",
    (f"=SUM(U4:U9)", sum(a["red"] for a in CAT_AGG.values())),
    (f"=SUM(V4:V9)", sum(a["yel"] for a in CAT_AGG.values())),
    (f"=SUM(W4:W9)", sum(a["rep"] for a in CAT_AGG.values())),
    (f"=SUM(X4:X9)", sum(a["listings"] for a in CAT_AGG.values())),
    "—", "—",
]
rows.append(cat_total)
cat_headers = ["品类编码", "品类", "在售SKU数", "宽度下限", "宽度上限", "宽度判定",
               "本月GMV元", "本月销量", "毛利额元", "GMV占比", "TOP1 SKU占比",
               "TOP3 SKU占比", "品类毛利率", "库存周转天数", "可售率均值", "退货率",
               "新品SKU数", "新品GMV占比", "老品SKU数", "老品GMV占比",
               "红级SKU数", "黄级SKU数", "汰换建议数", "铺货记录数", "品类判定", "处置建议"]
cat_fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 7: NUM2_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: PCT6_FMT,
            14: NUM2_FMT, 15: PCT6_FMT, 16: PCT6_FMT, 17: INT_FMT, 18: PCT6_FMT,
            19: INT_FMT, 20: PCT6_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT,
            24: INT_FMT}
write_table(ws, 1, cat_headers, rows, fmts=cat_fmts,
            widths={1: 10, 2: 10, 3: 10, 4: 9, 5: 9, 6: 10, 7: 14, 8: 11,
                    9: 12, 10: 10, 11: 11, 12: 11, 13: 10, 14: 11, 15: 10,
                    16: 10, 17: 10, 18: 11, 19: 10, 20: 11, 21: 9, 22: 9,
                    23: 10, 24: 10, 25: 9, 26: 44},
            title=f"{ENTITY} · {S_CAT}（{MONITOR_MONTH}）",
            notes=["口径：品类周转天数=31×Σ平均库存÷Σ销量；top1/top3占比按品类内GMV排序；红黄绿数按SKU健康判定归集。"])

# ---------- 5) 价格带覆盖分析 ----------
ws = wb.create_sheet(S_BAND)
band_suggest = {
    "PB1": "低价带以湿巾/喂养器具为主，作为引流与复购入口，建议保持覆盖",
    "PB2": "100-199元为成交主力价格带，覆盖正常，建议作为走量核心",
    "PB3": "200-399元为品质升级主战场，覆盖正常，建议强化差异化卖点",
    "PB4": "400-699元高毛利带覆盖偏薄，建议精选高毛利SKU加大投入",
    "PB5": "700元以上高端带SKU少但单价高，建议以礼盒/组合装形式拓展",
}
rows = []
for code in PB_ORDER:
    a = BAND_AGG[code]
    r = 4 + PB_ORDER.index(code)
    rows.append([
        code, a["name"],
        (f"=COUNTIF('{S_SKU}'!$F$4:$F$99,A{r})", a["sku"]),
        (f"=SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$O$4:$O$99)", a["gmv"]),
        (f"=SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$P$4:$P$99)", a["qty"]),
        (f"=SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$S$4:$S$99)", a["gross"]),
        (f"=IF(SUM($D$4:$D$8)>0,ROUND(D{r}/SUM($D$4:$D$8),6),0)", a["share"]),
        (f"=IF(D{r}>0,ROUND(F{r}/D{r},6),0)", a["margin"]),
        (f"=IF(SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$P$4:$P$99)>0,ROUND(31*SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$W$4:$W$99)/SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$P$4:$P$99),2),0)", a["turn"]),
        (f"=ROUND(AVERAGEIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$Y$4:$Y$99),6)", a["avail"]),
        (f"=IF(D{r}>0,ROUND(SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$AA$4:$AA$99)/D{r},6),0)", a["ret_rate"]),
        (f"=COUNTIFS('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$AC$4:$AC$99,1)", a["new_cnt"]),
        (f"=IF(D{r}>0,ROUND(SUMIFS('{S_SKU}'!$O$4:$O$99,'{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$AC$4:$AC$99,1)/D{r},6),0)", a["new_share"]),
        (f"=COUNTIFS('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$AH$4:$AH$99,\"汰换\")", a["rep"]),
        (f"=SUMIF('{S_SKU}'!$F$4:$F$99,A{r},'{S_SKU}'!$N$4:$N$99)", a["listings"]),
        (f"=IF(C{r}=0,\"覆盖缺失\",IF(OR(C{r}<3,G{r}<0.02),\"覆盖不足\",IF(G{r}>0.45,\"过度集中\",\"正常\")))", a["verdict"]),
        band_suggest.get(code, ""),
    ])
band_total = [
    "合计", "", (f"=SUM(C4:C8)", 96), (f"=SUM(D4:D8)", tot_g),
    (f"=SUM(E4:E8)", tot_q), (f"=SUM(F4:F8)", tot_gr),
    (f"=IF(SUM(D4:D8)>0,ROUND(D9/SUM(D4:D8),6),0)", Decimal("1")),
    (f"=IF(D9>0,ROUND(F9/D9,6),0)", q6(tot_gr / tot_g)),
    (f"=IF(SUM('{S_SKU}'!$P$4:$P$99)>0,ROUND(31*SUM('{S_SKU}'!$W$4:$W$99)/SUM('{S_SKU}'!$P$4:$P$99),2),0)",
     q2(sum(s["m"]["avg_inv"] for s in SKUS_SORTED) * D(31) / D(tot_q))),
    (f"=ROUND(AVERAGE('{S_SKU}'!$Y$4:$Y$99),6)",
     q6(sum(D(s["avail"]) for s in SKUS_SORTED) / D(96))),
    (f"=IF(D9>0,ROUND(SUM('{S_SKU}'!$AA$4:$AA$99)/D9,6),0)",
     q6(q2(sum(s["m"]["ret_amt"] for s in SKUS_SORTED)) / tot_g)),
    (f"=SUM(L4:L8)", sum(a["new_cnt"] for a in BAND_AGG.values())),
    (f"=IF(D9>0,ROUND(SUMIFS('{S_SKU}'!$O$4:$O$99,'{S_SKU}'!$AC$4:$AC$99,1)/D9,6),0)",
     q6(sum(s["m"]["gmv"] for s in SKUS_SORTED if s["m"]["is_new"] == 1) / tot_g)),
    (f"=SUM(N4:N8)", sum(a["rep"] for a in BAND_AGG.values())),
    (f"=SUM(O4:O8)", sum(a["listings"] for a in BAND_AGG.values())),
    "—", "—",
]
rows.append(band_total)
band_headers = ["价格带编码", "价格带", "在售SKU数", "本月GMV元", "本月销量", "毛利额元",
                "GMV占比", "毛利率", "库存周转天数", "可售率均值", "退货率",
                "新品SKU数", "新品GMV占比", "汰换建议数", "铺货记录数", "覆盖判定", "处置建议"]
band_fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: PCT6_FMT,
             8: PCT6_FMT, 9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: INT_FMT,
             13: PCT6_FMT, 14: INT_FMT, 15: INT_FMT}
write_table(ws, 1, band_headers, rows, fmts=band_fmts,
            widths={1: 11, 2: 13, 3: 10, 4: 14, 5: 11, 6: 12, 7: 10, 8: 10,
                    9: 11, 10: 10, 11: 10, 12: 10, 13: 11, 14: 10, 15: 10,
                    16: 11, 17: 44},
            title=f"{ENTITY} · {S_BAND}（{MONITOR_MONTH}）",
            notes=["口径：五档价格带PB1~PB5按SKU标价归集；周转天数=31×Σ平均库存÷Σ销量；覆盖判定见附件02。"])

# ---------- 6) 渠道组合差异化 ----------
ws = wb.create_sheet(S_CHAN)
# 渠道建议：由实算指标驱动生成
overall_margin = q6(sum(s["m"]["gross"] for s in SKUS_SORTED) / TOTAL_GMV)
chan_suggest = {}
for c in CHANNELS:
    a = CHAN_AGG[c[0]]
    parts = []
    if a["avg_ov"] > TH_OVERLAP_HIGH:
        parts.append(f"与其他渠道平均重叠度{float(a['avg_ov']):.4f}偏高，建议差异化品类结构与价格带")
    elif a["avg_ov"] < TH_OVERLAP_LOW:
        parts.append(f"平均重叠度{float(a['avg_ov']):.4f}偏低，渠道存在孤岛风险，建议补齐线上映射与到店自提联动")
    else:
        parts.append(f"平均重叠度{float(a['avg_ov']):.4f}处于正常区间，维持现有铺货结构")
    if a["margin"] < overall_margin - D("0.03"):
        parts.append("毛利率低于全店均值，建议复核佣金/活动让利结构")
    if a["conflict_cnt"] > 0:
        parts.append(f"存在{a['conflict_cnt']}个价差冲突SKU，建议统一渠道价格口径")
    if a["sku"] <= 30:
        parts.append("铺货SKU偏少，建议评估引入测款提升覆盖")
    chan_suggest[c[0]] = "；".join(parts) + "。"
rows = []
for i, c in enumerate(CHANNELS):
    code = c[0]
    a = CHAN_AGG[code]
    r = 4 + i
    fc = FLAG_COL[code]
    # 平均重叠度=该渠道矩阵行内4个非对角单元格AVERAGE（矩阵行=11+i+1）
    mrow = 12 + i
    diag_col = 1 + (i + 1)  # 0-based col index of diagonal → letter
    diag_letter = get_column_letter(diag_col)
    cells = [f"{get_column_letter(j)}{mrow}" for j in range(2, 7)
             if get_column_letter(j) != diag_letter]
    rows.append([
        code, a["name"], a["ctype"],
        (f"=SUM('{S_SUM}'!${fc}$4:${fc}$99)", a["sku"]),
        (f"=SUMIF('{S_LST}'!$B$4:$B${LIST_END},A{r},'{S_LST}'!$F$4:$F${LIST_END})", a["gmv"]),
        (f"=IF(SUM($E$4:$E$8)>0,ROUND(E{r}/SUM($E$4:$E$8),6),0)", q6(a["gmv"] / TOTAL_GMV)),
        (f"=SUMIF('{S_LST}'!$B$4:$B${LIST_END},A{r},'{S_LST}'!$G$4:$G${LIST_END})", a["qty"]),
        (f"=SUMIF('{S_LST}'!$B$4:$B${LIST_END},A{r},'{S_LST}'!$I$4:$I${LIST_END})", a["gross"]),
        (f"=IF(E{r}>0,ROUND(H{r}/E{r},6),0)", a["margin"]),
        (f"=COUNTIFS('{S_SUM}'!${fc}$4:${fc}$99,1,'{S_SKU}'!$AC$4:$AC$99,1)", a["new_cnt"]),
        (f"=COUNTIFS('{S_SUM}'!${fc}$4:${fc}$99,1,'{S_SUM}'!$K$4:$K$99,\"价格冲突\")", a["conflict_cnt"]),
        (f"=AVERAGE({','.join(cells)})", a["avg_ov"]),
        chan_suggest[code],
    ])
chan_headers = ["渠道编码", "渠道名称", "渠道类型", "铺货SKU数", "本月GMV元", "GMV占比",
                "本月销量", "毛利额元", "毛利率", "新品SKU数", "价差冲突SKU数",
                "平均重叠度", "差异化建议"]
chan_fmts = {4: INT_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 7: INT_FMT, 8: NUM2_FMT,
             9: PCT6_FMT, 10: INT_FMT, 11: INT_FMT, 12: RATIO6_FMT}
write_table(ws, 1, chan_headers, rows, fmts=chan_fmts,
            widths={1: 10, 2: 12, 3: 10, 4: 10, 5: 14, 6: 10, 7: 11, 8: 12,
                    9: 10, 10: 10, 11: 12, 12: 11, 13: 60},
            title=f"{ENTITY} · {S_CHAN}（{MONITOR_MONTH}）",
            notes=["口径：铺货SKU数按SKU渠道汇总标记归集；渠道毛利额=Σ(渠道GMV-渠道销量×单位成本)；平均重叠度=与其余4渠道Jaccard系数均值。"])
# 重叠矩阵
ws.cell(row=10, column=1, value="渠道两两重叠度（Jaccard系数，本月铺货明细复算）").font = TITLE_FONT
mat_headers = ["渠道＼渠道"] + [c[1] for c in CHANNELS]
for j, h in enumerate(mat_headers, 1):
    put(ws, 11, j, h, bold=True, fill=HDR_FILL)
for i, ca in enumerate(CHANNELS):
    r = 12 + i
    put(ws, r, 1, ca[1])
    for j, cb in enumerate(CHANNELS):
        if i == j:
            put(ws, r, j + 2, "—")
        else:
            fa, fb = FLAG_COL[ca[0]], FLAG_COL[cb[0]]
            f = (f"=(SUMPRODUCT('{S_SUM}'!${fa}$4:${fa}$99,'{S_SUM}'!${fb}$4:${fb}$99))"
                 f"/(SUM('{S_SUM}'!${fa}$4:${fa}$99)+SUM('{S_SUM}'!${fb}$4:${fb}$99)"
                 f"-SUMPRODUCT('{S_SUM}'!${fa}$4:${fa}$99,'{S_SUM}'!${fb}$4:${fb}$99)))")
            put(ws, r, j + 2, (f, CUR_OVERLAP[(ca[0], cb[0])]), fmt=RATIO6_FMT)
ws.cell(row=18, column=1,
        value="口径：Jaccard系数=两渠道共有在售SKU数÷并集数；对角线为—；本月值与附件05上月登记值可环比。").font = NOTE_FONT

# ---------- 7) 处置建议清单 ----------
ws = wb.create_sheet(S_ACT)
act_order = {"汰换": 0, "优化": 1, "保留": 2}
act_sorted = sorted(SKUS_SORTED, key=lambda s: (act_order[s["action"]], -s["m"]["gmv"], s["code"]))
ws.cell(row=1, column=1, value=f"{ENTITY} · {S_ACT}（{MONITOR_MONTH}）").font = TITLE_FONT
ws.merge_cells("A1:I1")
# 汇总行
sum_row = [
    ("汰换建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"汰换\")",
                  sum(1 for s in SKUS_SORTED if s["action"] == "汰换"))),
    ("优化建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"优化\")",
                  sum(1 for s in SKUS_SORTED if s["action"] == "优化"))),
    ("保留建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"保留\")",
                  sum(1 for s in SKUS_SORTED if s["action"] == "保留"))),
]
for j, (lab, val) in enumerate(sum_row, 1):
    put(ws, 3, j * 2 - 1, lab, bold=True)
    put(ws, 3, j * 2, val, fmt=INT_FMT)
act_headers = ["序号", "SKU编码", "SKU名称", "品类", "本月GMV元", "健康判定",
               "处置建议", "汰换标记", "处置原因"]
hdr_r = 5
data_start = hdr_r + 1
for i, s in enumerate(act_sorted):
    rr = data_start + i
    put(ws, rr, 1, i + 1, fmt=INT_FMT)
    put(ws, rr, 2, s["code"])
    put(ws, rr, 3, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,2,FALSE)", s["name"]))
    put(ws, rr, 4, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,4,FALSE)", s["cat_name"]))
    put(ws, rr, 5, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,15,FALSE)", s["m"]["gmv"]), fmt=NUM2_FMT)
    put(ws, rr, 6, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,33,FALSE)", s["verdict"]))
    put(ws, rr, 7, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,34,FALSE)", s["action"]))
    put(ws, rr, 8, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,12,FALSE)", s["flag"]))
    put(ws, rr, 9, (f"=VLOOKUP($B{rr},'{S_SKU}'!$A$4:$AI$99,35,FALSE)", s["reason"]))
act_data_end = data_start + len(act_sorted) - 1
for c, h in enumerate(act_headers, 1):
    put(ws, hdr_r, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[hdr_r].height = 30
act_widths = {1: 6, 2: 12, 3: 40, 4: 9, 5: 13, 6: 9, 7: 9, 8: 9, 9: 52}
for c, w in act_widths.items():
    ws.column_dimensions[get_column_letter(c)].width = w
# 重复铺货组明细块
gr = act_data_end + 3
ws.cell(row=gr, column=1, value="重复铺货组明细（同品类同价格带同质化SKU组）").font = TITLE_FONT
g_headers = ["组号", "品类", "价格带", "组内SKU数", "组内GMV合计元",
             "组内红级数", "组内黄级数", "组内绿级数", "处置建议"]
for j, h in enumerate(g_headers, 1):
    put(ws, gr + 1, j, h, bold=True, fill=HDR_FILL)
group_list = sorted(groups.keys())
group_rows_meta = []
for i, gcode in enumerate(group_list):
    mem = groups[gcode]
    rr = gr + 2 + i
    cat_name = CAT_BY_CODE[mem[0]["cat"]][1]
    band_name = PB_BY_CODE[mem[0]["band"]][1]
    g_gmv = q2(sum(s["m"]["gmv"] for s in mem))
    g_red = sum(1 for s in mem if s["verdict"] == "红")
    g_yel = sum(1 for s in mem if s["verdict"] == "黄")
    g_grn = len(mem) - g_red - g_yel
    g_rep = sum(1 for s in mem if s["action"] == "汰换")
    if g_rep >= 1:
        g_act = "组内存在汰换建议SKU，建议保留最优单品并汰换其余"
    elif g_yel >= 1:
        g_act = "组内SKU偏黄，建议合并动销并优化滞销链接"
    else:
        g_act = "组内SKU健康，建议保留主推并监控重复铺货"
    group_rows_meta.append((gcode, cat_name, band_name, len(mem), g_gmv,
                            g_red, g_yel, g_grn, g_act))
    put(ws, rr, 1, gcode)
    put(ws, rr, 2, cat_name)
    put(ws, rr, 3, band_name)
    put(ws, rr, 4, (f"=COUNTIF('{S_SKU}'!$M$4:$M$99,$A{rr})", len(mem)), fmt=INT_FMT)
    put(ws, rr, 5, (f"=SUMIF('{S_SKU}'!$M$4:$M$99,$A{rr},'{S_SKU}'!$O$4:$O$99)", g_gmv), fmt=NUM2_FMT)
    put(ws, rr, 6, (f"=COUNTIFS('{S_SKU}'!$M$4:$M$99,$A{rr},'{S_SKU}'!$AG$4:$AG$99,\"红\")", g_red), fmt=INT_FMT)
    put(ws, rr, 7, (f"=COUNTIFS('{S_SKU}'!$M$4:$M$99,$A{rr},'{S_SKU}'!$AG$4:$AG$99,\"黄\")", g_yel), fmt=INT_FMT)
    put(ws, rr, 8, (f"=COUNTIFS('{S_SKU}'!$M$4:$M$99,$A{rr},'{S_SKU}'!$AG$4:$AG$99,\"绿\")", g_grn), fmt=INT_FMT)
    put(ws, rr, 9, g_act)
group_hdr_r = gr + 1
group_first_r = gr + 2
group_last_r = group_first_r + len(group_list) - 1
GROUP_COUNT_RANGE = f"'{S_ACT}'!$A${group_first_r}:$A${group_last_r}"
for c, w in {1: 8, 2: 12, 3: 10, 4: 14, 5: 11, 6: 9, 7: 9, 8: 9, 9: 46}.items():
    ws.column_dimensions[get_column_letter(c)].width = max(
        ws.column_dimensions[get_column_letter(c)].width or 0, w)

# ---------- 8) 归集闭合校验 ----------
ws = wb.create_sheet(S_CLR)
clr_headers = ["校验项目", "SKU明细层", "品类层", "价格带层", "渠道层", "铺货明细层",
               "最大绝对差", "闭合判定"]
ws.cell(row=1, column=1, value=f"{ENTITY} · {S_CLR}（{MONITOR_MONTH}）").font = TITLE_FONT
ws.merge_cells("A1:H1")
clr_hdr = 2
for j, h in enumerate(clr_headers, 1):
    put(ws, clr_hdr, j, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[clr_hdr].height = 30
clr_rows = [
    ("在售SKU数", "int",
     (f"=COUNTA('{S_SKU}'!$A$4:$A$99)", 96),
     (f"=SUM('{S_CAT}'!$C$4:$C$9)", 96),
     (f"=SUM('{S_BAND}'!$C$4:$C$8)", 96),
     "—", "—",
     "abc"),
    ("本月GMV合计元", "num",
     (f"=SUM('{S_SKU}'!$O$4:$O$99)", TOTAL_GMV),
     (f"=SUM('{S_CAT}'!$G$4:$G$9)", tot_g),
     (f"=SUM('{S_BAND}'!$D$4:$D$8)", tot_g),
     (f"=SUM('{S_CHAN}'!$E$4:$E$8)", tot_g),
     (f"=SUM('{S_LST}'!$F$4:$F${LIST_END})", tot_g),
     "all"),
    ("本月销量合计件", "int",
     (f"=SUM('{S_SKU}'!$P$4:$P$99)", tot_q),
     (f"=SUM('{S_CAT}'!$H$4:$H$9)", tot_q),
     (f"=SUM('{S_BAND}'!$E$4:$E$8)", tot_q),
     (f"=SUM('{S_CHAN}'!$G$4:$G$8)", tot_q),
     (f"=SUM('{S_LST}'!$G$4:$G${LIST_END})", tot_q),
     "all"),
    ("毛利额合计元", "num",
     (f"=SUM('{S_SKU}'!$S$4:$S$99)", sum(s["m"]["gross"] for s in SKUS_SORTED)),
     (f"=SUM('{S_CAT}'!$I$4:$I$9)", tot_gr),
     (f"=SUM('{S_BAND}'!$F$4:$F$8)", tot_gr),
     (f"=SUM('{S_CHAN}'!$H$4:$H$8)", sum(a["gross"] for a in CHAN_AGG.values())),
     (f"=SUM('{S_LST}'!$I$4:$I${LIST_END})",
      q2(sum(q2(D(r["gmv"]) - D(r["qty"]) * SKU_BY_CODE[r["sku"]]["cost"])
            for r in LISTINGS))),
     "all"),
    ("铺货记录数", "int",
     (f"=SUM('{S_SKU}'!$N$4:$N$99)", len(LISTINGS)),
     (f"=SUM('{S_CAT}'!$X$4:$X$9)", sum(a["listings"] for a in CAT_AGG.values())),
     (f"=SUM('{S_BAND}'!$O$4:$O$8)", sum(a["listings"] for a in BAND_AGG.values())),
     (f"=SUM('{S_CHAN}'!$D$4:$D$8)", sum(a["sku"] for a in CHAN_AGG.values())),
     (f"=COUNTA('{S_LST}'!$A$4:$A${LIST_END})", len(LISTINGS)),
     "all"),
    ("新品SKU数", "int",
     (f"=SUM('{S_SKU}'!$AC$4:$AC$99)",
      sum(s["m"]["is_new"] for s in SKUS_SORTED)),
     (f"=SUM('{S_CAT}'!$Q$4:$Q$9)", sum(a["new_cnt"] for a in CAT_AGG.values())),
     (f"=SUM('{S_BAND}'!$L$4:$L$8)", sum(a["new_cnt"] for a in BAND_AGG.values())),
     "—", "—",
     "abc"),
]
for i, (name, kind, b, c, d, e, f_, mode) in enumerate(clr_rows):
    rr = 3 + i
    put(ws, rr, 1, name)
    vals = {"B": b, "C": c, "D": d, "E": e, "F": f_}
    for col, item in vals.items():
        if item == "—":
            put(ws, rr, ord(col) - 64, "—")
        else:
            fmt = NUM2_FMT if kind == "num" else INT_FMT
            put(ws, rr, ord(col) - 64, item, fmt=fmt)
    # 最大绝对差：差值先ROUND到2位，消除浮点尾差（真实差异≥0.01仍会暴露）
    numeric_cols = [col for col in "BCDEF"
                    if vals[col] != "—" and isinstance(vals[col], tuple)]
    diff_pairs = [f"ABS(ROUND({numeric_cols[x]}{rr}-{numeric_cols[y]}{rr},2))"
                  for x in range(len(numeric_cols)) for y in range(x + 1, len(numeric_cols))]
    g_formula = f"=MAX({','.join(diff_pairs)})"
    maxdiff = Decimal("0")
    nums = [v[1] for k, v in vals.items() if k in numeric_cols]
    for x in range(len(nums)):
        for y in range(x + 1, len(nums)):
            maxdiff = max(maxdiff, abs(nums[x] - nums[y]))
    put(ws, rr, 7, (g_formula, fnum(maxdiff)), fmt=NUM2_FMT)
    put(ws, rr, 8, (f"=IF(G{rr}=0,\"闭合\",\"不闭合\")", "闭合"))
clr_last = 3 + len(clr_rows) - 1
ws.cell(row=clr_last + 2, column=1,
        value="口径：SKU明细层=SKU健康监控明细；品类层=品类组合分析合计行；价格带层=价格带覆盖分析合计行；渠道层=渠道组合差异化汇总行；铺货明细层=渠道铺货经营明细原始行。任一层级差异≠0即判不闭合。").font = NOTE_FONT
clr_fmts = {2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: NUM2_FMT}
# 修正计数行格式为INT（上面统一NUM2也可接受，但保持整洁）
for rr in (3, 7, 8):
    for cc in range(2, 7):
        ws.cell(row=rr, column=cc).number_format = INT_FMT

# ---------- 9) 组合健康结论总览 ----------
ws = wb.create_sheet(S_OV)
ov_rows = []
verd = Counter(s["verdict"] for s in SKUS_SORTED)
actc = Counter(s["action"] for s in SKUS_SORTED)
tot_qty = tot_q
tot_gross = tot_gr
tot_ret_amt = q2(sum(s["m"]["ret_amt"] for s in SKUS_SORTED))
tot_cogs = q2(sum(s["m"]["cogs"] for s in SKUS_SORTED))
top10 = q6(sum(sorted((s["m"]["gmv"] for s in SKUS_SORTED), reverse=True)[:10]) / TOTAL_GMV)
top1_share = q6(max(s["m"]["gmv"] for s in SKUS_SORTED) / TOTAL_GMV)
overall_turn = q2(sum(s["m"]["avg_inv"] for s in SKUS_SORTED) * D(31) / D(tot_qty))
avail_mean = q6(sum(D(s["avail"]) for s in SKUS_SORTED) / D(96))
ret_rate_all = q6(tot_ret_amt / TOTAL_GMV)
conflict_cnt = sum(1 for s in SKUS_SORTED if s["m"]["conflict"] == "价格冲突")
new_cnt_all = sum(s["m"]["is_new"] for s in SKUS_SORTED)
new_gmv_all = q2(sum(s["m"]["gmv"] for s in SKUS_SORTED if s["m"]["is_new"] == 1))
new_share_all = q6(new_gmv_all / TOTAL_GMV)
old_cnt_all = sum(s["m"]["is_old"] for s in SKUS_SORTED)
old_gmv_all = q2(sum(s["m"]["gmv"] for s in SKUS_SORTED if s["m"]["is_old"] == 1))
old_share_all = q6(old_gmv_all / TOTAL_GMV)
max_gmv_sku = max(SKUS_SORTED, key=lambda s: s["m"]["gmv"])
min_gmv_sku = min(SKUS_SORTED, key=lambda s: s["m"]["gmv"])

def sku_ref(col_letter, s):
    return f"'{S_SKU}'!${col_letter}${4 + s['seq']}"

ov_kpis = [
    ("监控月份", f"{MONITOR_MONTH}（{MONITOR_START.isoformat()}至{MONITOR_END.isoformat()}）", "—", "—"),
    ("监控天数", (f"=DATE(2026,10,31)-DATE(2026,10,1)+1", MONITOR_DAYS), "天", "—"),
    ("在售SKU数", (f"=COUNTA('{S_SKU}'!$A$4:$A$99)", 96), "个", "SKU健康监控明细"),
    ("监控渠道数", (f"=COUNTA('{S_CHAN}'!$A$4:$A$8)", 5), "个", "渠道组合差异化"),
    ("监控品类数", (f"=COUNTA('{S_CAT}'!$A$4:$A$9)", 6), "个", "品类组合分析"),
    ("价格带数", (f"=COUNTA('{S_BAND}'!$A$4:$A$8)", 5), "档", "价格带覆盖分析"),
    ("铺货记录数", (f"=COUNTA('{S_LST}'!$A$4:$A${LIST_END})", len(LISTINGS)), "条", "渠道铺货经营明细"),
    ("本月GMV合计", (f"=SUM('{S_SKU}'!$O$4:$O$99)", TOTAL_GMV), "元", "SKU层SUM"),
    ("本月销量合计", (f"=SUM('{S_SKU}'!$P$4:$P$99)", tot_qty), "件", "SKU层SUM"),
    ("毛利额合计", (f"=SUM('{S_SKU}'!$S$4:$S$99)", tot_gross), "元", "SKU层SUM"),
    ("整体毛利率", (f"=IF(SUM('{S_SKU}'!$O$4:$O$99)>0,ROUND(SUM('{S_SKU}'!$S$4:$S$99)/SUM('{S_SKU}'!$O$4:$O$99),6),0)", overall_margin), "比率", "毛利额÷GMV"),
    ("红色SKU数", (f"=COUNTIF('{S_SKU}'!$AG$4:$AG$99,\"红\")", verd["红"]), "个", "健康判定=红"),
    ("黄色SKU数", (f"=COUNTIF('{S_SKU}'!$AG$4:$AG$99,\"黄\")", verd["黄"]), "个", "健康判定=黄"),
    ("绿色SKU数", (f"=COUNTIF('{S_SKU}'!$AG$4:$AG$99,\"绿\")", verd["绿"]), "个", "健康判定=绿"),
    ("汰换建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"汰换\")", actc["汰换"]), "个", "处置建议=汰换"),
    ("优化建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"优化\")", actc["优化"]), "个", "处置建议=优化"),
    ("保留建议数", (f"=COUNTIF('{S_SKU}'!$AH$4:$AH$99,\"保留\")", actc["保留"]), "个", "处置建议=保留"),
    ("新品SKU数", (f"=SUM('{S_SKU}'!$AC$4:$AC$99)", new_cnt_all), "个", "月龄≤3"),
    ("新品GMV占比", (f"=IF(SUM('{S_SKU}'!$O$4:$O$99)>0,ROUND(SUMIF('{S_SKU}'!$AC$4:$AC$99,1,'{S_SKU}'!$O$4:$O$99)/SUM('{S_SKU}'!$O$4:$O$99),6),0)", new_share_all), "比率", "新品GMV÷总GMV"),
    ("老品SKU数", (f"=SUM('{S_SKU}'!$AD$4:$AD$99)", old_cnt_all), "个", "衰退期+汰换候选"),
    ("老品GMV占比", (f"=IF(SUM('{S_SKU}'!$O$4:$O$99)>0,ROUND(SUMIF('{S_SKU}'!$AD$4:$AD$99,1,'{S_SKU}'!$O$4:$O$99)/SUM('{S_SKU}'!$O$4:$O$99),6),0)", old_share_all), "比率", "老品GMV÷总GMV"),
    ("TOP10 SKU GMV占比", "__TOP10__", top10, "比率", "集中度"),
    ("TOP1 SKU GMV占比", (f"=MAX('{S_SKU}'!$O$4:$O$99)/SUM('{S_SKU}'!$O$4:$O$99)", top1_share), "比率", f"{max_gmv_sku['code']} {max_gmv_sku['name'][:18]}"),
    ("平均库存周转天数", (f"=IF(SUM('{S_SKU}'!$P$4:$P$99)>0,ROUND(31*SUM('{S_SKU}'!$W$4:$W$99)/SUM('{S_SKU}'!$P$4:$P$99),2),0)", overall_turn), "天", "31×Σ平均库存÷Σ销量"),
    ("周转天数>90天SKU数", (f"=COUNTIF('{S_SKU}'!$X$4:$X$99,\">90\")", sum(1 for s in SKUS_SORTED if s["m"]["turn"] > 90)), "个", "库存效率预警"),
    ("可售率均值", (f"=ROUND(AVERAGE('{S_SKU}'!$Y$4:$Y$99),6)", avail_mean), "比率", "SKU均值"),
    ("退货率（金额加权）", (f"=IF(SUM('{S_SKU}'!$O$4:$O$99)>0,ROUND(SUM('{S_SKU}'!$AA$4:$AA$99)/SUM('{S_SKU}'!$O$4:$O$99),6),0)", ret_rate_all), "比率", "Σ退货金额÷ΣGMV"),
    ("价差冲突SKU数", (f"=COUNTIF('{S_SKU}'!$AF$4:$AF$99,\"价格冲突\")", conflict_cnt), "个", "价差率>12%"),
    ("重复铺货组数", (f"=COUNTA({GROUP_COUNT_RANGE})", len(group_list)), "组", "处置建议清单底部"),
    ("多渠道SKU数(≥3渠道)", (f"=COUNTIF('{S_SKU}'!$N$4:$N$99,\">=3\")", sum(1 for s in SKUS_SORTED if s["n_ch"] >= 3)), "个", "铺货渠道数≥3"),
    ("渠道平均重叠度", (f"=AVERAGE('{S_CHAN}'!$B$12:$F$16)", q6(sum(CUR_OVERLAP[(a, b)] for i, a in enumerate(CH_ORDER) for b in CH_ORDER[i+1:]) / D(10))), "系数", "10个渠道对均值"),
    ("最大渠道重叠度", (f"=MAX('{S_CHAN}'!$B$12:$F$16)", max(CUR_OVERLAP[(a, b)] for i, a in enumerate(CH_ORDER) for b in CH_ORDER[i+1:])), "系数", "渠道对最大值"),
    ("最大闭合差", (f"=MAX('{S_CLR}'!$G$3:$G$8)", Decimal("0")), "元", "归集闭合校验"),
    ("金额勾稽差=0", (f"=IF(MAX('{S_CLR}'!$G$3:$G$8)=0,\"是\",\"否\")", "是"), "—", "闭合判定"),
    ("恰压线判例数", 8, "个", "工程化边界判例"),
]
# TOP10占比公式：10个LARGE求和
large_terms = "+".join([f"LARGE('{S_SKU}'!$O$4:$O$99,{k})" for k in range(1, 11)])
ov_kpis[21] = ("TOP10 SKU GMV占比",
               (f"=({large_terms})/SUM('{S_SKU}'!$O$4:$O$99)", top10), "比率", "集中度")
ws.cell(row=1, column=1, value=f"{ENTITY} · {S_OV}（{MONITOR_MONTH}全渠道商品组合月度健康监控）").font = TITLE_FONT
ws.merge_cells("A1:D1")
for j, h in enumerate(["监控指标", "数值", "单位", "口径/说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
PCT_NAMES = {"整体毛利率", "新品GMV占比", "老品GMV占比", "TOP10 SKU GMV占比",
             "TOP1 SKU GMV占比", "可售率均值", "退货率（金额加权）"}
RATIO_NAMES = {"渠道平均重叠度", "最大渠道重叠度"}
NUM2_NAMES = {"本月GMV合计", "毛利额合计", "平均库存周转天数", "最大闭合差"}
ov_min = min(CUR_OVERLAP[(a, b)] for i, a in enumerate(CH_ORDER)
             for b in CH_ORDER[i + 1:])
ov_max = max(CUR_OVERLAP[(a, b)] for i, a in enumerate(CH_ORDER)
             for b in CH_ORDER[i + 1:])
for i, (name, val, unit, note) in enumerate(ov_kpis):
    rr = 4 + i
    put(ws, rr, 1, name)
    if isinstance(val, tuple):
        if name in PCT_NAMES:
            fmt = PCT6_FMT
        elif name in RATIO_NAMES:
            fmt = RATIO6_FMT
        elif name in NUM2_NAMES:
            fmt = NUM2_FMT
        else:
            fmt = INT_FMT
        put(ws, rr, 2, val, fmt=fmt)
    else:
        put(ws, rr, 2, val, fmt=INT_FMT if isinstance(val, int) else None)
    put(ws, rr, 3, unit)
    put(ws, rr, 4, note)
autowidth(ws, {1: 24, 2: 18, 3: 8, 4: 40})

# ---------- 10) 监控报告与建议 ----------
ws = wb.create_sheet(S_RPT)
ws.cell(row=1, column=1, value=f"{ENTITY} · {S_RPT}（{MONITOR_MONTH}）").font = TITLE_FONT
ws.merge_cells("A1:D1")
rep_lines = []
rep_lines.append(("一、监控范围与口径", "bold"))
rep_lines.append((f"本期监控{MONITOR_MONTH}全渠道商品组合健康度：{len(SKUS_SORTED)}个在售SKU、{len(CHANNELS)}个渠道（天猫/京东/抖音/小程序/线下门店）、{len(CATS)}个品类、{len(BANDS)}档价格带，铺货记录{len(LISTINGS)}条。指标口径与判定阈值执行附件02规范；本底稿所有汇总指标均由明细层公式归集，归集闭合校验差异为0。", "normal"))
rep_lines.append(("二、总体健康结论", "bold"))
rep_lines.append((f"本月全店GMV {float(TOTAL_GMV):,.2f}元、销量{tot_qty:,}件、毛利额{float(tot_gross):,.2f}元、整体毛利率{float(overall_margin)*100:.6f}%。SKU健康分布：红{verd['红']}个（{verd['红']/96*100:.2f}%）、黄{verd['黄']}个（{verd['黄']/96*100:.2f}%）、绿{verd['绿']}个（{verd['绿']/96*100:.2f}%）。处置建议：汰换{actc['汰换']}个、优化{actc['优化']}个、保留{actc['保留']}个。", "normal"))
rep_lines.append(("三、SKU健康分布与重点SKU", "bold"))
rep_lines.append((f"GMV最高SKU为{max_gmv_sku['code']}（{max_gmv_sku['name']}），GMV{float(max_gmv_sku['m']['gmv']):,.2f}元，占全店{float(top1_share)*100:.6f}%；TOP10 SKU合计占比{float(top10)*100:.6f}%，集中度处于可控区间。GMV最低SKU为{min_gmv_sku['code']}，GMV{float(min_gmv_sku['m']['gmv']):,.2f}元。周转天数>90天SKU共{sum(1 for s in SKUS_SORTED if s['m']['turn']>90)}个，需重点关注库存效率。", "normal"))
rep_lines.append(("四、品类组合发现", "bold"))
for code in CAT_ORDER:
    a = CAT_AGG[code]
    rep_lines.append((f"{a['name']}：{a['sku']}个SKU、GMV{float(a['gmv']):,.2f}元（占比{float(a['share'])*100:.6f}%）、毛利率{float(a['margin'])*100:.6f}%、品类判定「{a['verdict']}」。{cat_suggest.get(code,'')}", "normal"))
rep_lines.append(("五、价格带覆盖发现", "bold"))
for code in PB_ORDER:
    a = BAND_AGG[code]
    rep_lines.append((f"{a['name']}：{a['sku']}个SKU、GMV占比{float(a['share'])*100:.6f}%、覆盖判定「{a['verdict']}」。{band_suggest.get(code,'')}", "normal"))
rep_lines.append(("六、渠道组合与差异化发现", "bold"))
for c in CHANNELS:
    a = CHAN_AGG[c[0]]
    rep_lines.append((f"{a['name']}：铺货{a['sku']}个SKU、GMV{float(a['gmv']):,.2f}元（占比{float(a['gmv']/TOTAL_GMV)*100:.6f}%）、毛利率{float(a['margin'])*100:.6f}%、价差冲突{a['conflict_cnt']}个。{chan_suggest[c[0]]}", "normal"))
rep_lines.append(("七、重复竞争与铺货结构", "bold"))
rep_lines.append((f"重复铺货组{len(group_list)}组、涉及SKU{sum(len(groups[g]) for g in group_list)}个；多渠道（≥3渠道）SKU{sum(1 for s in SKUS_SORTED if s['n_ch']>=3)}个；价差冲突SKU{conflict_cnt}个。渠道间Jaccard重叠度区间[{float(min(CUR_OVERLAP[(a,b)] for i,a in enumerate(CH_ORDER) for b in CH_ORDER[i+1:])):.6f},{float(max(CUR_OVERLAP[(a,b)] for i,a in enumerate(CH_ORDER) for b in CH_ORDER[i+1:])):.6f}]，线下门店与线上渠道重叠度最低，差异化程度最高。", "normal"))
rep_lines.append(("八、处置建议汇总", "bold"))
rep_lines.append((f"汰换{actc['汰换']}个：以红级SKU为主，集中于衰退期/汰换候选生命周期及低毛利、高周转、低可售率SKU；优化{actc['优化']}个：含黄级SKU及绿级但已标记汰换的复核对象；保留{actc['保留']}个：各项指标健康且无汰换标记。逐SKU处置明细见「处置建议清单」。", "normal"))
rep_lines.append(("九、边界判例说明", "bold"))
rep_lines.append((f"本期工程化边界判例8项：7项恰压线判例（毛利率恰=10%不触发红级、周转天数恰=90天不触发黄级、可售率恰=80%不触发红级、退货率恰=6%不触发黄级、GMV恰=5,000元不触发红级、月龄恰=3月判新品、渠道价差率恰=12%不判冲突）+1项绿级但汰换标记=是进入优化复核判例。全部按附件02「恰压线按低档」口径执行。", "normal"))
rep_lines.append(("十、归集闭合验证", "bold"))
rep_lines.append((f"SKU明细层、品类层、价格带层、渠道层、铺货明细层五层GMV/销量/毛利额/铺货记录数逐层勾稽，最大绝对差=0.00元，金额勾稽差=0，判定全部闭合。详见「归集闭合校验」。", "normal"))
rr = 3
for text, style in rep_lines:
    c = ws.cell(row=rr, column=1, value=text)
    if style == "bold":
        c.font = Font(bold=True, size=11, color="1F4E78")
    else:
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[rr].height = 30
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    rr += 1
ws.column_dimensions["A"].width = 120

# ---------- 保存+缓存+回读验证 ----------
expected = save_with_cache(wb, DEL_PATH)
errors = verify_formula_cache(DEL_PATH, expected)

# ============================================================
# 十一、语义复核：跨表勾稽、判定分布、边界判例
# ============================================================
wbf = openpyxl.load_workbook(DEL_PATH, data_only=True)
ws_ov = wbf[S_OV]
ws_sku = wbf[S_SKU]
ws_cat = wbf[S_CAT]
ws_band = wbf[S_BAND]
ws_chan = wbf[S_CHAN]
ws_lst = wbf[S_LST]
ws_act = wbf[S_ACT]
ws_clr = wbf[S_CLR]

sem_errors = []
# 1) 层级合计勾稽（用缓存值复核）
ov_gmv = ws_ov["B8"].value   # 本月GMV合计行=第8行? ov_kpis顺序: idx7→row11
# 直接按行定位：ov_kpis从row4起，idx=7→row11
ov_map = {}
for i in range(len(ov_kpis)):
    ov_map[ov_kpis[i][0]] = ws_ov.cell(row=4 + i, column=2).value
if abs(float(ov_map["本月GMV合计"]) - float(TOTAL_GMV)) > 0.01:
    sem_errors.append(f"总览GMV {ov_map['本月GMV合计']} != {TOTAL_GMV}")
# 2) 判定分布
v_cnt = Counter()
a_cnt = Counter()
for r in range(4, 100):
    v_cnt[ws_sku.cell(row=r, column=33).value] += 1   # AG=33
    a_cnt[ws_sku.cell(row=r, column=34).value] += 1   # AH=34
if dict(v_cnt) != {k: verd[k] for k in verd} and not (
        v_cnt.get("红") == verd["红"] and v_cnt.get("黄") == verd["黄"]
        and v_cnt.get("绿") == verd["绿"]):
    sem_errors.append(f"判定分布不符 {dict(v_cnt)} vs {dict(verd)}")
if not (a_cnt.get("汰换") == actc["汰换"] and a_cnt.get("优化") == actc["优化"]
        and a_cnt.get("保留") == actc["保留"]):
    sem_errors.append(f"处置分布不符 {dict(a_cnt)}")
# 3) 闭合表全部闭合
for r in range(3, 9):
    if ws_clr.cell(row=r, column=8).value != "闭合":
        sem_errors.append(f"闭合行{r}未闭合: {ws_clr.cell(row=r, column=8).value}")
# 4) 抽查SKU行指标
spot = SKUS_SORTED[0]
sr = 4 + spot["seq"]
checks = [
    (15, spot["m"]["gmv"], "GMV"), (20, spot["m"]["margin"], "毛利率"),
    (24, spot["m"]["turn"], "周转"), (28, spot["m"]["share"], "占比"),
]
for col, exp, name in checks:
    got = ws_sku.cell(row=sr, column=col).value
    if got is None or abs(float(got) - float(exp)) > (0.02 if name in ("GMV",) else 1e-6):
        sem_errors.append(f"{spot['code']} {name}: {got} != {exp}")
# 5) 边界判例在交付物中的表现
boundary_check = {}
for code, note in BOUNDARY_NOTES.items():
    s = SKU_BY_CODE[code]
    boundary_check[code] = {"verdict": s["verdict"], "note": note}
# 绿+汰换标记复核案例
green_flagged = [s["code"] for s in SKUS_SORTED
                 if s["verdict"] == "绿" and s["flag"] == "是"]
# 6) 分布断言
assert len(SKUS_SORTED) == 96
assert verd["红"] >= 8 and verd["红"] <= 26, verd
assert verd["黄"] >= 15 and verd["黄"] <= 45, verd
assert verd["绿"] >= 30, verd
assert actc["汰换"] == verd["红"]
assert len(green_flagged) >= 1
assert len(group_list) >= 12
assert len(CONFLICT_NOTES) == 10
assert conflict_cnt == 10, conflict_cnt
# 品类判定分布记录
cat_verdicts = {c: CAT_AGG[c]["verdict"] for c in CAT_ORDER}
band_verdicts = {b: BAND_AGG[b]["verdict"] for b in PB_ORDER}

# ============================================================
# 十二、stats.json + 禁词扫描 + 断言汇总
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "monitor_month": MONITOR_MONTH,
    "period": {"start": MONITOR_START.isoformat(), "end": MONITOR_END.isoformat(),
               "days": MONITOR_DAYS},
    "report_date": REPORT_DATE.isoformat(),
    "scale": {"skus": 96, "channels": 5, "categories": 6, "price_bands": 5,
              "listings": len(LISTINGS), "groups": len(group_list)},
    "totals": {
        "gmv": float(TOTAL_GMV), "qty": tot_qty, "cogs": float(tot_cogs),
        "gross": float(tot_gross), "margin": float(overall_margin),
        "ret_amt": float(tot_ret_amt), "ret_rate": float(ret_rate_all),
        "avg_turn": float(overall_turn), "avail_mean": float(avail_mean),
        "top1_share": float(top1_share), "top10_share": float(top10),
    },
    "verdicts": dict(verd),
    "actions": dict(actc),
    "new": {"count": new_cnt_all, "gmv_share": float(new_share_all)},
    "old": {"count": old_cnt_all, "gmv_share": float(old_share_all)},
    "conflict_skus": conflict_cnt,
    "multi_channel_skus": sum(1 for s in SKUS_SORTED if s["n_ch"] >= 3),
    "overlap": {f"{a}-{b}": float(CUR_OVERLAP[(a, b)])
                for i, a in enumerate(CH_ORDER) for b in CH_ORDER[i + 1:]},
    "overlap_min": float(ov_min),
    "overlap_max": float(ov_max),
    "category_verdicts": cat_verdicts,
    "band_verdicts": band_verdicts,
    "category_agg": {c: {"sku": CAT_AGG[c]["sku"], "gmv": float(CAT_AGG[c]["gmv"]),
                        "margin": float(CAT_AGG[c]["margin"]),
                        "verdict": CAT_AGG[c]["verdict"]} for c in CAT_ORDER},
    "channel_agg": {c: {"sku": CHAN_AGG[c]["sku"], "gmv": float(CHAN_AGG[c]["gmv"]),
                        "margin": float(CHAN_AGG[c]["margin"]),
                        "avg_overlap": float(CHAN_AGG[c]["avg_ov"]),
                        "conflicts": CHAN_AGG[c]["conflict_cnt"]}
                    for c in CH_ORDER},
    "boundary_cases": boundary_check,
    "green_flagged_recheck": green_flagged,
    "conflict_notes": CONFLICT_NOTES,
    "flagged_replace": sum(1 for s in SKUS_SORTED if s["flag"] == "是"),
    "attachments": [
        "附件01_商品组合监控任务总账.xlsx",
        "附件02_商品组合健康监控口径与判定规范.xlsx",
        "附件03_SKU商品主数据台账.xlsx",
        "附件04_SKU月度经营与库存台账.xlsx",
        "附件05_渠道铺货与重叠关系台账.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_全渠道商品组合月度健康监控底稿.xlsx",
    "formula_cells": len(expected),
    "semantic_errors": sem_errors,
    "cache_errors": errors,
    "assertions": {
        "sku_count_96": len(SKUS_SORTED) == 96,
        "listing_sum_qty": sum(s["n_ch"] for s in SKUS_SORTED) == len(LISTINGS),
        "per_sku_gmv_closure": all(
            q2(sum(r["gmv"] for r in s["channels"])) == s["m"]["gmv"]
            for s in SKUS_SORTED),
        "per_sku_qty_closure": all(
            sum(r["qty"] for r in s["channels"]) == s["qty"]
            for s in SKUS_SORTED),
        "total_gmv_range": Decimal("8000000") < TOTAL_GMV < Decimal("14000000"),
        "verdict_red_range": 8 <= verd["红"] <= 26,
        "verdict_yellow_range": 15 <= verd["黄"] <= 45,
        "verdict_green_min": verd["绿"] >= 30,
        "action_replace_eq_red": actc["汰换"] == verd["红"],
        "green_flagged_exists": len(green_flagged) >= 1,
        "groups_min": len(group_list) >= 12,
        "conflicts_exact": conflict_cnt == 10,
        "boundary_cases_7": len(BOUNDARY_NOTES) == 7,
        "overlap_range": 0.08 <= float(ov_min) and float(ov_max) <= 0.85,
        "feed_not_green": CAT_AGG["FEED"]["verdict"] != "绿",
        "cache_verify_clean": len(errors) == 0,
        "semantic_clean": len(sem_errors) == 0,
    },
}
# 逐SKU GMV=Σ渠道GMV 校验（分位闭合）
bad = [s["code"] for s in SKUS_SORTED
       if q2(sum(r["gmv"] for r in s["channels"])) != s["m"]["gmv"]]
assert not bad, bad[:5]
badq = [s["code"] for s in SKUS_SORTED
        if sum(r["qty"] for r in s["channels"]) != s["qty"]]
assert not badq, badq[:5]
# 负毛利渠道行统计（如实记录）
neg_rows = sum(1 for r in LISTINGS
               if q2(D(r["gmv"]) - D(r["qty"]) * SKU_BY_CODE[r["sku"]]["cost"]) < 0)
stats["negative_channel_gross_rows"] = neg_rows

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=2, default=str)

# 禁词扫描（全部xlsx XML）
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
hits = []
for root_dir in (ATT, DEL):
    for fn in os.listdir(root_dir):
        if not fn.endswith(".xlsx"):
            continue
        path = os.path.join(root_dir, fn)
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.endswith(".xml"):
                    txt = zf.read(name).decode("utf-8", "ignore")
                    for w in BANNED:
                        if w in txt:
                            hits.append((fn, name, w))
assert not hits, hits
stats["banned_scan"] = "clean"
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=2, default=str)

print("=" * 60)
print("gen_data DONE")
print(f"SKUs={len(SKUS_SORTED)} listings={len(LISTINGS)} groups={len(group_list)}")
print(f"TOTAL_GMV={TOTAL_GMV} qty={tot_qty} gross={tot_gross} margin={overall_margin}")
print(f"verdicts={dict(verd)} actions={dict(actc)}")
print(f"conflicts={conflict_cnt} overlap[{stats['overlap_min']},{stats['overlap_max']}]")
print(f"cat_verdicts={cat_verdicts}")
print(f"band_verdicts={band_verdicts}")
print(f"formula_cells={len(expected)} cache_errors={len(errors)} sem_errors={sem_errors}")
print(f"neg_channel_rows={neg_rows} green_flagged={green_flagged}")
print(f"boundary={ {k: v['verdict'] for k, v in boundary_check.items()} }")

