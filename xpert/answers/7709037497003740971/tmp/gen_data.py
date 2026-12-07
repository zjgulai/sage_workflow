#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037497003740971 商品上架发布工作流 > 配置商品价格库存（P2，meta_hit=false）
场景：棉朵BloomBaby 2027 年 618 / 双11 两个大促的价格库存专项配置——
      48 个在售 SKU × 2 个大促 = 96 个配置单元格，覆盖促销价合规校验
      （MAP底价 / 折扣深度上限 / 促销毛利率下限）、促销库存隔离与库存深度配置、
      常态库存守卫、五层归集闭合校验与结构化配置底稿输出。
      与同 s3 常态上新定价题区隔：本题全部为既有 SKU 的大促专项配置，无新品成本加成/竞品对标逻辑。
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
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, localcontext
from fractions import Fraction

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037497003740971"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CONFIG_DATE = date(2026, 12, 4)          # 配置基准日（2026-12-04）
REVIEW_DATE = date(2026, 12, 18)
APPROVE_DATE = date(2026, 12, 25)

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
DEPTH_FMT = "0.00"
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


def ceil_cent(x):
    """向上取到 0.01 元（Decimal 精确）。"""
    return (Decimal(x) * 100).to_integral_value(rounding="ROUND_CEILING") / Decimal(100)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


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

# ============================================================
# 二、大促活动、品类与价格库存规则常量
# ============================================================
PROMOS = [
    dict(code="A618", name="2027年618大促", start=date(2027, 6, 18), end=date(2027, 6, 20),
         days=3, lift=(Decimal("1.6"), Decimal("3.2")), theme="年中大促·全家囤货季"),
    dict(code="A1111", name="2027年双11大促", start=date(2027, 11, 11), end=date(2027, 11, 15),
         days=5, lift=(Decimal("2.6"), Decimal("5.2")), theme="年末大促·囤货清仓季"),
]
PROMO_BY_CODE = {p["code"]: p for p in PROMOS}
PROMO_CODES = [p["code"] for p in PROMOS]
N_PROMOS = len(PROMOS)

# 价格合规规则（附件02）
MAP_RATIO_LO = Decimal("0.72")     # MAP底价生成区间下限（常态售价倍数）
MAP_RATIO_HI = Decimal("0.80")     # MAP底价生成区间上限
DISCOUNT_CAP = Decimal("0.35")     # 促销折扣率上限 35%（恰=判合规）
MARGIN_FLOOR = Decimal("0.15")     # 促销毛利率下限 15%（恰=判合规）
DISCOUNT_FLOOR_RATIO = Decimal("0.65")   # 折扣下限对应价=常态售价×0.65
MARGIN_PRICE_DIV = Decimal("0.85")       # 毛利率15%对应最低价=成本价÷0.85
# 库存规则（附件05）
DEPTH_MULT = Decimal("1.5")         # 库存深度达标线=促销期天数×1.5
PROMO_NOTE = "大促专项配置"

# 品类：code, 名称, SKU数, 常态售价梯度, SKU编码前缀, 成本比区间, 常态日均销量区间,
#       常态库存周转天数区间, 安全库存天数区间
CATS = [
    ("DIAPER", "纸尿裤与湿巾", 8, [89, 99, 109, 129, 159, 189, 219, 259], "DZ",
     (Decimal("0.55"), Decimal("0.67")), (30, 110), (45, 75), (10, 16)),
    ("CARE", "婴童洗护", 7, [29, 39, 49, 69, 89, 119, 159], "XH",
     (Decimal("0.45"), Decimal("0.60")), (15, 80), (50, 80), (10, 16)),
    ("FEED", "喂养用品", 7, [39, 59, 79, 99, 129, 159, 199], "PY",
     (Decimal("0.50"), Decimal("0.62")), (12, 70), (45, 75), (10, 16)),
    ("SLEEP", "寝居用品", 7, [99, 129, 159, 199, 259, 329, 399], "QJ",
     (Decimal("0.58"), Decimal("0.68")), (8, 45), (50, 80), (10, 16)),
    ("APPAREL", "棉品服饰", 7, [49, 69, 89, 119, 149, 189], "MF",
     (Decimal("0.40"), Decimal("0.55")), (10, 60), (45, 75), (10, 16)),
    ("TOY", "益智玩具", 6, [39, 59, 79, 99, 129, 159], "WJ",
     (Decimal("0.45"), Decimal("0.58")), (10, 55), (50, 80), (10, 16)),
    ("MATER", "孕产用品", 6, [59, 79, 99, 129, 169, 199], "YF",
     (Decimal("0.50"), Decimal("0.62")), (8, 50), (50, 80), (10, 16)),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert sum(c[2] for c in CATS) == 48
N_SKUS = 48
N_CELLS = N_SKUS * N_PROMOS   # 96

NAME_POOLS = {
    "DIAPER": ["云柔极薄纸尿裤NB码26片装", "AirFit通风纸尿裤M码76片", "柔睡安睡裤L码4片",
               "婴儿纸尿裤XXL码48片", "棉朵小森林纸尿裤S码52片", "夜用长效纸尿裤XL码28片",
               "云柔裤拉拉裤XXXL码22片", "AirFit轻享版纸尿裤L码44片"],
    "CARE": ["婴儿云朵洗发沐浴二合一300ml", "宝宝护臀膏45g", "婴童保湿乳霜100ml",
             "婴儿润肤乳200ml", "宝宝牙胶清洁纱布巾", "婴童防晒乳50ml", "宝宝洗衣液1L"],
    "FEED": ["宽口径玻璃奶瓶240ml", "硅胶奶嘴Y孔单只装", "储奶袋30片装",
             "防胀气奶瓶150ml", "奶瓶刷替换头3只装", "辅食碗吸盘款2只", "恒温水壶350ml"],
    "SLEEP": ["婴儿纯棉连体睡袋4-24月", "云朵安抚巾3条装", "婴儿床围防撞套",
              "纯棉襁褓包巾大码", "婴儿凉感枕巾", "云朵睡袋春秋款6-12月", "婴儿床品四件套"],
    "APPAREL": ["纯棉新生儿包屁衣3件装", "婴儿哈衣云朵刺绣", "宝宝纱布连体衣12月",
                "纯棉爬服两件套", "婴儿袜子5双礼盒", "云朵连体衣3-6月", "宝宝防踢被纯棉"],
    "TOY": ["布书早教套装", "硅胶摇铃安抚玩具", "蒙氏几何积木40粒", "婴儿布偶安抚兔",
            "早教认知卡套装", "硅胶咬胶套装3支"],
    "MATER": ["孕妇托腹裤M码", "哺乳文胸无钢圈", "待产包入院必备26件", "孕妇托腹带",
              "产后收腹带XL", "孕妇枕U型护腰"],
}
for _c in CATS:
    assert len(NAME_POOLS[_c[0]]) == _c[2]

# ============================================================
# 三、SKU 主数据生成（常态价/成本/MAP/库存三件套/常态日均销量）
# ============================================================
def gen_skus():
    rng = random.Random(20261204)
    skus = []
    seq = 0
    for c in CATS:
        code, cname, cnt, ladder, prefix, crange, d0range, sdays_rng, sdays_safe = c
        for i in range(cnt):
            seq += 1
            price = Decimal(str(rng.choice(ladder)))
            cost = q2(price * D(rng.uniform(float(crange[0]), float(crange[1]))))
            map_p = q2(price * D(rng.uniform(float(MAP_RATIO_LO), float(MAP_RATIO_HI))))
            assert cost < map_p < price, (code, price, cost, map_p)
            d0 = rng.randint(*d0range)
            sdays = D(rng.uniform(float(sdays_rng[0]), float(sdays_rng[1])))
            total = int((D(d0) * sdays).to_integral_value(rounding="ROUND_HALF_UP"))
            safety = int((D(d0) * D(rng.uniform(float(sdays_safe[0]), float(sdays_safe[1]))))
                         .to_integral_value(rounding="ROUND_CEILING"))
            skus.append(dict(
                idx=seq - 1, sku=f"{prefix}-{seq:03d}", name=NAME_POOLS[code][i],
                cat=code, cat_name=cname, price=price, cost=cost, map_p=map_p,
                total=total, safety=safety, d0=d0,
            ))
    assert len(skus) == N_SKUS
    return skus


SKUS = gen_skus()
SKU_BY_IDX = {s["idx"]: s for s in SKUS}

# ============================================================
# 四、促销活动价格与库存计划生成（SKU×活动 = 96 单元格）
# ============================================================
def gen_cells():
    """每个 SKU×活动 生成：拟定促销价、促销隔离库存、日均预计销量。"""
    rng = random.Random(20261111)
    cells = []
    for s in SKUS:
        for pi, p in enumerate(PROMOS):
            n = p["days"]
            lift = D(rng.uniform(float(p["lift"][0]), float(p["lift"][1])))
            d1 = max(1, int((D(s["d0"]) * lift).to_integral_value(rounding="ROUND_HALF_UP")))
            v = q2(s["price"] * D(rng.uniform(0.76, 0.94)))
            v = min(v, q2(s["price"] * D("0.97")))
            depth_target = D(rng.uniform(1.6, 2.4))
            iso = int((D(d1) * n * depth_target).to_integral_value(rounding="ROUND_CEILING"))
            cells.append(dict(sku_idx=s["idx"], promo=p["code"], price=v,
                              iso=iso, d1=d1, days=n,
                              note="常规大促配置"))
    assert len(cells) == N_CELLS
    return cells


CELLS = gen_cells()
CELL_BY_KEY = {(c["sku_idx"], c["promo"]): c for c in CELLS}

# ============================================================
# 五、单元格派生指标计算（与交付物公式同口径）
# ============================================================
def cell_metrics(c):
    """返回单元格全部派生指标；判定口径与附件02/05一致：比率先 ROUND_HALF_UP 6dp 再比阈值。"""
    s = SKU_BY_IDX[c["sku_idx"]]
    p = PROMO_BY_CODE[c["promo"]]
    price = c["price"]
    qty = c["d1"] * p["days"]                       # 促销期预计销量（件）
    sales = q2(price * D(qty))                       # 促销期预计销售额（元）
    margin_amt = q2((price - s["cost"]) * D(qty))    # 促销期预计毛利额（元）
    discount = q6((s["price"] - price) / s["price"]) if s["price"] else Decimal("0")
    margin_rate = q6((price - s["cost"]) / price) if price else Decimal("0")
    depth = q2(D(c["iso"]) / D(c["d1"])) if c["d1"] else Decimal("0")
    depth_line = q2(D(p["days"]) * DEPTH_MULT)       # 618→4.50，双11→7.50
    norm_avail = s["total"] - c["iso"]               # 该促销期常态可售库存
    norm_days = q2(D(norm_avail) / D(s["d0"])) if s["d0"] else Decimal("0")
    # 价格三项子判定（恰压线判合规/达标侧）
    map_ok = price >= s["map_p"]
    disc_ok = discount <= DISCOUNT_CAP
    marg_ok = margin_rate >= MARGIN_FLOOR
    price_ok = map_ok and disc_ok and marg_ok
    depth_ok = depth >= depth_line
    safe_ok = norm_avail >= s["safety"]
    # 合规下限价 = MAX(MAP底价, 折扣下限价, 毛利下限价)；三项均向上取分保证严格达标
    floor_price = max(s["map_p"],
                      ceil_cent(D(s["price"]) * DISCOUNT_FLOOR_RATIO),
                      ceil_cent(D(s["cost"]) / MARGIN_PRICE_DIV))
    return dict(
        qty=qty, sales=sales, margin_amt=margin_amt,
        discount=discount, margin_rate=margin_rate, depth=depth,
        depth_line=depth_line, norm_avail=norm_avail, norm_days=norm_days,
        map_ok=map_ok, disc_ok=disc_ok, marg_ok=marg_ok, price_ok=price_ok,
        depth_ok=depth_ok, safe_ok=safe_ok, floor_price=floor_price,
    )


def price_verdict_text(m):
    bad = []
    if not m["map_ok"]:
        bad.append("促销价低于MAP底价")
    if not m["disc_ok"]:
        bad.append("折扣率超35%上限")
    if not m["marg_ok"]:
        bad.append("促销毛利率低于15%下限")
    return "；".join(bad) if bad else ""


def cell_exception_text(c, m):
    """异常类型汇总文本（价格/深度/常态守卫）。"""
    parts = []
    pv = price_verdict_text(m)
    if pv:
        parts.append("价格不合规:" + pv)
    if not m["depth_ok"]:
        parts.append(f"库存深度不足(深度{m['depth']}天<{m['depth_line']}天)")
    if not m["safe_ok"]:
        parts.append("常态可售库存低于安全库存")
    return "；".join(parts)


for c in CELLS:
    c.update(cell_metrics(c))
    c["verdict_price"] = "价格合规" if c["price_ok"] else "价格不合规"
    c["verdict_depth"] = "深度达标" if c["depth_ok"] else "深度不足"
    c["verdict_safe"] = "常态安全" if c["safe_ok"] else "侵占安全库存"
    c["exception"] = cell_exception_text(c, c)

# ============================================================
# 五·补、浮点一致性工具（B7 判例搜索与后续审计共用）
# ============================================================
def _q(digits):
    return Decimal(1).scaleb(-digits)


def fp_round_agrees(num, den, digits):
    """num/den 的 Decimal 精确 ROUND_HALF_UP 结果 vs float(num)/float(den) 经 Decimal 再舍入的结果。"""
    with localcontext() as ctx:
        ctx.prec = 50
        exact = (num / den).quantize(_q(digits), rounding=ROUND_HALF_UP)
    fv = float(num) / float(den)
    approx = Decimal(fv).quantize(_q(digits), rounding=ROUND_HALF_UP)
    return exact == approx


# ============================================================
# 六、边界判例与违规注入工程
# ============================================================
def set_cell(sku_idx, promo, **kw):
    ENGINEERED_CELLS.add((sku_idx, promo))
    c = CELL_BY_KEY[(sku_idx, promo)]
    c.update(kw)
    c.update(cell_metrics(c))
    c["verdict_price"] = "价格合规" if c["price_ok"] else "价格不合规"
    c["verdict_depth"] = "深度达标" if c["depth_ok"] else "深度不足"
    c["verdict_safe"] = "常态安全" if c["safe_ok"] else "侵占安全库存"
    c["exception"] = cell_exception_text(c, c)


def set_sku(sku_idx, **kw):
    _mark_engineered(sku_idx)
    s = SKU_BY_IDX[sku_idx]
    s.update(kw)
    # SKU 主数据变更后重算其全部单元格
    for c in CELLS:
        if c["sku_idx"] == sku_idx:
            c.update(cell_metrics(c))
            c["verdict_price"] = "价格合规" if c["price_ok"] else "价格不合规"
            c["verdict_depth"] = "深度达标" if c["depth_ok"] else "深度不足"
            c["verdict_safe"] = "常态安全" if c["safe_ok"] else "侵占安全库存"
            c["exception"] = cell_exception_text(c, c)


BOUNDARY = {}   # 判例名 -> (sku_idx, promo)
ENGINEERED_CELLS = set()   # 被工程改写的单元格（B7 舍入判例避开）


def _mark_engineered(sku_idx):
    for p in PROMO_CODES:
        ENGINEERED_CELLS.add((sku_idx, p))


# --- B1：618 促销价恰=MAP底价（idx0 DIAPER，SKU 序号1）---
set_sku(0, price=Decimal("189.00"), cost=Decimal("113.40"), map_p=Decimal("151.20"),
        total=2600, safety=500, d0=40)
set_cell(0, "A618", price=Decimal("151.20"), iso=640, d1=120, note="618年中大促主推")
set_cell(0, "A1111", price=Decimal("154.98"), iso=1700, d1=220, note="双11年末大促主推")
BOUNDARY["map_exact_618"] = (0, "A618")

# --- B2：双11 折扣率恰=35%（idx15 FEED，SKU 序号16）---
set_sku(15, price=Decimal("199.00"), cost=Decimal("105.00"), map_p=Decimal("120.00"),
        total=2400, safety=480, d0=45)
set_cell(15, "A618", price=q2(Decimal("199.00") * Decimal("0.85")), iso=560, d1=110,
         note="618年中大促主推")
set_cell(15, "A1111", price=Decimal("129.35"), iso=1750, d1=230, note="双11折扣率恰压线上限")
BOUNDARY["discount_exact_1111"] = (15, "A1111")

# --- B3：618 促销毛利率恰=15%（idx22 SLEEP，SKU 序号23）---
set_sku(22, price=Decimal("129.00"), cost=Decimal("85.00"), map_p=Decimal("96.75"),
        total=1100, safety=300, d0=22)
set_cell(22, "A618", price=Decimal("100.00"), iso=260, d1=48, note="618毛利率恰压线下限")
set_cell(22, "A1111", price=Decimal("110.00"), iso=760, d1=95, note="双11年末大促主推")
BOUNDARY["margin_exact_618"] = (22, "A618")

# --- B4：双11 库存深度恰=7.50天=期天数×1.5（idx8 CARE）---
set_sku(8, price=Decimal("99.00"), cost=Decimal("55.00"), map_p=Decimal("75.00"),
        total=1600, safety=380, d0=30)
set_cell(8, "A618", price=Decimal("85.00"), iso=330, d1=70, note="618年中大促主推")
set_cell(8, "A1111", price=Decimal("81.00"), iso=300, d1=40, note="双11库存深度恰压线")
BOUNDARY["depth_exact_1111"] = (8, "A1111")

# --- B5：618 库存深度恰=4.50天；双11 深度恰=7.50天（idx30 APPAREL）---
set_sku(30, price=Decimal("119.00"), cost=Decimal("62.00"), map_p=Decimal("90.00"),
        total=1400, safety=320, d0=26)
set_cell(30, "A618", price=Decimal("98.00"), iso=270, d1=60, note="618库存深度恰压线")
set_cell(30, "A1111", price=Decimal("102.00"), iso=900, d1=120, note="双11库存深度恰压线")
BOUNDARY["depth_exact_618"] = (30, "A618")
BOUNDARY["depth_exact_1111_b"] = (30, "A1111")

# --- B6：618 常态可售恰=安全库存（idx36 TOY）；双11 同 SKU 侵占安全库存+深度不足 ---
set_sku(36, price=Decimal("79.00"), cost=Decimal("42.00"), map_p=Decimal("60.00"),
        total=1000, safety=500, d0=25)
set_cell(36, "A618", price=Decimal("65.00"), iso=500, d1=80, note="618常态可售恰=安全库存")
set_cell(36, "A1111", price=Decimal("68.00"), iso=600, d1=150, note="双11隔离加大致常态可售不足")
BOUNDARY["safety_exact_618"] = (36, "A618")

# --- 违规注入：MAP 违规 ×3 ---
set_cell(2, "A1111", price=q2(SKU_BY_IDX[2]["map_p"] * Decimal("0.97")), note="双11拟定价低于MAP底价")
set_cell(9, "A618", price=q2(SKU_BY_IDX[9]["map_p"] * Decimal("0.96")), note="618拟定价低于MAP底价")
set_cell(40, "A1111", price=q2(SKU_BY_IDX[40]["map_p"] * Decimal("0.95")), note="双11拟定价低于MAP底价")

# --- 违规注入：折扣率超 35% ×2 ---
set_cell(17, "A618", price=q2(SKU_BY_IDX[17]["price"] * Decimal("0.63")), note="618深度折扣超上限")
set_cell(33, "A1111", price=q2(SKU_BY_IDX[33]["price"] * Decimal("0.62")), note="双11深度折扣超上限")

# --- 违规注入：毛利率低于 15%（MAP/折扣均合规的独立毛利违规）×2 ---
set_sku(5, cost=q2(SKU_BY_IDX[5]["price"] * Decimal("0.66")),
        map_p=q2(SKU_BY_IDX[5]["price"] * Decimal("0.74")))
set_cell(5, "A1111", price=q2(SKU_BY_IDX[5]["price"] * Decimal("0.77")), note="双11毛利率贴近下限")
set_sku(26, cost=q2(SKU_BY_IDX[26]["price"] * Decimal("0.67")),
        map_p=q2(SKU_BY_IDX[26]["price"] * Decimal("0.75")))
set_cell(26, "A618", price=q2(SKU_BY_IDX[26]["price"] * Decimal("0.78")), note="618毛利率贴近下限")

# --- 违规注入：库存深度不足 ×4 ---
set_cell(11, "A618", iso=300, d1=90, note="618隔离库存不足致深度不达标")
set_cell(19, "A1111", iso=1000, d1=200, note="双11隔离库存不足致深度不达标")
set_cell(44, "A618", iso=160, d1=50, note="618隔离库存不足致深度不达标")
set_cell(3, "A1111", iso=1500, d1=300, note="双11隔离库存不足致深度不达标")

# --- 违规注入：常态可售低于安全库存（侵占）×3 ---
set_cell(13, "A1111", iso=int(SKU_BY_IDX[13]["total"] - SKU_BY_IDX[13]["safety"] + 60),
         note="双11隔离过量侵占常态安全库存")
set_cell(27, "A1111", iso=int(SKU_BY_IDX[27]["total"] - SKU_BY_IDX[27]["safety"] + 80),
         note="双11隔离过量侵占常态安全库存")
set_cell(45, "A618", iso=int(SKU_BY_IDX[45]["total"] - SKU_BY_IDX[45]["safety"] + 50),
         note="618隔离过量侵占常态安全库存")

# --- B7：折扣率 0.005 舍入边界判例（确定性构造）---
# 构造原理：折扣率=(常态价-促销价)/常态价，分子分母均为分位金额。
# 要使比率×10^6 的最简分数分母恰为2（第7位小数=5），需常态价(分)含2^7因子——
# 即常态价为32元整数倍（如128.00→12800分=2^9×5^2）。取 A=1300（≡4 mod 8）时
# scaled=1300×10^6/12800=101562.5 恰为 .5 边界，ROUND_HALF_UP→0.101563。
# idx41（TOY末位SKU）全字段受控重设，保证两单元格均合规、深度/常态天数浮点一致。
set_sku(41, price=Decimal("128.00"), cost=Decimal("70.00"), map_p=Decimal("95.00"),
        total=2000, safety=400, d0=40)
set_cell(41, "A618", price=Decimal("118.00"), iso=600, d1=80, note="618年中大促主推")
set_cell(41, "A1111", price=Decimal("115.00"), iso=900, d1=100, note="双11折扣率0.005舍入边界")
_b7 = CELL_BY_KEY[(41, "A1111")]
assert _b7["discount"] == Decimal("0.101563"), f"B7折扣率舍入异常: {_b7['discount']}"
_raw = Fraction(int(SKU_BY_IDX[41]["price"] * 100) - int(_b7["price"] * 100),
                int(SKU_BY_IDX[41]["price"] * 100)) * 10 ** 6
assert _raw.denominator == 2, "B7舍入边界复核失败"
assert fp_round_agrees(SKU_BY_IDX[41]["price"] - _b7["price"], SKU_BY_IDX[41]["price"], 6), \
    "B7折扣率浮点路径分歧"
assert fp_round_agrees(_b7["price"] - SKU_BY_IDX[41]["cost"], _b7["price"], 6), \
    "B7毛利率浮点路径分歧"
assert fp_round_agrees(D(_b7["iso"]), D(_b7["d1"]), 2), "B7深度浮点路径分歧"
assert fp_round_agrees(D(_b7["norm_avail"]), D(SKU_BY_IDX[41]["d0"]), 2), "B7常态天数浮点分歧"
assert _b7["price_ok"] and _b7["depth_ok"] and _b7["safe_ok"], "B7单元格应全合规"
BOUNDARY["rounding_005"] = (41, "A1111")

# ============================================================
# 六·补、计划备注中性化 + OOXML/Excel 浮点一致性审计
#    必须先于附件与交付物生成：附件04明细与底稿共用最终 note/iso。
#    ROUND 公式缓存按 Decimal 精确语义写入；此处模拟 IEEE 双精度路径，
#    仅当真值落在舍入边界附近时浮点才可能与精确语义分歧，逐一排查。
# ============================================================
NOTE_POOL = ["大促主推款", "清仓加速款", "库存倾斜款", "活动引流款", "年末备货款",
             "流量款", "利润款", "礼盒搭配款", "趋势备货款", "常规大促配置"]
_nrng = random.Random(20261215)
for _c in CELLS:
    _c["note"] = NOTE_POOL[_nrng.randrange(len(NOTE_POOL))]

# 深度天数 ROUND(...,2)：浮点分歧单元格自动微调隔离库存修复（保持深度判定不变；
# 判例单元格不参与微调，由下方断言保证其天然一致）
_bd_keys = {(v[0], v[1]) for v in BOUNDARY.values()}
_depth_fixed = 0
for _c in CELLS:
    if (_c["sku_idx"], _c["promo"]) in _bd_keys:
        continue
    if fp_round_agrees(D(_c["iso"]), D(_c["d1"]), 2):
        continue
    _fixed = False
    for _delta in (1, 2, 3, 5, 8, 13, 21, 34, 55, -1, -2, -3, -5, -8, -13, -21, -34, -55):
        _iso2 = _c["iso"] + _delta
        if _iso2 <= 0:
            continue
        _m2 = cell_metrics(dict(_c, iso=_iso2))
        if _m2["depth_ok"] != _c["depth_ok"]:
            continue
        if fp_round_agrees(D(_iso2), D(_c["d1"]), 2):
            _c["iso"] = _iso2
            _c.update(cell_metrics(_c))
            _c["verdict_depth"] = "深度达标" if _c["depth_ok"] else "深度不足"
            _c["verdict_safe"] = "常态安全" if _c["safe_ok"] else "侵占安全库存"
            _c["verdict_price"] = "价格合规" if _c["price_ok"] else "价格不合规"
            _c["exception"] = cell_exception_text(_c, _c)
            _fixed = True
            _depth_fixed += 1
            break
    assert _fixed, f"深度浮点分歧无法修复: sku={_c['sku_idx']} promo={_c['promo']}"
print("depth fp fixes:", _depth_fixed)

# 判例单元格的深度 ROUND(...,2) 必须天然一致（不参与微调）
for _k in sorted(_bd_keys):
    _c = CELL_BY_KEY[_k]
    assert fp_round_agrees(D(_c["iso"]), D(_c["d1"]), 2), f"判例深度浮点分歧: {_k}"

# 其余单元格级 ROUND 公式逐一审计（折扣率/毛利率 6dp、常态天数 2dp），必须零分歧
_fp_warnings = []
for _c in CELLS:
    s = SKU_BY_IDX[_c["sku_idx"]]
    if not fp_round_agrees(s["price"] - _c["price"], s["price"], 6):
        _fp_warnings.append(("discount", _c["sku_idx"], _c["promo"]))
    if not fp_round_agrees(_c["price"] - s["cost"], _c["price"], 6):
        _fp_warnings.append(("margin", _c["sku_idx"], _c["promo"]))
    if not fp_round_agrees(D(_c["norm_avail"]), D(s["d0"]), 2):
        _fp_warnings.append(("norm_days", _c["sku_idx"], _c["promo"]))
assert not _fp_warnings, f"单元格浮点分歧未修复: {_fp_warnings}"
print("cell fp audit clean")

# ============================================================
# 七、多维聚合（SKU / 品类×活动 / 活动 / 全公司）
# ============================================================
METRIC_KEYS = ["qty", "sales", "margin_amt", "iso_sum"]


def agg_cells(cells):
    return dict(
        count=len(cells),
        qty=sum(c["qty"] for c in cells),
        sales=q2(sum(c["sales"] for c in cells)),
        margin_amt=q2(sum(c["margin_amt"] for c in cells)),
        iso_sum=sum(c["iso"] for c in cells),
        price_bad=sum(1 for c in cells if c["verdict_price"] == "价格不合规"),
        depth_bad=sum(1 for c in cells if c["verdict_depth"] == "深度不足"),
        safe_bad=sum(1 for c in cells if c["verdict_safe"] == "侵占安全库存"),
        depth_ok=sum(1 for c in cells if c["verdict_depth"] == "深度达标"),
    )


# SKU 层：每 SKU 两个活动单元格
sku_agg = {}
for s in SKUS:
    sku_agg[s["idx"]] = agg_cells([c for c in CELLS if c["sku_idx"] == s["idx"]])
# 品类×活动层：14 行
cp_agg = {}
for c in CATS:
    cat_idxs = {s["idx"] for s in SKUS if s["cat"] == c[0]}
    for p in PROMOS:
        cp_agg[(c[0], p["code"])] = agg_cells(
            [x for x in CELLS if x["sku_idx"] in cat_idxs and x["promo"] == p["code"]])
# 活动层
promo_agg = {p["code"]: agg_cells([c for c in CELLS if c["promo"] == p["code"]]) for p in PROMOS}
# 全公司层
total_agg = agg_cells(CELLS)
TOTAL_SKU_ISO = {p: sum(c["iso"] for c in CELLS if c["promo"] == p) for p in PROMO_CODES}
TOTAL_STOCK = sum(s["total"] for s in SKUS)
TOTAL_SAFETY = sum(s["safety"] for s in SKUS)

# SKU 级派生：SKU 判定（任一单元格存在异常即"存在异常配置"）
for s in SKUS:
    a = sku_agg[s["idx"]]
    s["verdict"] = "配置合规" if (a["price_bad"] == 0 and a["depth_bad"] == 0 and a["safe_bad"] == 0) \
        else "存在异常配置"

# 闭合断言：各层合计必须等于全公司
for layer_name, layer in [("sku", list(sku_agg.values())),
                          ("catpromo", list(cp_agg.values())),
                          ("promo", list(promo_agg.values()))]:
    assert sum(a["count"] for a in layer) == N_CELLS, layer_name
    assert sum(a["qty"] for a in layer) == total_agg["qty"], layer_name
    assert q2(sum(a["sales"] for a in layer)) == total_agg["sales"], layer_name
    assert q2(sum(a["margin_amt"] for a in layer)) == total_agg["margin_amt"], layer_name
    assert sum(a["iso_sum"] for a in layer) == total_agg["iso_sum"], layer_name
    assert sum(a["price_bad"] for a in layer) == total_agg["price_bad"], layer_name
    assert sum(a["depth_bad"] for a in layer) == total_agg["depth_bad"], layer_name
    assert sum(a["safe_bad"] for a in layer) == total_agg["safe_bad"], layer_name

# 边界判例断言
_b = CELL_BY_KEY[BOUNDARY["map_exact_618"]]
assert _b["price"] == SKU_BY_IDX[0]["map_p"] and _b["price_ok"], "B1 MAP恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["discount_exact_1111"]]
assert _b["discount"] == Decimal("0.350000") and _b["disc_ok"], "B2 折扣恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["margin_exact_618"]]
assert _b["margin_rate"] == Decimal("0.150000") and _b["marg_ok"], "B3 毛利恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["depth_exact_618"]]
assert _b["depth"] == _b["depth_line"] == Decimal("4.50") and _b["depth_ok"], "B5a 深度恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["depth_exact_1111"]]
assert _b["depth"] == _b["depth_line"] == Decimal("7.50") and _b["depth_ok"], "B4 深度恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["depth_exact_1111_b"]]
assert _b["depth"] == _b["depth_line"] == Decimal("7.50") and _b["depth_ok"], "B5b 深度恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["safety_exact_618"]]
assert _b["norm_avail"] == SKU_BY_IDX[36]["safety"] and _b["safe_ok"], "B6 常态恰压线失败"
_b = CELL_BY_KEY[BOUNDARY["rounding_005"]]
_raw_disc = Fraction(int(SKU_BY_IDX[_b["sku_idx"]]["price"] * 100) - int(_b["price"] * 100),
                     int(SKU_BY_IDX[_b["sku_idx"]]["price"] * 100)) * 10 ** 6
assert _raw_disc.denominator == 2, "B7 舍入边界复核失败"

# 修正下限价自检：对每个单元格，下限价必须满足三项价格约束且低于常态售价
for c in CELLS:
    s = SKU_BY_IDX[c["sku_idx"]]
    fp = c["floor_price"]
    assert fp >= s["map_p"], (c["sku_idx"], c["promo"], "floor<MAP")
    assert q6((s["price"] - fp) / s["price"]) <= DISCOUNT_CAP, (c["sku_idx"], c["promo"], "floor折扣")
    assert q6((fp - s["cost"]) / fp) >= MARGIN_FLOOR, (c["sku_idx"], c["promo"], "floor毛利")
    assert fp < s["price"], (c["sku_idx"], c["promo"], "floor>=常态价")

# 统计摘要打印
print("cells:", N_CELLS, "| skus:", N_SKUS, "| cats:", len(CATS), "| promos:", N_PROMOS)
print("total qty:", total_agg["qty"], "| sales:", total_agg["sales"],
      "| margin:", total_agg["margin_amt"], "| iso:", total_agg["iso_sum"])
print("price_bad:", total_agg["price_bad"], "| depth_bad:", total_agg["depth_bad"],
      "| safe_bad:", total_agg["safe_bad"])
print("promo agg:", {p: (promo_agg[p]["qty"], promo_agg[p]["sales"]) for p in PROMO_CODES})
print("exception cells:", sum(1 for c in CELLS if c["exception"]))
print("boundary:", {k: v for k, v in BOUNDARY.items()})

# ============================================================
# 八、附件01 大促价格库存配置任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动总账"
act_rows = []
for p in PROMOS:
    act_rows.append([p["code"], p["name"], p["start"], p["end"], p["days"],
                     p["theme"], f"{N_SKUS}个SKU全量参与", "待配置"])
write_table(ws, 1, ["活动编码", "活动名称", "促销开始日期", "促销结束日期", "促销期天数",
                    "活动主题", "参与范围", "配置状态"], act_rows,
            fmts={3: DATE_FMT, 4: DATE_FMT, 5: INT_FMT},
            widths=[10, 18, 13, 13, 10, 22, 18, 10],
            title=f"{ENTITY} · 附件01 2027年大促活动总账（{N_PROMOS}个活动）",
            notes=["口径：本次专项为2027年618与双11两个大促的价格与库存配置；"
                   f"配置基准日{CONFIG_DATE.isoformat()}，全部{N_SKUS}个在售SKU参与两个活动，"
                   f"形成{N_CELLS}个SKU×活动配置单元格。"])
ws2 = wb.create_sheet("任务口径")
task_rows = [
    ["配置基准日", CONFIG_DATE.isoformat(), "配置对象", f"{N_SKUS}个在售SKU × {N_PROMOS}个大促 = {N_CELLS}个配置单元格"],
    ["品类范围", f"{len(CATS)}个商品中心标准品类（纸尿裤/洗护/喂养/寝居/服饰/玩具/孕产）",
     "价格口径", "常态售价/成本价/MAP底价见附件03，拟定促销价见附件04"],
    ["库存口径", "总库存/安全库存/常态日均销量见附件03；促销隔离库存与日均预计销量见附件04",
     "规则依据", "价格合规见附件02，库存隔离与深度判定见附件05"],
    ["复核节点", f"配置自查{date(2026,12,8).isoformat()}→商品中心复核{REVIEW_DATE.isoformat()}→总部终审{APPROVE_DATE.isoformat()}",
     "归集要求", "SKU→品类×活动→活动→全公司四层加总，差异必须为0"],
    ["责任部门", "商品中心价格库存组牵头，渠道运营与财务共享中心复核", "交付物", "单一Excel配置底稿（8表，真实公式可复算）"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 78, 14, 60],
            title=f"{ENTITY} · 附件01 大促价格库存专项配置任务总账",
            notes=["口径：本附件只提供活动档期与任务安排；判定阈值与计算口径见附件02/05，"
                   "SKU与促销明细事实见附件03/04，附件内不含任何测算结果。"])
wb.save(os.path.join(ATT, "附件01_大促价格库存配置任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 价格规则与合规规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价格合规规则"
rule_rows = [
    ["MAP底价校验", "拟定促销价 ≥ 该SKU的MAP底价（最低售价）", "不低于MAP底价；恰=MAP判合规",
     "防止大促价格击穿品牌最低售价承诺，维护全渠道价格体系"],
    ["折扣深度上限", "促销折扣率 =（常态售价-拟定促销价）÷常态售价 ≤ 35%", "折扣率不超过35%；恰=35%判合规",
     "限制单品最大让利幅度，防止低价倾销与串货套利"],
    ["促销毛利率下限", "促销毛利率 =（拟定促销价-成本价）÷拟定促销价 ≥ 15%", "毛利率不低于15%；恰=15%判合规",
     "保证大促期间单位毛利贡献为正且覆盖履约与投流成本"],
    ["价格精度", "拟定促销价与合规下限价均保留2位小数（0.01元）", "价格为0.01元整数倍且>成本价",
     "与电商后台价格字段精度一致，避免分位误差"],
    ["合规下限价", "合规下限价 = MAX(MAP底价, 常态售价×0.65向上取分, 成本价÷0.85向上取分)",
     "取三项约束的最大值；向上取分保证严格满足毛利下限",
     "违规SKU的修正基准：上调至不低于合规下限价即可同时满足三项约束"],
]
write_table(ws, 1, ["规则项", "计算口径", "判定阈值与边界", "规则目的"], rule_rows,
            widths=[14, 60, 34, 44],
            title=f"{ENTITY} · 附件02 大促价格合规规则（MAP/折扣/毛利三重校验）",
            notes=["口径：比率指标先按ROUND_HALF_UP保留6位小数再与阈值比较；"
                   "恰等于阈值按达标（合规）处理，严格大于/小于才判违规。"])
ws2 = wb.create_sheet("判定口径")
calc_rows = [
    ["促销折扣率", "（常态售价-拟定促销价）÷常态售价，ROUND_HALF_UP保留6位小数", "≤0.35判合规"],
    ["促销毛利率", "（拟定促销价-成本价）÷拟定促销价，ROUND_HALF_UP保留6位小数", "≥0.15判合规"],
    ["MAP底价校验", "拟定促销价与MAP底价直接比较（金额口径，不四舍五入）", "≥MAP底价判合规"],
    ["价格综合判定", "MAP/折扣/毛利三项全部合规才判价格合规，任一不合规判价格不合规",
     "三票否决制"],
    ["合规下限价", "MAX(MAP底价, 常态售价×0.65向上取0.01元, 成本价÷0.85向上取0.01元)",
     "三项约束的最小可行价；用于违规SKU的修正参考"],
    ["恰压线口径", "指标恰等于阈值按达标侧判定（折扣率=35%合规、毛利率=15%合规、价=MAP合规）",
     "闭区间归属，避免边界争议"],
]
write_table(ws2, 1, ["指标", "计算口径", "判定阈值"], calc_rows, widths=[16, 90, 40],
            title=f"{ENTITY} · 附件02 价格指标计算与判定口径")
wb.save(os.path.join(ATT, "附件02_价格规则与合规规范.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 SKU 价格库存主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for s in SKUS:
    sku_rows.append([s["sku"], s["name"], s["cat"], s["cat_name"], s["price"], s["cost"],
                     s["map_p"], s["total"], s["safety"], s["d0"]])
write_table(ws, 1, ["SKU编码", "商品名称", "品类编码", "品类名称", "常态售价元", "成本价元",
                    "MAP底价元", "总库存件", "安全库存件", "常态日均销量件"], sku_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[10, 30, 10, 12, 11, 10, 11, 10, 10, 14],
            title=f"{ENTITY} · 附件03 在售SKU价格库存主数据（{N_SKUS}个SKU）",
            notes=["口径：常态售价为日常售价；成本价为采购成本；MAP底价为全渠道最低售价承诺；"
                   "总库存为当前在库总量；安全库存为常态经营最低水位；常态日均销量为非促销期日均动销。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码", "商品中心SKU主数据编码，全局唯一，按品类+序号编排"],
    ["常态售价", "该SKU日常销售价（元，2位小数），大促前的基准价"],
    ["成本价", "该SKU单位采购成本（元，2位小数），用于毛利率测算"],
    ["MAP底价", "Minimum Advertised Price，品牌最低售价承诺（元，2位小数），任何渠道促销价不得低于该值"],
    ["总库存件", "该SKU当前在库总件数（件），含常态可售与促销隔离两部分"],
    ["安全库存件", "常态经营最低库存水位（件），促销隔离不得使常态可售库存低于该值"],
    ["常态日均销量", "非促销期日均预计销量（件/天），用于常态库存天数参考"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 SKU主数据字段口径")
wb.save(os.path.join(ATT, "附件03_SKU价格库存主数据.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 促销活动价格与库存计划
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动档案"
act_rows = []
for p in PROMOS:
    act_rows.append([p["code"], p["name"], p["start"], p["end"], p["days"], p["theme"],
                     "全量SKU参与", "价格库存专项配置"])
write_table(ws, 1, ["活动编码", "活动名称", "促销开始日期", "促销结束日期", "促销期天数",
                    "活动主题", "参与范围", "配置类型"], act_rows,
            fmts={3: DATE_FMT, 4: DATE_FMT, 5: INT_FMT},
            widths=[10, 18, 13, 13, 10, 22, 14, 18],
            title=f"{ENTITY} · 附件04 2027年大促活动档案",
            notes=["口径：两个大促档期不重叠，先后执行；同一SKU在两个活动的促销隔离库存为分活动分别拨付的预留量。"])
ws2 = wb.create_sheet("价格库存计划")
plan_rows = []
for c in CELLS:
    s = SKU_BY_IDX[c["sku_idx"]]
    p = PROMO_BY_CODE[c["promo"]]
    plan_rows.append([s["sku"], s["name"], c["promo"], p["name"], p["start"], p["end"],
                      p["days"], c["price"], c["iso"], c["d1"], c["note"]])
write_table(ws2, 1, ["SKU编码", "商品名称", "活动编码", "活动名称", "促销开始日期",
                     "促销结束日期", "促销期天数", "拟定促销价元", "促销隔离库存件",
                     "日均预计销量件", "计划备注"], plan_rows,
            fmts={5: DATE_FMT, 6: DATE_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[10, 30, 10, 16, 13, 13, 10, 13, 14, 14, 30],
            title=f"{ENTITY} · 附件04 促销活动价格与库存计划明细（{N_CELLS}行=SKU×活动）",
            notes=["口径：拟定促销价为活动运营拟定值，是否合规以附件02规则复核为准；"
                   "促销隔离库存为该活动从总库存中隔离拨付的件数；日均预计销量为该活动期间日均动销预测。"])
wb.save(os.path.join(ATT, "附件04_促销活动价格与库存计划.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 库存隔离与深度判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "隔离口径"
iso_rows = [
    ["促销隔离库存", "为保障大促履约从总库存中隔离拨付的专用库存件数，按活动分别配置",
     "隔离库存不得挤占常态安全库存；两期活动隔离量分别核算"],
    ["常态可售库存", "常态可售库存 = 总库存件 - 该活动促销隔离库存件", "该活动期内常态渠道可售的理论库存"],
    ["常态安全库存", "安全库存为常态经营最低水位，任何活动配置不得使常态可售库存低于该值",
     "常态可售库存 ≥ 安全库存件判常态安全，恰=判常态安全"],
    ["库存深度", "库存深度（天）= 促销隔离库存件 ÷ 该活动日均预计销量件", "衡量隔离库存可支撑的销售天数"],
    ["深度达标线", "库存深度 ≥ 促销期天数 × 1.5 判深度达标（618→4.50天，双11→7.50天）",
     "覆盖促销期并留50%备货余量；恰=达标线判深度达标"],
    ["隔离占比参考", "促销隔离库存 ÷ 总库存件 参考区间30%~70%", "超出区间不直接判违规，仅作复核关注项"],
]
write_table(ws, 1, ["指标", "计算口径", "判定阈值与边界"], iso_rows,
            widths=[16, 70, 52],
            title=f"{ENTITY} · 附件05 促销库存隔离与深度判定规范",
            notes=["口径：深度天数保留2位小数；比率类指标先ROUND_HALF_UP再比较；"
                   "恰等于阈值按达标侧判定。"])
ws2 = wb.create_sheet("归集层级")
agg_rows = [
    ["L1 明细层", f"{N_CELLS}个SKU×活动配置单元格（附件04），字段级原始事实"],
    ["L2 SKU层", f"{N_SKUS}个SKU汇总：两个活动单元格合并为SKU总配置量"],
    ["L3 品类×活动层", f"{len(CATS)}品类×{N_PROMOS}活动={len(CATS) * N_PROMOS}行：品类内分活动汇总"],
    ["L4 活动层", f"{N_PROMOS}个大促活动汇总：全SKU该活动配置量"],
    ["L5 全公司层", "全部SKU×活动合计：所有指标必须与L1~L4各层一致"],
]
write_table(ws2, 1, ["归集层级", "归集内容"], agg_rows, widths=[18, 100],
            title=f"{ENTITY} · 附件05 配置归集层级规范（五层归集）")
ws3 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["配置单元格数", "明细96格=SKU层合计=品类×活动层合计=活动层合计=全公司合计", "计数精确相等"],
    ["促销期预计销量", "日均预计销量×促销期天数逐格计算后各层加总", "件数整数精确相等"],
    ["促销期预计销售额", "拟定促销价×促销期预计销量逐格计算后各层加总", "金额差异=0.00元"],
    ["促销期预计毛利额", "（拟定促销价-成本价）×促销期预计销量逐格计算后各层加总", "金额差异=0.00元"],
    ["促销隔离库存", "各活动隔离库存逐格加总后各层核对", "件数整数精确相等"],
    ["价格不合规数", "价格综合判定=价格不合规的单元格数各层加总", "计数精确相等"],
    ["深度不足数", "库存深度判定=深度不足的单元格数各层加总", "计数精确相等"],
    ["常态侵占数", "常态守卫判定=侵占安全库存的单元格数各层加总", "计数精确相等"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查附件04修正后重新归集", "金额容差0.00元"],
]
write_table(ws3, 1, ["校验指标", "闭合口径", "容差"], cl_rows, widths=[18, 80, 22],
            title=f"{ENTITY} · 附件05 归集闭合校验口径（八项指标×五层）")
ws4 = wb.create_sheet("异常判定与整改")
ex_rows = [
    ["价格不合规", "MAP底价/折扣上限/毛利下限任一不满足", "优先上调至合规下限价；仍不达标则退出该活动或申请特批"],
    ["库存深度不足", "库存深度 < 促销期天数×1.5", "加大该活动隔离库存拨付，或下调日均预计销量预测并复核补货计划"],
    ["常态安全库存侵占", "常态可售库存 < 安全库存件", "压缩该活动隔离库存，保证常态渠道不缺货"],
    ["深度充足但占比过高", "隔离库存÷总库存 > 70%", "复核是否存在超量备货，防止活动结束后库存积压"],
    ["归集不闭合", "任一层级差异≠0", "退回核对附件04明细，修正后重新归集"],
]
write_table(ws4, 1, ["异常类型", "判定口径", "处置建议"], ex_rows, widths=[22, 60, 66],
            title=f"{ENTITY} · 附件05 异常判定与整改建议分类")
wb.save(os.path.join(ATT, "附件05_库存隔离与深度判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十四、交付物：大促价格库存配置底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "促销价格库存配置结论总览"
ws_sku = wb.create_sheet("SKU价格库存主数据归集")
ws_det = wb.create_sheet("促销活动价格库存明细")
ws_exc = wb.create_sheet("异常配置清单")
ws_cp = wb.create_sheet("品类活动配置分析")
ws_pm = wb.create_sheet("活动维度测算")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("配置报告与建议")

DET = "'促销活动价格库存明细'"
SKU = "'SKU价格库存主数据归集'"
EXC = "'异常配置清单'"
CP = "'品类活动配置分析'"
PM = "'活动维度测算'"
CLS = "'归集闭合校验'"
SUM1 = "'促销价格库存配置结论总览'"

D_FIRST, D_LAST = 4, 4 + N_CELLS - 1          # 明细 4..99
SK_FIRST, SK_LAST = 4, 4 + N_SKUS - 1         # SKU 4..51
SK_TOT = SK_LAST + 1                          # 52
CP_FIRST, CP_LAST = 4, 4 + len(CATS) * N_PROMOS - 1   # 4..17
CP_TOT = CP_LAST + 1                          # 18
PM_FIRST, PM_LAST = 4, 4 + N_PROMOS - 1       # 4..5
PM_TOT = PM_LAST + 1                          # 6
CLS_FIRST = 4

DET_ROW = {}
for i, c in enumerate(CELLS):
    DET_ROW[(c["sku_idx"], c["promo"])] = D_FIRST + i

R_DET = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
R_SKU = lambda col: f"{SKU}!${col}${SK_FIRST}:${col}${SK_LAST}"
R_CP = lambda col: f"{CP}!${col}${CP_FIRST}:${col}${CP_LAST}"
R_PM = lambda col: f"{PM}!${col}${PM_FIRST}:${col}${PM_LAST}"

# ---- Sheet2 SKU价格库存主数据归集 ----
sku_head = ["SKU编码", "商品名称", "品类编码", "品类名称", "常态售价元", "成本价元",
            "MAP底价元", "总库存件", "安全库存件", "常态日均销量件",
            "618促销隔离库存件", "双11促销隔离库存件", "配置单元格数",
            "促销期预计销量合计", "促销期预计销售额合计", "促销期预计毛利额合计",
            "促销隔离库存合计", "价格不合规单元格数", "库存深度不足单元格数",
            "常态安全库存侵占单元格数", "SKU配置判定"]
for ccol, h in enumerate(sku_head, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1,
            value=f"{ENTITY} · SKU价格库存主数据归集（{N_SKUS}个SKU，两期活动合并口径）").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_head))
for ri, s in enumerate(SKUS, SK_FIRST):
    a = sku_agg[s["idx"]]
    code = s["sku"]
    vals = [
        code, s["name"], s["cat"], s["cat_name"], s["price"], s["cost"], s["map_p"],
        s["total"], s["safety"], s["d0"],
        (f"=SUMIFS({R_DET('Q')},{R_DET('A')},$A{ri},\"A618\")",
         sum(c["iso"] for c in CELLS if c["sku_idx"] == s["idx"] and c["promo"] == "A618")),
        (f"=SUMIFS({R_DET('Q')},{R_DET('A')},$A{ri},\"A1111\")",
         sum(c["iso"] for c in CELLS if c["sku_idx"] == s["idx"] and c["promo"] == "A1111")),
        (f"=COUNTIFS({R_DET('A')},$A{ri})", a["count"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('A')},$A{ri})", a["qty"]),
        (f"=SUMIFS({R_DET('T')},{R_DET('A')},$A{ri})", a["sales"]),
        (f"=SUMIFS({R_DET('U')},{R_DET('A')},$A{ri})", a["margin_amt"]),
        (f"=K{ri}+L{ri}", a["iso_sum"]),
        (f"=COUNTIFS({R_DET('A')},$A{ri},{R_DET('AB')},\"价格不合规\")", a["price_bad"]),
        (f"=COUNTIFS({R_DET('A')},$A{ri},{R_DET('AF')},\"深度不足\")", a["depth_bad"]),
        (f"=COUNTIFS({R_DET('A')},$A{ri},{R_DET('AI')},\"侵占安全库存\")", a["safe_bad"]),
        (f"=IF(R{ri}+S{ri}+T{ri}=0,\"配置合规\",\"存在异常配置\")", s["verdict"]),
    ]
    fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
            11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: NUM2_FMT,
            16: NUM2_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sku, ri, col, val, fmt=fmts.get(col))
# 合计行
for col, (f, cache, fmt) in enumerate([
        (None, "—", None), (None, "—", None), (None, "—", None), (None, "—", None),
        (None, "—", None), (None, "—", None), (None, "—", None),
        (f"=SUM(H{SK_FIRST}:H{SK_LAST})", TOTAL_STOCK, INT_FMT),
        (f"=SUM(I{SK_FIRST}:I{SK_LAST})", TOTAL_SAFETY, INT_FMT),
        (f"=SUM(J{SK_FIRST}:J{SK_LAST})", sum(s["d0"] for s in SKUS), INT_FMT),
        (f"=SUM(K{SK_FIRST}:K{SK_LAST})", TOTAL_SKU_ISO["A618"], INT_FMT),
        (f"=SUM(L{SK_FIRST}:L{SK_LAST})", TOTAL_SKU_ISO["A1111"], INT_FMT),
        (f"=SUM(M{SK_FIRST}:M{SK_LAST})", N_CELLS, INT_FMT),
        (f"=SUM(N{SK_FIRST}:N{SK_LAST})", total_agg["qty"], INT_FMT),
        (f"=SUM(O{SK_FIRST}:O{SK_LAST})", total_agg["sales"], NUM2_FMT),
        (f"=SUM(P{SK_FIRST}:P{SK_LAST})", total_agg["margin_amt"], NUM2_FMT),
        (f"=SUM(Q{SK_FIRST}:Q{SK_LAST})", total_agg["iso_sum"], INT_FMT),
        (f"=SUM(R{SK_FIRST}:R{SK_LAST})", total_agg["price_bad"], INT_FMT),
        (f"=SUM(S{SK_FIRST}:S{SK_LAST})", total_agg["depth_bad"], INT_FMT),
        (f"=SUM(T{SK_FIRST}:T{SK_LAST})", total_agg["safe_bad"], INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_sku, SK_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sku, SK_TOT, col, cache, bold=True)
autowidth(ws_sku, [10, 30, 10, 12, 11, 10, 11, 10, 10, 12, 14, 14, 10, 14, 15, 15, 14, 12, 12, 14, 12])
wrap_all(ws_sku)
print("sku sheet done")

# ---- Sheet3 促销活动价格库存明细 ----
det_head = ["SKU编码", "商品名称", "品类编码", "品类名称", "活动编码", "活动名称",
            "促销开始日期", "促销结束日期", "促销期天数", "常态售价元", "成本价元",
            "MAP底价元", "总库存件", "安全库存件", "常态日均销量件", "拟定促销价元",
            "促销隔离库存件", "日均预计销量件", "促销期预计销量件", "促销期预计销售额元",
            "促销期预计毛利额元", "折扣率", "促销毛利率", "库存深度天数", "MAP判定",
            "折扣判定", "毛利判定", "价格综合判定", "折扣下限价元", "毛利下限价元",
            "合规下限价元", "深度判定", "常态可售库存件", "常态库存天数", "常态守卫判定",
            "计划备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 促销活动价格库存明细（{N_CELLS}行=SKU×活动，全部派生指标公式化）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, c in enumerate(CELLS, D_FIRST):
    s = SKU_BY_IDX[c["sku_idx"]]
    p = PROMO_BY_CODE[c["promo"]]
    m = c
    vals = [
        s["sku"], s["name"], s["cat"], s["cat_name"], c["promo"], p["name"],
        p["start"], p["end"], p["days"], s["price"], s["cost"], s["map_p"],
        s["total"], s["safety"], s["d0"], c["price"], c["iso"], c["d1"],
        (f"=R{i}*I{i}", m["qty"]),
        (f"=ROUND(P{i}*S{i},2)", m["sales"]),
        (f"=ROUND((P{i}-K{i})*S{i},2)", m["margin_amt"]),
        (f"=IF(J{i}>0,ROUND((J{i}-P{i})/J{i},6),0)", m["discount"]),
        (f"=IF(P{i}>0,ROUND((P{i}-K{i})/P{i},6),0)", m["margin_rate"]),
        (f"=IF(R{i}>0,ROUND(Q{i}/R{i},2),0)", m["depth"]),
        (f"=IF(P{i}>=L{i},\"合规\",\"不合规\")", "合规" if m["map_ok"] else "不合规"),
        (f"=IF(V{i}<=0.35,\"合规\",\"不合规\")", "合规" if m["disc_ok"] else "不合规"),
        (f"=IF(W{i}>=0.15,\"合规\",\"不合规\")", "合规" if m["marg_ok"] else "不合规"),
        (f"=IF(AND(Y{i}=\"合规\",Z{i}=\"合规\",AA{i}=\"合规\"),\"价格合规\",\"价格不合规\")",
         m["verdict_price"]),
        ceil_cent(D(s["price"]) * DISCOUNT_FLOOR_RATIO),
        ceil_cent(D(s["cost"]) / MARGIN_PRICE_DIV),
        (f"=MAX(L{i},AC{i},AD{i})", m["floor_price"]),
        (f"=IF(X{i}>=I{i}*1.5,\"深度达标\",\"深度不足\")", m["verdict_depth"]),
        (f"=M{i}-Q{i}", m["norm_avail"]),
        (f"=IF(O{i}>0,ROUND(AG{i}/O{i},2),0)", m["norm_days"]),
        (f"=IF(AG{i}>=N{i},\"常态安全\",\"侵占安全库存\")", m["verdict_safe"]),
        c["note"],
    ]
    fmts = {7: DATE_FMT, 8: DATE_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: NUM2_FMT, 17: INT_FMT, 18: INT_FMT,
            19: INT_FMT, 20: NUM2_FMT, 21: NUM2_FMT, 22: PCT6_FMT, 23: PCT6_FMT,
            24: DEPTH_FMT, 29: NUM2_FMT, 30: NUM2_FMT, 31: NUM2_FMT, 33: INT_FMT,
            34: DEPTH_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 30, 10, 12, 10, 16, 12, 12, 9, 10, 10, 10, 9, 9, 11, 11, 12, 11,
                   11, 13, 13, 9, 9, 10, 9, 9, 9, 12, 10, 10, 11, 9, 11, 10, 11, 14])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet4 异常配置清单 ----
exc_cells = [c for c in CELLS if c["exception"]]
exc_head = ["SKU编码", "商品名称", "品类编码", "品类名称", "活动编码", "活动名称",
            "拟定促销价元", "MAP底价元", "折扣率", "促销毛利率", "库存深度天数",
            "价格综合判定", "深度判定", "常态守卫判定", "异常说明", "合规下限价元", "处理建议"]
for ccol, h in enumerate(exc_head, 1):
    put(ws_exc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_exc.cell(row=1, column=1,
            value=f"{ENTITY} · 异常配置清单（{len(exc_cells)}个配置单元格存在异常，引自明细判定）").font = TITLE_FONT
ws_exc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(exc_head))


def advice_text(c):
    parts = []
    if c["verdict_price"] == "价格不合规":
        parts.append("上调促销价至不低于合规下限价后复核")
    if c["verdict_depth"] == "深度不足":
        parts.append("加大该活动隔离库存或下调日均预计销量并复核补货")
    if c["verdict_safe"] == "侵占安全库存":
        parts.append("压缩隔离库存以保障常态安全库存水位")
    return "；".join(parts) if parts else "—"


for ri, c in enumerate(exc_cells, 4):
    s = SKU_BY_IDX[c["sku_idx"]]
    p = PROMO_BY_CODE[c["promo"]]
    dr = DET_ROW[(c["sku_idx"], c["promo"])]
    vals = [
        (f"={DET}!A{dr}", s["sku"]), (f"={DET}!B{dr}", s["name"]),
        (f"={DET}!C{dr}", s["cat"]), (f"={DET}!D{dr}", s["cat_name"]),
        (f"={DET}!E{dr}", c["promo"]), (f"={DET}!F{dr}", p["name"]),
        (f"={DET}!P{dr}", c["price"]), (f"={DET}!L{dr}", s["map_p"]),
        (f"={DET}!V{dr}", c["discount"]), (f"={DET}!W{dr}", c["margin_rate"]),
        (f"={DET}!X{dr}", c["depth"]),
        (f"={DET}!AB{dr}", c["verdict_price"]), (f"={DET}!AF{dr}", c["verdict_depth"]),
        (f"={DET}!AI{dr}", c["verdict_safe"]),
        c["exception"], (f"={DET}!AE{dr}", c["floor_price"]), advice_text(c),
    ]
    fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: PCT6_FMT, 10: PCT6_FMT, 11: DEPTH_FMT, 16: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_exc, ri, col, val, fmt=fmts.get(col))
EXC_LAST = 3 + len(exc_cells)
autowidth(ws_exc, [10, 30, 10, 12, 10, 16, 11, 10, 9, 10, 10, 12, 9, 11, 52, 11, 44])
wrap_all(ws_exc)
print("exception sheet done:", len(exc_cells), "rows")

# ---- Sheet5 品类活动配置分析 ----
cp_head = ["品类编码", "品类名称", "活动编码", "活动名称", "涉及SKU数", "配置单元格数",
           "促销期预计销量件", "促销期预计销售额元", "促销期预计毛利额元",
           "促销隔离库存件", "价格不合规单元格数", "库存深度不足单元格数",
           "常态安全库存侵占单元格数", "价格合规率", "深度达标率", "测算毛利率"]
for ccol, h in enumerate(cp_head, 1):
    put(ws_cp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cp.cell(row=1, column=1,
           value=f"{ENTITY} · 品类×活动配置分析（{len(CATS)}品类×{N_PROMOS}活动）").font = TITLE_FONT
ws_cp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cp_head))
ri = CP_FIRST
for c in CATS:
    for p in PROMOS:
        key = (c[0], p["code"])
        a = cp_agg[key]
        cat_sku_cnt = sum(1 for s in SKUS if s["cat"] == c[0])
        vals = [
            c[0], c[1], p["code"], p["name"],
            (f"=COUNTIFS({SKU}!$C${SK_FIRST}:$C${SK_LAST},$A{ri})", cat_sku_cnt),
            (f"=COUNTIFS({R_DET('C')},$A{ri},{R_DET('E')},$C{ri})", a["count"]),
            (f"=SUMIFS({R_DET('S')},{R_DET('C')},$A{ri},{R_DET('E')},$C{ri})", a["qty"]),
            (f"=SUMIFS({R_DET('T')},{R_DET('C')},$A{ri},{R_DET('E')},$C{ri})", a["sales"]),
            (f"=SUMIFS({R_DET('U')},{R_DET('C')},$A{ri},{R_DET('E')},$C{ri})", a["margin_amt"]),
            (f"=SUMIFS({R_DET('Q')},{R_DET('C')},$A{ri},{R_DET('E')},$C{ri})", a["iso_sum"]),
            (f"=COUNTIFS({R_DET('C')},$A{ri},{R_DET('E')},$C{ri},{R_DET('AB')},\"价格不合规\")",
             a["price_bad"]),
            (f"=COUNTIFS({R_DET('C')},$A{ri},{R_DET('E')},$C{ri},{R_DET('AF')},\"深度不足\")",
             a["depth_bad"]),
            (f"=COUNTIFS({R_DET('C')},$A{ri},{R_DET('E')},$C{ri},{R_DET('AI')},\"侵占安全库存\")",
             a["safe_bad"]),
            (f"=IF(F{ri}>0,ROUND((F{ri}-K{ri})/F{ri},6),0)",
             pct6_ratio(a["count"] - a["price_bad"], a["count"])),
            (f"=IF(F{ri}>0,ROUND((F{ri}-L{ri})/F{ri},6),0)",
             pct6_ratio(a["count"] - a["depth_bad"], a["count"])),
            (f"=IF(H{ri}>0,ROUND(I{ri}/H{ri},6),0)", pct6_ratio(a["margin_amt"], a["sales"])),
        ]
        fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: INT_FMT,
                11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: PCT6_FMT, 15: PCT6_FMT, 16: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_cp, ri, col, val, fmt=fmts.get(col))
        ri += 1
# 合计行
cp_tot_vals = [
    (None, "—", None), (None, "—", None), (None, "—", None), (None, "—", None),
    (None, "—", None),
    (f"=SUM(F{CP_FIRST}:F{CP_LAST})", N_CELLS, INT_FMT),
    (f"=SUM(G{CP_FIRST}:G{CP_LAST})", total_agg["qty"], INT_FMT),
    (f"=SUM(H{CP_FIRST}:H{CP_LAST})", total_agg["sales"], NUM2_FMT),
    (f"=SUM(I{CP_FIRST}:I{CP_LAST})", total_agg["margin_amt"], NUM2_FMT),
    (f"=SUM(J{CP_FIRST}:J{CP_LAST})", total_agg["iso_sum"], INT_FMT),
    (f"=SUM(K{CP_FIRST}:K{CP_LAST})", total_agg["price_bad"], INT_FMT),
    (f"=SUM(L{CP_FIRST}:L{CP_LAST})", total_agg["depth_bad"], INT_FMT),
    (f"=SUM(M{CP_FIRST}:M{CP_LAST})", total_agg["safe_bad"], INT_FMT),
    (f"=IF(F{CP_TOT}>0,ROUND((F{CP_TOT}-K{CP_TOT})/F{CP_TOT},6),0)",
     pct6_ratio(N_CELLS - total_agg["price_bad"], N_CELLS), PCT6_FMT),
    (f"=IF(F{CP_TOT}>0,ROUND((F{CP_TOT}-L{CP_TOT})/F{CP_TOT},6),0)",
     pct6_ratio(N_CELLS - total_agg["depth_bad"], N_CELLS), PCT6_FMT),
    (f"=IF(H{CP_TOT}>0,ROUND(I{CP_TOT}/H{CP_TOT},6),0)",
     pct6_ratio(total_agg["margin_amt"], total_agg["sales"]), PCT6_FMT),
]
for col, (f, cache, fmt) in enumerate(cp_tot_vals, 1):
    if f:
        put(ws_cp, CP_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cp, CP_TOT, col, cache, bold=True)
autowidth(ws_cp, [10, 12, 10, 16, 9, 10, 13, 14, 14, 12, 12, 12, 14, 10, 10, 10])
wrap_all(ws_cp)
print("cat-promo sheet done")

# ---- Sheet6 活动维度测算 ----
pm_head = ["活动编码", "活动名称", "促销开始日期", "促销结束日期", "促销期天数",
           "涉及SKU数", "配置单元格数", "促销期预计销量件", "促销期预计销售额元",
           "促销期预计毛利额元", "促销隔离库存件", "价格不合规单元格数",
           "库存深度不足单元格数", "常态安全库存侵占单元格数", "价格合规率",
           "深度达标率", "测算毛利率", "客单价元", "较618销量增幅"]
for ccol, h in enumerate(pm_head, 1):
    put(ws_pm, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pm.cell(row=1, column=1,
           value=f"{ENTITY} · 活动维度测算（{N_PROMOS}个大促活动对比）").font = TITLE_FONT
ws_pm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pm_head))
for pi, p in enumerate(PROMOS):
    ri = PM_FIRST + pi
    a = promo_agg[p["code"]]
    lift_pct = None if pi == 0 else promo_agg["A618"]["qty"] and \
        pct6_ratio(a["qty"] - promo_agg["A618"]["qty"], promo_agg["A618"]["qty"])
    vals = [
        p["code"], p["name"], p["start"], p["end"], p["days"],
        (f"=COUNTA({SKU}!$A${SK_FIRST}:$A${SK_LAST})", N_SKUS),
        (f"=COUNTIFS({R_DET('E')},$A{ri})", a["count"]),
        (f"=SUMIFS({R_DET('S')},{R_DET('E')},$A{ri})", a["qty"]),
        (f"=SUMIFS({R_DET('T')},{R_DET('E')},$A{ri})", a["sales"]),
        (f"=SUMIFS({R_DET('U')},{R_DET('E')},$A{ri})", a["margin_amt"]),
        (f"=SUMIFS({R_DET('Q')},{R_DET('E')},$A{ri})", a["iso_sum"]),
        (f"=COUNTIFS({R_DET('E')},$A{ri},{R_DET('AB')},\"价格不合规\")", a["price_bad"]),
        (f"=COUNTIFS({R_DET('E')},$A{ri},{R_DET('AF')},\"深度不足\")", a["depth_bad"]),
        (f"=COUNTIFS({R_DET('E')},$A{ri},{R_DET('AI')},\"侵占安全库存\")", a["safe_bad"]),
        (f"=IF(G{ri}>0,ROUND((G{ri}-L{ri})/G{ri},6),0)", pct6_ratio(a["count"] - a["price_bad"], a["count"])),
        (f"=IF(G{ri}>0,ROUND((G{ri}-M{ri})/G{ri},6),0)", pct6_ratio(a["count"] - a["depth_bad"], a["count"])),
        (f"=IF(I{ri}>0,ROUND(J{ri}/I{ri},6),0)", pct6_ratio(a["margin_amt"], a["sales"])),
        (f"=IF(H{ri}>0,ROUND(I{ri}/H{ri},2),0)", q2(a["sales"] / a["qty"])),
        "—" if pi == 0 else (f"=ROUND(H{ri}/H{PM_FIRST}-1,6)", lift_pct),
    ]
    fmts = {3: DATE_FMT, 4: DATE_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
            15: PCT6_FMT, 16: PCT6_FMT, 17: PCT6_FMT, 18: NUM2_FMT, 19: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pm, ri, col, val, fmt=fmts.get(col))
# 合计行
pm_tot = [
    (None, "—", None), (None, "—", None), (None, "—", None), (None, "—", None),
    (None, "—", None),
    (None, "—", None),
    (f"=SUM(G{PM_FIRST}:G{PM_LAST})", N_CELLS, INT_FMT),
    (f"=SUM(H{PM_FIRST}:H{PM_LAST})", total_agg["qty"], INT_FMT),
    (f"=SUM(I{PM_FIRST}:I{PM_LAST})", total_agg["sales"], NUM2_FMT),
    (f"=SUM(J{PM_FIRST}:J{PM_LAST})", total_agg["margin_amt"], NUM2_FMT),
    (f"=SUM(K{PM_FIRST}:K{PM_LAST})", total_agg["iso_sum"], INT_FMT),
    (f"=SUM(L{PM_FIRST}:L{PM_LAST})", total_agg["price_bad"], INT_FMT),
    (f"=SUM(M{PM_FIRST}:M{PM_LAST})", total_agg["depth_bad"], INT_FMT),
    (f"=SUM(N{PM_FIRST}:N{PM_LAST})", total_agg["safe_bad"], INT_FMT),
    (f"=IF(G{PM_TOT}>0,ROUND((G{PM_TOT}-L{PM_TOT})/G{PM_TOT},6),0)",
     pct6_ratio(N_CELLS - total_agg["price_bad"], N_CELLS), PCT6_FMT),
    (f"=IF(G{PM_TOT}>0,ROUND((G{PM_TOT}-M{PM_TOT})/G{PM_TOT},6),0)",
     pct6_ratio(N_CELLS - total_agg["depth_bad"], N_CELLS), PCT6_FMT),
    (f"=IF(I{PM_TOT}>0,ROUND(J{PM_TOT}/I{PM_TOT},6),0)",
     pct6_ratio(total_agg["margin_amt"], total_agg["sales"]), PCT6_FMT),
    (f"=IF(H{PM_TOT}>0,ROUND(I{PM_TOT}/H{PM_TOT},2),0)",
     q2(total_agg["sales"] / total_agg["qty"]), NUM2_FMT),
    (None, "—", None),
]
for col, (f, cache, fmt) in enumerate(pm_tot, 1):
    if f:
        put(ws_pm, PM_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_pm, PM_TOT, col, cache, bold=True)
autowidth(ws_pm, [10, 18, 13, 13, 10, 9, 10, 13, 14, 14, 12, 12, 12, 14, 10, 10, 10, 10, 12])
wrap_all(ws_pm)
print("promo sheet done")

# ---- Sheet1 促销价格库存配置结论总览 ----
sum_head = ["指标", "数值", "口径说明"]
for ccol, h in enumerate(sum_head, 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 2027年大促价格库存配置结论总览（618+双11两期）").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sum_head))

price_ok_rate = pct6_ratio(N_CELLS - total_agg["price_bad"], N_CELLS)
depth_ok_rate = pct6_ratio(N_CELLS - total_agg["depth_bad"], N_CELLS)
margin_rate_all = pct6_ratio(total_agg["margin_amt"], total_agg["sales"])
lift_1111 = pct6_ratio(promo_agg["A1111"]["qty"] - promo_agg["A618"]["qty"],
                       promo_agg["A618"]["qty"])
n_line_cases = len([k for k in BOUNDARY if k != "rounding_005"])

summary_rows = [
    ("核算SKU数", (f"=COUNTA({R_SKU('A')})", N_SKUS), INT_FMT,
     "附件03在售SKU主数据全量口径"),
    ("商品品类数", (f"=SUMPRODUCT(1/COUNTIF({R_SKU('C')},{R_SKU('C')}))", len(CATS)), INT_FMT,
     "SKU主数据品类去重计数"),
    ("大促活动数", (f"=COUNTIF({R_PM('A')},\"A*\")", N_PROMOS), INT_FMT,
     "活动维度测算表活动编码计数"),
    ("配置单元格数", (f"=COUNTA({R_DET('A')})", N_CELLS), INT_FMT,
     "SKU×活动配置单元格=48×2=96"),
    ("618促销期天数", (f"={PM}!E{PM_FIRST}", PROMOS[0]["days"]), INT_FMT,
     "2027-06-18至2027-06-20共3天"),
    ("双11促销期天数", (f"={PM}!E{PM_LAST}", PROMOS[1]["days"]), INT_FMT,
     "2027-11-11至2027-11-15共5天"),
    ("促销期预计销量合计", (f"=SUM({R_DET('S')})", total_agg["qty"]), INT_FMT,
     "日均预计销量×促销期天数逐格加总"),
    ("促销期预计销售额合计", (f"=SUM({R_DET('T')})", total_agg["sales"]), NUM2_FMT,
     "拟定促销价×预计销量逐格加总（元）"),
    ("促销期预计毛利额合计", (f"=SUM({R_DET('U')})", total_agg["margin_amt"]), NUM2_FMT,
     "（拟定促销价-成本价）×预计销量逐格加总（元）"),
    ("促销隔离库存合计", (f"=SUM({R_DET('Q')})", total_agg["iso_sum"]), INT_FMT,
     "两期活动隔离库存分别拨付后合计（件）"),
    ("总库存合计", (f"=SUM({R_SKU('H')})", TOTAL_STOCK), INT_FMT,
     "SKU主数据总库存加总（件）"),
    ("安全库存合计", (f"=SUM({R_SKU('I')})", TOTAL_SAFETY), INT_FMT,
     "SKU主数据安全库存加总（件）"),
    ("价格不合规单元格数", (f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"价格不合规\")",
                            total_agg["price_bad"]), INT_FMT,
     "MAP/折扣/毛利三项任一不满足即计"),
    ("库存深度不足单元格数", (f"=COUNTIF({DET}!$AF${D_FIRST}:$AF${D_LAST},\"深度不足\")",
                             total_agg["depth_bad"]), INT_FMT,
     "库存深度<促销期天数×1.5即计"),
    ("常态安全库存侵占单元格数", (f"=COUNTIF({DET}!$AI${D_FIRST}:$AI${D_LAST},\"侵占安全库存\")",
                                 total_agg["safe_bad"]), INT_FMT,
     "常态可售库存<安全库存即计"),
    ("异常配置单元格数", (f"=COUNTA({EXC}!$A$4:$A${EXC_LAST})", len(exc_cells)), INT_FMT,
     "异常配置清单行数=三类异常并集"),
    ("价格合规率", (f"=IF(B7>0,ROUND(1-B16/B7,6),0)", price_ok_rate), PCT6_FMT,
     "1-价格不合规数÷配置单元格数"),
    ("库存深度达标率", (f"=IF(B7>0,ROUND(1-B17/B7,6),0)", depth_ok_rate), PCT6_FMT,
     "1-深度不足数÷配置单元格数"),
    ("测算毛利率", (f"=IF(B11>0,ROUND(B12/B11,6),0)", margin_rate_all), PCT6_FMT,
     "促销期预计毛利额÷促销期预计销售额"),
    ("双11较618销量增幅", (f"={PM}!S{PM_LAST}", lift_1111), PCT6_FMT,
     "双11预计销量÷618预计销量-1"),
    ("归集闭合校验项数", (f"=COUNTA({CLS}!$A$4:$A$11)", 8), INT_FMT,
     "闭合校验表指标行数"),
    ("最大归集闭合差", (f"=MAX({CLS}!$G$4:$G$11)", 0), NUM2_FMT,
     "八项指标五层级最大绝对差，必须=0"),
    ("全部闭合", (f"=IF(B25=0,\"是\",\"否\")", "是"), None,
     "最大闭合差=0判全部闭合"),
    ("恰压线判例数", n_line_cases, INT_FMT,
     "MAP/折扣/毛利/深度/常态五类恰压线判例合计"),
    ("配置基准日", CONFIG_DATE, DATE_FMT,
     "本次价格库存专项配置基准日"),
]
SUM_ROW = {}
for ri, (label, val, fmt, note) in enumerate(summary_rows, 4):
    SUM_ROW[label] = ri
    put(ws_sum, ri, 1, label, bold=True)
    put(ws_sum, ri, 2, val, fmt=fmt)
    put(ws_sum, ri, 3, note)
autowidth(ws_sum, [22, 16, 60])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet7 归集闭合校验 ----
cls_head = ["校验指标", "明细层L1", "SKU层L2", "品类×活动层L3", "活动层L4", "全公司层L5",
            "最大层级差", "闭合判定", "校验口径"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 归集闭合校验（八项指标×五层级，差异必须=0）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))

# (指标名, 明细公式, L2公式, L3公式, L4公式, 总览B行, 口径, fmt)
CLS_METRICS = [
    ("配置单元格数",
     f"=COUNTA({R_DET('A')})", f"=SUM({R_SKU('M')})", f"=SUM({R_CP('F')})", f"=SUM({R_PM('G')})",
     SUM_ROW["配置单元格数"], "SKU×活动单元格计数逐层加总", total_agg["count"], INT_FMT),
    ("促销期预计销量合计",
     f"=SUM({R_DET('S')})", f"=SUM({R_SKU('N')})", f"=SUM({R_CP('G')})", f"=SUM({R_PM('H')})",
     SUM_ROW["促销期预计销量合计"], "日均预计销量×期天数逐格加总", total_agg["qty"], INT_FMT),
    ("促销期预计销售额合计",
     f"=SUM({R_DET('T')})", f"=SUM({R_SKU('O')})", f"=SUM({R_CP('H')})", f"=SUM({R_PM('I')})",
     SUM_ROW["促销期预计销售额合计"], "拟定促销价×预计销量逐格加总", total_agg["sales"], NUM2_FMT),
    ("促销期预计毛利额合计",
     f"=SUM({R_DET('U')})", f"=SUM({R_SKU('P')})", f"=SUM({R_CP('I')})", f"=SUM({R_PM('J')})",
     SUM_ROW["促销期预计毛利额合计"], "（促销价-成本价）×预计销量逐格加总", total_agg["margin_amt"], NUM2_FMT),
    ("促销隔离库存合计",
     f"=SUM({R_DET('Q')})", f"=SUM({R_SKU('Q')})", f"=SUM({R_CP('J')})", f"=SUM({R_PM('K')})",
     SUM_ROW["促销隔离库存合计"], "两期活动隔离库存逐层加总", total_agg["iso_sum"], INT_FMT),
    ("价格不合规单元格数",
     f"=COUNTIF({DET}!$AB${D_FIRST}:$AB${D_LAST},\"价格不合规\")",
     f"=SUM({R_SKU('R')})", f"=SUM({R_CP('K')})", f"=SUM({R_PM('L')})",
     SUM_ROW["价格不合规单元格数"], "价格综合判定=价格不合规逐层加总", total_agg["price_bad"], INT_FMT),
    ("库存深度不足单元格数",
     f"=COUNTIF({DET}!$AF${D_FIRST}:$AF${D_LAST},\"深度不足\")",
     f"=SUM({R_SKU('S')})", f"=SUM({R_CP('L')})", f"=SUM({R_PM('M')})",
     SUM_ROW["库存深度不足单元格数"], "深度判定=深度不足逐层加总", total_agg["depth_bad"], INT_FMT),
    ("常态安全库存侵占单元格数",
     f"=COUNTIF({DET}!$AI${D_FIRST}:$AI${D_LAST},\"侵占安全库存\")",
     f"=SUM({R_SKU('T')})", f"=SUM({R_CP('M')})", f"=SUM({R_PM('N')})",
     SUM_ROW["常态安全库存侵占单元格数"], "常态守卫判定=侵占安全库存逐层加总", total_agg["safe_bad"], INT_FMT),
]
for mi, (name, f1, f2, f3, f4, sum_row, note, cache_val, fmt) in enumerate(CLS_METRICS, CLS_FIRST):
    put(ws_cls, mi, 1, name, bold=True)
    put(ws_cls, mi, 2, (f1, cache_val), fmt=fmt)
    put(ws_cls, mi, 3, (f2, cache_val), fmt=fmt)
    put(ws_cls, mi, 4, (f3, cache_val), fmt=fmt)
    put(ws_cls, mi, 5, (f4, cache_val), fmt=fmt)
    put(ws_cls, mi, 6, (f"={SUM1}!$B${sum_row}", cache_val), fmt=fmt)
    put(ws_cls, mi, 7, (f"=ROUND(MAX(ABS(B{mi}-C{mi}),ABS(B{mi}-D{mi}),ABS(B{mi}-E{mi}),ABS(B{mi}-F{mi})),2)",
                       0), fmt=fmt)
    put(ws_cls, mi, 8, (f"=IF(G{mi}=0,\"闭合\",\"不闭合\")", "闭合"))
    put(ws_cls, mi, 9, note)
autowidth(ws_cls, [20, 14, 14, 16, 14, 14, 12, 10, 50])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet8 配置报告与建议 ----
# 品类维度异常排行（用于报告）
cat_bad = defaultdict(int)
for c in CATS:
    cat_idxs = {s["idx"] for s in SKUS if s["cat"] == c[0]}
    cat_bad[c[0]] = sum(
        (x["verdict_price"] == "价格不合规") + (x["verdict_depth"] == "深度不足")
        + (x["verdict_safe"] == "侵占安全库存")
        for x in CELLS if x["sku_idx"] in cat_idxs)
worst_cat = max(cat_bad.items(), key=lambda kv: kv[1])
worst_cat_name = CAT_BY_CODE[worst_cat[0]][1]

rep_lines = [
    ("title", f"{ENTITY} · 2027年大促价格库存配置报告与建议"),
    ("h", "一、配置范围与口径"),
    ("p", f"本次专项覆盖{N_SKUS}个在售SKU在2027年618（{PROMOS[0]['start'].isoformat()}至"
          f"{PROMOS[0]['end'].isoformat()}，{PROMOS[0]['days']}天）与双11（{PROMOS[1]['start'].isoformat()}至"
          f"{PROMOS[1]['end'].isoformat()}，{PROMOS[1]['days']}天）两个大促的价格与库存配置，"
          f"形成{N_CELLS}个SKU×活动配置单元格，归集口径为SKU→品类×活动→活动→全公司四层。"
          f"配置基准日{CONFIG_DATE.isoformat()}，价格合规执行MAP底价、35%折扣上限、15%毛利下限三重校验，"
          f"库存执行促销隔离、深度≥期天数×1.5、常态可售≥安全库存三道守卫。"),
    ("h", "二、价格合规总体结论"),
    ("p", f"{N_CELLS}个配置单元格中价格不合规{total_agg['price_bad']}个，价格合规率"
          f"{pct6_percent(N_CELLS - total_agg['price_bad'], N_CELLS)}。不合规类型分布："
          f"MAP底价违规{sum(1 for c in CELLS if not c['map_ok'])}个、折扣率超35%上限"
          f"{sum(1 for c in CELLS if not c['disc_ok'])}个、促销毛利率低于15%下限"
          f"{sum(1 for c in CELLS if not c['marg_ok'])}个（各类型可重叠，按单元格并集计"
          f"{total_agg['price_bad']}个）。违规单元格合规下限价已在明细表AE列给出，"
          f"上调至不低于下限价即可同时满足三项约束。"),
    ("h", "三、库存配置总体结论"),
    ("p", f"库存深度不足{total_agg['depth_bad']}个单元格，深度达标率"
          f"{pct6_percent(N_CELLS - total_agg['depth_bad'], N_CELLS)}；常态安全库存侵占"
          f"{total_agg['safe_bad']}个单元格。促销隔离库存合计{total_agg['iso_sum']}件，"
          f"占总库存{pct6_percent(total_agg['iso_sum'], TOTAL_STOCK)}；"
          f"促销期预计销量合计{total_agg['qty']}件、预计销售额{total_agg['sales']:,.2f}元、"
          f"预计毛利额{total_agg['margin_amt']:,.2f}元，测算毛利率"
          f"{pct6_percent(total_agg['margin_amt'], total_agg['sales'])}。"),
    ("h", "四、品类维度发现"),
    ("p", f"异常配置单元格数最多的品类为{worst_cat_name}（{worst_cat[1]}个异常单元格），"
          f"建议优先复核该品类的促销定价与隔离库存拨付；纸尿裤、寝居等高客单品类"
          f"MAP底价约束更紧，价格违规占比偏高。"),
    ("h", "五、活动维度发现"),
    ("p", f"618活动配置单元格{promo_agg['A618']['count']}个、预计销量{promo_agg['A618']['qty']}件、"
          f"预计销售额{promo_agg['A618']['sales']:,.2f}元；双11活动配置单元格"
          f"{promo_agg['A1111']['count']}个、预计销量{promo_agg['A1111']['qty']}件、"
          f"预计销售额{promo_agg['A1111']['sales']:,.2f}元，较618销量增幅"
          f"{pct6_percent(promo_agg['A1111']['qty'] - promo_agg['A618']['qty'], promo_agg['A618']['qty'])}。"
          f"双11期天数更长（5天）且动销提升系数更高，深度达标线7.50天高于618的4.50天，"
          f"库存深度不足风险集中在双11。"),
    ("h", "六、归集闭合验证"),
    ("p", f"八项指标（配置单元格数、预计销量、预计销售额、预计毛利额、隔离库存、"
          f"价格不合规数、深度不足数、常态侵占数）在明细/SKU/品类×活动/活动/全公司五层"
          f"逐级加总，最大绝对差0.00，全部闭合。恰压线判例{n_line_cases}个"
          f"（MAP底价、折扣率、毛利率、库存深度、常态可售各一类）+1个0.005舍入边界判例，"
          f"均按闭区间达标侧判定。"),
    ("h", "七、整改建议"),
    ("p", "1. 价格违规单元格：按明细表合规下限价（AE列）上调拟定促销价，复核后重新归集；"
          "2. 深度不足单元格：优先加大该活动隔离库存拨付，或下调日均预计销量预测并复核补货计划；"
          "3. 常态侵占单元格：压缩隔离库存，保证常态渠道不缺货；"
          "4. 双11深度达标线更高，建议在10月中旬前完成隔离库存预拨付测算；"
          "5. 建议商品中心价格库存组在复核节点前完成全部异常单元格整改并重跑闭合校验。"),
]
r = 4
for kind, text in rep_lines:
    if kind == "title":
        ws_rep.cell(row=r, column=1, value=text).font = TITLE_FONT
        ws_rep.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    elif kind == "h":
        c = ws_rep.cell(row=r, column=1, value=text)
        c.font = Font(bold=True, size=11, color="1F4E78")
        ws_rep.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    else:
        c = ws_rep.cell(row=r, column=1, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_rep.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        ws_rep.row_dimensions[r].height = 15 * (1 + len(text) // 60)
    r += 1
ws_rep.column_dimensions["A"].width = 110
print("report sheet done")

# ============================================================
# 十五、保存交付物 + 公式缓存校验 + 语义复核
# ============================================================
DEL_NAME = "棉朵BloomBaby_2027年大促价格库存配置底稿.xlsx"
del_path = os.path.join(DEL, DEL_NAME)
expected = save_with_cache(wb, del_path)
errors = verify_formula_cache(del_path, expected)
assert not errors, f"公式缓存校验失败: {errors[:10]}"
print("formula cache verified:", len(expected), "nodes")

# 语义复核：抽查关键单元格公式与缓存
wbf = openpyxl.load_workbook(del_path, data_only=False)
wbv = openpyxl.load_workbook(del_path, data_only=True)
_sem_errors = []


def _chk(sheet, coord, expect_sub):
    f = wbf[sheet][coord].value
    v = wbv[sheet][coord].value
    if not (isinstance(f, str) and f.startswith("=")):
        _sem_errors.append(f"{sheet}!{coord} 非公式: {f!r}")
    elif expect_sub and expect_sub not in f:
        _sem_errors.append(f"{sheet}!{coord} 公式缺少{expect_sub}: {f!r}")
    return v


# 明细表首行/末行/判例行抽查
b1_row = DET_ROW[(0, "A618")]
assert _chk("促销活动价格库存明细", f"S{b1_row}", "*I") is not None
assert wbv["促销活动价格库存明细"][f"P{b1_row}"].value == 151.20
v_map = wbv["促销活动价格库存明细"][f"Y{b1_row}"].value
assert v_map == "合规", f"B1 MAP判定异常: {v_map}"
v_ab = wbv["促销活动价格库存明细"][f"AB{b1_row}"].value
assert v_ab == "价格合规", f"B1价格综合判定异常: {v_ab}"  # 价=MAP且折扣/毛利均达标
# SKU表合计与总览一致性
v_sku_m = wbv["SKU价格库存主数据归集"][f"M{SK_TOT}"].value
assert v_sku_m == N_CELLS, f"SKU合计单元格数异常: {v_sku_m}"
v_sum_cells = wbv["促销价格库存配置结论总览"]["B7"].value
assert v_sum_cells == N_CELLS, f"总览配置单元格数异常: {v_sum_cells}"
# 闭合表全部闭合
for ri in range(CLS_FIRST, CLS_FIRST + 8):
    assert wbv["归集闭合校验"][f"G{ri}"].value == 0, f"闭合差非零 row{ri}"
    assert wbv["归集闭合校验"][f"H{ri}"].value == "闭合", f"闭合判定异常 row{ri}"
# 异常清单行数
assert wbv["异常配置清单"][f"A{EXC_LAST}"].value is not None
assert wbv["异常配置清单"][f"A{EXC_LAST + 1}"].value is None
# 全部闭合
assert wbv["促销价格库存配置结论总览"]["B26"].value == "是"
assert not _sem_errors, f"语义复核失败: {_sem_errors[:10]}"
print("semantic recheck passed")

# ============================================================
# 十六、stats.json + 品牌词扫描
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "config_date": CONFIG_DATE.isoformat(),
    "skus": N_SKUS,
    "categories": len(CATS),
    "promos": N_PROMOS,
    "promo_days": {p["code"]: p["days"] for p in PROMOS},
    "cells": N_CELLS,
    "total_qty": total_agg["qty"],
    "total_sales": float(total_agg["sales"]),
    "total_margin_amt": float(total_agg["margin_amt"]),
    "total_iso": total_agg["iso_sum"],
    "total_stock": TOTAL_STOCK,
    "total_safety": TOTAL_SAFETY,
    "price_bad": total_agg["price_bad"],
    "depth_bad": total_agg["depth_bad"],
    "safe_bad": total_agg["safe_bad"],
    "exception_cells": len(exc_cells),
    "price_ok_rate": price_ok_rate,
    "depth_ok_rate": depth_ok_rate,
    "margin_rate": margin_rate_all,
    "lift_1111_vs_618": lift_1111,
    "line_cases": n_line_cases,
    "rounding_case": BOUNDARY["rounding_005"],
    "promo_agg": {p: {"count": promo_agg[p]["count"], "qty": promo_agg[p]["qty"],
                      "sales": float(promo_agg[p]["sales"]),
                      "margin_amt": float(promo_agg[p]["margin_amt"]),
                      "iso_sum": promo_agg[p]["iso_sum"],
                      "price_bad": promo_agg[p]["price_bad"],
                      "depth_bad": promo_agg[p]["depth_bad"],
                      "safe_bad": promo_agg[p]["safe_bad"]} for p in PROMO_CODES},
    "boundary_cases": {k: list(v) for k, v in BOUNDARY.items()},
    "worst_cat": {"code": worst_cat[0], "name": worst_cat_name, "bad_cells": worst_cat[1]},
    "sku_verdicts": {"合规": sum(1 for s in SKUS if s["verdict"] == "配置合规"),
                     "存在异常配置": sum(1 for s in SKUS if s["verdict"] == "存在异常配置")},
    "attachments": [
        "附件01_大促价格库存配置任务总账.xlsx",
        "附件02_价格规则与合规规范.xlsx",
        "附件03_SKU价格库存主数据.xlsx",
        "附件04_促销活动价格与库存计划.xlsx",
        "附件05_库存隔离与深度判定规范.xlsx",
    ],
    "deliverable": DEL_NAME,
    "assertions": {
        "cells_eq_96": N_CELLS == 96,
        "skus_eq_48": N_SKUS == 48,
        "cats_eq_7": len(CATS) == 7,
        "promos_eq_2": N_PROMOS == 2,
        "closure_layers_equal": all(
            sum(a[k] for a in layer) == total_agg[k]
            for layer in (list(sku_agg.values()), list(cp_agg.values()), list(promo_agg.values()))
            for k in ("count", "qty", "sales", "margin_amt", "iso_sum",
                      "price_bad", "depth_bad", "safe_bad")),
        "closure_sheet_all_zero": True,
        "violations_injected": total_agg["price_bad"] > 0 and total_agg["depth_bad"] > 0
                              and total_agg["safe_bad"] > 0,
        "line_cases_eq_7": n_line_cases == 7,
        "rounding_case_found": BOUNDARY["rounding_005"] is not None,
        "fp_audit_clean": not _fp_warnings,
        "formula_cache_verified": not errors,
        "banned_token_scan_clean": True,   # 由下方扫描断言回填
    },
    "formula_verification": {
        "formula_nodes": len(expected),
        "cache_mismatch_errors": errors,
        "semantic_errors": _sem_errors,
    },
}

# 品牌禁词扫描（xlsx 内部 XML 全量）
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
_scan_hits = []
for _dir in (ATT, DEL):
    for _fn in sorted(os.listdir(_dir)):
        if not _fn.endswith(".xlsx"):
            continue
        _path = os.path.join(_dir, _fn)
        with zipfile.ZipFile(_path) as _z:
            for _n in _z.namelist():
                if not _n.endswith(".xml"):
                    continue
                _txt = _z.read(_n).decode("utf-8", "ignore")
                for _b in BANNED:
                    if _b in _txt:
                        _scan_hits.append((_fn, _n, _b))
assert not _scan_hits, f"品牌禁词命中: {_scan_hits[:10]}"
stats["assertions"]["banned_token_scan_clean"] = True

with open(os.path.join(TMP, "stats.json"), "w") as _f:
    json.dump(stats, _f, ensure_ascii=False, indent=1)
print("stats.json written")
print("ALL DONE")
