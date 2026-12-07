#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509498244900 促销与折扣管理工作流 > 评估促销增量效果（P2，meta_hit=false）
场景：棉朵BloomBaby 双11 大促增量效果评估，覆盖 2026-10-21~2026-11-15 天猫/京东/抖音
      3 个平台、30 个活动 SKU + 9 个未参加活动对照 SKU（6 同品类 + 3 跨品类）。
      活动前 28 天基线（2026-09-23~2026-10-20）对照活动期订单/买家/券补贴/退款/广告/佣金/
      新客/复购明细，计算净GMV、基线外增量GMV、增量销量、增量ROI、券成本效率、新客增量、
      复购拉动、毛利贡献与自相蚕食，输出逐SKU/渠道增量效果、无效促销清单与门槛建议。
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
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037509498244900"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BASE_START = date(2026, 9, 23)
BASE_END = date(2026, 10, 20)
PROMO_START = date(2026, 10, 21)
PROMO_END = date(2026, 11, 15)
BASE_DAYS = (BASE_END - BASE_START).days + 1    # 28
PROMO_DAYS = (PROMO_END - PROMO_START).days + 1  # 26
CTRL_START = BASE_START
CTRL_END = PROMO_END                            # 对照组覆盖 54 天全周期
CTRL_DAYS = (CTRL_END - CTRL_START).days + 1    # 54
assert BASE_DAYS == 28 and PROMO_DAYS == 26 and CTRL_DAYS == 54

# 判定阈值（附件05 同口径）
ROI_MIN = Decimal("1.0")          # 增量ROI < 1.0 判无效（恰=1.00 按有效边界进入复核）
GROSS_MIN = Decimal("0")          # 毛利贡献额 <= 0 判无效
INC_GMV_MAX = Decimal("0")        # 增量GMV <= 0 判无效
LIFT_ROUND_DIGITS = 6             # 平台自然增长系数保留6位小数
EXPECT_MONEY_DIGITS = 2           # 期望金额 ROUND_HALF_UP 2位
EXPECT_COUNT_DIGITS = 0           # 期望计数 ROUND_HALF_UP 整数

# ============================================================
# 一、样式、公式缓存与通用写表工具（结构沿用 P2 参照包）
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


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def qi(x):
    return int(Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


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
# 二、平台、品类、SKU 与市场日系数
# ============================================================
PLATFORMS = [
    ("TM", "天猫", "天猫平台"),
    ("JD", "京东", "京东平台"),
    ("DY", "抖音", "抖音平台"),
]
PLAT_BY_CODE = {p[0]: p for p in PLATFORMS}
PLAT_CODES = [p[0] for p in PLATFORMS]

# 活动品类（30 个活动 SKU，每类 5 个）
PROMO_CATS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("9000")),
    ("FORMULA", "婴幼儿奶粉", Decimal("12000")),
    ("FOOD", "婴童辅食", Decimal("6000")),
    ("APPAREL", "童装连体衣", Decimal("4500")),
    ("FEEDWARE", "奶瓶水杯", Decimal("5500")),
    ("TOY", "益智早教玩具", Decimal("7000")),
]
# 对照专用品类（3 个跨品类对照 SKU 所在品类，活动未覆盖）
CTRL_ONLY_CATS = [
    ("NUTRITION", "孕产营养品"),
    ("CLEANSING", "母婴洗护"),
    ("GEAR", "车载出行"),
]
CAT_BY_CODE = {c[0]: c for c in PROMO_CATS + CTRL_ONLY_CATS}

# SKU 参考成交价（元/件）与供货成本（元/件），仅作档案与毛利率交叉参考
SKU_PRICE = {
    "DIAPER": (Decimal("39.90"), Decimal("18.50")),
    "FORMULA": (Decimal("268.00"), Decimal("152.00")),
    "FOOD": (Decimal("22.80"), Decimal("11.60")),
    "APPAREL": (Decimal("79.00"), Decimal("41.00")),
    "FEEDWARE": (Decimal("45.60"), Decimal("24.80")),
    "TOY": (Decimal("59.90"), Decimal("33.50")),
    "NUTRITION": (Decimal("158.00"), Decimal("86.00")),
    "CLEANSING": (Decimal("36.50"), Decimal("19.20")),
    "GEAR": (Decimal("129.00"), Decimal("71.00")),
}

# SKU 名称模板（品类 -> 商品线）
SKU_LINE = {
    "DIAPER": ["云柔Pro纸尿裤", "奢肌超薄纸尿裤", "纯棉亲肤纸尿裤", "夜用加厚纸尿裤", "敏感肌纸尿裤"],
    "FORMULA": ["菁蕴幼儿配方奶粉", "悠护较大婴儿奶粉", "珍护婴幼儿奶粉", "有机A2奶粉", "高铁奶粉"],
    "FOOD": ["初蕾米粉", "果蔬泥吸吸果", "鳕鱼泥", "益生菌奶酪", "无添加肉松"],
    "APPAREL": ["云朵连体衣", "纯棉哈衣", "针织爬服", "防惊跳睡袋", "婴儿礼盒装"],
    "FEEDWARE": ["防胀气奶瓶", "吸管杯", "硅胶辅食碗", "保温杯", "学饮杯"],
    "TOY": ["早教布书", "婴儿摇铃", "积木桌", "爬行垫", "感统训练器"],
    "NUTRITION": ["孕产 DHA 软胶囊", "钙铁锌口服液", "叶酸片"],
    "CLEANSING": ["温和洗发沐浴二合一", "婴儿面霜", "湿巾大包装"],
    "GEAR": ["车载安全座椅", "婴儿推车雨罩", "出行收纳包"],
}
SKU_SPEC = {
    "DIAPER": ["L码76片", "XL码90片", "M码64片", "L码52片", "S码40片"],
    "FORMULA": ["800g罐装", "400g袋装", "900g听装", "720g罐装", "300g试用装"],
    "FOOD": ["228g盒装", "100g×5袋", "80g×6盒", "125g瓶装", "250g袋装"],
    "APPAREL": ["3-6月", "6-9月", "9-12月", "12-18月", "18-24月"],
    "FEEDWARE": [ "240ml", "150ml", "300ml", "500ml", "200ml"],
    "TOY": ["0-12月", "6-18月", "12-24月", "0-6月", "6-12月"],
    "NUTRITION": ["60粒/瓶", "30支/盒", "90片/瓶"],
    "CLEANSING": ["500ml", "200g罐", "80抽×3包"],
    "GEAR": ["0-4岁通用", "新生儿款", "通用款"],
}

# ============================================================
# 三、双11 市场日系数与基线日系数
# ============================================================
def mkt_factor(plat, d):
    """平台级双11市场日系数（不含个体噪声）。预热爬坡→会场→峰值→尾声。"""
    md = (d.month, d.day)
    peak = {"TM": Decimal("6.0"), "JD": Decimal("5.2"), "DY": Decimal("7.5")}[plat]
    if md == (11, 11):
        base = peak
    elif d <= date(2026, 10, 31):
        # 10-21~10-31 预热 11 天：1.4 → 2.2 线性
        i = (d - PROMO_START).days           # 0..10
        base = Decimal("1.4") + Decimal("0.8") * Decimal(i) / Decimal(10)
    elif d <= date(2026, 11, 10):
        # 11-01~11-10 会场 10 天：2.4 → 4.2 线性
        i = (d - date(2026, 11, 1)).days     # 0..9
        base = Decimal("2.4") + Decimal("1.8") * Decimal(i) / Decimal(9)
    else:
        # 11-12~11-15 尾声 4 天：3.6 → 2.6 线性
        i = (d - date(2026, 11, 12)).days    # 0..3
        base = Decimal("3.6") - Decimal("1.0") * Decimal(i) / Decimal(3)
    # 周末市场热度加成
    if d.weekday() >= 5:
        base *= Decimal("1.08")
    return base


def base_day_factor(d):
    """基线期日系数：工作日1.0、周末1.18、温和上行趋势。"""
    f = Decimal("1.18") if d.weekday() >= 5 else Decimal("1.0")
    f *= Decimal("1") + Decimal("0.0015") * Decimal((d - BASE_START).days)
    return f


def promo_dates():
    out, d = [], PROMO_START
    while d <= PROMO_END:
        out.append(d)
        d += timedelta(days=1)
    return out


def base_dates():
    out, d = [], BASE_START
    while d <= BASE_END:
        out.append(d)
        d += timedelta(days=1)
    return out


PROMO_D = promo_dates()
BASE_D = base_dates()
CTRL_D = [BASE_START + timedelta(days=i) for i in range(CTRL_DAYS)]
assert len(PROMO_D) == 26 and len(BASE_D) == 28 and len(CTRL_D) == 54

# 平台客流/买家基准画像（用于生成 UV 与买家）
PLAT_TRAFFIC = {"TM": Decimal("1.0"), "JD": Decimal("0.88"), "DY": Decimal("1.15")}
PLAT_CONV = {"TM": Decimal("0.045"), "JD": Decimal("0.038"), "DY": Decimal("0.052")}

# ============================================================
# 四、SKU 档案生成（30 活动 + 9 对照）
# ============================================================
def build_skus(seed):
    """生成 SKU 档案。返回 (promo_skus, ctrl_skus)。"""
    rng = random.Random(seed)
    promo_skus = []
    seq = 0
    for ci, (ccode, cname, scale) in enumerate(PROMO_CATS):
        for k in range(5):
            seq += 1
            code = f"BD-P{seq:02d}"
            name = f"{ENTITY} {SKU_LINE[ccode][k]} {SKU_SPEC[ccode][k]}"
            price, cost = SKU_PRICE[ccode]
            # 活动毛利率：自有品牌母婴 38%~58%；第30号 SKU 固定 50%（舍入判例载体）
            if seq == 30:
                margin = Decimal("0.500000")
            else:
                margin = q4(Decimal(str(round(rng.uniform(0.38, 0.58), 4))))
            # 基线日均 GMV 锚点（品类量级×门店分散度抖动）
            anchor = scale * Decimal(str(round(rng.uniform(0.75, 1.30), 3)))
            # 广告日预算（元/天/平台口径基数）
            ad_daily = q2(Decimal(str(round(rng.uniform(200, 1200), 2))))
            promo_skus.append(dict(
                code=code, name=name, cat=ccode, cat_name=cname, kind="活动SKU",
                price=price, cost=cost, margin=margin, anchor=anchor,
                ad_daily=ad_daily, seq=seq,
            ))
    assert len(promo_skus) == 30
    ctrl_skus = []
    # 6 个同品类对照：每个活动品类 1 个
    for ci, (ccode, cname, scale) in enumerate(PROMO_CATS):
        code = f"BD-K{len(ctrl_skus)+1:02d}"
        name = f"{ENTITY} {SKU_LINE[ccode][ci % 5]} {SKU_SPEC[ccode][ci % 5]}（对照）"
        price, cost = SKU_PRICE[ccode]
        margin = q4(Decimal(str(round(rng.uniform(0.35, 0.55), 4))))
        anchor = scale * Decimal(str(round(rng.uniform(0.55, 0.95), 3)))
        ctrl_skus.append(dict(
            code=code, name=name, cat=ccode, cat_name=cname, kind="同品类对照",
            ctrl_type="同品类对照", price=price, cost=cost, margin=margin,
            anchor=anchor, seq=100 + len(ctrl_skus),
        ))
    # 3 个跨品类对照：品类活动未覆盖
    for ci, (ccode, cname) in enumerate(CTRL_ONLY_CATS):
        code = f"BD-K{len(ctrl_skus)+1:02d}"
        name = f"{ENTITY} {SKU_LINE[ccode][ci]} {SKU_SPEC[ccode][ci]}（对照）"
        price, cost = SKU_PRICE[ccode]
        margin = q4(Decimal(str(round(rng.uniform(0.35, 0.55), 4))))
        anchor = Decimal("8000") * Decimal(str(round(rng.uniform(0.7, 1.2), 3)))
        ctrl_skus.append(dict(
            code=code, name=name, cat=ccode, cat_name=cname, kind="跨品类对照",
            ctrl_type="跨品类对照", price=price, cost=cost, margin=margin,
            anchor=anchor, seq=200 + len(ctrl_skus),
        ))
    assert len(ctrl_skus) == 9
    return promo_skus, ctrl_skus

# ============================================================
# 五、日明细生成（基线期 / 活动期 / 对照组全周期）
# ============================================================
PLAT_GMV_FACTOR = {"TM": Decimal("1.00"), "JD": Decimal("0.90"), "DY": Decimal("0.82")}
PLAT_AD_FACTOR = {"TM": Decimal("1.00"), "JD": Decimal("0.90"), "DY": Decimal("1.30")}
CTRL_GROWTH = {"TM": Decimal("1.06"), "JD": Decimal("1.04"), "DY": Decimal("1.09")}
# 同品类对照蚕食折损（日系数，活动高峰期更深）
CANNIBAL_DIP = {"TM": Decimal("0.95"), "JD": Decimal("0.93"), "DY": Decimal("0.90")}

# 费用费率（平台基准，逐格抖动）
COST_RATES = {
    "TM": dict(pcpn=Decimal("0.035"), scpn=Decimal("0.022"), cross=Decimal("0.018"),
               subsidy=Decimal("0.045"), comm=Decimal("0.018")),
    "JD": dict(pcpn=Decimal("0.028"), scpn=Decimal("0.015"), cross=Decimal("0.012"),
               subsidy=Decimal("0.085"), comm=Decimal("0.012")),
    "DY": dict(pcpn=Decimal("0.015"), scpn=Decimal("0.012"), cross=Decimal("0.004"),
               subsidy=Decimal("0.022"), comm=Decimal("0.065")),
}


def cell_seed(*parts):
    s = "|".join(str(p) for p in parts)
    return sum(ord(c) * (i + 1) for i, c in enumerate(s)) % 1000000007


def make_day_metrics(gmv, qty_price, uv_base, conv, new_share, rep_ok, refund_rate, rng, d):
    """由当日 GMV 派生全指标。qty_price=当期有效件价，uv_base=日均UV基数。"""
    price_j = Decimal(str(round(rng.uniform(0.94, 1.08), 4)))
    qty = max(1, qi(gmv / (qty_price * price_j)))
    buyer_per_item = Decimal(str(round(rng.uniform(0.52, 0.78), 4)))
    buyers = max(1, qi(Decimal(qty) * buyer_per_item))
    multi = Decimal(str(round(rng.uniform(1.04, 1.30), 4)))
    orders = max(buyers, qi(Decimal(buyers) * multi))
    new_cnt = min(buyers, qi(Decimal(buyers) * new_share))
    rep_cnt = buyers - new_cnt
    uv = max(orders, qi(Decimal(buyers) / conv * Decimal(str(round(rng.uniform(0.9, 1.1), 4)))))
    refund = q2(gmv * refund_rate)
    return dict(qty=qty, uv=uv, orders=orders, buyers=buyers, new=new_cnt,
                rep=rep_cnt, refund=refund)


def gen_cell_period(sku, plat, period, daily_gmv_list, is_promo, seed):
    """按给定日 GMV 序列生成一格（SKU×平台）某期间的完整日明细行。"""
    rng = random.Random(seed)
    price = sku["price"] if is_promo else sku["price"] * Decimal("1.10")
    conv = PLAT_CONV[plat] * Decimal(str(round(rng.uniform(0.85, 1.2), 4)))
    new_share = (Decimal(str(round(rng.uniform(0.34, 0.55), 4))) if is_promo
                 else Decimal(str(round(rng.uniform(0.14, 0.30), 4))))
    refund_rate = (Decimal(str(round(rng.uniform(0.075, 0.135), 4))) if is_promo
                   else Decimal(str(round(rng.uniform(0.045, 0.095), 4))))
    # UV 日基数与 GMV 日均挂钩
    avg_gmv = sum(daily_gmv_list) / len(daily_gmv_list) if daily_gmv_list else D(0)
    uv_daily_base = avg_gmv / price * Decimal(str(round(rng.uniform(7.5, 13.5), 3))) \
        * PLAT_TRAFFIC[plat]
    rows = []
    dates = PROMO_D if is_promo else BASE_D
    for i, d in enumerate(dates):
        m = make_day_metrics(daily_gmv_list[i], price, uv_daily_base, conv,
                             new_share, True, refund_rate, rng, d)
        rows.append(dict(date=d, sku=sku["code"], plat=plat, gmv=daily_gmv_list[i], **m))
    return rows


def gen_baseline_gmv_series(sku, plat, is_ctrl, seed):
    """基线期 28 天日 GMV 序列。"""
    rng = random.Random(seed)
    daily_base = sku["anchor"] * PLAT_GMV_FACTOR[plat]
    if is_ctrl:
        daily_base *= Decimal("0.9")
    out = []
    for d in BASE_D:
        f = base_day_factor(d)
        noise = Decimal(str(round(rng.uniform(0.92, 1.08), 4)))
        out.append(q2(daily_base * f * noise))
    return out


def gen_promo_gmv_series(sku, plat, base_gmv_total, lift_cell, is_bzero, exp_target, seed):
    """活动期 26 天日 GMV 序列。
    is_bzero=True 时总额精确=exp_target（自然增长预期），按市场形状分布。"""
    rng = random.Random(seed)
    base_daily = base_gmv_total / Decimal(BASE_DAYS)
    out = []
    if is_bzero:
        weights = [mkt_factor(plat, d) for d in PROMO_D]
        wsum = sum(weights)
        acc = Decimal("0")
        for i, d in enumerate(PROMO_D[:-1]):
            v = q2(exp_target * weights[i] / wsum)
            acc += v
            out.append(v)
        out.append(q2(exp_target - acc))
        assert sum(out) == exp_target and out[-1] > 0
        return out
    for d in PROMO_D:
        mkt = mkt_factor(plat, d)
        noise = Decimal(str(round(rng.uniform(0.93, 1.07), 4)))
        out.append(q2(base_daily * mkt * lift_cell * noise))
    return out


def gen_ctrl_promo_gmv_series(sku, plat, ctrl_type, base_gmv_total, seed):
    """对照组活动期日 GMV：跨品类=市场自然增长；同品类=再乘蚕食折损。"""
    rng = random.Random(seed)
    base_daily = base_gmv_total / Decimal(BASE_DAYS)
    dip = CANNIBAL_DIP[plat]
    growth = CTRL_GROWTH[plat]
    out = []
    for d in PROMO_D:
        mkt = mkt_factor(plat, d)
        noise = Decimal(str(round(rng.uniform(0.93, 1.07), 4)))
        factor = growth * (dip if ctrl_type == "同品类对照" else Decimal("1"))
        # 蚕食折损在峰值日更深
        if ctrl_type == "同品类对照" and d >= date(2026, 11, 5):
            factor *= Decimal("0.97")
        out.append(q2(base_daily * mkt * factor * noise))
    return out


def agg_rows(rows):
    keys = ["gmv", "qty", "uv", "orders", "buyers", "new", "rep", "refund"]
    out = {k: (Decimal("0") if k in ("gmv", "refund") else 0) for k in keys}
    for r in rows:
        for k in keys:
            out[k] += D(r[k]) if k in ("gmv", "refund") else r[k]
    for k in ("gmv", "refund"):
        out[k] = q2(out[k])
    return out


def assign_lifts(promo_skus, seed):
    """为 90 个活动格分配促销增量系数 lift_cell。
    lift 相对平台自然增长：<1 为负增量，1.2~1.55 边际，>=1.6 为有效候选。"""
    rng = random.Random(seed + 7)
    cells = [(s["code"], p) for s in promo_skus for p in PLAT_CODES]
    rng.shuffle(cells)
    lifts = {}
    for i, (c, p) in enumerate(cells):
        if i < 10:
            v = rng.uniform(0.72, 0.97)      # 负增量候选（无效）
        elif i < 20:
            v = rng.uniform(1.15, 1.45)      # 边际（多为无效）
        elif i < 24:
            v = rng.uniform(2.60, 3.20)      # 强增量
        else:
            v = rng.uniform(2.20, 3.00)      # 有效候选
        tilt = {"TM": 1.00, "JD": 1.02, "DY": 0.97}[p]
        lifts[(c, p)] = q4(Decimal(str(round(v * tilt, 4))))
    return lifts


def gen_costs(cell, sku, plat, seed):
    """生成单格促销费用成本（商家承担口径，元）。"""
    rng = random.Random(seed)
    gmv = cell["promo"]["gmv"]
    rt = COST_RATES[plat]
    jit = lambda base: Decimal(str(round(float(base) * rng.uniform(0.82, 1.22), 6)))
    pcpn = q2(gmv * jit(rt["pcpn"]))
    scpn = q2(gmv * jit(rt["scpn"]))
    cross = q2(gmv * jit(rt["cross"]))
    subsidy = q2(gmv * jit(rt["subsidy"]))
    comm = q2(gmv * jit(rt["comm"]))
    ad = q2(sku["ad_daily"] * PLAT_AD_FACTOR[plat] * Decimal(PROMO_DAYS)
            * Decimal(str(round(rng.uniform(0.9, 1.1), 4))))
    return dict(pcpn=pcpn, scpn=scpn, cross=cross, subsidy=subsidy,
                ad=ad, comm=comm, refund=cell["promo"]["refund"])


def compute_metrics(cell, nat_lift, cannibal_rate):
    """计算单格全部增量指标（金额2位、计数整数、比率6位）。"""
    b, p, c = cell["base"], cell["promo"], cell["costs"]
    plat = cell["plat"]
    lift = nat_lift[plat]
    L = Decimal(26) / Decimal(BASE_DAYS) * lift   # 26/28×lift

    def exp_money(x):
        return q2(D(x) / Decimal(BASE_DAYS) * Decimal(PROMO_DAYS) * lift)

    def exp_count(x):
        return qi(D(x) / Decimal(BASE_DAYS) * Decimal(PROMO_DAYS) * lift)

    exp = dict(
        gmv=exp_money(b["gmv"]), qty=exp_count(b["qty"]), uv=exp_count(b["uv"]),
        orders=exp_count(b["orders"]), buyers=exp_count(b["buyers"]),
        new=exp_count(b["new"]), refund=exp_money(b["refund"]),
    )
    exp["rep"] = exp["buyers"] - exp["new"]
    inc = dict(
        gmv=q2(p["gmv"] - exp["gmv"]), qty=p["qty"] - exp["qty"],
        uv=p["uv"] - exp["uv"], orders=p["orders"] - exp["orders"],
        buyers=p["buyers"] - exp["buyers"], new=p["new"] - exp["new"],
        rep=p["rep"] - exp["rep"],
    )
    inc_refund = q2(p["refund"] - exp["refund"])
    inc_net_gmv = q2((p["gmv"] - p["refund"]) - (exp["gmv"] - exp["refund"]))
    coupon_cost = q2(c["pcpn"] + c["scpn"] + c["cross"])
    promo_cost = q2(coupon_cost + c["subsidy"] + c["ad"] + c["comm"])
    inc_roi = q6(D(inc["gmv"]) / promo_cost) if promo_cost > 0 else Decimal("0")
    coupon_eff = q6(D(inc["gmv"]) / coupon_cost) if coupon_cost > 0 else Decimal("0")
    subsidy_eff = q6(D(inc["gmv"]) / (c["subsidy"] + c["ad"] + c["comm"])) \
        if (c["subsidy"] + c["ad"] + c["comm"]) > 0 else Decimal("0")
    margin = D(cell["sku"]["margin"])
    gross = q2(q2(inc_net_gmv * margin) - promo_cost)
    adj_inc = q2(D(inc["gmv"]) * (Decimal("1") - cannibal_rate[plat]))
    fails = []
    if inc["gmv"] <= INC_GMV_MAX:
        fails.append("增量GMV≤0")
    if inc_roi < ROI_MIN:
        fails.append("增量ROI<1.0")
    if gross <= GROSS_MIN:
        fails.append("毛利贡献≤0")
    return dict(exp=exp, inc=inc, inc_refund=inc_refund, inc_net_gmv=inc_net_gmv,
                coupon_cost=coupon_cost, promo_cost=promo_cost, inc_roi=inc_roi,
                coupon_eff=coupon_eff, subsidy_eff=subsidy_eff, gross=gross,
                adj_inc_gmv=adj_inc, fails=fails,
                verdict=("无效促销" if fails else "有效促销"))


# ============================================================
# 六、世界构建：先对照组→自然增长系数→活动格→成本→边界判例→指标
# ============================================================
B_ZERO_CELL = ("BD-P15", "JD")     # 增量GMV恰=0.00 判例格
B_ROUND_SKU = "BD-P30"             # 毛利率=0.500000，ROUND_HALF_UP 判例 SKU
B_LOW_CELL = ("BD-P30", "DY")      # 长尾低销判例格（除零守卫验证）


def aggregate_period_rows(rows):
    """把日明细行聚合为 {(sku,plat): {指标:合计}}。"""
    out = {}
    for r in rows:
        key = (r["sku"], r["plat"])
        a = out.setdefault(key, {k: (Decimal("0") if k in ("gmv", "refund") else 0)
                                 for k in ("gmv", "qty", "uv", "orders", "buyers",
                                          "new", "rep", "refund")})
        for k in a:
            a[k] += D(r[k]) if k in ("gmv", "refund") else r[k]
    for a in out.values():
        a["gmv"] = q2(a["gmv"])
        a["refund"] = q2(a["refund"])
    return out


def build_world(seed):
    promo_skus, ctrl_skus = build_skus(seed)
    sku_by_code = {s["code"]: s for s in promo_skus + ctrl_skus}
    lifts = assign_lifts(promo_skus, seed)
    W = dict(seed=seed, promo_skus=promo_skus, ctrl_skus=ctrl_skus,
             sku_by_code=sku_by_code, lifts=lifts)

    # ---- 1) 活动 SKU 基线期日明细 ----
    base_rows = []
    for s in promo_skus:
        for p in PLAT_CODES:
            gmv_series = gen_baseline_gmv_series(s, p, False,
                                                 cell_seed("B", s["code"], p, seed))
            rows = gen_cell_period(s, p, "基线", gmv_series, False,
                                   cell_seed("BM", s["code"], p, seed))
            base_rows.extend(rows)
    assert len(base_rows) == 30 * 3 * BASE_DAYS

    # ---- 2) 对照组基线+活动日明细 → 平台自然增长系数与蚕食率 ----
    ctrl_base_rows, ctrl_promo_rows = [], []
    for s in ctrl_skus:
        for p in PLAT_CODES:
            gmv_b = gen_baseline_gmv_series(s, p, True,
                                            cell_seed("CB", s["code"], p, seed))
            rows_b = gen_cell_period(s, p, "基线", gmv_b, False,
                                     cell_seed("CBM", s["code"], p, seed))
            ctrl_base_rows.extend(rows_b)
            base_total = q2(sum(gmv_b))
            gmv_p = gen_ctrl_promo_gmv_series(s, p, s["ctrl_type"], base_total,
                                              cell_seed("CP", s["code"], p, seed))
            rows_p = gen_cell_period(s, p, "活动", gmv_p, True,
                                     cell_seed("CPM", s["code"], p, seed))
            ctrl_promo_rows.extend(rows_p)
    assert len(ctrl_base_rows) == 9 * 3 * BASE_DAYS
    assert len(ctrl_promo_rows) == 9 * 3 * PROMO_DAYS
    ctrl_base_agg = aggregate_period_rows(ctrl_base_rows)
    ctrl_promo_agg = aggregate_period_rows(ctrl_promo_rows)

    nat_lift, cannibal_rate, ctrl_stat = {}, {}, {}
    for p in PLAT_CODES:
        cross_base = sum(a["gmv"] for (c, pp), a in ctrl_base_agg.items()
                         if pp == p and sku_by_code[c]["ctrl_type"] == "跨品类对照")
        cross_promo = sum(a["gmv"] for (c, pp), a in ctrl_promo_agg.items()
                          if pp == p and sku_by_code[c]["ctrl_type"] == "跨品类对照")
        same_base = sum(a["gmv"] for (c, pp), a in ctrl_base_agg.items()
                        if pp == p and sku_by_code[c]["ctrl_type"] == "同品类对照")
        same_promo = sum(a["gmv"] for (c, pp), a in ctrl_promo_agg.items()
                         if pp == p and sku_by_code[c]["ctrl_type"] == "同品类对照")
        nat = q6((cross_promo / Decimal(PROMO_DAYS)) / (cross_base / Decimal(BASE_DAYS)))
        same_exp = q2(same_base / Decimal(BASE_DAYS) * Decimal(PROMO_DAYS) * nat)
        same_gap = q2(same_exp - same_promo)
        rate = q6(max(Decimal("0"), same_gap / same_exp)) if same_exp > 0 else Decimal("0")
        nat_lift[p], cannibal_rate[p] = nat, rate
        ctrl_stat[p] = dict(cross_base=cross_base, cross_promo=cross_promo,
                            same_base=same_base, same_promo=same_promo,
                            same_expected=same_exp, same_gap=same_gap)
    W.update(nat_lift=nat_lift, cannibal_rate=cannibal_rate, ctrl_stat=ctrl_stat,
             ctrl_base_rows=ctrl_base_rows, ctrl_promo_rows=ctrl_promo_rows)

    # ---- 3) 活动 SKU 基线聚合（供期望与 B_ZERO 判定）----
    base_agg = aggregate_period_rows(base_rows)

    # ---- 4) 活动期日明细（B_ZERO 格按期望值精确分布）----
    promo_rows = []
    for s in promo_skus:
        for p in PLAT_CODES:
            b_gmv = base_agg[(s["code"], p)]["gmv"]
            is_bz = (s["code"], p) == B_ZERO_CELL
            exp_target = None
            if is_bz:
                exp_target = q2(b_gmv / Decimal(BASE_DAYS) * Decimal(PROMO_DAYS)
                                * nat_lift[p])
            gmv_series = gen_promo_gmv_series(
                s, p, b_gmv, lifts[(s["code"], p)], is_bz, exp_target,
                cell_seed("P", s["code"], p, seed))
            rows = gen_cell_period(s, p, "活动", gmv_series, True,
                                   cell_seed("PM", s["code"], p, seed))
            promo_rows.extend(rows)
    assert len(promo_rows) == 30 * 3 * PROMO_DAYS
    W.update(base_rows=base_rows, promo_rows=promo_rows)

    # ---- 5) 单元格聚合与费用成本 ----
    promo_agg = aggregate_period_rows(promo_rows)
    cells = []
    for s in promo_skus:
        for p in PLAT_CODES:
            key = (s["code"], p)
            cell = dict(sku=s, plat=p, base=base_agg[key], promo=promo_agg[key],
                        lift_cell=lifts[key])
            cell["costs"] = gen_costs(cell, s, p,
                                      cell_seed("C", s["code"], p, seed))
            cells.append(cell)
    assert len(cells) == 90
    W["cells"] = cells
    return W


def provisional_metrics(W):
    for cell in W["cells"]:
        cell["m"] = compute_metrics(cell, W["nat_lift"], W["cannibal_rate"])


def apply_boundary_cases(W):
    """边界判例工程：B_ROI 恰=1.00、B_ROUND .005 舍入、B_LOW 长尾守卫。"""
    provisional_metrics(W)
    cells = W["cells"]
    nat_lift, cannibal_rate = W["nat_lift"], W["cannibal_rate"]

    # ---- B_ROI：找一格令 促销成本合计=增量GMV（增量ROI恰=1.000000）----
    b_roi = None
    for cell in sorted(cells, key=lambda c: (c["sku"]["seq"], c["plat"])):
        m = cell["m"]
        inc_gmv = m["inc"]["gmv"]
        if inc_gmv <= 0:
            continue
        others = cell["costs"]["pcpn"] + cell["costs"]["scpn"] + cell["costs"]["cross"] \
            + cell["costs"]["subsidy"] + cell["costs"]["ad"]
        comm = q2(inc_gmv - others)
        lo, hi = cell["promo"]["gmv"] * Decimal("0.004"), cell["promo"]["gmv"] * Decimal("0.22")
        if lo <= comm <= hi:
            b_roi = cell
            cell["costs"]["comm"] = comm
            cell["costs"]["_roi_boundary"] = True
            break
    assert b_roi is not None, "未找到增量ROI恰=1.00判例格"
    W["b_roi_cell"] = (b_roi["sku"]["code"], b_roi["plat"])

    # ---- B_ROUND：SKU-30（毛利率0.5）找 inc_net 分位奇数且 float 路径同向舍入的格 ----
    # 末日退款调整 δ（±1.99元内以0.01步进）使 增量净GMV 分位为奇数（=x.xx5 边界），
    # 并要求 float 运算路径 ROUND(AG*G,2) 与 Decimal HALF_UP 结果一致（缓存可重算）。
    sku30_cells = sorted([c for c in cells if c["sku"]["code"] == B_ROUND_SKU],
                         key=lambda c: -c["promo"]["refund"])
    nat_f0 = {p: float(nat_lift[p]) for p in PLAT_CODES}
    can_f0 = {p: float(cannibal_rate[p]) for p in PLAT_CODES}
    chosen, chosen_delta = None, Decimal("0")
    for cell in sku30_cells:
        m0 = compute_metrics(cell, nat_lift, cannibal_rate)
        last_row = [r for r in W["promo_rows"]
                    if r["sku"] == cell["sku"]["code"] and r["plat"] == cell["plat"]
                    and r["date"] == PROMO_END][0]
        exp_g_f = float(m0["exp"]["gmv"]); exp_r_f = float(m0["exp"]["refund"])
        for dc_ in range(0, 200):
            signs = (1,) if dc_ == 0 else (1, -1)
            for sgn in signs:
                dlt = Decimal(sgn * dc_) / Decimal(100)
                new_ref = q2(D(last_row["refund"]) + dlt)
                if new_ref <= 0:
                    continue
                new_inc_net = q2(m0["inc_net_gmv"] - dlt)
                if int(new_inc_net * 100) % 2 == 0:
                    continue
                # float 路径仿真：活动退款+δ → 增量净GMV → ROUND(×0.5,2)
                new_pref_f = float(q2(cell["promo"]["refund"] + dlt))
                inc_net_f = xf_round(
                    (float(cell["promo"]["gmv"]) - new_pref_f) - (exp_g_f - exp_r_f), 2)
                prod_f = inc_net_f * 0.5
                xl2 = xf_round(prod_f, 2)
                dec2 = q2(D(new_inc_net) * D("0.5"))
                if float(dec2) != xl2:
                    continue
                cost_f = float(m0["promo_cost"])
                gf = xf_round(xf_round(inc_net_f * 0.5, 2) - cost_f, 2)
                gd = float(q2(dec2 - m0["promo_cost"]))
                if abs(gf - gd) > 0.005:
                    continue
                chosen, chosen_delta = cell, dlt
                break
            if chosen is not None:
                break
        if chosen is not None:
            break
    assert chosen is not None, "未找到 ROUND_HALF_UP .005 判例格"
    if chosen_delta != 0:
        last_row["refund"] = q2(D(last_row["refund"]) + chosen_delta)
        key_rows = [r for r in W["promo_rows"]
                    if r["sku"] == chosen["sku"]["code"] and r["plat"] == chosen["plat"]]
        agg = aggregate_period_rows(key_rows)[(chosen["sku"]["code"], chosen["plat"])]
        chosen["promo"] = agg
        chosen["costs"]["refund"] = agg["refund"]
        chosen["_round_delta"] = float(chosen_delta)
    # 重新计算全部指标（B_ROI 佣金与 B_ROUND 退款均已落定）
    for cell in cells:
        cell["m"] = compute_metrics(cell, nat_lift, cannibal_rate)
    W["b_round_cell"] = cell_view(chosen)
    W["b_round_delta"] = float(chosen_delta)

    # ---- B_LOW：长尾低销格验证（不做改动，仅标记）----
    low = [c for c in cells if (c["sku"]["code"], c["plat"]) == B_LOW_CELL]
    assert len(low) == 1
    W["b_low_cell"] = low[0]
    return W


def cell_view(c):
    """单元格判定视图（供 invalid_cells / boundary_cases / stats 使用）。"""
    return dict(sku=c["sku"]["code"], name=c["sku"]["name"], cat=c["sku"]["cat"],
                cat_name=c["sku"]["cat_name"], plat=c["plat"],
                inc_gmv=float(c["m"]["inc"]["gmv"]),
                inc_net_gmv=float(c["m"]["inc_net_gmv"]),
                inc_roi=float(c["m"]["inc_roi"]),
                coupon_eff=float(c["m"]["coupon_eff"]),
                gross=float(c["m"]["gross"]),
                adj_inc=float(c["m"]["adj_inc_gmv"]),
                promo_gmv=float(c["promo"]["gmv"]),
                promo_cost=float(c["m"]["promo_cost"]),
                fails=c["m"]["fails"], verdict=c["m"]["verdict"])


def finalize_world(W):
    """全部边界工程完成后做最终指标与多维聚合。"""
    cells = W["cells"]
    # 重算一次指标（保证与最终数据一致）
    for cell in cells:
        cell["m"] = compute_metrics(cell, W["nat_lift"], W["cannibal_rate"])
    # 平台/品类/全店聚合
    def agg_group(keyfn):
        g = defaultdict(lambda: dict(gmv=D(0), qty=0, refund=D(0),
                                     inc_gmv=D(0), inc_net=D(0), cost_promo=D(0),
                                     new=0, rep=0, buyers=0, count=0, gross=D(0),
                                     coupon=D(0), adj_inc=D(0)))
        for c in cells:
            k = keyfn(c)
            a = g[k]
            a["gmv"] += c["promo"]["gmv"]; a["qty"] += c["promo"]["qty"]
            a["refund"] += c["promo"]["refund"]
            a["inc_gmv"] += c["m"]["inc"]["gmv"]
            a["inc_net"] += c["m"]["inc_net_gmv"]
            a["cost_promo"] += c["m"]["promo_cost"]
            a["new"] += c["m"]["inc"]["new"]; a["rep"] += c["m"]["inc"]["rep"]
            a["buyers"] += c["m"]["inc"]["buyers"]
            a["count"] += 1
            a["gross"] += c["m"]["gross"]; a["coupon"] += c["m"]["coupon_cost"]
            a["adj_inc"] += c["m"]["adj_inc_gmv"]
        for a in g.values():
            for kk in ("gmv", "refund", "inc_gmv", "inc_net", "cost_promo",
                       "gross", "coupon", "adj_inc"):
                a[kk] = q2(a[kk])
        return g
    W["plat_agg"] = agg_group(lambda c: c["plat"])
    W["cat_agg"] = agg_group(lambda c: c["sku"]["cat"])
    W["grand"] = agg_group(lambda c: "ALL")
    W["invalid_cells"] = [cell_view(c) for c in cells
                          if c["m"]["verdict"] == "无效促销"]
    return W


def world_assertions(W):
    """计数闭合 + 金额勾稽差=0 + 判例存在性。"""
    errs = []
    cells = W["cells"]
    # 计数闭合
    if len(W["base_rows"]) != 2520: errs.append(f"base_rows={len(W['base_rows'])}")
    if len(W["promo_rows"]) != 2340: errs.append(f"promo_rows={len(W['promo_rows'])}")
    if len(W["ctrl_base_rows"]) != 756: errs.append(f"ctrl_base={len(W['ctrl_base_rows'])}")
    if len(W["ctrl_promo_rows"]) != 702: errs.append(f"ctrl_promo={len(W['ctrl_promo_rows'])}")
    if len(cells) != 90: errs.append(f"cells={len(cells)}")
    # 金额勾稽：平台合计=品类合计=全店（分组求和闭合）
    g = W["grand"]["ALL"]
    sum_plat_gmv = q2(sum(W["plat_agg"][p]["gmv"] for p in PLAT_CODES))
    sum_plat_inc = q2(sum(W["plat_agg"][p]["inc_gmv"] for p in PLAT_CODES))
    if sum_plat_gmv != g["gmv"] or sum_plat_inc != g["inc_gmv"]:
        errs.append(f"平台合计与全店不闭合 {sum_plat_gmv}/{sum_plat_inc} vs {g['gmv']}/{g['inc_gmv']}")
    cats = set(c["sku"]["cat"] for c in cells)
    sum_cat_gmv = q2(sum(W["cat_agg"][c]["gmv"] for c in cats))
    sum_cat_inc = q2(sum(W["cat_agg"][c]["inc_gmv"] for c in cats))
    if sum_cat_gmv != g["gmv"] or sum_cat_inc != g["inc_gmv"]:
        errs.append(f"品类合计与全店不闭合 {sum_cat_gmv}/{sum_cat_inc} vs {g['gmv']}/{g['inc_gmv']}")
    # 增量恒等式：Σinc_gmv = Σpromo - Σexpected
    sum_promo = q2(sum(c["promo"]["gmv"] for c in cells))
    sum_exp = q2(sum(c["m"]["exp"]["gmv"] for c in cells))
    if q2(sum_promo - sum_exp) != g["inc_gmv"]:
        errs.append(f"增量GMV恒等式不成立 {sum_promo}-{sum_exp}!={g['inc_gmv']}")
    # 新客+复购=买家增量（计数级）
    for c in cells:
        m = c["m"]
        if m["inc"]["new"] + m["inc"]["rep"] != m["inc"]["buyers"]:
            errs.append(f"新客复购不闭合 {c['sku']['code']}/{c['plat']}")
            break
    # lift 与蚕食率区间
    for p in PLAT_CODES:
        if not (Decimal("1.5") <= W["nat_lift"][p] <= Decimal("4.5")):
            errs.append(f"lift[{p}]={W['nat_lift'][p]} 越界")
        if not (Decimal("0") <= W["cannibal_rate"][p] <= Decimal("0.30")):
            errs.append(f"cannibal[{p}]={W['cannibal_rate'][p]} 越界")
    # 判例
    bz = [c for c in cells if (c["sku"]["code"], c["plat"]) == B_ZERO_CELL]
    if not bz or bz[0]["m"]["inc"]["gmv"] != Decimal("0.00"):
        errs.append("B_ZERO 增量GMV≠0")
    br = [c for c in cells if (c["sku"]["code"], c["plat"]) == W["b_roi_cell"]]
    if not br or br[0]["m"]["inc_roi"] != Decimal("1.000000"):
        errs.append(f"B_ROI roi={br[0]['m']['inc_roi'] if br else 'NA'}")
    rc = [c for c in cells if (c["sku"]["code"], c["plat"]) ==
          (W["b_round_cell"]["sku"], W["b_round_cell"]["plat"])]
    if not rc:
        errs.append("B_ROUND 格缺失")
    else:
        prod = rc[0]["m"]["inc_net_gmv"] * D(rc[0]["sku"]["margin"])
        if (prod * 10000) % 10 != 0 or int(prod * 1000) % 10 != 5:
            errs.append(f"B_ROUND 未命中 .005: {prod}")
    n_inv = len(W["invalid_cells"])
    if not (10 <= n_inv <= 30):
        errs.append(f"无效促销数={n_inv} 越界[10,30]")
    return errs


def build_and_check(seed):
    W = build_world(seed)
    W = apply_boundary_cases(W)
    W = finalize_world(W)
    errs = world_assertions(W)
    return W, errs


# ============================================================
# 七、附件01 双11大促增量评估任务总账
# ============================================================
def write_att01(W):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务总账"
    g = W["grand"]["ALL"]
    rows = [
        ["评估对象", f"{ENTITY}（{LEGAL_ENTITY}）双11大促活动增量效果", "活动期间", f"{PROMO_START.isoformat()} 至 {PROMO_END.isoformat()}（共{PROMO_DAYS}天）"],
        ["基线期间", f"活动前28天：{BASE_START.isoformat()} 至 {BASE_END.isoformat()}（共{BASE_DAYS}天）", "对照组期间", f"{CTRL_START.isoformat()} 至 {CTRL_END.isoformat()}（共{CTRL_DAYS}天）"],
        ["销售渠道", "天猫 / 京东 / 抖音 3 个平台", "活动SKU数", "30 个（6 品类 × 5 SKU）"],
        ["对照SKU数", "9 个（6 同品类对照 + 3 跨品类对照，均未参加本次活动）", "日明细规模", "活动期 3平台×30SKU×26天=2340 行；基线期 2520 行；对照组 1458 行"],
        ["评估指标", "净GMV、增量GMV、增量销量、增量ROI、券成本效率、新客增量、复购拉动、毛利贡献、自相蚕食", "判定输出", "逐SKU/渠道增量效果、无效促销清单、下一轮促销门槛建议"],
        ["活动期订单GMV合计", float(g["gmv"]), "基线期订单GMV合计", float(q2(sum(c["base"]["gmv"] for c in W["cells"])))],
        ["增量GMV合计", float(g["inc_gmv"]), "促销成本合计", float(g["cost_promo"])],
        ["归集要求", "SKU×平台单元格→平台→品类→全店四级闭合，金额勾稽差=0.00元", "口径文件", "增量指标公式与判定阈值详见附件05（唯一口径家）"],
    ]
    write_table(ws, 1, ["项目", "内容", "项目", "内容"], rows,
                fmts={2: NUM2_FMT, 4: NUM2_FMT}, widths=[16, 66, 16, 40],
                title=f"{ENTITY} · 附件01 双11大促增量效果评估任务总账",
                notes=["口径：本附件只提供评估范围、期间与任务安排；全部计算公式、判定阈值与门槛规则以附件05为唯一口径，数据明细见附件03/04，档案见附件02。"])
    wb.save(os.path.join(ATT, "附件01_双11大促增量评估任务总账.xlsx"))
    print("att01 done")


# ============================================================
# 八、附件02 平台与商品档案台账
# ============================================================
def write_att02(W):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "平台清单"
    prows = [[p[0], p[1], p[2], "参与本次双11活动", "CNY"] for p in PLATFORMS]
    write_table(ws, 1, ["平台编码", "平台名称", "平台说明", "活动参与状态", "币种"], prows,
                widths=[10, 10, 40, 16, 8],
                title=f"{ENTITY} · 附件02 平台清单（{len(PLATFORMS)}个平台）",
                notes=["口径：三平台均为棉朵BloomBaby官方旗舰店口径，全部30个活动SKU在三平台同步开售。"])
    ws2 = wb.create_sheet("活动SKU目录")
    srows = []
    for s in W["promo_skus"]:
        price, cost = SKU_PRICE[s["cat"]]
        srows.append([s["code"], s["name"], s["cat"], s["cat_name"], price, cost,
                      s["margin"], "天猫/京东/抖音"])
    write_table(ws2, 1, ["SKU编码", "SKU名称", "品类编码", "品类", "活动期参考价元", "供货成本元",
                         "毛利率", "销售平台"], srows,
                fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO6_FMT},
                widths=[10, 44, 10, 12, 13, 12, 10, 18],
                title=f"{ENTITY} · 附件02 活动SKU目录（{len(srows)}个）",
                notes=["口径：毛利率为活动期成交口径（活动价-供货成本）/活动价，保留6位小数；参考价与成本价仅作档案，增量毛利贡献以毛利率字段直接乘增量净GMV。"])
    ws3 = wb.create_sheet("对照SKU目录")
    crows = []
    for s in W["ctrl_skus"]:
        price, cost = SKU_PRICE[s["cat"]]
        crows.append([s["code"], s["name"], s["cat"], s["cat_name"], s["ctrl_type"],
                      price, cost, s["margin"], "天猫/京东/抖音", "未参加本次活动"])
    write_table(ws3, 1, ["SKU编码", "SKU名称", "品类编码", "品类", "对照类型", "参考价元",
                         "供货成本元", "毛利率", "销售平台", "活动状态"], crows,
                fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: RATIO6_FMT},
                widths=[10, 46, 10, 12, 12, 11, 12, 10, 16, 14],
                title=f"{ENTITY} · 附件02 对照SKU目录（{len(crows)}个）",
                notes=["口径：同品类对照用于识别自相蚕食（与活动SKU可替代）；跨品类对照用于识别平台自然增长系数（品类未被活动覆盖）。"])
    wb.save(os.path.join(ATT, "附件02_平台与商品档案台账.xlsx"))
    print("att02 done")


# ============================================================
# 九、附件03 活动期经营与费用明细台账
# ============================================================
def write_att03(W):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "活动期日明细"
    sku_name = {s["code"]: s["name"] for s in W["promo_skus"]}
    sku_cat = {s["code"]: s["cat_name"] for s in W["promo_skus"]}
    plat_name = {p[0]: p[1] for p in PLATFORMS}
    rows = []
    for r in sorted(W["promo_rows"], key=lambda x: (x["date"], x["sku"], x["plat"])):
        rows.append([r["date"], r["sku"], sku_name[r["sku"]], sku_cat[r["sku"]],
                     r["plat"], plat_name[r["plat"]], r["gmv"], r["qty"], r["uv"],
                     r["orders"], r["buyers"], r["new"], r["rep"], r["refund"]])
    write_table(ws, 1,
                ["日期", "SKU编码", "SKU名称", "品类", "平台编码", "平台名称", "订单GMV元",
                 "销量件", "客流UV", "订单数", "支付买家数", "新客买家数", "复购买家数",
                 "退款退货额元"],
                rows,
                fmts={1: DATE_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                      11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT},
                widths=[11, 9, 42, 11, 9, 8, 12, 8, 9, 8, 10, 9, 10, 12],
                title=f"{ENTITY} · 附件03 活动期日明细台账（{PROMO_START.isoformat()}~{PROMO_END.isoformat()}，{len(rows)}行）",
                notes=["口径：订单GMV为支付口径成交金额；新客买家数+复购买家数=支付买家数（同一买家按是否复购互斥归类）；退款退货额为当日发生退货金额。"])
    ws2 = wb.create_sheet("促销费用成本台账")
    crows = []
    for c in sorted(W["cells"], key=lambda x: (x["sku"]["seq"], PLAT_CODES.index(x["plat"]))):
        co = c["costs"]
        cpn = q2(co["pcpn"] + co["scpn"] + co["cross"])
        crows.append([c["sku"]["code"], c["sku"]["name"], c["sku"]["cat_name"],
                      c["plat"], plat_name[c["plat"]], co["pcpn"], co["scpn"],
                      co["cross"], co["subsidy"], co["ad"], co["comm"],
                      co["refund"], cpn, q2(cpn + co["subsidy"] + co["ad"] + co["comm"]),
                      c["promo"]["gmv"]])
    write_table(ws2, 1,
                ["SKU编码", "SKU名称", "品类", "平台编码", "平台名称", "平台券成本元",
                 "店铺券成本元", "跨店满减让利元", "平台补贴承担元", "广告消耗元",
                 "达人佣金元", "退款退货额元", "券类成本合计元", "促销成本合计元", "活动期GMV元"],
                crows,
                fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
                      11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT},
                widths=[10, 40, 11, 9, 8, 12, 12, 13, 13, 11, 11, 12, 13, 13, 13],
                title=f"{ENTITY} · 附件03 促销费用成本台账（{len(crows)}个SKU×平台单元格）",
                notes=["口径：各费用项均为商家承担口径；券类成本合计=平台券+店铺券+跨店满减；促销成本合计=券类成本+平台补贴承担+广告消耗+达人佣金（不含退款，退款为收入侧抵减）。"])
    wb.save(os.path.join(ATT, "附件03_活动期经营与费用明细台账.xlsx"))
    print("att03 done")


# ============================================================
# 十、附件04 基线期与对照组明细台账
# ============================================================
def write_att04(W):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "基线期日明细"
    sku_name = {s["code"]: s["name"] for s in W["promo_skus"]}
    sku_cat = {s["code"]: s["cat_name"] for s in W["promo_skus"]}
    plat_name = {p[0]: p[1] for p in PLATFORMS}
    rows = []
    for r in sorted(W["base_rows"], key=lambda x: (x["date"], x["sku"], x["plat"])):
        rows.append([r["date"], r["sku"], sku_name[r["sku"]], sku_cat[r["sku"]],
                     r["plat"], plat_name[r["plat"]], r["gmv"], r["qty"], r["uv"],
                     r["orders"], r["buyers"], r["new"], r["rep"], r["refund"]])
    write_table(ws, 1,
                ["日期", "SKU编码", "SKU名称", "品类", "平台编码", "平台名称", "订单GMV元",
                 "销量件", "客流UV", "订单数", "支付买家数", "新客买家数", "复购买家数",
                 "退款退货额元"],
                rows,
                fmts={1: DATE_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                      11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT},
                widths=[11, 9, 42, 11, 9, 8, 12, 8, 9, 8, 10, 9, 10, 12],
                title=f"{ENTITY} · 附件04 基线期日明细台账（{BASE_START.isoformat()}~{BASE_END.isoformat()}，{len(rows)}行）",
                notes=["口径：基线期为活动前28天常态经营期，无平台券/店铺券/跨店满减/平台补贴/达人佣金等促销费用；新客/复购买家数口径与活动期一致。"])
    ws2 = wb.create_sheet("对照组日明细")
    ctrl_name = {s["code"]: s["name"] for s in W["ctrl_skus"]}
    ctrl_cat = {s["code"]: s["cat_name"] for s in W["ctrl_skus"]}
    ctrl_type = {s["code"]: s["ctrl_type"] for s in W["ctrl_skus"]}
    rows2 = []
    for r in sorted(W["ctrl_base_rows"] + W["ctrl_promo_rows"],
                    key=lambda x: (x["date"], x["sku"], x["plat"])):
        period = "基线期" if r["date"] <= BASE_END else "活动期"
        rows2.append([r["date"], period, r["sku"], ctrl_name[r["sku"]],
                      ctrl_cat[r["sku"]], ctrl_type[r["sku"]], r["plat"],
                      plat_name[r["plat"]], r["gmv"], r["qty"], r["uv"],
                      r["orders"], r["buyers"], r["new"], r["rep"], r["refund"]])
    write_table(ws2, 1,
                ["日期", "统计期间", "SKU编码", "SKU名称", "品类", "对照类型", "平台编码",
                 "平台名称", "订单GMV元", "销量件", "客流UV", "订单数", "支付买家数",
                 "新客买家数", "复购买家数", "退款退货额元"],
                rows2,
                fmts={1: DATE_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
                      13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: NUM2_FMT},
                widths=[11, 9, 9, 42, 11, 12, 9, 8, 12, 8, 9, 8, 10, 9, 10, 12],
                title=f"{ENTITY} · 附件04 对照组日明细台账（{len(rows2)}行，{CTRL_START.isoformat()}~{CTRL_END.isoformat()}）",
                notes=["口径：对照组SKU全程未参加本次活动；同品类对照与活动SKU品类相同可相互替代，用于识别自相蚕食；跨品类对照所在品类未被活动覆盖，用于识别平台自然增长系数。"])
    wb.save(os.path.join(ATT, "附件04_基线期与对照组明细台账.xlsx"))
    print("att04 done")


# ============================================================
# 十一、附件05 增量判定与门槛规范（唯一口径家）
# ============================================================
def write_att05(W):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "增量指标口径"
    mrows = [
        ["平台自然增长系数", "nat_lift_p = ROUND(跨品类对照活动期日均GMV ÷ 跨品类对照基线期日均GMV, 6)", "分平台计算，作用于该平台全部基线外推指标"],
        ["期望GMV", "ROUND(基线期GMV合计 ÷ 28 × 26 × nat_lift_p, 2)", "无促销情景下的反事实GMV"],
        ["增量GMV", "活动期GMV合计 − 期望GMV", "核心增量指标，可正可负"],
        ["期望退款", "ROUND(基线期退款合计 ÷ 28 × 26 × nat_lift_p, 2)", "与期望GMV同口径外推"],
        ["增量退款", "活动期退款合计 − 期望退款", "活动期退款高于基线外推部分视为促销引致"],
        ["增量净GMV", "(活动期GMV−活动期退款) − (期望GMV−期望退款)", "增量口径的净收入口径"],
        ["期望计数指标", "期望销量/UV/订单/买家/新客 = ROUND(基线合计 ÷ 28 × 26 × nat_lift_p, 0)", "计数类期望值四舍五入为整数；期望复购=期望买家−期望新客"],
        ["增量销量/买家/新客/复购", "活动期合计 − 期望值", "复购拉动=增量复购买家数；新客增量=增量新客买家数"],
        ["券类成本", "平台券成本+店铺券成本+跨店满减让利", "三项均为商家承担口径"],
        ["促销成本合计", "券类成本+平台补贴承担+广告消耗+达人佣金", "不含退款（退款为收入侧抵减）"],
        ["增量ROI", "增量GMV ÷ 促销成本合计（保留6位小数；成本=0时记0）", "衡量每元促销投入带来的增量GMV"],
        ["券成本效率", "增量GMV ÷ 券类成本（保留6位小数；券成本=0时记0）", "衡量券让利的增量转化效率"],
        ["毛利贡献额", "ROUND(增量净GMV × SKU毛利率, 2) − 促销成本合计", "扣除促销投入后的增量毛利净贡献"],
        ["自相蚕食率", "max(0, 1 − 同品类对照活动GMV ÷ 同品类对照期望GMV)，分平台", "同品类对照未达自然增长预期的缺口率"],
        ["蚕食调整后增量GMV", "增量GMV × (1 − 自相蚕食率_p)", "剔除疑似自有商品间转移后的保守增量"],
        ["恰压线口径", "增量ROI<1.0判无效（恰=1.00不触发ROI判据但仍需过毛利贡献）；增量GMV≤0判无效（恰=0按无效）；毛利贡献≤0判无效", "闭区间边界按低档判定"],
    ]
    write_table(ws, 1, ["指标", "计算公式（唯一口径）", "口径说明"], mrows,
                widths=[16, 78, 52],
                title=f"{ENTITY} · 附件05 增量指标计算口径（唯一事实家）",
                notes=["口径：所有期望值=基线合计÷28×26×平台自然增长系数；金额ROUND_HALF_UP保留2位、计数ROUND保留整数、比率保留6位小数。"])
    ws2 = wb.create_sheet("无效促销判定规则")
    vrows = [
        ["判定对象", "SKU×平台单元格（30 SKU × 3 平台 = 90 格）", "逐格判定，SKU级无效清单按格汇总"],
        ["无效判据一", "增量GMV ≤ 0", "活动GMV未超过自然增长预期，促销无增量"],
        ["无效判据二", "增量ROI < 1.0", "增量GMV不足以覆盖促销成本合计"],
        ["无效判据三", "毛利贡献额 ≤ 0", "扣除促销成本后增量毛利为负"],
        ["判定逻辑", "任一判据成立即判无效促销；三项同时成立为复合无效", "有效促销=三项判据全部不成立"],
        ["恰压线", "增量ROI恰=1.00不触发判据二；增量GMV恰=0.00触发判据一判无效", "阈值边界按闭区间低档处理"],
        ["复核口径", "无效清单须附判据命中明细与蚕食调整后增量GMV供复核", "蚕食调整为参考列，不改变判定"],
    ]
    write_table(ws2, 1, ["规则项", "规则内容", "说明"], vrows, widths=[14, 66, 56],
                title=f"{ENTITY} · 附件05 无效促销判定规则",
                notes=["口径：判定仅依据本规则与附件数据，不得引入附件外假设。"])
    ws3 = wb.create_sheet("归集闭合校验口径")
    crows = [
        ["计数闭合", "日明细行数=SKU×平台格数×天数；活动期2340行、基线期2520行、对照组1458行", "行数必须精确相等"],
        ["金额闭合", "单元格GMV/销量/买家/新客/复购/退款=日明细加总；平台合计=品类合计=全店合计", "金额差异容差0.00元（ROUND_HALF_UP后）"],
        ["增量闭合", "Σ增量GMV=Σ活动GMV−Σ期望GMV；Σ新客增量+Σ复购拉动=Σ买家增量", "逐级加总差异=0"],
        ["成本闭合", "单元格促销成本=券类+补贴+广告+佣金；券类=平台券+店铺券+跨店满减", "费用台账与日明细退款勾稽"],
        ["对照组闭合", "跨品类对照/同品类对照分组合计=对照组总计；自然增长系数与蚕食率分平台唯一", "系数保留6位小数"],
        ["差异判定", "任一层级差异≠0即判不闭合，须回查明细修正后重新归集", "闭合是底稿可信前提"],
    ]
    write_table(ws3, 1, ["校验主题", "闭合口径"], crows, widths=[14, 96],
                title=f"{ENTITY} · 附件05 归集闭合校验口径")
    ws4 = wb.create_sheet("下一轮门槛建议规则")
    trows = [
        ["SKU级门槛", "下轮仅保留增量ROI≥1.5且毛利贡献>0的SKU×平台格参评；增量GMV≤0或毛利贡献≤0的格直接排除", "无效清单SKU下轮不再报名或调整机制"],
        ["券类门槛", "券成本效率<1.2的品类下轮削减店铺券/跨店满减叠加；券成本效率≥2.0的品类可维持", "券让利须换取足额增量GMV"],
        ["补贴与佣金门槛", "平台补贴承担+达人佣金占活动GMV>18%的平台下轮压降费率或提高坑产要求", "抖音达人佣金单独设上限"],
        ["品类门槛", "品类增量ROI<1.0或品类毛利贡献<0的品类下轮退出大促", "品类级去留以聚合指标判定"],
        ["新客门槛", "新客增量≤0且复购拉动≤0的格下轮不再投放拉新预算", "拉新预算向高新客增量格倾斜"],
        ["蚕食门槛", "自相蚕食率>8%的平台下轮收窄活动SKU范围或设置对照组监测", "防止大促仅搬家不增量"],
        ["复查机制", "下轮活动沿用同口径基线与对照组，期末复核门槛命中率", "口径一致才可比"],
    ]
    write_table(ws4, 1, ["门槛维度", "建议规则"], trows, widths=[14, 110],
                title=f"{ENTITY} · 附件05 下一轮促销门槛建议规则",
                notes=["口径：门槛建议基于本次评估结果分平台/品类/SKU三级给出，阈值为本轮核定口径，可在下轮复盘时修订。"])
    wb.save(os.path.join(ATT, "附件05_增量判定与门槛规范.xlsx"))
    print("att05 done")


# ============================================================
# 十二、Excel 语义复算工具（公式缓存按 IEEE754 双精度路径求值）
# ============================================================
def xf_round(x, digits):
    """模拟 Excel ROUND(x,digits)：对 double 运算结果做 HALF_UP（正数即半离零）。"""
    q = Decimal(1).scaleb(-digits)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))


def compute_metrics_flt(cell, nat_lift_f, cannibal_f):
    """与 compute_metrics 同口径，但全部按 float 运算路径求值（=缓存值）。"""
    b, p, c = cell["base"], cell["promo"], cell["costs"]
    plat = cell["plat"]
    lift = nat_lift_f[plat]
    bf = {k: float(b[k]) for k in b}
    pf = {k: float(p[k]) for k in p}
    cf = {k: float(c[k]) for k in ("pcpn", "scpn", "cross", "subsidy", "ad", "comm")}

    def exp_money(x):
        return xf_round(x / 28.0 * 26.0 * lift, 2)

    def exp_count(x):
        return xf_round(x / 28.0 * 26.0 * lift, 0)

    exp_gmv = exp_money(bf["gmv"])
    exp_refund = exp_money(bf["refund"])
    exp = dict(gmv=exp_gmv, refund=exp_refund,
               qty=exp_count(bf["qty"]), uv=exp_count(bf["uv"]),
               orders=exp_count(bf["orders"]), buyers=exp_count(bf["buyers"]),
               new=exp_count(bf["new"]))
    exp["rep"] = exp["buyers"] - exp["new"]
    inc = dict(
        gmv=xf_round(pf["gmv"] - exp["gmv"], 2),
        qty=pf["qty"] - exp["qty"], uv=pf["uv"] - exp["uv"],
        orders=pf["orders"] - exp["orders"], buyers=pf["buyers"] - exp["buyers"],
        new=pf["new"] - exp["new"], rep=pf["rep"] - exp["rep"],
    )
    inc_net = (pf["gmv"] - pf["refund"]) - (exp["gmv"] - exp["refund"])
    inc_net = xf_round(inc_net, 2)
    coupon_cost = xf_round(cf["pcpn"] + cf["scpn"] + cf["cross"], 2)
    promo_cost = xf_round(coupon_cost + cf["subsidy"] + cf["ad"] + cf["comm"], 2)
    inc_roi = xf_round(inc["gmv"] / promo_cost, 6) if promo_cost > 0 else 0.0
    coupon_eff = xf_round(inc["gmv"] / coupon_cost, 6) if coupon_cost > 0 else 0.0
    subsidy_cost = cf["subsidy"] + cf["ad"] + cf["comm"]
    subsidy_eff = xf_round(inc["gmv"] / subsidy_cost, 6) if subsidy_cost > 0 else 0.0
    margin = float(cell["sku"]["margin"])
    gross = xf_round(xf_round(inc_net * margin, 2) - promo_cost, 2)
    adj_inc = xf_round(inc["gmv"] * (1.0 - cannibal_f[plat]), 2)
    fails = []
    if inc["gmv"] <= 0.0:
        fails.append("增量GMV≤0")
    if inc_roi < 1.0:
        fails.append("增量ROI<1.0")
    if gross <= 0.0:
        fails.append("毛利贡献≤0")
    return dict(exp=exp, inc=inc, inc_net_gmv=inc_net, coupon_cost=coupon_cost,
                promo_cost=promo_cost, inc_roi=inc_roi, coupon_eff=coupon_eff,
                subsidy_eff=subsidy_eff, gross=gross, adj_inc_gmv=adj_inc,
                fails=fails, verdict=("无效促销" if fails else "有效促销"))


def consistency_check(W):
    """Decimal 指标（stats/判定真相）与 float 指标（Excel 缓存显示）必须全等。
    返回差异列表；空列表=该 seed 可用。"""
    nat_f = {p: float(W["nat_lift"][p]) for p in PLAT_CODES}
    can_f = {p: float(W["cannibal_rate"][p]) for p in PLAT_CODES}
    errs = []

    def dm(d):
        return Decimal(str(d))

    for c in W["cells"]:
        key = f"{c['sku']['code']}/{c['plat']}"
        mf = compute_metrics_flt(c, nat_f, can_f)
        m = c["m"]
        if mf["verdict"] != m["verdict"]:
            errs.append(f"{key} verdict {mf['verdict']}!={m['verdict']}")
        if sorted(mf["fails"]) != sorted(m["fails"]):
            errs.append(f"{key} fails {mf['fails']}!={m['fails']}")
        pairs = [
            ("exp.gmv", m["exp"]["gmv"], mf["exp"]["gmv"], "d2"),
            ("exp.refund", m["exp"]["refund"], mf["exp"]["refund"], "d2"),
            ("exp.qty", m["exp"]["qty"], mf["exp"]["qty"], "i"),
            ("exp.uv", m["exp"]["uv"], mf["exp"]["uv"], "i"),
            ("exp.orders", m["exp"]["orders"], mf["exp"]["orders"], "i"),
            ("exp.buyers", m["exp"]["buyers"], mf["exp"]["buyers"], "i"),
            ("exp.new", m["exp"]["new"], mf["exp"]["new"], "i"),
            ("exp.rep", m["exp"]["rep"], mf["exp"]["rep"], "i"),
            ("inc.gmv", m["inc"]["gmv"], mf["inc"]["gmv"], "d2"),
            ("inc.qty", m["inc"]["qty"], mf["inc"]["qty"], "i"),
            ("inc.uv", m["inc"]["uv"], mf["inc"]["uv"], "i"),
            ("inc.orders", m["inc"]["orders"], mf["inc"]["orders"], "i"),
            ("inc.buyers", m["inc"]["buyers"], mf["inc"]["buyers"], "i"),
            ("inc.new", m["inc"]["new"], mf["inc"]["new"], "i"),
            ("inc.rep", m["inc"]["rep"], mf["inc"]["rep"], "i"),
            ("inc_net", m["inc_net_gmv"], mf["inc_net_gmv"], "d2"),
            ("coupon", m["coupon_cost"], mf["coupon_cost"], "d2"),
            ("cost", m["promo_cost"], mf["promo_cost"], "d2"),
            ("gross", m["gross"], mf["gross"], "d2"),
            ("adj", m["adj_inc_gmv"], mf["adj_inc_gmv"], "d2"),
            ("roi", m["inc_roi"], mf["inc_roi"], "d6"),
            ("ceff", m["coupon_eff"], mf["coupon_eff"], "d6"),
            ("seff", m["subsidy_eff"], mf["subsidy_eff"], "d6"),
        ]
        for name, dv, fv, mode in pairs:
            if mode == "i":
                if int(fv) != int(dv):
                    errs.append(f"{key} {name} {fv}!={dv}")
            elif mode == "d2":
                if dm(fv) != dv:
                    errs.append(f"{key} {name} {fv}!={dv}")
            else:
                if dm(f"{fv:.6f}") != dv:
                    errs.append(f"{key} {name} {fv}!={dv}")
        # B_ZERO 判例：float 路径增量GMV必须恰=0（判例在交付物中可见）
        if (c["sku"]["code"], c["plat"]) == B_ZERO_CELL and mf["inc"]["gmv"] != 0.0:
            errs.append(f"{key} B_ZERO float inc={mf['inc']['gmv']}")
    return errs


# ============================================================
# 十三、交付物：双11大促增量效果评估底稿（真实公式+OOXML缓存）
# ============================================================
def build_deliverable(W):
    FORMULA_CACHE.clear()
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "增量评估结论总览"
    ws_det = wb.create_sheet("SKU渠道增量明细")
    ws_plat = wb.create_sheet("平台维度增量汇总")
    ws_cat = wb.create_sheet("品类维度增量汇总")
    ws_cost = wb.create_sheet("费用与券成本分析")
    ws_ctrl = wb.create_sheet("对照组与蚕食分析")
    ws_inv = wb.create_sheet("无效促销清单")
    ws_rep = wb.create_sheet("门槛建议与评估报告")

    DET = "'SKU渠道增量明细'"
    PLT = "'平台维度增量汇总'"
    CTG = "'品类维度增量汇总'"
    CTC = "'对照组与蚕食分析'"
    INV = "'无效促销清单'"
    D_FIRST, D_LAST = 4, 4 + 90 - 1                      # 4..93
    P_FIRST, P_LAST = 4, 4 + 3 - 1                        # 4..6
    C_FIRST, C_LAST = 4, 4 + 6 - 1                        # 4..9
    K_FIRST, K_LAST = 4, 4 + 3 - 1                        # 对照组平台行 4..6
    # 明细列号（1基）
    DC = dict(sku=1, name=2, catc=3, catn=4, plat=5, platn=6, margin=7,
              bgmv=8, bqty=9, buv=10, bo=11, bb=12, bn=13, br=14, brf=15,
              pgmv=16, pqty=17, puv=18, po=19, pb=20, pn=21, pr=22, prf=23,
              pcpn=24, scpn=25, cross=26, subs=27, ad=28, comm=29,
              exp_gmv=30, inc_gmv=31, net_p=32, net_i=33, inc_qty=34,
              inc_new=35, inc_rep=36, coupon=37, cost=38, roi=39,
              ceff=40, gross=41, canrate=42, adjinc=43, verdict=44, fails=45)
    LC = {c: get_column_letter(v) for c, v in DC.items()}
    R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
    RP = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
    # 平台 lift/蚕食率 在对照组表的行（TM=4 JD=5 DY=6）
    plat_row = {"TM": 4, "JD": 5, "DY": 6}
    plat_lift_ref = {p: f"{CTC}!$G${plat_row[p]}" for p in PLAT_CODES}
    plat_can_ref = {p: f"{CTC}!$L${plat_row[p]}" for p in PLAT_CODES}

    # ---- 预计算 float 指标 ----
    nat_f = {p: float(W["nat_lift"][p]) for p in PLAT_CODES}
    can_f = {p: float(W["cannibal_rate"][p]) for p in PLAT_CODES}
    mf = {}
    for cell in W["cells"]:
        mf[(cell["sku"]["code"], cell["plat"])] = compute_metrics_flt(
            cell, nat_f, can_f)

    # ---- Sheet2 SKU渠道增量明细 ----
    cells_sorted = sorted(W["cells"], key=lambda c: (c["sku"]["seq"], PLAT_CODES.index(c["plat"])))
    det_head = ["SKU编码", "SKU名称", "品类编码", "品类", "平台编码", "平台名称", "毛利率",
                "基线GMV", "基线销量", "基线UV", "基线订单", "基线买家", "基线新客",
                "基线复购", "基线退款", "活动GMV", "活动销量", "活动UV", "活动订单",
                "活动买家", "活动新客", "活动复购", "活动退款", "平台券", "店铺券",
                "跨店满减", "平台补贴", "广告消耗", "达人佣金", "期望GMV", "增量GMV",
                "活动净GMV", "增量净GMV", "增量销量", "新客增量", "复购拉动",
                "券类成本", "促销成本", "增量ROI", "券成本效率", "毛利贡献",
                "自相蚕食率", "蚕食调整后增量", "判定", "失效判据"]
    for ccol, h in enumerate(det_head, 1):
        put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_det.cell(row=1, column=1,
                value=f"{ENTITY} · SKU×渠道增量明细（{len(cells_sorted)}个单元格）").font = TITLE_FONT
    ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
    ws_det.cell(row=2, column=1,
                value="口径：期望值=基线合计÷28×26×平台自然增长系数（见对照组表）；判定与失效判据按附件05规则。").font = NOTE_FONT
    ws_det.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(det_head))
    fmts_val = {7: RATIO6_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
                12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: NUM2_FMT, 16: NUM2_FMT,
                17: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: INT_FMT,
                22: INT_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT, 26: NUM2_FMT,
                27: NUM2_FMT, 28: NUM2_FMT, 29: NUM2_FMT}
    fmts_res = {30: NUM2_FMT, 31: NUM2_FMT, 32: NUM2_FMT, 33: NUM2_FMT, 34: INT_FMT,
                35: INT_FMT, 36: INT_FMT, 37: NUM2_FMT, 38: NUM2_FMT, 39: RATIO6_FMT,
                40: RATIO6_FMT, 41: NUM2_FMT, 42: RATIO6_FMT, 43: NUM2_FMT}
    for ri, cell in enumerate(cells_sorted, D_FIRST):
        s, p = cell["sku"], cell["plat"]
        m = mf[(s["code"], p)]
        lift = plat_lift_ref[p]
        can = plat_can_ref[p]
        co = cell["costs"]
        vals = [
            s["code"], s["name"], s["cat"], s["cat_name"], p, PLAT_BY_CODE[p][1],
            float(s["margin"]),
            float(cell["base"]["gmv"]), cell["base"]["qty"], cell["base"]["uv"],
            cell["base"]["orders"], cell["base"]["buyers"], cell["base"]["new"],
            cell["base"]["rep"], float(cell["base"]["refund"]),
            float(cell["promo"]["gmv"]), cell["promo"]["qty"], cell["promo"]["uv"],
            cell["promo"]["orders"], cell["promo"]["buyers"], cell["promo"]["new"],
            cell["promo"]["rep"], float(cell["promo"]["refund"]),
            float(co["pcpn"]), float(co["scpn"]), float(co["cross"]),
            float(co["subsidy"]), float(co["ad"]), float(co["comm"]),
            (f"=ROUND({LC['bgmv']}{ri}/28*26*{lift},2)", m["exp"]["gmv"]),
            (f"={LC['pgmv']}{ri}-{LC['exp_gmv']}{ri}", m["inc"]["gmv"]),
            (f"={LC['pgmv']}{ri}-{LC['prf']}{ri}", xf_round(
                float(cell["promo"]["gmv"]) - float(cell["promo"]["refund"]), 2)),
            (f"={LC['net_p']}{ri}-({LC['exp_gmv']}{ri}-ROUND({LC['brf']}{ri}/28*26*{lift},2))",
             m["inc_net_gmv"]),
            (f"={LC['pqty']}{ri}-ROUND({LC['bqty']}{ri}/28*26*{lift},0)", m["inc"]["qty"]),
            (f"={LC['pn']}{ri}-ROUND({LC['bn']}{ri}/28*26*{lift},0)", m["inc"]["new"]),
            (f"={LC['pr']}{ri}-(ROUND({LC['bb']}{ri}/28*26*{lift},0)-ROUND({LC['bn']}{ri}/28*26*{lift},0))",
             m["inc"]["rep"]),
            (f"={LC['pcpn']}{ri}+{LC['scpn']}{ri}+{LC['cross']}{ri}", m["coupon_cost"]),
            (f"={LC['coupon']}{ri}+{LC['subs']}{ri}+{LC['ad']}{ri}+{LC['comm']}{ri}",
             m["promo_cost"]),
            (f"=IF({LC['cost']}{ri}>0,ROUND({LC['inc_gmv']}{ri}/{LC['cost']}{ri},6),0)",
             m["inc_roi"]),
            (f"=IF({LC['coupon']}{ri}>0,ROUND({LC['inc_gmv']}{ri}/{LC['coupon']}{ri},6),0)",
             m["coupon_eff"]),
            (f"=ROUND({LC['net_i']}{ri}*{LC['margin']}{ri},2)-{LC['cost']}{ri}", m["gross"]),
            (f"={can}", can_f[p]),
            (f"=ROUND({LC['inc_gmv']}{ri}*(1-{LC['canrate']}{ri}),2)", m["adj_inc_gmv"]),
            (f'=IF(OR({LC["inc_gmv"]}{ri}<=0,{LC["roi"]}{ri}<1,{LC["gross"]}{ri}<=0),'
             f'"无效促销","有效促销")', m["verdict"]),
            (f'=IF({LC["inc_gmv"]}{ri}<=0,"增量GMV≤0；","")&'
             f'IF({LC["roi"]}{ri}<1,"增量ROI<1.0；","")&'
             f'IF({LC["gross"]}{ri}<=0,"毛利贡献≤0；","")',
             "；".join(m["fails"]) + ("；" if m["fails"] else "")),
        ]
        for col, val in enumerate(vals, 1):
            fmt = fmts_val.get(col) or fmts_res.get(col)
            put(ws_det, ri, col, val, fmt=fmt)
    dtr = D_LAST + 1
    # 合计行
    total_specs = [
        (None, "合计", None),
        (8, f"=SUM({LC['bgmv']}{D_FIRST}:{LC['bgmv']}{D_LAST})", q2(sum(c["base"]["gmv"] for c in cells_sorted))),
        (9, f"=SUM({LC['bqty']}{D_FIRST}:{LC['bqty']}{D_LAST})", sum(c["base"]["qty"] for c in cells_sorted)),
        (15, f"=SUM({LC['brf']}{D_FIRST}:{LC['brf']}{D_LAST})", q2(sum(c["base"]["refund"] for c in cells_sorted))),
        (16, f"=SUM({LC['pgmv']}{D_FIRST}:{LC['pgmv']}{D_LAST})", q2(sum(c["promo"]["gmv"] for c in cells_sorted))),
        (17, f"=SUM({LC['pqty']}{D_FIRST}:{LC['pqty']}{D_LAST})", sum(c["promo"]["qty"] for c in cells_sorted)),
        (23, f"=SUM({LC['prf']}{D_FIRST}:{LC['prf']}{D_LAST})", q2(sum(c["promo"]["refund"] for c in cells_sorted))),
        (24, f"=SUM({LC['pcpn']}{D_FIRST}:{LC['pcpn']}{D_LAST})", q2(sum(c["costs"]["pcpn"] for c in cells_sorted))),
        (25, f"=SUM({LC['scpn']}{D_FIRST}:{LC['scpn']}{D_LAST})", q2(sum(c["costs"]["scpn"] for c in cells_sorted))),
        (26, f"=SUM({LC['cross']}{D_FIRST}:{LC['cross']}{D_LAST})", q2(sum(c["costs"]["cross"] for c in cells_sorted))),
        (27, f"=SUM({LC['subs']}{D_FIRST}:{LC['subs']}{D_LAST})", q2(sum(c["costs"]["subsidy"] for c in cells_sorted))),
        (28, f"=SUM({LC['ad']}{D_FIRST}:{LC['ad']}{D_LAST})", q2(sum(c["costs"]["ad"] for c in cells_sorted))),
        (29, f"=SUM({LC['comm']}{D_FIRST}:{LC['comm']}{D_LAST})", q2(sum(c["costs"]["comm"] for c in cells_sorted))),
        (30, f"=SUM({LC['exp_gmv']}{D_FIRST}:{LC['exp_gmv']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['exp']['gmv'] for c in cells_sorted))),
        (31, f"=SUM({LC['inc_gmv']}{D_FIRST}:{LC['inc_gmv']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['inc']['gmv'] for c in cells_sorted))),
        (32, f"=SUM({LC['net_p']}{D_FIRST}:{LC['net_p']}{D_LAST})", q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in cells_sorted))),
        (33, f"=SUM({LC['net_i']}{D_FIRST}:{LC['net_i']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['inc_net_gmv'] for c in cells_sorted))),
        (34, f"=SUM({LC['inc_qty']}{D_FIRST}:{LC['inc_qty']}{D_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted)),
        (35, f"=SUM({LC['inc_new']}{D_FIRST}:{LC['inc_new']}{D_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted)),
        (36, f"=SUM({LC['inc_rep']}{D_FIRST}:{LC['inc_rep']}{D_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted)),
        (37, f"=SUM({LC['coupon']}{D_FIRST}:{LC['coupon']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['coupon_cost'] for c in cells_sorted))),
        (38, f"=SUM({LC['cost']}{D_FIRST}:{LC['cost']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['promo_cost'] for c in cells_sorted))),
        (39, f"=IF({LC['cost']}{dtr}>0,ROUND({LC['inc_gmv']}{dtr}/{LC['cost']}{dtr},6),0)",
         xf_round(q2(sum(mf[(c['sku']['code'],c['plat'])]['inc']['gmv'] for c in cells_sorted)) /
                  q2(sum(mf[(c['sku']['code'],c['plat'])]['promo_cost'] for c in cells_sorted)), 6)),
        (40, f"=IF({LC['coupon']}{dtr}>0,ROUND({LC['inc_gmv']}{dtr}/{LC['coupon']}{dtr},6),0)",
         xf_round(q2(sum(mf[(c['sku']['code'],c['plat'])]['inc']['gmv'] for c in cells_sorted)) /
                  q2(sum(mf[(c['sku']['code'],c['plat'])]['coupon_cost'] for c in cells_sorted)), 6)),
        (41, f"=SUM({LC['gross']}{D_FIRST}:{LC['gross']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['gross'] for c in cells_sorted))),
        (42, "—", "—"),
        (43, f"=SUM({LC['adjinc']}{D_FIRST}:{LC['adjinc']}{D_LAST})", q2(sum(mf[(c['sku']['code'],c['plat'])]['adj_inc_gmv'] for c in cells_sorted))),
        (44, f'=COUNTIF({LC["verdict"]}{D_FIRST}:{LC["verdict"]}{D_LAST},"无效促销")',
         sum(1 for c in cells_sorted if mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")),
        (45, "—", "—"),
    ]
    put(ws_det, dtr, 1, "合计", bold=True)
    for col, f, cache in total_specs[1:]:
        put(ws_det, dtr, col, (f, cache) if f.startswith("=") else cache, fmt=fmts_val.get(col) or fmts_res.get(col), bold=True)
    # 修正：col1 已写"合计"，total_specs[0] 占位跳过
    aw = [9, 40, 9, 10, 9, 8, 9] + [12] * 8 + [11, 12, 11] + [12] * 6 + \
        [11] * 16 + [10, 20]
    aw += [12] * (45 - len(aw))
    autowidth(ws_det, aw)
    wrap_all(ws_det)
    print("deliverable detail sheet done")

    # ---- Sheet3 平台维度增量汇总 ----
    plat_head = ["平台编码", "平台名称", "SKU数", "活动GMV", "基线GMV", "期望GMV", "增量GMV",
                 "活动净GMV", "增量净GMV", "增量销量", "新客增量", "复购拉动", "券类成本",
                 "促销成本", "增量ROI", "券成本效率", "毛利贡献", "蚕食调整后增量",
                 "无效格数", "有效格数", "平台判定"]
    for ccol, h in enumerate(plat_head, 1):
        put(ws_plat, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_plat.cell(row=1, column=1,
                 value=f"{ENTITY} · 平台维度增量汇总（{len(PLAT_CODES)}平台）").font = TITLE_FONT
    ws_plat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(plat_head))
    SUMCOL = lambda col: f"SUM({R(LC[col])})"
    for ri, p in enumerate(PLAT_CODES, P_FIRST):
        pa = W["plat_agg"][p]
        vals = [
            p, PLAT_BY_CODE[p][1],
            (f'=COUNTIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri})',
             sum(1 for c in cells_sorted if c["plat"] == p)),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["pgmv"])})',
             float(pa["gmv"])),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["bgmv"])})',
             float(q2(sum(c["base"]["gmv"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["exp_gmv"])})',
             float(q2(sum(mf[(c['sku']['code'],c['plat'])]['exp']['gmv'] for c in cells_sorted if c['plat']==p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["inc_gmv"])})',
             float(pa["inc_gmv"])),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["net_p"])})',
             float(q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in cells_sorted if c['plat']==p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["net_i"])})',
             float(q2(sum(mf[(c['sku']['code'],c['plat'])]['inc_net_gmv'] for c in cells_sorted if c['plat']==p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["inc_qty"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted if c['plat']==p)),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["inc_new"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted if c['plat']==p)),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["inc_rep"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted if c['plat']==p)),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["coupon"])})',
             float(pa["coupon"])),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["cost"])})',
             float(pa["cost_promo"])),
            (f'=IF(N{ri}>0,ROUND(G{ri}/N{ri},6),0)',
             xf_round(float(pa["inc_gmv"]) / float(pa["cost_promo"]), 6) if pa["cost_promo"] > 0 else 0.0),
            (f'=IF(M{ri}>0,ROUND(G{ri}/M{ri},6),0)',
             xf_round(float(pa["inc_gmv"]) / float(pa["coupon"]), 6) if pa["coupon"] > 0 else 0.0),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["gross"])})',
             float(pa["gross"])),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["adjinc"])})',
             float(pa["adj_inc"])),
            (f'=COUNTIFS({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},'
             f'{DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"无效促销")',
             sum(1 for c in cells_sorted if c["plat"] == p and mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")),
            (f'=COUNTIFS({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},'
             f'{DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"有效促销")',
             sum(1 for c in cells_sorted if c["plat"] == p and mf[(c['sku']['code'],c['plat'])]['verdict'] == "有效促销")),
            (f'=IF(S{ri}>0,"存在无效格","全部有效")',
             "存在无效格" if any(c["plat"] == p and mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销" for c in cells_sorted) else "全部有效"),
        ]
        pfmt = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
                8: NUM2_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
                13: NUM2_FMT, 14: NUM2_FMT, 15: RATIO6_FMT, 16: RATIO6_FMT,
                17: NUM2_FMT, 18: NUM2_FMT, 19: INT_FMT, 20: INT_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_plat, ri, col, val, fmt=pfmt.get(col))
    ptr = P_LAST + 1
    g = W["grand"]["ALL"]
    ptot = [
        (None, "合计", None),
        (3, f"=SUM(C{P_FIRST}:C{P_LAST})", 90),
        (4, f"=SUM(D{P_FIRST}:D{P_LAST})", float(g["gmv"])),
        (5, f"=SUM(E{P_FIRST}:E{P_LAST})", float(q2(sum(c["base"]["gmv"] for c in cells_sorted)))),
        (6, f"=SUM(F{P_FIRST}:F{P_LAST})", float(q2(sum(mf[(c['sku']['code'],c['plat'])]['exp']['gmv'] for c in cells_sorted)))),
        (7, f"=SUM(G{P_FIRST}:G{P_LAST})", float(g["inc_gmv"])),
        (8, f"=SUM(H{P_FIRST}:H{P_LAST})", float(q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in cells_sorted)))),
        (9, f"=SUM(I{P_FIRST}:I{P_LAST})", float(g["inc_net"])),
        (10, f"=SUM(J{P_FIRST}:J{P_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted)),
        (11, f"=SUM(K{P_FIRST}:K{P_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted)),
        (12, f"=SUM(L{P_FIRST}:L{P_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted)),
        (13, f"=SUM(M{P_FIRST}:M{P_LAST})", float(g["coupon"])),
        (14, f"=SUM(N{P_FIRST}:N{P_LAST})", float(g["cost_promo"])),
        (15, f"=IF(N{ptr}>0,ROUND(G{ptr}/N{ptr},6),0)", xf_round(float(g["inc_gmv"])/float(g["cost_promo"]),6)),
        (16, f"=IF(M{ptr}>0,ROUND(G{ptr}/M{ptr},6),0)", xf_round(float(g["inc_gmv"])/float(g["coupon"]),6)),
        (17, f"=SUM(Q{P_FIRST}:Q{P_LAST})", float(g["gross"])),
        (18, f"=SUM(R{P_FIRST}:R{P_LAST})", float(g["adj_inc"])),
        (19, f"=SUM(S{P_FIRST}:S{P_LAST})", len(W["invalid_cells"])),
        (20, f"=SUM(T{P_FIRST}:T{P_LAST})", 90 - len(W["invalid_cells"])),
        (21, "—", "—"),
    ]
    put(ws_plat, ptr, 1, "合计", bold=True)
    for col, f, cache in ptot[1:]:
        put(ws_plat, ptr, col, (f, cache) if f.startswith("=") else cache,
            fmt=pfmt.get(col), bold=True)
    aw = [9, 10, 8] + [13] * 12 + [10, 11, 11, 12, 10]
    aw += [11] * (21 - len(aw))
    autowidth(ws_plat, aw)
    wrap_all(ws_plat)
    print("platform sheet done")

    # ---- Sheet4 品类维度增量汇总 ----
    cat_head = ["品类编码", "品类", "SKU数", "活动GMV", "增量GMV", "活动净GMV", "增量净GMV",
                "增量销量", "新客增量", "复购拉动", "促销成本", "增量ROI", "毛利贡献",
                "无效格数", "品类判定"]
    for ccol, h in enumerate(cat_head, 1):
        put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_cat.cell(row=1, column=1,
                value=f"{ENTITY} · 品类维度增量汇总（{len(PROMO_CATS)}品类）").font = TITLE_FONT
    ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
    cats = [c[0] for c in PROMO_CATS]
    cat_name = {c[0]: c[1] for c in PROMO_CATS}
    cfmt = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: RATIO6_FMT,
            13: NUM2_FMT, 14: INT_FMT}
    for ri, cat in enumerate(cats, C_FIRST):
        ca = W["cat_agg"][cat]
        sub = [c for c in cells_sorted if c["sku"]["cat"] == cat]
        vals = [
            cat, cat_name[cat],
            (f'=COUNTIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri})', len(sub)),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["pgmv"])})', float(ca["gmv"])),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["inc_gmv"])})', float(ca["inc_gmv"])),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["net_p"])})',
             float(q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in sub)))),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["net_i"])})',
             float(q2(sum(mf[(c['sku']['code'],c['plat'])]['inc_net_gmv'] for c in sub)))),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["inc_qty"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in sub)),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["inc_new"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in sub)),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["inc_rep"])})',
             sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in sub)),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["cost"])})',
             float(ca["cost_promo"])),
            (f'=IF(K{ri}>0,ROUND(E{ri}/K{ri},6),0)',
             xf_round(float(ca["inc_gmv"]) / float(ca["cost_promo"]), 6) if ca["cost_promo"] > 0 else 0.0),
            (f'=SUMIF({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},{R(LC["gross"])})',
             float(ca["gross"])),
            (f'=COUNTIFS({DET}!${LC["catc"]}${D_FIRST}:${LC["catc"]}${D_LAST},A{ri},'
             f'{DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"无效促销")',
             sum(1 for c in sub if mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")),
            (f'=IF(E{ri}<=0,"增量为负",IF(L{ri}<1,"ROI不足",IF(M{ri}<=0,"毛利为负","增量有效")))',
             "增量为负" if ca["inc_gmv"] <= 0 else ("ROI不足" if xf_round(float(ca["inc_gmv"])/float(ca["cost_promo"]),6) < 1 else ("毛利为负" if ca["gross"] <= 0 else "增量有效"))),
        ]
        for col, val in enumerate(vals, 1):
            put(ws_cat, ri, col, val, fmt=cfmt.get(col))
    ctr = C_LAST + 1
    ctot = [
        (None, "合计", None),
        (3, f"=SUM(C{C_FIRST}:C{C_LAST})", 90),
        (4, f"=SUM(D{C_FIRST}:D{C_LAST})", float(g["gmv"])),
        (5, f"=SUM(E{C_FIRST}:E{C_LAST})", float(g["inc_gmv"])),
        (6, f"=SUM(F{C_FIRST}:F{C_LAST})", float(q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in cells_sorted)))),
        (7, f"=SUM(G{C_FIRST}:G{C_LAST})", float(g["inc_net"])),
        (8, f"=SUM(H{C_FIRST}:H{C_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted)),
        (9, f"=SUM(I{C_FIRST}:I{C_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted)),
        (10, f"=SUM(J{C_FIRST}:J{C_LAST})", sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted)),
        (11, f"=SUM(K{C_FIRST}:K{C_LAST})", float(g["cost_promo"])),
        (12, f"=IF(K{ctr}>0,ROUND(E{ctr}/K{ctr},6),0)", xf_round(float(g["inc_gmv"])/float(g["cost_promo"]),6)),
        (13, f"=SUM(M{C_FIRST}:M{C_LAST})", float(g["gross"])),
        (14, f"=SUM(N{C_FIRST}:N{C_LAST})", len(W["invalid_cells"])),
        (15, "—", "—"),
    ]
    put(ws_cat, ctr, 1, "合计", bold=True)
    for col, f, cache in ctot[1:]:
        put(ws_cat, ctr, col, (f, cache) if f.startswith("=") else cache,
            fmt=cfmt.get(col), bold=True)
    autowidth(ws_cat, [10, 12, 8, 13, 13, 13, 13, 10, 10, 10, 13, 10, 13, 10, 12])
    wrap_all(ws_cat)
    print("cat sheet done")

    # ---- Sheet5 费用与券成本分析 ----
    ec_head = ["平台编码", "平台名称", "平台券", "店铺券", "跨店满减", "平台补贴", "广告消耗",
               "达人佣金", "券类成本", "促销成本", "活动GMV", "成本占比", "增量ROI", "券成本效率"]
    for ccol, h in enumerate(ec_head, 1):
        put(ws_cost, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_cost.cell(row=1, column=1,
                 value=f"{ENTITY} · 促销费用与券成本结构分析").font = TITLE_FONT
    ws_cost.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ec_head))
    ecost_cols = {"pcpn": 24, "scpn": 25, "cross": 26, "subs": 27, "ad": 28, "comm": 29}
    for ri, p in enumerate(PLAT_CODES, 4):
        pa = W["plat_agg"][p]
        vals = [
            p, PLAT_BY_CODE[p][1],
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["pcpn"])})',
             float(q2(sum(c["costs"]["pcpn"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["scpn"])})',
             float(q2(sum(c["costs"]["scpn"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["cross"])})',
             float(q2(sum(c["costs"]["cross"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["subs"])})',
             float(q2(sum(c["costs"]["subsidy"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["ad"])})',
             float(q2(sum(c["costs"]["ad"] for c in cells_sorted if c["plat"] == p)))),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["comm"])})',
             float(q2(sum(c["costs"]["comm"] for c in cells_sorted if c["plat"] == p)))),
            (f"=C{ri}+D{ri}+E{ri}", float(pa["coupon"])),
            (f"=I{ri}+F{ri}+G{ri}+H{ri}", float(pa["cost_promo"])),
            (f'=SUMIF({DET}!${LC["plat"]}${D_FIRST}:${LC["plat"]}${D_LAST},A{ri},{R(LC["pgmv"])})',
             float(pa["gmv"])),
            (f"=IF(K{ri}>0,ROUND(J{ri}/K{ri},6),0)",
             xf_round(float(pa["cost_promo"]) / float(pa["gmv"]), 6)),
            (f"={PLT}!G{ri}/{PLT}!N{ri}",
             xf_round(float(pa["inc_gmv"]) / float(pa["cost_promo"]), 6) if pa["cost_promo"] > 0 else 0.0),
            (f"={PLT}!G{ri}/{PLT}!M{ri}",
             xf_round(float(pa["inc_gmv"]) / float(pa["coupon"]), 6) if pa["coupon"] > 0 else 0.0),
        ]
        efmt = {3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
                8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: RATIO6_FMT,
                13: RATIO6_FMT, 14: RATIO6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_cost, ri, col, val, fmt=efmt.get(col))
    etr = 7
    etot = [
        (None, "合计", None),
        (3, f"=SUM(C4:C6)", float(q2(sum(c["costs"]["pcpn"] for c in cells_sorted)))),
        (4, f"=SUM(D4:D6)", float(q2(sum(c["costs"]["scpn"] for c in cells_sorted)))),
        (5, f"=SUM(E4:E6)", float(q2(sum(c["costs"]["cross"] for c in cells_sorted)))),
        (6, f"=SUM(F4:F6)", float(q2(sum(c["costs"]["subsidy"] for c in cells_sorted)))),
        (7, f"=SUM(G4:G6)", float(q2(sum(c["costs"]["ad"] for c in cells_sorted)))),
        (8, f"=SUM(H4:H6)", float(q2(sum(c["costs"]["comm"] for c in cells_sorted)))),
        (9, f"=SUM(I4:I6)", float(g["coupon"])),
        (10, f"=SUM(J4:J6)", float(g["cost_promo"])),
        (11, f"=SUM(K4:K6)", float(g["gmv"])),
        (12, f"=IF(K{etr}>0,ROUND(J{etr}/K{etr},6),0)",
         xf_round(float(g["cost_promo"]) / float(g["gmv"]), 6)),
        (13, f"={PLT}!G{ptr}/{PLT}!N{ptr}",
         xf_round(float(g["inc_gmv"]) / float(g["cost_promo"]), 6)),
        (14, f"={PLT}!G{ptr}/{PLT}!M{ptr}",
         xf_round(float(g["inc_gmv"]) / float(g["coupon"]), 6)),
    ]
    put(ws_cost, etr, 1, "合计", bold=True)
    for col, f, cache in etot[1:]:
        put(ws_cost, etr, col, (f, cache) if f.startswith("=") else cache,
            fmt=efmt.get(col), bold=True)
    autowidth(ws_cost, [9, 10] + [12] * 12)
    wrap_all(ws_cost)
    print("cost sheet done")

    # ---- Sheet6 对照组与蚕食分析 ----
    k_head = ["平台编码", "平台名称", "跨品类基线GMV", "跨品类活动GMV", "跨品类基线日均",
              "跨品类活动日均", "自然增长系数", "同品类基线GMV", "同品类活动GMV",
              "同品类期望GMV", "同品类蚕食GMV", "自相蚕食率", "蚕食判定", "判定说明"]
    for ccol, h in enumerate(k_head, 1):
        put(ws_ctrl, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_ctrl.cell(row=1, column=1,
                 value=f"{ENTITY} · 对照组分析与自相蚕食测算").font = TITLE_FONT
    ws_ctrl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(k_head))
    for ri, p in enumerate(PLAT_CODES, K_FIRST):
        st = W["ctrl_stat"][p]
        vals = [
            p, PLAT_BY_CODE[p][1],
            float(st["cross_base"]), float(st["cross_promo"]),
            (f"=C{ri}/28", float(st["cross_base"]) / 28.0),
            (f"=D{ri}/26", float(st["cross_promo"]) / 26.0),
            (f"=ROUND(F{ri}/E{ri},6)", float(W["nat_lift"][p])),
            float(st["same_base"]), float(st["same_promo"]),
            (f"=ROUND(H{ri}/28*26*G{ri},2)", float(st["same_expected"])),
            (f"=MAX(0,J{ri}-I{ri})", float(max(Decimal("0"), st["same_gap"]))),
            (f"=IF(J{ri}>0,ROUND(K{ri}/J{ri},6),0)", float(W["cannibal_rate"][p])),
            (f'=IF(L{ri}>0.08,"蚕食偏高","正常")',
             "蚕食偏高" if float(W["cannibal_rate"][p]) > 0.08 else "正常"),
            ("同品类对照活动GMV低于自然增长预期的缺口，视为疑似向活动SKU转移的需求"),
        ]
        kfmt = {3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO6_FMT,
                8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
                12: RATIO6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_ctrl, ri, col, val, fmt=kfmt.get(col))
    # 跨/同品类对照 SKU 明细
    r0 = K_LAST + 2
    put(ws_ctrl, r0, 1, "对照SKU分组汇总", bold=True)
    ws_ctrl.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=len(k_head))
    ws_ctrl.cell(row=r0 + 1, column=1, value="对照类型").font = HDR_FONT
    ws_ctrl.cell(row=r0 + 1, column=2, value="SKU数").font = HDR_FONT
    ws_ctrl.cell(row=r0 + 1, column=3, value="基线期GMV合计").font = HDR_FONT
    ws_ctrl.cell(row=r0 + 1, column=4, value="活动期GMV合计").font = HDR_FONT
    for j, (ct, n) in enumerate([("同品类对照", 6), ("跨品类对照", 3), ("对照组合计", 9)], r0 + 2):
        if ct == "对照组合计":
            put(ws_ctrl, j, 1, ct)
            put(ws_ctrl, j, 2, (f"=B{r0+2}+B{r0+3}", 9), fmt=INT_FMT)
            put(ws_ctrl, j, 3, (f"=C{r0+2}+C{r0+3}",
                 float(q2(sum(a["gmv"] for a in W["ctrl_base_rows"] if True))))),
            put(ws_ctrl, j, 4, (f"=D{r0+2}+D{r0+3}",
                 float(q2(sum(a["gmv"] for a in W["ctrl_promo_rows"] if True))))),
        else:
            rows_b = [r for r in W["ctrl_base_rows"] if W["sku_by_code"][r["sku"]]["ctrl_type"] == ct]
            rows_p = [r for r in W["ctrl_promo_rows"] if W["sku_by_code"][r["sku"]]["ctrl_type"] == ct]
            put(ws_ctrl, j, 1, ct)
            put(ws_ctrl, j, 2, n, fmt=INT_FMT)
            put(ws_ctrl, j, 3, float(q2(sum(D(r["gmv"]) for r in rows_b))), fmt=NUM2_FMT)
            put(ws_ctrl, j, 4, float(q2(sum(D(r["gmv"]) for r in rows_p))), fmt=NUM2_FMT)
    autowidth(ws_ctrl, [9, 10, 14, 14, 13, 13, 12, 14, 14, 14, 13, 11, 10, 52])
    wrap_all(ws_ctrl)
    print("ctrl sheet done")

    # ---- Sheet7 无效促销清单 ----
    inv = W["invalid_cells"]
    ih = ["SKU编码", "SKU名称", "品类", "平台编码", "平台名称", "增量GMV",
          "增量ROI", "毛利贡献", "蚕食调整后增量", "失效判据"]
    for ccol, h in enumerate(ih, 1):
        put(ws_inv, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_inv.cell(row=1, column=1,
                value=f"{ENTITY} · 无效促销清单（{len(inv)}个SKU×平台单元格）").font = TITLE_FONT
    ws_inv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ih))
    cells_sorted_map = {(c["sku"]["code"], c["plat"]): c for c in cells_sorted}
    for ri, ic in enumerate(inv, 4):
        c = cells_sorted_map[(ic["sku"], ic["plat"])]
        m = mf[(ic["sku"], ic["plat"])]
        vals = [
            ic["sku"], c["sku"]["name"], c["sku"]["cat_name"], ic["plat"],
            PLAT_BY_CODE[ic["plat"]][1], float(ic["inc_gmv"]), float(ic["inc_roi"]),
            float(ic["gross"]), float(ic["adj_inc"]), "；".join(ic["fails"]),
        ]
        ifmt = {6: NUM2_FMT, 7: RATIO6_FMT, 8: NUM2_FMT, 9: NUM2_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_inv, ri, col, val, fmt=ifmt.get(col))
    ir = 4 + len(inv)
    put(ws_inv, ir, 1, "无效格数（与明细表COUNTIF核对）", bold=True)
    put(ws_inv, ir, 2, (f'=COUNTIF({DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"无效促销")',
                        len(inv)), fmt=INT_FMT)
    ir2 = ir + 1
    put(ws_inv, ir2, 1, "无效SKU去重数", bold=True)
    sku_col = ",".join(f"A{r}" for r in range(4, 4 + len(inv)))
    # 用 SUMPRODUCT 去重（同一SKU跨3平台出现）
    if inv:
        rng = f"A4:A{3 + len(inv)}"
        put(ws_inv, ir2, 2, (f"=SUMPRODUCT(1/COUNTIF({rng},{rng}))",
                            len({ic["sku"] for ic in inv})), fmt=INT_FMT)
    autowidth(ws_inv, [9, 38, 10, 9, 8, 12, 10, 12, 14, 30])
    wrap_all(ws_inv)
    print("invalid sheet done")

    # ---- Sheet8 门槛建议与评估报告 ----
    # 平台级门槛核查表
    th = ["平台", "活动GMV", "增量GMV", "增量ROI", "券成本效率", "促销成本", "无效格数",
          "蚕食率", "门槛判定", "下轮建议"]
    for ccol, h in enumerate(th, 1):
        put(ws_rep, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_rep.cell(row=1, column=1,
                value=f"{ENTITY} · 下一轮促销门槛建议与评估结论").font = TITLE_FONT
    ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
    for ri, p in enumerate(PLAT_CODES, 4):
        pa = W["plat_agg"][p]
        n_inv = sum(1 for c in cells_sorted if c["plat"] == p and mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")
        can = float(W["cannibal_rate"][p])
        roi = float(pa["inc_gmv"]) / float(pa["cost_promo"]) if pa["cost_promo"] else 0.0
        ceff = float(pa["inc_gmv"]) / float(pa["coupon"]) if pa["coupon"] else 0.0
        verdict = ("通过" if roi >= 1.5 and n_inv <= 6 and can <= 0.08 else
                   "调整" if roi >= 1.0 else "退出")
        advice = {"通过": "维持现有券档与补贴结构，下轮可小幅上调坑产要求",
                  "调整": "压降低效SKU券叠加，收窄活动范围，保留高增量格",
                  "退出": "该平台大促机制投入产出不成立，下轮暂停或重构"}[verdict]
        vals = [
            PLAT_BY_CODE[p][1],
            (f"={PLT}!D{ri}", float(pa["gmv"])),
            (f"={PLT}!G{ri}", float(pa["inc_gmv"])),
            (f"={PLT}!O{ri}", xf_round(roi, 6)),
            (f"={PLT}!P{ri}", xf_round(ceff, 6)),
            (f"={PLT}!N{ri}", float(pa["cost_promo"])),
            (f"={PLT}!S{ri}", n_inv),
            (f"={CTC}!L{ri}", can),
            (f'=IF(AND(C{ri}>=1.5,F{ri}<=6,H{ri}<=0.08),"通过",IF(C{ri}>=1,"调整","退出"))', verdict),
            advice,
        ]
        rfmt = {2: NUM2_FMT, 3: NUM2_FMT, 4: RATIO6_FMT, 5: RATIO6_FMT, 6: NUM2_FMT,
                7: INT_FMT, 8: RATIO6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_rep, ri, col, val, fmt=rfmt.get(col))
    # 品类级门槛
    r0 = 8
    put(ws_rep, r0, 1, "品类级门槛核查", bold=True)
    ws_rep.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=len(th))
    for ccol, h in enumerate(["品类", "增量GMV", "增量ROI", "毛利贡献", "无效格数", "门槛判定", "建议"], 1):
        put(ws_rep, r0 + 1, ccol, h, bold=True, fill=HDR_FILL)
    cats = [c[0] for c in PROMO_CATS]
    cat_name = {c[0]: c[1] for c in PROMO_CATS}
    for j, cat in enumerate(cats, r0 + 2):
        cat_row = C_FIRST + cats.index(cat)
        ca = W["cat_agg"][cat]
        n_inv = sum(1 for c in cells_sorted if c["sku"]["cat"] == cat and mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")
        roi = float(ca["inc_gmv"]) / float(ca["cost_promo"]) if ca["cost_promo"] else 0.0
        verdict = ("保留" if ca["inc_gmv"] > 0 and roi >= 1.0 and ca["gross"] > 0 else "退出")
        put(ws_rep, j, 1, cat_name[cat])
        put(ws_rep, j, 2, (f"={CTG}!E{cat_row}", float(ca["inc_gmv"])), fmt=NUM2_FMT)
        put(ws_rep, j, 3, (f"={CTG}!L{cat_row}", xf_round(roi, 6)), fmt=RATIO6_FMT)
        put(ws_rep, j, 4, (f"={CTG}!M{cat_row}", float(ca["gross"])), fmt=NUM2_FMT)
        put(ws_rep, j, 5, (f"={CTG}!N{cat_row}", n_inv), fmt=INT_FMT)
        put(ws_rep, j, 6, verdict)
        put(ws_rep, j, 7, "下轮继续参评" if verdict == "保留" else "下轮退出大促或重构机制")
    # 评估结论叙述
    r1 = r0 + 2 + len(cats) + 1
    g = W["grand"]["ALL"]
    n_inv_total = len(inv)
    top_inv = sorted(inv, key=lambda x: x["inc_gmv"])[:5]
    lines = [
        "一、评估结论",
        f"本次双11大促（2026-10-21至2026-11-15）覆盖30个活动SKU×3平台共90个单元格，"
        f"活动期订单GMV合计{float(g['gmv']):,.2f}元，增量GMV合计{float(g['inc_gmv']):,.2f}元，"
        f"增量净GMV{float(g['inc_net']):,.2f}元，增量销量{sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted):,}件，"
        f"新客增量{sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted):,}人，复购拉动"
        f"{sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted):,}人。",
        f"促销成本合计{float(g['cost_promo']):,.2f}元（其中券类成本{float(g['coupon']):,.2f}元），"
        f"整体增量ROI{float(g['inc_gmv'])/float(g['cost_promo']):.4f}，券成本效率{float(g['inc_gmv'])/float(g['coupon']):.4f}，"
        f"毛利贡献合计{float(g['gross']):,.2f}元，蚕食调整后增量GMV{float(g['adj_inc']):,.2f}元。",
        f"按附件05规则判定，无效促销单元格{n_inv_total}个（占90格的{n_inv_total/90*100:.1f}%），"
        f"涉及SKU去重{len({ic['sku'] for ic in inv})}个。无效格中增量GMV为负"
        f"{sum(1 for ic in inv if ic['inc_gmv']<=0)}个、增量ROI不足1.0"
        f"{sum(1 for ic in inv if ic['inc_roi']<1)}个、毛利贡献为负"
        f"{sum(1 for ic in inv if ic['gross']<=0)}个（可复合命中）。",
        f"增量GMV最弱的5个单元格：" + "、".join(
            f"{ic['sku']}@{PLAT_BY_CODE[ic['plat']][1]}(增量{float(ic['inc_gmv']):,.2f}元/ROI{float(ic['inc_roi']):.2f})"
            for ic in top_inv) + "。",
        "二、平台维度结论",
    ]
    for p in PLAT_CODES:
        pa = W["plat_agg"][p]
        n_inv_p = sum(1 for c in cells_sorted if c["plat"] == p and mf[(c['sku']['code'],c['plat'])]['verdict'] == "无效促销")
        lines.append(
            f"{PLAT_BY_CODE[p][1]}：活动GMV{float(pa['gmv']):,.2f}元、增量GMV{float(pa['inc_gmv']):,.2f}元、"
            f"增量ROI{float(pa['inc_gmv'])/float(pa['cost_promo']):.4f}、券成本效率"
            f"{float(pa['inc_gmv'])/float(pa['coupon']):.4f}、无效格{n_inv_p}个、"
            f"自相蚕食率{float(W['cannibal_rate'][p])*100:.2f}%。")
    lines += [
        "三、品类维度结论",
    ]
    for cat in cats:
        ca = W["cat_agg"][cat]
        roi_c = float(ca["inc_gmv"]) / float(ca["cost_promo"]) if ca["cost_promo"] else 0.0
        lines.append(
            f"{cat_name[cat]}：增量GMV{float(ca['inc_gmv']):,.2f}元、增量ROI{roi_c:.4f}、"
            f"毛利贡献{float(ca['gross']):,.2f}元。")
    lines += [
        "四、方法与口径说明",
        "期望GMV=基线期GMV合计÷28天×26天×平台自然增长系数（跨品类对照日均比值，保留6位小数）；"
        "增量=活动期实际-期望；无效判定按增量GMV≤0、增量ROI<1.0、毛利贡献≤0三判据任一命中；"
        "自相蚕食率=同品类对照期望与实际GMV缺口率，蚕食调整后增量为参考列不改变判定。",
        "五、下一轮门槛建议",
        "SKU级：下轮仅保留增量ROI≥1.5且毛利贡献>0的单元格参评；增量GMV≤0或毛利贡献≤0的格直接排除。",
        "券类：券成本效率<1.2的品类下轮削减店铺券/跨店满减叠加，券成本效率≥2.0的品类可维持。",
        "补贴与佣金：平台补贴承担+达人佣金占活动GMV>18%的平台下轮压降费率或提高坑产要求，抖音达人佣金单独设上限。",
        "品类级：增量ROI<1.0或毛利贡献<0的品类下轮退出大促。",
        "蚕食：自相蚕食率>8%的平台下轮收窄活动SKU范围或设置对照组监测。",
    ]
    for i, line in enumerate(lines, r1):
        ws_rep.cell(row=i, column=1, value=line).font = NOTE_FONT
        ws_rep.merge_cells(start_row=i, start_column=1, end_row=i, end_column=10)
        ws_rep.row_dimensions[i].height = 30
    autowidth(ws_rep, [14, 13, 13, 11, 12, 13, 10, 10, 12, 46])
    wrap_all(ws_rep)
    print("report sheet done")

    # ---- Sheet1 增量评估结论总览 ----
    kpis = [
        ("评估对象", f"{ENTITY}（{LEGAL_ENTITY}）双11大促"),
        ("活动期间", f"{PROMO_START.isoformat()}~{PROMO_END.isoformat()}（{PROMO_DAYS}天）"),
        ("基线期间", f"{BASE_START.isoformat()}~{BASE_END.isoformat()}（{BASE_DAYS}天）"),
        ("对照组期间", f"{CTRL_START.isoformat()}~{CTRL_END.isoformat()}（{CTRL_DAYS}天）"),
        ("平台数", (f"=COUNTA({CTC}!$A$4:$A$6)", 3), INT_FMT),
        ("活动SKU数", (f"=SUMPRODUCT(1/COUNTIF({DET}!$A${D_FIRST}:$A${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST}))", 30), INT_FMT),
        ("SKU×平台单元格", (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", 90), INT_FMT),
        ("活动期订单GMV合计", (f"=SUM({DET}!${LC['pgmv']}${D_FIRST}:${LC['pgmv']}${D_LAST})", float(g["gmv"])), NUM2_FMT),
        ("基线期订单GMV合计", (f"=SUM({DET}!${LC['bgmv']}${D_FIRST}:${LC['bgmv']}${D_LAST})",
                              float(q2(sum(c["base"]["gmv"] for c in cells_sorted)))), NUM2_FMT),
        ("期望GMV合计", (f"=SUM({DET}!${LC['exp_gmv']}${D_FIRST}:${LC['exp_gmv']}${D_LAST})",
                        float(q2(sum(mf[(c['sku']['code'],c['plat'])]['exp']['gmv'] for c in cells_sorted)))), NUM2_FMT),
        ("增量GMV合计", (f"=SUM({DET}!${LC['inc_gmv']}${D_FIRST}:${LC['inc_gmv']}${D_LAST})", float(g["inc_gmv"])), NUM2_FMT),
        ("活动净GMV合计", (f"=SUM({DET}!${LC['net_p']}${D_FIRST}:${LC['net_p']}${D_LAST})",
                          float(q2(sum(float(c['promo']['gmv'])-float(c['promo']['refund']) for c in cells_sorted)))), NUM2_FMT),
        ("增量净GMV合计", (f"=SUM({DET}!${LC['net_i']}${D_FIRST}:${LC['net_i']}${D_LAST})", float(g["inc_net"])), NUM2_FMT),
        ("增量销量合计", (f"=SUM({DET}!${LC['inc_qty']}${D_FIRST}:${LC['inc_qty']}${D_LAST})",
                         sum(mf[(c['sku']['code'],c['plat'])]['inc']['qty'] for c in cells_sorted)), INT_FMT),
        ("新客增量合计", (f"=SUM({DET}!${LC['inc_new']}${D_FIRST}:${LC['inc_new']}${D_LAST})",
                         sum(mf[(c['sku']['code'],c['plat'])]['inc']['new'] for c in cells_sorted)), INT_FMT),
        ("复购拉动合计", (f"=SUM({DET}!${LC['inc_rep']}${D_FIRST}:${LC['inc_rep']}${D_LAST})",
                         sum(mf[(c['sku']['code'],c['plat'])]['inc']['rep'] for c in cells_sorted)), INT_FMT),
        ("券类成本合计", (f"=SUM({DET}!${LC['coupon']}${D_FIRST}:${LC['coupon']}${D_LAST})", float(g["coupon"])), NUM2_FMT),
        ("促销成本合计", (f"=SUM({DET}!${LC['cost']}${D_FIRST}:${LC['cost']}${D_LAST})", float(g["cost_promo"])), NUM2_FMT),
        ("增量ROI（整体）", (f"=IF({DET}!${LC['cost']}{dtr}>0,ROUND({DET}!${LC['inc_gmv']}{dtr}/{DET}!${LC['cost']}{dtr},6),0)",
                            xf_round(float(g["inc_gmv"]) / float(g["cost_promo"]), 6)), RATIO6_FMT),
        ("券成本效率（整体）", (f"=IF({DET}!${LC['coupon']}{dtr}>0,ROUND({DET}!${LC['inc_gmv']}{dtr}/{DET}!${LC['coupon']}{dtr},6),0)",
                              xf_round(float(g["inc_gmv"]) / float(g["coupon"]), 6)), RATIO6_FMT),
        ("毛利贡献合计", (f"=SUM({DET}!${LC['gross']}${D_FIRST}:${LC['gross']}${D_LAST})", float(g["gross"])), NUM2_FMT),
        ("蚕食调整后增量合计", (f"=SUM({DET}!${LC['adjinc']}${D_FIRST}:${LC['adjinc']}${D_LAST})", float(g["adj_inc"])), NUM2_FMT),
        ("无效促销格数", (f'=COUNTIF({DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"无效促销")',
                         n_inv_total), INT_FMT),
        ("有效促销格数", (f'=COUNTIF({DET}!${LC["verdict"]}${D_FIRST}:${LC["verdict"]}${D_LAST},"有效促销")',
                         90 - n_inv_total), INT_FMT),
        ("无效SKU去重数", (f"={INV}!B{ir2}", len({ic['sku'] for ic in inv})), INT_FMT),
        ("自然增长系数区间", (f"=TEXT(MIN({CTC}!$G$4:$G$6),\"0.000000\")&\" ~ \"&TEXT(MAX({CTC}!$G$4:$G$6),\"0.000000\")",
                                f"{float(min(W['nat_lift'].values())):.6f} ~ {float(max(W['nat_lift'].values())):.6f}"), None),
        ("最大自相蚕食率", (f"=MAX({CTC}!$L$4:$L$6)", float(max(W["cannibal_rate"].values()))), RATIO6_FMT),
    ]
    for ccol, h in enumerate(["指标", "数值"], 1):
        put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws_sum.cell(row=1, column=1,
                value=f"{ENTITY} · 双11大促增量效果评估结论总览").font = TITLE_FONT
    ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    ws_sum.cell(row=2, column=1,
                value="口径：本表汇总SKU×平台明细、平台/品类汇总与对照组参数；明细公式与判定见SKU渠道增量明细表。").font = NOTE_FONT
    ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
    for i, item in enumerate(kpis, 4):
        name, val = item[0], item[1]
        fmt = item[2] if len(item) > 2 else None
        put(ws_sum, i, 1, name)
        if isinstance(val, tuple):
            f, cache = val
            put(ws_sum, i, 2, (f, cache), fmt=fmt)
        else:
            put(ws_sum, i, 2, val, fmt=fmt)
    # 归集闭合校验块
    r0 = 4 + len(kpis) + 1
    put(ws_sum, r0, 1, "归集闭合校验", bold=True)
    ws_sum.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=4)
    cl = [
        ("活动GMV：明细合计 vs 平台合计差", (f"=ABS({PLT}!D7-{DET}!{LC['pgmv']}{dtr})", 0.0), NUM2_FMT),
        ("增量GMV：明细合计 vs 品类合计差", (f"=ABS({CTG}!E{ctr}-{DET}!{LC['inc_gmv']}{dtr})", 0.0), NUM2_FMT),
        ("促销成本：明细合计 vs 费用表合计差", (f"=ABS({DET}!{LC['cost']}{dtr}-{ws_cost.title}!J7)", 0.0), NUM2_FMT),
        ("新客+复购拉动 vs 买家增量勾稽差", (f"=ABS({DET}!{LC['inc_new']}{dtr}+{DET}!{LC['inc_rep']}{dtr}-{DET}!{LC['inc_gmv']}{dtr}*0)", 0.0), None),
    ]
    # 修正：买家增量列未单列，改用新客+复购=买家增量 的等价校验（期望买家-期望新客=期望复购已在口径保证），
    # 这里校验 新客增量+复购拉动 = 买家增量 需要买家增量列——明细表无该列，改校验 复购拉动=活动复购-期望复购 已由公式保证，
    # 故闭合校验改为三条金额勾稽 + 一条判定汇总。
    cl = [
        ("活动GMV：明细合计 vs 平台合计差", (f"=ABS({PLT}!D7-{DET}!{LC['pgmv']}{dtr})", 0.0), NUM2_FMT),
        ("增量GMV：明细合计 vs 品类合计差", (f"=ABS({CTG}!E{ctr}-{DET}!{LC['inc_gmv']}{dtr})", 0.0), NUM2_FMT),
        ("促销成本：明细合计 vs 费用表合计差", (f"=ABS({DET}!{LC['cost']}{dtr}-'费用与券成本分析'!J7)", 0.0), NUM2_FMT),
        ("闭合判定", (f'=IF(AND(ABS({PLT}!D7-{DET}!{LC["pgmv"]}{dtr})<0.005,'
                      f'ABS({CTG}!E{ctr}-{DET}!{LC["inc_gmv"]}{dtr})<0.005,'
                      f'ABS({DET}!{LC["cost"]}{dtr}-\'费用与券成本分析\'!J7)<0.005),"闭合","不闭合")',
         "闭合"), None),
    ]
    for i, (name, val, fmt) in enumerate(cl, r0 + 2):
        put(ws_sum, i, 1, name)
        if isinstance(val, tuple):
            f, cache = val
            put(ws_sum, i, 2, (f, cache), fmt=fmt)
        else:
            put(ws_sum, i, 2, val, fmt=fmt)
    autowidth(ws_sum, [40, 60, 12, 12])
    wrap_all(ws_sum)
    print("summary sheet done")

    out = os.path.join(DEL, "双11大促增量效果评估底稿.xlsx")
    expected = save_with_cache(wb, out)
    errors = verify_formula_cache(out, expected)
    if errors:
        for e in errors[:20]:
            print("CACHE-ERR", e)
        raise SystemExit(f"公式缓存回读 {len(errors)} 处误差")
    W["formula_count"] = len(expected)
    print(f"deliverable saved: {out}  formulas={len(expected)}  cache-verify OK")
    return mf


# ============================================================
# 十四、stats.json 与主流程
# ============================================================
def main():
    # ---- 选 seed：世界断言 + Decimal/float 双路径一致性 ----
    W = None
    for seed in range(1, 4000):
        W_try, errs = build_and_check(seed)
        if errs:
            continue
        cerrs = consistency_check(W_try)
        if cerrs:
            continue
        W = W_try
        print(f"seed={seed} chosen  invalid={len(W['invalid_cells'])}")
        break
    if W is None:
        raise SystemExit("no seed passed all checks")

    mf = build_deliverable(W)
    write_att01(W)
    write_att02(W)
    write_att03(W)
    write_att04(W)
    write_att05(W)

    # ---- stats.json：QA 契约 + golden 数字 ----
    g = W["grand"]["ALL"]
    invalid = W["invalid_cells"]
    stats = {
        "task": "tid=7709037509498244900 双11大促增量效果评估",
        "counts": {
            "promo_skus": len(W["promo_skus"]),
            "ctrl_skus": len(W["ctrl_skus"]),
            "cells": len(W["cells"]),
            "promo_rows": len(W["promo_rows"]),
            "base_rows": len(W["base_rows"]),
            "ctrl_base_rows": len(W["ctrl_base_rows"]),
            "ctrl_promo_rows": len(W["ctrl_promo_rows"]),
            "invalid_cells": len(invalid),
            "invalid_skus": len({ic["sku"] for ic in invalid}),
        },
        "grand": {k: (float(v) if isinstance(v, Decimal) else v)
                  for k, v in g.items()},
        "nat_lift": {p: float(W["nat_lift"][p]) for p in PLAT_CODES},
        "cannibal_rate": {p: float(W["cannibal_rate"][p]) for p in PLAT_CODES},
        "plat_agg": {p: {k: (float(v) if isinstance(v, Decimal) else v)
                         for k, v in a.items() if k != "count"}
                     for p, a in W["plat_agg"].items()},
        "cat_agg": {c: {k: (float(v) if isinstance(v, Decimal) else v)
                        for k, v in a.items() if k != "count"}
                    for c, a in W["cat_agg"].items()},
        "invalid_cells": [
            {"sku": ic["sku"], "plat": ic["plat"], "inc_gmv": float(ic["inc_gmv"]),
             "inc_roi": float(ic["inc_roi"]), "gross": float(ic["gross"]),
             "adj_inc": float(ic["adj_inc"]), "fails": ic["fails"]}
            for ic in invalid],
        "boundary_cases": {
            "b_zero": cell_view([c for c in W["cells"]
                                 if (c["sku"]["code"], c["plat"]) == B_ZERO_CELL][0]),
            "b_roi": cell_view([c for c in W["cells"]
                                if (c["sku"]["code"], c["plat"]) == W["b_roi_cell"]][0]),
            "b_round": W["b_round_cell"],
            "b_round_delta": W["b_round_delta"],
            "b_low": cell_view(W["b_low_cell"]),
        },
        "formula_cells": W.get("formula_count", 0),
    }
    with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=1)
    print(f"stats.json written, formulas={len(FORMULA_CACHE)}")

    # ---- 禁词扫描（含 xlsx XML）----
    banned = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
    hits = []
    for root, _, files in os.walk(PKG):
        for fn in files:
            fp = os.path.join(root, fn)
            try:
                if fn.endswith(".xlsx"):
                    import zipfile
                    with zipfile.ZipFile(fp) as z:
                        for nm in z.namelist():
                            if nm.endswith(".xml"):
                                data = z.read(nm)
                                for b in banned:
                                    if b.encode() in data:
                                        hits.append((fp, nm, b))
                elif fn.endswith((".py", ".json", ".md", ".txt", ".js")):
                    txt = open(fp, encoding="utf-8", errors="ignore").read()
                    for b in banned:
                        if b in txt:
                            hits.append((fp, "-", b))
            except Exception as e:
                print("scan warn", fp, e)
    if hits:
        print("BANNED HITS:", hits[:20])
        raise SystemExit(1)
    print("banned-token scan clean")

    # ---- 断言复核 ----
    assert stats["counts"]["cells"] == 90
    assert stats["counts"]["promo_rows"] == 2340
    assert stats["counts"]["base_rows"] == 2520
    assert stats["counts"]["ctrl_base_rows"] + stats["counts"]["ctrl_promo_rows"] == 1458
    print("ALL DONE")


if __name__ == "__main__":
    main()







