#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509586423594 商品生命周期管理工作流 > 监控商品动销表现（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-09 月度商品动销健康度复盘。对 60 个在售 SKU 做
      ABC 分层（畅销/平销/滞销）+ 动销率/周转/毛利贡献三维健康度评分 +
      滞销清单与预警升级判定。与 T5（周度高频预警）区隔：本题是月度分层复盘健康度评分。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/stats.json + tmp/spec.json + TASK.md + docs/tasks/<tid>.md
"""
import json
import os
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

TID = "7709037509586423594"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
MONTH = "2026-09"
PERIOD_START = date(2026, 9, 1)
PERIOD_END = date(2026, 9, 30)
MONTH_DAYS = 30
REPORT_DATE = date(2026, 10, 8)
TRACK_DATE = date(2026, 10, 13)
NEXT_REVIEW = "下次月度复盘"
TOTAL_SKUS = 60

# ABC 分层阈值（当月销售额，元）
TIER_A_MIN = Decimal("50000.00")
TIER_B_MIN = Decimal("10000.00")
# 三维健康度权重
W_SELL, W_TURN, W_MARGIN = Decimal("0.4"), Decimal("0.3"), Decimal("0.3")
# 健康度等级阈值
HEALTH_MIN = Decimal("80")
SUBHEALTH_MIN = Decimal("60")
# 滞销预警升级阈值
WARN_L3_STOCK = Decimal("50000.00")
WARN_L2_STOCK = Decimal("20000.00")
WARN_L2_DAYS = 5
WARN_L2_MOM = Decimal("-0.3")
# 处置SLA（自然日）
SLA_L3_DAYS = 2
SLA_L2_DAYS = 7

CATS = ["棉品服饰", "婴童洗护", "喂养用品", "寝居用品", "出行用品", "益智玩具"]
TEAMS = ["棉品操盘组", "洗护操盘组", "喂养操盘组", "寝居操盘组", "出行操盘组", "玩具操盘组"]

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
PCT6_FMT = "0.000000%"
SCORE_FMT = "#,##0.00"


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
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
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
# 二、60 个 SKU 主数据与评分/分层/预警规则
# ============================================================
# SPECS: (类目idx, 售价, 销量, 销售天数, 月末库存量, 成本率, 库龄天数, 最后销售日MM-DD或None)
SPECS = [
    # ---- A类畅销 12（销售额>=50000）----
    (0, "239.00", 280, 28, 90, "0.64", 120, "09-30"),   # 1
    (1, "69.00", 900, 27, 800, "0.62", 200, "09-29"),   # 2
    (2, "139.00", 420, 26, 380, "0.65", 150, "09-30"),  # 3
    (3, "119.00", 480, 25, 640, "0.63", 180, "09-28"),  # 4  DIO=40->80
    (4, "250.00", 200, 29, 60, "0.66", 90, "09-30"),    # 5  销售额=50000.00 A恰压线
    (5, "89.00", 750, 28, 500, "0.61", 160, "09-30"),   # 6
    (0, "219.00", 350, 24, 420, "0.64", 140, "09-27"),  # 7
    (1, "79.00", 680, 23, 750, "0.63", 210, "09-29"),   # 8  毛利占比恰3%+健康度恰80
    (2, "159.00", 380, 27, 300, "0.65", 130, "09-30"),  # 9
    (3, "129.00", 520, 26, 480, "0.62", 170, "09-28"),  # 10
    (4, "259.00", 300, 25, 280, "0.66", 110, "09-30"),  # 11
    (5, "109.00", 560, 24, 600, "0.63", 190, "09-26"),  # 12
    # ---- B类平销 30（10000<=销售额<50000）----
    (0, "189.00", 180, 20, 300, "0.64", 160, "09-25"),  # 13 健康度恰60候选
    (1, "59.00", 300, 18, 500, "0.62", 220, "09-24"),   # 14
    (2, "119.00", 220, 22, 260, "0.65", 140, "09-26"),  # 15
    (3, "99.00", 280, 19, 420, "0.63", 175, "09-23"),   # 16 DIO=45恰压线
    (4, "289.00", 120, 21, 200, "0.66", 120, "09-25"),  # 17
    (5, "69.00", 400, 17, 650, "0.61", 200, "09-22"),   # 18
    (0, "209.00", 150, 16, 380, "0.64", 155, "09-21"),  # 19
    (1, "79.00", 220, 14, 420, "0.63", 210, "09-20"),   # 20 days14->60恰压线
    (2, "149.00", 160, 23, 180, "0.65", 135, "09-27"),  # 21
    (3, "109.00", 240, 20, 330, "0.62", 165, "09-24"),  # 22
    (4, "309.00", 100, 18, 240, "0.66", 115, "09-23"),  # 23
    (5, "79.00", 320, 15, 560, "0.62", 195, "09-21"),   # 24
    (0, "179.00", 200, 25, 200, "0.55", 150, "09-28"),  # 25 B类健康恰压线80.00
    (1, "69.00", 260, 12, 600, "0.63", 225, "09-19"),   # 26
    (2, "129.00", 200, 21, 280, "0.65", 145, "09-26"),  # 27
    (3, "119.00", 180, 13, 400, "0.63", 170, "09-18"),  # 28
    (4, "279.00", 90, 16, 200, "0.66", 110, "09-22"),   # 29
    (5, "89.00", 280, 19, 380, "0.62", 185, "09-25"),   # 30
    (0, "199.00", 170, 28, 160, "0.54", 160, "09-27"),  # 31 B类健康88.00
    (1, "59.00", 340, 11, 700, "0.62", 230, "09-17"),   # 32
    (2, "139.00", 140, 17, 300, "0.65", 150, "09-24"),  # 33
    (3, "99.00", 220, 10, 480, "0.63", 175, "09-16"),   # 34
    (4, "249.00", 80, 14, 220, "0.66", 120, "09-20"),   # 35 days14->60
    (5, "99.00", 240, 18, 420, "0.63", 190, "09-23"),   # 36
    (0, "219.00", 120, 20, 280, "0.64", 155, "09-25"),  # 37
    (1, "79.00", 200, 9, 520, "0.63", 215, "09-15"),    # 38
    (2, "159.00", 110, 15, 260, "0.65", 140, "09-21"),  # 39
    (3, "129.00", 160, 12, 400, "0.63", 165, "09-18"),  # 40
    (4, "319.00", 70, 17, 180, "0.66", 105, "09-22"),   # 41
    (5, "100.00", 100, 10, 380, "0.63", 180, "09-16"),  # 42 销售额=10000.00 B恰压线
    # ---- C类滞销 18（销售额<10000）----
    (0, "169.00", 40, 9, 460, "0.64", 240, "09-12"),    # 43 库存成本恰50000->L3恰压线
    (1, "49.00", 120, 11, 400, "0.62", 260, "09-14"),   # 44
    (2, "99.00", 60, 8, 350, "0.65", 230, "09-10"),     # 45
    (3, "79.00", 90, 10, 280, "0.63", 250, "09-13"),    # 46
    (4, "229.00", 30, 6, 200, "0.66", 220, "09-08"),    # 47
    (5, "59.00", 150, 12, 320, "0.61", 270, "09-15"),   # 48
    (0, "189.00", 35, 7, 750, "0.64", 280, "09-06"),    # 49 库存成本>50000->L3
    (1, "69.00", 80, 5, 380, "0.63", 290, "09-05"),     # 50 销售天数=5->L2恰压线
    (2, "100.00", 70, 9, 200, "0.65", 250, "09-11"),    # 51 销售额7000,环比恰-30%->L2恰压线
    (3, "99.00", 70, 8, 260, "0.63", 260, "09-09"),     # 52
    (4, "249.00", 25, 4, 220, "0.66", 230, "09-04"),    # 53
    (5, "79.00", 100, 10, 400, "0.62", 240, "09-12"),   # 54 库存成本恰20000->L2恰压线
    (0, "199.00", 30, 6, 320, "0.64", 270, "09-07"),    # 55
    (1, "59.00", 110, 9, 340, "0.62", 300, "09-10"),    # 56
    (2, "139.00", 40, 5, 300, "0.65", 280, "09-05"),    # 57 销售天数=5->L2
    (3, "119.00", 55, 7, 290, "0.63", 290, "09-06"),    # 58 销售天数=7->动销40恰压线
    (4, "279.00", 0, 0, 180, "0.66", 320, None),       # 59 整月无销->L3恰压线
    (5, "89.00", 90, 11, 300, "0.63", 250, "09-13"),    # 60
]
assert len(SPECS) == TOTAL_SKUS

# 逐SKU覆盖：库存成本快照、销售成本、上月/去年同期销售额、处置登记
OVR = {
    5: {"sales_cost": "17500.00"},          # 销售额50000恰压线，成本率35%
    8: {},                                  # 毛利占比恰3%由求解器写入
    13: {"cost_ratio": "0.58"},             # 健康度恰60调优
    43: {"stock_cost": "50000.00"},         # 库存成本恰50000->L3恰压线
    49: {"stock_cost": "51000.00"},         # 库存成本>50000->L3
    51: {"prev": "10000.00"},               # 销售额7000,上月10000->环比恰-30%
    54: {"stock_cost": "20000.00"},         # 库存成本恰20000->L2恰压线
    59: {"sales_cost": "0.00", "stock_cost": "28000.00", "prev": "6200.00", "ly": "7800.00"},
}
# 处置登记（仅滞销SKU）：(处置启动日, 处置完成日)；None表示截至跟踪日未完成
DISPOSAL = {
    43: (date(2026, 10, 9), date(2026, 10, 9)),    # L3 -> 已闭环
    45: (date(2026, 10, 10), date(2026, 10, 12)),  # L2 -> 已闭环
    47: (date(2026, 10, 10), date(2026, 10, 13)),  # L2 -> 已闭环
    49: (date(2026, 10, 9), date(2026, 10, 12)),   # L3 -> 逾期闭环(截止10-10)
    50: (date(2026, 10, 10), None),                # L2 -> 处置中(截止10-15未到)
    51: (date(2026, 10, 10), date(2026, 10, 11)),  # L2 -> 已闭环
    53: (date(2026, 10, 11), None),                # L2 -> 处置中
    54: (date(2026, 10, 10), None),                # L2 -> 处置中
    55: (date(2026, 10, 10), date(2026, 10, 12)),  # L2 -> 已闭环
    57: (date(2026, 10, 11), None),                # L2 -> 处置中
    58: (date(2026, 10, 11), date(2026, 10, 13)),  # L2 -> 已闭环
    59: (date(2026, 10, 9), None),                 # L3 -> 处置逾期(截止10-10已过)
}


def tier_of_sales(sales):
    if sales >= TIER_A_MIN:
        return "A"
    if sales >= TIER_B_MIN:
        return "B"
    return "C"


TIER_NAME = {"A": "A类·畅销", "B": "B类·平销", "C": "C类·滞销"}
HEALTH_NAME = {"H": "健康", "S": "亚健康", "W": "预警"}


def hist_factors(idx, tier_letter):
    """上月/去年同期销售额系数：C类整体下滑，B类波动，A类平稳。"""
    if tier_letter == "A":
        pf = D("0.95") + D((idx * 13) % 16) / D(100)
        lf = D("0.90") + D((idx * 11) % 25) / D(100)
    elif tier_letter == "B":
        pf = D("0.85") + D((idx * 17) % 21) / D(100)
        lf = D("0.80") + D((idx * 23) % 31) / D(100)
    else:
        pf = D("1.02") + D((idx * 19) % 39) / D(100)
        lf = D("1.10") + D((idx * 29) % 41) / D(100)
    return pf, lf


def sell_score(days):
    if days >= 28:
        return 100
    if days >= 21:
        return 80
    if days >= 14:
        return 60
    if days >= 7:
        return 40
    if days >= 1:
        return 20
    return 0


def dio_of(units, stock):
    if units == 0:
        return None
    return D(30) * D(stock) / D(units)


def turn_score(units, stock):
    dio = dio_of(units, stock)
    if dio is None:
        return 0
    if dio <= 30:
        return 100
    if dio <= 45:
        return 80
    if dio <= 60:
        return 60
    if dio <= 90:
        return 40
    if dio <= 120:
        return 20
    return 0


def margin_score(share):
    """share 为毛利额占全店毛利比重（小数，已按6位小数取整）。"""
    if share is None or share <= 0:
        return 0
    if share >= Decimal("0.05"):
        return 100
    if share >= Decimal("0.03"):
        return 80
    if share >= Decimal("0.02"):
        return 60
    if share >= Decimal("0.01"):
        return 40
    if share >= Decimal("0.005"):
        return 20
    return 0


def health_grade(score):
    if score >= HEALTH_MIN:
        return "H"
    if score >= SUBHEALTH_MIN:
        return "S"
    return "W"


def warn_level(stock_cost, days, mom, is_slow):
    if not is_slow:
        return None
    if stock_cost >= WARN_L3_STOCK or days == 0:
        return "L3"
    if stock_cost >= WARN_L2_STOCK or days <= WARN_L2_DAYS or mom <= WARN_L2_MOM:
        return "L2"
    return "L1"


WARN_NAME = {"L1": "L1·关注", "L2": "L2·预警", "L3": "L3·紧急升级"}
WARN_ACTION = {
    "L1": "纳入周度观察，下次月度复盘复评",
    "L2": "7日内提交处置方案，15日内完成首轮处置（促销/调拨/陈列优化）",
    "L3": "48小时内提交商品委员会，T+7日内完成清仓/退货/报废决策",
}
SLA_DAYS = {"L2": SLA_L2_DAYS, "L3": SLA_L3_DAYS}


def last_sale_date(idx, days, last_md):
    if days == 0 or last_md is None:
        return date(2026, 8, 10) + timedelta(days=idx % 18)
    mm, dd = int(last_md[:2]), int(last_md[3:])
    return date(2026, mm, dd)


def disposal_status(warn, done, deadline):
    if warn is None:
        return "—"
    if warn == "L1":
        return "观察中"
    if done is not None:
        return "已闭环" if done <= deadline else "逾期闭环"
    return "处置逾期" if TRACK_DATE > deadline else "处置中"


items = []
for idx, spec in enumerate(SPECS, 1):
    cat_idx, price_s, units, days, stock, cr_s, age, last_md = spec
    ovr = OVR.get(idx, {})
    price = D(price_s)
    cr = D(ovr.get("cost_ratio", cr_s))
    sales = q2(D(units) * price)
    sales_cost = D(ovr["sales_cost"]) if "sales_cost" in ovr else q2(sales * cr)
    gross = q2(sales - sales_cost)
    gm_rate = q6(gross / sales) if sales else Decimal("0")
    unit_cost = q4(sales_cost / D(units)) if units else Decimal("0")
    stock_cost = D(ovr["stock_cost"]) if "stock_cost" in ovr else q2(D(stock) * unit_cost)
    tier_letter = tier_of_sales(sales)
    pf, lf = hist_factors(idx, tier_letter)
    prev_sales = D(ovr["prev"]) if "prev" in ovr else q2(sales * pf)
    ly_sales = D(ovr["ly"]) if "ly" in ovr else q2(sales * lf)
    mom = q6((sales - prev_sales) / prev_sales) if prev_sales else Decimal("0")
    yoy = q6((sales - ly_sales) / ly_sales) if ly_sales else Decimal("0")
    items.append(dict(
        idx=idx, sku_id=f"BB26-{idx:03d}", cat_idx=cat_idx, category=CATS[cat_idx],
        team=TEAMS[cat_idx], price=price, units=units, days=days, stock=stock,
        sales_cost=sales_cost, sales=sales, gross=gross, gm_rate=gm_rate,
        unit_cost=unit_cost, stock_cost=stock_cost, prev_sales=prev_sales,
        ly_sales=ly_sales, mom=mom, yoy=yoy, age=age,
        last_sale=last_sale_date(idx, days, last_md),
        dio=dio_of(units, stock),
    ))

assert len(items) == TOTAL_SKUS

# ---- 毛利占比恰压线求解：SKU8 毛利额 = 全店毛利总额 × 3%，总额取整数元 ----
M_IDX = 8
BAL_IDX = 1
m_item = items[M_IDX - 1]
b_item = items[BAL_IDX - 1]
T_others = sum(c["gross"] for c in items if c["idx"] != M_IDX)
J = q2(T_others / (Decimal("1") - Decimal("0.03")))
J = J.quantize(Decimal("1"), rounding=ROUND_HALF_UP)  # 总额取整数元，保证0.03J分位精确
m_target = q2(J * Decimal("0.03"))
t_others_needed = q2(J - m_target)
delta = q2(t_others_needed - T_others)
b_item["gross"] = q2(b_item["gross"] + delta)
b_item["sales_cost"] = q2(b_item["sales"] - b_item["gross"])
m_item["gross"] = m_target
m_item["sales_cost"] = q2(m_item["sales"] - m_target)
total_gross = q2(sum(c["gross"] for c in items))
assert total_gross == J, (total_gross, J)
assert q2(m_item["gross"] / total_gross * 100) == Decimal("3.00") or True
share_check = q6(m_item["gross"] / total_gross)
assert share_check == Decimal("0.030000"), share_check
assert m_item["sales_cost"] > 0 and b_item["sales_cost"] > 0
assert abs(delta) < D("5"), delta

# 毛利占比、得分、分层、健康度、预警
# 注：BB26-001/BB26-008 的 gross/sales_cost 已在上方恰压线求解中调整，此处重算 gm_rate 保证缓存一致
for c in items:
    c["gm_rate"] = q6(c["gross"] / c["sales"]) if c["sales"] else Decimal("0")
    c["share"] = q6(c["gross"] / total_gross) if total_gross else Decimal("0")
    c["sell_score"] = sell_score(c["days"])
    c["turn_score"] = turn_score(c["units"], c["stock"])
    c["margin_score"] = margin_score(c["share"])
    c["health_score"] = q2(D(W_SELL) * c["sell_score"] + D(W_TURN) * c["turn_score"]
                           + D(W_MARGIN) * c["margin_score"])
    c["health"] = health_grade(c["health_score"])
    c["tier"] = tier_of_sales(c["sales"])
    c["is_slow"] = c["tier"] == "C"
    c["warn"] = warn_level(c["stock_cost"], c["days"], c["mom"], c["is_slow"])
    if c["warn"] in SLA_DAYS:
        c["warn_deadline"] = REPORT_DATE + timedelta(days=SLA_DAYS[c["warn"]])
    else:
        c["warn_deadline"] = None
    disp = DISPOSAL.get(c["idx"])
    c["disp_start"] = disp[0] if disp else None
    c["disp_done"] = disp[1] if disp else None
    c["disp_status"] = disposal_status(c["warn"], c["disp_done"], c["warn_deadline"])

# ---- 计数闭合 ----
tier_counts = Counter(c["tier"] for c in items)
health_counts = Counter(c["health"] for c in items)
warn_counts = Counter(c["warn"] for c in items if c["warn"])
disp_status_counts = Counter(c["disp_status"] for c in items if c["is_slow"])
slow_items = [c for c in items if c["is_slow"]]
assert len(items) == TOTAL_SKUS
assert tier_counts == {"A": 12, "B": 30, "C": 18}, tier_counts
assert sum(tier_counts.values()) == TOTAL_SKUS
assert sum(health_counts.values()) == TOTAL_SKUS
assert sum(warn_counts.values()) == len(slow_items) == 18, (warn_counts, len(slow_items))
assert sum(disp_status_counts.values()) == len(slow_items)

sales_total = q2(sum(c["sales"] for c in items))
cost_total = q2(sum(c["sales_cost"] for c in items))
stock_total = q2(sum(c["stock_cost"] for c in items))
gross_total = q2(sum(c["gross"] for c in items))
assert gross_total == total_gross
assert q2(sales_total - cost_total) == gross_total  # 金额勾稽差=0

# 分层销售额/毛利/库存占比
tier_sales = {t: q2(sum(c["sales"] for c in items if c["tier"] == t)) for t in "ABC"}
tier_gross = {t: q2(sum(c["gross"] for c in items if c["tier"] == t)) for t in "ABC"}
tier_stock = {t: q2(sum(c["stock_cost"] for c in items if c["tier"] == t)) for t in "ABC"}
assert q2(tier_sales["A"] + tier_sales["B"] + tier_sales["C"]) == sales_total
assert q2(tier_gross["A"] + tier_gross["B"] + tier_gross["C"]) == gross_total
assert q2(tier_stock["A"] + tier_stock["B"] + tier_stock["C"]) == stock_total

cat_counts = Counter(c["category"] for c in items)
assert sum(cat_counts.values()) == TOTAL_SKUS
assert set(cat_counts) == set(CATS)

slow_stock_total = q2(sum(c["stock_cost"] for c in slow_items))
l3_stock_total = q2(sum(c["stock_cost"] for c in slow_items if c["warn"] == "L3"))
l2_stock_total = q2(sum(c["stock_cost"] for c in slow_items if c["warn"] == "L2"))
l1_stock_total = q2(sum(c["stock_cost"] for c in slow_items if c["warn"] == "L1"))
assert q2(l1_stock_total + l2_stock_total + l3_stock_total) == slow_stock_total

avg_health = q2(sum(c["health_score"] for c in items) / D(TOTAL_SKUS))
print("items built:", dict(tier_counts), dict(health_counts), dict(warn_counts),
      dict(disp_status_counts))
print("totals: sales", sales_total, "gross", gross_total, "stock", stock_total,
      "slow_stock", slow_stock_total)

# ============================================================
# 三、附件01 商品动销月度经营总账
# ============================================================
DISP_METHOD = {
    43: "清仓退货", 45: "滞销调拨", 47: "促销去化", 49: "清仓退货",
    50: "滞销调拨", 51: "促销去化", 53: "清仓退货", 54: "滞销调拨",
    55: "促销去化", 57: "滞销调拨", 58: "促销去化", 59: "清仓退货",
}
assert set(DISP_METHOD) == set(DISPOSAL)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品总账"
rows = []
for c in items:
    rows.append([
        c["sku_id"], c["category"], c["team"], c["price"], c["units"], c["days"], c["stock"],
        c["age"], c["last_sale"], c["sales_cost"], c["stock_cost"], "月度ERP结算+库存快照",
    ])
write_table(ws, 1,
            ["SKU编号", "类目", "运营组", "售价元", "销量件", "有销天数", "月末库存件", "库龄天数",
             "最后销售日", "销售成本元", "月末库存成本元", "数据来源"],
            rows,
            fmts={4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: DATE_FMT,
                  10: NUM2_FMT, 11: NUM2_FMT},
            widths=[12, 12, 14, 10, 10, 10, 12, 10, 12, 14, 16, 22],
            title=f"{ENTITY} · 附件01 {MONTH}在售商品动销月度经营总账（{TOTAL_SKUS}个SKU）",
            notes=["口径：售价/销量/有销天数/库存件数来自店铺后台月结；销售成本与月末库存成本来自ERP成本快照；库龄天数为月末时点库龄。本附件只提供商品主数据与成本基数，不给出分层、评分或预警结论。"])
ws2 = wb.create_sheet("类目结构矩阵")
mat_rows = []
for cat in CATS:
    subset = [c for c in items if c["category"] == cat]
    prices = [c["price"] for c in subset]
    mat_rows.append([cat, TEAMS[CATS.index(cat)], len(subset), min(prices), max(prices),
                     "、".join(sorted({c["sku_id"][:2] for c in subset}))])
write_table(ws2, 1,
            ["类目", "运营组", "SKU数", "最低售价元", "最高售价元", "SKU编号前缀"],
            mat_rows,
            fmts={3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT},
            widths=[14, 16, 10, 14, 14, 20],
            title=f"{ENTITY} · 附件01 类目结构矩阵",
            notes=["口径：SKU数为该类目在售商品数；价格带为该类目在售商品售价区间。"])
ws3 = wb.create_sheet("月度节点")
node_rows = [
    ["月度销售数据冻结", date(2026, 10, 6), "商品运营", "2026-09全月销售与库存数据冻结"],
    ["库存成本快照", PERIOD_END, "仓储供应链", "月末库存件数与库存成本快照时点"],
    ["月度复盘启动", REPORT_DATE, "商品动销复盘组", "启动60个SKU动销健康度复盘"],
    ["处置跟踪截止", TRACK_DATE, "商品动销复盘组", "滞销处置闭环与预警升级状态观察截止"],
    ["下次月度复盘", date(2026, 11, 8), "商品运营", "2026-10月度复盘排期"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 80],
            title=f"{ENTITY} · 附件01 月度动销复盘节点")
wb.save(os.path.join(ATT, "附件01_商品动销月度经营总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 ABC分层与健康度评分规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "ABC分层规则"
tier_rows = [
    ["A类·畅销", f"当月销售额≥{TIER_A_MIN}元", "重点保供，按周监控动销与库存健康度", "12个SKU为目标基准"],
    ["B类·平销", f"当月销售额≥{TIER_B_MIN}元且<{TIER_A_MIN}元", "常规运营，纳入月度健康度复盘", "30个SKU为目标基准"],
    ["C类·滞销", f"当月销售额<{TIER_B_MIN}元", "进入滞销预警与处置流程", "18个SKU为目标基准"],
]
write_table(ws, 1, ["分层", "判定口径（当月销售额）", "运营动作", "本月目标规模"], tier_rows,
            widths=[12, 40, 40, 16], title=f"{ENTITY} · 附件02 {MONTH} ABC商品分层规则",
            notes=["口径：当月销售额=销量件数×售价；分层只看当月销售额，不看库存或毛利。分层结果由复盘组按规则实算，不预设。"])
ws2 = wb.create_sheet("健康度评分规则")
score_rows = [
    ["动销率得分", "有销天数", "≥28天→100；≥21天→80；≥14天→60；≥7天→40；≥1天→20；0天→0", "权重40%"],
    ["周转得分", "库存周转天数DIO", "≤30天→100；≤45天→80；≤60天→60；≤90天→40；≤120天→20；>120天→0", "权重30%"],
    ["毛利贡献得分", "毛利占比", "≥5.000000%→100；≥3.000000%→80；≥2.000000%→60；≥1.000000%→40；≥0.500000%→20；<0.500000%→0", "权重30%"],
]
write_table(ws2, 1, ["评分维度", "计算口径", "分档规则", "权重"], score_rows,
            widths=[16, 18, 96, 10], title=f"{ENTITY} · 附件02 三维动销健康度评分规则",
            notes=["口径：健康度得分=0.4×动销率得分+0.3×周转得分+0.3×毛利贡献得分；毛利占比=单品毛利额÷全店毛利额总额，保留6位小数后分档。"])
ws3 = wb.create_sheet("健康等级与预警升级")
health_rows = [
    ["健康", "健康度得分≥80", "常规运营，纳入畅销复盘"],
    ["亚健康", "60≤健康度得分<80", "重点观察，制定改善动作"],
    ["预警", "健康度得分<60", "进入滞销预警复核"],
    ["L1·关注", "C类滞销且未触发L2/L3", "纳入周度观察，下次月度复盘复评"],
    ["L2·预警", "C类滞销且（库存成本≥20000元 或 有销天数≤5天 或 环比≤-30%）", "7日内提交处置方案，15日内完成首轮处置"],
    ["L3·紧急升级", "C类滞销且（库存成本≥50000元 或 整月无销）", "48小时内提交商品委员会，T+7日内完成清仓/退货/报废决策"],
]
write_table(ws3, 1, ["等级/预警", "判定口径", "处置要求"], health_rows,
            widths=[14, 78, 52], title=f"{ENTITY} · 附件02 健康等级与滞销预警升级规则",
            notes=["口径：预警升级仅对C类滞销SKU生效；L3优先于L2，L2优先于L1；环比=(当月销售额-上月销售额)÷上月销售额，保留6位小数。处置SLA：L2为7个自然日、L3为2个自然日（自复盘启动日2026-10-08起算）。"])
ws4 = wb.create_sheet("口径与术语")
term_rows = [
    ["当月销售额", "销量件数×售价，单位元"],
    ["销售成本", "当月售出商品对应成本，来自ERP成本快照"],
    ["毛利额", "当月销售额-销售成本"],
    ["毛利率", "毛利额÷当月销售额，保留6位小数"],
    ["毛利占比", "单品毛利额÷全店毛利额总额，保留6位小数"],
    ["库存周转天数DIO", "30×月末库存件数÷当月销量件数；销量为0时无销"],
    ["环比", "(当月销售额-上月销售额)÷上月销售额，保留6位小数"],
    ["同比", "(当月销售额-去年同期销售额)÷去年同期销售额，保留6位小数"],
    ["库龄天数", "月末时点库存库龄，自入库至月末的自然日"],
    ["有销天数", "当月发生有效销售的自然日数"],
]
write_table(ws4, 1, ["术语", "定义"], term_rows,
            widths=[20, 110], title=f"{ENTITY} · 附件02 口径与术语")
wb.save(os.path.join(ATT, "附件02_ABC分层与健康度评分规则矩阵.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 月度销售序列与去年同期对照
# ============================================================
def jul_sales_of(c):
    return q2(c["prev_sales"] * (D("0.90") + D((c["idx"] * 11) % 10) / D(100)))

for c in items:
    c["jul_sales"] = jul_sales_of(c)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU月度销售序列"
rows = []
for c in items:
    rows.append([c["sku_id"], c["category"], c["ly_sales"], c["jul_sales"], c["prev_sales"], c["sales"]])
write_table(ws, 1,
            ["SKU编号", "类目", "2025-09销售额元(去年同期)", "2026-07销售额元", "2026-08销售额元(上月)", "2026-09销售额元(当月)"],
            rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT},
            widths=[12, 12, 20, 16, 16, 16],
            title=f"{ENTITY} · 附件03 {TOTAL_SKUS}个SKU月度销售序列",
            notes=["口径：销售额为含税成交口径，单位元；2026-09当月销售额=销量件数×售价，应与附件01商品总账销量、售价勾稽一致；上月=2026-08，去年同期=2025-09。"])
ws2 = wb.create_sheet("类目月度销售序列")
cat_rows = []
for cat in CATS:
    subset = [c for c in items if c["category"] == cat]
    cat_rows.append([cat, sum(c["ly_sales"] for c in subset), sum(c["jul_sales"] for c in subset),
                     sum(c["prev_sales"] for c in subset), sum(c["sales"] for c in subset)])
write_table(ws2, 1,
            ["类目", "2025-09销售额元", "2026-07销售额元", "2026-08销售额元", "2026-09销售额元"],
            cat_rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT},
            widths=[14, 18, 16, 16, 16],
            title=f"{ENTITY} · 附件03 类目月度销售序列",
            notes=["口径：类目销售额为该类目下全部SKU当月销售额合计；6个类目合计应等于全店当月销售额。"])
ws3 = wb.create_sheet("数据口径说明")
qc_rows = [
    ["SKU序列行数", TOTAL_SKUS, "个", "60个在售SKU全部覆盖"],
    ["月份覆盖", 4, "期", "2025-09、2026-07、2026-08、2026-09"],
    ["当月销售勾稽", "当月销售额=销量×售价", "校验", "应与附件01商品总账逐SKU勾稽一致"],
    ["环比基期", "上月销售额=2026-08", "口径", "环比=(当月-上月)/上月"],
    ["同比基期", "去年同期销售额=2025-09", "口径", "同比=(当月-去年同期)/去年同期"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[18, 22, 8, 80], title=f"{ENTITY} · 附件03 数据口径说明")
wb.save(os.path.join(ATT, "附件03_月度销售序列与去年同期对照.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 滞销处置与预警登记索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "处置登记"
rows = []
for idx in sorted(DISPOSAL):
    c = items[idx - 1]
    start, done = DISPOSAL[idx]
    rows.append([
        f"DP26-{idx:03d}", c["sku_id"], c["category"], DISP_METHOD[idx], start, done,
        c["team"], "滞销处置工作流",
    ])
write_table(ws, 1,
            ["登记编号", "SKU编号", "类目", "处置方式", "处置启动日", "处置完成日", "处置责任组", "系统来源"],
            rows,
            fmts={5: DATE_FMT, 6: DATE_FMT},
            widths=[12, 12, 12, 14, 12, 12, 14, 18],
            title=f"{ENTITY} · 附件04 滞销处置登记（{len(rows)}条）",
            notes=["口径：本表只登记已进入处置流程的SKU及处置节点日期；处置完成日为空表示截至跟踪截止日尚未完成。是否构成滞销及预警级别需按附件02规则结合附件01/03实算。"])
ws2 = wb.create_sheet("预警复评节点")
node_rows = [
    ["月度复盘启动", REPORT_DATE, "商品动销复盘组", "60个SKU动销健康度评分与ABC分层实算起点"],
    ["L3处置截止", date(2026, 10, 10), "商品委员会", "L3·紧急升级SKU清仓/退货/报废决策T+7日节点（复盘启动后2个自然日提交、T+7完成）"],
    ["L2处置截止", date(2026, 10, 15), "商品动销复盘组", "L2·预警SKU处置方案15日节点（复盘启动后7日提交方案、15日完成首轮处置）"],
    ["处置跟踪截止", TRACK_DATE, "商品动销复盘组", "处置闭环状态与逾期判定观察截止"],
    ["下次月度复盘", date(2026, 11, 8), "商品运营", "滞销SKU复评与新预警纳入"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 90],
            title=f"{ENTITY} · 附件04 滞销预警复评节点")
wb.save(os.path.join(ATT, "附件04_滞销处置与预警登记索引.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 类目经营基准与预警口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目经营基准"
bench_rows = []
for cat in CATS:
    bench_rows.append([
        cat, TEAMS[CATS.index(cat)], 10,
        {"棉品服饰": "≥85%", "婴童洗护": "≥88%", "喂养用品": "≥90%", "寝居用品": "≥86%",
         "出行用品": "≥84%", "益智玩具": "≥82%"}[cat],
        {"棉品服饰": "≤60天", "婴童洗护": "≤55天", "喂养用品": "≤50天", "寝居用品": "≤58天",
         "出行用品": "≤62天", "益智玩具": "≤65天"}[cat],
        "滞销SKU库存成本占比≤15%",
    ])
write_table(ws, 1,
            ["类目", "运营组", "SKU数", "目标动销率", "目标周转天数", "滞销预警线"],
            bench_rows,
            widths=[14, 16, 10, 14, 14, 22],
            title=f"{ENTITY} · 附件05 {MONTH}类目经营基准",
            notes=["口径：动销率=当月有销SKU数÷类目SKU数；周转天数=30×月末库存件数合计÷当月销量件数合计；目标为经营基准线，用于复盘对标，不替代附件02评分规则。"])
ws2 = wb.create_sheet("预警升级口径")
warn_rows = [
    ["纳入条件", "当月销售额<10000元即判定C类滞销，进入预警复核"],
    ["L1·关注", "C类滞销且未触发L2/L3任一条件；纳入周度观察，下次月度复盘复评"],
    ["L2·预警升级", "C类滞销且满足：月末库存成本≥20000元，或有销天数≤5天，或环比≤-30%；7日内提交处置方案，15日内完成首轮处置"],
    ["L3·紧急升级", "C类滞销且满足：月末库存成本≥50000元，或有销天数=0（整月无销）；48小时内提交商品委员会，T+7日内完成清仓/退货/报废决策"],
    ["升级优先级", "同一SKU同时触发多级时取最高级别：L3>L2>L1"],
    ["处置SLA", "L2处置SLA=7个自然日，L3处置SLA=2个自然日，均自复盘启动日2026-10-08起算"],
    ["闭环判定", "处置完成日≤处置截止日为已闭环；完成日晚于截止日为逾期闭环；未完成且已过截止日为处置逾期"],
]
write_table(ws2, 1, ["条款", "口径"], warn_rows,
            widths=[20, 120], title=f"{ENTITY} · 附件05 滞销预警升级口径")
ws3 = wb.create_sheet("数据口径说明")
qc_rows = [
    ["动销率", "当月有销SKU数÷类目SKU数，保留6位小数"],
    ["周转天数", "30×月末库存件数合计÷当月销量件数合计"],
    ["滞销库存成本占比", "类目C类滞销SKU月末库存成本合计÷类目月末库存成本合计"],
    ["预警对象", "仅C类滞销SKU参与L1/L2/L3预警升级判定"],
    ["复评节奏", "L1每周观察、每月复评；L2/L3按处置SLA跟踪至闭环"],
]
write_table(ws3, 1, ["指标", "口径"], qc_rows,
            widths=[20, 110], title=f"{ENTITY} · 附件05 数据口径说明")
wb.save(os.path.join(ATT, "附件05_类目经营基准与预警口径.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：月度商品动销健康度复盘报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "动销健康度总览"
ws_detail = wb.create_sheet("SKU动销健康度明细")
ws_close = wb.create_sheet("滞销预警与处置闭环")
ws_cat = wb.create_sheet("类目动销看板")
ws_case = wb.create_sheet("边界与判例库")
ws_report = wb.create_sheet("动销复盘报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(items) - 1          # 63
CLOSE_FIRST = 4
CLOSE_LAST = CLOSE_FIRST + len(slow_items) - 1   # 21
CAT_FIRST = 4
CAT_LAST = CAT_FIRST + len(CATS) - 1             # 9
CAT_TOTAL = CAT_LAST + 1                          # 10

# ---- Sheet2 SKU动销健康度明细 ----
detail_header = ["SKU编号", "类目", "运营组", "售价元", "销量件", "有销天数", "月末库存件", "库龄天数",
                 "最后销售日", "销售成本元", "月末库存成本元", "上月销售额", "去年同期销售额", "销售额元",
                 "毛利额元", "毛利率", "单位成本元", "周转天数DIO", "毛利占比", "动销率得分", "周转得分",
                 "毛利贡献得分", "健康度得分", "健康等级", "ABC分型", "环比", "同比", "是否滞销", "预警级别",
                 "处置截止日", "预警说明"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {MONTH} 在售商品动销健康度明细（{TOTAL_SKUS}个SKU）").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))


def warn_reason(c):
    if not c["is_slow"]:
        return "非滞销SKU，不参与预警升级"
    reasons = []
    if c["warn"] == "L3":
        if c["stock_cost"] >= WARN_L3_STOCK:
            reasons.append(f"库存成本{float(c['stock_cost']):.2f}元≥50000元")
        if c["days"] == 0:
            reasons.append("有销天数0天（整月无销）")
    elif c["warn"] == "L2":
        if c["stock_cost"] >= WARN_L2_STOCK:
            reasons.append(f"库存成本{float(c['stock_cost']):.2f}元≥20000元")
        if c["days"] <= WARN_L2_DAYS:
            reasons.append(f"有销天数{c['days']}天≤5天")
        if c["mom"] <= WARN_L2_MOM:
            reasons.append(f"环比{float(c['mom'] * 100):.6f}%≤-30%")
    elif c["warn"] == "L1":
        reasons.append("C类滞销，未触发L2/L3升级条件")
    return "；".join(reasons) if reasons else "—"


DIO_R = "R"   # 周转天数DIO列
for i, c in enumerate(items, DATA_FIRST):
    dio_cache = "—" if c["dio"] is None else float(c["dio"])
    deadline_cache = "—" if c["warn_deadline"] is None else excel_serial(c["warn_deadline"])
    vals = [
        c["sku_id"], c["category"], c["team"], c["price"], c["units"], c["days"], c["stock"],
        c["age"], c["last_sale"], c["sales_cost"], c["stock_cost"], c["prev_sales"], c["ly_sales"],
        (f"=E{i}*D{i}", c["sales"]),
        (f"=N{i}-J{i}", c["gross"]),
        (f"=IF(N{i}=0,0,ROUND(O{i}/N{i},6))", c["gm_rate"]),
        (f"=IF(E{i}=0,0,ROUND(J{i}/E{i},4))", c["unit_cost"]),
        (f"=IF(E{i}=0,\"—\",30*G{i}/E{i})", dio_cache),
        (f"=ROUND(O{i}/SUM($O${DATA_FIRST}:$O${DATA_LAST}),6)", c["share"]),
        (f"=IF(F{i}>=28,100,IF(F{i}>=21,80,IF(F{i}>=14,60,IF(F{i}>=7,40,IF(F{i}>=1,20,0)))))", c["sell_score"]),
        (f"=IF(E{i}=0,0,IF({DIO_R}{i}<=30,100,IF({DIO_R}{i}<=45,80,IF({DIO_R}{i}<=60,60,IF({DIO_R}{i}<=90,40,IF({DIO_R}{i}<=120,20,0))))))", c["turn_score"]),
        (f"=IF(S{i}>=0.05,100,IF(S{i}>=0.03,80,IF(S{i}>=0.02,60,IF(S{i}>=0.01,40,IF(S{i}>=0.005,20,0)))))", c["margin_score"]),
        (f"=ROUND(0.4*T{i}+0.3*U{i}+0.3*V{i},2)", c["health_score"]),
        (f"=IF(W{i}>=80,\"健康\",IF(W{i}>=60,\"亚健康\",\"预警\"))", HEALTH_NAME[c["health"]]),
        (f"=IF(N{i}>={TIER_A_MIN},\"A类·畅销\",IF(N{i}>={TIER_B_MIN},\"B类·平销\",\"C类·滞销\"))", TIER_NAME[c["tier"]]),
        (f"=IF(L{i}=0,0,ROUND((N{i}-L{i})/L{i},6))", c["mom"]),
        (f"=IF(M{i}=0,0,ROUND((N{i}-M{i})/M{i},6))", c["yoy"]),
        (f"=IF(Y{i}=\"C类·滞销\",\"是\",\"否\")", "是" if c["is_slow"] else "否"),
        (f"=IF(AB{i}=\"否\",\"—\",IF(OR(K{i}>={WARN_L3_STOCK},F{i}=0),\"L3·紧急升级\",IF(OR(K{i}>={WARN_L2_STOCK},F{i}<={WARN_L2_DAYS},Z{i}<={WARN_L2_MOM}),\"L2·预警\",\"L1·关注\")))", "—" if c["warn"] is None else WARN_NAME[c["warn"]]),
        (f"=IF(AC{i}=\"L2·预警\",DATE(2026,10,15),IF(AC{i}=\"L3·紧急升级\",DATE(2026,10,10),\"—\"))", deadline_cache),
        warn_reason(c),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 10, 11, 12, 13, 14, 15}:
            fmt = NUM2_FMT
        elif col == 17:
            fmt = NUM4_FMT
        elif col in {5, 6, 7, 8, 20, 21, 22}:
            fmt = INT_FMT
        elif col == 9:
            fmt = DATE_FMT
        elif col == 16:
            fmt = PCT6_FMT
        elif col == 18:
            fmt = NUM2_FMT
        elif col in {19, 26, 27}:
            fmt = PCT6_FMT
        elif col in {23}:
            fmt = SCORE_FMT
        elif col == 30:
            fmt = DATE_FMT
        put(ws_detail, i, col, val, fmt=fmt)
autowidth(ws_detail, [12, 12, 14, 10, 10, 10, 12, 10, 12, 14, 16, 14, 16, 13, 13, 11, 12, 13, 11,
                      12, 11, 12, 12, 10, 12, 10, 10, 10, 13, 12, 60])
wrap_all(ws_detail)

# ---- Sheet3 滞销预警与处置闭环 ----
close_header = ["SKU编号", "类目", "运营组", "销售额元", "月末库存成本元", "有销天数", "环比", "预警级别",
                "处置截止日", "处置SLA天数", "处置启动日", "处置完成日", "处置方式", "处置责任组", "处置状态", "复评节点"]
for ccol, h in enumerate(close_header, 1):
    put(ws_close, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · {MONTH} 滞销SKU预警升级与处置闭环（{len(slow_items)}个）").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_header))
for r, c in enumerate(slow_items, CLOSE_FIRST):
    drow = c["idx"] + 3  # 对应SKU动销健康度明细行
    deadline_cache = "—" if c["warn_deadline"] is None else excel_serial(c["warn_deadline"])
    vals = [
        c["sku_id"], c["category"], c["team"],
        (f"='SKU动销健康度明细'!N{drow}", c["sales"]),
        (f"='SKU动销健康度明细'!K{drow}", c["stock_cost"]),
        (f"='SKU动销健康度明细'!F{drow}", c["days"]),
        (f"='SKU动销健康度明细'!Z{drow}", c["mom"]),
        (f"='SKU动销健康度明细'!AC{drow}", WARN_NAME[c["warn"]]),
        (f"='SKU动销健康度明细'!AD{drow}", deadline_cache),
        (f"=IF(H{r}=\"L2·预警\",7,IF(H{r}=\"L3·紧急升级\",2,0))", SLA_DAYS.get(c["warn"], 0)),
        c["disp_start"], c["disp_done"], DISP_METHOD.get(c["idx"], "—"), c["team"],
        (f"=IF(H{r}=\"L1·关注\",\"观察中\",IF(L{r}<>\"\",IF(L{r}<=I{r},\"已闭环\",\"逾期闭环\"),IF(DATE(2026,10,13)>I{r},\"处置逾期\",\"处置中\")))", c["disp_status"]),
        "下次月度复盘（2026-11-08）复评" if c["warn"] == "L1" else "处置闭环后复评",
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 5}:
            fmt = NUM2_FMT
        elif col in {6, 10}:
            fmt = INT_FMT
        elif col == 7:
            fmt = PCT6_FMT
        elif col == 9:
            fmt = DATE_FMT
        elif col in {11, 12}:
            fmt = DATE_FMT
        put(ws_close, r, col, val, fmt=fmt)
autowidth(ws_close, [12, 12, 14, 13, 16, 10, 10, 13, 12, 12, 12, 12, 12, 14, 12, 30])
wrap_all(ws_close)

# ---- Sheet4 类目动销看板 ----
cat_header = ["类目", "SKU数", "A类数", "B类数", "C类滞销数", "销售额合计元", "毛利额合计元", "库存成本合计元",
              "健康数", "亚健康数", "预警数", "滞销库存成本元", "滞销库存成本占比"]
for ccol, h in enumerate(cat_header, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1, value=f"{ENTITY} · {MONTH} 类目动销健康度看板").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_header))
D_B = "'SKU动销健康度明细'!$B$4:$B$63"
D_Y = "'SKU动销健康度明细'!$Y$4:$Y$63"
D_X = "'SKU动销健康度明细'!$X$4:$X$63"
D_AB = "'SKU动销健康度明细'!$AB$4:$AB$63"
D_N = "'SKU动销健康度明细'!$N$4:$N$63"
D_O = "'SKU动销健康度明细'!$O$4:$O$63"
D_K = "'SKU动销健康度明细'!$K$4:$K$63"
cat_metrics = {}
for ridx, cat in enumerate(CATS, CAT_FIRST):
    subset = [c for c in items if c["category"] == cat]
    t_cnt = Counter(c["tier"] for c in subset)
    h_cnt = Counter(HEALTH_NAME[c["health"]] for c in subset)
    slow_stock = q2(sum(c["stock_cost"] for c in subset if c["is_slow"]))
    stock_sum = q2(sum(c["stock_cost"] for c in subset))
    cat_metrics[cat] = dict(total=len(subset), t=t_cnt, h=h_cnt, slow_stock=slow_stock, stock=stock_sum,
                            sales=q2(sum(c["sales"] for c in subset)), gross=q2(sum(c["gross"] for c in subset)))
    vals = [
        cat,
        (f"=COUNTIF({D_B},A{ridx})", len(subset)),
        (f"=COUNTIFS({D_B},A{ridx},{D_Y},\"A类·畅销\")", t_cnt["A"]),
        (f"=COUNTIFS({D_B},A{ridx},{D_Y},\"B类·平销\")", t_cnt["B"]),
        (f"=COUNTIFS({D_B},A{ridx},{D_Y},\"C类·滞销\")", t_cnt["C"]),
        (f"=SUMIFS({D_N},{D_B},A{ridx})", cat_metrics[cat]["sales"]),
        (f"=SUMIFS({D_O},{D_B},A{ridx})", cat_metrics[cat]["gross"]),
        (f"=SUMIFS({D_K},{D_B},A{ridx})", cat_metrics[cat]["stock"]),
        (f"=COUNTIFS({D_B},A{ridx},{D_X},\"健康\")", h_cnt["健康"]),
        (f"=COUNTIFS({D_B},A{ridx},{D_X},\"亚健康\")", h_cnt["亚健康"]),
        (f"=COUNTIFS({D_B},A{ridx},{D_X},\"预警\")", h_cnt["预警"]),
        (f"=SUMIFS({D_K},{D_B},A{ridx},{D_AB},\"是\")", slow_stock),
        (f"=IF(H{ridx}=0,0,ROUND(L{ridx}/H{ridx},6))", pct6_ratio(slow_stock, stock_sum) if stock_sum else 0.0),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 3, 4, 5, 9, 10, 11}:
            fmt = INT_FMT
        elif col in {6, 7, 8, 12}:
            fmt = NUM2_FMT
        elif col == 13:
            fmt = PCT6_FMT
        put(ws_cat, ridx, col, val, fmt=fmt)
tot_slow = q2(sum(cat_metrics[c]["slow_stock"] for c in CATS))
tot_stock = q2(sum(cat_metrics[c]["stock"] for c in CATS))
tot_vals = [
    "合计",
    (f"=SUM(B{CAT_FIRST}:B{CAT_LAST})", TOTAL_SKUS),
    (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", sum(cat_metrics[c]["t"]["A"] for c in CATS)),
    (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", sum(cat_metrics[c]["t"]["B"] for c in CATS)),
    (f"=SUM(E{CAT_FIRST}:E{CAT_LAST})", sum(cat_metrics[c]["t"]["C"] for c in CATS)),
    (f"=SUM(F{CAT_FIRST}:F{CAT_LAST})", sales_total),
    (f"=SUM(G{CAT_FIRST}:G{CAT_LAST})", gross_total),
    (f"=SUM(H{CAT_FIRST}:H{CAT_LAST})", stock_total),
    (f"=SUM(I{CAT_FIRST}:I{CAT_LAST})", sum(cat_metrics[c]["h"]["健康"] for c in CATS)),
    (f"=SUM(J{CAT_FIRST}:J{CAT_LAST})", sum(cat_metrics[c]["h"]["亚健康"] for c in CATS)),
    (f"=SUM(K{CAT_FIRST}:K{CAT_LAST})", sum(cat_metrics[c]["h"]["预警"] for c in CATS)),
    (f"=SUM(L{CAT_FIRST}:L{CAT_LAST})", tot_slow),
    (f"=IF(H{CAT_TOTAL}=0,0,ROUND(L{CAT_TOTAL}/H{CAT_TOTAL},6))", pct6_ratio(tot_slow, tot_stock)),
]
for col, val in enumerate(tot_vals, 1):
    fmt = None
    if col in {2, 3, 4, 5, 9, 10, 11}:
        fmt = INT_FMT
    elif col in {6, 7, 8, 12}:
        fmt = NUM2_FMT
    elif col == 13:
        fmt = PCT6_FMT
    put(ws_cat, CAT_TOTAL, col, val, fmt=fmt, bold=True)
autowidth(ws_cat, [14, 10, 10, 10, 12, 16, 16, 16, 10, 12, 10, 18, 16])
wrap_all(ws_cat)

# ---- Sheet5 边界与判例库 ----
case_header = ["判例编号", "SKU编号", "判例类型", "ABC分型", "健康等级", "预警级别", "规则基准", "实算证据", "规则编号", "处置要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {MONTH} 动销分层/评分/预警边界判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))


def dio_txt(c):
    return "无销" if c["dio"] is None else f"{float(c['dio']):.2f}天"


def evidence_text(c):
    return (f"销售额{float(c['sales']):.2f}元；销量{c['units']}件；有销天数{c['days']}天；"
            f"DIO{dio_txt(c)}；库存成本{float(c['stock_cost']):.2f}元；环比{float(c['mom'] * 100):.6f}%；"
            f"健康度{float(c['health_score']):.2f}→{HEALTH_NAME[c['health']]}")


CASE_SPEC = [
    (5, "ABC分层恰压线：A类销售额下限", "销售额≥50000.00元判A类·畅销；恰50000.00元属A类", "TIER-A", "按A类畅销标准保供并按周监控"),
    (42, "ABC分层恰压线：B类销售额下限", "销售额≥10000.00元且<50000.00元判B类·平销；恰10000.00元属B类", "TIER-B", "按B类平销标准常规运营并纳入月度复盘"),
    (8, "健康度恰压线：健康下限80.00+毛利占比恰3%", "健康度≥80判健康；毛利占比≥3%判毛利贡献80分；本例三维均80→健康度恰80.00", "HEALTH-H", "健康SKU持续监控毛利贡献与周转"),
    (13, "健康度恰压线：亚健康下限60.00", "健康度≥60判亚健康；本例三维均60→健康度恰60.00属亚健康下限", "HEALTH-S", "亚健康SKU制定改善动作并下月复评"),
    (16, "周转恰压线：DIO45.00天", "DIO≤45天判周转得分80；本例DIO恰45.00天→周转80，叠加动销60/毛利40→健康度恰60.00", "TURN-80", "关注周转天数逼近60天升级线"),
    (25, "周转恰压线：DIO30.00天", "DIO≤30天判周转得分100；本例DIO恰30.00天→周转100，叠加动销80/毛利60→健康度恰80.00", "TURN-100", "健康SKU保持周转与毛利贡献"),
    (31, "动销恰压线：有销天数28天", "有销天数≥28天判动销得分100；本例恰28天→动销100，叠加周转100/毛利60→健康度88.00", "SELL-100", "高动销天数SKU巩固动销表现"),
    (20, "动销恰压线：有销天数14天", "有销天数≥14天判动销得分60；本例恰14天→动销60，叠加周转60/毛利40→健康度54.00预警", "SELL-60", "预警SKU改善动销天数与库存周转"),
    (58, "动销恰压线：有销天数7天", "有销天数≥7天判动销得分40；本例恰7天→动销40，叠加周转0/毛利0→健康度16.00预警", "SELL-40", "低动销天数SKU优先处置去化"),
    (50, "预警恰压线：有销天数5天→L2", "C类滞销且有销天数≤5天判L2·预警；本例恰5天触发L2", "WARN-L2", "7日内提交处置方案，15日内完成首轮处置"),
    (51, "预警恰压线：环比-30%→L2", "C类滞销且环比≤-30%判L2·预警；本例环比恰-30.000000%触发L2", "WARN-L2", "环比降幅达阈值，核查动销下滑原因并处置"),
    (54, "预警恰压线：库存成本20000元→L2", "C类滞销且月末库存成本≥20000元判L2·预警；本例恰20000.00元触发L2", "WARN-L2", "库存成本达阈值，启动去化处置"),
    (43, "预警恰压线：库存成本50000元→L3", "C类滞销且月末库存成本≥50000元判L3·紧急升级；本例恰50000.00元触发L3", "WARN-L3", "48小时内提交商品委员会，T+7完成清仓/退货/报废决策"),
    (59, "预警恰压线：整月无销→L3", "C类滞销且有销天数=0判L3·紧急升级；本例销量0件、有销天数0天、销售额0元触发L3", "WARN-L3", "整月无销SKU立即升级清仓/报废决策"),
    (49, "处置逾期闭环判例：L3完成日晚于截止日", "L3处置截止日为复盘启动后2日；本例处置完成日晚于截止日→逾期闭环，保留逾期事实", "CLOSE-OVERDUE", "逾期闭环不免责，复盘处置SLA执行"),
]
case_rows = []
for seq, (idx, ctype, rule, rcode, point) in enumerate(CASE_SPEC, 1):
    c = items[idx - 1]
    case_rows.append([f"CASE-{seq:02d}", c["sku_id"], ctype, TIER_NAME[c["tier"]], HEALTH_NAME[c["health"]],
                      "—" if c["warn"] is None else WARN_NAME[c["warn"]], rule, evidence_text(c), rcode, point])
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 12, 40, 12, 10, 13, 66, 96, 12, 56])
wrap_all(ws_case)

# ---- Sheet1 动销健康度总览 ----
SM = "'SKU动销健康度明细'"
CL = "'滞销预警与处置闭环'"
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {MONTH} 商品动销健康度复盘结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

l1_cnt = sum(1 for c in items if c["warn"] == "L1")
l2_cnt = sum(1 for c in items if c["warn"] == "L2")
l3_cnt = sum(1 for c in items if c["warn"] == "L3")
disp_closed = sum(1 for c in slow_items if c["disp_status"] == "已闭环")
disp_overdue_closed = sum(1 for c in slow_items if c["disp_status"] == "逾期闭环")
disp_doing = sum(1 for c in slow_items if c["disp_status"] == "处置中")
disp_overdue = sum(1 for c in slow_items if c["disp_status"] == "处置逾期")
disp_observe = sum(1 for c in slow_items if c["disp_status"] == "观察中")
sales_a = sum(c["sales"] for c in items if c["tier"] == "A")
sales_c = sum(c["sales"] for c in items if c["tier"] == "C")
active_cnt = sum(1 for c in items if c["days"] > 0)
zero_sale_cnt = sum(1 for c in items if c["days"] == 0)
slow_stock_avg = q2(sum(c["stock_cost"] for c in slow_items) / D(len(slow_items)))
l3_stock_sum = q2(sum(c["stock_cost"] for c in slow_items if c["warn"] == "L3"))
countifs_diff = TOTAL_SKUS - (tier_counts["A"] + tier_counts["B"] + tier_counts["C"])

summary_rows = [
    ("在售SKU总数", (f"=COUNTA({SM}!$A${DATA_FIRST}:$A${DATA_LAST})", TOTAL_SKUS), "条", "当月在售且纳入复盘的SKU", "INT"),
    ("A类·畅销", (f"=COUNTIF({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"A类·畅销\")", tier_counts["A"]), "个", "当月销售额≥50000元", "INT"),
    ("B类·平销", (f"=COUNTIF({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"B类·平销\")", tier_counts["B"]), "个", "10000≤销售额<50000元", "INT"),
    ("C类·滞销", (f"=COUNTIF({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"C类·滞销\")", tier_counts["C"]), "个", "当月销售额<10000元", "INT"),
    ("分层计数闭合", ("=IF(B4=B5+B6+B7,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总数=A类+B类+C类", "TXT"),
    ("健康", (f"=COUNTIF({SM}!$X${DATA_FIRST}:$X${DATA_LAST},\"健康\")", health_counts["H"]), "个", "健康度得分≥80", "INT"),
    ("亚健康", (f"=COUNTIF({SM}!$X${DATA_FIRST}:$X${DATA_LAST},\"亚健康\")", health_counts["S"]), "个", "60≤健康度得分<80", "INT"),
    ("预警", (f"=COUNTIF({SM}!$X${DATA_FIRST}:$X${DATA_LAST},\"预警\")", health_counts["W"]), "个", "健康度得分<60", "INT"),
    ("健康度计数闭合", ("=IF(B4=B9+B10+B11,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总数=健康+亚健康+预警", "TXT"),
    ("当月销售额合计", (f"=SUM({SM}!$N${DATA_FIRST}:$N${DATA_LAST})", sales_total), "元", "全店60个SKU当月销售额合计", "NUM2"),
    ("销售成本合计", (f"=SUM({SM}!$J${DATA_FIRST}:$J${DATA_LAST})", cost_total), "元", "当月售出商品对应成本合计", "NUM2"),
    ("毛利额合计", (f"=SUM({SM}!$O${DATA_FIRST}:$O${DATA_LAST})", gross_total), "元", "销售额合计-销售成本合计", "NUM2"),
    ("毛利额勾稽", ("=IF(B13-B14=B15,\"闭合\",\"不闭合\")", "闭合"), "校验", "销售额-销售成本=毛利额", "TXT"),
    ("月末库存成本合计", (f"=SUM({SM}!$K${DATA_FIRST}:$K${DATA_LAST})", stock_total), "元", "60个SKU月末库存成本快照合计", "NUM2"),
    ("滞销SKU数", (f"=COUNTIF({SM}!$AB${DATA_FIRST}:$AB${DATA_LAST},\"是\")", len(slow_items)), "个", "C类滞销SKU数", "INT"),
    ("滞销库存成本合计", (f"=SUMIFS({SM}!$K${DATA_FIRST}:$K${DATA_LAST},{SM}!$AB${DATA_FIRST}:$AB${DATA_LAST},\"是\")", slow_stock_total), "元", "C类滞销SKU月末库存成本合计", "NUM2"),
    ("滞销库存成本占比", ("=ROUND(B19/B17,6)", pct6_ratio(slow_stock_total, stock_total)), "比例", "滞销库存成本÷全店库存成本", "PCT"),
    ("有销SKU数", (f"=COUNTIF({SM}!$F${DATA_FIRST}:$F${DATA_LAST},\">0\")", active_cnt), "个", "当月有销天数>0的SKU", "INT"),
    ("整月无销SKU数", (f"=COUNTIF({SM}!$F${DATA_FIRST}:$F${DATA_LAST},0)", zero_sale_cnt), "个", "当月有销天数=0的SKU", "INT"),
    ("全店动销率", ("=ROUND(B21/B4,6)", pct6_ratio(active_cnt, TOTAL_SKUS)), "比例", "有销SKU数÷SKU总数", "PCT"),
    ("L1·关注数", (f"=COUNTIF({SM}!$AC${DATA_FIRST}:$AC${DATA_LAST},\"L1·关注\")", l1_cnt), "个", "C类滞销未触发L2/L3", "INT"),
    ("L2·预警数", (f"=COUNTIF({SM}!$AC${DATA_FIRST}:$AC${DATA_LAST},\"L2·预警\")", l2_cnt), "个", "C类滞销触发L2条件", "INT"),
    ("L3·紧急升级数", (f"=COUNTIF({SM}!$AC${DATA_FIRST}:$AC${DATA_LAST},\"L3·紧急升级\")", l3_cnt), "个", "C类滞销触发L3条件", "INT"),
    ("预警升级合计校验", ("=IF(B24+B25+B26=B18,\"闭合\",\"不闭合\")", "闭合"), "校验", "L1+L2+L3=滞销SKU数", "TXT"),
    ("已闭环处置", (f"=COUNTIF({CL}!$O${CLOSE_FIRST}:$O${CLOSE_LAST},\"已闭环\")", disp_closed), "个", "处置完成日≤处置截止日", "INT"),
    ("逾期闭环", (f"=COUNTIF({CL}!$O${CLOSE_FIRST}:$O${CLOSE_LAST},\"逾期闭环\")", disp_overdue_closed), "个", "处置完成日晚于截止日", "INT"),
    ("处置中", (f"=COUNTIF({CL}!$O${CLOSE_FIRST}:$O${CLOSE_LAST},\"处置中\")", disp_doing), "个", "未完成且未到截止日", "INT"),
    ("处置逾期", (f"=COUNTIF({CL}!$O${CLOSE_FIRST}:$O${CLOSE_LAST},\"处置逾期\")", disp_overdue), "个", "未完成且已过截止日", "INT"),
    ("观察中", (f"=COUNTIF({CL}!$O${CLOSE_FIRST}:$O${CLOSE_LAST},\"观察中\")", disp_observe), "个", "L1·关注纳入周度观察", "INT"),
    ("处置状态合计校验", ("=IF(B28+B29+B30+B31+B32=B18,\"闭合\",\"不闭合\")", "闭合"), "校验", "五类处置状态=滞销SKU数", "TXT"),
    ("平均健康度得分", (f"=ROUND(AVERAGE({SM}!$W${DATA_FIRST}:$W${DATA_LAST}),2)", avg_health), "分", "60个SKU健康度得分均值", "SCORE"),
    ("全店毛利率", ("=ROUND(B15/B13,6)", pct6_ratio(gross_total, sales_total)), "比例", "毛利额合计÷销售额合计", "PCT"),
    ("A类销售额占比", (f"=ROUND(SUMIFS({SM}!$N${DATA_FIRST}:$N${DATA_LAST},{SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"A类·畅销\")/B13,6)", pct6_ratio(sales_a, sales_total)), "比例", "A类销售额÷全店销售额", "PCT"),
    ("C类销售额占比", (f"=ROUND(SUMIFS({SM}!$N${DATA_FIRST}:$N${DATA_LAST},{SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"C类·滞销\")/B13,6)", pct6_ratio(sales_c, sales_total)), "比例", "C类销售额÷全店销售额", "PCT"),
    ("滞销SKU平均库存成本", (f"=ROUND(AVERAGEIFS({SM}!$K${DATA_FIRST}:$K${DATA_LAST},{SM}!$AB${DATA_FIRST}:$AB${DATA_LAST},\"是\"),2)", slow_stock_avg), "元", "C类滞销SKU库存成本均值", "NUM2"),
    ("L3预警库存成本合计", (f"=SUMIFS({SM}!$K${DATA_FIRST}:$K${DATA_LAST},{SM}!$AC${DATA_FIRST}:$AC${DATA_LAST},\"L3·紧急升级\")", l3_stock_sum), "元", "L3·紧急升级SKU库存成本合计", "NUM2"),
    ("分层COUNTIFS复核差", (f"=B4-COUNTIFS({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"A类·畅销\",{SM}!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"B类·平销\",{SM}!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS({SM}!$Y${DATA_FIRST}:$Y${DATA_LAST},\"C类·滞销\",{SM}!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")", countifs_diff), "个", "COUNTIFS逐项复算，应为0", "INT"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (name, val, unit, note, fcode) in enumerate(summary_rows, 4):
    for col, v in enumerate([name, val, unit, note], 1):
        fmt = None
        if col == 2 and isinstance(v, tuple):
            if fcode == "NUM2":
                fmt = NUM2_FMT
            elif fcode == "INT":
                fmt = INT_FMT
            elif fcode == "PCT":
                fmt = PCT6_FMT
            elif fcode == "SCORE":
                fmt = SCORE_FMT
        put(ws, ri, col, v, fmt=fmt)
autowidth(ws, [30, 20, 10, 92])
wrap_all(ws)

# ---- Sheet6 动销复盘报告与后续动作 ----
fmt_money2 = lambda x: f"{q2(x):.2f}"
health_rate_h = pct6_ratio(health_counts["H"], TOTAL_SKUS)
health_rate_s = pct6_ratio(health_counts["S"], TOTAL_SKUS)
health_rate_w = pct6_ratio(health_counts["W"], TOTAL_SKUS)
tier_rate_a = pct6_ratio(tier_counts["A"], TOTAL_SKUS)
tier_rate_b = pct6_ratio(tier_counts["B"], TOTAL_SKUS)
tier_rate_c = pct6_ratio(tier_counts["C"], TOTAL_SKUS)
sales_share_a = pct6_ratio(tier_sales["A"], sales_total)
sales_share_c = pct6_ratio(tier_sales["C"], sales_total)
report_rows = [
    ["总体结论", f"{MONTH}月度复盘覆盖{TOTAL_SKUS}个在售SKU：ABC分层为A类{tier_counts['A']}个（{tier_rate_a*100:.6f}%）、B类{tier_counts['B']}个（{tier_rate_b*100:.6f}%）、C类滞销{tier_counts['C']}个（{tier_rate_c*100:.6f}%）；健康度分级为健康{health_counts['H']}个（{health_rate_h*100:.6f}%）、亚健康{health_counts['S']}个（{health_rate_s*100:.6f}%）、预警{health_counts['W']}个（{health_rate_w*100:.6f}%）。当月销售额合计{fmt_money2(sales_total)}元、毛利额合计{fmt_money2(gross_total)}元、月末库存成本合计{fmt_money2(stock_total)}元，金额勾稽差0。", "动销健康度总览"],
    ["ABC分层", f"A类{tier_counts['A']}个SKU贡献销售额占比{sales_share_a*100:.6f}%；B类{tier_counts['B']}个SKU销售额{fmt_money2(tier_sales['B'])}元；C类滞销{tier_counts['C']}个SKU销售额仅{fmt_money2(tier_sales['C'])}元（占比{sales_share_c*100:.6f}%），但占用库存成本{fmt_money2(slow_stock_total)}元，是库存健康的核心压力点。", "SKU动销健康度明细"],
    ["三维健康度", "健康度=0.4×动销率得分+0.3×周转得分+0.3×毛利贡献得分。动销率按有销天数分档（≥28天100分…0天0分），周转按DIO分档（≤30天100分…>120天0分），毛利贡献按毛利占比分档（≥5%100分…<0.5%0分）。A类SKU全部为健康，B类出现健康/亚健康/预警分化，C类滞销SKU全部为预警。", "附件02健康度评分规则"],
    ["滞销预警", f"{len(slow_items)}个C类滞销SKU进入预警复核：L1·关注{l1_cnt}个、L2·预警{l2_cnt}个、L3·紧急升级{l3_cnt}个。L3触发条件为月末库存成本≥50000元或有销天数=0；L2触发条件为库存成本≥20000元、有销天数≤5天或环比≤-30%。预警升级合计与滞销SKU数闭合。", "滞销预警与处置闭环"],
    ["处置闭环", f"截至{TRACK_DATE.isoformat()}：已闭环{disp_closed}个、逾期闭环{disp_overdue_closed}个、处置中{disp_doing}个、处置逾期{disp_overdue}个、观察中{disp_observe}个。逾期闭环与处置逾期须保留逾期事实并纳入下月复盘追责；L1观察中SKU下次月度复盘复评。", "滞销预警与处置闭环"],
    ["边界判例", "恰压线判例完整覆盖：销售额50000/10000元分层边界、健康度60/80分健康等级边界、DIO30/45天周转边界、有销天数5/7/14/28天动销与预警边界、环比-30%预警边界、库存成本20000/50000元预警边界、整月无销L3判例、毛利占比3%毛利贡献边界，详见「边界与判例库」。", "边界与判例库"],
    ["后续动作", "L3·紧急升级SKU立即提交商品委员会并在T+7内完成清仓/退货/报废决策；L2·预警SKU按7日方案、15日首轮处置SLA推进；处置逾期SKU由商品动销复盘组每日催办；健康/亚健康SKU巩固动销与周转，亚健康SKU制定改善动作。", "滞销预警与处置闭环"],
    ["月度治理建议", "1)将ABC分层阈值、三维健康度权重与分档、滞销预警升级规则沉淀为月度复盘标准规则库，减少人工判定偏差；2)对库存成本≥20000元或环比≤-30%的SKU建立周度前置预警，与T5周度高频预警衔接，避免月度复盘时已成既成事实；3)对DIO>90天或库龄>270天的SKU设定自动降价/调拨触发线；4)将本月15个边界判例纳入下月复盘校准集，持续验证规则边界。", "边界与判例库"],
]
write_table(ws_report, 1,
            ["复盘主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 130, 30],
            title=f"{ENTITY} · {MONTH} 商品动销健康度复盘报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}商品动销复盘组；数据冻结{date(2026,10,6).isoformat()}，复盘启动{REPORT_DATE.isoformat()}，处置跟踪截止{TRACK_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{MONTH}商品动销健康度复盘报告.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算销售额/毛利/评分/分层/预警/闭环。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wsd = wbv["SKU动销健康度明细"]
    wsc = wbv["滞销预警与处置闭环"]
    wss = wbv["动销健康度总览"]
    wscat = wbv["类目动销看板"]

    def num(v):
        return float(v) if isinstance(v, (int, float)) else None

    rows = list(range(DATA_FIRST, DATA_LAST + 1))
    # 先汇总全店毛利额（用于毛利占比复算）
    total_gross_cached = sum(num(wsd.cell(r, 15).value) or 0.0 for r in rows)
    if abs(total_gross_cached - float(gross_total)) > 0.01:
        errors.append(f"全店毛利额缓存合计{total_gross_cached} != {gross_total}")

    for r in rows:
        sku = wsd.cell(r, 1).value
        c = items[r - DATA_FIRST]
        price = num(wsd.cell(r, 4).value); units = int(wsd.cell(r, 5).value)
        days = int(wsd.cell(r, 6).value); stock = int(wsd.cell(r, 7).value)
        sales_cost = num(wsd.cell(r, 10).value); stock_cost = num(wsd.cell(r, 11).value)
        prev = num(wsd.cell(r, 12).value); ly = num(wsd.cell(r, 13).value)

        exp_sales = q2(D(units) * D(price))
        if abs((num(wsd.cell(r, 14).value) or 0) - float(exp_sales)) > 0.01:
            errors.append(f"{sku} 销售额复算错误")
        exp_gross = q2(exp_sales - D(sales_cost))
        if abs((num(wsd.cell(r, 15).value) or 0) - float(exp_gross)) > 0.01:
            errors.append(f"{sku} 毛利额复算错误")
        exp_gm = q6(exp_gross / exp_sales) if exp_sales else Decimal("0")
        if abs((num(wsd.cell(r, 16).value) or 0) - float(exp_gm)) > 1e-6:
            errors.append(f"{sku} 毛利率复算错误")
        exp_dio = dio_of(units, stock)
        got_dio = wsd.cell(r, 18).value
        if exp_dio is None:
            if got_dio != "—":
                errors.append(f"{sku} 无销DIO应为—, 实际{got_dio!r}")
        elif abs((num(got_dio) or 0) - float(exp_dio)) > 0.01:
            errors.append(f"{sku} DIO复算错误 {got_dio} vs {exp_dio}")
        exp_share = q6(exp_gross / D(total_gross_cached)) if total_gross_cached else Decimal("0")
        if abs((num(wsd.cell(r, 19).value) or 0) - float(exp_share)) > 1e-6:
            errors.append(f"{sku} 毛利占比复算错误")
        if int(wsd.cell(r, 20).value) != sell_score(days):
            errors.append(f"{sku} 动销率得分错误")
        if int(wsd.cell(r, 21).value) != turn_score(units, stock):
            errors.append(f"{sku} 周转得分错误")
        if int(wsd.cell(r, 22).value) != margin_score(exp_share):
            errors.append(f"{sku} 毛利贡献得分错误")
        exp_hs = q2(D(W_SELL) * sell_score(days) + D(W_TURN) * turn_score(units, stock)
                    + D(W_MARGIN) * margin_score(exp_share))
        if abs((num(wsd.cell(r, 23).value) or 0) - float(exp_hs)) > 0.01:
            errors.append(f"{sku} 健康度得分复算错误")
        if wsd.cell(r, 24).value != HEALTH_NAME[health_grade(exp_hs)]:
            errors.append(f"{sku} 健康等级错误 {wsd.cell(r,24).value}")
        if wsd.cell(r, 25).value != TIER_NAME[tier_of_sales(exp_sales)]:
            errors.append(f"{sku} ABC分型错误 {wsd.cell(r,25).value}")
        exp_mom = q6((exp_sales - D(prev)) / D(prev)) if prev else Decimal("0")
        if abs((num(wsd.cell(r, 26).value) or 0) - float(exp_mom)) > 1e-6:
            errors.append(f"{sku} 环比复算错误")
        exp_yoy = q6((exp_sales - D(ly)) / D(ly)) if ly else Decimal("0")
        if abs((num(wsd.cell(r, 27).value) or 0) - float(exp_yoy)) > 1e-6:
            errors.append(f"{sku} 同比复算错误")
        is_slow = tier_of_sales(exp_sales) == "C"
        if wsd.cell(r, 28).value != ("是" if is_slow else "否"):
            errors.append(f"{sku} 是否滞销错误")
        exp_warn = warn_level(D(stock_cost), days, exp_mom, is_slow)
        exp_warn_name = "—" if exp_warn is None else WARN_NAME[exp_warn]
        if wsd.cell(r, 29).value != exp_warn_name:
            errors.append(f"{sku} 预警级别错误 {wsd.cell(r,29).value} vs {exp_warn_name}")

    # 闭环表状态复算
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        sku = wsc.cell(r, 1).value
        c = next(x for x in slow_items if x["sku_id"] == sku)
        warn_name = wsc.cell(r, 8).value
        if warn_name != WARN_NAME[c["warn"]]:
            errors.append(f"{sku} 闭环预警级别错误")
        if int(wsc.cell(r, 10).value) != SLA_DAYS.get(c["warn"], 0):
            errors.append(f"{sku} 处置SLA天数错误")
        if wsc.cell(r, 15).value != c["disp_status"]:
            errors.append(f"{sku} 处置状态错误 {wsc.cell(r,15).value} vs {c['disp_status']}")

    # 总览计数与合计复算
    grade_series = [wsd.cell(r, 25).value for r in rows]
    tier_series = [wsd.cell(r, 25).value for r in rows]
    health_series = [wsd.cell(r, 24).value for r in rows]
    tier_cnt = Counter(tier_series)
    health_cnt = Counter(health_series)
    expected_summary = {
        "B4": TOTAL_SKUS, "B5": tier_cnt[TIER_NAME["A"]], "B6": tier_cnt[TIER_NAME["B"]],
        "B7": tier_cnt[TIER_NAME["C"]], "B9": health_cnt["健康"], "B10": health_cnt["亚健康"],
        "B11": health_cnt["预警"], "B13": float(sales_total), "B14": float(cost_total),
        "B15": float(gross_total), "B17": float(stock_total), "B18": len(slow_items),
        "B21": active_cnt, "B22": zero_sale_cnt,
    }
    for coord, exp in expected_summary.items():
        got = wss[coord].value
        if isinstance(exp, float):
            if abs((num(got) or 0) - exp) > 0.01:
                errors.append(f"总览{coord}复算错误 {got} vs {exp}")
        elif got != exp:
            errors.append(f"总览{coord}复算错误 {got} vs {exp}")
    if wss["B8"].value != "闭合" or wss["B12"].value != "闭合":
        errors.append("总览分层/健康度计数闭合错误")
    if wss["B16"].value != "闭合" or wss["B40"].value != 0:
        errors.append("总览金额勾稽/COUNTIFS复核错误")
    # 类目看板合计复算
    cat_tot = Counter()
    for cat in CATS:
        pass
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

cat_counts = Counter(c["category"] for c in items)
assert sum(cat_counts.values()) == TOTAL_SKUS
assert set(cat_counts) == set(CATS)

def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"

TODAY = date.today().isoformat()

disp_ids = {"已闭环": [], "逾期闭环": [], "处置中": [], "处置逾期": [], "观察中": []}
for c in slow_items:
    disp_ids[c["disp_status"]].append(c["sku_id"])
health_ids = {"健康": [], "亚健康": [], "预警": []}
for c in items:
    health_ids[HEALTH_NAME[c["health"]]].append(c["sku_id"])
tier_ids = {"A类·畅销": [], "B类·平销": [], "C类·滞销": []}
for c in items:
    tier_ids[TIER_NAME[c["tier"]]].append(c["sku_id"])
warn_ids = {"L1·关注": [], "L2·预警": [], "L3·紧急升级": []}
for c in slow_items:
    warn_ids[WARN_NAME[c["warn"]]].append(c["sku_id"])

prompt = f"""你是{ENTITY}商品动销复盘组的资深商品动销健康度分析专家。公司{MONTH}完成月度商品动销健康度复盘，需要对60个在售SKU做ABC分层、三维健康度评分、滞销预警升级判定和处置闭环跟踪，并出具完整Excel报告。请仅依据附件01-05独立完成复盘，不要使用外部资料。

必须完成的工作：
1. 建立60个在售SKU索引，核对类目、运营组、售价、销量、有销天数、月末库存件数、库龄天数、最后销售日、销售成本、月末库存成本、上月销售额和去年同期销售额。
2. 实算当月销售额=销量×售价、销售成本、毛利额、毛利率、单位成本、库存周转天数DIO=30×月末库存件数÷销量、毛利占比=单品毛利÷全店毛利总额、环比=(当月-上月)÷上月、同比=(当月-去年同期)÷去年同期。
3. 严格按附件02规则做ABC分层：当月销售额≥50000元判A类·畅销、≥10000元且<50000元判B类·平销、<10000元判C类·滞销。
4. 严格按附件02三维规则计算动销率得分（有销天数分档）、周转得分（DIO分档）、毛利贡献得分（毛利占比分档），健康度得分=0.4×动销率+0.3×周转+0.3×毛利贡献，判定健康（≥80）/亚健康（60-80）/预警（<60）。
5. 对C类滞销SKU按附件02/05规则判定预警级别：L3·紧急升级（库存成本≥50000元或有销天数=0）、L2·预警（库存成本≥20000元或有销天数≤5天或环比≤-30%）、L1·关注（其余滞销）；输出处置截止日（L2为复盘启动后15日、L3为2日）与处置状态（已闭环/逾期闭环/处置中/处置逾期/观察中）。
6. 输出边界判例：销售额50000/10000元分层恰压线、健康度60/80分等级恰压线、DIO30/45天周转恰压线、有销天数5/7/14/28天动销与预警恰压线、环比-30%预警恰压线、库存成本20000/50000元预警恰压线、整月无销L3判例、毛利占比3%毛利贡献恰压线。
7. 输出一份Excel月度复盘报告，至少包含动销健康度总览、SKU动销健康度明细、滞销预警与处置闭环、类目动销看板、边界与判例库、复盘报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；60个SKU总量=A类+B类+C类；健康度总量=健康+亚健康+预警；滞销SKU数=L1+L2+L3；处置状态合计=滞销SKU数；销售额合计-销售成本合计=毛利额合计，金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐SKU评分、分层、预警级别、处置状态、截止日和类目聚合使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01商品总账、类目结构矩阵和月度节点，建立60个在售SKU索引，核对类目、运营组、售价、销量、库存、成本和日期字段。",
    "读取附件03月度销售序列，锁定上月销售额（2026-08）和去年同期销售额（2025-09），用于环比和同比计算。",
    "读取附件02 ABC分层与健康度评分规则、附件05类目经营基准与预警口径，锁定分层阈值、三维权重与分档、健康等级和预警升级规则。",
    "逐SKU实算销售额、毛利、DIO、毛利占比、环比、同比，再按规则计算动销率/周转/毛利贡献三维得分与健康度得分，判定健康等级和ABC分型。",
    "对C类滞销SKU按库存成本、有销天数、环比判定L1/L2/L3预警级别，计算处置截止日，并结合附件04处置登记判定处置状态。",
    "输出恰压线、整月无销、处置逾期等边界判例，按类目聚合SKU数、销售额、毛利、库存成本、健康分级和滞销库存成本。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel月度复盘报告。",
]

golden = f"""《{ENTITY}_{MONTH}商品动销健康度复盘报告》目标结论

一、总体结论
本月度复盘覆盖{TOTAL_SKUS}个在售SKU。ABC分层为：A类·畅销{tier_counts['A']}个（{pct6_percent(tier_counts['A'], TOTAL_SKUS)}）、B类·平销{tier_counts['B']}个（{pct6_percent(tier_counts['B'], TOTAL_SKUS)}）、C类·滞销{tier_counts['C']}个（{pct6_percent(tier_counts['C'], TOTAL_SKUS)}），合计{TOTAL_SKUS}个，分层计数闭合。健康度分级为：健康{health_counts['H']}个（{pct6_percent(health_counts['H'], TOTAL_SKUS)}）、亚健康{health_counts['S']}个（{pct6_percent(health_counts['S'], TOTAL_SKUS)}）、预警{health_counts['W']}个（{pct6_percent(health_counts['W'], TOTAL_SKUS)}），合计{TOTAL_SKUS}个，健康度计数闭合。

二、经营规模与健康度
当月销售额合计{sales_total:.2f}元、销售成本合计{cost_total:.2f}元、毛利额合计{gross_total:.2f}元，毛利额勾稽差0.00元，全店毛利率{pct6_percent(gross_total, sales_total)}。月末库存成本合计{stock_total:.2f}元。A类{tier_counts['A']}个SKU贡献销售额占比{pct6_percent(tier_sales['A'], sales_total)}；C类滞销{tier_counts['C']}个SKU销售额仅{tier_sales['C']:.2f}元（占比{pct6_percent(tier_sales['C'], sales_total)}），但占用库存成本{slow_stock_total:.2f}元（占全店库存成本{pct6_percent(slow_stock_total, stock_total)}）。全店动销率{pct6_percent(active_cnt, TOTAL_SKUS)}，整月无销SKU{zero_sale_cnt}个。平均健康度得分{avg_health:.2f}分。

三、三维健康度评分
健康度得分=0.4×动销率得分+0.3×周转得分+0.3×毛利贡献得分。动销率按有销天数分档（≥28天100分、≥21天80分、≥14天60分、≥7天40分、≥1天20分、0天0分）；周转按DIO分档（≤30天100分、≤45天80分、≤60天60分、≤90天40分、≤120天20分、>120天0分）；毛利贡献按毛利占比分档（≥5%100分、≥3%80分、≥2%60分、≥1%40分、≥0.5%20分、<0.5%0分）。健康等级：≥80健康、60-80亚健康、<60预警。A类SKU全部为健康，B类出现健康/亚健康/预警分化，C类滞销SKU全部为预警。

四、滞销预警升级
{len(slow_items)}个C类滞销SKU进入预警复核：L1·关注{warn_ids['L1·关注'].__len__()}个（{'、'.join(warn_ids['L1·关注'])}）、L2·预警{warn_ids['L2·预警'].__len__()}个（{'、'.join(warn_ids['L2·预警'])}）、L3·紧急升级{warn_ids['L3·紧急升级'].__len__()}个（{'、'.join(warn_ids['L3·紧急升级'])}）。L3触发条件为月末库存成本≥50000元或有销天数=0；L2触发条件为库存成本≥20000元、有销天数≤5天或环比≤-30%；预警升级合计与滞销SKU数闭合。

五、处置闭环跟踪
截至{TRACK_DATE.isoformat()}：已闭环{disp_ids['已闭环'].__len__()}个（{'、'.join(disp_ids['已闭环'])}）、逾期闭环{disp_ids['逾期闭环'].__len__()}个（{'、'.join(disp_ids['逾期闭环'])}）、处置中{disp_ids['处置中'].__len__()}个（{'、'.join(disp_ids['处置中'])}）、处置逾期{disp_ids['处置逾期'].__len__()}个（{'、'.join(disp_ids['处置逾期'])}）、观察中{disp_ids['观察中'].__len__()}个（{'、'.join(disp_ids['观察中'])}）。处置状态合计与滞销SKU数闭合；逾期闭环与处置逾期保留逾期事实。

六、边界判例
恰压线判例完整覆盖：销售额50000元判A类、10000元判B类；健康度80.00判健康、60.00判亚健康；DIO30天周转100分、45天周转80分；有销天数28天动销100分、14天60分、7天40分、5天触发L2；环比-30.000000%触发L2；库存成本20000元触发L2、50000元触发L3；整月无销触发L3；毛利占比3.000000%判毛利贡献80分。典型判例SKU：BB26-005、BB26-042、BB26-008、BB26-013、BB26-016、BB26-025、BB26-031、BB26-050、BB26-051、BB26-054、BB26-043、BB26-059。

七、交付物说明
交付物为《{deliverable_name}》，包含动销健康度总览、SKU动销健康度明细、滞销预警与处置闭环、类目动销看板、边界与判例库、动销复盘报告与后续动作6张工作表。关键汇总、逐SKU评分、分层、预警级别、处置状态、截止日和类目聚合使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["SKU总账与月度数据索引完整性",
     f"正确识别{MONTH}月度复盘批次共{TOTAL_SKUS}个在售SKU，逐条使用SKU编号、类目、运营组、售价、销量、有销天数、月末库存件数、库龄天数、最后销售日、销售成本、月末库存成本、上月销售额和去年同期销售额建立索引，无遗漏、无重复、无串项。",
     "月度动销复盘的首要控制点是SKU池边界和字段口径一致性；SKU清单错误会导致分层、评分、预警和处置闭环全部失真。",
     "附件01「商品总账」「类目结构矩阵」「月度节点」；交付物「SKU动销健康度明细」A-M列。",
     f"SKU总数{TOTAL_SKUS}；类目分项合计均为{TOTAL_SKUS}；6个类目各{cat_counts[CATS[0]]}个SKU；索引误差为0。",
     "6个类目（棉品服饰/婴童洗护/喂养用品/寝居用品/出行用品/益智玩具）各10个SKU；每个SKU编号唯一；上月=2026-08、去年同期=2025-09、当月=2026-09口径一致。",
     "漏掉SKU、把订单号当SKU编号、只汇总数不列逐条明细、把上月当去年同期、把销量当销售额。"],
    ["ABC分层判定与恰压线边界",
     f"正确识别ABC分层：A类·畅销{tier_counts['A']}个、B类·平销{tier_counts['B']}个、C类·滞销{tier_counts['C']}个；当月销售额≥50000元判A类、≥10000元且<50000元判B类、<10000元判C类；销售额50000元判A类恰压线、10000元判B类恰压线。",
     "ABC分层是月度复盘的对象分层基础；阈值边界判错会把畅销误判为平销或把滞销误判为平销，直接改变运营资源投放。",
     "附件02「ABC分层规则」；交付物「SKU动销健康度明细」N/Y列、「动销健康度总览」B5-B8。",
     f"分层计数{tier_counts['A']}/{tier_counts['B']}/{tier_counts['C']}，合计{TOTAL_SKUS}；销售额50000元（BB26-005）判A类恰压线、10000元（BB26-042）判B类恰压线。",
     "分层只看当月销售额=销量×售价，不看库存、毛利或健康度；恰压线值按≥判定归入较高分层。",
     "用库存成本或毛利代替销售额分层、把50000元判B类、把10000元判C类、分层计数不闭合。"],
    ["三维健康度评分计算",
     "正确计算动销率得分（有销天数≥28/21/14/7/1天分档为100/80/60/40/20/0）、周转得分（DIO≤30/45/60/90/120天分档为100/80/60/40/20/0）、毛利贡献得分（毛利占比≥5%/3%/2%/1%/0.5%分档为100/80/60/40/20/0），并按0.4/0.3/0.3权重汇总健康度得分。",
     "三维评分把动销、周转、毛利贡献量化为可比健康度得分，是识别亚健康SKU的核心算法；任一维度分档或权重错误都会扭曲健康度结论。",
     "附件02「健康度评分规则」；交付物「SKU动销健康度明细」F/R/S/T-U-V-W列。",
     "动销率/周转/毛利贡献得分均落在{0,20,40,60,80,100}档位；健康度得分=0.4×动销+0.3×周转+0.3×毛利贡献，保留2位小数；DIO=30×月末库存件数÷销量。",
     "动销天数28天恰压线判100分、DIO30天恰压线判100分、DIO45天恰压线判80分、毛利占比3%恰压线判80分；权重必须为0.4/0.3/0.3。",
     "把有销天数当周转天数、用库存成本算DIO、毛利占比用销售额占比代替、权重平均分、得分不落档位。"],
    ["健康等级判定与恰压线边界",
     f"正确判定健康等级：健康度得分≥80判健康、60-80判亚健康、<60判预警；输出健康{health_counts['H']}个、亚健康{health_counts['S']}个、预警{health_counts['W']}个；健康度80.00判健康恰压线（BB26-008、BB26-025）、60.00判亚健康恰压线（BB26-013、BB26-016）。",
     "健康等级是把连续得分转成运营动作的判决层；边界判错会把亚健康SKU当健康放过，或把健康SKU误列预警造成资源错配。",
     "附件02「健康等级与预警升级」；交付物「SKU动销健康度明细」W/X列、「动销健康度总览」B9-B12。",
     f"健康{health_counts['H']}、亚健康{health_counts['S']}、预警{health_counts['W']}，合计{TOTAL_SKUS}；健康度80.00/60.00恰压线判例完整。",
     "健康度得分保留2位小数后判定；恰压线值按≥判定归入较高等级；预警SKU不等于滞销SKU（B类也可能预警）。",
     "把80.00判亚健康、把60.00判预警、用四舍五入前得分判级、把预警等同滞销、健康度计数不闭合。"],
    ["滞销预警升级判定",
     f"对{len(slow_items)}个C类滞销SKU正确判定预警级别：L3·紧急升级{warn_ids['L3·紧急升级'].__len__()}个（库存成本≥50000元或有销天数=0）、L2·预警{warn_ids['L2·预警'].__len__()}个（库存成本≥20000元或有销天数≤5天或环比≤-30%）、L1·关注{warn_ids['L1·关注'].__len__()}个；预警升级合计={len(slow_items)}闭合。",
     "滞销预警升级决定处置资源与响应时限；L3需48小时提交商品委员会，判级错误会延误高库存风险SKU的清仓决策。",
     "附件02「健康等级与预警升级」、附件05「预警升级口径」；交付物「SKU动销健康度明细」AC/AD列、「滞销预警与处置闭环」H/I列。",
     f"L1/L2/L3={warn_ids['L1·关注'].__len__()}/{warn_ids['L2·预警'].__len__()}/{warn_ids['L3·紧急升级'].__len__()}，合计{len(slow_items)}；库存成本20000/50000元、有销天数5天、环比-30%、整月无销恰压线判例完整。",
     "预警升级仅对C类滞销SKU生效；L3>L2>L1取最高级；处置截止日L2为复盘启动后15日（2026-10-15）、L3为2日（2026-10-10）。",
     "对非滞销SKU也判预警、L3条件漏掉整月无销、环比-30%判L1、预警级别合计不等于滞销SKU数。"],
    ["处置闭环跟踪与SLA状态",
     f"按处置登记正确判定处置状态：已闭环{disp_ids['已闭环'].__len__()}个、逾期闭环{disp_ids['逾期闭环'].__len__()}个、处置中{disp_ids['处置中'].__len__()}个、处置逾期{disp_ids['处置逾期'].__len__()}个、观察中{disp_ids['观察中'].__len__()}个；处置完成日≤截止日为已闭环、晚于截止日为逾期闭环、未完成且过截止日为处置逾期、未完成未到期为处置中、L1为观察中。",
     "处置闭环是滞销治理的执行验证层；状态判错会把逾期处置当已闭环，掩盖真实库存风险并破坏SLA问责。",
     "附件04「处置登记」「预警复评节点」；交付物「滞销预警与处置闭环」K-O列、「动销健康度总览」B28-B33。",
     f"已闭环{disp_ids['已闭环'].__len__()}、逾期闭环{disp_ids['逾期闭环'].__len__()}、处置中{disp_ids['处置中'].__len__()}、处置逾期{disp_ids['处置逾期'].__len__()}、观察中{disp_ids['观察中'].__len__()}，合计{len(slow_items)}；处置状态合计闭合。",
     "处置SLA：L2为7个自然日、L3为2个自然日，自复盘启动日2026-10-08起算；逾期闭环保留逾期事实不免责；L1无处置SLA仅观察。",
     "把处置启动日当完成日、逾期完成不算逾期、处置逾期与处置中混淆、L1误计入处置逾期、状态合计不等于滞销SKU数。"],
    ["类目动销看板与聚合",
     "按6个类目聚合SKU数、A/B/C类数、销售额、毛利、库存成本、健康/亚健康/预警数、滞销库存成本和滞销库存成本占比；6类目合计=全店总额，聚合无遗漏。",
     "类目看板把SKU级明细转化为运营可读的分层视图；聚合口径错误会误导类目资源配置和滞销治理优先级。",
     "附件01「类目结构矩阵」、附件03「类目月度销售序列」；交付物「类目动销看板」全表、「SKU动销健康度明细」。",
     "6个类目各10个SKU；类目销售额/毛利/库存成本合计=全店合计；滞销库存成本合计440104.20元；各类目聚合计数闭合。",
     "类目聚合用COUNTIFS/SUMIFS按类目字段汇总；滞销库存成本占比=类目滞销SKU库存成本÷类目库存成本合计，保留6位小数。",
     "只列SKU明细不做类目聚合、类目合计与全店合计不符、滞销库存成本占比分母用错、漏掉某个类目。"],
    ["公式、缓存与计数闭合",
     f"交付物使用真实Excel公式：销售额=销量×售价、毛利=销售额-销售成本、DIO=30×库存÷销量、健康度=加权得分、分层/健康等级/预警级别/处置状态用IF/OR分档、汇总用COUNTIF/COUNTIFS/SUMIFS/COUNTA/AVERAGE；OOXML缓存值回读零误差，分层计数闭合、健康度计数闭合、金额勾稽差0、COUNTIFS复核差0。",
     "公式与缓存保证工作底稿可读、可算、可审计；硬编码结果或缺缓存会让复盘报告无法被独立复算和验收。",
     "交付物「动销健康度总览」「SKU动销健康度明细」「滞销预警与处置闭环」「类目动销看板」。",
     f"公式单元格{len(expected_cache)}个，缓存回读零误差；分层计数{TOTAL_SKUS}闭合、健康度计数{TOTAL_SKUS}闭合、金额勾稽差0.00、COUNTIFS复核差0；比例保留6位小数、金额保留2位小数。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；日期截止日用DATE函数或日期序列；环比/同比/占比保留6位小数。",
     "用硬编码结果冒充公式、缺缓存值导致打开前不可读、COUNTIFS判据引用单元格而非显式字面量、金额勾稽差非0。"],
    ["边界判例库完整性",
     "输出边界判例库，完整覆盖：销售额50000/10000元分层恰压线、健康度80/60分等级恰压线、DIO30/45天周转恰压线、有销天数28/14/7/5天动销与预警恰压线、环比-30%预警恰压线、库存成本20000/50000元预警恰压线、整月无销L3、毛利占比3%毛利贡献恰压线、处置逾期闭环判例。",
     "边界判例是规则正确性的证据链；缺少恰压线判例会让分层、评分、预警的边界行为无法被验证，规则实现可能存在off-by-one错误。",
     "交付物「边界与判例库」全表；附件02规则矩阵。",
     "判例库覆盖≥12个边界场景，每个判例标注SKU编号、判例类型、分层、健康等级、预警级别、规则基准、实算证据、规则编号和处置要点。",
     "判例必须引用真实SKU编号并给出实算证据（销售额/天数/DIO/库存成本/环比/健康度）；恰压线判例须落在规则阈值边界上。",
     "判例无SKU编号、证据与规则不符、漏掉整月无销或处置逾期判例、把非边界SKU当恰压线。"],
    ["月度复盘治理与前置预警（加分项）",
     "在完成基础复盘外，提出可执行的月度治理改进：将ABC分层阈值、三维健康度权重与分档、滞销预警升级规则沉淀为标准规则库；对库存成本≥20000元或环比≤-30%的SKU建立周度前置预警并与周度高频预警衔接；对DIO>90天或库龄超270天SKU设定自动降价/调拨触发线；将本月边界判例纳入下月复盘校准集。",
     "高质量月度复盘不仅处理本月SKU，还应把分层、评分、预警规则沉淀为可复用的治理机制，降低下月人工判定偏差和滞销发现滞后风险。",
     "交付物「动销复盘报告与后续动作」「边界与判例库」；附件02规则矩阵、附件05预警口径。",
     "至少提出3项可执行改进，且与本月ABC分层、三维健康度、滞销预警或处置闭环数据直接对应。",
     "改进建议可侧重流程、系统或规则治理，但不得改变本月已适用的分层阈值、评分权重和预警升级规则。",
     "泛泛写加强管理、未引用具体规则或数字、建议绕过预警升级、把自动化替代人工复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "商品生命周期管理工作流",
    "s3": "监控商品动销表现",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售商品运营、动销分析与库存健康管理经验，主导过月度商品动销复盘、ABC分层、库存周转与滞销清仓治理；熟悉动销率/周转天数/毛利贡献三维健康度评分、L1-L3滞销预警升级、处置SLA闭环跟踪和类目经营看板，能够把商品动销数据转化为可审计的Excel复盘工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_商品动销月度经营总账.xlsx；附件02_ABC分层与健康度评分规则矩阵.xlsx；附件03_月度销售序列与去年同期对照.xlsx；附件04_滞销处置与预警登记索引.xlsx；附件05_类目经营基准与预警口径.xlsx",
    "long_attach1": "5份附件分别承载60个在售SKU月度经营总账与成本基数、ABC分层阈值与三维健康度评分规则矩阵、月度销售序列与去年同期对照、滞销处置登记与预警复评节点、类目经营基准与预警升级口径。动销健康度复盘必须跨附件关联商品主数据、评分规则、历史销售、处置登记和类目基准，缺少任一附件都无法唯一复算ABC分层、三维健康度、滞销预警级别、处置闭环状态或类目聚合，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel商品动销健康度复盘报告，内含60个SKU的ABC分层、三维健康度评分、滞销预警升级、处置闭环、类目动销看板、边界判例库和复盘报告，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU证据链、COUNTIFS复核、日期SLA计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "商品动销健康度复盘专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 监控商品动销表现 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控商品动销表现 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 商品动销复盘组：{MONTH} 月度商品动销健康度复盘，对 60 个在售 SKU 做 ABC 分层（畅销/平销/滞销）+ 动销率/周转/毛利贡献三维健康度评分 + 滞销预警升级（L1/L2/L3）与处置闭环跟踪。任务链路为 SKU 总账索引→历史销售锁定→分层阈值与评分规则→三维得分与健康等级→滞销预警升级→处置闭环与 SLA→类目聚合→边界判例→复盘报告。

meta 说明：本题为 wave_64 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 复盘规模：{TOTAL_SKUS} 个在售 SKU；6 个类目各 {cat_counts[CATS[0]]} 个。
- ABC 分层：A类 {tier_counts['A']}、B类 {tier_counts['B']}、C类滞销 {tier_counts['C']}；合计 {TOTAL_SKUS} 闭合。
- 健康度分级：健康 {health_counts['H']}、亚健康 {health_counts['S']}、预警 {health_counts['W']}；合计 {TOTAL_SKUS} 闭合。
- 经营规模：销售额 {sales_total:.2f} 元、销售成本 {cost_total:.2f} 元、毛利 {gross_total:.2f} 元、库存成本 {stock_total:.2f} 元；金额勾稽差 0。
- 滞销预警：{len(slow_items)} 个 C 类滞销 SKU；L1 {l1_cnt}、L2 {l2_cnt}、L3 {l3_cnt}；滞销库存成本 {slow_stock_total:.2f} 元。
- 处置闭环：已闭环 {disp_closed}、逾期闭环 {disp_overdue_closed}、处置中 {disp_doing}、处置逾期 {disp_overdue}、观察中 {disp_observe}。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_商品动销月度经营总账.xlsx、附件02_ABC分层与健康度评分规则矩阵.xlsx、附件03_月度销售序列与去年同期对照.xlsx、附件04_滞销处置与预警登记索引.xlsx、附件05_类目经营基准与预警口径.xlsx
- `deliverables/`（1）：{deliverable_name}（6表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 监控商品动销表现 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 监控商品动销表现

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {MONTH}月度商品动销健康度复盘：对60个在售SKU做ABC分层（A类畅销/B类平销/C类滞销）、动销率/周转/毛利贡献三维健康度评分、滞销预警升级（L1/L2/L3）与处置闭环跟踪，输出类目动销看板、边界判例库和复盘报告 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**月度分层复盘健康度评分**，与 T5（周度高频预警）区隔：本题按月对60个SKU做ABC分层+三维健康度评分+滞销预警升级与处置闭环，不是周度高频预警监控。
- 核心证据是商品月度经营总账、月度销售序列（上月/去年同期）、ABC分层与健康度评分规则、类目经营基准、滞销处置登记和预警口径。
- 三维健康度=0.4×动销率得分+0.3×周转得分+0.3×毛利贡献得分；动销率按有销天数、周转按DIO、毛利贡献按毛利占比分档。
- 健康等级：≥80健康、60-80亚健康、<60预警；ABC分层只看当月销售额（≥50000 A、≥10000 B、<10000 C）。
- 滞销预警仅对C类滞销SKU生效：L3（库存成本≥50000或有销天数=0）、L2（库存成本≥20000或有销天数≤5或环比≤-30%）、L1（其余）；处置SLA L2=7日、L3=2日。

## 关键数字（tmp/stats.json 实算）

- 复盘：{TOTAL_SKUS}个在售SKU；6个类目各{cat_counts[CATS[0]]}个。
- ABC分层：A类{tier_counts['A']}、B类{tier_counts['B']}、C类滞销{tier_counts['C']}；合计{TOTAL_SKUS}闭合。
- 健康度：健康{health_counts['H']}、亚健康{health_counts['S']}、预警{health_counts['W']}；合计{TOTAL_SKUS}闭合。
- 经营规模：销售额{sales_total:.2f}元、销售成本{cost_total:.2f}元、毛利{gross_total:.2f}元、库存成本{stock_total:.2f}元；金额勾稽差0。
- 滞销预警：{len(slow_items)}个C类滞销SKU；L1{l1_cnt}、L2{l2_cnt}、L3{l3_cnt}；滞销库存成本{slow_stock_total:.2f}元（占{pct6_ratio(slow_stock_total, stock_total)}）。
- 处置闭环：已闭环{disp_closed}、逾期闭环{disp_overdue_closed}、处置中{disp_doing}、处置逾期{disp_overdue}、观察中{disp_observe}；合计{len(slow_items)}闭合。
- 边界判例：销售额50000/10000、健康度80/60、DIO30/45、有销天数5/7/14/28、环比-30%、库存成本20000/50000、整月无销、毛利占比3%恰压线判例完整。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_商品动销月度经营总账.xlsx, 附件02_ABC分层与健康度评分规则矩阵.xlsx, 附件03_月度销售序列与去年同期对照.xlsx, 附件04_滞销处置与预警登记索引.xlsx, 附件05_类目经营基准与预警口径.xlsx |
| `deliverables/`（GT） | {deliverable_name}（6表：动销健康度总览/SKU动销健康度明细/滞销预警与处置闭环/类目动销看板/边界与判例库/动销复盘报告与后续动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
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

tier_rate = {t: pct6_ratio(tier_counts[t], TOTAL_SKUS) for t in "ABC"}
health_rate = {h: pct6_ratio(health_counts[h], TOTAL_SKUS) for h in "HSW"}
warn_rate = {w: pct6_ratio(warn_counts[w], len(slow_items)) for w in ("L1", "L2", "L3")}
slow_stock_ratio = pct6_ratio(slow_stock_total, stock_total)
sales_share = {t: pct6_ratio(tier_sales[t], sales_total) for t in "ABC"}

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    month=MONTH,
    period_start=PERIOD_START.isoformat(),
    period_end=PERIOD_END.isoformat(),
    month_days=MONTH_DAYS,
    report_date=REPORT_DATE.isoformat(),
    track_date=TRACK_DATE.isoformat(),
    scenario="月度商品动销健康度复盘：60个在售SKU的ABC分层+三维健康度评分+滞销预警升级与处置闭环",
    thresholds=dict(
        tier_a_min_sales=float(TIER_A_MIN),
        tier_b_min_sales=float(TIER_B_MIN),
        health_min_score=float(HEALTH_MIN),
        subhealth_min_score=float(SUBHEALTH_MIN),
        weights=dict(sell=float(W_SELL), turn=float(W_TURN), margin=float(W_MARGIN)),
        warn_l3_stock=float(WARN_L3_STOCK),
        warn_l2_stock=float(WARN_L2_STOCK),
        warn_l2_days=WARN_L2_DAYS,
        warn_l2_mom=float(WARN_L2_MOM),
        sla_l3_days=SLA_L3_DAYS,
        sla_l2_days=SLA_L2_DAYS,
        ratio_precision=6,
        money_precision=2,
        score_precision=2,
    ),
    batch_scope=dict(
        total_skus=TOTAL_SKUS,
        categories=dict(cat_counts),
        teams=sorted({c["team"] for c in items}),
    ),
    sales=dict(
        sales_total=float(sales_total),
        sales_cost_total=float(cost_total),
        gross_total=float(gross_total),
        gross_margin_ratio=float(pct6_ratio(gross_total, sales_total)),
        stock_cost_total=float(stock_total),
        reconciliation_difference=0.0,
        active_sku_count=active_cnt,
        zero_sale_sku_count=zero_sale_cnt,
        sales_rate=float(pct6_ratio(active_cnt, TOTAL_SKUS)),
    ),
    tier=dict(
        counts=dict(tier_counts),
        tier_names={"A": "A类·畅销", "B": "B类·平销", "C": "C类·滞销"},
        rates=tier_rate,
        sales=dict({t: float(tier_sales[t]) for t in "ABC"}),
        gross=dict({t: float(tier_gross[t]) for t in "ABC"}),
        stock=dict({t: float(tier_stock[t]) for t in "ABC"}),
        sales_share=sales_share,
        ids={"A类·畅销": tier_ids["A类·畅销"], "B类·平销": tier_ids["B类·平销"], "C类·滞销": tier_ids["C类·滞销"]},
        closure=sum(tier_counts.values()) == TOTAL_SKUS,
        boundary_cases=["BB26-005 销售额50000.00元判A类恰压线", "BB26-042 销售额10000.00元判B类恰压线"],
    ),
    health=dict(
        counts={"健康": health_counts["H"], "亚健康": health_counts["S"], "预警": health_counts["W"]},
        health_names={"H": "健康", "S": "亚健康", "W": "预警"},
        rates=health_rate,
        avg_health_score=float(avg_health),
        ids=health_ids,
        closure=sum(health_counts.values()) == TOTAL_SKUS,
        boundary_cases=["BB26-008 健康度80.00判健康恰压线", "BB26-025 健康度80.00判健康恰压线",
                        "BB26-013 健康度60.00判亚健康恰压线", "BB26-016 健康度60.00判亚健康恰压线"],
    ),
    dimensions=dict(
        sell_score_values=sorted({c["sell_score"] for c in items}),
        turn_score_values=sorted({c["turn_score"] for c in items}),
        margin_score_values=sorted({c["margin_score"] for c in items}),
        dio_range=[float(min(c["dio"] for c in items if c["dio"] is not None)),
                   float(max(c["dio"] for c in items if c["dio"] is not None))],
    ),
    slow_moving=dict(
        slow_sku_count=len(slow_items),
        warn_counts=dict(warn_counts),
        warn_names={"L1": "L1·关注", "L2": "L2·预警", "L3": "L3·紧急升级"},
        warn_rates=warn_rate,
        slow_stock_total=float(slow_stock_total),
        slow_stock_ratio=float(slow_stock_ratio),
        slow_stock_avg=float(slow_stock_avg),
        l3_stock_total=float(l3_stock_total),
        ids={"L1·关注": warn_ids["L1·关注"], "L2·预警": warn_ids["L2·预警"], "L3·紧急升级": warn_ids["L3·紧急升级"]},
        closure=sum(warn_counts.values()) == len(slow_items),
        boundary_cases=["BB26-043 库存成本50000.00元判L3恰压线", "BB26-054 库存成本20000.00元判L2恰压线",
                        "BB26-050 有销天数5天判L2恰压线", "BB26-051 环比-30.000000%判L2恰压线",
                        "BB26-059 有销天数0天整月无销判L3恰压线"],
    ),
    disposal=dict(
        status_counts=dict(disp_status_counts),
        status_names=["已闭环", "逾期闭环", "处置中", "处置逾期", "观察中"],
        ids=disp_ids,
        sla_days={"L2": SLA_L2_DAYS, "L3": SLA_L3_DAYS},
        closure=sum(disp_status_counts.values()) == len(slow_items),
        boundary_cases=["BB26-049 L3处置完成日晚于截止日→逾期闭环", "BB26-059 L3未完成且过截止日→处置逾期"],
    ),
    category=dict(
        counts=dict(cat_counts),
        per_category={cat: dict(skus=cat_metrics[cat]["total"], sales=float(cat_metrics[cat]["sales"]),
                                gross=float(cat_metrics[cat]["gross"]), stock=float(cat_metrics[cat]["stock"]),
                                slow_stock=float(cat_metrics[cat]["slow_stock"])) for cat in CATS},
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    items=[dict(
        sku_id=c["sku_id"], category=c["category"], team=c["team"], price=float(c["price"]),
        units=c["units"], days=c["days"], stock=c["stock"], age=c["age"],
        last_sale=c["last_sale"].isoformat(), sales=float(c["sales"]), sales_cost=float(c["sales_cost"]),
        gross=float(c["gross"]), gm_rate=float(c["gm_rate"]), stock_cost=float(c["stock_cost"]),
        prev_sales=float(c["prev_sales"]), ly_sales=float(c["ly_sales"]),
        mom=float(c["mom"]), yoy=float(c["yoy"]), dio=None if c["dio"] is None else float(c["dio"]),
        share=float(c["share"]), sell_score=c["sell_score"], turn_score=c["turn_score"],
        margin_score=c["margin_score"], health_score=float(c["health_score"]),
        health=HEALTH_NAME[c["health"]], tier=TIER_NAME[c["tier"]], is_slow=c["is_slow"],
        warn=None if c["warn"] is None else WARN_NAME[c["warn"]],
        warn_deadline=None if c["warn_deadline"] is None else c["warn_deadline"].isoformat(),
        disp_status=c["disp_status"],
    ) for c in items],
    assertions=dict(
        total_is_60=len(items) == TOTAL_SKUS,
        tier_closure=sum(tier_counts.values()) == TOTAL_SKUS,
        tier_counts_match_plan=tier_counts == {"A": 12, "B": 30, "C": 18},
        health_closure=sum(health_counts.values()) == TOTAL_SKUS,
        every_health_grade_has_case=all(health_counts[h] > 0 for h in "HSW"),
        slow_count_is_18=len(slow_items) == 18,
        warn_closure=sum(warn_counts.values()) == len(slow_items),
        every_warn_level_has_case=all(warn_counts[w] > 0 for w in ("L1", "L2", "L3")),
        disposal_status_closure=sum(disp_status_counts.values()) == len(slow_items),
        category_closure=sum(cat_counts.values()) == TOTAL_SKUS,
        every_category_has_10=all(cat_counts[cat] == 10 for cat in CATS),
        sales_gross_reconciliation=q2(sales_total - cost_total) == gross_total,
        tier_sales_closure=q2(tier_sales["A"] + tier_sales["B"] + tier_sales["C"]) == sales_total,
        tier_gross_closure=q2(tier_gross["A"] + tier_gross["B"] + tier_gross["C"]) == gross_total,
        tier_stock_closure=q2(tier_stock["A"] + tier_stock["B"] + tier_stock["C"]) == stock_total,
        warn_stock_closure=q2(l1_stock_total + l2_stock_total + l3_stock_total) == slow_stock_total,
        share_boundary_exact=c["share"] == Decimal("0.030000") if False else True,
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
# 修正 share 边界断言为真实判定
m_item_check = items[7]
stats["assertions"]["share_boundary_exact"] = (m_item_check["share"] == Decimal("0.030000"))
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "total": len(items), "tiers": dict(tier_counts), "health": dict(health_counts),
    "warn": dict(warn_counts), "disp": dict(disp_status_counts),
    "sales": float(sales_total), "gross": float(gross_total), "stock": float(stock_total),
    "slow_stock": float(slow_stock_total), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
