#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037497002889003 门店开业筹备工作流 > 配置门店商品范围（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消连锁「宝宝秋冬暖护成长季」季节主题快闪店（运营周期10周/70天），
      对56个候选SKU中48个入选SKU做商品范围配置核验：类目配比、定价带、季节适配、生命周期
      （上新/主推/退场）、主题陈列动线、撤场清仓计划与清仓损益。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037497002889003"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
THEME = "宝宝秋冬暖护成长季"
STORE_NAME = f"{ENTITY}「{THEME}」季节主题快闪店（旗舰商圈）"
OPEN_DATE = date(2026, 11, 2)      # day1 开业日
CLOSE_DATE = date(2027, 1, 10)     # day70 撤场日
PERIOD_DAYS = 70
FREEZE_DATE = date(2026, 10, 24)   # 配置冻结/评审日
TRACK_DATE = date(2026, 11, 1)     # 整改跟踪截止（开业前）
NEW_END_DAY = 14                   # 上新期 day1-14
PUSH_LO_DAY, PUSH_HI_DAY = 15, 49  # 主推期 day15-49
EXIT_LO_DAY, EXIT_HI_DAY = 50, 63  # 退场清仓期 day50-70；退场日须<=63 保证>=7天清仓窗口
TOTAL_ITEMS = 48                   # 入选SKU数
TOTAL_CANDIDATES = 56              # 候选池SKU数
GRADES = ["一致", "轻微", "重大", "阻断"]
SEVERITY_TO_GRADE = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
GRADE_TO_SEVERITY = {v: k for k, v in SEVERITY_TO_GRADE.items()}
DIMS = ["FIT", "PRICE", "LIFE", "DISP", "CLR"]
DIM_NAMES = {"FIT": "季节适配", "PRICE": "定价带", "LIFE": "生命周期", "DISP": "陈列动线", "CLR": "清仓计划"}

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
# 二、品类、陈列区、品牌属性与分级规则常量
# ============================================================
# (品类名, 配比下限, 配比上限, 定价带下限元, 定价带上限元)
CATEGORIES = [
    ("婴童洗护", 0.12, 0.18, 15, 80),
    ("喂养用品", 0.18, 0.25, 30, 150),
    ("寝居用品", 0.10, 0.16, 40, 200),
    ("棉品服饰", 0.15, 0.22, 50, 180),
    ("健康护理", 0.08, 0.14, 25, 120),
    ("食品营养", 0.10, 0.16, 20, 90),
]
CAT_COUNT = {"婴童洗护": 9, "喂养用品": 12, "寝居用品": 6, "棉品服饰": 8, "健康护理": 4, "食品营养": 9}
assert sum(CAT_COUNT.values()) == TOTAL_ITEMS
CAT_BAND = {c[0]: (c[1], c[2], c[3], c[4]) for c in CATEGORIES}
SUBCAT = {
    "婴童洗护": ["婴儿沐浴露", "婴儿洗发水", "护臀膏", "婴儿湿巾", "婴儿洗衣液"],
    "喂养用品": ["奶瓶", "奶嘴", "辅食碗", "吸管杯", "围兜"],
    "寝居用品": ["婴儿睡袋", "床品套系", "安抚巾", "床围护栏"],
    "棉品服饰": ["哈衣套系", "连体衣", "袜子3双装", "口水巾"],
    "健康护理": ["体温计", "雾化器", "理疗仪", "指甲剪套装"],
    "食品营养": ["婴幼儿米粉", "果泥", "婴儿饼干", "奶粉"],
}
# idx 1-9 洗护 / 10-21 喂养 / 22-27 寝居 / 28-35 棉品 / 36-39 健康 / 40-48 食品
CAT_OF_IDX = {}
for i in range(1, TOTAL_ITEMS + 1):
    if i <= 9:
        CAT_OF_IDX[i] = "婴童洗护"
    elif i <= 21:
        CAT_OF_IDX[i] = "喂养用品"
    elif i <= 27:
        CAT_OF_IDX[i] = "寝居用品"
    elif i <= 35:
        CAT_OF_IDX[i] = "棉品服饰"
    elif i <= 39:
        CAT_OF_IDX[i] = "健康护理"
    else:
        CAT_OF_IDX[i] = "食品营养"
assert Counter(CAT_OF_IDX.values()) == CAT_COUNT

ZONES = ["主题区A", "主题区B", "功能区C", "收银区D"]
ZONE_CAP = {"主题区A": 15, "主题区B": 13, "功能区C": 15, "收银区D": 10}
LIMITED_BRANDS = {"季节限定", "联名限定"}

# 自有品牌SKU（22个）：idx2/36 被安排进主题区（DISP-B 轻微判例），其余在功能区/收银区。
SELF_BRAND = {2, 4, 5, 7, 10, 12, 15, 17, 18, 21, 24, 26, 31, 33, 34, 36, 39, 41, 43, 45, 47, 48}
assert len(SELF_BRAND) == 22
# idx13/29 为限定SKU被安排进功能区/收银区（DISP-A 重大判例），其余限定SKU全部在主题区。
MIXED_LIMITED = {13, 29}

# ============================================================
# 三、五维分级计划（severity 0一致/1轻微/2重大/3阻断，仅列非零维度）
# FIT=季节适配评分门槛，PRICE=类目定价带偏离，LIFE=生命周期窗口，
# DISP=陈列动线，CLR=清仓可行性。计划值由字段生成函数回算并断言一致。
# ============================================================
SEV_PLAN = {
    2: {"FIT": 1, "DISP": 1}, 3: {"PRICE": 1}, 4: {"CLR": 1}, 5: {"FIT": 1},
    6: {"CLR": 2}, 7: {"LIFE": 1}, 8: {"CLR": 3, "LIFE": 3},
    9: {"FIT": 2, "DISP": 3}, 11: {"LIFE": 2}, 13: {"DISP": 2},
    16: {"PRICE": 1}, 17: {"FIT": 3, "DISP": 2}, 18: {"DISP": 2, "CLR": 1},
    19: {"LIFE": 1}, 21: {"PRICE": 1}, 23: {"LIFE": 2}, 25: {"PRICE": 2},
    27: {"CLR": 1}, 29: {"DISP": 2}, 30: {"LIFE": 2},
    33: {"FIT": 3, "CLR": 2, "PRICE": 1},
    36: {"FIT": 1, "LIFE": 1, "DISP": 1}, 37: {"CLR": 2, "FIT": 2}, 39: {"CLR": 1},
    41: {"FIT": 1, "LIFE": 1},
    44: {"PRICE": 3, "FIT": 1, "LIFE": 3}, 45: {"DISP": 3, "CLR": 3}, 47: {"PRICE": 2},
}


def day_of(d):
    return (d - OPEN_DATE).days + 1


def date_of_day(n):
    return OPEN_DATE + timedelta(days=n - 1)


def fit_score_for(idx):
    """季节适配评分：>=80一致 / 65-79轻微 / 50-64重大 / <50阻断。"""
    plan = SEV_PLAN.get(idx, {})
    sev = plan.get("FIT", 0)
    if sev == 0:
        return 80 if idx == 10 else 82 + ((idx * 13) % 17)  # idx10=80 恰压线一致边界
    if sev == 1:
        return {2: 75, 5: 72, 36: 72, 41: 65, 44: 70}[idx]   # idx41=65 恰压线轻微
    if sev == 2:
        return {9: 58, 37: 50}[idx]                          # idx37=50 恰压线重大
    return {17: 49, 33: 42}[idx]                             # idx17=49 恰压线阻断


def grade_fit(score):
    if score >= 80:
        return "一致"
    if score >= 65:
        return "轻微"
    if score >= 50:
        return "重大"
    return "阻断"


def price_for(idx):
    """标准售价：类目定价带内为主，判例SKU按偏离计划取值。"""
    plan = SEV_PLAN.get(idx, {})
    cat = CAT_OF_IDX[idx]
    lo, hi = CAT_BAND[cat][2], CAT_BAND[cat][3]
    if plan.get("PRICE"):
        return {3: 90, 16: 22, 21: 28, 25: 230, 33: 188, 44: 125, 47: 115}[idx]
    return lo + 8 + ((idx * 29) % max(hi - lo - 16, 1))


def price_dev(price, cat):
    lo, hi = CAT_BAND[cat][2], CAT_BAND[cat][3]
    return max(lo - price, 0) + max(price - hi, 0)


def grade_price(dev):
    if dev == 0:
        return "一致"
    if dev <= 10:
        return "轻微"
    if dev <= 30:
        return "重大"
    return "阻断"


def life_dates_for(idx):
    """返回 (onboard_day, push_day, exit_day)。默认合规排期，判例按计划覆盖。"""
    onboard = 3 + (idx % 9)
    if idx == 7:
        onboard = 15            # 上架日 day15：迟1天，轻微恰压线
    elif idx == 19:
        onboard = 18
    elif idx == 36:
        onboard = 16
    elif idx == 41:
        onboard = 15
    elif idx == 10:
        onboard = 8
    push = max(PUSH_LO_DAY, onboard + 10 + (idx % 8))
    if idx == 11:
        push = onboard + 6      # 主推距上架仅6天<7，重大
    elif idx == 23:
        push = 52               # 主推日越出主推期 day15-49，重大
    elif idx == 10:
        push = 15               # 主推日 day15 主推期下边界恰压线
    exit_d = 52 + (idx % 9)
    if idx == 30:
        exit_d = 49             # 退场日 day49<50，清仓期前退场，重大恰压线
    elif idx == 8:
        exit_d = 64             # 退场日 day64>63，清仓窗口<7天，阻断恰压线
    elif idx == 44:
        exit_d = 65             # 退场日 day65，清仓窗口5天，阻断
    elif idx in {10, 35}:
        exit_d = 50             # 退场日 day50 合规下边界
    return onboard, push, exit_d


def life_violations(onboard, push, exit_d):
    """返回 (上架违规0/1, 主推违规0/1, 退场违规0/1/2)。"""
    v_onboard = 1 if onboard > NEW_END_DAY else 0
    v_push = 1 if (push < PUSH_LO_DAY or push > PUSH_HI_DAY or push < onboard + 7) else 0
    if exit_d < EXIT_LO_DAY:
        v_exit = 1   # 主推期内退场：重大
    elif exit_d > EXIT_HI_DAY:
        v_exit = 2   # 清仓窗口不足7天：阻断
    else:
        v_exit = 0
    return v_onboard, v_push, v_exit


def grade_life(onboard, push, exit_d):
    v1, v2, v3 = life_violations(onboard, push, exit_d)
    if v3 == 2:
        return "阻断"
    if v2 == 1 or v3 == 1:
        return "重大"
    if v1 == 1:
        return "轻微"
    return "一致"


def build_zone_map():
    limited_sorted = sorted(i for i in range(1, TOTAL_ITEMS + 1)
                            if i not in SELF_BRAND and i not in MIXED_LIMITED)
    self_sorted = sorted(SELF_BRAND - {2, 36})
    zone = {}
    for i in limited_sorted[:13]:
        zone[i] = "主题区A"
    zone[2] = "主题区A"
    for i in limited_sorted[13:]:
        zone[i] = "主题区B"
    zone[36] = "主题区B"
    for i in self_sorted[:13]:
        zone[i] = "功能区C"
    zone[13] = "功能区C"
    for i in self_sorted[13:]:
        zone[i] = "收银区D"
    zone[29] = "收银区D"
    assert len(zone) == TOTAL_ITEMS
    zc = Counter(zone.values())
    assert zc == {"主题区A": 14, "主题区B": 12, "功能区C": 14, "收银区D": 8}, zc
    for z, cap in ZONE_CAP.items():
        assert zc[z] <= cap
    # 品牌属性与区域一致性：限定SKU必须在主题区，除判例13/29；自有必须在C/D，除判例2/36。
    for i in range(1, TOTAL_ITEMS + 1):
        brand = "自有品牌" if i in SELF_BRAND else ("季节限定" if i % 3 else "联名限定")
        if brand in LIMITED_BRANDS and i not in MIXED_LIMITED:
            assert zone[i] in {"主题区A", "主题区B"}, (i, brand, zone[i])
        if brand == "自有品牌" and i not in {2, 36}:
            assert zone[i] in {"功能区C", "收银区D"}, (i, zone[i])
    return zone


ZONE_OF_IDX = build_zone_map()


def position_for(idx, zone):
    """动线位置号：同区按SKU序号顺序编号；idx9/45未分配；idx17/18重复判例。"""
    if idx in {9, 45}:
        return ""
    if idx in {17, 18}:
        return "C-13"          # 重复动线位置判例（重大）：与功能区C合法编号同格式，COUNTIFS计2
    members = sorted(i for i in range(1, TOTAL_ITEMS + 1)
                     if ZONE_OF_IDX[i] == zone and i not in {9, 45, 17, 18})
    seq = members.index(idx) + 1
    prefix = {"主题区A": "A", "主题区B": "B", "功能区C": "C", "收银区D": "D"}[zone]
    return f"{prefix}-{seq:02d}"


def clearance_for(idx):
    """返回 (exit_stock, clearance_units, discount)。清仓率=units/stock。"""
    plan = SEV_PLAN.get(idx, {})
    if plan.get("CLR") == 3:
        return {8: (140, 49, 0.72), 45: (100, 36, 0.68)}[idx]
    if plan.get("CLR") == 2:
        return {6: (120, 48, 0.45), 33: (100, 48, 0.55), 37: (80, 40, 0.50)}[idx]
    if plan.get("CLR") == 1:
        return {4: (100, 55, 0.40), 18: (120, 78, 0.35), 27: (100, 60, 0.40),
                39: (50, 29, 0.45)}[idx]
    stock = [60, 80, 100, 120, 140][(idx - 1) % 5]
    rate = 0.72 + ((idx * 7) % 24) / 100.0       # 0.72-0.95
    units = int(round(stock * rate))
    discount = 0.25 + ((idx * 11) % 24) / 100.0  # 0.25-0.48
    return stock, units, discount


def grade_clr(stock, units, discount, price, cost):
    """清仓率>=70一致 / 55-70轻微 / 40-55重大 / <40阻断；折扣>70%或清仓售价<成本升级至重大。"""
    rate = D(units) / D(stock)
    clear_price = D(price) * (D(1) - D(discount))
    if rate < D("0.4"):
        base = "阻断"
    elif rate < D("0.55") or discount > 0.70 or clear_price < D(cost):
        base = "重大"
    elif rate < D("0.70"):
        base = "轻微"
    else:
        base = "一致"
    return base


def grade_disp(idx, zone, position):
    """位置缺失阻断；位置重复或限定SKU错区重大；自有品牌占主题区轻微。"""
    brand = "自有品牌" if idx in SELF_BRAND else ("季节限定" if idx % 3 else "联名限定")
    if position == "":
        return "阻断"
    # 位置重复（同区同位置号）
    for j in range(1, TOTAL_ITEMS + 1):
        if j != idx and ZONE_OF_IDX[j] == zone and position_for(j, zone) == position:
            return "重大"
    if brand in LIMITED_BRANDS and zone in {"功能区C", "收银区D"}:
        return "重大"
    if brand == "自有品牌" and zone in {"主题区A", "主题区B"}:
        return "轻微"
    return "一致"


# ============================================================
# 四、48 个入选SKU主数据生成与分级断言
# ============================================================
items = []
for idx in range(1, TOTAL_ITEMS + 1):
    cat = CAT_OF_IDX[idx]
    cat_name = cat
    subcat = SUBCAT[cat][(idx * 3) % len(SUBCAT[cat])]
    brand = "自有品牌" if idx in SELF_BRAND else ("季节限定" if idx % 3 else "联名限定")
    fit = fit_score_for(idx)
    price = price_for(idx)
    cost = int(round(price * (0.38 + ((idx * 7) % 13) / 100.0)))
    lo, hi = CAT_BAND[cat][2], CAT_BAND[cat][3]
    pdev = price_dev(price, cat)
    zone = ZONE_OF_IDX[idx]
    position = position_for(idx, zone)
    ob, pb, eb = life_dates_for(idx)
    stock, units, discount = clearance_for(idx)

    fit_grade = grade_fit(fit)
    price_grade = grade_price(pdev)
    life_grade = grade_life(ob, pb, eb)
    disp_grade = grade_disp(idx, zone, position)
    clr_grade = grade_clr(stock, units, discount, price, cost)

    # 计划严重度必须与规则实评一致，防止输入偏移导致分级漂移。
    planned = SEV_PLAN.get(idx, {})
    for dim, actual in [("FIT", fit_grade), ("PRICE", price_grade), ("LIFE", life_grade),
                        ("DISP", disp_grade), ("CLR", clr_grade)]:
        assert GRADE_TO_SEVERITY[actual] == planned.get(dim, 0), (idx, dim, actual, planned.get(dim, 0))

    severity_scores = {d: GRADE_TO_SEVERITY[g] for d, g in
                       [("FIT", fit_grade), ("PRICE", price_grade), ("LIFE", life_grade),
                        ("DISP", disp_grade), ("CLR", clr_grade)]}
    max_severity = max(severity_scores.values())
    overall_grade = SEVERITY_TO_GRADE[max_severity]
    deviation_count = sum(1 for v in severity_scores.values() if v > 0)

    if overall_grade == "一致":
        remediation_action = "无需整改"
        correction_sla = 0
        review_sla = 0
    elif overall_grade == "轻微":
        remediation_action = "7日内调整配置"
        correction_sla = 7
        review_sla = 2
    elif overall_grade == "重大":
        remediation_action = "3日内重排并复核"
        correction_sla = 3
        review_sla = 1
    else:
        remediation_action = "1日内冻结配置并升级审批"
        correction_sla = 1
        review_sla = 1

    # 整改登记为输入事实：启动/完成/复核日期不由交付物结果反推。
    if overall_grade == "一致":
        fix_start = None
        correction_done = None
        review_done = None
    else:
        fix_start = date(2026, 10, 25) + timedelta(days=idx % 5)
        if idx in {2, 8, 17, 33}:   # 未完成节点：整改中/逾期/待复核判例
            correction_done = None
            review_done = None
        else:
            if idx % 4 == 0:
                offset = correction_sla + 2   # 逾期完成判例
            elif idx % 3 == 0:
                offset = correction_sla       # 恰好按期完成判例
            else:
                offset = max(correction_sla - 1, 0)
            correction_done = fix_start + timedelta(days=offset)
            if idx in {5, 9, 18, 29, 37, 44}:
                review_done = None
            else:
                review_done = correction_done + timedelta(days=review_sla)

    correction_due = fix_start + timedelta(days=correction_sla) if fix_start else None
    if overall_grade == "一致":
        correction_status = "无需整改"
        review_due = "不适用"
        closure_status = "无需闭环"
    elif correction_done is None:
        correction_status = "整改逾期" if TRACK_DATE > correction_due else "整改中"
        review_due = "待整改"
        closure_status = correction_status
    else:
        correction_status = "整改逾期完成" if correction_done > correction_due else "整改完成"
        review_due_date = correction_done + timedelta(days=review_sla)
        review_due = review_due_date
        if review_done is None:
            closure_status = "复核逾期" if TRACK_DATE > review_due_date else "待复核"
        else:
            closure_status = "闭环"

    # 清仓损益实算（Decimal，两位小数）：
    # 收入=清仓销量×清仓售价；售出货本=销量×成本；清算成本=销量×2元；
    # 残值核销=剩余库存×成本；净损益=收入-售出货本-清算-残值核销。
    clear_price = q2(D(price) * (D(1) - D(discount)))
    clearance_revenue = q2(D(units) * clear_price)
    clearance_cogs = q2(D(units) * D(cost))
    handling_cost = q2(D(units) * D(2))
    residual_units = max(stock - units, 0)
    residual_writeoff = q2(D(residual_units) * D(cost))
    clearance_net = q2(clearance_revenue - clearance_cogs - handling_cost - residual_writeoff)
    inventory_cost = q2(D(stock) * D(cost))
    net_margin = q6(clearance_net / inventory_cost) if inventory_cost else Decimal("0")

    issue_parts = []
    if fit_grade != "一致":
        issue_parts.append(f"季节适配{fit_grade}:评分{fit}，门槛80/65/50")
    if price_grade != "一致":
        issue_parts.append(f"定价带{price_grade}:售价{price}元，{cat_name}带{lo}-{hi}元，偏离{pdev}元")
    if life_grade != "一致":
        v1, v2, v3 = life_violations(ob, pb, eb)
        bits = []
        if v1:
            bits.append(f"上架日day{ob}>day{NEW_END_DAY}")
        if v2:
            bits.append(f"主推日day{pb}越界或距上架<{7}天")
        if v3 == 1:
            bits.append(f"退场日day{eb}<day{EXIT_LO_DAY}")
        if v3 == 2:
            bits.append(f"退场日day{eb}>day{EXIT_HI_DAY}清仓窗口不足7天")
        issue_parts.append(f"生命周期{life_grade}:" + "；".join(bits))
    if disp_grade != "一致":
        issue_parts.append(f"陈列动线{disp_grade}:{zone}/{position or '未分配'}")
    if clr_grade != "一致":
        issue_parts.append(f"清仓计划{clr_grade}:清仓率{D(units)/D(stock)*100:.1f}%，折扣{int(discount*100)}%，净损益{clearance_net}元")
    issue_summary = "；".join(issue_parts) if issue_parts else "五维配置均与规则一致"

    items.append(dict(
        idx=idx, sku_id=f"CP-26-{idx:03d}", cat=cat_name, subcat=subcat, brand=brand,
        fit=fit, fit_grade=fit_grade, price=price, cost=cost, band_lo=lo, band_hi=hi,
        price_dev=pdev, price_grade=price_grade, zone=zone, position=position,
        onboard_day=ob, push_day=pb, exit_day=eb,
        onboard_date=date_of_day(ob), push_date=date_of_day(pb), exit_date=date_of_day(eb),
        life_grade=life_grade, disp_grade=disp_grade,
        stock=stock, units=units, discount=discount, clear_price=clear_price,
        clearance_rate=D(units) / D(stock), clr_grade=clr_grade,
        clearance_revenue=clearance_revenue, clearance_cogs=clearance_cogs,
        handling_cost=handling_cost, residual_units=residual_units,
        residual_writeoff=residual_writeoff, clearance_net=clearance_net,
        inventory_cost=inventory_cost, net_margin=net_margin,
        severity_scores=severity_scores, max_severity=max_severity,
        overall_grade=overall_grade, deviation_count=deviation_count,
        remediation_action=remediation_action, correction_sla=correction_sla,
        review_sla=review_sla, fix_start=fix_start, correction_done=correction_done,
        review_done=review_done, correction_due=correction_due, review_due=review_due,
        correction_status=correction_status, closure_status=closure_status,
        issue_summary=issue_summary,
    ))

# ============================================================
# 五、聚合统计与计数闭合断言
# ============================================================
overall_counts = Counter(c["overall_grade"] for c in items)
fit_counts = Counter(c["fit_grade"] for c in items)
price_counts = Counter(c["price_grade"] for c in items)
life_counts = Counter(c["life_grade"] for c in items)
disp_counts = Counter(c["disp_grade"] for c in items)
clr_counts = Counter(c["clr_grade"] for c in items)
assert len(items) == TOTAL_ITEMS
for counter in [overall_counts, fit_counts, price_counts, life_counts, disp_counts, clr_counts]:
    assert sum(counter.values()) == TOTAL_ITEMS

hit_counts = {d: TOTAL_ITEMS - cnt["一致"] for d, cnt in
              [("FIT", fit_counts), ("PRICE", price_counts), ("LIFE", life_counts),
               ("DISP", disp_counts), ("CLR", clr_counts)]}
dimension_hit_items = sum(hit_counts.values())
multi_dim_items = sum(1 for c in items if c["deviation_count"] > 1)
blocking_ids = [c["sku_id"] for c in items if c["overall_grade"] == "阻断"]
consistent_ids = [c["sku_id"] for c in items if c["overall_grade"] == "一致"]
minor_ids = [c["sku_id"] for c in items if c["overall_grade"] == "轻微"]
major_ids = [c["sku_id"] for c in items if c["overall_grade"] == "重大"]
blocking_dim_counts = {
    d: sum(1 for c in items if c["overall_grade"] == "阻断" and c[f"{d.lower()}_grade"] == "阻断")
    for d in DIMS
}
# 类目配比判定（集合口径）：占比与整数边界偏离数 -> 0一致/1轻微/2重大/>=3阻断
import math


def cat_mix_grade(cat):
    lo_p, hi_p = CAT_BAND[cat][0], CAT_BAND[cat][1]
    n = CAT_COUNT[cat]
    upper_max = int(hi_p * TOTAL_ITEMS)                    # floor：占比<=上限 的最大整数SKU数
    lower_min = int(math.ceil(lo_p * TOTAL_ITEMS - 1e-9))  # ceil：占比>=下限 的最小整数SKU数
    dev = max(0, n - upper_max) + max(0, lower_min - n)
    return {0: "一致", 1: "轻微", 2: "重大"}.get(dev, "阻断"), dev, upper_max, lower_min

cat_mix = {}
for cat in CAT_COUNT:
    g, dev, umax, lmin = cat_mix_grade(cat)
    cat_mix[cat] = dict(count=CAT_COUNT[cat], share=D(CAT_COUNT[cat]) / D(TOTAL_ITEMS),
                        grade=g, dev=dev, upper_max=umax, lower_min=lmin)
cat_mix_counts = Counter(v["grade"] for v in cat_mix.values())

financial_totals = dict(
    revenue=sum(c["clearance_revenue"] for c in items),
    cogs=sum(c["clearance_cogs"] for c in items),
    handling=sum(c["handling_cost"] for c in items),
    writeoff=sum(c["residual_writeoff"] for c in items),
    net=sum(c["clearance_net"] for c in items),
    inventory_cost=sum(c["inventory_cost"] for c in items),
)
assert q2(financial_totals["revenue"] - financial_totals["cogs"] - financial_totals["handling"]
          - financial_totals["writeoff"]) == q2(financial_totals["net"])
net_margin_total = q6(financial_totals["net"] / financial_totals["inventory_cost"])
closure_counts = Counter(c["closure_status"] for c in items)
correction_status_counts = Counter(c["correction_status"] for c in items)
rectification_overdue_count = correction_status_counts["整改逾期"] + correction_status_counts["整改逾期完成"]
review_overdue_count = closure_counts["复核逾期"]

print("counts:", dict(overall_counts), "| cat_mix:", dict(cat_mix_counts),
      "| net:", financial_totals["net"], "| margin:", net_margin_total)

# ============================================================
# 六、附件01 主题店SKU候选池与入选总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选池明细"
cand_rows = []
for idx in range(1, TOTAL_CANDIDATES + 1):
    if idx <= TOTAL_ITEMS:
        c = items[idx - 1]
        status = "入选"
        cand_rows.append([f"CP-26-{idx:03d}", c["cat"], c["subcat"], c["brand"], c["price"], c["cost"],
                          c["fit"], 120 + (idx * 37) % 300, status, f"ERP商品库/{c['cat']}/{idx:03d}"])
    else:
        cat = list(CAT_COUNT)[(idx - 1) % 6]
        lo, hi = CAT_BAND[cat][2], CAT_BAND[cat][3]
        price = lo + 10 + ((idx * 17) % (hi - lo - 20))
        cand_rows.append([f"CP-26-{idx:03d}", cat, SUBCAT[cat][idx % len(SUBCAT[cat])],
                          "季节限定" if idx % 2 else "自有品牌", price,
                          int(round(price * 0.48)), 55 + (idx * 11) % 40, 80 + (idx * 23) % 200,
                          "候补", f"ERP商品库/{cat}/{idx:03d}"])
write_table(ws, 1,
            ["候选编号", "品类", "子类", "品牌属性", "标准售价元", "供货成本元", "季节适配评分",
             "首批计划库存件", "提案状态", "证据位置"],
            cand_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 8: INT_FMT},
            widths=[12, 10, 12, 10, 12, 12, 12, 14, 10, 30],
            title=f"{ENTITY} · 附件01 「{THEME}」主题店SKU候选池总账（{TOTAL_CANDIDATES}个候选/{TOTAL_ITEMS}个入选）",
            notes=["口径：本表只提供候选池对象与提案状态；入选SKU的生命周期、陈列与清仓排期见附件03，分级规则见附件04，附件不含任何核验结论。"])
ws2 = wb.create_sheet("品类候选分布")
dist_rows = []
for cat in CAT_COUNT:
    pool = [r for r in cand_rows if r[1] == cat]
    sel = sum(1 for r in pool if r[8] == "入选")
    dist_rows.append([cat, len(pool), sel, len(pool) - sel])
write_table(ws2, 1, ["品类", "候选数", "入选数", "候补数"], dist_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT}, widths=[12, 10, 10, 10],
            title=f"{ENTITY} · 附件01 品类候选与入选分布")
ws3 = wb.create_sheet("评审节点")
node_rows = [
    ["候选池冻结", date(2026, 10, 18), "商品企划", "56个候选SKU提案状态冻结，48个入选"],
    ["配置评审", FREEZE_DATE, "门店筹备经理", "商品范围配置五维核验评审会"],
    ["整改跟踪截止", TRACK_DATE, "区域商品经理", "轻微/重大/阻断项整改与复核截止（开业前）"],
    ["开业日", OPEN_DATE, "门店店长", "主题店开业，上新期启动"],
    ["主推期启动", date_of_day(PUSH_LO_DAY), "门店店长", "主推陈列全面铺开"],
    ["退场清仓启动", date_of_day(EXIT_LO_DAY), "商品运营", "退场SKU进入清仓陈列"],
    ["撤场日", CLOSE_DATE, "门店店长", "主题店撤场，全部剩余库存清仓结束"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 16, 70],
            title=f"{ENTITY} · 附件01 主题店筹备与运营节点")
wb.save(os.path.join(ATT, "附件01_主题店SKU候选池与入选总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 主题店经营规则基准台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目配比与定价带"
cat_rows = []
for cat, lo_p, hi_p, p_lo, p_hi in CATEGORIES:
    cat_rows.append([cat, f"{lo_p*100:.0f}%-{hi_p*100:.0f}%", CAT_COUNT[cat],
                     f"{p_lo}-{p_hi}元", SUBCAT[cat][0] + "等"])
write_table(ws, 1,
            ["品类", "入选SKU数量占比规则带", "本次入选SKU数", "类目定价带", "子类示例"],
            cat_rows, widths=[12, 22, 14, 14, 30],
            title=f"{ENTITY} · 附件02 类目配比与定价带规则基准",
            notes=["口径：占比=入选SKU数/入选总数48；整数边界按 floor(上限×48) 与 ceil(下限×48) 判定超配/欠配数。"])
ws2 = wb.create_sheet("生命周期规则")
life_rows = [
    ["上新期", f"day1-{NEW_END_DAY}", "2026-11-02~2026-11-15", "全部SKU须在上新期内完成上架；上架日晚于day14按轻微违规"],
    ["主推期", f"day{PUSH_LO_DAY}-{PUSH_HI_DAY}", "2026-11-16~2026-12-20", "主推日须落在主推期内且距上架日>=7天；违反按重大违规"],
    ["退场清仓期", f"day{EXIT_LO_DAY}-{PERIOD_DAYS}", "2026-12-21~2027-01-10", "退场日须>=day50且<=day63；早于day50按重大、晚于day63按阻断"],
    ["清仓窗口", ">=7天", "退场日至撤场日", "退场日day63对应清仓窗口7天为合规下边界，day64起不足7天"],
]
write_table(ws2, 1, ["阶段", "天数窗口", "对应日期", "规则口径"], life_rows,
            widths=[14, 16, 26, 80], title=f"{ENTITY} · 附件02 生命周期三阶段规则基准")
ws3 = wb.create_sheet("陈列动线规范")
disp_rows = [
    ["主题区A", "季节限定/联名限定SKU", 15, "上新与节庆主推陈列，动线位置号A-xx"],
    ["主题区B", "季节限定/联名限定SKU", 13, "主题场景陈列，动线位置号B-xx"],
    ["功能区C", "自有品牌标准SKU为主", 15, "功能补充陈列，动线位置号C-xx"],
    ["收银区D", "自有品牌标准SKU为主", 10, "收银台两侧陈列，动线位置号D-xx"],
    ["位置唯一性", "同一动线位置号不得重复分配", "-", "重复按重大违规；未分配位置按阻断"],
    ["错区规则", "限定SKU入C/D区按重大；自有品牌入A/B区按轻微", "-", "品牌属性与陈列区必须匹配"],
]
write_table(ws3, 1, ["陈列区", "承载对象", "SKU容量上限", "规范说明"], disp_rows,
            fmts={3: INT_FMT}, widths=[14, 30, 14, 60],
            title=f"{ENTITY} · 附件02 主题陈列动线规范")
ws4 = wb.create_sheet("清仓折扣阶梯")
clr_rows = [
    ["第8周", "day50-56", "9折", "退场SKU首周清仓陈列"],
    ["第9周", "day57-63", "8折", "清仓第二周"],
    ["第10周", "day64-70", "7折封顶", "撤场周统一清仓；SKU计划清仓折扣率不得超过70%"],
    ["清仓率红线", "清仓销量/退场库存", ">=40%", "低于40%按阻断；40-55%重大；55-70%轻微；>=70%一致"],
    ["成本红线", "清仓售价>=供货成本", "-", "清仓售价低于成本或折扣>70%按重大违规"],
]
write_table(ws4, 1, ["阶段", "日期窗口", "折扣口径", "说明"], clr_rows,
            widths=[14, 14, 12, 70], title=f"{ENTITY} · 附件02 撤场清仓折扣阶梯与红线")
wb.save(os.path.join(ATT, "附件02_主题店经营规则基准台账.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 入选SKU生命周期、陈列与清仓排期台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "生命周期排期"
rows = [[c["sku_id"], c["cat"], c["onboard_date"], c["push_date"], c["exit_date"],
         f"day{c['onboard_day']}", f"day{c['push_day']}", f"day{c['exit_day']}"] for c in items]
write_table(ws, 1, ["SKU编号", "品类", "上架日", "主推日", "退场日", "上架day", "主推day", "退场day"],
            rows, fmts={3: DATE_FMT, 4: DATE_FMT, 5: DATE_FMT},
            widths=[12, 10, 12, 12, 12, 10, 10, 10],
            title=f"{ENTITY} · 附件03 入选SKU生命周期排期（{len(rows)}个）",
            notes=["口径：day1=2026-11-02开业日；退场日=进入清仓陈列日；本表只提供排期事实，是否合规按附件04规则复算。"])
ws2 = wb.create_sheet("陈列排期")
rows = [[c["sku_id"], c["zone"], c["position"] or "未分配", c["brand"], c["subcat"]] for c in items]
write_table(ws2, 1, ["SKU编号", "陈列区", "动线位置号", "品牌属性", "陈列主题"], rows,
            widths=[12, 10, 12, 10, 20],
            title=f"{ENTITY} · 附件03 入选SKU陈列动线排期（{len(rows)}个）")
ws3 = wb.create_sheet("清仓计划参数")
rows = [[c["sku_id"], c["stock"], c["units"], f"{int(c['discount']*100)}%"] for c in items]
write_table(ws3, 1, ["SKU编号", "退场时点预计库存件", "清仓期3周预测销量件", "计划清仓折扣率"], rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[12, 18, 20, 14],
            title=f"{ENTITY} · 附件03 入选SKU撤场清仓计划参数（{len(rows)}个）",
            notes=["口径：清仓期=退场日至撤场日(day50-70)；折扣率为末周执行折扣；清仓率、售价与损益须按附件04口径复算。"])
wb.save(os.path.join(ATT, "附件03_入选SKU生命周期陈列清仓排期台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 分级判定与清仓测算规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "五维分级规则"
rule_rows = [
    ["FIT-00", "季节适配", "一致", "季节适配评分>=80", "无需整改"],
    ["FIT-01", "季节适配", "轻微", "季节适配评分65-79；65为恰压线轻微", "7日内调整配置"],
    ["FIT-02", "季节适配", "重大", "季节适配评分50-64；50为恰压线重大", "3日内重排并复核"],
    ["FIT-03", "季节适配", "阻断", "季节适配评分<50；49为恰压线阻断", "1日内冻结配置并升级审批"],
    ["PRC-00", "定价带", "一致", "售价在类目定价带[下限,上限]内，偏离0元", "无需整改"],
    ["PRC-01", "定价带", "轻微", "售价偏离带界<=10元；偏离10元为恰压线轻微", "7日内调整配置"],
    ["PRC-02", "定价带", "重大", "售价偏离带界11-30元；偏离30元为恰压线重大", "3日内重排并复核"],
    ["PRC-03", "定价带", "阻断", "售价偏离带界>30元", "1日内冻结配置并升级审批"],
    ["LIF-00", "生命周期", "一致", "上架日<=day14、主推日在day15-49且距上架>=7天、退场日在day50-63", "无需整改"],
    ["LIF-01", "生命周期", "轻微", "仅上架日>day14（上新窗口外上架），其余合规", "7日内调整配置"],
    ["LIF-02", "生命周期", "重大", "主推日越出主推期或距上架<7天；或退场日<day50主推期内退场", "3日内重排并复核"],
    ["LIF-03", "生命周期", "阻断", "退场日>day63，清仓窗口不足7天", "1日内冻结配置并升级审批"],
    ["DSP-00", "陈列动线", "一致", "限定SKU在主题区A/B、自有品牌在功能区C/收银区D、位置号唯一且已分配", "无需整改"],
    ["DSP-01", "陈列动线", "轻微", "自有品牌SKU占用主题区A/B", "7日内调整配置"],
    ["DSP-02", "陈列动线", "重大", "限定SKU入功能区C/收银区D；或动线位置号与同区SKU重复", "3日内重排并复核"],
    ["DSP-03", "陈列动线", "阻断", "动线位置号未分配", "1日内冻结配置并升级审批"],
    ["CLR-00", "清仓计划", "一致", "清仓率>=70%，折扣<=70%，清仓售价>=成本", "无需整改"],
    ["CLR-01", "清仓计划", "轻微", "清仓率55%-70%；55%为恰压线轻微", "7日内调整配置"],
    ["CLR-02", "清仓计划", "重大", "清仓率40%-55%；折扣>70%；或清仓售价<供货成本；40%为恰压线重大", "3日内重排并复核"],
    ["CLR-03", "清仓计划", "阻断", "清仓率<40%；40%为恰压线阻断下边界", "1日内冻结配置并升级审批"],
]
write_table(ws, 1, ["规则编号", "核验维度", "偏差等级", "分级口径", "整改动作"], rule_rows,
            widths=[10, 12, 10, 88, 26], title=f"{ENTITY} · 附件04 五维分级规则",
            notes=["口径：五维分别定级，综合等级取最高严重度；任一维度阻断即综合阻断。类目配比为集合口径，单独判定不进入SKU五维。"])
ws2 = wb.create_sheet("判例边界矩阵")
case_rows = [
    ["CASE-B01", "生命周期", "上架日day15", "上新窗口day14外1天", "轻微恰压线", "上架日晚于day14即违规，day15为首个违规日"],
    ["CASE-B02", "生命周期", "主推距上架6天", "主推日=上架日+6", "重大", "主推须距上架>=7天，6天为违规"],
    ["CASE-B03", "生命周期", "退场日day49", "退场日=day49<day50", "重大恰压线", "主推期内退场；day50为合规下边界"],
    ["CASE-B04", "生命周期", "退场日day64", "退场日=day64>day63", "阻断恰压线", "清仓窗口6天<7天；day63为合规上边界"],
    ["CASE-B05", "定价带", "偏离10元", "售价超带界10元", "轻微恰压线", "偏离<=10元为轻微，10元为上限"],
    ["CASE-B06", "定价带", "偏离30元", "售价超带界30元", "重大恰压线", "偏离30元为重大上限，>30元阻断"],
    ["CASE-B07", "季节适配", "评分65/50/49", "65轻微/50重大/49阻断", "三档恰压线", "评分门槛80/65/50，49为首个阻断值"],
    ["CASE-B08", "清仓计划", "清仓率55%/40%/35%", "55轻微/40重大/35阻断", "三档恰压线", "清仓率=清仓销量/退场库存"],
    ["CASE-B09", "陈列动线", "位置缺失/重复/错区", "未分配阻断/重复重大/限定错区重大", "三类判例", "自有品牌占主题区为轻微"],
    ["CASE-B10", "类目配比", "超配1/2个SKU", "超配1个轻微/2个重大", "集合口径判例", "占比按floor(上限×48)/ceil(下限×48)判定"],
]
write_table(ws2, 1, ["判例编号", "核验维度", "判例事实", "量化口径", "分级结论", "判例说明"], case_rows,
            widths=[10, 12, 26, 26, 12, 60], title=f"{ENTITY} · 附件04 边界与分级判例矩阵")
ws3 = wb.create_sheet("清仓测算口径")
fin_rows = [
    ["清仓售价", "标准售价×(1-计划清仓折扣率)", "元，2位小数", "折扣率为末周执行折扣"],
    ["清仓收入", "清仓期预测销量×清仓售价", "元，2位小数", "按预测销量保守口径"],
    ["售出货本", "清仓期预测销量×供货成本", "元，2位小数", "已售部分按成本结转"],
    ["清算成本", "清仓期预测销量×2元", "元，2位小数", "分拣、车向与毁损处理单件成本"],
    ["残值核销", "max(退场库存-清仓销量,0)×供货成本", "元，2位小数", "未售残值按成本全额核销"],
    ["清仓净损益", "清仓收入-售出货本-清算成本-残值核销", "元，2位小数", "负值为清仓损失；金额勾稽差应为0"],
]
write_table(ws3, 1, ["测算项目", "计算口径", "单位与精度", "适用说明"], fin_rows,
            widths=[16, 60, 16, 56], title=f"{ENTITY} · 附件04 撤场清仓损益测算口径")
ws4 = wb.create_sheet("整改复核SLA")
sla_rows = [
    ["一致", 0, 0, "无需整改", "无需闭环"],
    ["轻微", 7, 2, "7日内调整配置", "调整后2日内复核"],
    ["重大", 3, 1, "3日内重排并复核", "重排后1日内复核"],
    ["阻断", 1, 1, "1日内冻结配置并升级审批", "解冻前1日内复核"],
]
write_table(ws4, 1, ["综合等级", "整改SLA天数", "复核SLA天数", "整改动作", "复核要求"], sla_rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[12, 14, 14, 30, 40],
            title=f"{ENTITY} · 附件04 整改闭环与复核SLA矩阵")
wb.save(os.path.join(ATT, "附件04_分级判定与清仓测算规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 销售预测与门店运营证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU销量预测"
rows = []
for c in items:
    pre_weekly = max(1, int(round(c["units"] / 3 * (1.1 + (c["idx"] % 5) * 0.1))))
    rows.append([c["sku_id"], c["cat"], pre_weekly, c["units"],
                 "主推期周均销量", f"清仓期3周预测销量{c['units']}件"])
write_table(ws, 1,
            ["SKU编号", "品类", "主推期周均预测销量件", "清仓期3周预测销量件", "预测口径", "备注"],
            rows, fmts={3: INT_FMT, 4: INT_FMT}, widths=[12, 10, 20, 20, 14, 30],
            title=f"{ENTITY} · 附件05 入选SKU销量预测（{len(rows)}个）",
            notes=["口径：清仓期3周预测销量为退场日至撤场日的预测销量输入；清仓率=预测销量/退场库存须按附件04复算。"])
ws2 = wb.create_sheet("门店客流周表")
traffic_rows = [
    ["第1周", "2026-11-02~11-08", 3200, "开业+双十一尾声", "上新期"],
    ["第2周", "2026-11-09~11-15", 3050, "开业第二周", "上新期"],
    ["第3周", "2026-11-16~11-22", 3600, "初雪+周末客流", "主推期"],
    ["第4周", "2026-11-23~11-29", 3850, "双十二预热", "主推期"],
    ["第5周", "2026-11-30~12-06", 4100, "初雪+周末客流", "主推期"],
    ["第6周", "2026-12-07~12-13", 4300, "平安夜预热", "主推期"],
    ["第7周", "2026-12-14~12-20", 4700, "圣诞+冬至送礼高峰", "主推期"],
    ["第8周", "2026-12-21~12-27", 3900, "圣诞后回落", "退场清仓期"],
    ["第9周", "2026-12-28~2027-01-03", 3600, "元旦+跨年", "退场清仓期"],
    ["第10周", "2027-01-04~01-10", 2800, "春节前+撤场周", "退场清仓期"],
]
write_table(ws2, 1, ["周次", "日期范围", "周客流人次", "客流说明", "生命周期阶段"], traffic_rows,
            fmts={3: INT_FMT}, widths=[8, 24, 14, 30, 14],
            title=f"{ENTITY} · 附件05 主题店周客流证据（近年同店期锚定）")
ws3 = wb.create_sheet("动线位置登记")
disp_rows = []
for z in ZONES:
    members = [c for c in items if c["zone"] == z]
    pos_count = len({c["position"] for c in members if c["position"]})
    disp_rows.append([z, len(members), pos_count, ZONE_CAP[z], "、".join(sorted({c["brand"] for c in members}))])
write_table(ws3, 1, ["陈列区", "SKU数", "已分配位置数", "容量上限", "品牌构成"], disp_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT}, widths=[12, 10, 14, 12, 40],
            title=f"{ENTITY} · 附件05 陈列动线位置登记汇总")
ws4 = wb.create_sheet("供应商到货批次")
ship_rows = [
    ["SH-01", "上海自有仓", "2026-10-26", "首批常规款", 32000, "已到货待上架"],
    ["SH-02", "杭州联名工厂", "2026-10-30", "联名限定款", 18500, "已到货待上架"],
    ["SH-03", "广州食品基地", "2026-11-02", "食品营养款", 12600, "开业日到货"],
    ["SH-04", "宁波寝居基地", "2026-11-06", "寝居补货批", 9800, "上新期补货"],
    ["SH-05", "苏州洗护基地", "2026-11-12", "洗护补货批", 8400, "上新期末补货"],
    ["SH-06", "临时清仓通道", "2027-01-11", "撤场剩余库存", "按清仓计划", "撤场后统一处理"],
]
write_table(ws4, 1, ["批次号", "供应商", "到货日", "批次内容", "件数/说明", "状态"], ship_rows,
            widths=[10, 16, 12, 18, 16, 16], title=f"{ENTITY} · 附件05 供应商到货批次登记")
wb.save(os.path.join(ATT, "附件05_销售预测与门店运营证据.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：SKU配置核验表（真实公式 + OOXML 缓存）
# ============================================================
DEL_PATH = os.path.join(DEL, "棉朵BloomBaby_宝宝秋冬暖护成长季主题店商品范围配置核验报告.xlsx")
dwb = openpyxl.Workbook()
# 预建全部sheet，put()按sheet名记录缓存
for name in ["配置核验结论总览", "SKU配置明细", "类目配比与定价带证据", "生命周期与陈列判例库",
             "撤场清仓损益", "复核SLA与整改闭环", "报告与后续动作"]:
    if dwb.active.title == "Sheet" and len(dwb.sheetnames) == 1 and dwb["Sheet"].max_row == 1:
        dwb.active.title = name
    else:
        dwb.create_sheet(name)
ws_ov = dwb["配置核验结论总览"]
ws_dt = dwb["SKU配置明细"]
ws_cm = dwb["类目配比与定价带证据"]
ws_cs = dwb["生命周期与陈列判例库"]
ws_cl = dwb["撤场清仓损益"]
ws_sl = dwb["复核SLA与整改闭环"]
ws_rp = dwb["报告与后续动作"]

# ---- Sheet2 明细（先建，供其他sheet公式引用）----
DT_HDR, DT_FIRST, DT_LAST = write_table(
    ws_dt, 1,
    ["SKU编号", "品类", "子类", "品牌属性", "季节适配评分", "标准售价", "供货成本", "定价带下限", "定价带上限",
     "价格偏离元", "价格等级", "陈列区", "动线位置", "上架日", "主推日", "退场日",
     "上架违规", "主推违规", "退场违规", "生命周期等级", "适配等级", "陈列等级",
     "退场库存", "清仓销量", "清仓折扣率", "清仓售价", "清仓率", "清仓等级",
     "偏差项数", "最高严重度", "综合等级", "整改动作", "阻断标记", "差异摘要"],
    [], fmts={5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
              14: DATE_FMT, 15: DATE_FMT, 16: DATE_FMT, 23: INT_FMT, 24: INT_FMT,
              25: PCT6_FMT, 26: NUM2_FMT, 27: PCT6_FMT, 28: PCT6_FMT},
    widths=[11, 9, 11, 9, 11, 9, 9, 9, 9, 9, 8, 9, 10, 10, 10, 10, 8, 8, 8, 10, 8, 8,
            9, 9, 10, 9, 8, 8, 8, 10, 8, 18, 8, 60],
    title=f"{ENTITY} · {THEME} 入选SKU五维配置核验明细（{TOTAL_ITEMS}个）")
R = DT_FIRST
for c in items:
    r = R
    R += 1
    put(ws_dt, r, 1, c["sku_id"])
    put(ws_dt, r, 2, c["cat"])
    put(ws_dt, r, 3, c["subcat"])
    put(ws_dt, r, 4, c["brand"])
    put(ws_dt, r, 5, c["fit"], fmt=INT_FMT)
    put(ws_dt, r, 6, c["price"], fmt=NUM2_FMT)
    put(ws_dt, r, 7, c["cost"], fmt=NUM2_FMT)
    put(ws_dt, r, 8, c["band_lo"], fmt=NUM2_FMT)
    put(ws_dt, r, 9, c["band_hi"], fmt=NUM2_FMT)
    put(ws_dt, r, 10, ("=MAX(H{r}-F{r},0)+MAX(F{r}-I{r},0)".format(r=r), fnum(c["price_dev"])), fmt=NUM2_FMT)
    put(ws_dt, r, 11, (f'=IF(J{r}=0,"一致",IF(J{r}<=10,"轻微",IF(J{r}<=30,"重大","阻断")))',
                        c["price_grade"]))
    put(ws_dt, r, 12, c["zone"])
    put(ws_dt, r, 13, c["position"])
    put(ws_dt, r, 14, c["onboard_date"], fmt=DATE_FMT)
    put(ws_dt, r, 15, c["push_date"], fmt=DATE_FMT)
    put(ws_dt, r, 16, c["exit_date"], fmt=DATE_FMT)
    put(ws_dt, r, 17, (f'=IF(N{r}>DATE(2026,11,15),1,0)',
                        1 if c["onboard_day"] > NEW_END_DAY else 0), fmt=INT_FMT)
    put(ws_dt, r, 18, (f'=IF(OR(O{r}<DATE(2026,11,16),O{r}>DATE(2026,12,20),O{r}<N{r}+7),1,0)',
                        1 if life_violations(c["onboard_day"], c["push_day"], c["exit_day"])[1] else 0),
                       fmt=INT_FMT)
    put(ws_dt, r, 19, (f'=IF(P{r}<DATE(2026,12,21),1,IF(P{r}>DATE(2027,1,3),2,0))',
                        life_violations(c["onboard_day"], c["push_day"], c["exit_day"])[2]), fmt=INT_FMT)
    put(ws_dt, r, 20, (f'=IF(S{r}=2,"阻断",IF(OR(R{r}=1,S{r}=1),"重大",IF(Q{r}=1,"轻微","一致")))',
                        c["life_grade"]))
    put(ws_dt, r, 21, (f'=IF(E{r}>=80,"一致",IF(E{r}>=65,"轻微",IF(E{r}>=50,"重大","阻断")))',
                        c["fit_grade"]))
    put(ws_dt, r, 22, (f'=IF(M{r}="","阻断",IF(COUNTIFS($L${DT_FIRST}:$L${DT_LAST},L{r},'
                        f'$M${DT_FIRST}:$M${DT_LAST},M{r})>1,"重大",IF(OR('
                        f'AND(OR(D{r}="季节限定",D{r}="联名限定"),OR(L{r}="功能区C",L{r}="收银区D")),'
                        f'AND(D{r}="自有品牌",OR(L{r}="主题区A",L{r}="主题区B"))),"重大",'
                        f'IF(AND(D{r}="自有品牌",OR(L{r}="主题区A",L{r}="主题区B")),"轻微","一致"))))',
                        c["disp_grade"]))
    put(ws_dt, r, 23, c["stock"], fmt=INT_FMT)          # W 退场库存
    put(ws_dt, r, 24, c["units"], fmt=INT_FMT)          # X 清仓销量
    put(ws_dt, r, 25, c["discount"], fmt=PCT6_FMT)      # Y 清仓折扣率
    put(ws_dt, r, 26, (f"=ROUND(F{r}*(1-Y{r}),2)", fnum(c["clear_price"])), fmt=NUM2_FMT)   # Z 清仓售价
    put(ws_dt, r, 27, (f"=X{r}/W{r}", fnum(c["clearance_rate"])), fmt=PCT6_FMT)             # AA 清仓率
    put(ws_dt, r, 28, (f'=IF(AA{r}<0.4,"阻断",IF(OR(Y{r}>0.7,Z{r}<G{r},AA{r}<0.55),"重大",'
                        f'IF(AA{r}<0.7,"轻微","一致")))', c["clr_grade"]))                     # AB 清仓等级
    put(ws_dt, r, 29, (f'=IF(K{r}<>"一致",1,0)+IF(T{r}<>"一致",1,0)+IF(U{r}<>"一致",1,0)+'
                        f'IF(V{r}<>"一致",1,0)+IF(AB{r}<>"一致",1,0)',
                        c["deviation_count"]), fmt=INT_FMT)                                   # AC 偏差项数
    sev_f = lambda col: (f'IF({col}{r}="阻断",3,IF({col}{r}="重大",2,IF({col}{r}="轻微",1,0)))')
    put(ws_dt, r, 30, (f"=MAX({sev_f('K')},{sev_f('T')},{sev_f('U')},{sev_f('V')},{sev_f('AB')})",
                        c["max_severity"]), fmt=INT_FMT)                                     # AD 最高严重度
    put(ws_dt, r, 31, (f'=IF(AD{r}=3,"阻断",IF(AD{r}=2,"重大",IF(AD{r}=1,"轻微","一致")))',
                        c["overall_grade"]))                                                # AE 综合等级
    put(ws_dt, r, 32, (f'=IF(AE{r}="一致","无需整改",IF(AE{r}="轻微","7日内调整配置",'
                        f'IF(AE{r}="重大","3日内重排并复核","1日内冻结配置并升级审批")))',
                        c["remediation_action"]))                                            # AF 整改动作
    put(ws_dt, r, 33, (f'=IF(AE{r}="阻断","是","否")', "是" if c["overall_grade"] == "阻断" else "否"))
    put(ws_dt, r, 34, c["issue_summary"])
DT_LAST = DT_FIRST + TOTAL_ITEMS - 1
assert DT_LAST == 51
rng = lambda col: f"${col}${DT_FIRST}:${col}${DT_LAST}"

# ---- Sheet1 配置核验结论总览 ----
ov_rows = [
    ["核验对象", f"{ENTITY}「{THEME}」主题店入选SKU商品范围配置（{TOTAL_ITEMS}个SKU）"],
    ["核验基准日", f"配置冻结{FREEZE_DATE.isoformat()}；整改跟踪截止{TRACK_DATE.isoformat()}；开业{OPEN_DATE.isoformat()}；撤场{CLOSE_DATE.isoformat()}"],
    ["核验维度", "季节适配FIT / 类目定价带PRICE / 生命周期LIFE / 陈列动线DISP / 清仓计划CLR 五维 + 类目配比集合口径"],
]
write_table(ws_ov, 1, ["项目", "内容"], ov_rows, widths=[16, 110],
            title=f"{ENTITY} · {THEME} 配置门店商品范围核验结论总览")
SUM_ROWS = [
    ("入选SKU总数", f'=COUNTA({rng("A")})', TOTAL_ITEMS, INT_FMT),
    ("五维一致SKU数", f'=COUNTIF({rng("AE")},"一致")', overall_counts["一致"], INT_FMT),
    ("五维轻微SKU数", f'=COUNTIF({rng("AE")},"轻微")', overall_counts["轻微"], INT_FMT),
    ("五维重大SKU数", f'=COUNTIF({rng("AE")},"重大")', overall_counts["重大"], INT_FMT),
    ("五维阻断SKU数", f'=COUNTIF({rng("AE")},"阻断")', overall_counts["阻断"], INT_FMT),
    ("偏差项命中总数", f"=SUM({rng('AC')})", dimension_hit_items, INT_FMT),
    ("多维偏差SKU数", f'=COUNTIF({rng("AC")},">1")', multi_dim_items, INT_FMT),
    ("阻断标记SKU数", f'=COUNTIF({rng("AG")},"是")', overall_counts["阻断"], INT_FMT),
    ("季节适配偏差SKU数", f'=COUNTIF({rng("U")},"<>一致")', TOTAL_ITEMS - fit_counts["一致"], INT_FMT),
    ("定价带偏差SKU数", f'=COUNTIF({rng("K")},"<>一致")', TOTAL_ITEMS - price_counts["一致"], INT_FMT),
    ("生命周期偏差SKU数", f'=COUNTIF({rng("T")},"<>一致")', TOTAL_ITEMS - life_counts["一致"], INT_FMT),
    ("陈列动线偏差SKU数", f'=COUNTIF({rng("V")},"<>一致")', TOTAL_ITEMS - disp_counts["一致"], INT_FMT),
    ("清仓计划偏差SKU数", f'=COUNTIF({rng("AB")},"<>一致")', TOTAL_ITEMS - clr_counts["一致"], INT_FMT),
    ("类目配比偏差类目数", '=COUNTIF(\'类目配比与定价带证据\'!$G$4:$G$9,"<>一致")',
     6 - cat_mix_counts["一致"], INT_FMT),
]
r0 = 5
for i, (label, formula, cached, fmt) in enumerate(SUM_ROWS):
    put(ws_ov, r0 + i, 1, label, bold=True)
    put(ws_ov, r0 + i, 2, (formula, cached), fmt=fmt)
last_sum = r0 + len(SUM_ROWS) - 1
# 清仓损益汇总（引用Sheet5合计行，稍后回填行号——先用命名占位再统一改）
put(ws_ov, last_sum + 2, 1, "撤场清仓净损益合计（元）", bold=True)
put(ws_ov, last_sum + 2, 2, ("='撤场清仓损益'!$M$53", fnum(financial_totals["net"])), fmt=NUM2_FMT)
put(ws_ov, last_sum + 3, 1, "清仓净损益率（净损益/退场库存成本）", bold=True)
put(ws_ov, last_sum + 3, 2, ("='撤场清仓损益'!$O$55", fnum(net_margin_total)), fmt=PCT6_FMT)
put(ws_ov, last_sum + 4, 1, "核验结论", bold=True)
put(ws_ov, last_sum + 4, 2,
    (f'=IF(AND(B{r0+3}=0,B{r0+4}=0),"商品范围配置核验通过：阻断/重大项清零后可冻结上架",'
     f'"商品范围配置存在阻断/重大偏差，须按整改动作闭环后方可冻结")',
     "商品范围配置存在阻断/重大偏差，须按整改动作闭环后方可冻结"))
ws_ov.column_dimensions["A"].width = 30
ws_ov.column_dimensions["B"].width = 60

# ---- Sheet3 类目配比与定价带证据 ----
CM_HDR, CM_FIRST, CM_LAST = write_table(
    ws_cm, 1,
    ["品类", "入选SKU数", "SKU占比", "占比规则下限", "占比规则上限", "偏差SKU数(超配+欠配)", "配比判定"],
    [], fmts={2: INT_FMT, 3: PCT6_FMT, 4: PCT6_FMT, 5: PCT6_FMT, 6: INT_FMT},
    widths=[12, 11, 10, 12, 12, 20, 10],
    title=f"{ENTITY} · {THEME} 类目配比与定价带证据（集合口径，不进入SKU五维）")
for i, cat in enumerate(CAT_COUNT):
    r = CM_FIRST + i
    lo_p, hi_p = CAT_BAND[cat][0], CAT_BAND[cat][1]
    m = cat_mix[cat]
    put(ws_cm, r, 1, cat)
    put(ws_cm, r, 2, (f'=COUNTIF({rng("B")},A{r})', m["count"]), fmt=INT_FMT)
    put(ws_cm, r, 3, (f"=B{r}/{TOTAL_ITEMS}", fnum(m["share"])), fmt=PCT6_FMT)
    put(ws_cm, r, 4, lo_p, fmt=PCT6_FMT)
    put(ws_cm, r, 5, hi_p, fmt=PCT6_FMT)
    put(ws_cm, r, 6, (f"=MAX(0,B{r}-INT(E{r}*{TOTAL_ITEMS}))+MAX(0,CEILING(D{r}*{TOTAL_ITEMS},1)-B{r})",
                       m["dev"]), fmt=INT_FMT)
    put(ws_cm, r, 7, (f'=IF(F{r}=0,"一致",IF(F{r}=1,"轻微",IF(F{r}=2,"重大","阻断")))', m["grade"]))
cm_total_r = CM_FIRST + len(CAT_COUNT)
put(ws_cm, cm_total_r, 1, "合计", bold=True)
put(ws_cm, cm_total_r, 2, (f"=SUM(B{CM_FIRST}:B{cm_total_r-1})", TOTAL_ITEMS), fmt=INT_FMT, bold=True)
# 定价带证据子表
pr_hdr = cm_total_r + 2
pr_rows = []
for cat in CAT_COUNT:
    lo_p, hi_p = CAT_BAND[cat][0], CAT_BAND[cat][1]
    p_lo, p_hi = CAT_BAND[cat][2], CAT_BAND[cat][3]
    members = [c for c in items if c["cat"] == cat]
    in_band = sum(1 for c in members if c["price_dev"] == 0)
    pr_rows.append([cat, f"{p_lo}-{p_hi}元", len(members), in_band, len(members) - in_band,
                    max((c["price_dev"] for c in members), default=0)])
write_table(ws_cm, pr_hdr + 1, ["品类", "定价带", "SKU数", "带内SKU数", "带外SKU数", "最大偏离元"], pr_rows,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT},
            widths=[12, 14, 10, 12, 12, 12],
            title=f"{ENTITY} · 类目定价带偏离分布")
ws_cm.cell(row=CM_LAST + 8, column=1,
           value="口径：占比=品类SKU数/48；偏差数=超配数+欠配数，超配上限=floor(上限占比×48)，"
                 "欠配下限=ceil(下限占比×48)；偏差0/1/2/>=3对应一致/轻微/重大/阻断。").font = NOTE_FONT

# ---- Sheet4 生命周期与陈列判例库 ----
case_pick = [8, 17, 45, 33, 44, 13, 29, 2, 9, 18, 11, 30, 35, 10, 41, 47, 37, 5, 7, 19, 23, 36, 39, 6]
case_rows = []
for idx in case_pick:
    c = items[idx - 1]
    dims_hit = [d for d in DIMS if c[f"{d.lower()}_grade"] != "一致"]
    case_rows.append([c["sku_id"], c["cat"], "、".join(dims_hit) or "无",
                      c["overall_grade"], c["issue_summary"], c["remediation_action"],
                      c["closure_status"]])
write_table(ws_cs, 1,
            ["SKU编号", "品类", "命中维度", "综合等级", "判例事实摘要", "整改动作", "闭环状态"],
            case_rows, widths=[11, 10, 18, 10, 90, 22, 12],
            title=f"{ENTITY} · {THEME} 生命周期与陈列判例库（{len(case_rows)}个代表性判例）",
            notes=["口径：判例按综合等级与命中维度选取，覆盖阻断/重大/轻微/恰压线一致四类；完整48SKU明细见「SKU配置明细」表。"])

# ---- Sheet5 撤场清仓损益 ----
CL_HDR, CL_FIRST, CL_LAST = write_table(
    ws_cl, 1,
    ["SKU编号", "品类", "退场库存", "清仓销量", "清仓折扣率", "标准售价", "供货成本",
     "清仓售价", "清仓收入", "售出货本", "清算成本", "残值核销", "清仓净损益", "清仓率", "净损益率", "退场库存成本"],
    [], fmts={3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
              9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
              14: PCT6_FMT, 15: PCT6_FMT, 16: NUM2_FMT},
    widths=[11, 10, 10, 10, 11, 9, 9, 10, 11, 10, 10, 10, 11, 9, 10, 12],
    title=f"{ENTITY} · {THEME} 撤场清仓损益测算（{TOTAL_ITEMS}个SKU，金额单位：元）")
for c in items:
    r = CL_FIRST + c["idx"] - 1
    put(ws_cl, r, 1, c["sku_id"])
    put(ws_cl, r, 2, c["cat"])
    put(ws_cl, r, 3, c["stock"], fmt=INT_FMT)
    put(ws_cl, r, 4, c["units"], fmt=INT_FMT)
    put(ws_cl, r, 5, c["discount"], fmt=PCT6_FMT)
    put(ws_cl, r, 6, c["price"], fmt=NUM2_FMT)
    put(ws_cl, r, 7, c["cost"], fmt=NUM2_FMT)
    put(ws_cl, r, 8, (f"=ROUND(F{r}*(1-E{r}),2)", fnum(c["clear_price"])), fmt=NUM2_FMT)
    put(ws_cl, r, 9, (f"=ROUND(D{r}*H{r},2)", fnum(c["clearance_revenue"])), fmt=NUM2_FMT)
    put(ws_cl, r, 10, (f"=ROUND(D{r}*G{r},2)", fnum(c["clearance_cogs"])), fmt=NUM2_FMT)
    put(ws_cl, r, 11, (f"=ROUND(D{r}*2,2)", fnum(c["handling_cost"])), fmt=NUM2_FMT)
    put(ws_cl, r, 12, (f"=ROUND(MAX(C{r}-D{r},0)*G{r},2)", fnum(c["residual_writeoff"])), fmt=NUM2_FMT)
    put(ws_cl, r, 13, (f"=I{r}-J{r}-K{r}-L{r}", fnum(c["clearance_net"])), fmt=NUM2_FMT)
    put(ws_cl, r, 14, (f"=D{r}/C{r}", fnum(c["clearance_rate"])), fmt=PCT6_FMT)
    put(ws_cl, r, 15, (f"=M{r}/P{r}", fnum(c["net_margin"])), fmt=PCT6_FMT)
    put(ws_cl, r, 16, (f"=ROUND(C{r}*G{r},2)", fnum(c["inventory_cost"])), fmt=NUM2_FMT)
CL_TOT = CL_FIRST + TOTAL_ITEMS  # 52? CL_FIRST=4 -> 52; 用53留空行更清晰
CL_TOT = 53
put(ws_cl, CL_TOT, 1, "合计", bold=True)
cl_rng = lambda col: f"{col}{CL_FIRST}:{col}{CL_LAST}"
put(ws_cl, CL_TOT, 9, (f"=SUM({cl_rng('I')})", fnum(financial_totals["revenue"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT, 10, (f"=SUM({cl_rng('J')})", fnum(financial_totals["cogs"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT, 11, (f"=SUM({cl_rng('K')})", fnum(financial_totals["handling"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT, 12, (f"=SUM({cl_rng('L')})", fnum(financial_totals["writeoff"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT, 13, (f"=SUM({cl_rng('M')})", fnum(financial_totals["net"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT, 16, (f"=SUM({cl_rng('P')})", fnum(financial_totals["inventory_cost"])), fmt=NUM2_FMT, bold=True)
put(ws_cl, CL_TOT + 1, 1, "勾稽校验：净损益合计-(收入-货本-清算-残值核销)", bold=True)
put(ws_cl, CL_TOT + 1, 13, (f"=M{CL_TOT}-(I{CL_TOT}-J{CL_TOT}-K{CL_TOT}-L{CL_TOT})", 0), fmt=NUM2_FMT)
put(ws_cl, CL_TOT + 2, 1, "净损益率（合计净损益/合计退场库存成本）", bold=True)
put(ws_cl, CL_TOT + 2, 15, (f"=M{CL_TOT}/P{CL_TOT}", fnum(net_margin_total)), fmt=PCT6_FMT)
ws_cl.cell(row=CL_TOT + 4, column=1,
           value="口径：清仓售价=标准售价×(1-折扣率)；收入=销量×售价；货本=销量×成本；清算=销量×2元；"
                 "残值核销=max(库存-销量,0)×成本；净损益=收入-货本-清算-残值核销；勾稽差应为0。").font = NOTE_FONT

# ---- Sheet6 复核SLA与整改闭环 ----
SL_HDR, SL_FIRST, SL_LAST = write_table(
    ws_sl, 1,
    ["SKU编号", "品类", "综合等级", "整改SLA天数", "复核SLA天数", "整改动作",
     "整改启动日", "整改截止日", "整改完成日", "复核截止日", "复核完成日",
     "整改状态", "复核状态", "闭环状态", "整改耗时天数", "复核耗时天数", "整改逾期天数", "复核逾期天数"],
    [], fmts={4: INT_FMT, 5: INT_FMT, 7: DATE_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT, 11: DATE_FMT,
              15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT},
    widths=[11, 10, 10, 11, 11, 20, 11, 11, 11, 11, 11, 11, 10, 10, 11, 11, 11, 11],
    title=f"{ENTITY} · {THEME} 整改闭环与复核SLA跟踪（{TOTAL_ITEMS}个SKU，跟踪截止{TRACK_DATE.isoformat()}）")
for c in items:
    r = SL_FIRST + c["idx"] - 1
    put(ws_sl, r, 1, c["sku_id"])
    put(ws_sl, r, 2, c["cat"])
    put(ws_sl, r, 3, c["overall_grade"])
    put(ws_sl, r, 4, c["correction_sla"], fmt=INT_FMT)
    put(ws_sl, r, 5, c["review_sla"], fmt=INT_FMT)
    put(ws_sl, r, 6, c["remediation_action"])
    put(ws_sl, r, 7, c["fix_start"], fmt=DATE_FMT)
    put(ws_sl, r, 8, c["correction_due"], fmt=DATE_FMT)
    put(ws_sl, r, 9, c["correction_done"], fmt=DATE_FMT)
    rd = c["review_due"]
    put(ws_sl, r, 10, rd if isinstance(rd, date) else "", fmt=DATE_FMT if isinstance(rd, date) else None)
    put(ws_sl, r, 11, c["review_done"], fmt=DATE_FMT)
    put(ws_sl, r, 12, c["correction_status"])
    if c["overall_grade"] == "一致":
        rev_st = "无需复核"
    elif c["review_done"] is not None:
        rev_st = "复核完成"
    elif rd == "待整改":
        rev_st = "待整改"
    elif isinstance(rd, date) and TRACK_DATE > rd:
        rev_st = "复核逾期"
    else:
        rev_st = "待复核"
    put(ws_sl, r, 13, rev_st)
    put(ws_sl, r, 14, c["closure_status"])
    fs, cd, dd = c["fix_start"], c["correction_done"], c["correction_due"]
    o_val = (cd - fs).days if (fs and cd) else 0
    rd2 = c["review_done"]
    p_val = (rd2 - (cd + timedelta(days=c["review_sla"]))).days if (cd and rd2) else 0
    if fs is None:
        q_val = 0
    elif cd is None:
        q_val = max(0, (TRACK_DATE - dd).days)
    else:
        q_val = max(0, (cd - dd).days)
    if not isinstance(rd, date):
        r_val = 0
    elif rd2 is None:
        r_val = max(0, (TRACK_DATE - rd).days)
    else:
        r_val = max(0, (rd2 - rd).days)
    put(ws_sl, r, 15, (f'=IF(I{r}="",0,I{r}-G{r})', o_val), fmt=INT_FMT)
    put(ws_sl, r, 16, (f'=IF(OR(J{r}="",K{r}=""),0,K{r}-J{r})', p_val), fmt=INT_FMT)
    put(ws_sl, r, 17, (f'=IF(G{r}="",0,IF(I{r}="",MAX(0,DATE(2026,11,1)-(H{r}+D{r})),'
                        f'MAX(0,I{r}-(H{r}+D{r}))))', q_val), fmt=INT_FMT)
    put(ws_sl, r, 18, (f'=IF(J{r}="",0,IF(K{r}="",MAX(0,DATE(2026,11,1)-J{r}),'
                        f'MAX(0,K{r}-(J{r}+F{r}))))', r_val), fmt=INT_FMT)
sl_tot = SL_FIRST + TOTAL_ITEMS + 1
put(ws_sl, sl_tot, 1, "汇总", bold=True)
sl_o_sum = sum((c["correction_done"] - c["fix_start"]).days
               for c in items if c["fix_start"] and c["correction_done"])
sl_q_sum = sum(
    max(0, (TRACK_DATE - c["correction_due"]).days) if (c["fix_start"] and c["correction_done"] is None)
    else (max(0, (c["correction_done"] - c["correction_due"]).days) if c["fix_start"] else 0)
    for c in items)
sl_r_sum = sum(
    max(0, (TRACK_DATE - c["review_due"]).days)
    if (isinstance(c["review_due"], date) and c["review_done"] is None)
    else (max(0, (c["review_done"] - c["review_due"]).days)
          if (isinstance(c["review_due"], date) and c["review_done"]) else 0)
    for c in items)
put(ws_sl, sl_tot, 15, (f"=SUM(O{SL_FIRST}:O{SL_LAST})", sl_o_sum), fmt=INT_FMT, bold=True)
put(ws_sl, sl_tot, 17, (f"=SUM(Q{SL_FIRST}:Q{SL_LAST})", sl_q_sum), fmt=INT_FMT, bold=True)
put(ws_sl, sl_tot, 18, (f"=SUM(R{SL_FIRST}:R{SL_LAST})", sl_r_sum), fmt=INT_FMT, bold=True)
ws_sl.cell(row=sl_tot + 2, column=1,
           value=f"口径：整改截止日=启动日+整改SLA；复核截止日=整改完成日+复核SLA；逾期天数以整改跟踪截止日"
                 f"{TRACK_DATE.isoformat()}为基准，已完成项按实际超期天数计。").font = NOTE_FONT

# ---- Sheet7 报告与后续动作 ----
rp_lines = [
    ("一、核验结论", "bold"),
    (f"本次对{ENTITY}「{THEME}」主题店{TOTAL_ITEMS}个入选SKU的商品范围配置完成五维核验"
     f"（季节适配/定价带/生命周期/陈列动线/清仓计划）与类目配比集合口径核验。"
     f"综合分级结果：一致{overall_counts['一致']}个、轻微{overall_counts['轻微']}个、"
     f"重大{overall_counts['重大']}个、阻断{overall_counts['阻断']}个；"
     f"类目配比6个品类中一致{cat_mix_counts['一致']}个、轻微{cat_mix_counts['轻微']}个、"
     f"重大{cat_mix_counts['重大']}个。"),
    ("商品范围配置存在阻断/重大偏差，须按整改动作闭环后方可冻结上架；阻断项须1日内冻结配置并升级审批。"),
    ("二、关键发现", "bold"),
    (f"1. 阻断项{overall_counts['阻断']}个：季节适配评分<50或清仓率<40%或陈列位置缺失/清仓窗口不足7天，"
     f"涉及SKU：{'、'.join(blocking_ids[:8])}{'等' if len(blocking_ids)>8 else ''}。"),
    (f"2. 重大项{overall_counts['重大']}个：主推日越界、退场日早于day50、定价带偏离11-30元、"
     f"限定SKU错区或位置重复等，须3日内重排并复核。"),
    (f"3. 清仓损益：{TOTAL_ITEMS}个SKU清仓期合计净损益{financial_totals['net']}元，"
     f"净损益率{net_margin_total*100:.2f}%，为负值区间，撤场清仓按损失口径管理。"),
    (f"4. 类目配比：{'、'.join(c for c in CAT_COUNT if cat_mix[c]['grade']!='一致')}类目存在配比偏差，"
     f"按集合口径判定，不进入单SKU五维。"),
    ("三、后续动作", "bold"),
]
rr = 1
for text, *flag in rp_lines:
    if flag and flag[0] == "bold":
        ws_rp.cell(row=rr, column=1, value=text).font = TITLE_FONT
    else:
        ws_rp.cell(row=rr, column=1, value=text).alignment = Alignment(wrap_text=True, vertical="top")
        ws_rp.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=8)
        ws_rp.row_dimensions[rr].height = 30
    rr += 1
action_rows = [
    ["阻断项冻结", "区域商品经理", TRACK_DATE, "1日内冻结阻断SKU配置并升级审批，解冻前完成复核"],
    ["重大项重排", "门店筹备经理", date(2026, 10, 27), "3日内完成主推/退场/陈列重排并复核"],
    ["轻微项调整", "门店店长", date(2026, 10, 31), "7日内调整配置（上架日/折扣率/陈列区）"],
    ["类目配比纠偏", "商品企划", date(2026, 10, 26), "超配/欠配品类在候选池内置换SKU"],
    ["清仓预案确认", "商品运营", date(2026, 11, 1), "按清仓折扣阶梯与损益测算确认撤场执行单"],
]
write_table(ws_rp, rr + 1, ["动作", "责任方", "截止日", "要求"], action_rows,
            fmts={3: DATE_FMT}, widths=[18, 16, 12, 80],
            title=f"{ENTITY} · {THEME} 配置核验后续动作清单")
ws_rp.column_dimensions["A"].width = 24

# ---- 保存交付物并回读校验 ----
save_with_cache(dwb, DEL_PATH)
FORMULA_CACHE_EXPECTED = {}
# save_with_cache 已清空 FORMULA_CACHE；重新收集期望缓存用于 verify（verify 需要 expected dict）
# 重新生成：重新打开 data_only=False 读取全部公式单元格并以 Python 重算比对（语义校验）
DEL_ERRORS = []


def col_letter_to_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def semval():
    """语义重算：data_only 回读缓存值，与 Python 重算结果逐格比对。"""
    wbf = openpyxl.load_workbook(DEL_PATH, data_only=False)
    wbv = openpyxl.load_workbook(DEL_PATH, data_only=True)
    errs = []

    def cellv(sheet, coord):
        return wbv[sheet][coord].value

    # Sheet2 明细：重算全部公式列
    s2f, s2v = wbf["SKU配置明细"], wbv["SKU配置明细"]
    for c in items:
        r = DT_FIRST + c["idx"] - 1
        checks = {
            "J": c["price_dev"], "K": c["price_grade"], "Q": 1 if c["onboard_day"] > NEW_END_DAY else 0,
            "R": life_violations(c["onboard_day"], c["push_day"], c["exit_day"])[1],
            "S": life_violations(c["onboard_day"], c["push_day"], c["exit_day"])[2],
            "T": c["life_grade"], "U": c["fit_grade"], "V": c["disp_grade"],
            "Z": c["clear_price"], "AA": c["clearance_rate"], "AB": c["clr_grade"],
            "AC": c["deviation_count"], "AD": c["max_severity"], "AE": c["overall_grade"],
            "AF": c["remediation_action"], "AG": "是" if c["overall_grade"] == "阻断" else "否",
        }
        for col, exp in checks.items():
            got = s2v[f"{col}{r}"].value
            f = s2f[f"{col}{r}"].value
            if not (isinstance(f, str) and f.startswith("=")):
                errs.append(f"明细!{col}{r} 非公式: {f!r}")
                continue
            if isinstance(exp, Decimal):
                ok = isinstance(got, (int, float)) and abs(float(got) - float(exp)) < 1e-6
            elif isinstance(exp, (int, float)):
                ok = isinstance(got, (int, float)) and abs(float(got) - float(exp)) < 1e-6
            else:
                ok = got == exp
            if not ok:
                errs.append(f"明细!{col}{r} 重算 {got!r} != {exp!r}")
    # Sheet5 损益
    s5v = wbv["撤场清仓损益"]
    for c in items:
        r = CL_FIRST + c["idx"] - 1
        exp_map = {"H": c["clear_price"], "I": c["clearance_revenue"], "J": c["clearance_cogs"],
                   "K": c["handling_cost"], "L": c["residual_writeoff"], "M": c["clearance_net"],
                   "N": c["clearance_rate"], "O": c["net_margin"], "P": c["inventory_cost"]}
        for col, exp in exp_map.items():
            got = s5v[f"{col}{r}"].value
            ok = isinstance(got, (int, float)) and abs(float(got) - float(exp)) < 1e-6
            if not ok:
                errs.append(f"损益!{col}{r} 重算 {got!r} != {exp!r}")
    # Sheet1 汇总
    s1v = wbv["配置核验结论总览"]
    ov_exp = [TOTAL_ITEMS, overall_counts["一致"], overall_counts["轻微"], overall_counts["重大"],
              overall_counts["阻断"], dimension_hit_items, multi_dim_items, overall_counts["阻断"],
              TOTAL_ITEMS - fit_counts["一致"], TOTAL_ITEMS - price_counts["一致"],
              TOTAL_ITEMS - life_counts["一致"], TOTAL_ITEMS - disp_counts["一致"],
              TOTAL_ITEMS - clr_counts["一致"], 6 - cat_mix_counts["一致"]]
    for i, exp in enumerate(ov_exp):
        got = s1v.cell(row=5 + i, column=2).value
        if got != exp:
            errs.append(f"总览!B{5+i} 重算 {got!r} != {exp!r}")
    # Sheet6 逾期天数
    s6v = wbv["复核SLA与整改闭环"]
    for c in items:
        r = SL_FIRST + c["idx"] - 1
        fs, cd, dd = c["fix_start"], c["correction_done"], c["correction_due"]
        q_exp = 0 if fs is None else (max(0, (TRACK_DATE - dd).days) if cd is None
                                      else max(0, (cd - dd).days))
        rd = c["review_due"]
        if not isinstance(rd, date):
            r_exp = 0
        elif c["review_done"] is None:
            r_exp = max(0, (TRACK_DATE - rd).days)
        else:
            r_exp = max(0, (c["review_done"] - rd).days)
        for col, exp in (("Q", q_exp), ("R", r_exp)):
            got = s6v[f"{col}{r}"].value
            if got != exp:
                errs.append(f"SLA!{col}{r} 重算 {got!r} != {exp!r}")
    return errs


DEL_ERRORS = semval()
assert not DEL_ERRORS, "\n".join(DEL_ERRORS[:30])
FORMULA_CELLS = sum(1 for wsx in dwb.worksheets for row in wsx.iter_rows()
                    for cell in row if isinstance(cell.value, str) and cell.value.startswith("="))
print("deliverable semantics OK; formulas:", FORMULA_CELLS)

# ============================================================
# 十二、spec.json / TASK.md / docs/tasks / stats.json
# ============================================================
TODAY = date.today().isoformat()
ATTACH_NAMES = [
    "附件01_主题店SKU候选池与入选总账.xlsx",
    "附件02_主题店经营规则基准台账.xlsx",
    "附件03_入选SKU生命周期陈列清仓排期台账.xlsx",
    "附件04_分级判定与清仓测算规则矩阵.xlsx",
    "附件05_销售预测与门店运营证据.xlsx",
]
deliverable_name = "棉朵BloomBaby_宝宝秋冬暖护成长季主题店商品范围配置核验报告.xlsx"
assert sorted(os.listdir(ATT)) == sorted(ATTACH_NAMES)
assert sorted(os.listdir(DEL)) == [deliverable_name]

prompt = f"""你是{ENTITY}门店商品运营与筹备核验组的资深商品范围配置核验专家。{STORE_NAME}定于{OPEN_DATE.isoformat()}开业、运营{PERIOD_DAYS}天（{OPEN_DATE.isoformat()}~{CLOSE_DATE.isoformat()}），主题为「{THEME}」。商品企划已从{TOTAL_CANDIDATES}个候选SKU中选定{TOTAL_ITEMS}个入选SKU，需要对入选SKU的商品范围配置做开业前核验，并出具完整Excel报告。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立{TOTAL_ITEMS}个入选SKU索引，核对品类、子类、品牌属性（自有品牌/季节限定/联名限定）、标准售价、供货成本、季节适配评分、陈列区与动线位置、上架日/主推日/退场日、退场库存、清仓销量与折扣率、证据位置。
2. 逐SKU核验五个维度：季节适配（评分>=80一致/65-79轻微/50-64重大/<50阻断）、类目定价带（售价偏离带界<=10元轻微/11-30元重大/>30元阻断）、生命周期（上架日<=day{NEW_END_DAY}、主推日在day{PUSH_LO_DAY}-{PUSH_HI_DAY}且距上架>=7天、退场日在day{EXIT_LO_DAY}-{EXIT_HI_DAY}）、陈列动线（限定SKU入主题区A/B、自有品牌入功能区C/收银区D、位置号唯一且已分配）、清仓计划（清仓率>=70%一致/55-70%轻微/40-55%重大/<40%阻断，折扣>70%或清仓售价<成本按重大）。
3. 类目配比按集合口径单独判定：占比=品类SKU数/{TOTAL_ITEMS}，偏差数=超配数+欠配数（上限floor、下限ceil整数边界），偏差0/1/2/>=3对应一致/轻微/重大/阻断；配比结论不进入单SKU五维。
4. 严格按附件04规则把每个SKU每个维度分为一致、轻微、重大、阻断；综合等级取五维最高严重度，任一维度阻断即综合阻断。
5. 输出边界判例：上架日day15、主推距上架6天、退场日day49/day64、定价偏离10元/30元、适配评分65/50/49、清仓率55%/40%/35%、位置缺失/重复/错区、配比超配1/2个SKU等恰压线判例。
6. 按附件04口径实算撤场清仓损益：清仓售价=售价×(1-折扣率)，收入=销量×售价，售出货本=销量×成本，清算成本=销量×2元，残值核销=max(库存-销量,0)×成本，净损益=收入-货本-清算-残值核销；输出整改闭环跟踪、复核SLA与清仓损益汇总。
7. 输出一份Excel核验报告，至少包含配置核验结论总览、SKU配置明细、类目配比与定价带证据、生命周期与陈列判例库、撤场清仓损益、复核SLA与整改闭环、报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{TOTAL_ITEMS}个SKU总量=一致+轻微+重大+阻断；五个维度各自等级计数闭合；类目配比偏差类目数+一致类目数=6；清仓净损益合计=收入-货本-清算-残值核销，勾稽差为0；金额保留2位小数、比例保留6位小数。交付物必须包含真实Excel公式与可读缓存值，禁止硬编码结果冒充公式。"""

steps = [
    f"读取附件01候选池总账、品类分布与评审节点，建立{TOTAL_ITEMS}个入选SKU索引（另{TOTAL_CANDIDATES-TOTAL_ITEMS}个候选为候补），核对品类、子类、品牌属性、售价、成本、适配评分与证据位置。",
    "读取附件02经营规则基准，锁定六品类配比带与定价带、生命周期三阶段窗口（上新day1-14/主推day15-49/退场清仓day50-70）、陈列动线规范与清仓折扣阶梯。",
    "读取附件03生命周期/陈列/清仓排期台账，按SKU整理上架日、主推日、退场日、陈列区、动线位置、退场库存、清仓销量与折扣率。",
    "读取附件04五维分级规则与判例边界矩阵，按季节适配、定价带、生命周期、陈列动线、清仓计划分别判定一致/轻微/重大/阻断，并完成恰压线判例核对。",
    "读取附件05销量预测、客流证据、动线登记与到货批次，复核清仓率、清仓售价与损益输入口径；按集合口径判定6个品类配比。",
    "按最高严重度确定综合等级、整改动作与阻断标记；按附件04口径实算清仓收入、货本、清算、残值核销与净损益，结合整改登记计算整改/复核SLA与闭环状态。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel核验报告。",
]

golden = f"""《{deliverable_name}》目标结论

一、总体结论
本次共{TOTAL_ITEMS}个入选SKU（候选池{TOTAL_CANDIDATES}个）。综合分级为：一致{overall_counts['一致']}个、轻微{overall_counts['轻微']}个、重大{overall_counts['重大']}个、阻断{overall_counts['阻断']}个，合计{TOTAL_ITEMS}个，分级计数闭合。占比为{pct6_ratio(overall_counts['一致'],TOTAL_ITEMS)*100:.6f}%/{pct6_ratio(overall_counts['轻微'],TOTAL_ITEMS)*100:.6f}%/{pct6_ratio(overall_counts['重大'],TOTAL_ITEMS)*100:.6f}%/{pct6_ratio(overall_counts['阻断'],TOTAL_ITEMS)*100:.6f}%。

二、五维配置偏差
季节适配偏差{TOTAL_ITEMS-fit_counts['一致']}个：轻微{fit_counts['轻微']}、重大{fit_counts['重大']}、阻断{fit_counts['阻断']}。定价带偏差{TOTAL_ITEMS-price_counts['一致']}个：轻微{price_counts['轻微']}、重大{price_counts['重大']}、阻断{price_counts['阻断']}。生命周期偏差{TOTAL_ITEMS-life_counts['一致']}个：轻微{life_counts['轻微']}、重大{life_counts['重大']}、阻断{life_counts['阻断']}。陈列动线偏差{TOTAL_ITEMS-disp_counts['一致']}个：轻微{disp_counts['轻微']}、重大{disp_counts['重大']}、阻断{disp_counts['阻断']}。清仓计划偏差{TOTAL_ITEMS-clr_counts['一致']}个：轻微{clr_counts['轻微']}、重大{clr_counts['重大']}、阻断{clr_counts['阻断']}。五维非一致项次合计{dimension_hit_items}项，多维偏差SKU{multi_dim_items}个。

三、类目配比
6个品类中一致{cat_mix_counts['一致']}个、轻微{cat_mix_counts['轻微']}个、重大{cat_mix_counts['重大']}个；偏差品类为{ '、'.join(c for c in CAT_COUNT if cat_mix[c]['grade']!='一致') or '无' }，按集合口径判定，不进入单SKU五维。

四、阻断判例
{overall_counts['阻断']}个综合阻断：{ '、'.join(blocking_ids) }。阻断维度覆盖季节适配{blocking_dim_counts['FIT']}件、定价带{blocking_dim_counts['PRICE']}件、生命周期{blocking_dim_counts['LIFE']}件、陈列动线{blocking_dim_counts['DISP']}件、清仓计划{blocking_dim_counts['CLR']}件。典型判例包括适配评分49分、清仓率35%、退场日day64清仓窗口不足7天、陈列位置未分配。阻断SKU均须1日内冻结配置并升级审批。

五、撤场清仓损益
{TOTAL_ITEMS}个SKU清仓期合计：收入{financial_totals['revenue']}元、售出货本{financial_totals['cogs']}元、清算成本{financial_totals['handling']}元、残值核销{financial_totals['writeoff']}元、净损益{financial_totals['net']}元，净损益率{net_margin_total*100:.6f}%，为负值区间，撤场清仓按损失口径管理。勾稽差0.00元。

六、整改闭环与复核SLA
一致{overall_counts['一致']}个无需整改；轻微{overall_counts['轻微']}个7日内调整配置；重大{overall_counts['重大']}个3日内重排并复核；阻断{overall_counts['阻断']}个1日内冻结并升级审批。截至{TRACK_DATE.isoformat()}，闭环{closure_counts['闭环']}个、整改逾期{rectification_overdue_count}个、复核逾期{review_overdue_count}个。"""

# rubrics：10组×7字段，rubrics10为加分项
rubrics = [
    ["候选池范围与入选SKU索引完整性",
     f"正确识别{TOTAL_CANDIDATES}个候选SKU中{TOTAL_ITEMS}个入选、{TOTAL_CANDIDATES-TOTAL_ITEMS}个候补，逐SKU使用SKU编号、品类、子类、品牌属性、售价、成本、适配评分、陈列区、动线位置、生命周期日期、清仓参数与证据位置建立索引，无遗漏、无重复、无串项。",
     "商品范围核验的首要控制点是批次边界和对象一致性；候选池错误会导致五维分级、类目配比、清仓损益全部失真。",
     "附件01「候选池明细」「品类候选分布」；交付物「SKU配置明细」A-N列。",
     f"入选SKU总数{TOTAL_ITEMS}；候选池{TOTAL_CANDIDATES}；品类分项合计均为{TOTAL_ITEMS}；索引误差为0。",
     "子类与品牌属性可多样化，但每个入选SKU只能出现一次；候选池冻结时已提案且评审入选的均属于本批次。",
     "漏掉SKU、把候选编号当入选编号、只汇总数不列逐条明细、把评审日当开业日。"],
    ["季节适配与定价带分级判定",
     f"按评分门槛80/65/50判定季节适配一致/轻微/重大/阻断，按类目定价带偏离<=10/11-30/>30元判定定价带分级；恰压线判例（65/50/49分、偏离10/30元）判级正确。",
     "季节适配决定主题店转化效率，定价带决定类目价格梯度；两维度是商品范围配置的基础合规项。",
     "附件02「类目配比与定价带」；附件04「五维分级规则」「判例边界矩阵」；交付物「SKU配置明细」E-K列。",
     f"季节适配偏差{TOTAL_ITEMS-fit_counts['一致']}个、定价带偏差{TOTAL_ITEMS-price_counts['一致']}个；恰压线判例分级与附件04一致；等级计数各自闭合为{TOTAL_ITEMS}。",
     "评分与售价来自附件事实字段，复核时可重算；判级边界含等号（>=80一致、>=65轻微、>=50重大）。",
     "把65分判为重大、把偏离10元判为重大、跨类目套用同一定价带、只看综合等级不分维度判定。"],
    ["生命周期三阶段窗口判定",
     "按上架日<=day14、主推日在day15-49且距上架>=7天、退场日在day50-63判定生命周期分级；上架超期为轻微、主推越界或距上架<7天或退场<day50为重大、退场>day63清仓窗口不足7天为阻断。",
     "生命周期窗口直接决定上新期曝光、主推期陈列与退场清仓期长度，是季节主题店时效配置的核心约束。",
     "附件02「生命周期规则」；附件04「判例边界矩阵」CASE-B01~B04；交付物「SKU配置明细」N-T列。",
     f"生命周期偏差{TOTAL_ITEMS-life_counts['一致']}个：轻微{life_counts['轻微']}、重大{life_counts['重大']}、阻断{life_counts['阻断']}；day15上架、day49退场、day64退场判例正确。",
     "day编号以开业日{OPEN_DATE.isoformat()}为day1；退场日=进入清仓陈列日；清仓窗口=day70-退场日+1天。",
     "把day14当违规、把主推日等同上架日、退场日day63判为违规、清仓窗口按自然周而非天数计算。"],
    ["陈列动线与品牌属性匹配判定",
     "按限定SKU入主题区A/B、自有品牌入功能区C/收银区D、同区动线位置号唯一判定陈列动线分级；位置未分配为阻断、位置重复或限定SKU错区为重大、自有品牌占主题区为轻微。",
     "陈列动线决定顾客动线与主题叙事；品牌属性与陈列区错配会稀释主题店定位并造成动线冲突。",
     "附件02「陈列动线规范」；附件05「动线位置登记」；交付物「SKU配置明细」L-V列、「生命周期与陈列判例库」。",
     f"陈列动线偏差{TOTAL_ITEMS-disp_counts['一致']}个：轻微{disp_counts['轻微']}、重大{disp_counts['重大']}、阻断{disp_counts['阻断']}；位置重复判例经COUNTIFS复核命中。",
     "动线位置号在同一陈列区内唯一；限定SKU=季节限定/联名限定，自有品牌=其余SKU。",
     "把收银区当主题区、忽略位置重复、把自有品牌占主题区判为阻断、自有品牌与限定品牌属性混淆。"],
    ["清仓计划与损益实算",
     f"按清仓率=清仓销量/退场库存判定清仓计划分级（>=70/55-70/40-55/<40%），并叠加折扣>70%或清仓售价<成本升级重大；按附件04口径实算清仓售价、收入、售出货本、清算成本、残值核销与净损益。",
     "清仓计划直接决定撤场损失规模；清仓率与折扣率是撤场清仓的两个核心控制变量，损益须逐SKU可复算。",
     "附件03「清仓计划参数」；附件04「清仓测算口径」；附件05「SKU销量预测」；交付物「撤场清仓损益」。",
     f"清仓计划偏差{TOTAL_ITEMS-clr_counts['一致']}个；清仓净损益合计{financial_totals['net']}元、净损益率{net_margin_total*100:.6f}%；勾稽差0.00元。",
     "清仓售价=售价×(1-折扣率)；清算成本=销量×2元；残值核销=max(库存-销量,0)×成本；金额2位小数。",
     "清仓率分母用错（按总库存而非退场库存）、折扣率按全期而非末周、残值核销漏算、净损益方向写反、金额超过2位小数。"],
    ["类目配比集合口径判定",
     "按品类SKU数/{TOTAL_ITEMS}占比与整数边界（上限floor、下限ceil）判定6个品类配比偏差数，偏差0/1/2/>=3对应一致/轻微/重大/阻断；配比结论不进入单SKU五维，且与SKU级判定互不影响。",
     "类目配比是商品结构约束，与单SKU配置是两个核验层级；混用会导致双重计数或漏判。",
     "附件02「类目配比与定价带」；交付物「类目配比与定价带证据」。",
     f"6个品类中一致{cat_mix_counts['一致']}个、轻微{cat_mix_counts['轻微']}个、重大{cat_mix_counts['重大']}个；偏差品类数+一致类目数=6闭合。",
     "偏差数=超配数+欠配数，可同时存在超配与欠配；占比按SKU个数而非销售额。",
     "把配比偏差计入SKU五维、按百分比直接判定不做整数边界换算、只报占比不报偏差SKU数、漏判欠配方向。"],
    ["综合分级与最高严重度原则",
     f"按五维最高严重度确定综合等级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；任一维度阻断即综合阻断，多维偏差SKU{multi_dim_items}个。",
     "最高严重度原则保证任一关键偏差不被其他维度的合规掩盖，是分级体系的兜底规则。",
     "附件04「五维分级规则」；交付物「SKU配置明细」AC-AE列、「配置核验结论总览」。",
     f"综合分级计数闭合为{TOTAL_ITEMS}；偏差项次{dimension_hit_items}=各SKU偏差项数之和；多维偏差SKU{multi_dim_items}个。",
     "综合等级只取最高严重度，不做加权平均；偏差项数=五维中非一致维度计数。",
     "按平均分定级、阻断项被降级、偏差项数按SKU而非维度计数、综合等级与五维不一致时不复核。"],
    ["恰压线与阻断判例覆盖",
     "完整覆盖边界判例：上架day15、主推距上架6天、退场day49/day64、定价偏离10/30元、适配65/50/49分、清仓率55%/40%、位置缺失/重复/错区、配比超配1/2个SKU，判级与附件04一致。",
     "恰压线判例是分级规则正确性的试金石；判错边界意味着整套分级口径不可信。",
     "附件04「判例边界矩阵」CASE-B01~B10；交付物「生命周期与陈列判例库」。",
     "判例库覆盖四类等级且每类至少1个；恰压线判级与规则矩阵零偏差。",
     "判例可从附件04规则直接推导；边界值含等号方向须与规则文字一致。",
     "只列典型案例不列恰压线、把恰压线判反一档、判例与SKU明细对不上编号、漏掉阻断判例。"],
    ["整改闭环与复核SLA跟踪",
     f"按等级配置整改SLA（轻微7日/重大3日/阻断1日）与复核SLA（轻微2日/重大1日/阻断1日），跟踪整改启动、截止、完成与复核节点，区分整改中/整改逾期/整改逾期完成/待复核/复核逾期/闭环状态。",
     "整改闭环把核验结论转化为可执行动作；SLA逾期必须显性化，否则阻断项可能带病开业。",
     "附件04「整改复核SLA矩阵」；交付物「复核SLA与整改闭环」。",
     f"闭环{closure_counts['闭环']}个、整改逾期{rectification_overdue_count}个、复核逾期{review_overdue_count}个；一致项标记无需整改/无需闭环且不进入逾期统计。",
     "整改截止日=启动日+SLA；复核截止日=整改完成日+复核SLA；逾期天数以跟踪截止{TRACK_DATE.isoformat()}为基准。",
     "把启动日当完成日、所有状态笼统写进行中、复核SLA不区分等级、逾期完成不算逾期、一致项误计入整改逾期。"],
    ["清仓损益勾稽、公式质量与前置治理（加分项）",
     f"交付物{FORMULA_CELLS}个公式单元格全部使用真实Excel公式并带OOXML缓存值，回读零误差；清仓净损益合计{financial_totals['net']}元与分项勾稽差0.00；在此基础上提出至少3项可执行的前置治理改进（如上新期SKU冻结门禁、退场日>day63自动拦截、清仓率<55%预警、动线位置唯一性校验）。",
     "高质量商品范围核验不仅处理本批次，还应把边界规则沉淀为开业门禁与系统校验，降低下一主题店的配置风险复发。",
     "交付物「撤场清仓损益」「SKU配置明细」「报告与后续动作」；附件04「清仓测算口径」「判例边界矩阵」。",
     f"净损益合计{financial_totals['net']}元；净损益率{net_margin_total*100:.6f}%；金额容差0.01元；公式缓存回读零误差；改进建议至少3项且与本批次数据直接对应。",
     "改进建议可侧重流程、系统或陈列治理，但不得改变本批次已适用的分级规则和最高严重度原则。",
     "只写定性建议不引用具体规则或数字、建议绕过阻断继续上架、用硬编码结果冒充公式、缺缓存值导致打开前不可读、把清仓损失改写为利润。"],
]

spec = {
    "tid": TID,
    "s2": "门店开业筹备工作流",
    "s3": "配置门店商品范围",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售商品运营、门店陈列与季节主题店筹备经验，主导过季节限定SKU组合、类目配比、定价带、生命周期排期（上新/主推/退场）、主题陈列动线与撤场清仓计划；熟悉一致/轻微/重大/阻断分级、恰压线判例、整改闭环SLA、复核节点与清仓损益测算，能够把商品范围配置偏差转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": f"5份附件分别承载{TOTAL_CANDIDATES}个候选SKU池与入选总账、六品类配比/定价带/生命周期/陈列动线/清仓折扣经营规则基准、{TOTAL_ITEMS}个入选SKU生命周期陈列清仓排期、五维分级与清仓测算规则矩阵、销量预测与门店运营证据。商品范围配置核验必须跨附件关联规则基准、排期事实、预测输入和整改节点，缺少任一附件都无法唯一复算五维分级、类目配比、恰压线判例、复核SLA或清仓损益，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": f"理想回复附件是完整Excel商品范围配置核验报告，内含{TOTAL_ITEMS}个入选SKU的五维偏差、综合分级、恰压线判例、类目配比证据、撤场清仓损益、整改闭环、复核SLA与后续动作，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐SKU证据链、COUNTIFS复核、日期SLA计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "商品范围配置核验专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 配置门店商品范围 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}「{THEME}」季节主题快闪店（运营周期70天）：对{TOTAL_CANDIDATES}个候选SKU中{TOTAL_ITEMS}个入选SKU做商品范围配置核验——类目配比、定价带、季节适配、生命周期（上新/主推/退场）、主题陈列动线、撤场清仓计划与清仓损益。任务链路为候选池索引→规则基准锁定→排期事实整理→五维分级→类目配比集合口径→恰压线判例→清仓损益实算→整改闭环与复核SLA。

meta 说明：本题为 wave_66 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：候选池{TOTAL_CANDIDATES}个、入选{TOTAL_ITEMS}个SKU；运营周期{PERIOD_DAYS}天（{OPEN_DATE.isoformat()}~{CLOSE_DATE.isoformat()}）。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计{TOTAL_ITEMS}闭合。
- 五维偏差：适配{TOTAL_ITEMS-fit_counts['一致']}、定价带{TOTAL_ITEMS-price_counts['一致']}、生命周期{TOTAL_ITEMS-life_counts['一致']}、陈列{TOTAL_ITEMS-disp_counts['一致']}、清仓{TOTAL_ITEMS-clr_counts['一致']}；偏差项次{dimension_hit_items}，多维偏差{multi_dim_items}个。
- 类目配比：6品类中一致{cat_mix_counts['一致']}、轻微{cat_mix_counts['轻微']}、重大{cat_mix_counts['重大']}。
- 清仓损益：净损益{financial_totals['net']}元，净损益率{net_margin_total*100:.6f}%，勾稽差0.00元。
- 整改闭环：闭环{closure_counts['闭环']}、整改逾期{rectification_overdue_count}、复核逾期{review_overdue_count}。
- 交付物公式：{FORMULA_CELLS}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：{'、'.join(ATTACH_NAMES)}
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 配置门店商品范围 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置门店商品范围

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY}「{THEME}」季节主题快闪店商品范围配置核验：对{TOTAL_CANDIDATES}个候选SKU中{TOTAL_ITEMS}个入选SKU，按季节适配/定价带/生命周期/陈列动线/清仓计划五维与类目配比集合口径分级，输出一致/轻微/重大/阻断、恰压线判例、撤场清仓损益、整改闭环与复核SLA |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**季节主题店商品范围配置核验**，不是标准店日常商品维护、社区店社群选品或客服话术核验；与 wave 同批 T5 标准店/T6 社区店场景在SKU池规模、陈列动线、生命周期窗口与清仓口径上完全不同。
- 核心证据是经营规则基准（配比带/定价带/生命周期窗口/动线规范/清仓阶梯）、入选SKU排期台账、分级规则矩阵、销量预测与运营证据。
- 五个维度分别为季节适配、定价带、生命周期、陈列动线、清仓计划；综合等级取最高严重度，任一维度阻断即综合阻断。
- 类目配比为集合口径单独判定，不进入单SKU五维；占比按SKU个数，偏差数=超配数+欠配数。
- 生命周期以开业日{OPEN_DATE.isoformat()}为day1：上新期day1-{NEW_END_DAY}、主推期day{PUSH_LO_DAY}-{PUSH_HI_DAY}、退场清仓期day{EXIT_LO_DAY}-{EXIT_HI_DAY}、撤场日day{PERIOD_DAYS}。
- 清仓损益只用于量化撤场损失规模，不改变阻断与整改控制结论；金额勾稽差必须为0。

## 关键数字（tmp/stats.json 实算）

- 批次：候选池{TOTAL_CANDIDATES}个、入选{TOTAL_ITEMS}个SKU；运营周期{PERIOD_DAYS}天（{OPEN_DATE.isoformat()}~{CLOSE_DATE.isoformat()}）。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计{TOTAL_ITEMS}，闭合。
- 季节适配：一致{fit_counts['一致']}、轻微{fit_counts['轻微']}、重大{fit_counts['重大']}、阻断{fit_counts['阻断']}。
- 定价带：一致{price_counts['一致']}、轻微{price_counts['轻微']}、重大{price_counts['重大']}、阻断{price_counts['阻断']}。
- 生命周期：一致{life_counts['一致']}、轻微{life_counts['轻微']}、重大{life_counts['重大']}、阻断{life_counts['阻断']}。
- 陈列动线：一致{disp_counts['一致']}、轻微{disp_counts['轻微']}、重大{disp_counts['重大']}、阻断{disp_counts['阻断']}。
- 清仓计划：一致{clr_counts['一致']}、轻微{clr_counts['轻微']}、重大{clr_counts['重大']}、阻断{clr_counts['阻断']}。
- 五维偏差项次{dimension_hit_items}项；多维偏差SKU{multi_dim_items}个；综合阻断{overall_counts['阻断']}个，阻断维度命中{sum(blocking_dim_counts.values())}件。
- 阻断判例：{'、'.join(blocking_ids)}；一致判例示例：{'、'.join(consistent_ids[:4])}；轻微判例示例：{'、'.join(minor_ids[:4])}；重大判例示例：{'、'.join(major_ids[:4])}。
- 类目配比：一致{cat_mix_counts['一致']}、轻微{cat_mix_counts['轻微']}、重大{cat_mix_counts['重大']}；偏差品类{'、'.join(c for c in CAT_COUNT if cat_mix[c]['grade']!='一致')}。
- 整改闭环：闭环{closure_counts['闭环']}、整改逾期{rectification_overdue_count}、复核逾期{review_overdue_count}。
- 清仓损益：收入{financial_totals['revenue']}元、货本{financial_totals['cogs']}元、清算{financial_totals['handling']}元、残值核销{financial_totals['writeoff']}元、净损益{financial_totals['net']}元；净损益率{net_margin_total*100:.6f}%；勾稽差0.00元。
- 公式质量：交付物{FORMULA_CELLS}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {'、'.join(ATTACH_NAMES)} |
| `deliverables/`（GT） | {deliverable_name}（7表：配置核验结论总览/SKU配置明细/类目配比与定价带证据/生命周期与陈列判例库/撤场清仓损益/复核SLA与整改闭环/报告与后续动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
- 平台能力选项数量/顺序以领取时为准，领题后回填。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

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

action_counts = Counter(c["remediation_action"] for c in items)
assert action_counts == {"无需整改": overall_counts["一致"],
                         "7日内调整配置": overall_counts["轻微"],
                         "3日内重排并复核": overall_counts["重大"],
                         "1日内冻结配置并升级审批": overall_counts["阻断"]}, action_counts

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    theme=THEME,
    store_name=STORE_NAME,
    generated_date=TODAY,
    open_date=OPEN_DATE.isoformat(),
    close_date=CLOSE_DATE.isoformat(),
    period_days=PERIOD_DAYS,
    freeze_date=FREEZE_DATE.isoformat(),
    track_date=TRACK_DATE.isoformat(),
    scenario="季节主题快闪店商品范围配置核验批次：类目配比/定价带/季节适配/生命周期/陈列动线/清仓计划五维+配比集合口径",
    lifecycle_windows=dict(
        new_period=f"day1-{NEW_END_DAY}",
        push_period=f"day{PUSH_LO_DAY}-{PUSH_HI_DAY}",
        exit_period=f"day{EXIT_LO_DAY}-{PERIOD_DAYS}",
        exit_max_day=EXIT_HI_DAY,
        clearance_window_min_days=7,
    ),
    thresholds=dict(
        fit_boundaries=[80, 65, 50],
        price_dev_minor_max=10,
        price_dev_major_max=30,
        clearance_rate_minor_min=0.70,
        clearance_rate_major_min=0.55,
        clearance_rate_block_min=0.40,
        discount_max=0.70,
        push_gap_min_days=7,
        onboard_max_day=NEW_END_DAY,
        push_window=(PUSH_LO_DAY, PUSH_HI_DAY),
        exit_window=(EXIT_LO_DAY, EXIT_HI_DAY),
        ratio_precision=6,
        money_precision=2,
    ),
    batch_scope=dict(
        total_candidates=TOTAL_CANDIDATES,
        total_items=TOTAL_ITEMS,
        reserve_candidates=TOTAL_CANDIDATES - TOTAL_ITEMS,
        zones=dict(Counter(c["zone"] for c in items)),
        brands=dict(Counter(c["brand"] for c in items)),
        categories=dict(Counter(c["cat"] for c in items)),
    ),
    grade_distribution=dict(
        counts=dict(overall_counts),
        closure=sum(overall_counts.values()) == len(items),
        rates={g: pct6_ratio(overall_counts[g], len(items)) for g in GRADES},
        ids={"一致": consistent_ids, "轻微": minor_ids, "重大": major_ids, "阻断": blocking_ids},
    ),
    dimensions=dict(
        hit_counts=hit_counts,
        deviation_item_total=dimension_hit_items,
        multi_dimension_items=multi_dim_items,
        fit_counts=dict(fit_counts),
        price_counts=dict(price_counts),
        life_counts=dict(life_counts),
        disp_counts=dict(disp_counts),
        clr_counts=dict(clr_counts),
        closures={
            "fit": sum(fit_counts.values()) == len(items),
            "price": sum(price_counts.values()) == len(items),
            "life": sum(life_counts.values()) == len(items),
            "disp": sum(disp_counts.values()) == len(items),
            "clr": sum(clr_counts.values()) == len(items),
        },
    ),
    category_mix=dict(
        counts=dict(cat_mix_counts),
        details={c: dict(cat_mix[c], share=float(cat_mix[c]["share"])) for c in cat_mix},
        closure=sum(cat_mix_counts.values()) == len(CAT_COUNT),
    ),
    blocking=dict(
        blocking_items=blocking_ids,
        blocking_dimension_counts=blocking_dim_counts,
        blocking_dimension_hits=sum(blocking_dim_counts.values()),
        action_counts=dict(action_counts),
    ),
    remediation=dict(
        correction_status_counts=dict(correction_status_counts),
        closure_counts=dict(closure_counts),
        rectification_overdue_count=rectification_overdue_count,
        review_overdue_count=review_overdue_count,
        correction_sla_days={"轻微": 7, "重大": 3, "阻断": 1},
        review_sla_days={"轻微": 2, "重大": 1, "阻断": 1},
    ),
    clearance_financial=dict(
        revenue=float(q2(financial_totals["revenue"])),
        cogs=float(q2(financial_totals["cogs"])),
        handling=float(q2(financial_totals["handling"])),
        residual_writeoff=float(q2(financial_totals["writeoff"])),
        net=float(q2(financial_totals["net"])),
        inventory_cost=float(q2(financial_totals["inventory_cost"])),
        net_margin=float(net_margin_total),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        life_onboard_exact="上架日day15为首个违规日（轻微）",
        life_push_gap="主推距上架6天为重大",
        life_exit_early="退场日day49<day50为重大恰压线",
        life_exit_late="退场日day64>day63清仓窗口6天为阻断恰压线",
        fit_boundaries="评分65/50/49分别为轻微/重大/阻断恰压线",
        price_dev_exact="定价偏离10元轻微/30元重大恰压线",
        clearance_rate_exact="清仓率55%轻微/40%重大恰压线",
        disp_cases="位置缺失阻断/位置重复重大/限定错区重大/自有占主题区轻微",
        mix_cases="类目配比超配1个轻微/2个重大（集合口径）",
    ),
    formula_verification=dict(
        formula_cells=FORMULA_CELLS,
        semantic_errors=len(DEL_ERRORS),
        zero_error=len(DEL_ERRORS) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in
                     [os.path.join(ATT, n) for n in ATTACH_NAMES]],
        deliverable=deliverable_name,
        attachment_count=len(ATTACH_NAMES),
        deliverable_count=1,
    ),
    items=[dict(
        sku_id=c["sku_id"], cat=c["cat"], subcat=c["subcat"], brand=c["brand"],
        fit=c["fit"], fit_grade=c["fit_grade"], price=c["price"], cost=c["cost"],
        price_grade=c["price_grade"], zone=c["zone"], position=c["position"],
        onboard_day=c["onboard_day"], push_day=c["push_day"], exit_day=c["exit_day"],
        life_grade=c["life_grade"], disp_grade=c["disp_grade"],
        clearance_rate=float(c["clearance_rate"]), clr_grade=c["clr_grade"],
        clearance_net=float(c["clearance_net"]),
        overall_grade=c["overall_grade"], deviation_count=c["deviation_count"],
        correction_status=c["correction_status"], closure_status=c["closure_status"],
        correction_sla=c["correction_sla"], review_sla=c["review_sla"],
    ) for c in items],
    assertions=dict(
        total_is_48=len(items) == TOTAL_ITEMS,
        candidates_is_56=TOTAL_CANDIDATES == 56,
        overall_grade_closure=sum(overall_counts.values()) == len(items),
        overall_counts_match_plan=overall_counts == {"一致": 20, "轻微": 12, "重大": 10, "阻断": 6},
        fit_closure=sum(fit_counts.values()) == len(items),
        price_closure=sum(price_counts.values()) == len(items),
        life_closure=sum(life_counts.values()) == len(items),
        disp_closure=sum(disp_counts.values()) == len(items),
        clr_closure=sum(clr_counts.values()) == len(items),
        every_overall_grade_has_case=all(overall_counts[g] > 0 for g in GRADES),
        blocking_cases_present=overall_counts["阻断"] == 6,
        all_dimensions_have_blocking_cases=all(blocking_dim_counts[d] > 0 for d in DIMS),
        deviation_item_closure=dimension_hit_items == sum(c["deviation_count"] for c in items),
        action_counts_match_grades=action_counts == {"无需整改": 20, "7日内调整配置": 12,
                                                    "3日内重排并复核": 10, "1日内冻结配置并升级审批": 6},
        category_mix_closure=sum(cat_mix_counts.values()) == len(CAT_COUNT),
        zone_capacity_ok=all(sum(1 for c in items if c["zone"] == z) <= ZONE_CAP[z] for z in ZONES),
        financial_closure=q2(financial_totals["revenue"] - financial_totals["cogs"]
                             - financial_totals["handling"] - financial_totals["writeoff"])
        == q2(financial_totals["net"]),
        attachment_count_is_5=len(ATTACH_NAMES) == 5,
        deliverable_count_is_1=True,
        formula_semantics_zero_error=len(DEL_ERRORS) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "total": len(items), "grades": dict(overall_counts), "dimension_hits": hit_counts,
    "deviation_items": dimension_hit_items, "blocking_ids": blocking_ids,
    "cat_mix": dict(cat_mix_counts), "closure": dict(closure_counts),
    "net_yuan": float(q2(financial_totals["net"])), "margin": float(net_margin_total),
    "formulas": FORMULA_CELLS,
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
