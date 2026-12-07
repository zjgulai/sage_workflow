#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037508730703657 客户流失预警与召回工作流 > 筛选高风险客户（P2，meta_hit=false）
场景：棉朵BloomBaby 2026Q1 全量会员流失风险评分卡——会员池账户口径过滤、
      六特征加权评分（沉睡天数/近12月订单频次/客单价/累计消费/投诉记录/会员等级）、
      风险分级（高/中/低，恰等于下限归高一档）、阈值判定与全量分级名单输出。
      与同波 T7 区隔：本题=全量会员池评分分级名单；T7=在预警名单基础上剔除
      已召回/在途订单/客诉中客户后的可触达精筛名单，本题不做剔除只做评分分级。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import itertools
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

TID = "7709037508730703657"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SNAPSHOT = date(2026, 3, 31)          # 评分基准日
WINDOW_START = date(2025, 4, 1)      # 近12月窗口起点（含）
WINDOW_END = SNAPSHOT                # 近12月窗口终点（含）
POOL_TOTAL = 210                     # 会员主数据总记录数
ELIGIBLE_TOTAL = 200                 # 账户状态=正常的有效评分会员数
PERIOD_LABEL = "2026Q1"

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
SCORE_FMT = "0.00"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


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
# 二、评分模型定义（六特征加权 + 分档阈值 + 等级判定）
# ============================================================
# 特征：code, 名称, 权重, 数据口径, 分档方向
FEATURES = [
    ("F1", "沉睡天数", Decimal("0.20"), "评分基准日-最近购买日期（天，含当日为0）", "天数越大风险越高"),
    ("F2", "近12月订单频次", Decimal("0.20"), "近12月有效订单数（2025-04-01至2026-03-31）", "频次越低风险越高"),
    ("F3", "客单价", Decimal("0.15"), "近12月消费金额/近12月订单数（元，保留2位小数；无订单按0元）", "客单价越低风险越高"),
    ("F4", "累计消费金额", Decimal("0.15"), "会员注册至今累计成交金额（元，不含运费）", "消费越低风险越高"),
    ("F5", "投诉记录", Decimal("0.20"), "近12月投诉工单数（次，含未结）", "投诉越多风险越高"),
    ("F6", "会员等级", Decimal("0.10"), "钻石/金卡/银卡/普通（会员体系等级）", "等级越低风险越高"),
]
assert abs(sum(f[2] for f in FEATURES) - Decimal("1.00")) < Decimal("0.000001")
FEATURE_W = {f[0]: f[2] for f in FEATURES}
FEATURE_NAME = {f[0]: f[1] for f in FEATURES}

SCORE_HIGH = Decimal("70.00")   # 高风险下限（恰等于判高）
SCORE_MID = Decimal("40.00")    # 中风险下限（恰等于判中）

# 分档阈值表：(下界, 风险分) 按下界升序；VLOOKUP 近似匹配取下界≤查找值的最大一档
BANDS = {
    "F1": [(0, 5), (31, 15), (61, 28), (91, 42), (121, 58), (181, 74), (271, 88), (366, 100)],
    "F2": [(0, 100), (1, 80), (2, 62), (4, 45), (6, 28), (9, 15), (13, 5)],
    "F3": [(0, 100), (30, 82), (60, 65), (100, 48), (150, 30), (200, 15), (300, 5)],
    "F4": [(0, 100), (500, 80), (1000, 62), (2000, 45), (4000, 30), (7000, 18), (12000, 5)],
    "F5": [(0, 8), (1, 35), (2, 60), (3, 80), (4, 100)],
}
LEVEL_SCORE = {"钻石": 5, "金卡": 18, "银卡": 40, "普通": 60}   # F6 精确匹配
LEVELS = ["钻石", "金卡", "银卡", "普通"]


def band_score(band_key, x):
    """VLOOKUP 近似匹配口径：返回下界≤x的最大一档风险分。x 须≥首档下界(0)。"""
    table = BANDS[band_key]
    score = table[0][1]
    for lb, sc in table:
        if D(x) >= D(lb):
            score = sc
        else:
            break
    return score


CODES = ["F1", "F2", "F3", "F4", "F5", "F6"]


def subs_to_score(subs):
    """六项分项分加权求和，保留2位小数（Excel ROUND(...,2) 同口径；
    分项分×权重为0.05粒度，2位小数可完全消除浮点舍入歧义）。"""
    return q2(sum(D(subs[k]) * FEATURE_W[k] for k in CODES))


def score_to_grade(score):
    if score >= SCORE_HIGH:
        return "高风险"
    if score >= SCORE_MID:
        return "中风险"
    return "低风险"


def risk_tag(c):
    """主要风险标签（与交付物 X 列公式同口径，按优先级取首个命中）。"""
    if c["complaints"] >= 3:
        return "投诉集中"
    if c["days"] > 365:
        return "深度沉睡"
    if c["days"] > 180:
        return "长期沉睡"
    if c["days"] > 90:
        return "沉睡观察"
    if c["complaints"] == 2:
        return "投诉关注"
    if c["complaints"] == 1:
        return "有投诉记录"
    return "状态稳定"


# ============================================================
# 三、会员池与特征数据生成（含恰压线边界工程）
# ============================================================
LEVELS_W = [0.06, 0.16, 0.30, 0.48]          # 钻石/金卡/银卡/普通
CHANNELS = ["官方小程序", "天猫旗舰店", "抖音小店", "线下门店", "京东自营"]
CHANNELS_W = [0.30, 0.28, 0.18, 0.14, 0.10]
CITIES = ["上海", "杭州", "南京", "苏州", "成都", "武汉", "重庆", "西安",
          "长沙", "郑州", "青岛", "合肥", "福州", "南昌"]
COMPLAINT_TYPES = ["商品质量与效期", "发货与物流时效", "客服响应与售后",
                    "优惠与会员权益", "营销信息偏好"]
COMPLAINT_TYPES_W = [0.34, 0.24, 0.20, 0.14, 0.08]
# 账户状态：最后10个会员为剔除对象（注销5/合并3/测试2）
EXCLUDED_STATUSES = ["注销", "合并", "测试", "注销", "合并",
                     "注销", "测试", "注销", "合并", "注销"]
assert Counter(EXCLUDED_STATUSES) == {"注销": 5, "合并": 3, "测试": 2}

# 客群原型：name, 权重, 沉睡天数区间, 近12月订单区间, 客单价区间, 投诉权重, 等级权重
ARCHETYPES = [
    ("loyal", 0.10, (3, 60), (13, 26), (180, 340), {0: 0.80, 1: 0.18, 2: 0.02},
     {"钻石": 0.45, "金卡": 0.40, "银卡": 0.13, "普通": 0.02}),
    ("healthy", 0.33, (20, 200), (4, 12), (90, 240), {0: 0.70, 1: 0.24, 2: 0.06},
     {"金卡": 0.30, "银卡": 0.45, "普通": 0.22, "钻石": 0.03}),
    ("newbie", 0.06, (10, 150), (1, 6), (70, 220), {0: 0.82, 1: 0.16, 2: 0.02},
     {"银卡": 0.30, "普通": 0.70}),
    ("edge", 0.20, (121, 365), (1, 5), (45, 150), {0: 0.62, 1: 0.26, 2: 0.10, 3: 0.02},
     {"银卡": 0.55, "普通": 0.42, "金卡": 0.03}),
    ("dormant", 0.11, (366, 780), (0, 0), (0, 0), {0: 0.58, 1: 0.27, 2: 0.11, 3: 0.04},
     {"银卡": 0.32, "普通": 0.65, "金卡": 0.03}),
    ("complaint", 0.09, (30, 240), (2, 9), (80, 220), {1: 0.14, 2: 0.38, 3: 0.30, 4: 0.18},
     {"银卡": 0.40, "普通": 0.55, "金卡": 0.05}),
    ("highrisk", 0.11, (180, 430), (0, 3), (30, 110), {1: 0.28, 2: 0.36, 3: 0.24, 4: 0.12},
     {"普通": 0.78, "银卡": 0.20, "金卡": 0.02}),
]
ARCH_W = [a[1] for a in ARCHETYPES]
assert abs(sum(ARCH_W) - 1.0) < 1e-9


def rand_date(rng, lo, hi):
    return lo + timedelta(days=rng.randrange((hi - lo).days + 1))


def gen_reg_date(rng, arch_name):
    if arch_name == "newbie":
        return SNAPSHOT - timedelta(days=rng.randint(40, 210))
    return rand_date(rng, date(2021, 7, 1), date(2025, 11, 30))


def sample_profile(rng, arch_name):
    """抽取一个客户行为画像；返回 dict 或 None（原型与注册日不兼容时重试）。"""
    for _ in range(200):
        arch = rng.choices(ARCHETYPES, weights=ARCH_W)[0]
        if arch_name and arch[0] != arch_name:
            continue
        name, _, d_rng, o_rng, a_rng, c_w, l_w = arch
        reg = gen_reg_date(rng, name)
        max_days = (SNAPSHOT - reg).days
        lo, hi = d_rng
        if name == "newbie":
            lo = max(lo, 0)
        hi = min(hi, max_days)
        if hi < lo:
            continue
        days = rng.randint(lo, hi)
        if name == "dormant" and days < 366:
            continue
        # 沉睡>365 天 ⟺ 近12月无订单；沉睡≤365 天 ⟺ 至少1单
        if days > 365:
            orders = 0
        else:
            olo, ohi = o_rng
            orders = rng.randint(max(1, olo), ohi)
        if orders == 0:
            amt12 = Decimal("0.00")
            aov = Decimal("0.00")
        else:
            alo, ahi = a_rng
            aov = q2(D(rng.uniform(alo, ahi)))
            amt12 = q2(D(orders) * aov)
            aov = q2(amt12 / D(orders))
        # 累计消费：无近12月消费的取历史沉淀（沉睡客户偏低，拉高中低分层度）；
        # newbie 仅近12月；其余为近12月×倍数
        if orders == 0:
            ltv = q2(D(rng.uniform(500, 9000)) if name == "dormant"
                     else rng.uniform(800, 16000))
        elif name == "newbie":
            ltv = q2(amt12 * D(rng.uniform(1.0, 1.2)))
        else:
            ltv = q2(amt12 * D(rng.uniform(1.4, 4.5)))
        assert ltv >= amt12
        c = rng.choices(list(c_w.keys()), weights=list(c_w.values()))[0]
        level = rng.choices(list(l_w.keys()), weights=list(l_w.values()))[0]
        # 退货次数
        ret = rng.choices([0, 1, 2, 3], weights=[0.82, 0.13, 0.04, 0.01])[0]
        if c >= 2:
            ret = min(3, ret + rng.randint(0, 1))
        last_dt = SNAPSHOT - timedelta(days=days)
        assert last_dt >= reg, (name, days, reg, last_dt)
        return dict(arch=name, reg=reg, days=days, orders=orders, amt12=amt12,
                    aov=aov, ltv=ltv, complaints=c, level=level, ret=ret,
                    last_dt=last_dt)
    return None


def gen_excluded_profile(rng):
    """剔除会员（注销/合并/测试）：历史画像，绝大多数近12月无交易。"""
    reg = rand_date(rng, date(2019, 3, 1), date(2024, 6, 30))
    max_days = (SNAPSHOT - reg).days
    days = rng.randint(min(380, max_days), max_days)
    orders = 0 if days > 365 else rng.randint(1, 4)
    if orders == 0:
        amt12 = Decimal("0.00")
        aov = Decimal("0.00")
    else:
        aov = q2(D(rng.uniform(40, 160)))
        amt12 = q2(D(orders) * aov)
        aov = q2(amt12 / D(orders))
    ltv = q2(D(rng.uniform(600, 20000)))
    if ltv < amt12:
        ltv = q2(amt12 * D("1.3"))
    c = rng.choices([0, 1, 2, 3], weights=[0.72, 0.20, 0.06, 0.02])[0]
    level = rng.choices(LEVELS, weights=LEVELS_W)[0]
    ret = rng.choices([0, 1, 2], weights=[0.85, 0.12, 0.03])[0]
    return dict(arch="excluded", reg=reg, days=days, orders=orders, amt12=amt12,
                aov=aov, ltv=ltv, complaints=c, level=level, ret=ret,
                last_dt=SNAPSHOT - timedelta(days=days))


# ---- 边界工程：反解分项分→原始特征，命中恰压线总分 ----
# 各分项分对应的代表原始值（取分档带内中位，保证回算落回同一档）
BAND_MID = {
    "F1": {5: 15, 15: 45, 28: 75, 42: 105, 58: 150, 74: 225, 88: 318, 100: 420},
    "F2": {5: 14, 15: 10, 28: 7, 45: 4, 62: 2, 80: 1, 100: 0},
    "F3": {5: 320.00, 15: 240.00, 30: 170.00, 48: 120.00, 65: 80.00, 82: 45.00, 100: 15.00},
    "F4": {5: 15000, 18: 9000, 30: 5500, 45: 3000, 62: 1500, 80: 700, 100: 300},
    "F5": {8: 0, 35: 1, 60: 2, 80: 3, 100: 5},
    "F6": {5: "钻石", 18: "金卡", 40: "银卡", 60: "普通"},
}
F_OPTS = {k: sorted({s for _, s in BANDS[k]}) for k in ("F1", "F2", "F3", "F4", "F5")}
F_OPTS["F6"] = sorted(set(LEVEL_SCORE.values()))


def band_index(key, score_val):
    for i, (_, s) in enumerate(BANDS[key]):
        if s == score_val:
            return i
    raise KeyError((key, score_val))


def band_range(key, score_val):
    """返回该分项分对应分档的取值区间 [lo, hi)；顶档 hi=None。"""
    i = band_index(key, score_val)
    lo = BANDS[key][i][0]
    hi = BANDS[key][i + 1][0] if i + 1 < len(BANDS[key]) else None
    return D(lo), (D(hi) if hi is not None else None)


def combo_raws(subs):
    """把一组分项分映射回原始特征并做一致性/可行性检查；不可行返回 None。"""
    orders = BAND_MID["F2"][subs["F2"]]
    days = BAND_MID["F1"][subs["F1"]]
    aov_mid = BAND_MID["F3"][subs["F3"]]
    c12 = BAND_MID["F5"][subs["F5"]]
    level = BAND_MID["F6"][subs["F6"]]
    ltv_mid = BAND_MID["F4"][subs["F4"]]
    # 沉睡>365 ⟺ 近12月无订单（订单=0 → 客单价=0 → F3 必为 100）
    if (subs["F1"] == 100) != (subs["F2"] == 100):
        return None
    if subs["F2"] == 100 and subs["F3"] != 100:
        return None
    if orders == 0:
        amt12 = Decimal("0.00")
        aov = Decimal("0.00")
    else:
        amt12 = q2(D(orders) * D(str(aov_mid)))
        aov = q2(amt12 / D(orders))
        if band_score("F3", aov) != subs["F3"]:
            return None
        if days > 365:
            return None
    # 累计消费须 ≥ 近12月消费且落在 F4 目标档
    ltv = None
    for cand in (D(str(ltv_mid)), q2(amt12 * D("1.05")), q2(amt12 + D("0.01")),
                 q2(amt12 * D("1.20"))):
        if cand >= amt12 and band_score("F4", cand) == subs["F4"]:
            ltv = cand
            break
    if ltv is None:
        return None
    return dict(days=days, orders=orders, amt12=amt12, aov=aov, ltv=ltv,
                complaints=c12, level=level)


def find_combo(target_score):
    """枚举六特征分项分组合，找总分恰=target 的可行情形；取最贴近常态画像的组合。"""
    tgt = D(str(target_score))
    best = None
    for combo in itertools.product(F_OPTS["F1"], F_OPTS["F2"], F_OPTS["F3"],
                                   F_OPTS["F4"], F_OPTS["F5"], F_OPTS["F6"]):
        subs = dict(zip(CODES, combo))
        if subs_to_score(subs) != tgt:
            continue
        raw = combo_raws(subs)
        if raw is None:
            continue
        # 偏好非极端组合：各分项分离50越近越自然
        realism = sum(abs(subs[k] - 50) for k in CODES)
        if best is None or realism < best[0]:
            best = (realism, subs, raw)
    if best is None:
        return None
    return best[1], best[2]


def apply_combo(cust, combo):
    """把边界组合写回客户记录。"""
    subs, raw = combo
    cust["reg"] = date(2021, 6, 15)          # 足够早，保证沉睡天数可行
    cust["days"] = raw["days"]
    cust["orders"] = raw["orders"]
    cust["amt12"] = raw["amt12"]
    cust["aov"] = raw["aov"]
    cust["ltv"] = raw["ltv"]
    cust["complaints"] = raw["complaints"]
    cust["level"] = raw["level"]
    cust["ret"] = 1 if raw["complaints"] >= 3 else (1 if raw["complaints"] > 0 and cust["ret"] == 0 else cust["ret"])
    cust["last_dt"] = SNAPSHOT - timedelta(days=raw["days"])
    cust["boundary"] = True


def derive(cust):
    """按交付物公式同口径推导客单价/沉睡天数/分项分/总分/等级/标签。"""
    n12 = cust["orders"]
    amt = cust["amt12"]
    aov = q2(amt / D(n12)) if n12 > 0 else Decimal("0.00")
    days = max(0, (SNAPSHOT - cust["last_dt"]).days)
    cust["aov_calc"] = aov
    cust["days_calc"] = days
    if cust["status"] != "正常":
        cust.update(subs=None, score=None, grade="剔除", tag="")
        return
    subs = {
        "F1": band_score("F1", days),
        "F2": band_score("F2", n12),
        "F3": band_score("F3", aov),
        "F4": band_score("F4", cust["ltv"]),
        "F5": band_score("F5", cust["complaints"]),
        "F6": LEVEL_SCORE[cust["level"]],
    }
    score = subs_to_score(subs)
    cust.update(subs=subs, score=score, grade=score_to_grade(score), tag=risk_tag(cust))


def gen_customers():
    rng = random.Random(7709037508730703657)
    customers = []
    for i in range(POOL_TOTAL):
        mid = f"MB-{i + 1:04d}"
        if i < ELIGIBLE_TOTAL:
            prof = sample_profile(rng, None)
            assert prof is not None, f"customer {mid} profile failed"
            status = "正常"
        else:
            prof = gen_excluded_profile(rng)
            status = EXCLUDED_STATUSES[i - ELIGIBLE_TOTAL]
        cust = dict(mid=mid, status=status,
                    channel=rng.choices(CHANNELS, weights=CHANNELS_W)[0],
                    city=rng.choice(CITIES), **prof)
        # 投诉服务字段
        c = cust["complaints"]
        if c > 0:
            cust["open_complaints"] = rng.randint(0, min(c, 2))
            cust["last_complaint"] = SNAPSHOT - timedelta(days=rng.randint(5, 360))
            cust["complaint_type"] = rng.choices(COMPLAINT_TYPES, weights=COMPLAINT_TYPES_W)[0]
        else:
            cust["open_complaints"] = 0
            cust["last_complaint"] = None
            cust["complaint_type"] = "无投诉"
        cust["boundary"] = False
        customers.append(cust)
    # ---- 边界工程：挑 4 个有效会员精确命中总分边界 ----
    boundary_targets = [Decimal("70.00"), Decimal("40.00"), Decimal("39.95"), Decimal("69.95")]
    boundary_idx = [10, 60, 120, 170]
    boundary_info = []
    for idx, tgt in zip(boundary_idx, boundary_targets):
        combo = find_combo(tgt)
        assert combo is not None, f"boundary combo not found for {tgt}"
        apply_combo(customers[idx], combo)
        # 重建投诉服务字段
        c = customers[idx]["complaints"]
        if c > 0:
            customers[idx]["open_complaints"] = 1 if c >= 3 else 0
            customers[idx]["last_complaint"] = SNAPSHOT - timedelta(days=45)
            customers[idx]["complaint_type"] = "商品质量与效期"
        else:
            customers[idx]["open_complaints"] = 0
            customers[idx]["last_complaint"] = None
            customers[idx]["complaint_type"] = "无投诉"
        boundary_info.append((customers[idx]["mid"], str(tgt), combo[0], combo[1]))
    for c in customers:
        derive(c)
    return customers, boundary_info


customers, BOUNDARY_INFO = gen_customers()

# ---- 一致性断言 ----
eligible = [c for c in customers if c["status"] == "正常"]
excluded = [c for c in customers if c["status"] != "正常"]
assert len(customers) == POOL_TOTAL == 210
assert len(eligible) == ELIGIBLE_TOTAL == 200
assert len(excluded) == 10
assert Counter(c["status"] for c in customers) == {"正常": 200, "注销": 5, "合并": 3, "测试": 2}
for c in customers:
    assert c["ltv"] >= c["amt12"], c["mid"]
    if c["orders"] == 0:
        assert c["amt12"] == 0 and c["aov"] == 0
    if c["days"] > 365:
        assert c["orders"] == 0, (c["mid"], c["days"], c["orders"])
    else:
        assert c["orders"] >= 1, (c["mid"], c["days"], c["orders"])
    assert c["last_dt"] <= SNAPSHOT
    if c["complaints"] == 0:
        assert c["open_complaints"] == 0 and c["last_complaint"] is None
    else:
        assert c["last_complaint"] is not None
# 边界判例存在性
scores = [c["score"] for c in eligible]
for tgt in (Decimal("70.00"), Decimal("40.00"), Decimal("39.95"), Decimal("69.95")):
    assert tgt in scores, f"missing boundary score {tgt}"
grade_cnt = Counter(c["grade"] for c in eligible)
assert grade_cnt["高风险"] + grade_cnt["中风险"] + grade_cnt["低风险"] == ELIGIBLE_TOTAL
# 分布合理性（评分卡应有梯度，不允许全挤一档）
assert 15 <= grade_cnt["高风险"] <= 70, grade_cnt
assert 40 <= grade_cnt["中风险"] <= 110, grade_cnt
assert grade_cnt["低风险"] >= 60, grade_cnt

# 分项分→原始值一致性复核（防组合反解出错）
for c in eligible:
    assert band_score("F1", c["days_calc"]) == c["subs"]["F1"]
    assert band_score("F2", c["orders"]) == c["subs"]["F2"]
    assert band_score("F3", c["aov_calc"]) == c["subs"]["F3"]
    assert band_score("F4", c["ltv"]) == c["subs"]["F4"]
    assert band_score("F5", c["complaints"]) == c["subs"]["F5"]
    assert LEVEL_SCORE[c["level"]] == c["subs"]["F6"]
    assert subs_to_score(c["subs"]) == c["score"]
    assert score_to_grade(c["score"]) == c["grade"]
    assert risk_tag(c) == c["tag"]

# 证据行号（附件02/03/04 同序，标题行+表头后数据从第4行起）
for i, c in enumerate(customers):
    c["ev_row"] = i + 4
    c["evidence"] = (f"附件02会员主数据第{c['ev_row']}行；"
                     f"附件03交易特征第{c['ev_row']}行；附件04投诉记录第{c['ev_row']}行")

# 汇总指标
grade_order = ["高风险", "中风险", "低风险"]
tag_cnt = Counter(c["tag"] for c in eligible)
score_list = sorted(c["score"] for c in eligible)
share_sum = float(q6(sum(D(grade_cnt[g]) / D(ELIGIBLE_TOTAL) for g in grade_order)))
fin = dict(
    amt12_total=q2(sum(c["amt12"] for c in eligible)),
    ltv_total=q2(sum(c["ltv"] for c in eligible)),
    complaints_total=sum(c["complaints"] for c in eligible),
    open_complaints_total=sum(c["open_complaints"] for c in eligible),
    orders_total=sum(c["orders"] for c in eligible),
    amt12_high=q2(sum(c["amt12"] for c in eligible if c["grade"] == "高风险")),
    amt12_mid=q2(sum(c["amt12"] for c in eligible if c["grade"] == "中风险")),
    amt12_low=q2(sum(c["amt12"] for c in eligible if c["grade"] == "低风险")),
)
assert q2(fin["amt12_high"] + fin["amt12_mid"] + fin["amt12_low"]) == fin["amt12_total"]
print("gen ok:", len(customers), "pool |", len(eligible), "eligible |",
      dict(grade_cnt), "| boundary:", [(b[0], b[1]) for b in BOUNDARY_INFO])
print("tags:", dict(tag_cnt), "| amt12_total:", fin["amt12_total"],
      "| scores min/max:", score_list[0], score_list[-1])

# ============================================================
# 四、附件01 客户流失预警工作流与评分卡参数
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "工作流概况"
overview_rows = [
    ["任务名称", "2026Q1 全量会员流失风险评分卡与分级名单"],
    ["所属公司", LEGAL_ENTITY],
    ["品牌", ENTITY],
    ["评分基准日", SNAPSHOT, "近12月窗口", f"{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}"],
    ["会员池口径", "账户状态=正常的注册会员；账户状态为注销/合并/测试的会员不参与评分，单列剔除"],
    ["评分模型", "六特征加权评分（沉睡天数/订单频次/客单价/累计消费/投诉记录/会员等级），分档阈值见本附件"],
    ["风险分级", "高风险≥70.0分；中风险≥40.0且<70.0分；低风险<40.0分；恰等于下限归高一档"],
    ["输出物", "全量会员风险评分明细（按会员编号升序）+ 高/中/低分级统计 + 特征贡献分析 + 评分报告"],
    ["责任角色", "会员生命周期运营组+CRM数据分析组联合编制"],
    ["复核时点", "评分完成后3个工作日内由会员运营负责人复核，分级名单交召回工作流执行"],
    ["配套附件", "附件02会员主数据台账、附件03交易行为特征台账、附件04服务与投诉记录台账、附件05名单输出与行动规范"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], overview_rows,
            fmts={2: DATE_FMT}, widths=[18, 60, 18, 60],
            title=f"{ENTITY} · 附件01 客户流失预警工作流与评分卡参数",
            notes=["口径：本附件只提供评分模型参数与判定口径；会员明细数据见附件02-04，输出规范见附件05。"])
ws2 = wb.create_sheet("评分模型参数")
param_rows = []
for f in FEATURES:
    param_rows.append([f[0], f[1], f[3], float(f[2]), f[4], f[0] + "分档表"])
param_rows.append(["合计", "—", "六项权重合计=100%", 1.00, "—", "—"])
write_table(ws2, 1, ["特征编码", "特征名称", "数据口径", "权重", "分档方向", "分档表位置"],
            param_rows, fmts={4: "0.00"}, widths=[10, 16, 70, 10, 22, 14],
            title=f"{ENTITY} · 附件01 六特征加权评分模型参数",
            notes=["口径：风险总分=Σ(特征分项分×权重)，保留2位小数；分项分取值0-100，越高代表该特征流失风险越高。"],
            bold_last=True)
ws3 = wb.create_sheet("分档阈值表")
r = 1
ws3.cell(row=r, column=1, value=f"{ENTITY} · 附件01 特征分档阈值表").font = TITLE_FONT
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
r += 2
for code in ("F1", "F2", "F3", "F4", "F5", "F6"):
    ws3.cell(row=r, column=1, value=f"{code} {FEATURE_NAME[code]}分档（{FEATURES[[f[0] for f in FEATURES].index(code)][3]}）").font = Font(bold=True)
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    r += 1
    if code == "F6":
        hdr = ["会员等级", "风险分"]
        data = [[lv, LEVEL_SCORE[lv]] for lv in LEVELS]
    else:
        hdr = ["下界值", "风险分"]
        data = [[lb, sc] for lb, sc in BANDS[code]]
    for c, h in enumerate(hdr, 1):
        put(ws3, r, c, h, bold=True, fill=HDR_FILL)
    r += 1
    for lb, sc in data:
        put(ws3, r, 1, lb)
        put(ws3, r, 2, sc)
        r += 1
    r += 1
ws3.cell(row=r, column=1, value="口径：F1-F5为VLOOKUP近似匹配（返回下界≤查找值的最大一档）；F6为精确匹配。分项分越高风险越高。").font = NOTE_FONT
ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
autowidth(ws3, [60, 12, 12, 12])
ws4 = wb.create_sheet("等级判定阈值")
lv_rows = [
    ["高风险", 70.0, "—", "优先召回：72小时内专属触达+权益券+人工回访"],
    ["中风险", 40.0, 70.0, "权益激活：7日内分层触达+品类券"],
    ["低风险", 0.0, 40.0, "常规维护：纳入月度会员关怀与复购提醒"],
]
write_table(ws4, 1, ["风险等级", "下限分（含）", "上限分（不含）", "分级口径与建议动作"],
            lv_rows, fmts={2: SCORE_FMT, 3: SCORE_FMT}, widths=[10, 14, 14, 70],
            title=f"{ENTITY} · 附件01 风险等级判定阈值",
            notes=["口径：恰等于下限判高一档（总分=70.0判高风险，=40.0判中风险）；等级只依总分判定，不叠加其他条件。"])
wb.save(os.path.join(ATT, "附件01_客户流失预警工作流与评分卡参数.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 会员主数据台账（210行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "会员主数据"
rows = []
for c in customers:
    rows.append([c["mid"], c["level"], c["channel"], c["reg"], c["status"], c["city"], c["evidence"]])
write_table(ws, 1,
            ["会员编号", "会员等级", "会员渠道", "注册日期", "账户状态", "城市", "证据位置"],
            rows, fmts={4: DATE_FMT}, widths=[12, 10, 14, 12, 10, 8, 60],
            title=f"{ENTITY} · 附件02 会员主数据台账（{POOL_TOTAL}条记录）",
            notes=["口径：账户状态=正常的会员进入评分；注销/合并/测试不参与评分。本表为输入事实，不含评分结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["会员编号", "MB-0001至MB-0210，系统会员唯一标识"],
    ["会员等级", "钻石/金卡/银卡/普通，按会员积分与成长值评定"],
    ["会员渠道", "会员注册/主要成交渠道"],
    ["注册日期", "会员注册日期，用于会员年龄与累计消费口径"],
    ["账户状态", "正常/注销/合并/测试；仅正常参与评分"],
    ["城市", "会员常用收货城市"],
    ["证据位置", "该会员在附件02/03/04中的对应行号，便于逐行回查"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件02 字段口径")
wb.save(os.path.join(ATT, "附件02_会员主数据台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 交易行为特征台账（210行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易行为特征"
rows = []
for c in customers:
    rows.append([c["mid"], c["orders"], c["amt12"], c["ltv"], c["last_dt"], c["ret"], c["evidence"]])
write_table(ws, 1,
            ["会员编号", "近12月订单数", "近12月消费金额", "累计消费金额", "最近购买日期",
             "近12月退货次数", "证据位置"],
            rows,
            fmts={2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: DATE_FMT, 6: INT_FMT},
            widths=[12, 12, 16, 16, 12, 14, 60],
            title=f"{ENTITY} · 附件03 交易行为特征台账（{POOL_TOTAL}条记录）",
            notes=[f"口径：近12月={WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}；金额为成交金额不含运费；"
                   "最近购买日期含基准日当日；本表为输入事实，客单价与沉睡天数由交付物按附件01口径推导。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["近12月订单数", "近12月窗口内有效订单数（不含退货单与测试单）"],
    ["近12月消费金额", "近12月窗口内订单成交金额合计（不含运费）"],
    ["累计消费金额", "会员注册至今全部有效订单成交金额合计（不含运费），恒≥近12月消费金额"],
    ["最近购买日期", "最近一次有效订单的成交日期；沉睡天数=基准日-该日期"],
    ["近12月退货次数", "近12月窗口内退货/退款订单数"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 100],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_交易行为特征台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 服务与投诉记录台账（210行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "投诉服务记录"
rows = []
for c in customers:
    rows.append([c["mid"], c["complaints"], c["open_complaints"], c["last_complaint"],
                 c["complaint_type"], c["evidence"]])
write_table(ws, 1,
            ["会员编号", "近12月投诉次数", "未结投诉数", "最近投诉日期", "主诉类型", "证据位置"],
            rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: DATE_FMT},
            widths=[12, 14, 12, 12, 20, 60],
            title=f"{ENTITY} · 附件04 服务与投诉记录台账（{POOL_TOTAL}条记录）",
            notes=[f"口径：投诉统计窗口同附件03近12月；未结投诉数为尚未办结工单数；"
                   "本表只提供投诉事实，不做名单剔除——可触达名单精筛由召回工作流另行执行。"])
ws2 = wb.create_sheet("投诉类型与口径")
ct_rows = [
    ["商品质量与效期", "商品质量问题、临期/过期争议", 0.34],
    ["发货与物流时效", "发货延迟、物流破损、签收异常", 0.24],
    ["客服响应与售后", "客服响应慢、售后处理不满", 0.20],
    ["优惠与会员权益", "优惠券/积分/会员权益争议", 0.14],
    ["营销信息偏好", "营销短信/推送偏好投诉", 0.08],
]
write_table(ws2, 1, ["主诉类型", "类型说明", "近12月占比参考"], ct_rows,
            fmts={3: PCT6_FMT}, widths=[18, 60, 14],
            title=f"{ENTITY} · 附件04 投诉类型说明",
            notes=["口径：占比为全量投诉工单的类型分布参考，不作为单客户判定依据；投诉次数含未结工单。"])
wb.save(os.path.join(ATT, "附件04_服务与投诉记录台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 风险名单输出与行动规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "名单输出规范"
spec_rows = [
    ["明细范围", "全量会员评分明细：账户状态=正常的会员逐条评分；剔除会员单列不评分"],
    ["明细排序", "按会员编号升序排列，便于与附件02-04台账逐行核对"],
    ["必填字段", "会员编号/会员等级/会员渠道/账户状态/注册日期/近12月订单数/近12月消费金额/累计消费金额/客单价/最近购买日期/沉睡天数/近12月退货次数/投诉次数/未结投诉数/主诉类型/六项分项分/风险总分/风险等级/主要风险标签/证据位置"],
    ["分项分", "F1沉睡天数/F2订单频次/F3客单价/F4累计消费/F5投诉记录/F6会员等级，取值0-100"],
    ["风险总分", "六项分项分按附件01权重加权求和，保留2位小数"],
    ["风险等级", "高风险≥70.0；中风险≥40.0且<70.0；低风险<40.0；恰等于下限归高一档"],
    ["主要风险标签", "按优先级取首个命中：投诉集中(投诉≥3)/深度沉睡(>365天)/长期沉睡(>180天)/沉睡观察(>90天)/投诉关注(=2)/有投诉记录(=1)/状态稳定"],
    ["分级统计", "按风险等级汇总客户数、占比(6位小数)、平均分、消费/投诉合计、平均沉睡天数、未结投诉"],
    ["特征贡献", "按风险等级汇总各特征分项分均值，识别高风险驱动特征"],
    ["精度口径", "占比/均值保留6位小数或按表头格式；金额用Decimal与ROUND_HALF_UP保留2位；风险总分保留2位小数"],
]
write_table(ws, 1, ["规范项", "口径说明"], spec_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 风险名单输出规范",
            notes=["口径：本规范只定义输出格式与判定口径；分级名单的可触达精筛（剔除已召回/在途/客诉中客户）由召回工作流按其自身规则另行执行，本评分卡不做剔除。"])
ws2 = wb.create_sheet("分级行动建议")
act_rows = [
    ["高风险", "72小时内", "专属召回触达+限时权益券+人工回访；同步排查投诉未结项", "优先召回"],
    ["中风险", "7日内", "分层权益激活触达+品类券；沉睡偏长者推复购场景内容", "权益激活"],
    ["低风险", "30日内", "纳入月度会员关怀与复购提醒，维持活跃", "常规维护"],
]
write_table(ws2, 1, ["风险等级", "建议时效", "建议动作", "名单用途"], act_rows,
            widths=[10, 10, 80, 12],
            title=f"{ENTITY} · 附件05 分级行动建议",
            notes=["口径：行动建议为召回工作流输入参考，不改变本评分卡的分级判定；具体触达渠道与频次由召回触达配置另行确定。"])
ws3 = wb.create_sheet("复核与闭环")
chk_rows = [
    ["评分复核", "会员运营负责人在评分完成后3个工作日内复核分级名单与边界判例"],
    ["口径复核", "CRM数据分析组复核特征口径、分档阈值与权重版本一致性"],
    ["闭环记录", "召回执行结果回填至会员运营台账，按周汇总高/中/低风险转化"],
    ["版本管理", "评分模型参数与阈值变更须版本化留痕，本次基准日2026-03-31"],
]
write_table(ws3, 1, ["环节", "要求"], chk_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 复核与闭环要求")
wb.save(os.path.join(ATT, "附件05_风险名单输出与行动规范.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：2026Q1会员流失风险评分卡与分级名单（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "评分结论总览"
ws_mod = wb.create_sheet("评分模型与阈值")
ws_det = wb.create_sheet("客户评分明细")
ws_grp = wb.create_sheet("风险分级统计")
ws_feat = wb.create_sheet("特征贡献分析")
ws_rep = wb.create_sheet("评分报告与后续动作")

DET = "'客户评分明细'"
MOD = "'评分模型与阈值'"
D_FIRST, D_LAST = 4, 4 + POOL_TOTAL - 1          # 明细数据行 4..213
# 明细列号（1基）：A编号 B等级 C渠道 D状态 E注册 F订单 G近12月消费 H累计 I客单价
# J最近购买 K沉睡天数 L退货 M投诉 N未结 O主诉 P-U分项 V总分 W等级 X标签 Y证据
SUB_COL = {"F1": "P", "F2": "Q", "F3": "R", "F4": "S", "F5": "T", "F6": "U"}
W_DET = f"{DET}!$W${D_FIRST}:$W${D_LAST}"
V_DET = f"{DET}!$V${D_FIRST}:$V${D_LAST}"
F_DET = f"{DET}!$F${D_FIRST}:$F${D_LAST}"
G_DET = f"{DET}!$G${D_FIRST}:$G${D_LAST}"
H_DET = f"{DET}!$H${D_FIRST}:$H${D_LAST}"
L_DET = f"{DET}!$L${D_FIRST}:$L${D_LAST}"
M_DET = f"{DET}!$M${D_FIRST}:$M${D_LAST}"
N_DET = f"{DET}!$N${D_FIRST}:$N${D_LAST}"
K_DET = f"{DET}!$K${D_FIRST}:$K${D_LAST}"
A_DET = f"{DET}!$A${D_FIRST}:$A${D_LAST}"
P_DET = {k: f"{DET}!${SUB_COL[k]}${D_FIRST}:${SUB_COL[k]}${D_LAST}" for k in CODES}
X_DET = f"{DET}!$X${D_FIRST}:$X${D_LAST}"

# ---- Sheet 评分模型与阈值 ----
ws = ws_mod
ws.cell(row=1, column=1, value=f"{ENTITY} · 2026Q1 会员流失风险评分模型与阈值").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
put(ws, 2, 1, "评分基准日", bold=True)
put(ws, 2, 2, SNAPSHOT, fmt=DATE_FMT)
put(ws, 2, 3, "近12月窗口", bold=True)
put(ws, 2, 4, f"{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}")
put(ws, 2, 5, "会员池口径", bold=True)
put(ws, 2, 6, "账户状态=正常；剔除注销/合并/测试")
put(ws, 4, 1, "一、评分模型参数（六特征加权，权重合计100%）", bold=True)
ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=6)
for c, h in enumerate(["特征编码", "特征名称", "数据口径", "权重", "分档方向", "分档表位置"], 1):
    put(ws, 5, c, h, bold=True, fill=HDR_FILL)
for i, f in enumerate(FEATURES):
    r = 6 + i
    put(ws, r, 1, f[0])
    put(ws, r, 2, f[1])
    put(ws, r, 3, f[3])
    put(ws, r, 4, float(f[2]), fmt="0.00")
    put(ws, r, 5, f[4])
    put(ws, r, 6, f"{f[0]}分档表")
put(ws, 12, 1, "合计", bold=True)
put(ws, 12, 3, "六项权重合计=100%", bold=True)
put(ws, 12, 4, ("=SUM(D6:D11)", 1.0), fmt="0.00", bold=True)
put(ws, 14, 1, "二、特征分档阈值表（VLOOKUP近似匹配：返回下界≤查找值的最大一档；F6为精确匹配）",
    bold=True)
ws.merge_cells(start_row=14, start_column=1, end_row=14, end_column=6)
# 分档块布局：(标题行, 表头行, 数据起始行, 档数)
BLOCK_LAYOUT = {
    "F1": (15, 16, 17, 8), "F2": (26, 27, 28, 7), "F3": (36, 37, 38, 7),
    "F4": (46, 47, 48, 7), "F5": (56, 57, 58, 5), "F6": (64, 65, 66, 4),
}
MODEL_RANGE = {}
for code in CODES:
    tr, hr, dr, n = BLOCK_LAYOUT[code]
    put(ws, tr, 1, f"{code} {FEATURE_NAME[code]}分档（{FEATURES[CODES.index(code)][3]}）", bold=True)
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=6)
    if code == "F6":
        hdr = ["会员等级", "风险分"]
        data = [[lv, LEVEL_SCORE[lv]] for lv in ["钻石", "金卡", "银卡", "普通"]]
    else:
        hdr = ["下界值", "风险分"]
        data = [[lb, sc] for lb, sc in BANDS[code]]
    assert len(data) == n
    put(ws, hr, 1, hdr[0], bold=True, fill=HDR_FILL)
    put(ws, hr, 2, hdr[1], bold=True, fill=HDR_FILL)
    for i, (a, b) in enumerate(data):
        put(ws, dr + i, 1, a)
        put(ws, dr + i, 2, b)
    MODEL_RANGE[code] = f"$A${dr}:$B${dr + n - 1}"
put(ws, 71, 1, "三、风险等级判定阈值（恰等于下限归高一档）", bold=True)
ws.merge_cells(start_row=71, start_column=1, end_row=71, end_column=6)
for c, h in enumerate(["风险等级", "下限分（含）", "上限分（不含）", "分级口径"], 1):
    put(ws, 72, c, h, bold=True, fill=HDR_FILL)
grade_rows = [
    ("高风险", 70.0, None, "优先召回"),
    ("中风险", 40.0, 70.0, "权益激活"),
    ("低风险", 0.0, 40.0, "常规维护"),
]
for i, (g, lo, hi, act) in enumerate(grade_rows):
    r = 73 + i
    put(ws, r, 1, g)
    put(ws, r, 2, lo, fmt=SCORE_FMT)
    put(ws, r, 3, hi if hi is not None else "—", fmt=SCORE_FMT if hi is not None else None)
    put(ws, r, 4, act)
put(ws, 77, 1, "口径：等级只依风险总分判定；剔除会员（账户状态≠正常）不评分，名单中记「剔除」。",
    bold=False).font = NOTE_FONT
ws.merge_cells(start_row=77, start_column=1, end_row=77, end_column=6)
autowidth(ws_mod, [14, 20, 56, 10, 24, 14])
wrap_all(ws_mod)
print("model sheet done")

# ---- Sheet 客户评分明细 ----
ws = ws_det
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026Q1 全量会员流失风险评分明细（{POOL_TOTAL}条，按会员编号升序）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=25)
det_head = ["会员编号", "会员等级", "会员渠道", "账户状态", "注册日期",
            "近12月订单数", "近12月消费金额", "累计消费金额", "客单价", "最近购买日期",
            "沉睡天数", "近12月退货次数", "投诉次数", "未结投诉数", "主诉类型",
            "F1沉睡天数分", "F2订单频次分", "F3客单价分", "F4累计消费分", "F5投诉记录分",
            "F6会员等级分", "风险总分", "风险等级", "主要风险标签", "证据位置"]
for c, h in enumerate(det_head, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
for i, c in enumerate(customers):
    r = D_FIRST + i
    eligible_row = c["status"] == "正常"
    aov_cache = c["aov_calc"]       # I 客单价缓存（无订单=0）
    days_cache = c["days_calc"]     # K 沉睡天数缓存
    sub_vals = [c["subs"][code] if eligible_row else "" for code in CODES]  # P-U
    score_cache = c["score"] if eligible_row else ""   # V
    grade_cache = c["grade"]        # W（剔除会员="剔除"）
    tag_cache = c["tag"] if eligible_row else ""       # X
    col_vals = {
        1: c["mid"], 2: c["level"], 3: c["channel"], 4: c["status"], 5: c["reg"],
        6: c["orders"], 7: c["amt12"], 8: c["ltv"],
        9: (f"=IF(F{r}=0,0,ROUND(G{r}/MAX(F{r},1),2))", aov_cache),
        10: c["last_dt"],
        11: (f"=MAX(0,{MOD}!$B$2-J{r})", days_cache),
        12: c["ret"], 13: c["complaints"], 14: c["open_complaints"], 15: c["complaint_type"],
        16: (f'=IF($D{r}="正常",VLOOKUP(K{r},{MOD}!{MODEL_RANGE["F1"]},2,TRUE),"")',
             sub_vals[0]),
        17: (f'=IF($D{r}="正常",VLOOKUP(F{r},{MOD}!{MODEL_RANGE["F2"]},2,TRUE),"")',
             sub_vals[1]),
        18: (f'=IF($D{r}="正常",VLOOKUP(I{r},{MOD}!{MODEL_RANGE["F3"]},2,TRUE),"")',
             sub_vals[2]),
        19: (f'=IF($D{r}="正常",VLOOKUP(H{r},{MOD}!{MODEL_RANGE["F4"]},2,TRUE),"")',
             sub_vals[3]),
        20: (f'=IF($D{r}="正常",VLOOKUP(M{r},{MOD}!{MODEL_RANGE["F5"]},2,TRUE),"")',
             sub_vals[4]),
        21: (f'=IF($D{r}="正常",VLOOKUP(B{r},{MOD}!{MODEL_RANGE["F6"]},2,FALSE),"")',
             sub_vals[5]),
        22: (f'=IF($D{r}="正常",ROUND(P{r}*{MOD}!$D$6+Q{r}*{MOD}!$D$7+R{r}*{MOD}!$D$8'
             f'+S{r}*{MOD}!$D$9+T{r}*{MOD}!$D$10+U{r}*{MOD}!$D$11,2),"")',
             score_cache),
        23: (f'=IF($D{r}<>"正常","剔除",IF(V{r}>={MOD}!$B$73,"高风险",'
             f'IF(V{r}>={MOD}!$B$74,"中风险","低风险")))', grade_cache),
        24: (f'=IF($D{r}<>"正常","",IF(M{r}>=3,"投诉集中",IF(K{r}>365,"深度沉睡",'
             f'IF(K{r}>180,"长期沉睡",IF(K{r}>90,"沉睡观察",IF(M{r}=2,"投诉关注",'
             f'IF(M{r}=1,"有投诉记录","状态稳定"))))))', tag_cache),
        25: c["evidence"],
    }
    fmts = {5: DATE_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: DATE_FMT,
            11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 16: INT_FMT, 17: INT_FMT,
            18: INT_FMT, 19: INT_FMT, 20: INT_FMT, 21: INT_FMT, 22: SCORE_FMT}
    for col, v in col_vals.items():
        put(ws, r, col, v, fmt=fmts.get(col))
autowidth(ws_det, [12, 9, 13, 9, 11, 11, 14, 14, 10, 11, 9, 11, 9, 10, 14,
                   11, 11, 11, 11, 11, 11, 9, 9, 10, 52])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 风险分级统计 ----
ws = ws_grp
ws.cell(row=1, column=1, value=f"{ENTITY} · 2026Q1 会员流失风险分级统计").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
grp_head = ["风险等级", "客户数", "占有效会员比", "占会员池比", "平均风险分",
            "近12月消费合计", "累计消费合计", "投诉次数合计", "平均沉睡天数", "未结投诉合计"]
for c, h in enumerate(grp_head, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
GRP_FIRST, GRP_LAST = 4, 6
for i, g in enumerate(grade_order):
    r = GRP_FIRST + i
    n = grade_cnt[g]
    vals = [
        g,
        (f'=COUNTIF({W_DET},A{r})', n),
        (f'=ROUND(B{r}/COUNTIF({W_DET},"<>剔除"),6)', pct6_ratio(n, ELIGIBLE_TOTAL)),
        (f'=ROUND(B{r}/COUNTA({A_DET}),6)', pct6_ratio(n, POOL_TOTAL)),
        (f'=IF(B{r}=0,"",ROUND(AVERAGEIF({W_DET},A{r},{V_DET}),2))',
         float(q2(sum(c["score"] for c in eligible if c["grade"] == g) / D(n))) if n else ""),
        (f'=SUMIFS({G_DET},{W_DET},A{r})', q2(sum(c["amt12"] for c in eligible if c["grade"] == g))),
        (f'=SUMIFS({H_DET},{W_DET},A{r})', q2(sum(c["ltv"] for c in eligible if c["grade"] == g))),
        (f'=SUMIFS({M_DET},{W_DET},A{r})', sum(c["complaints"] for c in eligible if c["grade"] == g)),
        (f'=IF(B{r}=0,"",ROUND(AVERAGEIFS({K_DET},{W_DET},A{r}),1))',
         float(q1(D(sum(c["days_calc"] for c in eligible if c["grade"] == g)) / D(n))) if n else ""),
        (f'=SUMIFS({N_DET},{W_DET},A{r})', sum(c["open_complaints"] for c in eligible if c["grade"] == g)),
    ]
    fmts = {2: INT_FMT, 3: PCT6_FMT, 4: PCT6_FMT, 5: SCORE_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
            8: INT_FMT, 9: SCORE_FMT, 10: INT_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
tr = GRP_LAST + 1
avg_all = q2(sum(c["score"] for c in eligible) / D(ELIGIBLE_TOTAL))   # 总览/报告显示与统计表共用
avg_days_all = float(q1(D(sum(c["days_calc"] for c in eligible)) / D(ELIGIBLE_TOTAL)))
tot_vals = [
    "合计",
    (f"=SUM(B{GRP_FIRST}:B{GRP_LAST})", ELIGIBLE_TOTAL),
    (f"=ROUND(B{tr}/COUNTIF({W_DET},\"<>剔除\"),6)", 1.0),
    (f"=ROUND(B{tr}/COUNTA({A_DET}),6)", pct6_ratio(ELIGIBLE_TOTAL, POOL_TOTAL)),
    (f"=ROUND(AVERAGEIF({W_DET},\"<>剔除\",{V_DET}),2)", float(avg_all)),
    (f"=SUM(F{GRP_FIRST}:F{GRP_LAST})", fin["amt12_total"]),
    (f"=SUM(G{GRP_FIRST}:G{GRP_LAST})", fin["ltv_total"]),
    (f"=SUM(H{GRP_FIRST}:H{GRP_LAST})", fin["complaints_total"]),
    (f"=ROUND(AVERAGEIFS({K_DET},{W_DET},\"<>剔除\"),1)", avg_days_all),
    (f"=SUM(J{GRP_FIRST}:J{GRP_LAST})", fin["open_complaints_total"]),
]
fmts = {2: INT_FMT, 3: PCT6_FMT, 4: PCT6_FMT, 5: SCORE_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
        8: INT_FMT, 9: SCORE_FMT, 10: INT_FMT}
for col, v in enumerate(tot_vals, 1):
    put(ws, tr, col, v, fmt=fmts.get(col), bold=True)
put(ws, tr + 2, 1, "口径：占比=客户数/有效会员数(200)或/会员池总数(210)，保留6位小数；剔除会员不计入分级统计。",
    ).font = NOTE_FONT
ws.merge_cells(start_row=tr + 2, start_column=1, end_row=tr + 2, end_column=10)
autowidth(ws_grp, [10, 10, 14, 12, 11, 16, 16, 13, 14, 14])
wrap_all(ws_grp)
print("group sheet done")

# ---- Sheet 特征贡献分析 ----
ws = ws_feat
ws.cell(row=1, column=1, value=f"{ENTITY} · 2026Q1 风险特征贡献分析（各等级分项分均值）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
feat_head = ["特征编码", "特征名称", "权重", "高风险平均分项", "中风险平均分项",
             "低风险平均分项", "全样本平均分项", "分档方向"]
for c, h in enumerate(feat_head, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
FEAT_FIRST, FEAT_LAST = 4, 9
for i, code in enumerate(CODES):
    r = FEAT_FIRST + i
    feat_avg = {}
    for g in grade_order:
        vals_g = [c["subs"][code] for c in eligible if c["grade"] == g]
        feat_avg[g] = float(q2(D(sum(vals_g)) / D(len(vals_g)))) if vals_g else 0
    all_vals = [c["subs"][code] for c in eligible]
    avg_all_sub = float(q2(D(sum(all_vals)) / D(len(all_vals))))
    vals = [
        code, FEATURE_NAME[code],
        (f"={MOD}!$D${6 + i}", float(FEATURE_W[code])),
        (f'=IF(COUNTIF({W_DET},"高风险")=0,"",ROUND(AVERAGEIFS({P_DET[code]},{W_DET},"高风险"),2))',
         feat_avg["高风险"]),
        (f'=IF(COUNTIF({W_DET},"中风险")=0,"",ROUND(AVERAGEIFS({P_DET[code]},{W_DET},"中风险"),2))',
         feat_avg["中风险"]),
        (f'=IF(COUNTIF({W_DET},"低风险")=0,"",ROUND(AVERAGEIFS({P_DET[code]},{W_DET},"低风险"),2))',
         feat_avg["低风险"]),
        (f"=ROUND(AVERAGE({P_DET[code]}),2)", avg_all_sub),
        FEATURES[CODES.index(code)][4],
    ]
    fmts = {3: "0.00", 4: SCORE_FMT, 5: SCORE_FMT, 6: SCORE_FMT, 7: SCORE_FMT}
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=fmts.get(col))
# 第二表：主要风险标签分布
tr2 = FEAT_LAST + 2
put(ws, tr2, 1, "主要风险标签分布（有效会员）", bold=True)
ws.merge_cells(start_row=tr2, start_column=1, end_row=tr2, end_column=8)
TAG_ORDER = ["投诉集中", "深度沉睡", "长期沉睡", "沉睡观察", "投诉关注", "有投诉记录", "状态稳定"]
for c, h in enumerate(["主要风险标签", "客户数", "占有效会员比"], 1):
    put(ws, tr2 + 2, c, h, bold=True, fill=HDR_FILL)
for i, tag in enumerate(TAG_ORDER):
    r = tr2 + 3 + i
    n_tag = tag_cnt.get(tag, 0)
    vals = [
        tag,
        (f'=COUNTIF({X_DET},A{r})', n_tag),
        (f'=ROUND(B{r}/COUNTIF({W_DET},"<>剔除"),6)', pct6_ratio(n_tag, ELIGIBLE_TOTAL)),
    ]
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, fmt=INT_FMT if col == 2 else PCT6_FMT)
tr3 = tr2 + 3 + len(TAG_ORDER) + 1
put(ws, tr3, 1, "口径：分项分均值越高代表该特征对流失风险贡献越大；标签按附件05优先级规则取首个命中。",
    ).font = NOTE_FONT
ws.merge_cells(start_row=tr3, start_column=1, end_row=tr3, end_column=8)
autowidth(ws_feat, [10, 16, 8, 14, 14, 14, 14, 20])
wrap_all(ws_feat)
print("feature sheet done")

# ---- Sheet 评分结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 2026Q1 会员流失风险评分结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 24
share_h = q6(D(grade_cnt["高风险"]) / D(ELIGIBLE_TOTAL))
share_m = q6(D(grade_cnt["中风险"]) / D(ELIGIBLE_TOTAL))
share_l = q6(D(grade_cnt["低风险"]) / D(ELIGIBLE_TOTAL))
share_sum6 = q6(share_h + share_m + share_l)
share_resid = q6(share_sum6 - D("1"))
amt_high = fin["amt12_high"]
amt_mid = fin["amt12_mid"]
amt_low = fin["amt12_low"]
amt_total = fin["amt12_total"]
closure_diff = q2(amt_high + amt_mid + amt_low - amt_total)
ltv_high = q2(sum(c["ltv"] for c in eligible if c["grade"] == "高风险"))
ltv_mid = q2(sum(c["ltv"] for c in eligible if c["grade"] == "中风险"))
ltv_low = q2(sum(c["ltv"] for c in eligible if c["grade"] == "低风险"))
ltv_total_sum = q2(ltv_high + ltv_mid + ltv_low)
compl_high = sum(c["complaints"] for c in eligible if c["grade"] == "高风险")
compl_mid = sum(c["complaints"] for c in eligible if c["grade"] == "中风险")
compl_low = sum(c["complaints"] for c in eligible if c["grade"] == "低风险")
open_high = sum(c["open_complaints"] for c in eligible if c["grade"] == "高风险")
open_mid = sum(c["open_complaints"] for c in eligible if c["grade"] == "中风险")
open_low = sum(c["open_complaints"] for c in eligible if c["grade"] == "低风险")
days_high = float(q1(D(sum(c["days_calc"] for c in eligible if c["grade"] == "高风险"))
                       / D(grade_cnt["高风险"])))
orders_total = sum(c["orders"] for c in eligible)
ret_total = sum(c["ret"] for c in eligible)
amt12_pos = sum(1 for c in eligible if c["amt12"] > 0)
compl_pos = sum(1 for c in eligible if c["complaints"] > 0)
max_score = max(c["score"] for c in eligible)
min_score = min(c["score"] for c in eligible)

ov = [
    ("会员池总数（含账户剔除）", (f"=COUNTA({A_DET})", POOL_TOTAL), "个",
     "附件02会员主数据全部记录"),
    ("账户状态剔除数", (f'=COUNTIF({W_DET},"剔除")', 10), "人",
     "账户状态=注销/合并/测试，不参与评分"),
    ("有效评分客户数", ("=B4-B5", ELIGIBLE_TOTAL), "人", "账户状态=正常"),
    ("高风险客户数", (f'=COUNTIF({W_DET},"高风险")', grade_cnt["高风险"]), "人",
     "风险总分≥70.0"),
    ("中风险客户数", (f'=COUNTIF({W_DET},"中风险")', grade_cnt["中风险"]), "人",
     "40.0≤总分<70.0"),
    ("低风险客户数", (f'=COUNTIF({W_DET},"低风险")', grade_cnt["低风险"]), "人",
     "总分<40.0"),
    ("高风险占比", ("=ROUND(B7/B6,6)", float(share_h)), "", "高风险数/有效会员数"),
    ("中风险占比", ("=ROUND(B8/B6,6)", float(share_m)), "", "中风险数/有效会员数"),
    ("低风险占比", ("=ROUND(B9/B6,6)", float(share_l)), "", "低风险数/有效会员数"),
    ("分级占比合计", ("=ROUND(B10+B11+B12,6)", float(share_sum6)), "", "三档占比之和"),
    ("占比舍入残差", ("=ROUND(B13-1,6)", float(share_resid)), "", "合计-1，6位小数口径"),
    ("有效客户平均风险分", (f'=ROUND(AVERAGEIF({W_DET},"<>剔除",{V_DET}),2)', float(avg_all)), "分",
     "有效会员风险总分均值"),
    ("最高风险分", (f"=MAX({V_DET})", float(max_score)), "分", "剔除行总分为空不参与"),
    ("最低风险分", (f"=MIN({V_DET})", float(min_score)), "分", "剔除行总分为空不参与"),
    ("高风险近12月消费合计", (f'=SUMIFS({G_DET},{W_DET},"高风险")', float(amt_high)), "元",
     "高风险会员近12月成交金额"),
    ("中风险近12月消费合计", (f'=SUMIFS({G_DET},{W_DET},"中风险")', float(amt_mid)), "元", ""),
    ("低风险近12月消费合计", (f'=SUMIFS({G_DET},{W_DET},"低风险")', float(amt_low)), "元", ""),
    ("有效会员近12月消费合计", (f'=SUMIFS({G_DET},{W_DET},"<>剔除")', float(amt_total)), "元", ""),
    ("分级消费勾稽差", ("=ROUND(B18+B19+B20-B21,2)", float(closure_diff)), "元",
     "高+中+低消费合计-有效消费合计，应为0"),
    ("有效会员累计消费合计", (f'=SUMIFS({H_DET},{W_DET},"<>剔除")', float(fin["ltv_total"])), "元", ""),
    ("有效会员投诉次数合计", (f'=SUMIFS({M_DET},{W_DET},"<>剔除")', fin["complaints_total"]), "次", ""),
    ("有效会员未结投诉合计", (f'=SUMIFS({N_DET},{W_DET},"<>剔除")', fin["open_complaints_total"]), "次", ""),
    ("高风险平均沉睡天数", (f'=ROUND(AVERAGEIFS({K_DET},{W_DET},"高风险"),1)', days_high), "天", ""),
    ("计数闭合差（有效-高-中-低）", ("=B6-B7-B8-B9", 0), "", "应为0"),
    ("池闭合差（池-剔除-有效）", ("=B4-B5-B6", 0), "", "应为0"),
    ("分级名单覆盖率", ("=ROUND((B7+B8+B9)/B6,6)", 1.0), "", "分级客户数/有效客户数"),
    ("近12月有消费会员数", (f'=COUNTIFS({W_DET},"<>剔除",{G_DET},">0")', amt12_pos), "人",
     "近12月消费金额>0"),
    ("有投诉会员数（投诉≥1）", (f'=COUNTIFS({W_DET},"<>剔除",{M_DET},">0")', compl_pos), "人", ""),
    ("近12月订单总数", (f'=SUMIFS({F_DET},{W_DET},"<>剔除")', orders_total), "单", ""),
    ("有效会员退货次数合计", (f'=SUMIFS({L_DET},{W_DET},"<>剔除")', ret_total), "次", ""),
]
ov_fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
           10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: PCT6_FMT, 14: PCT6_FMT,
           15: NUM2_FMT, 16: SCORE_FMT, 17: SCORE_FMT,
           18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT, 22: NUM2_FMT,
           23: NUM2_FMT, 24: INT_FMT, 25: INT_FMT, 26: SCORE_FMT,
           27: INT_FMT, 28: INT_FMT, 29: PCT6_FMT, 30: INT_FMT, 31: INT_FMT,
           32: INT_FMT, 33: INT_FMT}
for i, (label, val, unit, note) in enumerate(ov):
    r = 4 + i
    put(ws, r, 1, label)
    put(ws, r, 2, val, fmt=ov_fmts.get(r))
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
put(ws, 4 + len(ov) + 1, 1,
    "口径：占比=客户数/有效会员数(200)，保留6位小数；金额2位小数；剔除会员不参与评分与分级统计。",
    ).font = NOTE_FONT
ws.merge_cells(start_row=4 + len(ov) + 1, start_column=1, end_row=4 + len(ov) + 1, end_column=4)
autowidth(ws_sum, [26, 14, 8, 60])
wrap_all(ws_sum)
print("overview sheet done")

# ---- Sheet 评分报告与后续动作 ----
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 2026Q1 会员流失风险评分报告与后续动作").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
top_tags = "、".join(f"{t}{tag_cnt.get(t, 0)}人" for t in TAG_ORDER if tag_cnt.get(t, 0) > 0)
report_rows = [
    ["评分结论", f"会员池{POOL_TOTAL}条记录中有效评分{ELIGIBLE_TOTAL}人（剔除{POOL_TOTAL - ELIGIBLE_TOTAL}人：注销5/合并3/测试2）；高风险{grade_cnt['高风险']}人（{pct6_percent(grade_cnt['高风险'], ELIGIBLE_TOTAL)}）、中风险{grade_cnt['中风险']}人（{pct6_percent(grade_cnt['中风险'], ELIGIBLE_TOTAL)}）、低风险{grade_cnt['低风险']}人（{pct6_percent(grade_cnt['低风险'], ELIGIBLE_TOTAL)}）；有效会员平均风险分{avg_all:.1f}分。", "评分结论总览"],
    ["风险结构", f"主要风险标签分布：{top_tags}；高风险客户近12月消费合计{fin['amt12_high']}元（占有效会员近12月消费{pct6_percent(fin['amt12_high'], fin['amt12_total'])}），为召回优先级最高的客群。", "特征贡献分析"],
    ["特征贡献", f"高风险客户分项分均值显著高于低风险：沉睡天数、订单频次、投诉记录为前三驱动特征；会员等级与累计消费区分度相对较弱。", "特征贡献分析"],
    ["边界判例", f"恰压线判例：总分=70.00判高风险、=69.95判中风险、=40.00判中风险、=39.95判低风险；投诉次数为整数天然落在分档下界；订单数=13/9/6/4/2/1/0均为频次分档下界。", "客户评分明细"],
    ["名单输出", f"全量{ELIGIBLE_TOTAL}名有效会员逐条评分并按等级分级；高风险名单可直接对接附件05行动建议（72小时专属召回），中风险7日内权益激活，低风险常规维护。", "客户评分明细/风险分级统计"],
    ["与召回工作流衔接", "本评分卡只做全量评分分级，不做可触达精筛；高风险名单移交召回工作流后，按其规则剔除已召回/在途订单/客诉中客户再执行触达。", "附件05复核与闭环"],
    ["后续动作", "高风险名单72小时内完成首轮专属召回；中风险名单按品类偏好推权益券；评分模型按月复跑并保留版本；边界判例纳入评分卡回归测试。", "风险分级统计"],
    ["前置治理", "六特征权重、分档阈值与等级判定口径版本化管理；账户状态口径（正常/注销/合并/测试）与近12月窗口定义写入评分卡门禁，避免口径漂移。", "评分模型与阈值"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 26],
            title=f"{ENTITY} · {PERIOD_LABEL} 会员流失风险评分报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}会员运营组；编制基准日{SNAPSHOT.isoformat()}，复核时限3个工作日。"])

deliverable_name = f"{ENTITY}_{PERIOD_LABEL}会员流失风险评分卡与分级名单.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv["客户评分明细"]
    wsg = wbv["风险分级统计"]
    wsf = wbv["特征贡献分析"]
    wss = wbv["评分结论总览"]
    wsm = wbv["评分模型与阈值"]
    by_mid = {c["mid"]: c for c in customers}
    # 逐行复算：明细 210 行
    for r in range(D_FIRST, D_LAST + 1):
        mid = wsd.cell(r, 1).value
        c = by_mid.get(mid)
        if c is None:
            errors.append(f"明细行{r}会员编号无法匹配: {mid!r}")
            continue
        # I 客单价 / K 沉睡天数
        if q2(D(wsd.cell(r, 9).value)) != c["aov_calc"]:
            errors.append(f"{mid} 客单价缓存错误")
        if int(wsd.cell(r, 11).value) != c["days_calc"]:
            errors.append(f"{mid} 沉睡天数缓存错误")
        # W 风险等级（全量）
        if wsd.cell(r, 23).value != c["grade"]:
            errors.append(f"{mid} 风险等级缓存错误: {wsd.cell(r, 23).value!r}!={c['grade']!r}")
        if c["status"] == "正常":
            # P-U 分项分
            for j, code in enumerate(CODES):
                col = 16 + j
                if int(wsd.cell(r, col).value) != c["subs"][code]:
                    errors.append(f"{mid} {code}分项分缓存错误")
            if q2(D(wsd.cell(r, 22).value)) != c["score"]:
                errors.append(f"{mid} 总分缓存错误")
            if wsd.cell(r, 24).value != c["tag"]:
                errors.append(f"{mid} 风险标签缓存错误")
        else:
            for j in range(6):
                col = 16 + j
                if wsd.cell(r, col).value not in (None, ""):
                    errors.append(f"{mid} 剔除行分项分应为空: col{col}={wsd.cell(r, col).value!r}")
            if wsd.cell(r, 22).value not in (None, ""):
                errors.append(f"{mid} 剔除行总分应为空")
            if wsd.cell(r, 24).value not in (None, ""):
                errors.append(f"{mid} 剔除行标签应为空")
    # 分级统计逐行
    for i, g in enumerate(grade_order):
        r = GRP_FIRST + i
        n = grade_cnt[g]
        if int(wsg.cell(r, 2).value) != n:
            errors.append(f"分级统计{g}客户数缓存错误")
        sub_scores = [c["score"] for c in eligible if c["grade"] == g]
        if abs(D(wsg.cell(r, 5).value) - q2(sum(sub_scores) / D(len(sub_scores)))) > D("0.001"):
            errors.append(f"分级统计{g}平均分缓存错误")
        if q2(D(wsg.cell(r, 6).value)) != q2(sum(c["amt12"] for c in eligible if c["grade"] == g)):
            errors.append(f"分级统计{g}消费合计缓存错误")
    # 合计行
    tr = GRP_LAST + 1
    if int(wsg.cell(tr, 2).value) != ELIGIBLE_TOTAL:
        errors.append("分级统计合计客户数缓存错误")
    if q2(D(wsg.cell(tr, 6).value)) != fin["amt12_total"]:
        errors.append("分级统计合计消费缓存错误")
    # 特征贡献矩阵
    for i, code in enumerate(CODES):
        r = FEAT_FIRST + i
        for j, g in enumerate(grade_order):
            vals_g = [c["subs"][code] for c in eligible if c["grade"] == g]
            exp = float(q2(D(sum(vals_g)) / D(len(vals_g))))
            got = wsf.cell(r, 4 + j).value
            if got == "" or abs(D(got) - D(str(exp))) > D("0.02"):
                errors.append(f"特征{code}/{g}均值缓存错误: {got!r}!={exp!r}")
    # 标签分布
    for i, tag in enumerate(TAG_ORDER):
        r = tr2 + 3 + i
        if int(wsf.cell(r, 2).value) != tag_cnt.get(tag, 0):
            errors.append(f"标签{tag}计数缓存错误")
    # 总览勾稽（行号对应 ov 列表顺序：r4 起 30 行）
    checks = {
        "B4": POOL_TOTAL, "B5": 10, "B6": ELIGIBLE_TOTAL,
        "B7": grade_cnt["高风险"], "B8": grade_cnt["中风险"], "B9": grade_cnt["低风险"],
        "B15": float(avg_all), "B16": float(max_score), "B17": float(min_score),
        "B22": float(closure_diff), "B23": float(fin["ltv_total"]),
        "B24": fin["complaints_total"], "B25": fin["open_complaints_total"],
        "B27": 0, "B28": 0, "B30": amt12_pos, "B31": compl_pos,
        "B32": orders_total, "B33": ret_total,
    }
    for coord, exp in checks.items():
        got = wss[coord].value
        if got is None:
            errors.append(f"总览{coord}为空")
            continue
        if isinstance(exp, float) or isinstance(got, float):
            if abs(D(got) - D(exp)) > D("0.01"):
                errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
        elif got != exp:
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    # 模型表权重合计
    if abs(D(wsm["D12"].value) - D("1.00")) > D("0.0001"):
        errors.append("模型权重合计缓存错误")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、spec/TASK/docs/stats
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

prompt = f"""你是{ENTITY}会员生命周期运营组的资深CRM数据分析专家。公司需要在2026Q1末完成全量会员流失风险评分与分级名单输出，为召回工作流提供高/中/低风险客户清单。请仅依据附件01-05独立完成评分，不要使用外部资料。

必须完成的工作：
1. 按附件02会员主数据台账建立{POOL_TOTAL}条会员记录索引，按账户状态口径过滤：仅账户状态=正常的{ELIGIBLE_TOTAL}名会员进入评分，注销/合并/测试会员不评分、单列剔除。
2. 按附件01六特征加权评分模型逐会员计算六项分项分：F1沉睡天数（基准日{SNAPSHOT.isoformat()}-最近购买日期）、F2近12月订单频次（{WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}）、F3客单价（近12月消费金额/近12月订单数，无订单按0元）、F4累计消费金额、F5投诉记录（近12月投诉次数）、F6会员等级；分项分按附件01分档阈值表取档（F1-F5为下界≤查找值的最大一档，F6精确匹配）。
3. 按权重加权求和得风险总分（保留2位小数），按阈值判定风险等级：高风险≥70.00、中风险≥40.00且<70.00、低风险<40.00，恰等于下限归高一档。
4. 输出全量{ELIGIBLE_TOTAL}名有效会员的评分明细（按会员编号升序，含六项分项分、风险总分、风险等级、主要风险标签与证据位置），以及高/中/低三级分级统计（客户数、占比、平均分、消费/投诉合计、平均沉睡天数、未结投诉）和特征贡献分析（各等级分项分均值与主要风险标签分布）。
5. 识别恰压线判例：总分=70.00/69.95/40.00/39.95的边界归属、投诉次数与订单数落在分档下界的情形。
6. 输出一份Excel评分卡，至少包含评分结论总览、评分模型与阈值、客户评分明细、风险分级统计、特征贡献分析、评分报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{POOL_TOTAL}条总记录=有效评分{ELIGIBLE_TOTAL}人+剔除{POOL_TOTAL - ELIGIBLE_TOTAL}人；高+中+低客户数={ELIGIBLE_TOTAL}；各等级近12月消费合计=有效会员近12月消费合计，勾稽差=0。占比保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位，风险总分保留2位小数。交付物中等级判定、分级统计、特征贡献和总览勾稽使用真实Excel公式（COUNTIF/COUNTIFS/SUMIFS/AVERAGEIF/AVERAGEIFS/VLOOKUP/ROUND），并保留可回读的计算结果。注意：本评分卡只做全量评分分级，不做可触达名单精筛。"""

steps = [
    f"读取附件01评分模型参数、分档阈值表与等级判定阈值，确认基准日{SNAPSHOT.isoformat()}、近12月窗口与六特征权重口径。",
    f"读取附件02会员主数据台账{POOL_TOTAL}条记录，按账户状态过滤出{ELIGIBLE_TOTAL}名有效会员与{POOL_TOTAL - ELIGIBLE_TOTAL}名剔除会员。",
    "读取附件03交易行为特征台账，推导每位会员客单价（近12月消费/订单数，无订单按0元）与沉睡天数（基准日-最近购买日期）。",
    "读取附件04投诉服务记录台账，取近12月投诉次数、未结投诉数与主诉类型。",
    "按附件01分档阈值对六项特征逐会员取分项分，加权求和得风险总分并按阈值判定高/中/低等级。",
    "汇总分级统计与特征贡献分析，执行计数闭合、分级消费勾稽与恰压线判例核验。",
    "完成COUNTIFS/VLOOKUP逐项复核、公式缓存校验，输出可审计Excel评分卡。",
]

grade_high_share = pct6_percent(grade_cnt["高风险"], ELIGIBLE_TOTAL)
grade_mid_share = pct6_percent(grade_cnt["中风险"], ELIGIBLE_TOTAL)
grade_low_share = pct6_percent(grade_cnt["低风险"], ELIGIBLE_TOTAL)
boundary_desc = "；".join(f"{b[0]}总分={b[1]}" for b in BOUNDARY_INFO)

golden = f"""《{ENTITY}_{PERIOD_LABEL}会员流失风险评分卡与分级名单》目标结论

一、总体结论
会员主数据池共{POOL_TOTAL}条记录。按账户状态口径过滤：有效评分会员{ELIGIBLE_TOTAL}人，剔除{POOL_TOTAL - ELIGIBLE_TOTAL}人（注销5人、合并3人、测试2人）。有效会员中高风险{grade_cnt['高风险']}人（{grade_high_share}）、中风险{grade_cnt['中风险']}人（{grade_mid_share}）、低风险{grade_cnt['低风险']}人（{grade_low_share}），三档合计{ELIGIBLE_TOTAL}闭合；有效会员平均风险分{avg_all:.1f}分，最高{score_list[-1]}分、最低{score_list[0]}分。

二、分级名单
高风险{grade_cnt['高风险']}人为优先召回对象（附件05建议72小时内专属触达+权益券+人工回访）；中风险{grade_cnt['中风险']}人7日内权益激活；低风险{grade_cnt['低风险']}人常规维护。本评分卡只做全量评分分级，不做已召回/在途/客诉中剔除——可触达精筛由召回工作流另行执行。

三、特征贡献
高风险客户分项分均值：沉睡天数、订单频次、投诉记录为前三驱动特征；主要风险标签分布为{top_tags}。各等级分项分均值与标签分布见交付物「特征贡献分析」。

四、边界判例
恰压线判例：{boundary_desc}；投诉次数为整数天然落在分档下界（0/1/2/3/4次），订单数=0/1/2/4/6/9/13均为频次分档下界；等级判定恰等于下限归高一档。

五、勾稽与口径
{POOL_TOTAL}条总记录={ELIGIBLE_TOTAL}人有效评分+{POOL_TOTAL - ELIGIBLE_TOTAL}人剔除；高+中+低客户数={ELIGIBLE_TOTAL}；各等级近12月消费合计{fin['amt12_high']}+{fin['amt12_mid']}+{fin['amt12_low']}={fin['amt12_total']}元，勾稽差0.00元；占比保留6位小数。

六、交付物说明
交付物为《{deliverable_name}》，含评分结论总览、评分模型与阈值、客户评分明细、风险分级统计、特征贡献分析、评分报告与后续动作6张工作表。等级判定、分项分VLOOKUP、加权总分、分级统计与勾稽均使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["会员池口径与索引完整性",
     f"正确识别会员主数据池共{POOL_TOTAL}条记录、{ELIGIBLE_TOTAL}名有效会员、{POOL_TOTAL - ELIGIBLE_TOTAL}名剔除会员（注销5/合并3/测试2）；逐条使用会员编号、等级、渠道、注册日期、账户状态、城市与证据位置建立索引，无遗漏、无重复、无串项。",
     "评分卡的首要控制点是池边界与对象一致性；账户状态口径错误会把注销/合并/测试会员计入评分，直接污染分级名单。",
     "附件02「会员主数据」「字段口径」；交付物「客户评分明细」A-E列与「评分结论总览」。",
     f"总记录{POOL_TOTAL}；有效{ELIGIBLE_TOTAL}；剔除{POOL_TOTAL - ELIGIBLE_TOTAL}（注销5/合并3/测试2）；索引误差为0。",
     "账户状态=正常才参与评分；剔除会员保留在明细中但不评分、等级记「剔除」；会员编号MB-0001至MB-0210唯一。",
     "把注销会员当正常评分、漏掉合并/测试账号、只汇总数不列逐条明细、把证据行号当会员编号。"],
    ["特征派生与数据口径核验",
     f"正确推导客单价=近12月消费金额/近12月订单数（无订单按0元，保留2位小数）、沉睡天数=基准日{SNAPSHOT.isoformat()}-最近购买日期；近12月窗口={WINDOW_START.isoformat()}至{WINDOW_END.isoformat()}；累计消费≥近12月消费恒成立。",
     "特征派生是评分输入的质量门禁；客单价除零、沉睡天数方向、窗口边界任一错误都会系统性扭曲分项分。",
     "附件01「工作流概况」「评分模型参数」、附件03「交易行为特征」「字段口径」；交付物「客户评分明细」I/K列。",
     f"近12月窗口365天；客单价2位小数；沉睡天数整数天；{POOL_TOTAL}条记录口径一致。",
     "无订单会员客单价按0元计、沉睡天数含当日为0；窗口起止日含当日；金额不含运费。",
     "用累计消费/订单数代替近12月口径、沉睡天数算反方向、窗口少算1天、客单价保留过多位小数。"],
    ["六项特征分档评分执行",
     f"正确按附件01分档阈值对六特征取分项分：F1沉睡天数8档、F2订单频次7档、F3客单价7档、F4累计消费7档、F5投诉5档、F6会员等级4档精确匹配；分项分取值0-100，越高风险越高。",
     "分档阈值是评分卡的刻度；VLOOKUP近似匹配必须取下界≤查找值的最大一档，恰等于下界归入该档，分档方向不能搞反。",
     "附件01「分档阈值表」、附件02-04台账；交付物「评分模型与阈值」分档表、「客户评分明细」P-U列。",
     f"F1-F5共34个分档点+F6共4档；分项分均为整数；权重合计1.00。",
     "F1-F5按下界升序近似匹配；F6按等级名称精确匹配；分项分越高代表该特征流失风险越高（沉睡越久/频次越低/客单价越低/消费越低/投诉越多/等级越低→分越高）。",
     "分档方向搞反、把近似匹配当精确匹配、分档下界归属错误、漏算剔除会员分项分。"],
    ["风险总分加权、等级判定与恰压线边界",
     f"正确按六项权重（沉睡天数0.20/订单频次0.20/客单价0.15/累计消费0.15/投诉记录0.20/会员等级0.10）加权求和得风险总分，保留2位小数；按阈值判定：高风险≥{SCORE_HIGH}、中风险≥{SCORE_MID}且<{SCORE_HIGH}、低风险<{SCORE_MID}，恰等于下限归高一档；并完整识别恰压线判例：{boundary_desc}，投诉次数为整数天然落在分档下界，订单数=0/1/2/4/6/9/13为频次分档下界。",
     "加权求和与阈值判定是评分卡的核心计算；权重与分档方向必须与附件01完全一致，恰压线归属（闭区间口径）是判定边界，边界值归入对应档位不能误判为低一档。",
     "附件01「评分模型参数」「等级判定阈值」「分档阈值表」、附件05「名单输出规范」；交付物「客户评分明细」V/W列、「评分模型与阈值」、「风险分级统计」。",
     f"总分范围约5-100分（2位小数）；高{grade_cnt['高风险']}/中{grade_cnt['中风险']}/低{grade_cnt['低风险']}；恰等于{SCORE_HIGH}判高、={SCORE_MID}判中；总分边界70.00/69.95/40.00/39.95四类判例齐全。",
     "总分=Σ分项分×权重（保留2位小数）；恰等于分档下界归该档（下界≤查找值）；恰等于等级下限归高一档；剔除会员不评分、等级记「剔除」。",
     "权重用错或合计≠1、阈值方向写反、恰压线判低一档（如=70.00判中风险）、把分档下界值判低一档、漏识别整数特征恰压线、剔除会员也算分。"],
    ["全量分级名单输出完整性",
     f"输出全量{ELIGIBLE_TOTAL}名有效会员的评分明细（按会员编号升序），每条含六项分项分、风险总分、风险等级、主要风险标签与证据位置；剔除{POOL_TOTAL - ELIGIBLE_TOTAL}名会员单列不评分；无遗漏、无重复、无错档。",
     "名单完整性是评分卡交付的底线；少一人、重一人、错分档都会让召回名单失真，必须逐会员核对。",
     "附件02-04台账、附件05「名单输出规范」；交付物「客户评分明细」全表。",
     f"明细{POOL_TOTAL}行=有效{ELIGIBLE_TOTAL}+剔除{POOL_TOTAL - ELIGIBLE_TOTAL}；高+中+低={ELIGIBLE_TOTAL}；证据位置非空率100%。",
     "明细按会员编号升序；剔除会员等级记「剔除」、分项分/总分/标签为空；每条证据位置可回查附件02-04对应行。",
     "漏评会员、把剔除会员混入分级统计、证据位置缺失、标签与等级矛盾。"],
    ["分级统计与汇总闭合",
     f"正确汇总高/中/低三级：客户数{grade_cnt['高风险']}/{grade_cnt['中风险']}/{grade_cnt['低风险']}、占比（6位小数）、平均风险分、近12月消费合计、累计消费合计、投诉次数合计、平均沉睡天数、未结投诉合计；合计={ELIGIBLE_TOTAL}，占比合计≈1.000000。",
     "分级统计是名单的决策视图；计数闭合与金额勾稽是硬约束，差一分或差一人都不可接受。",
     "附件05「名单输出规范」、附件01「等级判定阈值」；交付物「风险分级统计」「评分结论总览」。",
     f"高+中+低={ELIGIBLE_TOTAL}；占比合计1.000000（6dp舍入残差≤0.00001）；分级消费合计勾稽差=0.00元。",
     "占比=客户数/有效会员数或/会员池总数；金额勾稽：高+中+低消费合计=有效会员消费合计；剔除会员不计入分级统计。",
     "分级人数对不上总数、占比合计≠1、分级消费合计≠总消费、把剔除会员算进统计。"],
    ["特征贡献与风险结构分析",
     f"按风险等级汇总六项特征分项分均值（高/中/低/全样本），识别高风险驱动特征（沉睡天数/订单频次/投诉记录为前三）；输出主要风险标签分布（{top_tags}）。",
     "特征贡献分析把评分结果转化为可执行洞察；只给分级不给驱动分析，召回策略就缺少针对性。",
     "附件01「评分模型参数」、附件05「名单输出规范」；交付物「特征贡献分析」。",
     f"6特征×3等级均值矩阵+7类标签分布；均值按等级内客户数平均；标签按优先级取首个命中。",
     "分项分均值=该等级内客户该特征分项分的算术平均；标签分布合计=有效会员数；均值越高风险贡献越大。",
     "用总分代替分项分做贡献分析、标签分布合计≠有效会员数、漏算剔除会员对均值的影响（应剔除）。"],
    ["公式质量与缓存可复算",
     f"交付物使用真实Excel公式：{POOL_TOTAL}条明细逐行推导客单价/沉睡天数/VLOOKUP分项分/加权总分/IF等级判定；分级统计用COUNTIF/SUMIFS/AVERAGEIF/AVERAGEIFS；总览勾稽用SUM/差值公式；OOXML缓存值回读零误差。",
     "评分卡必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「客户评分明细」I/K/P-X列、「风险分级统计」、「评分结论总览」。",
     f"公式单元格约{len(expected_cache)}个；缓存回读零误差；占比6dp舍入残差≤0.00001属正常。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；剔除会员分项分/总分/标签应为空。",
     "只写定性结论不列逐会员评分、硬编码结果冒充公式、缺缓存值、分级合计不等于总数、勾稽差非0。"],
    ["证据链与附件交叉核验",
     f"逐会员评分须携带证据位置且与附件02-04台账一一对应（{POOL_TOTAL}条记录行号可回查）；账户状态、投诉次数、交易特征与附件台账一致；剔除会员与附件02账户状态口径一致。",
     "证据链是评分结论可审计、可复核的前提；台账与评分明细的逐行对应是防止串数据、错配的关键控制。",
     "附件02「会员主数据」证据位置列、附件03「交易行为特征」、附件04「投诉服务记录」；交付物「客户评分明细」Y列。",
     f"{POOL_TOTAL}条证据位置非空率100%；台账与明细会员编号一一对应；口径矛盾数=0。",
     "证据位置可采用附件02-04行号等可复核引用方式；投诉次数含未结工单；近12月窗口与附件03一致。",
     "缺失证据位置无法回查、会员编号与台账不对应、投诉次数与附件04矛盾、账户状态口径不一致。"],
    ["评分报告与召回衔接建议（加分项）",
     "在完成基础评分外，给出可执行的召回衔接建议：高风险名单72小时专属召回与权益券、未结投诉先行处理、中风险权益激活、低风险常规维护、评分模型月度复跑与版本化、边界判例纳入回归测试；明确本评分卡不做可触达精筛、精筛由召回工作流另行执行。",
     "高质量评分卡不仅分级还要把名单转化为召回动作；与召回工作流的边界（全量评分 vs 可触达精筛）必须讲清楚，避免职责混淆。",
     "交付物「评分报告与后续动作」「风险分级统计」「特征贡献分析」、附件05「分级行动建议」「复核与闭环」。",
     "至少提出3项可执行建议，且与本次高/中/低分级人数、标签分布、边界判例直接对应。",
     "建议可侧重召回策略、模型治理或口径管理，但不得改变本次已适用的评分权重、分档阈值和等级判定。",
     "泛泛写加强运营、未引用具体分级人数/标签/边界判例、把精筛剔除混入本评分卡、建议绕过等级阈值。"],
]

spec = {
    "tid": TID,
    "s2": "客户流失预警与召回工作流",
    "s3": "筛选高风险客户",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴电商会员运营与CRM数据分析经验，主导过会员生命周期分层、流失风险评分卡建模与召回名单输出；熟悉RFM/沉睡周期/客单价/投诉记录等特征口径，加权评分、分档阈值、等级判定与COUNTIFS/SUMIFS复核，能把评分卡转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_客户流失预警工作流与评分卡参数.xlsx；附件02_会员主数据台账.xlsx；附件03_交易行为特征台账.xlsx；附件04_服务与投诉记录台账.xlsx；附件05_风险名单输出与行动规范.xlsx",
    "long_attach1": "5份附件分别承载评分模型参数与阈值、210条会员主数据、210条交易行为特征、210条服务投诉记录与名单输出规范。流失风险评分必须跨附件关联会员状态、交易特征、投诉记录与评分模型，缺少任一附件都无法唯一复算分项分、总分与分级结果，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel会员流失风险评分卡，内含210条会员的账户口径过滤、六特征分项分、加权总分与高/中/低分级、分级统计、特征贡献分析、恰压线判例与勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐会员证据链、VLOOKUP/COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "会员运营与CRM数据分析专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 筛选高风险客户 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选高风险客户 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 筛选高风险客户 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 2026Q1 全量会员流失风险评分卡：从会员主数据池 {POOL_TOTAL} 条记录中按账户状态过滤出 {ELIGIBLE_TOTAL} 名有效会员，按六特征加权评分模型（沉睡天数/订单频次/客单价/累计消费/投诉记录/会员等级）逐会员评分并判定高/中/低风险等级，输出全量评分明细、分级统计与特征贡献分析。任务链路为池口径过滤→特征派生→分档评分→加权总分→阈值分级→分级统计→勾稽闭合。

meta 说明：本题为 wave_69 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 会员池：{POOL_TOTAL} 条记录；有效评分 {ELIGIBLE_TOTAL} 人、剔除 {POOL_TOTAL - ELIGIBLE_TOTAL} 人（注销5/合并3/测试2）。
- 分级：高风险 {grade_cnt['高风险']} 人（{grade_high_share}）、中风险 {grade_cnt['中风险']} 人（{grade_mid_share}）、低风险 {grade_cnt['低风险']} 人（{grade_low_share}）。
- 边界判例：{boundary_desc}。
- 经营口径：有效会员近12月消费合计 {fin['amt12_total']} 元、累计消费合计 {fin['ltv_total']} 元、投诉次数合计 {fin['complaints_total']} 次、未结投诉 {fin['open_complaints_total']} 次。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_客户流失预警工作流与评分卡参数.xlsx、附件02_会员主数据台账.xlsx、附件03_交易行为特征台账.xlsx、附件04_服务与投诉记录台账.xlsx、附件05_风险名单输出与行动规范.xlsx
- `deliverables/`（1）：{deliverable_name}（6 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 筛选高风险客户 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选高风险客户

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 筛选高风险客户 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 2026Q1 会员流失风险评分卡：{POOL_TOTAL} 条会员记录按账户状态过滤出 {ELIGIBLE_TOTAL} 名有效会员，六特征加权评分分级高/中/低，输出全量评分明细+分级统计+特征贡献分析 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**全量会员池评分分级**（{POOL_TOTAL} 条记录→{ELIGIBLE_TOTAL} 名有效会员逐条评分，高/中/低全量名单+分级统计+特征贡献），与同 s3 的 T7 `7709037538740457257`（筛选高风险客户·流失预警名单精筛）题型不同：T7 在预警名单基础上剔除已召回/在途订单/客诉中客户、输出可触达精筛名单；本题不做剔除，只做全量评分分级，剔除仅限账户状态口径（注销/合并/测试不评分）。本题附件04虽含投诉记录，但投诉次数是 F5 评分特征而非剔除条件。
- 与同 s2 其他 s3 题区隔：T3/T4 构建客户流失特征（特征工程与标签判定）、T1/T2 评估召回增量（实验组/对照组 ROI）、T6 配置召回触达（渠道/频次/权益配置）——本题只做评分与分级，不做特征构建、增量评估或触达配置。
- 六特征加权评分为合取口径：分项分按分档阈值取档、权重合计100%；恰等于分档下界归该档、恰等于等级下限归高一档（闭区间）。

## 关键数字（tmp/stats.json 实算）

- 会员池：{POOL_TOTAL} 条记录；有效评分 {ELIGIBLE_TOTAL} 人、剔除 {POOL_TOTAL - ELIGIBLE_TOTAL} 人（注销5/合并3/测试2）。
- 分级：高风险 {grade_cnt['高风险']} 人（{grade_high_share}）、中风险 {grade_cnt['中风险']} 人（{grade_mid_share}）、低风险 {grade_cnt['低风险']} 人（{grade_low_share}）；平均分 {avg_all:.1f}，区间 {score_list[0]}~{score_list[-1]}。
- 边界判例：{boundary_desc}。
- 经营口径：有效会员近12月消费合计 {fin['amt12_total']} 元（高{fin['amt12_high']}/中{fin['amt12_mid']}/低{fin['amt12_low']}）、累计消费 {fin['ltv_total']} 元、投诉 {fin['complaints_total']} 次、未结 {fin['open_complaints_total']} 次；分级消费勾稽差 0.00。
- 主要风险标签：{top_tags}。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_客户流失预警工作流与评分卡参数.xlsx, 附件02_会员主数据台账.xlsx, 附件03_交易行为特征台账.xlsx, 附件04_服务与投诉记录台账.xlsx, 附件05_风险名单输出与行动规范.xlsx |
| `deliverables/`（GT） | {deliverable_name}（6 表：评分结论总览/评分模型与阈值/客户评分明细/风险分级统计/特征贡献分析/评分报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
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
# 十一、禁用词扫描与 stats.json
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
    snapshot=SNAPSHOT.isoformat(), window_start=WINDOW_START.isoformat(),
    window_end=WINDOW_END.isoformat(), period=PERIOD_LABEL,
    scenario="2026Q1全量会员流失风险评分卡：账户口径过滤+六特征加权评分+阈值分级+全量分级名单",
    pool=dict(total=POOL_TOTAL, eligible=ELIGIBLE_TOTAL, excluded=POOL_TOTAL - ELIGIBLE_TOTAL,
              excluded_status=dict(Counter(c["status"] for c in excluded))),
    model=dict(
        features=[dict(code=f[0], name=f[1], weight=float(f[2]), caliber=f[3], direction=f[4])
                  for f in FEATURES],
        weight_sum=1.0,
        score_high=float(SCORE_HIGH), score_mid=float(SCORE_MID),
        bands={k: v for k, v in BANDS.items()}, level_score=LEVEL_SCORE,
        grade_rule="高风险≥70.0；中风险≥40.0且<70.0；低风险<40.0；恰等于下限归高一档",
    ),
    grading=dict(
        counts=dict(grade_cnt),
        shares={g: pct6_ratio(grade_cnt[g], ELIGIBLE_TOTAL) for g in grade_order},
        share_sum_6dp=share_sum, share_residue=round(share_sum - 1, 6),
        avg_score=float(avg_all), min_score=float(score_list[0]), max_score=float(score_list[-1]),
        per_grade_amount12={g: float(q2(sum(c["amt12"] for c in eligible if c["grade"] == g)))
                             for g in grade_order},
        per_grade_avg_days={g: round(float(sum(c["days_calc"] for c in eligible if c["grade"] == g)
                                           / D(grade_cnt[g])), 1) for g in grade_order},
        per_grade_avg_score={g: round(float(sum(c["score"] for c in eligible if c["grade"] == g)
                                          / D(grade_cnt[g])), 2) for g in grade_order},
    ),
    financial=dict(
        eligible_orders_total=sum(c["orders"] for c in eligible),
        amount12_total=float(fin["amt12_total"]), amount12_high=float(fin["amt12_high"]),
        amount12_mid=float(fin["amt12_mid"]), amount12_low=float(fin["amt12_low"]),
        ltv_total=float(fin["ltv_total"]),
        complaints_total=fin["complaints_total"], open_complaints_total=fin["open_complaints_total"],
        grade_amount_closure=float(q2(fin["amt12_high"] + fin["amt12_mid"] + fin["amt12_low"]
                                      - fin["amt12_total"])),
    ),
    tags=dict(tag_cnt),
    boundary_cases=dict(
        engineered=[dict(mid=b[0], target=b[1], subs=b[2],
                          raw={k: (float(v) if isinstance(v, Decimal) else v)
                               for k, v in b[3].items()}) for b in BOUNDARY_INFO],
        score_70_00=sum(1 for c in eligible if c["score"] == Decimal("70.00")),
        score_69_95=sum(1 for c in eligible if c["score"] == Decimal("69.95")),
        score_40_00=sum(1 for c in eligible if c["score"] == Decimal("40.00")),
        score_39_95=sum(1 for c in eligible if c["score"] == Decimal("39.95")),
        orders_on_band_edge=sum(1 for c in eligible if c["orders"] in (0, 1, 2, 4, 6, 9, 13)),
        complaints_integer_edge=sum(1 for c in eligible if c["complaints"] in (0, 1, 2, 3, 4)),
    ),
    archetypes=dict(Counter(c["arch"] for c in customers)),
    levels=dict(Counter(c["level"] for c in customers)),
    channels=dict(Counter(c["channel"] for c in customers)),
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
        mid=c["mid"], status=c["status"], level=c["level"], channel=c["channel"],
        city=c["city"], reg=c["reg"].isoformat(), orders=c["orders"],
        amt12=float(c["amt12"]), ltv=float(c["ltv"]), aov=float(c["aov_calc"]),
        last_dt=c["last_dt"].isoformat(), days=c["days_calc"], ret=c["ret"],
        complaints=c["complaints"], open_complaints=c["open_complaints"],
        complaint_type=c["complaint_type"], grade=c["grade"], tag=c["tag"],
        subs=c["subs"], score=float(c["score"]) if c["score"] is not None else None,
        boundary=c["boundary"],
    ) for c in customers],
    assertions=dict(
        pool_is_210=len(customers) == POOL_TOTAL,
        eligible_is_200=len(eligible) == ELIGIBLE_TOTAL,
        excluded_is_10=len(excluded) == 10,
        status_counts=Counter(c["status"] for c in customers) == {"正常": 200, "注销": 5, "合并": 3, "测试": 2},
        grade_closure=grade_cnt["高风险"] + grade_cnt["中风险"] + grade_cnt["低风险"] == ELIGIBLE_TOTAL,
        boundary_scores_all_present=all(t in scores for t in
                                        (Decimal("70.00"), Decimal("40.00"), Decimal("39.95"), Decimal("69.95"))),
        orders_zero_iff_dormant365=all((c["days"] > 365) == (c["orders"] == 0) for c in customers),
        ltv_ge_amt12=all(c["ltv"] >= c["amt12"] for c in customers),
        subs_match_bands=all(
            band_score("F1", c["days_calc"]) == c["subs"]["F1"] and
            band_score("F2", c["orders"]) == c["subs"]["F2"] and
            band_score("F3", c["aov_calc"]) == c["subs"]["F3"] and
            band_score("F4", c["ltv"]) == c["subs"]["F4"] and
            band_score("F5", c["complaints"]) == c["subs"]["F5"] and
            LEVEL_SCORE[c["level"]] == c["subs"]["F6"]
            for c in eligible),
        score_grade_consistent=all(subs_to_score(c["subs"]) == c["score"]
                                   and score_to_grade(c["score"]) == c["grade"]
                                   and risk_tag(c) == c["tag"] for c in eligible),
        financial_closure=(q2(fin["amt12_high"] + fin["amt12_mid"] + fin["amt12_low"]
                              - fin["amt12_total"]) == 0),
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "pool": len(customers), "eligible": len(eligible), "excluded": len(excluded),
    "grades": dict(grade_cnt), "tags": dict(tag_cnt),
    "boundary": [(b[0], b[1]) for b in BOUNDARY_INFO],
    "financial": {k: float(v) for k, v in fin.items()},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
