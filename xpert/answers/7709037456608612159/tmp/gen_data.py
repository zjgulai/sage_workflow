#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456608612159 承运商管理工作流 > 制定承运商整改计划（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-10 月度考核 6 家承运商准时率/破损率/遗失率/签收影像回传
      不达标整改——按线路/仓库/品类定位根因，输出整改事项/责任方/目标值/期限/
      验证样本量/复查日期/升级措施与月度整改闭环台账（常规月度整改，非大促专项）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037456608612159"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD = "2026-10"                       # 考核期
ASSESS_DATE = date(2026, 11, 5)          # 考核结果发布
RECT_START = date(2026, 11, 6)           # 整改启动
DEADLINE = date(2026, 11, 20)            # 整改完成期限
REVIEW_DATE = date(2026, 11, 27)         # 复查日期（期满后5个工作日）

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用近期 P2 包验证过的实现）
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
PCT2_FMT = "0.00%"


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
# 二、维度字典：6 家承运商、4 项指标、5 条线路、4 个仓库、3 个品类
# ============================================================
# 承运商：code, 名称, 类型, 2026-10 月承运运单数, 月结算金额(元)
CARRIERS = [
    ("C01", "燕达速运", "干线零担", 24600, Decimal("1476000.00")),
    ("C02", "顺捷物流", "合同物流", 18500, Decimal("1295000.00")),
    ("C03", "恒信快运", "区域快运", 21000, Decimal("1050000.00")),
    ("C04", "瑞丰配送", "区域配送", 15700, Decimal("942000.00")),
    ("C05", "通达联运", "多式联运", 27800, Decimal("1668000.00")),
    ("C06", "迅捷货运", "仓配一体", 12500, Decimal("750000.00")),
]
CAR_BY_CODE = {c[0]: c for c in CARRIERS}
CAR_CODES = [c[0] for c in CARRIERS]
TOTAL_WAYBILLS = sum(c[3] for c in CARRIERS)
TOTAL_SETTLE = q2(sum(c[4] for c in CARRIERS))
assert TOTAL_WAYBILLS == 120100 and TOTAL_SETTLE == Decimal("7181000.00")

# 考核指标：code -> (名称, 方向[高优=越大越好/低优=越小越好], 阈值, 目标缓冲(带符号), 分子口径)
IND_ORDER = ["K-OT", "K-DMG", "K-LOSS", "K-POD"]
INDICATORS = {
    "K-OT":   ("准时率", "高优", Decimal("0.95"),  Decimal("0.01"),   "准时签收运单数"),
    "K-DMG":  ("破损率", "低优", Decimal("0.005"), Decimal("-0.001"), "破损运单数"),
    "K-LOSS": ("遗失率", "低优", Decimal("0.002"), Decimal("-0.0005"), "确认遗失运单数"),
    "K-POD":  ("签收影像回传率", "高优", Decimal("0.98"), Decimal("0.01"), "已回传影像运单数"),
}
# 四项指标统一以当月承运运单数为分母；目标值 = 阈值 + 缓冲

def ind_target(code):
    _, _, thr, buf, _ = INDICATORS[code]
    return thr + buf

# 线路：code, 名称, 发货仓编码
ROUTES = [
    ("RT01", "华东仓→华北大区", "WH-EC"),
    ("RT02", "华东仓→华南大区", "WH-EC"),
    ("RT03", "华南仓→西北大区", "WH-SC"),
    ("RT04", "华北仓→西南大区", "WH-NC"),
    ("RT05", "西南仓→华东大区", "WH-SW"),
]
RT_BY_CODE = {r[0]: r for r in ROUTES}
RT_CODES = [r[0] for r in ROUTES]
WH_OF_ROUTE = {r[0]: r[2] for r in ROUTES}
# 仓库：code, 名称
WAREHOUSES = [
    ("WH-EC", "华东仓"), ("WH-SC", "华南仓"), ("WH-NC", "华北仓"), ("WH-SW", "西南仓"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]
# 品类：code, 名称
CATEGORIES = [
    ("CAT-HEAVY", "奶粉纸尿裤重货"), ("CAT-AMB", "常温标品"), ("CAT-COLD", "冷链辅食"),
]
CAT_BY_CODE = {c[0]: c for c in CATEGORIES}
CAT_CODES = [c[0] for c in CATEGORIES]

# 各承运商线路运单量权重（%，合计100）与品类运单量权重
ROUTE_W = {
    "C01": [18, 26, 16, 16, 24],
    "C02": [16, 18, 26, 16, 24],
    "C03": [18, 16, 16, 28, 22],
    "C04": [16, 18, 26, 18, 22],
    "C05": [22, 18, 16, 16, 28],
    "C06": [18, 18, 16, 26, 22],
}
CAT_W = {
    "C01": [44, 32, 24],
    "C02": [46, 30, 24],
    "C03": [42, 36, 22],
    "C04": [44, 34, 22],
    "C05": [44, 32, 24],
    "C06": [44, 32, 24],
}
for c in CAR_CODES:
    assert sum(ROUTE_W[c]) == 100 and sum(CAT_W[c]) == 100

# 各承运商×指标 2026-10 考核分子（分母=当月承运运单数）
PERF_NUM = {
    ("C01", "K-OT"): 22950, ("C01", "K-DMG"): 110,  ("C01", "K-LOSS"): 40,  ("C01", "K-POD"): 24108,
    ("C02", "K-OT"): 17900, ("C02", "K-DMG"): 140,  ("C02", "K-LOSS"): 37,  ("C02", "K-POD"): 18300,
    ("C03", "K-OT"): 20300, ("C03", "K-DMG"): 105,  ("C03", "K-LOSS"): 58,  ("C03", "K-POD"): 20800,
    ("C04", "K-OT"): 14915, ("C04", "K-DMG"): 70,   ("C04", "K-LOSS"): 26,  ("C04", "K-POD"): 15250,
    ("C05", "K-OT"): 25900, ("C05", "K-DMG"): 162,  ("C05", "K-LOSS"): 48,  ("C05", "K-POD"): 27450,
    ("C06", "K-OT"): 12200, ("C06", "K-DMG"): 55,   ("C06", "K-LOSS"): 34,  ("C06", "K-POD"): 12150,
}
# 不达标指标规格：(承运商, 指标, 问题线路idx, 问题品类idx, 路线切片目标指标值, 品类切片目标指标值)
# 仓库维度由线路分子加总派生（发货仓口径，保证边际一致）
FAIL_SPECS = [
    ("C01", "K-OT",   1, 2, Decimal("0.84"),  Decimal("0.85")),    # RT02/WH-EC/COLD
    ("C02", "K-DMG",  2, 0, Decimal("0.020"), Decimal("0.012")),   # RT03/WH-SC/HEAVY
    ("C03", "K-LOSS", 3, 1, Decimal("0.006"), Decimal("0.0045")),  # RT04/WH-NC/AMB
    ("C04", "K-POD",  2, 1, Decimal("0.92"),  Decimal("0.93")),    # RT03/WH-SC/AMB
    ("C05", "K-OT",   4, 2, Decimal("0.85"),  Decimal("0.86")),    # RT05/WH-SW/COLD
    ("C05", "K-DMG",  0, 0, Decimal("0.012"), Decimal("0.008")),   # RT01/WH-EC/HEAVY
    ("C06", "K-LOSS", 3, 2, Decimal("0.0054"), Decimal("0.006")),  # RT04/WH-NC/COLD
    ("C06", "K-POD",  4, 1, Decimal("0.93"),  Decimal("0.95")),    # RT05/WH-SW/AMB
]

# ============================================================
# 三、切片规模与分子分配（计数闭合：各维度切片合计=承运商总量）
# ============================================================
def partition(total, weights):
    """按权重把 total 分成 len(weights) 份正整数，最大余数法，行合计精确。"""
    s = sum(weights)
    raw = [Decimal(total) * w / s for w in weights]
    fl = [int(x) for x in raw]
    rem = total - sum(fl)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - fl[i], reverse=True)
    for i in order[:rem]:
        fl[i] += 1
    assert sum(fl) == total and all(x > 0 for x in fl), (total, weights, fl)
    return fl


def alloc_counts(sizes, N, p, mb):
    """把分子总量 N 分到各切片：p 号切片取 mb×size，其余切片均摊剩余，最大余数法修边。
    返回长度=len(sizes) 的整数列表，合计恰为 N。"""
    k = len(sizes)
    sp = sizes[p]
    np_ = int((D(mb) * sp).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    assert 0 < np_ < N, (np_, N, mb, sp)
    others = [i for i in range(k) if i != p]
    rem = N - np_
    base = D(rem) / D(sum(sizes[i] for i in others))
    raw = {i: base * sizes[i] for i in others}
    fl = {i: int(raw[i]) for i in others}
    leftover = rem - sum(fl.values())
    order = sorted(others, key=lambda i: raw[i] - fl[i], reverse=True)
    bump = set(order[:leftover])
    nums = [0] * k
    nums[p] = np_
    for i in others:
        nums[i] = fl[i] + (1 if i in bump else 0)
    assert sum(nums) == N, (nums, N)
    assert all(0 <= nums[i] <= sizes[i] for i in range(k))
    return nums


def metric(num, size):
    return q6(D(num) / D(size))


def worse_rank(metrics, i, direction):
    """组内最差排名：1=最差。高优指标越小越差，低优指标越大越差。"""
    if direction == "高优":
        return 1 + sum(1 for j, m in enumerate(metrics) if m < metrics[i])
    return 1 + sum(1 for j, m in enumerate(metrics) if m > metrics[i])


# 承运商×指标考核判定
perf_rows = []   # (car, ind, num, den, metric_dec, verdict, boundary)
for car in CARRIERS:
    code = car[0]
    W = car[3]
    for ind in IND_ORDER:
        num = PERF_NUM[(code, ind)]
        assert 0 <= num <= W
        name, direction, thr, buf, _ = INDICATORS[ind]
        m = metric(num, W)
        ok = (m >= thr) if direction == "高优" else (m <= thr)
        verdict = "达标" if ok else "不达标"
        boundary = abs(m - thr) < Decimal("0.0000005")
        perf_rows.append((code, ind, num, W, m, verdict, boundary))

FAIL_PAIRS = [(r[0], r[1]) for r in perf_rows if r[5] == "不达标"]
BOUNDARY_PAIRS = [(r[0], r[1]) for r in perf_rows if r[6]]
assert len(FAIL_PAIRS) == 8, FAIL_PAIRS
assert sorted(FAIL_PAIRS) == sorted((s[0], s[1]) for s in FAIL_SPECS)
assert len(BOUNDARY_PAIRS) == 4, BOUNDARY_PAIRS
assert sorted(BOUNDARY_PAIRS) == [("C01", "K-POD"), ("C02", "K-LOSS"), ("C03", "K-DMG"), ("C04", "K-OT")]

# ============================================================
# 四、问题定位切片生成（96 行 = 8 个不达标指标 × 12 个切片）
# ============================================================
SLICE_ROWS = []        # 切片明细
ROOT_ROWS = []         # 根因定位结论（每不达标指标×3维度=24行）
route_sizes_of = {}
cat_sizes_of = {}

for spec in FAIL_SPECS:
    car_code, ind_code, p_rt, p_cat, mb_rt, mb_cat = spec
    W = CAR_BY_CODE[car_code][3]
    N = PERF_NUM[(car_code, ind_code)]
    ind_name, direction, thr, _, _ = INDICATORS[ind_code]

    # 线路切片
    if car_code not in route_sizes_of:
        route_sizes_of[car_code] = partition(W, ROUTE_W[car_code])
        cat_sizes_of[car_code] = partition(W, CAT_W[car_code])
    r_sizes = route_sizes_of[car_code]
    c_sizes = cat_sizes_of[car_code]
    r_nums = alloc_counts(r_sizes, N, p_rt, mb_rt)
    c_nums = alloc_counts(c_sizes, N, p_cat, mb_cat)
    # 仓库=发货仓：尺寸=所属线路尺寸和，分子=所属线路分子和（边际一致）
    wh_route_idx = {"WH-EC": [0, 1], "WH-SC": [2], "WH-NC": [3], "WH-SW": [4]}
    w_sizes = {w: sum(r_sizes[i] for i in idxs) for w, idxs in wh_route_idx.items()}
    w_nums = {w: sum(r_nums[i] for i in idxs) for w, idxs in wh_route_idx.items()}

    dim_groups = []
    for i, rt in enumerate(ROUTES):
        dim_groups.append(("线路", rt[0], rt[1], r_sizes[i], r_nums[i]))
    for w in WAREHOUSES:
        dim_groups.append(("仓库", w[0], w[1], w_sizes[w[0]], w_nums[w[0]]))
    for i, ct in enumerate(CATEGORIES):
        dim_groups.append(("品类", ct[0], ct[1], c_sizes[i], c_nums[i]))

    for dimtype in ("线路", "仓库", "品类"):
        grp = [g for g in dim_groups if g[0] == dimtype]
        metrics = [metric(g[4], g[3]) for g in grp]
        # 定位最差切片，必须与规格中的问题维度一致且越过阈值
        worst_i = min(range(len(grp)), key=lambda i: metrics[i]) if direction == "高优" \
            else max(range(len(grp)), key=lambda i: metrics[i])
        expect_code = {"线路": RT_CODES[p_rt], "仓库": WH_OF_ROUTE[RT_CODES[p_rt]],
                       "品类": CAT_CODES[p_cat]}[dimtype]
        assert grp[worst_i][1] == expect_code, (car_code, ind_code, dimtype,
                                                grp[worst_i][1], expect_code)
        wm = metrics[worst_i]
        if direction == "高优":
            assert wm < thr, (car_code, ind_code, dimtype, wm, thr)
        else:
            assert wm > thr, (car_code, ind_code, dimtype, wm, thr)
        # 其余切片应全部落在达标侧（保留结论清晰度）
        others = [m for j, m in enumerate(metrics) if j != worst_i]
        for m in others:
            if direction == "高优":
                assert m >= thr, (car_code, ind_code, dimtype, "good slice breach", m)
            else:
                assert m <= thr, (car_code, ind_code, dimtype, "good slice breach", m)
        ROOT_ROWS.append((car_code, ind_code, dimtype, grp[worst_i][1], grp[worst_i][2], wm))
        for g in grp:
            m6 = metric(g[4], g[3])
            ok = (m6 >= thr) if direction == "高优" else (m6 <= thr)
            SLICE_ROWS.append(dict(
                car=car_code, car_name=CAR_BY_CODE[car_code][1], ind=ind_code,
                ind_name=ind_name, direction=direction, dimtype=g[0], dimcode=g[1],
                dimname=g[2], size=g[3], num=g[4], metric=m6, thr=thr,
                verdict="达标" if ok else "不达标"))

assert len(SLICE_ROWS) == 96 and len(ROOT_ROWS) == 24
# 切片计数/分子闭合断言
from collections import Counter as _C
for spec in FAIL_SPECS:
    car_code, ind_code = spec[0], spec[1]
    N = PERF_NUM[(car_code, ind_code)]
    W = CAR_BY_CODE[car_code][3]
    for dimtype in ("线路", "仓库", "品类"):
        sub = [s for s in SLICE_ROWS if s["car"] == car_code and s["ind"] == ind_code
               and s["dimtype"] == dimtype]
        assert sum(s["size"] for s in sub) == W
        assert sum(s["num"] for s in sub) == N
print("slice closure OK; root rows:", len(ROOT_ROWS))
for r in ROOT_ROWS:
    print("  root:", r)

# ============================================================
# 五、承运商级聚合：不达标数、扣罚测算
# ============================================================
car_fail_count = {c: 0 for c in CAR_CODES}
for code, ind, num, den, m, verdict, boundary in perf_rows:
    if verdict == "不达标":
        car_fail_count[code] += 1
assert sum(car_fail_count.values()) == 8
# 扣罚规则：单项不达标1.0%；两项及以上不达标1.5%（复查未达标另按升级条款加扣）
PENALTY_RATE = {0: Decimal("0"), 1: Decimal("0.01")}
def penalty_rate(nfail):
    return Decimal("0.015") if nfail >= 2 else PENALTY_RATE.get(nfail, Decimal("0"))
car_penalty = {}
for c in CARRIERS:
    code = c[0]
    car_penalty[code] = q2(c[4] * penalty_rate(car_fail_count[code]))
TOTAL_PENALTY = q2(sum(car_penalty.values()))
assert TOTAL_PENALTY == Decimal("83900.00"), TOTAL_PENALTY
print("penalties:", car_penalty, "total:", TOTAL_PENALTY)

# ============================================================
# 六、整改事项（8 条 = 8 个不达标指标，一一对应）
# ============================================================
ITEM_TEXT = {
    ("C01", "K-OT"): dict(
        action="华东仓→华南大区线路冷链时效整改：增配冷链干线运力与温控监控点位，"
               "冷链辅食品类执行发货前温控校验与全程温控追踪，消除该线路冷链时效失控。",
        owner="燕达速运（主责）+ 华东仓冷链操作组、客服中心时效专员（配合）",
        basis="线路时效+仓库作业+冷链品类三维定位"),
    ("C02", "K-DMG"): dict(
        action="华南仓→西北大区重货破损防控：奶粉纸尿裤重货实施木架加气泡柱加固包装标准，"
               "装卸环节使用防震笼车，交接点增设破损影像取证与破损件隔离。",
        owner="顺捷物流（主责）+ 华南仓仓储操作组、包材供应组（配合）",
        basis="线路干线+仓库作业+重货品类三维定位"),
    ("C03", "K-LOSS"): dict(
        action="华北仓→西南大区干线交接丢件防控：交接实行双人清点加铅封核对，"
               "交接单双方确认章齐全，丢件高发时段加派随车督导并逐段对账。",
        owner="恒信快运（主责）+ 华北仓发货组、西南转运中心（配合）",
        basis="线路交接+仓库发货+常温标品三维定位"),
    ("C04", "K-POD"): dict(
        action="华南仓区域配送签收影像回传补全：配送员APP端影像回传设为强制节点，"
               "签收影像缺失即时补传，华南仓常温标品线路每日回传率巡检并通报。",
        owner="瑞丰配送（主责）+ 华南仓客服组、信息系统组（配合）",
        basis="线路派送+仓库客服+常温标品三维定位"),
    ("C05", "K-OT"): dict(
        action="西南仓→华东大区线路时效整改：排查西南仓分拣瓶颈与干线班次衔接，"
               "冷链辅食全程温控时效保障，西南仓冷链暂存缩短并优先配载直发。",
        owner="通达联运（主责）+ 西南仓分拣组、运输调度组（配合）",
        basis="线路时效+仓库分拣+冷链品类三维定位"),
    ("C05", "K-DMG"): dict(
        action="华东仓→华北大区重货破损防控：奶粉纸尿裤重货分层码放与防倾倒绑扎，"
               "华北大区派送端轻拿轻放培训，破损件即时拍照上报并隔离索赔。",
        owner="通达联运（主责）+ 华东仓仓储操作组、华北大区派送队（配合）",
        basis="线路干线+仓库作业+重货品类三维定位"),
    ("C06", "K-LOSS"): dict(
        action="华北仓→西南大区冷链遗失防控：冷链辅食全程温控加GPS轨迹双监控，"
               "西南大区末端派送交接签收确认，遗失件按小时上报并启动寻件。",
        owner="迅捷货运（主责）+ 华北仓冷链发货组、西南大区派送组（配合）",
        basis="线路干线+仓库发货+冷链品类三维定位"),
    ("C06", "K-POD"): dict(
        action="西南仓→华东大区签收影像回传补全：常温标品签收影像回传纳入派送考核，"
               "影像缺失自动预警并48小时补传闭环，回传率纳入周例会通报。",
        owner="迅捷货运（主责）+ 西南仓客服组、信息系统组（配合）",
        basis="线路派送+仓库客服+常温标品三维定位"),
}
assert set(ITEM_TEXT) == set(FAIL_PAIRS)
ITEM_ORDER = FAIL_SPECS  # 与 FAIL_SPECS 同序生成 ZG-01..ZG-08

TARGET_DESC = {
    "K-OT":   "准时率≥96.00%（阈值95.00%+1.0pct缓冲）",
    "K-DMG":  "破损率≤0.40%（阈值0.50%-0.10pct缓冲）",
    "K-LOSS": "遗失率≤0.15%（阈值0.20%-0.05pct缓冲）",
    "K-POD":  "签收影像回传率≥99.00%（阈值98.00%+1.0pct缓冲）",
}
MULTI_FAIL = {"C05", "C06"}
ESC_SINGLE = ("复查未达标：区域物流经理约谈承运商负责人，扣罚率上浮至2.0%并暂停新增线路准入；"
              "连续两月不达标启动降级评审。")
ESC_MULTI = ("复查未达标：总部供应链委员会约谈，扣罚率上浮至2.5%，暂停新线路投标资格；"
             "连续两月不达标列入清退评审。")

ITEMS = []
for i, spec in enumerate(ITEM_ORDER, 1):
    car_code, ind_code = spec[0], spec[1]
    txt = ITEM_TEXT[(car_code, ind_code)]
    W = CAR_BY_CODE[car_code][3]
    sample = max(300, int((D(W) * D("0.05")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
    ITEMS.append(dict(
        iid=f"ZG-{i:02d}", car=car_code, car_name=CAR_BY_CODE[car_code][1], ind=ind_code,
        ind_name=INDICATORS[ind_code][0], direction=INDICATORS[ind_code][1],
        action=txt["action"], owner=txt["owner"], basis=txt["basis"],
        target=ind_target(ind_code), target_desc=TARGET_DESC[ind_code],
        deadline=DEADLINE, review=REVIEW_DATE, sample=sample,
        esc=(ESC_MULTI if car_code in MULTI_FAIL else ESC_SINGLE),
    ))
assert len(ITEMS) == 8
assert len({(it["car"], it["ind"]) for it in ITEMS}) == 8
print("items:", [(it["iid"], it["car"], it["ind"], it["sample"]) for it in ITEMS])

# ============================================================
# 七、附件01 承运商整改任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "整改对象清单"
obj_rows = []
for c in CARRIERS:
    obj_rows.append([c[0], c[1], c[2], c[3], c[4],
                     "2026-10月度考核存在不达标指标，纳入常规月度整改"])
write_table(ws, 1, ["承运商编码", "承运商名称", "承运商类型", "2026-10月承运运单数",
                    "月结算金额元", "纳入原因"], obj_rows,
            fmts={4: INT_FMT, 5: NUM2_FMT}, widths=[10, 12, 12, 16, 14, 40],
            title=f"{ENTITY} · 附件01 月度承运商整改对象清单（{len(CARRIERS)}家）",
            notes=["口径：本期为2026-10常规月度绩效整改，考核结果已发布；整改对象为考核中"
                   "准时率、破损率、遗失率或签收影像回传任一指标不达标的承运商。"])
ws2 = wb.create_sheet("整改任务安排")
task_rows = [
    ["考核期间", PERIOD, "考核结果发布", ASSESS_DATE],
    ["整改启动", RECT_START, "整改完成期限", DEADLINE],
    ["复查日期", REVIEW_DATE, "整改窗口", "2026-11-06至2026-11-20共15个日历日（含首尾）"],
    ["考核指标", "准时率/破损率/遗失率/签收影像回传率四项", "分母口径", "四项指标统一以当月承运运单数为分母"],
    ["判定口径", "高优指标≥阈值达标、低优指标≤阈值达标；恰压线按闭区间判达标", "责任部门",
     "供应链与物流中心承运商管理组牵头，仓储运营部、客服中心、信息系统组配合"],
    ["整改性质", "常态化月度绩效整改（非大促峰值保障专项）", "台账周期", "2026-11月度整改闭环台账"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT, 6: DATE_FMT}, widths=[14, 46, 14, 60],
            title=f"{ENTITY} · 附件01 月度承运商整改任务总账",
            notes=["口径：本附件只提供整改范围与任务安排；指标口径与阈值见附件02，"
                   "考核数据见附件03，问题切片见附件04，闭环与升级规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_承运商整改任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 考核指标与整改规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
ind_rows = []
for code in IND_ORDER:
    name, direction, thr, buf, num_name = INDICATORS[code]
    thr_txt = {"K-OT": "≥95.00%", "K-DMG": "≤0.50%", "K-LOSS": "≤0.20%",
               "K-POD": "≥98.00%"}[code]
    desc = {
        "K-OT": "承诺送达时间内实际签收的运单占比，分子为准时签收运单数",
        "K-DMG": "发生破损的运单占比，分子为破损运单数，承运责任口径",
        "K-LOSS": "确认遗失的运单占比，分子为确认遗失运单数",
        "K-POD": "签收影像已回传的运单占比，分子为已回传影像运单数",
    }[code]
    ind_rows.append([code, name, direction, num_name, "当月承运运单数", thr, thr_txt, desc])
write_table(ws, 1, ["指标编码", "指标名称", "判定方向", "分子口径", "分母口径",
                    "考核阈值", "阈值表述", "指标说明"], ind_rows,
            fmts={6: PCT6_FMT}, widths=[10, 16, 8, 16, 14, 11, 10, 52],
            title=f"{ENTITY} · 附件02 四项承运商考核指标口径",
            notes=["口径：四项指标统一以当月承运运单数为分母；高优指标≥阈值达标、"
                   "低优指标≤阈值达标；指标值保留6位小数。"])
ws2 = wb.create_sheet("整改内容规范")
rule_rows = [
    ["整改事项必备要素", "每条整改事项必须包含：整改事项、责任方、目标值、完成期限、验证样本量、复查日期、升级措施共七要素，缺一不可"],
    ["目标值规则", "目标值须较考核阈值留出缓冲：准时率≥96.00%、签收影像回传率≥99.00%（各+1.0pct）；破损率≤0.40%、遗失率≤0.15%（分别-0.10pct/-0.05pct）"],
    ["验证样本量规则", "验证样本量=max(300, 上月该承运商承运运单数×5%)，且复查样本须覆盖整改涉及的全部线路、仓库、品类组合"],
    ["完成期限", "自整改启动日2026-11-06起14个日历日，即2026-11-20前完成整改并提交佐证"],
    ["复查日期", "整改完成期限后5个工作日，即2026-11-27复查；复查指标值达到目标值判闭环"],
    ["恰压线规则", "指标值恰等于考核阈值按达标（闭区间）处理，不生成整改事项，但须在台账中标注恰压线"],
    ["责任方口径", "承运商为第一责任方并承担整改执行；我方仓储运营、客服中心、信息系统部门按配合事项协同"],
    ["闭环判定", "复查指标值达到目标值→闭环归档；未达目标值→按升级措施阶梯处置并更新台账"],
    ["事项对应规则", "每个不达标指标对应一条整改事项；同一承运商多项不达标分别立项、并行整改、统一复查"],
]
write_table(ws2, 1, ["规范主题", "规范内容"], rule_rows, widths=[16, 120],
            title=f"{ENTITY} · 附件02 整改事项内容与目标规范",
            notes=["口径：目标值、样本量、期限、复查日期均为硬性口径，整改台账须逐项对齐。"])
ws3 = wb.create_sheet("扣罚与升级规则")
pen_rows = [
    ["当月应计扣罚", "按2026-10考核结果计提：不达标指标数=1扣月结算金额1.0%；不达标指标数≥2扣月结算金额1.5%；全部达标不扣罚",
     "扣罚金额=月结算金额×适用扣罚率，ROUND_HALF_UP保留2位（元）"],
    ["一级处置", "整改启动即执行：承运商自查并提交整改方案与佐证", "承运商管理组跟踪"],
    ["二级处置", "复查未达标：区域物流经理约谈承运商负责人，扣罚率上浮至2.0%（单项）/2.5%（多项），暂停新增线路准入", "区域物流经理"],
    ["三级处置", "复查未达标且整改态度消极：总部供应链委员会约谈，暂停新线路投标资格，纳入重点观察名单", "总部供应链委员会"],
    ["四级处置", "连续两月不达标：启动承运商降级评审，情节严重列入清退名单并启动备选承运商切换预案", "供应链与物流中心"],
    ["恰压线处理", "指标值恰等于阈值判达标不扣罚，但列入下月重点观察", "承运商管理组"],
]
write_table(ws3, 1, ["规则主题", "规则内容", "执行主体/口径"], pen_rows,
            widths=[14, 90, 40],
            title=f"{ENTITY} · 附件02 承运商扣罚与升级规则",
            notes=["口径：本规则仅适用于2026-10常规月度考核；大促专项考核另有专项条款。"])
wb.save(os.path.join(ATT, "附件02_考核指标与整改规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 承运商绩效考核台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "考核指标明细"
perf_att_rows = []
for code, ind, num, den, m, verdict, boundary in perf_rows:
    car = CAR_BY_CODE[code]
    iname, direction, thr, buf, numname = INDICATORS[ind]
    perf_att_rows.append([code, car[1], ind, iname, direction, numname, num, den,
                          float(m), thr, verdict])
write_table(ws, 1, ["承运商编码", "承运商名称", "指标编码", "指标名称", "判定方向",
                    "分子口径", "分子", "分母", "指标值", "考核阈值", "判定结果"],
            perf_att_rows, fmts={7: INT_FMT, 8: INT_FMT, 9: PCT6_FMT, 10: PCT6_FMT},
            widths=[10, 12, 10, 16, 8, 16, 8, 10, 12, 11, 10],
            title=f"{ENTITY} · 附件03 2026-10承运商绩效考核指标明细（{len(perf_att_rows)}条）",
            notes=["口径：指标值=分子÷分母保留6位小数；高优指标≥阈值达标、低优指标≤阈值达标；"
                   "恰压线指标值=阈值，按闭区间判达标。"])
ws2 = wb.create_sheet("承运商概况")
car_rows = []
for c in CARRIERS:
    unit = q2(c[4] / c[3])
    car_rows.append([c[0], c[1], c[2], c[3], c[4], unit])
write_table(ws2, 1, ["承运商编码", "承运商名称", "承运商类型", "月承运运单数",
                     "月结算金额元", "单票均价元"], car_rows,
            fmts={4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT}, widths=[10, 12, 12, 14, 14, 12],
            bold_last=True,
            title=f"{ENTITY} · 附件03 承运商2026-10经营概况",
            notes=["口径：月结算金额为当月承运服务费结算额；单票均价=结算金额÷运单数。"])
wb.save(os.path.join(ATT, "附件03_承运商绩效考核台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 问题定位明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "问题定位明细"
sl_rows = []
for s in SLICE_ROWS:
    sl_rows.append([s["car"], s["car_name"], s["ind"], s["ind_name"], s["dimtype"],
                    s["dimcode"], s["dimname"], s["size"], s["num"],
                    float(s["metric"]), s["thr"]])
write_table(ws, 1, ["承运商编码", "承运商名称", "不达标指标编码", "不达标指标名称",
                    "维度类型", "维度编码", "维度名称", "切片运单数", "指标分子",
                    "切片指标值", "考核阈值"], sl_rows,
            fmts={8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: PCT6_FMT},
            widths=[10, 12, 12, 16, 8, 10, 18, 11, 10, 12, 11],
            title=f"{ENTITY} · 附件04 不达标指标问题定位切片明细（{len(sl_rows)}行）",
            notes=["口径：仅收录不达标指标的切片数据；线路/仓库/品类为三个独立维度的边际汇总，"
                   "仓库维度按发货仓口径（线路→发货仓一一对应派生）；切片指标值=切片分子÷切片运单数，"
                   "各维度切片运单数与分子合计均等于该承运商当月总量。"])
ws2 = wb.create_sheet("维度字典")
dict_rows = []
for r in ROUTES:
    dict_rows.append(["线路", r[0], r[1], f"发货仓：{WH_BY_CODE[r[2]][1]}（{r[2]}）"])
for w in WAREHOUSES:
    dict_rows.append(["仓库", w[0], w[1], "发货仓口径"])
for c in CATEGORIES:
    dict_rows.append(["品类", c[0], c[1], "配送产品口径"])
write_table(ws2, 1, ["维度类型", "维度编码", "维度名称", "口径说明"], dict_rows,
            widths=[10, 10, 20, 30],
            title=f"{ENTITY} · 附件04 线路/仓库/品类维度字典",
            notes=["口径：线路=发货仓→目的大区；仓库=发货仓；品类=配送产品三类"
                   "（奶粉纸尿裤重货/常温标品/冷链辅食）。"])
wb.save(os.path.join(ATT, "附件04_问题定位明细台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 整改闭环与升级规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "闭环流程"
flow_rows = [
    ["F1 整改事项制定", "供应链与物流中心承运商管理组", "考核发布后3个工作日内（2026-11-05起）",
     "月度整改闭环台账（整改事项七要素齐全）"],
    ["F2 承运商确认", "各承运商接口人", "整改启动后2个工作日内（2026-11-08前）",
     "整改事项确认回执与首周推进计划"],
    ["F3 整改执行", "承运商主责，我方配合部门协同", "2026-11-06至2026-11-20",
     "整改佐证：流程文件、培训记录、抽检报告、系统配置截图"],
    ["F4 完成提交", "各承运商接口人", "完成期限前1个工作日（2026-11-19前）",
     "整改完成报告与佐证材料归档"],
    ["F5 复查验证", "承运商管理组+质检抽检", "复查日期2026-11-27当日",
     "复查记录：样本量、指标复测值、达标判定"],
    ["F6 闭环或升级", "供应链与物流中心", "复查后1个工作日内（2026-11-30前）",
     "闭环台账更新：闭环归档或升级处置记录"],
]
write_table(ws, 1, ["阶段", "责任方", "时限要求", "阶段产出"], flow_rows,
            widths=[18, 34, 34, 44],
            title=f"{ENTITY} · 附件05 月度整改闭环流程（六阶段）",
            notes=["口径：闭环台账按月归档；任一阶段超期由承运商管理组发起督办并记录。"])
ws2 = wb.create_sheet("复查判定规范")
rev_rows = [
    ["复查样本量", "按附件02规则执行：max(300, 上月承运运单数×5%)，须覆盖整改涉及的全部线路×仓库×品类组合，抽样比例不足判复查无效",
     "承运商管理组"],
    ["闭环判定", "复查期指标值达到目标值（高优≥目标值、低优≤目标值）判闭环；未达目标值判未闭环并启动升级", "承运商管理组+质检"],
    ["升级动作-单项", "复查未达标：区域物流经理约谈，扣罚率上浮至2.0%，暂停新增线路准入，整改期顺延15个日历日", "区域物流经理"],
    ["升级动作-多项", "复查未达标（承运商两项及以上指标未达标）：总部供应链委员会约谈，扣罚率上浮至2.5%，暂停新线路投标资格", "总部供应链委员会"],
    ["清退评审", "连续两月不达标：启动承运商降级评审，情节严重列入清退名单并启动备选承运商切换预案", "供应链与物流中心"],
    ["台账更新", "复查结论、是否升级、升级动作、下一复查日期须在复查后1个工作日内回填闭环台账", "承运商管理组"],
]
write_table(ws2, 1, ["判定主题", "判定规则", "执行主体"], rev_rows,
            widths=[16, 100, 22],
            title=f"{ENTITY} · 附件05 复查判定与升级动作规范",
            notes=["口径：本规范适用于2026-11月度整改闭环；目标值以附件02规范为准。"])
ws3 = wb.create_sheet("整改台账字段")
field_rows = [
    ["整改编号", "全局唯一，格式ZG-NN，按承运商不达标指标排序编号"],
    ["承运商", "承运商编码+名称，与附件01/03一致"],
    ["不达标指标", "指标编码+名称+当前指标值+考核阈值"],
    ["根因定位", "问题线路、问题仓库、问题品类三维定位结果"],
    ["整改事项", "具体整改内容描述，须可执行、可验证"],
    ["责任方", "承运商主责+我方配合部门，逐项明确"],
    ["目标值", "按附件02缓冲规则确定，须较阈值留有缓冲"],
    ["完成期限", "整改完成截止日期（2026-11-20）"],
    ["验证样本量", "复查验证样本量，按附件02规则计算"],
    ["复查日期", "整改复查日期（2026-11-27）"],
    ["升级措施", "复查未达标的升级处置条款"],
    ["执行状态", "待启动/进行中/已完成待复查/已闭环/已升级"],
    ["复查结论", "复查后回填：达标闭环/未达标升级"],
    ["是否升级", "由复查结论自动判定：未达标→是"],
]
write_table(ws3, 1, ["台账字段", "字段口径"], field_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 月度整改闭环台账必备字段",
            notes=["口径：交付物台账须覆盖以上全部字段；复查结论与是否升级为复查后回填项。"])
wb.save(os.path.join(ATT, "附件05_整改闭环与升级规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：承运商月度整改闭环台账（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "整改计划总览"
ws_perf = wb.create_sheet("承运商考核明细")
ws_car = wb.create_sheet("承运商概览")
ws_sl = wb.create_sheet("问题定位明细")
ws_rt = wb.create_sheet("根因定位结论")
ws_it = wb.create_sheet("整改事项台账")
ws_cl = wb.create_sheet("闭环校验")
ws_rp = wb.create_sheet("整改计划报告")

SUM = "'整改计划总览'"
PERF = "'承运商考核明细'"
CAR = "'承运商概览'"
SL = "'问题定位明细'"
RTS = "'根因定位结论'"
IT = "'整改事项台账'"
CL = "'闭环校验'"

PERF_FIRST, PERF_LAST = 4, 4 + len(perf_rows) - 1          # 4..27
CAR_FIRST, CAR_LAST = 4, 4 + len(CARRIERS) - 1             # 4..9
SL_FIRST, SL_LAST = 4, 4 + len(SLICE_ROWS) - 1             # 4..99
RT_FIRST, RT_LAST = 4, 4 + len(ROOT_ROWS) - 1              # 4..27
IT_FIRST, IT_LAST = 4, 4 + len(ITEMS) - 1                  # 4..11

PERF_LOOKUP = {(r[0], r[1]): r for r in perf_rows}
ROOT_LOOKUP = {(r[0], r[1], r[2]): r for r in ROOT_ROWS}

# ---- 承运商考核明细（24行）----
perf_head = ["指标键", "承运商编码", "承运商名称", "指标编码", "指标名称", "方向",
             "分子", "分母", "指标值", "考核阈值", "与阈值差距", "判定结果",
             "压线标记", "目标缓冲", "对应整改事项数"]
for ccol, h in enumerate(perf_head, 1):
    put(ws_perf, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_perf.cell(row=1, column=1,
             value=f"{ENTITY} · 2026-10承运商绩效考核明细（{len(perf_rows)}条）").font = TITLE_FONT
ws_perf.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(perf_head))
for i, (code, ind, num, den, m, verdict, boundary) in enumerate(perf_rows):
    r = PERF_FIRST + i
    iname, direction, thr, buf, _ = INDICATORS[ind]
    car = CAR_BY_CODE[code]
    key = f"{code}|{ind}"
    diff = q6(m - thr)
    item_cnt = sum(1 for it in ITEMS if it["car"] == code and it["ind"] == ind)
    vals = [
        key, code, car[1], ind, iname, direction,
        num, den,
        (f"=ROUND(G{r}/H{r},6)", float(m)),
        thr,
        (f"=ROUND(I{r}-J{r},6)", float(diff)),
        (f"=IF($F{r}=\"高优\",IF($I{r}>=$J{r},\"达标\",\"不达标\"),"
         f"IF($I{r}<=$J{r},\"达标\",\"不达标\"))", verdict),
        (f"=IF(ABS($K{r})<0.0000005,\"恰压线\",\"—\")", "恰压线" if boundary else "—"),
        buf,
        (f"=COUNTIFS({IT}!$B${IT_FIRST}:$B${IT_LAST},$B{r},{IT}!$D${IT_FIRST}:$D${IT_LAST},$D{r})",
         item_cnt),
    ]
    fmts = {1: None, 7: INT_FMT, 8: INT_FMT, 9: PCT6_FMT, 10: PCT6_FMT,
            11: RATIO6_FMT, 13: RATIO6_FMT, 14: RATIO6_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_perf, r, col, val, fmt=fmts.get(col))
autowidth(ws_perf, [11, 10, 12, 10, 16, 8, 8, 10, 12, 11, 12, 10, 9, 10, 14])
wrap_all(ws_perf)
print("perf sheet done")

# ---- 承运商概览（6行+合计）----
car_head = ["承运商编码", "承运商名称", "承运商类型", "月承运运单数", "月结算金额",
            "不达标指标数", "对应整改事项数", "扣罚率", "预计扣罚金额"]
for ccol, h in enumerate(car_head, 1):
    put(ws_car, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_car.cell(row=1, column=1,
            value=f"{ENTITY} · 承运商2026-10概览与扣罚测算（{len(CARRIERS)}家）").font = TITLE_FONT
ws_car.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(car_head))
for i, c in enumerate(CARRIERS):
    r = CAR_FIRST + i
    code = c[0]
    fc = car_fail_count[code]
    ic = sum(1 for it in ITEMS if it["car"] == code)
    rate = penalty_rate(fc)
    pen = car_penalty[code]
    vals = [
        code, c[1], c[2], c[3], c[4],
        (f"=COUNTIFS({PERF}!$B${PERF_FIRST}:$B${PERF_LAST},$A{r},{PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"不达标\")", fc),
        (f"=COUNTIFS({IT}!$B${IT_FIRST}:$B${IT_LAST},$A{r})", ic),
        (f"=IF($F{r}=0,0,IF($F{r}=1,0.01,0.015))", float(rate)),
        (f"=ROUND($E{r}*$H{r},2)", float(pen)),
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: PCT2_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_car, r, col, val, fmt=fmts.get(col))
tr = CAR_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None), (None, None, None), (None, None, None),
        (f"=SUM(D{CAR_FIRST}:D{CAR_LAST})", TOTAL_WAYBILLS, INT_FMT),
        (f"=SUM(E{CAR_FIRST}:E{CAR_LAST})", TOTAL_SETTLE, NUM2_FMT),
        (f"=SUM(F{CAR_FIRST}:F{CAR_LAST})", 8, INT_FMT),
        (f"=SUM(G{CAR_FIRST}:G{CAR_LAST})", 8, INT_FMT),
        (None, "—", None),
        (f"=SUM(I{CAR_FIRST}:I{CAR_LAST})", TOTAL_PENALTY, NUM2_FMT),
], 1):
    if f:
        put(ws_car, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_car, tr, col, cache if cache is not None else "", bold=True)
autowidth(ws_car, [10, 12, 12, 14, 14, 12, 14, 9, 14])
wrap_all(ws_car)
print("car sheet done")

# ---- 问题定位明细（96行）----
# 预计算组内排名
_groups = defaultdict(list)
for si, s in enumerate(SLICE_ROWS):
    _groups[(s["car"], s["ind"], s["dimtype"])].append(si)
rank_of = {}
for gkey, idxs in _groups.items():
    mets = [SLICE_ROWS[i]["metric"] for i in idxs]
    direction = SLICE_ROWS[idxs[0]]["direction"]
    for j, si in enumerate(idxs):
        rank_of[si] = worse_rank(mets, j, direction)

sl_head = ["承运商编码", "承运商名称", "指标编码", "指标名称", "方向", "维度类型",
           "维度编码", "维度名称", "切片运单数", "指标分子", "切片指标值",
           "考核阈值", "切片判定", "组内最差排名", "是否根因切片"]
for ccol, h in enumerate(sl_head, 1):
    put(ws_sl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sl.cell(row=1, column=1,
           value=f"{ENTITY} · 不达标指标问题定位切片明细（{len(SLICE_ROWS)}行）").font = TITLE_FONT
ws_sl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sl_head))
for si, s in enumerate(SLICE_ROWS):
    r = SL_FIRST + si
    rank = rank_of[si]
    direction = s["direction"]
    worse_op = "<" if direction == "高优" else ">"
    rank_f = (f"=COUNTIFS($A${SL_FIRST}:$A${SL_LAST},$A{r},$C${SL_FIRST}:$C${SL_LAST},$C{r},"
              f"$F${SL_FIRST}:$F${SL_LAST},$F{r},$K${SL_FIRST}:$K${SL_LAST},\"{worse_op}\"&$K{r})+1")
    vals = [
        s["car"], s["car_name"], s["ind"], s["ind_name"], s["direction"], s["dimtype"],
        s["dimcode"], s["dimname"], s["size"], s["num"],
        (f"=ROUND(J{r}/I{r},6)", float(s["metric"])),
        s["thr"],
        (f"=IF($E{r}=\"高优\",IF($K{r}>=$L{r},\"达标\",\"不达标\"),"
         f"IF($K{r}<=$L{r},\"达标\",\"不达标\"))", s["verdict"]),
        (rank_f, rank),
        (f"=IF($N{r}=1,\"是\",\"否\")", "是" if rank == 1 else "否"),
    ]
    fmts = {5: None, 9: INT_FMT, 10: INT_FMT, 11: PCT6_FMT, 12: PCT6_FMT,
            14: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sl, r, col, val, fmt=fmts.get(col))
autowidth(ws_sl, [10, 12, 10, 16, 8, 8, 10, 18, 11, 10, 12, 11, 10, 12, 12])
wrap_all(ws_sl)
print("slice sheet done")

# ---- 根因定位结论（24行）----
rt_head = ["承运商编码", "承运商名称", "指标编码", "指标名称", "维度类型",
           "维度编码", "维度名称", "根因切片指标值", "验证结果"]
for ccol, h in enumerate(rt_head, 1):
    put(ws_rt, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rt.cell(row=1, column=1,
           value=f"{ENTITY} · 不达标指标根因定位结论（{len(ROOT_ROWS)}条）").font = TITLE_FONT
ws_rt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rt_head))
for i, (car, ind, dimtype, dimcode, dimname, wm) in enumerate(ROOT_ROWS):
    r = RT_FIRST + i
    car_name = CAR_BY_CODE[car][1]
    iname = INDICATORS[ind][0]
    sumifs_f = (f"=SUMIFS({SL}!$K${SL_FIRST}:$K${SL_LAST},{SL}!$A${SL_FIRST}:$A${SL_LAST},$A{r},"
                f"{SL}!$C${SL_FIRST}:$C${SL_LAST},$C{r},{SL}!$F${SL_FIRST}:$F${SL_LAST},$E{r},"
                f"{SL}!$G${SL_FIRST}:$G${SL_LAST},$F{r})")
    cntifs_f = (f"=COUNTIFS({SL}!$A${SL_FIRST}:$A${SL_LAST},$A{r},{SL}!$C${SL_FIRST}:$C${SL_LAST},$C{r},"
                f"{SL}!$F${SL_FIRST}:$F${SL_LAST},$E{r},{SL}!$G${SL_FIRST}:$G${SL_LAST},$F{r},"
                f"{SL}!$N${SL_FIRST}:$N${SL_LAST},1)")
    vals = [
        car, car_name, ind, iname, dimtype, dimcode, dimname,
        (sumifs_f, float(wm)),
        (f"=IF({cntifs_f}=1,\"已验证\",\"异常\")", "已验证"),
    ]
    fmts = {8: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rt, r, col, val, fmt=fmts.get(col))
autowidth(ws_rt, [10, 12, 10, 16, 8, 10, 18, 14, 10])
wrap_all(ws_rt)
print("root sheet done")

# ---- 整改事项台账（8行）----
it_head = ["整改编号", "承运商编码", "承运商名称", "指标编码", "指标名称", "方向",
           "当前指标值", "考核阈值", "与阈值差距", "根因线路", "根因仓库", "根因品类",
           "整改事项", "责任方", "目标值", "目标口径", "完成期限", "复查日期",
           "验证样本量", "升级措施", "执行状态", "复查结论", "是否升级",
           "唯一性校验", "目标缓冲校验", "期限顺序校验", "样本量校验", "指标键"]
for ccol, h in enumerate(it_head, 1):
    put(ws_it, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_it.cell(row=1, column=1,
           value=f"{ENTITY} · 月度承运商整改事项台账（{len(ITEMS)}项）").font = TITLE_FONT
ws_it.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(it_head))
for i, it in enumerate(ITEMS):
    r = IT_FIRST + i
    car, ind = it["car"], it["ind"]
    pr = PERF_LOOKUP[(car, ind)]
    cur_m, thr = pr[4], INDICATORS[ind][2]
    key = f"{car}|{ind}"
    rt_dim = ROOT_LOOKUP[(car, ind, "线路")]
    wh_dim = ROOT_LOOKUP[(car, ind, "仓库")]
    cat_dim = ROOT_LOOKUP[(car, ind, "品类")]
    target = it["target"]
    buf_min_hi = Decimal("0.005")
    buf_min_lo = Decimal("0.0002")
    sample = it["sample"]
    vals = [
        it["iid"], car, it["car_name"], ind, it["ind_name"], it["direction"],
        (f"=INDEX({PERF}!$I${PERF_FIRST}:$I${PERF_LAST},MATCH($AB{r},{PERF}!$A${PERF_FIRST}:$A${PERF_LAST},0))",
         float(cur_m)),
        (f"=INDEX({PERF}!$J${PERF_FIRST}:$J${PERF_LAST},MATCH($AB{r},{PERF}!$A${PERF_FIRST}:$A${PERF_LAST},0))",
         float(thr)),
        (f"=ROUND(ABS($G{r}-$H{r}),6)", float(q6(abs(cur_m - thr)))),
        f"{rt_dim[3]} {rt_dim[4]}",
        f"{wh_dim[3]} {wh_dim[4]}",
        f"{cat_dim[3]} {cat_dim[4]}",
        it["action"], it["owner"],
        (f"=INDEX({PERF}!$J${PERF_FIRST}:$J${PERF_LAST},MATCH($AB{r},{PERF}!$A${PERF_FIRST}:$A${PERF_LAST},0))"
         f"+INDEX({PERF}!$N${PERF_FIRST}:$N${PERF_LAST},MATCH($AB{r},{PERF}!$A${PERF_FIRST}:$A${PERF_LAST},0))",
         float(target)),
        it["target_desc"],
        it["deadline"], it["review"],
        (f"=MAX(300,ROUND(INDEX({CAR}!$D${CAR_FIRST}:$D${CAR_LAST},"
         f"MATCH($B{r},{CAR}!$A${CAR_FIRST}:$A${CAR_LAST},0))*0.05,0))", sample),
        it["esc"],
        "待启动",
        "",
        (f"=IF($V{r}=\"\",\"待复查\",IF($V{r}=\"未达标\",\"是\",\"否\"))", "待复查"),
        (f"=COUNTIFS($B${IT_FIRST}:$B${IT_LAST},$B{r},$D${IT_FIRST}:$D${IT_LAST},$D{r})", 1),
        (f"=IF($F{r}=\"高优\",IF($O{r}>=$H{r}+{buf_min_hi},\"通过\",\"异常\"),"
         f"IF($O{r}<=$H{r}-{buf_min_lo},\"通过\",\"异常\"))", "通过"),
        (f"=IF($R{r}>$Q{r},\"通过\",\"异常\")", "通过"),
        (f"=IF(AND($S{r}>=300,$S{r}>=INDEX({CAR}!$D${CAR_FIRST}:$D${CAR_LAST},"
         f"MATCH($B{r},{CAR}!$A${CAR_FIRST}:$A${CAR_LAST},0))*0.05),\"通过\",\"异常\")", "通过"),
        key,
    ]
    fmts = {7: PCT6_FMT, 8: PCT6_FMT, 9: RATIO6_FMT, 15: PCT6_FMT,
            17: DATE_FMT, 18: DATE_FMT, 19: INT_FMT, 24: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_it, r, col, val, fmt=fmts.get(col))
autowidth(ws_it, [9, 10, 12, 9, 14, 8, 11, 10, 11, 20, 12, 16, 52, 40, 10, 34,
                   12, 12, 11, 52, 9, 9, 9, 10, 11, 12, 11, 11])
wrap_all(ws_it)
print("item sheet done")

# ---- 闭环校验 ----
cl_head = ["校验项", "实测值", "期望值", "差异", "判定", "说明"]
for ccol, h in enumerate(cl_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · 月度整改闭环台账闭环校验").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cl_head))

cls_rows = []   # (name, B formula, B cache, C formula/literal, C cache, note)
cls_rows.append(("整改事项数",
                 f"=COUNTA({IT}!$A${IT_FIRST}:$A${IT_LAST})", 8,
                 f"=COUNTIFS({PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"不达标\")", 8,
                 "事项数须等于不达标指标数"))
cls_rows.append(("事项-指标唯一性违规数",
                 f"=COUNTIF({IT}!$X${IT_FIRST}:$X${IT_LAST},\">1\")", 0,
                 0, 0, "每个不达标指标恰对应一条事项"))
cls_rows.append(("不达标指标未建事项数",
                 f"=COUNTIFS({PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"不达标\",{PERF}!$O${PERF_FIRST}:$O${PERF_LAST},0)", 0,
                 0, 0, "考核侧反向核对"))
cls_rows.append(("达标指标误建事项数",
                 f"=COUNTIFS({PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"达标\",{PERF}!$O${PERF_FIRST}:$O${PERF_LAST},\">0\")", 0,
                 0, 0, "恰压线等达标指标不得建事项"))
cls_rows.append(("目标缓冲校验异常数",
                 f"=COUNTIF({IT}!$Y${IT_FIRST}:$Y${IT_LAST},\"异常\")", 0,
                 0, 0, "目标值须较阈值留缓冲"))
cls_rows.append(("期限顺序校验异常数",
                 f"=COUNTIF({IT}!$Z${IT_FIRST}:$Z${IT_LAST},\"异常\")", 0,
                 0, 0, "复查日期须晚于完成期限"))
cls_rows.append(("样本量校验异常数",
                 f"=COUNTIF({IT}!$AA${IT_FIRST}:$AA${IT_LAST},\"异常\")", 0,
                 0, 0, "样本量≥300且≥运单数5%"))
cls_rows.append(("承运商数",
                 f"=COUNTA({CAR}!$A${CAR_FIRST}:$A${CAR_LAST})", 6,
                 6, 6, "整改对象承运商数"))
cls_rows.append(("不达标指标总数",
                 f"=COUNTIFS({PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"不达标\")", 8,
                 8, 8, "四项指标中不达标条数"))
cls_rows.append(("恰压线判例数",
                 f"=COUNTIFS({PERF}!$M${PERF_FIRST}:$M${PERF_LAST},\"恰压线\")", 4,
                 4, 4, "C01回传/C02遗失/C03破损/C04准时"))
cls_rows.append(("根因切片数",
                 f"=COUNTIFS({SL}!$O${SL_FIRST}:$O${SL_LAST},\"是\")", 24,
                 24, 24, "8指标×3维度各1个最差切片"))
cls_rows.append(("预计扣罚合计",
                 f"=SUM({CAR}!$I${CAR_FIRST}:$I${CAR_LAST})", float(TOTAL_PENALTY),
                 float(TOTAL_PENALTY), float(TOTAL_PENALTY), "单项1%/多项1.5%勾稽"))
cls_rows.append(("多指标不达标承运商数",
                 f"=COUNTIFS({CAR}!$F${CAR_FIRST}:$F${CAR_LAST},\">1\")", 2,
                 2, 2, "C05/C06各2项不达标"))
# 切片闭合：每个不达标指标×3维度×2指标（运单数/分子）=48行
for spec in FAIL_SPECS:
    car_code, ind_code = spec[0], spec[1]
    N = PERF_NUM[(car_code, ind_code)]
    W = CAR_BY_CODE[car_code][3]
    pair_key = f"{car_code}|{ind_code}"
    for dimtype in ("线路", "仓库", "品类"):
        crit = (f"{SL}!$A${SL_FIRST}:$A${SL_LAST},\"{car_code}\","
                f"{SL}!$C${SL_FIRST}:$C${SL_LAST},\"{ind_code}\","
                f"{SL}!$F${SL_FIRST}:$F${SL_LAST},\"{dimtype}\"")
        cls_rows.append((f"切片运单数闭合｜{car_code}·{ind_code}·{dimtype}",
                         f"=SUMIFS({SL}!$I${SL_FIRST}:$I${SL_LAST},{crit})", W,
                         f"=INDEX({CAR}!$D${CAR_FIRST}:$D${CAR_LAST},"
                         f"MATCH(\"{car_code}\",{CAR}!$A${CAR_FIRST}:$A${CAR_LAST},0))", W,
                         "切片运单数合计=承运商当月运单数"))
        cls_rows.append((f"切片分子闭合｜{car_code}·{ind_code}·{dimtype}",
                         f"=SUMIFS({SL}!$J${SL_FIRST}:$J${SL_LAST},{crit})", N,
                         f"=INDEX({PERF}!$G${PERF_FIRST}:$G${PERF_LAST},"
                         f"MATCH(\"{pair_key}\",{PERF}!$A${PERF_FIRST}:$A${PERF_LAST},0))", N,
                         "切片分子合计=承运商该指标分子"))

CLS_LAST = 3 + len(cls_rows)
for idx, (name, bf, bc, cf, cc, note) in enumerate(cls_rows):
    r = 4 + idx
    put(ws_cl, r, 1, name)
    put(ws_cl, r, 2, (bf, bc), fmt=INT_FMT if isinstance(bc, int) else NUM2_FMT)
    if isinstance(cf, str) and cf.startswith("="):
        put(ws_cl, r, 3, (cf, cc), fmt=INT_FMT if isinstance(cc, int) else NUM2_FMT)
    else:
        put(ws_cl, r, 3, cc, fmt=INT_FMT if isinstance(cc, int) else NUM2_FMT)
    put(ws_cl, r, 4, (f"=B{r}-C{r}", Decimal("0")), fmt=RATIO6_FMT)
    put(ws_cl, r, 5, (f"=IF(ABS($D{r})<0.0000005,\"闭合\",\"不闭合\")", "闭合"))
    put(ws_cl, r, 6, note)
autowidth(ws_cl, [34, 12, 12, 12, 9, 44])
wrap_all(ws_cl)
print("closure sheet done; rows:", len(cls_rows))

# ---- 整改计划总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PERIOD}月度承运商整改计划总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ov_rows = [
    ("承运商数", (f"=COUNTA({CAR}!$A${CAR_FIRST}:$A${CAR_LAST})", len(CARRIERS)), "家", "附件01整改对象清单"),
    ("考核指标数", 4, "项", "4项KPI×6家承运商=24条考核记录"),
    ("不达标指标数", (f"=COUNTIFS({PERF}!$L${PERF_FIRST}:$L${PERF_LAST},\"不达标\")", 8),
     "项", "准时率/破损率/遗失率/回传率中不达标条数"),
    ("整改事项数", (f"=COUNTA({IT}!$A${IT_FIRST}:$A${IT_LAST})", len(ITEMS)),
     "项", "与不达标指标一一对应"),
    ("恰压线判例数", (f"=COUNTIFS({PERF}!$M${PERF_FIRST}:$M${PERF_LAST},\"恰压线\")", 4),
     "项", "C01回传/C02遗失/C03破损/C04准时恰=阈值判达标不建事项"),
    ("根因定位结论数", (f"=COUNTA({RTS}!$A${RT_FIRST}:$A${RT_LAST})", len(ROOT_ROWS)),
     "条", "8个不达标指标×3维度"),
    ("问题根因切片数", (f"=COUNTIFS({SL}!$O${SL_FIRST}:$O${SL_LAST},\"是\")", 24),
     "个", "线路/仓库/品类各维度组内最差切片"),
    ("涉及线路数", 5, "条", "RT01-RT05五条核心线路全覆盖"),
    ("涉及仓库数", 4, "个", "华东/华南/华北/西南四仓全覆盖"),
    ("涉及品类数", 3, "类", "重货/常温标品/冷链辅食全覆盖"),
    ("承运运单合计", (f"=SUM({CAR}!$D${CAR_FIRST}:$D${CAR_LAST})", TOTAL_WAYBILLS),
     "单", "2026-10当月承运运单数"),
    ("月结算金额合计", (f"=SUM({CAR}!$E${CAR_FIRST}:$E${CAR_LAST})", TOTAL_SETTLE),
     "元", "六家承运商当月结算合计"),
    ("预计扣罚合计", (f"=SUM({CAR}!$I${CAR_FIRST}:$I${CAR_LAST})", TOTAL_PENALTY),
     "元", "单项不达标1.0%/多项不达标1.5%"),
    ("多指标不达标承运商数", (f"=COUNTIFS({CAR}!$F${CAR_FIRST}:$F${CAR_LAST},\">1\")", 2),
     "家", "C05通达联运/C06迅捷货运各2项"),
    ("闭环校验不闭合项数", (f"=COUNTIF({CL}!$E$4:$E${CLS_LAST},\"不闭合\")", 0),
     "项", "全部校验须闭合"),
    ("全部闭合", ("=IF(B18=0,\"是\",\"否\")", "是"), "判定", "不闭合项数=0即全部闭合"),
]
for ri, (name, val, unit, note) in enumerate(ov_rows, 4):
    for col, v in enumerate([name, val, unit, note], 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {15, 16}:
                fmt = NUM2_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 16, 6, 62])
wrap_all(ws)
print("summary sheet done")

# ---- 整改计划报告 ----
ws = ws_rp
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PERIOD}月度承运商整改计划报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

# 逐项根因行
root_lines = []
for it in ITEMS:
    car, ind = it["car"], it["ind"]
    parts = []
    for dimtype in ("线路", "仓库", "品类"):
        rd = ROOT_LOOKUP[(car, ind, dimtype)]
        parts.append(f"{dimtype}:{rd[3]} {rd[4]}({float(rd[5]):.4%})")
    cur = PERF_LOOKUP[(car, ind)]
    root_lines.append(
        f"{it['iid']} {it['car_name']}·{it['ind_name']}：当前{float(cur[4]):.4%} vs 阈值"
        f"{float(INDICATORS[ind][2]):.2%}；根因{'；'.join(parts)}；"
        f"目标{float(it['target']):.2%}，期限{it['deadline'].isoformat()}，"
        f"复查{it['review'].isoformat()}，样本{it['sample']}单。")

rep_sections = [
    ("一、整改范围与口径",
     f"本次为{ENTITY}（{LEGAL_ENTITY}）2026-10常规月度承运商绩效整改，覆盖{len(CARRIERS)}家承运商"
     f"×4项考核指标（准时率、破损率、遗失率、签收影像回传率）共{len(perf_rows)}条考核记录。"
     "四项指标统一以当月承运运单数为分母，指标值保留6位小数；高优指标≥阈值、低优指标≤阈值判达标，"
     "恰压线按闭区间判达标。本任务为常态化月度绩效整改，与大促峰值保障专项无关。"),
    ("二、考核结果总体",
     f"2026-10当月承运运单合计{TOTAL_WAYBILLS:,}单，月结算金额合计{TOTAL_SETTLE:,.2f}元。"
     f"24条考核记录中{len(FAIL_PAIRS)}条不达标：{', '.join(sorted(set(f[0] for f in FAIL_PAIRS)))}"
     f"中C05通达联运、C06迅捷货运各2项不达标，C01-C04各1项不达标。"
     f"另有{len(BOUNDARY_PAIRS)}条恰压线判例（C01回传98.000000%、C02遗失0.200000%、"
     "C03破损0.500000%、C04准时95.000000%）按闭区间判达标，不生成整改事项。"),
    ("三、不达标指标与根因定位",
     "按线路、仓库、品类三维定位，各不达标指标的组内最差切片如下（切片指标值为组内最差且越过阈值）：\n"
     + "\n".join(root_lines)),
    ("四、整改事项与目标",
     f"共制定{len(ITEMS)}条整改事项，与8个不达标指标一一对应。每项均明确整改内容、责任方"
     "（承运商主责+我方配合部门）、目标值（较阈值留缓冲：准时率≥96%、回传率≥99%、"
     "破损率≤0.40%、遗失率≤0.15%）、完成期限2026-11-20、验证样本量"
     "（max(300,上月运单数×5%)）、复查日期2026-11-27与未达标升级措施。"),
    ("五、扣罚测算",
     "按考核结果计提当月扣罚：单项不达标扣月结算金额1.0%、两项及以上不达标扣1.5%。"
     f"C01扣罚{float(car_penalty['C01']):,.2f}元、C02扣罚{float(car_penalty['C02']):,.2f}元、"
     f"C03扣罚{float(car_penalty['C03']):,.2f}元、C04扣罚{float(car_penalty['C04']):,.2f}元、"
     f"C05扣罚{float(car_penalty['C05']):,.2f}元、C06扣罚{float(car_penalty['C06']):,.2f}元，"
     f"预计扣罚合计{TOTAL_PENALTY:,.2f}元，已在承运商概览表按公式勾稽。"),
    ("六、闭环校验",
     f"闭环校验共{len(cls_rows)}项：事项数与不达标指标数一致且一一对应、恰压线与达标指标零误建、"
     "目标值缓冲/期限顺序/样本量规则全部通过、96个切片在线路/仓库/品类三维度的运单数与分子"
     "合计均与承运商当月总量闭合、预计扣罚合计与承运商概览勾稽一致，"
     "全部判定闭合、差异为0，可作为月度整改闭环台账的可信底稿。"),
    ("七、整改建议",
     "1. 8条整改事项按2026-11-20期限推进，承运商管理组每周跟踪执行状态并于2026-11-27统一复查。\n"
     "2. C05、C06两家多指标不达标承运商执行更高强度督导，复查未达标即按升级条款上浮扣罚并暂停准入。\n"
     "3. 冷链辅食在C01/C05/C06多条线路上反复出现根因，建议冷链品类专项排查温控与时效全链路。\n"
     "4. 签收影像回传类问题集中在华南仓与西南仓线路，建议将影像回传纳入派送结算前置条件。\n"
     "5. 恰压线4条指标列入下月重点观察，避免边界指标滑入不达标。"),
]
r = 3
for title, body in rep_sections:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十三、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_承运商月度整改闭环台账.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_p2 = wbv["承运商考核明细"]
ws_c2 = wbv["承运商概览"]
ws_s2 = wbv["问题定位明细"]
ws_r2 = wbv["根因定位结论"]
ws_i2 = wbv["整改事项台账"]
ws_k2 = wbv["闭环校验"]
ws_u2 = wbv["整改计划总览"]

errors = []
# 1) 考核明细行数与判定计数
n_perf = sum(1 for i in range(PERF_FIRST, PERF_LAST + 1) if ws_p2.cell(row=i, column=2).value)
if n_perf != 24:
    errors.append(f"考核明细行数 {n_perf} != 24")
n_fail = sum(1 for i in range(PERF_FIRST, PERF_LAST + 1)
             if ws_p2.cell(row=i, column=12).value == "不达标")
if n_fail != 8:
    errors.append(f"不达标指标数 {n_fail} != 8")
n_bound = sum(1 for i in range(PERF_FIRST, PERF_LAST + 1)
              if ws_p2.cell(row=i, column=13).value == "恰压线")
if n_bound != 4:
    errors.append(f"恰压线判例数 {n_bound} != 4")
# 2) 承运商概览扣罚合计
pen_sum = sum(ws_c2.cell(row=i, column=9).value or 0 for i in range(CAR_FIRST, CAR_LAST + 1))
if abs(D(pen_sum) - TOTAL_PENALTY) > Decimal("0.005"):
    errors.append(f"扣罚合计 {pen_sum} != {TOTAL_PENALTY}")
# 3) 问题定位明细行数与根因切片数
n_sl = sum(1 for i in range(SL_FIRST, SL_LAST + 1) if ws_s2.cell(row=i, column=1).value)
if n_sl != 96:
    errors.append(f"切片行数 {n_sl} != 96")
n_root_sl = sum(1 for i in range(SL_FIRST, SL_LAST + 1)
                if ws_s2.cell(row=i, column=15).value == "是")
if n_root_sl != 24:
    errors.append(f"根因切片数 {n_root_sl} != 24")
# 4) 根因结论验证全过
n_rt_bad = sum(1 for i in range(RT_FIRST, RT_LAST + 1)
               if ws_r2.cell(row=i, column=9).value != "已验证")
if n_rt_bad:
    errors.append(f"根因验证异常 {n_rt_bad} 行")
# 5) 整改事项行数与样本量
n_it = sum(1 for i in range(IT_FIRST, IT_LAST + 1) if ws_i2.cell(row=i, column=1).value)
if n_it != 8:
    errors.append(f"整改事项数 {n_it} != 8")
for it in ITEMS:
    found = False
    for i in range(IT_FIRST, IT_LAST + 1):
        if ws_i2.cell(row=i, column=28).value == f"{it['car']}|{it['ind']}":
            if ws_i2.cell(row=i, column=19).value != it["sample"]:
                errors.append(f"{it['iid']} 样本量 {ws_i2.cell(row=i, column=19).value} != {it['sample']}")
            found = True
            break
    if not found:
        errors.append(f"{it['iid']} 键未找到")
# 6) 闭环校验全部闭合
n_not_closed = sum(1 for i in range(4, CLS_LAST + 1)
                   if ws_k2.cell(row=i, column=5).value != "闭合")
if n_not_closed:
    errors.append(f"闭环校验不闭合 {n_not_closed} 行")
# 7) 总览关键值
ov_checks = [(4, 6), (5, 4), (6, 8), (7, 8), (8, 4), (16, float(TOTAL_PENALTY)), (19, "是")]
for rr, exp in ov_checks:
    v = ws_u2.cell(row=rr, column=2).value
    if isinstance(exp, str):
        if v != exp:
            errors.append(f"总览B{rr}={v} 期望{exp}")
    elif abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": PERIOD,
    "assess_date": ASSESS_DATE.isoformat(),
    "rect_start": RECT_START.isoformat(),
    "deadline": DEADLINE.isoformat(),
    "review_date": REVIEW_DATE.isoformat(),
    "carriers": len(CARRIERS),
    "indicators": len(IND_ORDER),
    "perf_records": len(perf_rows),
    "failing_pairs": len(FAIL_PAIRS),
    "boundary_cases": len(BOUNDARY_PAIRS),
    "slice_rows": len(SLICE_ROWS),
    "root_rows": len(ROOT_ROWS),
    "items": len(ITEMS),
    "closure_checks": len(cls_rows),
    "total_waybills": TOTAL_WAYBILLS,
    "total_settlement": float(TOTAL_SETTLE),
    "total_penalty": float(TOTAL_PENALTY),
    "per_carrier": {
        c[0]: {"name": c[1], "type": c[2], "waybills": c[3],
               "settlement": float(c[4]), "fail_count": car_fail_count[c[0]],
               "penalty_rate": float(penalty_rate(car_fail_count[c[0]])),
               "penalty": float(car_penalty[c[0]])}
        for c in CARRIERS
    },
    "fail_pairs": [list(p) for p in FAIL_PAIRS],
    "boundary_pairs": [list(p) for p in BOUNDARY_PAIRS],
    "root_causes": [
        {"carrier": r[0], "indicator": r[1], "dim": r[2],
         "dim_code": r[3], "dim_name": r[4], "metric": float(r[5])}
        for r in ROOT_ROWS
    ],
    "sample_sizes": {it["iid"]: it["sample"] for it in ITEMS},
    "attachments": [
        "附件01_承运商整改任务总账.xlsx",
        "附件02_考核指标与整改规范.xlsx",
        "附件03_承运商绩效考核台账.xlsx",
        "附件04_问题定位明细台账.xlsx",
        "附件05_整改闭环与升级规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_承运商月度整改闭环台账.xlsx",
    "assertions": {
        "carriers_eq_6": len(CARRIERS) == 6,
        "indicators_eq_4": len(IND_ORDER) == 4,
        "perf_records_eq_24": len(perf_rows) == 24,
        "failing_eq_8": len(FAIL_PAIRS) == 8,
        "boundary_eq_4": len(BOUNDARY_PAIRS) == 4,
        "slice_rows_eq_96": len(SLICE_ROWS) == 96,
        "root_rows_eq_24": len(ROOT_ROWS) == 24,
        "items_eq_8": len(ITEMS) == 8,
        "closure_checks_eq_61": len(cls_rows) == 61,
        "total_waybills_eq_120100": TOTAL_WAYBILLS == 120100,
        "total_settlement_eq_7181000": TOTAL_SETTLE == Decimal("7181000.00"),
        "total_penalty_eq_83900": TOTAL_PENALTY == Decimal("83900.00"),
        "penalty_c05_c06_1_5pct": car_penalty["C05"] == Decimal("25020.00")
            and car_penalty["C06"] == Decimal("11250.00"),
        "penalty_single_1pct": all(car_penalty[c] == q2(CAR_BY_CODE[c][4] * Decimal("0.01"))
                                    for c in ["C01", "C02", "C03", "C04"]),
        "sample_sizes_rule": all(it["sample"] == max(300, int((D(CAR_BY_CODE[it["car"]][3]) * D("0.05"))
                                                       .quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
                                for it in ITEMS),
        "targets_buffered": all(
            (it["target"] > INDICATORS[it["ind"]][2]) if it["direction"] == "高优"
            else (it["target"] < INDICATORS[it["ind"]][2]) for it in ITEMS),
        "deadline_before_review": DEADLINE < REVIEW_DATE,
        "detail_fail_eq_8": n_fail == 8,
        "detail_boundary_eq_4": n_bound == 4,
        "car_penalty_sum_eq_total": abs(D(pen_sum) - TOTAL_PENALTY) <= Decimal("0.005"),
        "slice_rows_96": n_sl == 96,
        "root_slices_24": n_root_sl == 24,
        "root_all_verified": n_rt_bad == 0,
        "items_8": n_it == 8,
        "closure_all_closed": n_not_closed == 0,
        "overview_all_closed": ws_u2.cell(row=19, column=2).value == "是",
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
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
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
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
TMP = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
