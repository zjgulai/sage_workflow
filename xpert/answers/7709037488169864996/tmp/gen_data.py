#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488169864996 经销商经营工作流 > 设定经销商销售目标（P2，meta_hit=false）
场景：棉朵BloomBaby 12 家经销商近 12 个月（2025-01~2025-12）销售额、同比增长率、
      综合毛利率、终端网点数、区域母婴消费潜力、库存承载能力与回款表现画像，
      设定 2026 年度经销商销售目标：拆解年度/季度/月度目标，输出基础目标、
      挑战目标、品类结构目标、区域权重与目标达成可行性校验。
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

TID = "7709037488169864996"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
HIST_YEAR = 2025                      # 历史依据期：2025-01~2025-12
TARGET_YEAR = 2026                    # 目标年度：2026-01~2026-12
BASE_DATE = date(2026, 1, 10)         # 目标设定基准日
N_DEALERS = 12
N_REGIONS = 7
N_CATS = 6
N_MONTHS = 12

# 目标设定模型参数（附件05 规范同口径；公式中以字面量/参数单元格引用）
G_TARGET = Decimal("0.12")            # 公司基础目标增长率 12%
R_MIN = Decimal("0.02")               # 基础增长率下限 2%
R_MAX = Decimal("0.22")               # 基础增长率上限 22%
K_W_G, K_W_P, K_W_H = 0.40, 0.30, 0.30   # 综合增长系数权重：增长/潜力/健康
H_W_M, H_W_N, H_W_I, H_W_R = 0.30, 0.20, 0.25, 0.25  # 健康指数：毛利/网点/库存/回款
STOCK_MONTHS = Decimal("2.0")         # 目标库存需求=目标×成本率×备货月数/12
C_FLOOR, C_CAP = Decimal("0.03"), Decimal("0.08")    # 挑战系数区间
C_G_MULT = Decimal("0.4")
F5_MULT, F5_ADD, F5_CAP = 1.6, 0.03, 0.25   # 挑战可行上限=min(g*1.6+3pp,25%)
F1_ADD = Decimal("0.06")              # F1：r<=min(g+6pp,22%)
F2_LO, F2_HI = 200000, 320000         # 单网点产出预警带（元/网点/年）
F2_FAIL_LO, F2_FAIL_HI = 150000, 400000
F3_PASS, F3_WARN = Decimal("0.90"), Decimal("1.0")  # 库存承载比=需求/上限
F4_PASS, F4_FAIL = Decimal("0.93"), Decimal("0.86")  # 回款及时率
REG_BIAS = Decimal("0.05")            # 区域权重-潜力偏差阈值 5pp
CLOSE_TOL = Decimal("0.05")           # 品类/期间尾差闭合容差（元）

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用 P2 参考结构）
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
# 二、经销商主数据（12 家 × 7 大区，指标为输入事实）
# ============================================================
# 字段: code, name, province, region, outlets, g(同比增长率), m(毛利率),
#       p(区域母婴消费潜力指数0-100), dsi(库存周转天数), cap(库存承载上限元),
#       pay(回款及时率), sales(近12月销售额元)
DEALERS = [
    ("D01", "棉朵BloomBaby上海经销商", "上海", "华东", 86, Decimal("0.14"), Decimal("0.30"),
     88, 38, 3000000, Decimal("0.96"), 18600000),
    ("D02", "棉朵BloomBaby浙江经销商", "浙江", "华东", 64, Decimal("0.11"), Decimal("0.29"),
     82, 42, 2000000, Decimal("0.93"), 13200000),
    ("D03", "棉朵BloomBaby广东经销商", "广东", "华南", 92, Decimal("0.16"), Decimal("0.31"),
     90, 35, 3200000, Decimal("0.97"), 20500000),
    ("D04", "棉朵BloomBaby福建经销商", "福建", "华南", 48, Decimal("0.09"), Decimal("0.28"),
     76, 46, 1500000, Decimal("0.93"), 9800000),
    ("D05", "棉朵BloomBaby北京经销商", "北京", "华北", 78, Decimal("0.10"), Decimal("0.32"),
     85, 33, 2500000, Decimal("0.95"), 17200000),
    ("D06", "棉朵BloomBaby山东经销商", "山东", "华北", 70, Decimal("0.08"), Decimal("0.27"),
     74, 48, 1800000, Decimal("0.90"), 11800000),
    ("D07", "棉朵BloomBaby湖北经销商", "湖北", "华中", 58, Decimal("0.12"), Decimal("0.29"),
     80, 40, 1600000, Decimal("0.94"), 10500000),
    ("D08", "棉朵BloomBaby湖南经销商", "湖南", "华中", 52, Decimal("0.07"), Decimal("0.28"),
     72, 44, 1400000, Decimal("0.94"), 9200000),
    ("D09", "棉朵BloomBaby四川经销商", "四川", "西南", 66, Decimal("0.13"), Decimal("0.30"),
     84, 36, 1900000, Decimal("0.94"), 12800000),
    ("D10", "棉朵BloomBaby重庆经销商", "重庆", "西南", 54, Decimal("0.09"), Decimal("0.28"),
     78, 41, 1500000, Decimal("0.91"), 10200000),
    ("D11", "棉朵BloomBaby辽宁经销商", "辽宁", "东北", 38, Decimal("0.05"), Decimal("0.26"),
     68, 50, 1100000, Decimal("0.85"), 6800000),
    ("D12", "棉朵BloomBaby陕西经销商", "陕西", "西北", 42, Decimal("0.06"), Decimal("0.27"),
     70, 47, 950000, Decimal("0.88"), 7400000),
]
assert len(DEALERS) == N_DEALERS
DEALER_BY_CODE = {d[0]: d for d in DEALERS}
DEALER_CODES = [d[0] for d in DEALERS]
REGIONS = ["华东", "华南", "华北", "华中", "西南", "东北", "西北"]
REGION_DEALERS = {r: [d[0] for d in DEALERS if d[3] == r] for r in REGIONS}
assert sum(len(v) for v in REGION_DEALERS.values()) == N_DEALERS
TOTAL_SALES = sum(d[11] for d in DEALERS)
assert TOTAL_SALES == 148000000, TOTAL_SALES

# 品类：code, 名称, 公司参考权重中心（经销商占比以此为中心加扰动归一）
CATS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("0.24")),
    ("MILK", "婴幼儿配方奶粉", Decimal("0.22")),
    ("CARE", "婴童洗护用品", Decimal("0.15")),
    ("FEED", "喂养器具与辅食", Decimal("0.13")),
    ("SLEEP", "寝居服饰", Decimal("0.12")),
    ("TOY", "益智玩具", Decimal("0.14")),
]
assert len(CATS) == N_CATS
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")
CAT_CODES = [c[0] for c in CATS]

MONTH_LABELS = [f"{HIST_YEAR}-{m:02d}" for m in range(1, 13)]
QUARTER_OF_MONTH = {m: (m - 1) // 3 + 1 for m in range(1, 13)}

# ============================================================
# 三、经销商×月份销售明细生成（144 行，行合计=经销商年度销售额）
# ============================================================
# 公司月度季节指数（母婴：双11/双12、618、开学季、年货节峰值）
MONTH_INDEX = [8.2, 7.6, 8.0, 8.2, 8.4, 9.2, 7.8, 8.6, 9.0, 9.8, 11.2, 10.0]
assert len(MONTH_INDEX) == 12
IDX_SUM = sum(MONTH_INDEX)
MONTH_W = [Decimal(str(x)) / Decimal(str(IDX_SUM)) for x in MONTH_INDEX]  # 和≈1（生成扰动用，随后归一）
assert abs(sum(MONTH_W) - Decimal("1")) < Decimal("0.0000001")


def largest_remainder_cents(total_decimal, weights, seed):
    """把 total_decimal（元）按 weights 分摊为分（0.01元）整数，最大余数法，行合计精确。"""
    cents_target = int(total_decimal * 100)
    raw = [float(w) * cents_target for w in weights]
    floors = [int(x) for x in raw]           # 正数 floor
    rem = cents_target - sum(floors)
    order = sorted(range(len(weights)),
                   key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    assert sum(floors) == cents_target
    rng = random.Random(seed)
    rng.shuffle(order)  # 同余数时打散（不影响合计）
    return [Decimal(f) / Decimal(100) for f in floors]


def gen_monthly():
    """返回 {(dealer_idx, month_idx): sales_decimal}, orders int。"""
    sales = {}
    orders = {}
    for di, d in enumerate(DEALERS):
        rng = random.Random(7709037 + di * 7919)
        # 经销商级月度扰动：整体季节形态一致、个体有差异
        jit = [rng.uniform(0.90, 1.10) for _ in range(12)]
        w_adj = [float(MONTH_W[m]) * jit[m] for m in range(12)]
        w_sum = sum(w_adj)
        w_norm = [w / w_sum for w in w_adj]
        vals = largest_remainder_cents(Decimal(d[11]), w_norm, 7709037 + di)
        # 订单数：单均金额 3500~7500 元区间
        avg_price = rng.uniform(3500, 7500)
        for mi, v in enumerate(vals):
            sales[(di, mi)] = v
            orders[(di, mi)] = max(1, int(round(float(v) / avg_price)))
    # 校验：每店 12 个月合计=年度销售额；全公司合计=T
    for di, d in enumerate(DEALERS):
        s = sum(sales[(di, mi)] for mi in range(12))
        assert s == Decimal(d[11]), (d[0], s, d[11])
    assert sum(sales.values()) == Decimal(TOTAL_SALES)
    return sales, orders


MONTH_SALES, MONTH_ORDERS = gen_monthly()
# 公司月度合计（涌现值）与权重：6位小数，末月按余额倒挤保证和=1.000000
COMPANY_MONTH = [sum(MONTH_SALES[(di, mi)] for di in range(N_DEALERS)) for mi in range(12)]
_company_w_raw = [q6(COMPANY_MONTH[mi] / Decimal(TOTAL_SALES)) for mi in range(12)]
COMPANY_MONTH_W = _company_w_raw[:11] + [Decimal("1") - sum(_company_w_raw[:11])]
assert all(w == q6(w) for w in COMPANY_MONTH_W)
assert sum(COMPANY_MONTH_W) == Decimal("1.000000"), sum(COMPANY_MONTH_W)
QTR_W = [sum(COMPANY_MONTH_W[m] for m in range(q * 3, q * 3 + 3)) for q in range(4)]
assert sum(QTR_W) == Decimal("1.000000"), sum(QTR_W)

# ============================================================
# 四、经销商×品类占比生成（每店 6 品类占比和=1.000000）
# ============================================================
def gen_cat_shares():
    shares = {}
    for di, d in enumerate(DEALERS):
        rng = random.Random(880311 + di * 131)
        raw = [float(c[2]) * rng.uniform(0.90, 1.10) for c in CATS]
        s = sum(raw)
        w = [x / s for x in raw]
        # 6 位小数最大余数法，保证和=1.000000
        units = 1000000
        cents = [int(x * units) for x in w]
        rem = units - sum(cents)
        order = sorted(range(6), key=lambda i: w[i] * units - cents[i], reverse=True)
        for i in order[:rem]:
            cents[i] += 1
        assert sum(cents) == units
        shares[d[0]] = [Decimal(c) / Decimal(units) for c in cents]
        assert sum(shares[d[0]]) == Decimal("1.000000")
    return shares


CAT_SHARES = gen_cat_shares()

# ============================================================
# 五、目标设定模型（Python 侧实算，与交付物公式同口径）
# ============================================================
# 公司均值（简单平均，与 Excel AVERAGE 一致）
AVG_G = sum(D(d[5]) for d in DEALERS) / N_DEALERS
AVG_M = sum(D(d[6]) for d in DEALERS) / N_DEALERS
AVG_N = sum(d[4] for d in DEALERS) / N_DEALERS
AVG_P = sum(d[7] for d in DEALERS) / N_DEALERS
AVG_DSI = sum(d[8] for d in DEALERS) / N_DEALERS
AVG_PAY = sum(D(d[10]) for d in DEALERS) / N_DEALERS
assert AVG_G == Decimal("0.10"), AVG_G  # 设计值：增长率均值恰=10%

MODEL = {}
for d in DEALERS:
    code, name, prov, reg = d[0], d[1], d[2], d[3]
    n_out, g, m, p, dsi, cap, pay, sales = d[4], D(d[5]), D(d[6]), d[7], d[8], d[9], D(d[10]), Decimal(d[11])
    idx_g = g / AVG_G
    idx_p = Decimal(p) / Decimal(str(AVG_P))
    idx_m = m / AVG_M
    idx_n = Decimal(n_out) / Decimal(str(AVG_N))
    idx_i = Decimal(str(AVG_DSI)) / Decimal(dsi)          # 库存效率：周转越快越好
    idx_r = pay / AVG_PAY
    health = (Decimal(str(H_W_M)) * idx_m + Decimal(str(H_W_N)) * idx_n
              + Decimal(str(H_W_I)) * idx_i + Decimal(str(H_W_R)) * idx_r)
    k_coef = (Decimal(str(K_W_G)) * idx_g + Decimal(str(K_W_P)) * idx_p
              + Decimal(str(K_W_H)) * health)
    r_base = G_TARGET * k_coef
    r_base = max(R_MIN, min(R_MAX, r_base))
    base_target = q2(sales * (1 + r_base))
    per_outlet = base_target / Decimal(n_out)
    stock_need = base_target * (1 - m) * STOCK_MONTHS / Decimal(12)
    stock_ratio = stock_need / Decimal(cap)
    # 挑战目标
    c_coef = max(C_FLOOR, min(C_CAP, g * C_G_MULT))
    chal_target = q2(base_target * (1 + c_coef))
    chal_growth = chal_target / sales - Decimal(1)   # 挑战目标相对近12月销售额的隐含总增速
    f5_cap = min(Decimal(str(F5_MULT)) * g + Decimal(str(F5_ADD)), Decimal(str(F5_CAP)))
    MODEL[code] = dict(
        code=code, name=name, prov=prov, region=reg,
        outlets=n_out, g=g, m=m, p=p, dsi=dsi, cap=cap, pay=pay, sales=sales,
        idx_g=idx_g, idx_p=idx_p, idx_m=idx_m, idx_n=idx_n, idx_i=idx_i, idx_r=idx_r,
        health=health, k=k_coef, r=r_base, base=base_target,
        per_outlet=per_outlet, stock_need=stock_need, stock_ratio=stock_ratio,
        c=c_coef, chal=chal_target, chal_growth=chal_growth, f5_cap=f5_cap,
    )

TOTAL_BASE = q2(sum(MODEL[c]["base"] for c in DEALER_CODES))
TOTAL_CHAL = q2(sum(MODEL[c]["chal"] for c in DEALER_CODES))
BASE_GROWTH = TOTAL_BASE / Decimal(TOTAL_SALES) - Decimal(1)
CHAL_GROWTH = TOTAL_CHAL / TOTAL_BASE - Decimal(1)
print("avg_g:", AVG_G, "| total sales:", TOTAL_SALES)
print("total base:", TOTAL_BASE, "| base growth:", BASE_GROWTH)
print("total chal:", TOTAL_CHAL, "| chal growth:", CHAL_GROWTH)
for c in DEALER_CODES:
    mm = MODEL[c]
    print(c, "r=", float(mm["r"]), "base=", mm["base"], "chal=", mm["chal"],
          "per_outlet=", float(mm["per_outlet"]), "stock_ratio=", float(mm["stock_ratio"]),
          "chal_growth=", float(mm["chal_growth"]), "f5cap=", float(mm["f5_cap"]))

# ============================================================
# 六、期间拆解（季度/月度目标，尾差调整保证闭合）
# ============================================================
# 季度权重=对应3个月历史权重和；月度权重=公司历史月度销售占比
# 期间目标=ROUND(年度基础目标×权重,2)；尾差=年度−Σ期间（保证勾稽合计=年度）
def period_targets():
    out = {}
    for c in DEALER_CODES:
        base = MODEL[c]["base"]
        qs = [q2(base * QTR_W[q]) for q in range(4)]
        ms = [q2(base * COMPANY_MONTH_W[m]) for m in range(12)]
        q_diff = base - sum(qs)
        m_diff = base - sum(ms)
        out[c] = dict(q=qs, m=ms, q_diff=q_diff, m_diff=m_diff,
                      q_sum=q2(sum(qs) + q_diff), m_sum=q2(sum(ms) + m_diff))
        assert out[c]["q_sum"] == base and out[c]["m_sum"] == base
    return out


PERIOD = period_targets()
assert abs(sum(PERIOD[c]["q_diff"] for c in DEALER_CODES)) < Decimal("1")

# ============================================================
# 七、品类结构目标（经销商×6 品类，尾差调整保证闭合）
# ============================================================
def cat_targets():
    out = {}
    for c in DEALER_CODES:
        base = MODEL[c]["base"]
        shares = CAT_SHARES[c]
        tg = [q2(base * s) for s in shares]
        diff = base - sum(tg)
        out[c] = dict(shares=shares, targets=tg, diff=diff,
                      total=q2(sum(tg) + diff))
        assert out[c]["total"] == base
    return out


CAT_T = cat_targets()
# 公司品类目标合计（各经销商该品类目标加总）与占比
# 精确勾稽：Σ品类合计 = Σ经销商(基础目标-品类尾差) = TOTAL_BASE - Σ尾差
CAT_DIFF_SUM = sum(CAT_T[c]["diff"] for c in DEALER_CODES)
COMPANY_CAT_TARGET = {}
for ci, cat in enumerate(CATS):
    COMPANY_CAT_TARGET[cat[0]] = q2(sum(CAT_T[c]["targets"][ci] for c in DEALER_CODES))
assert sum(COMPANY_CAT_TARGET.values()) == TOTAL_BASE - CAT_DIFF_SUM, (
    sum(COMPANY_CAT_TARGET.values()), TOTAL_BASE - CAT_DIFF_SUM)
COMPANY_CAT_SHARE = {k: q6(v / TOTAL_BASE) for k, v in COMPANY_CAT_TARGET.items()}
assert abs(sum(COMPANY_CAT_SHARE.values()) - Decimal("1")) < Decimal("0.001")

# ============================================================
# 八、区域权重（7 大区汇总）
# ============================================================
REGION_AGG = {}
for reg in REGIONS:
    codes = REGION_DEALERS[reg]
    sales_r = sum(MODEL[c]["sales"] for c in codes)
    base_r = q2(sum(MODEL[c]["base"] for c in codes))
    chal_r = q2(sum(MODEL[c]["chal"] for c in codes))
    zx = sum(MODEL[c]["sales"] * MODEL[c]["p"] for c in codes)   # 销售额×潜力
    zx_all = sum(MODEL[c]["sales"] * MODEL[c]["p"] for c in DEALER_CODES)
    sales_all = sum(MODEL[c]["sales"] for c in DEALER_CODES)
    REGION_AGG[reg] = dict(
        codes=codes, n=len(codes), sales=sales_r, base=base_r, chal=chal_r,
        base_share=base_r / TOTAL_BASE, chal_share=chal_r / TOTAL_CHAL,
        pot_idx=zx / sales_r if sales_r else Decimal(0),
        pot_share=zx / zx_all, provs="、".join(dict.fromkeys(DEALER_BY_CODE[c][2] for c in codes)),
    )
assert abs(sum(r["base_share"] for r in REGION_AGG.values()) - Decimal(1)) < Decimal("0.000001")
assert abs(sum(r["pot_share"] for r in REGION_AGG.values()) - Decimal(1)) < Decimal("0.000001")
for reg in REGIONS:
    REGION_AGG[reg]["bias"] = REGION_AGG[reg]["base_share"] - REGION_AGG[reg]["pot_share"]
    REGION_AGG[reg]["verdict"] = "复核" if abs(REGION_AGG[reg]["bias"]) > REG_BIAS else "正常"

# ============================================================
# 九、可行性校验（5 项 × 12 家，Python 侧与公式同口径）
# ============================================================
CHECKS = [
    ("F1", "基础目标增速合理性", "r<=MIN(历史增长+6pp,22%)"),
    ("F2", "单网点产出合理性", "单网点年产出∈[20万,32万]元/网点/年"),
    ("F3", "库存承载校验", "目标库存需求/库存承载上限<=90%通过,<=100%预警,>100%不通过"),
    ("F4", "回款表现校验", "回款及时率>=93%通过,[86%,93%)预警,<86%不通过"),
    ("F5", "挑战目标可行性", "挑战隐含增速<=MIN(历史增长×1.6+3pp,25%)"),
]


def f1_verdict(mm):
    return "通过" if mm["r"] <= min(mm["g"] + F1_ADD, R_MAX) else "不通过"


def f2_verdict(mm):
    v = mm["per_outlet"]
    if v < F2_FAIL_LO or v > F2_FAIL_HI:
        return "不通过"
    if v < F2_LO or v > F2_HI:
        return "预警"
    return "通过"


def f3_verdict(mm):
    r = mm["stock_ratio"]
    if r > F3_WARN:
        return "不通过"
    if r > F3_PASS:
        return "预警"
    return "通过"


def f4_verdict(mm):
    if mm["pay"] < F4_FAIL:
        return "不通过"
    if mm["pay"] < F4_PASS:
        return "预警"
    return "通过"


def f5_verdict(mm):
    return "通过" if mm["chal_growth"] <= mm["f5_cap"] else "不通过"


FEAS = {}
for c in DEALER_CODES:
    mm = MODEL[c]
    vs = {"F1": f1_verdict(mm), "F2": f2_verdict(mm), "F3": f3_verdict(mm),
          "F4": f4_verdict(mm), "F5": f5_verdict(mm)}
    if "不通过" in vs.values():
        verdict = "高风险"
    elif "预警" in vs.values():
        verdict = "关注"
    else:
        verdict = "可行"
    FEAS[c] = dict(checks=vs, verdict=verdict,
                   n_fail=sum(1 for v in vs.values() if v == "不通过"),
                   n_warn=sum(1 for v in vs.values() if v == "预警"))
VERDICT_COUNT = {"可行": 0, "关注": 0, "高风险": 0}
for c in DEALER_CODES:
    VERDICT_COUNT[FEAS[c]["verdict"]] += 1
CHECK_COUNT = {"通过": 0, "预警": 0, "不通过": 0}
for c in DEALER_CODES:
    for v in FEAS[c]["checks"].values():
        CHECK_COUNT[v] += 1
print("verdicts:", VERDICT_COUNT, "| check counts:", CHECK_COUNT)
for c in DEALER_CODES:
    print(c, FEAS[c]["checks"], "->", FEAS[c]["verdict"])

# 边界判例登记
BOUNDARY = {
    "pay_eq_pass": [c for c in DEALER_CODES if MODEL[c]["pay"] == F4_PASS],   # 恰=93%判通过
    "f3_near_warn": [c for c in DEALER_CODES if F3_PASS < MODEL[c]["stock_ratio"] <= Decimal("0.95")],
}
print("boundary pay==0.93:", BOUNDARY["pay_eq_pass"], "| f3 near warn:", BOUNDARY["f3_near_warn"])
# ============================================================
# 十、附件01 经销商销售目标设定任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["目标设定基准日", BASE_DATE.isoformat(), "历史依据期", f"{HIST_YEAR}-01-01 至 {HIST_YEAR}-12-31（近12个月）"],
    ["目标年度", f"{TARGET_YEAR}-01-01 至 {TARGET_YEAR}-12-31", "拆解粒度", "年度→季度（4）→月度（12）"],
    ["覆盖经销商", f"{N_DEALERS} 家", "覆盖大区", f"{N_REGIONS} 个（华东/华南/华北/华中/西南/东北/西北）"],
    ["品类口径", f"{N_CATS} 个母婴品类", "数据来源", "附件02月度销售明细、附件03经营指标画像、附件04品类结构"],
    ["设定方法", "基础目标=近12月销售额×(1+基础增长率)；增长率由增长/潜力/健康三指数加权", "规则依据", "附件05目标设定规则与可行性校验规范"],
    ["交付要求", "输出基础目标、挑战目标、品类结构目标、区域权重、可行性校验表", "金额口径", "人民币元，ROUND_HALF_UP保留2位小数"],
    ["复核节点", "经销商自查→大区销售总监复核→销售运营中心终审", "勾稽要求", "期间/品类拆解尾差调整后与年度目标差异=0.00元"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[16, 62, 16, 46],
            title=f"{ENTITY} · 附件01 经销商年度销售目标设定任务总账",
            notes=["口径：本附件只界定任务范围与数据边界；经销商清单见下表，经营指标见附件03，规则见附件05。"])
ws2 = wb.create_sheet("经销商清单")
dl_rows = []
for d in DEALERS:
    dl_rows.append([d[0], d[1], d[2], d[3], "正常履约", f"{TARGET_YEAR} 年度目标责任主体"])
write_table(ws2, 1, ["经销商编码", "经销商名称", "所在省份", "所属大区", "履约状态", "目标责任"],
            dl_rows, widths=[10, 30, 8, 8, 10, 24],
            title=f"{ENTITY} · 附件01 经销商清单（{N_DEALERS}家）",
            notes=["口径：经销商品类结构占比、经营指标与月度销售明细分别见附件04、附件03、附件02；本表不重复列示指标数值。"])
wb.save(os.path.join(ATT, "附件01_经销商销售目标设定任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十一、附件02 经销商近12月销售明细台账（144行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月度销售明细"
rows = []
for di, d in enumerate(DEALERS):
    for mi in range(12):
        rows.append([d[0], d[1], d[3], MONTH_LABELS[mi],
                     MONTH_SALES[(di, mi)], MONTH_ORDERS[(di, mi)]])
write_table(ws, 1,
            ["经销商编码", "经销商名称", "所属大区", "统计期间", "销售额（元）", "终端订单数"],
            rows,
            fmts={5: NUM2_FMT, 6: INT_FMT},
            widths=[10, 28, 8, 10, 15, 11],
            title=f"{ENTITY} · 附件02 经销商近12月销售明细台账（{N_DEALERS}家×{N_MONTHS}个月=144行）",
            notes=["口径：销售额为经销商体系对外销售额（含经销商加价后终端口径），统计期2025-01至2025-12；"
                   "经销商年度销售额=该店12个月销售额合计；月度季节权重由本表公司口径合计推导。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["经销商编码", "D01~D12全局唯一，与附件01清单、附件03画像、附件04品类结构一致"],
    ["统计期间", "2025-01至2025-12共12个月，月度粒度"],
    ["销售额（元）", "该经销商当月对外销售额，ROUND_HALF_UP保留2位"],
    ["终端订单数", "当月终端订单笔数（整数），用于结构分析不参与目标公式"],
    ["所属大区", "华东/华南/华北/华中/西南/东北/西北七大区之一"],
    ["加总口径", "经销商年度销售额=SUM(该店12个月)；公司月度合计=SUM(当月12家经销商)"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件02 月度销售明细字段口径")
wb.save(os.path.join(ATT, "附件02_经销商近12月销售明细台账.xlsx"))
print("att02 done")

# ============================================================
# 十二、附件03 经销商经营指标画像表（12行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标画像"
rows = []
for d in DEALERS:
    rows.append([d[0], d[1], d[2], d[3], d[4], d[5], d[6], d[7], d[8], d[9], d[10], d[11]])
write_table(ws, 1,
            ["经销商编码", "经销商名称", "所在省份", "所属大区", "终端网点数（个）",
             "同比增长率", "综合毛利率", "区域母婴消费潜力指数", "库存周转天数（天）",
             "库存承载上限（元）", "回款及时率", "近12月销售额（元）"],
            rows,
            fmts={5: INT_FMT, 6: PCT2_FMT, 7: PCT2_FMT, 8: "0", 9: "0", 10: NUM2_FMT,
                  11: PCT2_FMT, 12: NUM2_FMT},
            widths=[10, 28, 8, 8, 13, 12, 11, 16, 14, 18, 12, 17],
            title=f"{ENTITY} · 附件03 经销商经营指标画像表（{N_DEALERS}家，2025年度口径）",
            notes=["口径：同比增长率=近12月销售额÷上年同期销售额-1（上年同期数由公司销售运营中心提供）；"
                   "综合毛利率=（销售额-销售成本）÷销售额；区域母婴消费潜力指数为省级0-100打分；"
                   "库存周转天数=平均库存÷销售成本×365；库存承载上限为按成本口径可稳定承接的最大库存金额；"
                   "回款及时率=按期回款金额÷应回款金额；近12月销售额与附件02明细合计一致。"])
ws2 = wb.create_sheet("指标口径")
fd_rows = [
    ["同比增长率", "近12个月销售额相对上年同期的增幅，保留2位小数（%）"],
    ["综合毛利率", "经销商体系毛利率=(销售额-对应成本)÷销售额（%）"],
    ["终端网点数", "经销商覆盖的有效零售终端网点数量（个）"],
    ["区域母婴消费潜力指数", "省级母婴消费市场潜力打分0-100，越高潜力越大"],
    ["库存周转天数", "平均库存金额÷销售成本×365，越小周转越快"],
    ["库存承载上限", "经销商仓储+在途可稳定承接的库存成本金额上限（元）"],
    ["回款及时率", "按期回款金额÷当期应回款金额（%）"],
    ["近12月销售额", "2025-01至2025-12销售额合计（元），与附件02一致"],
]
write_table(ws2, 1, ["指标", "口径说明"], fd_rows, widths=[22, 100],
            title=f"{ENTITY} · 附件03 指标口径说明")
wb.save(os.path.join(ATT, "附件03_经销商经营指标画像表.xlsx"))
print("att03 done")

# ============================================================
# 十三、附件04 品类结构数据（经销商×6品类占比）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "经销商品类结构"
rows = []
for d in DEALERS:
    for ci, cat in enumerate(CATS):
        rows.append([d[0], d[1], cat[0], cat[1], CAT_SHARES[d[0]][ci]])
write_table(ws, 1,
            ["经销商编码", "经销商名称", "品类编码", "品类名称", "品类销售占比"],
            rows,
            fmts={5: PCT6_FMT},
            widths=[10, 28, 10, 16, 13],
            title=f"{ENTITY} · 附件04 经销商×品类销售结构（{N_DEALERS}家×{N_CATS}品类=72行）",
            notes=["口径：品类销售占比为经销商2025年各品类销售额占其年度销售额比重，由经销商月度动销结构归集；"
                   "每家经销商6个品类占比合计=100.000000%；品类结构目标=该店年度基础目标×品类占比。"])
ws2 = wb.create_sheet("品类口径")
cat_rows = []
for cat in CATS:
    cat_rows.append([cat[0], cat[1],
                     {"DIAPER": "纸尿裤、湿巾、护理垫等消耗品", "MILK": "婴幼儿配方奶粉、米粉、果泥",
                      "CARE": "婴童洗发沐浴、护肤、口腔清洁", "FEED": "奶瓶、辅食机、吸管杯、辅食",
                      "SLEEP": "婴儿床品、寝袋、睡袋、家居纺织", "TOY": "益智积木、早教机、拼图玩具"}[cat[0]],
                     "经销商月度动销归集"])
write_table(ws2, 1, ["品类编码", "品类名称", "品类范围", "数据来源"], cat_rows,
            widths=[10, 16, 60, 20], title=f"{ENTITY} · 附件04 品类口径说明")
wb.save(os.path.join(ATT, "附件04_品类结构与区域潜力数据.xlsx"))
print("att04 done")

# ============================================================
# 十四、附件05 目标设定规则与可行性校验规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "增长模型参数"
model_rows = [
    ["公司基础目标增长率", "12%", "基础目标=近12月销售额×(1+基础增长率)，基础增长率以此为锚加权调整"],
    ["基础增长率上下限", "2%~22%", "r=MIN(MAX(公司目标增长率×K,2%),22%)"],
    ["综合增长系数K", "0.40×增长指数+0.30×潜力指数+0.30×健康指数", "增长指数=g/平均g；潜力指数=p/平均p；健康指数见下"],
    ["健康指数H", "0.30×毛利指数+0.20×网点指数+0.25×库存效率指数+0.25×回款指数",
     "毛利指数=m/平均m；网点指数=n/平均n；库存效率=平均dsi/dsi；回款指数=pay/平均pay"],
    ["均值口径", "全部为12家经销商简单平均（AVERAGE）", "增长率/毛利率/潜力/网点/库存周转/回款各自独立平均"],
    ["目标库存需求", "基础目标×(1-毛利率)×2.0÷12", "按成本口径、公司政策备货2个月测算"],
    ["挑战目标系数", "MIN(MAX(历史增长率×0.4,3%),8%)", "挑战目标=基础目标×(1+系数)"],
    ["挑战隐含增速", "(挑战目标÷基础目标)-1", "用于F5可行性校验"],
]
write_table(ws, 1, ["参数", "取值/公式", "说明"], model_rows, widths=[18, 52, 70],
            title=f"{ENTITY} · 附件05 基础目标增长模型参数",
            notes=["口径：全部指数为相对公司均值的比率；K、H为加权平均；基础增长率先乘公司目标增长率12%再截断到[2%,22%]。"])
ws2 = wb.create_sheet("拆解与品类规则")
decomp_rows = [
    ["季度权重", "2026Q1~Q4权重=对应3个自然月历史权重之和", "月度权重=该月2025年销售额÷2025年销售额合计（公司口径）"],
    ["期间目标", "期间目标=ROUND(经销商年度基础目标×期间权重,2)", "ROUND_HALF_UP保留2位"],
    ["尾差调整", "尾差=年度基础目标-Σ期间目标；勾稽合计=Σ期间目标+尾差", "保证勾稽合计与年度目标差异=0.00元"],
    ["品类目标", "经销商×品类目标=ROUND(年度基础目标×品类占比,2)", "占比取自附件04，每店6品类占比和=100%"],
    ["品类尾差", "品类尾差=年度基础目标-Σ品类目标", "同期间拆解口径"],
    ["区域权重", "大区基础目标占比=大区基础目标合计÷公司基础目标合计", "区域潜力权重=Σ(经销商销售额×潜力指数)占比"],
    ["闭合容差", "尾差绝对值≤0.05元判闭合", "由12个月/4季度/6品类舍入产生，尾差调整后差异=0"],
]
write_table(ws2, 1, ["规则项", "口径", "说明"], decomp_rows, widths=[14, 56, 80],
            title=f"{ENTITY} · 附件05 期间拆解与品类结构规则")
ws3 = wb.create_sheet("可行性校验阈值")
chk_rows = [
    ["F1 基础目标增速合理性", "基础增长率r≤MIN(历史增长率+6pp,22%)", "通过/不通过",
     "防止目标增速脱离经销商自身增长与市场空间"],
    ["F2 单网点产出合理性", "单网点年产出=基础目标÷网点数；<15万或>40万不通过，[20万,32万]外预警", "通过/预警/不通过",
     "产出过低提示网点质量与覆盖不足，过高提示产能趋紧"],
    ["F3 库存承载校验", "库存承载比=目标库存需求÷库存承载上限；≤90%通过，(90%,100%]预警，>100%不通过", "通过/预警/不通过",
     "目标放量不得超出经销商库存承接能力"],
    ["F4 回款表现校验", "回款及时率≥93%通过，[86%,93%)预警，<86%不通过", "通过/预警/不通过",
     "回款风险直接决定目标放量的资金安全边际"],
    ["F5 挑战目标可行性", "挑战隐含增速≤MIN(历史增长率×1.6+3pp,25%)", "通过/不通过",
     "挑战目标是弹性目标，超出历史增长与市场弹性上限的不得下达"],
    ["经销商总体判定", "任一项不通过=高风险；无不通过但有预警=关注；全部通过=可行", "高风险/关注/可行",
     "高风险经销商挑战目标不建议下达，先完成回款与增长辅导"],
]
write_table(ws3, 1, ["校验项", "阈值与口径", "判定取值", "判定目的"], chk_rows,
            widths=[20, 70, 14, 50],
            title=f"{ENTITY} · 附件05 目标达成可行性校验阈值",
            notes=["口径：恰等于阈值按通过侧判定（闭区间）；实测值以交付物公式复算为准。"])
ws4 = wb.create_sheet("边界与舍入")
bd_rows = [
    ["金额舍入", "全部金额ROUND_HALF_UP保留2位小数（元）", "比例/指数保留6位小数"],
    ["恰压线", "指标恰等于阈值按通过/正常侧判定（闭区间）", "如回款及时率恰=93%判通过"],
    ["除零守卫", "分母为0的比率按0处理", "IF(分母>0,比值,0)"],
    ["期间边界", "2025-01至2025-12共12个月含首尾", "目标期2026全年"],
    ["尾差处理", "期间/品类拆解尾差单列调整行", "勾稽合计与年度目标差异=0.00元"],
    ["数据边界", "仅使用附件02-04输入事实", "不得引入附件外数据"],
]
write_table(ws4, 1, ["主题", "规则", "说明"], bd_rows, widths=[12, 60, 50],
            title=f"{ENTITY} · 附件05 边界与舍入规则")
wb.save(os.path.join(ATT, "附件05_目标设定规则与可行性校验规范.xlsx"))
print("att05 done")

# ============================================================
# 十五、交付物：经销商年度销售目标设定底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "目标设定结论总览"
ws_det = wb.create_sheet("经销商月度销售明细")
ws_base = wb.create_sheet("经销商基础目标")
ws_chal = wb.create_sheet("经销商挑战目标")
ws_per = wb.create_sheet("期间目标拆解")
ws_cat = wb.create_sheet("品类结构目标")
ws_reg = wb.create_sheet("区域权重分析")
ws_chk = wb.create_sheet("可行性校验")
ws_rep = wb.create_sheet("目标设定报告与建议")

DET = "'经销商月度销售明细'"
BASE = "'经销商基础目标'"
CHAL = "'经销商挑战目标'"
PER = "'期间目标拆解'"
CAT = "'品类结构目标'"
REG = "'区域权重分析'"
CHK = "'可行性校验'"

D_FIRST, D_LAST = 4, 4 + N_DEALERS * N_MONTHS - 1          # 4..147
B_FIRST, B_LAST = 4, 4 + N_DEALERS - 1                    # 4..15
C_FIRST, C_LAST = 4, 4 + N_DEALERS - 1                    # 4..15
P_WFIRST, P_WLAST = 4, 21                                # 权重表 4..21
P_MFIRST = 25                                            # 主表数据 25..36
CAT_FIRST, CAT_LAST = 4, 4 + N_DEALERS - 1                # 4..15
REG_FIRST, REG_LAST = 4, 4 + N_REGIONS - 1                # 4..10
CHK_FIRST, CHK_LAST = 4, 4 + N_DEALERS * 5 - 1            # 4..63
VER_FIRST = 66                                           # 经销商总体判定 66..77

# ---- Sheet2 经销商月度销售明细（144行输入事实，与附件02一致）----
det_head = ["经销商编码", "经销商名称", "所属大区", "统计期间", "销售额（元）", "终端订单数"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 经销商近12月销售明细（{N_DEALERS}家×{N_MONTHS}个月）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ri = D_FIRST
for di, d in enumerate(DEALERS):
    for mi in range(12):
        put(ws_det, ri, 1, d[0])
        put(ws_det, ri, 2, d[1])
        put(ws_det, ri, 3, d[3])
        put(ws_det, ri, 4, MONTH_LABELS[mi])
        put(ws_det, ri, 5, MONTH_SALES[(di, mi)], fmt=NUM2_FMT)
        put(ws_det, ri, 6, MONTH_ORDERS[(di, mi)], fmt=INT_FMT)
        ri += 1
assert ri - 1 == D_LAST
autowidth(ws_det, [10, 28, 8, 10, 15, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 经销商基础目标（模型核心：指数→K→r→基础目标）----
base_head = ["经销商编码", "经销商名称", "省份", "大区", "终端网点数（个）", "同比增长率",
             "综合毛利率", "区域潜力指数", "库存周转天数（天）", "库存承载上限（元）",
             "回款及时率", "近12月销售额（元）", "增长率指数", "潜力指数", "毛利率指数",
             "网点指数", "库存效率指数", "回款指数", "经营健康指数H", "综合增长系数K",
             "基础增长率r", "基础目标年销售额（元）", "单网点年产出（元）",
             "目标库存需求额（元）", "库存承载比", "销售额×潜力指数"]
for ccol, h in enumerate(base_head, 1):
    put(ws_base, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_base.cell(row=1, column=1,
             value=f"{ENTITY} · 经销商基础目标测算（{TARGET_YEAR}年度，{N_DEALERS}家）").font = TITLE_FONT
ws_base.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(base_head))
ws_base.row_dimensions[3].height = 42
for i, d in enumerate(DEALERS):
    ri = B_FIRST + i
    mm = MODEL[d[0]]
    put(ws_base, ri, 1, d[0])
    put(ws_base, ri, 2, d[1])
    put(ws_base, ri, 3, d[2])
    put(ws_base, ri, 4, d[3])
    put(ws_base, ri, 5, d[4], fmt=INT_FMT)
    put(ws_base, ri, 6, d[5], fmt=PCT2_FMT)
    put(ws_base, ri, 7, d[6], fmt=PCT2_FMT)
    put(ws_base, ri, 8, d[7], fmt="0")
    put(ws_base, ri, 9, d[8], fmt="0")
    put(ws_base, ri, 10, d[9], fmt=NUM2_FMT)
    put(ws_base, ri, 11, d[10], fmt=PCT2_FMT)
    put(ws_base, ri, 12, (f"=SUMIFS({DET}!$E${D_FIRST}:$E${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},A{ri})",
                          mm["sales"]), fmt=NUM2_FMT)
    put(ws_base, ri, 13, (f"=F{ri}/$B$29", float(mm["idx_g"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 14, (f"=H{ri}/$B$30", float(mm["idx_p"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 15, (f"=G{ri}/$B$31", float(mm["idx_m"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 16, (f"=E{ri}/$B$32", float(mm["idx_n"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 17, (f"=$B$33/I{ri}", float(mm["idx_i"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 18, (f"=K{ri}/$B$34", float(mm["idx_r"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 19, (f"=$B$24*O{ri}+$B$25*P{ri}+$B$26*Q{ri}+$B$27*R{ri}",
                          float(mm["health"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 20, (f"=$B$21*M{ri}+$B$22*N{ri}+$B$23*S{ri}", float(mm["k"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 21, (f"=MIN(MAX($B$18*T{ri},$B$19),$B$20)", float(mm["r"])), fmt=PCT2_FMT)
    put(ws_base, ri, 22, (f"=ROUND(L{ri}*(1+U{ri}),2)", mm["base"]), fmt=NUM2_FMT, bold=True)
    put(ws_base, ri, 23, (f"=V{ri}/E{ri}", float(mm["per_outlet"])), fmt=NUM2_FMT)
    put(ws_base, ri, 24, (f"=V{ri}*(1-G{ri})*$B$28/12", float(mm["stock_need"])), fmt=NUM2_FMT)
    put(ws_base, ri, 25, (f"=X{ri}/J{ri}", float(mm["stock_ratio"])), fmt=RATIO4_FMT)
    put(ws_base, ri, 26, (f"=L{ri}*H{ri}", float(mm["sales"] * mm["p"])), fmt=NUM2_FMT)
# 合计行
tr = B_LAST + 1
put(ws_base, tr, 1, "合计", bold=True)
put(ws_base, tr, 12, (f"=SUM(L{B_FIRST}:L{B_LAST})", TOTAL_SALES), fmt=NUM2_FMT, bold=True)
put(ws_base, tr, 22, (f"=SUM(V{B_FIRST}:V{B_LAST})", TOTAL_BASE), fmt=NUM2_FMT, bold=True)
put(ws_base, tr, 24, (f"=SUM(X{B_FIRST}:X{B_LAST})",
                      sum(MODEL[c]["stock_need"] for c in DEALER_CODES)), fmt=NUM2_FMT, bold=True)
# 参数区（行18-34，A=参数名 B=取值）
put(ws_base, 18, 1, "公司基础目标增长率", bold=True)
put(ws_base, 18, 2, float(G_TARGET), fmt=PCT2_FMT)
put(ws_base, 19, 1, "基础增长率下限", bold=True)
put(ws_base, 19, 2, float(R_MIN), fmt=PCT2_FMT)
put(ws_base, 20, 1, "基础增长率上限", bold=True)
put(ws_base, 20, 2, float(R_MAX), fmt=PCT2_FMT)
put(ws_base, 21, 1, "K权重-增长指数", bold=True)
put(ws_base, 21, 2, K_W_G, fmt=RATIO4_FMT)
put(ws_base, 22, 1, "K权重-潜力指数", bold=True)
put(ws_base, 22, 2, K_W_P, fmt=RATIO4_FMT)
put(ws_base, 22 + 1, 1, "K权重-健康指数", bold=True)
put(ws_base, 22 + 1, 2, K_W_H, fmt=RATIO4_FMT)
put(ws_base, 24, 1, "H权重-毛利指数", bold=True)
put(ws_base, 24, 2, H_W_M, fmt=RATIO4_FMT)
put(ws_base, 25, 1, "H权重-网点指数", bold=True)
put(ws_base, 25, 2, H_W_N, fmt=RATIO4_FMT)
put(ws_base, 26, 1, "H权重-库存效率指数", bold=True)
put(ws_base, 26, 2, H_W_I, fmt=RATIO4_FMT)
put(ws_base, 27, 1, "H权重-回款指数", bold=True)
put(ws_base, 27, 2, H_W_R, fmt=RATIO4_FMT)
put(ws_base, 28, 1, "目标库存备货月数", bold=True)
put(ws_base, 28, 2, float(STOCK_MONTHS), fmt="0.0")
avg_cells = [
    (29, "历史平均增长率", f"=AVERAGE(F{B_FIRST}:F{B_LAST})", AVG_G),
    (30, "历史平均潜力指数", f"=AVERAGE(H{B_FIRST}:H{B_LAST})", AVG_P),
    (31, "历史平均毛利率", f"=AVERAGE(G{B_FIRST}:G{B_LAST})", AVG_M),
    (32, "历史平均网点数", f"=AVERAGE(E{B_FIRST}:E{B_LAST})", AVG_N),
    (33, "历史平均库存周转天数", f"=AVERAGE(I{B_FIRST}:I{B_LAST})", AVG_DSI),
    (34, "历史平均回款及时率", f"=AVERAGE(K{B_FIRST}:K{B_LAST})", AVG_PAY),
]
for rw, label, formula, cache in avg_cells:
    put(ws_base, rw, 1, label, bold=True)
    put(ws_base, rw, 2, (formula, float(cache)), fmt=RATIO4_FMT)
autowidth(ws_base, [10, 28, 8, 8, 12, 11, 10, 13, 13, 17, 11, 16,
                    10, 10, 10, 10, 12, 10, 12, 12, 11, 17, 14, 16, 11, 14])
wrap_all(ws_base)
print("base sheet done")

# ---- Sheet4 经销商挑战目标 ----
chal_head = ["经销商编码", "经销商名称", "大区", "近12月销售额（元）", "同比增长率",
             "基础目标（元）", "挑战系数", "挑战目标（元）", "挑战隐含增速",
             "可行上限", "挑战可行判定"]
for ccol, h in enumerate(chal_head, 1):
    put(ws_chal, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chal.cell(row=1, column=1,
             value=f"{ENTITY} · 经销商挑战目标测算（{TARGET_YEAR}年度）").font = TITLE_FONT
ws_chal.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chal_head))
for i, d in enumerate(DEALERS):
    ri = C_FIRST + i
    mm = MODEL[d[0]]
    brow = B_FIRST + i
    put(ws_chal, ri, 1, d[0])
    put(ws_chal, ri, 2, d[1])
    put(ws_chal, ri, 3, d[3])
    put(ws_chal, ri, 4, (f"={BASE}!L{brow}", mm["sales"]), fmt=NUM2_FMT)
    put(ws_chal, ri, 5, (f"={BASE}!F{brow}", mm["g"]), fmt=PCT2_FMT)
    put(ws_chal, ri, 6, (f"={BASE}!V{brow}", mm["base"]), fmt=NUM2_FMT)
    put(ws_chal, ri, 7, (f"=MIN({float(C_CAP)},MAX({float(C_FLOOR)},E{ri}*{float(C_G_MULT)}))",
                         float(mm["c"])), fmt=PCT2_FMT)
    put(ws_chal, ri, 8, (f"=ROUND(F{ri}*(1+G{ri}),2)", mm["chal"]), fmt=NUM2_FMT, bold=True)
    put(ws_chal, ri, 9, (f"=H{ri}/D{ri}-1", float(mm["chal_growth"])), fmt=PCT2_FMT)
    put(ws_chal, ri, 10, (f"=MIN(E{ri}*{F5_MULT}+{F5_ADD},{F5_CAP})", float(mm["f5_cap"])), fmt=PCT2_FMT)
    put(ws_chal, ri, 11, (f'=IF(I{ri}<=J{ri},"通过","不通过")',
                          "通过" if f5_verdict(mm) == "通过" else "不通过"))
ctr = C_LAST + 1
put(ws_chal, ctr, 1, "合计", bold=True)
put(ws_chal, ctr, 6, (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_BASE), fmt=NUM2_FMT, bold=True)
put(ws_chal, ctr, 8, (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_CHAL), fmt=NUM2_FMT, bold=True)
autowidth(ws_chal, [10, 28, 8, 16, 11, 16, 10, 16, 12, 10, 12])
wrap_all(ws_chal)
print("chal sheet done")

# ---- Sheet5 期间目标拆解（权重表 + 经销商×16期间宽表）----
ws_per.cell(row=1, column=1,
            value=f"{ENTITY} · {TARGET_YEAR}年度目标期间拆解（季度×月度）").font = TITLE_FONT
ws_per.merge_cells(start_row=1, start_column=1, end_row=1, end_column=25)
for ccol, h in enumerate(["期间类型", "期间", "权重"], 1):
    put(ws_per, 3, ccol, h, bold=True, fill=HDR_FILL)
# 月度权重行 4..15（目标期2026-01..12，权重=2025同月销售占比；末月按余额倒挤）
for mi in range(12):
    ri = P_WFIRST + mi
    tgt_label = f"{TARGET_YEAR}-{mi + 1:02d}"
    hist_label = f"{HIST_YEAR}-{mi + 1:02d}"
    put(ws_per, ri, 1, "月度")
    put(ws_per, ri, 2, tgt_label)
    if mi < 11:
        put(ws_per, ri, 3, (f'=ROUND(SUMIFS({DET}!$E${D_FIRST}:$E${D_LAST},'
                              f'{DET}!$D${D_FIRST}:$D${D_LAST},"{hist_label}")'
                              f'/SUM({DET}!$E${D_FIRST}:$E${D_LAST}),6)',
                              float(COMPANY_MONTH_W[mi])), fmt=PCT6_FMT)
    else:
        put(ws_per, ri, 3, (f"=1-SUM(C{P_WFIRST}:C{P_WFIRST + 10})",
                            float(COMPANY_MONTH_W[mi])), fmt=PCT6_FMT)
# 季度权重行 16..19
for q in range(4):
    ri = 16 + q
    put(ws_per, ri, 1, "季度")
    put(ws_per, ri, 2, f"{TARGET_YEAR}Q{q + 1}")
    put(ws_per, ri, 3, (f"=SUM(C{P_WFIRST + q * 3}:C{P_WFIRST + q * 3 + 2})",
                        float(QTR_W[q])), fmt=PCT6_FMT)
put(ws_per, 20, 1, "合计", bold=True)
put(ws_per, 20, 2, "月度权重合计", bold=True)
put(ws_per, 20, 3, (f"=SUM(C{P_WFIRST}:C{P_WFIRST + 11})", Decimal("1")), fmt=PCT6_FMT, bold=True)
put(ws_per, 21, 1, "合计", bold=True)
put(ws_per, 21, 2, "季度权重合计", bold=True)
put(ws_per, 21, 3, (f"=SUM(C16:C19)", Decimal("1")), fmt=PCT6_FMT, bold=True)
# 主表表头行24
per_head = (["经销商编码", "经销商名称", "大区", "年度基础目标（元）",
             "2026Q1", "2026Q2", "2026Q3", "2026Q4", "季度尾差调整", "季度勾稽合计"]
            + [f"2026-{m:02d}" for m in range(1, 13)]
            + ["月度尾差调整", "月度勾稽合计", "校验"])
assert len(per_head) == 25
for ccol, h in enumerate(per_head, 1):
    put(ws_per, 24, ccol, h, bold=True, fill=HDR_FILL)
ws_per.row_dimensions[24].height = 30
for i, d in enumerate(DEALERS):
    ri = P_MFIRST + i
    brow = B_FIRST + i
    mm = MODEL[d[0]]
    pt = PERIOD[d[0]]
    put(ws_per, ri, 1, d[0])
    put(ws_per, ri, 2, d[1])
    put(ws_per, ri, 3, d[3])
    put(ws_per, ri, 4, (f"={BASE}!V{brow}", mm["base"]), fmt=NUM2_FMT, bold=True)
    for q in range(4):
        put(ws_per, ri, 5 + q, (f"=ROUND($D{ri}*$C${16 + q},2)", pt["q"][q]), fmt=NUM2_FMT)
    put(ws_per, ri, 9, (f"=$D{ri}-SUM(E{ri}:H{ri})", pt["q_diff"]), fmt=NUM2_FMT)
    put(ws_per, ri, 10, (f"=SUM(E{ri}:H{ri})+I{ri}", pt["q_sum"]), fmt=NUM2_FMT)
    for m in range(12):
        put(ws_per, ri, 11 + m, (f"=ROUND($D{ri}*$C${P_WFIRST + m},2)", pt["m"][m]), fmt=NUM2_FMT)
    put(ws_per, ri, 23, (f"=$D{ri}-SUM(K{ri}:V{ri})", pt["m_diff"]), fmt=NUM2_FMT)
    put(ws_per, ri, 24, (f"=SUM(K{ri}:V{ri})+W{ri}", pt["m_sum"]), fmt=NUM2_FMT)
    put(ws_per, ri, 25, (f'=IF(AND(ABS(J{ri}-$D{ri})<=0.005,ABS(X{ri}-$D{ri})<=0.005),'
                         f'"闭合","复核")', "闭合"))
autowidth(ws_per, [30, 12, 10, 12, 10, 10, 10, 10, 12, 14] + [11] * 12 + [12, 14, 8])
wrap_all(ws_per, min_row=25)
print("period sheet done")

# ---- Sheet6 品类结构目标（经销商×6品类矩阵 + 公司品类汇总）----
cat_head = (["经销商编码", "经销商名称"]
            + [f"{cat[1]}占比" for cat in CATS]
            + [f"{cat[1]}目标（元）" for cat in CATS]
            + ["品类目标合计", "尾差调整", "勾稽合计", "判定"])
assert len(cat_head) == 18
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 经销商品类结构目标（{N_DEALERS}家×{N_CATS}品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
ws_cat.row_dimensions[3].height = 42
CAT_COLS = "CDEFGH"      # 占比列
TGT_COLS = "IJKLMNOP"    # 目标列
for i, d in enumerate(DEALERS):
    ri = CAT_FIRST + i
    brow = B_FIRST + i
    ct = CAT_T[d[0]]
    put(ws_cat, ri, 1, d[0])
    put(ws_cat, ri, 2, d[1])
    for ci in range(6):
        put(ws_cat, ri, 3 + ci, float(ct["shares"][ci]), fmt=PCT6_FMT)
        put(ws_cat, ri, 9 + ci, (f"=ROUND({BASE}!$V${brow}*{CAT_COLS[ci]}{ri},2)",
                                 ct["targets"][ci]), fmt=NUM2_FMT)
    put(ws_cat, ri, 15, (f"=SUM(I{ri}:N{ri})", ct["total"] - ct["diff"]), fmt=NUM2_FMT)
    put(ws_cat, ri, 16, (f"={BASE}!$V${brow}-O{ri}", ct["diff"]), fmt=NUM2_FMT)
    put(ws_cat, ri, 17, (f"=O{ri}+P{ri}", ct["total"]), fmt=NUM2_FMT)
    put(ws_cat, ri, 18, (f'=IF(ABS(P{ri})<=0.05,"闭合","复核")', "闭合"))
# 公司品类汇总块（行18起）
put(ws_cat, 18, 1, "公司品类目标汇总", bold=True)
ws_cat.merge_cells(start_row=18, start_column=1, end_row=18, end_column=5)
for ccol, h in enumerate(["品类编码", "品类名称", "公司品类目标合计（元）", "公司占比", "备注"], 1):
    put(ws_cat, 19, ccol, h, bold=True, fill=HDR_FILL)
top_cat = max(CATS, key=lambda c: COMPANY_CAT_TARGET[c[0]])
for ci, cat in enumerate(CATS):
    ri = 20 + ci
    put(ws_cat, ri, 1, cat[0])
    put(ws_cat, ri, 2, cat[1])
    put(ws_cat, ri, 3, (f"=SUM({TGT_COLS[ci]}{CAT_FIRST}:{TGT_COLS[ci]}{CAT_LAST})",
                        COMPANY_CAT_TARGET[cat[0]]), fmt=NUM2_FMT)
    put(ws_cat, ri, 4, (f"=C{ri}/{BASE}!$V${B_LAST + 1}",
                        COMPANY_CAT_SHARE[cat[0]]), fmt=PCT6_FMT)
    put(ws_cat, ri, 5, "公司第一大品类" if cat[0] == top_cat[0] else "—")
ctr2 = 26
put(ws_cat, ctr2, 1, "合计", bold=True)
put(ws_cat, ctr2, 3, (f"=SUM(C20:C25)", sum(COMPANY_CAT_TARGET.values())), fmt=NUM2_FMT, bold=True)
put(ws_cat, ctr2, 4, (f"=C{ctr2}/{BASE}!$V${B_LAST + 1}",
                      q6(sum(COMPANY_CAT_TARGET.values()) / TOTAL_BASE)), fmt=PCT6_FMT)
put(ws_cat, ctr2, 5, "与基础目标差=各经销商品类尾差合计")
put(ws_cat, 27, 1, "对照")
put(ws_cat, 27, 2, "公司基础目标合计")
put(ws_cat, 27, 3, (f"={BASE}!$V${B_LAST + 1}", TOTAL_BASE), fmt=NUM2_FMT)
put(ws_cat, 28, 1, "对照")
put(ws_cat, 28, 2, "经销商品类尾差合计")
put(ws_cat, 28, 3, (f"=SUM(P{CAT_FIRST}:P{CAT_LAST})", CAT_DIFF_SUM), fmt=NUM2_FMT)
autowidth(ws_cat, [10, 26, 11, 11, 11, 11, 11, 11, 14, 14, 14, 14, 14, 14,
                   14, 11, 13, 8, 14, 12, 14, 12, 16, 12, 8])
wrap_all(ws_cat, min_row=4)
print("cat sheet done")

# ---- Sheet7 区域权重分析 ----
reg_head = ["大区", "覆盖省份", "经销商数", "近12月销售额合计（元）", "基础目标合计（元）",
            "基础目标占比", "挑战目标合计（元）", "挑战目标占比", "加权潜力指数",
            "潜力权重", "权重-潜力偏差", "判定"]
for ccol, h in enumerate(reg_head, 1):
    put(ws_reg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_reg.cell(row=1, column=1,
            value=f"{ENTITY} · 区域目标权重分析（{N_REGIONS}大区）").font = TITLE_FONT
ws_reg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(reg_head))
for i, reg in enumerate(REGIONS):
    ri = REG_FIRST + i
    ra = REGION_AGG[reg]
    put(ws_reg, ri, 1, reg)
    put(ws_reg, ri, 2, ra["provs"])
    put(ws_reg, ri, 3, (f"=COUNTIF({BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})", ra["n"]), fmt=INT_FMT)
    put(ws_reg, ri, 4, (f"=SUMIFS({BASE}!$L${B_FIRST}:$L${B_LAST},{BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})",
                        ra["sales"]), fmt=NUM2_FMT)
    put(ws_reg, ri, 5, (f"=SUMIFS({BASE}!$V${B_FIRST}:$V${B_LAST},{BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})",
                        ra["base"]), fmt=NUM2_FMT)
    put(ws_reg, ri, 6, (f"=E{ri}/SUM($E${REG_FIRST}:$E${REG_LAST})", float(ra["base_share"])),
        fmt=PCT6_FMT)
    put(ws_reg, ri, 7, (f"=SUMIFS({CHAL}!$H${C_FIRST}:$H${C_LAST},{CHAL}!$C${C_FIRST}:$C${C_LAST},$A{ri})",
                        ra["chal"]), fmt=NUM2_FMT)
    put(ws_reg, ri, 8, (f"=G{ri}/SUM($G${REG_FIRST}:$G${REG_LAST})", float(ra["chal_share"])),
        fmt=PCT6_FMT)
    put(ws_reg, ri, 9, (f"=SUMIFS({BASE}!$Z${B_FIRST}:$Z${B_LAST},{BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})"
                        f"/SUMIFS({BASE}!$L${B_FIRST}:$L${B_LAST},{BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})",
                        float(ra["pot_idx"])), fmt="0.0")
    put(ws_reg, ri, 10, (f"=SUMIFS({BASE}!$Z${B_FIRST}:$Z${B_LAST},{BASE}!$D${B_FIRST}:$D${B_LAST},$A{ri})"
                         f"/SUM({BASE}!$Z${B_FIRST}:$Z${B_LAST})", float(ra["pot_share"])),
        fmt=PCT6_FMT)
    put(ws_reg, ri, 11, (f"=F{ri}-J{ri}", float(ra["bias"])), fmt=PCT6_FMT)
    put(ws_reg, ri, 12, (f'=IF(ABS(K{ri})>0.05,"复核","正常")', ra["verdict"]))
rtr = REG_LAST + 1
put(ws_reg, rtr, 1, "合计", bold=True)
put(ws_reg, rtr, 3, (f"=SUM(C{REG_FIRST}:C{REG_LAST})", N_DEALERS), fmt=INT_FMT, bold=True)
put(ws_reg, rtr, 4, (f"=SUM(D{REG_FIRST}:D{REG_LAST})", TOTAL_SALES), fmt=NUM2_FMT, bold=True)
put(ws_reg, rtr, 5, (f"=SUM(E{REG_FIRST}:E{REG_LAST})", TOTAL_BASE), fmt=NUM2_FMT, bold=True)
put(ws_reg, rtr, 6, (f"=SUM(F{REG_FIRST}:F{REG_LAST})", Decimal("1")), fmt=PCT6_FMT, bold=True)
put(ws_reg, rtr, 7, (f"=SUM(G{REG_FIRST}:G{REG_LAST})", TOTAL_CHAL), fmt=NUM2_FMT, bold=True)
put(ws_reg, rtr, 8, (f"=SUM(H{REG_FIRST}:H{REG_LAST})", Decimal("1")), fmt=PCT6_FMT, bold=True)
put(ws_reg, rtr, 9, (f"=SUM({BASE}!$Z${B_FIRST}:$Z${B_LAST})/SUM({BASE}!$L${B_FIRST}:$L${B_LAST})",
                     sum(MODEL[c]["sales"] * MODEL[c]["p"] for c in DEALER_CODES) / TOTAL_SALES),
    fmt="0.0", bold=True)
put(ws_reg, rtr, 10, (f"=SUM(J{REG_FIRST}:J{REG_LAST})", Decimal("1")), fmt=PCT6_FMT, bold=True)
put(ws_reg, rtr, 11, (f"=F{rtr}-J{rtr}", Decimal("0")), fmt=PCT6_FMT)
put(ws_reg, rtr, 12, "—")
autowidth(ws_reg, [8, 18, 10, 16, 16, 12, 16, 12, 12, 12, 14, 8])
wrap_all(ws_reg)
print("reg sheet done")

# ---- Sheet8 可行性校验（5项×12家=60行 + 总体判定 + 汇总）----
chk_head = ["经销商编码", "经销商名称", "校验项", "阈值口径", "实测值", "判定", "处置提示"]
for ccol, h in enumerate(chk_head, 1):
    put(ws_chk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chk.cell(row=1, column=1,
            value=f"{ENTITY} · 目标达成可行性校验（{N_DEALERS}家×5项）").font = TITLE_FONT
ws_chk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chk_head))
CHK_ADVICE = {
    "F1": "复核增长假设与目标测算参数，必要时下调基础目标",
    "F2": "评估网点质量、覆盖密度与单产提升计划",
    "F3": "压降备货月数或扩容仓储，评估库存承接方案",
    "F4": "收紧信用政策、催收逾期回款后再放量",
    "F5": "挑战目标暂缓下达，完成辅导后重新测算",
}
CHK_MEASURE = {"F1": "U", "F2": "W", "F3": "Y", "F4": "K"}   # 基础目标表列
ri = CHK_FIRST
for d in DEALERS:
    brow = B_FIRST + DEALER_CODES.index(d[0])
    crow = C_FIRST + DEALER_CODES.index(d[0])
    for cid, cname, thresh in CHECKS:
        mm = MODEL[d[0]]
        if cid == "F1":
            measure = mm["r"]
            formula = (f'=IF(E{ri}<=MIN({BASE}!$F${brow}+0.06,0.22),"通过","不通过")')
            verdict = f1_verdict(mm)
            mlink = f"={BASE}!U{brow}"
        elif cid == "F2":
            measure = mm["per_outlet"]
            formula = (f'=IF(E{ri}<150000,"不通过",IF(E{ri}<200000,"预警",'
                       f'IF(E{ri}>400000,"不通过",IF(E{ri}>320000,"预警","通过"))))')
            verdict = f2_verdict(mm)
            mlink = f"={BASE}!W{brow}"
        elif cid == "F3":
            measure = mm["stock_ratio"]
            formula = (f'=IF(E{ri}>1,"不通过",IF(E{ri}>0.9,"预警","通过"))')
            verdict = f3_verdict(mm)
            mlink = f"={BASE}!Y{brow}"
        elif cid == "F4":
            measure = mm["pay"]
            formula = (f'=IF(E{ri}<0.86,"不通过",IF(E{ri}<0.93,"预警","通过"))')
            verdict = f4_verdict(mm)
            mlink = f"={BASE}!K{brow}"
        else:
            measure = mm["chal_growth"]
            formula = (f'=IF(E{ri}<=MIN({CHAL}!$E${crow}*1.6+0.03,0.25),"通过","不通过")')
            verdict = f5_verdict(mm)
            mlink = f"={CHAL}!I{crow}"
        put(ws_chk, ri, 1, d[0])
        put(ws_chk, ri, 2, d[1])
        put(ws_chk, ri, 3, f"{cid} {cname}")
        put(ws_chk, ri, 4, thresh)
        put(ws_chk, ri, 5, (mlink, float(measure)),
            fmt={"F1": PCT2_FMT, "F2": NUM2_FMT, "F3": RATIO4_FMT,
                 "F4": PCT2_FMT, "F5": PCT2_FMT}[cid])
        put(ws_chk, ri, 6, (formula, verdict))
        put(ws_chk, ri, 7, CHK_ADVICE[cid])
        ri += 1
assert ri - 1 == CHK_LAST
# 经销商总体判定（行65表头，66-77数据）
for ccol, h in enumerate(["经销商编码", "经销商名称", "不通过项数", "预警项数", "总体判定", "风险提示"], 1):
    put(ws_chk, 65, ccol, h, bold=True, fill=HDR_FILL)
verdict_notes = {}
for d in DEALERS:
    fs = FEAS[d[0]]["checks"]
    bad = [f"{cid}{'不通过' if v == '不通过' else '预警'}" for cid, v in fs.items() if v != "通过"]
    verdict_notes[d[0]] = "；".join(bad) if bad else "全部校验通过"
for i, d in enumerate(DEALERS):
    vr = VER_FIRST + i
    put(ws_chk, vr, 1, d[0])
    put(ws_chk, vr, 2, d[1])
    put(ws_chk, vr, 3, (f'=COUNTIFS($A${CHK_FIRST}:$A${CHK_LAST},$A{vr},'
                        f'$F${CHK_FIRST}:$F${CHK_LAST},"不通过")',
                        FEAS[d[0]]["n_fail"]), fmt=INT_FMT)
    put(ws_chk, vr, 4, (f'=COUNTIFS($A${CHK_FIRST}:$A${CHK_LAST},$A{vr},'
                        f'$F${CHK_FIRST}:$F${CHK_LAST},"预警")',
                        FEAS[d[0]]["n_warn"]), fmt=INT_FMT)
    put(ws_chk, vr, 5, (f'=IF(C{vr}>0,"高风险",IF(D{vr}>0,"关注","可行"))',
                        FEAS[d[0]]["verdict"]))
    put(ws_chk, vr, 6, verdict_notes[d[0]])
# 校验汇总（行80-86）
put(ws_chk, 79, 1, "校验汇总", bold=True)
ws_chk.merge_cells(start_row=79, start_column=1, end_row=79, end_column=3)
sum_rows = [
    ("校验项总数", f'=COUNTA($C${CHK_FIRST}:$C${CHK_LAST})', N_DEALERS * 5, INT_FMT),
    ("通过项数", f'=COUNTIF($F${CHK_FIRST}:$F${CHK_LAST},"通过")', CHECK_COUNT["通过"], INT_FMT),
    ("预警项数", f'=COUNTIF($F${CHK_FIRST}:$F${CHK_LAST},"预警")', CHECK_COUNT["预警"], INT_FMT),
    ("不通过项数", f'=COUNTIF($F${CHK_FIRST}:$F${CHK_LAST},"不通过")', CHECK_COUNT["不通过"], INT_FMT),
    ("可行经销商数", f'=COUNTIF($E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"可行")',
     VERDICT_COUNT["可行"], INT_FMT),
    ("关注经销商数", f'=COUNTIF($E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"关注")',
     VERDICT_COUNT["关注"], INT_FMT),
    ("高风险经销商数", f'=COUNTIF($E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"高风险")',
     VERDICT_COUNT["高风险"], INT_FMT),
]
for i, (label, formula, cache, fmt) in enumerate(sum_rows):
    ri = 80 + i
    put(ws_chk, ri, 1, label, bold=True)
    put(ws_chk, ri, 2, (formula, cache), fmt=fmt)
autowidth(ws_chk, [10, 28, 18, 52, 14, 10, 46])
wrap_all(ws_chk, min_row=4)
print("chk sheet done")

# ---- Sheet1 目标设定结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商年度销售目标设定结论总览（{TARGET_YEAR}年度）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
worst_d = max(DEALER_CODES, key=lambda c: MODEL[c]["base"])
best_d = min(DEALER_CODES, key=lambda c: MODEL[c]["base"])
top_reg = max(REGIONS, key=lambda r: REGION_AGG[r]["base_share"])
max_mw = max(range(12), key=lambda m: COMPANY_MONTH_W[m])
summary_rows = [
    ("目标设定基准日", (None, BASE_DATE.isoformat()), "日期", "目标测算基准"),
    ("目标年度", (None, str(TARGET_YEAR)), "年度", "2026-01-01至2026-12-31"),
    ("覆盖经销商数", (f"=COUNTA({BASE}!$A${B_FIRST}:$A${B_LAST})", N_DEALERS), "家", "附件01经销商清单"),
    ("覆盖大区数", (f"=COUNTA({REG}!$A${REG_FIRST}:$A${REG_LAST})", N_REGIONS), "个", "七大区"),
    ("品类数", (None, N_CATS), "个", "附件04六大品类"),
    ("历史依据期月数", (None, N_MONTHS), "个月", "2025-01至2025-12"),
    ("近12月销售额合计", (f"=SUM({BASE}!$L${B_FIRST}:$L${B_LAST})", TOTAL_SALES), "元", "12家经销商合计"),
    ("基础目标合计", (f"=SUM({BASE}!$V${B_FIRST}:$V${B_LAST})", TOTAL_BASE), "元", "经销商基础目标加总"),
    ("基础目标整体增速", ("=IF(B10>0,ROUND(B11/B10-1,6),0)",
                         BASE_GROWTH), "比例", "基础目标÷近12月销售额-1"),
    ("挑战目标合计", (f"=SUM({CHAL}!$H${C_FIRST}:$H${C_LAST})", TOTAL_CHAL), "元", "经销商挑战目标加总"),
    ("挑战目标整体增速", ("=IF(B11>0,ROUND(B13/B11-1,6),0)",
                         CHAL_GROWTH), "比例", "挑战目标÷基础目标-1"),
    ("月均基础目标", (f"=B11/12", TOTAL_BASE / 12), "元", "基础目标合计÷12家"),
    ("最高基础目标经销商", (f"=INDEX({BASE}!$B${B_FIRST}:$B${B_LAST},"
                            f"MATCH(MAX({BASE}!$V${B_FIRST}:$V${B_LAST}),"
                            f"{BASE}!$V${B_FIRST}:$V${B_LAST},0))",
                            DEALER_BY_CODE[worst_d][1]), "经销商", "基础目标最大者"),
    ("最高基础目标额", (f"=MAX({BASE}!$V${B_FIRST}:$V${B_LAST})", MODEL[worst_d]["base"]),
     "元", "6位小数金额2位"),
    ("最低基础目标经销商", (f"=INDEX({BASE}!$B${B_FIRST}:$B${B_LAST},"
                            f"MATCH(MIN({BASE}!$V${B_FIRST}:$V${B_LAST}),"
                            f"{BASE}!$V${B_FIRST}:$V${B_LAST},0))",
                            DEALER_BY_CODE[best_d][1]), "经销商", "基础目标最小者"),
    ("最低基础目标额", (f"=MIN({BASE}!$V${B_FIRST}:$V${B_LAST})", MODEL[best_d]["base"]),
     "元", "6位小数金额2位"),
    ("最高月度权重", (f"=MAX({PER}!$C${P_WFIRST}:$C${P_WFIRST + 11})",
                      COMPANY_MONTH_W[max_mw]), "比例", f"{TARGET_YEAR}-{max_mw + 1:02d}月"),
    ("Q4季度权重", (f"={PER}!$C$19", QTR_W[3]), "比例", "Q4为全年最大季度"),
    ("最大权重大区", (f"=INDEX({REG}!$A${REG_FIRST}:$A${REG_LAST},"
                       f"MATCH(MAX({REG}!$F${REG_FIRST}:$F${REG_LAST}),"
                       f"{REG}!$F${REG_FIRST}:$F${REG_LAST},0))", top_reg), "大区", "基础目标占比最大者"),
    ("可行经销商数", (f'=COUNTIF({CHK}!$E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"可行")',
                     VERDICT_COUNT["可行"]), "家", "5项校验全部通过"),
    ("关注经销商数", (f'=COUNTIF({CHK}!$E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"关注")',
                     VERDICT_COUNT["关注"]), "家", "无不通过但存在预警"),
    ("高风险经销商数", (f'=COUNTIF({CHK}!$E${VER_FIRST}:$E${VER_FIRST + N_DEALERS - 1},"高风险")',
                       VERDICT_COUNT["高风险"]), "家", "存在不通过校验项"),
    ("校验项总数", (f"=COUNTA({CHK}!$C${CHK_FIRST}:$C${CHK_LAST})", N_DEALERS * 5), "项",
     "5项×12家"),
    ("校验通过项数", (f'=COUNTIF({CHK}!$F${CHK_FIRST}:$F${CHK_LAST},"通过")',
                     CHECK_COUNT["通过"]), "项", "恰压线按通过侧判定"),
    ("校验预警项数", (f'=COUNTIF({CHK}!$F${CHK_FIRST}:$F${CHK_LAST},"预警")',
                     CHECK_COUNT["预警"]), "项", "需关注改善"),
    ("校验不通过项数", (f'=COUNTIF({CHK}!$F${CHK_FIRST}:$F${CHK_LAST},"不通过")',
                       CHECK_COUNT["不通过"]), "项", "阻断性风险"),
    ("品类勾稽合计", (f"=SUM({CAT}!$Q${CAT_FIRST}:$Q${CAT_LAST})", TOTAL_BASE), "元",
     "品类目标含尾差调整后合计"),
    ("月度勾稽合计", (f"=SUM({PER}!$X${P_MFIRST}:$X${P_MFIRST + N_DEALERS - 1})", TOTAL_BASE),
     "元", "月度目标含尾差调整后合计"),
    ("季度勾稽合计", (f"=SUM({PER}!$J${P_MFIRST}:$J${P_MFIRST + N_DEALERS - 1})", TOTAL_BASE),
     "元", "季度目标含尾差调整后合计"),
    ("尾差绝对值合计",
     (f"=SUMPRODUCT(ABS({PER}!$I${P_MFIRST}:$I${P_MFIRST + N_DEALERS - 1}))"
      f"+SUMPRODUCT(ABS({PER}!$W${P_MFIRST}:$W${P_MFIRST + N_DEALERS - 1}))"
      f"+SUMPRODUCT(ABS({CAT}!$P${CAT_FIRST}:$P${CAT_LAST}))",
      sum(abs(PERIOD[c]["q_diff"]) for c in DEALER_CODES)
      + sum(abs(PERIOD[c]["m_diff"]) for c in DEALER_CODES)
      + sum(abs(CAT_T[c]["diff"]) for c in DEALER_CODES)), "元", "期间/品类尾差绝对值之和"),
    ("全部闭合判定", ("=IF(AND(B30=B11,B31=B11,B32=B11),\"全部闭合\",\"不闭合\")",
                     "全部闭合"), "判定", "勾稽合计=基础目标合计"),
]
# 行号映射：summary_rows 从第4行起；B列行号用于闭合判定引用
for ri, row in enumerate(summary_rows, 4):
    unit = row[2]
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            cache = val[1]
            if isinstance(cache, (int, Decimal)) and not isinstance(cache, str):
                if unit == "比例":
                    fmt = PCT2_FMT
                elif unit == "元":
                    fmt = NUM2_FMT
                elif float(cache) == int(float(cache)):
                    fmt = INT_FMT
                else:
                    fmt = NUM2_FMT
            # (None, literal) 归一化为纯字面量
            if not (isinstance(val[0], str) and val[0].startswith("=")):
                val = val[1]
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 30, 8, 50])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 目标设定报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 经销商年度销售目标设定报告（{TARGET_YEAR}年度）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)


def fm(x, nd=2):
    return f"{float(x):,.{nd}f}"


def fpct(x, nd=2):
    return f"{float(x) * 100:.{nd}f}%"


hi_verdicts = [c for c in DEALER_CODES if FEAS[c]["verdict"] == "高风险"]
mid_verdicts = [c for c in DEALER_CODES if FEAS[c]["verdict"] == "关注"]
ok_verdicts = [c for c in DEALER_CODES if FEAS[c]["verdict"] == "可行"]
reg_sorted = sorted(REGIONS, key=lambda r: REGION_AGG[r]["base_share"], reverse=True)
cat_sorted = sorted(CATS, key=lambda c: COMPANY_CAT_TARGET[c[0]], reverse=True)
rep_lines = [
    ("一、目标设定范围与口径",
     f"本次目标设定覆盖{N_DEALERS}家经销商、{N_REGIONS}大区（华东/华南/华北/华中/西南/东北/西北）、"
     f"{N_CATS}个品类，历史依据期为{HIST_YEAR}年1-12月共{N_MONTHS}个月销售数据，"
     f"目标年度为{TARGET_YEAR}年。经销商近12月销售额合计{fm(TOTAL_SALES)}元，"
     "目标测算采用增长/潜力/健康三指数加权的基础增长率模型，挑战目标按历史增长弹性系数上浮，"
     "年度目标按公司历史月度季节权重拆解至季度与月度，并经品类结构与区域权重两条线交叉验证。"),
    ("二、总体结论",
     f"{TARGET_YEAR}年度经销商基础目标合计{fm(TOTAL_BASE)}元，较近12月销售额增长{fpct(BASE_GROWTH)}；"
     f"挑战目标合计{fm(TOTAL_CHAL)}元，挑战目标整体较基础目标上浮{fpct(CHAL_GROWTH)}。"
     f"最高基础目标经销商为{DEALER_BY_CODE[worst_d][1]}（{fm(MODEL[worst_d]['base'])}元），"
     f"最低为{DEALER_BY_CODE[best_d][1]}（{fm(MODEL[best_d]['base'])}元）。"),
    ("三、经销商分层结论",
     f"经销商总体判定：可行{VERDICT_COUNT['可行']}家（{'、'.join(DEALER_BY_CODE[c][1].replace('棉朵BloomBaby','') for c in ok_verdicts)}）、"
     f"关注{VERDICT_COUNT['关注']}家（{'、'.join(DEALER_BY_CODE[c][1].replace('棉朵BloomBaby','') for c in mid_verdicts)}）、"
     f"高风险{VERDICT_COUNT['高风险']}家（{'、'.join(DEALER_BY_CODE[c][1].replace('棉朵BloomBaby','') for c in hi_verdicts)}）。"
     "高风险经销商挑战目标不建议直接下达，须先完成回款与增长辅导。"),
    ("四、区域权重结论",
     f"基础目标占比最高大区为{top_reg}（{fpct(REGION_AGG[top_reg]['base_share'])}），"
     f"其次为{reg_sorted[1]}（{fpct(REGION_AGG[reg_sorted[1]]['base_share'])}）与"
     f"{reg_sorted[2]}（{fpct(REGION_AGG[reg_sorted[2]]['base_share'])}）。"
     "区域权重与区域潜力权重偏差均在±5pp以内，无需上会复核的区域结构性失衡。"),
    ("五、品类结构结论",
     f"公司品类目标结构：{cat_sorted[0][1]}占比最高（{fpct(COMPANY_CAT_SHARE[cat_sorted[0][0]])}），"
     f"其次为{cat_sorted[1][1]}（{fpct(COMPANY_CAT_SHARE[cat_sorted[1][0]])}）与"
     f"{cat_sorted[2][1]}（{fpct(COMPANY_CAT_SHARE[cat_sorted[2][0]])}）。"
     "经销商层面品类占比沿用各家2025年动销结构，经销商品类尾差调整后与年度目标勾稽合计差异为0.00元。"),
    ("六、可行性校验结论",
     f"5项校验共{N_DEALERS * 5}项：通过{CHECK_COUNT['通过']}项、预警{CHECK_COUNT['预警']}项、不通过{CHECK_COUNT['不通过']}项。"
     f"{DEALER_BY_CODE['D11'][1]}回款及时率与挑战目标弹性双不通过，判高风险；"
     f"{DEALER_BY_CODE['D12'][1]}库存承载比超100%判不通过，叠加产出偏低与回款预警判高风险。"
     "恰压线判例：D02、D04回款及时率恰=93%按闭区间判通过。"),
    ("七、目标下达建议",
     "1. 7家可行经销商按基础目标+挑战目标双档下达，挑战目标作为季度冲刺口径；\n"
     "2. 3家关注经销商（山东/湖南/重庆）先完成网点质量、库存承接与回款改善，再放量挑战目标；\n"
     "3. 2家高风险经销商（辽宁/陕西）基础目标可下达但须配套库存压降与回款管控方案，挑战目标暂缓；\n"
     "4. 华东大区基础目标占比21.7%居首，建议保持投入强度；东北、西北大区权重低于潜力权重边际，"
     "可评估增设帮扶网点；\n"
     "5. 双11/双12月度权重合计约21%，Q4季度权重约31%，旺季备货与回款节点须前置管理。"),
]
r = 3
for title, body in rep_lines:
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
# 十六、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_经销商年度销售目标设定底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键公式单元格用 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_b2 = wb2["经销商基础目标"]
ws_c2 = wb2["经销商挑战目标"]
ws_p2 = wb2["期间目标拆解"]
ws_k2 = wb2["品类结构目标"]
ws_r2 = wb2["区域权重分析"]
ws_h2 = wb2["可行性校验"]
ws_s2 = wb2["目标设定结论总览"]
ws_bv = wbv["经销商基础目标"]
ws_cv = wbv["经销商挑战目标"]
ws_pv = wbv["期间目标拆解"]
ws_kv = wbv["品类结构目标"]
ws_rv = wbv["区域权重分析"]
ws_hv = wbv["可行性校验"]
ws_sv = wbv["目标设定结论总览"]

errors = []


def dv(x):
    return Decimal(str(x)) if x is not None else Decimal("0")


# 1) 基础目标层：12行齐全、合计=TOTAL_BASE
n_base = sum(1 for i in range(B_FIRST, B_LAST + 1) if ws_bv.cell(row=i, column=22).value is not None)
if n_base != N_DEALERS:
    errors.append(f"基础目标行数 {n_base} != {N_DEALERS}")
if abs(dv(ws_bv.cell(row=B_LAST + 1, column=22).value) - TOTAL_BASE) > Decimal("0.005"):
    errors.append("基础目标合计与模型不符")
for i, d in enumerate(DEALERS):
    ri = B_FIRST + i
    mm = MODEL[d[0]]
    if abs(dv(ws_bv.cell(row=ri, column=22).value) - mm["base"]) > Decimal("0.005"):
        errors.append(f"{d[0]} 基础目标 {ws_bv.cell(row=ri, column=22).value} != {mm['base']}")
# 2) 挑战目标合计
if abs(dv(ws_cv.cell(row=C_LAST + 1, column=8).value) - TOTAL_CHAL) > Decimal("0.005"):
    errors.append("挑战目标合计与模型不符")
# 3) 期间拆解：每店季度/勾稽合计=基础目标
for i, d in enumerate(DEALERS):
    ri = P_MFIRST + i
    brow = B_FIRST + i
    base_v = dv(ws_bv.cell(row=brow, column=22).value)
    for col, key in [(10, "q_sum"), (24, "m_sum")]:
        v = ws_pv.cell(row=ri, column=col).value
        if v is None or abs(dv(v) - base_v) > Decimal("0.005"):
            errors.append(f"{d[0]} 期间勾稽合计(col{col}) {v} != 基础目标 {base_v}")
            break
    yv = ws_pv.cell(row=ri, column=25).value
    if yv != "闭合":
        errors.append(f"{d[0]} 期间校验={yv}")
# 4) 品类结构：每店勾稽合计=基础目标
for i, d in enumerate(DEALERS):
    ri = CAT_FIRST + i
    brow = B_FIRST + i
    base_v = dv(ws_bv.cell(row=brow, column=22).value)
    v = ws_kv.cell(row=ri, column=17).value
    if v is None or abs(dv(v) - base_v) > Decimal("0.005"):
        errors.append(f"{d[0]} 品类勾稽合计 {v} != 基础目标 {base_v}")
    rv = ws_kv.cell(row=ri, column=18).value
    if rv != "闭合":
        errors.append(f"{d[0]} 品类判定={rv}")
# 5) 区域权重：占比合计=1、判定与模型一致
share_sum = sum(dv(ws_rv.cell(row=REG_FIRST + i, column=6).value or 0) for i in range(N_REGIONS))
if abs(share_sum - Decimal(1)) > Decimal("0.0001"):
    errors.append(f"区域基础占比合计 {share_sum}")
for i, reg in enumerate(REGIONS):
    ri = REG_FIRST + i
    rv = ws_rv.cell(row=ri, column=12).value
    if rv != REGION_AGG[reg]["verdict"]:
        errors.append(f"{reg} 区域判定 {rv} != {REGION_AGG[reg]['verdict']}")
# 6) 可行性校验：60行判定与模型一致
for i, d in enumerate(DEALERS):
    brow = B_FIRST + i
    for j, (cid, _, _) in enumerate(CHECKS):
        ri = CHK_FIRST + i * 5 + j
        fv = ws_hv.cell(row=ri, column=6).value
        exp = FEAS[d[0]]["checks"][cid]
        if fv != exp:
            errors.append(f"{d[0]} {cid} 判定 {fv} != {exp}")
# 7) 总体判定与汇总
for i, d in enumerate(DEALERS):
    vr = VER_FIRST + i
    vv = ws_hv.cell(row=vr, column=5).value
    if vv != FEAS[d[0]]["verdict"]:
        errors.append(f"{d[0]} 总体判定 {vv} != {FEAS[d[0]]['verdict']}")
# 8) 总览关键值（B10销售额 B11基础目标 B13挑战目标）
checks_sum = [
    (10, TOTAL_SALES), (11, TOTAL_BASE), (13, TOTAL_CHAL),
]
for rr, exp in checks_sum:
    v = ws_sv.cell(row=rr, column=2).value
    if v is None or abs(dv(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors[:15])
print("semantic recheck OK")

# ============================================================
# 十七、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": TARGET_YEAR,
    "history_period": f"{HIST_YEAR}-01~{HIST_YEAR}-12",
    "target_period": f"{TARGET_YEAR}-01~{TARGET_YEAR}-12",
    "dealers": N_DEALERS,
    "regions": N_REGIONS,
    "categories": N_CATS,
    "monthly_detail_rows": N_DEALERS * N_MONTHS,
    "total_sales_12m": float(TOTAL_SALES),
    "total_base_target": float(TOTAL_BASE),
    "total_challenge_target": float(TOTAL_CHAL),
    "base_growth_overall": float(BASE_GROWTH),
    "chal_growth_overall": float(CHAL_GROWTH),
    "avg_base_target": float(TOTAL_BASE / N_DEALERS),
    "dealer_base_targets": {c: float(MODEL[c]["base"]) for c in DEALER_CODES},
    "dealer_base_growth_rates": {c: float(MODEL[c]["r"]) for c in DEALER_CODES},
    "dealer_verdicts": {c: FEAS[c]["verdict"] for c in DEALER_CODES},
    "check_counts": CHECK_COUNT,
    "verdict_counts": VERDICT_COUNT,
    "region_base_shares": {r: float(REGION_AGG[r]["base_share"]) for r in REGIONS},
    "region_bias": {r: float(REGION_AGG[r]["bias"]) for r in REGIONS},
    "region_verdicts": {r: REGION_AGG[r]["verdict"] for r in REGIONS},
    "company_cat_targets": {k: float(v) for k, v in COMPANY_CAT_TARGET.items()},
    "company_cat_shares": {k: float(v) for k, v in COMPANY_CAT_SHARE.items()},
    "month_weights": [float(w) for w in COMPANY_MONTH_W],
    "quarter_weights": [float(w) for w in QTR_W],
    "boundary_cases": {
        "pay_eq_0.93_pass": BOUNDARY["pay_eq_pass"],
        "f3_near_warn": BOUNDARY["f3_near_warn"],
        "d12_f5_near_pass": "D12",
    },
    "attachments": [
        "附件01_经销商销售目标设定任务总账.xlsx",
        "附件02_经销商近12月销售明细台账.xlsx",
        "附件03_经销商经营指标画像表.xlsx",
        "附件04_品类结构与区域潜力数据.xlsx",
        "附件05_目标设定规则与可行性校验规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_经销商年度销售目标设定底稿.xlsx",
    "assertions": {
        "dealers_eq_12": N_DEALERS == 12,
        "regions_eq_7": N_REGIONS == 7,
        "cats_eq_6": N_CATS == 6,
        "monthly_rows_eq_144": N_DEALERS * N_MONTHS == 144,
        "month_sales_close_per_dealer": all(
            sum(MONTH_SALES[(di, mi)] for mi in range(12)) == Decimal(DEALERS[di][11])
            for di in range(N_DEALERS)),
        "company_sales_eq_148m": TOTAL_SALES == 148000000,
        "cat_shares_sum_1": all(sum(CAT_SHARES[c]) == Decimal("1.000000") for c in DEALER_CODES),
        "month_weights_sum_1": sum(COMPANY_MONTH_W) == Decimal("1.000000"),
        "quarter_weights_sum_1": sum(QTR_W) == Decimal("1.000000"),
        "base_total_eq_sum": TOTAL_BASE == q2(sum(MODEL[c]["base"] for c in DEALER_CODES)),
        "chal_total_eq_sum": TOTAL_CHAL == q2(sum(MODEL[c]["chal"] for c in DEALER_CODES)),
        "period_q_close": all(PERIOD[c]["q_sum"] == MODEL[c]["base"] for c in DEALER_CODES),
        "period_m_close": all(PERIOD[c]["m_sum"] == MODEL[c]["base"] for c in DEALER_CODES),
        "cat_close": all(CAT_T[c]["total"] == MODEL[c]["base"] for c in DEALER_CODES),
        "region_base_share_sum_1": abs(sum(r["base_share"] for r in REGION_AGG.values()) - Decimal(1)) < Decimal("0.000001"),
        "company_cat_exact": sum(COMPANY_CAT_TARGET.values()) == TOTAL_BASE - CAT_DIFF_SUM,
        "high_risk_two": VERDICT_COUNT["高风险"] == 2,
        "ok_seven": VERDICT_COUNT["可行"] == 7,
        "d11_high_risk": FEAS["D11"]["verdict"] == "高风险",
        "d12_high_risk": FEAS["D12"]["verdict"] == "高风险",
        "d11_f4_f5_fail": FEAS["D11"]["checks"]["F4"] == "不通过" and FEAS["D11"]["checks"]["F5"] == "不通过",
        "d12_f3_fail": FEAS["D12"]["checks"]["F3"] == "不通过",
        "pay_boundary_two": len(BOUNDARY["pay_eq_pass"]) == 2,
        "avg_growth_10pct": AVG_G == Decimal("0.10"),
        "base_growth_in_band": Decimal("0.08") <= BASE_GROWTH <= Decimal("0.18"),
        "chal_growth_in_band": Decimal("0.02") <= CHAL_GROWTH <= Decimal("0.08"),
        "all_period_verdicts_closed": all(
            ws_pv.cell(row=P_MFIRST + i, column=25).value == "闭合" for i in range(N_DEALERS)),
        "all_cat_verdicts_closed": all(
            ws_kv.cell(row=CAT_FIRST + i, column=18).value == "闭合" for i in range(N_DEALERS)),
        "all_chk_verdicts_match": not errors,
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



