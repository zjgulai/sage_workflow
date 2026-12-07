#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491399692086 销售与运营计划工作流 > 汇总渠道需求计划（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年618/双11 两大促分渠道需求专项——5渠道×14SKU(11单品+3节庆组合)
      ×2大促×3阶段(预热/大促/返场)需求台账归集、分渠道需求峰值预测（峰值集中系数）、
      节庆结构(礼盒/组合装)BOM需求拆分、渠道铺货深度匹配（覆盖率+峰值履约双判定）、
      归集闭合校验与结构化Excel测算底稿输出。
      与同波 T3(7709037467140525878)常态五渠道月度需求汇总区隔：本题只覆盖两大促专项窗口。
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

TID = "7709037491399692086"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PLAN_DATE = date(2026, 4, 10)          # 需求核算基准日
REVIEW_DATE = date(2026, 4, 24)        # 复核节点

# 铺货覆盖率判定阈值（恰压线按低档归入：>=阈值才进上一档）
COV_DEEP = Decimal("1.2")     # 覆盖率>=1.2 深铺
COV_MID = Decimal("0.8")      # 0.8<=覆盖率<1.2 中铺
COV_SHALLOW = Decimal("0.5")  # 0.5<=覆盖率<0.8 浅铺；<0.5 严重不足
# 峰值履约判定阈值（峰值日需求 vs 单日最大发货能力）
FULFILL_FULL = Decimal("1.2")   # 满足率>=1.2 峰值充足
FULFILL_OK = Decimal("1.0")     # 1.0<=满足率<1.2 峰值基本满足
FULFILL_TIGHT = Decimal("0.8")  # 0.8<=满足率<1.0 峰值紧张；<0.8 峰值缺口
# 峰值集中判定：峰值集中系数>=0.11 判峰值集中
PEAK_CONCENTRATED = Decimal("0.11")

# ============================================================
# 一、样式、公式缓存与通用写表工具（与 P2 参考包同构）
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
# 二、渠道、SKU、节庆组合装与大促定义
# ============================================================
# 渠道：code, 名称, 角色定位, 618需求规模系数, 双11需求规模系数, 峰值集中系数(618/双11)
CHANNELS = [
    ("CH-TM", "天猫旗舰店", "平台大促主阵地，全品类运营", Decimal("1.00"), Decimal("1.18"),
     Decimal("0.095"), Decimal("0.135")),
    ("CH-JD", "京东自营", "标品与大促囤货渠道", Decimal("0.86"), Decimal("0.98"),
     Decimal("0.088"), Decimal("0.128")),
    ("CH-DY", "抖音直播", "内容电商直播间，礼盒组合装占比高", Decimal("0.92"), Decimal("1.05"),
     Decimal("0.115"), Decimal("0.165")),
    ("CH-PB", "私域商城", "微信小程序+社群，复购与礼赠场景", Decimal("0.52"), Decimal("0.62"),
     Decimal("0.080"), Decimal("0.110")),
    ("CH-CB", "跨境电商", "天猫国际+独立站，跨境标品", Decimal("0.55"), Decimal("0.66"),
     Decimal("0.085"), Decimal("0.120")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
N_CH = len(CHANNELS)

# 大促：code, 名称, 预热(起,止,天数), 大促(起,止,天数), 返场(起,止,天数),
#       阶段需求占比(预热,大促,返场), 需求规模系数, 峰值日名称
PROMOS = [
    ("P618", "618大促",
     (date(2026, 5, 25), date(2026, 5, 31), 7),
     (date(2026, 6, 1), date(2026, 6, 18), 18),
     (date(2026, 6, 19), date(2026, 6, 20), 2),
     (Decimal("0.15"), Decimal("0.75"), Decimal("0.10")),
     Decimal("1.00"), "2026-06-18"),
    ("P11", "双11大促",
     (date(2026, 10, 20), date(2026, 10, 31), 12),
     (date(2026, 11, 1), date(2026, 11, 15), 15),
     (date(2026, 11, 16), date(2026, 11, 19), 4),
     (Decimal("0.28"), Decimal("0.60"), Decimal("0.12")),
     Decimal("1.18"), "2026-11-11"),
]
PR_BY_CODE = {p[0]: p for p in PROMOS}
PR_CODES = [p[0] for p in PROMOS]
PR_NAME = {p[0]: p[1] for p in PROMOS}
N_PR = len(PROMOS)
for p in PROMOS:
    assert p[2][0] <= p[2][1] and p[3][0] <= p[3][1] and p[4][0] <= p[4][1]
    assert sum(p[5]) == Decimal("1"), (p[0], sum(p[5]))
PROMO_DAYS = {p[0]: dict(pre=p[2][2], main=p[3][2], post=p[4][2],
                        total=p[2][2] + p[3][2] + p[4][2]) for p in PROMOS}

# SKU：code, 名称, 品类, 单位, 标准售价(元), 需求基数权重, 适用大促集合, 渠道亲和系数覆盖(可选)
# 单品11个 + 节庆组合装3个 = 14
SKUS = [
    ("D-NB", "纸尿裤NB码(30片/箱)", "纸尿裤", "箱", Decimal("189.00"), Decimal("900"), {"P618", "P11"}, {}),
    ("D-S", "纸尿裤S码(30片/箱)", "纸尿裤", "箱", Decimal("219.00"), Decimal("1400"), {"P618", "P11"}, {}),
    ("D-M", "纸尿裤M码(30片/箱)", "纸尿裤", "箱", Decimal("249.00"), Decimal("1600"), {"P618", "P11"}, {}),
    ("D-L", "纸尿裤L码(30片/箱)", "纸尿裤", "箱", Decimal("269.00"), Decimal("700"), {"P618", "P11"}, {}),
    ("W-01", "婴儿湿巾80抽/提", "湿巾护理", "提", Decimal("39.90"), Decimal("2600"), {"P618", "P11"}, {}),
    ("F-3", "配方奶粉3段900g/罐", "喂养营养", "罐", Decimal("299.00"), Decimal("900"), {"P618", "P11"},
     {"CH-DY": Decimal("0")}),   # 罐装奶粉直播渠道不售
    ("F-0", "婴儿米粉325g/盒", "喂养营养", "盒", Decimal("128.00"), Decimal("1100"), {"P618", "P11"}, {}),
    ("N-P", "PPSU奶瓶240ml/只", "喂养器具", "只", Decimal("89.00"), Decimal("700"), {"P618", "P11"}, {}),
    ("S-F", "婴儿防晒霜SPF30/支", "清洁防护", "支", Decimal("159.00"), Decimal("800"), {"P618", "P11"}, {}),
    ("T-A", "婴儿安抚巾纱布巾/条", "寝居用品", "条", Decimal("49.90"), Decimal("900"), {"P618", "P11"}, {}),
    ("G-C", "硅胶喂养杯180ml/个", "喂养器具", "个", Decimal("79.00"), Decimal("500"), {"P618", "P11"}, {}),
    # 节庆组合装（礼盒）：code, 名称, 类别=节庆组合, 单位=套
    ("SET-618", "618亲子夏日礼盒4件套", "节庆组合装", "套", Decimal("399.00"), Decimal("380"), {"P618"}, {}),
    ("SET-11", "双11暖冬囤货礼盒5件套", "节庆组合装", "套", Decimal("459.00"), Decimal("430"), {"P11"}, {}),
    ("SET-BB", "基础款亲子组合装3件套", "节庆组合装", "套", Decimal("299.00"), Decimal("520"), {"P618", "P11"}, {}),
]
SK_BY_CODE = {s[0]: s for s in SKUS}
SK_CODES = [s[0] for s in SKUS]
N_SKU = len(SKUS)
GIFT_CODES = [s[0] for s in SKUS if s[2] == "节庆组合装"]
ITEM_CODES = [s[0] for s in SKUS if s[2] != "节庆组合装"]
assert len(GIFT_CODES) == 3 and len(ITEM_CODES) == 11 and N_SKU == 14

# 礼盒BOM：gift -> {component_sku: 每套含量(组件原生单位)}；组件消耗仅发生在总部礼品中心组套口径
BOM = {
    "SET-618": {"D-S": 1, "W-01": 2, "S-F": 1, "F-0": 1},
    "SET-11": {"D-M": 1, "W-01": 3, "N-P": 1, "T-A": 2},
    "SET-BB": {"D-NB": 1, "W-01": 1, "F-0": 1},
}
for g, comp in BOM.items():
    assert g in GIFT_CODES
    for c in comp:
        assert c in ITEM_CODES, (g, c)
# 每个大促在售礼盒集合
GIFT_BY_PROMO = {"P618": [g for g in GIFT_CODES if "P618" in SK_BY_CODE[g][6]],
                 "P11": [g for g in GIFT_CODES if "P11" in SK_BY_CODE[g][6]]}
assert GIFT_BY_PROMO == {"P618": ["SET-618", "SET-BB"], "P11": ["SET-11", "SET-BB"]}

# ============================================================
# 三、需求台账生成：渠道×SKU×大促，预热/大促/返场三阶段
# ============================================================
# 需求量 = SKU基数 × 渠道系数(按大促) × 大促系数 × 季节调节 × 抖动，取整
# 季节调节：防晒霜618旺季/双11淡季；奶粉与纸尿裤双11囤货季上浮
SEASON = {
    ("S-F", "P618"): Decimal("1.45"), ("S-F", "P11"): Decimal("0.45"),
    ("D-NB", "P11"): Decimal("1.15"), ("D-S", "P11"): Decimal("1.12"),
    ("D-M", "P11"): Decimal("1.10"), ("W-01", "P11"): Decimal("1.08"),
}
# 渠道×SKU 需求为0的组合（渠道不售该SKU）
DEMAND_ZERO = {("CH-DY", "F-3"), ("CH-CB", "SET-618")}
# 恰压线工程组合：(渠道, SKU, 大促, 目标覆盖率) —— 覆盖率=可售总量/需求合计
COV_BOUNDARY = {
    ("CH-JD", "D-M", "P11"): Decimal("0.8"),     # 恰=0.800 判中铺
    ("CH-TM", "W-01", "P618"): Decimal("1.2"),   # 恰=1.200 判深铺
    ("CH-DY", "SET-BB", "P618"): Decimal("0.5"), # 恰=0.500 判浅铺
}
# 未铺货缺口组合：(渠道, SKU, 大促) 需求>0但期初可售+在途=0
STOCK_ZERO = {("CH-CB", "SET-11", "P11"), ("CH-PB", "SET-618", "P618"), ("CH-DY", "D-L", "P11")}
# 峰值履约恰压线组合：(渠道, SKU, 大促) 单日能力=峰值日需求量(ROUND后) → 满足率恰=1.000
FULFILL_BOUNDARY = ("CH-PB", "F-0", "P618")
# 需求=0 但有登记的铺货组合（判无需求）：沿用 DEMAND_ZERO 与 SET 适用大促外组合


def split_stages(total, promo):
    """总需求量按大促阶段占比拆分为(预热,大促,返场)，保证三阶段和=总量。"""
    r_pre, r_main, r_post = PR_BY_CODE[promo][5]
    main = int((D(total) * r_main).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    post = int((D(total) * r_post).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    pre = total - main - post
    if pre < 0:
        # 小样本兜底：大促占比过高时把溢出量回拨给预热
        pre = 0
        main = int((D(total) * (r_main + r_pre)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        post = total - main
        if post < 0:
            post = 0
            main = total
    return pre, main, post


def gen_demand_qty(ch, sku, promo, rng):
    """生成单组合需求总量（件/罐/只/套等原生单位）。"""
    if (ch, sku) in DEMAND_ZERO or promo not in SK_BY_CODE[sku][6]:
        return 0
    s = SK_BY_CODE[sku]
    c = CH_BY_CODE[ch]
    p = PR_BY_CODE[promo]
    ch_scale = c[3] if promo == "P618" else c[4]
    season = SEASON.get((sku, promo), Decimal("1"))
    base = D(s[5]) * ch_scale * p[6] * season
    jitter = Decimal(str(round(rng.uniform(0.86, 1.14), 4)))
    return max(0, int((base * jitter).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))


# 生成全部 140 行需求台账
DEMAND_ROWS = []
_seq = 0
for promo in PR_CODES:
    for ch in CH_CODES:
        for sku in SK_CODES:
            _seq += 1
            # 边界组合先用占位生成，再统一调整总量保证覆盖率可整除
            rng = random.Random(770903 + _seq * 131)
            total = gen_demand_qty(ch, sku, promo, rng)
            DEMAND_ROWS.append(dict(seq=_seq, ch=ch, sku=sku, promo=promo, total=total))

# 边界工程：调整目标组合总需求量，使 需求合计%5==0（覆盖率0.8/1.2需整除）或为偶数（0.5）
def _adjust_for_boundary(row, target_cov):
    need_mod = 5 if target_cov in (Decimal("0.8"), Decimal("1.2")) else 2
    q = row["total"]
    if q <= 0:
        return False
    delta = (need_mod - (q % need_mod)) % need_mod
    # 优先向上调整到最近可整除值，且调整幅度<=8
    for dlt in (delta, delta - need_mod, delta + need_mod):
        nq = q + dlt
        if nq > 0 and abs(dlt) <= 8 and nq % need_mod == 0:
            row["total"] = nq
            return True
    return False

for (ch, sku, promo), cov in COV_BOUNDARY.items():
    row = next(r for r in DEMAND_ROWS if r["ch"] == ch and r["sku"] == sku and r["promo"] == promo)
    assert _adjust_for_boundary(row, cov), (ch, sku, promo)

# 阶段拆分回填
for r in DEMAND_ROWS:
    r["pre"], r["main"], r["post"] = split_stages(r["total"], r["promo"])
    assert r["pre"] + r["main"] + r["post"] == r["total"]

N_DEMAND = len(DEMAND_ROWS)
assert N_DEMAND == N_CH * N_SKU * N_PR == 140

# ============================================================
# 四、需求聚合与金额口径
# ============================================================
def amt(qty, sku):
    return q2(D(qty) * SK_BY_CODE[sku][4])


def agg(rows):
    return dict(
        count=len(rows),
        qty=sum(r["total"] for r in rows),
        pre_qty=sum(r["pre"] for r in rows),
        main_qty=sum(r["main"] for r in rows),
        post_qty=sum(r["post"] for r in rows),
        amount=q2(sum(amt(r["total"], r["sku"]) for r in rows)),
        pre_amt=q2(sum(amt(r["pre"], r["sku"]) for r in rows)),
        main_amt=q2(sum(amt(r["main"], r["sku"]) for r in rows)),
        post_amt=q2(sum(amt(r["post"], r["sku"]) for r in rows)),
    )


DET_BY_CH = {c: agg([r for r in DEMAND_ROWS if r["ch"] == c]) for c in CH_CODES}
DET_BY_PR = {p: agg([r for r in DEMAND_ROWS if r["promo"] == p]) for p in PR_CODES}
DET_BY_SKU = {s: agg([r for r in DEMAND_ROWS if r["sku"] == s]) for s in SK_CODES}
DET_BY_CH_PR = {(r["ch"], r["promo"]): agg([x for x in DEMAND_ROWS
                                          if x["ch"] == r["ch"] and x["promo"] == r["promo"]])
                for r in DEMAND_ROWS}
TOTAL_AMOUNT = q2(sum(r["amount"] for r in DET_BY_CH.values()))
TOTAL_QTY = sum(r["qty"] for r in DET_BY_CH.values())

# 闭合断言：各层金额/计数必须一致
assert q2(sum(a["amount"] for a in DET_BY_CH.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in DET_BY_PR.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in DET_BY_SKU.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in DET_BY_CH_PR.values())) == TOTAL_AMOUNT
for layer in (DET_BY_CH, DET_BY_PR, DET_BY_SKU, DET_BY_CH_PR):
    assert sum(a["count"] for a in layer.values()) == N_DEMAND
    assert sum(a["pre_amt"] for a in layer.values()) == q2(sum(amt(r["pre"], r["sku"]) for r in DEMAND_ROWS))
    assert sum(a["main_amt"] for a in layer.values()) == q2(sum(amt(r["main"], r["sku"]) for r in DEMAND_ROWS))
    assert sum(a["post_amt"] for a in layer.values()) == q2(sum(amt(r["post"], r["sku"]) for r in DEMAND_ROWS))
# 大促间金额合计 = 渠道×大促矩阵合计
for c in CH_CODES:
    assert q2(DET_BY_CH_PR[(c, "P618")]["amount"] + DET_BY_CH_PR[(c, "P11")]["amount"]) \
        == DET_BY_CH[c]["amount"]

print("demand rows:", N_DEMAND, "| total amount:", TOTAL_AMOUNT,
      "| P618:", DET_BY_PR["P618"]["amount"], "| P11:", DET_BY_PR["P11"]["amount"])
print("channel amounts:", {c: str(DET_BY_CH[c]["amount"]) for c in CH_CODES})
# ============================================================
# 五、节庆结构拆分：礼盒套数 → 组件SKU消耗（总部礼品中心组套口径）
# ============================================================
# gift_promo_rows: (gift, promo) -> 套数需求（跨渠道合计）
def gift_sets_for_promo(promo):
    return [r for r in DEMAND_ROWS if r["sku"] in GIFT_BY_PROMO[promo]]


GIFT_SET_QTY = {}   # (gift, promo) -> 套数
for promo in PR_CODES:
    for g in GIFT_BY_PROMO[promo]:
        rows = [r for r in DEMAND_ROWS if r["sku"] == g and r["promo"] == promo]
        GIFT_SET_QTY[(g, promo)] = sum(r["total"] for r in rows)

# 组件总需求 = 独立需求(台账合计) + Σ礼盒套数×BOM系数
COMP_TOTAL = {}   # (promo, component_sku) -> dict(ind_qty, gift_qty, total_qty, total_amt)
for promo in PR_CODES:
    for comp in ITEM_CODES:
        ind_rows = [r for r in DEMAND_ROWS if r["sku"] == comp and r["promo"] == promo]
        ind_qty = sum(r["total"] for r in ind_rows)
        gift_qty = 0
        for g in GIFT_BY_PROMO[promo]:
            coef = BOM[g].get(comp, 0)
            if coef:
                gift_qty += GIFT_SET_QTY[(g, promo)] * coef
        total_qty = ind_qty + gift_qty
        price = SK_BY_CODE[comp][4]
        COMP_TOTAL[(promo, comp)] = dict(
            ind_qty=ind_qty, gift_qty=gift_qty, total_qty=total_qty,
            ind_amt=q2(D(ind_qty) * price),
            gift_amt=q2(D(gift_qty) * price),
            total_amt=q2(D(total_qty) * price),
        )

# 拆分层闭合：组件消耗量合计(件数) vs 礼盒套数×BOM组件数 —— 金额口径用组件单价折算
for promo in PR_CODES:
    gift_amt_check = q2(sum(
        q2(D(GIFT_SET_QTY[(g, promo)]) * SK_BY_CODE[g][4]) for g in GIFT_BY_PROMO[promo]))
    # 组件消耗金额合计应≥0且与礼盒本身无勾稽关系（礼盒价≠组件价和），只校验非负与数量闭合
    comp_gift_qty_sum = sum(COMP_TOTAL[(promo, c)]["gift_qty"] for c in ITEM_CODES)
    bom_qty_sum = sum(GIFT_SET_QTY[(g, promo)] * sum(BOM[g].values())
                      for g in GIFT_BY_PROMO[promo])
    assert comp_gift_qty_sum == bom_qty_sum, (promo, comp_gift_qty_sum, bom_qty_sum)
    # 组件总需求 = 独立 + 消耗
    for c in ITEM_CODES:
        ct = COMP_TOTAL[(promo, c)]
        assert ct["total_qty"] == ct["ind_qty"] + ct["gift_qty"]
        assert ct["total_amt"] == q2(ct["ind_amt"] + ct["gift_amt"])

GIFT_TOTAL_SETS = sum(GIFT_SET_QTY.values())
COMP_GIFT_QTY_TOTAL = sum(COMP_TOTAL[k]["gift_qty"] for k in COMP_TOTAL)
print("gift sets:", GIFT_SET_QTY, "| component gift consumption qty:", COMP_GIFT_QTY_TOTAL)

# ============================================================
# 六、渠道铺货与库存台账生成 + 铺货深度匹配判定
# ============================================================
# 覆盖率 = (期初可售+在途补货) / 需求合计(原生单位)
# 判定：需求=0→无需求；可售=0→未铺货缺口；>=1.2深铺；>=0.8中铺；>=0.5浅铺；<0.5严重不足
def coverage_verdict(demand_qty, avail_qty):
    if demand_qty <= 0:
        return "无需求"
    if avail_qty <= 0:
        return "未铺货缺口"
    cov = D(avail_qty) / D(demand_qty)
    if cov >= COV_DEEP:
        return "深铺"
    if cov >= COV_MID:
        return "中铺"
    if cov >= COV_SHALLOW:
        return "浅铺"
    return "严重不足"


def peak_verdict(ratio):
    """ratio = 单日最大发货能力 / 峰值日需求量(ROUND后整数)"""
    if ratio is None:
        return "—"
    r = D(ratio)
    if r >= FULFILL_FULL:
        return "峰值充足"
    if r >= FULFILL_OK:
        return "峰值基本满足"
    if r >= FULFILL_TIGHT:
        return "峰值紧张"
    return "峰值缺口"


def peak_coef(ch, promo):
    c = CH_BY_CODE[ch]
    return c[5] if promo == "P618" else c[6]


def peak_day_qty(main_qty, ch, promo):
    """SKU级峰值日需求量 = ROUND(大促期需求量 × 峰值集中系数, 0)"""
    return int((D(main_qty) * peak_coef(ch, promo)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


# 铺货深度带概率：按渠道×SKU亲和度分档
def stock_band_for(ch, sku, promo):
    """返回目标覆盖率区间(lo,hi)；未铺货/无需求组合返回None。"""
    key = (ch, sku, promo)
    if key in STOCK_ZERO:
        return None
    demand = next(r["total"] for r in DEMAND_ROWS if r["ch"] == ch and r["sku"] == sku and r["promo"] == promo)
    if demand <= 0:
        return None
    # 长尾/低价品与小众渠道偏浅铺；主推品偏深铺
    s = SK_BY_CODE[sku]
    low_channels = {"CH-PB", "CH-CB"}
    tail_skus = {"G-C", "N-P", "T-A", "F-0"}
    if sku in GIFT_CODES:
        band = (Decimal("0.9"), Decimal("1.35"))
    elif ch in low_channels and sku in tail_skus:
        band = (Decimal("0.55"), Decimal("0.85"))
    elif sku in tail_skus:
        band = (Decimal("0.65"), Decimal("1.05"))
    else:
        band = (Decimal("0.85"), Decimal("1.45"))
    return band


def gen_stock(row):
    """为单个需求行生成铺货库存三要素。返回 dict。"""
    ch, sku, promo = row["ch"], row["sku"], row["promo"]
    demand = row["total"]
    key = (ch, sku, promo)
    if key in STOCK_ZERO:
        return dict(open_qty=0, transit_qty=0, capability=None, reg="未铺货")
    if demand <= 0:
        # 无需求组合：多数不铺，少数有库存待大促清仓
        rng = random.Random(880000 + row["seq"] * 17)
        if rng.random() < 0.75:
            return dict(open_qty=0, transit_qty=0, capability=None, reg="未铺货")
        open_q = rng.randint(5, 60)
        return dict(open_qty=open_q, transit_qty=0, capability=None, reg="清仓")
    band = stock_band_for(ch, sku, promo)
    # 恰压线组合：可售总量 = 需求×目标覆盖率（需求已保证可整除）
    if key in COV_BOUNDARY:
        target = COV_BOUNDARY[key]
        avail = int(D(demand) * target)
        assert D(avail) / D(demand) == target
        # 期初占 60%~75%，在途补足
        rng = random.Random(990000 + row["seq"])
        open_q = int((D(avail) * D(str(round(rng.uniform(0.6, 0.75), 2)))).quantize(Decimal("1")))
        open_q = max(0, min(avail, open_q))
        transit = avail - open_q
        reg = "在售"
    else:
        rng = random.Random(770903 + row["seq"] * 131 + 7)
        # 少量组合刻意落入严重不足带（覆盖率<0.5）
        if rng.random() < 0.06:
            cov = D(str(round(rng.uniform(0.15, 0.45), 4)))
        else:
            lo, hi = band
            cov = D(str(round(rng.uniform(float(lo), float(hi)), 4)))
        avail = max(1, int((D(demand) * cov).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        # 长尾浅铺带可能 avail<demand*0.5 → 允许出现严重不足个案
        open_ratio = D(str(round(rng.uniform(0.55, 0.8), 2)))
        open_q = int((D(avail) * open_ratio).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        transit = avail - open_q
        reg = "在售"
    # 单日最大发货能力：按目标峰值满足率反推（峰值日需求=ROUND(大促期需求×系数,0)）
    main_qty = row["main"]
    pk = peak_day_qty(main_qty, ch, promo)
    if pk <= 0:
        capability = None
    elif key == FULFILL_BOUNDARY:
        capability = pk          # 恰=峰值日需求量 → 满足率恰=1.000
    else:
        rng2 = random.Random(550000 + row["seq"] * 31)
        u = rng2.random()
        if u < 0.52:
            ratio_t = D(str(round(rng2.uniform(1.25, 1.9), 3)))    # 峰值充足
        elif u < 0.78:
            ratio_t = D(str(round(rng2.uniform(1.0, 1.2), 3)))     # 峰值基本满足
        elif u < 0.90:
            ratio_t = D(str(round(rng2.uniform(0.82, 0.99), 3)))   # 峰值紧张
        else:
            ratio_t = D(str(round(rng2.uniform(0.35, 0.78), 3)))   # 峰值缺口
        capability = max(1, int((D(pk) * ratio_t).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
    return dict(open_qty=open_q, transit_qty=transit, capability=capability, reg=reg)


# 生成铺货台账并做匹配判定
for r in DEMAND_ROWS:
    st = gen_stock(r)
    r.update(st)
    r["avail"] = r["open_qty"] + r["transit_qty"]
    r["cov"] = pct6_ratio(r["avail"], r["total"]) if r["total"] > 0 else None
    r["verdict"] = coverage_verdict(r["total"], r["avail"])
    r["pk_qty"] = peak_day_qty(r["main"], r["ch"], r["promo"])
    r["fulfill_ratio"] = (q6(D(r["capability"]) / D(r["pk_qty"]))
                          if r["pk_qty"] and r["capability"] else None)
    r["fulfill_verdict"] = peak_verdict(r["fulfill_ratio"]) if r["fulfill_ratio"] is not None else "—"

# 匹配判定统计
VERDICT_COUNT = defaultdict(int)
FVERDICT_COUNT = defaultdict(int)
for r in DEMAND_ROWS:
    VERDICT_COUNT[r["verdict"]] += 1
    FVERDICT_COUNT[r["fulfill_verdict"]] += 1
print("coverage verdicts:", dict(VERDICT_COUNT))
print("fulfill verdicts:", dict(FVERDICT_COUNT))

# 边界断言
for (ch, sku, promo), cov in COV_BOUNDARY.items():
    r = next(x for x in DEMAND_ROWS if x["ch"] == ch and x["sku"] == sku and x["promo"] == promo)
    assert r["cov"] is not None and abs(D(r["cov"]) - cov) < Decimal("0.000001"), (ch, sku, promo, r["cov"])
    expected = {Decimal("0.8"): "中铺", Decimal("1.2"): "深铺", Decimal("0.5"): "浅铺"}[cov]
    assert r["verdict"] == expected, (ch, sku, promo, r["verdict"])
for key in STOCK_ZERO:
    r = next(x for x in DEMAND_ROWS if (x["ch"], x["sku"], x["promo"]) == key)
    assert r["total"] > 0 and r["avail"] == 0 and r["verdict"] == "未铺货缺口", key
fb = next(x for x in DEMAND_ROWS if (x["ch"], x["sku"], x["promo"]) == FULFILL_BOUNDARY)
assert fb["fulfill_ratio"] == Decimal("1.0000"), fb["fulfill_ratio"]
assert fb["fulfill_verdict"] == "峰值基本满足"
zero_rows = [r for r in DEMAND_ROWS if r["total"] == 0]
assert all(r["verdict"] == "无需求" for r in zero_rows)
print("boundary cases verified; zero-demand rows:", len(zero_rows))

# ============================================================
# 七、附件01 大促渠道需求核算任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核算任务"
task_rows = [
    ["核算期间", "2026年618大促（2026-05-25至2026-06-20，27天）与2026年双11大促（2026-10-20至2026-11-19，31天）",
     "大促阶段", "每大促分预热期/大促期/返场期三阶段，阶段天数与需求占比见附件02"],
    ["核算范围", f"{N_CH}家渠道 × {N_SKU}个SKU（{len(ITEM_CODES)}个单品+{len(GIFT_CODES)}个节庆组合装）× {N_PR}个大促",
     "需求口径", "渠道市场需求预测，单位为各SKU原生单位（箱/提/罐/盒/只/支/条/个/套）"],
    ["台账规模", f"{N_DEMAND}行 = {N_CH}渠道 × {N_SKU}SKU × {N_PR}大促", "金额口径",
     "需求金额=需求量×标准售价，ROUND_HALF_UP保留2位（元）"],
    ["核算基准日", PLAN_DATE.isoformat(), "峰值口径",
     "峰值日=大促期内单日峰值（618为06-18、双11为11-11）；峰值日预测=该SKU大促期需求量×峰值集中系数（渠道×大促）"],
    ["复核节点", f"渠道运营自查{date(2026,4,15).isoformat()}→供应链计划复核{date(2026,4,20).isoformat()}→商品中心终审{REVIEW_DATE.isoformat()}",
     "铺货口径", "铺货覆盖率=(期初可售库存+大促期在途补货)÷该组合需求合计；峰值履约率=单日最大发货能力÷峰值日需求量"],
    ["责任部门", "供应链计划部需求管理组牵头，渠道运营部与商品中心协同复核", "归集要求",
     "明细→渠道→大促→SKU→渠道×大促→全盘六级闭合，金额差异必须为0.00元"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 70, 14, 60],
            title=f"{ENTITY} · 附件01 大促渠道需求专项核算任务总账",
            notes=["口径：本附件只提供核算范围与任务安排；渠道定义与大促日历见附件02，需求明细见附件03，铺货库存见附件04，判定规范见附件05。"])
ws2 = wb.create_sheet("大促日历")
cal_rows = []
for p in PROMOS:
    for si, (sname, sd) in enumerate([("预热期", p[2]), ("大促期", p[3]), ("返场期", p[4])]):
        cal_rows.append([p[1], sname, sd[0], sd[1], sd[2], float(p[5][si]),
                         "峰值日" if si == 1 else ""])
write_table(ws2, 1, ["大促", "阶段", "起始日期", "结束日期", "阶段天数", "阶段需求占比", "备注"],
            cal_rows, fmts={3: DATE_FMT, 4: DATE_FMT, 6: PCT6_FMT},
            widths=[10, 10, 12, 12, 10, 12, 10],
            title=f"{ENTITY} · 附件01 两大促三阶段日历（618为27天、双11为31天）",
            notes=["口径：618大促预热05-25~05-31、大促期06-01~06-18、返场06-19~06-20；双11大促预热10-20~10-31、大促期11-01~11-15、返场11-16~11-19。"])
wb.save(os.path.join(ATT, "附件01_大促渠道需求核算任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 渠道需求预测与节庆结构规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道定义"
ch_rows = [[c[0], c[1], c[2], {"CH-TM": "全品类在售，礼盒与标品均为主力", "CH-JD": "纸尿裤/奶粉/喂养等标品与囤货场景为主",
                              "CH-DY": "直播间爆款与礼盒组合装占比高，峰值集中",
                              "CH-PB": "社群复购与礼赠场景，长尾品覆盖浅",
                              "CH-CB": "跨境标品，节庆组合装覆盖有限"}[c[0]]]
            for c in CHANNELS]
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道角色", "运营备注"], ch_rows,
            widths=[10, 14, 40, 60],
            title=f"{ENTITY} · 附件02 五渠道定义",
            notes=["口径：渠道为需求归集与铺货匹配的最小经营单元；跨境电商含天猫国际与独立站两站点合并口径。"])
ws2 = wb.create_sheet("峰值集中系数")
coef_rows = []
for c in CHANNELS:
    coef_rows.append([c[0], c[1], float(c[5]), float(c[6])])
write_table(ws2, 1, ["渠道编码", "渠道", "618大促峰值集中系数", "双11大促峰值集中系数"], coef_rows,
            fmts={3: PCT6_FMT, 4: PCT6_FMT}, widths=[10, 14, 18, 18],
            title=f"{ENTITY} · 附件02 峰值集中系数表（渠道×大促）",
            notes=["口径：峰值日=大促期内单日峰值（618为2026-06-18、双11为2026-11-11）；"
                   "SKU级峰值日需求量=ROUND(该SKU大促期需求量×峰值集中系数,0)；"
                   "渠道级峰值日预测金额=该渠道大促期金额×峰值集中系数。系数越大表示需求越集中于峰值日。"])
ws3 = wb.create_sheet("节庆组合装BOM")
bom_rows = []
for g in GIFT_CODES:
    s = SK_BY_CODE[g]
    for comp, coef in BOM[g].items():
        bom_rows.append([g, s[1], comp, SK_BY_CODE[comp][1], coef, SK_BY_CODE[comp][3],
                         "仅" + "、".join(sorted(PR_NAME[p] for p in s[6])) + "在售"])
write_table(ws3, 1, ["礼盒SKU", "礼盒名称", "组件SKU", "组件名称", "每套含量", "组件单位", "礼盒在售大促"],
            bom_rows, fmts={5: INT_FMT}, widths=[10, 22, 10, 24, 10, 10, 18],
            title=f"{ENTITY} · 附件02 节庆组合装BOM拆分表（{len(bom_rows)}条组件关系）",
            notes=["口径：礼盒由总部礼品中心统一组套发货，组件消耗在总部口径扣减；"
                   "渠道铺货深度匹配按SKU自身需求口径执行，不含礼盒内含组件量。"])
ws4 = wb.create_sheet("计价与数量口径")
cal_rows = [
    ["需求量", "各SKU原生单位：箱/提/罐/盒/只/支/条/个/套；跨SKU不直接加总数量"],
    ["需求金额", "需求量×标准售价，ROUND_HALF_UP保留2位（元）；标准售价为含税到手价口径"],
    ["阶段拆分", "预热期/大促期/返场期需求量合计=该组合需求合计，拆分后回加必须闭合"],
    ["礼盒套数", "节庆组合装需求量单位为套；组件总需求=独立需求+Σ(礼盒套数×BOM每套含量)"],
    ["恰压线口径", "覆盖率/满足率/峰值系数恰等于阈值时按低档判定（>=阈值才升档）"],
    ["无需求组合", "渠道本大促不售该SKU或SKU不在本大促在售范围，需求量=0，铺货判定为无需求"],
]
write_table(ws4, 1, ["口径项", "说明"], cal_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件02 需求计价与数量口径")
wb.save(os.path.join(ATT, "附件02_渠道需求预测与节庆结构规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 分渠道分SKU大促需求明细台账（140行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "需求明细台账"
det_rows = []
for r in DEMAND_ROWS:
    s = SK_BY_CODE[r["sku"]]
    c = CH_BY_CODE[r["ch"]]
    p = PR_BY_CODE[r["promo"]]
    det_rows.append([r["seq"], r["ch"], c[1], r["sku"], s[1], s[2], s[3],
                     float(s[4]), PR_NAME[r["promo"]], r["pre"], r["main"], r["post"], r["total"]])
write_table(ws, 1,
            ["序号", "渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "单位", "标准售价元",
             "大促", "预热期需求量", "大促期需求量", "返场期需求量", "合计需求量"],
            det_rows,
            fmts={8: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT},
            widths=[7, 10, 12, 10, 26, 10, 7, 11, 10, 13, 13, 13, 12],
            title=f"{ENTITY} · 附件03 分渠道分SKU大促需求明细台账（{N_DEMAND}行）",
            notes=["口径：合计需求量=预热+大促+返场三阶段之和（台账登记值）；"
                   "节庆组合装套数为套装口径，组件消耗不在本表，按附件02 BOM另行拆分。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["序号", "台账行号，按大促→渠道→SKU排序，全局唯一"],
    ["渠道编码/渠道", "五渠道之一：天猫旗舰店/京东自营/抖音直播/私域商城/跨境电商"],
    ["SKU编码/SKU名称/品类", "14个SKU：11个单品+3个节庆组合装；品类为商品中心口径"],
    ["单位", "该SKU需求量计量单位（箱/提/罐/盒/只/支/条/个/套）"],
    ["标准售价", "含税到手价（元），金额核算统一采用本口径"],
    ["大促", "2026年618大促或2026年双11大促；节庆组合装仅在适用大促产生需求"],
    ["预热/大促/返场期需求量", "三阶段市场需求预测量，单位同SKU单位"],
    ["合计需求量", "三阶段合计，供峰值预测与铺货匹配分母使用"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 需求明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_分渠道分SKU大促需求明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 渠道SKU铺货与库存台账（140行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "铺货库存明细"
st_rows = []
for r in DEMAND_ROWS:
    s = SK_BY_CODE[r["sku"]]
    c = CH_BY_CODE[r["ch"]]
    cap = r["capability"] if r["capability"] is not None else "—"
    st_rows.append([r["seq"], r["ch"], c[1], r["sku"], s[1], PR_NAME[r["promo"]], s[3],
                    r["open_qty"], r["transit_qty"], cap, r["reg"]])
write_table(ws, 1,
            ["序号", "渠道编码", "渠道", "SKU编码", "SKU名称", "大促", "单位",
             "期初可售库存量", "大促期在途补货量", "单日最大发货能力(件/天)", "铺货登记状态"],
            st_rows,
            fmts={8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[7, 10, 12, 10, 26, 10, 7, 14, 15, 20, 12],
            title=f"{ENTITY} · 附件04 渠道SKU铺货与库存台账（{N_DEMAND}行）",
            notes=["口径：期初可售库存量为大促启动前可用于销售的库存（原生单位）；"
                   "在途补货量为大促期内预计到货量；单日最大发货能力为该组合单日可履约上限，"
                   "无需求组合登记为—。铺货登记状态为渠道运营登记事实，铺货深度判定以附件05口径计算。"])
ws2 = wb.create_sheet("字段口径")
st_fd = [
    ["期初可售库存量", "大促启动前渠道可用于销售的库存量（原生单位），不含残次与关店库存"],
    ["大促期在途补货量", "大促期内预计到货并可售的补货量（原生单位），含在途与已下单未到货"],
    ["单日最大发货能力", "该渠道×SKU×大促组合单日可履约发货上限（原生单位/天），综合拣货与承运能力"],
    ["铺货登记状态", "在售=正常铺货；未铺货=渠道未上架该SKU；清仓=大促前清仓退出"],
    ["行对齐", "与附件03需求明细台账按序号一一对应，同一渠道×SKU×大促组合"],
]
write_table(ws2, 1, ["字段", "口径说明"], st_fd, widths=[18, 110],
            title=f"{ENTITY} · 附件04 铺货库存台账字段口径")
wb.save(os.path.join(ATT, "附件04_渠道SKU铺货与库存台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 渠道铺货深度匹配与异常判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "铺货判定阈值"
cov_rows = [
    ["铺货覆盖率", "可售总量(期初可售+在途补货)÷需求合计", "深铺", ">=1.200000", "库存可覆盖需求1.2倍以上，铺货深度充足"],
    ["铺货覆盖率", "同上", "中铺", ">=0.800000且<1.200000", "库存基本匹配需求，常规监控"],
    ["铺货覆盖率", "同上", "浅铺", ">=0.500000且<0.800000", "库存覆盖不足，存在缺货风险，需补货或限流"],
    ["铺货覆盖率", "同上", "严重不足", ">0且<0.500000", "库存严重不足，须启动紧急补货与渠道预警"],
    ["铺货覆盖率", "需求合计=0", "无需求", "—", "该渠道本大促无该SKU需求，不参与铺货判定"],
    ["铺货覆盖率", "需求>0且可售总量=0", "未铺货缺口", "—", "有需求但渠道未铺货，须评估上架可行性"],
]
write_table(ws, 1, ["判定维度", "计算口径", "判定结果", "阈值", "处置含义"], cov_rows,
            widths=[12, 40, 12, 22, 50],
            title=f"{ENTITY} · 附件05 铺货覆盖率判定阈值",
            notes=["口径：覆盖率保留6位小数后判定；恰等于阈值按低档归入（>=阈值才升档），"
                   "例如覆盖率恰=0.800000判中铺、恰=1.200000判深铺、恰=0.500000判浅铺。"])
ws2 = wb.create_sheet("峰值履约阈值")
f_rows = [
    ["峰值履约率", "单日最大发货能力÷峰值日需求量", "峰值充足", ">=1.200000", "峰值日发货能力富余20%以上"],
    ["峰值履约率", "同上", "峰值基本满足", ">=1.000000且<1.200000", "峰值日刚好可履约，建议预案"],
    ["峰值履约率", "同上", "峰值紧张", ">=0.800000且<1.000000", "峰值日存在发货缺口风险，须调拨或分流"],
    ["峰值履约率", "同上", "峰值缺口", ">0且<0.800000", "峰值日大面积缺货，须优先保障头部SKU"],
    ["峰值履约率", "峰值日需求量=0", "—", "—", "无峰值需求，不参与履约判定"],
]
write_table(ws2, 1, ["判定维度", "计算口径", "判定结果", "阈值", "处置含义"], f_rows,
            widths=[12, 40, 14, 22, 50],
            title=f"{ENTITY} · 附件05 峰值履约判定阈值",
            notes=["口径：峰值日需求量=ROUND(该SKU大促期需求量×峰值集中系数,0)；满足率保留6位小数判定，恰=1.000000判峰值基本满足。"])
ws3 = wb.create_sheet("归集层级")
agg_rows = [
    ["L1 明细层", f"{N_DEMAND}行需求台账（附件03）+{N_DEMAND}行铺货台账（附件04），字段级原始事实"],
    ["L2 渠道层", f"{N_CH}家渠道汇总：记录数/需求金额/三阶段金额/期初可售金额/在途金额/可售总量金额"],
    ["L3 大促层", f"{N_PR}个大促汇总：同上六项指标"],
    ["L4 SKU层", f"{N_SKU}个SKU汇总：同上六项指标（金额口径跨单位可加总）"],
    ["L5 渠道×大促层", f"{N_CH}×{N_PR}={N_CH * N_PR}个交叉格：同上六项指标"],
    ["L6 全盘层", "两大促全部合计：全部指标必须与L1~L5各层合计一致"],
]
write_table(ws3, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 归集层级规范（六级归集）",
            notes=["口径：每级汇总的记录数与六项金额指标必须与相邻层级闭合，差异=0.00元（金额）或=0（计数）。"])
ws4 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细记录数=渠道记录数合计=大促记录数合计=SKU记录数合计=渠道×大促记录数合计=140"],
    ["金额闭合", "明细需求金额合计=渠道合计=大促合计=SKU合计=渠道×大促合计=全盘需求金额，差异=0.00元"],
    ["阶段金额闭合", "预热/大促/返场三阶段金额在各层级逐级闭合，差异=0.00元"],
    ["库存金额闭合", "期初可售金额、在途补货金额、可售总量金额在明细/渠道/大促/SKU四层闭合（金额=数量×标准售价）"],
    ["拆分闭合", "组件总需求量=独立需求量+礼盒消耗量；各大促组件消耗量合计=Σ礼盒套数×BOM系数和"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005元（ROUND_HALF_UP后必须为0.00）；数量与记录数为整数须精确相等"],
]
write_table(ws4, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws5 = wb.create_sheet("异常判定与处置")
ex_rows = [
    ["未铺货缺口", "需求>0且可售总量=0", "评估渠道上架可行性；可上架的启动铺货与大促资源倾斜，不可上架的需求向其他渠道分流"],
    ["严重不足", "0<覆盖率<0.5", "紧急补货+限流预售+爆款集中保供，48小时内给出处置方案"],
    ["浅铺", "0.5<=覆盖率<0.8", "补货至中铺区间；长尾品评估是否延长预售期分摊需求"],
    ["峰值缺口", "峰值履约率<0.8", "峰值日发货能力不足，须跨仓调拨、承运商增援或峰值分流"],
    ["峰值紧张", "0.8<=峰值履约率<1.0", "峰值日预案：临时增开拣货线、设置发货时效提示"],
    ["无需求清仓", "需求=0但有期初库存", "大促前清仓或转其他渠道，避免大促期呆滞"],
    ["归集闭合", "任一层级差异≠0.00元", "退回渠道核对原始台账，修正后重新归集"],
]
write_table(ws5, 1, ["异常类型", "判定条件", "处置建议"], ex_rows,
            widths=[14, 30, 90],
            title=f"{ENTITY} · 附件05 大促需求异常判定与处置建议分类",
            notes=["口径：铺货判定与峰值履约判定相互独立，二者同时异常的组合优先处置。"])
wb.save(os.path.join(ATT, "附件05_渠道铺货深度匹配与异常判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：大促渠道需求核算底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "大促需求测算结论总览"
ws_det = wb.create_sheet("渠道需求明细归集")
ws_pk = wb.create_sheet("分渠道峰值预测")
ws_gft = wb.create_sheet("节庆结构需求拆分")
ws_str = wb.create_sheet("渠道需求结构分析")
ws_mat = wb.create_sheet("渠道铺货深度匹配")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("大促需求计划报告与建议")

DET = "'渠道需求明细归集'"
PK = "'分渠道峰值预测'"
GFT = "'节庆结构需求拆分'"
STR = "'渠道需求结构分析'"
MAT = "'渠道铺货深度匹配'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_DEMAND - 1                    # 4..143
SKU_BLK_HDR = 146
SKU_BLK_FIRST, SKU_BLK_LAST = 147, 147 + N_SKU - 1       # 147..160
PK_FIRST, PK_LAST = 4, 4 + N_CH * N_PR - 1               # 4..13
GIFT_BLK_FIRST = 4                                      # 4..7
MAT_FIRST, MAT_LAST = 4, 4 + N_DEMAND - 1                # 4..143

# ---- Sheet2 渠道需求明细归集 ----
det_head = ["渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "大促", "单位", "标准售价元",
            "预热期需求量", "大促期需求量", "返场期需求量", "合计需求量",
            "预热金额", "大促金额", "返场金额", "合计金额", "峰值集中系数", "峰值日预测金额"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 分渠道分SKU大促需求明细归集（{N_DEMAND}行，2大促×3阶段）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(DEMAND_ROWS, D_FIRST):
    s = SK_BY_CODE[r["sku"]]
    c = CH_BY_CODE[r["ch"]]
    p = PR_BY_CODE[r["promo"]]
    coef = peak_coef(r["ch"], r["promo"])
    vals = [
        r["ch"], c[1], r["sku"], s[1], s[2], PR_NAME[r["promo"]], s[3], float(s[4]),
        r["pre"], r["main"], r["post"],
        (f"=I{i}+J{i}+K{i}", r["total"]),
        (f"=ROUND(I{i}*H{i},2)", amt(r["pre"], r["sku"])),
        (f"=ROUND(J{i}*H{i},2)", amt(r["main"], r["sku"])),
        (f"=ROUND(K{i}*H{i},2)", amt(r["post"], r["sku"])),
        (f"=ROUND(L{i}*H{i},2)", amt(r["total"], r["sku"])),
        coef,
        (f"=ROUND(N{i}*Q{i},2)", q2(amt(r["main"], r["sku"]) * coef)),
    ]
    fmts = {8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: NUM2_FMT,
            17: PCT6_FMT, 18: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 12, 10, 24, 10, 10, 7, 11, 12, 12, 12, 11,
                   12, 12, 12, 13, 11, 14])
wrap_all(ws_det)
print("detail sheet done")

# ---- 明细归集 sheet 尾部：SKU维度需求汇总（闭合校验SKU层） ----
ws_det.cell(row=145, column=1, value="SKU维度需求汇总").font = Font(bold=True, size=11)
ws_det.merge_cells(start_row=145, start_column=1, end_row=145, end_column=7)
sku_head = ["SKU编码", "SKU名称", "记录数", "预热金额", "大促金额", "返场金额", "合计金额"]
for ccol, h in enumerate(sku_head, 1):
    put(ws_det, SKU_BLK_HDR, ccol, h, bold=True, fill=HDR_FILL)
for ri, sku in enumerate(SK_CODES, SKU_BLK_FIRST):
    s = SK_BY_CODE[sku]
    a = DET_BY_SKU[sku]
    vals = [
        sku, s[1],
        (f"=COUNTIFS($C${D_FIRST}:$C${D_LAST},$A{ri})", a["count"]),
        (f"=SUMIFS($M${D_FIRST}:$M${D_LAST},$C${D_FIRST}:$C${D_LAST},$A{ri})", a["pre_amt"]),
        (f"=SUMIFS($N${D_FIRST}:$N${D_LAST},$C${D_FIRST}:$C${D_LAST},$A{ri})", a["main_amt"]),
        (f"=SUMIFS($O${D_FIRST}:$O${D_LAST},$C${D_FIRST}:$C${D_LAST},$A{ri})", a["post_amt"]),
        (f"=SUMIFS($P${D_FIRST}:$P${D_LAST},$C${D_FIRST}:$C${D_LAST},$A{ri})", a["amount"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in (3,) else (NUM2_FMT if col >= 4 else None)
        put(ws_det, ri, col, val, fmt=fmt, bold=(col == 1))
print("sku summary block done")

# ---- Sheet3 分渠道峰值预测 ----
pk_head = ["渠道编码", "渠道", "大促", "预热金额", "大促金额", "返场金额", "合计金额",
           "峰值集中系数", "峰值日预测金额", "峰值日占比", "峰值判定"]
for ccol, h in enumerate(pk_head, 1):
    put(ws_pk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pk.cell(row=1, column=1,
           value=f"{ENTITY} · 分渠道大促需求峰值预测（{N_CH}渠道×{N_PR}大促）").font = TITLE_FONT
ws_pk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pk_head))
ri = PK_FIRST
pk_row_map = {}
for ch in CH_CODES:
    for promo in PR_CODES:
        a = DET_BY_CH_PR[(ch, promo)]
        coef = peak_coef(ch, promo)
        peak_amt = q2(a["main_amt"] * coef)
        pk_row_map[(ch, promo)] = ri
        vals = [
            ch, CH_BY_CODE[ch][1], PR_NAME[promo],
            (f"=SUMIFS({DET}!$M${D_FIRST}:$M${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri},"
             f"{DET}!$F${D_FIRST}:$F${D_LAST},$C{ri})", a["pre_amt"]),
            (f"=SUMIFS({DET}!$N${D_FIRST}:$N${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri},"
             f"{DET}!$F${D_FIRST}:$F${D_LAST},$C{ri})", a["main_amt"]),
            (f"=SUMIFS({DET}!$O${D_FIRST}:$O${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri},"
             f"{DET}!$F${D_FIRST}:$F${D_LAST},$C{ri})", a["post_amt"]),
            (f"=D{ri}+E{ri}+F{ri}", q2(a["pre_amt"] + a["main_amt"] + a["post_amt"])),
            coef,
            (f"=ROUND(E{ri}*H{ri},2)", peak_amt),
            (f"=IF(G{ri}>0,ROUND(I{ri}/MAX(G{ri},1),6),0)",
             pct6_ratio(peak_amt, q2(a["pre_amt"] + a["main_amt"] + a["post_amt"]))),
            (f'=IF(H{ri}>={PEAK_CONCENTRATED},"峰值集中","峰值平缓")',
             "峰值集中" if D(coef) >= PEAK_CONCENTRATED else "峰值平缓"),
        ]
        fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: PCT6_FMT,
                9: NUM2_FMT, 10: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_pk, ri, col, val, fmt=fmts.get(col))
        ri += 1
# 大促维度合计（峰值预测sheet内）
ws_pk.cell(row=15, column=1, value="大促维度合计").font = Font(bold=True, size=11)
ws_pk.merge_cells(start_row=15, start_column=1, end_row=15, end_column=len(pk_head))
for ccol, h in enumerate(["大促", "—", "大促", "预热金额", "大促金额", "返场金额", "合计金额",
                          "峰值集中系数", "峰值日预测金额", "峰值日占比", "—"], 1):
    put(ws_pk, 16, ccol, h, bold=True, fill=HDR_FILL)
for j, promo in enumerate(PR_CODES):
    rr = 17 + j
    a = DET_BY_PR[promo]
    peak_sum = q2(sum(q2(DET_BY_CH_PR[(ch, promo)]["main_amt"] * peak_coef(ch, promo))
                      for ch in CH_CODES))
    vals = [
        PR_NAME[promo], "—", PR_NAME[promo],
        (f"=SUMIFS($D${PK_FIRST}:$D${PK_LAST},$C${PK_FIRST}:$C${PK_LAST},$C{rr})", a["pre_amt"]),
        (f"=SUMIFS($E${PK_FIRST}:$E${PK_LAST},$C${PK_FIRST}:$C${PK_LAST},$C{rr})", a["main_amt"]),
        (f"=SUMIFS($F${PK_FIRST}:$F${PK_LAST},$C${PK_FIRST}:$C${PK_LAST},$C{rr})", a["post_amt"]),
        (f"=D{rr}+E{rr}+F{rr}", q2(a["pre_amt"] + a["main_amt"] + a["post_amt"])),
        "—",
        (f"=SUMIFS($I${PK_FIRST}:$I${PK_LAST},$C${PK_FIRST}:$C${PK_LAST},$C{rr})", peak_sum),
        (f"=IF(G{rr}>0,ROUND(I{rr}/MAX(G{rr},1),6),0)", pct6_ratio(peak_sum, a["amount"])),
        "—",
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pk, rr, col, val, fmt=fmts.get(col))
autowidth(ws_pk, [10, 12, 10, 12, 12, 12, 12, 12, 14, 11, 10])
wrap_all(ws_pk)
print("peak sheet done")

# ---- Sheet4 节庆结构需求拆分 ----
gft_head1 = ["礼盒SKU", "礼盒名称", "大促", "套数需求(套)", "礼盒标准售价", "礼盒金额", "BOM组件数"]
for ccol, h in enumerate(gft_head1, 1):
    put(ws_gft, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_gft.cell(row=1, column=1,
            value=f"{ENTITY} · 节庆组合装需求与组件拆分（{len(GIFT_CODES)}礼盒×{len(ITEM_CODES)}组件）").font = TITLE_FONT
ws_gft.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(gft_head1))
gift_row_map = {}
gift_order = [(g, promo) for promo in PR_CODES for g in GIFT_BY_PROMO[promo]]
for j, (g, promo) in enumerate(gift_order):
    rr = GIFT_BLK_FIRST + j
    gift_row_map[(g, promo)] = rr
    s = SK_BY_CODE[g]
    sets = GIFT_SET_QTY[(g, promo)]
    vals = [
        g, s[1], PR_NAME[promo],
        (f"=SUMIFS({DET}!$L${D_FIRST}:$L${D_LAST},{DET}!$C${D_FIRST}:$C${D_LAST},$A{rr},"
         f"{DET}!$F${D_FIRST}:$F${D_LAST},$C{rr})", sets),
        float(s[4]),
        (f"=ROUND(D{rr}*E{rr},2)", q2(D(sets) * s[4])),
        len(BOM[g]),
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_gft, rr, col, val, fmt=fmts.get(col))
# 组件总需求测算块
ws_gft.cell(row=9, column=1, value="组件总需求测算（总部礼品中心组套口径）").font = Font(bold=True, size=11)
ws_gft.merge_cells(start_row=9, start_column=1, end_row=9, end_column=10)
gft_head2 = ["大促", "组件SKU", "组件名称", "单位", "标准售价", "独立需求量",
             "礼盒消耗量", "组件总需求量", "总需求金额", "独立需求占比"]
for ccol, h in enumerate(gft_head2, 1):
    put(ws_gft, 10, ccol, h, bold=True, fill=HDR_FILL)
GFT2_FIRST = 11
rr = GFT2_FIRST
for promo in PR_CODES:
    for comp in ITEM_CODES:
        s = SK_BY_CODE[comp]
        ct = COMP_TOTAL[(promo, comp)]
        # 礼盒消耗量公式：Σ 在售礼盒套数×BOM系数（仅非零项）
        terms = []
        for g in GIFT_BY_PROMO[promo]:
            coef = BOM[g].get(comp, 0)
            if coef:
                terms.append(f"D{gift_row_map[(g, promo)]}*{coef}")
        if terms:
            g_formula = "=" + "+".join(terms)
            g_cache = ct["gift_qty"]
        else:
            g_formula, g_cache = 0, 0
        vals = [
            PR_NAME[promo], comp, s[1], s[3], float(s[4]),
            (f"=SUMIFS({DET}!$L${D_FIRST}:$L${D_LAST},{DET}!$C${D_FIRST}:$C${D_LAST},$B{rr},"
             f"{DET}!$F${D_FIRST}:$F${D_LAST},$A{rr})", ct["ind_qty"]),
            (g_formula, g_cache) if isinstance(g_formula, str) and g_formula.startswith("=") else g_cache,
            (f"=F{rr}+G{rr}", ct["total_qty"]),
            (f"=ROUND(H{rr}*E{rr},2)", ct["total_amt"]),
            (f"=IF(H{rr}>0,ROUND(F{rr}/MAX(H{rr},1),6),0)", pct6_ratio(ct["ind_qty"], ct["total_qty"])),
        ]
        fmts = {4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 10: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_gft, rr, col, val, fmt=fmts.get(col))
        rr += 1
GFT2_LAST = rr - 1
autowidth(ws_gft, [10, 24, 10, 10, 11, 12, 12, 13, 13, 12])
wrap_all(ws_gft)
print("gift sheet done")

# ---- Sheet5 渠道需求结构分析 ----
str_head = ["渠道编码", "渠道", "618大促金额", "双11大促金额", "合计金额", "渠道占比",
            "预热金额", "大促金额", "返场金额", "预热占比", "大促占比", "返场占比",
            "有需求组合数", "铺货缺口组合数", "峰值缺口组合数", "记录数"]
for ccol, h in enumerate(str_head, 1):
    put(ws_str, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_str.cell(row=1, column=1,
            value=f"{ENTITY} · 渠道需求结构分析（{N_CH}渠道×{N_PR}大促）").font = TITLE_FONT
ws_str.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(str_head))
STR_CH_FIRST = 4
for j, ch in enumerate(CH_CODES):
    ri = STR_CH_FIRST + j
    a = DET_BY_CH[ch]
    ch_amt_618 = DET_BY_CH_PR[(ch, "P618")]["amount"]
    ch_amt_11 = DET_BY_CH_PR[(ch, "P11")]["amount"]
    total = a["amount"]
    vals = [
        ch, CH_BY_CODE[ch][1],
        (f'=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri},'
         f'{DET}!$F${D_FIRST}:$F${D_LAST},"618大促")', ch_amt_618),
        (f'=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri},'
         f'{DET}!$F${D_FIRST}:$F${D_LAST},"双11大促")', ch_amt_11),
        (f"=C{ri}+D{ri}", total),
        (f"=IF(SUM($E${STR_CH_FIRST}:$E${STR_CH_FIRST + N_CH - 1})>0,"
         f"ROUND(E{ri}/MAX(SUM($E${STR_CH_FIRST}:$E${STR_CH_FIRST + N_CH - 1}),1),6),0)",
         pct6_ratio(total, TOTAL_AMOUNT)),
        (f"=SUMIFS({DET}!$M${D_FIRST}:$M${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri})",
         a["pre_amt"]),
        (f"=SUMIFS({DET}!$N${D_FIRST}:$N${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri})",
         a["main_amt"]),
        (f"=SUMIFS({DET}!$O${D_FIRST}:$O${D_LAST},{DET}!$A${D_FIRST}:$A${D_LAST},$A{ri})",
         a["post_amt"]),
        (f"=IF(E{ri}>0,ROUND(G{ri}/MAX(E{ri},1),6),0)", pct6_ratio(a["pre_amt"], total)),
        (f"=IF(E{ri}>0,ROUND(H{ri}/MAX(E{ri},1),6),0)", pct6_ratio(a["main_amt"], total)),
        (f"=IF(E{ri}>0,ROUND(I{ri}/MAX(E{ri},1),6),0)", pct6_ratio(a["post_amt"], total)),
        (f"=SUMPRODUCT(({DET}!$A${D_FIRST}:$A${D_LAST}=$A{ri})*({DET}!$L${D_FIRST}:$L${D_LAST}>0))",
         sum(1 for r in DEMAND_ROWS if r["ch"] == ch and r["total"] > 0)),
        (f'=COUNTIFS({MAT}!$A${MAT_FIRST}:$A${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"未铺货缺口")'
         f'+COUNTIFS({MAT}!$A${MAT_FIRST}:$A${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"严重不足")'
         f'+COUNTIFS({MAT}!$A${MAT_FIRST}:$A${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"浅铺")',
         sum(1 for r in DEMAND_ROWS if r["ch"] == ch and r["verdict"] in ("未铺货缺口", "严重不足", "浅铺"))),
        (f'=COUNTIFS({MAT}!$A${MAT_FIRST}:$A${MAT_LAST},$A{ri},{MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值缺口")'
         f'+COUNTIFS({MAT}!$A${MAT_FIRST}:$A${MAT_LAST},$A{ri},{MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值紧张")',
         sum(1 for r in DEMAND_ROWS if r["ch"] == ch and r["fulfill_verdict"] in ("峰值缺口", "峰值紧张"))),
        (f"=COUNTIFS({DET}!$A${D_FIRST}:$A${D_LAST},$A{ri})", a["count"]),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: INT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_str, ri, col, val, fmt=fmts.get(col))
STR_CH_LAST = STR_CH_FIRST + N_CH - 1      # 8
str_total_row = STR_CH_LAST + 2            # 10
str_tot = dict(
    count=N_DEMAND, amount=TOTAL_AMOUNT,
    pre_amt=q2(sum(amt(r["pre"], r["sku"]) for r in DEMAND_ROWS)),
    main_amt=q2(sum(amt(r["main"], r["sku"]) for r in DEMAND_ROWS)),
    post_amt=q2(sum(amt(r["post"], r["sku"]) for r in DEMAND_ROWS)),
)
# 合计行逐列写（C列=618合计、D列=双11合计）
put(ws_str, str_total_row, 1, "合计", bold=True)
put(ws_str, str_total_row, 2, "—", bold=True)
put(ws_str, str_total_row, 3, (f"=SUM(C{STR_CH_FIRST}:C{STR_CH_LAST})",
                                DET_BY_PR["P618"]["amount"]), fmt=NUM2_FMT, bold=True)
put(ws_str, str_total_row, 4, (f"=SUM(D{STR_CH_FIRST}:D{STR_CH_LAST})",
                                DET_BY_PR["P11"]["amount"]), fmt=NUM2_FMT, bold=True)
put(ws_str, str_total_row, 5, (f"=SUM(E{STR_CH_FIRST}:E{STR_CH_LAST})", TOTAL_AMOUNT),
    fmt=NUM2_FMT, bold=True)
put(ws_str, str_total_row, 6,
    (f"=IF(E{str_total_row}>0,ROUND(E{str_total_row}/MAX(E{str_total_row},1),6),0)", 1.0),
    fmt=PCT6_FMT, bold=True)
for col, key in ((7, "pre_amt"), (8, "main_amt"), (9, "post_amt")):
    put(ws_str, str_total_row, col, (f"=SUM({get_column_letter(col)}{STR_CH_FIRST}:{get_column_letter(col)}{STR_CH_LAST})",
                                     str_tot[key]), fmt=NUM2_FMT, bold=True)
for col, num, den in ((10, "pre_amt", "amount"), (11, "main_amt", "amount"), (12, "post_amt", "amount")):
    put(ws_str, str_total_row, col,
        (f"=IF(E{str_total_row}>0,ROUND({get_column_letter(col - 3)}{str_total_row}/MAX(E{str_total_row},1),6),0)",
         pct6_ratio(str_tot[num], str_tot[den])), fmt=PCT6_FMT, bold=True)
# M/N/O/P 合计：M=有需求组合数,N=铺货缺口,O=峰值缺口,P=记录数
mat_gap_total = sum(1 for r in DEMAND_ROWS if r["verdict"] in ("未铺货缺口", "严重不足", "浅铺"))
mat_fgap_total = sum(1 for r in DEMAND_ROWS if r["fulfill_verdict"] in ("峰值缺口", "峰值紧张"))
demand_pos_total = sum(1 for r in DEMAND_ROWS if r["total"] > 0)
put(ws_str, str_total_row, 13, (f"=SUM(M{STR_CH_FIRST}:M{STR_CH_LAST})", demand_pos_total),
    fmt=INT_FMT, bold=True)
put(ws_str, str_total_row, 14, (f"=SUM(N{STR_CH_FIRST}:N{STR_CH_LAST})", mat_gap_total),
    fmt=INT_FMT, bold=True)
put(ws_str, str_total_row, 15, (f"=SUM(O{STR_CH_FIRST}:O{STR_CH_LAST})", mat_fgap_total),
    fmt=INT_FMT, bold=True)
put(ws_str, str_total_row, 16, (f"=SUM(P{STR_CH_FIRST}:P{STR_CH_LAST})", N_DEMAND),
    fmt=INT_FMT, bold=True)
# 大促维度汇总块
str_pr_title = str_total_row + 2               # 12
ws_str.cell(row=str_pr_title, column=1, value="大促维度汇总").font = Font(bold=True, size=11)
ws_str.merge_cells(start_row=str_pr_title, start_column=1, end_row=str_pr_title, end_column=10)
str_pr_head = ["大促", "记录数", "预热金额", "大促金额", "返场金额", "合计金额",
               "峰值日金额合计", "有需求组合数", "铺货缺口组合数", "峰值缺口组合数"]
for ccol, h in enumerate(str_pr_head, 1):
    put(ws_str, str_pr_title + 1, ccol, h, bold=True, fill=HDR_FILL)
STR_PR_FIRST = str_pr_title + 2                # 14
for j, promo in enumerate(PR_CODES):
    ri = STR_PR_FIRST + j
    a = DET_BY_PR[promo]
    peak_sum = q2(sum(q2(DET_BY_CH_PR[(ch, promo)]["main_amt"] * peak_coef(ch, promo))
                      for ch in CH_CODES))
    promo_pos = sum(1 for r in DEMAND_ROWS if r["promo"] == promo and r["total"] > 0)
    promo_gap = sum(1 for r in DEMAND_ROWS if r["promo"] == promo
                    and r["verdict"] in ("未铺货缺口", "严重不足", "浅铺"))
    promo_fgap = sum(1 for r in DEMAND_ROWS if r["promo"] == promo
                     and r["fulfill_verdict"] in ("峰值缺口", "峰值紧张"))
    vals = [
        PR_NAME[promo],
        (f"=COUNTIFS({DET}!$F${D_FIRST}:$F${D_LAST},$A{ri})", a["count"]),
        (f"=SUMIFS({DET}!$M${D_FIRST}:$M${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},$A{ri})",
         a["pre_amt"]),
        (f"=SUMIFS({DET}!$N${D_FIRST}:$N${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},$A{ri})",
         a["main_amt"]),
        (f"=SUMIFS({DET}!$O${D_FIRST}:$O${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},$A{ri})",
         a["post_amt"]),
        (f"=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},$A{ri})",
         a["amount"]),
        (f"=SUMIFS({PK}!$I${PK_FIRST}:$I${PK_LAST},{PK}!$C${PK_FIRST}:$C${PK_LAST},$A{ri})",
         peak_sum),
        (f"=SUMPRODUCT(({DET}!$F${D_FIRST}:$F${D_LAST}=$A{ri})*({DET}!$L${D_FIRST}:$L${D_LAST}>0))",
         promo_pos),
        (f'=COUNTIFS({MAT}!$E${MAT_FIRST}:$E${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"未铺货缺口")'
         f'+COUNTIFS({MAT}!$E${MAT_FIRST}:$E${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"严重不足")'
         f'+COUNTIFS({MAT}!$E${MAT_FIRST}:$E${MAT_LAST},$A{ri},{MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"浅铺")',
         promo_gap),
        (f'=COUNTIFS({MAT}!$E${MAT_FIRST}:$E${MAT_LAST},$A{ri},{MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值缺口")'
         f'+COUNTIFS({MAT}!$E${MAT_FIRST}:$E${MAT_LAST},$A{ri},{MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值紧张")',
         promo_fgap),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_str, ri, col, val, fmt=fmts.get(col))
STR_PR_LAST = STR_PR_FIRST + N_PR - 1          # 15
autowidth(ws_str, [10, 12, 13, 13, 13, 10, 12, 12, 12, 10, 10, 10, 12, 12, 12, 9])
wrap_all(ws_str)
print("structure sheet done")

# ---- Sheet6 渠道铺货深度匹配 ----
mat_head = ["渠道编码", "渠道", "SKU编码", "SKU名称", "大促", "单位", "需求量", "需求金额",
            "期初可售量", "在途补货量", "可售总量", "覆盖率", "铺货判定",
            "大促期需求量", "峰值集中系数", "峰值日需求量", "单日发货能力",
            "峰值履约率", "峰值判定", "标准售价", "期初可售金额", "在途金额", "可售总量金额"]
for ccol, h in enumerate(mat_head, 1):
    put(ws_mat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mat.cell(row=1, column=1,
            value=f"{ENTITY} · 渠道铺货深度匹配（{N_DEMAND}组合，覆盖率+峰值履约双判定）").font = TITLE_FONT
ws_mat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mat_head))
KEYS = (f"{DET}!$A${D_FIRST}:$A${D_LAST},$A{{r}},{DET}!$C${D_FIRST}:$C${D_LAST},$C{{r}},"
        f"{DET}!$F${D_FIRST}:$F${D_LAST},$E{{r}}")
for i, r in enumerate(DEMAND_ROWS, MAT_FIRST):
    s = SK_BY_CODE[r["sku"]]
    keys = KEYS.format(r=i)
    coef = peak_coef(r["ch"], r["promo"])
    pkq = r["pk_qty"]
    cap = r["capability"]
    total_amt_r = amt(r["total"], r["sku"])
    open_amt = q2(D(r["open_qty"]) * s[4])
    transit_amt = q2(D(r["transit_qty"]) * s[4])
    avail_amt = q2(open_amt + transit_amt)
    vals = [
        r["ch"], CH_BY_CODE[r["ch"]][1], r["sku"], s[1], PR_NAME[r["promo"]], s[3],
        (f"=SUMIFS({DET}!$L${D_FIRST}:$L${D_LAST},{keys})", r["total"]),
        (f"=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{keys})", total_amt_r),
        r["open_qty"], r["transit_qty"],
        (f"=I{i}+J{i}", r["avail"]),
        (f'=IF(G{i}>0,ROUND(K{i}/MAX(G{i},1),6),"—")',
         fnum(r["cov"]) if r["cov"] is not None else "—"),
        (f'=IF(G{i}=0,"无需求",IF(K{i}=0,"未铺货缺口",'
         f'IF(L{i}>={COV_DEEP},"深铺",IF(L{i}>={COV_MID},"中铺",IF(L{i}>={COV_SHALLOW},"浅铺","严重不足")))))',
         r["verdict"]),
        (f"=SUMIFS({DET}!$J${D_FIRST}:$J${D_LAST},{keys})", r["main"]),
        coef,
        (f"=IF(N{i}>0,ROUND(N{i}*O{i},0),0)", pkq),
        cap if cap is not None else "—",
        (f'=IF(AND(P{i}>0,ISNUMBER(Q{i})),ROUND(Q{i}/MAX(P{i},1),6),"—")',
         fnum(r["fulfill_ratio"]) if r["fulfill_ratio"] is not None else "—"),
        (f'=IF(OR(P{i}<=0,NOT(ISNUMBER(Q{i}))),"—",IF(R{i}>={FULFILL_FULL},"峰值充足",'
         f'IF(R{i}>={FULFILL_OK},"峰值基本满足",IF(R{i}>={FULFILL_TIGHT},"峰值紧张","峰值缺口"))))',
         r["fulfill_verdict"]),
        float(s[4]),
        (f"=ROUND(I{i}*T{i},2)", open_amt),
        (f"=ROUND(J{i}*T{i},2)", transit_amt),
        (f"=ROUND(K{i}*T{i},2)", avail_amt),
    ]
    fmts = {7: INT_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: PCT6_FMT,
            14: INT_FMT, 15: PCT6_FMT, 16: INT_FMT, 18: PCT6_FMT, 20: NUM2_FMT,
            21: NUM2_FMT, 22: NUM2_FMT, 23: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mat, i, col, val, fmt=fmts.get(col))
# ---- 铺货匹配 sheet 小计块：渠道/大促/SKU 三层 ----
MAT_SUB = {}
mat_sub_layout = []
rr = MAT_LAST + 2                                        # 145
# 渠道小计
ws_mat.cell(row=rr, column=1, value="渠道维度小计").font = Font(bold=True, size=11)
ws_mat.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
rr += 1
mat_ch_hdr = rr
for ccol, h in enumerate(["渠道编码", "渠道", "记录数", "需求金额", "期初可售金额", "在途金额", "可售总量金额"], 1):
    put(ws_mat, rr, ccol, h, bold=True, fill=HDR_FILL)
rr += 1
mat_ch_first = rr
for ch in CH_CODES:
    a = DET_BY_CH[ch]
    st_open = q2(sum(q2(D(r["open_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS if r["ch"] == ch))
    st_tr = q2(sum(q2(D(r["transit_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS if r["ch"] == ch))
    st_av = q2(st_open + st_tr)
    vals = [
        ch, CH_BY_CODE[ch][1],
        (f"=COUNTIFS($A${MAT_FIRST}:$A${MAT_LAST},$A{rr})", a["count"]),
        (f"=SUMIFS($H${MAT_FIRST}:$H${MAT_LAST},$A${MAT_FIRST}:$A${MAT_LAST},$A{rr})", a["amount"]),
        (f"=SUMIFS($U${MAT_FIRST}:$U${MAT_LAST},$A${MAT_FIRST}:$A${MAT_LAST},$A{rr})", st_open),
        (f"=SUMIFS($V${MAT_FIRST}:$V${MAT_LAST},$A${MAT_FIRST}:$A${MAT_LAST},$A{rr})", st_tr),
        (f"=SUMIFS($W${MAT_FIRST}:$W${MAT_LAST},$A${MAT_FIRST}:$A${MAT_LAST},$A{rr})", st_av),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 3 else NUM2_FMT
        put(ws_mat, rr, col, val, fmt=fmt)
    rr += 1
mat_ch_last = rr - 1
MAT_SUB["ch"] = (mat_ch_first, mat_ch_last)
# 大促小计
rr += 1
ws_mat.cell(row=rr, column=1, value="大促维度小计").font = Font(bold=True, size=11)
ws_mat.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
rr += 1
for ccol, h in enumerate(["大促", "—", "记录数", "需求金额", "期初可售金额", "在途金额", "可售总量金额"], 1):
    put(ws_mat, rr, ccol, h, bold=True, fill=HDR_FILL)
rr += 1
mat_pr_first = rr
for promo in PR_CODES:
    a = DET_BY_PR[promo]
    st_open = q2(sum(q2(D(r["open_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS if r["promo"] == promo))
    st_tr = q2(sum(q2(D(r["transit_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS if r["promo"] == promo))
    st_av = q2(st_open + st_tr)
    vals = [
        PR_NAME[promo], "—",
        (f"=COUNTIFS($E${MAT_FIRST}:$E${MAT_LAST},$A{rr})", a["count"]),
        (f"=SUMIFS($H${MAT_FIRST}:$H${MAT_LAST},$E${MAT_FIRST}:$E${MAT_LAST},$A{rr})", a["amount"]),
        (f"=SUMIFS($U${MAT_FIRST}:$U${MAT_LAST},$E${MAT_FIRST}:$E${MAT_LAST},$A{rr})", st_open),
        (f"=SUMIFS($V${MAT_FIRST}:$V${MAT_LAST},$E${MAT_FIRST}:$E${MAT_LAST},$A{rr})", st_tr),
        (f"=SUMIFS($W${MAT_FIRST}:$W${MAT_LAST},$E${MAT_FIRST}:$E${MAT_LAST},$A{rr})", st_av),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 3 else NUM2_FMT
        put(ws_mat, rr, col, val, fmt=fmt)
    rr += 1
mat_pr_last = rr - 1
MAT_SUB["pr"] = (mat_pr_first, mat_pr_last)
# SKU小计
rr += 1
ws_mat.cell(row=rr, column=1, value="SKU维度小计").font = Font(bold=True, size=11)
ws_mat.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
rr += 1
for ccol, h in enumerate(["SKU编码", "SKU名称", "记录数", "需求金额", "期初可售金额", "在途金额", "可售总量金额"], 1):
    put(ws_mat, rr, ccol, h, bold=True, fill=HDR_FILL)
rr += 1
mat_sku_first = rr
for sku in SK_CODES:
    s = SK_BY_CODE[sku]
    a = DET_BY_SKU[sku]
    st_open = q2(sum(q2(D(r["open_qty"]) * s[4]) for r in DEMAND_ROWS if r["sku"] == sku))
    st_tr = q2(sum(q2(D(r["transit_qty"]) * s[4]) for r in DEMAND_ROWS if r["sku"] == sku))
    st_av = q2(st_open + st_tr)
    vals = [
        sku, s[1],
        (f"=COUNTIFS($C${MAT_FIRST}:$C${MAT_LAST},$A{rr})", a["count"]),
        (f"=SUMIFS($H${MAT_FIRST}:$H${MAT_LAST},$C${MAT_FIRST}:$C${MAT_LAST},$A{rr})", a["amount"]),
        (f"=SUMIFS($U${MAT_FIRST}:$U${MAT_LAST},$C${MAT_FIRST}:$C${MAT_LAST},$A{rr})", st_open),
        (f"=SUMIFS($V${MAT_FIRST}:$V${MAT_LAST},$C${MAT_FIRST}:$C${MAT_LAST},$A{rr})", st_tr),
        (f"=SUMIFS($W${MAT_FIRST}:$W${MAT_LAST},$C${MAT_FIRST}:$C${MAT_LAST},$A{rr})", st_av),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 3 else NUM2_FMT
        put(ws_mat, rr, col, val, fmt=fmt)
    rr += 1
mat_sku_last = rr - 1
MAT_SUB["sku"] = (mat_sku_first, mat_sku_last)
autowidth(ws_mat, [10, 12, 10, 24, 10, 7, 10, 12, 12, 12, 11, 10, 11, 12, 11, 11, 12, 10, 10, 11, 13, 12, 13])
wrap_all(ws_mat)
print("matching sheet done")

# ---- Sheet7 归集闭合校验 ----
cls_head = ["校验项目", "明细层", "渠道层", "大促层", "SKU层", "交叉核对层", "最大差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 大促渠道需求归集闭合校验（六级归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 层引用
DET_P = f"{DET}!$P${D_FIRST}:$P${D_LAST}"
DET_M = f"{DET}!$M${D_FIRST}:$M${D_LAST}"
DET_N = f"{DET}!$N${D_FIRST}:$N${D_LAST}"
DET_O = f"{DET}!$O${D_FIRST}:$O${D_LAST}"
DET_A = f"{DET}!$A${D_FIRST}:$A${D_LAST}"
STR_E = f"{STR}!$E${STR_CH_FIRST}:$E${STR_CH_LAST}"
STR_G = f"{STR}!$G${STR_CH_FIRST}:$G${STR_CH_LAST}"
STR_H = f"{STR}!$H${STR_CH_FIRST}:$H${STR_CH_LAST}"
STR_I = f"{STR}!$I${STR_CH_FIRST}:$I${STR_CH_LAST}"
STR_P = f"{STR}!$P${STR_CH_FIRST}:$P${STR_CH_LAST}"
STR_PR_B = f"{STR}!$B${STR_PR_FIRST}:$B${STR_PR_LAST}"
STR_PR_C = f"{STR}!$C${STR_PR_FIRST}:$C${STR_PR_LAST}"
STR_PR_D = f"{STR}!$D${STR_PR_FIRST}:$D${STR_PR_LAST}"
STR_PR_E = f"{STR}!$E${STR_PR_FIRST}:$E${STR_PR_LAST}"
STR_PR_F = f"{STR}!$F${STR_PR_FIRST}:$F${STR_PR_LAST}"
SKU_C = f"{DET}!$C${SKU_BLK_FIRST}:$C${SKU_BLK_LAST}"
SKU_D = f"{DET}!$D${SKU_BLK_FIRST}:$D${SKU_BLK_LAST}"
SKU_E = f"{DET}!$E${SKU_BLK_FIRST}:$E${SKU_BLK_LAST}"
SKU_F = f"{DET}!$F${SKU_BLK_FIRST}:$F${SKU_BLK_LAST}"
SKU_G = f"{DET}!$G${SKU_BLK_FIRST}:$G${SKU_BLK_LAST}"
MAT_H = f"{MAT}!$H${MAT_FIRST}:$H${MAT_LAST}"
MAT_U = f"{MAT}!$U${MAT_FIRST}:$U${MAT_LAST}"
MAT_V = f"{MAT}!$V${MAT_FIRST}:$V${MAT_LAST}"
MAT_W = f"{MAT}!$W${MAT_FIRST}:$W${MAT_LAST}"
MAT_I = f"{MAT}!$I${MAT_FIRST}:$I${MAT_LAST}"
MAT_J = f"{MAT}!$J${MAT_FIRST}:$J${MAT_LAST}"
MAT_K = f"{MAT}!$K${MAT_FIRST}:$K${MAT_LAST}"
MAT_T = f"{MAT}!$T${MAT_FIRST}:$T${MAT_LAST}"
CH_U = f"{MAT}!$E${MAT_SUB['ch'][0]}:$E${MAT_SUB['ch'][1]}"
CH_V = f"{MAT}!$F${MAT_SUB['ch'][0]}:$F${MAT_SUB['ch'][1]}"
CH_W = f"{MAT}!$G${MAT_SUB['ch'][0]}:$G${MAT_SUB['ch'][1]}"
PR_U = f"{MAT}!$E${MAT_SUB['pr'][0]}:$E${MAT_SUB['pr'][1]}"
PR_V = f"{MAT}!$F${MAT_SUB['pr'][0]}:$F${MAT_SUB['pr'][1]}"
PR_W = f"{MAT}!$G${MAT_SUB['pr'][0]}:$G${MAT_SUB['pr'][1]}"
SKU2_U = f"{MAT}!$E${MAT_SUB['sku'][0]}:$E${MAT_SUB['sku'][1]}"
SKU2_V = f"{MAT}!$F${MAT_SUB['sku'][0]}:$F${MAT_SUB['sku'][1]}"
SKU2_W = f"{MAT}!$G${MAT_SUB['sku'][0]}:$G${MAT_SUB['sku'][1]}"

PRE_T = q2(sum(amt(r["pre"], r["sku"]) for r in DEMAND_ROWS))
MAIN_T = q2(sum(amt(r["main"], r["sku"]) for r in DEMAND_ROWS))
POST_T = q2(sum(amt(r["post"], r["sku"]) for r in DEMAND_ROWS))
OPEN_T = q2(sum(q2(D(r["open_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS))
TRANSIT_T = q2(sum(q2(D(r["transit_qty"]) * SK_BY_CODE[r["sku"]][4]) for r in DEMAND_ROWS))
AVAIL_T = q2(OPEN_T + TRANSIT_T)

# (项目, 明细层公式/值, 渠道层, 大促层, SKU层, 交叉层, 各层期望值dict, 是否金额, 有无交叉)
CLS_ROWS = [
    ("需求记录数",
     f"=COUNTA({DET_A})", f"=SUM({STR_P})", f"=SUM({STR_PR_B})", f"=SUM({SKU_C})",
     f"=COUNTA({MAT}!$A${MAT_FIRST}:$A${MAT_LAST})",
     N_DEMAND, False, True),
    ("需求金额合计",
     f"=SUM({DET_P})", f"=SUM({STR_E})", f"=SUM({STR_PR_F})", f"=SUM({SKU_G})",
     f"=SUM({MAT_H})", TOTAL_AMOUNT, True, True),
    ("预热期金额",
     f"=SUM({DET_M})", f"=SUM({STR_G})", f"=SUM({STR_PR_C})", f"=SUM({SKU_D})",
     f"=SUM({PK}!$D${PK_FIRST}:$D${PK_LAST})", PRE_T, True, True),
    ("大促期金额",
     f"=SUM({DET_N})", f"=SUM({STR_H})", f"=SUM({STR_PR_D})", f"=SUM({SKU_E})",
     f"=SUM({PK}!$E${PK_FIRST}:$E${PK_LAST})", MAIN_T, True, True),
    ("返场期金额",
     f"=SUM({DET_O})", f"=SUM({STR_I})", f"=SUM({STR_PR_E})", f"=SUM({SKU_F})",
     f"=SUM({PK}!$F${PK_FIRST}:$F${PK_LAST})", POST_T, True, True),
    ("期初可售金额",
     f"=SUM({MAT_U})", f"=SUM({CH_U})", f"=SUM({PR_U})", f"=SUM({SKU2_U})",
     f"=SUMPRODUCT({MAT_I}*{MAT_T})", OPEN_T, True, True),
    ("在途补货金额",
     f"=SUM({MAT_V})", f"=SUM({CH_V})", f"=SUM({PR_V})", f"=SUM({SKU2_V})",
     f"=SUMPRODUCT({MAT_J}*{MAT_T})", TRANSIT_T, True, True),
    ("可售总量金额",
     f"=SUM({MAT_W})", f"=SUM({CH_W})", f"=SUM({PR_W})", f"=SUM({SKU2_W})",
     f"=SUMPRODUCT({MAT_K}*{MAT_T})", AVAIL_T, True, True),
]
CLS_LAST = 3 + len(CLS_ROWS)
for idx, rowdef in enumerate(CLS_ROWS):
    ri = 4 + idx
    name, f_b, f_c, f_d, f_e, f_f, exp, is_money, has_cross = rowdef
    put(ws_cls, ri, 1, name)
    for col, f in ((2, f_b), (3, f_c), (4, f_d), (5, f_e), (6, f_f)):
        if f == "—":
            put(ws_cls, ri, col, "—")
        else:
            fmt = INT_FMT if not is_money else NUM2_FMT
            put(ws_cls, ri, col, (f, exp), fmt=fmt)
    # 最大差：对有数值层两两取差（B为基准）
    num_cols = [2, 3, 4, 5] + ([6] if has_cross else [])
    diff_terms = ",".join(f"ABS({get_column_letter(c)}{ri}-{get_column_letter(2)}{ri})"
                          for c in num_cols[1:])
    if is_money:
        put(ws_cls, ri, 7, (f"=ROUND(MAX({diff_terms}),2)", Decimal("0")), fmt=NUM2_FMT)
    else:
        put(ws_cls, ri, 7, (f"=MAX({diff_terms})", 0), fmt=INT_FMT)
    put(ws_cls, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws_cls, [16, 14, 14, 14, 14, 16, 10, 8])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 大促需求测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026年618/双11大促渠道需求测算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# 预计算报告用聚合
peak_amt_by_pr = {p: q2(sum(q2(DET_BY_CH_PR[(c, p)]["main_amt"] * peak_coef(c, p))
                          for c in CH_CODES)) for p in PR_CODES}
peak_amt_total = q2(sum(peak_amt_by_pr.values()))
peak_concentrated = sum(1 for ch in CH_CODES for p in PR_CODES
                        if D(peak_coef(ch, p)) >= PEAK_CONCENTRATED)
gift_amt_total = q2(sum(q2(D(GIFT_SET_QTY[(g, p)]) * SK_BY_CODE[g][4])
                         for (g, p) in GIFT_SET_QTY))
comp_total_amt = q2(sum(COMP_TOTAL[k]["total_amt"] for k in COMP_TOTAL))
comp_ind_amt = q2(sum(COMP_TOTAL[k]["ind_amt"] for k in COMP_TOTAL))
gap_count_by_ch = {c: sum(1 for r in DEMAND_ROWS if r["ch"] == c
                          and r["verdict"] in ("未铺货缺口", "严重不足", "浅铺")) for c in CH_CODES}
fgap_count_by_ch = {c: sum(1 for r in DEMAND_ROWS if r["ch"] == c
                           and r["fulfill_verdict"] in ("峰值缺口", "峰值紧张")) for c in CH_CODES}
max_gap_count = max(gap_count_by_ch.values())
max_fgap_count = max(fgap_count_by_ch.values())
worst_gap_chs = [c for c in CH_CODES if gap_count_by_ch[c] == max_gap_count]
worst_fgap_chs = [c for c in CH_CODES if fgap_count_by_ch[c] == max_fgap_count]
worst_gap_label = "、".join(CH_BY_CODE[c][1] for c in worst_gap_chs) + ("（并列）" if len(worst_gap_chs) > 1 else "")
worst_fgap_label = "、".join(CH_BY_CODE[c][1] for c in worst_fgap_chs) + ("（并列）" if len(worst_fgap_chs) > 1 else "")
big_promo = max(PR_CODES, key=lambda p: DET_BY_PR[p]["amount"])

summary_rows = [
    ("核算大促数", (f"=COUNTA({STR}!$A${STR_PR_FIRST}:$A${STR_PR_LAST})", N_PR), "个", "附件01两大促日历"),
    ("核算渠道数", (f"=COUNTA({STR}!$A${STR_CH_FIRST}:$A${STR_CH_LAST})", N_CH), "个", "附件02五渠道定义"),
    ("SKU总数", (f"=COUNTA({DET}!$A${SKU_BLK_FIRST}:$A${SKU_BLK_LAST})", N_SKU), "个",
     "11单品+3节庆组合装"),
    ("需求台账记录数", (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", N_DEMAND), "行",
     "5渠道×14SKU×2大促"),
    ("铺货台账记录数", (f"=COUNTA({MAT}!$A${MAT_FIRST}:$A${MAT_LAST})", N_DEMAND), "行", "与需求台账一一对应"),
    ("全盘需求金额合计", (f"=SUM({DET}!$P${D_FIRST}:$P${D_LAST})", TOTAL_AMOUNT), "元", "数量×标准售价"),
    ("618大促需求金额", (f'=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},"618大促")',
                       DET_BY_PR["P618"]["amount"]), "元", "含预热/大促/返场三阶段"),
    ("双11大促需求金额", (f'=SUMIFS({DET}!$P${D_FIRST}:$P${D_LAST},{DET}!$F${D_FIRST}:$F${D_LAST},"双11大促")',
                        DET_BY_PR["P11"]["amount"]), "元", "含预热/大促/返场三阶段"),
    ("双11需求占比", ("=IF(B9>0,ROUND(B11/MAX(B9,1),6),0)",
                    pct6_ratio(DET_BY_PR["P11"]["amount"], TOTAL_AMOUNT)), "比例", "双11金额÷全盘"),
    ("有需求组合数", (f"=SUMPRODUCT((({DET}!$L${D_FIRST}:$L${D_LAST})>0)*1)",
                    sum(1 for r in DEMAND_ROWS if r["total"] > 0)), "个", "需求量>0的渠道×SKU×大促组合"),
    ("峰值日预测金额合计", (f"=SUM({PK}!$I${PK_FIRST}:$I${PK_LAST})", peak_amt_total), "元",
     "Σ渠道×大促峰值日预测金额"),
    ("峰值集中组合数", (f'=COUNTIF({PK}!$K${PK_FIRST}:$K${PK_LAST},"峰值集中")', peak_concentrated),
     "个", "峰值集中系数>=0.11"),
    ("深铺组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"深铺")',
                  VERDICT_COUNT["深铺"]), "个", "覆盖率>=1.2"),
    ("中铺组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"中铺")',
                  VERDICT_COUNT["中铺"]), "个", "0.8<=覆盖率<1.2"),
    ("浅铺组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"浅铺")',
                  VERDICT_COUNT["浅铺"]), "个", "0.5<=覆盖率<0.8"),
    ("严重不足组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"严重不足")',
                       VERDICT_COUNT["严重不足"]), "个", "0<覆盖率<0.5"),
    ("未铺货缺口组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"未铺货缺口")',
                         VERDICT_COUNT["未铺货缺口"]), "个", "需求>0且可售=0"),
    ("无需求组合数", (f'=COUNTIF({MAT}!$M${MAT_FIRST}:$M${MAT_LAST},"无需求")',
                    VERDICT_COUNT["无需求"]), "个", "需求量=0"),
    ("峰值充足组合数", (f'=COUNTIF({MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值充足")',
                      FVERDICT_COUNT["峰值充足"]), "个", "峰值履约率>=1.2"),
    ("峰值基本满足组合数", (f'=COUNTIF({MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值基本满足")',
                           FVERDICT_COUNT["峰值基本满足"]), "个", "1.0<=履约率<1.2"),
    ("峰值紧张组合数", (f'=COUNTIF({MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值紧张")',
                      FVERDICT_COUNT["峰值紧张"]), "个", "0.8<=履约率<1.0"),
    ("峰值缺口组合数", (f'=COUNTIF({MAT}!$S${MAT_FIRST}:$S${MAT_LAST},"峰值缺口")',
                      FVERDICT_COUNT["峰值缺口"]), "个", "履约率<0.8"),
    ("礼盒套数合计", (f"=SUM({GFT}!$D${GIFT_BLK_FIRST}:$D${GIFT_BLK_LAST if 'GIFT_BLK_LAST' in dir() else 7})",
                    GIFT_TOTAL_SETS), "套", "3礼盒跨渠道套数合计"),
    ("组件总需求金额", (f"=SUM({GFT}!$I${GFT2_FIRST}:$I${GFT2_LAST})", comp_total_amt), "元",
     "含礼盒消耗的组件折算金额"),
    ("闭合校验项数", (f"=COUNTA({CLS}!$A$4:$A${CLS_LAST})", len(CLS_ROWS)), "项",
     "记录数/金额/三阶段/三项库存金额"),
    ("最大归集闭合差", (f"=MAX({CLS}!$G$4:$G${CLS_LAST})", Decimal("0")), "元", "八项指标各层最大差"),
    ("全部闭合", ("=IF(B29=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("恰压线判例数", 5, "项",
     "JD×D-M×双11覆盖率恰=0.800判中铺；TM×W-01×618恰=1.200判深铺；DY×SET-BB×618恰=0.500判浅铺；"
     "PB×F-0×618峰值履约率恰=1.000判基本满足；PB×双11峰值系数恰=0.110判峰值集中"),
]
# 修正礼盒行与闭合行的行号引用（先占位再统一写，避免行号错位）
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if "占比" in row[0] or "闭合差" in row[0]:
                fmt = PCT6_FMT if "占比" in row[0] else NUM2_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                fmt = NUM2_FMT if abs(D(val[1])) >= 1000 else (INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT)
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 大促需求计划报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 2026年618/双11大促渠道需求计划报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)


def mny(x):
    return f"{D(x):,.2f}"


def pct(x):
    return f"{q6(D(x)) * 100:.6f}%"


ch_gap_detail = {c: sum(1 for r in DEMAND_ROWS if r["ch"] == c
                        and r["verdict"] in ("未铺货缺口", "严重不足", "浅铺")) for c in CH_CODES}
ch_fgap_detail = {c: sum(1 for r in DEMAND_ROWS if r["ch"] == c
                         and r["fulfill_verdict"] in ("峰值缺口", "峰值紧张")) for c in CH_CODES}
top_ch = max(CH_CODES, key=lambda c: DET_BY_CH[c]["amount"])
severe_list = [f"{r['ch']}×{r['sku']}×{PR_NAME[r['promo']]}" for r in DEMAND_ROWS
               if r["verdict"] == "严重不足"][:4]
fgap_list = [f"{r['ch']}×{r['sku']}×{PR_NAME[r['promo']]}" for r in DEMAND_ROWS
             if r["fulfill_verdict"] == "峰值缺口"][:4]
inactive_gift_zero_count = sum(
    1 for r in DEMAND_ROWS
    if r["sku"] in GIFT_CODES and r["promo"] not in SK_BY_CODE[r["sku"]][6] and r["total"] == 0)
channel_zero_count = VERDICT_COUNT["无需求"] - inactive_gift_zero_count
assert inactive_gift_zero_count == 10 and channel_zero_count == 3
rep_lines = [
    ("一、核算范围与口径",
     f"本次大促渠道需求专项覆盖2026年618大促（2026-05-25至06-20）与双11大促（2026-10-20至11-19）"
     f"两个大促窗口（618为{PROMO_DAYS['P618']['total']}天、双11为{PROMO_DAYS['P11']['total']}天）、均分预热/大促/返场三阶段；覆盖{N_CH}家渠道"
     f"（天猫旗舰店、京东自营、抖音直播、私域商城、跨境电商）、{N_SKU}个SKU"
     f"（{len(ITEM_CODES)}个单品+{len(GIFT_CODES)}个节庆组合装）、{N_DEMAND}行需求台账。"
     "需求金额=需求量×标准售价（ROUND_HALF_UP 2位）；峰值日预测=大促期需求×渠道×大促峰值集中系数；"
     "铺货覆盖率=(期初可售+在途补货)÷需求合计；峰值履约率=单日最大发货能力÷峰值日需求量。"),
    ("二、总体结论",
     f"两大促全盘需求金额合计{mny(TOTAL_AMOUNT)}元，其中618大促{mny(DET_BY_PR['P618']['amount'])}元、"
     f"双11大促{mny(DET_BY_PR['P11']['amount'])}元，双11占比{pct(DET_BY_PR['P11']['amount'] / TOTAL_AMOUNT)}。"
     f"全盘峰值日预测金额合计{mny(peak_amt_total)}元；"
     f"{peak_concentrated}个渠道×大促组合峰值集中系数≥0.11判峰值集中，"
     "双11整体峰值集中度高于618。"),
    ("三、渠道维度发现",
     f"{CH_BY_CODE[top_ch][1]}需求金额{mny(DET_BY_CH[top_ch]['amount'])}元为渠道第一，"
     f"占全盘{pct(DET_BY_CH[top_ch]['amount'] / TOTAL_AMOUNT)}；"
     f"私域商城与跨境电商合计占比{pct((DET_BY_CH['CH-PB']['amount'] + DET_BY_CH['CH-CB']['amount']) / TOTAL_AMOUNT)}，"
     "为长尾补充渠道。铺货缺口（未铺货/严重不足/浅铺）组合数："
     + "、".join(f"{CH_BY_CODE[c][1]}{ch_gap_detail[c]}个" for c in CH_CODES)
     + f"，缺口最集中渠道为{worst_gap_label}。"),
    ("四、大促维度发现",
     f"双11大促需求金额{mny(DET_BY_PR['P11']['amount'])}元，较618大促"
     f"{mny(DET_BY_PR['P618']['amount'])}元高{pct(DET_BY_PR['P11']['amount'] / DET_BY_PR['P618']['amount'] - 1)}；"
     f"618大促大促期金额占比{pct(DET_BY_PR['P618']['main_amt'] / DET_BY_PR['P618']['amount'])}，"
     f"双11大促大促期金额占比{pct(DET_BY_PR['P11']['main_amt'] / DET_BY_PR['P11']['amount'])}，"
     "双11预热期（含预售）占比更高；峰值日集中度须结合渠道×大促系数单独判断。"),
    ("五、节庆结构发现",
     f"节庆组合装合计售出{GIFT_TOTAL_SETS}套（SET-618×618、SET-11×双11、SET-BB两大促在售），"
     f"按BOM拆分产生组件消耗{COMP_GIFT_QTY_TOTAL}件（箱/提/罐/盒/只/条/个原生单位），"
     f"组件总需求金额{mny(comp_total_amt)}元，其中礼盒消耗折算"
     f"{mny(comp_total_amt - comp_ind_amt)}元、占组件总需求"
     f"{pct((comp_total_amt - comp_ind_amt) / comp_total_amt)}；"
     "纸尿裤M/S码、婴儿湿巾为礼盒消耗最集中的组件，备货测算必须含礼盒内含量。"),
    ("六、铺货匹配与峰值履约发现",
     f"铺货判定分布：深铺{VERDICT_COUNT['深铺']}、中铺{VERDICT_COUNT['中铺']}、"
     f"浅铺{VERDICT_COUNT['浅铺']}、严重不足{VERDICT_COUNT['严重不足']}、"
     f"未铺货缺口{VERDICT_COUNT['未铺货缺口']}、无需求{VERDICT_COUNT['无需求']}个组合；"
     f"峰值履约判定：充足{FVERDICT_COUNT['峰值充足']}、基本满足{FVERDICT_COUNT['峰值基本满足']}、"
     f"紧张{FVERDICT_COUNT['峰值紧张']}、缺口{FVERDICT_COUNT['峰值缺口']}个组合。"
     f"峰值缺口/紧张最集中渠道为{worst_fgap_label}；"
     f"严重不足组合示例：{'、'.join(severe_list)}；"
     f"峰值缺口组合示例：{'、'.join(fgap_list)}。"),
    ("七、归集闭合验证",
     "需求记录数、需求金额合计、预热/大促/返场三阶段金额、期初可售金额、在途补货金额、"
     "可售总量金额八项指标在明细层、渠道层、大促层、SKU层、交叉核对层逐级加总，"
     "最大绝对差0.00元，归集闭合校验全部通过，可作为大促备货与渠道铺货决策的可信底稿。"),
    ("八、恰压线与边界判例",
     "京东自营×纸尿裤M码×双11覆盖率恰=0.800000判中铺；天猫旗舰店×婴儿湿巾×618覆盖率恰=1.200000判深铺；"
     "抖音直播×基础款亲子组合装×618覆盖率恰=0.500000判浅铺；"
     "私域商城×婴儿米粉×618峰值履约率恰=1.000000判峰值基本满足；"
     "私域商城×双11峰值集中系数恰=0.110000判峰值集中。"
     f"节庆组合装在不适用大促共{inactive_gift_zero_count}行需求量=0判无需求，渠道不售组合另{channel_zero_count}行；"
     "需求=0组合铺货判定为无需求不参与分档。"),
    ("九、整改建议",
     f"1. 未铺货缺口{VERDICT_COUNT['未铺货缺口']}个组合（跨境电商×双11暖冬礼盒、私域商城×618亲子夏日礼盒、抖音直播×纸尿裤L码×双11）"
     "优先评估上架可行性，不可上架的需求向天猫/京东分流。\n"
     f"2. 严重不足{VERDICT_COUNT['严重不足']}个组合启动紧急补货与渠道预警，48小时内给出处置方案；浅铺{VERDICT_COUNT['浅铺']}个组合补货至中铺区间。\n"
     f"3. 峰值缺口{FVERDICT_COUNT['峰值缺口']}个组合（履约率<0.8）须跨仓调拨、承运商增援或峰值分流，优先保障纸尿裤与湿巾头部SKU。\n"
     f"4. 礼盒组套排产按组件总需求（含BOM消耗{COMP_GIFT_QTY_TOTAL:,}件）下达，纸尿裤M/S码与湿巾为礼盒核心组件需单独保供。\n"
     "5. 双11峰值集中度高于618，直播渠道（抖音）系数最高，建议双11前两周完成渠道库存前置与客服预案。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十三、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_大促渠道需求核算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["渠道需求明细归集"]
ws_p2 = wb2["分渠道峰值预测"]
ws_g2 = wb2["节庆结构需求拆分"]
ws_s2 = wb2["渠道需求结构分析"]
ws_m2 = wb2["渠道铺货深度匹配"]
ws_c2 = wb2["归集闭合校验"]
ws_u2 = wb2["大促需求测算结论总览"]
ws_dv = wbv["渠道需求明细归集"]
ws_pv = wbv["分渠道峰值预测"]
ws_gv = wbv["节庆结构需求拆分"]
ws_sv = wbv["渠道需求结构分析"]
ws_mv = wbv["渠道铺货深度匹配"]
ws_cv = wbv["归集闭合校验"]
ws_uv = wbv["大促需求测算结论总览"]

errors = []
# 1) 明细行数与金额合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_DEMAND:
    errors.append(f"明细行数 {n_rows} != {N_DEMAND}")
sum_p = sum(D(ws_dv.cell(row=i, column=16).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_p - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"明细合计金额 {sum_p} != {TOTAL_AMOUNT}")
# 2) SKU汇总块合计=明细合计
sku_sum = sum(D(ws_dv.cell(row=i, column=7).value or 0) for i in range(SKU_BLK_FIRST, SKU_BLK_LAST + 1))
if abs(sku_sum - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"SKU层金额 {sku_sum} != {TOTAL_AMOUNT}")
# 3) 渠道层合计=明细合计
str_sum = sum(D(ws_sv.cell(row=i, column=5).value or 0) for i in range(STR_CH_FIRST, STR_CH_LAST + 1))
if abs(str_sum - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"渠道层金额 {str_sum} != {TOTAL_AMOUNT}")
# 4) 大促层合计=明细合计
pr_sum = sum(D(ws_sv.cell(row=i, column=6).value or 0) for i in range(STR_PR_FIRST, STR_PR_LAST + 1))
if abs(pr_sum - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"大促层金额 {pr_sum} != {TOTAL_AMOUNT}")
# 5) 匹配层需求金额合计=明细合计
mat_sum = sum(D(ws_mv.cell(row=i, column=8).value or 0) for i in range(MAT_FIRST, MAT_LAST + 1))
if abs(mat_sum - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append(f"匹配层金额 {mat_sum} != {TOTAL_AMOUNT}")
# 6) 匹配层库存金额合计
mat_open = sum(D(ws_mv.cell(row=i, column=21).value or 0) for i in range(MAT_FIRST, MAT_LAST + 1))
if abs(mat_open - OPEN_T) > Decimal("0.005"):
    errors.append(f"匹配层期初可售金额 {mat_open} != {OPEN_T}")
# 7) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_cv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 8) 总览关键值（B9=全盘金额 B10=618 B11=双11）
for rr, exp in [(9, TOTAL_AMOUNT), (10, DET_BY_PR["P618"]["amount"]),
                (11, DET_BY_PR["P11"]["amount"])]:
    v = ws_uv.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 9) 礼盒套数合计
sets_sum = sum(D(ws_gv.cell(row=i, column=4).value or 0) for i in range(GIFT_BLK_FIRST, 8))
if sets_sum != GIFT_TOTAL_SETS:
    errors.append(f"礼盒套数 {sets_sum} != {GIFT_TOTAL_SETS}")
# 10) 组件总需求抽查：P618 W-01 行
comp_check = None
for i in range(GFT2_FIRST, GFT2_LAST + 1):
    if ws_gv.cell(row=i, column=1).value == "618大促" and ws_gv.cell(row=i, column=2).value == "W-01":
        comp_check = D(ws_gv.cell(row=i, column=8).value)
        break
if comp_check != COMP_TOTAL[("P618", "W-01")]["total_qty"]:
    errors.append(f"P618 W-01组件总需求 {comp_check} != {COMP_TOTAL[('P618','W-01')]['total_qty']}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "scenario": "2026年618/双11大促渠道需求专项（分渠道峰值预测+节庆结构拆分+铺货深度匹配）",
    "channels": N_CH,
    "skus": N_SKU,
    "gift_sets": len(GIFT_CODES),
    "promos": N_PR,
    "demand_rows": N_DEMAND,
    "promo_days": PROMO_DAYS,
    "total_demand_amount": float(TOTAL_AMOUNT),
    "p618_amount": float(DET_BY_PR["P618"]["amount"]),
    "p11_amount": float(DET_BY_PR["P11"]["amount"]),
    "channel_amounts": {c: float(DET_BY_CH[c]["amount"]) for c in CH_CODES},
    "peak_amount_total": float(peak_amt_total),
    "peak_amount_by_promo": {p: float(v) for p, v in peak_amt_by_pr.items()},
    "coverage_verdicts": dict(VERDICT_COUNT),
    "fulfill_verdicts": dict(FVERDICT_COUNT),
    "gift_set_qty": {f"{g}|{p}": v for (g, p), v in GIFT_SET_QTY.items()},
    "gift_total_sets": GIFT_TOTAL_SETS,
    "component_gift_consumption_qty": COMP_GIFT_QTY_TOTAL,
    "component_total_amount": float(comp_total_amt),
    "component_ind_amount": float(comp_ind_amt),
    "component_gift_amount": float(q2(comp_total_amt - comp_ind_amt)),
    "stage_amounts": {
        "pre": float(PRE_T), "main": float(MAIN_T), "post": float(POST_T),
    },
    "demand_positive_count": sum(1 for r in DEMAND_ROWS if r["total"] > 0),
    "coverage_gap_total": mat_gap_total,
    "fulfill_gap_total": mat_fgap_total,
    "coverage_gap_by_channel": gap_count_by_ch,
    "fulfill_gap_by_channel": fgap_count_by_ch,
    "peak_concentrated_count": peak_concentrated,
    "channel_shares": {
        c: float(pct6_ratio(DET_BY_CH[c]["amount"], TOTAL_AMOUNT)) for c in CH_CODES
    },
    "promo_stage_amounts": {
        p: {
            "pre": float(DET_BY_PR[p]["pre_amt"]),
            "main": float(DET_BY_PR[p]["main_amt"]),
            "post": float(DET_BY_PR[p]["post_amt"]),
        } for p in PR_CODES
    },
    "stock_totals": {
        "open_amount": float(OPEN_T),
        "transit_amount": float(TRANSIT_T),
        "avail_amount": float(AVAIL_T),
    },
    "boundary_cases": {
        "coverage_exact_0.8": "CH-JD×D-M×P11",
        "coverage_exact_1.2": "CH-TM×W-01×P618",
        "coverage_exact_0.5": "CH-DY×SET-BB×P618",
        "fulfill_exact_1.0": "CH-PB×F-0×P618",
        "peak_coef_exact_0.11": "CH-PB×P11",
    },
    "attachments": [
        "附件01_大促渠道需求核算任务总账.xlsx",
        "附件02_渠道需求预测与节庆结构规范.xlsx",
        "附件03_分渠道分SKU大促需求明细台账.xlsx",
        "附件04_渠道SKU铺货与库存台账.xlsx",
        "附件05_渠道铺货深度匹配与异常判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_大促渠道需求核算底稿.xlsx",
    "assertions": {
        "demand_rows_eq_140": N_DEMAND == 140,
        "channels_eq_5": N_CH == 5,
        "skus_eq_14": N_SKU == 14,
        "gift_sets_eq_3": len(GIFT_CODES) == 3,
        "promos_eq_2": N_PR == 2,
        "stage_split_closed": all(
            r["pre"] + r["main"] + r["post"] == r["total"] for r in DEMAND_ROWS),
        "detail_amount_eq_total": abs(sum_p - TOTAL_AMOUNT) <= Decimal("0.005"),
        "sku_layer_amount_eq_total": abs(sku_sum - TOTAL_AMOUNT) <= Decimal("0.005"),
        "channel_layer_amount_eq_total": abs(str_sum - TOTAL_AMOUNT) <= Decimal("0.005"),
        "promo_layer_amount_eq_total": abs(pr_sum - TOTAL_AMOUNT) <= Decimal("0.005"),
        "match_layer_amount_eq_total": abs(mat_sum - TOTAL_AMOUNT) <= Decimal("0.005"),
        "match_open_amount_eq_total": abs(mat_open - OPEN_T) <= Decimal("0.005"),
        "closure_all_zero": all(abs(D(ws_cv.cell(row=i, column=7).value or 0)) <= Decimal("0.005")
                                for i in range(4, CLS_LAST + 1)),
        "boundary_cov_08_mid": next(r for r in DEMAND_ROWS
                                    if (r["ch"], r["sku"], r["promo"]) == ("CH-JD", "D-M", "P11")
                                    )["verdict"] == "中铺",
        "boundary_cov_12_deep": next(r for r in DEMAND_ROWS
                                     if (r["ch"], r["sku"], r["promo"]) == ("CH-TM", "W-01", "P618")
                                     )["verdict"] == "深铺",
        "boundary_cov_05_shallow": next(r for r in DEMAND_ROWS
                                        if (r["ch"], r["sku"], r["promo"]) == ("CH-DY", "SET-BB", "P618")
                                        )["verdict"] == "浅铺",
        "boundary_fulfill_10": fb["fulfill_verdict"] == "峰值基本满足",
        "stock_zero_cases_exist": VERDICT_COUNT["未铺货缺口"] == 3,
        "severe_cases_exist": VERDICT_COUNT["严重不足"] > 0,
        "zero_demand_rows_exist": VERDICT_COUNT["无需求"] == 13,
        "coverage_verdict_count_closed": sum(VERDICT_COUNT.values()) == N_DEMAND,
        "fulfill_verdict_count_closed": sum(FVERDICT_COUNT.values()) == N_DEMAND,
        "demand_positive_zero_count_closed": (
            sum(1 for r in DEMAND_ROWS if r["total"] > 0) + VERDICT_COUNT["无需求"] == N_DEMAND),
        "p11_gt_p618": DET_BY_PR["P11"]["amount"] > DET_BY_PR["P618"]["amount"],
        "component_closure": all(
            COMP_TOTAL[(p, c)]["total_qty"] == COMP_TOTAL[(p, c)]["ind_qty"] + COMP_TOTAL[(p, c)]["gift_qty"]
            for p in PR_CODES for c in ITEM_CODES),
        "gift_bom_qty_closed": all(
            sum(COMP_TOTAL[(p, c)]["gift_qty"] for c in ITEM_CODES)
            == sum(GIFT_SET_QTY[(g, p)] * sum(BOM[g].values()) for g in GIFT_BY_PROMO[p])
            for p in PR_CODES),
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
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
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

# ============================================================
# 十五、spec.json 生成（P2 meta_hit=false）
# ============================================================
def qtyfmt(x):
    return f"{int(x):,}"


def money(x):
    return mny(x)


def ratio_pct(x):
    return pct(x)


promo_window = (
    f"618大促{PROMO_DAYS['P618']['total']}天"
    f"（预热{PROMO_DAYS['P618']['pre']}天+大促{PROMO_DAYS['P618']['main']}天+返场{PROMO_DAYS['P618']['post']}天）、"
    f"双11大促{PROMO_DAYS['P11']['total']}天"
    f"（预热{PROMO_DAYS['P11']['pre']}天+大促{PROMO_DAYS['P11']['main']}天+返场{PROMO_DAYS['P11']['post']}天）"
)
channel_conclusion = "；".join(
    f"{CH_BY_CODE[c][1]}{money(DET_BY_CH[c]['amount'])}元、占比{ratio_pct(DET_BY_CH[c]['amount'] / TOTAL_AMOUNT)}"
    for c in CH_CODES
)
coverage_dist = "、".join(
    f"{k}{VERDICT_COUNT[k]}个" for k in ["深铺", "中铺", "浅铺", "严重不足", "未铺货缺口", "无需求"]
)
fulfill_dist = "、".join(
    f"{'「—」' if k == '—' else k}{FVERDICT_COUNT[k]}个"
    for k in ["峰值充足", "峰值基本满足", "峰值紧张", "峰值缺口", "—"]
)
gift_detail = "、".join(
    f"{g}×{PR_NAME[p]}{qtyfmt(GIFT_SET_QTY[(g, p)])}套"
    for p in PR_CODES for g in GIFT_BY_PROMO[p]
)
peak_by_promo_desc = "、".join(
    f"{PR_NAME[p]}{money(peak_amt_by_pr[p])}元" for p in PR_CODES
)

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）销售与运营计划部的资深渠道需求计划专家。公司已完成2026年618大促与双11大促的分渠道需求、节庆组合装、铺货库存与履约能力资料归集，需要在{PLAN_DATE.isoformat()}核算基准日完成大促渠道需求专项核算，并出具结构化Excel测算底稿。请仅依据附件01-05独立完成核算，不要使用外部资料。

必须完成的工作：
1. 建立{N_CH}渠道×{N_SKU}个SKU（{len(ITEM_CODES)}个单品+{len(GIFT_CODES)}个节庆组合装）×{N_PR}个大促×3阶段的核算口径，覆盖{promo_window}；需求明细共{N_DEMAND}行，合计需求量=预热期+大促期+返场期，需求金额=需求量×标准售价（Decimal+ROUND_HALF_UP保留2位）。
2. 按渠道×大促执行需求峰值预测：SKU级峰值日需求量=ROUND(该SKU大促期需求量×峰值集中系数,0)，渠道级峰值日预测金额=该渠道大促期金额×峰值集中系数；峰值集中系数≥0.11判峰值集中，必须覆盖恰=0.11的边界判例。
3. 做节庆结构需求拆分：识别618亲子夏日礼盒、双11暖冬囤货礼盒、基础款亲子组合装的适用大促与跨渠道套数需求，按附件02 BOM把礼盒套数拆成组件消耗量；组件总需求量=独立需求量+礼盒消耗量，组件消耗数量必须按大促闭合。
4. 做渠道铺货深度匹配：铺货覆盖率=（期初可售库存+大促期在途补货）÷需求合计；需求=0判无需求，需求>0且可售=0判未铺货缺口，≥1.2深铺、≥0.8且<1.2中铺、≥0.5且<0.8浅铺、>0且<0.5严重不足；恰压线按阈值规则判定。
5. 做峰值履约能力判定：峰值履约率=单日最大发货能力÷峰值日需求量，≥1.2峰值充足、≥1.0且<1.2峰值基本满足、≥0.8且<1.0峰值紧张、<0.8峰值缺口；峰值日需求量=0列「—」，不得除零。
6. 做渠道需求结构分析：输出渠道金额、渠道占比、618/双11拆分、预热/大促/返场阶段金额与占比、有需求组合数、铺货缺口组合数、峰值缺口组合数，并与明细层勾稽。
7. 做六级归集闭合校验：需求记录数、需求金额合计、预热期金额、大促期金额、返场期金额、期初可售金额、在途补货金额、可售总量金额八项指标在明细层、渠道层、大促层、SKU层、交叉核对层逐级加总；计数必须差=0，金额最大绝对差必须=0.00元。
8. 覆盖边界判例：京东自营×纸尿裤M码×双11覆盖率恰=0.800000判中铺；天猫旗舰店×婴儿湿巾×618覆盖率恰=1.200000判深铺；抖音直播×基础款亲子组合装×618覆盖率恰=0.500000判浅铺；私域商城×婴儿米粉×618峰值履约率恰=1.000000判峰值基本满足；私域商城×双11峰值集中系数恰=0.110000判峰值集中；需求=0与未铺货缺口不得混判。
9. 输出一份Excel核算底稿，至少包含大促需求测算结论总览、渠道需求明细归集、分渠道峰值预测、节庆结构需求拆分、渠道需求结构分析、渠道铺货深度匹配、归集闭合校验、大促需求计划报告与建议8张工作表。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{N_DEMAND}行明细计数闭合，全盘需求金额合计={money(TOTAL_AMOUNT)}元；金额勾稽差=0.00元，比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐条需求、峰值预测、节庆拆分、铺货判定、闭合差异使用真实Excel公式，并保留可回读的计算结果。本题是大促渠道需求专项，不得退化为同波常态月度渠道需求汇总口径。"""

attach_list = "；".join([
    "附件01_大促渠道需求核算任务总账.xlsx",
    "附件02_渠道需求预测与节庆结构规范.xlsx",
    "附件03_分渠道分SKU大促需求明细台账.xlsx",
    "附件04_渠道SKU铺货与库存台账.xlsx",
    "附件05_渠道铺货深度匹配与异常判定规范.xlsx",
])
long_attach1 = (
    f"5份附件分别承载{N_CH}渠道×{N_SKU}SKU×{N_PR}大促的核算任务与日历、渠道峰值集中系数和节庆组合装BOM、"
    f"{N_DEMAND}行分渠道分SKU大促需求明细、{N_DEMAND}行铺货库存与单日发货能力台账、铺货深度/峰值履约/归集闭合判定规范。"
    "大促需求专项必须跨附件关联需求明细、峰值系数、礼盒BOM、库存履约事实和判定阈值，缺少任一附件都无法唯一复算峰值预测、组件拆分、铺货深度或闭合校验，因此必须作为长附件提供。"
)
steps = [
    f"读取附件01任务总账与大促日历、附件02渠道定义/峰值集中系数/礼盒BOM、附件05判定与归集规范，锁定{N_CH}渠道、{N_SKU}个SKU、{N_PR}个大促、{N_DEMAND}行明细的核算边界。",
    "读取附件03需求明细台账，逐行核验渠道、SKU、大促、预热/大促/返场三阶段需求量与合计需求量，按标准售价复算三阶段金额与合计金额。",
    "按渠道×大促汇总预热/大促/返场与合计金额，套用渠道×大促峰值集中系数计算峰值日预测金额、峰值日占比，并按0.11阈值识别峰值集中组合。",
    "按礼盒SKU与大促汇总套数需求，依据BOM逐组件计算独立需求量、礼盒消耗量、组件总需求量与组件金额，校验组件消耗数量按大促闭合。",
    "读取附件04铺货库存与单日发货能力，逐组合计算可售总量、覆盖率、铺货判定、峰值日需求量、峰值履约率与峰值判定。",
    "形成渠道需求结构分析，输出渠道金额与占比、618/双11拆分、阶段结构、有需求组合数、铺货缺口组合数、峰值缺口组合数，并覆盖恰压线边界判例。",
    "完成八项指标在明细层、渠道层、大促层、SKU层、交叉核对层的闭合校验，形成8表结构化Excel底稿并写入公式缓存值与计划建议。",
]
golden = f"""《{ENTITY}_大促渠道需求核算底稿》目标结论

一、总体结论
本次大促渠道需求专项覆盖2026年618大促（2026-05-25至2026-06-20，{PROMO_DAYS['P618']['total']}天）与双11大促（2026-10-20至2026-11-19，{PROMO_DAYS['P11']['total']}天），覆盖{N_CH}家渠道、{N_SKU}个SKU（{len(ITEM_CODES)}个单品+{len(GIFT_CODES)}个节庆组合装）、{N_DEMAND}行需求明细。全盘需求金额合计{money(TOTAL_AMOUNT)}元，其中618大促{money(DET_BY_PR['P618']['amount'])}元、双11大促{money(DET_BY_PR['P11']['amount'])}元，双11占比{ratio_pct(DET_BY_PR['P11']['amount'] / TOTAL_AMOUNT)}，双11较618高{ratio_pct(DET_BY_PR['P11']['amount'] / DET_BY_PR['P618']['amount'] - 1)}。

二、渠道需求结构结论
{channel_conclusion}。{CH_BY_CODE[top_ch][1]}为第一大需求渠道；私域商城与跨境电商合计占比{ratio_pct((DET_BY_CH['CH-PB']['amount'] + DET_BY_CH['CH-CB']['amount']) / TOTAL_AMOUNT)}，属于长尾补充渠道。全盘有需求组合{sum(1 for r in DEMAND_ROWS if r['total'] > 0)}个、无需求组合{VERDICT_COUNT['无需求']}个。

三、分渠道峰值预测结论
全盘峰值日预测金额合计{money(peak_amt_total)}元，其中{peak_by_promo_desc}。峰值集中系数≥0.11的渠道×大促组合共{peak_concentrated}个，双11峰值集中度整体高于618；私域商城×双11系数恰=0.110000，按≥阈值规则判峰值集中。

四、节庆结构拆分结论
节庆组合装套数需求合计{qtyfmt(GIFT_TOTAL_SETS)}套，明细为{gift_detail}。按BOM拆分产生组件消耗{qtyfmt(COMP_GIFT_QTY_TOTAL)}件（组件原生单位），组件总需求金额{money(comp_total_amt)}元，其中独立需求折算{money(comp_ind_amt)}元、礼盒消耗折算{money(q2(comp_total_amt - comp_ind_amt))}元。组件总需求量=独立需求量+礼盒消耗量，两个大促的组件消耗数量均与Σ（礼盒套数×BOM每套含量）闭合。

五、铺货深度与峰值履约结论
铺货判定分布为{coverage_dist}；峰值履约判定分布为{fulfill_dist}。铺货缺口（未铺货缺口+严重不足+浅铺）共{mat_gap_total}个组合，峰值缺口/紧张共{mat_fgap_total}个组合。铺货缺口最集中渠道为{worst_gap_label}，峰值缺口/紧张最集中渠道为{worst_fgap_label}。

六、边界判例结论
京东自营×纸尿裤M码×双11覆盖率恰=0.800000判中铺；天猫旗舰店×婴儿湿巾×618覆盖率恰=1.200000判深铺；抖音直播×基础款亲子组合装×618覆盖率恰=0.500000判浅铺；私域商城×婴儿米粉×618峰值履约率恰=1.000000判峰值基本满足；私域商城×双11峰值集中系数恰=0.110000判峰值集中。需求=0组合判无需求，需求>0且可售=0组合判未铺货缺口，二者不得混判。

七、归集闭合校验结论
需求记录数{N_DEMAND}、需求金额{money(TOTAL_AMOUNT)}元、预热期金额{money(PRE_T)}元、大促期金额{money(MAIN_T)}元、返场期金额{money(POST_T)}元、期初可售金额{money(OPEN_T)}元、在途补货金额{money(TRANSIT_T)}元、可售总量金额{money(AVAIL_T)}元八项指标，在明细层、渠道层、大促层、SKU层、交叉核对层逐级加总，最大绝对差0.00元，全部判定闭合。

八、交付物与使用建议
交付物为8表结构化Excel底稿，公式单元格{qtyfmt(formula_nodes)}个，OOXML缓存回读零误差，语义复核零误差。建议优先处置未铺货缺口与严重不足组合，礼盒组套排产按组件总需求下达，双11前完成峰值履约能力前置校验。本结论是618/双11大促渠道需求专项，不与同波常态月度渠道需求汇总题混用口径。"""

rubrics = []
rubrics.append([
    "大促专项范围与明细台账完整性",
    f"正确识别本专项覆盖2026年618大促与双11大促两个窗口、{N_CH}个渠道、{N_SKU}个SKU（{len(ITEM_CODES)}个单品+{len(GIFT_CODES)}个节庆组合装）、{N_PR}个大促、{N_DEMAND}行需求明细；逐行使用渠道、SKU、大促、预热/大促/返场三阶段需求量与合计需求量建立索引，无遗漏、无重复、无串项。",
    "大促专项的首要控制点是窗口边界、渠道×SKU×大促组合完整性和三阶段口径一致；明细池错误会导致峰值、拆分、铺货与闭合校验全部失真。",
    "附件01「核算任务」「大促日历」；附件03「需求明细台账」；交付物「渠道需求明细归集」A-R列。",
    f"记录总数{N_DEMAND}={N_CH}×{N_SKU}×{N_PR}；渠道数{N_CH}、SKU数{N_SKU}、大促数{N_PR}；索引误差为0。",
    "SKU可跨箱/提/罐/盒/只/支/条/个/套等原生单位存在，数量不跨SKU直接加总；金额可按标准售价折算后加总。",
    "漏掉任一大促窗口、把14个SKU误作11个单品、把三阶段拆成两阶段、只汇总不列明细、把本专项误当常态月度汇总。",
])
rubrics.append([
    "需求金额口径与三阶段拆分闭合",
    f"正确执行需求金额=需求量×标准售价（Decimal+ROUND_HALF_UP保留2位）；逐行核验合计需求量=预热期+大促期+返场期，三阶段金额合计与合计金额勾稽；全盘需求金额{money(TOTAL_AMOUNT)}元，预热{money(PRE_T)}元、大促{money(MAIN_T)}元、返场{money(POST_T)}元。",
    "金额口径与阶段拆分是后续峰值预测、结构分析和闭合校验的共同分子；任一行拆分不闭合都会造成多层差异。",
    "附件02「计价与数量口径」；附件03「需求明细台账」I-M列；交付物「渠道需求明细归集」I-R列。",
    f"三阶段金额合计{money(PRE_T + MAIN_T + POST_T)}元=全盘{money(TOTAL_AMOUNT)}元；单行阶段数量差=0；金额最大差0.00元。",
    "金额可用2位小数或千分位格式表述但必须一致；原生数量单位可不换算，标准售价必须取附件03登记口径。",
    "把大促期金额当全周期金额、阶段拆分四舍五入后不回拨差异、金额不用Decimal导致尾差、把礼盒套数与组件件数混加。",
])
rubrics.append([
    "分渠道需求峰值预测",
    f"按{N_CH}渠道×{N_PR}大促输出预热/大促/返场/合计金额、峰值集中系数、峰值日预测金额、峰值日占比与峰值判定；全盘峰值日预测金额{money(peak_amt_total)}元，{peak_by_promo_desc}，峰值集中组合{peak_concentrated}个。",
    "峰值预测把大促期需求转化为峰值日履约压力，是大促备货、仓配能力和客服预案的直接输入；系数渠道与大促两个维度都不能串用。",
    "附件02「峰值集中系数」；交付物「分渠道峰值预测」与「大促需求测算结论总览」。",
    f"渠道×大促格数{N_CH * N_PR}；峰值日预测金额合计{money(peak_amt_total)}元；系数保留6位小数；峰值集中阈值0.11。",
    "渠道级峰值金额可用大促期金额×系数计算，SKU级峰值日需求量用ROUND(大促期需求量×系数,0)；两种颗粒度不得混用。",
    "把618系数用于双11、用全周期金额乘系数、漏掉峰值日占比、把恰=0.11判为非集中、只做全盘不做分渠道。",
])
rubrics.append([
    "节庆组合装需求拆分与BOM闭合",
    f"正确识别3个节庆组合装及适用大促，按渠道汇总套数需求：{gift_detail}，礼盒套数合计{qtyfmt(GIFT_TOTAL_SETS)}套；按附件02 BOM拆分组件消耗{qtyfmt(COMP_GIFT_QTY_TOTAL)}件，组件总需求金额{money(comp_total_amt)}元，其中礼盒消耗折算{money(q2(comp_total_amt - comp_ind_amt))}元。",
    "节庆结构是大促专项区别于常态汇总的核心；礼盒若只按套销售、不拆组件，会低估纸尿裤、湿巾等组件备货需求。",
    "附件02「节庆组合装BOM」；附件03「需求明细台账」节庆组合装行；交付物「节庆结构需求拆分」。",
    f"礼盒套数{qtyfmt(GIFT_TOTAL_SETS)}；组件消耗{qtyfmt(COMP_GIFT_QTY_TOTAL)}；组件总需求=独立需求+礼盒消耗；两个大促BOM数量闭合差=0。",
    "SET-618仅618在售、SET-11仅双11在售、SET-BB两大促在售；礼盒金额与组件折算金额允许不等，因为礼盒售价不是组件价简单加总。",
    "把不适用大促的礼盒也计入需求、漏拆BOM组件、把礼盒套数当组件件数、把礼盒售价与组件成本强行勾稽、组件消耗不按大促分组。",
])
rubrics.append([
    "渠道铺货深度匹配判定",
    f"逐{N_DEMAND}个组合计算可售总量=期初可售+在途补货、覆盖率=可售总量÷需求合计并判定：{coverage_dist}；需求=0判无需求，需求>0且可售=0判未铺货缺口。",
    "铺货深度匹配检验渠道货源是否覆盖大促需求；覆盖率分母、库存口径和无需求/未铺货缺口区分错误会直接影响补货对象。",
    "附件04「铺货库存明细」；附件05「铺货判定阈值」；交付物「渠道铺货深度匹配」A-M列。",
    f"覆盖率保留6位小数；深铺{VERDICT_COUNT['深铺']}、中铺{VERDICT_COUNT['中铺']}、浅铺{VERDICT_COUNT['浅铺']}、严重不足{VERDICT_COUNT['严重不足']}、未铺货缺口{VERDICT_COUNT['未铺货缺口']}、无需求{VERDICT_COUNT['无需求']}个；合计{N_DEMAND}个。",
    "覆盖率恰=1.200000判深铺、恰=0.800000判中铺、恰=0.500000判浅铺；需求=0即使存在清仓库存也判无需求。",
    "用期初库存而漏在途补货、把需求=0判未铺货缺口、把可售=0判严重不足、阈值恰压线判错、判定计数合计不为140。",
])
rubrics.append([
    "峰值履约能力判定",
    f"逐组合计算峰值日需求量=ROUND(大促期需求量×峰值集中系数,0)、峰值履约率=单日最大发货能力÷峰值日需求量并判定：{fulfill_dist}；峰值缺口/紧张组合共{mat_fgap_total}个。",
    "峰值履约判定识别峰值日发货能力是否能承接需求爆发，与铺货覆盖率相互独立；有库存不等于峰值日能发完。",
    "附件04「单日最大发货能力」；附件05「峰值履约阈值」；交付物「渠道铺货深度匹配」N-S列。",
    f"峰值履约率保留6位小数；峰值充足{FVERDICT_COUNT['峰值充足']}、基本满足{FVERDICT_COUNT['峰值基本满足']}、紧张{FVERDICT_COUNT['峰值紧张']}、缺口{FVERDICT_COUNT['峰值缺口']}、「—」{FVERDICT_COUNT['—']}个；合计{N_DEMAND}个。",
    "峰值日需求量=0或无履约能力时列「—」且不得除零；恰=1.000000判峰值基本满足，恰=0.800000判峰值紧张。",
    "用合计需求量代替大促期需求量、漏乘峰值集中系数、能力/需求倒置、除零报错、把峰值履约与覆盖率合并成一个判定。",
])
rubrics.append([
    "六级归集闭合校验与金额勾稽",
    f"对需求记录数、需求金额合计、预热期金额、大促期金额、返场期金额、期初可售金额、在途补货金额、可售总量金额八项指标，在明细层、渠道层、大促层、SKU层、交叉核对层逐级加总并判定闭合；需求金额各层均为{money(TOTAL_AMOUNT)}元，库存可售总量金额各层均为{money(AVAIL_T)}元，最大绝对差0.00元。",
    "闭合校验是大促需求底稿可信度的最终闸门；任一层级差异非零说明明细漏记、重复、口径串层或公式引用错位。",
    "附件05「归集层级」「闭合校验口径」；交付物「归集闭合校验」表。",
    f"八项指标全部闭合；记录数{N_DEMAND}精确相等；金额最大绝对差0.00元；期初{money(OPEN_T)}元+在途{money(TRANSIT_T)}元=可售{money(AVAIL_T)}元。",
    "三阶段金额的交叉核对层取渠道×大促峰值预测层；明细/渠道/大促/SKU/交叉核对五层必须闭合，金额容差经ROUND_HALF_UP后必须为0.00元。",
    "只校验需求金额一项、用近似相等放过尾差、缺少SKU层或交叉层、库存金额不按数量×标准售价折算、发现差异仍判闭合。",
])
rubrics.append([
    "恰压线与边界判例处理",
    "完整覆盖五类边界判例：京东自营×纸尿裤M码×双11覆盖率恰=0.800000判中铺；天猫旗舰店×婴儿湿巾×618覆盖率恰=1.200000判深铺；抖音直播×基础款亲子组合装×618覆盖率恰=0.500000判浅铺；私域商城×婴儿米粉×618峰值履约率恰=1.000000判峰值基本满足；私域商城×双11峰值集中系数恰=0.110000判峰值集中；同时区分需求=0、未铺货缺口和峰值日需求量=0。",
    "边界判例检验阈值纪律、零值安全和对象分类是否稳定；大促峰值场景下边界误判会直接改变补货与履约处置优先级。",
    "附件05「铺货判定阈值」「峰值履约阈值」；交付物「渠道铺货深度匹配」「分渠道峰值预测」「大促需求测算结论总览」。",
    f"5个恰压线判例全部命中；无需求{VERDICT_COUNT['无需求']}个、未铺货缺口{VERDICT_COUNT['未铺货缺口']}个、「—」履约{FVERDICT_COUNT['—']}个；边界判定错误数=0。",
    "恰压线按附件05显式阈值规则处理；零值可列「—」或空值但不得产生错误值；边界案例可用编码或全称表述。",
    "把0.800000排除在中铺外、把1.000000判峰值充足、把0.110000判峰值平缓、把无需求和未铺货缺口混同、遗漏任一指定判例。",
])
rubrics.append([
    "交付物结构、真实公式与可复算性",
    f"交付物为单一xlsx，包含大促需求测算结论总览、渠道需求明细归集、分渠道峰值预测、节庆结构需求拆分、渠道需求结构分析、渠道铺货深度匹配、归集闭合校验、大促需求计划报告与建议8张工作表；关键汇总、逐条需求、峰值预测、BOM拆分、铺货/履约判定和闭合差异使用真实Excel公式并保留可回读缓存值，公式单元格{qtyfmt(formula_nodes)}个。",
    "交付物是核算留痕与复算入口；硬编码结果无法审计，公式+缓存才能支撑逐格复核和后续领题验证。",
    f"交付物「{ENTITY}_大促渠道需求核算底稿.xlsx」全部8表；tmp/stats.json「formula_verification」。",
    f"8张工作表齐全；公式单元格{qtyfmt(formula_nodes)}个且缓存回读零误差；语义复核零误差；金额2位小数、比例6位小数。",
    "工作表顺序可调整但8个主题必须齐全；SUM/SUMIFS/COUNTIFS/IF/ROUND等等价公式可替代；缓存值必须等于公式真实计算结果。",
    "只输出文字结论无工作簿、关键数字硬编码无公式、公式无缓存值、公式引用错列错行、缺少闭合校验或报告建议表。",
])
rubrics.append([
    "大促计划建议与专项场景区隔（加分项）",
    f"在核算结论基础上给出可执行建议：优先处置{VERDICT_COUNT['未铺货缺口']}个未铺货缺口与{VERDICT_COUNT['严重不足']}个严重不足组合，浅铺{VERDICT_COUNT['浅铺']}个组合补货至中铺区间；对{FVERDICT_COUNT['峰值缺口']}个峰值缺口组合做跨仓调拨/承运增援/峰值分流；礼盒组套按组件总需求下达；双11峰值集中度高于618需提前前置库存与客服预案；明确本题是618/双11大促渠道需求专项，与同波常态月度渠道需求汇总题在周期、峰值预测、节庆拆分、铺货匹配口径上区隔。",
    "加分项考察能否把核算结果转化为S&OP动作，并能否识别同s3双题的场景边界；只有数字没有处置路径，或把大促专项写成常态汇总，都不完整。",
    "交付物「大促需求计划报告与建议」；附件05「异常判定与处置」；wave_76 T3/T4场景区隔说明。",
    f"建议覆盖铺货缺口{mat_gap_total}个、峰值缺口/紧张{mat_fgap_total}个、礼盒组件{qtyfmt(COMP_GIFT_QTY_TOTAL)}件消耗；不得虚构附件外数据；场景区隔至少指出周期/峰值/礼盒/铺货四项差异。",
    "建议可侧重最严重渠道或头部SKU，但必须有数据支撑；整改时限与资源动作可合理设定；不得改变已判定阈值。",
    "建议与判定结果脱节、只写泛泛优化、编造附件外原因、把本题写成常态月度汇总、用建议反向修改阈值或结果。",
])
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": "销售与运营计划工作流",
    "s3": "汇总渠道需求计划",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴零售电商销售与运营计划、渠道需求管理与S&OP经验，主导过618/双11大促分渠道需求峰值预测、节庆礼盒/组合装BOM拆分、渠道铺货深度匹配、峰值履约能力评估与归集闭合校验；熟悉天猫/京东/抖音/私域/跨境渠道大促需求特征、恰压线分级判定和Excel实算底稿，能够把大促渠道需求专项转化为可审计的核算工作底稿。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": "棉朵BloomBaby_大促渠道需求核算底稿.xlsx",
    "long_attach2": f"理想回复附件是完整Excel大促渠道需求核算底稿，内含{N_DEMAND}行需求明细的记录级勾稽、分渠道峰值预测、节庆组合装BOM拆分、渠道结构分析、铺货深度与峰值履约双判定、八项指标多层闭合校验和恰压线判例，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐条证据链、SUMIFS/COUNTIFS复核、BOM拆分和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "渠道需求计划与销售运营专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written; rubrics:", len(rubrics), "x", len(rubrics[0]))
print("ALL DONE")
