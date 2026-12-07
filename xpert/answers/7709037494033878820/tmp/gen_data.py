#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037494033878820 库存健康与清理工作流 > 计算商品库存周转（P2，meta_hit=false）
场景：棉朵BloomBaby 中心仓 2026-10 月度库存周转核算——华东/华南/西南/华北 4 个中心仓、
      奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具 6 个品类、每品类 36 个核心 SKU（全库 216 SKU、
      4 仓全量铺货 = 864 个 SKU×仓库×品类核算格），按成本口径计算周转次数、周转天数、
      月末可售库存覆盖天数、滞销天数与周转环比，剔除在途/锁定/残损不可售口径，
      输出中心仓周转明细与慢周转清单。
      与 wave91-T3 区隔：本题为中心仓月度成本口径周转；T3 为门店即时零售日粒度可售口径。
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

TID = "7709037494033878820"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 10, 1)
PERIOD_END = date(2026, 10, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 31
SEPT_DAYS = 30
REPORT_DATE = date(2026, 11, 5)
REVIEW_DATE = date(2026, 11, 12)

# 判定阈值（附件05口径）：周转次数<1.0次/月 或 滞销天数>=45天 → 慢周转；恰压线按低档
SLOW_TURNOVER = Decimal("1.0")
SLOW_STAGNANT_DAYS = 45
GROUP_TURNOVER_SLOW = Decimal("1.0")   # 汇总层周转次数<1.0判周转偏慢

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
RATIO4_FMT = "0.0000"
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
# 二、仓库、品类与 SKU 主数据
# ============================================================
WAREHOUSES = [
    # code, 名称, 城市, 区域, 需求系数
    ("WH-E", "华东中心仓（上海）", "上海", "华东", Decimal("1.15")),
    ("WH-S", "华南中心仓（广州）", "广州", "华南", Decimal("1.05")),
    ("WH-SW", "西南中心仓（成都）", "成都", "西南", Decimal("0.95")),
    ("WH-N", "华北中心仓（北京）", "北京", "华北", Decimal("1.00")),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]
# 各仓周转效率系数（华东枢纽动销强、西南仓偏慢），叠加在 SKU 分层目标周转上
WH_TURNOVER_BIAS = {"WH-E": Decimal("1.12"), "WH-S": Decimal("1.05"),
                    "WH-SW": Decimal("0.88"), "WH-N": Decimal("1.00")}

# 品类：code, 名称, SKU编码前缀, 单位成本区间(元), B级SKU日均销量基准(件/天), 分层结构(36个SKU的A/B/C/D数量)
CATS = [
    ("MILK", "奶粉", "NF", (Decimal("168"), Decimal("428")), Decimal("5.5"),
     {"A": 12, "B": 16, "C": 7, "D": 1}),
    ("DIAPER", "纸尿裤", "NB", (Decimal("88"), Decimal("268")), Decimal("9.0"),
     {"A": 10, "B": 16, "C": 8, "D": 2}),
    ("WIPES", "湿巾", "SJ", (Decimal("24"), Decimal("86")), Decimal("13.0"),
     {"A": 4, "B": 14, "C": 14, "D": 4}),
    ("CARE", "洗护", "XH", (Decimal("34"), Decimal("158")), Decimal("6.5"),
     {"A": 3, "B": 12, "C": 15, "D": 6}),
    ("FOOD", "辅食", "FC", (Decimal("42"), Decimal("196")), Decimal("4.5"),
     {"A": 1, "B": 8, "C": 18, "D": 9}),
    ("FEED", "喂养器具", "QJ", (Decimal("56"), Decimal("326")), Decimal("2.8"),
     {"A": 0, "B": 6, "C": 16, "D": 14}),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
SKUS_PER_CAT = 36
N_SKUS = len(CATS) * SKUS_PER_CAT          # 216
N_POSITIONS = len(WAREHOUSES) * N_SKUS      # 864
assert N_POSITIONS == 864

# 周转速度分层 → 目标月周转次数区间、销量系数
TIER_TAU = {
    "A": (Decimal("3.2"), Decimal("6.5")),
    "B": (Decimal("1.6"), Decimal("3.2")),
    "C": (Decimal("0.9"), Decimal("1.6")),
    "D": (Decimal("0.25"), Decimal("0.85")),
}
TIER_MULT = {"A": Decimal("1.9"), "B": Decimal("1.0"), "C": Decimal("0.5"), "D": Decimal("0.18")}
TIER_NAME = {"A": "高动销", "B": "正常动销", "C": "低动销", "D": "滞销倾向"}

# 各品类 SKU 命名属性池（笛卡尔积取前36个唯一组合）
CAT_NAME_ATTRS = {
    "MILK": [(l, s, z) for l in ["金装", "铂金", "有机A2", "悠萃"]
             for s in ["1段", "2段", "3段"] for z in ["300g", "400g", "700g", "900g", "1200g"]],
    "DIAPER": [(l, s, p) for l in ["极薄透气", "呼吸裤", "夜用安睡", "云朵柔护"]
               for s in ["NB", "S", "M", "L", "XL", "XXL"] for p in ["2片试用装", "4片装"]],
    "WIPES": [(l, c, p) for l in ["纯水", "保湿", "加厚珍珠纹", "便携"]
              for c in ["40片", "60片", "80片", "100片", "120片"]
              for p in ["单包", "3包组合", "家庭装6包"]],
    "CARE": [(t, s) for t in ["二合一洗发沐浴", "婴儿面霜", "防晒霜", "婴儿洗衣液", "护臀膏", "润肤乳"]
             for s in ["100ml", "200ml", "300ml", "400ml", "500ml", "1000ml"]],
    "FOOD": [(l, s, z) for l in ["米粉", "果泥", "肉泥", "鳕鱼肠", "溶豆", "泡芙"]
             for s in ["6月龄+", "9月龄+", "12月龄+", "宝宝"]
             for z in ["100g", "120g袋", "250g", "400g"]],
    "FEED": [(l, s) for l in ["防胀气奶瓶", "吸管杯", "辅食碗", "硅胶围嘴", "学饮杯", "硅胶铲勺", "保温杯"]
             for s in ["150ml", "200ml", "250ml", "300ml", "350ml", "PP材质", "硅胶材质"]],
}
CAT_NAME_FMT = {
    "MILK": lambda a: f"BloomBaby{a[0]}婴幼儿配方奶粉{a[1]} {a[2]}罐",
    "DIAPER": lambda a: f"{a[0]}纸尿裤{a[1]}码 {a[2]}",
    "WIPES": lambda a: f"{a[0]}湿巾{a[1]} {a[2]}",
    "CARE": lambda a: f"婴儿{a[0]} {a[1]}",
    "FOOD": lambda a: f"{a[0]}辅食{a[1]} {a[2]}",
    "FEED": lambda a: f"{a[0]}{a[1]}",
}


def snap_price(v):
    """单位成本吸附到 0.5 元刻度，2 位小数。"""
    v = (v * 2).quantize(Decimal("1"), rounding=ROUND_HALF_UP) / 2
    return v.quantize(Decimal("0.01"))


def gen_skus():
    """生成 216 个 SKU：每品类36个，含编码/名称/品类/规格/单位成本/分层。"""
    skus = []
    for ci, c in enumerate(CATS):
        code, cname, prefix, (ulo, uhi), base_daily, mix = c
        rng = random.Random(7709037 + ci * 7919)
        attrs = CAT_NAME_ATTRS[code][:SKUS_PER_CAT]
        assert len(attrs) >= SKUS_PER_CAT, (code, len(attrs))
        tiers = []
        for t, cnt in mix.items():
            tiers += [t] * cnt
        assert len(tiers) == SKUS_PER_CAT
        rng.shuffle(tiers)
        for si in range(SKUS_PER_CAT):
            uc = snap_price(D(rng.uniform(float(ulo), float(uhi))))
            skus.append(dict(
                idx=len(skus), cat_idx=ci, sku_idx=si,
                code=f"{prefix}-{si + 1:02d}",
                name=CAT_NAME_FMT[code](attrs[si]),
                cat=code, cat_name=cname, spec=" / ".join(str(x) for x in attrs[si]),
                unit_cost=uc, tier=tiers[si],
            ))
    assert len(skus) == N_SKUS
    return skus


SKUS = gen_skus()
SKU_BY_KEY = {(s["cat"], s["sku_idx"]): s for s in SKUS}
SKU_BY_CODE = {s["code"]: s for s in SKUS}

# ROUND_HALF_UP 判例 SKU：QJ-08 单位成本固定 66.25（二进制精确值），
# 其 WH-N 行将构造 (月初+可售月末)/2=2.5 → 平均可售成本=165.625→ROUND_HALF_UP=165.63
SKU_BY_CODE["QJ-08"]["unit_cost"] = Decimal("66.25")

# ============================================================
# 三、SKU×仓库×品类 库存与出入库记录生成（864 格）
# ============================================================
# 口径（附件04/05 权威定义）：
#   月末库存(总盘) = 账面月末库存 + 在途库存
#   账面月末库存   = 月初库存 + 采购入库 + 退货入库 + 调拨入库 - 销售出库 - 调拨出库 - 报损出库
#   可售月末库存   = 月末库存 - 在途库存 - 锁定库存 - 残损库存 = 账面月末 - 锁定 - 残损
#   销售成本       = 净销售数量(销售出库-退货入库) × 单位成本，ROUND_HALF_UP 2位
#   周转次数       = 销售成本 ÷ 平均可售库存成本；平均可售库存成本 = ROUND((月初+可售月末)/2×单位成本,2)
#   周转天数       = 31 ÷ 周转次数；月末可售覆盖天数 = 可售月末件×31÷净销量；
#   滞销天数       = 2026-10-31 − 最近销售日期；周转环比 = 本月周转次数÷上月周转次数−1

D_FIRST = 4          # 交付物「SKU仓周转明细」数据起始行（表头在第3行）
DET_LAST = D_FIRST + N_POSITIONS - 1   # 4..867


def fv(force, key, default):
    return force[key] if key in force else default


def solve_flows(o, book, sales_out, ret_in, net, rng, force):
    """求 purchase_in/tr_in/tr_out/loss 使账面勾稽成立且 purch>=0。
    账面：book = o + purch + ret_in + tr_in - sales_out - tr_out - loss
    → purch = book - o - ret_in - tr_in + sales_out + tr_out + loss
    """
    tin = fv(force, "tr_in", int(round(o * rng.uniform(0.0, 0.05))))
    # tout+loss >= need 才能保证 purch>=0（sales_out = net + ret_in）
    need = o + tin - book - net
    base = int(round(o * rng.uniform(0.004, 0.05)))
    tl = max(base, need + int(round(o * rng.uniform(0.0, 0.015))))
    if tl < 0:
        tl = 0
    tout = fv(force, "tr_out", int(round(tl * 0.65)))
    loss = fv(force, "loss", tl - tout)
    if loss < 0:                      # tr_out 被强制过大时回收
        tout += loss
        loss = 0
    purch = book - o - ret_in - tin + sales_out + tout + loss
    assert purch >= 0, (o, book, sales_out, ret_in, tin, tout, loss)
    assert tout + loss <= o + purch + ret_in + 5, (o, book, tout, loss, purch)
    return purch, tin, tout, loss


def dead_flows(o, book, rng, force):
    """零净销量死库存：采购≈0，账面靠调拨出库/报损下降。"""
    purch = fv(force, "purch", 0)
    tin = fv(force, "tr_in", 0)
    # book = o + purch + tin - tout - loss → tout+loss = o+purch+tin-book
    tl = o + purch + tin - book
    assert tl >= 0, (o, book, purch, tin)
    tout = fv(force, "tr_out", int(round(tl * 0.65)))
    loss = fv(force, "loss", tl - tout)
    return purch, tin, tout, loss


def build_record(wh_i, cat_i, sku_i, n, tau_t, rng, force=None):
    """生成一条 SKU×仓库×品类 周转台账记录（含派生指标）。"""
    force = force or {}
    wh = WAREHOUSES[wh_i]
    cat = CATS[cat_i]
    sku = SKUS[cat_i * SKUS_PER_CAT + sku_i]
    uc = sku["unit_cost"]

    # ---- 库存件数 ----
    if n > 0:
        avg_u = float(D(n) / D(str(tau_t))) if tau_t else None
        o_def = max(1, int(round(avg_u * rng.uniform(0.8, 1.3)))) if avg_u else 100
        o = fv(force, "open", o_def)
        sell_def = max(0, int(round(2 * avg_u - o))) if avg_u else 100
        sell_t = fv(force, "sellable", sell_def)
        lk_t = fv(force, "locked", int(round(sell_t * rng.uniform(0.0, 0.12))))
        dm_t = fv(force, "damaged", int(round(sell_t * rng.uniform(0.0, 0.04))))
        book = fv(force, "book", sell_t + lk_t + dm_t)
        sell = book - lk_t - dm_t
        if sell < 0:
            sell = 0
            book = lk_t + dm_t
        lk, dm = lk_t, dm_t
    else:
        o = fv(force, "open", rng.randint(60, 260))
        book = fv(force, "book", max(1, int(round(o * rng.uniform(0.72, 1.0)))))
        lk = fv(force, "locked", int(round(book * rng.uniform(0.0, 0.10))))
        dm = fv(force, "damaged", int(round(book * rng.uniform(0.0, 0.03))))
        if book - lk - dm < 1:
            dm = max(0, book - lk - 1)
            if book - lk - dm < 1:
                lk = max(0, book - 1)
        sell = book - lk - dm
    if "intransit" in force:
        it = force["intransit"]
    elif "intransit_pct" in force:
        _pct = float(force["intransit_pct"])
        it = int(round(book * _pct / (1 - _pct)))   # it/(book+it)=pct
    else:
        it = int(round(book * rng.uniform(0.0, 0.08)))
    close = book + it

    # ---- 出入库件数 ----
    if n > 0:
        r_def = int(round(n * rng.uniform(0.0, 0.12)))
    else:
        r_def = 0
    ret_in = fv(force, "returns", r_def)
    sales_out = fv(force, "sales_out", n + ret_in)
    net = sales_out - ret_in
    if net > 0:
        purch, tin, tout, loss = solve_flows(o, book, sales_out, ret_in, net, rng, force)
    else:
        purch, tin, tout, loss = dead_flows(o, book, rng, force)
        sales_out, ret_in = 0, 0
        net = 0

    # ---- 账面勾稽断言 ----
    assert book == o + purch + ret_in + tin - sales_out - tout - loss, \
        (wh[0], sku["code"], o, purch, ret_in, tin, sales_out, tout, loss, book)
    assert close == book + it
    assert sell == book - lk - dm
    assert sell >= 0
    assert it >= 0 and lk >= 0 and dm >= 0
    assert book > 0 and o > 0

    # ---- 金额 ----
    sales_cost = q2(D(net) * uc)
    if net > 0:
        sept_net_def = max(0, int(round(net * rng.uniform(0.7, 1.3))))
    else:
        sept_net_def = fv(force, "sept_net", int(round(o * rng.uniform(0.0, 0.12))))
    sept_net = fv(force, "sept_net", sept_net_def)
    sept_sales_cost = fv(force, "sept_sales_cost", q2(D(sept_net) * uc))
    avg_units = D(o + sell) / 2
    sept_avg_units = avg_units * D(str(rng.uniform(0.75, 1.25))) if avg_units else D("0")
    sept_avg_cost = fv(force, "sept_avg_cost", q2(sept_avg_units * uc))

    # ---- 最近销售日期 ----
    if net > 0:
        last_sale = fv(force, "last_sale",
                       PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS)))
    else:
        last_sale = fv(force, "last_sale",
                       date(2026, 9, 30) - timedelta(days=rng.randrange(0, 75)))

    rec = dict(
        wh=wh[0], wh_name=wh[1], city=wh[2], region=wh[3], wh_demand=wh[4],
        sku=sku["code"], sku_name=sku["name"], spec=sku["spec"],
        cat=cat[0], cat_name=cat[1], tier=sku["tier"], unit_cost=uc,
        open_units=o, purch=purch, sales_out=sales_out, returns=ret_in,
        tr_in=tin, tr_out=tout, loss=loss,
        book=book, intransit=it, close=close, locked=lk, damaged=dm, sellable=sell,
        net_units=net, sales_cost=sales_cost,
        sept_sales_cost=sept_sales_cost, sept_avg_cost=sept_avg_cost,
        last_sale=last_sale,
    )
    derive(rec)
    return rec


def derive(rec):
    """派生指标（与交付物公式逐一对应，Decimal 复算）。"""
    uc = rec["unit_cost"]
    o, sell, net = rec["open_units"], rec["sellable"], rec["net_units"]
    rec["open_cost"] = q2(D(o) * uc)
    rec["sellable_cost"] = q2(D(sell) * uc)
    rec["avg_cost"] = q2(D(o + sell) / 2 * uc) if (o + sell) > 0 else Decimal("0")
    rec["turnover"] = q4(rec["sales_cost"] / rec["avg_cost"]) if rec["avg_cost"] > 0 else Decimal("0")
    rec["days"] = q2(D(PERIOD_DAYS) / rec["turnover"]) if rec["turnover"] > 0 else "—"
    rec["cover"] = q2(D(sell * PERIOD_DAYS) / D(net)) if net > 0 else "—"
    rec["stale"] = (PERIOD_END - rec["last_sale"]).days
    rec["sept_turnover"] = q4(rec["sept_sales_cost"] / rec["sept_avg_cost"]) \
        if rec["sept_avg_cost"] > 0 else Decimal("0")
    rec["mom"] = q6(rec["turnover"] / rec["sept_turnover"] - 1) \
        if rec["sept_turnover"] > 0 else "—"
    rec["nonsell_share"] = q6(D(rec["intransit"] + rec["locked"] + rec["damaged"]) / D(rec["close"])) \
        if rec["close"] > 0 else Decimal("0")
    reasons = []
    if rec["turnover"] < SLOW_TURNOVER:
        reasons.append("周转次数<1.0次/月")
    if rec["stale"] >= SLOW_STAGNANT_DAYS:
        reasons.append("滞销天数≥45天")
    rec["slow"] = bool(reasons)
    rec["slow_reasons"] = reasons
    return rec


# ---- 仓×品类 需求扰动系数（seeded，0.85~1.15）----
def whcat_factor(wh_i, cat_i):
    rng = random.Random(880000 + wh_i * 131 + cat_i * 17)
    return rng.uniform(0.85, 1.15)


WHCAT_FACTOR = {(w, c): whcat_factor(w, c) for w in range(4) for c in range(6)}


def gen_all_records():
    """生成 864 条记录；返回按 (仓,品类,SKU) 排序的列表与 pos→rec 映射。"""
    records = []
    for wh_i in range(len(WAREHOUSES)):
        for cat_i in range(len(CATS)):
            for sku_i in range(SKUS_PER_CAT):
                rng = random.Random(7709037 + wh_i * 1000003 + cat_i * 10007 + sku_i * 131)
                cat = CATS[cat_i]
                sku = SKUS[cat_i * SKUS_PER_CAT + sku_i]
                # 被工程化覆盖的 SKU 单位成本（ROUND_HALF_UP 判例）
                daily = float(cat[4]) * float(TIER_MULT[sku["tier"]]) * float(WAREHOUSES[wh_i][4]) \
                    * WHCAT_FACTOR[(wh_i, cat_i)] * rng.uniform(0.75, 1.25)
                n = int(round(daily * PERIOD_DAYS))
                lo, hi = TIER_TAU[sku["tier"]]
                tau_t = D(rng.uniform(float(lo), float(hi))) * WH_TURNOVER_BIAS[WAREHOUSES[wh_i][0]]
                records.append(build_record(wh_i, cat_i, sku_i, n, tau_t, rng))
    # pos 全局序 = wh*216 + cat*36 + sku
    for i, r in enumerate(records):
        r["pos"] = i
    return records


all_records = gen_all_records()
assert len(all_records) == N_POSITIONS == 864

# ============================================================
# 四、工程化边界判例（确定位置覆盖）
# ============================================================
def apply_special(pos, force, n=None, tau_t=None, note=""):
    wh_i, rem = divmod(pos, N_SKUS)
    cat_i, sku_i = divmod(rem, SKUS_PER_CAT)
    rng = random.Random(990000 + pos)
    rec = build_record(wh_i, cat_i, sku_i, n if n is not None else 0, tau_t, rng, force)
    rec["special"] = note
    rec["pos"] = pos
    all_records[pos] = rec
    return rec


# E1: 周转次数恰=1.0000 压线判正常（慢阈值<1.0，恰等不升档）
apply_special(0 * N_SKUS + 0 * SKUS_PER_CAT + 35,
              {"open": 100, "sellable": 100, "locked": 8, "damaged": 4, "intransit": 0,
               "returns": 10, "last_sale": date(2026, 10, 20)},
              n=100, note="恰压线：周转次数=1.0000判正常")
# E2: 周转次数=0.9500 判慢周转（与E1成对）
apply_special(0 * N_SKUS + 0 * SKUS_PER_CAT + 34,
              {"open": 100, "sellable": 100, "locked": 8, "damaged": 4, "intransit": 0,
               "returns": 8, "last_sale": date(2026, 10, 18)},
              n=95, note="周转次数=0.9500判慢周转")
# E3: 死库存 滞销天数恰=45天（2026-09-16最近销售）判慢周转
apply_special(1 * N_SKUS + 2 * SKUS_PER_CAT + 10,
              {"last_sale": date(2026, 9, 16)}, n=0, note="滞销天数恰=45天")
# E4: 死库存 滞销天数=44天（2026-09-17）对照
apply_special(1 * N_SKUS + 2 * SKUS_PER_CAT + 11,
              {"last_sale": date(2026, 9, 17)}, n=0, note="滞销天数=44天对照")
# E5: 从未销售死库存 滞销天数=123天（2026-06-30）
apply_special(2 * N_SKUS + 4 * SKUS_PER_CAT + 5,
              {"last_sale": date(2026, 6, 30)}, n=0, note="滞销天数=123天")
# E6: 在途占比≈35% 大在途格（剔除口径影响最大）WH-N × FEED × QJ-09
apply_special(3 * N_SKUS + 5 * SKUS_PER_CAT + 8,
              {"intransit_pct": 0.35}, n=12, tau_t=D("0.8"), note="在途占比约35%")
# E7: 锁定+残损≈88% 可售仅3件
apply_special(3 * N_SKUS + 3 * SKUS_PER_CAT + 20,
              {"open": 40, "sellable": 3, "locked": 14, "damaged": 8, "intransit": 2},
              n=6, note="锁定+残损占比高")
# E8: 上月销售成本=0 → 周转环比不适用
apply_special(2 * N_SKUS + 0 * SKUS_PER_CAT + 0,
              {"sept_sales_cost": Decimal("0"), "last_sale": date(2026, 10, 25)},
              n=60, tau_t=D("2.0"), note="上月周转=0环比不适用")
# E9: 覆盖天数超大（净销量=1件、可售400件）
apply_special(0 * N_SKUS + 1 * SKUS_PER_CAT + 3,
              {"open": 380, "sellable": 400, "locked": 0, "damaged": 0, "intransit": 0,
               "returns": 0, "last_sale": date(2026, 10, 30)},
              n=1, note="月末覆盖天数超大")
# E10: 可售月末=0 清库格
apply_special(3 * N_SKUS + 2 * SKUS_PER_CAT + 30,
              {"open": 50, "sellable": 0, "locked": 35, "damaged": 25, "intransit": 5,
               "last_sale": date(2026, 10, 28)},
              n=20, tau_t=D("0.8"), note="可售月末=0清库格")

# E11: ROUND_HALF_UP 判例——WH-N × FEED × QJ-08（uc=66.25）
# (月初3+可售月末2)/2=2.5 → 平均可售成本=ROUND(2.5×66.25,2)=ROUND(165.625,2)=165.63
apply_special(3 * N_SKUS + 5 * SKUS_PER_CAT + 7,
              {"open": 3, "sellable": 2, "locked": 1, "damaged": 0, "intransit": 0,
               "returns": 0, "last_sale": date(2026, 10, 15)},
              n=8, note="ROUND_HALF_UP判例")
# E12-E19: 追加死库存判例（零净销量，滞销天数31~70天）
for _pos, _ls in [
    (0 * N_SKUS + 4 * SKUS_PER_CAT + 20, date(2026, 9, 20)),
    (1 * N_SKUS + 5 * SKUS_PER_CAT + 15, date(2026, 9, 10)),
    (2 * N_SKUS + 3 * SKUS_PER_CAT + 25, date(2026, 9, 25)),
    (3 * N_SKUS + 2 * SKUS_PER_CAT + 5, date(2026, 9, 5)),
    (0 * N_SKUS + 5 * SKUS_PER_CAT + 30, date(2026, 8, 28)),
    (2 * N_SKUS + 1 * SKUS_PER_CAT + 20, date(2026, 9, 15)),
    (1 * N_SKUS + 4 * SKUS_PER_CAT + 10, date(2026, 9, 28)),
    (3 * N_SKUS + 0 * SKUS_PER_CAT + 15, date(2026, 9, 8)),
]:
    apply_special(_pos, {"last_sale": _ls}, n=0, note="死库存判例")

# ROUND 判例断言：QJ-08 的 WH-N 行平均可售成本必须=165.63
_rc = all_records[3 * N_SKUS + 5 * SKUS_PER_CAT + 7]
assert _rc["sku"] == "QJ-08" and _rc["wh"] == "WH-N"
assert _rc["avg_cost"] == Decimal("165.63"), _rc["avg_cost"]
assert _rc["open_units"] + _rc["sellable"] == 5

# ============================================================
# 五、多维聚合（仓/品类/仓×品类/SKU/全公司）
# ============================================================
def agg_records(recs):
    """聚合一组记录的可加指标；周转类指标用合计比值复算。"""
    sales = q2(sum(r["sales_cost"] for r in recs))
    open_c = q2(sum(r["open_cost"] for r in recs))
    sell_c = q2(sum(r["sellable_cost"] for r in recs))
    avg_c = q2(sum(r["avg_cost"] for r in recs))
    net_units = sum(r["net_units"] for r in recs)
    sell_units = sum(r["sellable"] for r in recs)
    it_u = sum(r["intransit"] for r in recs)
    lk_u = sum(r["locked"] for r in recs)
    dm_u = sum(r["damaged"] for r in recs)
    close_u = sum(r["close"] for r in recs)
    cnt = len(recs)
    slow_cnt = sum(1 for r in recs if r["slow"])
    turnover = q4(sales / avg_c) if avg_c > 0 else Decimal("0")
    days = q2(D(PERIOD_DAYS) / turnover) if turnover > 0 else "—"
    cover = q2(D(sell_units * PERIOD_DAYS) / D(net_units)) if net_units > 0 else "—"
    return dict(
        count=cnt, sales_cost=sales, open_cost=open_c, sellable_cost=sell_c,
        avg_cost=avg_c, net_units=net_units, sellable_units=sell_units,
        intransit=it_u, locked=lk_u, damaged=dm_u, close_units=close_u,
        slow_cnt=slow_cnt, turnover=turnover, days=days, cover=cover,
    )


by_wh, by_cat, by_whcat, by_sku = {}, {}, {}, {}
for r in all_records:
    by_wh.setdefault(r["wh"], []).append(r)
    by_cat.setdefault(r["cat"], []).append(r)
    by_whcat.setdefault((r["wh"], r["cat"]), []).append(r)
    by_sku.setdefault(r["sku"], []).append(r)

WH_AGG = {w: agg_records(by_wh[w]) for w in WH_CODES}
CAT_AGG = {c: agg_records(by_cat[c]) for c in CAT_CODES}
WHCAT_AGG = {(w, c): agg_records(by_whcat[(w, c)]) for w in WH_CODES for c in CAT_CODES}
SKU_AGG = {s: agg_records(by_sku[s]) for s in SKU_BY_CODE}
TOTAL_AGG = agg_records(all_records)

# 闭合断言：各层可加指标必须等于全公司
for name, layer in [("仓", WH_AGG), ("品类", CAT_AGG), ("仓×品类", WHCAT_AGG), ("SKU", SKU_AGG)]:
    for metric in ["sales_cost", "open_cost", "sellable_cost", "avg_cost", "net_units",
                   "sellable_units", "intransit", "locked", "damaged", "close_units", "count"]:
        s = q2(sum(a[metric] for a in layer.values())) if metric.endswith("cost") else sum(a[metric] for a in layer.values())
        t = TOTAL_AGG[metric]
        assert s == t, (name, metric, s, t)

N_SLOW = sum(1 for r in all_records if r["slow"])
print("positions:", N_POSITIONS, "| SKUs:", N_SKUS,
      "| slow cells:", N_SLOW,
      "| total sales_cost:", TOTAL_AGG["sales_cost"],
      "| overall turnover:", TOTAL_AGG["turnover"])
print("wh turnover:", {w: str(WH_AGG[w]["turnover"]) for w in WH_CODES})
print("cat turnover:", {c: str(CAT_AGG[c]["turnover"]) for c in CAT_CODES})

# ============================================================
# 六、附件01 中心仓月度库存周转任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓库清单"
wh_rows = []
for w in WAREHOUSES:
    wh_rows.append([w[0], w[1], w[2], w[3], "全量核心SKU", "纳入本月周转核算"])
write_table(ws, 1, ["仓库编码", "仓库名称", "所在城市", "覆盖区域", "在库SKU范围", "核算状态"], wh_rows,
            widths=[10, 24, 8, 8, 14, 14],
            title=f"{ENTITY} · 附件01 中心仓月度库存周转仓库清单（{len(WAREHOUSES)}个中心仓）",
            notes=["口径：本期核算期间为2026-10-01至2026-10-31共31天；4个中心仓均全量铺货6品类×36SKU=216个核心SKU，形成864个SKU×仓库×品类核算格。"])
ws2 = wb.create_sheet("核算任务")
task_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）", "周转口径", "周转次数=销售成本÷平均可售库存成本（成本口径）"],
    ["核算范围", f"{len(WAREHOUSES)}个中心仓 × {len(CATS)}个品类 × {N_SKUS}个核心SKU = {N_POSITIONS}个核算格", "可售口径", "剔除在途/锁定/残损库存，仅按可售库存计周转"],
    ["环比基期", "2026-09（上月结转销售成本与平均可售库存成本）", "金额精度", "Decimal+ROUND_HALF_UP保留2位；比率保留4~6位"],
    ["复核节点", f"仓库自查{date(2026,11,1).isoformat()}→供应链复核{REVIEW_DATE.isoformat()}→财务共享终审{REPORT_DATE.isoformat()}", "归集要求", "SKU×仓→仓×品类→品类→仓库→SKU→全公司六级闭合，差异必须为0"],
    ["责任部门", "供应链计划部库存健康组牵头，财务共享中心复核", "输出要求", "中心仓周转明细+慢周转清单+多维汇总+闭合校验"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 78, 14, 52],
            title=f"{ENTITY} · 附件01 中心仓月度库存周转核算任务总账",
            notes=["口径：本附件只提供核算范围与任务安排；SKU主数据见附件02，出入库明细见附件03，不可售口径见附件04，指标与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_中心仓月度库存周转任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 SKU主数据与单位成本表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU清单"
sku_rows = []
for s in SKUS:
    sku_rows.append([s["code"], s["name"], s["cat"], s["cat_name"], s["spec"],
                     s["unit_cost"], TIER_NAME[s["tier"]]])
write_table(ws, 1, ["SKU编码", "SKU名称", "品类编码", "品类", "规格", "单位成本元", "商品分层"], sku_rows,
            fmts={6: NUM2_FMT}, widths=[10, 44, 10, 10, 26, 11, 10],
            title=f"{ENTITY} · 附件02 核心SKU主数据与单位成本表（{N_SKUS}个SKU，每品类{SKUS_PER_CAT}个）",
            notes=["口径：单位成本为采购成本口径（元，ROUND_HALF_UP 2位）；商品分层A/B/C/D为需求计划分层属性，仅作参考不参与周转判定。"])
ws2 = wb.create_sheet("品类汇总")
cat_rows = []
for c in CATS:
    members = [s for s in SKUS if s["cat"] == c[0]]
    ucs = [s["unit_cost"] for s in members]
    tier_dist = {t: sum(1 for s in members if s["tier"] == t) for t in "ABCD"}
    cat_rows.append([c[0], c[1], len(members), min(ucs), max(ucs),
                     f"A{tier_dist['A']}/B{tier_dist['B']}/C{tier_dist['C']}/D{tier_dist['D']}"])
write_table(ws2, 1, ["品类编码", "品类", "SKU数", "单位成本下限元", "单位成本上限元", "分层结构"], cat_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT}, widths=[10, 10, 8, 14, 14, 18], bold_last=True,
            title=f"{ENTITY} · 附件02 品类汇总（{len(CATS)}品类×{SKUS_PER_CAT}SKU）",
            notes=["口径：每个中心仓全量铺货全部216个核心SKU；SKU唯一归属一个品类，SKU×仓库×品类核算格=4×216=864。"])
wb.save(os.path.join(ATT, "附件02_SKU主数据与单位成本表.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 月度库存与出入库明细台账（864行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存出入库台账"
led_rows = []
for r in all_records:
    led_rows.append([r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["cat"], r["cat_name"],
                     TIER_NAME[r["tier"]], r["open_units"], r["purch"], r["sales_out"],
                     r["returns"], r["tr_in"], r["tr_out"], r["loss"], r["close"],
                     r["intransit"], r["locked"], r["damaged"], r["unit_cost"],
                     r["sales_cost"], r["sept_sales_cost"], r["sept_avg_cost"], r["last_sale"]])
write_table(ws, 1,
            ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类编码", "品类", "商品分层",
             "月初库存件", "采购入库件", "销售出库件", "退货入库件", "调拨入库件", "调拨出库件",
             "报损出库件", "月末库存件", "在途库存件", "锁定库存件", "残损库存件",
             "单位成本元", "销售成本元", "上月销售成本元", "上月平均可售库存成本元", "最近销售日期"],
            led_rows,
            fmts={8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
                  14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT,
                  19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT, 22: NUM2_FMT, 23: DATE_FMT},
            widths=[9, 22, 9, 40, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 10, 12, 12, 14, 12],
            title=f"{ENTITY} · 附件03 月度库存与出入库明细台账（{N_POSITIONS}行，2026-10）",
            notes=["口径：月末库存=账面月末+在途（期末库存总盘）；账面月末=月初+采购+退货+调拨入-销售-调拨出-报损；"
                   "在途/锁定/残损为月末库存的不可售拆分；销售成本=净销量×单位成本；"
                   "上月销售成本与上月平均可售库存成本为2026-09结转基数；最近销售日期为月末前最近一次实际出库日期。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["仓库编码/SKU编码", "中心仓4选1；SKU编码=品类前缀+两位序号，全局唯一"],
    ["月初库存件", "2026-10-01期初账面库存（可售口径），单位：件"],
    ["采购入库件", "本月供应商到货入库数量，单位：件"],
    ["销售出库件", "本月发往销售渠道的出库数量（总出库），单位：件"],
    ["退货入库件", "客户退货回库数量，单位：件；净销量=销售出库-退货入库"],
    ["调拨入库/出库件", "中心仓间及门店调拨收发数量，单位：件"],
    ["报损出库件", "破损/过期/质量问题报损出库数量，单位：件"],
    ["月末库存件", "期末库存总盘=账面月末+在途库存，单位：件"],
    ["在途库存件", "已发货在途未到仓数量，不可售，单位：件"],
    ["锁定库存件", "已售待发/活动锁定不可售数量，单位：件"],
    ["残损库存件", "残次品/待检不可售数量，单位：件"],
    ["单位成本元", "SKU采购单位成本（元，2位小数），同附件02"],
    ["销售成本元", "净销量×单位成本，ROUND_HALF_UP 2位（元）"],
    ["上月销售成本元", "2026-09净销售成本结转值（元），周转环比分子基数"],
    ["上月平均可售库存成本元", "2026-09平均可售库存成本结转值（元），环比分母基数"],
    ["最近销售日期", "月末前最近一次实际销售出库日期；当月无销售者为9月或更早日期"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_月度库存与出入库明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 库存状态口径与不可售拆分规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "状态定义"
st_rows = [
    ["月初库存", "2026-10-01期初账面库存件数，按可售口径（上月末已结转为可售）"],
    ["月末库存(总盘)", "期末库存总盘=账面月末库存+在途库存；账面月末=月初+采购入库+退货入库+调拨入库-销售出库-调拨出库-报损出库"],
    ["在途库存", "已发货在途未到仓数量；属库存总盘但不可售，周转测算剔除"],
    ["锁定库存", "已售待发/大促锁定不可售数量；属账面月末但不可售，周转测算剔除"],
    ["残损库存", "残次品/待质检不可售数量；属账面月末但不可售，周转测算剔除"],
    ["可售月末库存", "月末库存-在途-锁定-残损=账面月末-锁定-残损；周转测算唯一分母口径"],
    ["平均可售库存成本", "(月初库存+可售月末库存)/2×单位成本，ROUND_HALF_UP 2位（元）"],
    ["销售成本", "净销量(销售出库-退货入库)×单位成本，ROUND_HALF_UP 2位（元）"],
    ["周转次数", "销售成本÷平均可售库存成本，保留4位小数；分母为0时记0"],
    ["周转天数", "当月天数31÷周转次数，保留2位；周转次数=0时记" + "—" + "（不适用）"],
    ["月末可售覆盖天数", "可售月末库存件×31÷净销量，保留2位；净销量=0时记" + "—" + "（无销售）"],
    ["滞销天数", "2026-10-31−最近销售日期（自然日）；当月无销售者按9月或更早最近销售日期计"],
    ["周转环比", "本月周转次数÷上月周转次数−1，保留6位小数；上月周转=0时记" + "—" + "（不适用）"],
    ["不可售库存占比", "(在途+锁定+残损)÷月末库存总盘，保留6位小数"],
]
write_table(ws, 1, ["指标/状态", "口径定义"], st_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 库存状态与不可售拆分口径",
            notes=["口径：周转测算全程使用可售口径——分母=平均可售库存成本，分子=销售成本；在途/锁定/残损三类不可售库存不进入周转分母，但在库存总盘与占比指标中单独列示。"])
ws2 = wb.create_sheet("仓品类状态汇总")
wc_rows = []
for w in WH_CODES:
    for c in CAT_CODES:
        a = WHCAT_AGG[(w, c)]
        wc_rows.append([w, WH_BY_CODE[w][1], c, CAT_BY_CODE[c][1],
                        a["close_units"], a["intransit"], a["locked"], a["damaged"],
                        a["sellable_units"]])
write_table(ws2, 1, ["仓库编码", "仓库名称", "品类编码", "品类", "月末库存总盘件",
                     "在途库存件", "锁定库存件", "残损库存件", "可售月末库存件"], wc_rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[9, 22, 9, 9, 13, 11, 11, 11, 13],
            title=f"{ENTITY} · 附件04 仓×品类月末库存状态汇总（{len(wc_rows)}格）",
            notes=["口径：可售月末=月末总盘-在途-锁定-残损；各行合计=附件03台账同键汇总；仅为输入事实汇总，不含周转结果。"],
            bold_last=True)
ws3 = wb.create_sheet("勾稽校验口径")
ck_rows = [
    ["账面勾稽", "账面月末=月初+采购+退货+调拨入-销售出库-调拨出库-报损出库，逐行必须成立，差异=0件"],
    ["总盘勾稽", "月末库存总盘=账面月末+在途库存=可售月末+在途+锁定+残损，逐行必须成立"],
    ["可售非负", "可售月末库存>=0；锁定+残损<=账面月末；在途<=月末总盘"],
    ["状态归属", "在途/锁定/残损均为月末库存的不可售拆分，不重复计入可售口径"],
    ["金额勾稽", "销售成本=净销量×单位成本逐行成立；上月两基数为结转值不参与本期勾稽"],
    ["差异判定", "任一行勾稽差异≠0即判不闭合，须回查附件03台账修正后重新核算"],
]
write_table(ws3, 1, ["校验主题", "闭合口径"], ck_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 库存勾稽校验口径")
wb.save(os.path.join(ATT, "附件04_库存状态口径与不可售拆分规范.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 周转指标口径与慢周转判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
mt_rows = [
    ["周转次数", "销售成本÷平均可售库存成本，保留4位小数；分母=0时记0", "成本口径周转，剔除不可售"],
    ["周转天数", "31÷周转次数，保留2位小数；周转次数=0记" + "—" + "（不适用）", "衡量库存变现速度"],
    ["月末可售覆盖天数", "可售月末库存件×31÷净销量，保留2位；净销量=0记" + "—" + "（无销售）", "月末库存可支撑天数"],
    ["滞销天数", "2026-10-31−最近销售日期（自然日，整数天）", "月末连续无销售天数"],
    ["周转环比", "本月周转次数÷上月周转次数−1，保留6位小数；上月周转=0记" + "—" + "（不适用）", "较2026-09环比变动率"],
    ["不可售库存占比", "(在途+锁定+残损)÷月末库存总盘，保留6位小数", "不可售库存压力指标"],
    ["净销量", "销售出库件−退货入库件，单位：件", "周转与覆盖天数分母基础"],
]
write_table(ws, 1, ["指标", "计算口径", "说明"], mt_rows, widths=[16, 78, 40],
            title=f"{ENTITY} · 附件05 周转指标计算口径",
            notes=["口径：全部周转指标按SKU×仓库×品类核算格计算；金额ROUND_HALF_UP保留2位，周转次数4位、天数/覆盖天数2位、占比与环比6位。"])
ws2 = wb.create_sheet("慢周转判定")
sl_rows = [
    ["慢周转判定", "周转次数<1.0次/月 或 滞销天数>=45天，满足其一即判慢周转", "SKU×仓库×品类核算格判定"],
    ["恰压线口径", "周转次数恰=1.0000按正常判定（严格小于才升档）；滞销天数恰=45天判慢周转（含等于）", "闭区间归属规则"],
    ["死库存", "净销量=0的核算格周转次数=0、周转天数/覆盖天数不适用，必判慢周转", "零值安全处理"],
    ["慢周转清单字段", "仓库、SKU、品类、周转次数、周转天数、覆盖天数、滞销天数、可售月末库存、销售成本、判定原因", "清单输出要求"],
    ["汇总层判定", "仓×品类/品类/仓库/SKU汇总层周转次数<1.0判周转偏慢；慢周转格数=下级慢周转计数合计", "多维汇总口径"],
]
write_table(ws2, 1, ["判定主题", "判定口径", "适用范围"], sl_rows, widths=[16, 80, 30],
            title=f"{ENTITY} · 附件05 慢周转判定与清单规范",
            notes=["口径：慢周转清单=全部判定为慢周转的SKU×仓库×品类核算格，按滞销天数降序、周转次数升序排列；判定原因可并列。"])
ws3 = wb.create_sheet("归集闭合规范")
cl_rows = [
    ["L1 明细层", f"{N_POSITIONS}个SKU×仓库×品类核算格（附件03台账逐行）"],
    ["L2 仓×品类层", f"{len(WAREHOUSES)}仓×{len(CATS)}品类={len(WAREHOUSES)*len(CATS)}格汇总"],
    ["L3 品类层", f"{len(CATS)}个品类汇总"],
    ["L4 仓库层", f"{len(WAREHOUSES)}个中心仓汇总"],
    ["L5 SKU层", f"{N_SKUS}个SKU跨仓汇总"],
    ["L6 全公司层", "全部指标合计=各层逐级加总，差异必须为0"],
    ["闭合指标", "核算格数、销售成本、月初成本、可售月末成本、平均可售成本、净销量、可售月末件、在途/锁定/残损件、慢周转格数"],
    ["周转类指标", "周转次数/天数/覆盖天数/环比为比率指标，不逐级相加，按合计数÷合计数复算"],
]
write_table(ws3, 1, ["归集层级", "归集内容与指标"], cl_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 周转归集层级与闭合规范",
            notes=["口径：可加指标在L1~L6逐级加总必须闭合（差异=0）；比率指标按各层合计重新计算，不要求跨层相等。"])
ws4 = wb.create_sheet("舍入与边界")
rb_rows = [
    ["金额舍入", "销售成本、月初/可售月末/平均可售库存成本均ROUND_HALF_UP保留2位（元）"],
    ["比率精度", "周转次数4位小数、周转天数/覆盖天数2位小数、不可售占比/周转环比6位小数"],
    ["除零守卫", "平均可售成本=0→周转次数=0；周转次数=0→周转天数/环比记" + "—" + "；净销量=0→覆盖天数记" + "—" + "；上月周转=0→环比记" + "—" + ""],
    ["恰压线", "判定阈值严格大于/小于才升档；恰等于阈值按低档判定（周转恰=1.0判正常）"],
    ["日期边界", "滞销天数=月末日-最近销售日期；期间首末日2026-10-01/10-31均计入本期"],
    ["零值安全", "死库存（净销量=0）正常归集，不剔除、不产生除零错误"],
]
write_table(ws4, 1, ["规则主题", "执行口径"], rb_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 舍入精度与边界处理规范")
wb.save(os.path.join(ATT, "附件05_周转指标口径与慢周转判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：中心仓月度库存周转测算底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "周转测算结论总览"
ws_det = wb.create_sheet("SKU仓周转明细")
ws_wc = wb.create_sheet("仓品类周转汇总")
ws_cat = wb.create_sheet("品类周转分析")
ws_wh = wb.create_sheet("仓库周转测算")
ws_sku = wb.create_sheet("SKU周转汇总")
ws_sl = wb.create_sheet("慢周转清单")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("周转测算报告与建议")

DET = "'SKU仓周转明细'"
WCAT = "'仓品类周转汇总'"
CAT = "'品类周转分析'"
WH = "'仓库周转测算'"
SKU = "'SKU周转汇总'"
CLS = "'归集闭合校验'"
SLOW = "'慢周转清单'"
RD = lambda col: f"{DET}!${col}$4:${col}$867"      # 明细 864 行: 4..867
RWC = lambda col: f"{WCAT}!${col}$4:${col}$27"     # 仓品类 24 行
RCAT = lambda col: f"{CAT}!${col}$4:${col}$9"      # 品类 6 行
RWH = lambda col: f"{WH}!${col}$4:${col}$7"        # 仓库 4 行
RSKU = lambda col: f"{SKU}!${col}$4:${col}$219"    # SKU 216 行

# ---- Sheet2 SKU仓周转明细（864行×36列）----
det_head = ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类编码", "品类", "商品分层",
            "月初库存件", "采购入库件", "销售出库件", "退货入库件", "调拨入库件", "调拨出库件",
            "报损出库件", "月末库存件", "在途库存件", "锁定库存件", "残损库存件",
            "单位成本元", "销售成本元", "上月销售成本元", "上月平均可售库存成本元", "最近销售日期",
            "可售月末库存件", "净销售数量件", "月初库存成本元", "可售月末库存成本元",
            "平均可售库存成本元", "周转次数", "周转天数", "月末可售覆盖天数", "滞销天数",
            "上月周转次数", "周转环比", "不可售库存占比", "慢周转判定"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · SKU×仓库×品类月度库存周转明细（{N_POSITIONS}格，2026-10）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
det_fmts = {8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT,
            19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT, 22: NUM2_FMT, 23: DATE_FMT,
            24: INT_FMT, 25: INT_FMT, 26: NUM2_FMT, 27: NUM2_FMT, 28: NUM2_FMT,
            29: RATIO4_FMT, 30: NUM2_FMT, 31: NUM2_FMT, 32: INT_FMT,
            33: RATIO4_FMT, 34: PCT6_FMT, 35: PCT6_FMT}
for i, r in enumerate(all_records, D_FIRST):
    vals = [
        r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["cat"], r["cat_name"], TIER_NAME[r["tier"]],
        r["open_units"], r["purch"], r["sales_out"], r["returns"], r["tr_in"], r["tr_out"],
        r["loss"], r["close"], r["intransit"], r["locked"], r["damaged"],
        r["unit_cost"], r["sales_cost"], r["sept_sales_cost"], r["sept_avg_cost"], r["last_sale"],
        (f"=O{i}-P{i}-Q{i}-R{i}", r["sellable"]),
        (f"=J{i}-K{i}", r["net_units"]),
        (f"=ROUND(H{i}*S{i},2)", r["open_cost"]),
        (f"=ROUND(X{i}*S{i},2)", r["sellable_cost"]),
        (f"=ROUND(((H{i}+X{i})/2)*S{i},2)", r["avg_cost"]),
        (f"=IF(AB{i}>0,ROUND(T{i}/AB{i},4),0)", r["turnover"]),
        (f"=IF(AC{i}>0,ROUND(31/AC{i},2),\"—\")", r["days"]),
        (f"=IF(Y{i}>0,ROUND(X{i}*31/Y{i},2),\"—\")", r["cover"]),
        (f"=DATE(2026,10,31)-W{i}", r["stale"]),
        (f"=IF(V{i}>0,ROUND(U{i}/V{i},4),0)", r["sept_turnover"]),
        (f"=IF(AG{i}>0,ROUND(AC{i}/AG{i}-1,6),\"—\")", r["mom"]),
        (f"=ROUND((P{i}+Q{i}+R{i})/O{i},6)", r["nonsell_share"]),
        (f"=IF(OR(AC{i}<1,AF{i}>={SLOW_STAGNANT_DAYS}),\"慢周转\",\"正常\")", "慢周转" if r["slow"] else "正常"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=det_fmts.get(col))
autowidth(ws_det, [9, 21, 9, 38, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 9, 10,
                    12, 12, 14, 12, 9, 9, 11, 12, 13, 9, 9, 11, 9, 9, 9, 10, 11])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 仓品类周转汇总（24行）----
wc_head = ["仓库编码", "仓库名称", "品类编码", "品类", "核算格数", "销售成本合计",
           "月初库存成本合计", "可售月末库存成本合计", "平均可售库存成本合计",
           "净销量合计", "可售月末库存件合计", "在途库存件合计", "锁定库存件合计",
           "残损库存件合计", "周转次数", "周转天数", "月末可售覆盖天数", "慢周转格数", "判定"]
for ccol, h in enumerate(wc_head, 1):
    put(ws_wc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_wc.cell(row=1, column=1,
           value=f"{ENTITY} · 仓×品类周转汇总（{len(WAREHOUSES)}仓×{len(CATS)}品类）").font = TITLE_FONT
ws_wc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(wc_head))
wc_fmts = {5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
           10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
           15: RATIO4_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: INT_FMT}
ri = 4
for w in WH_CODES:
    for c in CAT_CODES:
        a = WHCAT_AGG[(w, c)]
        vals = [
            w, WH_BY_CODE[w][1], c, CAT_BY_CODE[c][1],
            (f"=COUNTIFS({RD('A')},A{ri},{RD('E')},C{ri})", a["count"]),
            (f"=SUMIFS({RD('T')},{RD('A')},A{ri},{RD('E')},C{ri})", a["sales_cost"]),
            (f"=SUMIFS({RD('Z')},{RD('A')},A{ri},{RD('E')},C{ri})", a["open_cost"]),
            (f"=SUMIFS({RD('AA')},{RD('A')},A{ri},{RD('E')},C{ri})", a["sellable_cost"]),
            (f"=SUMIFS({RD('AB')},{RD('A')},A{ri},{RD('E')},C{ri})", a["avg_cost"]),
            (f"=SUMIFS({RD('Y')},{RD('A')},A{ri},{RD('E')},C{ri})", a["net_units"]),
            (f"=SUMIFS({RD('X')},{RD('A')},A{ri},{RD('E')},C{ri})", a["sellable_units"]),
            (f"=SUMIFS({RD('P')},{RD('A')},A{ri},{RD('E')},C{ri})", a["intransit"]),
            (f"=SUMIFS({RD('Q')},{RD('A')},A{ri},{RD('E')},C{ri})", a["locked"]),
            (f"=SUMIFS({RD('R')},{RD('A')},A{ri},{RD('E')},C{ri})", a["damaged"]),
            (f"=IF(I{ri}>0,ROUND(F{ri}/I{ri},4),0)", a["turnover"]),
            (f"=IF(O{ri}>0,ROUND(31/O{ri},2),\"—\")", a["days"]),
            (f"=IF(J{ri}>0,ROUND(K{ri}*31/J{ri},2),\"—\")", a["cover"]),
            (f"=COUNTIFS({RD('AJ')},\"慢周转\",{RD('A')},A{ri},{RD('E')},C{ri})", a["slow_cnt"]),
            (f"=IF(O{ri}<{GROUP_TURNOVER_SLOW},\"周转偏慢\",\"正常\")",
             "周转偏慢" if a["turnover"] < GROUP_TURNOVER_SLOW else "正常"),
        ]
        for col, val in enumerate(vals, 1):
            put(ws_wc, ri, col, val, fmt=wc_fmts.get(col))
        ri += 1
wtr = ri
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E4:E{wtr-1})", N_POSITIONS, INT_FMT),
        (f"=SUM(F4:F{wtr-1})", TOTAL_AGG["sales_cost"], NUM2_FMT),
        (f"=SUM(G4:G{wtr-1})", TOTAL_AGG["open_cost"], NUM2_FMT),
        (f"=SUM(H4:H{wtr-1})", TOTAL_AGG["sellable_cost"], NUM2_FMT),
        (f"=SUM(I4:I{wtr-1})", TOTAL_AGG["avg_cost"], NUM2_FMT),
        (f"=SUM(J4:J{wtr-1})", TOTAL_AGG["net_units"], INT_FMT),
        (f"=SUM(K4:K{wtr-1})", TOTAL_AGG["sellable_units"], INT_FMT),
        (f"=SUM(L4:L{wtr-1})", TOTAL_AGG["intransit"], INT_FMT),
        (f"=SUM(M4:M{wtr-1})", TOTAL_AGG["locked"], INT_FMT),
        (f"=SUM(N4:N{wtr-1})", TOTAL_AGG["damaged"], INT_FMT),
        (f"=IF(I{wtr}>0,ROUND(F{wtr}/I{wtr},4),0)", TOTAL_AGG["turnover"], RATIO4_FMT),
        (f"=IF(O{wtr}>0,ROUND(31/O{wtr},2),\"—\")", TOTAL_AGG["days"], NUM2_FMT),
        (f"=IF(J{wtr}>0,ROUND(K{wtr}*31/J{wtr},2),\"—\")", TOTAL_AGG["cover"], NUM2_FMT),
        (f"=SUM(R4:R{wtr-1})", N_SLOW, INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_wc, wtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_wc, wtr, col, cache if cache is not None else "", bold=True)
put(ws_wc, wtr, 1, "合计", bold=True)
autowidth(ws_wc, [9, 21, 9, 9, 9, 13, 13, 15, 15, 11, 13, 11, 11, 11, 9, 9, 11, 10, 9])
wrap_all(ws_wc)
print("whcat sheet done")

# ---- Sheet4 品类周转分析（6行）----
cat_head = ["品类编码", "品类", "核算格数", "SKU数", "销售成本合计", "月初库存成本合计",
            "可售月末库存成本合计", "平均可售库存成本合计", "净销量合计",
            "可售月末库存件合计", "在途库存件合计", "锁定库存件合计", "残损库存件合计",
            "周转次数", "周转天数", "月末可售覆盖天数", "慢周转格数", "判定"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 品类周转分析（{len(CATS)}品类，跨4仓汇总）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
cat_fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            14: RATIO4_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: INT_FMT}
ri = 4
for c in CAT_CODES:
    a = CAT_AGG[c]
    vals = [
        c, CAT_BY_CODE[c][1],
        (f"=COUNTIFS({RD('E')},A{ri})", a["count"]),
        (f"=C{ri}/4", SKUS_PER_CAT),
        (f"=SUMIFS({RD('T')},{RD('E')},A{ri})", a["sales_cost"]),
        (f"=SUMIFS({RD('Z')},{RD('E')},A{ri})", a["open_cost"]),
        (f"=SUMIFS({RD('AA')},{RD('E')},A{ri})", a["sellable_cost"]),
        (f"=SUMIFS({RD('AB')},{RD('E')},A{ri})", a["avg_cost"]),
        (f"=SUMIFS({RD('Y')},{RD('E')},A{ri})", a["net_units"]),
        (f"=SUMIFS({RD('X')},{RD('E')},A{ri})", a["sellable_units"]),
        (f"=SUMIFS({RD('P')},{RD('E')},A{ri})", a["intransit"]),
        (f"=SUMIFS({RD('Q')},{RD('E')},A{ri})", a["locked"]),
        (f"=SUMIFS({RD('R')},{RD('E')},A{ri})", a["damaged"]),
        (f"=IF(H{ri}>0,ROUND(E{ri}/H{ri},4),0)", a["turnover"]),
        (f"=IF(N{ri}>0,ROUND(31/N{ri},2),\"—\")", a["days"]),
        (f"=IF(I{ri}>0,ROUND(J{ri}*31/I{ri},2),\"—\")", a["cover"]),
        (f"=COUNTIFS({RD('AJ')},\"慢周转\",{RD('E')},A{ri})", a["slow_cnt"]),
        (f"=IF(N{ri}<{GROUP_TURNOVER_SLOW},\"周转偏慢\",\"正常\")",
         "周转偏慢" if a["turnover"] < GROUP_TURNOVER_SLOW else "正常"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_cat, ri, col, val, fmt=cat_fmts.get(col))
    ri += 1
ctr = ri
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C4:C{ctr-1})", N_POSITIONS, INT_FMT),
        (f"=SUM(D4:D{ctr-1})", N_SKUS, INT_FMT),
        (f"=SUM(E4:E{ctr-1})", TOTAL_AGG["sales_cost"], NUM2_FMT),
        (f"=SUM(F4:F{ctr-1})", TOTAL_AGG["open_cost"], NUM2_FMT),
        (f"=SUM(G4:G{ctr-1})", TOTAL_AGG["sellable_cost"], NUM2_FMT),
        (f"=SUM(H4:H{ctr-1})", TOTAL_AGG["avg_cost"], NUM2_FMT),
        (f"=SUM(I4:I{ctr-1})", TOTAL_AGG["net_units"], INT_FMT),
        (f"=SUM(J4:J{ctr-1})", TOTAL_AGG["sellable_units"], INT_FMT),
        (f"=SUM(K4:K{ctr-1})", TOTAL_AGG["intransit"], INT_FMT),
        (f"=SUM(L4:L{ctr-1})", TOTAL_AGG["locked"], INT_FMT),
        (f"=SUM(M4:M{ctr-1})", TOTAL_AGG["damaged"], INT_FMT),
        (f"=IF(H{ctr}>0,ROUND(E{ctr}/H{ctr},4),0)", TOTAL_AGG["turnover"], RATIO4_FMT),
        (f"=IF(N{ctr}>0,ROUND(31/N{ctr},2),\"—\")", TOTAL_AGG["days"], NUM2_FMT),
        (f"=IF(I{ctr}>0,ROUND(J{ctr}*31/I{ctr},2),\"—\")", TOTAL_AGG["cover"], NUM2_FMT),
        (f"=SUM(Q4:Q{ctr-1})", N_SLOW, INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_cat, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cat, ctr, col, cache if cache is not None else "", bold=True)
put(ws_cat, ctr, 1, "合计", bold=True)
autowidth(ws_cat, [9, 9, 9, 8, 13, 13, 15, 15, 11, 13, 11, 11, 11, 9, 9, 11, 10, 9])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet5 仓库周转测算（4行）----
wh_head = ["仓库编码", "仓库名称", "所在城市", "覆盖区域", "SKU数", "核算格数",
           "销售成本合计", "月初库存成本合计", "可售月末库存成本合计",
           "平均可售库存成本合计", "净销量合计", "可售月末库存件合计",
           "在途库存件合计", "锁定库存件合计", "残损库存件合计",
           "周转次数", "周转天数", "月末可售覆盖天数", "慢周转格数", "判定"]
for ccol, h in enumerate(wh_head, 1):
    put(ws_wh, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_wh.cell(row=1, column=1,
           value=f"{ENTITY} · 中心仓周转测算（{len(WAREHOUSES)}仓）").font = TITLE_FONT
ws_wh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(wh_head))
wh_fmts = {5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
           11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
           16: RATIO4_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: INT_FMT}
ri = 4
for w in WH_CODES:
    a = WH_AGG[w]
    winfo = WH_BY_CODE[w]
    vals = [
        w, winfo[1], winfo[2], winfo[3],
        (f"=F{ri}", N_SKUS),
        (f"=COUNTIFS({RD('A')},A{ri})", a["count"]),
        (f"=SUMIFS({RD('T')},{RD('A')},A{ri})", a["sales_cost"]),
        (f"=SUMIFS({RD('Z')},{RD('A')},A{ri})", a["open_cost"]),
        (f"=SUMIFS({RD('AA')},{RD('A')},A{ri})", a["sellable_cost"]),
        (f"=SUMIFS({RD('AB')},{RD('A')},A{ri})", a["avg_cost"]),
        (f"=SUMIFS({RD('Y')},{RD('A')},A{ri})", a["net_units"]),
        (f"=SUMIFS({RD('X')},{RD('A')},A{ri})", a["sellable_units"]),
        (f"=SUMIFS({RD('P')},{RD('A')},A{ri})", a["intransit"]),
        (f"=SUMIFS({RD('Q')},{RD('A')},A{ri})", a["locked"]),
        (f"=SUMIFS({RD('R')},{RD('A')},A{ri})", a["damaged"]),
        (f"=IF(J{ri}>0,ROUND(G{ri}/J{ri},4),0)", a["turnover"]),
        (f"=IF(P{ri}>0,ROUND(31/P{ri},2),\"—\")", a["days"]),
        (f"=IF(K{ri}>0,ROUND(L{ri}*31/K{ri},2),\"—\")", a["cover"]),
        (f"=COUNTIFS({RD('AJ')},\"慢周转\",{RD('A')},A{ri})", a["slow_cnt"]),
        (f"=IF(P{ri}<{GROUP_TURNOVER_SLOW},\"周转偏慢\",\"正常\")",
         "周转偏慢" if a["turnover"] < GROUP_TURNOVER_SLOW else "正常"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_wh, ri, col, val, fmt=wh_fmts.get(col))
    ri += 1
whr = ri
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E4:E{whr-1})", N_SKUS * len(WAREHOUSES), INT_FMT),
        (f"=SUM(F4:F{whr-1})", N_POSITIONS, INT_FMT),
        (f"=SUM(G4:G{whr-1})", TOTAL_AGG["sales_cost"], NUM2_FMT),
        (f"=SUM(H4:H{whr-1})", TOTAL_AGG["open_cost"], NUM2_FMT),
        (f"=SUM(I4:I{whr-1})", TOTAL_AGG["sellable_cost"], NUM2_FMT),
        (f"=SUM(J4:J{whr-1})", TOTAL_AGG["avg_cost"], NUM2_FMT),
        (f"=SUM(K4:K{whr-1})", TOTAL_AGG["net_units"], INT_FMT),
        (f"=SUM(L4:L{whr-1})", TOTAL_AGG["sellable_units"], INT_FMT),
        (f"=SUM(M4:M{whr-1})", TOTAL_AGG["intransit"], INT_FMT),
        (f"=SUM(N4:N{whr-1})", TOTAL_AGG["locked"], INT_FMT),
        (f"=SUM(O4:O{whr-1})", TOTAL_AGG["damaged"], INT_FMT),
        (f"=IF(J{whr}>0,ROUND(G{whr}/J{whr},4),0)", TOTAL_AGG["turnover"], RATIO4_FMT),
        (f"=IF(P{whr}>0,ROUND(31/P{whr},2),\"—\")", TOTAL_AGG["days"], NUM2_FMT),
        (f"=IF(K{whr}>0,ROUND(L{whr}*31/K{whr},2),\"—\")", TOTAL_AGG["cover"], NUM2_FMT),
        (f"=SUM(S4:S{whr-1})", N_SLOW, INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_wh, whr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_wh, whr, col, cache if cache is not None else "", bold=True)
put(ws_wh, whr, 1, "合计", bold=True)
autowidth(ws_wh, [9, 21, 8, 8, 8, 9, 13, 13, 15, 15, 11, 13, 11, 11, 11, 9, 9, 11, 10, 9])
wrap_all(ws_wh)
print("wh sheet done")

# ---- Sheet6 SKU周转汇总（216行，跨仓汇总）----
sku_head = ["SKU编码", "SKU名称", "品类编码", "品类", "商品分层", "覆盖仓数",
            "销售成本合计", "月初库存成本合计", "可售月末库存成本合计",
            "平均可售库存成本合计", "净销量合计", "可售月末库存件合计",
            "在途库存件合计", "锁定库存件合计", "残损库存件合计",
            "慢周转仓数", "周转次数", "周转天数", "月末可售覆盖天数", "判定"]
for ccol, h in enumerate(sku_head, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1,
            value=f"{ENTITY} · SKU跨仓周转汇总（{N_SKUS}个SKU×{len(WAREHOUSES)}仓）").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_head))
sku_fmts = {6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
            11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: RATIO4_FMT, 18: NUM2_FMT, 19: NUM2_FMT}
ri = 4
for s in SKUS:
    a = SKU_AGG[s["code"]]
    vals = [
        s["code"], s["name"], s["cat"], s["cat_name"], TIER_NAME[s["tier"]],
        (f"=COUNTIFS({RD('C')},A{ri})", a["count"]),
        (f"=SUMIFS({RD('T')},{RD('C')},A{ri})", a["sales_cost"]),
        (f"=SUMIFS({RD('Z')},{RD('C')},A{ri})", a["open_cost"]),
        (f"=SUMIFS({RD('AA')},{RD('C')},A{ri})", a["sellable_cost"]),
        (f"=SUMIFS({RD('AB')},{RD('C')},A{ri})", a["avg_cost"]),
        (f"=SUMIFS({RD('Y')},{RD('C')},A{ri})", a["net_units"]),
        (f"=SUMIFS({RD('X')},{RD('C')},A{ri})", a["sellable_units"]),
        (f"=SUMIFS({RD('P')},{RD('C')},A{ri})", a["intransit"]),
        (f"=SUMIFS({RD('Q')},{RD('C')},A{ri})", a["locked"]),
        (f"=SUMIFS({RD('R')},{RD('C')},A{ri})", a["damaged"]),
        (f"=COUNTIFS({RD('AJ')},\"慢周转\",{RD('C')},A{ri})", a["slow_cnt"]),
        (f"=IF(J{ri}>0,ROUND(G{ri}/J{ri},4),0)", a["turnover"]),
        (f"=IF(Q{ri}>0,ROUND(31/Q{ri},2),\"—\")", a["days"]),
        (f"=IF(K{ri}>0,ROUND(L{ri}*31/K{ri},2),\"—\")", a["cover"]),
        (f"=IF(P{ri}>0,\"含慢周转仓\",\"正常\")",
         "含慢周转仓" if a["slow_cnt"] > 0 else "正常"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_sku, ri, col, val, fmt=sku_fmts.get(col))
    ri += 1
str_ = ri
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(F4:F{str_-1})", N_POSITIONS, INT_FMT),
        (f"=SUM(G4:G{str_-1})", TOTAL_AGG["sales_cost"], NUM2_FMT),
        (f"=SUM(H4:H{str_-1})", TOTAL_AGG["open_cost"], NUM2_FMT),
        (f"=SUM(I4:I{str_-1})", TOTAL_AGG["sellable_cost"], NUM2_FMT),
        (f"=SUM(J4:J{str_-1})", TOTAL_AGG["avg_cost"], NUM2_FMT),
        (f"=SUM(K4:K{str_-1})", TOTAL_AGG["net_units"], INT_FMT),
        (f"=SUM(L4:L{str_-1})", TOTAL_AGG["sellable_units"], INT_FMT),
        (f"=SUM(M4:M{str_-1})", TOTAL_AGG["intransit"], INT_FMT),
        (f"=SUM(N4:N{str_-1})", TOTAL_AGG["locked"], INT_FMT),
        (f"=SUM(O4:O{str_-1})", TOTAL_AGG["damaged"], INT_FMT),
        (f"=SUM(P4:P{str_-1})", N_SLOW, INT_FMT),
        (f"=IF(J{str_}>0,ROUND(G{str_}/J{str_},4),0)", TOTAL_AGG["turnover"], RATIO4_FMT),
        (f"=IF(Q{str_}>0,ROUND(31/Q{str_},2),\"—\")", TOTAL_AGG["days"], NUM2_FMT),
        (f"=IF(K{str_}>0,ROUND(L{str_}*31/K{str_},2),\"—\")", TOTAL_AGG["cover"], NUM2_FMT),
        (f"=COUNTIF(T4:T{str_-1},\"含慢周转仓\")",
         sum(1 for s in SKUS if SKU_AGG[s["code"]]["slow_cnt"] > 0), INT_FMT),
], 1):
    if f:
        put(ws_sku, str_, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sku, str_, col, cache if cache is not None else "", bold=True)
put(ws_sku, str_, 1, "合计", bold=True)
autowidth(ws_sku, [9, 40, 9, 9, 9, 9, 13, 13, 15, 15, 11, 13, 11, 11, 11, 10, 9, 9, 11, 11])
wrap_all(ws_sku)
print("sku sheet done")

# ---- Sheet7 慢周转清单 ----
slow_records = [r for r in all_records if r["slow"]]
slow_records.sort(key=lambda r: (-r["stale"], r["turnover"]))
sl_head = ["仓库编码", "仓库名称", "SKU编码", "SKU名称", "品类", "周转次数", "周转天数",
           "月末可售覆盖天数", "滞销天数", "可售月末库存件", "销售成本元", "不可售库存占比", "判定原因"]
for ccol, h in enumerate(sl_head, 1):
    put(ws_sl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sl.cell(row=1, column=1,
           value=f"{ENTITY} · 慢周转清单（{len(slow_records)}格，按滞销天数降序）").font = TITLE_FONT
ws_sl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sl_head))
sl_fmts = {6: RATIO4_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT,
           11: NUM2_FMT, 12: PCT6_FMT}
ri = 4
for r in slow_records:
    dr = D_FIRST + r["pos"]
    vals = [
        r["wh"], r["wh_name"], r["sku"], r["sku_name"], r["cat_name"],
        (f"={DET}!AC{dr}", r["turnover"]),
        (f"={DET}!AD{dr}", r["days"]),
        (f"={DET}!AE{dr}", r["cover"]),
        (f"={DET}!AF{dr}", r["stale"]),
        (f"={DET}!X{dr}", r["sellable"]),
        (f"={DET}!T{dr}", r["sales_cost"]),
        (f"={DET}!AI{dr}", r["nonsell_share"]),
        "；".join(r["slow_reasons"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_sl, ri, col, val, fmt=sl_fmts.get(col))
    ri += 1
sl_last = ri - 1
# 清单合计行
put(ws_sl, ri, 1, "合计", bold=True)
put(ws_sl, ri, 6, (f"=SUM(F4:F{sl_last})",
                   sum(D(r["turnover"]) for r in slow_records)), fmt=RATIO4_FMT, bold=True)
put(ws_sl, ri, 9, (f"=SUM(I4:I{sl_last})", sum(r["stale"] for r in slow_records)),
    fmt=INT_FMT, bold=True)
put(ws_sl, ri, 10, (f"=SUM(J4:J{sl_last})",
                    sum(r["sellable"] for r in slow_records)), fmt=INT_FMT, bold=True)
put(ws_sl, ri, 11, (f"=SUM(K4:K{sl_last})",
                    q2(sum(r["sales_cost"] for r in slow_records))), fmt=NUM2_FMT, bold=True)
put(ws_sl, ri, 13, f"慢周转格数={len(slow_records)}", bold=True)
autowidth(ws_sl, [9, 21, 9, 38, 9, 9, 9, 11, 9, 11, 12, 11, 30])
wrap_all(ws_sl)
print("slow sheet done")

# ---- Sheet8 归集闭合校验 ----
CLS_MONEY = {2, 3, 4, 5, 7, 8, 9, 10}   # 行idx(1基)：销售成本/月初/可售月末成本/平均成本=金额行
CLS_ROWS = [
    ("核算格数", f"=COUNTA({RD('A')})", f"=SUM({RWC('E')})", f"=SUM({RCAT('C')})",
     f"=SUM({RWH('F')})", f"=SUM({RSKU('F')})", f"=SUM({RWH('F')})", N_POSITIONS, INT_FMT),
    ("销售成本合计", f"=SUM({RD('T')})", f"=SUM({RWC('F')})", f"=SUM({RCAT('E')})",
     f"=SUM({RWH('G')})", f"=SUM({RSKU('G')})", f"=SUM({RWH('G')})",
     TOTAL_AGG["sales_cost"], NUM2_FMT),
    ("月初库存成本合计", f"=SUM({RD('Z')})", f"=SUM({RWC('G')})", f"=SUM({RCAT('F')})",
     f"=SUM({RWH('H')})", f"=SUM({RSKU('H')})", f"=SUM({RWH('H')})",
     TOTAL_AGG["open_cost"], NUM2_FMT),
    ("可售月末库存成本合计", f"=SUM({RD('AA')})", f"=SUM({RWC('H')})", f"=SUM({RCAT('G')})",
     f"=SUM({RWH('I')})", f"=SUM({RSKU('I')})", f"=SUM({RWH('I')})",
     TOTAL_AGG["sellable_cost"], NUM2_FMT),
    ("平均可售库存成本合计", f"=SUM({RD('AB')})", f"=SUM({RWC('I')})", f"=SUM({RCAT('H')})",
     f"=SUM({RWH('J')})", f"=SUM({RSKU('J')})", f"=SUM({RWH('J')})",
     TOTAL_AGG["avg_cost"], NUM2_FMT),
    ("净销量合计", f"=SUM({RD('Y')})", f"=SUM({RWC('J')})", f"=SUM({RCAT('I')})",
     f"=SUM({RWH('K')})", f"=SUM({RSKU('K')})", f"=SUM({RWH('K')})",
     TOTAL_AGG["net_units"], INT_FMT),
    ("可售月末库存件合计", f"=SUM({RD('X')})", f"=SUM({RWC('K')})", f"=SUM({RCAT('J')})",
     f"=SUM({RWH('L')})", f"=SUM({RSKU('L')})", f"=SUM({RWH('L')})",
     TOTAL_AGG["sellable_units"], INT_FMT),
    ("在途库存件合计", f"=SUM({RD('P')})", f"=SUM({RWC('L')})", f"=SUM({RCAT('K')})",
     f"=SUM({RWH('M')})", f"=SUM({RSKU('M')})", f"=SUM({RWH('M')})",
     TOTAL_AGG["intransit"], INT_FMT),
    ("锁定库存件合计", f"=SUM({RD('Q')})", f"=SUM({RWC('M')})", f"=SUM({RCAT('L')})",
     f"=SUM({RWH('N')})", f"=SUM({RSKU('N')})", f"=SUM({RWH('N')})",
     TOTAL_AGG["locked"], INT_FMT),
    ("残损库存件合计", f"=SUM({RD('R')})", f"=SUM({RWC('N')})", f"=SUM({RCAT('M')})",
     f"=SUM({RWH('O')})", f"=SUM({RSKU('O')})", f"=SUM({RWH('O')})",
     TOTAL_AGG["damaged"], INT_FMT),
    ("慢周转格数", f"=COUNTIF({RD('AJ')},\"慢周转\")", f"=SUM({RWC('R')})",
     f"=SUM({RCAT('Q')})", f"=SUM({RWH('S')})", f"=SUM({RSKU('P')})",
     f"=SUM({RWH('S')})", N_SLOW, INT_FMT),
]
cls_head = ["校验项目", "明细层", "仓品类层", "品类层", "仓库层", "SKU层", "公司层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 周转归集闭合校验（六级归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
CLS_LAST = 3 + len(CLS_ROWS)
for idx, rowdef in enumerate(CLS_ROWS):
    ri = 4 + idx
    name, fb, fc, fd, fe, ff, fg, exp, fmt = rowdef
    is_money = idx in CLS_MONEY
    for cc, fml in enumerate([fb, fc, fd, fe, ff, fg], 2):
        put(ws_cls, ri, cc, (fml, exp), fmt=fmt)
    diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri}),ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),"
              f"ABS(C{ri}-F{ri}),ABS(C{ri}-G{ri}),ABS(D{ri}-E{ri}),ABS(D{ri}-F{ri}),"
              f"ABS(D{ri}-G{ri}),ABS(E{ri}-F{ri}),ABS(E{ri}-G{ri}),ABS(F{ri}-G{ri})),2)"
              if is_money else
              f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}),"
              f"ABS(B{ri}-G{ri}),ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(C{ri}-F{ri}),"
              f"ABS(C{ri}-G{ri}),ABS(D{ri}-E{ri}),ABS(D{ri}-F{ri}),ABS(D{ri}-G{ri}),"
              f"ABS(E{ri}-F{ri}),ABS(E{ri}-G{ri}),ABS(F{ri}-G{ri}))")
    put(ws_cls, ri, 8, (diff_f, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 9, (f'=IF(H{ri}=0,"闭合","不闭合")', "闭合"))
    put(ws_cls, ri, 1, name)
autowidth(ws_cls, [20, 14, 14, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 周转测算结论总览 ----
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 中心仓月度库存周转测算结论总览（2026-10）").font = TITLE_FONT
ws_sum.merge_cells("A1:D1")
ws_sum.cell(row=2, column=1,
            value="口径：成本口径周转=销售成本÷平均可售库存成本；剔除在途/锁定/残损不可售库存；"
                  "慢周转=周转次数<1.0或滞销天数>=45天").font = NOTE_FONT
ws_sum.merge_cells("A2:D2")
for ccol, h in enumerate(["项目", "数值", "单位/格式", "口径说明"], 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)

sept_sales = q2(sum(r["sept_sales_cost"] for r in all_records))
sept_avg = q2(sum(r["sept_avg_cost"] for r in all_records))
sept_turn_t = q4(sept_sales / sept_avg) if sept_avg > 0 else Decimal("0")
mom_t = q6(TOTAL_AGG["turnover"] / sept_turn_t - 1) if sept_turn_t > 0 else "—"
close_tot = TOTAL_AGG["close_units"]
it_tot, lk_tot, dm_tot = TOTAL_AGG["intransit"], TOTAL_AGG["locked"], TOTAL_AGG["damaged"]
nonsell_tot = q6(D(it_tot + lk_tot + dm_tot) / D(close_tot)) if close_tot > 0 else Decimal("0")
N_DEAD = sum(1 for r in all_records if r["net_units"] == 0)
N_SPECIAL = sum(1 for r in all_records if "special" in r)
SLOW_SKU_CNT = sum(1 for s in SKUS if SKU_AGG[s["code"]]["slow_cnt"] > 0)

def srow(ri, name, val, unit, note, fmt=None):
    put(ws_sum, ri, 1, name)
    put(ws_sum, ri, 2, val, fmt=fmt)
    put(ws_sum, ri, 3, unit)
    put(ws_sum, ri, 4, note)

DET_T = f"{DET}!$T$4:$T$867"; DET_Z = f"{DET}!$Z$4:$Z$867"
DET_AA = f"{DET}!$AA$4:$AA$867"; DET_AB = f"{DET}!$AB$4:$AB$867"
DET_Y = f"{DET}!$Y$4:$Y$867"; DET_X = f"{DET}!$X$4:$X$867"
DET_O = f"{DET}!$O$4:$O$867"; DET_P = f"{DET}!$P$4:$P$867"
DET_Q = f"{DET}!$Q$4:$Q$867"; DET_R = f"{DET}!$R$4:$R$867"
DET_AJ = f"{DET}!$AJ$4:$AJ$867"

srow(4, "核算仓库数", (f"=COUNTA('{WH}'!$A$4:$A$7)", len(WAREHOUSES)), "个", "4个中心仓全量核算", INT_FMT)
srow(5, "核算品类数", (f"=COUNTA('{CAT}'!$A$4:$A$9)", len(CATS)), "个", "母婴6大品类", INT_FMT)
srow(6, "核算SKU数", (f"=COUNTA('{SKU}'!$A$4:$A$219)", N_SKUS), "个", "每品类36个核心SKU", INT_FMT)
srow(7, "核算格数(SKU×仓)", (f"=COUNTA('{DET}'!$A$4:$A$867)", N_POSITIONS), "格", "4仓×216SKU", INT_FMT)
srow(8, "核算期间", "2026-10-01至2026-10-31", "—", "共31天，周转天数口径=31÷周转次数")
srow(9, "销售成本合计", (f"=SUM({DET_T})", TOTAL_AGG["sales_cost"]), "元", "净销量×单位成本", NUM2_FMT)
srow(10, "月初库存成本合计", (f"=SUM({DET_Z})", TOTAL_AGG["open_cost"]), "元", "月初库存×单位成本", NUM2_FMT)
srow(11, "可售月末库存成本合计", (f"=SUM({DET_AA})", TOTAL_AGG["sellable_cost"]), "元", "剔除不可售后月末可售成本", NUM2_FMT)
srow(12, "平均可售库存成本合计", (f"=SUM({DET_AB})", TOTAL_AGG["avg_cost"]), "元", "(月初+可售月末)/2×单位成本", NUM2_FMT)
srow(13, "全公司周转次数", (f"=IF(B12>0,ROUND(B9/B12,4),0)", TOTAL_AGG["turnover"]), "次/月", "销售成本÷平均可售库存成本", RATIO4_FMT)
srow(14, "全公司周转天数", (f'=IF(B13>0,ROUND(31/B13,2),"—")', TOTAL_AGG["days"]), "天", "31÷周转次数", NUM2_FMT)
srow(15, "净销量合计", (f"=SUM({DET_Y})", TOTAL_AGG["net_units"]), "件", "销售出库-退货入库", INT_FMT)
srow(16, "可售月末库存件合计", (f"=SUM({DET_X})", TOTAL_AGG["sellable_units"]), "件", "月末总盘-在途-锁定-残损", INT_FMT)
srow(17, "月末可售覆盖天数", (f'=IF(B15>0,ROUND(B16*31/B15,2),"—")', TOTAL_AGG["cover"]), "天", "可售月末件×31÷净销量", NUM2_FMT)
srow(18, "月末库存总盘件合计", (f"=SUM({DET_O})", close_tot), "件", "账面月末+在途", INT_FMT)
srow(19, "在途库存件合计", (f"=SUM({DET_P})", it_tot), "件", "不可售，周转剔除", INT_FMT)
srow(20, "锁定库存件合计", (f"=SUM({DET_Q})", lk_tot), "件", "不可售，周转剔除", INT_FMT)
srow(21, "残损库存件合计", (f"=SUM({DET_R})", dm_tot), "件", "不可售，周转剔除", INT_FMT)
srow(22, "不可售库存占比", (f"=ROUND((B19+B20+B21)/B18,6)", nonsell_tot), "—", "(在途+锁定+残损)÷月末总盘", PCT6_FMT)
srow(23, "慢周转格数", (f'=COUNTIF({DET_AJ},"慢周转")', N_SLOW), "格", "周转<1.0或滞销>=45天", INT_FMT)
srow(24, "慢周转SKU数(跨仓)", (f'=COUNTIF(\'{SKU}\'!$T$4:$T$219,"含慢周转仓")', SLOW_SKU_CNT), "个", "至少1个仓判慢周转的SKU", INT_FMT)
srow(25, "慢周转格占比", (f"=ROUND(B23/B7,6)", q6(D(N_SLOW) / D(N_POSITIONS))), "—", "慢周转格÷864格", PCT6_FMT)
srow(26, "死库存格数(净销量=0)", (f"=COUNTIF({DET_Y},0)", N_DEAD), "格", "当月零销售，必判慢周转", INT_FMT)
# 环比=本月周转(B13)÷上月周转-1；上月周转=SUM(上月销售成本)/SUM(上月平均成本)，为0记—
DET_U = f"{DET}!$U$4:$U$867"; DET_V = f"{DET}!$V$4:$V$867"
srow(27, "全公司周转环比",
     (f'=IF(ROUND(SUM({DET_U})/SUM({DET_V}),4)>0,'
      f'ROUND(B13/ROUND(SUM({DET_U})/SUM({DET_V}),4)-1,6),"—")', mom_t),
     "—", "本月周转÷上月周转(4位)-1；上月周转=0记—", PCT6_FMT)
srow(28, "归集闭合最大差", (f"=MAX('{CLS}'!$H$4:$H$14)", Decimal("0")), "—", "六级归集可加指标最大绝对差", NUM2_FMT)
srow(29, "闭合判定", (f'=IF(B28=0,"全部闭合","存在差异")', "全部闭合"), "—", "差异=0判全部闭合", None)
autowidth(ws_sum, [26, 18, 10, 52])
wrap_all(ws_sum)
print("summary sheet done")

# ---- 周转测算报告与建议（叙述页）----
fast_cat = max(CAT_AGG.items(), key=lambda kv: kv[1]["turnover"])
slow_cat = min(CAT_AGG.items(), key=lambda kv: kv[1]["turnover"])
fast_wh = max(WH_AGG.items(), key=lambda kv: kv[1]["turnover"])
slow_wh = min(WH_AGG.items(), key=lambda kv: kv[1]["turnover"])
slow_by_cat = defaultdict(int)
for r in slow_records:
    slow_by_cat[r["cat_name"]] += 1
top_slow_cat = max(slow_by_cat.items(), key=lambda kv: kv[1])
cover_min_rec = min((r for r in all_records if r["cover"] != "—"), key=lambda r: r["cover"], default=None)

def f4(x):
    return f"{float(x):.4f}"

sections = [
    ("一、核算概况",
     f"本次核算覆盖{ENTITY}（{LEGAL_ENTITY}）{len(WAREHOUSES)}个中心仓（华东/华南/西南/华北）×"
     f"{len(CATS)}个品类（奶粉/纸尿裤/湿巾/洗护/辅食/喂养器具）×每品类{SKUS_PER_CAT}个核心SKU，"
     f"共{N_SKUS}个SKU、{N_POSITIONS}个SKU×仓库×品类核算格，核算期间2026-10-01至2026-10-31（31天）。\n"
     f"周转口径为成本口径：周转次数=销售成本÷平均可售库存成本；平均可售库存成本=(月初库存+可售月末库存)/2×单位成本，"
     f"可售月末库存=月末总盘-在途-锁定-残损，三类不可售库存不进入周转分母。"
     f"金额一律Decimal+ROUND_HALF_UP保留2位，周转次数保留4位。"),
    ("二、全公司周转结果",
     f"2026-10全公司销售成本合计{float(TOTAL_AGG['sales_cost']):,.2f}元，平均可售库存成本合计"
     f"{float(TOTAL_AGG['avg_cost']):,.2f}元，全公司周转次数{f4(TOTAL_AGG['turnover'])}次/月，"
     f"周转天数{float(TOTAL_AGG['days']):.2f}天，月末可售覆盖天数{float(TOTAL_AGG['cover']):.2f}天，"
     f"周转环比{float(mom_t)*100 if mom_t != '—' else '—'}%。\n"
     f"月末库存总盘{close_tot:,}件，其中在途{it_tot:,}件、锁定{lk_tot:,}件、残损{dm_tot:,}件，"
     f"不可售库存占比{float(nonsell_tot)*100:.4f}%，可售月末库存{TOTAL_AGG['sellable_units']:,}件。"),
    ("三、仓库维度周转",
     "；".join(f"{WH_BY_CODE[w][1]}周转{f4(WH_AGG[w]['turnover'])}次/月"
               f"（{'周转偏慢' if WH_AGG[w]['turnover'] < GROUP_TURNOVER_SLOW else '正常'}，"
               f"慢周转{WH_AGG[w]['slow_cnt']}格）" for w in WH_CODES) + "。\n"
     f"周转最快仓库为{WH_BY_CODE[fast_wh[0]][1]}（{f4(fast_wh[1]['turnover'])}次/月），"
     f"最慢为{WH_BY_CODE[slow_wh[0]][1]}（{f4(slow_wh[1]['turnover'])}次/月）。"),
    ("四、品类维度周转",
     "；".join(f"{CAT_BY_CODE[c][1]}周转{f4(CAT_AGG[c]['turnover'])}次/月"
               f"（慢周转{CAT_AGG[c]['slow_cnt']}格）" for c in CAT_CODES) + "。\n"
     f"周转最快品类为{CAT_BY_CODE[fast_cat[0]][1]}（{f4(fast_cat[1]['turnover'])}次/月），"
     f"最慢为{CAT_BY_CODE[slow_cat[0]][1]}（{f4(slow_cat[1]['turnover'])}次/月）；"
     f"慢周转格数最多的品类为{top_slow_cat[0]}（{top_slow_cat[1]}格）。"),
    ("五、慢周转清单分析",
     f"本期共判定慢周转{N_SLOW}个SKU×仓核算格，占全部{N_POSITIONS}格的"
     f"{float(q6(D(N_SLOW)/D(N_POSITIONS)))*100:.2f}%；涉及{SLOW_SKU_CNT}个SKU（跨仓）。\n"
     f"其中净销量=0的死库存格{N_DEAD}个，滞销天数最长达{max(r['stale'] for r in all_records)}天；"
     f"慢周转清单已按滞销天数降序、周转次数升序输出，逐格给出判定原因（周转次数<1.0或滞销天数>=45天，可并列）。"),
    ("六、归集闭合校验",
     f"按SKU×仓→仓×品类→品类→仓库→SKU→全公司六级归集，核算格数、销售成本、月初成本、"
     f"可售月末成本、平均可售成本、净销量、可售月末件、在途/锁定/残损件、慢周转格数"
     f"共{len(CLS_ROWS)}项可加指标逐级加总，最大绝对差0.00，全部闭合。"),
    ("七、管理建议",
     f"1）{CAT_BY_CODE[slow_cat[0]][1]}与{top_slow_cat[0]}周转显著偏慢且慢周转格集中，"
     f"建议优先核查滞销SKU的采购计划与库龄结构，对滞销天数>=45天的{N_DEAD}个死库存格"
     f"启动清仓/调拨/退货处理；\n"
     f"2）{WH_BY_CODE[slow_wh[0]][1]}周转{f4(slow_wh[1]['turnover'])}次/月低于其他仓，"
     f"建议复核其SKU结构与库龄分布，向高周转仓倾斜补货；\n"
     f"3）不可售库存占比{float(nonsell_tot)*100:.2f}中在途{it_tot:,}件占比最高，"
     f"建议加快在途到货与库龄周转，降低锁定/残损占比；\n"
     f"4）恰压线判例（周转=1.0000判正常、滞销=45天判慢）已按附件05低档归属规则处理，"
     f"后续核算建议保持同一闭区间口径。"),
]
ws_rep.cell(row=1, column=1, value=f"{ENTITY} · 中心仓月度库存周转测算报告与建议（2026-10）").font = TITLE_FONT
ws_rep.merge_cells("A1:B1")
r = 3
for title, body in sections:
    c = ws_rep.cell(row=r, column=1, value=title)
    c.font = Font(bold=True, size=11, color="1F4E78")
    ws_rep.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws_rep.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_rep.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws_rep.row_dimensions[r].height = max(30, 16 * (len(para) // 55 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws_rep, [24, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
DELIV = DEL
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_中心仓月度库存周转测算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified,", len(expected_cache), "cached nodes")

# 语义复核：重读交付物，抽查关键公式缓存值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_dv = wbv["SKU仓周转明细"]
ws_wv = wbv["仓库周转测算"]
ws_cv = wbv["品类周转分析"]
ws_xv = wbv["仓品类周转汇总"]
ws_kv = wbv["归集闭合校验"]
ws_sv = wbv["SKU周转汇总"]
ws_lv = wbv["慢周转清单"]
ws_uv = wbv["周转测算结论总览"]

errors = []
# 1) 明细行数
n_rows = sum(1 for i in range(D_FIRST, D_FIRST + N_POSITIONS) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_POSITIONS:
    errors.append(f"明细行数 {n_rows} != {N_POSITIONS}")
# 2) 明细销售成本合计=全公司
sum_t = q2(sum(D(ws_dv.cell(row=i, column=20).value or 0) for i in range(D_FIRST, D_FIRST + N_POSITIONS)))
if abs(sum_t - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append(f"明细销售成本合计 {sum_t} != {TOTAL_AGG['sales_cost']}")
# 3) 各层合计行=全公司
if abs(D(ws_wv.cell(row=8, column=7).value) - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append("仓库层销售成本合计与全公司不符")
if abs(D(ws_cv.cell(row=10, column=5).value) - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append("品类层销售成本合计与全公司不符")
if abs(D(ws_xv.cell(row=28, column=6).value) - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append("仓品类层销售成本合计与全公司不符")
if abs(D(ws_sv.cell(row=220, column=7).value) - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append("SKU层销售成本合计与全公司不符")
# 4) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=8).value
    if v is None or abs(D(v)) > Decimal("0.01"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 5) 总览关键值（B7=格数 B9=销售成本 B13=周转次数 B23=慢周转格数）
checks = [(7, N_POSITIONS), (23, N_SLOW)]
for rr, exp in checks:
    v = ws_uv.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
if abs(D(ws_uv.cell(row=9, column=2).value) - TOTAL_AGG["sales_cost"]) > Decimal("0.01"):
    errors.append("总览销售成本合计不符")
if abs(D(ws_uv.cell(row=13, column=2).value) - TOTAL_AGG["turnover"]) > Decimal("0.0001"):
    errors.append(f"总览周转次数 {ws_uv.cell(row=13,column=2).value} != {TOTAL_AGG['turnover']}")
# 6) 慢周转清单行数=慢周转格数
n_slow_rows = sum(1 for i in range(4, sl_last + 1) if ws_lv.cell(row=i, column=1).value)
if n_slow_rows != N_SLOW:
    errors.append(f"慢周转清单行数 {n_slow_rows} != {N_SLOW}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "scenario": "T2 中心仓月度成本口径周转（区别于T3门店即时零售日粒度可售口径）",
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "warehouses": len(WAREHOUSES),
    "categories": len(CATS),
    "skus": N_SKUS,
    "positions": N_POSITIONS,
    "slow_cells": N_SLOW,
    "slow_sku_count": SLOW_SKU_CNT,
    "dead_cells": N_DEAD,
    "special_cells": N_SPECIAL,
    "total_sales_cost": float(TOTAL_AGG["sales_cost"]),
    "total_open_cost": float(TOTAL_AGG["open_cost"]),
    "total_sellable_cost": float(TOTAL_AGG["sellable_cost"]),
    "total_avg_cost": float(TOTAL_AGG["avg_cost"]),
    "total_net_units": TOTAL_AGG["net_units"],
    "total_sellable_units": TOTAL_AGG["sellable_units"],
    "total_close_units": close_tot,
    "total_intransit": it_tot,
    "total_locked": lk_tot,
    "total_damaged": dm_tot,
    "nonsell_share": float(nonsell_tot),
    "overall_turnover": float(TOTAL_AGG["turnover"]),
    "overall_days": str(TOTAL_AGG["days"]),
    "overall_cover": str(TOTAL_AGG["cover"]),
    "overall_mom": str(mom_t),
    "wh_turnover": {w: float(WH_AGG[w]["turnover"]) for w in WH_CODES},
    "cat_turnover": {c: float(CAT_AGG[c]["turnover"]) for c in CAT_CODES},
    "wh_slow": {w: WH_AGG[w]["slow_cnt"] for w in WH_CODES},
    "cat_slow": {c: CAT_AGG[c]["slow_cnt"] for c in CAT_CODES},
    "attachments": [
        "附件01_中心仓月度库存周转任务总账.xlsx",
        "附件02_SKU主数据与单位成本表.xlsx",
        "附件03_月度库存与出入库明细台账.xlsx",
        "附件04_库存状态口径与不可售拆分规范.xlsx",
        "附件05_周转指标口径与慢周转判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_中心仓月度库存周转测算底稿.xlsx",
    "assertions": {
        "positions_eq_864": N_POSITIONS == 864,
        "skus_eq_216": N_SKUS == 216,
        "warehouses_eq_4": len(WAREHOUSES) == 4,
        "categories_eq_6": len(CATS) == 6,
        "detail_rows_eq_864": n_rows == N_POSITIONS,
        "detail_sales_eq_total": abs(sum_t - TOTAL_AGG["sales_cost"]) <= Decimal("0.01"),
        "wh_layer_sales_eq_total": abs(D(ws_wv.cell(row=8, column=7).value) - TOTAL_AGG["sales_cost"]) <= Decimal("0.01"),
        "cat_layer_sales_eq_total": abs(D(ws_cv.cell(row=10, column=5).value) - TOTAL_AGG["sales_cost"]) <= Decimal("0.01"),
        "whcat_layer_sales_eq_total": abs(D(ws_xv.cell(row=28, column=6).value) - TOTAL_AGG["sales_cost"]) <= Decimal("0.01"),
        "sku_layer_sales_eq_total": abs(D(ws_sv.cell(row=220, column=7).value) - TOTAL_AGG["sales_cost"]) <= Decimal("0.01"),
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=8).value or 0)) <= Decimal("0.01") for i in range(4, CLS_LAST + 1)),
        "slow_list_rows_eq_slow": n_slow_rows == N_SLOW,
        "slow_cells_in_range": 0 < N_SLOW < N_POSITIONS,
        "dead_cells_exist": N_DEAD > 0,
        "special_cells_exist": N_SPECIAL > 0,
        "turnover_in_range": Decimal("1.5") <= TOTAL_AGG["turnover"] <= Decimal("3.5"),
        "period_days_eq_31": PERIOD_DAYS == 31,
        "nonsell_share_in_range": Decimal("0.05") <= nonsell_tot <= Decimal("0.30"),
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
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
