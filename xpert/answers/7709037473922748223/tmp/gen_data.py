#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037473922748223 需求预测工作流 > 清洗商品销量历史（P2，meta_hit=false）
场景：棉朵BloomBaby 2023-01~2025-12 共36个月、10个SKU的月度销量历史清洗，处理缺失值
      （断货期/新品爬坡/系统漏采）、异常值（录入错误/一次性大单）、退货冲正与口径还原
      （毛销vs净销、件数vs金额），输出清洗后基线序列+清洗规则命中台账。
      设计边界判例：缺失值填充策略分歧、异常值阈值恰压线、退货率异常月冲正。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037473922748223"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2023-2025三年销量清洗"
CLEAN_DATE = date(2026, 1, 20)
EXTRACT_DATE = date(2026, 1, 15)
REVIEW_DATE = date(2026, 1, 22)
ISSUE_DATE = date(2026, 1, 25)
N_MONTHS = 36
N_SKUS = 10
OUTLIER_MULT = 3          # 异常值阈值：>3×近6个有效上报月中位数
MEDIAN_WINDOW = 6         # 中位数窗口：近6个有效上报月
RETURN_RATE_LIMIT = Decimal("0.15")  # 退货率异常阈值：>15%
AMOUNT_TOL = Decimal("0.01")         # 金额勾稽相对容差 1%
RATIO6 = 6
MONEY_Q = Decimal("0.01")

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用近期干净包结构）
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
    return Decimal(x).quantize(MONEY_Q, rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def excel_round(x):
    """模拟 Excel ROUND(x,0)：正数四舍五入（half away from zero）。"""
    return int(math.floor(float(x) + 0.5)) if float(x) >= 0 else int(math.ceil(float(x) - 0.5))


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
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、SKU 主数据与 36 个月时间轴
# ============================================================
MONTHS = [(2023 + i // 12, i % 12 + 1) for i in range(N_MONTHS)]


def ym_of(t):
    y, m = MONTHS[t]
    return f"{y}-{m:02d}"


def t_of(ym):
    y, m = int(ym[:4]), int(ym[5:7])
    return (y - 2023) * 12 + (m - 1)


SEASON = {
    "洗护": [0.92, 0.90, 0.95, 0.98, 1.00, 1.02, 1.05, 1.04, 1.02, 1.10, 1.25, 1.30],
    "喂养": [1.05, 1.00, 1.02, 1.00, 0.98, 0.95, 0.95, 0.98, 1.00, 1.05, 1.20, 1.28],
    "寝居": [0.90, 0.88, 0.92, 0.95, 0.98, 1.00, 1.02, 1.05, 1.10, 1.20, 1.35, 1.40],
    "出行": [1.15, 1.10, 1.05, 1.00, 0.98, 1.00, 1.05, 1.10, 1.15, 1.20, 1.10, 1.05],
}

# launch_t/mature_t 为月份下标；2022-06 上架的 SKU 全周期在售。
SKUS = [
    dict(id="BB-W01", name="婴儿洗发沐浴二合一(200ml)", cat="洗护", launch="2022-06", launch_t=0, mature_t=0,
         price=D("39.90"), base=420, ret=D("0.032"), trend=D("0.003"), idx=0),
    dict(id="BB-W02", name="婴儿润肤乳(150ml)", cat="洗护", launch="2022-06", launch_t=0, mature_t=0,
         price=D("45.00"), base=380, ret=D("0.028"), trend=D("0.002"), idx=1),
    dict(id="BB-F01", name="玻璃奶瓶(240ml)", cat="喂养", launch="2022-06", launch_t=0, mature_t=0,
         price=D("69.00"), base=520, ret=D("0.035"), trend=D("0.003"), idx=2),
    dict(id="BB-F02", name="辅食碗勺套装", cat="喂养", launch="2022-06", launch_t=0, mature_t=0,
         price=D("29.90"), base=610, ret=D("0.030"), trend=D("0.002"), idx=3),
    dict(id="BB-F03", name="恒温水壶", cat="喂养", launch="2024-07", launch_t=18, mature_t=24,
         price=D("159.00"), base=240, ret=D("0.025"), trend=D("0.004"), idx=4),
    dict(id="BB-B01", name="婴儿纯棉连体衣", cat="寝居", launch="2022-06", launch_t=0, mature_t=0,
         price=D("89.00"), base=350, ret=D("0.040"), trend=D("0.002"), idx=5),
    dict(id="BB-B02", name="婴儿睡袋", cat="寝居", launch="2022-06", launch_t=0, mature_t=0,
         price=D("199.00"), base=280, ret=D("0.045"), trend=D("0.001"), idx=6),
    dict(id="BB-B03", name="安抚巾3条装", cat="寝居", launch="2022-06", launch_t=0, mature_t=0,
         price=D("19.90"), base=880, ret=D("0.050"), trend=D("0.003"), idx=7),
    dict(id="BB-T01", name="轻便婴儿推车", cat="出行", launch="2022-06", launch_t=0, mature_t=0,
         price=D("899.00"), base=95, ret=D("0.060"), trend=D("0.002"), idx=8),
    dict(id="BB-T02", name="车载安全座椅", cat="出行", launch="2025-03", launch_t=26, mature_t=35,
         price=D("1299.00"), base=70, ret=D("0.080"), trend=D("0.003"), idx=9),
]
SKU_BY_ID = {s["id"]: s for s in SKUS}
assert len(SKUS) == N_SKUS


def ramp_factor(sku, t):
    if t < sku["launch_t"]:
        return None
    if t >= sku["mature_t"]:
        return D("1")
    span = sku["mature_t"] - sku["launch_t"]
    return D("0.35") + D("0.65") * D(t - sku["launch_t"] + 1) / D(span)


def demand_units(sku, t):
    """真实（未污染）月度毛销件数；未上市返回 None。"""
    if t < sku["launch_t"]:
        return None
    y, m = MONTHS[t]
    trend = D("1") + sku["trend"] * t
    seas = D(str(SEASON[sku["cat"]][m - 1]))
    ramp = ramp_factor(sku, t)
    var = D((sku["idx"] * 11 + t * 7) % 13 - 6) / D(150)  # ±4%
    val = D(sku["base"]) * trend * seas * ramp * (D("1") + var)
    return int(val.quantize(D("1"), rounding=ROUND_HALF_UP))


def normal_returns(sku, gross_units, t):
    """正常月度退货件数：按 SKU 正常退货率 ±12% 确定性波动。"""
    var = D(1) + D((sku["idx"] * 5 + t * 3) % 9 - 4) * D("0.03")
    return int((D(gross_units) * sku["ret"] * var).quantize(D("1"), rounding=ROUND_HALF_UP))


# ============================================================
# 三、缺陷注入计划（全部为输入事实，清洗结论由规则推导）
# ============================================================
# 先求各 SKU 真实需求，用于定位 15.000% 恰压线月（gross 须被 20 整除）。
TRUE = {(s["id"], t): demand_units(s, t) for s in SKUS for t in range(N_MONTHS)}


def find_return_boundary(sku_id):
    """为 RET-02 退货率恰压线挑一个在售非缺陷月：优先 2025 年、其次 gross%20==0。
    返回月的报表毛销会在覆盖段统一取 20 的倍数 g20，使 returns=g20*3/20 恰为 15.000%。"""
    sku = SKU_BY_ID[sku_id]
    defect_months = {t_of(k[1]) for k in DEFECT_KEYS if k[0] == sku_id}
    usable = [t for t in range(N_MONTHS)
              if t >= sku["launch_t"] and t not in defect_months and TRUE[(sku_id, t)]]
    assert usable, sku_id
    y25 = [t for t in usable if ym_of(t).startswith("2025")]
    pool = y25 or usable
    exact = [t for t in pool if TRUE[(sku_id, t)] % 20 == 0]
    return (exact or pool)[-1] if (exact or pool) else None


# DEFECT_KEYS 在下方 DEFECTS 定义前先占位（仅含非 ret_boundary 的键），
# ret_boundary 月由 find_return_boundary 动态决定后回填。
DEFECT_KEYS = {
    ("BB-W01", "2024-03"), ("BB-W01", "2024-04"), ("BB-W01", "2024-10"), ("BB-W01", "2025-11"),
    ("BB-W02", "2024-08"), ("BB-F01", "2025-05"), ("BB-F01", "2025-06"),
    ("BB-F02", "2024-10"), ("BB-F02", "2024-11"), ("BB-F02", "2024-12"), ("BB-F02", "2025-07"),
    ("BB-F03", "2024-08"), ("BB-F03", "2025-06"),
    ("BB-B01", "2025-06"), ("BB-B02", "2025-06"), ("BB-B02", "2025-07"), ("BB-B02", "2025-09"),
    ("BB-B03", "2025-02"), ("BB-B03", "2025-03"), ("BB-B03", "2025-04"), ("BB-B03", "2024-12"),
    ("BB-T01", "2024-11"), ("BB-T01", "2025-02"),
    ("BB-T02", "2025-09"), ("BB-T02", "2025-11"),
}
RET15_T = find_return_boundary("BB-W02")
assert RET15_T is not None, "未找到 gross%20==0 的 BB-W02 月份"
RET15_YM = ym_of(RET15_T)
DEFECT_KEYS.add(("BB-W02", RET15_YM))

# 缺失值：miss_oos=断货归零 / miss_gap=系统漏采插值 / miss_ramp=爬坡期漏采插值
# 上市前月份由 launch_t 结构性判定为未上市，不在此表。
MISSING_DEFECTS = {
    ("BB-W01", "2024-03"): ("miss_oos", "断货", "E-OOS-01"),
    ("BB-W01", "2024-04"): ("miss_oos", "断货", "E-OOS-01"),
    ("BB-B02", "2025-06"): ("miss_oos", "断货", "E-OOS-02"),
    ("BB-B02", "2025-07"): ("miss_oos", "断货", "E-OOS-02"),
    ("BB-F02", "2024-10"): ("miss_oos", "断货", "E-OOS-03"),
    ("BB-F02", "2024-11"): ("miss_gap", "系统漏采", "E-GAP-01"),
    ("BB-B03", "2025-02"): ("miss_gap", "系统漏采", "E-GAP-02"),
    ("BB-B03", "2025-03"): ("miss_gap", "系统漏采", "E-GAP-02"),
    ("BB-F03", "2024-08"): ("miss_ramp", "爬坡期漏采", "E-RAMP-01"),
    ("BB-T02", "2025-09"): ("miss_ramp", "爬坡期漏采", "E-RAMP-02"),
}

# 在售期缺陷（reported 层污染）
REPORTED_DEFECTS = {
    ("BB-W02", "2024-08"): dict(kind="entry_units_x10", rule="OUT-01", adj="录入还原", ev="E-ENT-01"),
    ("BB-F01", "2025-05"): dict(kind="entry_amount_no_price", rule="CAL-02", adj="金额还原", ev="E-ENT-02"),
    ("BB-W01", "2024-10"): dict(kind="entry_amount_x10", rule="CAL-02", adj="金额还原", ev="E-ENT-03"),
    ("BB-T01", "2024-11"): dict(kind="bulk", qty=240, rule="OUT-02", adj="大单剔除", ev="E-BULK-01"),
    ("BB-T02", "2025-11"): dict(kind="bulk", qty=220, rule="OUT-02", adj="大单剔除", ev="E-BULK-02"),
    ("BB-F03", "2025-06"): dict(kind="bulk", qty=600, rule="OUT-02", adj="大单剔除", ev="E-BULK-03"),
    ("BB-B03", "2025-04"): dict(kind="caliber_net", rule="CAL-01", adj="口径还原", ev="E-CAL-01"),
    ("BB-T01", "2025-02"): dict(kind="caliber_net", rule="CAL-01", adj="口径还原", ev="E-CAL-02"),
    ("BB-F02", "2025-07"): dict(kind="caliber_colshift", rule="CAL-04", adj="列错位还原", ev="E-CAL-03"),
    ("BB-B01", "2025-06"): dict(kind="caliber_unmarked", rule="CAL-03", adj="复核保留", ev="E-CAL-04"),
    ("BB-F01", "2025-06"): dict(kind="ret_abnormal", rate=D("0.224"), rule="RET-01", adj="退货冲正", ev="E-RET-01"),
    ("BB-B02", "2025-09"): dict(kind="ret_high_noev", rate=D("0.162"), rule="RET-03", adj="复核保留", ev="E-RET-03"),
}
# 恰压线/保留判例由覆盖值注入：
#   ("BB-F02","2024-12") OUT-03 =3×中位数保留；("BB-W01","2025-11") OUT-04 无证据保留；
#   ("BB-W02",RET15_YM) RET-02 =15.000% 保留。
BOUNDARY_CELLS = {
    ("BB-F02", "2024-12"): dict(rule="OUT-03", adj="复核保留", ev="E-REV-02", mode="exact3x"),
    ("BB-W01", "2025-11"): dict(rule="OUT-04", adj="复核保留", ev="E-REV-01", mode="spike34"),
    ("BB-W02", RET15_YM): dict(rule="RET-02", adj="复核保留", ev="E-RET-02", mode="ret15"),
}
assert len(REPORTED_DEFECTS) == 12 and len(MISSING_DEFECTS) == 10

# ============================================================
# 四、构建 360 个单元格（两遍：先 reported，再 median，再覆盖恰压线值）
# ============================================================
cells = []
for si, sku in enumerate(SKUS):
    for t in range(N_MONTHS):
        ym = ym_of(t)
        on_market = t >= sku["launch_t"]
        key = (sku["id"], ym)
        cell = dict(
            idx=len(cells), sku=sku, sku_id=sku["id"], t=t, ym=ym, on_market=on_market,
            data_status="未上市", miss_reason="未上市", evidence="—", caliber="不适用",
            reported_units=None, reported_amount=None, reported_ret_units=None, reported_ret_amount=None,
            median6=None, rule="无", adj="无调整", bulk_qty=0,
        )
        if on_market:
            if key in MISSING_DEFECTS:
                kind, reason, ev = MISSING_DEFECTS[key]
                cell.update(data_status={"miss_oos": "缺失-断货", "miss_gap": "缺失-漏采",
                                         "miss_ramp": "缺失-爬坡"}[kind],
                            miss_kind=kind, miss_reason=reason, evidence=ev,
                            rule={"miss_oos": "MISS-01", "miss_gap": "MISS-04",
                                  "miss_ramp": "MISS-03"}[kind],
                            adj={"miss_oos": "断货归零"}.get(kind, "插值填充"))
            else:
                cell["data_status"] = "正常"
                cell["miss_reason"] = "无"
                g = TRUE[(sku["id"], t)]
                ret = normal_returns(sku, g, t)
                cell["reported_ret_units"] = ret
                cell["reported_ret_amount"] = q2(D(ret) * sku["price"])
                if key in REPORTED_DEFECTS:
                    spec = REPORTED_DEFECTS[key]
                    cell.update(rule=spec["rule"], adj=spec["adj"], evidence=spec["ev"])
                    k = spec["kind"]
                    if k == "entry_units_x10":
                        cell["reported_units"] = g * 10
                    elif k == "entry_amount_no_price":
                        cell["reported_units"] = g
                        cell["reported_amount"] = D(g)  # 漏乘单价：金额字段=件数值
                    elif k == "entry_amount_x10":
                        cell["reported_units"] = g
                        cell["reported_amount"] = q2(D(g) * sku["price"] * 10)
                    elif k == "bulk":
                        cell["reported_units"] = g + spec["qty"]
                        cell["bulk_qty"] = spec["qty"]
                    elif k == "caliber_net":
                        cell["caliber"] = "净销"
                        cell["reported_units"] = g - ret  # 报表件数实为净销
                    elif k == "caliber_colshift":
                        cell["caliber"] = "列错位"
                        cell["reported_units"] = fnum(q2(D(g) * sku["price"]))  # 件数列错填金额
                    elif k == "caliber_unmarked":
                        cell["caliber"] = "未标注"
                        cell["reported_units"] = g
                    elif k == "ret_abnormal":
                        cell["reported_units"] = g
                        cell["reported_ret_units"] = int((D(g) * spec["rate"]).quantize(D("1"), rounding=ROUND_HALF_UP))
                        cell["reported_ret_amount"] = q2(D(cell["reported_ret_units"]) * sku["price"])
                    elif k == "ret_high_noev":
                        cell["reported_units"] = g
                        cell["reported_ret_units"] = int((D(g) * spec["rate"]).quantize(D("1"), rounding=ROUND_HALF_UP))
                        cell["reported_ret_amount"] = q2(D(cell["reported_ret_units"]) * sku["price"])
                    else:
                        raise AssertionError(k)
                    if cell["reported_amount"] is None and cell["reported_units"] is not None:
                        if k == "caliber_colshift":
                            cell["reported_amount"] = q2(D(g) * sku["price"])  # 金额列本身正确
                        elif k == "caliber_net":
                            cell["reported_amount"] = q2(D(g - ret) * sku["price"])
                        else:
                            cell["reported_amount"] = q2(D(cell["reported_units"]) * sku["price"])
                elif key in BOUNDARY_CELLS:
                    spec = BOUNDARY_CELLS[key]
                    cell.update(rule=spec["rule"], adj=spec["adj"], evidence=spec["ev"], boundary_mode=spec["mode"])
                    cell["reported_units"] = g
                    if spec["mode"] == "ret15":
                        cell["reported_ret_units"] = g * 3 // 20  # 恰 15.000%
                        cell["reported_ret_amount"] = q2(D(cell["reported_ret_units"]) * sku["price"])
                else:
                    cell["reported_units"] = g
                    cell["caliber"] = "毛销"
                    cell["reported_amount"] = q2(D(g) * sku["price"])
        cells.append(cell)

# ---- 第一遍 median6：用已报上月的报表件数（缺失/未上市不计入窗口）----
for c in cells:
    if not (c["on_market"] and c["reported_units"] is not None):
        continue
    priors = [p["reported_units"] for p in cells[:c["idx"]]
              if p["sku_id"] == c["sku_id"] and p["on_market"] and p["reported_units"] is not None]
    priors = priors[-MEDIAN_WINDOW:]
    if len(priors) >= 3:
        priors_sorted = sorted(priors)
        n = len(priors_sorted)
        med = (priors_sorted[(n - 1) // 2] + priors_sorted[n // 2]) / 2 if n % 2 == 0 else priors_sorted[n // 2]
        c["median6"] = int(Decimal(str(med)).quantize(D("1"), rounding=ROUND_HALF_UP))

# ---- 恰压线覆盖：exact3x / spike34 需中位数；ret15 只需把毛销取 20 的倍数 ----
for c in cells:
    mode = c.get("boundary_mode")
    if not mode:
        continue
    sku = c["sku"]
    if mode in ("exact3x", "spike34"):
        med = c["median6"]
        assert med, (c["sku_id"], c["ym"], "恰压线月缺少中位数")
        new_units = med * OUTLIER_MULT if mode == "exact3x" else \
            int((D(med) * D("3.4")).quantize(D("1"), rounding=ROUND_HALF_UP))
    elif mode == "ret15":
        g0 = TRUE[(c["sku_id"], c["t"])]
        # 把毛销调到 20 的倍数，使 returns=gross*3/20 恰为 15.000%
        new_units = int((D(g0) / D(20)).quantize(D("1"), rounding=ROUND_HALF_UP)) * 20
        c["reported_ret_units"] = new_units * 3 // 20
        c["reported_ret_amount"] = q2(D(c["reported_ret_units"]) * sku["price"])
    else:
        raise AssertionError(mode)
    c["reported_units"] = new_units
    c["reported_amount"] = q2(D(new_units) * sku["price"])

# ---- 第二遍 median6：覆盖后重算（供交付物 V 列与判例引用）----
for c in cells:
    if not (c["on_market"] and c["reported_units"] is not None):
        continue
    priors = [p["reported_units"] for p in cells[:c["idx"]]
              if p["sku_id"] == c["sku_id"] and p["on_market"] and p["reported_units"] is not None]
    priors = priors[-MEDIAN_WINDOW:]
    if len(priors) >= 3:
        priors_sorted = sorted(priors)
        n = len(priors_sorted)
        med = (priors_sorted[(n - 1) // 2] + priors_sorted[n // 2]) / 2 if n % 2 == 0 else priors_sorted[n // 2]
        c["median6"] = int(Decimal(str(med)).quantize(D("1"), rounding=ROUND_HALF_UP))

# ============================================================
# 五、清洗后基线值（Python 真值，供缓存与语义校验）
# ============================================================
# 插值锚点：同 SKU 最近的非缺失在售月（按 reported 有效月）。
def anchors_for(c):
    prev_c = next_c = None
    for p in cells[:c["idx"]]:
        if p["sku_id"] == c["sku_id"] and p["on_market"] and p["reported_units"] is not None:
            prev_c = p
    for p in cells[c["idx"] + 1:]:
        if p["sku_id"] == c["sku_id"] and p["on_market"] and p["reported_units"] is not None:
            next_c = p
            break
    return prev_c, next_c


# 先求插值锚点行（供公式引用）
for c in cells:
    if c["on_market"] and c.get("miss_kind") in ("miss_gap", "miss_ramp"):
        prev_c, next_c = anchors_for(c)
        assert prev_c and next_c, (c["sku_id"], c["ym"])
        c["anchor_prev"] = prev_c
        c["anchor_next"] = next_c
        c["interp_k"] = c["t"] - prev_c["t"]
        c["interp_n"] = next_c["t"] - prev_c["t"]


def cleaned_values(c):
    """返回 (p_units, r_units) 清洗后毛销件数与退货件数；金额由单价推出。"""
    if not c["on_market"]:
        return 0, 0
    mk = c.get("miss_kind")
    if mk == "miss_oos":
        return 0, 0
    if mk in ("miss_gap", "miss_ramp"):
        pv = cleaned_p(c["anchor_prev"])
        nv = cleaned_p(c["anchor_next"])
        val = pv + (nv - pv) * c["interp_k"] / c["interp_n"]
        p_units = excel_round(val)
        r_units = excel_round(D(p_units) * c["sku"]["ret"])
        return p_units, r_units
    # 在售已上报：按命中规则从报表原值反推清洗件数
    rep = c["reported_units"]
    if c["rule"] == "OUT-01":  # 录入错误 ×10
        p_units = excel_round(D(rep) / D(10))
    elif c["rule"] == "OUT-02":  # 大单剔除
        p_units = rep - c["bulk_qty"]
    elif c["rule"] == "CAL-01":  # 净销误记毛销
        p_units = rep + c["reported_ret_units"]
    elif c["rule"] == "CAL-04":  # 列错位：件数=金额/单价
        p_units = excel_round(D(rep) / c["sku"]["price"])
    elif c["rule"] == "RET-01":  # 退货冲正：退货按正常率
        p_units = rep
        r_units = excel_round(D(p_units) * c["sku"]["ret"])
        return p_units, r_units
    else:
        p_units = rep  # 正常/金额还原(件数本就正确)/复核保留
    # 退货件数
    if c["rule"] == "RET-01":
        r_units = excel_round(D(p_units) * c["sku"]["ret"])
    else:
        r_units = c["reported_ret_units"]
    return p_units, r_units


def cleaned_p(c):
    return cleaned_values(c)[0]


# 回填每个单元格的清洗值
for c in cells:
    p_units, r_units = cleaned_values(c)
    c["clean_p"] = p_units
    c["clean_r"] = r_units
    price = c["sku"]["price"]
    c["clean_q"] = q2(D(p_units) * price) if c["on_market"] else D("0.00")
    c["clean_s"] = q2(D(r_units) * price) if c["on_market"] else D("0.00")
    c["clean_t"] = p_units - r_units if c["on_market"] else 0
    c["clean_u"] = q2(c["clean_q"] - c["clean_s"]) if c["on_market"] else D("0.00")
    c["include_baseline"] = "是" if c["on_market"] else "否"

# ============================================================
# 六、计数与勾稽断言（全部实算）
# ============================================================
total_cells = len(cells)
on_market = [c for c in cells if c["on_market"]]
prelaunch = [c for c in cells if not c["on_market"]]
missing_cells = [c for c in on_market if c["data_status"].startswith("缺失")]
reported_cells = [c for c in on_market if c["data_status"] == "正常"]
assert total_cells == N_SKUS * N_MONTHS == 360
assert len(on_market) == 316 and len(prelaunch) == 44
assert len(missing_cells) == 10 and len(reported_cells) == 306
assert len(on_market) == len(missing_cells) + len(reported_cells)

# 未上市单元格先落规则与调整类型，再统一统计命中
for c in prelaunch:
    c["rule"] = "MISS-02"
    c["adj"] = "未上市"

hit_cells = [c for c in cells if c["rule"] != "无"]
assert len(hit_cells) == 69, len(hit_cells)  # 44未上市+10缺失+15在售缺陷/判例
assert len(reported_cells) - sum(1 for c in reported_cells if c["rule"] != "无") == 291

rule_counts = Counter(c["rule"] for c in hit_cells)
assert sum(rule_counts.values()) == 69
expected_rule_counts = {
    "MISS-01": 5, "MISS-02": 44, "MISS-03": 2, "MISS-04": 3,
    "OUT-01": 1, "OUT-02": 3, "OUT-03": 1, "OUT-04": 1,
    "CAL-01": 2, "CAL-02": 2, "CAL-03": 1, "CAL-04": 1,
    "RET-01": 1, "RET-02": 1, "RET-03": 1,
}
assert dict(rule_counts) == expected_rule_counts, dict(rule_counts)

adj_counts = Counter(c["adj"] for c in cells)
# 勾稽：报表合计 + 调整合计 = 清洗后合计（件数/金额/退货三口径）
raw_units_total = sum(c["reported_units"] or 0 for c in cells)
raw_amount_total = sum(c["reported_amount"] or D("0") for c in cells)
raw_ret_total = sum(c["reported_ret_units"] or 0 for c in cells)
raw_ret_amount_total = sum(c["reported_ret_amount"] or D("0") for c in cells)

baseline = [c for c in cells if c["include_baseline"] == "是"]
clean_units_total = sum(c["clean_p"] for c in baseline)
clean_amount_total = sum(c["clean_q"] for c in baseline)
clean_ret_total = sum(c["clean_r"] for c in baseline)
clean_ret_amount_total = sum(c["clean_s"] for c in baseline)
clean_net_units_total = sum(c["clean_t"] for c in baseline)
clean_net_amount_total = sum(c["clean_u"] for c in baseline)

adj_units_total = sum(c["clean_p"] - (c["reported_units"] or 0) for c in baseline)
adj_amount_total = sum(c["clean_q"] - (c["reported_amount"] or D("0")) for c in baseline)
adj_ret_total = sum(c["clean_r"] - (c["reported_ret_units"] or 0) for c in baseline)

assert raw_units_total + adj_units_total == clean_units_total
assert q2(raw_amount_total + adj_amount_total) == q2(clean_amount_total)
assert raw_ret_total + adj_ret_total == clean_ret_total
assert q2(raw_ret_amount_total + (clean_ret_amount_total - raw_ret_amount_total)) == q2(clean_ret_amount_total)
# 净销恒等：净销件数=毛销-退货；净销金额=毛销金额-退货金额
assert clean_net_units_total == clean_units_total - clean_ret_total
assert q2(clean_net_amount_total) == q2(clean_amount_total - clean_ret_amount_total)

# 大单/冲正事件量
bulk_events = [c for c in cells if c["adj"] == "大单剔除"]
return_reversal = [c for c in cells if c["adj"] == "退货冲正"]
assert len(bulk_events) == 3 and len(return_reversal) == 1
bulk_units_total = sum(c["bulk_qty"] for c in bulk_events)
reversal_excess = sum((c["reported_ret_units"] or 0) - c["clean_r"] for c in return_reversal)
assert reversal_excess > 0

print(f"cells={total_cells} on_market={len(on_market)} missing={len(missing_cells)} "
      f"reported={len(reported_cells)} hits={len(hit_cells)}")
print(f"raw_units={raw_units_total} clean_units={clean_units_total} adj={adj_units_total}")
print(f"raw_amount={raw_amount_total} clean_amount={clean_amount_total}")
print(f"raw_ret={raw_ret_total} clean_ret={clean_ret_total} reversal_excess={reversal_excess}")
print(f"bulk_units={bulk_units_total} rule_counts={dict(rule_counts)}")

# ============================================================
# 七、附件01 销量历史批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_rows = []
for s in SKUS:
    on_m = sum(1 for c in cells if c["sku_id"] == s["id"] and c["on_market"])
    pre_m = N_MONTHS - on_m
    miss_m = sum(1 for c in cells if c["sku_id"] == s["id"] and c["data_status"].startswith("缺失"))
    sku_rows.append([s["id"], s["name"], s["cat"], s["launch"], fnum(s["price"]),
                     f"{s['ret'] * 100:.1f}%", on_m, pre_m, miss_m])
write_table(ws, 1,
            ["SKU编号", "SKU名称", "类目", "上架月份", "标准单价元", "正常退货率", "在售月数", "未上市月数", "缺失月数"],
            sku_rows,
            fmts={5: NUM2_FMT, 6: PCT6_FMT.replace("0.000000%", "0.0%"), 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[10, 30, 10, 10, 12, 12, 10, 10, 10],
            title=f"{ENTITY} · 附件01 {BATCH} SKU主数据与覆盖总览（10个SKU×36个月）",
            notes=["口径：上架月份为首次有销售记录月；在售月数=36-未上市月数；缺失月数为在售期内报表件数缺失月数（断货/漏采/爬坡漏采）。正常退货率为该SKU历史常态退货率基准，供退货冲正判定使用。"])
ws2 = wb.create_sheet("月度覆盖矩阵")
mat_rows = []
for s in SKUS:
    subset = [c for c in cells if c["sku_id"] == s["id"]]
    st = Counter(c["data_status"] for c in subset)
    miss_detail = "、".join(f"{k.replace('缺失-', '')}{v}" for k, v in sorted(st.items()) if k.startswith("缺失")) or "—"
    mat_rows.append([s["id"], s["name"], s["cat"], len(subset),
                     sum(1 for c in subset if c["on_market"]),
                     sum(1 for c in subset if not c["on_market"]),
                     st.get("正常", 0),
                     sum(v for k, v in st.items() if k.startswith("缺失")),
                     miss_detail])
write_table(ws2, 1,
            ["SKU编号", "SKU名称", "类目", "网格单元格", "在售", "未上市", "正常上报", "缺失", "缺失构成"],
            mat_rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[10, 30, 10, 12, 10, 10, 10, 10, 22],
            title=f"{ENTITY} · 附件01 月度覆盖矩阵",
            notes=["口径：每SKU 36个月网格=在售+未上市；在售=正常上报+缺失。矩阵只给覆盖事实，不给清洗结论。"])
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["数据抽取", EXTRACT_DATE, "数据工程", "10个SKU×36个月报表件数/金额/退货从3个销售源抽取冻结"],
    ["缺失与异常初筛", date(2026, 1, 17), "数据治理", "缺失原因标注、断货/漏采/爬坡分类、异常初筛"],
    ["证据复核", REVIEW_DATE, "需求计划复核", "断货/大单/退货事件/口径证据逐条复核"],
    ["清洗出具", ISSUE_DATE, "需求计划", "清洗后基线序列与命中台账出具"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[16, 12, 16, 90],
            title=f"{ENTITY} · 附件01 清洗批次节点")
wb.save(os.path.join(ATT, "附件01_销量历史批次总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 清洗规则与口径基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "清洗规则矩阵"
rule_rows = [
    ["MISS-01", "缺失值", "缺失月有断货证据（库存快照=0或采购在途=0）", "清洗件数=0、退货=0，计入基线", "断货归零"],
    ["MISS-02", "缺失值", "SKU上架月份晚于该月", "不计入基线，不填充", "未上市剔除"],
    ["MISS-03", "缺失值", "上架后爬坡期内缺失", "按相邻有效月清洗值线性插值", "爬坡插值"],
    ["MISS-04", "缺失值", "无断货/未上市证据的缺失（系统漏采）", "按相邻有效上报月线性插值", "漏采插值"],
    ["MISS-05", "缺失值", "缺失月同时接近上架窗口或相邻缺失月策略不一", "以上架记录与库存证据裁决；同一SKU相邻缺失月可分别适用MISS-01与MISS-03/04，禁止统一策略", "分歧裁决"],
    ["OUT-01", "异常值", "单据复核证据证明录入错误（位数放大/漏乘单价/列错位）", "按原始单据还原报表值", "录入还原"],
    ["OUT-02", "异常值", "当月件数>3×近6个有效上报月中位数 且 有一次性大单证据", "剔除出基线，计入一次性事件台账", "大单剔除"],
    ["OUT-03", "异常值", "当月件数=3×中位数（恰压线，未超过）", "不剔除，标记复核", "恰压线保留"],
    ["OUT-04", "异常值", "当月件数>3×中位数但无大单证据", "不剔除，标记复核", "无证据保留"],
    ["CAL-01", "口径还原", "口径标记=净销（报表件数实为净销）", "毛销件数=报表件数+报表退货件数", "净销还原"],
    ["CAL-02", "口径还原", "报表金额≠报表件数×标准单价（相对偏差>1%）", "按单据还原金额", "金额还原"],
    ["CAL-03", "口径还原", "口径未标注", "用金额勾稽+证据判定；确认为毛销则不调整", "未标注核验"],
    ["CAL-04", "口径还原", "报表件数列错填金额", "件数=报表件数/标准单价", "列错位还原"],
    ["RET-01", "退货冲正", "退货率>15% 且 有批量退货事件证据", "清洗退货=毛销×SKU正常退货率，超出部分计一次性事件", "异常冲正"],
    ["RET-02", "退货冲正", "退货率=15.000%（恰压线，未超过）", "不冲正，标记复核", "恰压线保留"],
    ["RET-03", "退货冲正", "退货率>15%但无批量退货证据", "不冲正，标记复核", "无证据保留"],
    ["BASE-01", "基线", "清洗后基线定义", "在售单元格给出清洗后毛销/退货/净销；未上市不计入", "基线定义"],
    ["BASE-02", "基线", "口径统一", "基线统一毛销/净销双口径、件数/金额双单位；金额=件数×标准单价", "口径统一"],
]
write_table(ws, 1, ["规则编号", "规则类别", "触发条件", "处理动作", "判定标签"], rule_rows,
            widths=[10, 10, 72, 52, 14],
            title=f"{ENTITY} · 附件02 {BATCH} 清洗规则矩阵（17条）",
            notes=["口径：规则按编号执行；恰压线一律按‘未超过’处理；证据类条件必须同时满足统计条件才触发剔除/冲正。"])
ws2 = wb.create_sheet("口径定义")
cal_rows = [
    ["毛销件数", "当月售出并确认的商品件数（含后续会退货的）", "件"],
    ["净销件数", "毛销件数-退货件数", "件"],
    ["毛销金额", "毛销件数×SKU标准单价", "元，2位小数"],
    ["净销金额", "毛销金额-退货金额", "元，2位小数"],
    ["报表件数", "源报表‘销量’字段原值，口径可能为毛销/净销/列错位", "件"],
    ["报表金额", "源报表‘销售额’字段原值", "元"],
    ["退货件数/金额", "当月确认退货量，冲正前为报表原值", "件/元"],
    ["标准单价", "SKU主数据单价，全期固定", "元"],
    ["近6月中位数", "该SKU近6个有效上报月报表件数中位数（不足6个按已有有效月）", "件"],
]
write_table(ws2, 1, ["术语", "定义", "单位"], cal_rows,
            widths=[14, 80, 14], title=f"{ENTITY} · 附件02 口径定义")
ws3 = wb.create_sheet("阈值参数")
th_rows = [
    ["异常值倍数", OUTLIER_MULT, "倍", "当月件数>3×近6月中位数为异常候选"],
    ["中位数窗口", MEDIAN_WINDOW, "个有效上报月", "不足6个按已有有效月计"],
    ["退货率阈值", "15%", "比例", "退货率>15%为异常候选，恰15.000%不触发"],
    ["金额勾稽容差", "1%", "相对偏差", "报表金额 vs 件数×单价 相对偏差>1%判口径异常"],
    ["插值方式", "线性插值", "—", "按相邻有效月清洗值线性插值，结果取整"],
    ["金额精度", "0.01元", "ROUND_HALF_UP", "金额一律2位小数"],
    ["比例精度", "6位小数", "—", "退货率/占比保留6位"],
]
write_table(ws3, 1, ["参数", "取值", "单位", "说明"], th_rows,
            widths=[16, 18, 14, 70], title=f"{ENTITY} · 附件02 阈值参数")
ws4 = wb.create_sheet("术语表")
term_rows = [
    ["断货", "SKU当月无可售库存，销量真实为0；报表缺失但库存/采购证据为0"],
    ["系统漏采", "报表抽取缺失但无断货/未上市证据，需插值还原"],
    ["新品爬坡", "上架后至成熟前的爬坡期，需求逐月爬升"],
    ["一次性大单", "直播/团购/企业单等非日常订单，剔除出基线但保留事件记录"],
    ["批量退货事件", "供应商批次质量等导致的集中退货，超出正常退货率部分冲正"],
    ["恰压线", "指标恰等于阈值（=3×中位数、=15.000%），规则为‘超过’故不触发"],
    ["列错位", "报表件数列错填金额值，需按单价还原件数"],
]
write_table(ws4, 1, ["术语", "定义"], term_rows, widths=[16, 100],
            title=f"{ENTITY} · 附件02 术语表")
wb.save(os.path.join(ATT, "附件02_清洗规则与口径基准.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 原始销量提取明细（360行原始网格，不含清洗结论）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原始提取明细"
rows = []
for c in cells:
    rows.append([
        c["sku_id"], c["sku"]["name"], c["sku"]["cat"], fnum(c["sku"]["price"]), c["ym"],
        "在售" if c["on_market"] else "未上市", c["data_status"],
        c["reported_units"], fnum(c["reported_amount"]) if c["reported_amount"] is not None else None,
        c["reported_ret_units"], fnum(c["reported_ret_amount"]) if c["reported_ret_amount"] is not None else None,
        c["caliber"], c["miss_reason"], c["evidence"],
    ])
write_table(ws, 1,
            ["SKU编号", "SKU名称", "类目", "标准单价元", "月份", "上市状态", "数据状态",
             "报表件数", "报表金额", "报表退货件数", "报表退货金额", "口径标记", "缺失原因", "证据编号"],
            rows,
            fmts={4: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: NUM2_FMT},
            widths=[10, 28, 10, 12, 10, 10, 12, 12, 14, 12, 14, 10, 12, 12],
            title=f"{ENTITY} · 附件03 原始销量提取明细（{len(rows)}行=10SKU×36月）",
            notes=["口径：报表件数/金额/退货为源报表原值，缺失月为空；口径标记为源系统标注（毛销/净销/未标注/列错位/不适用）。本表只含原始事实与证据编号，不含清洗结论。"])
ws2 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["网格单元格总数", total_cells, "个", "10个SKU×36个月"],
    ["在售单元格", len(on_market), "个", "已上架月份"],
    ["未上市单元格", len(prelaunch), "个", "上架前月份"],
    ["缺失单元格", len(missing_cells), "个", "在售期报表缺失（断货/漏采/爬坡漏采）"],
    ["正常上报单元格", len(reported_cells), "个", "在售期有报表值"],
    ["数据来源", "官网/小程序/门店POS三源合并", "—", "抽取批次2026-01-15冻结"],
]
write_table(ws2, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            fmts={2: INT_FMT}, widths=[20, 14, 10, 70],
            title=f"{ENTITY} · 附件03 提取质量控制")
wb.save(os.path.join(ATT, "附件03_原始销量提取明细.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 异常与事件证据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据台账"


def ev_row(eid, etype, sku_id, ym, content, source, reviewer):
    return [eid, etype, sku_id, ym, content, source, reviewer]


evidence_rows = [
    ev_row("E-OOS-01", "断货证据", "BB-W01", "2024-03~2024-04",
           "库存快照连续两月=0，采购在途=0，断货通知DF-2024-031；该时段无可售库存，销量真实为0",
           "WMS库存快照/采购在途", "库存复核A"),
    ev_row("E-OOS-02", "断货证据", "BB-B02", "2025-06~2025-07",
           "睡袋夏季退市+补货延迟，库存快照=0连续两月；断货通知DF-2025-114",
           "WMS库存快照", "库存复核A"),
    ev_row("E-OOS-03", "断货证据", "BB-F02", "2024-10",
           "辅食碗勺套装10月库存快照=0，供应商断档；断货通知DF-2024-208",
           "WMS库存快照", "库存复核B"),
    ev_row("E-GAP-01", "系统漏采", "BB-F02", "2024-11",
           "11月报表抽取时源系统迁移漏采，当月库存正常、门店POS有销售记录，无断货证据",
           "系统迁移日志/门店POS", "数据工程C"),
    ev_row("E-GAP-02", "系统漏采", "BB-B03", "2025-02~2025-03",
           "安抚巾2-3月报表抽取缺失，库存与POS均有销售，无断货证据，判定系统漏采",
           "系统抽取日志/POS", "数据工程C"),
    ev_row("E-RAMP-01", "爬坡漏采", "BB-F03", "2024-08",
           "恒温水壶2024-07上架爬坡期，8月报表缺失但小程序有成交记录，判定爬坡期漏采",
           "小程序订单", "渠道复核D"),
    ev_row("E-RAMP-02", "爬坡漏采", "BB-T02", "2025-09",
           "安全座椅爬坡期9月报表缺失，门店有试驾转化成交，无断货证据",
           "门店POS", "渠道复核D"),
    ev_row("E-LCH-01", "上架记录", "BB-F03", "2024-07",
           "恒温水壶2024-07-08上架，首销2024-07；此前月份未上市",
           "商品主数据", "商品运营E"),
    ev_row("E-LCH-02", "上架记录", "BB-T02", "2025-03",
           "车载安全座椅2025-03-15上架，首销2025-03；此前月份未上市",
           "商品主数据", "商品运营E"),
    ev_row("E-ENT-01", "录入错误", "BB-W02", "2024-08",
           f"润肤乳8月报表件数经单据复核为千分位粘贴多一位：报表{REPORTED_DEFECTS[('BB-W02','2024-08')]['kind']}，实销以原始单据为准还原",
           "ERP销售单据复核", "财务复核F"),
    ev_row("E-ENT-02", "录入错误", "BB-F01", "2025-05",
           "奶瓶5月报表金额漏乘单价：金额字段误填件数值，应为件数×69.00元",
           "ERP销售单据复核", "财务复核F"),
    ev_row("E-ENT-03", "录入错误", "BB-W01", "2024-10",
           "洗沐二合一10月报表金额多一位：金额字段千分位多录一位，应除以10还原",
           "ERP销售单据复核", "财务复核F"),
    ev_row("E-CAL-01", "口径证据", "BB-B03", "2025-04",
           "安抚巾4月报表件数实为净销口径：源系统该月按净销上报，毛销=报表件数+当月退货",
           "源系统口径标记", "数据治理G"),
    ev_row("E-CAL-02", "口径证据", "BB-T01", "2025-02",
           "推车2月报表件数实为净销口径：源系统该月按净销上报，毛销=报表件数+当月退货",
           "源系统口径标记", "数据治理G"),
    ev_row("E-CAL-03", "列错位证据", "BB-F02", "2025-07",
           "辅食套装7月报表件数列错填销售金额：报表件数列值=当月销售额，应按标准单价29.90还原件数",
           "报表列比对", "数据治理G"),
    ev_row("E-CAL-04", "口径核验", "BB-B01", "2025-06",
           "连体衣6月口径未标注：金额勾稽一致（金额=件数×89.00），复核确认为毛销口径，无需还原",
           "金额勾稽复核", "数据治理G"),
    ev_row("E-BULK-01", "一次性大单", "BB-T01", "2024-11",
           "推车11月含直播渠道团购单240件（订单LB-2024-1111），已在订单系统标记一次性，非日常需求",
           "订单系统标记", "渠道复核D"),
    ev_row("E-BULK-02", "一次性大单", "BB-T02", "2025-11",
           "安全座椅11月含企业团购单220件（订单QY-2025-1108），一次性大单",
           "订单系统标记", "渠道复核D"),
    ev_row("E-BULK-03", "一次性大单", "BB-F03", "2025-06",
           "恒温水壶6月含渠道压货单600件（订单QD-2025-0606），一次性大单",
           "订单系统标记", "渠道复核D"),
    ev_row("E-RET-01", "批量退货事件", "BB-F01", "2025-06",
           "奶瓶6月供应商批次质量问题集中退货，退货率显著高于常态；属一次性批量退货事件，超出正常退货率部分应冲正",
           "售后退货记录/供应商批次", "售后复核H"),
    ev_row("E-RET-02", "退货复核", "BB-W02", RET15_YM,
           f"润肤乳{RET15_YM}退货率复核为15.000%恰压线，未见批量退货事件，按RET-02不冲正",
           "售后退货记录复核", "售后复核H"),
    ev_row("E-RET-03", "退货复核", "BB-B02", "2025-09",
           "睡袋9月退货率约16%但无批量退货证据，属长尾退货波动，按RET-03不冲正、标记复核",
           "售后退货记录复核", "售后复核H"),
    ev_row("E-REV-01", "尖峰复核", "BB-W01", "2025-11",
           "洗沐二合一11月件数超3倍中位数但无大单/活动证据，判定为自然高峰保留，标记复核",
           "订单系统核查", "渠道复核D"),
    ev_row("E-REV-02", "恰压线复核", "BB-F02", "2024-12",
           "辅食套装12月件数恰为3倍中位数（恰压线未超过），无大单证据，按OUT-03保留并标记复核",
           "订单系统核查", "渠道复核D"),
]
# E-ENT-01 占位行（索引9）用真值回填实销件数
w02_true = TRUE[("BB-W02", t_of("2024-08"))]
evidence_rows[9] = ev_row("E-ENT-01", "录入错误", "BB-W02", "2024-08",
                          f"润肤乳8月报表件数千分位粘贴多一位：报表{w02_true * 10}件，原始单据实销{w02_true}件，按OUT-01还原",
                          "ERP销售单据复核", "财务复核F")

write_table(ws, 1,
            ["证据编号", "证据类型", "SKU编号", "关联月份", "证据内容", "证据来源", "复核人"],
            evidence_rows,
            widths=[10, 12, 10, 14, 100, 20, 12],
            title=f"{ENTITY} · 附件04 异常与事件证据台账（{len(evidence_rows)}条）",
            notes=["口径：证据只给事实与复核结论所需输入，不给清洗后数值；清洗值由附件02规则从报表原值推导。"])
ws2 = wb.create_sheet("复核分派")
task_rows = [
    ["RV-01", "缺失值复核", "BB-W01/BB-B02/BB-F02/BB-B03/BB-F03/BB-T02", "断货/漏采/爬坡分类与插值锚点", "数据治理G", "已完成"],
    ["RV-02", "异常值复核", "BB-W02/BB-F01/BB-W01/BB-T01/BB-T02/BB-F03/BB-F02", "录入错误、大单、恰压线判定", "渠道复核D", "已完成"],
    ["RV-03", "口径复核", "BB-B03/BB-T01/BB-F02/BB-B01", "净销/未标注/列错位还原", "数据治理G", "已完成"],
    ["RV-04", "退货复核", "BB-F01/BB-W02/BB-B02", "异常冲正与恰压线/无证据保留", "售后复核H", "已完成"],
]
write_table(ws2, 1, ["任务编号", "复核类型", "涉及SKU", "复核范围", "责任人", "状态"], task_rows,
            widths=[10, 12, 50, 50, 14, 10], title=f"{ENTITY} · 附件04 复核分派")
wb.save(os.path.join(ATT, "附件04_异常与事件证据台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 复核分派与数据血缘索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "数据血缘"
lin_rows = [
    ["官网商城", "官网订单系统", "6个SKU", "2026-01-15", "月度件数/金额/退货"],
    ["微信小程序", "小程序订单系统", "8个SKU", "2026-01-15", "月度件数/金额/退货"],
    ["门店POS", "门店POS汇总", "10个SKU", "2026-01-15", "月度件数/金额/退货"],
]
write_table(ws, 1, ["销售源", "源系统", "覆盖SKU数", "抽取日期", "抽取字段"], lin_rows,
            fmts={4: DATE_FMT}, widths=[14, 18, 12, 12, 30],
            title=f"{ENTITY} · 附件05 数据血缘与来源索引",
            notes=["口径：三源按SKU×月合并去重；报表件数/金额/退货字段口径以源系统标注为准，未标注月份需按附件02 CAL-03核验。"])
ws2 = wb.create_sheet("口径抽查样本")
sample_cells = [c for c in cells if c["on_market"] and c["reported_units"] is not None]
# 抽取 24 个确定性样本（每隔15个取1）
samp = sample_cells[::15][:24]
chk_rows = []
for i, c in enumerate(samp, 1):
    amt = c["reported_amount"] or D("0")
    units = c["reported_units"] or 0
    expect = q2(D(units) * c["sku"]["price"])
    diff = abs(D(amt) - expect) / expect if expect else D("0")
    ok = "一致" if diff <= AMOUNT_TOL else "偏差"
    chk_rows.append([f"CHK-{i:02d}", c["sku_id"], c["ym"], c["caliber"], c["reported_units"],
                     fnum(amt), ok, "金额勾稽=件数×单价"])
write_table(ws2, 1,
            ["抽查编号", "SKU编号", "月份", "口径标记", "报表件数", "报表金额", "勾稽结果", "判定口径"],
            chk_rows,
            fmts={5: INT_FMT, 6: NUM2_FMT},
            widths=[10, 10, 10, 10, 12, 14, 10, 24],
            title=f"{ENTITY} · 附件05 口径抽查样本（{len(chk_rows)}条）",
            notes=["口径：抽查只验证金额勾稽关系，不替代逐格清洗；偏差样本转附件04证据复核。"])
ws3 = wb.create_sheet("复核节点")
node_rows = [
    ["缺失分类复核", date(2026, 1, 17), "数据治理G", "10个缺失月断货/漏采/爬坡分类"],
    ["异常证据复核", REVIEW_DATE, "渠道复核D", "3个大单、3个录入/口径异常、1个尖峰"],
    ["退货事件复核", REVIEW_DATE, "售后复核H", "1个批量退货冲正、2个保留判例"],
    ["清洗出具", ISSUE_DATE, "需求计划", "基线序列与命中台账"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[16, 12, 14, 60], title=f"{ENTITY} · 附件05 复核节点")
wb.save(os.path.join(ATT, "附件05_复核分派与数据血缘索引.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：销量历史清洗基线报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "清洗结论总览"
ws_detail = wb.create_sheet("SKU月度清洗明细")
ws_ledger = wb.create_sheet("清洗规则命中台账")
ws_case = wb.create_sheet("边界判例库")
ws_cal = wb.create_sheet("口径还原明细")
ws_evt = wb.create_sheet("一次性事件台账")
ws_report = wb.create_sheet("清洗报告与后续动作")

DETAIL_FIRST = 4
DETAIL_LAST = DETAIL_FIRST + len(cells) - 1  # 363
DET = "SKU月度清洗明细"

# ---- Sheet2 SKU月度清洗明细（360行，公式引擎）----
detail_header = ["SKU编号", "SKU名称", "类目", "标准单价", "月份", "上市状态", "数据状态",
                 "报表件数", "报表金额", "报表退货件数", "报表退货金额", "口径标记", "缺失原因", "证据编号",
                 "计入基线", "清洗后毛销件数", "清洗后毛销金额", "清洗后退货件数", "清洗后退货金额",
                 "清洗后净销件数", "清洗后净销金额", "近6月中位数", "命中规则", "调整类型",
                 "调整件数", "调整金额", "调整退货件数"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} SKU月度清洗明细（{len(cells)}行）").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))

# 预分配全部行号：插值公式会向后引用 anchor_next 的行，必须先于逐行写入完成
for c in cells:
    c["row"] = DETAIL_FIRST + c["idx"]

for c in cells:
    r = c["row"]
    rep_u = c["reported_units"]
    rep_a = c["reported_amount"]
    rep_ru = c["reported_ret_units"]
    rep_ra = c["reported_ret_amount"]
    # P 清洗后毛销件数 公式
    if not c["on_market"]:
        p_expr = f"=IF(O{r}=\"否\",0,H{r})"
        p_cache = 0
    elif c.get("miss_kind") == "miss_oos":
        p_expr = f"=IF(O{r}=\"否\",0,0)"
        p_cache = 0
    elif c.get("miss_kind") in ("miss_gap", "miss_ramp"):
        pl = c["anchor_prev"]["row"]
        nr = c["anchor_next"]["row"]
        k, n = c["interp_k"], c["interp_n"]
        p_expr = f"=IF(O{r}=\"否\",0,ROUND(P{pl}+(P{nr}-P{pl})*{k}/{n},0))"
        p_cache = c["clean_p"]
    elif c["rule"] == "OUT-01":
        p_expr = f"=IF(O{r}=\"否\",0,ROUND(H{r}/10,0))"
        p_cache = c["clean_p"]
    elif c["rule"] == "OUT-02":
        p_expr = f"=IF(O{r}=\"否\",0,H{r}-{c['bulk_qty']})"
        p_cache = c["clean_p"]
    elif c["rule"] == "CAL-01":
        p_expr = f"=IF(O{r}=\"否\",0,H{r}+J{r})"
        p_cache = c["clean_p"]
    elif c["rule"] == "CAL-04":
        p_expr = f"=IF(O{r}=\"否\",0,ROUND(H{r}/D{r},0))"
        p_cache = c["clean_p"]
    else:
        p_expr = f"=IF(O{r}=\"否\",0,H{r})"
        p_cache = c["clean_p"]
    # R 清洗后退货件数 公式
    if not c["on_market"]:
        r_expr = f"=IF(O{r}=\"否\",0,J{r})"
        r_cache = 0
    elif c.get("miss_kind") == "miss_oos":
        r_expr = f"=IF(O{r}=\"否\",0,0)"
        r_cache = 0
    elif c.get("miss_kind") in ("miss_gap", "miss_ramp"):
        rate = float(c["sku"]["ret"])
        r_expr = f"=IF(O{r}=\"否\",0,ROUND(P{r}*{rate},0))"
        r_cache = c["clean_r"]
    elif c["rule"] == "RET-01":
        rate = float(c["sku"]["ret"])
        r_expr = f"=IF(O{r}=\"否\",0,ROUND(P{r}*{rate},0))"
        r_cache = c["clean_r"]
    else:
        r_expr = f"=IF(O{r}=\"否\",0,J{r})"
        r_cache = c["clean_r"]

    vals = [
        c["sku_id"], c["sku"]["name"], c["sku"]["cat"], fnum(c["sku"]["price"]), c["ym"],
        "在售" if c["on_market"] else "未上市", c["data_status"],
        rep_u, fnum(rep_a) if rep_a is not None else None,
        rep_ru, fnum(rep_ra) if rep_ra is not None else None,
        c["caliber"], c["miss_reason"], c["evidence"],
        c["include_baseline"],
        (p_expr, p_cache),
        (f"=IF(O{r}=\"否\",0,ROUND(P{r}*D{r},2))", c["clean_q"]),
        (r_expr, r_cache),
        (f"=IF(O{r}=\"否\",0,ROUND(R{r}*D{r},2))", c["clean_s"]),
        (f"=IF(O{r}=\"否\",0,P{r}-R{r})", c["clean_t"]),
        (f"=IF(O{r}=\"否\",0,Q{r}-S{r})", c["clean_u"]),
        c["median6"] if c["median6"] is not None else None,
        c["rule"], c["adj"],
        (f"=P{r}-N(H{r})", c["clean_p"] - (rep_u or 0)),
        (f"=Q{r}-N(I{r})", q2(c["clean_q"] - (rep_a or D("0")))),
        (f"=R{r}-N(J{r})", c["clean_r"] - (rep_ru or 0)),
    ]
    fmts = {4: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: NUM2_FMT,
            16: INT_FMT, 17: NUM2_FMT, 18: INT_FMT, 19: NUM2_FMT, 20: INT_FMT,
            21: NUM2_FMT, 22: INT_FMT, 25: INT_FMT, 26: NUM2_FMT, 27: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_detail, r, col, val, fmt=fmts.get(col))

autowidth(ws_detail, [10, 26, 10, 11, 10, 9, 12, 10, 12, 10, 12, 9, 12, 10,
                      9, 11, 12, 10, 12, 10, 12, 11, 9, 9, 10, 11, 12, 11])
wrap_all(ws_detail)
print("detail sheet done")

# ---- Sheet3 清洗规则命中台账 ----
led_header = ["命中编号", "SKU编号", "月份", "命中规则", "规则类别", "处置动作", "报表件数", "清洗后件数",
              "调整件数", "证据编号", "判定说明"]
for ccol, h in enumerate(led_header, 1):
    put(ws_ledger, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ledger.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 清洗规则命中台账（{len(hit_cells)}行）").font = TITLE_FONT
ws_ledger.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(led_header))

RULE_CAT = {"MISS": "缺失值", "OUT": "异常值", "CAL": "口径还原", "RET": "退货冲正"}
RULE_ACTION = {
    "MISS-01": "断货归零", "MISS-02": "未上市剔除", "MISS-03": "爬坡插值", "MISS-04": "漏采插值", "MISS-05": "分歧裁决",
    "OUT-01": "录入还原", "OUT-02": "大单剔除", "OUT-03": "恰压线保留", "OUT-04": "无证据保留",
    "CAL-01": "净销还原", "CAL-02": "金额还原", "CAL-03": "未标注核验", "CAL-04": "列错位还原",
    "RET-01": "异常冲正", "RET-02": "恰压线保留", "RET-03": "无证据保留",
}


def ledger_note(c):
    r = c["rule"]
    if r == "MISS-01":
        return f"缺失月有断货证据，清洗件数归零"
    if r == "MISS-02":
        return f"上架前月份，不计入基线"
    if r == "MISS-03":
        return f"爬坡期缺失，按相邻有效月线性插值"
    if r == "MISS-04":
        return f"系统漏采缺失，按相邻有效上报月线性插值"
    if r == "OUT-01":
        return f"单据复核证实录入放大10倍，按原始单据还原"
    if r == "OUT-02":
        return f"件数超3倍中位数且有一次性大单证据{c['bulk_qty']}件，剔除出基线"
    if r == "OUT-03":
        return f"件数恰为3倍中位数（恰压线未超过），保留并标记复核"
    if r == "OUT-04":
        return f"件数超3倍中位数但无大单证据，保留并标记复核"
    if r == "CAL-01":
        return f"报表件数实为净销，毛销=报表件数+报表退货件数"
    if r == "CAL-02":
        return f"报表金额与件数×单价勾稽偏差>1%，按单据还原金额"
    if r == "CAL-03":
        return f"口径未标注，金额勾稽一致确认为毛销，无需还原"
    if r == "CAL-04":
        return f"件数列错填金额，按标准单价还原件数"
    if r == "RET-01":
        return f"退货率超15%且有批量退货事件，超出正常退货率部分冲正"
    if r == "RET-02":
        return f"退货率恰为15.000%（恰压线未超过），不冲正并标记复核"
    if r == "RET-03":
        return f"退货率超15%但无批量退货证据，不冲正并标记复核"
    return ""


for i, c in enumerate(hit_cells, 1):
    r = c["row"]
    if c["rule"] == "MISS-02":
        raw_formula = (f"=IF('{DET}'!F{r}=\"未上市\",\"未上市\",'{DET}'!H{r})", "未上市")
    elif c["reported_units"] is None:
        raw_formula = (f"=IF('{DET}'!H{r}=\"\",\"缺失\",'{DET}'!H{r})", "缺失")
    else:
        raw_formula = (f"='{DET}'!H{r}", c["reported_units"])
    vals = [
        f"LED-{i:03d}", c["sku_id"], c["ym"], c["rule"], RULE_CAT[c["rule"].split("-")[0]], RULE_ACTION[c["rule"]],
        raw_formula,
        (f"='{DET}'!P{r}", c["clean_p"]),
        (f"='{DET}'!Y{r}", c["clean_p"] - (c["reported_units"] or 0)),
        c["evidence"], ledger_note(c),
    ]
    fmts = {7: INT_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ledger, DETAIL_FIRST - 1 + i, col, val, fmt=fmts.get(col))
LED_LAST = DETAIL_FIRST - 1 + len(hit_cells)
autowidth(ws_ledger, [10, 10, 10, 9, 10, 12, 10, 11, 10, 10, 60])
wrap_all(ws_ledger)
print("ledger sheet done")

# ---- Sheet4 边界判例库 ----
case_header = ["判例编号", "SKU编号", "月份", "判例类型", "命中规则", "清洗前报表值", "清洗后基线值", "边界说明", "证据编号"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))


def find_cell(sku_id, ym):
    return next(c for c in cells if c["sku_id"] == sku_id and c["ym"] == ym)


case_defs = [
    ("CASE-01", "BB-F02", "2024-10", "缺失值填充策略分歧", "MISS-01/MISS-04",
     "同一SKU相邻两个月缺失：10月断货归零、11月系统漏采插值，禁止统一策略",
     "E-OOS-03/E-GAP-01"),
    ("CASE-02", "BB-T02", "2025-02", "新品上架边界", "MISS-02",
     "2025-02未上市剔除不计基线，2025-03上架首月纳入基线",
     "E-LCH-02"),
    ("CASE-03", "BB-F03", "2024-08", "爬坡期缺失插值", "MISS-03",
     "爬坡期缺失按相邻有效月线性插值，不按断货归零也不按未上市剔除",
     "E-RAMP-01"),
    ("CASE-04", "BB-F02", "2024-12", "异常值阈值恰压线", "OUT-03",
     "件数恰为3倍中位数（恰压线未超过），不剔除，标记复核",
     "E-REV-02"),
    ("CASE-05", "BB-W01", "2025-11", "异常值无证据保留", "OUT-04",
     "件数超3倍中位数但无大单证据，不剔除，标记复核",
     "E-REV-01"),
    ("CASE-06", "BB-W02", RET15_YM, "退货率恰压线", "RET-02",
     "退货率恰为15.000%（恰压线未超过），不冲正，标记复核",
     "E-RET-02"),
    ("CASE-07", "BB-F01", "2025-06", "退货率异常冲正", "RET-01",
     "退货率超15%且有批量退货事件，超出正常退货率部分冲正为一次性事件",
     "E-RET-01"),
    ("CASE-08", "BB-B02", "2025-09", "退货率异常无证据保留", "RET-03",
     "退货率超15%但无批量退货证据（长尾波动），不冲正，标记复核",
     "E-RET-03"),
    ("CASE-09", "BB-F02", "2025-07", "口径列错位还原", "CAL-04",
     "报表件数列错填金额，按标准单价还原件数；同格曾触发异常初筛",
     "E-CAL-03"),
]
for i, (cid, sku_id, ym, ctype, rule, note, ev) in enumerate(case_defs, DETAIL_FIRST):
    c1 = find_cell(sku_id, ym)
    raw_show = c1["reported_units"] if c1["reported_units"] is not None else "缺失"
    vals = [cid, sku_id, ym, ctype, rule, raw_show, c1["clean_p"], note, ev]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {6, 7} and isinstance(val, (int, float)) else None
        put(ws_case, i, col, val, fmt=fmt)
autowidth(ws_case, [10, 10, 10, 20, 14, 14, 12, 70, 16])
wrap_all(ws_case)
print("case sheet done")

# ---- Sheet5 口径还原明细 ----
cal_header = ["序号", "SKU编号", "月份", "问题类型", "口径标记", "报表件数", "报表金额", "报表退货件数",
              "清洗后毛销件数", "清洗后毛销金额", "还原说明", "证据编号"]
for ccol, h in enumerate(cal_header, 1):
    put(ws_cal, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cal.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 口径还原明细（{sum(1 for c in cells if c['rule'].startswith('CAL'))}行）").font = TITLE_FONT
ws_cal.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cal_header))

cal_cells = [c for c in cells if c["rule"].startswith("CAL")]
CAL_NOTE = {
    "CAL-01": "报表件数实为净销口径，毛销=报表件数+报表退货件数",
    "CAL-02": "报表金额与件数×单价勾稽偏差>1%，按单据还原金额（件数不变）",
    "CAL-03": "口径未标注，金额勾稽一致确认为毛销口径，无需还原",
    "CAL-04": "报表件数列错填金额，件数=报表件数/标准单价",
}
for i, c in enumerate(cal_cells, DETAIL_FIRST):
    r = c["row"]
    vals = [
        i - DETAIL_FIRST + 1, c["sku_id"], c["ym"], CAL_NOTE[c["rule"]], c["caliber"],
        (f"='{DET}'!H{r}", c["reported_units"]),
        (f"='{DET}'!I{r}", fnum(c["reported_amount"]) if c["reported_amount"] is not None else 0),
        (f"='{DET}'!J{r}", c["reported_ret_units"]),
        (f"='{DET}'!P{r}", c["clean_p"]),
        (f"='{DET}'!Q{r}", c["clean_q"]),
        CAL_NOTE[c["rule"]], c["evidence"],
    ]
    fmts = {6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cal, i, col, val, fmt=fmts.get(col))
CAL_LAST = DETAIL_FIRST + len(cal_cells) - 1
autowidth(ws_cal, [8, 10, 10, 46, 10, 10, 12, 10, 11, 12, 56, 10])
wrap_all(ws_cal)
print("caliber sheet done")

# ---- Sheet6 一次性事件台账 ----
evt_header = ["事件编号", "事件类型", "SKU编号", "月份", "事件量", "报表件数", "清洗后件数", "剔除/冲正量",
              "金额影响元", "证据编号", "事件说明"]
for ccol, h in enumerate(evt_header, 1):
    put(ws_evt, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_evt.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 一次性事件台账").font = TITLE_FONT
ws_evt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(evt_header))

evt_rows = []
for i, c in enumerate(bulk_events, DETAIL_FIRST):
    r = c["row"]
    evt_rows.append((i, c, "一次性大单剔除", c["bulk_qty"],
                     f"{c['sku_id']} {c['ym']} 含一次性大单{c['bulk_qty']}件，剔除出基线，计入事件台账"))
for i, c in enumerate(return_reversal, DETAIL_FIRST + len(bulk_events)):
    r = c["row"]
    excess = (c["reported_ret_units"] or 0) - c["clean_r"]
    evt_rows.append((i, c, "批量退货冲正", excess,
                     f"{c['sku_id']} {c['ym']} 批量退货事件，超出正常退货率部分{excess}件冲正为一次性事件"))
for i, c, etype, qty, note in evt_rows:
    r = c["row"]
    if etype == "一次性大单剔除":
        adj_qty = (f"='{DET}'!Y{r}", c["clean_p"] - (c["reported_units"] or 0))
        amt_imp = (f"='{DET}'!Z{r}", q2(c["clean_q"] - (c["reported_amount"] or D("0"))))
    else:
        excess = (c["reported_ret_units"] or 0) - c["clean_r"]
        adj_qty = (f"='{DET}'!AA{r}", c["clean_r"] - (c["reported_ret_units"] or 0))
        amt_imp = (f"=-'{DET}'!AA{r}*'{DET}'!D{r}", q2(D(excess) * c["sku"]["price"]))
    vals = [
        f"EVT-{i - DETAIL_FIRST + 1:02d}", etype, c["sku_id"], c["ym"], qty,
        (f"='{DET}'!H{r}", c["reported_units"]),
        (f"='{DET}'!P{r}", c["clean_p"]),
        adj_qty, amt_imp,
        c["evidence"], note,
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_evt, i, col, val, fmt=fmts.get(col))
autowidth(ws_evt, [10, 16, 10, 10, 10, 10, 11, 12, 12, 10, 70])
wrap_all(ws_evt)
print("event sheet done")

# ---- Sheet1 清洗结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 销量历史清洗结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

# 预计算各调整类型合计（供桥式行）
def sum_adj_by_type(adj, col_key):
    return sum((c["clean_p"] - (c["reported_units"] or 0)) if col_key == "units"
               else (c["clean_q"] - (c["reported_amount"] or D("0"))) if col_key == "amount"
               else (c["clean_r"] - (c["reported_ret_units"] or 0))
               for c in baseline if c["adj"] == adj)


adj_type_order = ["断货归零", "插值填充", "录入还原", "金额还原", "大单剔除", "口径还原",
                  "列错位还原", "退货冲正", "复核保留", "无调整"]
units_by_type = {a: sum_adj_by_type(a, "units") for a in adj_type_order}
amount_by_type = {a: sum_adj_by_type(a, "amount") for a in adj_type_order}
ret_by_type = {a: sum_adj_by_type(a, "ret") for a in adj_type_order}

summary_rows = [
    ("SKU数", 10, "个", "附件01SKU主数据", None),
    ("月份数", N_MONTHS, "个月", "2023-01至2025-12", None),
    ("网格单元格总数", (f"=B4*B5", total_cells), "个", "SKU数×月份数", INT_FMT),
    ("在售单元格", (f"=COUNTIF('{DET}'!$F${DETAIL_FIRST}:$F${DETAIL_LAST},\"在售\")", len(on_market)), "个", "已上架月份", INT_FMT),
    ("未上市单元格", (f"=COUNTIF('{DET}'!$F${DETAIL_FIRST}:$F${DETAIL_LAST},\"未上市\")", len(prelaunch)), "个", "上架前月份", INT_FMT),
    ("缺失单元格", (f"=COUNTIF('{DET}'!$G${DETAIL_FIRST}:$G${DETAIL_LAST},\"缺失*\")", len(missing_cells)), "个", "在售期报表缺失", INT_FMT),
    ("正常上报单元格", (f"=COUNTIF('{DET}'!$G${DETAIL_FIRST}:$G${DETAIL_LAST},\"正常\")", len(reported_cells)), "个", "在售期有报表值", INT_FMT),
    ("计入基线单元格", (f"=COUNTIF('{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", len(baseline)), "个", "清洗后基线序列行数", INT_FMT),
    ("覆盖计数闭合", ("=IF(AND(B6=B7+B8,B7=B10+B9,B11=B7),\"闭合\",\"不闭合\")", "闭合"), "校验", "总数=在售+未上市；在售=正常+缺失；基线=在售", None),
    ("清洗后毛销件数合计", (f"=SUMIFS('{DET}'!$P${DETAIL_FIRST}:$P${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", clean_units_total), "件", "基线毛销件数合计", INT_FMT),
    ("清洗后毛销金额合计", (f"=SUMIFS('{DET}'!$Q${DETAIL_FIRST}:$Q${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", q2(clean_amount_total)), "元", "基线毛销金额合计", NUM2_FMT),
    ("清洗后退货件数合计", (f"=SUMIFS('{DET}'!$R${DETAIL_FIRST}:$R${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", clean_ret_total), "件", "基线退货件数合计", INT_FMT),
    ("清洗后退货金额合计", (f"=SUMIFS('{DET}'!$S${DETAIL_FIRST}:$S${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", q2(clean_ret_amount_total)), "元", "基线退货金额合计", NUM2_FMT),
    ("清洗后净销件数合计", (f"=SUMIFS('{DET}'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", clean_net_units_total), "件", "基线净销件数合计", INT_FMT),
    ("清洗后净销金额合计", (f"=SUMIFS('{DET}'!$U${DETAIL_FIRST}:$U${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", q2(clean_net_amount_total)), "元", "基线净销金额合计", NUM2_FMT),
    ("基线月均毛销件数", ("=ROUND(B13/B11,2)", q2(D(clean_units_total) / D(len(baseline)))), "件/月", "毛销件数合计/在售单元格", NUM2_FMT),
    ("报表毛销件数合计", (f"=SUM('{DET}'!$H${DETAIL_FIRST}:$H${DETAIL_LAST})", raw_units_total), "件", "报表原值合计（缺失按0）", INT_FMT),
    ("调整件数合计", (f"=SUMIFS('{DET}'!$Y${DETAIL_FIRST}:$Y${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", adj_units_total), "件", "清洗-报表差异合计", INT_FMT),
    ("件数勾稽差", ("=B13-(B20+B21)", 0), "件", "清洗后=报表+调整，应为0", INT_FMT),
    ("报表毛销金额合计", (f"=SUM('{DET}'!$I${DETAIL_FIRST}:$I${DETAIL_LAST})", q2(raw_amount_total)), "元", "报表原值合计", NUM2_FMT),
    ("调整金额合计", (f"=SUMIFS('{DET}'!$Z${DETAIL_FIRST}:$Z${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", q2(adj_amount_total)), "元", "清洗-报表差异合计", NUM2_FMT),
    ("金额勾稽差", ("=B14-(B23+B24)", Decimal("0.00")), "元", "清洗后=报表+调整，应为0.00", NUM2_FMT),
    ("报表退货件数合计", (f"=SUM('{DET}'!$J${DETAIL_FIRST}:$J${DETAIL_LAST})", raw_ret_total), "件", "报表原值合计", INT_FMT),
    ("调整退货件数合计", (f"=SUMIFS('{DET}'!$AA${DETAIL_FIRST}:$AA${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\")", adj_ret_total), "件", "清洗-报表差异合计", INT_FMT),
    ("退货勾稽差", ("=B15-(B26+B27)", 0), "件", "清洗后=报表+调整，应为0", INT_FMT),
    ("净销恒等校验", ("=IF(B17=B13-B15,\"闭合\",\"不闭合\")", "闭合"), "校验", "净销件数=毛销-退货", None),
    ("净销金额恒等校验", ("=IF(ABS(B18-(B14-B16))<0.005,\"闭合\",\"不闭合\")", "闭合"), "校验", "净销金额=毛销金额-退货金额", None),
    # 规则命中统计
    ("命中台账行数", (f"=COUNTA('{ws_ledger.title}'!$A${DETAIL_FIRST}:$A${LED_LAST})", len(hit_cells)), "行", "命中规则非无的单元格", INT_FMT),
]
for rule in ["MISS-01", "MISS-02", "MISS-03", "MISS-04", "OUT-01", "OUT-02", "OUT-03", "OUT-04",
             "CAL-01", "CAL-02", "CAL-03", "CAL-04", "RET-01", "RET-02", "RET-03"]:
    summary_rows.append((f"命中-{rule}", (f"=COUNTIF('{DET}'!$W${DETAIL_FIRST}:$W${DETAIL_LAST},\"{rule}\")", rule_counts[rule]), "个", RULE_ACTION[rule], INT_FMT))
summary_rows += [
    ("一次性大单事件", (f"=COUNTIF('{DET}'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"大单剔除\")", len(bulk_events)), "个", "剔除出基线的事件", INT_FMT),
    ("大单剔除件数合计", (f"=SUMIFS('{DET}'!$Y${DETAIL_FIRST}:$Y${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\",'{DET}'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"大单剔除\")", -bulk_units_total), "件", "大单剔除量（负值）", INT_FMT),
    ("退货冲正事件", (f"=COUNTIF('{DET}'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"退货冲正\")", len(return_reversal)), "个", "批量退货冲正", INT_FMT),
    ("退货冲正件数", (f"=-SUMIFS('{DET}'!$AA${DETAIL_FIRST}:$AA${DETAIL_LAST},'{DET}'!$O${DETAIL_FIRST}:$O${DETAIL_LAST},\"是\",'{DET}'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"退货冲正\")", reversal_excess), "件", "超出正常退货率部分", INT_FMT),
    ("口径还原单元格", (f"=COUNTIF('{DET}'!$W${DETAIL_FIRST}:$W${DETAIL_LAST},\"CAL-*\")", sum(rule_counts[r] for r in rule_counts if r.startswith("CAL"))), "个", "净销/金额/列错位/未标注", INT_FMT),
    ("恰压线判例", (f"=COUNTIF('{DET}'!$W${DETAIL_FIRST}:$W${DETAIL_LAST},\"OUT-03\")+COUNTIF('{DET}'!$W${DETAIL_FIRST}:$W${DETAIL_LAST},\"RET-02\")", rule_counts["OUT-03"] + rule_counts["RET-02"]), "个", "阈值恰压线保留", INT_FMT),
    ("复核保留单元格", (f"=COUNTIF('{DET}'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"复核保留\")", sum(1 for c in cells if c["adj"] == "复核保留")), "个", "标记复核未调整", INT_FMT),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (label, val, unit, note, fmt) in enumerate(summary_rows, 4):
    if isinstance(val, tuple):
        v, cache = val
        fm = fmt or (NUM2_FMT if isinstance(cache, Decimal) else INT_FMT if isinstance(cache, int) else None)
        put(ws, ri, 2, (v, cache), fmt=fm)
    else:
        put(ws, ri, 2, val)
    put(ws, ri, 1, label)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [24, 18, 10, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet7 清洗报告与后续动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
fmt_units = lambda x: f"{int(x):,}"
report_rows = [
    ["清洗结论", f"{BATCH}共{total_cells}个单元格（10SKU×36月）：在售{len(on_market)}个、未上市{len(prelaunch)}个、缺失{len(missing_cells)}个、正常上报{len(reported_cells)}个；计入基线{len(baseline)}个，计数闭合。", "清洗结论总览"],
    ["缺失值清洗", f"缺失{len(missing_cells)}个月：断货归零{rule_counts['MISS-01']}个月、系统漏采插值{rule_counts['MISS-04']}个月、爬坡期插值{rule_counts['MISS-03']}个月；同一SKU相邻缺失月可分别适用断货归零与插值（MISS-05分歧裁决）。", "清洗规则命中台账/边界判例库CASE-01~03"],
    ["异常值清洗", f"录入错误还原{rule_counts['OUT-01']}个月、金额还原{rule_counts['CAL-02']}个月；一次性大单剔除{len(bulk_events)}个事件共{bulk_units_total}件；恰压线保留{rule_counts['OUT-03']}个月、无证据保留{rule_counts['OUT-04']}个月。", "一次性事件台账/边界判例库CASE-04~05"],
    ["口径还原", f"净销误记毛销还原{rule_counts['CAL-01']}个月、列错位还原{rule_counts['CAL-04']}个月、未标注核验{rule_counts['CAL-03']}个月；口径还原明细见专表。", "口径还原明细"],
    ["退货冲正", f"批量退货冲正{len(return_reversal)}个月，冲正{reversal_excess}件；恰压线保留{rule_counts['RET-02']}个月、无证据保留{rule_counts['RET-03']}个月。", "一次性事件台账/边界判例库CASE-06~08"],
    ["基线合计", f"清洗后毛销{fmt_units(clean_units_total)}件/{fmt_money(clean_amount_total)}元，退货{fmt_units(clean_ret_total)}件/{fmt_money(clean_ret_amount_total)}元，净销{fmt_units(clean_net_units_total)}件/{fmt_money(clean_net_amount_total)}元；三口径勾稽差均为0。", "清洗结论总览"],
    ["后续动作", "断货月补货计划单独评估；大单事件客户维系与复购跟踪；批量退货事件供应商质量整改；恰压线/无证据保留单元格进入月度复核清单；口径未标注源系统推动补标。", "清洗报告与后续动作"],
    ["前置治理", "把缺失分类证据、3倍中位数大单判定、15%退货率冲正、净销/列错位口径校验写入销量入仓前置校验；新SKU上架自动生成爬坡期监控。", "边界判例库"],
]
write_table(ws_report, 1, ["主题", "结论与动作", "依据位置"], report_rows,
            widths=[16, 120, 40],
            title=f"{ENTITY} · {BATCH} 销量历史清洗报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}需求计划数据治理组；数据抽取{EXTRACT_DATE.isoformat()}，复核{REVIEW_DATE.isoformat()}，出具{ISSUE_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}基线报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值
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
    """独立回读交付物缓存，按规则逐格复算清洗值、勾稽与汇总。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wsd = wbv[DET]
    wss = wbv["清洗结论总览"]
    by_idx = {c["idx"]: c for c in cells}
    for r in range(DETAIL_FIRST, DETAIL_LAST + 1):
        # 行号到 cell：detail 行 = DETAIL_FIRST + idx
        c = by_idx[r - DETAIL_FIRST]
        if int(wsd.cell(r, 16).value or 0) != c["clean_p"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后毛销件数缓存错误")
        if q2(D(wsd.cell(r, 17).value or 0)) != c["clean_q"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后毛销金额缓存错误")
        if int(wsd.cell(r, 18).value or 0) != c["clean_r"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后退货件数缓存错误")
        if q2(D(wsd.cell(r, 19).value or 0)) != c["clean_s"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后退货金额缓存错误")
        if int(wsd.cell(r, 20).value or 0) != c["clean_t"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后净销件数缓存错误")
        if q2(D(wsd.cell(r, 21).value or 0)) != c["clean_u"]:
            errors.append(f"{c['sku_id']} {c['ym']} 清洗后净销金额缓存错误")
        # 调整件数可能为非整数（列错位还原），按浮点容差比较
        if abs(float(wsd.cell(r, 25).value or 0) - float(c["clean_p"] - (c["reported_units"] or 0))) > 1e-6:
            errors.append(f"{c['sku_id']} {c['ym']} 调整件数缓存错误")
        if wsd.cell(r, 23).value != c["rule"]:
            errors.append(f"{c['sku_id']} {c['ym']} 命中规则缓存错误")
    # 汇总复算（总览行：B13毛销件数/B14毛销金额/B15退货件数/B20报表件数/B22件数差/B25金额差/B28退货差）
    if int(wss["B13"].value) != clean_units_total:
        errors.append("总览清洗后毛销件数合计复算错误")
    if q2(D(wss["B14"].value)) != q2(clean_amount_total):
        errors.append("总览清洗后毛销金额合计复算错误")
    if int(wss["B15"].value) != clean_ret_total:
        errors.append("总览清洗后退货件数合计复算错误")
    # 报表毛销件数合计含列错位浮点（件数列错填金额），按容差比较
    if abs(float(wss["B20"].value or 0) - float(raw_units_total)) > 0.01:
        errors.append("总览报表毛销件数合计复算错误")
    if int(wss["B22"].value) != 0:
        errors.append("总览件数勾稽差非0")
    if q2(D(wss["B25"].value)) != Decimal("0.00"):
        errors.append("总览金额勾稽差非0")
    if int(wss["B28"].value) != 0:
        errors.append("总览退货勾稽差非0")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十三、附件公式误存扫描、核心统计、spec/TASK/docs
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

sku_counts = Counter(c["sku_id"] for c in cells)
cat_counts = Counter(c["sku"]["cat"] for c in cells)
assert sum(sku_counts.values()) == total_cells
assert set(sku_counts) == {s["id"] for s in SKUS}

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}需求计划数据治理组的资深销量历史清洗专家。公司需要把2023-01至2025-12共36个月、10个SKU的月度销量历史清洗成可用于需求预测的基线序列。请仅依据附件01-05独立完成清洗，不要使用外部资料。

必须完成的工作：
1. 建立10个SKU×36个月的覆盖矩阵，区分在售/未上市/正常上报/缺失（断货、系统漏采、爬坡期漏采）单元格，核对SKU主数据、上架月份、标准单价与正常退货率。
2. 按附件02规则逐格清洗：缺失值按MISS-01至MISS-05处理（断货归零、未上市剔除、爬坡/漏采插值、分歧裁决）；异常值按OUT-01至OUT-04处理（录入错误还原、一次性大单剔除、恰压线与无证据保留）；口径按CAL-01至CAL-04还原（净销误记毛销、金额勾稽、未标注核验、列错位）；退货按RET-01至RET-03冲正（异常冲正、恰压线与无证据保留）。
3. 输出清洗后基线序列：每个在售单元格给出清洗后毛销件数/金额、退货件数/金额、净销件数/金额；未上市单元格不计入基线。
4. 输出清洗规则命中台账：逐格列出命中规则、处置动作、报表值与清洗值差异、证据编号。
5. 输出边界判例：缺失值填充策略分歧（同一SKU相邻缺失月断货归零与插值并存）、异常值阈值恰压线（=3倍中位数不剔除）、退货率恰压线（=15.000%不冲正）、退货率异常有证据冲正与无证据保留、口径列错位还原。
6. 输出口径还原明细与一次性事件台账（大单剔除量、退货冲正量）。
7. 输出一份Excel清洗报告，至少包含清洗结论总览、SKU月度清洗明细、清洗规则命中台账、边界判例库、口径还原明细、一次性事件台账、清洗报告与后续动作。

硬性要求：清洗前后合计勾稽差=0（报表合计+各项调整=清洗后合计，件数/金额/退货三个口径分别闭合）；单元格总数=SKU数×月数=在售+未上市=正常上报+缺失+未上市；计入基线单元格数=在售单元格数；净销=毛销-退货恒等成立。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐格清洗值、规则命中判定、口径还原、事件量和勾稽校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、SKU主数据与月度覆盖矩阵，建立10个SKU×36个月=360个单元格的覆盖索引，区分在售/未上市/正常上报/缺失。",
    "读取附件02清洗规则与口径基准，锁定MISS/OUT/CAL/RET/BASE五类17条规则与阈值（3倍中位数、15%退货率、1%金额容差、线性插值）。",
    "读取附件03原始提取明细，逐格核对报表件数/金额/退货、口径标记、缺失原因与证据编号，并按附件04证据复核断货/大单/退货事件/口径事实。",
    "按规则清洗：缺失值断货归零/未上市剔除/插值填充，异常值录入还原/大单剔除/恰压线与无证据保留，口径净销/金额/列错位还原，退货异常冲正与保留判例。",
    "计算每格清洗后毛销/退货/净销件数与金额，输出计入基线标记与命中规则，形成清洗后基线序列。",
    "按调整类型汇总报表合计+各项调整=清洗后合计的勾稽桥，验证件数/金额/退货三口径勾稽差=0与计数闭合。",
    "输出命中台账、边界判例库、口径还原明细、一次性事件台账与清洗报告，完成COUNTIF/SUMIFS复核与公式缓存校验。",
]

golden = f"""《{ENTITY}_{BATCH}销量历史清洗基线报告》目标结论

一、总体结论
本批次共{total_cells}个单元格（10个SKU×36个月，2023-01至2025-12）。在售{len(on_market)}个、未上市{len(prelaunch)}个、缺失{len(missing_cells)}个、正常上报{len(reported_cells)}个；计入基线{len(baseline)}个，覆盖计数闭合。命中规则台账{len(hit_cells)}行，分级规则计数闭合。

二、缺失值清洗
缺失{len(missing_cells)}个月：断货归零{rule_counts['MISS-01']}个月（MISS-01）、系统漏采插值{rule_counts['MISS-04']}个月（MISS-04）、爬坡期插值{rule_counts['MISS-03']}个月（MISS-03）。同一SKU相邻缺失月可分别适用断货归零与插值（MISS-05分歧裁决），如BB-F02 2024-10断货归零与2024-11漏采插值并存。

三、异常值清洗
录入错误还原{rule_counts['OUT-01']}个月；一次性大单剔除{len(bulk_events)}个事件共{bulk_units_total}件（BB-T01 2024-11 +240件、BB-T02 2025-11 +220件、BB-F03 2025-06 +600件）；恰压线保留{rule_counts['OUT-03']}个月（BB-F02 2024-12=3倍中位数）、无证据保留{rule_counts['OUT-04']}个月（BB-W01 2025-11超3倍无证据）。

四、口径还原
净销误记毛销还原{rule_counts['CAL-01']}个月（BB-B03 2025-04、BB-T01 2025-02）；列错位还原{rule_counts['CAL-04']}个月（BB-F02 2025-07件数列错填金额）；金额还原{rule_counts['CAL-02']}个月；未标注核验{rule_counts['CAL-03']}个月（BB-B01 2025-06确认为毛销）。

五、退货冲正
批量退货冲正{len(return_reversal)}个月（BB-F01 2025-06，冲正{reversal_excess}件）；恰压线保留{rule_counts['RET-02']}个月（BB-W02 {RET15_YM}退货率15.000%）；无证据保留{rule_counts['RET-03']}个月（BB-B02 2025-09约16%无批量证据）。

六、基线合计与勾稽
清洗后毛销{fmt_units(clean_units_total)}件/{fmt_money(clean_amount_total)}元，退货{fmt_units(clean_ret_total)}件/{fmt_money(clean_ret_amount_total)}元，净销{fmt_units(clean_net_units_total)}件/{fmt_money(clean_net_amount_total)}元。报表合计+各项调整=清洗后合计，件数/金额/退货三口径勾稽差均为0；净销=毛销-退货恒等成立。

七、交付物说明
交付物为《{deliverable_name}》，包含清洗结论总览、SKU月度清洗明细、清洗规则命中台账、边界判例库、口径还原明细、一次性事件台账、清洗报告与后续动作7张工作表。关键汇总、逐格清洗值、规则命中判定、口径还原、事件量和勾稽校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["覆盖矩阵与批次范围完整性",
     f"正确建立10个SKU×36个月=360个单元格的覆盖矩阵，区分在售{len(on_market)}个、未上市{len(prelaunch)}个、缺失{len(missing_cells)}个、正常上报{len(reported_cells)}个；在售=正常+缺失、总数=在售+未上市，计数闭合，无遗漏无重复。",
     "覆盖矩阵是清洗的首要控制点；单元格边界错误会导致缺失填充、基线合计与命中台账全部失真。",
     "附件01「SKU主数据」「月度覆盖矩阵」「批次节点」；附件03「原始提取明细」。",
     f"总单元格{total_cells}；在售{len(on_market)}；未上市{len(prelaunch)}；缺失{len(missing_cells)}；正常上报{len(reported_cells)}；闭合差=0。",
     "SKU可多样化，但每SKU每月只能出现一次；上架前月份属未上市而非缺失；政策/批次边界按上架记录判定。",
     "漏掉单元格、把未上市当缺失归零、把缺失当正常0值、只汇总不列逐格明细。"],
    ["缺失值清洗与填充策略分歧",
     f"正确处理缺失{len(missing_cells)}个月：断货归零{rule_counts['MISS-01']}个月、系统漏采插值{rule_counts['MISS-04']}个月、爬坡期插值{rule_counts['MISS-03']}个月；同一SKU相邻缺失月可分别适用断货归零与插值（MISS-05分歧裁决），如BB-F02 2024-10断货归零与2024-11漏采插值并存。",
     "缺失值填充是销量清洗的核心歧义点；断货是真实0、漏采需插值、未上市不填充，三种策略混用会造成基线失真。",
     "附件02「清洗规则矩阵」MISS-01~05；附件04「证据台账」E-OOS/E-GAP/E-RAMP/E-LCH。",
     f"断货{rule_counts['MISS-01']}、漏采{rule_counts['MISS-04']}、爬坡{rule_counts['MISS-03']}、未上市{rule_counts['MISS-02']}；插值按相邻有效月线性、结果取整。",
     "断货月填0不插值；漏采/爬坡插值不归零；未上市不计入基线；相邻缺失月允许不同策略。",
     "把断货月插值成非零、把漏采月归零、把未上市当0填充、相邻缺失月强行统一策略。"],
    ["异常值识别与恰压线判定",
     f"正确识别录入错误{rule_counts['OUT-01']}个月、金额还原{rule_counts['CAL-02']}个月；一次性大单剔除{len(bulk_events)}个事件共{bulk_units_total}件；恰压线保留{rule_counts['OUT-03']}个月（=3倍中位数）、无证据保留{rule_counts['OUT-04']}个月。",
     "异常值必须同时满足统计条件与证据条件才剔除；恰压线按‘未超过’处理，无证据尖峰保留并复核，避免过度清洗。",
     "附件02「清洗规则矩阵」OUT-01~04；附件04「证据台账」E-ENT/E-BULK/E-REV。",
     f"大单{len(bulk_events)}个共{bulk_units_total}件；恰压线{rule_counts['OUT-03']}；无证据{rule_counts['OUT-04']}；中位数窗口=近6个有效上报月。",
     "大单需>3倍中位数且有订单证据；恰=3倍不剔除；>3倍无证据保留复核；录入错误按单据还原优先于统计判定。",
     "把恰压线当超阈剔除、把无证据尖峰直接删除、把大单留在基线、录入错误未还原。"],
    ["口径还原（毛销vs净销、件数vs金额）",
     f"正确还原净销误记毛销{rule_counts['CAL-01']}个月、列错位{rule_counts['CAL-04']}个月、金额{rule_counts['CAL-02']}个月；未标注核验{rule_counts['CAL-03']}个月确认为毛销。",
     "口径混用是销量报表最隐蔽的失真来源；净销误记毛销会低估需求，列错位会虚增件数，必须按证据逐格还原。",
     "附件02「口径定义」「清洗规则矩阵」CAL-01~04；附件04「证据台账」E-CAL；附件05「口径抽查样本」。",
     f"净销{rule_counts['CAL-01']}、列错位{rule_counts['CAL-04']}、金额{rule_counts['CAL-02']}、未标注{rule_counts['CAL-03']}；金额勾稽容差1%。",
     "净销还原=报表件数+报表退货件数；列错位=报表件数/标准单价；金额还原=件数×单价；未标注经勾稽确认为毛销不调整。",
     "把净销当毛销直接用、列错位未还原、金额勾稽容差用错、未标注口径默认当毛销不核验。"],
    ["退货冲正与恰压线判定",
     f"正确冲正批量退货{len(return_reversal)}个月共{reversal_excess}件；恰压线保留{rule_counts['RET-02']}个月（=15.000%）、无证据保留{rule_counts['RET-03']}个月。",
     "退货冲正只处理有批量退货事件证据且退货率超15%的月份；恰压线与无证据高退货均保留，避免把正常波动误判为异常。",
     "附件02「清洗规则矩阵」RET-01~03；附件04「证据台账」E-RET；交付物「一次性事件台账」。",
     f"冲正{len(return_reversal)}个月{reversal_excess}件；恰压线{rule_counts['RET-02']}；无证据{rule_counts['RET-03']}；冲正退货=毛销×SKU正常退货率。",
     "冲正退货=清洗后毛销×SKU正常退货率，超出部分计一次性事件；恰=15.000%不冲正；>15%无批量证据不冲正。",
     "把15.000%当超阈冲正、把无证据高退货直接冲正、冲正后退货为负、退货冲正影响毛销件数。"],
    ["清洗后基线序列完整性",
     f"输出计入基线{len(baseline)}个单元格的清洗后毛销/退货/净销件数与金额，未上市{len(prelaunch)}个不计入；基线序列可直接用于需求预测。",
     "基线序列是清洗的最终交付物；必须覆盖全部在售单元格且未上市正确剔除，净销售额=毛销售额-退货金额。",
     "交付物「SKU月度清洗明细」P-U列；附件02「清洗规则矩阵」BASE-01/02。",
     f"基线{len(baseline)}个=在售{len(on_market)}个；毛销{fmt_units(clean_units_total)}件、退货{fmt_units(clean_ret_total)}件、净销{fmt_units(clean_net_units_total)}件。",
     "基线=在售单元格全量；未上市剔除；净销=毛销-退货；金额=件数×标准单价。",
     "基线漏格、未上市计入基线、净销≠毛销-退货、金额与件数不一致。"],
    ["清洗规则命中台账完整性",
     f"输出{len(hit_cells)}行命中台账，逐格列出命中规则、处置动作、报表值、清洗值、调整量与证据编号；规则计数闭合（MISS/OUT/CAL/RET各规则计数与明细一致）。",
     "命中台账是清洗可审计性的核心；每个非‘无’单元格必须有规则编号、动作与证据，台账行数=命中单元格数。",
     "交付物「清洗规则命中台账」；附件02「清洗规则矩阵」。",
     f"台账{len(hit_cells)}行；各规则计数闭合；调整件数合计={adj_units_total}件。",
     "台账行=命中单元格；每行含规则/动作/报表值/清洗值/调整量/证据；计数与明细一致。",
     "台账漏行、规则编号缺失、调整量与明细不符、证据编号为空。"],
    ["勾稽校验与公式质量",
     f"清洗前后合计勾稽差=0：报表合计+各项调整=清洗后合计，件数/金额/退货三口径分别闭合；净销=毛销-退货恒等；交付物使用真实Excel公式并保留OOXML缓存值，回读零误差。",
     "勾稽差=0是清洗可信度的硬约束；真实公式+缓存保证工作底稿可读、可算、可审计。",
     "交付物「清洗结论总览」勾稽区；「SKU月度清洗明细」全表公式。",
     f"件数勾稽差0、金额勾稽差0.00、退货勾稽差0；公式单元格{len(expected_cache)}个，缓存回读零误差。",
     "勾稽差必须=0；公式可用等效Excel写法但结果与口径不得偏离；缓存值必须可回读。",
     "勾稽差非0、用硬编码结果冒充公式、缺缓存值、COUNTIF/SUMIFS判据写成引用而非显式字面量。"],
    ["一次性事件台账与证据链完整性",
     f"正确建立一次性事件台账：一次性大单剔除{len(bulk_events)}个事件共{bulk_units_total}件、批量退货冲正{len(return_reversal)}个月共{reversal_excess}件；每个事件含事件量、报表值、清洗值、剔除/冲正量、金额影响与证据编号，且不进入基线需求。",
     "一次性事件必须从基线剔除但保留事件记录，否则大单会虚增需求、批量退货会扭曲退货率；事件台账是清洗可审计与后续客户/供应商跟进的依据。",
     "交付物「一次性事件台账」；附件04「证据台账」E-BULK/E-RET；附件02「清洗规则矩阵」OUT-02/RET-01。",
     f"大单{len(bulk_events)}个共{bulk_units_total}件；退货冲正{len(return_reversal)}个月{reversal_excess}件；事件量与金额影响可复算。",
     "大单剔除量=报表件数-清洗件数；退货冲正量=报表退货-清洗退货；事件金额影响按标准单价计；证据编号必须可回查附件04。",
     "把大单留在基线、事件台账漏记金额影响、证据编号为空、把冲正量方向写反。"],
    ["边界判例与治理改进（加分项）",
     "在完成基础清洗外，完整覆盖边界判例：缺失值填充策略分歧（相邻缺失月不同策略）、异常值阈值恰压线（=3倍保留）、无证据尖峰保留、退货率恰压线（=15.000%保留）、退货率异常冲正与无证据保留、口径列错位；并提出前置治理建议（入仓前置校验、爬坡监控、大单标记、口径补标）。",
     "高质量清洗不仅处理本批次，还应把边界规则沉淀为入仓前置校验，降低下批次口径复发风险。",
     "交付物「边界判例库」「清洗报告与后续动作」；附件02「清洗规则矩阵」。",
     "至少覆盖8类边界判例且判定正确；治理建议至少3项且与本批次缺失/异常/口径/退货数据直接对应。",
     "判例可侧重解释深度，但不得改变已适用的规则与阈值；治理建议须可执行。",
     "漏掉恰压线判例、把保留判例当异常处理、治理建议泛泛而谈未引用具体规则或数字。"],
]

spec = {
    "tid": TID,
    "s2": "需求预测工作流",
    "s3": "清洗商品销量历史",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售需求计划与销量数据治理经验，主导过月度销量历史清洗、缺失值填充、异常值识别、退货冲正与口径还原；熟悉断货/新品爬坡/系统漏采分类、一次性大单判定、毛销vs净销与件数vs金额口径统一、恰压线边界判例，能够把原始报表清洗为可审计的Excel基线工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_销量历史批次总账.xlsx；附件02_清洗规则与口径基准.xlsx；附件03_原始销量提取明细.xlsx；附件04_异常与事件证据台账.xlsx；附件05_复核分派与数据血缘索引.xlsx",
    "long_attach1": "5份附件分别承载10SKU×36月覆盖矩阵与SKU主数据、17条清洗规则与阈值口径基准、360行原始销量提取明细、24条异常与事件证据、复核分派与数据血缘。销量清洗必须跨附件关联规则阈值、报表原值、断货/大单/退货/口径证据和复核节点，缺少任一附件都无法唯一复算清洗后基线、命中台账、恰压线判例或三口径勾稽，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel销量历史清洗基线报告，内含360个单元格的清洗后毛销/退货/净销、命中规则台账、边界判例、口径还原明细、一次性事件台账和三口径勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐格证据链、COUNTIF/SUMIFS复核和勾稽差验证，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "需求计划数据清洗专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 清洗商品销量历史 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 清洗商品销量历史 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 清洗商品销量历史 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 需求计划数据治理组：2023-01至2025-12 共36个月、10个SKU的月度销量历史清洗，处理缺失值（断货期/新品爬坡/系统漏采）、异常值（录入错误/一次性大单）、退货冲正与口径还原（毛销vs净销、件数vs金额），输出清洗后基线序列+清洗规则命中台账。任务链路为覆盖矩阵→规则基准锁定→原始提取→缺失/异常/口径/退货四类清洗→基线序列→命中台账→勾稽校验。

meta 说明：本题为 wave_63 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 网格规模：{total_cells} 个单元格（10 SKU×36 月）；在售 {len(on_market)}、未上市 {len(prelaunch)}、缺失 {len(missing_cells)}、正常上报 {len(reported_cells)}；计入基线 {len(baseline)}。
- 命中台账：{len(hit_cells)} 行；MISS-01断货{rule_counts['MISS-01']}、MISS-02未上市{rule_counts['MISS-02']}、MISS-03爬坡{rule_counts['MISS-03']}、MISS-04漏采{rule_counts['MISS-04']}；OUT-01录入{rule_counts['OUT-01']}、OUT-02大单{rule_counts['OUT-02']}、OUT-03恰压线{rule_counts['OUT-03']}、OUT-04无证据{rule_counts['OUT-04']}；CAL-01净销{rule_counts['CAL-01']}、CAL-02金额{rule_counts['CAL-02']}、CAL-03未标注{rule_counts['CAL-03']}、CAL-04列错位{rule_counts['CAL-04']}；RET-01冲正{rule_counts['RET-01']}、RET-02恰压线{rule_counts['RET-02']}、RET-03无证据{rule_counts['RET-03']}。
- 大单剔除：{len(bulk_events)} 个事件共 {bulk_units_total} 件；退货冲正：{len(return_reversal)} 个月共 {reversal_excess} 件。
- 清洗后基线：毛销 {fmt_units(clean_units_total)} 件/{fmt_money(clean_amount_total)} 元，退货 {fmt_units(clean_ret_total)} 件/{fmt_money(clean_ret_amount_total)} 元，净销 {fmt_units(clean_net_units_total)} 件/{fmt_money(clean_net_amount_total)} 元；三口径勾稽差均为 0。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_销量历史批次总账.xlsx、附件02_清洗规则与口径基准.xlsx、附件03_原始销量提取明细.xlsx、附件04_异常与事件证据台账.xlsx、附件05_复核分派与数据血缘索引.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 清洗商品销量历史 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 清洗商品销量历史

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 清洗商品销量历史 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH}：10个SKU×36个月（2023-01至2025-12）月度销量历史清洗，处理缺失值（断货/新品爬坡/系统漏采）、异常值（录入错误/一次性大单）、退货冲正与口径还原（毛销vs净销、件数vs金额），输出清洗后基线序列与清洗规则命中台账 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**销量历史清洗**，不是需求预测建模、异常检测报表或库存补货建议；清洗输出是基线序列而非预测值。
- 核心证据是SKU主数据、17条清洗规则、360行原始报表、断货/大单/退货/口径证据和复核节点。
- 五类规则：MISS缺失值（断货归零/未上市剔除/插值/分歧裁决）、OUT异常值（录入还原/大单剔除/恰压线与无证据保留）、CAL口径还原（净销/金额/未标注/列错位）、RET退货冲正（异常冲正/恰压线与无证据保留）、BASE基线定义。
- 边界判例：缺失值填充策略分歧（相邻缺失月不同策略）、异常值阈值恰压线（=3倍中位数保留）、退货率异常月冲正（>15%有证据冲正，=15.000%与无证据保留）。
- 三口径勾稽：件数/金额/退货分别闭合，净销=毛销-退货恒等，勾稽差必须=0。

## 关键数字（tmp/stats.json 实算）

- 网格：{total_cells}个单元格；在售{len(on_market)}、未上市{len(prelaunch)}、缺失{len(missing_cells)}、正常上报{len(reported_cells)}；基线{len(baseline)}。
- 命中台账{len(hit_cells)}行；规则分布：{dict(rule_counts)}。
- 大单剔除{len(bulk_events)}个事件{bulk_units_total}件；退货冲正{len(return_reversal)}个月{reversal_excess}件。
- 清洗后基线：毛销{fmt_units(clean_units_total)}件/{fmt_money(clean_amount_total)}元，净销{fmt_units(clean_net_units_total)}件/{fmt_money(clean_net_amount_total)}元；勾稽差0。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_销量历史批次总账.xlsx, 附件02_清洗规则与口径基准.xlsx, 附件03_原始销量提取明细.xlsx, 附件04_异常与事件证据台账.xlsx, 附件05_复核分派与数据血缘索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：清洗结论总览/SKU月度清洗明细/清洗规则命中台账/边界判例库/口径还原明细/一次性事件台账/清洗报告与后续动作，含真实Excel公式与OOXML缓存值） |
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
# 十四、禁用词扫描与 stats.json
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

# SKU 级汇总
sku_summary = []
for s in SKUS:
    sub = [c for c in cells if c["sku_id"] == s["id"]]
    sku_summary.append(dict(
        sku_id=s["id"], name=s["name"], cat=s["cat"], launch=s["launch"],
        on_market=sum(1 for c in sub if c["on_market"]),
        missing=sum(1 for c in sub if c["data_status"].startswith("缺失")),
        hits=sum(1 for c in sub if c["rule"] != "无"),
        clean_units=sum(c["clean_p"] for c in sub if c["include_baseline"] == "是"),
        clean_amount=float(q2(sum(c["clean_q"] for c in sub if c["include_baseline"] == "是"))),
    ))

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    clean_date=CLEAN_DATE.isoformat(),
    extract_date=EXTRACT_DATE.isoformat(),
    review_date=REVIEW_DATE.isoformat(),
    issue_date=ISSUE_DATE.isoformat(),
    window=dict(start="2023-01", end="2025-12", months=N_MONTHS),
    scenario="10个SKU×36个月月度销量历史清洗：缺失值/异常值/退货冲正/口径还原，输出基线序列与命中台账",
    thresholds=dict(
        outlier_mult=OUTLIER_MULT,
        median_window=MEDIAN_WINDOW,
        return_rate_limit=float(RETURN_RATE_LIMIT),
        amount_tolerance=float(AMOUNT_TOL),
        interp_method="相邻有效月线性插值取整",
        ratio_precision=RATIO6,
        money_precision=2,
    ),
    grid=dict(
        total_cells=total_cells,
        on_market=len(on_market),
        prelaunch=len(prelaunch),
        missing=len(missing_cells),
        reported=len(reported_cells),
        baseline=len(baseline),
        hit_cells=len(hit_cells),
        closures=dict(
            total_is_360=total_cells == 360,
            market_plus_prelaunch=len(on_market) + len(prelaunch) == total_cells,
            market_eq_missing_plus_reported=len(on_market) == len(missing_cells) + len(reported_cells),
            baseline_eq_market=len(baseline) == len(on_market),
        ),
    ),
    rule_hits=dict(
        counts=dict(rule_counts),
        ledger_rows=len(hit_cells),
        closures={r: rule_counts[r] == expected_rule_counts[r] for r in expected_rule_counts},
    ),
    adjust_types=dict(adj_counts),
    baseline_totals=dict(
        gross_units=clean_units_total,
        gross_amount=float(q2(clean_amount_total)),
        return_units=clean_ret_total,
        return_amount=float(q2(clean_ret_amount_total)),
        net_units=clean_net_units_total,
        net_amount=float(q2(clean_net_amount_total)),
        avg_monthly_gross_units_per_cell=float(q2(D(clean_units_total) / D(len(baseline)))),
    ),
    reconciliation=dict(
        raw=dict(units=raw_units_total, amount=float(q2(raw_amount_total)),
                 ret_units=raw_ret_total, ret_amount=float(q2(raw_ret_amount_total))),
        adjustments=dict(units=adj_units_total, amount=float(q2(adj_amount_total)),
                         ret_units=adj_ret_total),
        units_closure_diff=raw_units_total + adj_units_total - clean_units_total,
        amount_closure_diff=float(q2(raw_amount_total + adj_amount_total) - q2(clean_amount_total)),
        ret_closure_diff=raw_ret_total + adj_ret_total - clean_ret_total,
        net_identity_units=clean_net_units_total == clean_units_total - clean_ret_total,
        net_identity_amount=q2(clean_net_amount_total) == q2(clean_amount_total - clean_ret_amount_total),
    ),
    events=dict(
        bulk_orders=[dict(sku_id=c["sku_id"], ym=c["ym"], qty=c["bulk_qty"], evidence=c["evidence"]) for c in bulk_events],
        bulk_units_total=bulk_units_total,
        return_reversals=[dict(sku_id=c["sku_id"], ym=c["ym"], excess=(c["reported_ret_units"] or 0) - c["clean_r"], evidence=c["evidence"]) for c in return_reversal],
        reversal_excess=reversal_excess,
    ),
    boundary_cases=dict(
        missing_fill_strategy_conflict="BB-F02 2024-10断货归零 vs 2024-11漏采插值",
        new_launch_boundary=f"BB-T02 {ym_of(25)}未上市 vs {ym_of(26)}上架首月",
        outlier_exact_threshold=f"BB-F02 2024-12 =3倍中位数保留(OUT-03)",
        outlier_no_evidence=f"BB-W01 2025-11 超3倍无证据保留(OUT-04)",
        return_rate_exact=f"BB-W02 {RET15_YM} 退货率15.000%保留(RET-02)",
        return_rate_reversal="BB-F01 2025-06 批量退货冲正(RET-01)",
        return_rate_no_evidence="BB-B02 2025-09 约16%无证据保留(RET-03)",
        caliber_colshift="BB-F02 2025-07 件数列错位还原(CAL-04)",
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
    sku_summary=sku_summary,
    defect_cells=[dict(sku_id=c["sku_id"], ym=c["ym"], rule=c["rule"], adj=c["adj"],
                       reported=c["reported_units"], clean=c["clean_p"], evidence=c["evidence"])
                  for c in hit_cells if c["on_market"]],
    assertions=dict(
        total_is_360=total_cells == 360,
        market_eq_316=len(on_market) == 316,
        prelaunch_eq_44=len(prelaunch) == 44,
        missing_eq_10=len(missing_cells) == 10,
        reported_eq_306=len(reported_cells) == 306,
        baseline_eq_316=len(baseline) == 316,
        hit_cells_eq_69=len(hit_cells) == 69,
        rule_counts_match=all(rule_counts[r] == expected_rule_counts[r] for r in expected_rule_counts),
        units_reconciliation=raw_units_total + adj_units_total == clean_units_total,
        amount_reconciliation=q2(raw_amount_total + adj_amount_total) == q2(clean_amount_total),
        ret_reconciliation=raw_ret_total + adj_ret_total == clean_ret_total,
        net_units_identity=clean_net_units_total == clean_units_total - clean_ret_total,
        net_amount_identity=q2(clean_net_amount_total) == q2(clean_amount_total - clean_ret_amount_total),
        bulk_events_eq_3=len(bulk_events) == 3,
        reversal_events_eq_1=len(return_reversal) == 1,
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
    "total": total_cells, "on_market": len(on_market), "missing": len(missing_cells),
    "reported": len(reported_cells), "baseline": len(baseline), "hits": len(hit_cells),
    "rule_counts": dict(rule_counts), "bulk_units": bulk_units_total,
    "reversal_excess": reversal_excess, "clean_units": clean_units_total,
    "clean_amount": float(q2(clean_amount_total)), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
