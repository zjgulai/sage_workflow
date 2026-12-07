#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538740195113 履约网络规划工作流 > 测算履约网络成本（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-02 至 2026-03 全履约网络成本结构化测算，覆盖仓储租金/人力/设备折旧、
      干线/支线运输、末端配送、逆向物流；输出单均成本、成本占比、环比变动归因、分摊口径边界、
      逆向成本异常仓、单均成本压线对比与成本优化机会清单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037538740195113"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-03履约网络成本"
PERIOD_PREV = "2026-02"
PERIOD_CURR = "2026-03"
MONTHS = [PERIOD_PREV, PERIOD_CURR]
CLOSE_DATE = date(2026, 4, 5)
DATA_CUTOFF = date(2026, 3, 31)
UNIT_COST_LINE = Decimal("24.00")
NEAR_LINE_LOWER = Decimal("23.95")
REVERSE_PER_ORDER_LINE = Decimal("1.80")
REVERSE_RATIO_LINE = Decimal("0.080000")
MONEY_PRECISION = 2
RATIO_PRECISION = 6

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
NUM6_FMT = "0.000000"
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


def xlq(s):
    return '"' + str(s).replace('"', '""') + '"'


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
# 二、仓库、订单、分摊基数与成本输入事实
# ============================================================
WAREHOUSES = [
    dict(code="WH-SH", name="上海青浦仓", region="华东", tier="中心仓", shared_user=True,
         cost_center="CC-SH01", manager="仓储运营A", orders={PERIOD_PREV: 30000, PERIOD_CURR: 31500},
         alloc_base={PERIOD_PREV: 30000, PERIOD_CURR: 31500}, reverse_orders={PERIOD_PREV: 1120, PERIOD_CURR: 1210},
         reverse_pieces={PERIOD_PREV: 1260, PERIOD_CURR: 1365}),
    dict(code="WH-HZ", name="杭州钱塘仓", region="华东", tier="区域仓", shared_user=True,
         cost_center="CC-HZ02", manager="仓储运营B", orders={PERIOD_PREV: 14500, PERIOD_CURR: 15100},
         alloc_base={PERIOD_PREV: 14500, PERIOD_CURR: 14800}, reverse_orders={PERIOD_PREV: 610, PERIOD_CURR: 650},
         reverse_pieces={PERIOD_PREV: 690, PERIOD_CURR: 735}),
    dict(code="WH-SZ", name="深圳宝安仓", region="华南", tier="中心仓", shared_user=False,
         cost_center="CC-SZ03", manager="仓储运营C", orders={PERIOD_PREV: 21000, PERIOD_CURR: 21800},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 900, PERIOD_CURR: 965},
         reverse_pieces={PERIOD_PREV: 1015, PERIOD_CURR: 1085}),
    dict(code="WH-BJ", name="北京通州仓", region="华北", tier="区域仓", shared_user=False,
         cost_center="CC-BJ04", manager="仓储运营D", orders={PERIOD_PREV: 16000, PERIOD_CURR: 17100},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 700, PERIOD_CURR: 790},
         reverse_pieces={PERIOD_PREV: 790, PERIOD_CURR: 890}),
    dict(code="WH-WH", name="武汉江夏仓", region="华中", tier="区域仓", shared_user=False,
         cost_center="CC-WH05", manager="仓储运营E", orders={PERIOD_PREV: 12500, PERIOD_CURR: 13200},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 560, PERIOD_CURR: 620},
         reverse_pieces={PERIOD_PREV: 630, PERIOD_CURR: 700}),
    dict(code="WH-CD", name="成都双流仓", region="西南", tier="区域仓", shared_user=False,
         cost_center="CC-CD06", manager="仓储运营F", orders={PERIOD_PREV: 11000, PERIOD_CURR: 12100},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 490, PERIOD_CURR: 555},
         reverse_pieces={PERIOD_PREV: 550, PERIOD_CURR: 625}),
    dict(code="WH-XA", name="西安沣东仓", region="西北", tier="前置仓", shared_user=False,
         cost_center="CC-XA07", manager="仓储运营G", orders={PERIOD_PREV: 6500, PERIOD_CURR: 7200},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 330, PERIOD_CURR: 420},
         reverse_pieces={PERIOD_PREV: 372, PERIOD_CURR: 475}),
    dict(code="WH-SY", name="沈阳浑南仓", region="东北", tier="前置仓", shared_user=False,
         cost_center="CC-SY08", manager="仓储运营H", orders={PERIOD_PREV: 5800, PERIOD_CURR: 6400},
         alloc_base={PERIOD_PREV: 0, PERIOD_CURR: 0}, reverse_orders={PERIOD_PREV: 280, PERIOD_CURR: 330},
         reverse_pieces={PERIOD_PREV: 315, PERIOD_CURR: 370}),
]
WH_BY_CODE = {w["code"]: w for w in WAREHOUSES}
assert len(WAREHOUSES) == 8

# 输入成本事实，单位：元。shared_alloc 不在此处，华东共享分拣中心折旧池单独输入并在交付物中按口径分摊。
# 字段顺序：rent/labor/dep_direct/trunk/branch/lastmile/reverse。
COST_INPUT = {
    "WH-SH": {PERIOD_PREV: dict(rent="92000", labor="139000", dep_direct="26000", trunk="68000", branch="36000", lastmile="136000", reverse="29000"),
              PERIOD_CURR: dict(rent="92000", labor="146000", dep_direct="26000", trunk="72000", branch="38500", lastmile="143000", reverse="31000")},
    "WH-HZ": {PERIOD_PREV: dict(rent="56000", labor="76000", dep_direct="17000", trunk="35000", branch="19000", lastmile="62000", reverse="17000"),
              PERIOD_CURR: dict(rent="58000", labor="82000", dep_direct="18000", trunk="38000", branch="21000", lastmile="67000", reverse="18944.28")},
    "WH-SZ": {PERIOD_PREV: dict(rent="78000", labor="108000", dep_direct="22000", trunk="51000", branch="30000", lastmile="97000", reverse="25000"),
              PERIOD_CURR: dict(rent="78000", labor="113000", dep_direct="22000", trunk="54500", branch="32000", lastmile="102000", reverse="27000")},
    "WH-BJ": {PERIOD_PREV: dict(rent="62000", labor="90000", dep_direct="21000", trunk="45000", branch="27000", lastmile="106000", reverse="22000"),
              PERIOD_CURR: dict(rent="64000", labor="98000", dep_direct="22000", trunk="50000", branch="30000", lastmile="122000", reverse="24571")},
    "WH-WH": {PERIOD_PREV: dict(rent="50000", labor="74000", dep_direct="17000", trunk="36000", branch="21000", lastmile="80000", reverse="21000"),
              PERIOD_CURR: dict(rent="51000", labor="78000", dep_direct="18000", trunk="39000", branch="23000", lastmile="83908", reverse="23760")},
    "WH-CD": {PERIOD_PREV: dict(rent="46000", labor="62000", dep_direct="15000", trunk="32000", branch="18000", lastmile="67000", reverse="18000"),
              PERIOD_CURR: dict(rent="46000", labor="68000", dep_direct="15000", trunk="36000", branch="20000", lastmile="73000", reverse="21000")},
    "WH-XA": {PERIOD_PREV: dict(rent="35000", labor="43000", dep_direct="12000", trunk="23000", branch="16000", lastmile="43000", reverse="11500"),
              PERIOD_CURR: dict(rent="35000", labor="45000", dep_direct="12000", trunk="25000", branch="17000", lastmile="47000", reverse="16000")},
    "WH-SY": {PERIOD_PREV: dict(rent="30000", labor="36000", dep_direct="10000", trunk="19000", branch="13000", lastmile="36000", reverse="9500"),
              PERIOD_CURR: dict(rent="30000", labor="39000", dep_direct="10000", trunk="21000", branch="14500", lastmile="39500", reverse="11200")},
}
for wh, by_month in COST_INPUT.items():
    assert wh in WH_BY_CODE
    assert set(by_month) == set(MONTHS)
    for month in MONTHS:
        for key in ["rent", "labor", "dep_direct", "trunk", "branch", "lastmile", "reverse"]:
            by_month[month][key] = D(by_month[month][key])

SHARED_POOL = {PERIOD_PREV: D("180000"), PERIOD_CURR: D("186000")}
CATEGORY_LABELS = {
    "rent": "仓储租金",
    "labor": "仓储人力",
    "dep_direct": "仓储设备折旧",
    "trunk": "运输干线",
    "branch": "运输支线",
    "lastmile": "末端配送",
    "reverse": "逆向物流",
}
CATEGORY_LAYER = {
    "rent": "仓储", "labor": "仓储", "dep_direct": "仓储",
    "trunk": "运输", "branch": "运输",
    "lastmile": "末端配送", "reverse": "逆向物流",
}


def split_amount(total, ratios):
    total = D(total)
    out = []
    used = D("0")
    for ratio in ratios[:-1]:
        amt = q2(total * D(ratio))
        out.append(amt)
        used += amt
    out.append(total - used)
    assert sum(out) == total
    return out


cost_entries = []
seq = 1


def add_cost_entry(month, wh_code, wh_name, key, subitem, amount, nature, source_attachment, source_doc):
    global seq
    cost_entries.append(dict(
        entry_id=f"CE26-{seq:04d}", month=month, warehouse_code=wh_code, warehouse_name=wh_name,
        cost_layer=CATEGORY_LAYER[key] if key in CATEGORY_LAYER else "仓储",
        cost_category=CATEGORY_LABELS.get(key, "仓储设备折旧"), cost_item=subitem,
        allocation_nature=nature, amount=D(amount), source_doc=source_doc,
        source_attachment=source_attachment,
    ))
    seq += 1


SPLIT_PLAN = {
    "rent": [("仓库租赁费", 1)],
    "labor": [("仓储基础人力", "0.88"), ("波峰临时人力", "0.12")],
    "dep_direct": [("仓内分拣设备折旧", "0.65"), ("仓储配套设备折旧", "0.35")],
    "trunk": [("工厂至仓干线", "0.68"), ("仓间补货干线", "0.32")],
    "branch": [("仓至城市站点支线", "0.55"), ("仓至末端网点支线", "0.45")],
    "lastmile": [("末端派送结算A", "0.70"), ("末端派送结算B", "0.30")],
    "reverse": [("逆向揽收运输", "0.60"), ("退件检测处理", "0.40")],
}
SOURCE_ATT = {
    "rent": "附件02", "labor": "附件02", "dep_direct": "附件02",
    "trunk": "附件03", "branch": "附件03", "lastmile": "附件03", "reverse": "附件05",
}
for wh in WAREHOUSES:
    for month in MONTHS:
        for key in ["rent", "labor", "dep_direct", "trunk", "branch", "lastmile", "reverse"]:
            total = COST_INPUT[wh["code"]][month][key]
            plan = SPLIT_PLAN[key]
            amounts = split_amount(total, [p[1] for p in plan]) if len(plan) > 1 else [total]
            for (subitem, _), amount in zip(plan, amounts):
                add_cost_entry(
                    month, wh["code"], wh["name"], key, subitem, amount, "直接归集", SOURCE_ATT[key],
                    f"{wh['cost_center']}/{month}/{key.upper()}-{seq:03d}",
                )
for month in MONTHS:
    add_cost_entry(
        month, "POOL-HD", "华东共享分拣中心", "dep_direct", "共享自动分拣设备折旧", SHARED_POOL[month],
        "共享待分摊", "附件02", f"POOL-HD/{month}/SHARED-DEP",
    )
assert len(cost_entries) == 210

# 输入成本明细回勾：直接归集分仓分项必须等于输入事实。
entry_direct_totals = defaultdict(lambda: defaultdict(Decimal))
for e in cost_entries:
    if e["allocation_nature"] == "直接归集":
        key = {v: k for k, v in CATEGORY_LABELS.items()}[e["cost_category"]]
        entry_direct_totals[(e["warehouse_code"], e["month"])][key] += e["amount"]
for wh in WAREHOUSES:
    for month in MONTHS:
        for key in ["rent", "labor", "dep_direct", "trunk", "branch", "lastmile", "reverse"]:
            assert entry_direct_totals[(wh["code"], month)][key] == COST_INPUT[wh["code"]][month][key]

# ============================================================
# 三、共享分摊、全链路成本、判线、异常与环比归因实算
# ============================================================
shared_alloc = {}
allocation_meta = {}
shared_users = [w for w in WAREHOUSES if w["shared_user"]]
assert [w["code"] for w in shared_users] == ["WH-SH", "WH-HZ"]
for month in MONTHS:
    denom = sum(w["alloc_base"][month] for w in shared_users)
    residual_wh = max(shared_users, key=lambda x: x["alloc_base"][month])["code"]
    non_residual = [w for w in shared_users if w["code"] != residual_wh]
    assert len(non_residual) == 1
    nr = non_residual[0]["code"]
    nr_alloc = q2(SHARED_POOL[month] * D(WH_BY_CODE[nr]["alloc_base"][month]) / D(denom))
    residual_alloc = SHARED_POOL[month] - nr_alloc
    shared_alloc[(nr, month)] = nr_alloc
    shared_alloc[(residual_wh, month)] = residual_alloc
    allocation_meta[month] = dict(pool=SHARED_POOL[month], denominator=denom, residual_wh=residual_wh,
                                  non_residual=nr, non_residual_alloc=nr_alloc, residual_alloc=residual_alloc)
    assert shared_alloc[(nr, month)] + shared_alloc[(residual_wh, month)] == SHARED_POOL[month]


def unit_status(unit_cost):
    unit_cost = q6(unit_cost)
    if unit_cost > UNIT_COST_LINE:
        return "超线"
    if unit_cost == UNIT_COST_LINE:
        return "压线达标"
    if unit_cost >= NEAR_LINE_LOWER:
        return "压线下方观察"
    return "低于控制线"


def reverse_status(reverse_per_order, reverse_ratio):
    per = q6(reverse_per_order)
    ratio = q6(reverse_ratio)
    if per > REVERSE_PER_ORDER_LINE or ratio > REVERSE_RATIO_LINE:
        return "异常仓"
    if per == REVERSE_PER_ORDER_LINE or ratio == REVERSE_RATIO_LINE:
        return "压线观察"
    return "正常"


calc = {}
for wh in WAREHOUSES:
    for month in MONTHS:
        c = COST_INPUT[wh["code"]][month]
        alloc = shared_alloc.get((wh["code"], month), D("0.00"))
        warehouse_cost = q2(c["rent"] + c["labor"] + c["dep_direct"] + alloc)
        transport_cost = q2(c["trunk"] + c["branch"])
        total_cost = q2(warehouse_cost + transport_cost + c["lastmile"] + c["reverse"])
        orders = D(wh["orders"][month])
        unit = q6(total_cost / orders)
        rev_ratio = q6(c["reverse"] / total_cost)
        rev_per = q6(c["reverse"] / orders)
        calc[(wh["code"], month)] = dict(
            warehouse_code=wh["code"], warehouse_name=wh["name"], region=wh["region"], month=month,
            forward_orders=wh["orders"][month], allocation_base=wh["alloc_base"][month],
            crossdock_bypass=wh["orders"][month] - wh["alloc_base"][month],
            reverse_orders=wh["reverse_orders"][month], reverse_pieces=wh["reverse_pieces"][month],
            rent=c["rent"], labor=c["labor"], dep_direct=c["dep_direct"], shared_alloc=alloc,
            warehouse_cost=warehouse_cost, trunk=c["trunk"], branch=c["branch"], transport_cost=transport_cost,
            lastmile=c["lastmile"], reverse=c["reverse"], total_cost=total_cost,
            unit_cost=unit, reverse_ratio=rev_ratio, reverse_per_order=rev_per,
            cost_share=D("0"), unit_status=unit_status(unit), reverse_status=reverse_status(rev_per, rev_ratio),
            closure_diff=q2(total_cost - (warehouse_cost + transport_cost + c["lastmile"] + c["reverse"])),
        )

month_orders = {m: sum(w["orders"][m] for w in WAREHOUSES) for m in MONTHS}
month_alloc_base = {m: sum(w["alloc_base"][m] for w in WAREHOUSES) for m in MONTHS}
month_reverse_orders = {m: sum(w["reverse_orders"][m] for w in WAREHOUSES) for m in MONTHS}
month_cost_total = {m: sum(calc[(w["code"], m)] ["total_cost"] for w in WAREHOUSES) for m in MONTHS}
for key, c in calc.items():
    c["cost_share"] = q6(c["total_cost"] / month_cost_total[c["month"]])

group_defs = [
    ("仓储成本", "warehouse_cost"),
    ("运输成本", "transport_cost"),
    ("末端配送", "lastmile"),
    ("逆向物流", "reverse"),
]
group_month_cost = {}
for label, key in group_defs:
    for month in MONTHS:
        group_month_cost[(label, month)] = sum(calc[(w["code"], month)][key] for w in WAREHOUSES)
for month in MONTHS:
    assert sum(group_month_cost[(label, month)] for label, _ in group_defs) == month_cost_total[month]

category_month_cost = {}
for label, key in [("仓储租金", "rent"), ("仓储人力", "labor"), ("直接设备折旧", "dep_direct"),
                   ("分摊设备折旧", "shared_alloc"), ("干线运输", "trunk"), ("支线运输", "branch"),
                   ("末端配送", "lastmile"), ("逆向物流", "reverse")]:
    for month in MONTHS:
        category_month_cost[(label, month)] = sum(calc[(w["code"], month)][key] for w in WAREHOUSES)

network_unit = {m: q6(month_cost_total[m] / D(month_orders[m])) for m in MONTHS}
network_unit_change = q6(network_unit[PERIOD_CURR] - network_unit[PERIOD_PREV])
network_cost_change = q2(month_cost_total[PERIOD_CURR] - month_cost_total[PERIOD_PREV])
network_cost_change_rate = q6(network_cost_change / month_cost_total[PERIOD_PREV])
network_unit_change_rate = q6(network_unit_change / network_unit[PERIOD_PREV])
network_unit_exact = {m: month_cost_total[m] / D(month_orders[m]) for m in MONTHS}
network_unit_change_exact = network_unit_exact[PERIOD_CURR] - network_unit_exact[PERIOD_PREV]
network_unit_change_rate_percent_exact = q6(network_unit_change_exact / network_unit_exact[PERIOD_PREV] * D(100))

attribution = {}
for label, _key in group_defs:
    c0 = group_month_cost[(label, PERIOD_PREV)]
    c1 = group_month_cost[(label, PERIOD_CURR)]
    q0 = D(month_orders[PERIOD_PREV])
    q1 = D(month_orders[PERIOD_CURR])
    u0 = c0 / q0
    u1 = c1 / q1
    change = q2(c1 - c0)
    volume_effect = q2((q1 - q0) * u0)
    rate_effect = q2(change - volume_effect)  # 分位尾差并入效率/单价效应，确保归因闭合到分。
    attribution[label] = dict(prev_cost=c0, curr_cost=c1, change=change, unit_prev=q6(u0), unit_curr=q6(u1),
                              volume_effect=volume_effect, rate_effect=rate_effect,
                              closure=q2(change - volume_effect - rate_effect),
                              change_share=q6(change / network_cost_change))
attrib_total = dict(
    prev_cost=sum(attribution[g]["prev_cost"] for g, _ in group_defs),
    curr_cost=sum(attribution[g]["curr_cost"] for g, _ in group_defs),
    change=sum(attribution[g]["change"] for g, _ in group_defs),
    volume_effect=sum(attribution[g]["volume_effect"] for g, _ in group_defs),
    rate_effect=sum(attribution[g]["rate_effect"] for g, _ in group_defs),
)
attrib_total["closure"] = q2(attrib_total["change"] - attrib_total["volume_effect"] - attrib_total["rate_effect"])
assert attrib_total["prev_cost"] == month_cost_total[PERIOD_PREV]
assert attrib_total["curr_cost"] == month_cost_total[PERIOD_CURR]
assert attrib_total["change"] == network_cost_change
assert attrib_total["closure"] == D("0.00")

# 3月压线对比与逆向异常。
curr_rows = [calc[(w["code"], PERIOD_CURR)] for w in WAREHOUSES]
unit_status_counts = Counter(c["unit_status"] for c in curr_rows)
reverse_status_counts = Counter(c["reverse_status"] for c in curr_rows)
reverse_abnormal_ids = [c["warehouse_code"] for c in curr_rows if c["reverse_status"] == "异常仓"]
unit_over_ids = [c["warehouse_code"] for c in curr_rows if c["unit_status"] == "超线"]
unit_exact_ids = [c["warehouse_code"] for c in curr_rows if c["unit_status"] == "压线达标"]
unit_near_ids = [c["warehouse_code"] for c in curr_rows if c["unit_status"] == "压线下方观察"]
assert reverse_abnormal_ids == ["WH-XA"]
assert unit_over_ids == ["WH-BJ", "WH-XA", "WH-SY"]
assert unit_exact_ids == ["WH-HZ"]
assert unit_near_ids == ["WH-WH"]
assert calc[("WH-HZ", PERIOD_CURR)]["unit_cost"] == UNIT_COST_LINE
assert calc[("WH-BJ", PERIOD_CURR)]["unit_cost"] == Decimal("24.010000")
assert calc[("WH-WH", PERIOD_CURR)]["unit_cost"] == Decimal("23.990000")
assert calc[("WH-WH", PERIOD_CURR)]["reverse_per_order"] == REVERSE_PER_ORDER_LINE
assert calc[("WH-XA", PERIOD_CURR)]["reverse_per_order"] > REVERSE_PER_ORDER_LINE
assert calc[("WH-XA", PERIOD_CURR)]["reverse_ratio"] > REVERSE_RATIO_LINE

# 分摊口径边界：若错误把3月杭州300单越库绕过订单纳入分摊基数。
wrong_denominator = allocation_meta[PERIOD_CURR]["denominator"] + calc[("WH-HZ", PERIOD_CURR)]["crossdock_bypass"]
wrong_hz_base = WH_BY_CODE["WH-HZ"]["alloc_base"][PERIOD_CURR] + calc[("WH-HZ", PERIOD_CURR)]["crossdock_bypass"]
wrong_hz_alloc = q2(SHARED_POOL[PERIOD_CURR] * D(wrong_hz_base) / D(wrong_denominator))
wrong_sh_alloc = SHARED_POOL[PERIOD_CURR] - wrong_hz_alloc
alloc_wrong_impact = q2(wrong_hz_alloc - shared_alloc[("WH-HZ", PERIOD_CURR)])
assert alloc_wrong_impact == q2(shared_alloc[("WH-SH", PERIOD_CURR)] - wrong_sh_alloc)

# 成本优化机会。节省率为附件04给定的管理测算口径，结果均由成本事实实算。
curr_reverse_total = group_month_cost[("逆向物流", PERIOD_CURR)]
non_xa_reverse = curr_reverse_total - calc[("WH-XA", PERIOD_CURR)]["reverse"]
labor_total_curr = category_month_cost[("仓储人力", PERIOD_CURR)]
opportunities = [
    dict(id="OPP-01", theme="逆向物流异常仓治理", scope="WH-XA 西安沣东仓",
         baseline=calc[("WH-XA", PERIOD_CURR)]["reverse"],
         method="把逆向单均成本压回1.80元/单控制线：逆向物流成本-1.80×正向订单数",
         savings=q2(calc[("WH-XA", PERIOD_CURR)]["reverse"] - REVERSE_PER_ORDER_LINE * D(calc[("WH-XA", PERIOD_CURR)]["forward_orders"])),
         priority="高", owner="逆向物流运营", evidence="附件05逆向成本明细与退件证据",
         action="合并远端逆向揽收班次，退件集中至西安城际集货点，复核高破损类目"),
    dict(id="OPP-02", theme="华北运输干线支线整合", scope="WH-BJ 北京通州仓",
         baseline=calc[("WH-BJ", PERIOD_CURR)]["transport_cost"],
         method="干线+支线运输成本×6%整合节省率",
         savings=q2(calc[("WH-BJ", PERIOD_CURR)]["transport_cost"] * D("0.06")),
         priority="高", owner="运输采购", evidence="附件03线路成本明细",
         action="合并低装载仓间补货班次，重谈工厂至仓干线月度阶梯价"),
    dict(id="OPP-03", theme="波峰临时人力压降", scope="全网络仓储人力",
         baseline=labor_total_curr,
         method="仓储人力成本×12%波峰临时人力占比×15%压降率",
         savings=q2(labor_total_curr * D("0.12") * D("0.15")),
         priority="中高", owner="仓储运营", evidence="附件02仓储人力成本明细",
         action="把波峰排班改为跨仓共享池，优先覆盖上海、北京和武汉峰值时段"),
    dict(id="OPP-04", theme="末端配送合同重价", scope="WH-WH 武汉江夏仓",
         baseline=calc[("WH-WH", PERIOD_CURR)]["lastmile"],
         method="末端配送成本×4%重价节省率",
         savings=q2(calc[("WH-WH", PERIOD_CURR)]["lastmile"] * D("0.04")),
         priority="中", owner="末端配送采购", evidence="附件03末端配送结算明细",
         action="按站点密度重谈派送单价，低密度片区切换共同配送"),
    dict(id="OPP-05", theme="非异常仓退件处理损耗压降", scope="除WH-XA外的逆向物流",
         baseline=non_xa_reverse,
         method="非异常仓逆向物流成本×40%退件检测处理占比×8%损耗压降率",
         savings=q2(non_xa_reverse * D("0.40") * D("0.08")),
         priority="中", owner="逆向物流运营", evidence="附件05退件检测处理成本",
         action="统一退回包装防护规范，减少二次破损导致的检测与搬运成本"),
]
for o in opportunities:
    o["annual_savings"] = q2(o["savings"] * D(12))
optimization_savings = sum(o["savings"] for o in opportunities)
optimization_annual_savings = sum(o["annual_savings"] for o in opportunities)
post_optimization_unit = q6((month_cost_total[PERIOD_CURR] - optimization_savings) / D(month_orders[PERIOD_CURR]))
optimization_cost_ratio = q6(optimization_savings / month_cost_total[PERIOD_CURR])
assert optimization_savings == sum(o["savings"] for o in opportunities)

print("core computed", json.dumps({
    "month_cost_total": {m: str(month_cost_total[m]) for m in MONTHS},
    "network_unit": {m: str(network_unit[m]) for m in MONTHS},
    "optimization_savings": str(optimization_savings),
}, ensure_ascii=False))

# ============================================================
# 四、附件01 履约网络成本测算批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓库主数据"
rows = []
for w in WAREHOUSES:
    rows.append([
        w["code"], w["name"], w["region"], w["tier"], "是" if w["shared_user"] else "否",
        w["cost_center"], w["manager"], "履约网络成本测算批次", f"WMS/{w['code']}/MASTER",
    ])
write_table(ws, 1,
            ["仓库编码", "仓库名称", "区域", "仓库类型", "是否使用华东共享分拣中心", "成本中心", "仓库负责人", "批次", "主数据位置"],
            rows, widths=[12, 14, 10, 10, 22, 12, 14, 22, 24],
            title=f"{ENTITY} · 附件01 {BATCH}测算批次仓库主数据（8仓）",
            notes=["口径：仓库主数据只提供成本对象、区域、成本中心和共享分拣中心使用关系，不提供测算结论。"])
ws2 = wb.create_sheet("订单与分摊基数")
order_rows = []
for w in WAREHOUSES:
    for month in MONTHS:
        order_rows.append([
            w["code"], w["name"], month, w["orders"][month], w["alloc_base"][month],
            w["orders"][month] - w["alloc_base"][month], w["reverse_orders"][month], w["reverse_pieces"][month],
            "是" if w["shared_user"] else "否", w["cost_center"], f"OMS/{month}/{w['code']}",
        ])
write_table(ws2, 1,
            ["仓库编码", "仓库名称", "月份", "正向履约订单数", "共享分摊基数订单数", "越库绕过订单数", "逆向订单数", "逆向件数", "共享中心使用标记", "成本中心", "订单证据位置"],
            order_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[12, 14, 10, 14, 18, 14, 12, 12, 16, 12, 28],
            title=f"{ENTITY} · 附件01 订单量与共享分摊基数（16仓月）",
            notes=["口径：正向履约订单数按出库完成时间归属月份；共享分摊基数只统计物理经过华东共享分拣中心的正向订单；越库绕过订单和逆向订单不进入该分摊基数。"])
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["成本对象冻结", date(2026, 4, 1), "履约网络规划", "8个仓、2个月份、7类成本对象冻结"],
    ["仓储费用关账", date(2026, 4, 2), "仓储运营财务", "租金、人力、直接设备折旧和共享折旧池费用关账"],
    ["运输结算关账", date(2026, 4, 2), "运输采购", "干线、支线和末端配送结算单冻结"],
    ["逆向结算关账", date(2026, 4, 3), "逆向物流运营", "逆向揽收和退件检测处理成本冻结"],
    ["证据抽取截止", DATA_CUTOFF, "履约数据分析", "订单、分摊基数、逆向证据与成本单据截止"],
    ["测算复核截止", CLOSE_DATE, "履约网络规划", "分摊、勾稽、判线与优化机会复核截止"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 82],
            title=f"{ENTITY} · 附件01 履约网络成本测算批次节点")
ws4 = wb.create_sheet("边界订单样本")
sample_rows = [
    ["ORD-HZ-260302-00118", "WH-HZ", PERIOD_CURR, "普通正向订单", "经过华东共享分拣中心", "纳入分摊基数", "OMS路由快照"],
    ["ORD-HZ-260318-00971", "WH-HZ", PERIOD_CURR, "紧急越库正向订单", "供应商直发城市站点，未经过共享分拣中心", "不纳入分摊基数", "越库调度单YD-HZ-0318-17"],
    ["ORD-HZ-260318-01004", "WH-HZ", PERIOD_CURR, "紧急越库正向订单", "供应商直发城市站点，未经过共享分拣中心", "不纳入分摊基数", "越库调度单YD-HZ-0318-18"],
    ["RET-HZ-260320-00311", "WH-HZ", PERIOD_CURR, "逆向退回订单", "退回仓内检测，不产生正向出库分拣", "不纳入分摊基数", "逆向物流单RL-HZ-0320-11"],
    ["ORD-SH-260311-00276", "WH-SH", PERIOD_CURR, "普通正向订单", "经过华东共享分拣中心", "纳入分摊基数", "OMS路由快照"],
    ["ORD-BJ-260316-00445", "WH-BJ", PERIOD_CURR, "普通正向订单", "不使用华东共享分拣中心", "不进入华东分摊池", "OMS路由快照"],
]
write_table(ws4, 1,
            ["订单/单据号", "仓库编码", "月份", "单据类型", "物理路径事实", "分摊基数处理口径", "证据位置"],
            sample_rows, widths=[22, 12, 10, 18, 52, 22, 30],
            title=f"{ENTITY} · 附件01 分摊边界订单样本",
            notes=["口径：本表是物理路径证据样本；300单杭州3月紧急越库订单均有同类调度单，不按订单归属仓自动纳入分摊基数。"])
wb.save(os.path.join(ATT, "附件01_履约网络成本测算批次总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 仓储成本明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓储成本明细"
storage_rows = []
for e in cost_entries:
    if e["cost_layer"] == "仓储":
        storage_rows.append([
            e["entry_id"], e["month"], e["warehouse_code"], e["warehouse_name"], e["cost_category"], e["cost_item"],
            e["allocation_nature"], e["amount"], e["source_doc"], e["source_attachment"],
        ])
write_table(ws, 1,
            ["成本流水号", "月份", "仓库/成本池编码", "仓库/成本池名称", "成本类别", "成本子项", "归集性质", "金额元", "证据单据", "来源附件"],
            storage_rows, fmts={8: NUM2_FMT}, widths=[12, 10, 16, 18, 14, 24, 12, 14, 32, 12],
            title=f"{ENTITY} · 附件02 仓储租金人力设备折旧成本明细（{len(storage_rows)}行）",
            notes=["口径：直接归集金额按仓库成本中心录入；共享自动分拣设备折旧在本文档保持共享待分摊，不在附件中预分摊。"])
ws2 = wb.create_sheet("共享折旧池")
pool_rows = []
for month in MONTHS:
    pool_rows.append([
        f"POOL-HD-{month}", month, "华东共享分拣中心", "自动分拣设备组", SHARED_POOL[month],
        "上海青浦仓、杭州钱塘仓", "待按物理经过分拣中心的正向订单分摊", f"FA-POOL-HD/{month}",
    ])
write_table(ws2, 1,
            ["成本池编号", "月份", "成本池", "资产组", "待分摊金额元", "服务仓库", "分摊状态", "资产折旧凭证"],
            pool_rows, fmts={5: NUM2_FMT}, widths=[18, 10, 20, 18, 16, 34, 48, 26],
            title=f"{ENTITY} · 附件02 华东共享分拣中心设备折旧池")
ws3 = wb.create_sheet("成本中心映射")
map_rows = []
for w in WAREHOUSES:
    map_rows.append([w["cost_center"], w["code"], w["name"], w["region"], w["manager"], "仓储/运输/末端/逆向全链路成本对象"])
write_table(ws3, 1,
            ["成本中心", "仓库编码", "仓库名称", "区域", "责任人", "归集范围"], map_rows,
            widths=[12, 12, 14, 10, 14, 52], title=f"{ENTITY} · 附件02 成本中心映射")
wb.save(os.path.join(ATT, "附件02_仓储成本明细台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 运输与末端配送成本明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "运输成本明细"
transport_rows = []
for e in cost_entries:
    if e["cost_layer"] == "运输":
        transport_rows.append([
            e["entry_id"], e["month"], e["warehouse_code"], e["warehouse_name"], e["cost_category"], e["cost_item"],
            e["amount"], e["source_doc"], "运输结算系统",
        ])
write_table(ws, 1,
            ["成本流水号", "月份", "仓库编码", "仓库名称", "成本类别", "线路/子项", "金额元", "结算单据", "来源系统"],
            transport_rows, fmts={7: NUM2_FMT}, widths=[12, 10, 12, 14, 12, 28, 14, 34, 16],
            title=f"{ENTITY} · 附件03 干线支线运输成本明细（{len(transport_rows)}行）",
            notes=["口径：干线成本覆盖工厂至仓和仓间补货；支线成本覆盖仓至城市站点/末端网点。金额为结算事实，不包含测算分摊结果。"])
ws2 = wb.create_sheet("末端配送明细"
)
lastmile_rows = []
for e in cost_entries:
    if e["cost_layer"] == "末端配送":
        lastmile_rows.append([
            e["entry_id"], e["month"], e["warehouse_code"], e["warehouse_name"], e["cost_item"],
            e["amount"], e["source_doc"], "末端配送结算系统",
        ])
write_table(ws2, 1,
            ["成本流水号", "月份", "仓库编码", "仓库名称", "结算子项", "金额元", "结算单据", "来源系统"],
            lastmile_rows, fmts={6: NUM2_FMT}, widths=[12, 10, 12, 14, 24, 14, 34, 18],
            title=f"{ENTITY} · 附件03 末端配送成本明细（{len(lastmile_rows)}行）")
ws3 = wb.create_sheet("线路成本驱动")
driver_rows = []
for w in WAREHOUSES:
    base_km = {"WH-SH": 420, "WH-HZ": 390, "WH-SZ": 610, "WH-BJ": 560, "WH-WH": 520, "WH-CD": 680, "WH-XA": 760, "WH-SY": 720}[w["code"]]
    fill = {"WH-SH": "0.84", "WH-HZ": "0.82", "WH-SZ": "0.83", "WH-BJ": "0.68", "WH-WH": "0.76", "WH-CD": "0.78", "WH-XA": "0.72", "WH-SY": "0.74"}[w["code"]]
    driver_rows.append([w["code"], w["name"], base_km, D(fill), "干线月均行驶里程", "车辆装载率", f"LINE/{w['code']}"])
write_table(ws3, 1,
            ["仓库编码", "仓库名称", "干线平均里程公里", "3月平均装载率", "里程口径", "装载率口径", "线路证据位置"],
            driver_rows, fmts={3: INT_FMT, 4: PCT6_FMT}, widths=[12, 14, 18, 14, 24, 20, 26],
            title=f"{ENTITY} · 附件03 运输线路成本驱动事实",
            notes=["口径：装载率是运输优化机会的事实输入；附件不预先计算优化节省额。"])
wb.save(os.path.join(ATT, "附件03_运输与末端配送成本明细.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 成本分摊口径、判线与优化测算规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "成本分层口径"
layer_rows = [
    ["仓储成本", "仓储租金", "仓内租赁费", "直接归集到仓库成本中心", "不得按订单重新分摊"],
    ["仓储成本", "仓储人力", "基础人力与波峰临时人力", "直接归集到仓库成本中心", "波峰临时人力占比用于优化机会测算"],
    ["仓储成本", "仓储设备折旧", "仓内设备直接折旧和共享分拣中心折旧", "直接折旧直接归集；共享折旧按规则分摊", "共享折旧不得按订单归属仓自动分摊"],
    ["运输成本", "运输干线", "工厂至仓、仓间补货", "直接归集到目的仓/服务仓", "不得并入末端配送"],
    ["运输成本", "运输支线", "仓至城市站点、仓至末端网点", "直接归集到发货仓", "不得并入干线"],
    ["末端配送", "末端配送", "派送结算A/B", "直接归集到发货仓", "按正向履约订单计算单均"],
    ["逆向物流", "逆向物流", "逆向揽收运输、退件检测处理", "直接归集到接收/处理仓", "不进入正向订单分摊基数"],
]
write_table(ws, 1,
            ["成本层级", "成本类别", "覆盖范围", "归集口径", "禁混口径"], layer_rows,
            widths=[14, 14, 42, 48, 52], title=f"{ENTITY} · 附件04 全链路成本分层与归集口径")
ws2 = wb.create_sheet("共享分摊规则")
alloc_rule_rows = [
    ["ALLOC-01", "分摊对象", "华东共享分拣中心共享自动分拣设备折旧池", "按月份分摊", "上海青浦仓、杭州钱塘仓"],
    ["ALLOC-02", "分摊分子", "仓库物理经过共享分拣中心的正向履约订单数", "以OMS路由快照为准", "订单归属仓不是充分条件"],
    ["ALLOC-03", "排除项1", "紧急越库订单", "供应商直发城市站点、未经过共享分拣中心", "杭州3月300单属于此边界"],
    ["ALLOC-04", "排除项2", "逆向退回订单", "退回仓内检测不产生正向出库分拣", "不得计入分摊基数"],
    ["ALLOC-05", "金额精度", "分摊金额四舍五入到0.01元", "分位残差分配给当月分摊基数最大的仓库", "分摊总额与折旧池勾稽差必须为0"],
]
write_table(ws2, 1,
            ["规则编号", "规则主题", "规则口径", "执行说明", "边界/备注"], alloc_rule_rows,
            widths=[12, 16, 58, 54, 52], title=f"{ENTITY} · 附件04 华东共享分拣中心折旧分摊规则")
ws3 = wb.create_sheet("判线与异常规则")
threshold_rows = [
    ["UNIT-01", "单均成本控制线", "24.00元/正向履约订单", "严格大于24.00判定超线", "等于24.00为压线达标，不得判超线"],
    ["UNIT-02", "压线下方观察", "23.95元至23.99元/单", "低于24.00但差距不超过0.05元", "用于提前预警，不算超线"],
    ["REV-01", "逆向单均成本异常线", "1.80元/正向履约订单", "严格大于1.80触发异常", "等于1.80为压线观察，不得判异常"],
    ["REV-02", "逆向成本占比异常线", "8.000000%", "严格大于8.000000%触发异常", "等于8.000000%为压线观察"],
    ["REV-03", "异常仓判定", "逆向单均成本或逆向成本占比任一超线", "不按两项平均，也不得互相抵销", "输出异常仓和触发证据"],
]
write_table(ws3, 1,
            ["规则编号", "规则主题", "阈值", "判定口径", "边界说明"], threshold_rows,
            widths=[12, 22, 30, 54, 58], title=f"{ENTITY} · 附件04 单均成本与逆向异常判线规则")
ws4 = wb.create_sheet("优化测算参数")
opt_rule_rows = [
    ["OPT-01", "逆向异常仓治理", "压回1.80元/单控制线", "逆向物流成本-1.80×正向订单数", "仅用于WH-XA异常仓"],
    ["OPT-02", "华北运输整合", "6%整合节省率", "干线+支线运输成本×6%", "低装载线路整合管理口径"],
    ["OPT-03", "波峰临时人力压降", "15%压降率", "仓储人力成本×12%波峰临时人力占比×15%", "跨仓共享排班口径"],
    ["OPT-04", "末端配送合同重价", "4%重价节省率", "末端配送成本×4%", "仅用于WH-WH合同重价"],
    ["OPT-05", "退件处理损耗压降", "8%损耗压降率", "非异常仓逆向物流成本×40%检测处理占比×8%", "不重复计算WH-XA异常治理"],
]
write_table(ws4, 1,
            ["参数编号", "优化主题", "测算参数", "计算公式口径", "适用边界"], opt_rule_rows,
            widths=[12, 24, 26, 62, 52], title=f"{ENTITY} · 附件04 成本优化机会测算参数")
wb.save(os.path.join(ATT, "附件04_成本分摊口径与判线规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 逆向物流成本与退件证据索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "逆向成本明细"
reverse_rows = []
for e in cost_entries:
    if e["cost_layer"] == "逆向物流":
        reverse_rows.append([
            e["entry_id"], e["month"], e["warehouse_code"], e["warehouse_name"], e["cost_item"],
            e["amount"], e["source_doc"], "逆向物流结算系统",
        ])
write_table(ws, 1,
            ["成本流水号", "月份", "仓库编码", "仓库名称", "成本子项", "金额元", "结算单据", "来源系统"],
            reverse_rows, fmts={6: NUM2_FMT}, widths=[12, 10, 12, 14, 24, 14, 34, 18],
            title=f"{ENTITY} · 附件05 逆向物流成本明细（{len(reverse_rows)}行）",
            notes=["口径：逆向成本按接收/处理仓直接归集，不使用正向订单分摊；附件只提供结算事实和证据，不给出异常结论。"])
ws2 = wb.create_sheet("逆向订单基数")
rev_base_rows = []
for w in WAREHOUSES:
    for month in MONTHS:
        rev_base_rows.append([
            w["code"], w["name"], month, w["reverse_orders"][month], w["reverse_pieces"][month],
            w["orders"][month], f"RMA/{month}/{w['code']}",
        ])
write_table(ws2, 1,
            ["仓库编码", "仓库名称", "月份", "逆向订单数", "逆向件数", "正向履约订单数", "RMA证据位置"],
            rev_base_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT}, widths=[12, 14, 10, 12, 12, 16, 28],
            title=f"{ENTITY} · 附件05 逆向订单与件数基数")
ws3 = wb.create_sheet("异常证据样本")
evidence_rows = [
    ["RL-XA-260305-0041", "WH-XA", PERIOD_CURR, "逆向揽收运输", "远端县区散点揽收", "单票揽收里程高", "GPS里程与承运结算单"],
    ["RL-XA-260312-0088", "WH-XA", PERIOD_CURR, "退件检测处理", "退回外包装破损", "二次搬运和检测时长高", "仓内检测照片与工时记录"],
    ["RL-XA-260319-0136", "WH-XA", PERIOD_CURR, "逆向揽收运输", "未并入城际集货点", "车辆等待与空驶增加", "调度记录"],
    ["RL-WH-260307-0032", "WH-WH", PERIOD_CURR, "逆向揽收运输", "常规城区揽收", "单均成本处于控制线边界", "承运结算单"],
    ["RL-WH-260322-0105", "WH-WH", PERIOD_CURR, "退件检测处理", "常规退件检测", "无异常证据", "仓内检测记录"],
    ["RL-SY-260328-0066", "WH-SY", PERIOD_CURR, "逆向揽收运输", "低温天气揽收", "成本接近但未超过控制线", "承运结算单"],
]
write_table(ws3, 1,
            ["逆向单据号", "仓库编码", "月份", "成本子项", "业务事实", "成本驱动摘记", "证据类型"], evidence_rows,
            widths=[22, 12, 10, 18, 32, 42, 28], title=f"{ENTITY} · 附件05 逆向成本异常证据样本")
wb.save(os.path.join(ATT, "附件05_逆向物流成本与退件证据索引.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：履约网络成本结构化测算报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "成本结论总览"
ws_detail = wb.create_sheet("仓库月度成本明细")
ws_mom = wb.create_sheet("环比变动归因桥")
ws_alloc = wb.create_sheet("分摊口径边界判定")
ws_reverse = wb.create_sheet("逆向异常与判例库")
ws_unit = wb.create_sheet("单均成本压线看板")
ws_opp = wb.create_sheet("成本优化机会清单")
ws_report = wb.create_sheet("测算报告与治理动作")
ws_orders = wb.create_sheet("订单与分摊基数")
ws_costin = wb.create_sheet("原始成本明细")

ORDER_FIRST = 4
ORDER_LAST = ORDER_FIRST + len(WAREHOUSES) * len(MONTHS) - 1  # 19
COST_FIRST = 4
COST_LAST = COST_FIRST + len(cost_entries) - 1  # 213
DETAIL_FIRST = 4
DETAIL_LAST = DETAIL_FIRST + len(WAREHOUSES) * len(MONTHS) - 1  # 19
detail_row = {}
for wi, w in enumerate(WAREHOUSES):
    for mi, month in enumerate(MONTHS):
        detail_row[(w["code"], month)] = DETAIL_FIRST + wi * len(MONTHS) + mi

# ---- 输入表1：订单与分摊基数 ----
order_headers = ["仓库编码", "仓库名称", "月份", "正向履约订单数", "共享分摊基数订单数", "越库绕过订单数",
                 "逆向订单数", "逆向件数", "共享中心使用标记", "成本中心", "订单证据位置"]
ws_orders.cell(row=1, column=1, value=f"{ENTITY} · 订单量与共享分摊基数输入").font = TITLE_FONT
ws_orders.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(order_headers))
for c, h in enumerate(order_headers, 1):
    put(ws_orders, 3, c, h, bold=True, fill=HDR_FILL)
r = ORDER_FIRST
for w in WAREHOUSES:
    for month in MONTHS:
        vals = [w["code"], w["name"], month, w["orders"][month], w["alloc_base"][month],
                w["orders"][month] - w["alloc_base"][month], w["reverse_orders"][month], w["reverse_pieces"][month],
                "是" if w["shared_user"] else "否", w["cost_center"], f"OMS/{month}/{w['code']}"]
        for c, v in enumerate(vals, 1):
            put(ws_orders, r, c, v, fmt=INT_FMT if c in {4, 5, 6, 7, 8} else None)
        r += 1
autowidth(ws_orders, [12, 14, 10, 14, 18, 14, 12, 12, 16, 12, 30])
wrap_all(ws_orders)

# ---- 输入表2：原始成本明细 ----
cost_headers = ["成本流水号", "月份", "仓库/成本池编码", "仓库/成本池名称", "成本层级", "成本类别", "成本子项", "归集性质", "金额元", "证据单据", "来源附件"]
ws_costin.cell(row=1, column=1, value=f"{ENTITY} · 原始成本明细输入").font = TITLE_FONT
ws_costin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cost_headers))
for c, h in enumerate(cost_headers, 1):
    put(ws_costin, 3, c, h, bold=True, fill=HDR_FILL)
for rr, e in enumerate(cost_entries, COST_FIRST):
    vals = [e["entry_id"], e["month"], e["warehouse_code"], e["warehouse_name"], e["cost_layer"], e["cost_category"],
            e["cost_item"], e["allocation_nature"], e["amount"], e["source_doc"], e["source_attachment"]]
    for c, v in enumerate(vals, 1):
        put(ws_costin, rr, c, v, fmt=NUM2_FMT if c == 9 else None)
autowidth(ws_costin, [12, 10, 16, 18, 12, 14, 26, 12, 14, 34, 12])
wrap_all(ws_costin)


def sum_cost_formula(wh_code, month, category, nature="直接归集"):
    return (f"=SUMIFS('原始成本明细'!$I${COST_FIRST}:$I${COST_LAST},"
            f"'原始成本明细'!$C${COST_FIRST}:$C${COST_LAST},{xlq(wh_code)},"
            f"'原始成本明细'!$B${COST_FIRST}:$B${COST_LAST},{xlq(month)},"
            f"'原始成本明细'!$F${COST_FIRST}:$F${COST_LAST},{xlq(category)},"
            f"'原始成本明细'!$H${COST_FIRST}:$H${COST_LAST},{xlq(nature)})")


def sum_order_formula(wh_code, month, col_letter):
    return (f"=SUMIFS('订单与分摊基数'!${col_letter}${ORDER_FIRST}:${col_letter}${ORDER_LAST},"
            f"'订单与分摊基数'!$A${ORDER_FIRST}:$A${ORDER_LAST},{xlq(wh_code)},"
            f"'订单与分摊基数'!$C${ORDER_FIRST}:$C${ORDER_LAST},{xlq(month)})")


def sum_pool_formula(month):
    return (f"=SUMIFS('原始成本明细'!$I${COST_FIRST}:$I${COST_LAST},"
            f"'原始成本明细'!$C${COST_FIRST}:$C${COST_LAST},\"POOL-HD\","
            f"'原始成本明细'!$B${COST_FIRST}:$B${COST_LAST},{xlq(month)},"
            f"'原始成本明细'!$F${COST_FIRST}:$F${COST_LAST},\"仓储设备折旧\","
            f"'原始成本明细'!$H${COST_FIRST}:$H${COST_LAST},\"共享待分摊\")")


def sum_shared_denom_formula(month):
    return (f"=SUMIFS('订单与分摊基数'!$E${ORDER_FIRST}:$E${ORDER_LAST},"
            f"'订单与分摊基数'!$C${ORDER_FIRST}:$C${ORDER_LAST},{xlq(month)},"
            f"'订单与分摊基数'!$I${ORDER_FIRST}:$I${ORDER_LAST},\"是\")")


def sum_detail_formula(col_letter, month):
    return (f"=SUMIFS('仓库月度成本明细'!${col_letter}${DETAIL_FIRST}:${col_letter}${DETAIL_LAST},"
            f"'仓库月度成本明细'!$D${DETAIL_FIRST}:$D${DETAIL_LAST},{xlq(month)})")

# ---- 仓库月度成本明细 ----
detail_headers = ["仓库编码", "仓库名称", "区域", "月份", "正向订单数", "分摊基数订单数", "越库绕过订单数", "逆向订单数",
                  "仓储租金元", "仓储人力元", "直接设备折旧元", "分摊设备折旧元", "仓储成本小计元",
                  "干线运输元", "支线运输元", "运输成本小计元", "末端配送元", "逆向物流元", "全链路成本元",
                  "单均成本元/单", "当月成本占比", "逆向成本占比", "逆向单均成本元/单", "单均成本判定", "逆向异常判定", "成本勾稽差元", "证据索引"]
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 仓库月度全链路成本明细").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_headers))
for c, h in enumerate(detail_headers, 1):
    put(ws_detail, 3, c, h, bold=True, fill=HDR_FILL)

for w in WAREHOUSES:
    for month in MONTHS:
        key = (w["code"], month)
        cinfo = calc[key]
        rr = detail_row[key]
        pool_expr = sum_pool_formula(month)[1:]
        denom_expr = sum_shared_denom_formula(month)[1:]
        nr_code = allocation_meta[month]["non_residual"]
        nr_base_expr = sum_order_formula(nr_code, month, "E")[1:]
        if not w["shared_user"]:
            alloc_formula = "=0"
        elif w["code"] == nr_code:
            alloc_formula = f"=ROUND(({pool_expr})*(({nr_base_expr}))/({denom_expr}),2)"
        else:
            alloc_formula = f"=({pool_expr})-ROUND(({pool_expr})*(({nr_base_expr}))/({denom_expr}),2)"
        vals = [
            w["code"], w["name"], w["region"], month,
            (sum_order_formula(w["code"], month, "D"), cinfo["forward_orders"]),
            (sum_order_formula(w["code"], month, "E"), cinfo["allocation_base"]),
            (sum_order_formula(w["code"], month, "F"), cinfo["crossdock_bypass"]),
            (sum_order_formula(w["code"], month, "G"), cinfo["reverse_orders"]),
            (sum_cost_formula(w["code"], month, "仓储租金"), cinfo["rent"]),
            (sum_cost_formula(w["code"], month, "仓储人力"), cinfo["labor"]),
            (sum_cost_formula(w["code"], month, "仓储设备折旧"), cinfo["dep_direct"]),
            (alloc_formula, cinfo["shared_alloc"]),
            (f"=SUM(I{rr}:L{rr})", cinfo["warehouse_cost"]),
            (sum_cost_formula(w["code"], month, "运输干线"), cinfo["trunk"]),
            (sum_cost_formula(w["code"], month, "运输支线"), cinfo["branch"]),
            (f"=N{rr}+O{rr}", cinfo["transport_cost"]),
            (sum_cost_formula(w["code"], month, "末端配送"), cinfo["lastmile"]),
            (sum_cost_formula(w["code"], month, "逆向物流"), cinfo["reverse"]),
            (f"=ROUND(M{rr}+P{rr}+Q{rr}+R{rr},2)", cinfo["total_cost"]),
            (f"=ROUND(S{rr}/E{rr},6)", cinfo["unit_cost"]),
            (f"=ROUND(S{rr}/SUMIFS($S${DETAIL_FIRST}:$S${DETAIL_LAST},$D${DETAIL_FIRST}:$D${DETAIL_LAST},{xlq(month)}),6)", cinfo["cost_share"]),
            (f"=ROUND(R{rr}/S{rr},6)", cinfo["reverse_ratio"]),
            (f"=ROUND(R{rr}/E{rr},6)", cinfo["reverse_per_order"]),
            (f"=IF(T{rr}>24,\"超线\",IF(T{rr}=24,\"压线达标\",IF(T{rr}>=23.95,\"压线下方观察\",\"低于控制线\")))", cinfo["unit_status"]),
            (f"=IF(OR(W{rr}>1.8,V{rr}>0.08),\"异常仓\",IF(OR(W{rr}=1.8,V{rr}=0.08),\"压线观察\",\"正常\"))", cinfo["reverse_status"]),
            (f"=ROUND(S{rr}-(M{rr}+P{rr}+Q{rr}+R{rr}),2)", cinfo["closure_diff"]),
            f"附件01/02/03/05:{w['cost_center']}:{month}",
        ]
        for col, val in enumerate(vals, 1):
            fmt = None
            if col in {5, 6, 7, 8}:
                fmt = INT_FMT
            elif col in {9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 26}:
                fmt = NUM2_FMT
            elif col in {20, 23}:
                fmt = NUM6_FMT
            elif col in {21, 22}:
                fmt = PCT6_FMT
            put(ws_detail, rr, col, val, fmt=fmt)
autowidth(ws_detail, [12, 14, 10, 10, 12, 16, 14, 12, 14, 14, 16, 16, 16, 14, 14, 16, 14, 14, 16,
                      16, 14, 14, 18, 14, 14, 14, 42])
wrap_all(ws_detail)

# ---- 成本结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 成本结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for c, h in enumerate(["指标", PERIOD_PREV, PERIOD_CURR, "环比变动", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

share_values = {}
for label, _key in group_defs:
    for month in MONTHS:
        share_values[(label, month)] = q6(group_month_cost[(label, month)] / month_cost_total[month])
ratio_sum = {m: sum(share_values[(label, m)] for label, _ in group_defs) for m in MONTHS}

metric_specs = [
    (4, "正向履约订单数", lambda m: (sum_detail_formula("E", m), month_orders[m]), "单", "8仓正向履约订单合计", INT_FMT),
    (5, "全链路成本合计", lambda m: (sum_detail_formula("S", m), month_cost_total[m]), "元", "仓储+运输+末端配送+逆向物流", NUM2_FMT),
    (6, "单均履约成本", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}5/{'B' if m == PERIOD_PREV else 'C'}4,6)", network_unit[m]), "元/单", "全链路成本/正向履约订单", NUM6_FMT),
    (7, "仓储成本合计", lambda m: (sum_detail_formula("M", m), group_month_cost[("仓储成本", m)]), "元", "租金+人力+直接折旧+分摊折旧", NUM2_FMT),
    (8, "运输成本合计", lambda m: (sum_detail_formula("P", m), group_month_cost[("运输成本", m)]), "元", "干线+支线", NUM2_FMT),
    (9, "末端配送成本", lambda m: (sum_detail_formula("Q", m), group_month_cost[("末端配送", m)]), "元", "末端派送结算", NUM2_FMT),
    (10, "逆向物流成本", lambda m: (sum_detail_formula("R", m), group_month_cost[("逆向物流", m)]), "元", "逆向揽收+退件检测处理", NUM2_FMT),
    (11, "仓储成本占比", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}7/{'B' if m == PERIOD_PREV else 'C'}5,6)", share_values[("仓储成本", m)]), "比例", "仓储成本/全链路成本", PCT6_FMT),
    (12, "运输成本占比", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}8/{'B' if m == PERIOD_PREV else 'C'}5,6)", share_values[("运输成本", m)]), "比例", "运输成本/全链路成本", PCT6_FMT),
    (13, "末端配送占比", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}9/{'B' if m == PERIOD_PREV else 'C'}5,6)", share_values[("末端配送", m)]), "比例", "末端配送/全链路成本", PCT6_FMT),
    (14, "逆向物流占比", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}10/{'B' if m == PERIOD_PREV else 'C'}5,6)", share_values[("逆向物流", m)]), "比例", "逆向物流/全链路成本", PCT6_FMT),
    (15, "成本占比合计", lambda m: (f"=SUM({'B' if m == PERIOD_PREV else 'C'}11:{'B' if m == PERIOD_PREV else 'C'}14)", ratio_sum[m]), "比例", "四项成本占比合计；6位小数四舍五入可存在尾差", PCT6_FMT),
    (16, "仓储租金", lambda m: (sum_detail_formula("I", m), category_month_cost[("仓储租金", m)]), "元", "仓库租赁费", NUM2_FMT),
    (17, "仓储人力", lambda m: (sum_detail_formula("J", m), category_month_cost[("仓储人力", m)]), "元", "基础人力+波峰临时人力", NUM2_FMT),
    (18, "设备折旧合计", lambda m: ("=" + sum_detail_formula("K", m)[1:] + "+" + sum_detail_formula("L", m)[1:], category_month_cost[("直接设备折旧", m)] + category_month_cost[("分摊设备折旧", m)]), "元", "直接设备折旧+共享分摊折旧", NUM2_FMT),
    (19, "干线运输", lambda m: (sum_detail_formula("N", m), category_month_cost[("干线运输", m)]), "元", "工厂至仓+仓间补货", NUM2_FMT),
    (20, "支线运输", lambda m: (sum_detail_formula("O", m), category_month_cost[("支线运输", m)]), "元", "仓至城市站点+仓至末端网点", NUM2_FMT),
    (21, "成本勾稽差", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}5-({'B' if m == PERIOD_PREV else 'C'}7+{'B' if m == PERIOD_PREV else 'C'}8+{'B' if m == PERIOD_PREV else 'C'}9+{'B' if m == PERIOD_PREV else 'C'}10),2)", D("0.00")), "元", "全链路成本-四层级合计，必须为0", NUM2_FMT),
    (22, "分摊设备折旧合计", lambda m: (sum_detail_formula("L", m), category_month_cost[("分摊设备折旧", m)]), "元", "上海青浦仓+杭州钱塘仓分摊额", NUM2_FMT),
    (23, "共享折旧池金额", lambda m: (sum_pool_formula(m), SHARED_POOL[m]), "元", "华东共享分拣中心待分摊折旧池", NUM2_FMT),
    (24, "分摊勾稽差", lambda m: (f"=ROUND({'B' if m == PERIOD_PREV else 'C'}22-{'B' if m == PERIOD_PREV else 'C'}23,2)", D("0.00")), "元", "分摊合计-折旧池，必须为0", NUM2_FMT),
]
for row_no, label, maker, unit, note, fmt in metric_specs:
    put(ws, row_no, 1, label)
    vals = []
    for col, month in [(2, PERIOD_PREV), (3, PERIOD_CURR)]:
        val = maker(month)
        put(ws, row_no, col, val, fmt=fmt)
        vals.append(D(val[1]) if not isinstance(val[1], str) else None)
    delta = q6(vals[1] - vals[0]) if fmt in {PCT6_FMT, NUM6_FMT} else q2(vals[1] - vals[0])
    put(ws, row_no, 4, (f"=C{row_no}-B{row_no}", delta), fmt=fmt)
    put(ws, row_no, 5, unit)
    put(ws, row_no, 6, note)

summary_extra = [
    (25, "总成本环比变动额", "=C5-B5", network_cost_change, "元", "2026-03全链路成本-2026-02全链路成本", NUM2_FMT),
    (26, "总成本环比变动率", "=ROUND((C5-B5)/B5,6)", network_cost_change_rate, "比例", "总成本环比变动额/2月总成本", PCT6_FMT),
    (27, "单均成本环比变动额", "=C6-B6", network_unit_change, "元/单", "3月单均成本-2月单均成本", NUM6_FMT),
    (28, "单均成本环比变动率", "=ROUND((C6-B6)/B6,6)", network_unit_change_rate, "比例", "单均成本变动额/2月单均成本", PCT6_FMT),
    (29, "订单量环比变动额", "=C4-B4", month_orders[PERIOD_CURR] - month_orders[PERIOD_PREV], "单", "3月正向订单-2月正向订单", INT_FMT),
    (30, "订单量环比变动率", "=ROUND((C4-B4)/B4,6)", q6(D(month_orders[PERIOD_CURR] - month_orders[PERIOD_PREV]) / D(month_orders[PERIOD_PREV])), "比例", "订单量变动额/2月订单量", PCT6_FMT),
    (31, "归因体积效应合计", "='环比变动归因桥'!G8", attrib_total["volume_effect"], "元", "订单量变化按2月单位成本放大", NUM2_FMT),
    (32, "归因效率效应合计", "='环比变动归因桥'!H8", attrib_total["rate_effect"], "元", "单位成本/效率变化；含分位尾差", NUM2_FMT),
    (33, "归因勾稽差", "='环比变动归因桥'!I8", attrib_total["closure"], "元", "总变动-体积效应-效率效应，必须为0", NUM2_FMT),
    (34, "3月逆向异常仓数", f"=COUNTIFS('仓库月度成本明细'!$D${DETAIL_FIRST}:$D${DETAIL_LAST},\"{PERIOD_CURR}\",'仓库月度成本明细'!$Y${DETAIL_FIRST}:$Y${DETAIL_LAST},\"异常仓\")", reverse_status_counts["异常仓"], "仓", "逆向单均成本或逆向占比任一超线", INT_FMT),
    (35, "3月单均成本超线仓数", f"=COUNTIFS('仓库月度成本明细'!$D${DETAIL_FIRST}:$D${DETAIL_LAST},\"{PERIOD_CURR}\",'仓库月度成本明细'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"超线\")", unit_status_counts["超线"], "仓", "严格大于24.00元/单", INT_FMT),
    (36, "3月单均成本压线达标仓数", f"=COUNTIFS('仓库月度成本明细'!$D${DETAIL_FIRST}:$D${DETAIL_LAST},\"{PERIOD_CURR}\",'仓库月度成本明细'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"压线达标\")", unit_status_counts["压线达标"], "仓", "恰等于24.00元/单", INT_FMT),
    (37, "3月压线下方观察仓数", f"=COUNTIFS('仓库月度成本明细'!$D${DETAIL_FIRST}:$D${DETAIL_LAST},\"{PERIOD_CURR}\",'仓库月度成本明细'!$X${DETAIL_FIRST}:$X${DETAIL_LAST},\"压线下方观察\")", unit_status_counts["压线下方观察"], "仓", "23.95元至23.99元/单", INT_FMT),
    (38, "月度优化节省合计", "='成本优化机会清单'!F9", optimization_savings, "元/月", "5项量化机会合计，口径不得重复", NUM2_FMT),
    (39, "年化优化节省", "='成本优化机会清单'!G9", optimization_annual_savings, "元/年", "月度节省×12", NUM2_FMT),
    (40, "优化节省占3月成本", "=ROUND(B38/C5,6)", optimization_cost_ratio, "比例", "月度优化节省/3月全链路成本", PCT6_FMT),
    (41, "优化后单均成本", "=ROUND((C5-B38)/C4,6)", post_optimization_unit, "元/单", "量化节省全部落地后的静态单均成本", NUM6_FMT),
    (42, "明细行计数闭合", f"=IF(COUNTA('仓库月度成本明细'!$A${DETAIL_FIRST}:$A${DETAIL_LAST})=16,\"闭合\",\"不闭合\")", "闭合", "校验", "8仓×2月=16行", None),
]
for row_no, label, formula, cache_val, unit, note, fmt in summary_extra:
    put(ws, row_no, 1, label)
    put(ws, row_no, 2, (formula, cache_val), fmt=fmt)
    put(ws, row_no, 5, unit)
    put(ws, row_no, 6, note)
autowidth(ws, [28, 18, 18, 18, 12, 82])
wrap_all(ws)

# ---- 环比变动归因桥 ----
mom_headers = ["成本层级", "2026-02成本元", "2026-03成本元", "环比变动元", "2月单均元/单", "3月单均元/单",
               "体积效应元", "效率/单价效应元", "归因勾稽差元", "变动贡献占比"]
ws_mom.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD_PREV}→{PERIOD_CURR} 环比变动归因桥").font = TITLE_FONT
ws_mom.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mom_headers))
for c, h in enumerate(mom_headers, 1):
    put(ws_mom, 3, c, h, bold=True, fill=HDR_FILL)
group_detail_col = {"仓储成本": "M", "运输成本": "P", "末端配送": "Q", "逆向物流": "R"}
for ri, (label, _key) in enumerate(group_defs, 4):
    a = attribution[label]
    col_letter = group_detail_col[label]
    vals = [
        label,
        (sum_detail_formula(col_letter, PERIOD_PREV), a["prev_cost"]),
        (sum_detail_formula(col_letter, PERIOD_CURR), a["curr_cost"]),
        (f"=C{ri}-B{ri}", a["change"]),
        (f"=ROUND(B{ri}/'成本结论总览'!$B$4,6)", a["unit_prev"]),
        (f"=ROUND(C{ri}/'成本结论总览'!$C$4,6)", a["unit_curr"]),
        (f"=ROUND(('成本结论总览'!$C$4-'成本结论总览'!$B$4)*(B{ri}/'成本结论总览'!$B$4),2)", a["volume_effect"]),
        (f"=D{ri}-G{ri}", a["rate_effect"]),
        (f"=ROUND(D{ri}-G{ri}-H{ri},2)", a["closure"]),
        (f"=ROUND(D{ri}/$D$8,6)", a["change_share"]),
    ]
    for c, val in enumerate(vals, 1):
        fmt = NUM2_FMT if c in {2, 3, 4, 7, 8, 9} else NUM6_FMT if c in {5, 6} else PCT6_FMT if c == 10 else None
        put(ws_mom, ri, c, val, fmt=fmt)
# total row 8
tr = 8
total_change_share = sum(attribution[label]["change_share"] for label, _ in group_defs)
total_vals = [
    "合计",
    ("=SUM(B4:B7)", attrib_total["prev_cost"]),
    ("=SUM(C4:C7)", attrib_total["curr_cost"]),
    ("=SUM(D4:D7)", attrib_total["change"]),
    ("=ROUND(B8/'成本结论总览'!$B$4,6)", network_unit[PERIOD_PREV]),
    ("=ROUND(C8/'成本结论总览'!$C$4,6)", network_unit[PERIOD_CURR]),
    ("=SUM(G4:G7)", attrib_total["volume_effect"]),
    ("=SUM(H4:H7)", attrib_total["rate_effect"]),
    ("=ROUND(D8-G8-H8,2)", attrib_total["closure"]),
    ("=SUM(J4:J7)", total_change_share),
]
for c, val in enumerate(total_vals, 1):
    fmt = NUM2_FMT if c in {2, 3, 4, 7, 8, 9} else NUM6_FMT if c in {5, 6} else PCT6_FMT if c == 10 else None
    put(ws_mom, tr, c, val, fmt=fmt, bold=True)
autowidth(ws_mom, [16, 16, 16, 16, 16, 16, 16, 18, 16, 14])
wrap_all(ws_mom)
ws_mom.cell(row=10, column=1, value="口径：体积效应按订单量变动×2月单位成本计算；效率/单价效应为总变动扣除体积效应，分位尾差并入该项以保证归因到分闭合。").font = NOTE_FONT
ws_mom.merge_cells(start_row=10, start_column=1, end_row=10, end_column=len(mom_headers))

# ---- 分摊口径边界判定 ----
alloc_headers = ["月份", "共享折旧池元", "分摊基数合计单", "杭州分摊基数单", "杭州分摊额元", "上海残差分摊额元", "分摊合计元", "分摊勾稽差元", "越库绕过订单数", "规则结论"]
ws_alloc.cell(row=1, column=1, value=f"{ENTITY} · 华东共享分拣中心折旧分摊口径边界判定").font = TITLE_FONT
ws_alloc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(alloc_headers))
for c, h in enumerate(alloc_headers, 1):
    put(ws_alloc, 3, c, h, bold=True, fill=HDR_FILL)
for ri, month in enumerate(MONTHS, 4):
    meta = allocation_meta[month]
    bypass_total = sum(calc[(w["code"], month)]["crossdock_bypass"] for w in shared_users)
    vals = [
        month,
        (sum_pool_formula(month), meta["pool"]),
        (sum_shared_denom_formula(month), meta["denominator"]),
        (sum_order_formula("WH-HZ", month, "E"), WH_BY_CODE["WH-HZ"]["alloc_base"][month]),
        (f"='仓库月度成本明细'!L{detail_row[('WH-HZ', month)]}", meta["non_residual_alloc"]),
        (f"='仓库月度成本明细'!L{detail_row[('WH-SH', month)]}", meta["residual_alloc"]),
        (f"=E{ri}+F{ri}", meta["pool"]),
        (f"=ROUND(G{ri}-B{ri},2)", D("0.00")),
        bypass_total,
        "按物理经过分拣中心的正向订单分摊；越库与逆向订单剔除，残差归上海",
    ]
    for c, val in enumerate(vals, 1):
        fmt = NUM2_FMT if c in {2, 5, 6, 7, 8} else INT_FMT if c in {3, 4, 9} else None
        put(ws_alloc, ri, c, val, fmt=fmt)

ws_alloc.cell(row=8, column=1, value="边界判例与错误口径影响").font = TITLE_FONT
case_headers = ["判例编号", "判例类型", "事实订单量", "正确处理", "错误纳入后杭州分摊额元", "正确杭州分摊额元", "杭州分摊偏差元", "上海反向偏差元", "说明"]
for c, h in enumerate(case_headers, 1):
    put(ws_alloc, 9, c, h, bold=True, fill=HDR_FILL)
correct_hz = shared_alloc[("WH-HZ", PERIOD_CURR)]
correct_sh = shared_alloc[("WH-SH", PERIOD_CURR)]
boundary_rows = [
    ["ALLOC-CASE-01", "普通经过分拣中心订单", 1, "纳入分摊基数", "不适用", "不适用", "不适用", "不适用", "OMS路由证明物理经过华东共享分拣中心"],
    ["ALLOC-CASE-02", "杭州3月紧急越库订单", calc[("WH-HZ", PERIOD_CURR)]["crossdock_bypass"], "排除分摊基数", "见下行测算", "不适用", "不适用", "不适用", "供应商直发城市站点，订单归属杭州但未使用共享设备"],
    ["ALLOC-CASE-03", "逆向退回订单", calc[("WH-HZ", PERIOD_CURR)]["reverse_orders"], "排除分摊基数", "不适用", "不适用", "不适用", "不适用", "逆向退回不产生正向出库分拣"],
    ["ALLOC-CASE-04", "错误纳入300单越库订单的敏感性", calc[("WH-HZ", PERIOD_CURR)]["crossdock_bypass"], "不得纳入",
     (f"=ROUND({SHARED_POOL[PERIOD_CURR]}*{wrong_hz_base}/{wrong_denominator},2)", wrong_hz_alloc),
     (f"='仓库月度成本明细'!L{detail_row[('WH-HZ', PERIOD_CURR)]}", correct_hz),
     ("=E13-F13", alloc_wrong_impact),
     ("=-G13", q2(-alloc_wrong_impact)),
     "错误纳入会把折旧从上海转移至杭州，虽总额闭合但仓库成本失真"],
]
for ri, row in enumerate(boundary_rows, 10):
    for c, val in enumerate(row, 1):
        fmt = INT_FMT if c == 3 and isinstance(val, int) else NUM2_FMT if c in {5, 6, 7, 8} and isinstance(val, tuple) else NUM2_FMT if c in {7, 8} and isinstance(val, Decimal) else None
        put(ws_alloc, ri, c, val, fmt=fmt)
autowidth(ws_alloc, [16, 16, 16, 16, 18, 18, 16, 16, 66])
wrap_all(ws_alloc)

# ---- 逆向异常与判例库 ----
rev_headers = ["仓库编码", "仓库名称", "月份", "逆向物流成本元", "正向订单数", "逆向单均成本元/单", "逆向成本占比", "异常判定", "逆向订单数", "触发说明"]
ws_reverse.cell(row=1, column=1, value=f"{ENTITY} · 逆向物流成本异常仓判定").font = TITLE_FONT
ws_reverse.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rev_headers))
for c, h in enumerate(rev_headers, 1):
    put(ws_reverse, 3, c, h, bold=True, fill=HDR_FILL)
for w in WAREHOUSES:
    for month in MONTHS:
        key = (w["code"], month)
        rr = 4 + (detail_row[key] - DETAIL_FIRST)
        dr = detail_row[key]
        cinfo = calc[key]
        trigger = "未触发异常线"
        if cinfo["reverse_status"] == "异常仓":
            trigger = f"逆向单均{cinfo['reverse_per_order']:.6f}元/单且占比{q6(cinfo['reverse_ratio'] * 100):.6f}%，双超线"
        elif cinfo["reverse_status"] == "压线观察":
            trigger = f"逆向单均恰为{cinfo['reverse_per_order']:.6f}元/单，严格口径下不判异常"
        vals = [
            w["code"], w["name"], month,
            (f"='仓库月度成本明细'!R{dr}", cinfo["reverse"]),
            (f"='仓库月度成本明细'!E{dr}", cinfo["forward_orders"]),
            (f"='仓库月度成本明细'!W{dr}", cinfo["reverse_per_order"]),
            (f"='仓库月度成本明细'!V{dr}", cinfo["reverse_ratio"]),
            (f"='仓库月度成本明细'!Y{dr}", cinfo["reverse_status"]),
            (f"='仓库月度成本明细'!H{dr}", cinfo["reverse_orders"]),
            trigger,
        ]
        for c, val in enumerate(vals, 1):
            fmt = NUM2_FMT if c == 4 else INT_FMT if c in {5, 9} else NUM6_FMT if c == 6 else PCT6_FMT if c == 7 else None
            put(ws_reverse, rr, c, val, fmt=fmt)

put(ws_reverse, 21, 1, "3月异常仓数")
put(ws_reverse, 21, 2, (f"=COUNTIFS($C$4:$C$19,\"{PERIOD_CURR}\",$H$4:$H$19,\"异常仓\")", reverse_status_counts["异常仓"]), fmt=INT_FMT, bold=True)
put(ws_reverse, 22, 1, "3月压线观察仓数")
put(ws_reverse, 22, 2, (f"=COUNTIFS($C$4:$C$19,\"{PERIOD_CURR}\",$H$4:$H$19,\"压线观察\")", reverse_status_counts["压线观察"]), fmt=INT_FMT, bold=True)
ws_reverse.cell(row=24, column=1, value="逆向边界判例").font = TITLE_FONT
rev_case_headers = ["判例编号", "仓库", "月份", "判例类型", "逆向单均元/单", "逆向占比", "判定", "边界说明"]
for c, h in enumerate(rev_case_headers, 1):
    put(ws_reverse, 25, c, h, bold=True, fill=HDR_FILL)
rev_cases = [
    ["REV-CASE-01", "WH-XA", PERIOD_CURR, "异常仓", calc[("WH-XA", PERIOD_CURR)]["reverse_per_order"], calc[("WH-XA", PERIOD_CURR)]["reverse_ratio"], "异常仓", "逆向单均>1.80且占比>8%，远端揽收与破损处理共同推动"],
    ["REV-CASE-02", "WH-WH", PERIOD_CURR, "单均恰压线", calc[("WH-WH", PERIOD_CURR)]["reverse_per_order"], calc[("WH-WH", PERIOD_CURR)]["reverse_ratio"], "压线观察", "逆向单均恰等于1.80元/单，严格大于才异常，故不判异常"],
    ["REV-CASE-03", "WH-XA", PERIOD_PREV, "环比跨界前对照", calc[("WH-XA", PERIOD_PREV)]["reverse_per_order"], calc[("WH-XA", PERIOD_PREV)]["reverse_ratio"], "正常", "2月未超线，3月逆向订单与成本同步抬升后转为异常"],
    ["REV-CASE-04", "WH-SY", PERIOD_CURR, "近线正常对照", calc[("WH-SY", PERIOD_CURR)]["reverse_per_order"], calc[("WH-SY", PERIOD_CURR)]["reverse_ratio"], "正常", "单均1.75元/单低于1.80，占比低于8%，不得因地理偏远直接判异常"],
]
for ri, row in enumerate(rev_cases, 26):
    for c, val in enumerate(row, 1):
        fmt = NUM6_FMT if c == 5 else PCT6_FMT if c == 6 else None
        put(ws_reverse, ri, c, val, fmt=fmt)
autowidth(ws_reverse, [14, 12, 10, 18, 16, 14, 12, 76, 12, 72])
wrap_all(ws_reverse)

# ---- 单均成本压线看板 ----
unit_headers = ["仓库编码", "仓库名称", "正向订单数", "全链路成本元", "单均成本元/单", "距24元线差元/单", "判定", "当月成本占比", "逆向判定", "主要成本驱动", "管理动作"]
ws_unit.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD_CURR} 单均成本压线对比看板").font = TITLE_FONT
ws_unit.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(unit_headers))
for c, h in enumerate(unit_headers, 1):
    put(ws_unit, 3, c, h, bold=True, fill=HDR_FILL)
unit_drivers = {
    "WH-SH": ("共享分拣折旧与人力规模较高，但单量摊薄有效", "保持共享中心利用率，压降波峰临时人力"),
    "WH-HZ": ("3月300单越库绕过共享分拣中心，正确剔除后恰为24.00元/单", "维持压线达标，复核越库订单是否持续绕过"),
    "WH-SZ": ("华南中心仓规模效率较好", "保持线路密度，作为低成本对照"),
    "WH-BJ": ("末端配送和华北运输成本抬升，单均24.01元仅超线0.01元", "立即进入超线复核，整合干线支线班次"),
    "WH-WH": ("单均23.99元仅低于控制线0.01元，末端结算偏高", "纳入压线下方观察，重谈末端合同"),
    "WH-CD": ("单量增长摊薄仓储固定成本", "保持补货节奏，监控逆向占比"),
    "WH-XA": ("前置仓固定成本摊薄不足且逆向异常", "逆向治理优先，同时评估前置仓服务半径"),
    "WH-SY": ("前置仓固定成本与东北末端密度导致结构性高单均", "评估共同配送与波峰库存前置策略"),
}
for ri, w in enumerate(WAREHOUSES, 4):
    key = (w["code"], PERIOD_CURR)
    dr = detail_row[key]
    cinfo = calc[key]
    gap = q6(cinfo["unit_cost"] - UNIT_COST_LINE)
    driver, action = unit_drivers[w["code"]]
    vals = [
        w["code"], w["name"],
        (f"='仓库月度成本明细'!E{dr}", cinfo["forward_orders"]),
        (f"='仓库月度成本明细'!S{dr}", cinfo["total_cost"]),
        (f"='仓库月度成本明细'!T{dr}", cinfo["unit_cost"]),
        (f"=ROUND(E{ri}-24,6)", gap),
        (f"='仓库月度成本明细'!X{dr}", cinfo["unit_status"]),
        (f"='仓库月度成本明细'!U{dr}", cinfo["cost_share"]),
        (f"='仓库月度成本明细'!Y{dr}", cinfo["reverse_status"]),
        driver, action,
    ]
    for c, val in enumerate(vals, 1):
        fmt = INT_FMT if c == 3 else NUM2_FMT if c == 4 else NUM6_FMT if c in {5, 6} else PCT6_FMT if c == 8 else None
        put(ws_unit, ri, c, val, fmt=fmt)
summary_unit_rows = [
    (14, "超线仓数", "超线", unit_status_counts["超线"], "严格大于24.00元/单"),
    (15, "压线达标仓数", "压线达标", unit_status_counts["压线达标"], "恰等于24.00元/单"),
    (16, "压线下方观察仓数", "压线下方观察", unit_status_counts["压线下方观察"], "23.95元至23.99元/单"),
    (17, "低于控制线仓数", "低于控制线", unit_status_counts["低于控制线"], "低于23.95元/单"),
]
for row_no, label, status, count, note in summary_unit_rows:
    put(ws_unit, row_no, 1, label)
    put(ws_unit, row_no, 2, (f"=COUNTIF($G$4:$G$11,\"{status}\")", count), fmt=INT_FMT, bold=True)
    put(ws_unit, row_no, 3, note)
put(ws_unit, 18, 1, "判定计数闭合")
put(ws_unit, 18, 2, ("=IF(SUM(B14:B17)=8,\"闭合\",\"不闭合\")", "闭合"), bold=True)
autowidth(ws_unit, [12, 14, 12, 16, 16, 18, 14, 14, 14, 64, 62])
wrap_all(ws_unit)

# ---- 成本优化机会清单 ----
opp_headers = ["机会编号", "优化主题", "适用范围", "基线成本元/月", "测算口径", "月度节省元", "年化节省元", "优先级", "责任角色", "证据依据", "落地动作"]
ws_opp.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD_CURR} 成本优化机会清单").font = TITLE_FONT
ws_opp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(opp_headers))
for c, h in enumerate(opp_headers, 1):
    put(ws_opp, 3, c, h, bold=True, fill=HDR_FILL)
xa_curr_row = detail_row[("WH-XA", PERIOD_CURR)]
bj_curr_row = detail_row[("WH-BJ", PERIOD_CURR)]
wh_curr_row = detail_row[("WH-WH", PERIOD_CURR)]
baseline_formulas = [
    f"='仓库月度成本明细'!R{xa_curr_row}",
    f"='仓库月度成本明细'!P{bj_curr_row}",
    sum_detail_formula("J", PERIOD_CURR),
    f"='仓库月度成本明细'!Q{wh_curr_row}",
    "=" + sum_detail_formula("R", PERIOD_CURR)[1:] + f"-'仓库月度成本明细'!R{xa_curr_row}",
]
saving_formulas = [
    f"=ROUND(MAX(0,D4-1.8*'仓库月度成本明细'!E{xa_curr_row}),2)",
    "=ROUND(D5*0.06,2)",
    "=ROUND(D6*0.12*0.15,2)",
    "=ROUND(D7*0.04,2)",
    "=ROUND(D8*0.4*0.08,2)",
]
for ri, (o, bf, sf) in enumerate(zip(opportunities, baseline_formulas, saving_formulas), 4):
    vals = [
        o["id"], o["theme"], o["scope"],
        (bf, o["baseline"]),
        o["method"],
        (sf, o["savings"]),
        (f"=ROUND(F{ri}*12,2)", o["annual_savings"]),
        o["priority"], o["owner"], o["evidence"], o["action"],
    ]
    for c, val in enumerate(vals, 1):
        put(ws_opp, ri, c, val, fmt=NUM2_FMT if c in {4, 6, 7} else None)
put(ws_opp, 9, 1, "合计")
put(ws_opp, 9, 6, ("=SUM(F4:F8)", optimization_savings), fmt=NUM2_FMT, bold=True)
put(ws_opp, 9, 7, ("=SUM(G4:G8)", optimization_annual_savings), fmt=NUM2_FMT, bold=True)
put(ws_opp, 10, 1, "优化后单均成本")
put(ws_opp, 10, 6, ("=ROUND(('成本结论总览'!C5-F9)/'成本结论总览'!C4,6)", post_optimization_unit), fmt=NUM6_FMT, bold=True)
put(ws_opp, 11, 1, "节省额计数闭合")
put(ws_opp, 11, 6, ("=IF(ROUND(SUM(F4:F8)-F9,2)=0,\"闭合\",\"不闭合\")", "闭合"), bold=True)
autowidth(ws_opp, [12, 24, 24, 18, 66, 16, 16, 10, 16, 34, 72])
wrap_all(ws_opp)

# ---- 测算报告与治理动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
fmt_pct_exact = lambda numerator, denominator: f"{q6(D(numerator) * D(100) / D(denominator)):.6f}%"
report_rows = [
    ["总体结论", f"{PERIOD_CURR}全链路成本{fmt_money(month_cost_total[PERIOD_CURR])}元，正向订单{month_orders[PERIOD_CURR]}单，单均成本{network_unit[PERIOD_CURR]:.6f}元/单；{PERIOD_PREV}全链路成本{fmt_money(month_cost_total[PERIOD_PREV])}元，单均{network_unit[PERIOD_PREV]:.6f}元/单。", "成本结论总览"],
    ["成本结构", f"3月仓储成本{fmt_money(group_month_cost[('仓储成本', PERIOD_CURR)])}元（{fmt_pct_exact(group_month_cost[('仓储成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、运输成本{fmt_money(group_month_cost[('运输成本', PERIOD_CURR)])}元（{fmt_pct_exact(group_month_cost[('运输成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、末端配送{fmt_money(group_month_cost[('末端配送', PERIOD_CURR)])}元（{fmt_pct_exact(group_month_cost[('末端配送', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、逆向物流{fmt_money(group_month_cost[('逆向物流', PERIOD_CURR)])}元（{fmt_pct_exact(group_month_cost[('逆向物流', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}），四层级合计与全链路成本勾稽差0.00元。", "成本结论总览/仓库月度成本明细"],
    ["环比归因", f"3月成本环比增加{fmt_money(network_cost_change)}元，增幅{fmt_pct_exact(network_cost_change, month_cost_total[PERIOD_PREV])}；体积效应{fmt_money(attrib_total['volume_effect'])}元，效率/单价效应{fmt_money(attrib_total['rate_effect'])}元，归因勾稽差0.00元。仓储成本增加{fmt_money(attribution['仓储成本']['change'])}元但单均下降，运输、末端和逆向单均上升。", "环比变动归因桥"],
    ["分摊边界", f"华东共享分拣中心3月折旧池{fmt_money(SHARED_POOL[PERIOD_CURR])}元，正确分摊基数{allocation_meta[PERIOD_CURR]['denominator']}单；杭州300单紧急越库订单未物理经过分拣中心，正确排除。若错误纳入，杭州分摊额将由{fmt_money(correct_hz)}元升至{fmt_money(wrong_hz_alloc)}元，上海反向减少{fmt_money(alloc_wrong_impact)}元。", "分摊口径边界判定"],
    ["逆向异常", f"WH-XA 3月逆向物流成本{fmt_money(calc[('WH-XA', PERIOD_CURR)]['reverse'])}元，逆向单均{calc[('WH-XA', PERIOD_CURR)]['reverse_per_order']:.6f}元/单、占比{fmt_pct_exact(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'])}，双超异常线；WH-WH逆向单均恰为1.800000元/单，严格口径为压线观察而非异常。", "逆向异常与判例库"],
    ["单均压线", f"WH-HZ 3月单均成本恰为24.000000元/单，判压线达标；WH-BJ为24.010000元/单，严格超线；WH-WH为23.990000元/单，压线下方观察。WH-XA/WH-SY因前置仓固定成本与网络密度结构性超线，需区别于0.01元压线偏差管理。", "单均成本压线看板"],
    ["优化机会", f"5项量化机会月度节省{fmt_money(optimization_savings)}元，年化{fmt_money(optimization_annual_savings)}元，占3月全链路成本{fmt_pct_exact(optimization_savings, month_cost_total[PERIOD_CURR])}；全部落地后静态单均成本可降至{post_optimization_unit:.6f}元/单。", "成本优化机会清单"],
    ["治理动作", "第一优先级治理WH-XA逆向异常和WH-BJ运输整合；第二优先级压降波峰临时人力与WH-WH末端合同价；共享分拣中心每月复核越库绕过订单，防止订单归属仓口径替代物理路径口径。", "成本优化机会清单/分摊口径边界判定"],
]
write_table(ws_report, 1,
            ["主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 128, 42],
            title=f"{ENTITY} · {BATCH} 测算报告与治理动作",
            notes=[f"出具主体：{LEGAL_ENTITY}履约网络规划与供应链财务联合组；证据截止{DATA_CUTOFF.isoformat()}，测算复核截止{CLOSE_DATE.isoformat()}。"])

# 保存并验证 OOXML 公式缓存。
deliverable_name = f"{ENTITY}_{BATCH}结构化测算报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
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
    """独立回读交付物缓存，按规则逐项复算成本、分摊、判线、归因和优化金额。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv["仓库月度成本明细"]
    wss = wbv["成本结论总览"]
    wsm = wbv["环比变动归因桥"]
    wsa = wbv["分摊口径边界判定"]
    wsr = wbv["逆向异常与判例库"]
    wsu = wbv["单均成本压线看板"]
    wso = wbv["成本优化机会清单"]
    wso_in = wbv["订单与分摊基数"]
    wsc_in = wbv["原始成本明细"]

    def num(ws, row, col):
        return D(ws.cell(row, col).value)

    def money(ws, row, col):
        return q2(num(ws, row, col))

    def ratio(ws, row, col):
        return q6(num(ws, row, col))

    order_rows = sum(1 for r in range(ORDER_FIRST, ORDER_LAST + 1) if wso_in.cell(r, 1).value)
    cost_rows = sum(1 for r in range(COST_FIRST, COST_LAST + 1) if wsc_in.cell(r, 1).value)
    if order_rows != len(WAREHOUSES) * len(MONTHS):
        errors.append(f"订单输入行数{order_rows} != 16")
    if cost_rows != len(cost_entries):
        errors.append(f"成本输入行数{cost_rows} != {len(cost_entries)}")

    for w in WAREHOUSES:
        for month in MONTHS:
            key = (w["code"], month)
            exp = calc[key]
            rr = detail_row[key]
            if wsd.cell(rr, 1).value != w["code"] or wsd.cell(rr, 4).value != month:
                errors.append(f"{key} 明细行键错位")
                continue
            if int(wsd.cell(rr, 5).value) != exp["forward_orders"]:
                errors.append(f"{key} 正向订单数错误")
            if int(wsd.cell(rr, 6).value) != exp["allocation_base"]:
                errors.append(f"{key} 分摊基数错误")
            for col, field in [(9, "rent"), (10, "labor"), (11, "dep_direct"), (12, "shared_alloc"),
                               (13, "warehouse_cost"), (14, "trunk"), (15, "branch"), (16, "transport_cost"),
                               (17, "lastmile"), (18, "reverse"), (19, "total_cost"), (26, "closure_diff")]:
                if money(wsd, rr, col) != q2(exp[field]):
                    errors.append(f"{key} {field}缓存{wsd.cell(rr, col).value} != {exp[field]}")
            if ratio(wsd, rr, 20) != exp["unit_cost"]:
                errors.append(f"{key} 单均成本缓存错误")
            if ratio(wsd, rr, 21) != exp["cost_share"]:
                errors.append(f"{key} 成本占比缓存错误")
            if ratio(wsd, rr, 22) != exp["reverse_ratio"]:
                errors.append(f"{key} 逆向占比缓存错误")
            if ratio(wsd, rr, 23) != exp["reverse_per_order"]:
                errors.append(f"{key} 逆向单均缓存错误")
            if wsd.cell(rr, 24).value != exp["unit_status"]:
                errors.append(f"{key} 单均判定错误")
            if wsd.cell(rr, 25).value != exp["reverse_status"]:
                errors.append(f"{key} 逆向判定错误")
            if money(wsd, rr, 26) != D("0.00"):
                errors.append(f"{key} 成本勾稽差非0")

    for coord, exp in {
        "B4": month_orders[PERIOD_PREV], "C4": month_orders[PERIOD_CURR],
        "B5": month_cost_total[PERIOD_PREV], "C5": month_cost_total[PERIOD_CURR],
        "B7": group_month_cost[("仓储成本", PERIOD_PREV)], "C7": group_month_cost[("仓储成本", PERIOD_CURR)],
        "B8": group_month_cost[("运输成本", PERIOD_PREV)], "C8": group_month_cost[("运输成本", PERIOD_CURR)],
        "B9": group_month_cost[("末端配送", PERIOD_PREV)], "C9": group_month_cost[("末端配送", PERIOD_CURR)],
        "B10": group_month_cost[("逆向物流", PERIOD_PREV)], "C10": group_month_cost[("逆向物流", PERIOD_CURR)],
        "B31": attrib_total["volume_effect"], "B32": attrib_total["rate_effect"], "B33": attrib_total["closure"],
        "B38": optimization_savings, "B39": optimization_annual_savings,
    }.items():
        if q2(D(wss[coord].value)) != q2(D(exp)):
            errors.append(f"总览{coord}缓存{wss[coord].value} != {exp}")
    for coord, exp in {"B6": network_unit[PERIOD_PREV], "C6": network_unit[PERIOD_CURR],
                       "B40": optimization_cost_ratio, "B41": post_optimization_unit}.items():
        if q6(D(wss[coord].value)) != exp:
            errors.append(f"总览{coord}比例/单均缓存错误")
    for coord, exp in {"B21": 0, "C21": 0, "B24": 0, "C24": 0, "B34": reverse_status_counts["异常仓"],
                       "B35": unit_status_counts["超线"], "B36": unit_status_counts["压线达标"],
                       "B37": unit_status_counts["压线下方观察"]}.items():
        if q2(D(wss[coord].value)) != q2(D(exp)):
            errors.append(f"总览{coord}闭合/计数错误")
    if wss["B42"].value != "闭合":
        errors.append("总览明细行计数未闭合")

    for ri, (label, _key) in enumerate(group_defs, 4):
        a = attribution[label]
        if money(wsm, ri, 2) != q2(a["prev_cost"]) or money(wsm, ri, 3) != q2(a["curr_cost"]):
            errors.append(f"{label} 归因成本错误")
        if money(wsm, ri, 4) != q2(a["change"]):
            errors.append(f"{label} 环比变动错误")
        if money(wsm, ri, 7) != q2(a["volume_effect"]) or money(wsm, ri, 8) != q2(a["rate_effect"]):
            errors.append(f"{label} 体积/效率效应错误")
        if money(wsm, ri, 9) != D("0.00"):
            errors.append(f"{label} 归因勾稽差非0")
    if money(wsm, 8, 4) != q2(network_cost_change) or money(wsm, 8, 9) != D("0.00"):
        errors.append("归因合计行错误")

    for ri, month in enumerate(MONTHS, 4):
        meta = allocation_meta[month]
        if money(wsa, ri, 2) != q2(meta["pool"]) or int(wsa.cell(ri, 3).value) != meta["denominator"]:
            errors.append(f"{month} 分摊池/分母错误")
        if money(wsa, ri, 5) != q2(meta["non_residual_alloc"]) or money(wsa, ri, 6) != q2(meta["residual_alloc"]):
            errors.append(f"{month} 分摊额错误")
        if money(wsa, ri, 8) != D("0.00"):
            errors.append(f"{month} 分摊勾稽差非0")
    if money(wsa, 13, 5) != q2(wrong_hz_alloc) or money(wsa, 13, 7) != q2(alloc_wrong_impact):
        errors.append("错误纳入越库订单敏感性测算错误")

    xa_case_row = 26
    if wsr.cell(xa_case_row, 7).value != "异常仓":
        errors.append("XA逆向异常判例错误")
    if ratio(wsr, 27, 5) != REVERSE_PER_ORDER_LINE or wsr.cell(27, 7).value != "压线观察":
        errors.append("WH逆向恰压线判例错误")
    if int(wsr["B21"].value) != reverse_status_counts["异常仓"] or int(wsr["B22"].value) != reverse_status_counts["压线观察"]:
        errors.append("逆向异常/压线计数错误")

    unit_counts_sheet = Counter(wsu.cell(r, 7).value for r in range(4, 12))
    if unit_counts_sheet != unit_status_counts:
        errors.append(f"单均看板计数{dict(unit_counts_sheet)} != {dict(unit_status_counts)}")
    hz_row = 4 + [w["code"] for w in WAREHOUSES].index("WH-HZ")
    bj_row = 4 + [w["code"] for w in WAREHOUSES].index("WH-BJ")
    wh_row = 4 + [w["code"] for w in WAREHOUSES].index("WH-WH")
    if ratio(wsu, hz_row, 5) != UNIT_COST_LINE or ratio(wsu, hz_row, 6) != D("0.000000"):
        errors.append("HZ恰24元压线判例错误")
    if ratio(wsu, bj_row, 5) != Decimal("24.010000") or ratio(wsu, bj_row, 6) != Decimal("0.010000"):
        errors.append("BJ超线0.01判例错误")
    if ratio(wsu, wh_row, 5) != Decimal("23.990000") or ratio(wsu, wh_row, 6) != Decimal("-0.010000"):
        errors.append("WH低于线0.01判例错误")
    if wsu["B18"].value != "闭合":
        errors.append("单均判定计数未闭合")

    for ri, o in enumerate(opportunities, 4):
        if money(wso, ri, 4) != q2(o["baseline"]) or money(wso, ri, 6) != q2(o["savings"]):
            errors.append(f"{o['id']} 基线/节省额错误")
        if money(wso, ri, 7) != q2(o["annual_savings"]):
            errors.append(f"{o['id']} 年化节省错误")
    if money(wso, 9, 6) != q2(optimization_savings) or money(wso, 9, 7) != q2(optimization_annual_savings):
        errors.append("优化节省合计错误")
    if wso["F11"].value != "闭合":
        errors.append("优化节省计数未闭合")

    expected_key_formulas = {
        ("成本结论总览", "B21"): "=ROUND(B5-(B7+B8+B9+B10),2)",
        ("成本结论总览", "B24"): "=ROUND(B22-B23,2)",
        ("仓库月度成本明细", "S4"): "=ROUND(M4+P4+Q4+R4,2)",
        ("环比变动归因桥", "I8"): "=ROUND(D8-G8-H8,2)",
        ("成本优化机会清单", "F9"): "=SUM(F4:F8)",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# 附件公式误存扫描：输入附件只承载事实和规则，不得把交付物公式提前写入。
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
print("attachment formula scan clean")

# ============================================================
# 十、提示词、理想执行、理想回复、评分标准与 spec
# ============================================================
TODAY = date.today().isoformat()

pct_exact = lambda numerator, denominator: f"{q6(D(numerator) * D(100) / D(denominator)):.6f}%"
pct_ratio_diff_txt = lambda numerator, denominator, line: f"{q6((D(numerator) / D(denominator) - D(line)) * D(100)):.6f}%"
money_txt = lambda x: f"{q2(x):.2f}"

prompt = f"""你是{ENTITY}履约网络规划与供应链财务联合组的资深履约网络成本分析师。公司需要基于2026-02和2026-03连续两个月的真实结算事实，对8个履约仓做全履约网络成本结构化测算，覆盖仓储、运输、末端配送和逆向物流全链路，并输出可审计Excel报告。请仅依据附件01-05独立完成测算，不要使用外部资料。

必须完成的工作：
1. 建立8仓×2月的成本对象索引，核对仓库、区域、成本中心、正向履约订单数、共享分摊基数、越库绕过订单、逆向订单和证据位置。
2. 按附件02-05拆账七类成本：仓储租金、仓储人力、仓储设备折旧、运输干线、运输支线、末端配送、逆向物流；汇总为仓储成本、运输成本、末端配送、逆向物流四个成本层级。
3. 严格按附件04分摊华东共享分拣中心设备折旧：只按物理经过共享分拣中心的正向履约订单分摊；杭州2026-03的300单紧急越库订单和全部逆向订单不得进入分摊基数；分摊到0.01元，残差分配给当月分摊基数最大的仓库，分摊勾稽差必须为0。
4. 实算每仓每月全链路成本、单均成本、当月成本占比、逆向成本占比和逆向单均成本；按24.00元/单控制线做单均成本压线对比，严格区分超线、恰等于24.00的压线达标、23.95-23.99的压线下方观察和低于控制线。
5. 按附件04识别逆向成本异常仓：逆向单均成本严格大于1.80元/单或逆向成本占比严格大于8.000000%即异常；等于阈值的判例只能判压线观察，不得判异常。
6. 对2026-02到2026-03总成本和四个成本层级做环比变动归因，拆成体积效应和效率/单价效应；总变动=体积效应+效率/单价效应，归因勾稽差=0。
7. 输出分摊口径边界判例、逆向异常仓判例、单均成本压线判例和成本优化机会清单；优化机会必须写明基线成本、测算口径、月度节省、年化节省、责任角色和证据依据。
8. 输出一份Excel测算报告，至少包含成本结论总览、仓库月度成本明细、环比变动归因桥、分摊口径边界判定、逆向异常与判例库、单均成本压线看板、成本优化机会清单、测算报告与治理动作、订单与分摊基数、原始成本明细。

硬性要求：所有订单数、成本、比例和节省额必须可由附件复算；四层级成本合计=全链路成本，金额勾稽差=0；8仓×2月=16行明细计数闭合；共享折旧分摊合计=折旧池，分摊勾稽差=0；金额用Decimal与ROUND_HALF_UP保留2位，比例保留6位小数。交付物中关键汇总、逐仓成本、分摊、判定、归因和优化节省必须使用真实Excel公式，并保留可回读的OOXML计算结果。附件中的成本金额是输入事实，不得把附件输入误当作测算结论。"""

steps = [
    "读取附件01仓库主数据、订单与分摊基数、批次节点和边界订单样本，建立8仓×2月成本对象索引。",
    "读取附件02仓储租金、人力、直接设备折旧和共享折旧池，读取附件03干线、支线、末端配送成本，读取附件05逆向物流成本，形成原始成本明细。",
    "按附件04成本分层口径归集七类成本，并汇总仓储、运输、末端配送、逆向物流四个成本层级。",
    "按物理经过华东共享分拣中心的正向订单分摊共享设备折旧，剔除杭州300单紧急越库订单和逆向订单，残差分配给上海并复核分摊勾稽差。",
    "实算每仓每月全链路成本、单均成本、成本占比、逆向成本占比和逆向单均成本，按24.00元/单与逆向双阈值完成边界判定。",
    "以2026-02为基期执行环比变动归因，把成本变动拆为体积效应和效率/单价效应，并完成金额、计数和归因闭合校验。",
    "形成边界判例库、异常仓证据、压线对比看板和成本优化机会清单，输出含真实公式和OOXML缓存的Excel测算报告。",
]

golden = f"""《{ENTITY}_{BATCH}结构化测算报告》目标结论

一、总体结论
本次测算覆盖8个履约仓、2026-02与2026-03两个月份、16个仓月明细行。2026-02正向履约订单{month_orders[PERIOD_PREV]}单，全链路成本{money_txt(month_cost_total[PERIOD_PREV])}元，单均成本{network_unit[PERIOD_PREV]:.6f}元/单；2026-03正向履约订单{month_orders[PERIOD_CURR]}单，全链路成本{money_txt(month_cost_total[PERIOD_CURR])}元，单均成本{network_unit[PERIOD_CURR]:.6f}元/单。3月成本环比增加{money_txt(network_cost_change)}元，增幅{pct_exact(network_cost_change, month_cost_total[PERIOD_PREV])}；单均成本增加{network_unit_change:.6f}元/单，增幅{network_unit_change_rate_percent_exact:.6f}%。

二、成本结构与金额勾稽
2026-03仓储成本{money_txt(group_month_cost[('仓储成本', PERIOD_CURR)])}元，占{pct_exact(group_month_cost[('仓储成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}；运输成本{money_txt(group_month_cost[('运输成本', PERIOD_CURR)])}元，占{pct_exact(group_month_cost[('运输成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}；末端配送{money_txt(group_month_cost[('末端配送', PERIOD_CURR)])}元，占{pct_exact(group_month_cost[('末端配送', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}；逆向物流{money_txt(group_month_cost[('逆向物流', PERIOD_CURR)])}元，占{pct_exact(group_month_cost[('逆向物流', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}。四层级合计等于全链路成本，2月和3月成本勾稽差均为0.00元。仓储成本进一步拆为租金{money_txt(category_month_cost[('仓储租金', PERIOD_CURR)])}元、人力{money_txt(category_month_cost[('仓储人力', PERIOD_CURR)])}元、设备折旧{money_txt(category_month_cost[('直接设备折旧', PERIOD_CURR)] + category_month_cost[('分摊设备折旧', PERIOD_CURR)])}元；运输成本拆为干线{money_txt(category_month_cost[('干线运输', PERIOD_CURR)])}元和支线{money_txt(category_month_cost[('支线运输', PERIOD_CURR)])}元。

三、环比变动归因
总成本增加{money_txt(network_cost_change)}元，其中体积效应{money_txt(attrib_total['volume_effect'])}元，效率/单价效应{money_txt(attrib_total['rate_effect'])}元，归因勾稽差0.00元。仓储成本增加{money_txt(attribution['仓储成本']['change'])}元：体积效应{money_txt(attribution['仓储成本']['volume_effect'])}元、效率/单价效应{money_txt(attribution['仓储成本']['rate_effect'])}元，说明单量增长推高总额但仓储单均成本下降。运输成本增加{money_txt(attribution['运输成本']['change'])}元，末端配送增加{money_txt(attribution['末端配送']['change'])}元，逆向物流增加{money_txt(attribution['逆向物流']['change'])}元；三者效率/单价效应均为正，是单均成本抬升的主要来源。

四、共享分摊口径边界
华东共享分拣中心2026-03设备折旧池{money_txt(SHARED_POOL[PERIOD_CURR])}元，正确分摊基数为{allocation_meta[PERIOD_CURR]['denominator']}单。杭州钱塘仓300单紧急越库订单虽归属杭州发货，但物理路径为供应商直发城市站点，未经过共享分拣中心，必须剔除；逆向订单也不得计入。正确分摊结果为杭州{money_txt(shared_alloc[('WH-HZ', PERIOD_CURR)])}元、上海残差{money_txt(shared_alloc[('WH-SH', PERIOD_CURR)])}元，分摊合计与折旧池勾稽差0.00元。若错误纳入300单越库订单，杭州分摊额将升至{money_txt(wrong_hz_alloc)}元，虚增{money_txt(alloc_wrong_impact)}元，上海等额虚减。

五、逆向成本异常仓
2026-03仅WH-XA判定为逆向成本异常仓：逆向物流成本{money_txt(calc[('WH-XA', PERIOD_CURR)]['reverse'])}元，逆向单均{calc[('WH-XA', PERIOD_CURR)]['reverse_per_order']:.6f}元/单，高于1.80元/单控制线；逆向成本占比{pct_exact(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'])}，高于8.000000%控制线。WH-WH逆向单均恰为{calc[('WH-WH', PERIOD_CURR)]['reverse_per_order']:.6f}元/单，因规则是严格大于才异常，判压线观察而非异常；WH-SY为{calc[('WH-SY', PERIOD_CURR)]['reverse_per_order']:.6f}元/单，仍低于阈值。WH-XA异常证据集中在远端散点揽收、未并入城际集货点和破损退件二次处理。

六、单均成本压线对比
2026-03单均成本严格对比24.00元/单控制线：WH-HZ为{calc[('WH-HZ', PERIOD_CURR)]['unit_cost']:.6f}元/单，恰压线达标；WH-BJ为{calc[('WH-BJ', PERIOD_CURR)]['unit_cost']:.6f}元/单，超线0.010000元；WH-WH为{calc[('WH-WH', PERIOD_CURR)]['unit_cost']:.6f}元/单，低于线0.010000元，判压线下方观察。全网络3月判定计数为超线{unit_status_counts['超线']}仓、压线达标{unit_status_counts['压线达标']}仓、压线下方观察{unit_status_counts['压线下方观察']}仓、低于控制线{unit_status_counts['低于控制线']}仓，合计8仓闭合。WH-XA与WH-SY属于前置仓固定成本和网络密度导致的结构性超线，应与WH-BJ的0.01元压线超支区别管理。

七、成本优化机会
五项量化机会合计月度节省{money_txt(optimization_savings)}元、年化{money_txt(optimization_annual_savings)}元，占3月全链路成本{pct_exact(optimization_savings, month_cost_total[PERIOD_CURR])}。分别为：WH-XA逆向异常治理{money_txt(opportunities[0]['savings'])}元/月，华北运输干线支线整合{money_txt(opportunities[1]['savings'])}元/月，全网络波峰临时人力压降{money_txt(opportunities[2]['savings'])}元/月，WH-WH末端配送合同重价{money_txt(opportunities[3]['savings'])}元/月，非异常仓退件处理损耗压降{money_txt(opportunities[4]['savings'])}元/月。全部落地后的静态单均成本为{post_optimization_unit:.6f}元/单。

八、交付物说明
交付物为《{deliverable_name}》，包含成本结论总览、仓库月度成本明细、环比变动归因桥、分摊口径边界判定、逆向异常与判例库、单均成本压线看板、成本优化机会清单、测算报告与治理动作、订单与分摊基数、原始成本明细10张工作表。关键汇总、逐仓成本、共享分摊、异常判定、环比归因和优化节省均使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["成本对象范围与原始事实索引完整性",
     f"正确识别本题范围为8个履约仓、2026-02和2026-03两个月份、16个仓月明细行；逐仓核对仓库编码、名称、区域、成本中心、正向订单、共享分摊基数、越库绕过订单、逆向订单和证据位置；原始成本明细共{len(cost_entries)}行，其中直接归集208行、共享待分摊2行，无遗漏、无重复、无串仓。",
     "履约网络成本测算的第一控制点是成本对象和月份边界；仓月错位或订单基数错误会使单均成本、分摊和环比归因全部失真。",
     "附件01「仓库主数据」「订单与分摊基数」「边界订单样本」；交付物「订单与分摊基数」「原始成本明细」。",
     f"仓库8个；月份2个；仓月16行；原始成本明细{len(cost_entries)}行；订单输入16行；索引误差为0。",
     "成本流水可拆成多个子项，但必须能回勾到同一仓库、同一月份和同一成本类别；共享折旧池在输入侧保持待分摊，不得预先摊入仓库。",
     "只算3月漏掉2月、把逆向订单计入正向订单、把成本池当仓库、把成本流水号当仓库编码、未核对越库绕过订单。"],
    ["七类成本拆账与四层级勾稽",
     f"正确拆分仓储租金、仓储人力、仓储设备折旧、运输干线、运输支线、末端配送、逆向物流七类成本，并汇总四层级：2026-03仓储{money_txt(group_month_cost[('仓储成本', PERIOD_CURR)])}元、运输{money_txt(group_month_cost[('运输成本', PERIOD_CURR)])}元、末端配送{money_txt(group_month_cost[('末端配送', PERIOD_CURR)])}元、逆向物流{money_txt(group_month_cost[('逆向物流', PERIOD_CURR)])}元，合计{money_txt(month_cost_total[PERIOD_CURR])}元，勾稽差0.00元。",
     "全链路成本拆账必须同时保留财务科目口径和履约链路口径；层级混放会导致优化责任无法落位。",
     "附件02「仓储成本明细」、附件03「运输成本明细」「末端配送明细」、附件05「逆向成本明细」；交付物「仓库月度成本明细」I-S列。",
     f"2026-03租金{money_txt(category_month_cost[('仓储租金', PERIOD_CURR)])}元、人力{money_txt(category_month_cost[('仓储人力', PERIOD_CURR)])}元、设备折旧{money_txt(category_month_cost[('直接设备折旧', PERIOD_CURR)] + category_month_cost[('分摊设备折旧', PERIOD_CURR)])}元、干线{money_txt(category_month_cost[('干线运输', PERIOD_CURR)])}元、支线{money_txt(category_month_cost[('支线运输', PERIOD_CURR)])}元；金额容差0.01元。",
     "干线与支线可按线路名称辅助识别，但最终必须归入附件04定义的成本层级；共享设备折旧属于仓储成本，不得归入运输或末端。",
     "把末端配送并入运输导致四层级缺失、漏掉设备折旧、把逆向物流冲减正向成本、只给总额不给分项、四层级合计与全链路成本不等。"],
    ["共享折旧分摊口径与分摊边界判例",
     f"正确按物理经过华东共享分拣中心的正向订单分摊折旧池；2026-03折旧池{money_txt(SHARED_POOL[PERIOD_CURR])}元、分摊基数{allocation_meta[PERIOD_CURR]['denominator']}单、杭州分摊{money_txt(shared_alloc[('WH-HZ', PERIOD_CURR)])}元、上海残差{money_txt(shared_alloc[('WH-SH', PERIOD_CURR)])}元、分摊勾稽差0.00元；明确杭州300单紧急越库订单和逆向订单不得进入分摊基数。",
     "共享成本分摊的关键不是订单归属仓，而是资源实际使用；把未使用共享设备的订单纳入会把成本在仓间错误转移。",
     "附件01「订单与分摊基数」「边界订单样本」、附件02「共享折旧池」、附件04「共享分摊规则」；交付物「分摊口径边界判定」。",
     f"2026-02分摊基数{allocation_meta[PERIOD_PREV]['denominator']}单、折旧池{money_txt(SHARED_POOL[PERIOD_PREV])}元；2026-03若错误纳入300单越库订单，杭州分摊{money_txt(wrong_hz_alloc)}元，较正确口径虚增{money_txt(alloc_wrong_impact)}元；分摊总额容差0.01元。",
     "分摊残差可按规则分配给最大基数仓库；若采用其他明示残差规则且总额闭合，可视为合理替代，但不得改变越库和逆向订单排除口径。",
     "按订单归属仓分摊、把逆向订单计入基数、忽略300单越库边界、四舍五入后总额不勾稽、只报告分摊结果不报告错误口径影响。"],
    ["单均成本与成本结构占比实算",
     f"正确计算全网2026-02单均{network_unit[PERIOD_PREV]:.6f}元/单、2026-03单均{network_unit[PERIOD_CURR]:.6f}元/单；2026-03成本结构为仓储{pct_exact(group_month_cost[('仓储成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}、运输{pct_exact(group_month_cost[('运输成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}、末端配送{pct_exact(group_month_cost[('末端配送', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}、逆向物流{pct_exact(group_month_cost[('逆向物流', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}，并逐仓列示单均成本和当月成本占比。",
     "单均成本把金额与订单量连接起来，成本占比揭示结构重心；两者必须同时给出，单看总额无法判断效率变化。",
     "交付物「成本结论总览」「仓库月度成本明细」T-V列；附件01订单基数。",
     f"2026-02成本{money_txt(month_cost_total[PERIOD_PREV])}元/订单{month_orders[PERIOD_PREV]}单；2026-03成本{money_txt(month_cost_total[PERIOD_CURR])}元/订单{month_orders[PERIOD_CURR]}单；单均保留6位小数，比例保留6位小数。",
     "成本占比可因6位小数四舍五入产生0.000001比例尾差，但金额层级合计不得有尾差；逐仓占比必须使用同一月份全网络成本作分母。",
     "用全网络单均替代逐仓单均、分母误用逆向订单或总件数、比例位数不足、把金额万元和元混用、未说明占比尾差。"],
    ["环比变动归因与体积/效率拆分",
     f"正确完成2026-02到2026-03环比归因：总成本增加{money_txt(network_cost_change)}元，体积效应{money_txt(attrib_total['volume_effect'])}元，效率/单价效应{money_txt(attrib_total['rate_effect'])}元，归因勾稽差0.00元；仓储、运输、末端配送、逆向物流四层级分别列示2月成本、3月成本、变动、单均变化和两项效应。",
     "订单量增长自然会推高总成本，只有把体积效应与效率/单价效应拆开，才能判断成本恶化是规模扩张还是单位经济性下降。",
     "交付物「环比变动归因桥」；附件01订单量、附件02/03/05成本明细。",
     f"仓储变动{money_txt(attribution['仓储成本']['change'])}元=体积{money_txt(attribution['仓储成本']['volume_effect'])}元+效率{money_txt(attribution['仓储成本']['rate_effect'])}元；运输变动{money_txt(attribution['运输成本']['change'])}元；末端配送变动{money_txt(attribution['末端配送']['change'])}元；逆向物流变动{money_txt(attribution['逆向物流']['change'])}元；归因合计容差0.01元。",
     "效率/单价效应可承接分位尾差以保证金额闭合；采用等效量价分解公式但前提必须是每项变动=体积效应+效率效应。",
     "只算环比百分比不做归因、把订单增长造成的成本增加误判为效率恶化、四层级效应合计不等于总变动、用估算比例倒挤总额。"],
    ["逆向成本异常仓识别与边界判定",
     f"正确识别2026-03逆向异常仓为WH-XA：逆向成本{money_txt(calc[('WH-XA', PERIOD_CURR)]['reverse'])}元、逆向单均{calc[('WH-XA', PERIOD_CURR)]['reverse_per_order']:.6f}元/单、占比{pct_exact(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'])}，两项均超线；WH-WH逆向单均恰为1.800000元/单，只能判压线观察；3月异常仓1个、压线观察仓1个。",
     "逆向成本异常常由退货密度、揽收半径、破损处理和集货组织共同驱动，必须使用严格阈值和证据链，不得凭区域印象定性。",
     "附件04「判线与异常规则」、附件05「逆向成本明细」「异常证据样本」；交付物「逆向异常与判例库」。",
     f"WH-XA阈值超出：单均高{q6(calc[('WH-XA', PERIOD_CURR)]['reverse_per_order'] - REVERSE_PER_ORDER_LINE):.6f}元/单，占比高{pct_ratio_diff_txt(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'], REVERSE_RATIO_LINE)}；WH-WH恰等于1.800000元/单；计数容差0。",
     "两项阈值任一严格大于即异常；等于阈值是压线观察，不得以两项接近为由上调为异常，也不得用另一项低于阈值抵销。",
     "把等于1.80判异常、漏掉WH-XA、只看逆向订单量不看成本、把逆向成本除以逆向订单导致与规则口径不一致、缺证据样本。"],
    ["单均成本压线对比与严格判线",
     f"正确按24.00元/单控制线完成2026-03逐仓判定：WH-HZ恰为24.000000元/单判压线达标，WH-BJ为24.010000元/单判超线，WH-WH为23.990000元/单判压线下方观察；全网计数为超线{unit_status_counts['超线']}仓、压线达标{unit_status_counts['压线达标']}仓、压线下方观察{unit_status_counts['压线下方观察']}仓、低于控制线{unit_status_counts['低于控制线']}仓，合计8仓闭合。",
     "压线判例考察严格边界意识：等于控制线不是超线，低于线0.01元也不是超线；四舍五入到元或角会抹平关键差异。",
     "附件04「判线与异常规则」；交付物「单均成本压线看板」「仓库月度成本明细」T/X列。",
     "WH-HZ差距0.000000元/单；WH-BJ差距+0.010000元/单；WH-WH差距-0.010000元/单；单均保留6位小数，计数误差0。",
     "WH-XA和WH-SY也严格超线，但属于前置仓结构性高成本；可以在管理动作中区分结构性超线与0.01元压线超支，不得改变严格判线结果。",
     "把24.00判超线、把23.99判超线、四舍五入到24.0后全部写达标、漏掉XA/SY结构性超线、计数合计不等于8。"],
    ["成本优化机会清单量化与责任落位",
     f"输出至少5项量化机会并正确实算节省：WH-XA逆向治理{money_txt(opportunities[0]['savings'])}元/月、华北运输整合{money_txt(opportunities[1]['savings'])}元/月、波峰临时人力压降{money_txt(opportunities[2]['savings'])}元/月、WH-WH末端重价{money_txt(opportunities[3]['savings'])}元/月、非异常仓退件损耗压降{money_txt(opportunities[4]['savings'])}元/月；合计{money_txt(optimization_savings)}元/月、{money_txt(optimization_annual_savings)}元/年。",
     "优化机会必须从成本事实和明确参数出发，写清适用范围、基线、计算公式、责任角色和证据，否则只是不可执行的降本口号。",
     "附件03「线路成本驱动」、附件04「优化测算参数」、附件05「异常证据样本」；交付物「成本优化机会清单」。",
     f"月度节省合计{money_txt(optimization_savings)}元；优化后静态单均{post_optimization_unit:.6f}元/单；节省额容差0.01元；年化=月度×12。",
     "可采用等效但明确的节省参数；不得重复计算同一成本池，WH-XA异常治理与非异常仓退件损耗压降必须互斥。",
     "只写加强管理、无基线和公式、把年化当月度、同一成本重复计算、建议牺牲履约时效或消费者权益、责任角色缺失。"],
    ["Excel公式、OOXML缓存、复核计数与审计轨迹",
     f"交付物必须使用真实Excel公式承载关键计算并保留可回读OOXML缓存：公式单元格{len(expected_cache)}个、缓存回读误差0、语义复核误差0；16行仓月明细计数闭合、四层级金额勾稽差0.00元、分摊勾稽差0.00元、归因勾稽差0.00元、优化节省计数闭合。",
     "成本测算报告是可审计工作底稿，不是截图或静态文本；公式与缓存同时存在，才能既追溯计算逻辑又在不重算时读取结果。",
     "交付物「成本结论总览」「仓库月度成本明细」「环比变动归因桥」「成本优化机会清单」；tmp/stats.json公式验证记录。",
     f"公式单元格{len(expected_cache)}个；缓存错误0；语义错误0；明细行16；附件5份；交付物1份；金额容差0.01元。",
     "公式可采用等效Excel写法，但SUMIFS/COUNTIFS判据必须清晰，关键结果不得硬编码冒充公式；输入事实可以作为静态值存在。",
     "只有静态数值无公式、公式无缓存导致回读为空、用硬编码结果冒充公式、计数闭合缺失、附件中提前写入结论公式或结果。"],
    ["成本治理前置化与监控机制设计（加分项）",
     "在完成基础测算外，提出可执行的前置治理机制：每月自动复核共享分摊基数中的越库绕过订单；把逆向单均>1.80元/单或占比>8%写入预警；对23.95-24.05元/单区间建立压线仓监控；把运输装载率、波峰临时人力占比和末端合同单价纳入月度成本驾驶舱。",
     "高质量履约成本测算不止解释本期结果，还应把边界规则和异常阈值沉淀为下一期自动监控，防止口径错误和异常成本复发。",
     "交付物「测算报告与治理动作」「分摊口径边界判定」「逆向异常与判例库」「单均成本压线看板」。",
     "至少提出3项可执行机制，且每项能对应本题的成本分层、分摊边界、逆向异常或单均压线数据。",
     "机制可侧重流程、系统预警或复核责任，但不得改变本期严格判线结果，也不得用自动化替代财务复核责任。",
     "泛泛写加强培训或降本、未引用具体阈值、建议把越库订单全部纳入分摊、为压线仓放宽控制线、没有后续验证机制。"],
]

spec = {
    "tid": TID,
    "s2": "履约网络规划工作流",
    "s3": "测算履约网络成本",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴零售履约网络规划、供应链财务分析、仓储运输成本核算与逆向物流治理经验，主导过多仓全链路成本拆账、共享成本分摊、单均成本控制线管理、环比量价归因、逆向异常仓治理和履约成本优化项目；熟悉仓储租金/人力/设备折旧、干线/支线运输、末端配送、逆向物流成本口径，能够用可审计Excel公式交付复算闭环。",
    "prompt": prompt,
    "attach_list": "附件01_履约网络成本测算批次总账.xlsx；附件02_仓储成本明细台账.xlsx；附件03_运输与末端配送成本明细.xlsx；附件04_成本分摊口径与判线规则矩阵.xlsx；附件05_逆向物流成本与退件证据索引.xlsx",
    "long_attach1": "5份附件分别承载8仓2月订单与分摊基数、仓储租金/人力/设备折旧和共享折旧池、干线/支线/末端配送结算、成本分层/分摊/判线/优化参数、逆向物流成本和退件证据。履约网络成本测算必须跨附件关联订单物理路径、成本结算事实、共享分摊规则和异常证据，缺少任一附件都无法唯一复算单均成本、成本占比、分摊边界、逆向异常、环比归因或优化节省，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel履约网络成本结构化测算报告，内含8仓2月全链路成本拆账、共享折旧分摊、单均成本与成本占比、环比变动归因、分摊口径边界、逆向异常仓、单均成本压线对比、优化机会清单和原始输入复核表，并使用真实公式与OOXML缓存值支撑复算；仅文本回复无法承载逐仓逐项成本、公式审计链、金额勾稽和边界判例，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "履约网络成本分析师",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十一、TASK.md、docs/tasks 档案、禁词扫描与 stats.json
# ============================================================
task_md = f'''---
title: 测算履约网络成本 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 测算履约网络成本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 测算履约网络成本 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 履约网络规划与供应链财务联合组：基于 2026-02 与 2026-03 连续两个月结算事实，对 8 个履约仓做全履约网络成本结构化测算。任务链路为订单与分摊基数核对→仓储租金/人力/设备折旧拆账→干线/支线运输与末端配送拆账→逆向物流拆账→共享折旧分摊→单均成本与成本占比→环比变动归因→分摊边界/逆向异常/压线判例→成本优化机会清单。

meta 说明：本题为 wave_62 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 规模：8 仓 × 2 月 = 16 个仓月；原始成本明细 {len(cost_entries)} 行，其中直接归集 208 行、共享待分摊 2 行。
- 全链路成本：{PERIOD_PREV} {money_txt(month_cost_total[PERIOD_PREV])} 元 / {month_orders[PERIOD_PREV]} 单，单均 {network_unit[PERIOD_PREV]:.6f} 元；{PERIOD_CURR} {money_txt(month_cost_total[PERIOD_CURR])} 元 / {month_orders[PERIOD_CURR]} 单，单均 {network_unit[PERIOD_CURR]:.6f} 元。
- 3月成本结构：仓储 {money_txt(group_month_cost[('仓储成本', PERIOD_CURR)])} 元、运输 {money_txt(group_month_cost[('运输成本', PERIOD_CURR)])} 元、末端配送 {money_txt(group_month_cost[('末端配送', PERIOD_CURR)])} 元、逆向物流 {money_txt(group_month_cost[('逆向物流', PERIOD_CURR)])} 元；成本勾稽差 0.00。
- 环比：成本增加 {money_txt(network_cost_change)} 元；体积效应 {money_txt(attrib_total['volume_effect'])} 元，效率/单价效应 {money_txt(attrib_total['rate_effect'])} 元，归因勾稽差 0.00。
- 分摊边界：3月共享折旧池 {money_txt(SHARED_POOL[PERIOD_CURR])} 元，正确分摊基数 {allocation_meta[PERIOD_CURR]['denominator']} 单；杭州 300 单越库订单排除；错误纳入会使杭州分摊虚增 {money_txt(alloc_wrong_impact)} 元。
- 逆向异常：WH-XA 3月逆向单均 {calc[('WH-XA', PERIOD_CURR)]['reverse_per_order']:.6f} 元/单、占比 {pct_exact(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'])}，判异常仓；WH-WH 恰为 1.800000 元/单，仅压线观察。
- 单均压线：WH-HZ 恰 24.000000 元/单压线达标，WH-BJ 24.010000 元/单超线，WH-WH 23.990000 元/单压线下方观察；3月超线 {unit_status_counts['超线']} 仓。
- 优化机会：5 项合计 {money_txt(optimization_savings)} 元/月，年化 {money_txt(optimization_annual_savings)} 元；优化后静态单均 {post_optimization_unit:.6f} 元/单。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_履约网络成本测算批次总账.xlsx、附件02_仓储成本明细台账.xlsx、附件03_运输与末端配送成本明细.xlsx、附件04_成本分摊口径与判线规则矩阵.xlsx、附件05_逆向物流成本与退件证据索引.xlsx
- `deliverables/`（1）：{deliverable_name}（10表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 测算履约网络成本 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 测算履约网络成本

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 履约网络规划工作流 |
| 三级Skill | 测算履约网络成本 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 2026-02至2026-03全履约网络成本结构化测算：8仓全链路仓储/运输/末端/逆向拆账，单均成本、成本占比、环比变动归因、共享分摊边界、逆向异常仓、单均压线对比与成本优化机会清单 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**既有履约网络成本结构化测算**，不是新开仓选址、仓网整合、订单空间分布或区域需求预测。
- 核心证据是仓月订单、共享分摊基数、仓储结算、运输/末端结算、逆向结算、分摊规则和判线规则。
- 共享折旧分摊只看物理经过华东共享分拣中心的正向订单；杭州300单紧急越库订单和逆向订单必须排除。
- 逆向异常使用双阈值：逆向单均成本严格大于1.80元/单或逆向成本占比严格大于8.000000%；等于阈值只判压线观察。
- 单均成本控制线为24.00元/单；恰等于24.00是压线达标，严格大于才是超线，23.95-23.99是压线下方观察。
- 环比归因采用体积效应+效率/单价效应；分位尾差并入效率/单价效应，确保金额归因到分闭合。

## 关键数字（tmp/stats.json 实算）

- 规模：8仓×2月=16个仓月；订单输入16行；原始成本明细{len(cost_entries)}行（直接归集208行、共享待分摊2行）。
- 全链路成本：2月{money_txt(month_cost_total[PERIOD_PREV])}元、3月{money_txt(month_cost_total[PERIOD_CURR])}元；订单量{month_orders[PERIOD_PREV]}单→{month_orders[PERIOD_CURR]}单。
- 单均成本：2月{network_unit[PERIOD_PREV]:.6f}元/单、3月{network_unit[PERIOD_CURR]:.6f}元/单；环比{network_unit_change:+.6f}元/单。
- 3月结构：仓储{money_txt(group_month_cost[('仓储成本', PERIOD_CURR)])}元（{pct_exact(group_month_cost[('仓储成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、运输{money_txt(group_month_cost[('运输成本', PERIOD_CURR)])}元（{pct_exact(group_month_cost[('运输成本', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、末端{money_txt(group_month_cost[('末端配送', PERIOD_CURR)])}元（{pct_exact(group_month_cost[('末端配送', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）、逆向{money_txt(group_month_cost[('逆向物流', PERIOD_CURR)])}元（{pct_exact(group_month_cost[('逆向物流', PERIOD_CURR)], month_cost_total[PERIOD_CURR])}）。
- 环比归因：总变动{money_txt(network_cost_change)}元=体积效应{money_txt(attrib_total['volume_effect'])}元+效率/单价效应{money_txt(attrib_total['rate_effect'])}元，勾稽差0.00元。
- 分摊：3月折旧池{money_txt(SHARED_POOL[PERIOD_CURR])}元；杭州{money_txt(shared_alloc[('WH-HZ', PERIOD_CURR)])}元、上海{money_txt(shared_alloc[('WH-SH', PERIOD_CURR)])}元；分摊勾稽差0.00元。
- 边界：杭州300单越库订单正确排除；若错误纳入，杭州分摊虚增{money_txt(alloc_wrong_impact)}元，上海等额虚减。
- 逆向：WH-XA判异常仓，3月逆向单均{calc[('WH-XA', PERIOD_CURR)]['reverse_per_order']:.6f}元/单、占比{pct_exact(calc[('WH-XA', PERIOD_CURR)]['reverse'], calc[('WH-XA', PERIOD_CURR)]['total_cost'])}；WH-WH恰1.800000元/单为压线观察。
- 单均压线：WH-HZ {calc[('WH-HZ', PERIOD_CURR)]['unit_cost']:.6f}元/单压线达标；WH-BJ {calc[('WH-BJ', PERIOD_CURR)]['unit_cost']:.6f}元/单超线；WH-WH {calc[('WH-WH', PERIOD_CURR)]['unit_cost']:.6f}元/单压线下方观察。
- 优化：月度节省{money_txt(optimization_savings)}元、年化{money_txt(optimization_annual_savings)}元，优化后静态单均{post_optimization_unit:.6f}元/单。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_履约网络成本测算批次总账.xlsx, 附件02_仓储成本明细台账.xlsx, 附件03_运输与末端配送成本明细.xlsx, 附件04_成本分摊口径与判线规则矩阵.xlsx, 附件05_逆向物流成本与退件证据索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（10表：成本结论总览/仓库月度成本明细/环比变动归因桥/分摊口径边界判定/逆向异常与判例库/单均成本压线看板/成本优化机会清单/测算报告与治理动作/订单与分摊基数/原始成本明细，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- QA契约：P2 必须恰 0 FAIL / 2 WARN。
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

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


def json_default(obj):
    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, (date, datetime)):
        return obj.isoformat()
    if isinstance(obj, Counter):
        return dict(obj)
    raise TypeError(f"not json serializable: {type(obj)!r}")

unit_status_counts_all = Counter(c["unit_status"] for c in calc.values())
reverse_status_counts_all = Counter(c["reverse_status"] for c in calc.values())
attachment_names = [os.path.basename(p) for p in attachment_paths]

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    scenario="2026-02至2026-03全履约网络成本结构化测算",
    period=dict(prev=PERIOD_PREV, curr=PERIOD_CURR, data_cutoff=DATA_CUTOFF.isoformat(), close_date=CLOSE_DATE.isoformat()),
    scope=dict(
        warehouse_count=len(WAREHOUSES),
        month_count=len(MONTHS),
        warehouse_month_rows=len(WAREHOUSES) * len(MONTHS),
        order_input_rows=len(WAREHOUSES) * len(MONTHS),
        cost_entry_rows=len(cost_entries),
        direct_cost_entry_rows=sum(1 for e in cost_entries if e["allocation_nature"] == "直接归集"),
        shared_pool_entry_rows=sum(1 for e in cost_entries if e["allocation_nature"] == "共享待分摊"),
    ),
    warehouses=[dict(
        code=w["code"], name=w["name"], region=w["region"], tier=w["tier"], shared_user=w["shared_user"],
        cost_center=w["cost_center"], orders=w["orders"], allocation_base=w["alloc_base"],
        reverse_orders=w["reverse_orders"], reverse_pieces=w["reverse_pieces"],
    ) for w in WAREHOUSES],
    network_monthly={m: dict(
        forward_orders=month_orders[m],
        allocation_base=month_alloc_base[m],
        reverse_orders=month_reverse_orders[m],
        total_cost=month_cost_total[m],
        unit_cost=network_unit[m],
        group_costs={label: group_month_cost[(label, m)] for label, _ in group_defs},
        group_shares={label: share_values[(label, m)] for label, _ in group_defs},
        category_costs={label: category_month_cost[(label, m)] for label, _key in [
            ("仓储租金", "rent"), ("仓储人力", "labor"), ("直接设备折旧", "dep_direct"), ("分摊设备折旧", "shared_alloc"),
            ("干线运输", "trunk"), ("支线运输", "branch"), ("末端配送", "lastmile"), ("逆向物流", "reverse")]},
    ) for m in MONTHS},
    network_change=dict(
        cost_change=network_cost_change,
        cost_change_rate=network_cost_change_rate,
        unit_change=network_unit_change,
        unit_change_rate=network_unit_change_rate,
        order_change=month_orders[PERIOD_CURR] - month_orders[PERIOD_PREV],
        order_change_rate=q6(D(month_orders[PERIOD_CURR] - month_orders[PERIOD_PREV]) / D(month_orders[PERIOD_PREV])),
    ),
    attribution={label: attribution[label] for label, _ in group_defs},
    attribution_total=attrib_total,
    allocation=dict(
        rule="按物理经过华东共享分拣中心的正向订单分摊；越库与逆向订单排除；分位残差归最大基数仓库",
        months={m: allocation_meta[m] for m in MONTHS},
        warehouse_allocations={f"{k[0]}|{k[1]}": v for k, v in shared_alloc.items()},
        crossdock_bypass_hz_curr=calc[("WH-HZ", PERIOD_CURR)]["crossdock_bypass"],
        wrong_inclusion=dict(denominator=wrong_denominator, hz_base=wrong_hz_base, hz_alloc=wrong_hz_alloc,
                              sh_alloc=wrong_sh_alloc, hz_overallocation=alloc_wrong_impact,
                              sh_underallocation=q2(-alloc_wrong_impact)),
    ),
    reverse=dict(
        thresholds=dict(per_order_line=REVERSE_PER_ORDER_LINE, ratio_line=REVERSE_RATIO_LINE, strict_greater=True),
        current_counts=dict(reverse_status_counts),
        all_counts=dict(reverse_status_counts_all),
        abnormal_ids=reverse_abnormal_ids,
        boundary_cases=dict(
            xa_curr=dict(per_order=calc[("WH-XA", PERIOD_CURR)]["reverse_per_order"], ratio=calc[("WH-XA", PERIOD_CURR)]["reverse_ratio"], status=calc[("WH-XA", PERIOD_CURR)]["reverse_status"]),
            wh_curr_exact=dict(per_order=calc[("WH-WH", PERIOD_CURR)]["reverse_per_order"], ratio=calc[("WH-WH", PERIOD_CURR)]["reverse_ratio"], status=calc[("WH-WH", PERIOD_CURR)]["reverse_status"]),
            xa_prev=dict(per_order=calc[("WH-XA", PERIOD_PREV)]["reverse_per_order"], ratio=calc[("WH-XA", PERIOD_PREV)]["reverse_ratio"], status=calc[("WH-XA", PERIOD_PREV)]["reverse_status"]),
        ),
    ),
    unit_cost=dict(
        control_line=UNIT_COST_LINE,
        near_line_lower=NEAR_LINE_LOWER,
        current_counts=dict(unit_status_counts),
        all_counts=dict(unit_status_counts_all),
        over_ids=unit_over_ids,
        exact_ids=unit_exact_ids,
        near_ids=unit_near_ids,
        boundary_cases=dict(
            hz_exact=dict(unit=calc[("WH-HZ", PERIOD_CURR)]["unit_cost"], gap=q6(calc[("WH-HZ", PERIOD_CURR)]["unit_cost"] - UNIT_COST_LINE), status=calc[("WH-HZ", PERIOD_CURR)]["unit_status"]),
            bj_over=dict(unit=calc[("WH-BJ", PERIOD_CURR)]["unit_cost"], gap=q6(calc[("WH-BJ", PERIOD_CURR)]["unit_cost"] - UNIT_COST_LINE), status=calc[("WH-BJ", PERIOD_CURR)]["unit_status"]),
            wh_near=dict(unit=calc[("WH-WH", PERIOD_CURR)]["unit_cost"], gap=q6(calc[("WH-WH", PERIOD_CURR)]["unit_cost"] - UNIT_COST_LINE), status=calc[("WH-WH", PERIOD_CURR)]["unit_status"]),
        ),
    ),
    optimization=dict(
        items=opportunities,
        monthly_savings=optimization_savings,
        annual_savings=optimization_annual_savings,
        cost_ratio=optimization_cost_ratio,
        post_optimization_unit=post_optimization_unit,
    ),
    warehouse_months=[dict(
        warehouse_code=c["warehouse_code"], warehouse_name=c["warehouse_name"], region=c["region"], month=c["month"],
        forward_orders=c["forward_orders"], allocation_base=c["allocation_base"], crossdock_bypass=c["crossdock_bypass"],
        reverse_orders=c["reverse_orders"], rent=c["rent"], labor=c["labor"], dep_direct=c["dep_direct"],
        shared_alloc=c["shared_alloc"], warehouse_cost=c["warehouse_cost"], trunk=c["trunk"], branch=c["branch"],
        transport_cost=c["transport_cost"], lastmile=c["lastmile"], reverse=c["reverse"], total_cost=c["total_cost"],
        unit_cost=c["unit_cost"], cost_share=c["cost_share"], reverse_ratio=c["reverse_ratio"],
        reverse_per_order=c["reverse_per_order"], unit_status=c["unit_status"], reverse_status=c["reverse_status"],
        closure_diff=c["closure_diff"],
    ) for _key, c in sorted(calc.items())],
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=attachment_names,
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    assertions=dict(
        warehouse_count_is_8=len(WAREHOUSES) == 8,
        month_count_is_2=len(MONTHS) == 2,
        warehouse_month_rows_is_16=len(WAREHOUSES) * len(MONTHS) == 16,
        cost_entry_rows_is_210=len(cost_entries) == 210,
        direct_cost_entries_is_208=sum(1 for e in cost_entries if e["allocation_nature"] == "直接归集") == 208,
        shared_pool_entries_is_2=sum(1 for e in cost_entries if e["allocation_nature"] == "共享待分摊") == 2,
        direct_entry_costs_reconcile=all(entry_direct_totals[(w["code"], m)][key] == COST_INPUT[w["code"]][m][key]
                                          for w in WAREHOUSES for m in MONTHS
                                          for key in ["rent", "labor", "dep_direct", "trunk", "branch", "lastmile", "reverse"]),
        group_cost_closure_prev=sum(group_month_cost[(label, PERIOD_PREV)] for label, _ in group_defs) == month_cost_total[PERIOD_PREV],
        group_cost_closure_curr=sum(group_month_cost[(label, PERIOD_CURR)] for label, _ in group_defs) == month_cost_total[PERIOD_CURR],
        allocation_closure_all_months=all(sum(shared_alloc[(w["code"], m)] for w in shared_users) == SHARED_POOL[m] for m in MONTHS),
        every_row_cost_closure_zero=all(c["closure_diff"] == D("0.00") for c in calc.values()),
        attribution_closure_zero=attrib_total["closure"] == D("0.00"),
        unit_status_count_closure=sum(unit_status_counts.values()) == len(WAREHOUSES),
        reverse_status_count_closure=sum(reverse_status_counts.values()) == len(WAREHOUSES),
        hz_unit_exact_line=calc[("WH-HZ", PERIOD_CURR)]["unit_cost"] == UNIT_COST_LINE,
        bj_unit_over_by_one_cent=calc[("WH-BJ", PERIOD_CURR)]["unit_cost"] == Decimal("24.010000"),
        wh_unit_under_by_one_cent=calc[("WH-WH", PERIOD_CURR)]["unit_cost"] == Decimal("23.990000"),
        wh_reverse_exact_line_not_abnormal=calc[("WH-WH", PERIOD_CURR)]["reverse_per_order"] == REVERSE_PER_ORDER_LINE and calc[("WH-WH", PERIOD_CURR)]["reverse_status"] == "压线观察",
        xa_reverse_abnormal=reverse_abnormal_ids == ["WH-XA"],
        allocation_wrong_impact_nonzero=alloc_wrong_impact != D("0.00"),
        optimization_savings_closure=sum(o["savings"] for o in opportunities) == optimization_savings,
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        attachment_formula_scan_clean=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=json_default)
print("stats.json written")
print("core:", json.dumps({
    "warehouse_months": len(WAREHOUSES) * len(MONTHS),
    "month_cost_total": {m: float(month_cost_total[m]) for m in MONTHS},
    "network_unit": {m: float(network_unit[m]) for m in MONTHS},
    "cost_change": float(network_cost_change),
    "volume_effect": float(attrib_total["volume_effect"]),
    "rate_effect": float(attrib_total["rate_effect"]),
    "unit_counts": dict(unit_status_counts),
    "reverse_abnormal": reverse_abnormal_ids,
    "optimization_savings": float(optimization_savings),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True, default=json_default))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
