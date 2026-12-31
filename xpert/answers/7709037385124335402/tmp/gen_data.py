#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037385124335402 门店日常经营工作流 > 复盘门店日经营结果（P2，meta_hit=false）
场景：棉朵BloomBaby上海旗舰母婴店 2025-11-08（双11大促周六）日经营复盘，
      对照杭州湖滨/成都太古里/上海浦东 3 家参照店同日基准。
产出：attachments/ 5 份输入 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 GT xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, getcontext

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

getcontext().prec = 28

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037385124335402"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
FLAGSHIP = "棉朵上海旗舰母婴店"
REPORT_DATE = "2025-11-08"
DELIV = "门店日经营复盘报告.xlsx"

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

INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM6_FMT = "0.000000"
TEXT_FMT = "@"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6(a, b):
    return q6(D(a) / D(b) * D(100))


def ratio6(a, b):
    return q6(D(a) / D(b))


def fx(formula, cached):
    return (formula, fnum(cached))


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
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{key[0]}!{key[1]} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{key[0]}!{key[1]} 缓存 {cval!r} != {exp!r}")
    wbf.close()
    wbv.close()
    return errors


# ============================================================
# 二、原始数据设计（所有关键数字可复算）
# ============================================================
# 字段：slot,time,segment,target_traffic,target_trans,target_units,target_sales,
#       actual_traffic,actual_trans,actual_units,actual_sales,discount,bundle_orders,bundle_extra,auto_orders,manual_orders
SLOTS = [
    dict(slot="S1", time="10:00-12:00", segment="上午", target_traffic=900, target_trans=153, target_units=291, target_sales=D("50000.00"),
         actual_traffic=730, actual_trans=112, actual_units=205, actual_sales=D("38500.00"), discount=D("4260.00"),
         bundle_orders=25, bundle_extra=28, auto_orders=7, manual_orders=18),
    dict(slot="S2", time="12:00-14:00", segment="上午", target_traffic=980, target_trans=172, target_units=327, target_sales=D("56000.00"),
         actual_traffic=875, actual_trans=143, actual_units=275, actual_sales=D("48500.00"), discount=D("5120.00"),
         bundle_orders=34, bundle_extra=38, auto_orders=34, manual_orders=0),
    dict(slot="S3", time="14:00-16:00", segment="下午", target_traffic=1050, target_trans=189, target_units=359, target_sales=D("60000.00"),
         actual_traffic=1010, actual_trans=168, actual_units=322, actual_sales=D("54000.00"), discount=D("5860.00"),
         bundle_orders=45, bundle_extra=52, auto_orders=45, manual_orders=0),
    dict(slot="S4", time="16:00-18:00", segment="下午", target_traffic=1120, target_trans=207, target_units=394, target_sales=D("68000.00"),
         actual_traffic=1075, actual_trans=184, actual_units=355, actual_sales=D("64500.00"), discount=D("7210.00"),
         bundle_orders=52, bundle_extra=60, auto_orders=52, manual_orders=0),
    dict(slot="S5", time="18:00-20:00", segment="晚间", target_traffic=1250, target_trans=240, target_units=458, target_sales=D("72000.00"),
         actual_traffic=1335, actual_trans=250, actual_units=560, actual_sales=D("82000.00"), discount=D("9480.00"),
         bundle_orders=82, bundle_extra=96, auto_orders=82, manual_orders=0),
    dict(slot="S6", time="20:00-22:00", segment="晚间", target_traffic=980, target_trans=190, target_units=361, target_sales=D("54000.00"),
         actual_traffic=1070, actual_trans=205, actual_units=449, actual_sales=D("64100.00"), discount=D("7310.00"),
         bundle_orders=76, bundle_extra=86, auto_orders=76, manual_orders=0),
]

SEGMENTS = ["上午", "下午", "晚间"]


def sum_slots(key, rows=None):
    rows = SLOTS if rows is None else rows
    return sum((r[key] for r in rows), D("0")) if key.endswith("sales") or key == "discount" else sum(r[key] for r in rows)


def rows_for_segment(seg):
    return [r for r in SLOTS if r["segment"] == seg]


TOTAL = {
    "target_traffic": sum_slots("target_traffic"),
    "target_trans": sum_slots("target_trans"),
    "target_units": sum_slots("target_units"),
    "target_sales": sum_slots("target_sales"),
    "actual_traffic": sum_slots("actual_traffic"),
    "actual_trans": sum_slots("actual_trans"),
    "actual_units": sum_slots("actual_units"),
    "actual_sales": sum_slots("actual_sales"),
    "discount": sum_slots("discount"),
    "bundle_orders": sum_slots("bundle_orders"),
    "bundle_extra": sum_slots("bundle_extra"),
    "auto_orders": sum_slots("auto_orders"),
    "manual_orders": sum_slots("manual_orders"),
}
assert TOTAL["target_sales"] == D("360000.00")
assert TOTAL["actual_sales"] == D("351600.00")
assert TOTAL["target_traffic"] == 6280 and TOTAL["actual_traffic"] == 6095
assert TOTAL["target_trans"] == 1151 and TOTAL["actual_trans"] == 1062
assert TOTAL["target_units"] == 2190 and TOTAL["actual_units"] == 2166
assert TOTAL["bundle_orders"] == 314 and TOTAL["bundle_extra"] == 360
assert TOTAL["auto_orders"] == 296 and TOTAL["manual_orders"] == 18
assert TOTAL["auto_orders"] + TOTAL["manual_orders"] == TOTAL["bundle_orders"]

# 参照店日汇总。字段与旗舰店一致；zero_stock_minutes/pos_delay_minutes 为原始执行背景。
REFS = {
    "杭州湖滨": dict(store="棉朵杭州湖滨店", city="杭州", target_traffic=5200, target_trans=950, target_units=1795, target_sales=D("280000.00"),
                   actual_traffic=5050, actual_trans=820, actual_units=1690, actual_sales=D("269800.00"), discount=D("29400.00"),
                   bundle_orders=260, bundle_extra=220, zero_stock_minutes=35, pos_delay_minutes=0),
    "成都太古里": dict(store="棉朵成都太古里店", city="成都", target_traffic=5700, target_trans=1060, target_units=2020, target_sales=D("310000.00"),
                     actual_traffic=5600, actual_trans=940, actual_units=1915, actual_sales=D("306900.00"), discount=D("33800.00"),
                     bundle_orders=300, bundle_extra=265, zero_stock_minutes=20, pos_delay_minutes=0),
    "上海浦东": dict(store="棉朵上海浦东店", city="上海", target_traffic=4550, target_trans=850, target_units=1625, target_sales=D("250000.00"),
                   actual_traffic=4500, actual_trans=760, actual_units=1545, actual_sales=D("246250.00"), discount=D("26600.00"),
                   bundle_orders=230, bundle_extra=205, zero_stock_minutes=0, pos_delay_minutes=0),
}

# 参照店三段销售/客流/交易。杭州/成都/浦东数据均与日汇总闭合。
REF_SEGMENTS = {
    "杭州湖滨": {
        "上午": dict(target_sales=D("82000.00"), actual_sales=D("68000.00"), target_traffic=1500, actual_traffic=1320, target_trans=270, actual_trans=205),
        "下午": dict(target_sales=D("102000.00"), actual_sales=D("93000.00"), target_traffic=1900, actual_traffic=1780, target_trans=350, actual_trans=295),
        "晚间": dict(target_sales=D("96000.00"), actual_sales=D("108800.00"), target_traffic=1800, actual_traffic=1950, target_trans=330, actual_trans=320),
    },
    "成都太古里": {
        "上午": dict(target_sales=D("90000.00"), actual_sales=D("80000.00"), target_traffic=1650, actual_traffic=1500, target_trans=300, actual_trans=245),
        "下午": dict(target_sales=D("113000.00"), actual_sales=D("105000.00"), target_traffic=2050, actual_traffic=1940, target_trans=390, actual_trans=330),
        "晚间": dict(target_sales=D("107000.00"), actual_sales=D("121900.00"), target_traffic=2000, actual_traffic=2160, target_trans=370, actual_trans=365),
    },
    "上海浦东": {
        "上午": dict(target_sales=D("74000.00"), actual_sales=D("64000.00"), target_traffic=1300, actual_traffic=1150, target_trans=235, actual_trans=185),
        "下午": dict(target_sales=D("90000.00"), actual_sales=D("82000.00"), target_traffic=1650, actual_traffic=1520, target_trans=315, actual_trans=265),
        "晚间": dict(target_sales=D("86000.00"), actual_sales=D("100250.00"), target_traffic=1600, actual_traffic=1830, target_trans=300, actual_trans=310),
    },
}
for ref_key, ref_val in REFS.items():
    assert all(sum(REF_SEGMENTS[ref_key][seg][field] for seg in SEGMENTS) == ref_val[field]
               for field in ["target_sales", "actual_sales", "target_traffic", "actual_traffic", "target_trans", "actual_trans"])

# 普通周六基准（2025-11-01），只作方向性辅助。
BASELINE = {
    "旗舰店": dict(store=FLAGSHIP, traffic=5900, trans=1080, units=1970, sales=D("318000.00"), discount=D("12400.00"), bundle_orders=96, bundle_extra=78),
    "杭州湖滨": dict(store="棉朵杭州湖滨店", traffic=4500, trans=760, units=1390, sales=D("236000.00"), discount=D("9200.00"), bundle_orders=70, bundle_extra=58),
    "成都太古里": dict(store="棉朵成都太古里店", traffic=5100, trans=850, units=1580, sales=D("255000.00"), discount=D("10400.00"), bundle_orders=82, bundle_extra=70),
    "上海浦东": dict(store="棉朵上海浦东店", traffic=4200, trans=730, units=1330, sales=D("210000.00"), discount=D("7600.00"), bundle_orders=60, bundle_extra=49),
}

# 排班计划与实绩（员工工时）。
STAFFING = [
    ["S1", "10:00-12:00", 10, 10, 4, 4, 2, 2],
    ["S2", "12:00-14:00", 12, 10, 4, 4, 2, 1],
    ["S3", "14:00-16:00", 12, 10, 4, 4, 2, 2],
    ["S4", "16:00-18:00", 12, 11, 4, 4, 2, 2],
    ["S5", "18:00-20:00", 14, 14, 4, 5, 2, 2],
    ["S6", "20:00-22:00", 10, 11, 4, 4, 2, 2],
]

# 外部环境（不写任何因果结论）。
ENV_SLOTS = [
    ["S1", "10:00-12:00", "中雨转小雨", "4.2", "12.1", 82, "无中庭活动", "线上限时券第一波；竞对A同楼层直播闪购"],
    ["S2", "12:00-14:00", "小雨，13:00后停止", "1.6", "12.8", 88, "无中庭活动", "竞对A直播闪购持续至14:00"],
    ["S3", "14:00-16:00", "阴", "0.0", "14.0", 96, "无中庭活动", "竞对B周边快闪活动开始"],
    ["S4", "16:00-18:00", "阴", "0.0", "13.6", 104, "17:30亲子嘉年华签到", "竞对B快闪活动持续至18:00"],
    ["S5", "18:00-20:00", "阴转多云", "0.0", "13.0", 110, "亲子嘉年华进行中", "线上限时券第二波预热"],
    ["S6", "20:00-22:00", "多云", "0.0", "12.4", 108, "亲子嘉年华21:00结束", "线上限时券第二波20:00-22:00"],
]

ENV_SUMMARY = [
    [FLAGSHIP, "上海", "10:00-13:00有降雨，其后阴到多云", 85, 100, 109, "同楼层竞对A 10:00-14:00直播闪购；周边竞对B 14:00-18:00快闪", "17:30-21:00亲子嘉年华"],
    ["棉朵杭州湖滨店", "杭州", "10:00-11:00小雨，其后阴", 90, 98, 107, "商圈竞对10:00-13:00直播促销", "18:00-21:00湖滨夜间市集"],
    ["棉朵成都太古里店", "成都", "全天阴，无降水", 95, 100, 106, "商圈竞对11:00-16:00快闪", "18:00-20:00街区表演"],
    ["棉朵上海浦东店", "上海", "全天阴，无降水", 93, 99, 108, "商圈竞对10:00-15:00会员日", "18:00-20:00家庭活动"],
]

EVENT_LOG = [
    ["2025-11-08 10:00-12:00", "线上平台", "双11限时券第一波", "四店所在城市同步可见"],
    ["2025-11-08 20:00-22:00", "线上平台", "双11限时券第二波", "四店所在城市同步可见"],
    ["2025-11-08 10:00-14:00", "上海旗舰所在商场", "竞对A直播闪购", "同楼层母婴集合店，门店日志记录排队峰值11:30"],
    ["2025-11-08 14:00-18:00", "上海旗舰周边300米", "竞对B快闪活动", "奶粉与纸尿裤品类促销，18:00撤场"],
    ["2025-11-08 17:30-21:00", "上海旗舰所在商场", "亲子嘉年华", "商场中庭活动，免费入场"],
    ["2025-11-08 17:30", "棉朵CRM", "会员触达", "向上海旗舰3公里内会员推送晚间到店权益"],
]

# ============================================================
# 三、核心指标复算（Decimal + ROUND_HALF_UP）
# ============================================================
CORE = {
    "sales_variance": q2(TOTAL["actual_sales"] - TOTAL["target_sales"]),
    "sales_achv_pct": pct6(TOTAL["actual_sales"], TOTAL["target_sales"]),
    "traffic_achv_pct": pct6(TOTAL["actual_traffic"], TOTAL["target_traffic"]),
    "trans_achv_pct": pct6(TOTAL["actual_trans"], TOTAL["target_trans"]),
    "target_conv_pct": pct6(TOTAL["target_trans"], TOTAL["target_traffic"]),
    "actual_conv_pct": pct6(TOTAL["actual_trans"], TOTAL["actual_traffic"]),
    "conv_gap_pp": q6(D(TOTAL["actual_trans"]) / D(TOTAL["actual_traffic"]) * D(100) - D(TOTAL["target_trans"]) / D(TOTAL["target_traffic"]) * D(100)),
    "target_attach": ratio6(TOTAL["target_units"], TOTAL["target_trans"]),
    "actual_attach": ratio6(TOTAL["actual_units"], TOTAL["actual_trans"]),
    "adjusted_attach": ratio6(TOTAL["actual_units"] - TOTAL["bundle_extra"], TOTAL["actual_trans"]),
    "target_aov": q2(D(TOTAL["target_sales"]) / D(TOTAL["target_trans"])),
    "actual_aov": q2(D(TOTAL["actual_sales"]) / D(TOTAL["actual_trans"])),
    "aov_uplift_pct": q6((D(TOTAL["actual_sales"]) / D(TOTAL["actual_trans"])) / (D(TOTAL["target_sales"]) / D(TOTAL["target_trans"])) * D(100) - D(100)),
    "discount_intensity_pct": pct6(TOTAL["discount"], TOTAL["actual_sales"] + TOTAL["discount"]),
    "bundle_penetration_pct": pct6(TOTAL["bundle_orders"], TOTAL["actual_trans"]),
}

TRANS_EFFECT = q2((D(TOTAL["actual_trans"]) - D(TOTAL["target_trans"])) * (D(TOTAL["target_sales"]) / D(TOTAL["target_trans"])))
AOV_EFFECT = q2(D(TOTAL["actual_trans"]) * ((D(TOTAL["actual_sales"]) / D(TOTAL["actual_trans"])) - (D(TOTAL["target_sales"]) / D(TOTAL["target_trans"]))))
TRAFFIC_EFFECT_ORDERS = q2((D(TOTAL["actual_traffic"]) - D(TOTAL["target_traffic"])) * (D(TOTAL["target_trans"]) / D(TOTAL["target_traffic"])))
CONV_EFFECT_ORDERS = q2(D(TOTAL["actual_traffic"]) * ((D(TOTAL["actual_trans"]) / D(TOTAL["actual_traffic"])) - (D(TOTAL["target_trans"]) / D(TOTAL["target_traffic"]))))
assert TRANS_EFFECT + AOV_EFFECT == CORE["sales_variance"]
assert TRAFFIC_EFFECT_ORDERS + CONV_EFFECT_ORDERS == q2(TOTAL["actual_trans"] - TOTAL["target_trans"])

SEGMENT_STATS = {}
for seg in SEGMENTS:
    rows = rows_for_segment(seg)
    st = {
        "target_sales": sum_slots("target_sales", rows), "actual_sales": sum_slots("actual_sales", rows),
        "target_traffic": sum_slots("target_traffic", rows), "actual_traffic": sum_slots("actual_traffic", rows),
        "target_trans": sum_slots("target_trans", rows), "actual_trans": sum_slots("actual_trans", rows),
        "target_units": sum_slots("target_units", rows), "actual_units": sum_slots("actual_units", rows),
        "bundle_extra": sum_slots("bundle_extra", rows),
    }
    st["sales_variance"] = q2(st["actual_sales"] - st["target_sales"])
    st["sales_achv_pct"] = pct6(st["actual_sales"], st["target_sales"])
    st["traffic_achv_pct"] = pct6(st["actual_traffic"], st["target_traffic"])
    st["trans_achv_pct"] = pct6(st["actual_trans"], st["target_trans"])
    st["target_conv_pct"] = pct6(st["target_trans"], st["target_traffic"])
    st["actual_conv_pct"] = pct6(st["actual_trans"], st["actual_traffic"])
    st["conv_gap_pp"] = q6(D(st["actual_trans"]) / D(st["actual_traffic"]) * D(100) - D(st["target_trans"]) / D(st["target_traffic"]) * D(100))
    st["raw_attach"] = ratio6(st["actual_units"], st["actual_trans"])
    st["adjusted_attach"] = ratio6(st["actual_units"] - st["bundle_extra"], st["actual_trans"])
    SEGMENT_STATS[seg] = st

PRE_EVENING_GAP = q2(-(SEGMENT_STATS["上午"]["sales_variance"] + SEGMENT_STATS["下午"]["sales_variance"]))
EVENING_RECOVERY = q2(SEGMENT_STATS["晚间"]["sales_variance"])
RECOVERY_PCT = pct6(EVENING_RECOVERY, PRE_EVENING_GAP)
assert PRE_EVENING_GAP == D("28500.00") and EVENING_RECOVERY == D("20100.00") and RECOVERY_PCT == D("70.526316")

# ============================================================
# 四、生成 5 份输入附件（只放事实/规则/约束/证据）
# ============================================================
def save_input_workbook(wb, filename):
    path = os.path.join(ATT, filename)
    wb.save(path)
    return path


# 附件01 旗舰店分时经营流水汇总
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分时流水汇总"
headers = ["时段编号", "时段", "大时段", "进店客流(人)", "交易单数(单)", "销售件数(件)", "净销售额(元)", "促销扣减(元)",
           "捆绑订单数(单)", "捆绑增量件数(件)", "POS自动触发捆绑订单(单)", "人工补录捆绑订单(单)"]
rows = [[r["slot"], r["time"], r["segment"], r["actual_traffic"], r["actual_trans"], r["actual_units"], r["actual_sales"], r["discount"],
         r["bundle_orders"], r["bundle_extra"], r["auto_orders"], r["manual_orders"]] for r in SLOTS]
write_table(ws, 1, headers, rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT},
            widths=[10, 15, 10, 13, 13, 13, 15, 14, 14, 16, 22, 22],
            title=f"{ENTITY} · {FLAGSHIP} · 2025-11-08分时经营流水汇总",
            notes=["数据快照：POS-DAYCLOSE-20251108-SHFL-2205；统计范围2025-11-08 10:00-22:00。",
                   "净销售额为POS销售扣除即时促销扣减后的金额，不含事后退货；捆绑增量件数为捆绑促销订单内除首个锚定商品外计入组合的件数。"])
ws2 = wb.create_sheet("时段字典")
write_table(ws2, 1, ["时段编号", "时段", "大时段", "营业边界"],
            [[r["slot"], r["time"], r["segment"], "含开始时刻，不含结束时刻"] for r in SLOTS],
            widths=[10, 15, 10, 30], title="经营日时段字典")
ws3 = wb.create_sheet("日结口径快照")
write_table(ws3, 1, ["项目", "系统记录"],
            [["经营日", REPORT_DATE], ["门店", FLAGSHIP], ["数据截止", "2025-11-08 22:05"],
             ["交易单数口径", "已完成支付且未当日作废的POS订单"], ["客流口径", "入口客流计数器去重后的入店人数"],
             ["净销售额口径", "商品销售总额扣除即时促销扣减，不含事后退货"], ["捆绑订单口径", "使用组合满减权益的订单"],
             ["捆绑增量件数口径", "组合订单内除首个锚定商品外计入组合的件数"]],
            widths=[22, 78], title="POS日结口径快照")
save_input_workbook(wb, "附件01_旗舰店分时经营流水汇总.xlsx")

# 附件02 目标分解与排班计划
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分时段目标"
headers = ["时段编号", "时段", "大时段", "目标进店客流(人)", "目标交易单数(单)", "目标销售件数(件)", "目标净销售额(元)", "目标版本"]
rows = [[r["slot"], r["time"], r["segment"], r["target_traffic"], r["target_trans"], r["target_units"], r["target_sales"], "ST-20251105-V2"] for r in SLOTS]
write_table(ws, 1, headers, rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT}, widths=[10, 15, 10, 16, 16, 16, 18, 18],
            title="旗舰店2025-11-08分时段经营目标")
ws2 = wb.create_sheet("目标设定依据")
write_table(ws2, 1, ["项目", "记录值", "备注"],
            [["目标版本", "ST-20251105-V2", "区域运营2025-11-05审批"],
             ["普通周六参照日", "2025-11-01", "仅用于目标设定参照"],
             ["参照日净销售额(元)", D("318000.00"), "旗舰店POS日结"],
             ["大促日目标净销售额(元)", D("360000.00"), "目标版本锁定值"],
             ["目标提升幅度(%)", D("13.207547"), "大促目标相对参照日的计划提升"],
             ["目标分解方法", "按公司大促客流曲线分解到6个两小时时段", "不使用天气事后信息调整目标"]],
            fmts={2: NUM2_FMT}, widths=[26, 40, 42], title="目标设定依据")
ws2["B8"].number_format = NUM6_FMT
ws3 = wb.create_sheet("排班计划与实绩")
write_table(ws3, 1, ["时段编号", "时段", "计划销售顾问工时", "实际销售顾问工时", "计划收银工时", "实际收银工时", "计划店值班工时", "实际店值班工时"],
            STAFFING, fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[10, 15, 17, 17, 15, 15, 17, 17], title="排班计划与打卡实绩",
            notes=["工时按员工打卡系统汇总到时段；12:10-13:30店长参加总部临时会议，2名销售顾问按盘点任务调离卖场。"])
ws4 = wb.create_sheet("复盘口径规则")
write_table(ws4, 1, ["规则编号", "口径项", "规则内容"],
            [["CAL-01", "时间基准", "经营日为2025-11-08，营业窗口10:00-22:00；上午=10:00-14:00，下午=14:00-18:00，晚间=18:00-22:00。"],
             ["CAL-02", "统计分母", "转化率=交易单数/进店客流；客单价=净销售额/交易单数；原始连带率=销售件数/交易单数；调整连带率=(销售件数-捆绑增量件数)/交易单数。"],
             ["CAL-03", "金额与比例", "金额用ROUND_HALF_UP保留2位；比例用ROUND_HALF_UP保留6位小数；时段聚合先汇总原始分子分母再计算比例。"],
             ["CAL-04", "目标差异", "净销售差异=实际净销售额-目标净销售额；晚间回补覆盖率=晚间正差异/(上午与下午负差异绝对值之和)。"],
             ["CAL-05", "证据强度", "强=跨店一致且有直接时间重合且无明显反证；中强=直接时间重合且机制明确但存在混杂；中=时间重合但跨店不一致或混杂较多；弱=间接证据或反证较强。"],
             ["CAL-06", "归因边界", "多假设并存时必须列支持证据、限制或反证、证据强度和不可确认边界；不得用单一因素覆盖全部差异。"],
             ["CAL-07", "可比性", "同日参照店为大促主基准；2025-11-01普通周六只作方向性辅助，不得直接等同大促日应达水平。"],
             ["CAL-08", "状态词汇", "经营结论只能使用达成、未达成、结构性分化三类；结构性分化表示全天或时段之间方向不一致，需要分解说明。"],
             ["CAL-09", "复核容差", "金额差异容差±0.01元；百分比数值容差±0.000001个百分点；连带率等比率容差±0.000001；客流、交易和件数为整数并必须闭合。"]],
            widths=[10, 16, 110], title="门店日经营复盘口径规则")
save_input_workbook(wb, "附件02_目标分解与排班计划.xlsx")

# 附件03 促销执行与库存缺货记录
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "促销计划与执行"
write_table(ws, 1, ["活动编号", "活动名称", "机制", "计划窗口", "POS自动生效窗口", "人工补录窗口", "自动触发订单(单)", "人工补录订单(单)", "赠品库存(件)", "赠品核销(件)"],
            [["P-BUNDLE-01", "纸尿裤+湿巾组合满减", "组合订单满299元减40元", "10:00-22:00", "11:20-22:00", "10:00-11:20", 296, 18, "不适用", "不适用"],
             ["P-GIFT-02", "晚间会员加赠", "会员订单满199元赠试用装", "18:00-22:00", "18:00-22:00", "无", "不适用", "不适用", 420, 391],
             ["P-CRM-03", "会员晚间触达", "17:30向3公里内会员推送到店权益", "17:30", "17:30", "无", "不适用", "不适用", "不适用", "不适用"]],
            widths=[14, 22, 34, 16, 20, 18, 18, 18, 14, 14], title="促销活动计划与POS执行记录",
            notes=["P-BUNDLE-01参数包原计划10:00生效，门店POS日志首次自动触发时间为11:20；10:00-11:20期间由收银员人工补录。"])
ws2 = wb.create_sheet("POS分时段触发")
write_table(ws2, 1, ["时段编号", "时段", "POS自动触发捆绑订单(单)", "人工补录捆绑订单(单)", "捆绑订单合计(单)", "捆绑增量件数(件)", "促销扣减(元)"],
            [[r["slot"], r["time"], r["auto_orders"], r["manual_orders"], r["bundle_orders"], r["bundle_extra"], r["discount"]] for r in SLOTS],
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT}, widths=[10, 15, 23, 20, 18, 18, 15],
            title="组合满减POS分时段触发记录",
            notes=["促销扣减列为该时段全部即时促销扣减（含组合满减以外的券类权益），不等同于组合满减单机制扣减；本附件不拆分券种。"])
ws3 = wb.create_sheet("库存事件流水")
write_table(ws3, 1, ["事件编号", "SKU", "品类", "事件类型", "开始时间", "结束时间", "开始时货架库存(件)", "开始时后仓库存(件)", "补货上架时间", "补货上架数量(件)"],
            [["INV-01", "SKU-DP-NB2", "纸尿裤NB2", "零库存区间", "2025-11-08 15:42", "2025-11-08 18:05", 0, 0, "2025-11-08 18:08", 36],
             ["INV-02", "SKU-WP-80", "湿巾80抽", "零库存区间", "2025-11-08 10:35", "2025-11-08 12:10", 0, 0, "2025-11-08 12:14", 48],
             ["INV-03", "SKU-MILK-2", "婴幼儿奶粉2段", "低库存区间", "2025-11-08 14:10", "2025-11-08 17:20", 8, 4, "2025-11-08 17:35", 24]],
            widths=[10, 16, 18, 14, 20, 20, 20, 20, 20, 18], title="关键SKU库存事件流水",
            notes=["库存事件来自货架巡检与WMS时间戳；低库存阈值为货架库存低于12件。表中不估算销售损失。"])
ws4 = wb.create_sheet("库存基数")
write_table(ws4, 1, ["SKU", "品类", "开店库存(件)", "日计划销量(件)", "安全库存阈值(件)", "补货责任角色"],
            [["SKU-DP-NB2", "纸尿裤NB2", 74, 82, 18, "库存专员"],
             ["SKU-WP-80", "湿巾80抽", 96, 105, 24, "库存专员"],
             ["SKU-MILK-2", "婴幼儿奶粉2段", 31, 26, 12, "库存专员"]],
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT}, widths=[16, 18, 15, 15, 17, 16], title="关键SKU库存基数")
save_input_workbook(wb, "附件03_促销执行与库存缺货记录.xlsx")

# 附件04 参照店同日关键指标
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "参照店日汇总"
headers = ["门店", "城市", "目标客流", "实际客流", "目标交易", "实际交易", "目标件数", "实际件数", "目标净销售额(元)", "实际净销售额(元)",
           "促销扣减(元)", "捆绑订单(单)", "捆绑增量件数(件)", "关键SKU零库存分钟", "POS自动规则延迟分钟"]
rows = []
for key, v in REFS.items():
    rows.append([v["store"], v["city"], v["target_traffic"], v["actual_traffic"], v["target_trans"], v["actual_trans"], v["target_units"], v["actual_units"],
                 v["target_sales"], v["actual_sales"], v["discount"], v["bundle_orders"], v["bundle_extra"], v["zero_stock_minutes"], v["pos_delay_minutes"]])
write_table(ws, 1, headers, rows,
            fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT},
            widths=[20, 8, 11, 11, 11, 11, 11, 11, 17, 17, 15, 14, 17, 18, 20], title="3家参照店2025-11-08同日关键指标",
            notes=["三家参照店当日均执行公司统一双11档期机制；天气、商圈和竞品差异见附件05。",
                   "关键SKU零库存分钟为门店重点清单内各SKU零库存分钟合计（SKU-分钟）。"])
ws2 = wb.create_sheet("参照店时段销售")
rows = []
for store_key, segmap in REF_SEGMENTS.items():
    for seg in SEGMENTS:
        v = segmap[seg]
        rows.append([REFS[store_key]["store"], seg, v["target_sales"], v["actual_sales"], v["target_traffic"], v["actual_traffic"], v["target_trans"], v["actual_trans"]])
write_table(ws2, 1, ["门店", "大时段", "目标净销售额(元)", "实际净销售额(元)", "目标客流", "实际客流", "目标交易", "实际交易"], rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT}, widths=[20, 10, 18, 18, 11, 11, 11, 11],
            title="参照店三段时段目标与实际")
ws3 = wb.create_sheet("普通周六基准")
rows = []
for key, v in BASELINE.items():
    rows.append([key, v["store"], "2025-11-01", v["traffic"], v["trans"], v["units"], v["sales"], v["discount"], v["bundle_orders"], v["bundle_extra"]])
write_table(ws3, 1, ["对象", "门店", "日期", "进店客流", "交易单数", "销售件数", "净销售额(元)", "促销扣减(元)", "捆绑订单(单)", "捆绑增量件数(件)"], rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT}, widths=[12, 20, 14, 12, 12, 12, 17, 15, 14, 18],
            title="2025-11-01普通周六基准（仅作方向性辅助）")
save_input_workbook(wb, "附件04_参照店同日关键指标.xlsx")

# 附件05 天气商圈与竞品活动记录
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "旗舰店分时环境"
write_table(ws, 1, ["时段编号", "时段", "天气", "降水量(mm)", "气温(℃)", "商圈客流指数", "商场活动记录", "竞品与线上活动记录"], ENV_SLOTS,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT}, widths=[10, 15, 18, 13, 10, 14, 26, 48],
            title="上海旗舰2025-11-08分时外部环境记录",
            notes=["商圈客流指数以该商场普通周六同时段客流为100；指数来自商场客流系统，不含门店转化信息。"])
ws2 = wb.create_sheet("四店环境摘要")
write_table(ws2, 1, ["门店", "城市", "天气摘要", "上午商圈客流指数", "下午商圈客流指数", "晚间商圈客流指数", "竞品活动记录", "商场活动记录"], ENV_SUMMARY,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT}, widths=[22, 8, 30, 17, 17, 17, 52, 30], title="四店同日外部环境摘要")
ws3 = wb.create_sheet("活动事件日志")
write_table(ws3, 1, ["时间窗口", "范围", "事件类型", "原始记录"], EVENT_LOG,
            widths=[24, 22, 24, 72], title="外部活动事件日志")
save_input_workbook(wb, "附件05_天气商圈与竞品活动记录.xlsx")

# ============================================================
# 五、生成 GT 交付物：8表、真实公式、OOXML缓存
# ============================================================
wb = openpyxl.Workbook()
ws_overview = wb.active
ws_overview.title = "复盘总览"
ws_method = wb.create_sheet("口径与假设")
ws_time = wb.create_sheet("分时复核")
ws_var = wb.create_sheet("目标差异分解")
ws_ref = wb.create_sheet("参照店对比")
ws_attach = wb.create_sheet("连带率拆解")
ws_attrib = wb.create_sheet("归因证据链")
ws_action = wb.create_sheet("行动建议与复核")

# ---------- 分时复核 ----------
time_headers = ["时段编号", "时段", "大时段", "目标客流", "实际客流", "目标交易", "实际交易", "目标件数", "实际件数",
                "目标净销售额(元)", "实际净销售额(元)", "捆绑订单数", "捆绑增量件数", "促销扣减(元)", "净销售差异(元)",
                "客流达成率(%)", "目标转化率(%)", "实际转化率(%)", "转化率差异(pp)", "目标连带率", "实际连带率", "调整连带率",
                "实际客单价(元)", "捆绑订单率(%)", "折让强度(%)"]
time_rows = []
for i, r in enumerate(SLOTS, 4):
    row = [r["slot"], r["time"], r["segment"], r["target_traffic"], r["actual_traffic"], r["target_trans"], r["actual_trans"],
           r["target_units"], r["actual_units"], r["target_sales"], r["actual_sales"], r["bundle_orders"], r["bundle_extra"], r["discount"]]
    row += [
        fx(f"=ROUND(K{i}-J{i},2)", q2(r["actual_sales"] - r["target_sales"])),
        fx(f"=ROUND(E{i}/D{i}*100,6)", pct6(r["actual_traffic"], r["target_traffic"])),
        fx(f"=ROUND(F{i}/D{i}*100,6)", pct6(r["target_trans"], r["target_traffic"])),
        fx(f"=ROUND(G{i}/E{i}*100,6)", pct6(r["actual_trans"], r["actual_traffic"])),
        fx(f"=ROUND(G{i}/E{i}*100-F{i}/D{i}*100,6)", q6(D(r["actual_trans"]) / D(r["actual_traffic"]) * D(100) - D(r["target_trans"]) / D(r["target_traffic"]) * D(100))),
        fx(f"=ROUND(H{i}/F{i},6)", ratio6(r["target_units"], r["target_trans"])),
        fx(f"=ROUND(I{i}/G{i},6)", ratio6(r["actual_units"], r["actual_trans"])),
        fx(f"=ROUND((I{i}-M{i})/G{i},6)", ratio6(r["actual_units"] - r["bundle_extra"], r["actual_trans"])),
        fx(f"=ROUND(K{i}/G{i},2)", q2(D(r["actual_sales"]) / D(r["actual_trans"]))),
        fx(f"=ROUND(L{i}/G{i}*100,6)", pct6(r["bundle_orders"], r["actual_trans"])),
        fx(f"=ROUND(N{i}/(K{i}+N{i})*100,6)", pct6(r["discount"], r["actual_sales"] + r["discount"])),
    ]
    time_rows.append(row)
# 合计行（第10行）
total_row = ["合计", "10:00-22:00", "全天"]
for col_idx, key in [(4, "target_traffic"), (5, "actual_traffic"), (6, "target_trans"), (7, "actual_trans"),
                     (8, "target_units"), (9, "actual_units"), (10, "target_sales"), (11, "actual_sales"),
                     (12, "bundle_orders"), (13, "bundle_extra"), (14, "discount")]:
    col = get_column_letter(col_idx)
    total_row.append(fx(f"=SUM({col}4:{col}9)", TOTAL[key]))
total_row += [
    fx("=ROUND(K10-J10,2)", CORE["sales_variance"]),
    fx("=ROUND(E10/D10*100,6)", CORE["traffic_achv_pct"]),
    fx("=ROUND(F10/D10*100,6)", CORE["target_conv_pct"]),
    fx("=ROUND(G10/E10*100,6)", CORE["actual_conv_pct"]),
    fx("=ROUND(G10/E10*100-F10/D10*100,6)", CORE["conv_gap_pp"]),
    fx("=ROUND(H10/F10,6)", CORE["target_attach"]),
    fx("=ROUND(I10/G10,6)", CORE["actual_attach"]),
    fx("=ROUND((I10-M10)/G10,6)", CORE["adjusted_attach"]),
    fx("=ROUND(K10/G10,2)", CORE["actual_aov"]),
    fx("=ROUND(L10/G10*100,6)", CORE["bundle_penetration_pct"]),
    fx("=ROUND(N10/(K10+N10)*100,6)", CORE["discount_intensity_pct"]),
]
time_rows.append(total_row)
write_table(ws_time, 1, time_headers, time_rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
                  12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: NUM6_FMT, 17: NUM6_FMT, 18: NUM6_FMT,
                  19: NUM6_FMT, 20: NUM6_FMT, 21: NUM6_FMT, 22: NUM6_FMT, 23: NUM2_FMT, 24: NUM6_FMT, 25: NUM6_FMT},
            widths=[9, 14, 9, 11, 11, 11, 11, 11, 11, 17, 17, 12, 14, 14, 16, 14, 14, 14, 14, 12, 12, 12, 15, 14, 12],
            title="分时复核：目标与实际原始数及派生指标", bold_last=True,
            notes=["所有派生指标先汇总原始分子分母再计算；比例为百分比数值并保留6位小数。"])

# ---------- 参照店对比 ----------
ref_headers = ["门店", "目标净销售额(元)", "实际净销售额(元)", "目标客流", "实际客流", "目标交易", "实际交易", "目标件数", "实际件数",
               "捆绑订单", "捆绑增量件数", "促销扣减(元)", "零库存分钟", "POS延迟分钟", "净销售差异(元)", "销售达成率(%)",
               "客流达成率(%)", "交易达成率(%)", "目标转化率(%)", "实际转化率(%)", "转化率差异(pp)", "原始连带率", "调整连带率",
               "客单价提升率(%)", "折让强度(%)", "捆绑订单率(%)"]
ref_input_rows = [
    [FLAGSHIP, TOTAL["target_sales"], TOTAL["actual_sales"], TOTAL["target_traffic"], TOTAL["actual_traffic"], TOTAL["target_trans"], TOTAL["actual_trans"],
     TOTAL["target_units"], TOTAL["actual_units"], TOTAL["bundle_orders"], TOTAL["bundle_extra"], TOTAL["discount"], 238, 80],
]
for v in REFS.values():
    ref_input_rows.append([v["store"], v["target_sales"], v["actual_sales"], v["target_traffic"], v["actual_traffic"], v["target_trans"], v["actual_trans"],
                           v["target_units"], v["actual_units"], v["bundle_orders"], v["bundle_extra"], v["discount"], v["zero_stock_minutes"], v["pos_delay_minutes"]])
ref_rows = []
for idx, raw in enumerate(ref_input_rows, 4):
    store, ts, asales, tf, af, tt, at, tu, au, bo, be, disc, stockmin, posdelay = raw
    ref_rows.append(raw + [
        fx(f"=ROUND(C{idx}-B{idx},2)", q2(asales - ts)),
        fx(f"=ROUND(C{idx}/B{idx}*100,6)", pct6(asales, ts)),
        fx(f"=ROUND(E{idx}/D{idx}*100,6)", pct6(af, tf)),
        fx(f"=ROUND(G{idx}/F{idx}*100,6)", pct6(at, tt)),
        fx(f"=ROUND(F{idx}/D{idx}*100,6)", pct6(tt, tf)),
        fx(f"=ROUND(G{idx}/E{idx}*100,6)", pct6(at, af)),
        fx(f"=ROUND(G{idx}/E{idx}*100-F{idx}/D{idx}*100,6)", q6(D(at) / D(af) * D(100) - D(tt) / D(tf) * D(100))),
        fx(f"=ROUND(I{idx}/G{idx},6)", ratio6(au, at)),
        fx(f"=ROUND((I{idx}-K{idx})/G{idx},6)", ratio6(au - be, at)),
        fx(f"=ROUND((C{idx}/G{idx})/(B{idx}/F{idx})*100-100,6)", q6((D(asales) / D(at)) / (D(ts) / D(tt)) * D(100) - D(100))),
        fx(f"=ROUND(L{idx}/(C{idx}+L{idx})*100,6)", pct6(disc, asales + disc)),
        fx(f"=ROUND(J{idx}/G{idx}*100,6)", pct6(bo, at)),
    ])
write_table(ws_ref, 1, ref_headers, ref_rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
                  10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: INT_FMT, 14: INT_FMT, 15: NUM2_FMT, 16: NUM6_FMT,
                  17: NUM6_FMT, 18: NUM6_FMT, 19: NUM6_FMT, 20: NUM6_FMT, 21: NUM6_FMT, 22: NUM6_FMT, 23: NUM6_FMT,
                  24: NUM6_FMT, 25: NUM6_FMT, 26: NUM6_FMT},
            widths=[21, 17, 17, 10, 10, 10, 10, 10, 10, 11, 14, 14, 12, 12, 16, 14, 14, 14, 14, 14, 14, 12, 12, 16, 12, 14],
            title="旗舰店与3家参照店同日经营对比")
ref_sales_achv = [pct6(REFS[k]["actual_sales"], REFS[k]["target_sales"]) for k in ["杭州湖滨", "成都太古里", "上海浦东"]]
ref_mean = q6(sum(ref_sales_achv, D("0")) / D(3))
ref_median = D("98.500000")
put(ws_ref, 9, 1, "参照店均值-销售达成率(%)", bold=True)
put(ws_ref, 9, 2, fx("=ROUND(AVERAGE(P5:P7),6)", ref_mean), fmt=NUM6_FMT, bold=True)
put(ws_ref, 10, 1, "参照店中位数-销售达成率(%)", bold=True)
put(ws_ref, 10, 2, fx("=ROUND(MEDIAN(P5:P7),6)", ref_median), fmt=NUM6_FMT, bold=True)
put(ws_ref, 11, 1, "旗舰店达成率-参照均值(pp)", bold=True)
put(ws_ref, 11, 2, fx("=ROUND(P4-B9,6)", q6(CORE["sales_achv_pct"] - ref_mean)), fmt=NUM6_FMT, bold=True)
put(ws_ref, 13, 1, "对比提示：旗舰店折让强度10.039914%为四店最高，但捆绑订单率29.566855%为四店最低；POS自动规则延迟80分钟仅旗舰店发生，纸尿裤/湿巾分别零库存143/95分钟，参照店关键SKU零库存最高35分钟。", bold=True)

# 参照店时段表（含旗舰店）
seg_compare_rows = []
flag_seg_rows = []
for seg in SEGMENTS:
    st = SEGMENT_STATS[seg]
    flag_seg_rows.append((FLAGSHIP, seg, st))
for store_key, segmap in REF_SEGMENTS.items():
    for seg in SEGMENTS:
        v = dict(segmap[seg])
        v["store"] = REFS[store_key]["store"]
        flag_seg_rows.append((v["store"], seg, v))
for rowno, (store, seg, v) in enumerate(flag_seg_rows, 18):
    target_sales = v["target_sales"]
    actual_sales = v["actual_sales"]
    tf, af = v["target_traffic"], v["actual_traffic"]
    tt, at = v["target_trans"], v["actual_trans"]
    seg_compare_rows.append([store, seg, target_sales, actual_sales,
                             fx(f"=ROUND(D{rowno}-C{rowno},2)", q2(actual_sales - target_sales)),
                             fx(f"=ROUND(D{rowno}/C{rowno}*100,6)", pct6(actual_sales, target_sales)),
                             tf, af, fx(f"=ROUND(H{rowno}/G{rowno}*100,6)", pct6(af, tf)),
                             tt, at, fx(f"=ROUND(J{rowno}/G{rowno}*100,6)", pct6(tt, tf)),
                             fx(f"=ROUND(K{rowno}/H{rowno}*100,6)", pct6(at, af))])
write_table(ws_ref, 15, ["门店", "大时段", "目标净销售额(元)", "实际净销售额(元)", "净销售差异(元)", "销售达成率(%)", "目标客流", "实际客流", "客流达成率(%)", "目标交易", "实际交易", "目标转化率(%)", "实际转化率(%)"],
            seg_compare_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM6_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM6_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM6_FMT, 13: NUM6_FMT},
            widths=[21, 10, 18, 18, 17, 14, 11, 11, 14, 11, 11, 14, 14], title="四店三段时段销售与流量对照")

# ---------- 目标差异分解 ----------
var_headers = ["大时段", "目标净销售额(元)", "实际净销售额(元)", "净销售差异(元)", "销售达成率(%)", "目标客流", "实际客流", "客流达成率(%)",
               "目标交易", "实际交易", "交易达成率(%)", "目标转化率(%)", "实际转化率(%)", "转化率差异(pp)", "目标件数", "实际件数", "捆绑增量件数", "原始连带率", "调整连带率"]
var_rows = []
range_map = {"上午": (4, 5), "下午": (6, 7), "晚间": (8, 9), "全天": (4, 9)}
for rowno, seg in enumerate(["上午", "下午", "晚间", "全天"], 4):
    a, b = range_map[seg]
    st = SEGMENT_STATS[seg] if seg != "全天" else {
        "target_sales": TOTAL["target_sales"], "actual_sales": TOTAL["actual_sales"], "sales_variance": CORE["sales_variance"], "sales_achv_pct": CORE["sales_achv_pct"],
        "target_traffic": TOTAL["target_traffic"], "actual_traffic": TOTAL["actual_traffic"], "traffic_achv_pct": CORE["traffic_achv_pct"],
        "target_trans": TOTAL["target_trans"], "actual_trans": TOTAL["actual_trans"], "trans_achv_pct": CORE["trans_achv_pct"],
        "target_conv_pct": CORE["target_conv_pct"], "actual_conv_pct": CORE["actual_conv_pct"], "conv_gap_pp": CORE["conv_gap_pp"],
        "target_units": TOTAL["target_units"], "actual_units": TOTAL["actual_units"], "bundle_extra": TOTAL["bundle_extra"],
        "raw_attach": CORE["actual_attach"], "adjusted_attach": CORE["adjusted_attach"],
    }
    def srange(col):
        return f"'分时复核'!{col}{a}:{col}{b}"
    var_rows.append([seg,
        fx(f"=SUM({srange('J')})", st["target_sales"]), fx(f"=SUM({srange('K')})", st["actual_sales"]),
        fx(f"=ROUND(C{rowno}-B{rowno},2)", st["sales_variance"]), fx(f"=ROUND(C{rowno}/B{rowno}*100,6)", st["sales_achv_pct"]),
        fx(f"=SUM({srange('D')})", st["target_traffic"]), fx(f"=SUM({srange('E')})", st["actual_traffic"]), fx(f"=ROUND(G{rowno}/F{rowno}*100,6)", st["traffic_achv_pct"]),
        fx(f"=SUM({srange('F')})", st["target_trans"]), fx(f"=SUM({srange('G')})", st["actual_trans"]), fx(f"=ROUND(J{rowno}/I{rowno}*100,6)", st["trans_achv_pct"]),
        fx(f"=ROUND(I{rowno}/F{rowno}*100,6)", st["target_conv_pct"]), fx(f"=ROUND(J{rowno}/G{rowno}*100,6)", st["actual_conv_pct"]),
        fx(f"=ROUND(J{rowno}/G{rowno}*100-I{rowno}/F{rowno}*100,6)", st["conv_gap_pp"]),
        fx(f"=SUM({srange('H')})", st["target_units"]), fx(f"=SUM({srange('I')})", st["actual_units"]), fx(f"=SUM({srange('M')})", st["bundle_extra"]),
        fx(f"=ROUND(P{rowno}/J{rowno},6)", st["raw_attach"]), fx(f"=ROUND((P{rowno}-Q{rowno})/J{rowno},6)", st["adjusted_attach"]),
    ])
write_table(ws_var, 1, var_headers, var_rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM6_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM6_FMT, 9: INT_FMT, 10: INT_FMT,
                  11: NUM6_FMT, 12: NUM6_FMT, 13: NUM6_FMT, 14: NUM6_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: NUM6_FMT, 19: NUM6_FMT},
            widths=[10, 17, 17, 17, 14, 11, 11, 14, 11, 11, 14, 14, 14, 14, 11, 11, 14, 12, 12],
            title="目标差异三段分解", bold_last=True)

# 量价分解表
put(ws_var, 10, 1, "量价与客流/转化分解（采用目标转化率为客流效应权重、实际客流为转化效应权重）", bold=True)
put(ws_var, 12, 1, "分解项", bold=True, fill=HDR_FILL)
put(ws_var, 12, 2, "数值", bold=True, fill=HDR_FILL)
put(ws_var, 12, 3, "校验/说明", bold=True, fill=HDR_FILL)
decomp_rows = [
    ("交易单数效应(元)", fx("=ROUND((J7-I7)*(B7/I7),2)", TRANS_EFFECT), NUM2_FMT, "实际交易单数按目标客单价估值"),
    ("客单价效应(元)", fx("=ROUND(J7*((C7/J7)-(B7/I7)),2)", AOV_EFFECT), NUM2_FMT, "实际交易单数乘以实际客单价与目标客单价之差"),
    ("量价分解闭合差(元)", fx("=ROUND(B13+B14-D7,2)", q2(TRANS_EFFECT + AOV_EFFECT - CORE["sales_variance"])), NUM2_FMT, "应为0.00"),
    ("交易单数差异(单)", fx("=ROUND(J7-I7,2)", q2(TOTAL["actual_trans"] - TOTAL["target_trans"])), NUM2_FMT, "实际-目标"),
    ("客流效应(单)", fx("=ROUND((G7-F7)*(I7/F7),2)", TRAFFIC_EFFECT_ORDERS), NUM2_FMT, "客流变化按目标转化率折算"),
    ("转化率效应(单)", fx("=ROUND(G7*((J7/G7)-(I7/F7)),2)", CONV_EFFECT_ORDERS), NUM2_FMT, "转化率变化按实际客流折算"),
    ("客流/转化分解闭合差(单)", fx("=ROUND(B17+B18-B16,2)", q2(TRAFFIC_EFFECT_ORDERS + CONV_EFFECT_ORDERS - q2(TOTAL["actual_trans"] - TOTAL["target_trans"]))), NUM2_FMT, "应为0.00；该分解有顺序敏感性"),
]
for rno, (label, val, fmt, note) in enumerate(decomp_rows, 13):
    put(ws_var, rno, 1, label)
    put(ws_var, rno, 2, val, fmt=fmt)
    put(ws_var, rno, 3, note)
put(ws_var, 20, 1, "节奏提示：晚间客流/交易达成率107.847534%/105.813953%，但转化率仍低于目标0.363592pp；晚间回补主要由客流放大带动，而非转化率超过目标。", bold=True)

# 晚间回补表
put(ws_var, 22, 1, "晚间回补覆盖率", bold=True)
put(ws_var, 24, 1, "指标", bold=True, fill=HDR_FILL)
put(ws_var, 24, 2, "数值", bold=True, fill=HDR_FILL)
put(ws_var, 24, 3, "说明", bold=True, fill=HDR_FILL)
recovery_rows = [
    ("上午+下午缺口(元)", fx("=ROUND(-(D4+D5),2)", PRE_EVENING_GAP), NUM2_FMT, "负差异绝对值合计"),
    ("晚间回补金额(元)", fx("=ROUND(D6,2)", EVENING_RECOVERY), NUM2_FMT, "晚间正差异"),
    ("回补覆盖率(%)", fx("=ROUND(D6/(-(D4+D5))*100,6)", RECOVERY_PCT), NUM6_FMT, "晚间回补金额/上午+下午缺口"),
    ("全天剩余缺口(元)", fx("=ROUND(-D7,2)", -CORE["sales_variance"]), NUM2_FMT, "全天净销售差异的缺口绝对值"),
]
for rno, (label, val, fmt, note) in enumerate(recovery_rows, 25):
    put(ws_var, rno, 1, label)
    put(ws_var, rno, 2, val, fmt=fmt)
    put(ws_var, rno, 3, note)
autowidth(ws_var, [28, 18, 58])

# ---------- 连带率拆解 ----------
attach_rows = []
for idx, r in enumerate(SLOTS, 4):
    time_row = idx
    attach_rows.append([r["slot"] + " " + r["time"],
        fx(f"='分时复核'!U{time_row}", ratio6(r["actual_units"], r["actual_trans"])),
        fx(f"='分时复核'!X{time_row}", pct6(r["bundle_orders"], r["actual_trans"])),
        fx(f"='分时复核'!M{time_row}", r["bundle_extra"]),
        fx(f"='分时复核'!V{time_row}", ratio6(r["actual_units"] - r["bundle_extra"], r["actual_trans"])),
        fx(f"=ROUND(D{idx}/'分时复核'!L{time_row},6)", ratio6(r["bundle_extra"], r["bundle_orders"])),
        "原始值与调整值分离呈现",
    ])
attach_rows.append(["全天合计",
    fx("='分时复核'!U10", CORE["actual_attach"]), fx("='分时复核'!X10", CORE["bundle_penetration_pct"]),
    fx("='分时复核'!M10", TOTAL["bundle_extra"]), fx("='分时复核'!V10", CORE["adjusted_attach"]),
    fx("=ROUND(D10/'分时复核'!L10,6)", ratio6(TOTAL["bundle_extra"], TOTAL["bundle_orders"])), "捆绑增量对表面连带率有机械抬升"])
write_table(ws_attach, 1, ["时段", "原始连带率", "捆绑订单率(%)", "捆绑增量件数", "调整连带率", "每捆绑订单增量件数", "诊断说明"], attach_rows,
            fmts={2: NUM6_FMT, 3: NUM6_FMT, 4: INT_FMT, 5: NUM6_FMT, 6: NUM6_FMT}, widths=[20, 13, 15, 15, 13, 20, 44],
            title="连带率与捆绑增量分时段拆解", bold_last=True,
            notes=["调整连带率=(销售件数-捆绑增量件数)/交易单数；它是诊断指标，不是严格反事实。"])

base_rows = []
store_order = ["旗舰店", "杭州湖滨", "成都太古里", "上海浦东"]
for idx, key in enumerate(store_order, 17):
    b = BASELINE[key]
    ref_row = 4 + store_order.index(key)
    base_rows.append([key,
        fx(f"='参照店对比'!V{ref_row}", [CORE["actual_attach"], ratio6(REFS["杭州湖滨"]["actual_units"], REFS["杭州湖滨"]["actual_trans"]), ratio6(REFS["成都太古里"]["actual_units"], REFS["成都太古里"]["actual_trans"]), ratio6(REFS["上海浦东"]["actual_units"], REFS["上海浦东"]["actual_trans"])][store_order.index(key)]),
        fx(f"='参照店对比'!W{ref_row}", [CORE["adjusted_attach"], ratio6(REFS["杭州湖滨"]["actual_units"] - REFS["杭州湖滨"]["bundle_extra"], REFS["杭州湖滨"]["actual_trans"]), ratio6(REFS["成都太古里"]["actual_units"] - REFS["成都太古里"]["bundle_extra"], REFS["成都太古里"]["actual_trans"]), ratio6(REFS["上海浦东"]["actual_units"] - REFS["上海浦东"]["bundle_extra"], REFS["上海浦东"]["actual_trans"])][store_order.index(key)]),
        b["units"], b["trans"], b["bundle_extra"],
        fx(f"=ROUND(D{idx}/E{idx},6)", ratio6(b["units"], b["trans"])),
        fx(f"=ROUND((D{idx}-F{idx})/E{idx},6)", ratio6(b["units"] - b["bundle_extra"], b["trans"])),
        fx(f"=ROUND(C{idx}-H{idx},6)", None),
        "普通周六仅作方向性辅助",
    ])
# 修正第9列缓存（依赖前面刚算出的调整连带率）
for row, key in zip(base_rows, store_order):
    b = BASELINE[key]
    base_adj = ratio6(b["units"] - b["bundle_extra"], b["trans"])
    promo_adj = CORE["adjusted_attach"] if key == "旗舰店" else ratio6(REFS[key]["actual_units"] - REFS[key]["bundle_extra"], REFS[key]["actual_trans"])
    row[8] = fx(row[8][0], q6(promo_adj - base_adj))
write_table(ws_attach, 14, ["对象", "大促原始连带率", "大促调整连带率", "普通周六件数", "普通周六交易", "普通周六捆绑增量", "普通周六原始连带率", "普通周六调整连带率", "大促-普通周六调整连带率", "可比性边界"],
            base_rows, fmts={2: NUM6_FMT, 3: NUM6_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM6_FMT, 8: NUM6_FMT, 9: NUM6_FMT},
            widths=[14, 16, 16, 15, 15, 18, 18, 18, 16, 36], title="大促日与普通周六辅助基准的连带对比")

# ---------- 口径与假设 ----------
method_rows = [
    ["时间基准", "经营日为2025-11-08 10:00-22:00；上午=10:00-14:00，下午=14:00-18:00，晚间=18:00-22:00。", "时段聚合先汇总原始分子分母再计算。"],
    ["净销售额", "POS销售扣除即时促销扣减后的金额，不含事后退货。", "退货高峰未落地，后续需单独回冲。"],
    ["促销扣减", "时段促销扣减为全部即时促销扣减，含组合满减以外的券类权益；附件不拆分券种。", "不能用折让强度单独推断组合满减效果。"],
    ["转化率", "交易单数/进店客流。", "客流为入口计数器去重入店人数。"],
    ["客单价", "净销售额/交易单数。", "金额保留2位。"],
    ["原始连带率", "销售件数/交易单数。", "受捆绑机制影响，不能单独解释为自然连带能力。"],
    ["调整连带率", "(销售件数-捆绑增量件数)/交易单数。", "诊断指标，不是严格反事实。"],
    ["精度", "金额ROUND_HALF_UP保留2位；比例ROUND_HALF_UP保留6位小数。", "报告百分比以百分比点数值呈现。"],
    ["复核容差", "金额差异容差±0.01元；百分比数值容差±0.000001个百分点；连带率等比率容差±0.000001；客流、交易和件数为整数并必须闭合。", "用于机器回读与人工复核，不放宽方向判断。"],
    ["证据强度词汇", "强/中强/中/弱；按跨店一致性、直接时间重合、机制明确性和反证强度排序。", "每个假设必须列支持证据和限制或反证。"],
    ["经营结论词汇", "达成/未达成/结构性分化；本题全天结论为结构性分化。", "结构性分化表示全天或时段方向不一致。"],
    ["可比性假设", "同日参照店为大促主基准；2025-11-01普通周六仅作方向性辅助。", "不把普通周六直接等同大促日应达水平。"],
    ["因果边界", "天气、竞品、缺货、POS延迟、排班和商圈活动存在混杂。", "无对照实验时不宣称精确因果增量。"],
]
write_table(ws_method, 1, ["口径/假设项", "定义或假设", "应用边界"], method_rows,
            widths=[24, 82, 58], title="复盘口径、状态词汇与显式假设")

# ---------- 归因证据链 ----------
attrib_rows = [
    [1, "大促日共同节奏/线上同步分流", "四店均上午和下午低于目标、晚间显著回补；线上限时券第一波10:00-12:00与上午低压窗口重合，第二波20:00-22:00说明晚间线上竞争仍存。", "不能解释旗舰店调整连带率低于参照店；晚间回补还与商场活动/会员触达时间重合，不能证明线上分流是唯一来源。", "强", "可确认为共同背景因素；精确分流金额不可确认。", "把全天判断定位为结构性分化，而非门店单点失控。", "附件01/02/04/05"],
    [2, "关键SKU缺货与捆绑外连带不足", "纸尿裤NB2零库存15:42-18:05共143分钟、湿巾80抽零库存10:35-12:10共95分钟；参照店关键SKU零库存最高35分钟；下午调整连带率1.605114，全天1.700565低于参照店。", "缺货与客流结构、促销组合、商圈活动混杂；附件不提供替代购买明细，不能估算损失金额。", "中强", "可确认对连带质量和部分转化形成压制；损失金额不可确认。", "列为最可控的运营修正点。", "附件01/03/04/05"],
    [3, "商场活动与会员触达带动晚间回补", "商场亲子嘉年华17:30-21:00、17:30 CRM会员触达和18:00-22:00会员加赠均落在晚间窗口；晚间净销售差异+20100.00元、客流达成率107.847534%。", "四店晚间均有回补，且第二波线上券同时存在；没有对照门店或触达转化明细，无法拆分嘉年华、CRM和加赠各自增量。", "中", "可确认晚间线下需求被共同放大；旗舰店专享增量不可精确确认。", "把晚间回补作为共同背景与门店执行叠加结果，不倒推白天缺口已被完全修复。", "附件01/02/03/04/05"],
    [4, "天气放大上午客流缺口", "上海旗舰10:00-13:00有降雨；上午商圈客流指数82/88，上午门店客流达成率85.372340%。", "成都和上海浦东无雨也出现上午缺口；天气不能解释四店共同形态和晚间回补。", "中", "可确认为上海上午放大因素；全天净影响不可单独量化。", "次日复盘按天气修正客流时点，不作为唯一归因。", "附件01/02/04/05"],
    [5, "组合满减POS执行延迟", "计划10:00生效但POS首次自动触发为11:20，延迟80分钟；10:00-11:20人工补录18单。", "人工补录覆盖部分订单，且天气和上午客流结构同时变化；无法单独拆分销售影响。", "中", "可确认执行摩擦；促销销售损失不可确认。", "开业前增加POS规则验收。", "附件01/03/05"],
    [6, "午间排班偏差", "12:00-16:00销售顾问实际工时低于计划，S2为10小时对计划12小时、S3为10小时对计划12小时。", "缺少员工级成交与接待数据；同一时段还有缺货、竞品和线上分流因素。", "弱", "只能作为服务承压待验证假设。", "用时段转化和接待时长做后续验证。", "附件02/03/05"],
    [7, "竞品活动压制", "同楼层竞对A 10:00-14:00直播闪购，周边竞对B 14:00-18:00快闪。", "旗舰店晚间仍达成115.952381%；各城市竞品活动形式/时段与缺口幅度无稳定对应，反证较强。", "弱", "不能排除局部分流，但不能列为主因。", "保持监控，不把竞品当作免复盘内部执行的理由。", "附件04/05"],
]
write_table(ws_attrib, 1, ["排序", "归因假设", "支持证据", "限制或反证", "证据强度", "可确认边界", "管理含义", "证据来源"], attrib_rows,
            widths=[8, 28, 70, 60, 10, 46, 42, 20], title="多假设归因证据链排序")

# ---------- 行动建议与复核 ----------
action_rows = [
    ["ACT-01", "POS规则开业前验收", "值班店长+收银主管", "2025-11-09 09:30前", "组合满减3笔测试篮全部自动触发；人工补录订单数=0", "任一测试篮未触发即暂停活动上报区域运营"],
    ["ACT-02", "关键SKU零库存预警", "库存专员", "2025-11-09起每日10:00/14:00/17:00巡检", "SKU-DP-NB2与SKU-WP-80货架+后仓库存不低于安全阈值；零库存分钟数=0", "单日零库存分钟数>60分钟升级值班店长"],
    ["ACT-03", "15:00前补货截止机制", "库存专员+值班店长", "2025-11-09至2025-11-15", "15:00前完成晚高峰关键SKU补货上架；补货时间戳完整率100.000000%", "15:00后缺货未补即记入次日晨会"],
    ["ACT-04", "午间销售顾问排班保底", "店长", "2025-11-09起", "12:00-16:00销售顾问实际工时不低于计划工时；错峰用餐记录完整", "任一2小时时段低于计划2小时以上即调整次日排班"],
    ["ACT-05", "连带率双指标看板", "经营分析专员", "2025-11-09至2025-11-15", "同时展示原始连带率与调整连带率；调整连带率目标不低于1.750000（接近普通周六辅助基准1.751852）", "连续2天低于1.750000则复核捆绑结构和导购话术"],
    ["ACT-06", "晚间会员触达效果复核", "会员运营+店长", "2025-11-15复盘", "对比18:00-22:00客流、交易、调整连带率和参照店方向；不宣称精确因果增量", "若晚间回补消失且调整连带率低于参照店，升级区域复盘"],
]
write_table(ws_action, 1, ["编号", "行动", "责任角色", "执行窗口", "量化验证指标", "升级/退出条件"], action_rows,
            widths=[10, 28, 22, 26, 64, 52], title="行动建议与复核闭环")

# ---------- 复盘总览 ----------
write_table(ws_overview, 1, ["指标", "目标/基准", "实际/本店值", "差异", "补充指标", "解读"],
            [
                ["净销售额(元)", fx("='分时复核'!J10", TOTAL["target_sales"]), fx("='分时复核'!K10", TOTAL["actual_sales"]), fx("='分时复核'!O10", CORE["sales_variance"]), fx("=ROUND(C4/B4*100,6)", CORE["sales_achv_pct"]), "净销售指标未达成；全天经营形态为结构性分化"],
                ["进店客流(人)", fx("='分时复核'!D10", TOTAL["target_traffic"]), fx("='分时复核'!E10", TOTAL["actual_traffic"]), fx("=ROUND(C5-B5,0)", TOTAL["actual_traffic"] - TOTAL["target_traffic"]), fx("=ROUND(C5/B5*100,6)", CORE["traffic_achv_pct"]), "客流达成率97.054140%"],
                ["交易单数(单)", fx("='分时复核'!F10", TOTAL["target_trans"]), fx("='分时复核'!G10", TOTAL["actual_trans"]), fx("=ROUND(C6-B6,0)", TOTAL["actual_trans"] - TOTAL["target_trans"]), fx("=ROUND(C6/B6*100,6)", CORE["trans_achv_pct"]), "成交量不足是主要缺口"],
                ["转化率(%)", fx("='分时复核'!Q10", CORE["target_conv_pct"]), fx("='分时复核'!R10", CORE["actual_conv_pct"]), fx("='分时复核'!S10", CORE["conv_gap_pp"]), "实际-目标", "差异为百分点"],
                ["客单价(元)", fx("=ROUND(B4/B6,2)", CORE["target_aov"]), fx("='分时复核'!W10", CORE["actual_aov"]), fx("=ROUND(C8-B8,2)", q2(CORE["actual_aov"] - CORE["target_aov"])), fx("=ROUND((C4/C6)/(B4/B6)*100-100,6)", CORE["aov_uplift_pct"]), "客单价提升部分抵消交易缺口"],
                ["原始连带率", fx("='分时复核'!T10", CORE["target_attach"]), fx("='分时复核'!U10", CORE["actual_attach"]), fx("=ROUND(C9-B9,6)", q6(CORE["actual_attach"] - CORE["target_attach"])), "受捆绑机制影响", "不能单独解释为自然连带改善"],
                ["调整连带率", "无硬目标", fx("='分时复核'!V10", CORE["adjusted_attach"]), "低于参照店最低0.054754", fx("='连带率拆解'!H17", ratio6(BASELINE["旗舰店"]["units"] - BASELINE["旗舰店"]["bundle_extra"], BASELINE["旗舰店"]["trans"])), "普通周六辅助基准见补充指标"],
                ["参照店均值达成率(%)", fx("='参照店对比'!B9", ref_mean), fx("='参照店对比'!P4", CORE["sales_achv_pct"]), fx("=ROUND(C11-B11,6)", q6(CORE["sales_achv_pct"] - ref_mean)), "杭州/成都/浦东", "低于均值0.285714pp但高于杭州"],
                ["晚间回补覆盖率(%)", "上午+下午缺口28500.00元", fx("='目标差异分解'!B27", RECOVERY_PCT), "全天剩余缺口8400.00元", "晚间净销售差异+20100.00元", "晚间回补未覆盖全天缺口"],
            ],
            fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM6_FMT},
            widths=[24, 24, 22, 22, 24, 54], title="门店日经营复盘总览：结构性分化")
# 总览表各行的单位不同，逐格覆盖百分比/整数/连带率格式，避免列格式把百分比压成2位。
for coord in ["E4", "E5", "E6", "E8"]:
    ws_overview[coord].number_format = NUM6_FMT
for coord in ["B5", "C5", "D5", "B6", "C6", "D6"]:
    ws_overview[coord].number_format = INT_FMT
for coord in ["B7", "C7", "D7", "B9", "C9", "D9", "C10", "E10", "B11", "C11", "D11", "C12"]:
    ws_overview[coord].number_format = NUM6_FMT
overview_notes = [
    "管理结论1：全天净销售未达成，但不是全天均衡偏弱；上午-19,000.00元、下午-9,500.00元、晚间+20,100.00元。",
    "管理结论2：交易单数效应-27,836.66元、客单价效应+19,436.66元；成交量不足是主要缺口。",
    "管理结论3：原始连带率高于目标，但调整连带率1.700565低于参照店和普通周六辅助基准，需剔除捆绑机械抬升后再判断导购连带。",
    "管理结论4：天气、竞品、缺货、POS延迟、排班和商圈活动并存，证据链排序见「归因证据链」，禁止单因结论。",
    "管理结论5：促销扣减39,240.00元、折让强度10.039914%；折让强度为四店最高，但捆绑订单率29.566855%为四店最低，促销强度与捆绑渗透需分开解读。",
]
for i, note in enumerate(overview_notes, 15):
    ws_overview.cell(row=i, column=1, value=note).font = NOTE_FONT
    ws_overview.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)

# 各 sheet 冻结窗格
for wsx in wb.worksheets:
    wsx.freeze_panes = "A4"

# ============================================================
# 六、保存、公式缓存验证、附件独立回读复算
# ============================================================
del_path = os.path.join(DEL, DELIV)
expected = save_with_cache(wb, del_path)
cache_errors = verify_formula_cache(del_path, expected)
assert not cache_errors, cache_errors[:10]

# 回读输入附件，独立复算关键总量（不复用内存变量做行遍历）
att1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_旗舰店分时经营流水汇总.xlsx"), data_only=True)
ws_in = att1["分时流水汇总"]
in_rows = list(ws_in.iter_rows(min_row=4, max_row=9, values_only=True))
assert sum(r[3] for r in in_rows) == 6095
assert sum(r[4] for r in in_rows) == 1062
assert sum(r[5] for r in in_rows) == 2166
assert q2(sum(D(r[6]) for r in in_rows)) == D("351600.00")
assert sum(r[8] for r in in_rows) == 314 and sum(r[9] for r in in_rows) == 360
att1.close()

att2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_目标分解与排班计划.xlsx"), data_only=True)
ws_t = att2["分时段目标"]
t_rows = list(ws_t.iter_rows(min_row=4, max_row=9, values_only=True))
assert sum(r[3] for r in t_rows) == 6280
assert sum(r[4] for r in t_rows) == 1151
assert sum(r[5] for r in t_rows) == 2190
assert q2(sum(D(r[6]) for r in t_rows)) == D("360000.00")
att2.close()

# GT 关键单元格 data_only 回读
wbv = openpyxl.load_workbook(del_path, data_only=True)
assert q2(wbv["分时复核"]["O10"].value) == D("-8400.00")
assert q6(wbv["分时复核"]["P10"].value) == D("97.054140")
assert q6(wbv["分时复核"]["V10"].value) == D("1.700565")
assert q6(wbv["参照店对比"]["P4"].value) == D("97.666667")
assert q6(wbv["参照店对比"]["B9"].value) == D("97.952381")
assert q6(wbv["目标差异分解"]["B27"].value) == D("70.526316")
assert q2(wbv["目标差异分解"]["B15"].value) == D("0.00")
wbv.close()

# ============================================================
# 七、stats.json
# ============================================================
ref_compare = {}
for key, v in REFS.items():
    ref_compare[key] = {
        "sales_achievement_pct": float(pct6(v["actual_sales"], v["target_sales"])),
        "traffic_achievement_pct": float(pct6(v["actual_traffic"], v["target_traffic"])),
        "trans_achievement_pct": float(pct6(v["actual_trans"], v["target_trans"])),
        "conversion_gap_pp": float(q6(D(v["actual_trans"]) / D(v["actual_traffic"]) * D(100) - D(v["target_trans"]) / D(v["target_traffic"]) * D(100))),
        "raw_attach": float(ratio6(v["actual_units"], v["actual_trans"])),
        "adjusted_attach": float(ratio6(v["actual_units"] - v["bundle_extra"], v["actual_trans"])),
        "discount_intensity_pct": float(pct6(v["discount"], v["actual_sales"] + v["discount"])),
    }

stats = {
    "tid": TID,
    "scenario": "棉朵BloomBaby上海旗舰母婴店2025-11-08双11大促周六日经营复盘",
    "attachments": 5,
    "deliverables": 1,
    "time_baseline": {"date": REPORT_DATE, "window": "10:00-22:00", "segments": {"上午": "10:00-14:00", "下午": "14:00-18:00", "晚间": "18:00-22:00"}},
    "flagship": {
        "target_sales": 360000.00, "actual_sales": 351600.00, "sales_variance": -8400.00,
        "sales_achievement_pct": float(CORE["sales_achv_pct"]),
        "target_traffic": TOTAL["target_traffic"], "actual_traffic": TOTAL["actual_traffic"], "traffic_achievement_pct": float(CORE["traffic_achv_pct"]),
        "target_trans": TOTAL["target_trans"], "actual_trans": TOTAL["actual_trans"], "trans_achievement_pct": float(CORE["trans_achv_pct"]),
        "target_conversion_pct": float(CORE["target_conv_pct"]), "actual_conversion_pct": float(CORE["actual_conv_pct"]), "conversion_gap_pp": float(CORE["conv_gap_pp"]),
        "target_units": TOTAL["target_units"], "actual_units": TOTAL["actual_units"],
        "target_attach": float(CORE["target_attach"]), "raw_attach": float(CORE["actual_attach"]), "adjusted_attach": float(CORE["adjusted_attach"]),
        "target_aov": float(CORE["target_aov"]), "actual_aov": float(CORE["actual_aov"]), "aov_uplift_pct": float(CORE["aov_uplift_pct"]),
        "discount": 39240.00, "discount_intensity_pct": float(CORE["discount_intensity_pct"]),
        "bundle_orders": TOTAL["bundle_orders"], "bundle_extra_units": TOTAL["bundle_extra"], "bundle_penetration_pct": float(CORE["bundle_penetration_pct"]),
    },
    "segments": {seg: {k: (float(v) if isinstance(v, Decimal) else v) for k, v in SEGMENT_STATS[seg].items()} for seg in SEGMENTS},
    "decomposition": {
        "transaction_effect_yuan": float(TRANS_EFFECT), "aov_effect_yuan": float(AOV_EFFECT),
        "combined_effect_yuan": float(TRANS_EFFECT + AOV_EFFECT), "closure_error_yuan": float(CORE["sales_variance"] - (TRANS_EFFECT + AOV_EFFECT)),
        "traffic_effect_orders": float(TRAFFIC_EFFECT_ORDERS), "conversion_effect_orders": float(CONV_EFFECT_ORDERS),
        "combined_order_effect_orders": float(TRAFFIC_EFFECT_ORDERS + CONV_EFFECT_ORDERS),
        "order_closure_error_orders": float((D(TOTAL["actual_trans"] - TOTAL["target_trans"])) - (TRAFFIC_EFFECT_ORDERS + CONV_EFFECT_ORDERS)),
        "pre_evening_gap_yuan": float(PRE_EVENING_GAP), "evening_recovery_yuan": float(EVENING_RECOVERY), "recovery_coverage_pct": float(RECOVERY_PCT),
    },
    "reference_stores": ref_compare,
    "reference_sales_achievement": {"mean_pct": float(ref_mean), "median_pct": float(ref_median), "flagship_minus_mean_pp": float(q6(CORE["sales_achv_pct"] - ref_mean))},
    "inventory_promo": {"diaper_zero_stock_minutes": 143, "wipes_zero_stock_minutes": 95, "pos_auto_delay_minutes": 80, "manual_bundle_orders": 18},
    "baseline_20251101_flagship": {"raw_attach": float(ratio6(BASELINE["旗舰店"]["units"], BASELINE["旗舰店"]["trans"])), "adjusted_attach": float(ratio6(BASELINE["旗舰店"]["units"] - BASELINE["旗舰店"]["bundle_extra"], BASELINE["旗舰店"]["trans"]))},
    "formula_verification": {"formula_count": len(expected), "cache_readback_errors": len(cache_errors), "independent_input_recheck": "passed", "gt_key_cell_recheck": "passed"},
    "rounding": "Decimal+ROUND_HALF_UP；金额2位；百分比和比率6位",
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
    f.write("\n")

print(json.dumps({
    "attachments": len([x for x in os.listdir(ATT) if x.endswith(".xlsx")]),
    "deliverables": len([x for x in os.listdir(DEL) if x.endswith(".xlsx")]),
    "formulas": len(expected),
    "cache_errors": len(cache_errors),
    "sales": "351600.00/360000.00",
    "variance": "-8400.00",
    "recovery_pct": "70.526316",
    "adjusted_attach": "1.700565",
}, ensure_ascii=False))
