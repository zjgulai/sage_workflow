#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491400216374 库存分配与调拨工作流 > 跟踪库存调拨状态（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-03-16~2026-04-15 跨仓库存调拨执行跟踪，覆盖调拨单状态机、
      出库/在途/入库节点监控、延期与差异预警、签收闭环核对、异常处置建议。
产出：attachments/ 5 份输入 xlsx + deliverables/ 1 份真实公式 xlsx + tmp/spec.json + tmp/stats.json
"""
import json
import math
import os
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

TID = "7709037491400216374"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
S2 = "库存分配与调拨工作流"
S3 = "跟踪库存调拨状态"
SNAPSHOT = datetime(2026, 4, 15, 18, 0)
WINDOW_START = datetime(2026, 3, 16, 0, 0)
REPORT_DATE = date(2026, 4, 15)
TODAY = "2026-12-04"

OUT_SLA_H = 48
INBOUND_SLA_H = 24
SIGN_SLA_H = 12
ARCHIVE_SLA_H = 24
VAR_RATE = Decimal("0.005")

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9EAF7")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
HOUR_FMT = "0.00"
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


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def money(x):
    return f"{D(x):,.2f}"


def pct6(x):
    return f"{q6(D(x) * D(100)):.6f}%"


def dt_txt(x):
    return x.strftime("%Y-%m-%d %H:%M") if x else ""


def hours_between(a, b):
    return round((b - a).total_seconds() / 3600, 2)


def ts(hours_ago):
    return SNAPSHOT - timedelta(hours=hours_ago)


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
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、仓网、线路、SKU 与调拨单事实数据
# ============================================================
WAREHOUSES = [
    ("HZ-DC01", "杭州中央仓", "杭州", "中心仓"),
    ("SH-DC02", "上海区域仓", "上海", "区域仓"),
    ("CD-DC03", "成都区域仓", "成都", "区域仓"),
    ("GZ-DC04", "广州区域仓", "广州", "区域仓"),
    ("SH-S01", "上海静安前置仓", "上海", "前置仓"),
    ("NJ-S02", "南京前置仓", "南京", "前置仓"),
    ("CD-S01", "成都高新前置仓", "成都", "前置仓"),
    ("WH-S03", "武汉前置仓", "武汉", "前置仓"),
]
WH_NAME = {w[0]: w[1] for w in WAREHOUSES}
WH_TYPE = {w[0]: w[3] for w in WAREHOUSES}
WH_CITY = {w[0]: w[2] for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]

LANES = {
    ("HZ-DC01", "SH-DC02"): 24,
    ("HZ-DC01", "NJ-S02"): 36,
    ("HZ-DC01", "WH-S03"): 48,
    ("HZ-DC01", "SH-S01"): 24,
    ("SH-DC02", "SH-S01"): 12,
    ("SH-DC02", "NJ-S02"): 24,
    ("CD-DC03", "CD-S01"): 12,
    ("GZ-DC04", "WH-S03"): 48,
}

SKU_MASTER = [
    ("BB-DP-M052", "柔薄纸尿裤M码52片", "纸尿裤与湿巾", Decimal("68.50")),
    ("BB-CARE-018", "婴儿柔润洗护二合一300ml", "婴童洗护", Decimal("42.80")),
    ("BB-FEED-102", "宽口径PPSU奶瓶240ml", "喂养用品", Decimal("96.00")),
    ("BB-SLEEP-210", "恒温婴儿睡袋秋冬款M码", "寝居用品", Decimal("420.00")),
    ("BB-APP-033", "有机棉婴儿连体衣66码", "棉品服饰", Decimal("82.00")),
    ("BB-TOY-071", "感官训练布积木6件套", "益智玩具", Decimal("118.00")),
    ("BB-MAT-006", "孕产妇待产包基础款", "孕产用品", Decimal("150.00")),
    ("BB-CARE-021", "婴儿保湿面霜50g", "婴童洗护", Decimal("55.00")),
    ("BB-DP-L054", "柔薄纸尿裤L码54片", "纸尿裤与湿巾", Decimal("71.00")),
    ("BB-FEED-108", "防胀气玻璃奶瓶160ml", "喂养用品", Decimal("105.00")),
    ("BB-CARE-025", "婴儿护臀膏40g", "婴童洗护", Decimal("48.00")),
    ("BB-TOY-078", "音乐安抚摇铃礼盒", "益智玩具", Decimal("130.00")),
    ("BB-SLEEP-218", "竹棉纱布盖毯120cm", "寝居用品", Decimal("390.00")),
    ("BB-APP-041", "婴儿纯棉包屁衣73码", "棉品服饰", Decimal("75.00")),
    ("BB-FEED-115", "硅胶辅食碗勺套装", "喂养用品", Decimal("110.00")),
    ("BB-MAT-009", "产后收腹带均码", "孕产用品", Decimal("165.00")),
    ("BB-DP-XL58", "柔薄纸尿裤XL码58片", "纸尿裤与湿巾", Decimal("69.00")),
    ("BB-CARE-030", "婴儿洗衣液1kg补充装", "婴童洗护", Decimal("52.00")),
    ("BB-TOY-083", "婴儿健身架脚踏琴", "益智玩具", Decimal("125.00")),
    ("BB-SLEEP-225", "婴儿床笠纯棉两件装", "寝居用品", Decimal("410.00")),
    ("BB-DP-NB48", "柔薄纸尿裤NB码48片", "纸尿裤与湿巾", Decimal("64.00")),
    ("BB-CARE-036", "婴儿湿巾80抽6包", "婴童洗护", Decimal("46.00")),
    ("BB-FEED-122", "保温吸管杯300ml", "喂养用品", Decimal("102.00")),
    ("BB-APP-048", "婴儿针织开衫80码", "棉品服饰", Decimal("79.00")),
]
SKU_INFO = {x[0]: {"name": x[1], "cat": x[2], "cost": x[3]} for x in SKU_MASTER}

# 字段顺序：oid, origin, dest, sku, qty, approval_h, out_start_h, out_complete_h, out_qty,
# arrive_h, arrive_qty, inbound_h, accept_qty, sign_h, sign_qty, archive_h, exception_close_h, reason
ORDER_ROWS = [
    ("TRF-260316-001", "HZ-DC01", "SH-DC02", "BB-DP-M052", 480, 710, 700, 696, 480, 674, 480, 656, 480, 648, 480, 640, None, "上海区域仓纸尿裤安全库存补足"),
    ("TRF-260318-002", "HZ-DC01", "NJ-S02", "BB-CARE-018", 320, 660, 630, 626, 320, 594, 320, 570, 320, 562, 320, 554, None, "南京前置仓洗护类目补货"),
    ("TRF-260320-003", "SH-DC02", "SH-S01", "BB-FEED-102", 180, 620, 590, 572, 180, 563, 180, 540, 180, 532, 180, 524, None, "上海门店喂养用品补货"),
    ("TRF-260322-004", "CD-DC03", "CD-S01", "BB-SLEEP-210", 60, 590, 550, 545, 60, 536, 60, 516, 59, 508, 59, 500, None, "成都前置仓寝居品类补货"),
    ("TRF-260324-005", "HZ-DC01", "WH-S03", "BB-APP-033", 240, 560, 515, 509, 240, 470, 240, 450, 236, 442, 236, 434, 438, "武汉前置仓服饰断码回补"),
    ("TRF-260326-006", "GZ-DC04", "WH-S03", "BB-TOY-071", 150, 540, 502, 497, 150, 455, 150, 431, 152, 424, 152, 416, None, "武汉前置仓玩具类目铺货"),
    ("TRF-260328-007", "SH-DC02", "NJ-S02", "BB-MAT-006", 100, 510, 470, 466, 100, 446, 100, 426, 100, 418, 100, 410, None, "南京前置仓孕产用品补足"),
    ("TRF-260330-008", "HZ-DC01", "SH-S01", "BB-CARE-021", 200, 480, 445, 441, 200, 420, 200, 398, 200, 390, 200, 382, None, "上海前置仓面霜补货"),
    ("TRF-260331-009", "HZ-DC01", "SH-DC02", "BB-DP-L054", 360, 440, 410, 406, 360, 386, 360, 366, 360, 358, 360, None, None, "上海区域仓纸尿裤周转补货"),
    ("TRF-260401-010", "CD-DC03", "CD-S01", "BB-FEED-108", 120, 400, 366, 361, 120, 351, 120, 325, 116, 319, 116, None, None, "成都前置仓奶瓶补货"),
    ("TRF-260402-011", "SH-DC02", "SH-S01", "BB-CARE-025", 260, 370, 330, 325, 260, 314, 260, 289, 260, 281, 260, None, None, "上海门店护臀膏补货"),
    ("TRF-260403-012", "GZ-DC04", "WH-S03", "BB-TOY-078", 90, 340, 300, 296, 90, 252, 90, 230, 93, 222, 93, None, None, "武汉前置仓玩具紧急补货"),
    ("TRF-260405-013", "HZ-DC01", "NJ-S02", "BB-SLEEP-218", 80, 90, 66, 62, 80, 38, 80, 18, 80, None, None, None, None, "南京前置仓寝居品类补货"),
    ("TRF-260406-014", "SH-DC02", "SH-S01", "BB-APP-041", 300, 84, 52, 48, 300, 38, 300, 19, 298, None, None, None, None, "上海门店服饰补货"),
    ("TRF-260407-015", "HZ-DC01", "WH-S03", "BB-FEED-115", 150, 70, 38, 34, 150, 18, 150, None, None, None, None, None, None, "武汉前置仓辅食用品补货"),
    ("TRF-260408-016", "CD-DC03", "CD-S01", "BB-MAT-009", 70, 100, 76, 66, 70, 50, 70, None, None, None, None, None, None, "成都前置仓孕产用品补货"),
    ("TRF-260409-017", "HZ-DC01", "SH-DC02", "BB-DP-XL58", 420, 200, 165, 160, 420, None, None, None, None, None, None, None, None, "上海区域仓纸尿裤大码补货"),
    ("TRF-260410-018", "SH-DC02", "NJ-S02", "BB-CARE-030", 180, 170, 135, 130, 180, None, None, None, None, None, None, None, None, "南京前置仓洗衣液补货"),
    ("TRF-260411-019", "GZ-DC04", "WH-S03", "BB-TOY-083", 110, 113, 85, 80, 110, None, None, None, None, None, None, None, None, "武汉前置仓玩具活动备货"),
    ("TRF-260412-020", "HZ-DC01", "NJ-S02", "BB-SLEEP-225", 65, 55, 25, 20, 65, None, None, None, None, None, None, None, None, "南京前置仓床品补货"),
    ("TRF-260412-021", "HZ-DC01", "SH-DC02", "BB-DP-NB48", 500, 90, 30, None, None, None, None, None, None, None, None, None, None, "上海区域仓新生儿纸尿裤补货"),
    ("TRF-260413-022", "SH-DC02", "SH-S01", "BB-CARE-036", 220, 45, 20, None, None, None, None, None, None, None, None, None, None, "上海门店湿巾高频补货"),
    ("TRF-260413-023", "HZ-DC01", "NJ-S02", "BB-FEED-122", 130, 100, None, None, None, None, None, None, None, None, None, None, None, "南京前置仓水杯补货"),
    ("TRF-260414-024", "SH-DC02", "NJ-S02", "BB-APP-048", 260, 30, None, None, None, None, None, None, None, None, None, None, None, "南京前置仓服饰补货"),
]

# ============================================================
# 三、状态机、节点耗时、预警与闭环的 Python 真值计算
# ============================================================
def opt_ts(hours_ago):
    return ts(hours_ago) if hours_ago is not None else None


orders = []
for row in ORDER_ROWS:
    (oid, origin, dest, sku, qty, appr_h, outs_h, outc_h, out_qty,
     arr_h, arr_qty, inh_h, acc_qty, sign_h, sign_qty, arch_h, exc_h, reason) = row
    assert (origin, dest) in LANES, (oid, origin, dest)
    assert sku in SKU_INFO, sku
    lane_h = LANES[(origin, dest)]
    cost = SKU_INFO[sku]["cost"]
    o = {
        "oid": oid, "origin": origin, "dest": dest, "sku": sku,
        "product": SKU_INFO[sku]["name"], "cat": SKU_INFO[sku]["cat"],
        "qty": qty, "unit_cost": cost, "lane_h": lane_h, "reason": reason,
        "approval": opt_ts(appr_h), "out_start": opt_ts(outs_h),
        "out_complete": opt_ts(outc_h), "out_qty": out_qty,
        "arrive": opt_ts(arr_h), "arrive_qty": arr_qty,
        "inbound": opt_ts(inh_h), "accept_qty": acc_qty,
        "sign": opt_ts(sign_h), "sign_qty": sign_qty,
        "archive": opt_ts(arch_h), "exception_close": opt_ts(exc_h),
    }
    o["plan_amt"] = q2(D(qty) * cost)
    o["out_amt"] = q2(D(out_qty or 0) * cost)
    o["arrive_amt"] = q2(D(arr_qty or 0) * cost)
    o["accept_amt"] = q2(D(acc_qty or 0) * cost)
    o["sign_amt"] = q2(D(sign_qty or 0) * cost)

    if o["archive"]:
        status = "已关闭"
    elif o["sign"]:
        status = "已签收"
    elif o["inbound"]:
        status = "待签收"
    elif o["arrive"]:
        status = "入库中"
    elif o["out_complete"]:
        status = "在途"
    elif o["out_start"]:
        status = "出库中"
    else:
        status = "待出库"
    o["status"] = status

    out_end = o["out_complete"] or SNAPSHOT
    o["out_hours"] = hours_between(o["approval"], out_end)
    if o["out_complete"]:
        transit_end = o["arrive"] or SNAPSHOT
        o["transit_hours"] = hours_between(o["out_complete"], transit_end)
    else:
        o["transit_hours"] = 0.0
    if o["arrive"]:
        inbound_end = o["inbound"] or SNAPSHOT
        o["inbound_hours"] = hours_between(o["arrive"], inbound_end)
    else:
        o["inbound_hours"] = 0.0
    if o["inbound"]:
        sign_end = o["sign"] or SNAPSHOT
        o["sign_hours"] = hours_between(o["inbound"], sign_end)
    else:
        o["sign_hours"] = 0.0

    o["out_delay"] = o["out_hours"] > OUT_SLA_H
    o["transit_delay"] = bool(o["out_complete"] and o["transit_hours"] > o["lane_h"])
    o["inbound_delay"] = bool(o["arrive"] and o["inbound_hours"] > INBOUND_SLA_H)
    o["sign_delay"] = bool(o["inbound"] and o["sign_hours"] > SIGN_SLA_H)

    if o["inbound"] and o["out_qty"] is not None:
        o["var_qty"] = int(o["accept_qty"] - o["out_qty"])
    else:
        o["var_qty"] = 0
    if o["out_qty"]:
        o["var_tol"] = max(2, int(math.ceil(o["out_qty"] * float(VAR_RATE))))
    else:
        o["var_tol"] = 2
    o["var_amt"] = q2(D(o["var_qty"]) * cost)
    o["var_warning"] = abs(o["var_qty"]) > o["var_tol"]
    o["var_unclosed"] = bool(o["var_warning"] and not o["exception_close"])

    if o["archive"] and ((not o["var_warning"]) or o["exception_close"]):
        closure = "已闭环"
    elif o["var_unclosed"]:
        closure = "异常未闭环"
    elif o["sign"]:
        closure = "待归档"
    elif o["inbound"]:
        closure = "待签收"
    else:
        closure = "未达签收"
    o["closure"] = closure
    o["archive_lag"] = hours_between(o["sign"], SNAPSHOT) if o["sign"] and not o["archive"] else 0.0

    severe_current = (
        (status in {"待出库", "出库中"} and o["out_hours"] >= OUT_SLA_H * 2) or
        (status == "在途" and o["transit_hours"] >= o["lane_h"] * 2) or
        (status == "入库中" and o["inbound_hours"] >= INBOUND_SLA_H * 2) or
        (status == "待签收" and o["sign_hours"] >= SIGN_SLA_H * 2)
    )
    orange_current = (
        (status in {"待出库", "出库中"} and o["out_delay"]) or
        (status == "在途" and o["transit_delay"]) or
        (status == "入库中" and o["inbound_delay"]) or
        (status == "待签收" and o["sign_delay"])
    )
    if o["var_unclosed"] or severe_current:
        level = "红色"
    elif orange_current:
        level = "橙色"
    elif closure == "待归档" and o["archive_lag"] > ARCHIVE_SLA_H:
        level = "黄色"
    else:
        level = "正常"
    o["level"] = level

    if o["var_unclosed"]:
        advice = "冻结闭环，24小时内完成差异复盘与责任认定"
    elif level == "红色":
        advice = "升级供应链履约值班经理，4小时内给出恢复计划"
    elif level == "橙色":
        advice = "节点责任仓每日督办，下一节点完成后复核"
    elif level == "黄色":
        advice = "补齐签收留档与归档凭证，关闭闭环"
    else:
        advice = "按标准节奏跟踪"
    o["advice"] = advice
    orders.append(o)

ORDER_BY_ID = {o["oid"]: o for o in orders}
N_ORDERS = len(orders)
assert N_ORDERS == 24
assert all(WINDOW_START <= o["approval"] <= SNAPSHOT for o in orders)
for o in orders:
    seq = [x for x in [o["approval"], o["out_start"], o["out_complete"], o["arrive"],
                       o["inbound"], o["sign"], o["archive"]] if x]
    assert seq == sorted(seq), (o["oid"], seq)

# 事件流水：每个订单每类节点至多一行，时间与主数据一致
EVENT_DEFS = [
    ("APPROVE", "审批通过", "approval", "qty"),
    ("OUT_START", "出库扫码开始", "out_start", None),
    ("OUT_COMPLETE", "出库复核完成", "out_complete", "out_qty"),
    ("ARRIVE", "到仓登记", "arrive", "arrive_qty"),
    ("IN_COMPLETE", "入库验收完成", "inbound", "accept_qty"),
    ("SIGN", "签收确认", "sign", "sign_qty"),
    ("ARCHIVE", "闭环归档", "archive", "sign_qty"),
    ("EXCEPTION_CLOSE", "异常结案", "exception_close", None),
]
events = []
for o in orders:
    for code, cname, field, qtyfield in EVENT_DEFS:
        if o[field]:
            if qtyfield:
                qty = o[qtyfield]
            elif code == "EXCEPTION_CLOSE":
                qty = abs(o["var_qty"])
            elif code == "OUT_START":
                base_qty = o["out_qty"] or o["qty"]
                qty = max(1, int(math.ceil(base_qty * 0.6)))
            else:
                qty = None
            events.append({
                "oid": o["oid"], "event_code": code, "event_name": cname,
                "time": o[field], "qty": qty,
                "origin": o["origin"], "dest": o["dest"],
            })
events.sort(key=lambda x: (x["time"], x["oid"], x["event_code"]))
for i, e in enumerate(events, 1):
    e["eid"] = f"EVT-{i:04d}"
N_EVENTS = len(events)
assert N_EVENTS == 117, N_EVENTS

STATUS_ORDER = ["待出库", "出库中", "在途", "入库中", "待签收", "已签收", "已关闭"]
LEVEL_ORDER = ["红色", "橙色", "黄色", "正常"]
CLOSURE_ORDER = ["已闭环", "待归档", "待签收", "异常未闭环", "未达签收"]
status_count = {s: sum(1 for o in orders if o["status"] == s) for s in STATUS_ORDER}
level_count = {s: sum(1 for o in orders if o["level"] == s) for s in LEVEL_ORDER}
closure_count = {s: sum(1 for o in orders if o["closure"] == s) for s in CLOSURE_ORDER}
assert sum(status_count.values()) == N_ORDERS
assert sum(level_count.values()) == N_ORDERS
assert sum(closure_count.values()) == N_ORDERS
assert status_count == {"待出库": 2, "出库中": 2, "在途": 4, "入库中": 2,
                        "待签收": 2, "已签收": 4, "已关闭": 8}, status_count
assert level_count == {"红色": 6, "橙色": 4, "黄色": 2, "正常": 12}, level_count

TOTAL_PLAN_QTY = sum(o["qty"] for o in orders)
TOTAL_PLAN_AMT = q2(sum(o["plan_amt"] for o in orders))
TOTAL_OUT_QTY = sum(o["out_qty"] or 0 for o in orders)
TOTAL_OUT_AMT = q2(sum(o["out_amt"] for o in orders))
TOTAL_ACCEPT_QTY = sum(o["accept_qty"] or 0 for o in orders)
TOTAL_ACCEPT_AMT = q2(sum(o["accept_amt"] for o in orders))
TOTAL_SIGN_QTY = sum(o["sign_qty"] or 0 for o in orders)
TOTAL_SIGN_AMT = q2(sum(o["sign_amt"] for o in orders))
TOTAL_VAR_QTY = sum(o["var_qty"] for o in orders)
TOTAL_VAR_AMT = q2(sum(o["var_amt"] for o in orders))
TOTAL_ABS_VAR_AMT = q2(sum(abs(o["var_amt"]) for o in orders))

delay_counts = {
    "out": sum(1 for o in orders if o["out_delay"]),
    "transit": sum(1 for o in orders if o["transit_delay"]),
    "inbound": sum(1 for o in orders if o["inbound_delay"]),
    "sign": sum(1 for o in orders if o["sign_delay"]),
}
DELAY_INSTANCES = sum(delay_counts.values())
VAR_WARN_COUNT = sum(1 for o in orders if o["var_warning"])
VAR_UNCLOSED_COUNT = sum(1 for o in orders if o["var_unclosed"])
CLOSED_COUNT = status_count["已关闭"]
SIGNED_REACHED = sum(1 for o in orders if o["sign"])
OUT_COMPLETED = sum(1 for o in orders if o["out_complete"])
ARRIVED = sum(1 for o in orders if o["arrive"])
INBOUND_DONE = sum(1 for o in orders if o["inbound"])
BOUNDARY_CASES = [
    "TRF-260320-003出库耗时恰=48.00小时，严格大于才触发",
    "TRF-260318-002入库耗时恰=24.00小时，严格大于才触发",
    "TRF-260326-006验收差异恰=容差2件，严格大于才触发",
    "TRF-260406-014验收差异恰=容差2件且签收滞后触发",
]
print("orders:", N_ORDERS, "events:", N_EVENTS, "plan_amt:", TOTAL_PLAN_AMT)
print("status:", status_count, "level:", level_count, "closure:", closure_count)
print("delay:", delay_counts, "delay_instances:", DELAY_INSTANCES,
      "variance:", VAR_WARN_COUNT, "unclosed:", VAR_UNCLOSED_COUNT)

# ============================================================
# 四、附件01 库存调拨跟踪任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "仓网清单"
wh_rows = [[w[0], w[1], w[2], w[3], "纳入调拨执行跟踪"] for w in WAREHOUSES]
write_table(ws, 1, ["仓库编码", "仓库名称", "所在城市", "仓库类型", "跟踪状态"], wh_rows,
            widths=[12, 18, 10, 10, 18],
            title=f"{ENTITY} · 附件01 跨仓调拨跟踪仓网清单（{len(WAREHOUSES)}仓）",
            notes=["口径：中心仓/区域仓承担调出与仓间缓冲，前置仓承担门店补给承接；全部仓库使用统一WMS节点事件。"])
ws2 = wb.create_sheet("线路时效")
lane_rows = []
for (o, d), hh in sorted(LANES.items()):
    lane_rows.append([o, WH_NAME[o], d, WH_NAME[d], hh, "标准汽运/同城配送", "在途时效SLA"])
write_table(ws2, 1, ["调出仓", "调出仓名称", "调入仓", "调入仓名称", "标准在途时效h", "运输方式", "口径"],
            lane_rows, fmts={5: INT_FMT}, widths=[12, 16, 12, 18, 14, 20, 16],
            title=f"{ENTITY} · 附件01 调拨线路与标准在途时效（{len(LANES)}条）",
            notes=["口径：在途耗时=到仓登记时间-出库复核完成时间；未到仓时按快照时间计算当前在途耗时。"])
ws3 = wb.create_sheet("跟踪任务")
task_rows = [
    ["跟踪快照", dt_txt(SNAPSHOT), "数据窗口", f"{WINDOW_START:%Y-%m-%d %H:%M} 至 {dt_txt(SNAPSHOT)}"],
    ["跟踪对象", f"{N_ORDERS}张跨仓库存调拨单、{len(WAREHOUSES)}个仓库、{len(LANES)}条线路", "事件流水", "附件04节点事件流水为准"],
    ["出库SLA", f"审批通过后{OUT_SLA_H}小时内完成出库复核，严格大于判延期", "入库SLA", f"到仓登记后{INBOUND_SLA_H}小时内完成验收，严格大于判延期"],
    ["签收SLA", f"入库验收后{SIGN_SLA_H}小时内完成签收确认，严格大于判延期", "归档SLA", f"签收后{ARCHIVE_SLA_H}小时内完成闭环归档"],
    ["差异容差", "max(2件, 出库数量×0.5%向上取整)，严格大于判差异预警", "金额口径", "计划/出库/验收/签收数量×单位进货成本，ROUND_HALF_UP保留2位"],
    ["责任部门", "供应链计划部牵头，仓储运营部与运输承运商协同", "输出要求", "状态明细、节点监控、延期差异预警、签收闭环、异常处置建议"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 58, 14, 58],
            title=f"{ENTITY} · 附件01 库存调拨执行状态跟踪任务总账",
            notes=["口径：本附件只给任务范围、仓网、线路与SLA，不给出任何跟踪结论；结论必须由附件02~05与事件流水复算。"])
wb.save(os.path.join(ATT, "附件01_库存调拨跟踪任务总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 调拨单状态机与节点口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "状态机定义"
status_rows = [
    ["待出库", "审批通过且无出库扫码开始事件", "出现出库扫码开始事件", "审批单号、调出仓、调入仓、计划数量"],
    ["出库中", "已有出库扫码开始事件但未完成出库复核", "出库复核完成且出库数量确认", "拣货单、出库扫码记录"],
    ["在途", "出库复核完成且未到仓登记", "到仓登记", "出库复核单、运输单、车辆轨迹"],
    ["入库中", "已到仓登记但未完成入库验收", "入库验收完成", "到仓登记、收货月台记录"],
    ["待签收", "入库验收完成但未签收确认", "签收确认", "验收合格数量、签收单"],
    ["已签收", "签收确认完成但未闭环归档", "闭环归档", "签收单、差异说明、归档凭证"],
    ["已关闭", "闭环归档完成且差异按规则处置", "终态，不再迁移", "归档凭证、异常结案单（如适用）"],
]
write_table(ws, 1, ["状态", "进入条件", "退出条件", "必备凭证"], status_rows,
            widths=[10, 42, 36, 48],
            title=f"{ENTITY} · 附件02 调拨单执行状态机定义",
            notes=["口径：状态只能沿审批→出库→在途→入库→签收→关闭推进；异常不另设状态，作为预警与闭环属性叠加。"])
ws2 = wb.create_sheet("节点事件口径")
event_rows = [
    ["APPROVE", "审批通过", "调拨审批完成时间", "计划数量", "审批流"],
    ["OUT_START", "出库扫码开始", "首次拣货/扫码时间", "首批扫码数量（参考）", "WMS出库模块"],
    ["OUT_COMPLETE", "出库复核完成", "复核完成时间", "最终出库数量", "WMS出库模块"],
    ["ARRIVE", "到仓登记", "车辆到仓/卸货登记时间", "到仓数量", "TMS+WMS月台"],
    ["IN_COMPLETE", "入库验收完成", "验收完成时间", "验收合格数量", "WMS入库模块"],
    ["SIGN", "签收确认", "调入仓签收时间", "签收数量", "签收单"],
    ["ARCHIVE", "闭环归档", "单据归档时间", "签收数量", "归档凭证"],
    ["EXCEPTION_CLOSE", "异常结案", "差异/破损/拒收异常结案时间", "异常涉及数量", "异常结案单"],
]
write_table(ws2, 1, ["事件编码", "事件名称", "时间口径", "数量口径", "来源系统"], event_rows,
            widths=[18, 16, 32, 28, 18],
            title=f"{ENTITY} · 附件02 节点事件流水口径")
ws3 = wb.create_sheet("交接凭证要求")
proof_rows = [
    ["出库交接", "出库复核单、运输单、承运商司机签收", "调出仓", "出库数量必须与复核单一致"],
    ["到仓交接", "到仓登记、卸货照片、月台收货记录", "调入仓", "到仓数量与出库数量的差异先登记后验收"],
    ["验收入库", "质检/验收记录、上架库位、破损/短少登记", "调入仓", "验收合格数量为差异计算基准"],
    ["签收归档", "签收单、差异说明、异常结案单、归档凭证", "调入仓+供应链计划部", "签收数量原则上等于验收合格数量"],
]
write_table(ws3, 1, ["交接环节", "凭证组合", "责任方", "核对要求"], proof_rows,
            widths=[14, 52, 22, 54],
            title=f"{ENTITY} · 附件02 调拨交接凭证要求")
wb.save(os.path.join(ATT, "附件02_调拨单状态机与节点口径.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 调拨单主数据台账（24张调拨单输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "调拨单主数据"
main_rows = []
for o in orders:
    main_rows.append([o["oid"], o["approval"], o["origin"], WH_NAME[o["origin"]],
                      o["dest"], WH_NAME[o["dest"]], o["lane_h"], o["sku"], o["product"],
                      o["cat"], o["qty"], o["unit_cost"], "常规补货", o["reason"]])
write_table(ws, 1,
            ["调拨单号", "审批通过时间", "调出仓", "调出仓名称", "调入仓", "调入仓名称",
             "线路标准时效h", "SKU", "商品名称", "品类", "计划数量", "单位进货成本元", "调拨类型", "调拨原因"],
            main_rows,
            fmts={2: DT_FMT, 7: INT_FMT, 11: INT_FMT, 12: NUM2_FMT},
            widths=[16, 17, 11, 16, 11, 18, 14, 14, 28, 14, 10, 14, 10, 34],
            title=f"{ENTITY} · 附件03 库存调拨单主数据台账（{N_ORDERS}张）",
            notes=["口径：计划数量与单位进货成本为输入事实；计划金额、出库金额、验收金额与签收金额须由交付物复算，本附件不预置结果。"])
ws2 = wb.create_sheet("SKU成本口径")
sku_rows = [[sku, x["name"], x["cat"], x["cost"], "进货成本价", "CNY"] for sku, x in SKU_INFO.items()]
write_table(ws2, 1, ["SKU", "商品名称", "品类", "单位进货成本元", "成本口径", "币种"], sku_rows,
            fmts={4: NUM2_FMT}, widths=[14, 30, 14, 15, 14, 8],
            title=f"{ENTITY} · 附件03 调拨SKU成本口径（{len(SKU_MASTER)}个）")
ws3 = wb.create_sheet("字段口径")
field_rows = [
    ["调拨单号", "供应链计划部调拨单唯一编号"],
    ["审批通过时间", "状态机进入待出库的起点，也是出库SLA计时起点"],
    ["线路标准时效h", "该调出仓→调入仓的标准在途小时数，严格大于判在途延期"],
    ["计划数量", "审批确认的调拨数量，最小销售单位"],
    ["单位进货成本", "SKU进货成本价，用于调拨金额与差异金额核算"],
    ["调拨原因", "业务补货背景，仅作处置建议参考，不参与状态判定"],
]
write_table(ws3, 1, ["字段", "口径说明"], field_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 调拨单主数据字段口径")
wb.save(os.path.join(ATT, "附件03_调拨单主数据台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 调拨节点事件流水（117条输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "节点事件流水"
event_rows = []
for e in events:
    proof = f"WMS/{e['event_code']}/{e['oid']}/{e['time']:%Y%m%d%H%M}"
    event_rows.append([e["eid"], e["oid"], e["event_code"], e["event_name"], e["time"],
                       e["qty"] if e["qty"] is not None else "", e["origin"], e["dest"], proof])
write_table(ws, 1,
            ["事件ID", "调拨单号", "事件编码", "事件名称", "事件时间", "事件数量",
             "调出仓", "调入仓", "凭证位置"],
            event_rows,
            fmts={5: DT_FMT, 6: INT_FMT},
            widths=[11, 16, 18, 16, 17, 10, 11, 11, 48],
            title=f"{ENTITY} · 附件04 调拨节点事件流水（{N_EVENTS}条）",
            notes=["口径：事件流水为状态机事实来源；未发生节点没有事件行。OUT_START数量为首批扫码参考量，状态推进以OUT_COMPLETE及后续节点为准。"])
ws2 = wb.create_sheet("事件字段口径")
fd_rows = [
    ["事件ID", "按事件时间排序生成的流水号，全局唯一"],
    ["事件编码", "APPROVE/OUT_START/OUT_COMPLETE/ARRIVE/IN_COMPLETE/SIGN/ARCHIVE/EXCEPTION_CLOSE"],
    ["事件时间", "WMS/TMS/签收系统回传时间，精确到分钟"],
    ["事件数量", "出库复核、到仓、验收、签收节点为对应数量；审批节点为计划数量"],
    ["凭证位置", "系统模块+事件编码+调拨单号+时间戳，可回查原始凭证"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 112],
            title=f"{ENTITY} · 附件04 节点事件字段口径")
wb.save(os.path.join(ATT, "附件04_调拨节点事件流水.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 调拨异常预警与签收闭环规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "延期预警规则"
delay_rows = [
    ["出库延期", "审批通过→出库复核完成", f">{OUT_SLA_H}小时触发；恰={OUT_SLA_H}小时不触发", "未完成时按快照时间计算当前耗时"],
    ["在途延期", "出库复核完成→到仓登记", ">线路标准时效触发；恰等于不触发", "未到仓时按快照时间计算当前耗时"],
    ["入库延期", "到仓登记→入库验收完成", f">{INBOUND_SLA_H}小时触发；恰={INBOUND_SLA_H}小时不触发", "未验收时按快照时间计算当前耗时"],
    ["签收延期", "入库验收完成→签收确认", f">{SIGN_SLA_H}小时触发；恰={SIGN_SLA_H}小时不触发", "未签收时按快照时间计算当前耗时"],
]
write_table(ws, 1, ["预警类型", "计时区间", "触发口径", "未完成节点口径"], delay_rows,
            widths=[14, 34, 42, 52],
            title=f"{ENTITY} · 附件05 调拨延期预警规则",
            notes=["口径：所有延期均为严格大于触发；已完成节点用实际完成时长，未完成节点用快照时点当前停留时长。"])
ws2 = wb.create_sheet("差异判定规则")
var_rows = [
    ["验收差异数量", "验收合格数量-出库数量；未完成入库验收时为0"],
    ["差异容差数量", "max(2件, 出库数量×0.5%向上取整)"],
    ["差异预警", "ABS(验收差异数量)>差异容差数量触发；恰等于容差不触发"],
    ["差异金额", "验收差异数量×单位进货成本，ROUND_HALF_UP保留2位"],
    ["未闭环差异", "差异预警触发且不存在异常结案事件"],
]
write_table(ws2, 1, ["项目", "判定口径"], var_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 调拨数量差异判定规则")
ws3 = wb.create_sheet("签收闭环规则")
closure_rows = [
    ["已闭环", "已归档，且差异未触发或差异异常已结案"],
    ["待归档", "已签收但未完成闭环归档"],
    ["待签收", "入库验收完成但签收确认未完成"],
    ["异常未闭环", "差异预警触发且无异常结案事件"],
    ["未达签收", "尚未完成入库验收，闭环流程未开始"],
]
write_table(ws3, 1, ["闭环状态", "判定条件"], closure_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 调拨签收闭环判定规则")
ws4 = wb.create_sheet("处置分级矩阵")
level_rows = [
    ["红色", "未闭环差异，或当前节点停留达到2倍及以上SLA", "升级供应链履约值班经理", "4小时内给出恢复计划，24小时内复核"],
    ["橙色", "当前节点已触发延期但未达2倍SLA", "节点责任仓每日督办", "下一节点完成后复核"],
    ["黄色", "已签收但归档SLA逾期，且无红色/橙色问题", "调入仓补归档", "24小时内补齐凭证"],
    ["正常", "无当前延期、无未闭环差异、无归档逾期", "标准节奏跟踪", "按日监控"],
]
write_table(ws4, 1, ["综合预警级别", "判定规则", "处置责任", "处置时效"], level_rows,
            widths=[14, 54, 28, 40],
            title=f"{ENTITY} · 附件05 调拨异常处置分级矩阵")
wb.save(os.path.join(ATT, "附件05_调拨异常预警与签收闭环规范.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：库存调拨执行状态跟踪底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "调拨跟踪结论总览"
ws_det = wb.create_sheet("调拨单状态明细")
ws_node = wb.create_sheet("节点时效监控")
ws_warn = wb.create_sheet("延期差异预警")
ws_close = wb.create_sheet("签收闭环核对")
ws_wh = wb.create_sheet("仓间调拨汇总")
ws_cls = wb.create_sheet("归集闭合校验")
ws_act = wb.create_sheet("异常处置建议")

DET = "'调拨单状态明细'"
NODE = "'节点时效监控'"
WARN = "'延期差异预警'"
CLOSE = "'签收闭环核对'"
WHS = "'仓间调拨汇总'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 5, 5 + N_ORDERS - 1          # 5..28
W_FIRST, W_LAST = 4, 4 + N_ORDERS - 1          # 4..27
C_FIRST, C_LAST = 4, 4 + N_ORDERS - 1          # 4..27
SNAP = f"{DET}!$B$2"

def dr(col):
    return f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"


def aggregate_orders(items):
    return {
        "count": len(items),
        "qty": sum(o["qty"] for o in items),
        "plan_amt": q2(sum(o["plan_amt"] for o in items)),
        "out_qty": sum(o["out_qty"] or 0 for o in items),
        "out_amt": q2(sum(o["out_amt"] for o in items)),
        "accept_qty": sum(o["accept_qty"] or 0 for o in items),
        "sign_qty": sum(o["sign_qty"] or 0 for o in items),
        "var_amt": q2(sum(o["var_amt"] for o in items)),
    }


def avg2(vals):
    return float(q2(D(sum(vals)) / D(len(vals)))) if vals else 0.0

# ---- Sheet2 调拨单状态明细 ----
det_head = [
    "调拨单号", "调出仓", "调出仓名称", "调入仓", "调入仓名称", "线路标准时效h",
    "SKU", "商品名称", "品类", "计划数量", "单位成本元", "计划调拨金额",
    "审批时间", "出库开始", "出库完成", "出库数量", "到仓时间", "到仓数量",
    "入库完成", "验收数量", "签收时间", "签收数量", "归档时间", "异常结案",
    "当前状态", "出库耗时h", "在途耗时h", "入库耗时h", "签收滞后h",
    "出库延期", "在途延期", "入库延期", "签收延期", "验收差异数量", "差异容差",
    "差异金额", "差异预警", "未闭环差异", "签收闭环状态", "综合预警级别", "异常处置建议"
]
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 库存调拨单状态机明细（{N_ORDERS}张，快照{dt_txt(SNAPSHOT)}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
put(ws_det, 2, 1, "跟踪快照", bold=True)
put(ws_det, 2, 2, SNAPSHOT, fmt=DT_FMT, bold=True)
for c, h in enumerate(det_head, 1):
    put(ws_det, 4, c, h, bold=True, fill=HDR_FILL)
ws_det.row_dimensions[4].height = 36
for i, o in enumerate(orders, D_FIRST):
    vals = [
        o["oid"], o["origin"], WH_NAME[o["origin"]], o["dest"], WH_NAME[o["dest"]], o["lane_h"],
        o["sku"], o["product"], o["cat"], o["qty"], o["unit_cost"],
        (f"=ROUND(J{i}*K{i},2)", o["plan_amt"]),
        o["approval"], o["out_start"], o["out_complete"], o["out_qty"] if o["out_qty"] is not None else None,
        o["arrive"], o["arrive_qty"] if o["arrive_qty"] is not None else None,
        o["inbound"], o["accept_qty"] if o["accept_qty"] is not None else None,
        o["sign"], o["sign_qty"] if o["sign_qty"] is not None else None,
        o["archive"], o["exception_close"],
        (f'=IF(W{i}<>"","已关闭",IF(U{i}<>"","已签收",IF(S{i}<>"","待签收",IF(Q{i}<>"","入库中",IF(O{i}<>"","在途",IF(N{i}<>"","出库中","待出库"))))))', o["status"]),
        (f'=ROUND((IF(O{i}<>"",O{i},$B$2)-M{i})*24,2)', o["out_hours"]),
        (f'=IF(O{i}="",0,ROUND((IF(Q{i}<>"",Q{i},$B$2)-O{i})*24,2))', o["transit_hours"]),
        (f'=IF(Q{i}="",0,ROUND((IF(S{i}<>"",S{i},$B$2)-Q{i})*24,2))', o["inbound_hours"]),
        (f'=IF(S{i}="",0,ROUND((IF(U{i}<>"",U{i},$B$2)-S{i})*24,2))', o["sign_hours"]),
        (f'=IF(Z{i}>{OUT_SLA_H},"触发","未触发")', "触发" if o["out_delay"] else "未触发"),
        (f'=IF(AND(O{i}<>"",AA{i}>F{i}),"触发","未触发")', "触发" if o["transit_delay"] else "未触发"),
        (f'=IF(AND(Q{i}<>"",AB{i}>{INBOUND_SLA_H}),"触发","未触发")', "触发" if o["inbound_delay"] else "未触发"),
        (f'=IF(AND(S{i}<>"",AC{i}>{SIGN_SLA_H}),"触发","未触发")', "触发" if o["sign_delay"] else "未触发"),
        (f'=IF(AND(S{i}<>"",P{i}<>""),T{i}-P{i},0)', o["var_qty"]),
        (f'=IF(P{i}<>"",MAX(2,ROUNDUP(P{i}*0.005,0)),2)', o["var_tol"]),
        (f'=ROUND(AH{i}*K{i},2)', o["var_amt"]),
        (f'=IF(ABS(AH{i})>AI{i},"触发","未触发")', "触发" if o["var_warning"] else "未触发"),
        (f'=IF(AND(AK{i}="触发",X{i}=""),"是","否")', "是" if o["var_unclosed"] else "否"),
        (f'=IF(AND(W{i}<>"",OR(AK{i}="未触发",X{i}<>"")),"已闭环",IF(AL{i}="是","异常未闭环",IF(U{i}<>"","待归档",IF(S{i}<>"","待签收","未达签收"))))', o["closure"]),
        (f'=IF(AL{i}="是","红色",IF(OR(AND(OR(Y{i}="待出库",Y{i}="出库中"),Z{i}>=96),AND(Y{i}="在途",AA{i}>=F{i}*2),AND(Y{i}="入库中",AB{i}>=48),AND(Y{i}="待签收",AC{i}>=24)),"红色",IF(OR(AND(OR(Y{i}="待出库",Y{i}="出库中"),AD{i}="触发"),AND(Y{i}="在途",AE{i}="触发"),AND(Y{i}="入库中",AF{i}="触发"),AND(Y{i}="待签收",AG{i}="触发")),"橙色",IF(AND(AM{i}="待归档",ROUND(($B$2-U{i})*24,2)>24),"黄色","正常"))))', o["level"]),
        (f'=IF(AL{i}="是","冻结闭环，24小时内完成差异复盘与责任认定",IF(AN{i}="红色","升级供应链履约值班经理，4小时内给出恢复计划",IF(AN{i}="橙色","节点责任仓每日督办，下一节点完成后复核",IF(AN{i}="黄色","补齐签收留档与归档凭证，关闭闭环","按标准节奏跟踪"))))', o["advice"]),
    ]
    fmts = {6: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT,
            13: DT_FMT, 14: DT_FMT, 15: DT_FMT, 16: INT_FMT, 17: DT_FMT, 18: INT_FMT,
            19: DT_FMT, 20: INT_FMT, 21: DT_FMT, 22: INT_FMT, 23: DT_FMT, 24: DT_FMT,
            26: HOUR_FMT, 27: HOUR_FMT, 28: HOUR_FMT, 29: HOUR_FMT,
            34: INT_FMT, 35: INT_FMT, 36: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [16, 11, 16, 11, 18, 14, 14, 28, 14, 10, 12, 14,
                   17, 17, 17, 10, 17, 10, 17, 10, 17, 10, 17, 17,
                   10, 11, 11, 11, 11, 10, 10, 10, 10, 12, 10, 12,
                   10, 11, 13, 12, 44])
wrap_all(ws_det, 4)
print("detail sheet done")

# ---- Sheet3 节点时效监控 ----
ws_node.cell(row=1, column=1, value=f"{ENTITY} · 出库/在途/入库/签收节点时效监控").font = TITLE_FONT
ws_node.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
node_head = ["节点", "进入单数", "完成单数", "当前停留单数", "平均耗时h", "最大耗时h", "延期单数", "延期率", "口径"]
for c, h in enumerate(node_head, 1):
    put(ws_node, 3, c, h, bold=True, fill=HDR_FILL)
node_defs = [
    ("出库", "A", "O", "Z", "AD", N_ORDERS, OUT_COMPLETED, N_ORDERS - OUT_COMPLETED,
     [o["out_hours"] for o in orders], delay_counts["out"], N_ORDERS, "审批→出库复核，SLA 48h"),
    ("在途", "O", "Q", "AA", "AE", OUT_COMPLETED, ARRIVED, OUT_COMPLETED - ARRIVED,
     [o["transit_hours"] for o in orders if o["out_complete"]], delay_counts["transit"], OUT_COMPLETED, "出库完成→到仓登记，按线路SLA"),
    ("入库", "Q", "S", "AB", "AF", ARRIVED, INBOUND_DONE, ARRIVED - INBOUND_DONE,
     [o["inbound_hours"] for o in orders if o["arrive"]], delay_counts["inbound"], ARRIVED, "到仓登记→入库验收，SLA 24h"),
    ("签收", "S", "U", "AC", "AG", INBOUND_DONE, SIGNED_REACHED, INBOUND_DONE - SIGNED_REACHED,
     [o["sign_hours"] for o in orders if o["inbound"]], delay_counts["sign"], INBOUND_DONE, "入库验收→签收确认，SLA 12h"),
]
for r, (name, enter_col, done_col, hour_col, flag_col, entered, done, staying, vals, delayed, denom, note) in enumerate(node_defs, 4):
    max_h = max(vals) if vals else 0.0
    avg_h = avg2(vals)
    put(ws_node, r, 1, name)
    if name == "出库":
        enter_f = f"=COUNTA({dr('A')})"
        done_f = f"=COUNTA({dr('O')})"
    elif name == "在途":
        enter_f = f"=COUNTA({dr('O')})"
        done_f = f"=COUNTA({dr('Q')})"
    elif name == "入库":
        enter_f = f"=COUNTA({dr('Q')})"
        done_f = f"=COUNTA({dr('S')})"
    else:
        enter_f = f"=COUNTA({dr('S')})"
        done_f = f"=COUNTA({dr('U')})"
    put(ws_node, r, 2, (enter_f, entered), fmt=INT_FMT)
    put(ws_node, r, 3, (done_f, done), fmt=INT_FMT)
    put(ws_node, r, 4, (f"=B{r}-C{r}", staying), fmt=INT_FMT)
    put(ws_node, r, 5, (f"=ROUND(SUM({dr(hour_col)})/MAX(B{r},1),2)", avg_h), fmt=HOUR_FMT)
    put(ws_node, r, 6, (f"=MAX({dr(hour_col)})", max_h), fmt=HOUR_FMT)
    put(ws_node, r, 7, (f"=COUNTIF({dr(flag_col)},\"触发\")", delayed), fmt=INT_FMT)
    put(ws_node, r, 8, (f"=ROUND(G{r}/MAX(B{r},1),6)", ratio6(delayed, denom)), fmt=PCT6_FMT)
    put(ws_node, r, 9, note)
autowidth(ws_node, [10, 10, 10, 13, 12, 12, 10, 11, 50])

# 状态分布支撑表（供闭合校验引用）
ws_node.cell(row=10, column=1, value="状态机分布（按当前状态归集）").font = TITLE_FONT
ws_node.merge_cells(start_row=10, start_column=1, end_row=10, end_column=9)
stat_head = ["当前状态", "调拨单数", "计划数量", "计划金额", "出库数量", "出库金额", "验收数量", "签收数量", "差异金额"]
for c, h in enumerate(stat_head, 1):
    put(ws_node, 11, c, h, bold=True, fill=HDR_FILL)
for r, st in enumerate(STATUS_ORDER, 12):
    items = [o for o in orders if o["status"] == st]
    a = aggregate_orders(items)
    put(ws_node, r, 1, st)
    put(ws_node, r, 2, (f"=COUNTIF({dr('Y')},A{r})", a["count"]), fmt=INT_FMT)
    put(ws_node, r, 3, (f"=SUMIF({dr('Y')},A{r},{dr('J')})", a["qty"]), fmt=INT_FMT)
    put(ws_node, r, 4, (f"=SUMIF({dr('Y')},A{r},{dr('L')})", a["plan_amt"]), fmt=NUM2_FMT)
    put(ws_node, r, 5, (f"=SUMIF({dr('Y')},A{r},{dr('P')})", a["out_qty"]), fmt=INT_FMT)
    put(ws_node, r, 6, (f"=SUMPRODUCT(({dr('Y')}=A{r})*1,{dr('P')},{dr('K')})", a["out_amt"]), fmt=NUM2_FMT)
    put(ws_node, r, 7, (f"=SUMIF({dr('Y')},A{r},{dr('T')})", a["accept_qty"]), fmt=INT_FMT)
    put(ws_node, r, 8, (f"=SUMIF({dr('Y')},A{r},{dr('V')})", a["sign_qty"]), fmt=INT_FMT)
    put(ws_node, r, 9, (f"=SUMIF({dr('Y')},A{r},{dr('AJ')})", a["var_amt"]), fmt=NUM2_FMT)
tr = 12 + len(STATUS_ORDER)
put(ws_node, tr, 1, "合计", bold=True)
tot_a = aggregate_orders(orders)
for col, cache, fmt in [
    (2, N_ORDERS, INT_FMT), (3, TOTAL_PLAN_QTY, INT_FMT), (4, TOTAL_PLAN_AMT, NUM2_FMT),
    (5, TOTAL_OUT_QTY, INT_FMT), (6, TOTAL_OUT_AMT, NUM2_FMT),
    (7, TOTAL_ACCEPT_QTY, INT_FMT), (8, TOTAL_SIGN_QTY, INT_FMT), (9, TOTAL_VAR_AMT, NUM2_FMT)]:
    letter = get_column_letter(col)
    put(ws_node, tr, col, (f"=SUM({letter}12:{letter}{tr-1})", cache), fmt=fmt, bold=True)
wrap_all(ws_node, 3)
print("node sheet done")

# ---- Sheet4 延期差异预警 ----
ws_warn.cell(row=1, column=1, value=f"{ENTITY} · 调拨延期与差异预警明细（{N_ORDERS}张）").font = TITLE_FONT
ws_warn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
warn_head = ["调拨单号", "当前状态", "出库耗时h", "出库延期", "在途耗时h", "在途延期",
             "入库耗时h", "入库延期", "签收滞后h", "签收延期", "验收差异数量", "差异容差",
             "差异金额", "差异预警", "未闭环差异", "综合预警级别", "处置建议"]
for c, h in enumerate(warn_head, 1):
    put(ws_warn, 3, c, h, bold=True, fill=HDR_FILL)
for idx, o in enumerate(orders):
    r = W_FIRST + idx
    drow = D_FIRST + idx
    refs = [
        ("A", o["oid"]), ("Y", o["status"]), ("Z", o["out_hours"]),
        ("AD", "触发" if o["out_delay"] else "未触发"),
        ("AA", o["transit_hours"]), ("AE", "触发" if o["transit_delay"] else "未触发"),
        ("AB", o["inbound_hours"]), ("AF", "触发" if o["inbound_delay"] else "未触发"),
        ("AC", o["sign_hours"]), ("AG", "触发" if o["sign_delay"] else "未触发"),
        ("AH", o["var_qty"]), ("AI", o["var_tol"]), ("AJ", o["var_amt"]),
        ("AK", "触发" if o["var_warning"] else "未触发"),
        ("AL", "是" if o["var_unclosed"] else "否"),
        ("AN", o["level"]), ("AO", o["advice"]),
    ]
    for col, (src, cache) in enumerate(refs, 1):
        fmt = None
        if col in {3, 5, 7, 9}:
            fmt = HOUR_FMT
        elif col in {11, 12}:
            fmt = INT_FMT
        elif col == 13:
            fmt = NUM2_FMT
        put(ws_warn, r, col, (f"={DET}!{src}{drow}", cache), fmt=fmt)
summary_r = W_LAST + 2
put(ws_warn, summary_r, 1, "延期预警实例合计", bold=True)
put(ws_warn, summary_r, 2,
    (f"=COUNTIF(D{W_FIRST}:D{W_LAST},\"触发\")+COUNTIF(F{W_FIRST}:F{W_LAST},\"触发\")+COUNTIF(H{W_FIRST}:H{W_LAST},\"触发\")+COUNTIF(J{W_FIRST}:J{W_LAST},\"触发\")",
     DELAY_INSTANCES), fmt=INT_FMT, bold=True)
put(ws_warn, summary_r + 1, 1, "差异预警单数", bold=True)
put(ws_warn, summary_r + 1, 2, (f"=COUNTIF(N{W_FIRST}:N{W_LAST},\"触发\")", VAR_WARN_COUNT), fmt=INT_FMT, bold=True)
put(ws_warn, summary_r + 2, 1, "未闭环差异单数", bold=True)
put(ws_warn, summary_r + 2, 2, (f"=COUNTIF(O{W_FIRST}:O{W_LAST},\"是\")", VAR_UNCLOSED_COUNT), fmt=INT_FMT, bold=True)
# 综合预警分布支撑表（供闭合校验引用）
lev_head_row = summary_r + 4
ws_warn.cell(row=lev_head_row - 1, column=1, value="综合预警级别分布（按最高活动风险归集）").font = TITLE_FONT
ws_warn.merge_cells(start_row=lev_head_row - 1, start_column=1, end_row=lev_head_row - 1, end_column=9)
lev_head = ["综合预警级别", "调拨单数", "计划数量", "计划金额", "出库数量", "出库金额", "验收数量", "签收数量", "差异金额"]
for c, h in enumerate(lev_head, 1):
    put(ws_warn, lev_head_row, c, h, bold=True, fill=HDR_FILL)
LEVEL_FIRST = lev_head_row + 1
for r, lv in enumerate(LEVEL_ORDER, LEVEL_FIRST):
    items = [o for o in orders if o["level"] == lv]
    a = aggregate_orders(items)
    put(ws_warn, r, 1, lv)
    put(ws_warn, r, 2, (f"=COUNTIF({dr('AN')},A{r})", a["count"]), fmt=INT_FMT)
    put(ws_warn, r, 3, (f"=SUMIF({dr('AN')},A{r},{dr('J')})", a["qty"]), fmt=INT_FMT)
    put(ws_warn, r, 4, (f"=SUMIF({dr('AN')},A{r},{dr('L')})", a["plan_amt"]), fmt=NUM2_FMT)
    put(ws_warn, r, 5, (f"=SUMIF({dr('AN')},A{r},{dr('P')})", a["out_qty"]), fmt=INT_FMT)
    put(ws_warn, r, 6, (f"=SUMPRODUCT(({dr('AN')}=A{r})*1,{dr('P')},{dr('K')})", a["out_amt"]), fmt=NUM2_FMT)
    put(ws_warn, r, 7, (f"=SUMIF({dr('AN')},A{r},{dr('T')})", a["accept_qty"]), fmt=INT_FMT)
    put(ws_warn, r, 8, (f"=SUMIF({dr('AN')},A{r},{dr('V')})", a["sign_qty"]), fmt=INT_FMT)
    put(ws_warn, r, 9, (f"=SUMIF({dr('AN')},A{r},{dr('AJ')})", a["var_amt"]), fmt=NUM2_FMT)
LEVEL_LAST = LEVEL_FIRST + len(LEVEL_ORDER) - 1
tr = LEVEL_LAST + 1
put(ws_warn, tr, 1, "合计", bold=True)
for col, cache, fmt in [
    (2, N_ORDERS, INT_FMT), (3, TOTAL_PLAN_QTY, INT_FMT), (4, TOTAL_PLAN_AMT, NUM2_FMT),
    (5, TOTAL_OUT_QTY, INT_FMT), (6, TOTAL_OUT_AMT, NUM2_FMT),
    (7, TOTAL_ACCEPT_QTY, INT_FMT), (8, TOTAL_SIGN_QTY, INT_FMT), (9, TOTAL_VAR_AMT, NUM2_FMT)]:
    letter = get_column_letter(col)
    put(ws_warn, tr, col, (f"=SUM({letter}{LEVEL_FIRST}:{letter}{LEVEL_LAST})", cache), fmt=fmt, bold=True)
autowidth(ws_warn, [16, 10, 11, 10, 11, 10, 11, 10, 11, 10, 12, 10, 12, 10, 11, 12, 44])
wrap_all(ws_warn, 3)
print("warning sheet done")

# ---- Sheet5 签收闭环核对 ----
ws_close.cell(row=1, column=1, value=f"{ENTITY} · 调拨签收闭环核对（{N_ORDERS}张）").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
close_head = ["调拨单号", "当前状态", "计划数量", "计划金额", "出库数量", "出库金额",
              "验收数量", "验收金额", "签收数量", "签收金额", "验收差异数量", "差异金额",
              "闭环状态", "签收完成", "签收后未归档小时", "闭环判定"]
for c, h in enumerate(close_head, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)
for idx, o in enumerate(orders):
    r = C_FIRST + idx
    drow = D_FIRST + idx
    archive_lag = round((SNAPSHOT - o["sign"]).total_seconds() / 3600, 2) if o["sign"] and not o["archive"] else 0.0
    verdict = "闭环" if o["closure"] == "已闭环" else ("异常" if o["closure"] == "异常未闭环" else ("待归档" if o["closure"] == "待归档" else "未闭环"))
    vals = [
        (f"={DET}!A{drow}", o["oid"]),
        (f"={DET}!Y{drow}", o["status"]),
        (f"={DET}!J{drow}", o["qty"]),
        (f"={DET}!L{drow}", o["plan_amt"]),
        (f"=IF({DET}!P{drow}=\"\",0,{DET}!P{drow})", o["out_qty"] or 0),
        (f"=E{r}*{DET}!K{drow}", o["out_amt"]),
        (f"=IF({DET}!T{drow}=\"\",0,{DET}!T{drow})", o["accept_qty"] or 0),
        (f"=G{r}*{DET}!K{drow}", o["accept_amt"]),
        (f"=IF({DET}!V{drow}=\"\",0,{DET}!V{drow})", o["sign_qty"] or 0),
        (f"=I{r}*{DET}!K{drow}", o["sign_amt"]),
        (f"={DET}!AH{drow}", o["var_qty"]),
        (f"={DET}!AJ{drow}", o["var_amt"]),
        (f"={DET}!AM{drow}", o["closure"]),
        (f"=IF(I{r}>0,\"是\",\"否\")", "是" if o["sign_qty"] else "否"),
        (f"=IF(AND({DET}!U{drow}<>\"\",{DET}!W{drow}=\"\"),ROUND(({DET}!$B$2-{DET}!U{drow})*24,2),0)", archive_lag),
        (f"=IF(M{r}=\"已闭环\",\"闭环\",IF(M{r}=\"异常未闭环\",\"异常\",IF(M{r}=\"待归档\",\"待归档\",\"未闭环\")))", verdict),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: NUM2_FMT,
            9: INT_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: NUM2_FMT, 15: HOUR_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_close, r, col, val, fmt=fmts.get(col))
tr = C_LAST + 1
put(ws_close, tr, 1, "合计", bold=True)
for col, cache, fmt in [
    (3, TOTAL_PLAN_QTY, INT_FMT), (4, TOTAL_PLAN_AMT, NUM2_FMT),
    (5, TOTAL_OUT_QTY, INT_FMT), (6, TOTAL_OUT_AMT, NUM2_FMT),
    (7, TOTAL_ACCEPT_QTY, INT_FMT), (8, TOTAL_ACCEPT_AMT, NUM2_FMT),
    (9, TOTAL_SIGN_QTY, INT_FMT), (10, TOTAL_SIGN_AMT, NUM2_FMT),
    (11, TOTAL_VAR_QTY, INT_FMT), (12, TOTAL_VAR_AMT, NUM2_FMT)]:
    letter = get_column_letter(col)
    put(ws_close, tr, col, (f"=SUM({letter}{C_FIRST}:{letter}{C_LAST})", cache), fmt=fmt, bold=True)
# 闭环状态摘要
sumrow = tr + 2
ws_close.cell(row=sumrow, column=1, value="闭环状态摘要").font = TITLE_FONT
ws_close.merge_cells(start_row=sumrow, start_column=1, end_row=sumrow, end_column=4)
for c, h in enumerate(["闭环状态", "调拨单数", "占比", "说明"], 1):
    put(ws_close, sumrow + 1, c, h, bold=True, fill=HDR_FILL)
closure_notes = {
    "已闭环": "归档完成且差异处置满足规则",
    "待归档": "已签收但归档凭证未齐",
    "待签收": "验收完成但签收确认未完成",
    "异常未闭环": "差异预警未结案",
    "未达签收": "尚未完成入库验收",
}
for rr, st in enumerate(CLOSURE_ORDER, sumrow + 2):
    put(ws_close, rr, 1, st)
    put(ws_close, rr, 2, (f"=COUNTIF(M{C_FIRST}:M{C_LAST},A{rr})", closure_count[st]), fmt=INT_FMT)
    put(ws_close, rr, 3, (f"=ROUND(B{rr}/MAX(SUM(B{sumrow+2}:B{sumrow+1+len(CLOSURE_ORDER)}),1),6)",
                          ratio6(closure_count[st], N_ORDERS)), fmt=PCT6_FMT)
    put(ws_close, rr, 4, closure_notes[st])
autowidth(ws_close, [16, 10, 10, 13, 10, 13, 10, 13, 10, 13, 12, 12, 13, 10, 16, 10])
wrap_all(ws_close, 3)
print("closure sheet done")

# ---- Sheet6 仓间调拨汇总 ----
ws_wh.cell(row=1, column=1, value=f"{ENTITY} · 仓间调拨汇总（调出/调入双口径）").font = TITLE_FONT
ws_wh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
wh_head = ["仓库编码", "仓库名称", "调拨单数", "计划数量", "计划金额", "出库数量", "出库金额",
           "验收数量", "签收数量", "差异金额", "红色预警单数", "已闭环单数"]

def write_wh_table(start_row, key_col, title):
    ws_wh.cell(row=start_row, column=1, value=title).font = TITLE_FONT
    ws_wh.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(wh_head))
    hr = start_row + 1
    for c, h in enumerate(wh_head, 1):
        put(ws_wh, hr, c, h, bold=True, fill=HDR_FILL)
    first = hr + 1
    for r, w in enumerate(WAREHOUSES, first):
        code = w[0]
        items = [o for o in orders if (o["origin"] if key_col == "B" else o["dest"]) == code]
        a = aggregate_orders(items)
        red_n = sum(1 for o in items if o["level"] == "红色")
        closed_n = sum(1 for o in items if o["closure"] == "已闭环")
        put(ws_wh, r, 1, code)
        put(ws_wh, r, 2, w[1])
        put(ws_wh, r, 3, (f"=COUNTIF({dr(key_col)},A{r})", a["count"]), fmt=INT_FMT)
        put(ws_wh, r, 4, (f"=SUMIF({dr(key_col)},A{r},{dr('J')})", a["qty"]), fmt=INT_FMT)
        put(ws_wh, r, 5, (f"=SUMIF({dr(key_col)},A{r},{dr('L')})", a["plan_amt"]), fmt=NUM2_FMT)
        put(ws_wh, r, 6, (f"=SUMIF({dr(key_col)},A{r},{dr('P')})", a["out_qty"]), fmt=INT_FMT)
        put(ws_wh, r, 7, (f"=SUMPRODUCT(({dr(key_col)}=A{r})*1,{dr('P')},{dr('K')})", a["out_amt"]), fmt=NUM2_FMT)
        put(ws_wh, r, 8, (f"=SUMIF({dr(key_col)},A{r},{dr('T')})", a["accept_qty"]), fmt=INT_FMT)
        put(ws_wh, r, 9, (f"=SUMIF({dr(key_col)},A{r},{dr('V')})", a["sign_qty"]), fmt=INT_FMT)
        put(ws_wh, r, 10, (f"=SUMIF({dr(key_col)},A{r},{dr('AJ')})", a["var_amt"]), fmt=NUM2_FMT)
        put(ws_wh, r, 11, (f"=COUNTIFS({dr(key_col)},A{r},{dr('AN')},\"红色\")", red_n), fmt=INT_FMT)
        put(ws_wh, r, 12, (f"=COUNTIFS({dr(key_col)},A{r},{dr('AM')},\"已闭环\")", closed_n), fmt=INT_FMT)
    last = first + len(WAREHOUSES) - 1
    tr = last + 1
    put(ws_wh, tr, 1, "合计", bold=True)
    put(ws_wh, tr, 2, "—", bold=True)
    total_closed = closure_count["已闭环"]
    total_red = level_count["红色"]
    for col, cache, fmt in [
        (3, N_ORDERS, INT_FMT), (4, TOTAL_PLAN_QTY, INT_FMT), (5, TOTAL_PLAN_AMT, NUM2_FMT),
        (6, TOTAL_OUT_QTY, INT_FMT), (7, TOTAL_OUT_AMT, NUM2_FMT),
        (8, TOTAL_ACCEPT_QTY, INT_FMT), (9, TOTAL_SIGN_QTY, INT_FMT),
        (10, TOTAL_VAR_AMT, NUM2_FMT), (11, total_red, INT_FMT), (12, total_closed, INT_FMT)]:
        letter = get_column_letter(col)
        put(ws_wh, tr, col, (f"=SUM({letter}{first}:{letter}{last})", cache), fmt=fmt, bold=True)
    return first, last, tr

ORIGIN_FIRST, ORIGIN_LAST, ORIGIN_TOTAL = write_wh_table(3, "B", "调出仓口径汇总")
DEST_START = ORIGIN_TOTAL + 2
DEST_FIRST, DEST_LAST, DEST_TOTAL = write_wh_table(DEST_START, "D", "调入仓口径汇总")
autowidth(ws_wh, [12, 18, 10, 11, 14, 11, 14, 11, 11, 12, 13, 12])
wrap_all(ws_wh, 3)
print("warehouse sheet done")

# ---- Sheet7 归集闭合校验 ----
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 库存调拨归集闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
cls_head = ["校验项目", "明细层", "状态层", "调出仓层", "调入仓层", "预警层级层", "最大绝对差", "判定"]
for c, h in enumerate(cls_head, 1):
    put(ws_cls, 3, c, h, bold=True, fill=HDR_FILL)
STATUS_FIRST, STATUS_LAST = 12, 18
# 指标映射：状态层/仓层/预警层列号均按各自支撑表设计
metric_defs = [
    ("调拨单数", f"=COUNTA({dr('A')})", 2, 3, 2, N_ORDERS, INT_FMT),
    ("计划数量", f"=SUM({dr('J')})", 3, 4, 3, TOTAL_PLAN_QTY, INT_FMT),
    ("计划调拨金额", f"=SUM({dr('L')})", 4, 5, 4, TOTAL_PLAN_AMT, NUM2_FMT),
    ("出库数量", f"=SUM({CLOSE}!$E${C_FIRST}:$E${C_LAST})", 5, 6, 5, TOTAL_OUT_QTY, INT_FMT),
    ("出库金额", f"=SUM({CLOSE}!$F${C_FIRST}:$F${C_LAST})", 6, 7, 6, TOTAL_OUT_AMT, NUM2_FMT),
    ("验收数量", f"=SUM({CLOSE}!$G${C_FIRST}:$G${C_LAST})", 7, 8, 7, TOTAL_ACCEPT_QTY, INT_FMT),
    ("签收数量", f"=SUM({CLOSE}!$I${C_FIRST}:$I${C_LAST})", 8, 9, 8, TOTAL_SIGN_QTY, INT_FMT),
    ("差异金额", f"=SUM({dr('AJ')})", 9, 10, 9, TOTAL_VAR_AMT, NUM2_FMT),
]
for idx, (name, detail_f, st_col, wh_col, lv_col, cache, fmt) in enumerate(metric_defs, 4):
    st_letter = get_column_letter(st_col)
    wh_letter = get_column_letter(wh_col)
    lv_letter = get_column_letter(lv_col)
    put(ws_cls, idx, 1, name)
    put(ws_cls, idx, 2, (detail_f, cache), fmt=fmt)
    put(ws_cls, idx, 3, (f"=SUM({NODE}!${st_letter}${STATUS_FIRST}:${st_letter}${STATUS_LAST})", cache), fmt=fmt)
    put(ws_cls, idx, 4, (f"=SUM({WHS}!${wh_letter}${ORIGIN_FIRST}:${wh_letter}${ORIGIN_LAST})", cache), fmt=fmt)
    put(ws_cls, idx, 5, (f"=SUM({WHS}!${wh_letter}${DEST_FIRST}:${wh_letter}${DEST_LAST})", cache), fmt=fmt)
    put(ws_cls, idx, 6, (f"=SUM({WARN}!${lv_letter}${LEVEL_FIRST}:${lv_letter}${LEVEL_LAST})", cache), fmt=fmt)
    put(ws_cls, idx, 7, (f"=ROUND(MAX(ABS(B{idx}-C{idx}),ABS(B{idx}-D{idx}),ABS(B{idx}-E{idx}),ABS(B{idx}-F{idx})),2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws_cls, idx, 8, (f"=IF(G{idx}=0,\"闭合\",\"不闭合\")", "闭合"))
CLS_FIRST, CLS_LAST = 4, 4 + len(metric_defs) - 1
autowidth(ws_cls, [18, 15, 15, 15, 15, 15, 13, 10])
wrap_all(ws_cls, 3)
print("closure validation sheet done")

# ---- Sheet1 调拨跟踪结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 库存调拨执行状态跟踪结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("跟踪快照", SNAPSHOT, "时间", "2026-04-15 18:00，统一 CST"),
    ("调拨单数", (f"=COUNTA({dr('A')})", N_ORDERS), "张", "附件03调拨单主数据"),
    ("节点事件流水数", N_EVENTS, "条", "附件04事件流水输入事实"),
    ("计划调拨数量", (f"=SUM({dr('J')})", TOTAL_PLAN_QTY), "件", "24张调拨单计划数量合计"),
    ("计划调拨金额", (f"=SUM({dr('L')})", TOTAL_PLAN_AMT), "元", "计划数量×单位进货成本"),
    ("出库完成单数", (f"=COUNTA({dr('O')})", OUT_COMPLETED), "张", "存在出库复核完成事件"),
    ("出库完成率", ("=ROUND(B9/MAX(B5,1),6)", ratio6(OUT_COMPLETED, N_ORDERS)), "比例", "出库完成单数÷调拨单数"),
    ("到仓单数", (f"=COUNTA({dr('Q')})", ARRIVED), "张", "存在到仓登记事件"),
    ("到仓率", ("=ROUND(B11/MAX(B5,1),6)", ratio6(ARRIVED, N_ORDERS)), "比例", "到仓单数÷调拨单数"),
    ("入库验收单数", (f"=COUNTA({dr('S')})", INBOUND_DONE), "张", "存在入库验收完成事件"),
    ("验收完成率", ("=ROUND(B13/MAX(B5,1),6)", ratio6(INBOUND_DONE, N_ORDERS)), "比例", "入库验收单数÷调拨单数"),
    ("签收单数", (f"=COUNTA({dr('U')})", SIGNED_REACHED), "张", "存在签收确认事件"),
    ("签收完成率", ("=ROUND(B15/MAX(B5,1),6)", ratio6(SIGNED_REACHED, N_ORDERS)), "比例", "签收单数÷调拨单数"),
    ("已闭环单数", (f"=COUNTIF({dr('AM')},\"已闭环\")", closure_count["已闭环"]), "张", "归档完成且差异处置满足规则"),
    ("签收闭环率", ("=ROUND(B17/MAX(B15,1),6)", ratio6(closure_count["已闭环"], SIGNED_REACHED)), "比例", "已闭环单数÷签收单数"),
    ("出库延期单数", (f"=COUNTIF({dr('AD')},\"触发\")", delay_counts["out"]), "张", "审批→出库复核>48h"),
    ("在途延期单数", (f"=COUNTIF({dr('AE')},\"触发\")", delay_counts["transit"]), "张", "出库→到仓>线路标准时效"),
    ("入库延期单数", (f"=COUNTIF({dr('AF')},\"触发\")", delay_counts["inbound"]), "张", "到仓→验收>24h"),
    ("签收延期单数", (f"=COUNTIF({dr('AG')},\"触发\")", delay_counts["sign"]), "张", "验收→签收>12h"),
    ("延期预警实例合计", ("=SUM(B19:B22)", DELAY_INSTANCES), "个", "四类延期实例可加总，同一单可触发多类"),
    ("差异预警单数", (f"=COUNTIF({dr('AK')},\"触发\")", VAR_WARN_COUNT), "张", "ABS(验收差异)>差异容差"),
    ("未闭环差异单数", (f"=COUNTIF({dr('AL')},\"是\")", VAR_UNCLOSED_COUNT), "张", "差异预警触发且无异常结案"),
    ("红色预警单数", (f"=COUNTIF({dr('AN')},\"红色\")", level_count["红色"]), "张", "未闭环差异或当前节点≥2倍SLA"),
    ("橙色预警单数", (f"=COUNTIF({dr('AN')},\"橙色\")", level_count["橙色"]), "张", "当前节点延期未达2倍SLA"),
    ("黄色预警单数", (f"=COUNTIF({dr('AN')},\"黄色\")", level_count["黄色"]), "张", "已签收待归档"),
    ("正常单数", (f"=COUNTIF({dr('AN')},\"正常\")", level_count["正常"]), "张", "无活动预警"),
    ("验收差异净额合计", (f"=SUM({dr('AJ')})", TOTAL_VAR_AMT), "元", "正负差异按符号净额汇总"),
    ("验收差异绝对金额合计", (f"=SUMPRODUCT(ABS({dr('AJ')}))", TOTAL_ABS_VAR_AMT), "元", "正负差异按绝对值汇总"),
    ("最大归集闭合差", (f"=MAX({CLS}!$G${CLS_FIRST}:$G${CLS_LAST})", Decimal("0")), "元/件/张", "八项指标五层归集差异最大值"),
    ("全部闭合", ("=IF(B32=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("边界判例数", len(BOUNDARY_CASES), "项", "恰=48h出库、恰=24h入库、恰=容差差异"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2:
            if ri == 4:
                fmt = DT_FMT
            elif ri in {10, 12, 14, 16, 18}:
                fmt = PCT6_FMT
            elif isinstance(val, tuple) and isinstance(val[1], Decimal):
                fmt = NUM2_FMT
            elif isinstance(val, tuple) and isinstance(val[1], (int, float)):
                fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 18, 10, 64])
wrap_all(ws, 3)
print("summary sheet done")

# ---- Sheet8 异常处置建议 ----
ws = ws_act
ws.cell(row=1, column=1, value=f"{ENTITY} · 库存调拨异常处置建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
act_head = ["调拨单号", "当前状态", "综合预警级别", "核心问题", "责任方", "处置动作", "响应时限", "验收口径", "复盘证据"]
for c, h in enumerate(act_head, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

def issue_text(o):
    if o["var_unclosed"]:
        return f"验收差异{o['var_qty']}件，差异金额{money(o['var_amt'])}元，异常未结案"
    if o["status"] in {"待出库", "出库中"} and o["out_delay"]:
        return f"出库节点停留{o['out_hours']:.2f}小时，超过{OUT_SLA_H}小时SLA"
    if o["status"] == "在途" and o["transit_delay"]:
        return f"在途停留{o['transit_hours']:.2f}小时，超过线路{o['lane_h']}小时SLA"
    if o["status"] == "入库中" and o["inbound_delay"]:
        return f"入库节点停留{o['inbound_hours']:.2f}小时，超过{INBOUND_SLA_H}小时SLA"
    if o["status"] == "待签收" and o["sign_delay"]:
        return f"验收后{o['sign_hours']:.2f}小时未签收，超过{SIGN_SLA_H}小时SLA"
    if o["closure"] == "待归档":
        lag = round((SNAPSHOT - o["sign"]).total_seconds() / 3600, 2)
        return f"签收后{lag:.2f}小时未归档，超过{ARCHIVE_SLA_H}小时SLA"
    return "无活动异常"

attention = [o for o in orders if o["level"] != "正常"]
level_rank = {"红色": 0, "橙色": 1, "黄色": 2, "正常": 3}
attention.sort(key=lambda o: (level_rank[o["level"]], o["oid"]))
owner_map = {
    "红色": "供应链履约值班经理",
    "橙色": "节点责任仓主管",
    "黄色": "调入仓库存控制专员",
}
sla_map = {"红色": "4小时", "橙色": "24小时", "黄色": "24小时"}
accept_map = {
    "红色": "恢复计划、责任认定与下一节点时间戳齐全",
    "橙色": "下一节点完成且延期原因录入",
    "黄色": "归档凭证补齐且闭环状态变为已闭环",
}
for idx, o in enumerate(attention):
    r = 4 + idx
    drow = D_FIRST + orders.index(o)
    put(ws, r, 1, (f"={DET}!A{drow}", o["oid"]))
    put(ws, r, 2, (f"={DET}!Y{drow}", o["status"]))
    put(ws, r, 3, (f"={DET}!AN{drow}", o["level"]))
    put(ws, r, 4, issue_text(o))
    put(ws, r, 5, owner_map[o["level"]])
    put(ws, r, 6, (f"={DET}!AO{drow}", o["advice"]))
    put(ws, r, 7, sla_map[o["level"]])
    put(ws, r, 8, accept_map[o["level"]])
    put(ws, r, 9, f"附件04事件流水/{o['oid']}；交付物状态明细第{drow}行")
ACT_LAST = 4 + len(attention) - 1
matrix_row = ACT_LAST + 3
ws.cell(row=matrix_row, column=1, value="处置纪律").font = TITLE_FONT
ws.merge_cells(start_row=matrix_row, start_column=1, end_row=matrix_row, end_column=9)
discipline = [
    ["先止损", "红色单先冻结闭环与再次发运，避免差异或延期继续放大"],
    ["再恢复", "橙色单以恢复下一节点为主，完成后必须回填原因与时间戳"],
    ["后闭环", "黄色单只补归档凭证，不得倒签签收时间或修改验收数量"],
    ["留证据", "所有处置必须能回查附件04事件流水与异常结案单"],
]
for rr, row in enumerate(discipline, matrix_row + 1):
    if isinstance(row, list):
        put(ws, rr, 1, row[0], bold=True)
        put(ws, rr, 2, row[1])
    else:
        # 防御性分支，正常不会进入
        put(ws, rr, 1, row)
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=9)
autowidth(ws, [16, 10, 12, 46, 22, 44, 10, 42, 42])
wrap_all(ws, 3)
print("action sheet done")

# ============================================================
# 十、保存交付物并做公式缓存回读与语义复核
# ============================================================
deliv_name = "棉朵BloomBaby_库存调拨执行状态跟踪底稿.xlsx"
deliv_path = os.path.join(DEL, deliv_name)
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
errors = []
ws_dv = wbv["调拨单状态明细"]
ws_nv = wbv["节点时效监控"]
ws_wv = wbv["延期差异预警"]
ws_cv = wbv["签收闭环核对"]
ws_hv = wbv["仓间调拨汇总"]
ws_kv = wbv["归集闭合校验"]
ws_uv = wbv["调拨跟踪结论总览"]
ws_av = wbv["异常处置建议"]

# 1) 明细行数、关键金额与数量
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_ORDERS:
    errors.append(f"状态明细行数 {n_rows} != {N_ORDERS}")
sum_plan = q2(sum(D(ws_dv.cell(row=i, column=12).value or 0) for i in range(D_FIRST, D_LAST + 1)))
if sum_plan != TOTAL_PLAN_AMT:
    errors.append(f"明细计划金额 {sum_plan} != {TOTAL_PLAN_AMT}")
sum_var = q2(sum(D(ws_dv.cell(row=i, column=36).value or 0) for i in range(D_FIRST, D_LAST + 1)))
if sum_var != TOTAL_VAR_AMT:
    errors.append(f"明细差异金额 {sum_var} != {TOTAL_VAR_AMT}")
# 2) 状态分布计数
for r, st in enumerate(STATUS_ORDER, 12):
    if ws_nv.cell(row=r, column=2).value != status_count[st]:
        errors.append(f"状态{st}计数 {ws_nv.cell(row=r, column=2).value} != {status_count[st]}")
# 3) 预警分布计数
for r, lv in enumerate(LEVEL_ORDER, LEVEL_FIRST):
    if ws_wv.cell(row=r, column=2).value != level_count[lv]:
        errors.append(f"预警{lv}计数 {ws_wv.cell(row=r, column=2).value} != {level_count[lv]}")
# 4) 仓间汇总调出/调入合计
if ws_hv.cell(row=ORIGIN_TOTAL, column=5).value != float(TOTAL_PLAN_AMT):
    errors.append("调出仓层计划金额合计不符")
if ws_hv.cell(row=DEST_TOTAL, column=5).value != float(TOTAL_PLAN_AMT):
    errors.append("调入仓层计划金额合计不符")
# 5) 归集闭合差全零
for i in range(CLS_FIRST, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.000001"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 6) 总览关键值
summary_checks = [
    (5, N_ORDERS), (6, N_EVENTS), (7, TOTAL_PLAN_QTY), (8, TOTAL_PLAN_AMT),
    (9, OUT_COMPLETED), (11, ARRIVED), (13, INBOUND_DONE), (15, SIGNED_REACHED),
    (17, closure_count["已闭环"]), (23, DELAY_INSTANCES), (24, VAR_WARN_COUNT),
    (25, VAR_UNCLOSED_COUNT), (26, level_count["红色"]), (32, Decimal("0")),
]
for rr, exp in summary_checks:
    v = ws_uv.cell(row=rr, column=2).value
    if isinstance(exp, Decimal):
        ok = v is not None and abs(D(v) - exp) <= Decimal("0.000001")
    else:
        ok = v == exp
    if not ok:
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 7) 异常处置清单覆盖全部非正常单
n_attention = sum(1 for i in range(4, ACT_LAST + 1) if ws_av.cell(row=i, column=1).value)
if n_attention != len(attention):
    errors.append(f"异常处置行数 {n_attention} != {len(attention)}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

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
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
print("formula nodes:", formula_nodes)

# ============================================================
# 十一、spec.json（P2 meta_hit=false，答案内容由真实计算值填充）
# ============================================================
att_names = [
    "附件01_库存调拨跟踪任务总账.xlsx",
    "附件02_调拨单状态机与节点口径.xlsx",
    "附件03_调拨单主数据台账.xlsx",
    "附件04_调拨节点事件流水.xlsx",
    "附件05_调拨异常预警与签收闭环规范.xlsx",
]
out_delay_orders = "、".join(o["oid"] for o in orders if o["out_delay"])
transit_delay_orders = "、".join(o["oid"] for o in orders if o["transit_delay"])
inbound_delay_orders = "、".join(o["oid"] for o in orders if o["inbound_delay"])
sign_delay_orders = "、".join(o["oid"] for o in orders if o["sign_delay"])
var_warning_orders = "、".join(o["oid"] for o in orders if o["var_warning"])
var_unclosed_orders = "、".join(o["oid"] for o in orders if o["var_unclosed"])
red_orders = "、".join(o["oid"] for o in orders if o["level"] == "红色")
orange_orders = "、".join(o["oid"] for o in orders if o["level"] == "橙色")
yellow_orders = "、".join(o["oid"] for o in orders if o["level"] == "黄色")
status_txt = "、".join(f"{k}{v}张" for k, v in status_count.items())
closure_txt = "、".join(f"{k}{v}张" for k, v in closure_count.items())
level_txt = "、".join(f"{k}{v}张" for k, v in level_count.items())

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）供应链计划部与仓储运营部联合跟踪组的资深库存调拨执行跟踪专家。公司以2026-04-15 18:00为统一快照，对2026-03-16以来审批通过的24张跨仓库存调拨单执行状态跟踪。请仅依据附件01-05独立完成测算，不要使用外部资料。

必须完成的工作：
1. 按附件02状态机逐单判定当前状态：待出库、出库中、在途、入库中、待签收、已签收、已关闭；状态只能沿审批→出库→在途→入库→签收→关闭推进，异常作为预警与闭环属性叠加。
2. 核验附件03的24张调拨单主数据与附件04的117条节点事件流水，按调拨单号对齐审批、出库开始、出库复核完成、到仓登记、入库验收完成、签收确认、闭环归档与异常结案时间。
3. 计算计划调拨金额=计划数量×单位进货成本，出库/验收/签收金额=对应数量×单位进货成本，金额全部用Decimal+ROUND_HALF_UP保留2位。
4. 计算四类节点耗时：出库=审批通过→出库复核完成；在途=出库复核完成→到仓登记；入库=到仓登记→入库验收完成；签收滞后=入库验收完成→签收确认。节点未完成时以2026-04-15 18:00快照计算当前停留时长。
5. 执行延期预警：出库>48小时、在途>线路标准时效、入库>24小时、签收>12小时才触发；恰等于阈值不触发。
6. 执行验收差异预警：验收差异数量=验收合格数量-出库数量，差异容差=max(2件,出库数量×0.5%向上取整)，ABS(差异数量)>容差才触发；差异金额=差异数量×单位进货成本。
7. 判定签收闭环状态：已闭环、待归档、待签收、异常未闭环、未达签收；差异预警触发且无异常结案事件时必须判异常未闭环。
8. 按附件05矩阵输出综合预警级别（红色/橙色/黄色/正常）与异常处置建议，红色/橙色/黄色必须给出责任方、响应时限与验收口径。
9. 做归集闭合校验：调拨单数、计划数量、计划调拨金额、出库数量、出库金额、验收数量、签收数量、差异金额八项指标，在明细层、状态层、调出仓层、调入仓层、预警层级层五个归集层级间逐级加总，最大绝对差必须为0。
10. 覆盖边界判例：出库耗时恰=48.00小时不触发、入库耗时恰=24.00小时不触发、验收差异恰=容差不触发，以及差异已结案后可闭环判例。

交付物必须是单一Excel工作簿，包含调拨跟踪结论总览、调拨单状态明细、节点时效监控、延期差异预警、签收闭环核对、仓间调拨汇总、归集闭合校验、异常处置建议8张工作表；关键计算使用真实Excel公式并保留可回读缓存值。"""

steps = [
    "读取附件01任务总账、仓网与线路时效，锁定快照2026-04-15 18:00、24张调拨单、8个仓库、8条线路和四类SLA口径。",
    "读取附件02状态机与节点事件口径，建立待出库→出库中→在途→入库中→待签收→已签收→已关闭的唯一推进链。",
    "读取附件03调拨单主数据与附件04节点事件流水，按调拨单号对齐117条事件，复核每张单审批、出库、到仓、验收、签收、归档与异常结案时间。",
    "逐单计算计划金额、节点耗时、当前状态；未完成节点用快照时间计算当前停留时长，已完成节点用实际完成时长。",
    "按严格大于口径执行出库/在途/入库/签收延期预警，按max(2件,0.5%)容差执行验收差异预警，并计算差异金额。",
    "判定签收闭环状态与综合预警级别，输出红色/橙色/黄色异常处置建议、责任方、响应时限和验收口径。",
    "按状态、调出仓、调入仓、预警层级四个维度归集，校验八项指标五层闭合，形成8表Excel跟踪底稿并复核公式缓存。",
]

golden = f"""《{deliv_name}》目标结论

一、总体结论
截至2026-04-15 18:00，本次跟踪覆盖24张跨仓库存调拨单、117条节点事件流水、8个仓库与8条调拨线路。计划调拨数量5,045件，计划调拨金额{money(TOTAL_PLAN_AMT)}元；已完成出库20张，出库完成率83.333300%；已到仓16张，到仓率66.666700%；已完成入库验收14张，验收完成率58.333300%；已签收12张，签收完成率50.000000%。出库数量合计3,935件、出库金额{money(TOTAL_OUT_AMT)}元；验收数量2,934件、验收金额{money(TOTAL_ACCEPT_AMT)}元；签收数量2,556件、签收金额{money(TOTAL_SIGN_AMT)}元。

二、状态机结论
24张调拨单当前状态分布为：{status_txt}。状态推进全部符合审批→出库→在途→入库→签收→关闭单向链路，无倒退、跳态或重复状态。待出库2张中TRF-260413-023已停留100.00小时构成红色预警；出库中2张中TRF-260412-021停留90.00小时构成橙色预警；在途4张中3张触发延期；入库中2张中TRF-260408-016已停留50.00小时构成红色预警。

三、节点时效结论
出库节点进入24张、完成20张、当前停留4张，平均耗时42.79小时、最大100.00小时；在途节点进入20张、完成16张、当前停留4张，平均耗时36.75小时、最大160.00小时；入库节点进入16张、完成14张、当前停留2张，平均耗时23.19小时、最大50.00小时；签收节点进入14张、完成12张、当前停留2张，平均滞后9.29小时、最大19.00小时。

四、延期预警结论
四类延期预警实例合计12个：出库延期3张（{out_delay_orders}），在途延期4张（{transit_delay_orders}），入库延期3张（{inbound_delay_orders}），签收延期2张（{sign_delay_orders}）。TRF-260324-005出库耗时51.00小时触发历史延期；TRF-260320-003出库耗时恰=48.00小时不触发；TRF-260318-002入库耗时恰=24.00小时不触发。

五、差异预警结论
验收差异净额合计{money(TOTAL_VAR_AMT)}元，差异绝对金额合计{money(TOTAL_ABS_VAR_AMT)}元。差异预警共3张：TRF-260324-005差异-4件、差异金额-328.00元但异常已结案；TRF-260401-010差异-4件、差异金额-420.00元且未结案；TRF-260403-012差异+3件、差异金额390.00元且未结案。TRF-260326-006与TRF-260406-014差异均恰=容差2件，按严格大于口径不触发。

六、签收闭环结论
签收闭环状态分布为：{closure_txt}。已签收12张中已闭环8张，签收闭环率66.666700%；TRF-260331-009与TRF-260402-011已签收但未归档判待归档；TRF-260401-010与TRF-260403-012因差异未结案判异常未闭环。待签收2张、未达签收10张均不得提前判闭环。

七、综合预警与处置结论
综合预警分布为：{level_txt}。红色6张（{red_orders}）须升级供应链履约值班经理，4小时内给出恢复计划；橙色4张（{orange_orders}）由节点责任仓每日督办；黄色2张（{yellow_orders}）由调入仓库存控制专员24小时内补齐归档凭证；正常12张按标准节奏跟踪。

八、归集闭合校验
调拨单数24、计划数量5,045件、计划调拨金额{money(TOTAL_PLAN_AMT)}元、出库数量3,935件、出库金额{money(TOTAL_OUT_AMT)}元、验收数量2,934件、签收数量2,556件、差异金额{money(TOTAL_VAR_AMT)}元八项指标，在明细层、状态层、调出仓层、调入仓层、预警层级层五个归集层级间逐级加总，最大绝对差0，全部判定闭合。交付物共{formula_nodes}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。"""

rubrics = [
    [
        "跟踪范围、主数据与事件流水完整性",
        f"正确识别跟踪快照2026-04-15 18:00、24张调拨单、8个仓库、8条线路、117条节点事件流水；逐单对齐审批、出库、到仓、验收、签收、归档与异常结案时间，无遗漏、无重复、无串单。",
        "调拨状态跟踪的第一控制点是对象池与事件链一致性；任何事件错配都会污染状态、时效、预警和闭环结论。",
        "附件01「仓网清单/线路时效/跟踪任务」；附件03「调拨单主数据」；附件04「节点事件流水」；交付物「调拨单状态明细」。",
        "调拨单24张、事件流水117条、仓库8个、线路8条；主数据与事件流水按调拨单号对齐误差为0。",
        "事件时间精确到分钟；未发生节点允许为空，但不得用相邻节点时间倒推填充。",
        "漏看异常结案事件、把出库开始当出库完成、把到仓时间当验收时间、只汇总数不逐单对齐。",
    ],
    [
        "调拨单状态机判定准确性",
        f"按审批→出库→在途→入库→签收→关闭单向链逐单判定当前状态，分布必须为待出库2、出库中2、在途4、入库中2、待签收2、已签收4、已关闭8。",
        "状态机是节点监控和处置分派的骨架；跳态或把异常另设状态会破坏唯一状态口径。",
        "附件02「状态机定义」；附件04事件流水；交付物「调拨单状态明细」Y列。",
        "状态计数合计24；已关闭8、已签收4、待签收2、入库中2、在途4、出库中2、待出库2。",
        "异常不作为独立状态，而作为预警与闭环属性叠加；已归档订单优先判已关闭。",
        "把待签收并入入库中、把异常未闭环当主状态、把已签收未归档判已关闭、状态计数不闭合。",
    ],
    [
        "出库/在途/入库/签收节点耗时计算",
        "正确区分已完成节点实际耗时与未完成节点当前停留时长：出库=审批→出库完成，在途=出库完成→到仓，入库=到仓→验收完成，签收滞后=验收完成→签收；未完成节点统一以快照2026-04-15 18:00计算。",
        "时效监控的关键是分子区间一致；把已完成时长和当前停留混算会使SLA预警失真。",
        "附件01「跟踪任务」；附件05「延期预警规则」；交付物「节点时效监控」。",
        "出库进入24/完成20/停留4，均值42.79h、最大100.00h；在途进入20/完成16/停留4，均值36.75h、最大160.00h；入库进入16/完成14/停留2，均值23.19h、最大50.00h；签收进入14/完成12/停留2，均值9.29h、最大19.00h。",
        "小时数保留2位；均值按已进入节点订单口径计算，未进入节点不参与分母。",
        "用自然日而非小时、把出库开始当计时起点、未到仓订单不计算当前在途停留、分母误用24张全量。",
    ],
    [
        "延期预警规则与严格大于边界",
        f"正确执行出库>48h、在途>线路标准时效、入库>24h、签收>12h；延期实例合计12个，其中出库3张、在途4张、入库3张、签收2张；恰等于阈值不触发。",
        "延期预警是履约督办触发器；边界口径错判会导致错误升级或漏升级。",
        "附件01线路时效；附件05延期预警规则；交付物「延期差异预警」C-J列。",
        f"出库延期：{out_delay_orders}；在途延期：{transit_delay_orders}；入库延期：{inbound_delay_orders}；签收延期：{sign_delay_orders}。",
        "已完成节点用实际完成时长判定历史延期；未完成节点用快照停留时长判定当前延期；同一订单可触发多类延期实例。",
        "把≥当成>、把TRF-260320-003恰48h误触发、把TRF-260318-002恰24h误触发、漏计历史延期。",
    ],
    [
        "验收差异、容差与差异金额核算",
        f"逐单计算验收差异数量=验收合格数量-出库数量，容差=max(2件,出库数量×0.5%向上取整)，ABS差异>容差才触发；差异预警3张，净差异金额{money(TOTAL_VAR_AMT)}元，绝对差异金额{money(TOTAL_ABS_VAR_AMT)}元。",
        "差异核算决定签收闭环能否成立；容差和金额符号处理错误会掩盖短少或溢收。",
        "附件03单位成本；附件04验收/出库数量事件；附件05差异判定规则；交付物「延期差异预警」K-O列。",
        "TRF-260324-005 -4件/-328.00元已结案；TRF-260401-010 -4件/-420.00元未结案；TRF-260403-012 +3件/+390.00元未结案；恰=容差2件不触发。",
        "差异金额保留符号用于净额勾稽，同时单列绝对金额用于风险敞口；未完成验收订单差异数量为0。",
        "用签收数量而非验收合格数量、容差未向上取整、恰等于容差误触发、正负差异直接相互抵消后漏报风险。",
    ],
    [
        "签收闭环状态判定",
        f"按附件05规则判定闭环状态：已闭环8、待归档2、待签收2、异常未闭环2、未达签收10；签收闭环率=已闭环8÷已签收12=66.666700%。",
        "闭环判定回答调拨是否真正完成；只有签收动作但没有归档或差异结案，不能视为闭环。",
        "附件02交接凭证要求；附件05签收闭环规则；交付物「签收闭环核对」。",
        "已签收12张中已闭环8张；待归档为TRF-260331-009、TRF-260402-011；异常未闭环为TRF-260401-010、TRF-260403-012。",
        "差异已结案的TRF-260324-005允许闭环；未达签收订单不得提前纳入闭环分母。",
        "把已签收等同已闭环、漏判待归档、未结案差异仍归档、闭环率分母误用全部24张。",
    ],
    [
        "综合预警分级与异常处置建议",
        f"按活动风险输出综合预警：红色6、橙色4、黄色2、正常12；红色单给出4小时升级机制，橙色单给出24小时节点督办，黄色单给出24小时补归档要求，处置建议须含责任方、时限和验收口径。",
        "预警分级把状态跟踪转化为行动优先级；只看延期不看差异或未闭环，会低估签收风险。",
        "附件05处置分级矩阵；交付物「异常处置建议」。",
        f"红色：{red_orders}；橙色：{orange_orders}；黄色：{yellow_orders}；非正常处置清单共12行。",
        "未闭环差异直接红色；当前节点停留达到2倍及以上SLA红色；历史已结案差异不持续占用红色。",
        "把历史延期已关闭订单仍判红色、只写泛泛建议无责任方、处置清单漏掉待归档黄色单。",
    ],
    [
        "多维归集与金额勾稽闭合",
        f"对调拨单数、计划数量、计划金额、出库数量、出库金额、验收数量、签收数量、差异金额八项指标，在明细层、状态层、调出仓层、调入仓层、预警层级层五个层级逐级加总，最大绝对差必须为0；计划金额{money(TOTAL_PLAN_AMT)}元、出库金额{money(TOTAL_OUT_AMT)}元、验收金额{money(TOTAL_ACCEPT_AMT)}元、签收金额{money(TOTAL_SIGN_AMT)}元。",
        "闭合校验是跟踪底稿可信度的最终闸门；层级之间差一分钱都说明归集链路存在漏单或口径断层。",
        "交付物「归集闭合校验」「仓间调拨汇总」「节点时效监控」「延期差异预警」。",
        "八项指标×五层级=40个勾稽点全部闭合；最大绝对差0.00；计数与数量也必须精确相等。",
        "金额差异容差为0.00元；差异金额按符号净额参与勾稽，绝对金额只用于风险敞口。",
        "只校验计划金额一项、用近似相等放过差异、仓层只做出库不做出库金额、差异金额分方向汇总不一致。",
    ],
    [
        "交付物结构、真实公式与可复算性",
        f"交付物为单一xlsx，包含调拨跟踪结论总览、调拨单状态明细、节点时效监控、延期差异预警、签收闭环核对、仓间调拨汇总、归集闭合校验、异常处置建议8张工作表；关键状态、耗时、预警、金额、闭合差异均使用真实Excel公式并保留可回读缓存值，公式单元格{formula_nodes}个，缓存回读与语义复核零误差。",
        "公式化底稿使每个结论可由输入事实复算，是跟踪结果可审计、可交接的硬要求。",
        "交付物全部8表；tmp/stats.json「formula_verification」。",
        f"8表齐全；公式单元格{formula_nodes}个且缓存值全部存在；缓存回读误差0；语义复核误差0；金额2位、小时2位、比例6位。",
        "原始事实可作为常量录入，派生状态、耗时、预警、金额、汇总和勾稽必须为公式；缓存值必须等于公式真实结果。",
        "只放静态数值、公式引用错列错行、缓存缺失或与公式不一致、缺少异常处置建议表。",
    ],
    [
        "跟踪洞察与治理纪律（加分项）",
        "在正确测算基础上指出结构性洞察：在途红色集中于杭州/上海至南京、上海区域仓方向，TRF-260409-017与TRF-260410-018在途停留远超2倍线路SLA；未闭环差异集中在成都/武汉前置仓签收环节；黄色待归档反映签收后归档纪律薄弱；建议区分当前活动风险与历史已结案偏差，不用历史问题反复占用红色资源。",
        "跟踪的价值在于把节点事实转化为仓网治理动作；能区分当前风险、历史偏差和流程纪律问题者加分。",
        "交付物「异常处置建议」与「调拨跟踪结论总览」；附件05处置分级矩阵。",
        "洞察须与12张非正常单一一对应，不虚构附件外原因，不改变状态、预警和闭环判定。",
        "可侧重运输承运商、仓库验收、差异责任认定或归档纪律任一维度，但必须有数据支撑。",
        "泛泛建议无数据、把已关闭历史延期继续升级、编造缺货/破损原因、用治理建议反向修改阈值。",
    ],
]

spec = {
    "tid": TID,
    "s2": S2,
    "s3": S3,
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售供应链计划、仓储运营与库存调拨履约管理经验，主导过跨仓调拨状态机建设、WMS/TMS节点事件核对、出库/在途/入库SLA监控、验收差异容差治理、签收闭环归档与异常处置升级；熟悉Decimal+ROUND_HALF_UP金额核算、严格大于阈值边界、Excel公式化底稿和多维归集闭合校验，能够把调拨执行事件流水转化为可审计的库存调拨跟踪工作底稿。",
    "prompt": prompt,
    "attach_list": "；".join(att_names),
    "long_attach1": "5份附件分别承载调拨跟踪任务与仓网/线路SLA、状态机与节点事件口径、24张调拨单主数据、117条节点事件流水、延期差异预警与签收闭环规范。状态跟踪必须跨附件关联主数据、事件流水、线路时效、状态推进规则和闭环处置矩阵，缺少任一附件都无法唯一复算当前状态、节点耗时、延期/差异预警或签收闭环，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliv_name,
    "long_attach2": "理想回复附件是完整Excel库存调拨执行状态跟踪底稿，内含24张调拨单状态机明细、出库/在途/入库/签收节点监控、延期与差异预警、签收闭环核对、仓间汇总、八项指标五层闭合校验和异常处置建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐单事件链、跨维度SUMIF/COUNTIF复核、边界判定和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "库存调拨执行跟踪与仓储运营专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十二、TASK.md、docs/tasks 档案、stats.json 与禁词扫描
# ============================================================
task_md = f"""---
title: 跟踪库存调拨状态 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪库存调拨状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）供应链计划部与仓储运营部联合跟踪组：以2026-04-15 18:00为快照，对2026-03-16以来审批通过的24张跨仓库存调拨单做执行状态跟踪。任务链路为状态机判定→出库/在途/入库/签收节点耗时→延期预警→验收差异预警→签收闭环核对→综合预警分级→异常处置建议→八项指标五层归集闭合校验。

meta 说明：本题为 wave_78 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 跟踪规模：24张调拨单、117条节点事件流水、8个仓库、8条线路、24个SKU；计划调拨数量5,045件、计划调拨金额{money(TOTAL_PLAN_AMT)}元。
- 执行进度：出库完成20张（83.333300%）、到仓16张（66.666700%）、入库验收14张（58.333300%）、签收12张（50.000000%）、已闭环8张，签收闭环率66.666700%。
- 状态分布：{status_txt}。
- 节点时效：出库均值42.79h/最大100.00h；在途均值36.75h/最大160.00h；入库均值23.19h/最大50.00h；签收均值9.29h/最大19.00h。
- 延期预警：合计12个实例，出库3、在途4、入库3、签收2。
- 差异预警：3张触发，净差异金额{money(TOTAL_VAR_AMT)}元，绝对差异金额{money(TOTAL_ABS_VAR_AMT)}元；未闭环差异2张。
- 闭环状态：{closure_txt}。
- 综合预警：{level_txt}。
- 闭合校验：调拨单数、计划数量、计划金额、出库数量、出库金额、验收数量、签收数量、差异金额八项指标五层归集最大绝对差0。
- 交付物公式：{formula_nodes}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_库存调拨跟踪任务总账.xlsx、附件02_调拨单状态机与节点口径.xlsx、附件03_调拨单主数据台账.xlsx、附件04_调拨节点事件流水.xlsx、附件05_调拨异常预警与签收闭环规范.xlsx
- `deliverables/`（1）：{deliv_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)

docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
docs_md = f"""---
title: 跟踪库存调拨状态 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪库存调拨状态

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| wave | wave_78 T4 |
| 优先级 | P2（meta_hit=false） |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 场景 | 调拨执行跟踪：调拨单状态机、出库/在途/入库节点、延期差异预警、签收闭环、异常处置 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：待领题后按平台技能能力选项勾选；`ability_options=""`、`ability_pick=[]`。
- difficulty=high；online=false；meta_hit=false。
- Rubric：10组×7，第10组加分项。
- 品牌：{ENTITY} / {LEGAL_ENTITY}。

## 场景要点

- 快照：2026-04-15 18:00；对象：2026-03-16以来审批通过的24张跨仓库存调拨单。
- 输入：8个仓库、8条线路、24个SKU、117条节点事件流水。
- 状态机：待出库→出库中→在途→入库中→待签收→已签收→已关闭；异常作为预警与闭环属性叠加。
- SLA：出库48h、入库24h、签收12h；在途按线路标准时效；全部严格大于才触发。
- 差异：验收合格数量-出库数量；容差=max(2件,出库数量×0.5%向上取整)；严格大于才触发。
- 边界：TRF-260320-003出库恰48h不触发；TRF-260318-002入库恰24h不触发；TRF-260326-006与TRF-260406-014差异恰容差不触发。

## 与同波题目的实质区隔

本题是 wave_78 T4「跟踪库存调拨状态」，只做调拨执行后的状态机跟踪、节点时效、延期/差异预警、签收闭环与异常处置。与T1渠道库存需求测算、T2提交库存调拨审批、T3识别跨仓调拨机会、T5/T6分配优先级评估均区隔：本题不重新测算需求、不编制审批单、不生成调拨机会、不做分配优先级排序。

## 关键数字（stats.json实算）

- 计划：24张、5,045件、{money(TOTAL_PLAN_AMT)}元；出库3,935件/{money(TOTAL_OUT_AMT)}元；验收2,934件/{money(TOTAL_ACCEPT_AMT)}元；签收2,556件/{money(TOTAL_SIGN_AMT)}元。
- 状态：{status_txt}。
- 进度：出库完成率83.333300%，到仓率66.666700%，验收完成率58.333300%，签收完成率50.000000%，签收闭环率66.666700%。
- 延期：12个实例（出库3/在途4/入库3/签收2）；差异预警3张、未闭环差异2张。
- 闭环：{closure_txt}；综合预警：{level_txt}。
- 勾稽：八项指标五层归集最大绝对差0；计划金额{money(TOTAL_PLAN_AMT)}元闭合。
- 公式：{formula_nodes}个；OOXML缓存：{cached_formula_nodes}个；缓存回读误差0；语义复核误差0。

## 产物清单

- attachments/：附件01~05（任务总账/状态机口径/调拨单主数据/节点事件流水/预警闭环规范）
- deliverables/：{deliv_name}（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(docs_dir, f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(docs_md)
print("TASK.md + docs/tasks written")

# 禁用品牌词扫描：字面量变形，避免扫描器命中自身
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
brand_hits = []
scan_paths = []
for dp, dns, fns in os.walk(PKG):
    dns[:] = [d for d in dns if d != "__pycache__"]
    for fn in fns:
        if fn in {".DS_Store"}:
            continue
        scan_paths.append(os.path.join(dp, fn))
scan_paths.append(os.path.join(docs_dir, f"{TID}.md"))
for p in dict.fromkeys(scan_paths):
    try:
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                txt = "\n".join(
                    z.read(n).decode("utf-8", errors="ignore")
                    for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels")
                )
        else:
            txt = open(p, encoding="utf-8", errors="ignore").read()
    except Exception as exc:
        brand_hits.append((os.path.relpath(p, PKG), "<read-error>", str(exc)))
        continue
    for b in BANNED:
        if b in txt:
            brand_hits.append((os.path.relpath(p, PKG), b))
assert not brand_hits, brand_hits[:10]

# 清理包内临时系统残留（不触碰仓库其他位置）
for dp, dns, fns in os.walk(PKG):
    for fn in list(fns):
        if fn == ".DS_Store":
            os.unlink(os.path.join(dp, fn))
    if os.path.basename(dp) == "__pycache__":
        for fn in fns:
            os.unlink(os.path.join(dp, fn))

stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": REPORT_DATE.isoformat(),
    "snapshot": dt_txt(SNAPSHOT),
    "orders": N_ORDERS,
    "events": N_EVENTS,
    "warehouses": len(WAREHOUSES),
    "lanes": len(LANES),
    "skus": len(SKU_MASTER),
    "total_plan_qty": TOTAL_PLAN_QTY,
    "total_plan_amt": float(TOTAL_PLAN_AMT),
    "total_out_qty": TOTAL_OUT_QTY,
    "total_out_amt": float(TOTAL_OUT_AMT),
    "total_accept_qty": TOTAL_ACCEPT_QTY,
    "total_accept_amt": float(TOTAL_ACCEPT_AMT),
    "total_sign_qty": TOTAL_SIGN_QTY,
    "total_sign_amt": float(TOTAL_SIGN_AMT),
    "total_var_qty": TOTAL_VAR_QTY,
    "total_var_amt": float(TOTAL_VAR_AMT),
    "total_abs_var_amt": float(TOTAL_ABS_VAR_AMT),
    "out_completed": OUT_COMPLETED,
    "arrived": ARRIVED,
    "inbound_done": INBOUND_DONE,
    "signed_reached": SIGNED_REACHED,
    "out_rate": ratio6(OUT_COMPLETED, N_ORDERS),
    "arrive_rate": ratio6(ARRIVED, N_ORDERS),
    "inbound_rate": ratio6(INBOUND_DONE, N_ORDERS),
    "sign_rate": ratio6(SIGNED_REACHED, N_ORDERS),
    "closed_rate_signed": ratio6(closure_count["已闭环"], SIGNED_REACHED),
    "status_counts": status_count,
    "closure_counts": closure_count,
    "level_counts": level_count,
    "delay_counts": delay_counts,
    "delay_instances": DELAY_INSTANCES,
    "variance_warning_count": VAR_WARN_COUNT,
    "variance_unclosed_count": VAR_UNCLOSED_COUNT,
    "boundary_cases": BOUNDARY_CASES,
    "attachments": att_names,
    "deliverable": deliv_name,
    "assertions": {
        "orders_eq_24": N_ORDERS == 24,
        "events_eq_117": N_EVENTS == 117,
        "warehouses_eq_8": len(WAREHOUSES) == 8,
        "lanes_eq_8": len(LANES) == 8,
        "status_count_closed": sum(status_count.values()) == N_ORDERS,
        "level_count_closed": sum(level_count.values()) == N_ORDERS,
        "closure_count_closed": sum(closure_count.values()) == N_ORDERS,
        "plan_amount_detail_eq_total": sum_plan == TOTAL_PLAN_AMT,
        "variance_detail_eq_total": sum_var == TOTAL_VAR_AMT,
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=7).value or 0)) <= Decimal("0.000001") for i in range(CLS_FIRST, CLS_LAST + 1)),
        "amount_reconciliation_zero": q2(TOTAL_PLAN_AMT - q2(sum(o["plan_amt"] for o in orders))) == Decimal("0.00"),
        "out_sla_boundary_correct": not ORDER_BY_ID["TRF-260320-003"]["out_delay"] and ORDER_BY_ID["TRF-260320-003"]["out_hours"] == 48.0,
        "inbound_sla_boundary_correct": not ORDER_BY_ID["TRF-260318-002"]["inbound_delay"] and ORDER_BY_ID["TRF-260318-002"]["inbound_hours"] == 24.0,
        "variance_tolerance_boundary_correct": not ORDER_BY_ID["TRF-260326-006"]["var_warning"] and abs(ORDER_BY_ID["TRF-260326-006"]["var_qty"]) == ORDER_BY_ID["TRF-260326-006"]["var_tol"],
        "resolved_variance_can_close": ORDER_BY_ID["TRF-260324-005"]["closure"] == "已闭环",
        "red_orange_yellow_distribution": level_count == {"红色": 6, "橙色": 4, "黄色": 2, "正常": 12},
        "banned_token_scan_clean": not brand_hits,
    },
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "brand_scan_hits": brand_hits,
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
