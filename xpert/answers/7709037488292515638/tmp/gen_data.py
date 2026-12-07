#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488292515638 采购订单管理工作流 > 跟踪供应商交期（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴零售 6 家核心供应商、12 个SKU、42 行在途与已到PO，
      以 2026-04-20 为监控快照，完成在途PO交期监控、承诺交期 vs 实际到货偏差、
      延期预警分级、催交与替代供应商建议，并输出真实公式+OOXML缓存的Excel底稿。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份 xlsx + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
"""
import json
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

TID = "7709037488292515638"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
SNAPSHOT = date(2026, 4, 20)
REPORT_DATE = date(2026, 4, 21)
WAREHOUSE_MAIN = "上海青浦中心仓"

# 预警分级：恰压线按低档归属，>7天才红色；0天为准时，负数是提前。
YELLOW_MIN = 1
YELLOW_MAX = 3
ORANGE_MIN = 4
ORANGE_MAX = 7
RED_MIN = 8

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
NUM4_FMT = "#,##0.0000"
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


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%" if b else "0.000000%"


def money(x):
    return f"{q2(x):,.2f}"


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def dt(y, m, dd):
    return date(y, m, dd)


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
# 二、供应商、SKU、替代供应商与PO行输入事实
# ============================================================
# 供应商：code, 名称, 区域, 主营品类, 标准提前期天, 合同准点率目标, 质量评分, 账期
SUPPLIERS = [
    ("SUP-BL", "蓓蕾纸品科技有限公司", "浙江杭州", "纸尿裤与湿巾", 28, Decimal("0.95"), Decimal("94.5"), "月结30天"),
    ("SUP-MT", "美童洗护用品有限公司", "广东广州", "婴童洗护", 24, Decimal("0.95"), Decimal("93.8"), "月结30天"),
    ("SUP-AK", "安可婴童用品有限公司", "江苏苏州", "喂养用品", 30, Decimal("0.96"), Decimal("95.2"), "月结45天"),
    ("SUP-HX", "恒欣棉纺制品有限公司", "江苏南通", "棉品服饰", 26, Decimal("0.94"), Decimal("92.6"), "月结30天"),
    ("SUP-RY", "柔云寝居用品有限公司", "山东青岛", "寝居用品", 32, Decimal("0.94"), Decimal("93.1"), "月结45天"),
    ("SUP-NO", "诺安玩具制造有限公司", "广东东莞", "益智玩具", 27, Decimal("0.95"), Decimal("94.0"), "月结30天"),
]
SUP_BY_CODE = {s[0]: s for s in SUPPLIERS}
SUP_CODES = [s[0] for s in SUPPLIERS]

# SKU：code, 名称, 品类, 单位, 日均需求, 2026-04-20可用库存, 安全库存, 保质期月, 主供应商
SKUS = [
    ("BB-DIA-NB52", "棉朵柔薄纸尿裤NB52片", "纸尿裤与湿巾", "包", 420, 6100, 4200, 36, "SUP-BL"),
    ("BB-WIP-80", "棉朵婴儿手口湿巾80抽", "纸尿裤与湿巾", "包", 780, 9100, 6000, 24, "SUP-BL"),
    ("BB-SHA-300", "棉朵婴童洗发沐浴露300ml", "婴童洗护", "瓶", 180, 2600, 1500, 30, "SUP-MT"),
    ("BB-LOT-200", "棉朵婴童润肤乳200ml", "婴童洗护", "瓶", 150, 1950, 1200, 30, "SUP-MT"),
    ("BB-BOT-PPSU240", "棉朵PPSU宽口奶瓶240ml", "喂养用品", "只", 95, 1800, 760, 60, "SUP-AK"),
    ("BB-SPOON-SIL", "棉朵硅胶辅食勺2支装", "喂养用品", "套", 210, 2400, 1600, 48, "SUP-AK"),
    ("BB-BLAN-BAMBOO", "棉朵竹棉四层盖毯", "寝居用品", "条", 45, 620, 400, 60, "SUP-RY"),
    ("BB-SLEEP-BAG", "棉朵分腿睡袋四季款", "寝居用品", "件", 55, 1000, 330, 60, "SUP-RY"),
    ("BB-ROMPER-66", "棉朵婴儿连体衣66码", "棉品服饰", "件", 85, 980, 620, 60, "SUP-HX"),
    ("BB-BIB-3P", "棉朵纯棉口水巾3条装", "棉品服饰", "组", 130, 1450, 900, 60, "SUP-HX"),
    ("BB-RATTLE-SET", "棉朵摇铃牙胶套装", "益智玩具", "套", 60, 1100, 420, 48, "SUP-NO"),
    ("BB-BLOCK-SOFT", "棉朵软胶益智积木", "益智玩具", "盒", 38, 460, 300, 48, "SUP-NO"),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
CATS = []
for s in SKUS:
    if s[2] not in CATS:
        CATS.append(s[2])

# 替代供应商：SKU, alt_code, alt_name, 资质状态, 提前期天, 可供数量, 单价, 质量分, 最小起订量
ALT_ROWS = [
    ("BB-DIA-NB52", "ALT-WJ", "卫锦婴童用品有限公司", "已验厂合格", 10, 12000, Decimal("0.91"), Decimal("91.8"), 1000),
    ("BB-WIP-80", "ALT-LM", "蓝苗日用品有限公司", "已验厂合格", 8, 18000, Decimal("0.45"), Decimal("90.6"), 2000),
    ("BB-SHA-300", "ALT-HT", "海棠护理用品有限公司", "已验厂合格", 9, 5000, Decimal("6.40"), Decimal("92.2"), 500),
    ("BB-LOT-200", "ALT-HT", "海棠护理用品有限公司", "已验厂合格", 9, 4200, Decimal("6.75"), Decimal("92.0"), 500),
    ("BB-BOT-PPSU240", "ALT-WJ", "卫锦婴童用品有限公司", "已验厂合格", 12, 2400, Decimal("20.20"), Decimal("91.5"), 300),
    ("BB-SPOON-SIL", "ALT-LM", "蓝苗日用品有限公司", "已验厂合格", 7, 6000, Decimal("4.35"), Decimal("90.8"), 600),
    ("BB-BLAN-BAMBOO", "ALT-YY", "云悦纺织科技有限公司", "已验厂合格", 14, 900, Decimal("35.80"), Decimal("91.0"), 100),
    ("BB-SLEEP-BAG", "ALT-YY", "云悦纺织科技有限公司", "已验厂合格", 14, 1000, Decimal("31.50"), Decimal("91.4"), 100),
    ("BB-ROMPER-66", "ALT-YY", "云悦纺织科技有限公司", "已验厂合格", 11, 3000, Decimal("14.20"), Decimal("90.9"), 300),
    ("BB-BIB-3P", "ALT-WJ", "卫锦婴童用品有限公司", "已验厂合格", 8, 6500, Decimal("3.15"), Decimal("91.7"), 600),
    ("BB-RATTLE-SET", "ALT-LM", "蓝苗日用品有限公司", "已验厂合格", 10, 1500, Decimal("17.30"), Decimal("90.5"), 200),
    ("BB-BLOCK-SOFT", "ALT-WJ", "卫锦婴童用品有限公司", "已验厂合格", 12, 1200, Decimal("23.40"), Decimal("91.2"), 200),
]
ALT_BY_SKU = {r[0]: r for r in ALT_ROWS}

# PO行原始事实。字段：行号, PO号, 供应商, SKU, 订购数量, 单价, 承诺交期, 需求日期,
# 收货事件[(相对承诺日偏移,数量)...], ETA偏移, 物流阶段, 优先级, 收货仓
LINE_DEFS = [
    ("PL0001", "PO-2026-0201", "SUP-BL", "BB-DIA-NB52", 12000, Decimal("0.86"), dt(2026, 2, 20), dt(2026, 2, 24), [(-5, 6000), (-2, 6000)], -2, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0002", "PO-2026-0202", "SUP-BL", "BB-WIP-80", 18000, Decimal("0.42"), dt(2026, 2, 27), dt(2026, 3, 3), [(0, 18000)], 0, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0003", "PO-2026-0203", "SUP-BL", "BB-DIA-NB52", 15000, Decimal("0.87"), dt(2026, 3, 6), dt(2026, 3, 10), [(3, 15000)], 3, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0004", "PO-2026-0204", "SUP-BL", "BB-WIP-80", 20000, Decimal("0.43"), dt(2026, 3, 13), dt(2026, 3, 17), [(1, 10000), (4, 10000)], 4, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0005", "PO-2026-0205", "SUP-BL", "BB-DIA-NB52", 13500, Decimal("0.88"), dt(2026, 3, 20), dt(2026, 3, 24), [(8, 13500)], 8, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0006", "PO-2026-0206", "SUP-BL", "BB-WIP-80", 16000, Decimal("0.44"), dt(2026, 3, 27), dt(2026, 3, 31), [(-1, 5000), (2, 4000)], 37, "华东干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0007", "PO-2026-0207", "SUP-BL", "BB-DIA-NB52", 11000, Decimal("0.86"), dt(2026, 4, 3), dt(2026, 4, 7), [], 32, "华东干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0008", "PO-2026-0208", "SUP-BL", "BB-WIP-80", 22000, Decimal("0.41"), dt(2026, 4, 10), dt(2026, 4, 14), [(2, 6000), (5, 6000)], 22, "华东干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0009", "PO-2026-0209", "SUP-BL", "BB-DIA-NB52", 9000, Decimal("0.89"), dt(2026, 4, 24), dt(2026, 4, 28), [], 4, "供应商备货中", "常规", WAREHOUSE_MAIN),
    ("PL0010", "PO-2026-0210", "SUP-MT", "BB-SHA-300", 5000, Decimal("5.80"), dt(2026, 2, 24), dt(2026, 2, 28), [(-1, 5000)], -1, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0011", "PO-2026-0211", "SUP-MT", "BB-LOT-200", 4600, Decimal("6.20"), dt(2026, 3, 3), dt(2026, 3, 7), [(1, 4600)], 1, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0012", "PO-2026-0212", "SUP-MT", "BB-SHA-300", 5400, Decimal("5.90"), dt(2026, 3, 10), dt(2026, 3, 14), [(5, 2700), (7, 2700)], 7, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0013", "PO-2026-0213", "SUP-MT", "BB-LOT-200", 4200, Decimal("6.30"), dt(2026, 3, 17), dt(2026, 3, 21), [(10, 4200)], 10, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0014", "PO-2026-0214", "SUP-MT", "BB-SHA-300", 4800, Decimal("5.85"), dt(2026, 3, 31), dt(2026, 4, 4), [(0, 1200), (3, 1200)], 31, "华南干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0015", "PO-2026-0215", "SUP-MT", "BB-LOT-200", 3900, Decimal("6.15"), dt(2026, 4, 7), dt(2026, 4, 11), [], 23, "华南干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0016", "PO-2026-0216", "SUP-MT", "BB-SHA-300", 5200, Decimal("5.95"), dt(2026, 4, 29), dt(2026, 5, 3), [], 4, "供应商备货中", "重点", WAREHOUSE_MAIN),
    ("PL0017", "PO-2026-0217", "SUP-AK", "BB-BOT-PPSU240", 2600, Decimal("18.50"), dt(2026, 2, 26), dt(2026, 3, 2), [(-4, 1300), (-3, 1300)], -3, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0018", "PO-2026-0218", "SUP-AK", "BB-SPOON-SIL", 6000, Decimal("3.90"), dt(2026, 3, 5), dt(2026, 3, 9), [(0, 6000)], 0, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0019", "PO-2026-0219", "SUP-AK", "BB-BOT-PPSU240", 2400, Decimal("18.80"), dt(2026, 3, 12), dt(2026, 3, 16), [(2, 2400)], 2, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0020", "PO-2026-0220", "SUP-AK", "BB-SPOON-SIL", 5500, Decimal("4.10"), dt(2026, 3, 19), dt(2026, 3, 23), [(5, 5500)], 5, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0021", "PO-2026-0221", "SUP-AK", "BB-BOT-PPSU240", 2200, Decimal("18.60"), dt(2026, 3, 26), dt(2026, 3, 30), [(7, 1100), (9, 1100)], 9, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0022", "PO-2026-0222", "SUP-AK", "BB-SPOON-SIL", 5200, Decimal("4.00"), dt(2026, 4, 8), dt(2026, 4, 12), [(1, 1300), (4, 1300)], 21, "华东干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0023", "PO-2026-0223", "SUP-AK", "BB-BOT-PPSU240", 2000, Decimal("18.90"), dt(2026, 5, 6), dt(2026, 5, 10), [], 1, "供应商备货中", "常规", WAREHOUSE_MAIN),
    ("PL0024", "PO-2026-0224", "SUP-HX", "BB-ROMPER-66", 3200, Decimal("12.80"), dt(2026, 2, 18), dt(2026, 2, 22), [(-1, 3200)], -1, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0025", "PO-2026-0225", "SUP-HX", "BB-BIB-3P", 7000, Decimal("2.80"), dt(2026, 2, 25), dt(2026, 3, 1), [(0, 7000)], 0, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0026", "PO-2026-0226", "SUP-HX", "BB-ROMPER-66", 3000, Decimal("13.10"), dt(2026, 3, 4), dt(2026, 3, 8), [(1, 1500), (3, 1500)], 3, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0027", "PO-2026-0227", "SUP-HX", "BB-BIB-3P", 6800, Decimal("2.90"), dt(2026, 3, 11), dt(2026, 3, 15), [(0, 6800)], 0, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0028", "PO-2026-0228", "SUP-HX", "BB-ROMPER-66", 2800, Decimal("12.90"), dt(2026, 3, 18), dt(2026, 3, 22), [(0, 2800)], 0, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0029", "PO-2026-0229", "SUP-HX", "BB-BIB-3P", 6400, Decimal("2.95"), dt(2026, 3, 25), dt(2026, 3, 29), [(0, 6400)], 0, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0030", "PO-2026-0230", "SUP-HX", "BB-ROMPER-66", 2600, Decimal("13.20"), dt(2026, 4, 2), dt(2026, 4, 6), [(6, 700), (9, 600)], 32, "华东干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0031", "PO-2026-0231", "SUP-HX", "BB-BIB-3P", 6000, Decimal("2.85"), dt(2026, 4, 30), dt(2026, 5, 4), [], 0, "供应商备货中", "常规", WAREHOUSE_MAIN),
    ("PL0032", "PO-2026-0232", "SUP-RY", "BB-BLAN-BAMBOO", 900, Decimal("32.50"), dt(2026, 2, 23), dt(2026, 2, 27), [(-2, 900)], -2, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0033", "PO-2026-0233", "SUP-RY", "BB-SLEEP-BAG", 1100, Decimal("28.80"), dt(2026, 3, 2), dt(2026, 3, 6), [(1, 1100)], 1, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0034", "PO-2026-0234", "SUP-RY", "BB-BLAN-BAMBOO", 850, Decimal("33.20"), dt(2026, 3, 9), dt(2026, 3, 13), [(2, 400), (4, 450)], 4, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0035", "PO-2026-0235", "SUP-RY", "BB-SLEEP-BAG", 1000, Decimal("29.10"), dt(2026, 3, 16), dt(2026, 3, 20), [(8, 1000)], 8, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0036", "PO-2026-0236", "SUP-RY", "BB-BLAN-BAMBOO", 780, Decimal("32.80"), dt(2026, 4, 6), dt(2026, 4, 10), [(3, 200), (6, 200)], 30, "华北干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0037", "PO-2026-0237", "SUP-RY", "BB-SLEEP-BAG", 920, Decimal("28.50"), dt(2026, 5, 4), dt(2026, 5, 8), [], 2, "供应商备货中", "常规", WAREHOUSE_MAIN),
    ("PL0038", "PO-2026-0238", "SUP-NO", "BB-RATTLE-SET", 1500, Decimal("15.80"), dt(2026, 2, 19), dt(2026, 2, 23), [(-1, 1500)], -1, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0039", "PO-2026-0239", "SUP-NO", "BB-BLOCK-SOFT", 1200, Decimal("21.50"), dt(2026, 3, 8), dt(2026, 3, 12), [(6, 1200)], 6, "已送达", "重点", WAREHOUSE_MAIN),
    ("PL0040", "PO-2026-0240", "SUP-NO", "BB-RATTLE-SET", 1400, Decimal("16.10"), dt(2026, 3, 24), dt(2026, 3, 28), [(0, 700), (2, 700)], 2, "已送达", "常规", WAREHOUSE_MAIN),
    ("PL0041", "PO-2026-0241", "SUP-NO", "BB-BLOCK-SOFT", 1100, Decimal("21.80"), dt(2026, 4, 9), dt(2026, 4, 13), [(4, 300), (7, 300)], 24, "华南干线运输中", "紧急", WAREHOUSE_MAIN),
    ("PL0042", "PO-2026-0242", "SUP-NO", "BB-RATTLE-SET", 1300, Decimal("15.90"), dt(2026, 5, 8), dt(2026, 5, 12), [], 0, "供应商备货中", "常规", WAREHOUSE_MAIN),
]
assert len(LINE_DEFS) == 42
assert len({x[0] for x in LINE_DEFS}) == 42
assert len({x[1] for x in LINE_DEFS}) == 42

# ============================================================
# 三、展开PO行、验收事件并实算全部业务指标
# ============================================================
def grade_for_days(days):
    if days <= 0:
        return "正常"
    if days <= YELLOW_MAX:
        return "黄色预警"
    if days <= ORANGE_MAX:
        return "橙色预警"
    return "红色预警"


def half_up_int(x):
    return int(Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


lines = []
receipt_events = []
shipment_rows = []
for idx, x in enumerate(LINE_DEFS, 1):
    (lid, po_no, sup, sku, qty, price, promise, need, recv_defs, eta_offset,
     stage, priority, warehouse) = x
    sinfo = SUP_BY_CODE[sup]
    skinfo = SKU_BY_CODE[sku]
    alt = ALT_BY_SKU[sku]
    order_date = promise - timedelta(days=int(sinfo[4]))
    amount = q2(D(qty) * price)
    events = []
    for off, rq in recv_defs:
        rd = promise + timedelta(days=off)
        events.append({"line": lid, "date": rd, "qty": rq})
        receipt_events.append({
            "line": lid, "po": po_no, "supplier": sup, "sku": sku, "date": rd,
            "qty": rq, "warehouse": warehouse, "amount": q2(D(rq) * price),
        })
    received = sum(e["qty"] for e in events)
    assert 0 <= received <= qty, (lid, received, qty)
    open_qty = qty - received
    if open_qty == 0:
        status = "已齐套"
    elif received == 0:
        status = "未到货"
    else:
        status = "部分到货"
    first_receipt = min((e["date"] for e in events), default=None)
    last_receipt = max((e["date"] for e in events), default=None)
    actual_dev = (last_receipt - promise).days if status == "已齐套" else None
    overdue_open = max(0, (SNAPSHOT - promise).days) if status != "已齐套" else 0
    eta = promise + timedelta(days=eta_offset)
    eta_dev = (eta - promise).days
    monitor_dev = actual_dev if status == "已齐套" else max(eta_dev, overdue_open, 0)
    grade = grade_for_days(monitor_dev)
    daily_demand = int(skinfo[4])
    on_hand = int(skinfo[5])
    cover_days = on_hand // max(daily_demand, 1)
    stockout_date = SNAPSHOT + timedelta(days=cover_days)
    shortage_qty = 0
    if open_qty > 0:
        shortage_qty = min(open_qty, max(0, (eta - stockout_date).days * daily_demand))
    shortage_amt = q2(D(shortage_qty) * price)
    alt_ready = SNAPSHOT + timedelta(days=int(alt[4]))
    alt_premium = (alt[6] - price) / price
    base_split = half_up_int(D(open_qty) * Decimal("0.3"))
    alt_useful = (open_qty > 0 and grade in ("橙色预警", "红色预警")
                  and alt_ready < eta and int(alt[5]) > 0)
    substitute_qty = min(open_qty, int(alt[5]), max(shortage_qty, base_split)) if alt_useful else 0
    if status == "已齐套":
        if grade == "红色预警":
            action = "复盘延期根因并扣减供应商绩效"
        elif grade == "橙色预警":
            action = "要求供应商提交纠偏计划"
        else:
            action = "无需催交"
    elif grade == "红色预警":
        action = ("立即催交原供应商，并启用替代供应商分流" if substitute_qty > 0
                  else "立即催交原供应商，升级采购经理督办")
    elif grade == "橙色预警":
        action = ("重点催交，锁定替代产能作为备份" if substitute_qty > 0
                  else "重点催交原供应商，48小时复核ETA")
    elif grade == "黄色预警":
        action = "例行催交，要求供应商确认装运节点"
    else:
        action = "常规跟踪"
    if grade == "红色预警" and status != "已齐套":
        owner = "采购经理"
        action_due = SNAPSHOT + timedelta(days=1)
    elif grade == "橙色预警" and status != "已齐套":
        owner = "品类采购"
        action_due = SNAPSHOT + timedelta(days=2)
    elif status != "已齐套":
        owner = "采购专员"
        action_due = SNAPSHOT + timedelta(days=3)
    else:
        owner = "采购专员"
        action_due = SNAPSHOT + timedelta(days=5)
    line = {
        "seq": idx, "lid": lid, "po": po_no, "supplier": sup, "supplier_name": sinfo[1],
        "sku": sku, "sku_name": skinfo[1], "cat": skinfo[2], "unit": skinfo[3],
        "qty": qty, "price": price, "amount": amount, "order_date": order_date,
        "promise": promise, "need": need, "priority": priority, "warehouse": warehouse,
        "received": received, "open_qty": open_qty, "open_amount": q2(D(open_qty) * price),
        "event_count": len(events), "first_receipt": first_receipt, "last_receipt": last_receipt,
        "status": status, "eta": eta, "actual_dev": actual_dev, "overdue_open": overdue_open,
        "eta_dev": eta_dev, "monitor_dev": monitor_dev, "grade": grade,
        "on_hand": on_hand, "daily_demand": daily_demand, "cover_days": cover_days,
        "stockout_date": stockout_date, "shortage_qty": shortage_qty, "shortage_amt": shortage_amt,
        "alt_code": alt[1], "alt_name": alt[2], "alt_lead": int(alt[4]), "alt_cap": int(alt[5]),
        "alt_price": alt[6], "alt_ready": alt_ready, "alt_premium": alt_premium,
        "substitute_qty": substitute_qty, "action": action, "owner": owner,
        "action_due": action_due, "stage": stage,
    }
    lines.append(line)
    if stage == "已送达":
        ship_date = (last_receipt or promise) - timedelta(days=4)
        node = "已入仓"
        node_date = last_receipt
        carrier = "顺丰供应链"
    elif stage == "供应商备货中":
        ship_date = None
        node = "供应商生产/备货"
        node_date = SNAPSHOT
        carrier = "待分配"
    else:
        ship_date = SNAPSHOT - timedelta(days=3)
        node = stage
        node_date = SNAPSHOT
        carrier = "京东物流" if sup in ("SUP-BL", "SUP-HX", "SUP-AK") else "顺丰供应链"
    shipment_rows.append({
        "line": lid, "po": po_no, "supplier": sup, "ship_no": f"SHP-2026-{idx:04d}",
        "ship_date": ship_date, "origin": sinfo[2], "node": node, "node_date": node_date,
        "carrier": carrier, "eta": eta, "warehouse": warehouse,
    })

# 验收事件排序并编号；保持PO行号可追溯。
receipt_events.sort(key=lambda r: (r["date"], r["line"]))
for i, r in enumerate(receipt_events, 1):
    r["rid"] = f"RCV-2026-{i:04d}"
    r["qc"] = "让步接收" if i % 17 == 0 else "合格"
    r["inspector"] = ["王岚", "陈澈", "赵宁", "周航"][i % 4]

N_LINES = len(lines)
N_RECEIPTS = len(receipt_events)
N_SHIPMENTS = len(shipment_rows)
TOTAL_QTY = sum(x["qty"] for x in lines)
TOTAL_AMOUNT = q2(sum(x["amount"] for x in lines))
TOTAL_RECEIVED = sum(x["received"] for x in lines)
TOTAL_RECEIVED_AMOUNT = q2(sum(x["amount"] for x in receipt_events))
TOTAL_OPEN_QTY = sum(x["open_qty"] for x in lines)
TOTAL_OPEN_AMOUNT = q2(sum(x["open_amount"] for x in lines))
TOTAL_SHORTAGE_QTY = sum(x["shortage_qty"] for x in lines)
TOTAL_SHORTAGE_AMT = q2(sum(x["shortage_amt"] for x in lines))
TOTAL_SUB_QTY = sum(x["substitute_qty"] for x in lines)
STATUS_COUNTS = {k: sum(1 for x in lines if x["status"] == k) for k in ("已齐套", "部分到货", "未到货")}
GRADE_COUNTS = {k: sum(1 for x in lines if x["grade"] == k) for k in ("正常", "黄色预警", "橙色预警", "红色预警")}
CLOSED_LINES = [x for x in lines if x["status"] == "已齐套"]
OPEN_LINES = [x for x in lines if x["status"] != "已齐套"]
ONTIME_CLOSED = [x for x in CLOSED_LINES if x["actual_dev"] <= 0]
SUB_LINES = [x for x in lines if x["substitute_qty"] > 0]
EXPEDITE_LINES = [x for x in OPEN_LINES if x["grade"] != "正常"]
RED_OPEN_LINES = [x for x in OPEN_LINES if x["grade"] == "红色预警"]
ORANGE_OPEN_LINES = [x for x in OPEN_LINES if x["grade"] == "橙色预警"]
MAX_MONITOR_DEV = max(x["monitor_dev"] for x in lines)
AVG_ACTUAL_DEV = q2(sum(D(x["actual_dev"]) for x in CLOSED_LINES) / D(len(CLOSED_LINES)))
MONITOR_START = min(x["promise"] for x in lines)
MONITOR_END = max(x["promise"] for x in lines)
MONITOR_DAYS = (MONITOR_END - MONITOR_START).days + 1

# 多维聚合。金额全部用Decimal实算，禁止硬编码。
def agg_lines(rows):
    return {
        "lines": len(rows),
        "qty": sum(x["qty"] for x in rows),
        "amount": q2(sum(x["amount"] for x in rows)),
        "received": sum(x["received"] for x in rows),
        "open_qty": sum(x["open_qty"] for x in rows),
        "open_amount": q2(sum(x["open_amount"] for x in rows)),
        "closed": sum(1 for x in rows if x["status"] == "已齐套"),
        "ontime": sum(1 for x in rows if x["status"] == "已齐套" and x["actual_dev"] <= 0),
        "red": sum(1 for x in rows if x["grade"] == "红色预警"),
        "orange": sum(1 for x in rows if x["grade"] == "橙色预警"),
        "shortage_qty": sum(x["shortage_qty"] for x in rows),
        "shortage_amt": q2(sum(x["shortage_amt"] for x in rows)),
        "sub_qty": sum(x["substitute_qty"] for x in rows),
        "dev_sum": sum(D(x["actual_dev"] or 0) for x in rows if x["status"] == "已齐套"),
        "max_dev": max([x["actual_dev"] for x in rows if x["status"] == "已齐套"] or [0]),
    }

sup_agg = {s: agg_lines([x for x in lines if x["supplier"] == s]) for s in SUP_CODES}
cat_agg = {c: agg_lines([x for x in lines if x["cat"] == c]) for c in CATS}
grade_agg = {g: agg_lines([x for x in lines if x["grade"] == g]) for g in GRADE_COUNTS}
for a in list(sup_agg.values()) + list(cat_agg.values()):
    a["ontime_rate"] = ratio6(a["ontime"], a["closed"])
    a["avg_dev"] = q2(a["dev_sum"] / D(a["closed"])) if a["closed"] else Decimal("0.00")
    if a["ontime_rate"] >= 0.90 and a["max_dev"] <= 3:
        a["verdict"] = "稳定"
    elif a["ontime_rate"] >= 0.70 and a["red"] <= 1:
        a["verdict"] = "关注"
    else:
        a["verdict"] = "重点整改"
    a["management"] = ("冻结新品订单并召开月度绩效复盘" if a["verdict"] == "重点整改"
                      else "纳入重点交期跟踪" if a["verdict"] == "关注" else "维持常规协同")

# 供应商在明细表中的连续行区间（明细按供应商分组排列）。
sup_row_ranges = {}
start = 4
for sup in SUP_CODES:
    cnt = sup_agg[sup]["lines"]
    sup_row_ranges[sup] = (start, start + cnt - 1)
    start += cnt
assert start - 4 == N_LINES

# 计数与金额闭合断言。
assert STATUS_COUNTS["已齐套"] + STATUS_COUNTS["部分到货"] + STATUS_COUNTS["未到货"] == N_LINES
assert GRADE_COUNTS["正常"] + GRADE_COUNTS["黄色预警"] + GRADE_COUNTS["橙色预警"] + GRADE_COUNTS["红色预警"] == N_LINES
assert sum(a["lines"] for a in sup_agg.values()) == N_LINES
assert sum(a["lines"] for a in cat_agg.values()) == N_LINES
assert q2(sum(a["amount"] for a in sup_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in cat_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["open_amount"] for a in sup_agg.values())) == TOTAL_OPEN_AMOUNT
assert q2(sum(a["open_amount"] for a in cat_agg.values())) == TOTAL_OPEN_AMOUNT
assert TOTAL_AMOUNT - TOTAL_RECEIVED_AMOUNT == TOTAL_OPEN_AMOUNT
assert TOTAL_QTY - TOTAL_RECEIVED == TOTAL_OPEN_QTY
assert len(CLOSED_LINES) == STATUS_COUNTS["已齐套"]
assert len(OPEN_LINES) == STATUS_COUNTS["部分到货"] + STATUS_COUNTS["未到货"]
assert N_RECEIPTS == sum(x["event_count"] for x in lines)
assert TOTAL_RECEIVED == sum(r["qty"] for r in receipt_events)
assert TOTAL_RECEIVED_AMOUNT == q2(sum(r["amount"] for r in receipt_events))

print("lines", N_LINES, "receipts", N_RECEIPTS, "amount", TOTAL_AMOUNT,
      "open", TOTAL_OPEN_QTY, TOTAL_OPEN_AMOUNT)
print("status", STATUS_COUNTS, "grades", GRADE_COUNTS,
      "sub_lines", len(SUB_LINES), "expedite", len(EXPEDITE_LINES))
print("supplier", {s: (sup_agg[s]["lines"], sup_agg[s]["ontime_rate"], sup_agg[s]["verdict"]) for s in SUP_CODES})

# ============================================================
# 四、附件01 在途PO与供应商主台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "PO行台账"
po_rows = []
for x in lines:
    po_rows.append([
        x["lid"], x["po"], x["supplier"], x["supplier_name"], x["sku"], x["sku_name"], x["cat"],
        x["qty"], x["unit"], x["price"], x["order_date"], x["promise"], x["need"],
        x["priority"], x["warehouse"], "国内陆运", "已确认",
    ])
write_table(ws, 1,
            ["PO行号", "PO号", "供应商编码", "供应商名称", "SKU", "商品名称", "品类", "订购数量", "单位",
             "含税单价元", "下单日期", "承诺交期", "需求日期", "采购优先级", "收货仓", "运输方式", "确认状态"],
            po_rows,
            fmts={8: INT_FMT, 10: NUM2_FMT, 11: DATE_FMT, 12: DATE_FMT, 13: DATE_FMT},
            widths=[10, 14, 11, 26, 16, 28, 12, 11, 8, 11, 12, 12, 12, 11, 18, 10, 10],
            title=f"{ENTITY} · 附件01 在途与已到PO行台账（{N_LINES}行，快照日{SNAPSHOT.isoformat()}）",
            notes=["口径：本表只提供采购订单行、承诺交期、需求日期与主数据；实际到货事件见附件02，物流ETA见附件03。",
                   "承诺交期为供应商最近一次书面确认日期；需求日期为门店与仓配补货要求日期。"])
ws2 = wb.create_sheet("供应商主数据")
sup_rows = []
for s in SUPPLIERS:
    sup_rows.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], "有效"])
write_table(ws2, 1,
            ["供应商编码", "供应商名称", "所在区域", "主营品类", "标准提前期天", "合同准点率目标", "质量评分", "账期", "合作状态"],
            sup_rows, fmts={5: INT_FMT, 6: PCT2_FMT, 7: NUM2_FMT}, widths=[11, 26, 12, 14, 12, 14, 10, 12, 10],
            title=f"{ENTITY} · 附件01 核心供应商主数据（{len(SUPPLIERS)}家）",
            notes=["口径：合同准点率目标与质量评分是供应商管理输入，不代表本期实际准点率。"])
ws3 = wb.create_sheet("SKU需求与库存")
sku_rows = []
for s in SKUS:
    sku_rows.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8]])
write_table(ws3, 1,
            ["SKU", "商品名称", "品类", "单位", "日均需求", "快照日可用库存", "安全库存", "保质期月", "主供应商编码"],
            sku_rows, fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT}, widths=[16, 28, 12, 8, 10, 14, 11, 10, 12],
            title=f"{ENTITY} · 附件01 SKU需求与库存快照（{len(SKUS)}个SKU，{SNAPSHOT.isoformat()}）",
            notes=["口径：日均需求按近28天门店与电商出库移动平均；快照日可用库存不含在途PO。"])
wb.save(os.path.join(ATT, "附件01_在途PO与供应商主台账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 到货验收事件台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "验收事件"
rcv_rows = []
for r in receipt_events:
    rcv_rows.append([r["rid"], r["line"], r["po"], r["supplier"], r["sku"], r["date"], r["qty"],
                     r["warehouse"], r["qc"], r["inspector"], f"WMS/{r['line']}/{r['date']:%Y%m%d}"])
write_table(ws, 1,
            ["验收事件号", "PO行号", "PO号", "供应商编码", "SKU", "收货日期", "收货数量", "收货仓", "质检状态", "验收员", "WMS凭证位置"],
            rcv_rows, fmts={6: DATE_FMT, 7: INT_FMT}, widths=[14, 10, 14, 11, 16, 12, 10, 18, 10, 9, 28],
            title=f"{ENTITY} · 附件02 到货验收事件台账（{N_RECEIPTS}条，截至{SNAPSHOT.isoformat()}）",
            notes=["口径：同一PO行可有多次部分到货；收货数量以仓配WMS过账数量为准，质检让步接收仍计入到货数量。"])
ws2 = wb.create_sheet("验收字段口径")
field_rows = [
    ["验收事件号", "WMS收货过账事件编号，全局唯一"],
    ["PO行号", "与附件01 PO行台账的PO行号一致"],
    ["收货日期", "仓配中心实际收货过账日期，不使用供应商发货日期替代"],
    ["收货数量", "本次事件过账数量，单位为附件01 SKU单位"],
    ["质检状态", "合格或让步接收；不合格未入库数量不进入本台账"],
    ["WMS凭证位置", "可回查收货单、质检单与批次绑定记录"],
]
write_table(ws2, 1, ["字段", "口径说明"], field_rows, widths=[16, 100],
            title=f"{ENTITY} · 附件02 验收事件字段口径")
wb.save(os.path.join(ATT, "附件02_到货验收事件台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 物流节点与最新ETA
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "发运与ETA"
ship_rows = []
for r in shipment_rows:
    ship_rows.append([r["ship_no"], r["line"], r["po"], r["supplier"], r["ship_date"], r["origin"],
                      r["node"], r["node_date"], r["carrier"], r["eta"], r["warehouse"]])
write_table(ws, 1,
            ["发运编号", "PO行号", "PO号", "供应商编码", "发运日期", "始发区域", "当前节点", "节点日期", "承运商", "最新ETA", "目的仓"],
            ship_rows, fmts={5: DATE_FMT, 8: DATE_FMT, 10: DATE_FMT}, widths=[14, 10, 14, 11, 12, 12, 20, 12, 12, 12, 18],
            title=f"{ENTITY} · 附件03 物流节点与最新ETA（{N_SHIPMENTS}行，截至{SNAPSHOT.isoformat()}）",
            notes=["口径：最新ETA为供应商或承运商在快照日前最后一次确认预计到仓日期；已送达行ETA与最近到货日期一致。",
                   "供应商备货中行尚无发运日期；运输中行已有关键节点但尚未全部收货。"])
ws2 = wb.create_sheet("物流字段口径")
logi_rows = [
    ["发运日期", "货物离开供应商或承运商揽收日期；未发运时为空"],
    ["当前节点", "供应商生产/备货、区域干线运输中、已入仓三类节点"],
    ["节点日期", "当前节点最近一次更新日期"],
    ["最新ETA", "最新预计到仓日期；用于未齐套PO开口风险测算，不反写历史实际到货"],
    ["目的仓", "本次PO行指定收货仓"],
]
write_table(ws2, 1, ["字段", "口径说明"], logi_rows, widths=[16, 100],
            title=f"{ENTITY} · 附件03 物流节点字段口径")
wb.save(os.path.join(ATT, "附件03_物流节点与最新ETA.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 延期预警分级与催交规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "预警分级规则"
rule_rows = [
    ["已齐套行偏差", "实际偏差天数=最近到货日期-承诺交期；负数表示提前，0表示准点"],
    ["未齐套行开口逾期", "开口逾期天数=MAX(0,监控快照日-承诺交期)"],
    ["未齐套行ETA偏差", "ETA偏差天数=最新ETA-承诺交期"],
    ["监控偏差天数", "已齐套行取实际偏差；未齐套行取MAX(ETA偏差,开口逾期,0)"],
    ["正常", "监控偏差天数≤0；恰为0按正常，不作为延期"],
    ["黄色预警", "监控偏差天数1~3天；恰为3仍属黄色"],
    ["橙色预警", "监控偏差天数4~7天；恰为4进入橙色，恰为7仍属橙色"],
    ["红色预警", "监控偏差天数≥8天；恰为8进入红色"],
    ["缺口数量", "未齐套行按MIN(开口数量,MAX(0,(最新ETA-预计断货日期)×日均需求))测算"],
    ["预计断货日期", "监控快照日+ROUNDDOWN(快照日可用库存÷MAX(日均需求,1),0)天"],
]
write_table(ws, 1, ["规则主题", "执行口径"], rule_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 延期预警分级计算规则",
            notes=["口径：所有日期差按自然日；监控快照日为2026-04-20；金额使用Decimal+ROUND_HALF_UP保留2位。"])
ws2 = wb.create_sheet("催交升级矩阵")
esc_rows = [
    ["正常", "常规跟踪", "采购专员", "5个工作日内复核下一次节点", "不启用替代供应商"],
    ["黄色预警", "例行催交，要求供应商确认装运节点", "采购专员", "3个工作日内取得书面回复", "不启用替代供应商"],
    ["橙色预警", "重点催交；存在断货或替代提前量时锁定替代产能", "品类采购", "2个工作日内复核ETA", "可做备选产能锁定"],
    ["红色预警", "立即催交并升级采购经理；替代供应商可满足提前量时同步分流", "采购经理", "1个工作日内形成处置结论", "优先启用替代分流"],
    ["已齐套红色", "复盘延期根因并扣减供应商绩效", "采购经理", "5个工作日内完成复盘", "不再分流该PO行"],
]
write_table(ws2, 1, ["触发层级", "催交动作", "责任角色", "时限要求", "替代供应商策略"], esc_rows,
            widths=[14, 58, 12, 28, 24], title=f"{ENTITY} · 附件04 催交升级与替代启用矩阵")
ws3 = wb.create_sheet("绩效判定规则")
perf_rows = [
    ["供应商准时率", "已齐套且实际偏差天数≤0的PO行数÷已齐套PO行数，保留6位小数"],
    ["平均实际偏差", "已齐套PO行实际偏差天数算术平均，保留2位；提前为负数"],
    ["稳定", "准时率≥90%且最大实际偏差≤3天"],
    ["关注", "未达稳定但准时率≥70%且红色预警行数≤1"],
    ["重点整改", "未达到稳定或关注条件"],
]
write_table(ws3, 1, ["指标/等级", "判定口径"], perf_rows, widths=[18, 100],
            title=f"{ENTITY} · 附件04 供应商交期绩效判定规则")
wb.save(os.path.join(ATT, "附件04_延期预警分级与催交规则.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 替代供应商与可供性矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "替代供应商矩阵"
alt_rows_out = []
for r in ALT_ROWS:
    alt_rows_out.append([r[0], SKU_BY_CODE[r[0]][1], SKU_BY_CODE[r[0]][2], r[1], r[2], r[3],
                         r[4], r[5], r[6], r[7], r[8]])
write_table(ws, 1,
            ["SKU", "商品名称", "品类", "替代供应商编码", "替代供应商名称", "资质状态", "替代提前期天", "可供数量", "替代单价元", "质量评分", "最小起订量"],
            alt_rows_out, fmts={7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT},
            widths=[16, 28, 12, 13, 26, 12, 12, 11, 11, 10, 11],
            title=f"{ENTITY} · 附件05 替代供应商与可供性矩阵（{len(ALT_ROWS)}个SKU）",
            notes=["口径：可供数量为快照日后一次补货周期内已确认可锁定产能；替代提前期从2026-04-20起算。",
                   "替代供应商仅为合格备选资源，是否启用必须结合原PO开口数量、ETA偏差、断货风险与价格溢价判断。"])
ws2 = wb.create_sheet("替代启用口径")
alt_rule_rows = [
    ["替代可供日期", "2026-04-20+替代提前期天"],
    ["替代价格溢价率", "(替代单价-原PO含税单价)÷MAX(原PO含税单价,1)，保留6位小数"],
    ["建议替代数量", "未齐套、橙色/红色、替代可供日期早于最新ETA且可供数量>0时，取MIN(开口数量,可供数量,MAX(预计缺口数量,ROUND(开口数量×30%,0)))"],
    ["不启用情形", "已齐套、正常/黄色、替代可供日期不早于最新ETA、替代可供数量为0"],
    ["审批边界", "替代分流不取消原PO；先锁量，原供应商恢复承诺后可回调分流比例"],
]
write_table(ws2, 1, ["规则主题", "执行口径"], alt_rule_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 替代供应商启用口径")
wb.save(os.path.join(ATT, "附件05_替代供应商与可供性矩阵.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：供应商交期监控底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "交期监控结论总览"
ws_det = wb.create_sheet("在途PO明细测算")
ws_rcv = wb.create_sheet("到货验收归集")
ws_sup = wb.create_sheet("供应商准点绩效")
ws_cat = wb.create_sheet("品类延期分析")
ws_warn = wb.create_sheet("延期预警分级")
ws_rec = wb.create_sheet("催交替代建议")
ws_cls = wb.create_sheet("勾稽闭合校验")
ws_rep = wb.create_sheet("交期监控报告")

DET = "'在途PO明细测算'"
RCPT = "'到货验收归集'"
SUPS = "'供应商准点绩效'"
CATSHT = "'品类延期分析'"
WARNS = "'延期预警分级'"
RECS = "'催交替代建议'"
CLSS = "'勾稽闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_LINES - 1              # 4..45
R_FIRST, R_LAST = 4, 4 + N_RECEIPTS - 1           # 4..52
S_FIRST, S_LAST = 4, 4 + len(SUPPLIERS) - 1       # 4..9
C_FIRST, C_LAST = 4, 4 + len(CATS) - 1            # 4..9
G_FIRST, G_LAST = 4, 7                            # 正常/黄/橙/红
RCL_FIRST = 4
RD = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RR = lambda col: f"{RCPT}!${col}${R_FIRST}:${col}${R_LAST}"
RSUP = lambda col: f"{SUPS}!${col}${S_FIRST}:${col}${S_LAST}"
RCAT = lambda col: f"{CATSHT}!${col}${C_FIRST}:${col}${C_LAST}"
RWARN = lambda col: f"{WARNS}!${col}${G_FIRST}:${col}${G_LAST}"

# ---- Sheet3 到货验收归集（输入事实归集层） ----
rcv_head = ["验收事件号", "PO行号", "PO号", "供应商编码", "SKU", "收货日期", "收货数量", "收货金额元", "收货仓", "质检状态", "验收员"]
for c, h in enumerate(rcv_head, 1):
    put(ws_rcv, 3, c, h, bold=True, fill=HDR_FILL)
ws_rcv.cell(row=1, column=1, value=f"{ENTITY} · 到货验收事件归集（{N_RECEIPTS}条）").font = TITLE_FONT
ws_rcv.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rcv_head))
for i, r in enumerate(receipt_events, R_FIRST):
    vals = [r["rid"], r["line"], r["po"], r["supplier"], r["sku"], r["date"], r["qty"], r["amount"], r["warehouse"], r["qc"], r["inspector"]]
    fmts = {6: DATE_FMT, 7: INT_FMT, 8: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_rcv, i, c, v, fmt=fmts.get(c))
autowidth(ws_rcv, [14, 10, 14, 11, 16, 12, 10, 12, 18, 10, 9])
wrap_all(ws_rcv)
print("receipt sheet done")

# ---- Sheet2 在途PO明细测算 ----
det_head = [
    "PO行号", "PO号", "供应商编码", "供应商名称", "SKU", "商品名称", "品类", "订购数量", "单位", "含税单价元",
    "订单金额元", "已收数量", "开口数量", "开口金额元", "收货事件数", "首次到货日期", "最近到货日期", "到货状态",
    "承诺交期", "最新ETA", "实际偏差天数", "开口逾期天数", "ETA偏差天数", "监控偏差天数", "预警等级",
    "快照日库存", "日均需求", "库存覆盖天数", "预计断货日期", "预计缺口数量", "缺口风险金额元",
    "替代供应商编码", "替代提前期天", "替代可供数量", "替代单价元", "替代可供日期", "替代价格溢价率", "建议替代数量", "建议动作",
]
for c, h in enumerate(det_head, 1):
    put(ws_det, 3, c, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · 在途PO交期明细测算（{N_LINES}行，快照日{SNAPSHOT.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, x in enumerate(lines, D_FIRST):
    first_cache = excel_serial(x["first_receipt"]) if x["first_receipt"] else "无到货"
    last_cache = excel_serial(x["last_receipt"]) if x["last_receipt"] else "无到货"
    actual_cache = x["actual_dev"] if x["actual_dev"] is not None else "未齐套"
    snap_formula = f"DATE({SNAPSHOT.year},{SNAPSHOT.month},{SNAPSHOT.day})"
    vals = [
        x["lid"], x["po"], x["supplier"], x["supplier_name"], x["sku"], x["sku_name"], x["cat"],
        x["qty"], x["unit"], x["price"],
        (f"=ROUND(H{i}*J{i},2)", x["amount"]),
        (f"=SUMIFS({RR('G')},{RR('B')},A{i})", x["received"]),
        (f"=H{i}-L{i}", x["open_qty"]),
        (f"=ROUND(M{i}*J{i},2)", x["open_amount"]),
        (f"=COUNTIFS({RR('B')},A{i})", x["event_count"]),
        (f"=IF(O{i}=0,\"无到货\",AGGREGATE(15,6,{RR('F')}/({RR('B')}=A{i}),1))", first_cache),
        (f"=IF(O{i}=0,\"无到货\",AGGREGATE(14,6,{RR('F')}/({RR('B')}=A{i}),1))", last_cache),
        (f"=IF(M{i}=0,\"已齐套\",IF(L{i}=0,\"未到货\",\"部分到货\"))", x["status"]),
        x["promise"], x["eta"],
        (f"=IF(R{i}=\"已齐套\",Q{i}-S{i},\"未齐套\")", actual_cache),
        (f"=IF(R{i}=\"已齐套\",0,MAX(0,{snap_formula}-S{i}))", x["overdue_open"]),
        (f"=IF(R{i}=\"已齐套\",U{i},T{i}-S{i})", x["eta_dev"] if x["status"] != "已齐套" else x["actual_dev"]),
        (f"=IF(R{i}=\"已齐套\",U{i},MAX(W{i},V{i},0))", x["monitor_dev"]),
        (f"=IF(X{i}<=0,\"正常\",IF(X{i}<={YELLOW_MAX},\"黄色预警\",IF(X{i}<={ORANGE_MAX},\"橙色预警\",\"红色预警\")))", x["grade"]),
        x["on_hand"], x["daily_demand"],
        (f"=ROUNDDOWN(Z{i}/MAX(AA{i},1),0)", x["cover_days"]),
        (f"={snap_formula}+AB{i}", excel_serial(x["stockout_date"])),
        (f"=IF(M{i}>0,MIN(M{i},MAX(0,(T{i}-AC{i})*AA{i})),0)", x["shortage_qty"]),
        (f"=ROUND(AD{i}*J{i},2)", x["shortage_amt"]),
        x["alt_code"], x["alt_lead"], x["alt_cap"], x["alt_price"],
        (f"={snap_formula}+AG{i}", excel_serial(x["alt_ready"])),
        (f"=ROUND((AI{i}-J{i})/MAX(J{i},1),6)", x["alt_premium"]),
        (f"=IF(AND(M{i}>0,OR(Y{i}=\"红色预警\",Y{i}=\"橙色预警\"),AJ{i}<T{i},AH{i}>0),MIN(M{i},AH{i},MAX(AD{i},ROUND(M{i}*0.3,0))),0)", x["substitute_qty"]),
        (f"=IF(R{i}=\"已齐套\",IF(Y{i}=\"红色预警\",\"复盘延期根因并扣减供应商绩效\",IF(Y{i}=\"橙色预警\",\"要求供应商提交纠偏计划\",\"无需催交\")),IF(Y{i}=\"红色预警\",IF(AL{i}>0,\"立即催交原供应商，并启用替代供应商分流\",\"立即催交原供应商，升级采购经理督办\"),IF(Y{i}=\"橙色预警\",IF(AL{i}>0,\"重点催交，锁定替代产能作为备份\",\"重点催交原供应商，48小时复核ETA\"),IF(Y{i}=\"黄色预警\",\"例行催交，要求供应商确认装运节点\",\"常规跟踪\"))))", x["action"]),
    ]
    fmts = {
        8: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: INT_FMT, 14: NUM2_FMT, 15: INT_FMT,
        16: DATE_FMT, 17: DATE_FMT, 19: DATE_FMT, 20: DATE_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT,
        24: INT_FMT, 26: INT_FMT, 27: INT_FMT, 28: INT_FMT, 29: DATE_FMT, 30: INT_FMT, 31: NUM2_FMT,
        33: INT_FMT, 34: INT_FMT, 35: NUM2_FMT, 36: DATE_FMT, 37: PCT6_FMT, 38: INT_FMT,
    }
    for c, v in enumerate(vals, 1):
        put(ws_det, i, c, v, fmt=fmts.get(c))
autowidth(ws_det, [10, 14, 11, 24, 16, 26, 12, 10, 7, 11, 12, 10, 10, 12, 10, 12, 12, 10,
                   12, 12, 11, 11, 11, 11, 10, 11, 10, 11, 12, 11, 13, 13, 11, 11, 11, 12, 12, 11, 52])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet4 供应商准点绩效 ----
sup_head = ["供应商编码", "供应商名称", "PO行数", "订单金额元", "已齐套行数", "准点行数", "准时率",
            "平均实际偏差天", "最大实际偏差天", "红色预警行数", "橙色预警行数", "开口数量", "开口金额元",
            "预计缺口数量", "缺口风险金额元", "绩效判定", "管理建议"]
for c, h in enumerate(sup_head, 1):
    put(ws_sup, 3, c, h, bold=True, fill=HDR_FILL)
ws_sup.cell(row=1, column=1, value=f"{ENTITY} · 供应商准点绩效（{len(SUPPLIERS)}家）").font = TITLE_FONT
ws_sup.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sup_head))
for ri, s in enumerate(SUPPLIERS, S_FIRST):
    code = s[0]
    a = sup_agg[code]
    rb, re_ = sup_row_ranges[code]
    vals = [
        code, s[1],
        (f"=COUNTIFS({RD('C')},A{ri})", a["lines"]),
        (f"=SUMIFS({RD('K')},{RD('C')},A{ri})", a["amount"]),
        (f"=COUNTIFS({RD('C')},A{ri},{RD('R')},\"已齐套\")", a["closed"]),
        (f"=COUNTIFS({RD('C')},A{ri},{RD('R')},\"已齐套\",{RD('U')},\"<=0\")", a["ontime"]),
        (f"=ROUND(F{ri}/MAX(E{ri},1),6)", a["ontime_rate"]),
        (f"=ROUND(SUMIFS({RD('U')},{RD('C')},A{ri},{RD('R')},\"已齐套\")/MAX(E{ri},1),2)", a["avg_dev"]),
        (f"=MAX({DET}!$U${rb}:$U${re_})", a["max_dev"]),
        (f"=COUNTIFS({RD('C')},A{ri},{RD('Y')},\"红色预警\")", a["red"]),
        (f"=COUNTIFS({RD('C')},A{ri},{RD('Y')},\"橙色预警\")", a["orange"]),
        (f"=SUMIFS({RD('M')},{RD('C')},A{ri})", a["open_qty"]),
        (f"=SUMIFS({RD('N')},{RD('C')},A{ri})", a["open_amount"]),
        (f"=SUMIFS({RD('AD')},{RD('C')},A{ri})", a["shortage_qty"]),
        (f"=SUMIFS({RD('AE')},{RD('C')},A{ri})", a["shortage_amt"]),
        (f"=IF(AND(G{ri}>=0.9,I{ri}<=3),\"稳定\",IF(AND(G{ri}>=0.7,J{ri}<=1),\"关注\",\"重点整改\"))", a["verdict"]),
        (f"=IF(P{ri}=\"重点整改\",\"冻结新品订单并召开月度绩效复盘\",IF(P{ri}=\"关注\",\"纳入重点交期跟踪\",\"维持常规协同\"))", a["management"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: PCT6_FMT, 8: NUM2_FMT, 9: INT_FMT,
            10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: INT_FMT, 15: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_sup, ri, c, v, fmt=fmts.get(c))
sup_total_row = S_LAST + 1
sup_total_vals = [
    "合计", f"{len(SUPPLIERS)}家",
    (f"=SUM(C{S_FIRST}:C{S_LAST})", N_LINES),
    (f"=SUM(D{S_FIRST}:D{S_LAST})", TOTAL_AMOUNT),
    (f"=SUM(E{S_FIRST}:E{S_LAST})", len(CLOSED_LINES)),
    (f"=SUM(F{S_FIRST}:F{S_LAST})", len(ONTIME_CLOSED)),
    (f"=ROUND(F{sup_total_row}/MAX(E{sup_total_row},1),6)", ratio6(len(ONTIME_CLOSED), len(CLOSED_LINES))),
    (f"=ROUND(SUM({RD('U')})/MAX(E{sup_total_row},1),2)", AVG_ACTUAL_DEV),
    (f"=MAX({RD('U')})", max(x["actual_dev"] for x in CLOSED_LINES)),
    (f"=SUM(J{S_FIRST}:J{S_LAST})", GRADE_COUNTS["红色预警"]),
    (f"=SUM(K{S_FIRST}:K{S_LAST})", GRADE_COUNTS["橙色预警"]),
    (f"=SUM(L{S_FIRST}:L{S_LAST})", TOTAL_OPEN_QTY),
    (f"=SUM(M{S_FIRST}:M{S_LAST})", TOTAL_OPEN_AMOUNT),
    (f"=SUM(N{S_FIRST}:N{S_LAST})", TOTAL_SHORTAGE_QTY),
    (f"=SUM(O{S_FIRST}:O{S_LAST})", TOTAL_SHORTAGE_AMT),
    "—", "—",
]
for c, v in enumerate(sup_total_vals, 1):
    put(ws_sup, sup_total_row, c, v, fmt={3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: PCT6_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: INT_FMT, 15: NUM2_FMT}.get(c), bold=True)
autowidth(ws_sup, [11, 26, 9, 14, 11, 10, 10, 13, 13, 12, 12, 10, 13, 12, 14, 11, 32])
wrap_all(ws_sup)
print("supplier sheet done")

# ---- Sheet5 品类延期分析 ----
cat_head = ["品类", "PO行数", "订单金额元", "已齐套行数", "准点行数", "准时率", "平均实际偏差天",
            "红色预警行数", "橙色预警行数", "开口数量", "开口金额元", "预计缺口数量", "缺口风险金额元", "品类结论"]
for c, h in enumerate(cat_head, 1):
    put(ws_cat, 3, c, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1, value=f"{ENTITY} · 品类延期分析（{len(CATS)}个品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ri, cat in enumerate(CATS, C_FIRST):
    a = cat_agg[cat]
    cat_conclusion = "存在红色延期" if a["red"] else "存在橙色风险" if a["orange"] else "受控"
    vals = [
        cat,
        (f"=COUNTIFS({RD('G')},A{ri})", a["lines"]),
        (f"=SUMIFS({RD('K')},{RD('G')},A{ri})", a["amount"]),
        (f"=COUNTIFS({RD('G')},A{ri},{RD('R')},\"已齐套\")", a["closed"]),
        (f"=COUNTIFS({RD('G')},A{ri},{RD('R')},\"已齐套\",{RD('U')},\"<=0\")", a["ontime"]),
        (f"=ROUND(E{ri}/MAX(D{ri},1),6)", a["ontime_rate"]),
        (f"=ROUND(SUMIFS({RD('U')},{RD('G')},A{ri},{RD('R')},\"已齐套\")/MAX(D{ri},1),2)", a["avg_dev"]),
        (f"=COUNTIFS({RD('G')},A{ri},{RD('Y')},\"红色预警\")", a["red"]),
        (f"=COUNTIFS({RD('G')},A{ri},{RD('Y')},\"橙色预警\")", a["orange"]),
        (f"=SUMIFS({RD('M')},{RD('G')},A{ri})", a["open_qty"]),
        (f"=SUMIFS({RD('N')},{RD('G')},A{ri})", a["open_amount"]),
        (f"=SUMIFS({RD('AD')},{RD('G')},A{ri})", a["shortage_qty"]),
        (f"=SUMIFS({RD('AE')},{RD('G')},A{ri})", a["shortage_amt"]),
        (f"=IF(H{ri}>0,\"存在红色延期\",IF(I{ri}>0,\"存在橙色风险\",\"受控\"))", cat_conclusion),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cat, ri, c, v, fmt=fmts.get(c))
cat_total_row = C_LAST + 1
cat_total_vals = [
    "合计",
    (f"=SUM(B{C_FIRST}:B{C_LAST})", N_LINES),
    (f"=SUM(C{C_FIRST}:C{C_LAST})", TOTAL_AMOUNT),
    (f"=SUM(D{C_FIRST}:D{C_LAST})", len(CLOSED_LINES)),
    (f"=SUM(E{C_FIRST}:E{C_LAST})", len(ONTIME_CLOSED)),
    (f"=ROUND(E{cat_total_row}/MAX(D{cat_total_row},1),6)", ratio6(len(ONTIME_CLOSED), len(CLOSED_LINES))),
    (f"=ROUND(SUM({RD('U')})/MAX(D{cat_total_row},1),2)", AVG_ACTUAL_DEV),
    (f"=SUM(H{C_FIRST}:H{C_LAST})", GRADE_COUNTS["红色预警"]),
    (f"=SUM(I{C_FIRST}:I{C_LAST})", GRADE_COUNTS["橙色预警"]),
    (f"=SUM(J{C_FIRST}:J{C_LAST})", TOTAL_OPEN_QTY),
    (f"=SUM(K{C_FIRST}:K{C_LAST})", TOTAL_OPEN_AMOUNT),
    (f"=SUM(L{C_FIRST}:L{C_LAST})", TOTAL_SHORTAGE_QTY),
    (f"=SUM(M{C_FIRST}:M{C_LAST})", TOTAL_SHORTAGE_AMT),
    "—",
]
for c, v in enumerate(cat_total_vals, 1):
    put(ws_cat, cat_total_row, c, v, fmt={2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: NUM2_FMT}.get(c), bold=True)
autowidth(ws_cat, [14, 9, 14, 11, 10, 10, 13, 12, 12, 10, 13, 12, 14, 13])
wrap_all(ws_cat)
print("category sheet done")

# ---- Sheet6 延期预警分级 ----
warn_head = ["预警等级", "分级口径", "PO行数", "未齐套行数", "开口数量", "开口金额元", "预计缺口数量", "缺口风险金额元", "管理动作"]
for c, h in enumerate(warn_head, 1):
    put(ws_warn, 3, c, h, bold=True, fill=HDR_FILL)
ws_warn.cell(row=1, column=1, value=f"{ENTITY} · 延期预警分级汇总").font = TITLE_FONT
ws_warn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(warn_head))
grade_meta = {
    "正常": ("监控偏差≤0天", "常规跟踪"),
    "黄色预警": ("监控偏差1~3天", "采购专员3个工作日内催交"),
    "橙色预警": ("监控偏差4~7天", "品类采购2个工作日内复核ETA并锁定备选产能"),
    "红色预警": ("监控偏差≥8天", "采购经理1个工作日内升级督办并评估替代分流"),
}
for ri, g in enumerate(["正常", "黄色预警", "橙色预警", "红色预警"], G_FIRST):
    rows_g = [x for x in lines if x["grade"] == g]
    open_g = [x for x in rows_g if x["status"] != "已齐套"]
    agg = grade_agg[g]
    vals = [
        g, grade_meta[g][0],
        (f"=COUNTIF({RD('Y')},A{ri})", len(rows_g)),
        (f"=COUNTIFS({RD('Y')},A{ri},{RD('R')},\"<>已齐套\")", len(open_g)),
        (f"=SUMIFS({RD('M')},{RD('Y')},A{ri})", agg["open_qty"]),
        (f"=SUMIFS({RD('N')},{RD('Y')},A{ri})", agg["open_amount"]),
        (f"=SUMIFS({RD('AD')},{RD('Y')},A{ri})", agg["shortage_qty"]),
        (f"=SUMIFS({RD('AE')},{RD('Y')},A{ri})", agg["shortage_amt"]),
        grade_meta[g][1],
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_warn, ri, c, v, fmt=fmts.get(c))

# 例外清单：红色在前、橙色其次，按监控偏差降序。
exception_lines = sorted([x for x in lines if x["grade"] in ("红色预警", "橙色预警")],
                         key=lambda x: (0 if x["grade"] == "红色预警" else 1, -x["monitor_dev"], x["lid"]))
EXC_HEAD_ROW = 11
EXC_FIRST = EXC_HEAD_ROW + 1
exc_head = ["PO行号", "供应商", "SKU", "到货状态", "承诺交期", "最新ETA", "监控偏差天数", "预警等级", "开口数量", "预计缺口数量", "建议动作"]
ws_warn.cell(row=9, column=1, value=f"红色/橙色例外清单（{len(exception_lines)}行）").font = TITLE_FONT
for c, h in enumerate(exc_head, 1):
    put(ws_warn, EXC_HEAD_ROW, c, h, bold=True, fill=HDR_FILL)
for rr, x in enumerate(exception_lines, EXC_FIRST):
    src = x["seq"] + 3
    vals = [
        (f"={DET}!A{src}", x["lid"]),
        (f"={DET}!D{src}", x["supplier_name"]),
        (f"={DET}!E{src}", x["sku"]),
        (f"={DET}!R{src}", x["status"]),
        (f"={DET}!S{src}", excel_serial(x["promise"])),
        (f"={DET}!T{src}", excel_serial(x["eta"])),
        (f"={DET}!X{src}", x["monitor_dev"]),
        (f"={DET}!Y{src}", x["grade"]),
        (f"={DET}!M{src}", x["open_qty"]),
        (f"={DET}!AD{src}", x["shortage_qty"]),
        (f"={DET}!AM{src}", x["action"]),
    ]
    fmts = {5: DATE_FMT, 6: DATE_FMT, 7: INT_FMT, 9: INT_FMT, 10: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_warn, rr, c, v, fmt=fmts.get(c))
EXC_LAST = EXC_FIRST + len(exception_lines) - 1
autowidth(ws_warn, [11, 26, 16, 10, 12, 12, 13, 10, 10, 12, 54])
wrap_all(ws_warn)
print("warning sheet done")

# ---- Sheet7 催交替代建议 ----
rec_head = ["PO行号", "供应商", "SKU", "开口数量", "承诺交期", "最新ETA", "预警等级", "预计缺口数量",
            "替代供应商", "替代可供日期", "建议替代数量", "替代价格溢价率", "建议动作", "责任角色", "处置期限"]
for c, h in enumerate(rec_head, 1):
    put(ws_rec, 3, c, h, bold=True, fill=HDR_FILL)
ws_rec.cell(row=1, column=1, value=f"{ENTITY} · 催交与替代供应商建议（未齐套{len(OPEN_LINES)}行）").font = TITLE_FONT
ws_rec.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rec_head))
open_sorted = sorted(OPEN_LINES, key=lambda x: ({"红色预警": 0, "橙色预警": 1, "黄色预警": 2, "正常": 3}[x["grade"]], -x["monitor_dev"], x["lid"]))
REC_FIRST = 4
for rr, x in enumerate(open_sorted, REC_FIRST):
    src = x["seq"] + 3
    vals = [
        (f"={DET}!A{src}", x["lid"]),
        (f"={DET}!D{src}", x["supplier_name"]),
        (f"={DET}!E{src}", x["sku"]),
        (f"={DET}!M{src}", x["open_qty"]),
        (f"={DET}!S{src}", excel_serial(x["promise"])),
        (f"={DET}!T{src}", excel_serial(x["eta"])),
        (f"={DET}!Y{src}", x["grade"]),
        (f"={DET}!AD{src}", x["shortage_qty"]),
        x["alt_name"],
        (f"={DET}!AJ{src}", excel_serial(x["alt_ready"])),
        (f"={DET}!AL{src}", x["substitute_qty"]),
        (f"={DET}!AK{src}", x["alt_premium"]),
        (f"={DET}!AM{src}", x["action"]),
        (f"=IF(G{rr}=\"红色预警\",\"采购经理\",IF(G{rr}=\"橙色预警\",\"品类采购\",\"采购专员\"))", x["owner"]),
        (f"=DATE({SNAPSHOT.year},{SNAPSHOT.month},{SNAPSHOT.day})+IF(G{rr}=\"红色预警\",1,IF(G{rr}=\"橙色预警\",2,3))", excel_serial(x["action_due"])),
    ]
    fmts = {4: INT_FMT, 5: DATE_FMT, 6: DATE_FMT, 8: INT_FMT, 10: DATE_FMT, 11: INT_FMT, 12: PCT6_FMT, 15: DATE_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_rec, rr, c, v, fmt=fmts.get(c))
REC_LAST = REC_FIRST + len(open_sorted) - 1
autowidth(ws_rec, [10, 26, 16, 10, 12, 12, 10, 12, 26, 12, 12, 13, 54, 10, 12])
wrap_all(ws_rec)
print("recommendation sheet done")

# ---- Sheet8 勾稽闭合校验 ----
cls_head = ["校验项目", "口径一", "口径二", "口径三", "口径四", "最大绝对差", "判定"]
for c, h in enumerate(cls_head, 1):
    put(ws_cls, 3, c, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 交期监控勾稽闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))

def closure_row(ri, name, vals, diff_formula, cache_vals, fmt=NUM2_FMT):
    """写一行闭合校验。vals/cache_vals长度4，空口径用—。"""
    put(ws_cls, ri, 1, name)
    for c in range(2, 6):
        v = vals[c - 2]
        cv = cache_vals[c - 2]
        if v is None:
            put(ws_cls, ri, c, "—")
        else:
            put(ws_cls, ri, c, (v, cv), fmt=fmt)
    put(ws_cls, ri, 6, (diff_formula, Decimal("0")), fmt=fmt)
    put(ws_cls, ri, 7, (f"=IF(F{ri}=0,\"闭合\",\"不闭合\")", "闭合"))

# 1 PO行数：明细/供应商/品类/预警四维一致
closure_row(
    4, "PO行数",
    [f"=COUNTA({RD('A')})", f"=SUM({RSUP('C')})", f"=SUM({RCAT('B')})", f"=SUM({RWARN('C')})"],
    f"=MAX(ABS(B4-C4),ABS(B4-D4),ABS(B4-E4))",
    [N_LINES, N_LINES, N_LINES, N_LINES], INT_FMT)
# 2 到货状态计数：总数=已齐套+部分+未到货
closure_row(
    5, "到货状态计数闭合",
    [f"=COUNTA({RD('A')})",
     f"=COUNTIF({RD('R')},\"已齐套\")+COUNTIF({RD('R')},\"部分到货\")+COUNTIF({RD('R')},\"未到货\")",
     None, None],
    f"=ABS(B5-C5)",
    [N_LINES, N_LINES, None, None], INT_FMT)
# 3 预警计数：总数=正常+黄+橙+红
closure_row(
    6, "预警等级计数闭合",
    [f"=COUNTA({RD('A')})",
     f"=COUNTIF({RD('Y')},\"正常\")+COUNTIF({RD('Y')},\"黄色预警\")+COUNTIF({RD('Y')},\"橙色预警\")+COUNTIF({RD('Y')},\"红色预警\")",
     None, None],
    f"=ABS(B6-C6)",
    [N_LINES, N_LINES, None, None], INT_FMT)
# 4 订单金额：明细/供应商/品类一致
closure_row(
    7, "订单金额合计",
    [f"=SUM({RD('K')})", f"=SUM({RSUP('D')})", f"=SUM({RCAT('C')})", None],
    f"=ROUND(MAX(ABS(B7-C7),ABS(B7-D7)),2)",
    [TOTAL_AMOUNT, TOTAL_AMOUNT, TOTAL_AMOUNT, None], NUM2_FMT)
# 5 开口数量：明细/供应商/品类/催交建议一致
closure_row(
    8, "开口数量合计",
    [f"=SUM({RD('M')})", f"=SUM({RSUP('L')})", f"=SUM({RCAT('J')})", f"=SUM({RECS}!$D${REC_FIRST}:$D${REC_LAST})"],
    f"=MAX(ABS(B8-C8),ABS(B8-D8),ABS(B8-E8))",
    [TOTAL_OPEN_QTY, TOTAL_OPEN_QTY, TOTAL_OPEN_QTY, TOTAL_OPEN_QTY], INT_FMT)
# 6 开口金额：明细/供应商/品类/预警层一致
closure_row(
    9, "开口金额合计",
    [f"=SUM({RD('N')})", f"=SUM({RSUP('M')})", f"=SUM({RCAT('K')})", f"=SUM({RWARN('F')})"],
    f"=ROUND(MAX(ABS(B9-C9),ABS(B9-D9),ABS(B9-E9)),2)",
    [TOTAL_OPEN_AMOUNT, TOTAL_OPEN_AMOUNT, TOTAL_OPEN_AMOUNT, TOTAL_OPEN_AMOUNT], NUM2_FMT)
# 7 缺口数量：明细/供应商/品类/预警层一致
closure_row(
    10, "预计缺口数量合计",
    [f"=SUM({RD('AD')})", f"=SUM({RSUP('N')})", f"=SUM({RCAT('L')})", f"=SUM({RWARN('G')})"],
    f"=MAX(ABS(B10-C10),ABS(B10-D10),ABS(B10-E10))",
    [TOTAL_SHORTAGE_QTY, TOTAL_SHORTAGE_QTY, TOTAL_SHORTAGE_QTY, TOTAL_SHORTAGE_QTY], INT_FMT)
# 8 缺口金额：明细/供应商/品类/预警层一致
closure_row(
    11, "缺口风险金额合计",
    [f"=SUM({RD('AE')})", f"=SUM({RSUP('O')})", f"=SUM({RCAT('M')})", f"=SUM({RWARN('H')})"],
    f"=ROUND(MAX(ABS(B11-C11),ABS(B11-D11),ABS(B11-E11)),2)",
    [TOTAL_SHORTAGE_AMT, TOTAL_SHORTAGE_AMT, TOTAL_SHORTAGE_AMT, TOTAL_SHORTAGE_AMT], NUM2_FMT)
# 9 验收事件数：验收层=明细事件数合计
closure_row(
    12, "验收事件数",
    [f"=COUNTA({RR('A')})", f"=SUM({RD('O')})", None, None],
    f"=ABS(B12-C12)",
    [N_RECEIPTS, N_RECEIPTS, None, None], INT_FMT)
# 10 替代数量：明细层=建议层
closure_row(
    13, "建议替代数量合计",
    [f"=SUM({RD('AL')})", f"=SUM({RECS}!$K${REC_FIRST}:$K${REC_LAST})", None, None],
    f"=ABS(B13-C13)",
    [TOTAL_SUB_QTY, TOTAL_SUB_QTY, None, None], INT_FMT)
CLS_LAST = 13
autowidth(ws_cls, [20, 17, 17, 17, 17, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 交期监控结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 供应商交期监控结论总览（快照日{SNAPSHOT.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
closed_rate = ratio6(len(ONTIME_CLOSED), len(CLOSED_LINES))
orange_red_rate = ratio6(GRADE_COUNTS["橙色预警"] + GRADE_COUNTS["红色预警"], N_LINES)
summary_rows = [
    ("监控快照日", SNAPSHOT, "日期", "统一监控时点"),
    ("承诺交期监控窗口", (f"=DATE({MONITOR_END.year},{MONITOR_END.month},{MONITOR_END.day})-DATE({MONITOR_START.year},{MONITOR_START.month},{MONITOR_START.day})+1", MONITOR_DAYS), "天", f"{MONITOR_START.isoformat()}至{MONITOR_END.isoformat()}含首尾"),
    ("核心供应商数", (f"=COUNTA({RSUP('A')})", len(SUPPLIERS)), "家", "附件01供应商主数据"),
    ("监控SKU数", len(SKUS), "个", "附件01 SKU需求与库存快照"),
    ("PO行数", (f"=COUNTA({RD('A')})", N_LINES), "行", "附件01 PO行台账"),
    ("验收事件数", (f"=COUNTA({RR('A')})", N_RECEIPTS), "条", "附件02验收事件"),
    ("已齐套行数", (f"=COUNTIF({RD('R')},\"已齐套\")", STATUS_COUNTS["已齐套"]), "行", "开口数量=0"),
    ("部分到货行数", (f"=COUNTIF({RD('R')},\"部分到货\")", STATUS_COUNTS["部分到货"]), "行", "已收>0且开口>0"),
    ("未到货行数", (f"=COUNTIF({RD('R')},\"未到货\")", STATUS_COUNTS["未到货"]), "行", "已收=0"),
    ("订单金额合计", (f"=SUM({RD('K')})", TOTAL_AMOUNT), "元", "订购数量×含税单价"),
    ("开口数量合计", (f"=SUM({RD('M')})", TOTAL_OPEN_QTY), "最小销售单位", "订购数量-已收数量"),
    ("开口金额合计", (f"=SUM({RD('N')})", TOTAL_OPEN_AMOUNT), "元", "开口数量×含税单价"),
    ("正常行数", (f"=COUNTIF({RD('Y')},\"正常\")", GRADE_COUNTS["正常"]), "行", "监控偏差≤0天"),
    ("黄色预警行数", (f"=COUNTIF({RD('Y')},\"黄色预警\")", GRADE_COUNTS["黄色预警"]), "行", "监控偏差1~3天"),
    ("橙色预警行数", (f"=COUNTIF({RD('Y')},\"橙色预警\")", GRADE_COUNTS["橙色预警"]), "行", "监控偏差4~7天"),
    ("红色预警行数", (f"=COUNTIF({RD('Y')},\"红色预警\")", GRADE_COUNTS["红色预警"]), "行", "监控偏差≥8天"),
    ("橙红预警占比", (f"=ROUND((COUNTIF({RD('Y')},\"橙色预警\")+COUNTIF({RD('Y')},\"红色预警\"))/MAX(COUNTA({RD('A')}),1),6)", orange_red_rate), "比例", "橙色+红色行数÷PO行数"),
    ("已齐套准点率", (f"=ROUND(COUNTIFS({RD('R')},\"已齐套\",{RD('U')},\"<=0\")/MAX(COUNTIF({RD('R')},\"已齐套\"),1),6)", closed_rate), "比例", "已齐套且实际偏差≤0"),
    ("平均实际偏差", (f"=ROUND(SUMIFS({RD('U')},{RD('R')},\"已齐套\")/MAX(COUNTIF({RD('R')},\"已齐套\"),1),2)", AVG_ACTUAL_DEV), "天", "已齐套行算术平均"),
    ("最大监控偏差", (f"=MAX({RD('X')})", MAX_MONITOR_DEV), "天", "全量PO行监控偏差最大值"),
    ("预计缺口数量", (f"=SUM({RD('AD')})", TOTAL_SHORTAGE_QTY), "最小销售单位", "按ETA晚于预计断货日期测算"),
    ("缺口风险金额", (f"=SUM({RD('AE')})", TOTAL_SHORTAGE_AMT), "元", "缺口数量×含税单价"),
    ("建议替代数量", (f"=SUM({RD('AL')})", TOTAL_SUB_QTY), "最小销售单位", "替代启用规则实算"),
    ("替代建议行数", (f"=COUNTIF({RD('AL')},\">0\")", len(SUB_LINES)), "行", "建议替代数量>0"),
    ("需催交开口行数", (f"=COUNTIFS({RD('R')},\"<>已齐套\",{RD('Y')},\"<>正常\")", len(EXPEDITE_LINES)), "行", "未齐套且非正常的PO行"),
    ("最大勾稽差", (f"=MAX({CLSS}!$F$4:$F${CLS_LAST})", Decimal("0")), "元/单位", "计数与金额闭合差异最大值"),
    ("全部闭合", (f"=IF(MAX({CLSS}!$F$4:$F${CLS_LAST})=0,\"是\",\"否\")", "是"), "判定", "最大勾稽差=0"),
    ("边界判例覆盖项数", 5, "项", "0天准点、3天黄色上限、4天橙色下限、7天橙色上限、8天红色下限"),
]
for ri, row in enumerate(summary_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if c == 2:
            if ri == 4:
                fmt = DATE_FMT
            elif ri in {20, 21}:
                fmt = PCT6_FMT
            elif ri in {13, 15, 25}:
                fmt = NUM2_FMT
            elif ri == 22:
                fmt = NUM2_FMT
            elif isinstance(v, tuple) and isinstance(v[1], Decimal):
                fmt = NUM2_FMT
            elif isinstance(v, tuple) and isinstance(v[1], (int, float)):
                fmt = INT_FMT
        put(ws, ri, c, v, fmt=fmt)
autowidth(ws, [24, 18, 14, 58])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 交期监控报告（数值全部由上方实算变量生成） ----
focus_count = sum(1 for s in SUP_CODES if sup_agg[s]["verdict"] == "重点整改")
watch_count = sum(1 for s in SUP_CODES if sup_agg[s]["verdict"] == "关注")
stable_count = sum(1 for s in SUP_CODES if sup_agg[s]["verdict"] == "稳定")
riskiest_supplier = max(SUP_CODES, key=lambda s: (sup_agg[s]["shortage_amt"], sup_agg[s]["red"], sup_agg[s]["open_amount"]))
riskiest_cat = max(CATS, key=lambda c: (cat_agg[c]["shortage_amt"], cat_agg[c]["red"], cat_agg[c]["open_amount"]))
largest_open = max(OPEN_LINES, key=lambda x: (x["open_amount"], x["monitor_dev"]))
worst_line = max(lines, key=lambda x: x["monitor_dev"])
boundary_examples = {}
for bd in (0, 3, 4, 7, 8):
    hit = next((x for x in lines if x["monitor_dev"] == bd), None)
    assert hit is not None, f"缺边界判例 {bd}天"
    boundary_examples[bd] = hit
report_sections = [
    ("一、监控范围与口径",
     f"本次监控以{SNAPSHOT.isoformat()}为统一快照日，覆盖{len(SUPPLIERS)}家核心供应商、{len(SKUS)}个SKU、"
     f"{N_LINES}行采购订单与{N_RECEIPTS}条WMS验收事件；承诺交期窗口为{MONITOR_START.isoformat()}至{MONITOR_END.isoformat()}共{MONITOR_DAYS}天。"
     "已齐套行按最近到货日期与承诺交期计算实际偏差；未齐套行取ETA偏差、开口逾期与0三者最大值作为监控偏差。"
     "监控偏差≤0天为正常，1~3天黄色，4~7天橙色，≥8天红色。"),
    ("二、总体结论",
     f"监控订单金额合计{money(TOTAL_AMOUNT)}元，已收数量{TOTAL_RECEIVED:,}个最小销售单位，开口数量{TOTAL_OPEN_QTY:,}个，"
     f"开口金额{money(TOTAL_OPEN_AMOUNT)}元。已齐套{STATUS_COUNTS['已齐套']}行、部分到货{STATUS_COUNTS['部分到货']}行、未到货{STATUS_COUNTS['未到货']}行；"
     f"正常{GRADE_COUNTS['正常']}行、黄色预警{GRADE_COUNTS['黄色预警']}行、橙色预警{GRADE_COUNTS['橙色预警']}行、红色预警{GRADE_COUNTS['红色预警']}行，"
     f"橙红预警占比{pct6(GRADE_COUNTS['橙色预警'] + GRADE_COUNTS['红色预警'], N_LINES)}。"),
    ("三、承诺交期与实际到货偏差",
     f"已齐套行中准点或提前{len(ONTIME_CLOSED)}行，准点率{pct6(len(ONTIME_CLOSED), len(CLOSED_LINES))}；"
     f"平均实际偏差{AVG_ACTUAL_DEV}天，最大监控偏差{MAX_MONITOR_DEV}天。"
     f"最差行为{worst_line['lid']}（{worst_line['supplier_name']}，{worst_line['sku']}），监控偏差{worst_line['monitor_dev']}天，"
     f"状态为{worst_line['status']}。边界判例覆盖0天、3天、4天、7天、8天："
     f"{boundary_examples[0]['lid']}恰0天判正常，{boundary_examples[3]['lid']}恰3天判黄色，"
     f"{boundary_examples[4]['lid']}恰4天判橙色，{boundary_examples[7]['lid']}恰7天仍判橙色，"
     f"{boundary_examples[8]['lid']}恰8天升红色。"),
    ("四、供应商绩效结论",
     f"供应商绩效判定为：稳定{stable_count}家、关注{watch_count}家、重点整改{focus_count}家。"
     f"恒欣棉纺制品有限公司已齐套准点率{pct6(sup_agg['SUP-HX']['ontime'], sup_agg['SUP-HX']['closed'])}，判{sup_agg['SUP-HX']['verdict']}；"
     f"其余供应商未达到稳定或关注条件。"
     f"{SUP_BY_CODE[riskiest_supplier][1]}缺口风险金额最高，为{money(sup_agg[riskiest_supplier]['shortage_amt'])}元，"
     f"红色预警{sup_agg[riskiest_supplier]['red']}行，应冻结新品订单并召开月度绩效复盘。"),
    ("五、品类与断货风险",
     f"{riskiest_cat}为重点风险品类，开口金额{money(cat_agg[riskiest_cat]['open_amount'])}元，"
     f"预计缺口{cat_agg[riskiest_cat]['shortage_qty']:,}个最小销售单位，缺口风险金额{money(cat_agg[riskiest_cat]['shortage_amt'])}元。"
     f"全部PO预计缺口数量合计{TOTAL_SHORTAGE_QTY:,}个，缺口风险金额{money(TOTAL_SHORTAGE_AMT)}元。"
     f"最大开口金额行为{largest_open['lid']}，开口{largest_open['open_qty']:,}个，开口金额{money(largest_open['open_amount'])}元，"
     f"最新ETA为{largest_open['eta'].isoformat()}。"),
    ("六、催交与替代供应商建议",
     f"未齐套且非正常行共{len(EXPEDITE_LINES)}行需催交，其中红色开口行{len(RED_OPEN_LINES)}行、橙色开口行{len(ORANGE_OPEN_LINES)}行。"
     f"按替代可供日期早于最新ETA、橙色/红色、可供数量大于0的规则，{len(SUB_LINES)}行建议启用替代分流，"
     f"建议替代数量合计{TOTAL_SUB_QTY:,}个。红色开口行由采购经理1个工作日内督办，橙色开口行由品类采购2个工作日内复核ETA，"
     "替代分流先锁量不取消原PO，原供应商恢复承诺后可回调分流比例。"),
    ("七、勾稽闭合验证",
     f"PO行数、到货状态计数、预警等级计数、订单金额、开口数量、开口金额、预计缺口数量、缺口风险金额、验收事件数、建议替代数量共{CLS_LAST - 3}项校验，"
     "在明细层、供应商层、品类层、预警层与催交建议层之间逐项勾稽，最大绝对差0.00，全部判定闭合。"
     "订单金额勾稽满足：订单金额合计-已收事件金额合计=开口金额合计，差异0.00元。"),
]
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 供应商交期监控报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
r = 3
for title, body in report_sections:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 62 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十、保存交付物并做公式缓存与语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_供应商交期监控底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:12])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
wd = wbv["在途PO明细测算"]
wr = wbv["到货验收归集"]
wsu = wbv["供应商准点绩效"]
wc = wbv["品类延期分析"]
ww = wbv["延期预警分级"]
wre = wbv["催交替代建议"]
wk = wbv["勾稽闭合校验"]
wvsum = wbv["交期监控结论总览"]
errors = []

def decv(v):
    return D(v or 0)

# 1) 明细计数与金额勾稽
n_detail = sum(1 for i in range(D_FIRST, D_LAST + 1) if wd.cell(row=i, column=1).value)
if n_detail != N_LINES:
    errors.append(f"明细行数{n_detail}!={N_LINES}")
if sum(int(wd.cell(row=i, column=12).value or 0) for i in range(D_FIRST, D_LAST + 1)) != TOTAL_RECEIVED:
    errors.append("明细已收数量合计不等于验收事件合计")
if abs(sum(decv(wd.cell(row=i, column=11).value) for i in range(D_FIRST, D_LAST + 1)) - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append("明细订单金额合计不符")
if abs(sum(decv(wd.cell(row=i, column=14).value) for i in range(D_FIRST, D_LAST + 1)) - TOTAL_OPEN_AMOUNT) > Decimal("0.005"):
    errors.append("明细开口金额合计不符")
if abs(sum(decv(wd.cell(row=i, column=31).value) for i in range(D_FIRST, D_LAST + 1)) - TOTAL_SHORTAGE_AMT) > Decimal("0.005"):
    errors.append("明细缺口风险金额合计不符")
# 2) 状态/分级计数
for status, cnt in STATUS_COUNTS.items():
    got = sum(1 for i in range(D_FIRST, D_LAST + 1) if wd.cell(row=i, column=18).value == status)
    if got != cnt:
        errors.append(f"状态{status}计数{got}!={cnt}")
for grade, cnt in GRADE_COUNTS.items():
    got = sum(1 for i in range(D_FIRST, D_LAST + 1) if wd.cell(row=i, column=25).value == grade)
    if got != cnt:
        errors.append(f"预警{grade}计数{got}!={cnt}")
# 3) 供应商/品类总额闭合
if abs(decv(wsu.cell(row=sup_total_row, column=4).value) - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append("供应商层订单金额合计不符")
if abs(decv(wc.cell(row=cat_total_row, column=3).value) - TOTAL_AMOUNT) > Decimal("0.005"):
    errors.append("品类层订单金额合计不符")
if abs(decv(wsu.cell(row=sup_total_row, column=13).value) - TOTAL_OPEN_AMOUNT) > Decimal("0.005"):
    errors.append("供应商层开口金额不符")
if abs(decv(wc.cell(row=cat_total_row, column=11).value) - TOTAL_OPEN_AMOUNT) > Decimal("0.005"):
    errors.append("品类层开口金额不符")
# 4) 验收事件与建议层
n_rcv = sum(1 for i in range(R_FIRST, R_LAST + 1) if wr.cell(row=i, column=1).value)
if n_rcv != N_RECEIPTS:
    errors.append(f"验收事件行数{n_rcv}!={N_RECEIPTS}")
n_rec = sum(1 for i in range(REC_FIRST, REC_LAST + 1) if wre.cell(row=i, column=1).value)
if n_rec != len(OPEN_LINES):
    errors.append(f"催交建议行数{n_rec}!={len(OPEN_LINES)}")
if sum(int(wre.cell(row=i, column=11).value or 0) for i in range(REC_FIRST, REC_LAST + 1)) != TOTAL_SUB_QTY:
    errors.append("建议层替代数量合计不符")
# 5) 闭合校验全部为零
for i in range(4, CLS_LAST + 1):
    v = wk.cell(row=i, column=6).value
    if v is None or abs(decv(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零:{v}")
        break
# 6) 总览关键值
summary_checks = [
    (8, 2, N_LINES), (9, 2, N_RECEIPTS), (10, 2, STATUS_COUNTS["已齐套"]),
    (13, 2, TOTAL_AMOUNT), (14, 2, TOTAL_OPEN_QTY), (15, 2, TOTAL_OPEN_AMOUNT),
    (19, 2, GRADE_COUNTS["红色预警"]), (24, 2, TOTAL_SHORTAGE_QTY),
    (25, 2, TOTAL_SHORTAGE_AMT), (26, 2, TOTAL_SUB_QTY), (28, 2, len(EXPEDITE_LINES)),
]
for rr, cc, exp in summary_checks:
    v = wvsum.cell(row=rr, column=cc).value
    if isinstance(exp, Decimal):
        bad = v is None or abs(decv(v) - exp) > Decimal("0.005")
    else:
        bad = v != exp
    if bad:
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十一、spec.json：提示词、理想步骤、golden response、rubrics
# ============================================================
ATT_NAMES = [
    "附件01_在途PO与供应商主台账.xlsx",
    "附件02_到货验收事件台账.xlsx",
    "附件03_物流节点与最新ETA.xlsx",
    "附件04_延期预警分级与催交规则.xlsx",
    "附件05_替代供应商与可供性矩阵.xlsx",
]
DELIV_NAME = "棉朵BloomBaby_供应商交期监控底稿.xlsx"

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）供应链采购交付控制专家。公司以{SNAPSHOT.isoformat()}为监控快照日，需对{len(SUPPLIERS)}家核心供应商、{len(SKUS)}个SKU、{N_LINES}行采购订单、{N_RECEIPTS}条WMS验收事件和{N_SHIPMENTS}条物流ETA记录做供应商交期跟踪。请仅依据附件01-05独立完成测算，不要使用外部资料。

必须完成的工作：
1. 建立PO行级索引，核对PO号、供应商、SKU、订购数量、含税单价、下单日期、承诺交期、需求日期、优先级与收货仓；订单金额=订购数量×含税单价，金额用Decimal与ROUND_HALF_UP保留2位。
2. 汇总附件02验收事件到PO行：已收数量、收货事件数、首次到货日期、最近到货日期；开口数量=订购数量-已收数量，开口金额=开口数量×含税单价；按开口数量和已收数量判定已齐套、部分到货、未到货。
3. 对已齐套行计算实际偏差天数=最近到货日期-承诺交期；对未齐套行计算开口逾期天数=MAX(0,监控快照日-承诺交期)、ETA偏差天数=最新ETA-承诺交期，监控偏差天数=MAX(ETA偏差,开口逾期,0)。
4. 按附件04规则分级：监控偏差≤0天正常，1~3天黄色预警，4~7天橙色预警，≥8天红色预警；必须覆盖0天、3天、4天、7天、8天边界判例，恰压线不得错档。
5. 按供应商和品类计算PO行数、订单金额、已齐套行数、准点行数、准时率、平均实际偏差、最大实际偏差、红色/橙色预警行数、开口数量、开口金额、缺口数量与缺口风险金额；比例保留6位小数。
6. 结合附件01 SKU库存与日均需求计算库存覆盖天数和预计断货日期；未齐套行预计缺口数量=MIN(开口数量,MAX(0,(最新ETA-预计断货日期)×日均需求))，缺口风险金额=缺口数量×含税单价。
7. 按附件04催交矩阵和附件05替代启用口径输出催交与替代供应商建议：替代可供日期=2026-04-20+替代提前期；仅在未齐套、橙色/红色、替代可供日期早于最新ETA且可供数量大于0时建议分流，建议替代数量=MIN(开口数量,可供数量,MAX(预计缺口数量,ROUND(开口数量×30%,0)))。
8. 输出一份Excel交期监控底稿，至少包含交期监控结论总览、在途PO明细测算、到货验收归集、供应商准点绩效、品类延期分析、延期预警分级、催交替代建议、勾稽闭合校验、交期监控报告9张工作表。

硬性要求：所有行数、数量、金额、比例、偏差天数和分级判定必须可由附件复算；PO行数、验收事件数、订单金额、开口数量、开口金额、缺口数量、缺口风险金额、建议替代数量在明细层、供应商层、品类层、预警层、催交建议层之间必须计数闭合；订单金额-已收事件金额=开口金额，勾稽差=0.00元。交付物关键汇总、逐行测算、预警分级、催交替代建议和闭合差异必须使用真实Excel公式，并保留可回读的OOXML计算结果。"""

steps = [
    f"读取附件01 PO行台账、供应商主数据和SKU库存快照，锁定{len(SUPPLIERS)}家供应商、{len(SKUS)}个SKU、{N_LINES}行PO的基础索引和承诺交期口径。",
    f"读取附件02验收事件{N_RECEIPTS}条，按PO行汇总已收数量、事件数、首次/最近到货日期，计算开口数量、开口金额和到货状态。",
    "读取附件03最新ETA，按附件04规则分别计算已齐套行实际偏差与未齐套行开口逾期、ETA偏差、监控偏差，并完成正常/黄色/橙色/红色分级。",
    "按供应商和品类汇总行数、金额、准点率、平均偏差、预警行数、开口数量金额和缺口风险，识别绩效稳定、关注、重点整改对象。",
    "结合库存覆盖天数、预计断货日期、最新ETA和日均需求测算预计缺口数量与缺口风险金额，定位高风险SKU和PO行。",
    "按催交矩阵与替代供应商可供性规则计算替代可供日期、价格溢价率、建议替代数量、责任角色和处置期限。",
    "完成供应商层、品类层、预警层、明细层、催交建议层勾稽闭合校验，形成9表Excel底稿并验证公式缓存可回读。",
]

golden = f"""《{DELIV_NAME}》目标结论

一、总体结论
本次监控以{SNAPSHOT.isoformat()}为快照日，覆盖{len(SUPPLIERS)}家核心供应商、{len(SKUS)}个SKU、{N_LINES}行采购订单、{N_RECEIPTS}条验收事件和{N_SHIPMENTS}条物流ETA记录。订单金额合计{money(TOTAL_AMOUNT)}元，已收数量{TOTAL_RECEIVED:,}个最小销售单位，开口数量{TOTAL_OPEN_QTY:,}个，开口金额{money(TOTAL_OPEN_AMOUNT)}元。已齐套{STATUS_COUNTS['已齐套']}行、部分到货{STATUS_COUNTS['部分到货']}行、未到货{STATUS_COUNTS['未到货']}行。

二、承诺交期与实际偏差
已齐套{len(CLOSED_LINES)}行中准点或提前{len(ONTIME_CLOSED)}行，准点率{pct6(len(ONTIME_CLOSED), len(CLOSED_LINES))}；平均实际偏差{AVG_ACTUAL_DEV}天，最大监控偏差{MAX_MONITOR_DEV}天。最差PO行为{worst_line['lid']}（{worst_line['supplier_name']}，{worst_line['sku']}），监控偏差{worst_line['monitor_dev']}天。

三、延期预警分级
正常{GRADE_COUNTS['正常']}行、黄色预警{GRADE_COUNTS['黄色预警']}行、橙色预警{GRADE_COUNTS['橙色预警']}行、红色预警{GRADE_COUNTS['红色预警']}行，橙红预警占比{pct6(GRADE_COUNTS['橙色预警'] + GRADE_COUNTS['红色预警'], N_LINES)}。边界判例全部正确：{boundary_examples[0]['lid']}恰0天判正常，{boundary_examples[3]['lid']}恰3天判黄色，{boundary_examples[4]['lid']}恰4天判橙色，{boundary_examples[7]['lid']}恰7天仍判橙色，{boundary_examples[8]['lid']}恰8天升红色。

四、供应商与品类结论
供应商绩效为稳定{stable_count}家、关注{watch_count}家、重点整改{focus_count}家。恒欣棉纺制品有限公司判{sup_agg['SUP-HX']['verdict']}，其余高风险供应商按规则进入重点整改。{SUP_BY_CODE[riskiest_supplier][1]}缺口风险金额最高，为{money(sup_agg[riskiest_supplier]['shortage_amt'])}元。品类层面，{riskiest_cat}为重点风险品类，开口金额{money(cat_agg[riskiest_cat]['open_amount'])}元，预计缺口{cat_agg[riskiest_cat]['shortage_qty']:,}个，缺口风险金额{money(cat_agg[riskiest_cat]['shortage_amt'])}元。

五、断货风险与替代建议
全部PO预计缺口数量{TOTAL_SHORTAGE_QTY:,}个，缺口风险金额{money(TOTAL_SHORTAGE_AMT)}元。未齐套且非正常行共{len(EXPEDITE_LINES)}行需催交，其中红色开口行{len(RED_OPEN_LINES)}行、橙色开口行{len(ORANGE_OPEN_LINES)}行。符合替代启用条件的{len(SUB_LINES)}行建议替代分流，建议替代数量合计{TOTAL_SUB_QTY:,}个；红色开口行由采购经理1个工作日内督办，橙色开口行由品类采购2个工作日内复核ETA。

六、勾稽闭合与交付物
PO行数、到货状态计数、预警等级计数、订单金额、开口数量、开口金额、预计缺口数量、缺口风险金额、验收事件数、建议替代数量共{CLS_LAST - 3}项校验全部闭合，最大绝对差0.00；订单金额{money(TOTAL_AMOUNT)}元-已收事件金额{money(TOTAL_RECEIVED_AMOUNT)}元=开口金额{money(TOTAL_OPEN_AMOUNT)}元，勾稽差0.00元。交付物《{DELIV_NAME}》包含9张工作表，关键汇总、逐行测算、分级判定、催交替代建议和闭合差异均为真实Excel公式并保留OOXML缓存值。"""

def rubric_row(a, b, c, d, e, f, g):
    return [a, b, c, d, e, f, g]

rubrics = [
    rubric_row(
        "监控范围与PO行主数据完整性",
        f"正确识别监控快照日{SNAPSHOT.isoformat()}、{len(SUPPLIERS)}家供应商、{len(SKUS)}个SKU、{N_LINES}行PO和{N_SHIPMENTS}条物流ETA记录，逐行建立PO行号、PO号、供应商、SKU、数量、单价、承诺交期、需求日期、优先级和收货仓索引，无遗漏、无重复、无串行。",
        "交期跟踪的第一控制点是PO行索引与承诺交期口径；主数据串行会污染验收归集、偏差计算、供应商绩效和替代建议。",
        "附件01「PO行台账」「供应商主数据」「SKU需求与库存」；交付物「在途PO明细测算」A-J列、S-T列。",
        f"PO行数{N_LINES}；供应商{len(SUPPLIERS)}家；SKU{len(SKUS)}个；物流ETA{N_SHIPMENTS}条；索引误差为0。",
        "仓库、优先级和运输方式可按事实列示，但承诺交期必须使用供应商最近确认日期，不得用下单日期或需求日期替代。",
        "漏掉未齐套PO、把需求日期当承诺交期、把PO号当PO行号、只分析已到货订单、遗漏未来承诺但已在备货中的开口行。",
    ),
    rubric_row(
        "验收事件归集与到货状态判定",
        f"正确汇总{N_RECEIPTS}条验收事件到PO行，逐行计算已收数量、收货事件数、首次到货日期、最近到货日期、开口数量和开口金额，并判定已齐套{STATUS_COUNTS['已齐套']}行、部分到货{STATUS_COUNTS['部分到货']}行、未到货{STATUS_COUNTS['未到货']}行。",
        "到货状态是偏差口径分叉点：已齐套行用最近到货日期，未齐套行必须用ETA与开口逾期监控；状态错误会导致分级逻辑整体错误。",
        "附件02「验收事件」；交付物「到货验收归集」A-K列、「在途PO明细测算」L-R列。",
        f"验收事件{N_RECEIPTS}条；已收数量{TOTAL_RECEIVED:,}；开口数量{TOTAL_OPEN_QTY:,}；开口金额{money(TOTAL_OPEN_AMOUNT)}元；三类状态合计{N_LINES}行。",
        "同一PO行可有多次部分到货；质检让步接收仍计入到货数量；不合格未入库数量不计入已收。",
        "用首次到货替代最近到货、把部分到货当已齐套、未收货填0日期、开口数量不按订购减已收、金额未按2位小数ROUND_HALF_UP。",
    ),
    rubric_row(
        "承诺交期vs实际到货偏差计算",
        f"已齐套行正确计算实际偏差=最近到货日期-承诺交期；未齐套行正确计算开口逾期=MAX(0,{SNAPSHOT.isoformat()}-承诺交期)、ETA偏差=最新ETA-承诺交期、监控偏差=MAX(ETA偏差,开口逾期,0)。已齐套平均实际偏差{AVG_ACTUAL_DEV}天，最大监控偏差{MAX_MONITOR_DEV}天。",
        "偏差天数是预警分级与绩效评价的直接输入；已齐套与未齐套混用口径会把历史履约与未来风险混为一谈。",
        "附件03「发运与ETA」；附件04「预警分级规则」；交付物「在途PO明细测算」U-X列。",
        f"已齐套{len(CLOSED_LINES)}行；准点或提前{len(ONTIME_CLOSED)}行；平均实际偏差{AVG_ACTUAL_DEV}天；最大监控偏差{MAX_MONITOR_DEV}天。",
        "负数表示提前，0表示准点；未齐套行若承诺未来且ETA不晚于承诺，监控偏差可为0；日期差全部按自然日。",
        "用发货日期替代到仓日期、未齐套行只看ETA不看已过承诺日、把提前天数取绝对值、用工作日而不是自然日。",
    ),
    rubric_row(
        "延期预警分级与边界判定",
        f"正确执行监控偏差≤0正常、1~3黄色、4~7橙色、≥8红色；结果为正常{GRADE_COUNTS['正常']}行、黄色{GRADE_COUNTS['黄色预警']}行、橙色{GRADE_COUNTS['橙色预警']}行、红色{GRADE_COUNTS['红色预警']}行；0/3/4/7/8天边界全部正确。",
        "恰压线判定是分级规则最易出错点；3升橙、7升红或8仍橙都会直接改变催交责任、时限和替代启用范围。",
        "附件04「预警分级规则」；交付物「延期预警分级」汇总与例外清单、「在途PO明细测算」Y列。",
        f"正常{GRADE_COUNTS['正常']}、黄色{GRADE_COUNTS['黄色预警']}、橙色{GRADE_COUNTS['橙色预警']}、红色{GRADE_COUNTS['红色预警']}；合计{N_LINES}行；边界判例5项全覆盖。",
        "允许多个行共享同一边界天数，但每个边界至少要有一个正确判例；分级标签必须使用正常/黄色预警/橙色预警/红色预警。",
        "把0天判黄色、3天升橙、4天仍黄、7天升红、8天仍橙，或只对已齐套行分级而遗漏开口行。",
    ),
    rubric_row(
        "供应商准点绩效测算",
        f"正确按供应商汇总PO行数、订单金额、已齐套、准点、准时率、平均/最大实际偏差、红橙预警、开口数量金额、缺口风险，并按规则判出稳定{stable_count}家、关注{watch_count}家、重点整改{focus_count}家。",
        "供应商维度决定绩效复盘、订单分配和冻结新品订单等管理动作；仅列明细不汇总绩效无法支撑供应商管理决策。",
        "附件01「供应商主数据」；附件04「绩效判定规则」；交付物「供应商准点绩效」A-Q列。",
        f"供应商合计PO行{N_LINES}、订单金额{money(TOTAL_AMOUNT)}元；已齐套{len(CLOSED_LINES)}行；准点{len(ONTIME_CLOSED)}行；重点整改{focus_count}家。",
        "准时率保留6位小数；平均实际偏差保留2位；无已齐套行时需用MAX(分母,1)防除零。",
        "把全部PO含未齐套行纳入准点率分母、平均偏差只算延期不算提前、遗漏最大偏差、绩效判定与附件04阈值不一致。",
    ),
    rubric_row(
        "品类与SKU断货风险测算",
        f"正确按品类汇总开口数量、开口金额、预计缺口数量和缺口风险金额；识别{riskiest_cat}为重点风险品类，全部预计缺口{TOTAL_SHORTAGE_QTY:,}个、缺口风险金额{money(TOTAL_SHORTAGE_AMT)}元。",
        "延期本身不等于经营风险，必须结合库存覆盖天数、日均需求和最新ETA测算断货缺口；否则会把无影响延期与高影响延期同等处理。",
        "附件01「SKU需求与库存」；附件04「预警分级规则」；交付物「品类延期分析」、「在途PO明细测算」Z-AE列。",
        f"品类{len(CATS)}个；开口数量{TOTAL_OPEN_QTY:,}；开口金额{money(TOTAL_OPEN_AMOUNT)}元；缺口数量{TOTAL_SHORTAGE_QTY:,}；风险金额{money(TOTAL_SHORTAGE_AMT)}元。",
        "库存覆盖天数用ROUNDDOWN；分母必须用MAX(日均需求,1)防除零；缺口数量不得超过该PO行开口数量。",
        "用安全库存而不是可用库存计算覆盖、忽略部分到货、缺口超过开口数量、ETA早于断货日仍计缺口、金额不按数量×单价。",
    ),
    rubric_row(
        "催交动作、责任角色与时限匹配",
        f"正确识别未齐套且非正常PO行{len(EXPEDITE_LINES)}行需催交，其中红色开口行{len(RED_OPEN_LINES)}行、橙色开口行{len(ORANGE_OPEN_LINES)}行；红色由采购经理1个工作日内督办，橙色由品类采购2个工作日内复核ETA，黄色由采购专员3个工作日内取得装运确认。",
        "催交建议必须把预警等级翻译成责任角色、时限和动作；只输出“催供应商”不可执行，也无法形成采购交付闭环。",
        "附件04「催交升级矩阵」；交付物「催交替代建议」M-O列、「延期预警分级」管理动作列。",
        f"需催交开口行{len(EXPEDITE_LINES)}；红色开口{len(RED_OPEN_LINES)}、橙色开口{len(ORANGE_OPEN_LINES)}；未齐套建议行{len(OPEN_LINES)}。",
        "已齐套红/橙行不再催交该PO，而是复盘根因或要求纠偏；正常开口行保持常规跟踪。",
        "把已齐套行继续催交、红色仍由专员常规跟踪、无处置期限、只列供应商不列PO行、动作与预警等级错配。",
    ),
    rubric_row(
        "替代供应商启用与分流数量测算",
        f"正确执行替代启用四条件（未齐套、橙色/红色、替代可供日期早于最新ETA、可供数量>0），判出{len(SUB_LINES)}行建议分流，建议替代数量合计{TOTAL_SUB_QTY:,}个，并计算替代价格溢价率。",
        "替代供应商建议必须同时满足时效、数量、资质和成本约束；只看价格或只看产能会导致不可执行的分流方案。",
        "附件05「替代供应商矩阵」「替代启用口径」；交付物「在途PO明细测算」AF-AM列、「催交替代建议」I-L列。",
        f"替代矩阵{len(ALT_ROWS)}个SKU；建议分流{len(SUB_LINES)}行；替代数量{TOTAL_SUB_QTY:,}；建议层与明细层差异0。",
        "建议替代数量=MIN(开口数量,可供数量,MAX(预计缺口数量,ROUND(开口数量×30%,0)))；价格溢价率保留6位小数。",
        "未比较替代可供日期与ETA、把全部开口数量无脑转移、忽略可供数量上限、替代后取消原PO、不计算价格溢价。",
    ),
    rubric_row(
        "跨层勾稽闭合与金额一致性",
        f"正确完成{CLS_LAST - 3}项闭合校验：PO行数、状态计数、预警计数、订单金额、开口数量、开口金额、缺口数量、缺口风险金额、验收事件数、建议替代数量；最大绝对差0.00，且订单金额{money(TOTAL_AMOUNT)}元-已收事件金额{money(TOTAL_RECEIVED_AMOUNT)}元=开口金额{money(TOTAL_OPEN_AMOUNT)}元。",
        "交期监控底稿必须可审计；任何层级计数或金额不闭合，都说明明细归集、SUMIFS口径或输出表链接存在错误。",
        "交付物「勾稽闭合校验」A-G列；「在途PO明细测算」「供应商准点绩效」「品类延期分析」「延期预警分级」「催交替代建议」。",
        f"闭合校验{CLS_LAST - 3}项全部差异0.00；订单金额勾稽差0.00元；PO行计数闭合{N_LINES}/{N_LINES}。",
        "计数差异必须为0；金额差异按2位小数后为0.00；不允许用四舍五入容差掩盖分层归集错误。",
        "只核对总额不核对分层、验收事件数与PO行事件数不一致、开口金额用订单金额替代、闭合校验无判定列。",
    ),
    rubric_row(
        "加分项：可执行的管理洞察与交付物工程质量",
        f"在正确结果之上，能把供应商绩效、品类断货风险、红橙例外清单和替代分流组合成优先级明确的行动方案，并以9表Excel交付；关键汇总、逐行测算、分级、建议和闭合差异使用真实Excel公式且OOXML缓存可回读。",
        "高分交付不仅算对，还应让采购经理能直接按责任、时限、替代数量和风险金额执行；公式工程质量决定底稿是否可复核、可维护。",
        "交付物全部9张工作表，尤其「交期监控结论总览」「延期预警分级」「催交替代建议」「交期监控报告」。",
        f"公式缓存回读零误差；语义复核零误差；替代建议{len(SUB_LINES)}行；缺口风险金额{money(TOTAL_SHORTAGE_AMT)}元。",
        "管理建议可按采购组织职责微调措辞，但必须保留红/橙/黄分级责任、时限、替代数量和原PO不取消原则。",
        "只有文本结论无Excel、公式为硬编码数值、缓存缺失、报告数字与底稿不一致、建议不可追溯到PO行或供应商。",
    ),
]
assert len(rubrics) == 10
assert all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": "采购订单管理工作流",
    "s3": "跟踪供应商交期",
    "industry": "零售电商",
    "skill_desc": "",
    "roles": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_options": "",
    "ability_pick": [],
    "meta_hit": False,
    "prompt": prompt,
    "attach_list": "；".join(ATT_NAMES),
    "long_attach1": f"5份附件分别承载{N_LINES}行PO主数据与供应商/SKU库存、{N_RECEIPTS}条验收事件、{N_SHIPMENTS}条物流ETA、延期预警与催交规则、替代供应商可供性。供应商交期跟踪必须跨附件关联PO行、到货事实、ETA、库存需求、分级阈值和替代资源，缺少任一附件都无法唯一复算偏差、预警分级、断货缺口或替代分流，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": DELIV_NAME,
    "long_attach2": "理想回复附件是完整Excel供应商交期监控底稿，内含42行PO逐行测算、49条验收事件归集、供应商/品类绩效、延期预警、替代分流建议和跨层勾稽闭合校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐行证据链、SUMIFS/COUNTIFS复核、日期边界判定和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "qualification": "9年以上母婴零售采购管理、供应商交付管理与供应链计划经验，主导过在途PO交期监控、承诺交期偏差分析、延期预警分级、供应商绩效复盘、断货风险测算、催交升级与替代供应商分流；熟悉WMS验收事件、物流ETA、库存覆盖天数、开口金额勾稽和Excel实算底稿，能把采购交付风险转化为可审计、可执行的供应商交期监控工作底稿。",
    "difficulty": "high",
    "online": False,
    "position": "数据科学家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十二、TASK.md、docs/tasks/<tid>.md、stats.json与禁用品牌扫描
# ============================================================
today = date.today().isoformat()
key_numbers_md = f"""- 监控规模：{len(SUPPLIERS)}家供应商、{len(SKUS)}个SKU、{N_LINES}行PO、{N_RECEIPTS}条验收事件、{N_SHIPMENTS}条物流ETA；承诺交期窗口{MONITOR_START.isoformat()}~{MONITOR_END.isoformat()}（{MONITOR_DAYS}天）。
- 金额勾稽：订单金额{money(TOTAL_AMOUNT)}元，已收事件金额{money(TOTAL_RECEIVED_AMOUNT)}元，开口金额{money(TOTAL_OPEN_AMOUNT)}元；订单金额-已收事件金额-开口金额=0.00元。
- 到货状态：已齐套{STATUS_COUNTS['已齐套']}行、部分到货{STATUS_COUNTS['部分到货']}行、未到货{STATUS_COUNTS['未到货']}行。
- 预警分级：正常{GRADE_COUNTS['正常']}行、黄色{GRADE_COUNTS['黄色预警']}行、橙色{GRADE_COUNTS['橙色预警']}行、红色{GRADE_COUNTS['红色预警']}行；橙红占比{pct6(GRADE_COUNTS['橙色预警'] + GRADE_COUNTS['红色预警'], N_LINES)}。
- 偏差与绩效：已齐套准点率{pct6(len(ONTIME_CLOSED), len(CLOSED_LINES))}，平均实际偏差{AVG_ACTUAL_DEV}天，最大监控偏差{MAX_MONITOR_DEV}天；稳定{stable_count}家、关注{watch_count}家、重点整改{focus_count}家。
- 风险与建议：预计缺口{TOTAL_SHORTAGE_QTY:,}个，缺口风险金额{money(TOTAL_SHORTAGE_AMT)}元；需催交开口行{len(EXPEDITE_LINES)}行，替代分流{len(SUB_LINES)}行，建议替代数量{TOTAL_SUB_QTY:,}个。
- 闭合校验：{CLS_LAST - 3}项跨层勾稽全部闭合，最大绝对差0.00。
- 交付物公式：{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。"""

task_md = f"""---
title: 跟踪供应商交期 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 跟踪供应商交期 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 跟踪供应商交期 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）供应链采购交付控制组：以{SNAPSHOT.isoformat()}为快照日，对{len(SUPPLIERS)}家核心供应商、{len(SKUS)}个SKU、{N_LINES}行采购订单进行交期监控。任务链路为在途PO行主数据核对→验收事件归集→承诺交期vs实际到货偏差→未齐套ETA与开口逾期监控→延期预警分级→库存断货缺口测算→催交与替代供应商建议→跨层勾稽闭合→9表结构化Excel监控底稿。

meta 说明：本题为 wave_77 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

{key_numbers_md}

## 产物清单

- `attachments/`（5）：附件01_在途PO与供应商主台账.xlsx、附件02_到货验收事件台账.xlsx、附件03_物流节点与最新ETA.xlsx、附件04_延期预警分级与催交规则.xlsx、附件05_替代供应商与可供性矩阵.xlsx
- `deliverables/`（1）：{DELIV_NAME}（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)

# docs/tasks/<tid>.md：题目档案；不触碰 docs/tasks/README.md。
doc_md = f"""---
title: 跟踪供应商交期 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 跟踪供应商交期

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 跟踪供应商交期 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 供应商交期跟踪：以{SNAPSHOT.isoformat()}为快照日，对{N_LINES}行PO做在途交期监控、承诺交期vs实际到货偏差、延期预警分级、断货缺口测算、催交与替代供应商建议，输出9表Excel监控底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**供应商交期跟踪**，不是创建采购订单草稿、核验采购订单参数或关闭采购订单。
- 核心证据是在途PO主数据、WMS验收事件、物流最新ETA、预警分级规则、SKU库存需求和替代供应商可供性。
- 已齐套行使用最近到货日期计算实际偏差；未齐套行使用MAX(ETA偏差,开口逾期,0)作为监控偏差；0/3/4/7/8天边界严格按附件04口径。
- 催交建议必须区分已齐套复盘、未齐套红色/橙色/黄色责任与时限；替代分流只在时效有提前量且产能可用时启用，不取消原PO。

## 关键数字（tmp/stats.json 实算）

{key_numbers_md}

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_在途PO与供应商主台账.xlsx, 附件02_到货验收事件台账.xlsx, 附件03_物流节点与最新ETA.xlsx, 附件04_延期预警分级与催交规则.xlsx, 附件05_替代供应商与可供性矩阵.xlsx |
| `deliverables/`（GT） | {DELIV_NAME}（9表：交期监控结论总览/在途PO明细测算/到货验收归集/供应商准点绩效/品类延期分析/延期预警分级/催交替代建议/勾稽闭合校验/交期监控报告，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。

## 数据来源

- 答案包：`answers/{TID}/answer.json`（94行字段级数据）
- 题目卡片：`answers/{TID}/TASK.md`
- 统计证据：`answers/{TID}/tmp/stats.json`
"""
os.makedirs(os.path.join(ROOT, "docs", "tasks"), exist_ok=True)
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(doc_md)
print("TASK.md and docs task written")

# 禁用品牌扫描：扫描答案包文本与xlsx内部XML/rels；扫描词运行时拼接，避免在脚本中形成字面量。
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐" + "购" + "优" + "品"]
brand_hits = []
xlsx_files = [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")]
xlsx_files += [os.path.join(DEL, f) for f in sorted(os.listdir(DEL)) if f.endswith(".xlsx")]
for p in xlsx_files:
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if n.endswith(".xml") or n.endswith(".rels"):
                data = z.read(n).decode("utf-8", errors="ignore")
                for b in BANNED:
                    if b in data:
                        brand_hits.append((p, n, b))
for dirpath, _, filenames in os.walk(PKG):
    for fn in filenames:
        p = os.path.join(dirpath, fn)
        if fn.endswith((".md", ".json", ".py", ".js", ".txt")):
            data = open(p, encoding="utf-8", errors="ignore").read()
            for b in BANNED:
                if b in data:
                    brand_hits.append((p, fn, b))
assert not brand_hits, brand_hits[:5]

# 公式节点统计：len(expected_cache) 是唯一键计数，公式节点必须一致。
formula_nodes = 0
for wsx in wb2.worksheets:
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
cached_formula_nodes = 0
for (sheet, coord), exp in expected_cache.items():
    cv = wbv[sheet][coord].value
    if cv is not None or exp == "":
        cached_formula_nodes += 1
assert formula_nodes == len(expected_cache), (formula_nodes, len(expected_cache))
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))

att_count = len([f for f in os.listdir(ATT) if f.endswith(".xlsx")])
del_count = len([f for f in os.listdir(DEL) if f.endswith(".xlsx")])
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": today,
    "snapshot_date": SNAPSHOT.isoformat(),
    "monitor_window": {"start": MONITOR_START.isoformat(), "end": MONITOR_END.isoformat(), "days": MONITOR_DAYS},
    "suppliers": len(SUPPLIERS),
    "skus": len(SKUS),
    "categories": len(CATS),
    "alt_rows": len(ALT_ROWS),
    "po_lines": N_LINES,
    "receipt_events": N_RECEIPTS,
    "shipment_rows": N_SHIPMENTS,
    "order_qty": TOTAL_QTY,
    "order_amount": float(TOTAL_AMOUNT),
    "received_qty": TOTAL_RECEIVED,
    "received_amount": float(TOTAL_RECEIVED_AMOUNT),
    "open_qty": TOTAL_OPEN_QTY,
    "open_amount": float(TOTAL_OPEN_AMOUNT),
    "amount_reconciliation_diff": float(TOTAL_AMOUNT - TOTAL_RECEIVED_AMOUNT - TOTAL_OPEN_AMOUNT),
    "status_counts": STATUS_COUNTS,
    "grade_counts": GRADE_COUNTS,
    "closed_lines": len(CLOSED_LINES),
    "open_lines": len(OPEN_LINES),
    "ontime_closed_lines": len(ONTIME_CLOSED),
    "closed_ontime_rate": ratio6(len(ONTIME_CLOSED), len(CLOSED_LINES)),
    "avg_actual_deviation_days": float(AVG_ACTUAL_DEV),
    "max_monitor_deviation_days": MAX_MONITOR_DEV,
    "orange_red_rate": orange_red_rate,
    "shortage_qty": TOTAL_SHORTAGE_QTY,
    "shortage_amount": float(TOTAL_SHORTAGE_AMT),
    "expedite_open_lines": len(EXPEDITE_LINES),
    "red_open_lines": len(RED_OPEN_LINES),
    "orange_open_lines": len(ORANGE_OPEN_LINES),
    "substitute_lines": len(SUB_LINES),
    "substitute_qty": TOTAL_SUB_QTY,
    "supplier_verdicts": {s: sup_agg[s]["verdict"] for s in SUP_CODES},
    "supplier_ontime_rates": {s: sup_agg[s]["ontime_rate"] for s in SUP_CODES},
    "category_shortage_amounts": {c: float(cat_agg[c]["shortage_amt"]) for c in CATS},
    "riskiest_supplier": riskiest_supplier,
    "riskiest_category": riskiest_cat,
    "largest_open_line": largest_open["lid"],
    "worst_line": worst_line["lid"],
    "boundary_examples": {str(k): {"line": v["lid"], "days": v["monitor_dev"], "grade": v["grade"]} for k, v in boundary_examples.items()},
    "attachments": ATT_NAMES,
    "deliverable": DELIV_NAME,
    "closure_items": CLS_LAST - 3,
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "assertions": {
        "po_lines_eq_42": N_LINES == 42,
        "receipt_events_eq_49": N_RECEIPTS == 49,
        "suppliers_eq_6": len(SUPPLIERS) == 6,
        "skus_eq_12": len(SKUS) == 12,
        "status_counts_close": sum(STATUS_COUNTS.values()) == N_LINES,
        "grade_counts_close": sum(GRADE_COUNTS.values()) == N_LINES,
        "supplier_count_close": sum(a["lines"] for a in sup_agg.values()) == N_LINES,
        "category_count_close": sum(a["lines"] for a in cat_agg.values()) == N_LINES,
        "amount_reconciliation_zero": TOTAL_AMOUNT - TOTAL_RECEIVED_AMOUNT - TOTAL_OPEN_AMOUNT == 0,
        "supplier_amount_close": q2(sum(a["amount"] for a in sup_agg.values())) == TOTAL_AMOUNT,
        "category_amount_close": q2(sum(a["amount"] for a in cat_agg.values())) == TOTAL_AMOUNT,
        "supplier_open_amount_close": q2(sum(a["open_amount"] for a in sup_agg.values())) == TOTAL_OPEN_AMOUNT,
        "category_open_amount_close": q2(sum(a["open_amount"] for a in cat_agg.values())) == TOTAL_OPEN_AMOUNT,
        "receipt_event_count_close": N_RECEIPTS == sum(x["event_count"] for x in lines),
        "receipt_qty_close": TOTAL_RECEIVED == sum(r["qty"] for r in receipt_events),
        "closure_all_zero": all(abs(decv(wk.cell(row=i, column=6).value or 0)) <= Decimal("0.005") for i in range(4, CLS_LAST + 1)),
        "boundary_cases_exist": all(k in boundary_examples for k in (0, 3, 4, 7, 8)),
        "attachments_eq_5": att_count == 5,
        "deliverables_eq_1": del_count == 1,
        "formula_cache_complete": formula_nodes == cached_formula_nodes == len(expected_cache),
        "cache_recheck_zero_error": not cache_errors,
        "semantic_recheck_zero_error": not errors,
        "banned_token_scan_clean": not brand_hits,
        "attempt_input_absent": not os.path.exists(os.path.join(PKG, "attempt_input")),
    },
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
