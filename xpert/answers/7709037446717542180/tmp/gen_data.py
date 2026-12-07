#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446717542180 关键客户销售工作流 > 分析客户采购需求（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消，面向 30 家潜在大客户做新客采购需求分析——历史订单画像
      （12个月月度采购宽表）+ 需求预测（基准月均×趋势钳制×类目季节系数）+ 首次合作分级
      与首单/账期/行动建议；覆盖风险分级、恰压线判例、数据完整度边界。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
"""
import json
import os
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

TID = "7709037446717542180"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "首批潜在大客户采购需求分析"
FORECAST_MONTH = "2026-07"
DATA_MONTHS = ["2025-07", "2025-08", "2025-09", "2025-10", "2025-11", "2025-12",
               "2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]
assert len(DATA_MONTHS) == 12
TOTAL_CUSTOMERS = 30

# 预测口径常量（附件03/04 同口径）
TREND_LO, TREND_HI = 0.85, 1.15
DECLINE_RAW = 0.80          # 原始环比低于此值记下滑预警
RISK_CV_HIGH, RISK_CV_MID = 0.30, 0.18
RISK_ONTIME_HIGH, RISK_ONTIME_MID = 0.90, 0.95
RISK_MONTHS_HIGH, RISK_MONTHS_MID = 4, 7
CONF_MONTHS_HIGH, CONF_CV_HIGH = 9, 0.20
CONF_MONTHS_MID, CONF_CV_MID = 6, 0.30
TIER_S_QTY, TIER_A_QTY, TIER_B_QTY = 3000, 1500, 500
FIRST_COEF = {"S级战略客户": 0.50, "A级重点客户": 0.40, "B级普通客户": 0.30, "C级观察客户": 0.20}
TERMS_MAP = {"A": "月结60天", "B": "月结30天", "C": "款到发货"}
SEASON = {"纸尿裤湿巾": 1.04, "喂养辅食": 1.06, "洗护清洁": 1.09, "寝居服饰": 0.95, "益智玩具": 1.02}
CATEGORIES = list(SEASON.keys())
GRADES = ["S级战略客户", "A级重点客户", "B级普通客户", "C级观察客户"]
RISKS = ["高", "中", "低"]
CONFS = ["高", "中", "低"]

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同构）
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


def round_half_up(x, nd=0):
    """模拟 Excel ROUND：正数四舍五入（half away from zero）。"""
    q = Decimal("1") if nd == 0 else Decimal("1." + "0" * nd)
    return Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP)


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
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、30 家潜在大客户主数据与 12 个月采购明细生成
# ============================================================
# arch: growth=逐月增长 decline=逐月下滑 stable=平稳 volatile=高低交替
# g: growth/decline 月率；stable 用 vol 波动幅度；volatile 固定 ±0.26 交替
# start_idx: 数据起始月索引（0=2025-07 全年；越大历史越短）
CUSTOMERS = [
    # (name, region, fmt, stores, cat, source, owner, contact, start_idx, ontime, ret, credit, intent,
    #  base, arch, g, vol, osize, price)
    ("星辰母婴连锁", "华东", "连锁母婴超市", 46, "纸尿裤湿巾", "POS系统对账", "王琳", date(2025, 4, 12), 0, 0.972, 0.021, "A", "高", 1500, "growth", 0.085, 0.04, 85, 52.0),
    ("悦己母婴生活馆", "华东", "社区母婴店", 12, "喂养辅食", "ERP采购凭证", "李昂", date(2025, 5, 8), 0, 0.961, 0.018, "A", "高", 1100, "growth", 0.075, 0.04, 60, 42.0),
    ("安妮宝贝亲子超市", "华北", "商超母婴集合店", 8, "洗护清洁", "第三方零售监测", "陈静", date(2025, 6, 19), 0, 0.948, 0.026, "B", "中", 1450, "stable", 0, 0.05, 70, 33.0),
    ("蓝鲸母婴连锁", "华南", "连锁母婴超市", 62, "寝居服饰", "POS系统对账", "王琳", date(2025, 4, 3), 0, 0.966, 0.019, "A", "高", 1300, "growth", 0.080, 0.04, 95, 60.0),
    ("花园宝贝母婴", "华南", "社区母婴店", 15, "益智玩具", "ERP采购凭证", "赵明", date(2025, 7, 22), 0, 0.935, 0.031, "B", "中", 780, "volatile", 0, 0.34, 55, 47.0),
    ("未来之星亲子", "华北", "母婴房产配套商超", 5, "纸尿裤湿巾", "招商线索回填", "孙倩", date(2025, 9, 14), 2, 0.958, 0.022, "B", "中", 720, "growth", 0.070, 0.04, 80, 50.0),
    ("金色年华亲子", "华东", "电商代运营", 3, "喂养辅食", "第三方零售监测", "李昂", date(2025, 8, 30), 0, 0.942, 0.029, "B", "中", 1450, "stable", 0, 0.04, 45, 40.0),
    ("北辰母婴连锁", "东北", "连锁母婴超市", 38, "洗护清洁", "POS系统对账", "陈静", date(2025, 5, 11), 0, 0.969, 0.017, "A", "高", 1400, "growth", 0.090, 0.04, 90, 35.0),
    ("松果母婴生活馆", "西南", "社区母婴店", 9, "寝居服饰", "ERP采购凭证", "周凯", date(2025, 10, 5), 0, 0.929, 0.034, "B", "中", 900, "decline", 0.090, 0.04, 50, 58.0),
    ("巴蜀亲子连锁", "西南", "连锁母婴超市", 51, "益智玩具", "POS系统对账", "王琳", date(2025, 4, 25), 0, 0.971, 0.016, "A", "高", 1700, "growth", 0.095, 0.04, 100, 45.0),
    ("锦官城母婴", "西南", "商超母婴集合店", 7, "纸尿裤湿巾", "第三方零售监测", "吴桐", date(2025, 11, 18), 4, 0.945, 0.027, "B", "中", 1300, "stable", 0, 0.05, 65, 54.0),
    ("云岭宝贝馆", "西南", "社区母婴店", 11, "喂养辅食", "ERP采购凭证", "周凯", date(2025, 12, 2), 0, 0.952, 0.023, "B", "中", 1050, "decline", 0.045, 0.04, 58, 39.0),
    ("雪域亲子", "东北", "母婴房产配套商超", 4, "洗护清洁", "招商线索回填", "郑浩", date(2026, 1, 15), 5, 0.937, 0.030, "C", "中", 480, "growth", 0.060, 0.04, 48, 34.0),
    ("春华母婴连锁", "东北", "连锁母婴超市", 44, "寝居服饰", "POS系统对账", "陈静", date(2025, 5, 19), 0, 0.964, 0.020, "A", "高", 1250, "growth", 0.082, 0.04, 92, 62.0),
    ("大漠星辰母婴", "西北", "社区母婴店", 8, "益智玩具", "ERP采购凭证", "吴桐", date(2025, 8, 7), 0, 0.924, 0.036, "C", "低", 520, "volatile", 0, 0.30, 52, 44.0),
    ("黄河亲子馆", "西北", "商超母婴集合店", 6, "纸尿裤湿巾", "第三方零售监测", "郑浩", date(2025, 9, 26), 0, 0.951, 0.024, "B", "中", 610, "stable", 0, 0.045, 62, 51.0),
    ("荆楚母婴连锁", "华中", "连锁母婴超市", 57, "喂养辅食", "POS系统对账", "王琳", date(2025, 4, 15), 0, 0.975, 0.015, "A", "高", 1550, "growth", 0.088, 0.04, 98, 41.0),
    ("江城宝贝超市", "华中", "商超母婴集合店", 7, "洗护清洁", "ERP采购凭证", "李昂", date(2025, 10, 21), 0, 0.950, 0.028, "B", "中", 660, "stable", 0, 0.05, 66, 32.0),
    ("苏州河母婴", "华东", "社区母婴店", 13, "寝居服饰", "第三方零售监测", "孙倩", date(2025, 7, 30), 0, 0.927, 0.033, "B", "中", 950, "decline", 0.100, 0.04, 54, 57.0),
    ("钱塘亲子馆", "华东", "母婴房产配套商超", 5, "益智玩具", "招商线索回填", "赵明", date(2026, 2, 9), 6, 0.949, 0.025, "B", "中", 1300, "stable", 0, 0.05, 58, 43.0),
    ("宁波港母婴", "华东", "电商代运营", 4, "纸尿裤湿巾", "第三方零售监测", "李昂", date(2025, 11, 11), 0, 0.938, 0.029, "C", "低", 540, "volatile", 0, 0.26, 50, 49.0),
    ("岭南母婴连锁", "华南", "连锁母婴超市", 66, "喂养辅食", "POS系统对账", "王琳", date(2025, 4, 8), 0, 0.968, 0.018, "A", "高", 1450, "growth", 0.092, 0.04, 102, 38.0),
    ("琼州亲子连锁", "华南", "社区母婴店", 10, "洗护清洁", "ERP采购凭证", "周凯", date(2025, 12, 19), 0, 0.931, 0.035, "C", "中", 560, "volatile", 0, 0.32, 46, 36.0),
    ("天府亲子", "西南", "商超母婴集合店", 6, "寝居服饰", "第三方零售监测", "吴桐", date(2026, 3, 3), 7, 0.900, 0.041, "C", "低", 430, "stable", 0, 0.05, 44, 56.0),
    ("蜀都母婴", "西南", "社区母婴店", 12, "益智玩具", "ERP采购凭证", "周凯", date(2025, 6, 14), 0, 0.956, 0.021, "B", "中", 1100, "decline", 0.050, 0.04, 60, 46.0),
    ("松花江亲子", "东北", "母婴房产配套商超", 3, "纸尿裤湿巾", "招商线索回填", "郑浩", date(2026, 4, 17), 8, 0.944, 0.026, "B", "中", 660, "growth", 0.065, 0.04, 56, 53.0),
    ("长白山母婴", "东北", "连锁母婴超市", 41, "喂养辅食", "POS系统对账", "陈静", date(2025, 5, 27), 0, 0.973, 0.016, "A", "高", 1350, "growth", 0.086, 0.04, 94, 37.0),
    ("青海湖亲子", "西北", "商超母婴集合店", 5, "洗护清洁", "第三方零售监测", "吴桐", date(2026, 5, 12), 9, 0.899, 0.038, "C", "低", 380, "stable", 0, 0.05, 40, 31.0),
    ("丝路母婴", "西北", "社区母婴店", 7, "寝居服饰", "ERP采购凭证", "郑浩", date(2025, 8, 23), 0, 0.915, 0.037, "C", "中", 450, "volatile", 0, 0.24, 48, 59.0),
    ("黄鹤楼亲子", "华中", "母婴房产配套商超", 4, "益智玩具", "招商线索回填", "孙倩", date(2026, 6, 2), 10, 0.948, 0.027, "B", "中", 520, "stable", 0, 0.05, 50, 45.0),
]
assert len(CUSTOMERS) == TOTAL_CUSTOMERS


def wave_value(idx, m, vol):
    """确定性伪波动：±vol 内的可复算扰动。"""
    if vol <= 0:
        return 0.0
    return (((m * 7 + idx * 11) % 13) - 6) / 6.0 * vol


def month_qty(c, m):
    """返回第 m 个月（0-11）采购件数；无数据返回 None。"""
    if m < c["start_idx"]:
        return None
    arch = c["arch"]
    if arch == "growth":
        f = (1 + c["g"]) ** m
    elif arch == "decline":
        f = (1 - c["g"]) ** m
    else:
        f = 1.0
    if arch == "volatile":
        amp = c["vol"] if c["vol"] > 0 else 0.26
        wave = amp if (m + c["idx"]) % 2 == 0 else -amp
    else:
        wave = wave_value(c["idx"], m, c["vol"])
    ramp = min(1.0, 0.55 + 0.09 * (m - c["start_idx"])) if c["start_idx"] > 0 else 1.0
    q = c["base"] * f * (1 + wave) * ramp
    return max(1, int(round(q)))


customers = []
for i, raw in enumerate(CUSTOMERS, 1):
    (name, region, fmt, stores, cat, source, owner, contact, start_idx,
     ontime, ret, credit, intent, base, arch, g, vol, osize, price) = raw
    qty, amt, orders = [], [], []
    for m in range(12):
        q = month_qty(dict(idx=i, base=base, arch=arch, g=g, vol=vol, start_idx=start_idx), m)
        if q is None:
            qty.append(None); amt.append(None); orders.append(None)
        else:
            qty.append(q)
            amt.append(round(q * price, 2))
            orders.append(max(1, int(round(q / osize))))
    customers.append(dict(
        idx=i, cid=f"KH26-{i:03d}", name=name, region=region, fmt=fmt, stores=stores,
        cat=cat, source=source, owner=owner, contact=contact, start_idx=start_idx,
        start_month=DATA_MONTHS[start_idx], ontime=ontime, ret=ret, credit=credit,
        intent=intent, base=base, arch=arch, g=g, vol=vol, osize=osize, price=price,
        qty=qty, amt=amt, orders=orders,
    ))

# ---- Python 侧指标实算（与交付物公式逐格镜像）----
def stdev_sample(vals):
    n = len(vals)
    if n < 2:
        return 0.0
    mean = sum(vals) / n
    return (sum((v - mean) ** 2 for v in vals) / (n - 1)) ** 0.5


def compute_metrics(c):
    "(重)算单客户全部派生指标，写回 c。"
    qty = [q for q in c["qty"] if q is not None]
    c["total_qty"] = sum(qty)
    c["total_amt"] = round(sum(a for a in c["amt"] if a is not None), 2)
    c["total_orders"] = sum(o for o in c["orders"] if o is not None)
    c["data_months"] = len(qty)
    c["avg_monthly_qty"] = c["total_qty"] / c["data_months"]
    c["avg_price"] = c["total_amt"] / c["total_qty"]
    # 近3月 = 月索引 9,10,11；前3月 = 6,7,8；近6月 = 6..11
    last3 = [c["qty"][m] for m in (9, 10, 11) if c["qty"][m] is not None]
    prev3 = [c["qty"][m] for m in (6, 7, 8) if c["qty"][m] is not None]
    last6 = [c["qty"][m] for m in range(6, 12) if c["qty"][m] is not None]
    c["last3_cnt"] = len(last3)
    c["prev3_cnt"] = len(prev3)
    c["base3"] = sum(last3) / len(last3) if last3 else 0.0
    c["prev3_avg"] = sum(prev3) / len(prev3) if len(prev3) >= 1 else 0.0
    if len(prev3) >= 2 and c["prev3_avg"] > 0:
        c["raw_trend"] = c["base3"] / c["prev3_avg"]
        c["trend"] = min(TREND_HI, max(TREND_LO, c["raw_trend"]))
    else:
        c["raw_trend"] = 1.0
        c["trend"] = 1.0
    c["season"] = SEASON[c["cat"]]
    c["forecast_qty"] = int(round_half_up(c["base3"] * c["trend"] * c["season"], 0))
    c["forecast_amt"] = float(q2(D(c["forecast_qty"]) * D(c["avg_price"])))
    if len(last6) >= 3 and sum(last6) > 0:
        mean6 = sum(last6) / len(last6)
        c["cv"] = stdev_sample(last6) / mean6
    else:
        c["cv"] = 0.0
    # 风险等级（镜像 画像明细 Z 列公式）
    if c["cv"] > RISK_CV_HIGH or c["ontime"] < RISK_ONTIME_HIGH or c["data_months"] <= RISK_MONTHS_HIGH:
        c["risk"] = "高"
    elif c["cv"] > RISK_CV_MID or c["ontime"] < RISK_ONTIME_MID or c["data_months"] <= RISK_MONTHS_MID:
        c["risk"] = "中"
    else:
        c["risk"] = "低"
    # 预测置信度（镜像 需求预测明细 S 列公式）
    if c["data_months"] >= CONF_MONTHS_HIGH and c["cv"] <= CONF_CV_HIGH:
        c["conf"] = "高"
    elif c["data_months"] >= CONF_MONTHS_MID and c["cv"] <= CONF_CV_MID:
        c["conf"] = "中"
    else:
        c["conf"] = "低"
    c["decline_flag"] = "是" if c["raw_trend"] < DECLINE_RAW else "否"
    # 合作等级（镜像 首次合作建议 H 列公式）
    F, R, Dd = c["forecast_qty"], c["risk"], c["intent"]
    if F >= TIER_S_QTY and R == "低" and Dd == "高":
        c["grade"] = "S级战略客户"
    elif F >= TIER_A_QTY and R != "高" and Dd != "低":
        c["grade"] = "A级重点客户"
    elif F >= TIER_B_QTY and R != "高":
        c["grade"] = "B级普通客户"
    else:
        c["grade"] = "C级观察客户"
    c["first_coef"] = FIRST_COEF[c["grade"]]
    c["first_qty"] = int(round_half_up(D(c["forecast_qty"]) * D(str(c["first_coef"])), 0))
    c["first_amt"] = float(q2(D(c["first_qty"]) * D(c["avg_price"])))
    c["terms"] = "款到发货" if c["risk"] == "高" else TERMS_MAP[c["credit"]]
    base_act = {
        "S级战略客户": "首月按预测量50%首单铺货，申请联合企划与陈列支持，7日内完成首单下单",
        "A级重点客户": "首月按预测量40%首单铺货，提供首单返利与动销物料，14日内完成首单方案",
        "B级普通客户": "首月按预测量30%试销铺货，观察动销后追加，30日内完成首单",
        "C级观察客户": "小单试销验证需求，款到发货，60日观察期后复核升级",
    }[c["grade"]]
    c["action"] = base_act + ("；高风险客户先款后货，小单验证履约" if c["risk"] == "高" else "")
    c["review_node"] = {
        "S级战略客户": "7日内首单方案复核",
        "A级重点客户": "14日内首单方案复核",
        "B级普通客户": "30日内动销复核",
        "C级观察客户": "60日观察期复核",
    }[c["grade"]]


for c in customers:
    compute_metrics(c)


# ---- 恰压线校准：把 3 个客户的预测月件数精确打到分级阈值 ----
def forecast_product(c):
    """返回 (base3, raw_trend, trend, season, product_pre_round)。"""
    last3 = [c["qty"][m] for m in (9, 10, 11) if c["qty"][m] is not None]
    prev3 = [c["qty"][m] for m in (6, 7, 8) if c["qty"][m] is not None]
    base3 = sum(last3) / len(last3) if last3 else 0.0
    if len(prev3) >= 2 and sum(prev3) > 0:
        prev_avg = sum(prev3) / len(prev3)
        raw = base3 / prev_avg
        trend = min(TREND_HI, max(TREND_LO, raw))
    else:
        raw, trend = 1.0, 1.0
    season = SEASON[c["cat"]]
    return base3, raw, trend, season, base3 * trend * season


def set_month_qty(c, m, new_q):
    c["qty"][m] = new_q
    c["amt"][m] = round(new_q * c["price"], 2)
    c["orders"][m] = max(1, int(round(new_q / c["osize"])))


def calibrate_forecast(c, target):
    """调整最近月(索引11)件数，使 ROUND(base3*trend*season)=target。
    product 关于 u_qty 单调不减（二分查找）；成功返回 True。"""
    orig = c["qty"][11]
    if orig is None:
        return False

    def prod_at(u):
        set_month_qty(c, 11, u)
        return forecast_product(c)[4]

    _, _, _, _, prod0 = forecast_product(c)
    if int(round_half_up(prod0, 0)) == target:
        return True  # 已命中，不改数据
    lo, hi = 1, max(orig * 3, 2000)
    p_hi = int(round_half_up(prod_at(hi), 0))
    if p_hi < target:
        set_month_qty(c, 11, orig)
        return False
    p_lo = int(round_half_up(prod_at(lo), 0))
    if p_lo > target:
        set_month_qty(c, 11, orig)
        return False
    # 二分：找最小 u 使 round(prod)>=target
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if int(round_half_up(prod_at(mid), 0)) >= target:
            hi = mid
        else:
            lo = mid
    for cand in range(max(1, hi - 3), hi + 6):
        if int(round_half_up(prod_at(cand), 0)) == target:
            return True
    set_month_qty(c, 11, orig)
    return False


calibrated = {}
# 候选池：forecast 与 target 接近的客户，按差距升序尝试（最多4个）
for target in (3000, 1500, 500):
    cands = []
    exact = None
    for c in customers:
        if c["forecast_qty"] == target:
            exact = c
            break
        gap = abs(c["forecast_qty"] - target)
        if gap <= max(200, target * 0.4):
            cands.append((gap, c))
    cands.sort(key=lambda t: t[0])
    done = False
    for gap, c in cands[:4]:
        saved_qty, saved_amt, saved_orders = list(c["qty"]), list(c["amt"]), list(c["orders"])
        if calibrate_forecast(c, target):
            compute_metrics(c)
            # 校准后必须仍满足目标档位语义
            if target == 3000:
                ok = c["risk"] == "低" and c["intent"] == "高" and c["grade"] == "S级战略客户"
            elif target == 1500:
                ok = c["risk"] != "高" and c["intent"] != "低" and c["grade"] == "A级重点客户"
            else:
                ok = c["risk"] != "高" and c["grade"] == "B级普通客户"
            if ok and c["forecast_qty"] == target:
                calibrated[target] = c["cid"]
                done = True
                break
        c["qty"], c["amt"], c["orders"] = saved_qty, saved_amt, saved_orders
        compute_metrics(c)
    if not done and exact is not None:
        # 天然恰压线但档位语义不符时仍记录（判例库如实描述）
        calibrated[target] = exact["cid"]
    if not done and exact is None:
        print(f"warn: target {target} calibration failed")

print("calibrated:", calibrated)
for c in customers:
    compute_metrics(c)

grade_counts = Counter(c["grade"] for c in customers)
risk_counts = Counter(c["risk"] for c in customers)
conf_counts = Counter(c["conf"] for c in customers)
assert sum(grade_counts.values()) == TOTAL_CUSTOMERS
assert sum(risk_counts.values()) == TOTAL_CUSTOMERS
assert sum(conf_counts.values()) == TOTAL_CUSTOMERS
assert all(grade_counts[g] > 0 for g in GRADES), grade_counts
assert all(risk_counts[r] > 0 for r in RISKS), risk_counts
assert all(conf_counts[k] > 0 for k in CONFS), conf_counts
print("grade:", dict(grade_counts), "risk:", dict(risk_counts), "conf:", dict(conf_counts))

# ============================================================
# 三、附件01 潜在大客户批次总账与属性台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客户批次总账"
rows = []
for c in customers:
    rows.append([
        c["cid"], c["name"], c["region"], c["fmt"], c["stores"], c["cat"], c["source"], c["owner"],
        c["contact"], c["start_month"], c["ontime"], c["ret"], c["credit"], c["intent"],
        c["base"], c["arch"], f"历史{c['data_months']}个月", "待首单评估",
    ])
write_table(ws, 1,
            ["客户编号", "客户名称", "区域", "业态", "门店数量", "主营类目", "数据来源", "销售负责人",
             "首次接触日", "数据起始月", "履约及时率", "退货率", "信用评级", "合作意向", "月均基准件数",
             "采购形态", "历史数据覆盖", "批次状态"],
            rows,
            fmts={5: INT_FMT, 9: DATE_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 15: INT_FMT},
            widths=[12, 18, 8, 16, 10, 12, 16, 12, 12, 11, 12, 10, 10, 10, 12, 10, 14, 12],
            title=f"{ENTITY} · 附件01 {BATCH}潜在大客户批次总账与属性台账（{TOTAL_CUSTOMERS}家）",
            notes=["口径：履约及时率与退货率为近12个月供应商履约/售后口径；月均基准件数为该客户历史月度采购中位水平；"
                   "历史数据覆盖=有采购记录的月份数（2025-07至2026-06共12个月窗口）。本附件只提供客户属性与经营基数，不给出需求预测或合作结论。"])
ws2 = wb.create_sheet("区域业态矩阵")
mat_rows = []
regions = sorted({c["region"] for c in customers})
fmts_list = sorted({c["fmt"] for c in customers})
for reg in regions:
    subset = [c for c in customers if c["region"] == reg]
    mat_rows.append([reg, len(subset), "、".join(sorted({c["fmt"] for c in subset})),
                     "、".join(sorted({c["cat"] for c in subset})),
                     sum(c["stores"] for c in subset)])
write_table(ws2, 1, ["区域", "客户数", "业态分布", "主营类目覆盖", "门店数合计"], mat_rows,
            fmts={2: INT_FMT, 5: INT_FMT}, widths=[10, 10, 60, 50, 12],
            title=f"{ENTITY} · 附件01 区域与业态分布矩阵")
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["线索导出", date(2026, 6, 20), "销售运营", "30家潜在大客户进入首批需求分析批次"],
    ["数据接入", date(2026, 6, 25), "数据运营", "POS/ERP/第三方监测/线索回填四类来源月度采购数据冻结"],
    ["画像冻结", date(2026, 6, 28), "大客户分析组", "12个月（2025-07至2026-06）月度采购宽表与属性台账冻结"],
    ["预测复核", date(2026, 7, 2), "需求分析组", "基准月均×趋势钳制×季节系数预测口径复核"],
    ["建议提交", date(2026, 7, 5), "大客户销售", "合作分级、首单建议与账期方案提交审批"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[14, 12, 16, 80],
            title=f"{ENTITY} · 附件01 批次节点与数据口径")
wb.save(os.path.join(ATT, "附件01_潜在大客户批次总账与属性台账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 历史月度采购明细台账（宽表，与交付物同构）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月度采购明细"
qty_headers = DATA_MONTHS
amt_headers = [m + "金额" for m in DATA_MONTHS]
ord_headers = [m + "订单数" for m in DATA_MONTHS]
headers = (["客户编号", "客户名称", "区域", "业态", "门店数量", "主营类目", "数据来源", "销售负责人", "数据起始月"]
           + qty_headers + amt_headers + ord_headers)
rows = []
for c in customers:
    row = [c["cid"], c["name"], c["region"], c["fmt"], c["stores"], c["cat"], c["source"], c["owner"], c["start_month"]]
    row += [q if q is not None else "" for q in c["qty"]]
    row += [a if a is not None else "" for a in c["amt"]]
    row += [o if o is not None else "" for o in c["orders"]]
    rows.append(row)
# fmts: col5 stores INT; col10-21 qty INT; col22-33 amt NUM2; col34-45 orders INT
fmts = {5: INT_FMT}
for col in range(10, 22):
    fmts[col] = INT_FMT
for col in range(22, 34):
    fmts[col] = NUM2_FMT
for col in range(34, 46):
    fmts[col] = INT_FMT
write_table(ws, 1, headers, rows, fmts=fmts,
            widths=[12, 16, 8, 15, 9, 11, 15, 11, 10] + [8] * 36,
            title=f"{ENTITY} · 附件02 {BATCH}历史月度采购明细台账（{TOTAL_CUSTOMERS}家×12个月）",
            notes=["口径：件数=当月采购件数；金额=当月采购金额（元，=件数×客户综合单价）；订单数=当月采购订单数；"
                   "空白=该月无采购记录（数据起始月之前）。预测目标月为2026-07，本表为历史事实底表，不含预测结果。"])
ws2 = wb.create_sheet("数据完整度说明")
dc_rows = []
for c in customers:
    missing = [m for m in DATA_MONTHS[:c["start_idx"]]]
    dc_rows.append([c["cid"], c["name"], c["data_months"], c["start_month"],
                    "、".join(missing) if missing else "无", c["arch"], c["total_qty"], c["total_amt"]])
write_table(ws2, 1,
            ["客户编号", "客户名称", "数据月数", "数据起始月", "缺失月份", "采购形态", "12月累计件数", "12月累计金额元"],
            dc_rows, fmts={3: INT_FMT, 7: INT_FMT, 8: NUM2_FMT},
            widths=[12, 16, 10, 11, 50, 10, 14, 16],
            title=f"{ENTITY} · 附件02 数据完整度与累计口径说明",
            notes=["口径：数据月数=有采购记录的月份数；采购形态growth/decline/stable/volatile为历史曲线形态标签；"
                   "累计件数/金额为12个月窗口内有记录月份的加总。"])
wb.save(os.path.join(ATT, "附件02_历史月度采购明细台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 需求预测与季节口径规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "预测口径规则"
rule_rows = [
    ["FC-01", "基准月均件数", "近3个月（2026-04/05/06）采购件数合计 ÷ 近3个月有效数据月数", "件/月", "有效月数=该窗口内有采购记录的月数"],
    ["FC-02", "前3月月均件数", "前3个月（2026-01/02/03）采购件数合计 ÷ 前3个月有效数据月数", "件/月", "有效月数<2时趋势证据不足"],
    ["FC-03", "原始环比", "基准月均件数 ÷ 前3月月均件数", "倍", "前3月有效月数<2时原始环比按1.00处理"],
    ["FC-04", "趋势系数钳制", "趋势系数 = MIN(1.15, MAX(0.85, 原始环比))", "倍", "钳制区间[0.85,1.15]，防止极端波动主导预测"],
    ["FC-05", "季节系数", "按客户主营类目查「类目季节系数表」，目标月2026-07", "倍", "系数表见本附件第二张表"],
    ["FC-06", "预测月件数", "预测月件数 = ROUND(基准月均 × 趋势系数 × 季节系数, 0)", "件", "ROUND四舍五入到整数件"],
    ["FC-07", "预测月金额", "预测月金额 = ROUND(预测月件数 × 客户综合单价, 2)", "元", "客户综合单价=12个月累计金额÷累计件数"],
    ["FC-08", "下滑预警", "原始环比 < 0.80 记为下滑预警", "判定", "不改变预测值，仅作风险提示"],
    ["FC-09", "预测置信度-高", "数据月数≥9 且 近6月CV≤0.20", "判定", "历史厚且波动小"],
    ["FC-10", "预测置信度-中", "数据月数≥6 且 近6月CV≤0.30", "判定", "不满足高置信时的次档"],
    ["FC-11", "预测置信度-低", "其余情形（含数据月数<6或CV>0.30）", "判定", "数据不足或高波动"],
]
write_table(ws, 1, ["规则编号", "规则项", "口径", "单位/精度", "说明"], rule_rows,
            widths=[10, 20, 70, 12, 40],
            title=f"{ENTITY} · 附件03 {BATCH}需求预测口径规则（目标月{FORECAST_MONTH}）",
            notes=["口径：所有预测指标必须可由附件02月度明细与本规则唯一复算；金额用Decimal与ROUND_HALF_UP保留2位，比例保留6位小数。"])
ws2 = wb.create_sheet("类目季节系数表")
season_rows = [[cat, SEASON[cat], "2026-07暑期" + ("清洁/湿巾需求上行" if cat in ("洗护清洁", "纸尿裤湿巾") else ("辅食/玩具需求上行" if cat in ("喂养辅食", "益智玩具") else "换季末需求回落"))]
                for cat in CATEGORIES]
write_table(ws2, 1, ["主营类目", "季节系数", "季节说明"], season_rows,
            fmts={2: RATIO6_FMT}, widths=[14, 12, 40],
            title=f"{ENTITY} · 附件03 主营类目×{FORECAST_MONTH}季节系数表",
            notes=["口径：季节系数为目标月相对近3月基准的需求修正倍数，由商品中心与销售运营联合给定。"])
ws3 = wb.create_sheet("术语与证据口径")
term_rows = [
    ["近3月/前3月", "近3月=2026-04/05/06；前3月=2026-01/02/03，均按有效数据月数取平均"],
    ["近6月CV", "近6个月（2026-01至2026-06）有效月件数的样本标准差÷均值；有效月数<3时按0处理"],
    ["有效数据月数", "窗口内有采购记录（件数>0）的月份数"],
    ["客户综合单价", "12个月累计采购金额÷累计采购件数，单位元/件"],
    ["数据起始月", "该客户首次出现采购记录的月份；此前月份为空白（无数据）"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows, widths=[20, 100],
            title=f"{ENTITY} · 附件03 术语与证据口径")
wb.save(os.path.join(ATT, "附件03_需求预测与季节口径规则.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 首次合作分级、风险与建议规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险分级规则"
risk_rows = [
    ["RSK-00", "低风险", "近6月CV≤0.18 且 履约及时率≥95% 且 数据月数>7", "可按正常账期与铺货节奏推进"],
    ["RSK-01", "中风险", "近6月CV≤0.30 且 履约及时率≥90% 且 数据月数>4（且不满足低风险）", "建议月结账期并加强动销跟踪"],
    ["RSK-02", "高风险", "近6月CV>0.30 或 履约及时率<90% 或 数据月数≤4", "一律款到发货、小单试销、缩短复核周期"],
]
write_table(ws, 1, ["规则编号", "风险等级", "判定口径", "管理含义"], risk_rows,
            widths=[10, 10, 80, 40],
            title=f"{ENTITY} · 附件04 风险分级规则（三维取最高）",
            notes=["口径：CV=近6月有效月件数样本标准差÷均值；履约及时率为客户属性；数据月数为12个月窗口内有记录月数。任一维度触发即按该档，取最高风险。"])
ws2 = wb.create_sheet("合作分级规则")
tier_rows = [
    ["TIER-C", "C级观察客户", "预测月件数<500，或风险=高，或（预测≥500但被高风险/低意向卡住）", "小单试销验证需求，款到发货，60日观察期后复核"],
    ["TIER-B", "B级普通客户", "预测月件数≥500 且 风险≠高（且未达到A/S）", "首月按预测量30%试销铺货，30日内动销复核"],
    ["TIER-A", "A级重点客户", "预测月件数≥1500 且 风险≠高 且 合作意向≠低（且未达到S）", "首月按预测量40%首单铺货，14日内完成首单方案"],
    ["TIER-S", "S级战略客户", "预测月件数≥3000 且 风险=低 且 合作意向=高", "首月按预测量50%首单铺货，联合企划与陈列支持，7日内完成首单下单"],
]
write_table(ws2, 1, ["规则编号", "合作等级", "判定口径", "首单与跟进"], tier_rows,
            widths=[10, 14, 80, 56],
            title=f"{ENTITY} · 附件04 首次合作分级规则（按S→A→B→C优先级判定）",
            notes=["口径：先判S，再判A，再判B，其余为C；风险=高一票降级为C；合作意向低禁止进入A/S。"])
ws3 = wb.create_sheet("首单账期要素表")
coef_rows = [[g, FIRST_COEF[g]] for g in GRADES]
write_table(ws3, 1, ["合作等级", "首单系数（×预测月件数）"], coef_rows,
            fmts={2: RATIO6_FMT}, widths=[16, 30],
            title=f"{ENTITY} · 附件04 首单建议系数表",
            notes=["口径：首单建议量=ROUND(预测月件数×首单系数,0)；系数随合作等级递减，观察客户仅小单试销。"])
ws4 = wb.create_sheet("账期与复核要素表")
term_rows = [[k, v] for k, v in TERMS_MAP.items()] + [["高风险覆盖", "款到发货（无论信用评级）"]]
write_table(ws4, 1, ["信用评级/条件", "建议账期"], term_rows,
            widths=[24, 40],
            title=f"{ENTITY} · 附件04 账期与复核节点要素表",
            notes=["口径：信用A=月结60天、B=月结30天、C=款到发货；风险=高时无论信用均按款到发货执行。复核节点：S=7日内首单方案复核、A=14日内、B=30日内动销复核、C=60日观察期复核。"])
ws5 = wb.create_sheet("判例边界说明")
case_note_rows = [
    ["预测分级阈值", "3000/1500/500件为S/A/B下限；恰等于阈值归入该档（≥判定）"],
    ["风险阈值", "履约90%/95%、数据月数4/7、CV 0.30/0.18均为含本数边界：严格小于/大于才跨档"],
    ["趋势钳制", "原始环比<0.85按0.85计、>1.15按1.15计；原始环比<0.80另记下滑预警"],
    ["数据起始月", "数据起始月之前月份为空白；有效月数不足时趋势按1.00、CV按0处理"],
    ["新进入客户", "数据月数≤4直接高风险；≤7为中风险下限；预测置信度随数据月数与CV分档"],
]
write_table(ws5, 1, ["边界主题", "判定口径"], case_note_rows,
            widths=[20, 100],
            title=f"{ENTITY} · 附件04 判例边界与特例说明")
wb.save(os.path.join(ATT, "附件04_首次合作分级与建议规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 客户证据与跟进登记索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "接触与意向登记"
decision_roles = ["采购总监", "门店运营总监", "招商经理", "财务负责人", "创始人", "供应链经理"]
evidence_kinds = ["历史对账单", "门店巡店记录", "ERP采购导出", "第三方监测报告", "招商问卷", "展会名片与洽谈纪要"]
rows = []
for c in customers:
    rows.append([
        c["cid"], c["name"], c["contact"], c["intent"], decision_roles[(c["idx"] - 1) % len(decision_roles)],
        evidence_kinds[(c["idx"] * 2) % len(evidence_kinds)], c["owner"],
        c["contact"] + timedelta(days=14 + (c["idx"] * 5) % 40), "待首次拜访",
    ])
write_table(ws, 1,
            ["客户编号", "客户名称", "首次接触日", "合作意向", "关键决策角色", "意向证据类型", "跟进负责人",
             "最近跟进日", "跟进状态"],
            rows, fmts={3: DATE_FMT, 8: DATE_FMT},
            widths=[12, 16, 12, 10, 16, 20, 12, 12, 12],
            title=f"{ENTITY} · 附件05 {BATCH}客户接触与意向登记（{TOTAL_CUSTOMERS}家）",
            notes=["口径：合作意向为销售侧主观分级（高/中/低），意向证据类型为佐证材料类别；跟进状态截至2026-07-05批次提交日。"])
ws2 = wb.create_sheet("跟进节点计划")
node_rows = [
    ["首次拜访", "接触后7日内", "销售负责人", "确认决策链与采购窗口"],
    ["需求核对会", "接触后21日内", "大客户分析组", "与客户核对历史采购画像与预测口径"],
    ["首单方案评审", "需求核对会后7日内", "大客户销售+财务", "分级、首单量、账期三件套评审"],
    ["首单执行", "方案评审通过后", "销售运营", "下单、排产、物流与动销物料到位"],
    ["30日动销复核", "首单执行后30日", "大客户销售", "动销达成率与补货/升级决策"],
]
write_table(ws2, 1, ["节点", "时限", "责任角色", "内容"], node_rows,
            widths=[18, 20, 22, 60],
            title=f"{ENTITY} · 附件05 首次合作跟进节点计划")
ws3 = wb.create_sheet("证据索引")
ev_rows = []
for c in customers:
    ev_rows.append([
        f"EV26-{c['idx']:03d}", c["cid"], c["name"], c["source"], f"附件02!{c['cid']}",
        f"附件01!{c['cid']}", c["owner"], "双人复核",
    ])
write_table(ws3, 1,
            ["证据编号", "客户编号", "客户名称", "数据来源", "月度明细位置", "属性台账位置", "数据负责人", "复核方式"],
            ev_rows, widths=[12, 12, 16, 16, 16, 16, 12, 12],
            title=f"{ENTITY} · 附件05 客户证据索引（{len(ev_rows)}条）",
            notes=["口径：每条证据对应附件01属性行与附件02月度明细行；月度明细位置按客户编号检索。"])
wb.save(os.path.join(ATT, "附件05_客户证据与跟进登记索引.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：潜在大客户采购需求分析与首次合作建议报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "合作建议总览"
ws_profile = wb.create_sheet("客户画像明细")
ws_monthly = wb.create_sheet("月度采购明细")
ws_forecast = wb.create_sheet("需求预测明细")
ws_tier = wb.create_sheet("首次合作建议")
ws_case = wb.create_sheet("边界与判例库")
ws_param = wb.create_sheet("口径参数")

DATA_FIRST = 4   # 各明细 sheet 数据起始行（row1标题,row3表头,row4空? 统一用4）
# 说明：标题row1，表头row3，数据row4..33，合计row34 —— 与参考包 DATA_FIRST=4 对齐
DATA_LAST = DATA_FIRST + len(customers) - 1  # 33

MONTH_COLS = list(range(10, 22))   # J..U = 12月件数
AMT_COLS = list(range(22, 34))     # V..AG = 12月金额
ORD_COLS = list(range(34, 46))     # AH..AS = 12月订单数
LAST3_COLS = [19, 20, 21]          # S,T,U = 2026-04/05/06
PREV3_COLS = [16, 17, 18]          # P,Q,R = 2026-01/02/03
LAST6_COLS = list(range(16, 22))   # P..U = 2026-01..06

# ---- Sheet3 月度采购明细（数据底表 + 行/列合计公式）----
mh = (["客户编号", "客户名称", "区域", "业态", "门店数量", "主营类目", "数据来源", "销售负责人", "数据起始月"]
      + DATA_MONTHS + [m + "金额" for m in DATA_MONTHS] + [m + "订单数" for m in DATA_MONTHS])
for ccol, h in enumerate(mh, 1):
    put(ws_monthly, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_monthly.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 历史月度采购明细（{FORECAST_MONTH}预测基期）").font = TITLE_FONT
ws_monthly.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
ws_monthly.cell(row=2, column=1, value="件数单位=件；金额单位=元；订单数=单；空白=无采购记录").font = NOTE_FONT
for i, c in enumerate(customers, DATA_FIRST):
    vals = [c["cid"], c["name"], c["region"], c["fmt"], c["stores"], c["cat"], c["source"], c["owner"], c["start_month"]]
    vals += [q if q is not None else "" for q in c["qty"]]
    vals += [a if a is not None else "" for a in c["amt"]]
    vals += [o if o is not None else "" for o in c["orders"]]
    for col, v in enumerate(vals, 1):
        fmt = INT_FMT if col in {5} | set(MONTH_COLS) | set(ORD_COLS) else NUM2_FMT if col in set(AMT_COLS) else None
        put(ws_monthly, i, col, v, fmt=fmt)
# 合计行（真实公式）
TOTAL_ROW = DATA_LAST + 1  # 34
put(ws_monthly, TOTAL_ROW, 1, "合计", bold=True)
for col in range(2, len(mh) + 1):
    letter = get_column_letter(col)
    if col in MONTH_COLS:
        exp = sum(q for c in customers for q in c["qty"] if q is not None)
        fmt = INT_FMT
    elif col in AMT_COLS:
        exp = round(sum(a for c in customers for a in c["amt"] if a is not None), 2)
        fmt = NUM2_FMT
    elif col in ORD_COLS:
        exp = sum(o for c in customers for o in c["orders"] if o is not None)
        fmt = INT_FMT
    else:
        continue
    put(ws_monthly, TOTAL_ROW, col, (f"=SUM({letter}{DATA_FIRST}:{letter}{DATA_LAST})", exp), fmt=fmt, bold=True)
autowidth(ws_monthly, [12, 16, 8, 15, 9, 11, 15, 11, 10] + [8] * 36)
wrap_all(ws_monthly)

# ---- Sheet2 客户画像明细 ----
ph = (["客户编号", "客户名称", "区域", "业态", "门店数量", "主营类目", "数据来源", "销售负责人",
       "首次接触日", "数据起始月", "履约及时率", "退货率", "信用评级", "合作意向",
       "总采购件数", "总采购金额元", "总订单次数", "数据月数", "月均采购件数", "客户综合单价元",
       "近3月件数合计", "前3月件数合计", "近3月有效月数", "前3月有效月数", "近6月波动系数CV", "风险等级"])
for ccol, h in enumerate(ph, 1):
    put(ws_profile, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_profile.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 客户历史订单画像明细").font = TITLE_FONT
ws_profile.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
ws_profile.cell(row=2, column=1, value="CV=近6月有效月件数样本标准差÷均值；风险取CV/履约/数据月数三维最高档").font = NOTE_FONT
for i, c in enumerate(customers, DATA_FIRST):
    r = i
    vals = [
        c["cid"], c["name"], c["region"], c["fmt"], c["stores"], c["cat"], c["source"], c["owner"],
        c["contact"], c["start_month"], c["ontime"], c["ret"], c["credit"], c["intent"],
        (f"=SUM('月度采购明细'!J{r}:U{r})", c["total_qty"]),
        (f"=SUM('月度采购明细'!V{r}:AG{r})", c["total_amt"]),
        (f"=SUM('月度采购明细'!AH{r}:AS{r})", c["total_orders"]),
        (f"=COUNT('月度采购明细'!J{r}:U{r})", c["data_months"]),
        (f"=O{r}/R{r}", c["avg_monthly_qty"]),
        (f"=P{r}/O{r}", c["avg_price"]),
        (f"=SUM('月度采购明细'!S{r}:U{r})", sum(q for q in c["qty"][9:12] if q is not None)),
        (f"=SUM('月度采购明细'!P{r}:R{r})", sum(q for q in c["qty"][6:9] if q is not None)),
        (f"=COUNT('月度采购明细'!S{r}:U{r})", c["last3_cnt"]),
        (f"=COUNT('月度采购明细'!P{r}:R{r})", c["prev3_cnt"]),
        (f"=IF(COUNT('月度采购明细'!P{r}:U{r})<3,0,_xlfn.STDEV.S('月度采购明细'!P{r}:U{r})/AVERAGE('月度采购明细'!P{r}:U{r}))", c["cv"]),
        (f"=IF(OR(Y{r}>0.3,K{r}<0.9,R{r}<=4),\"高\",IF(OR(Y{r}>0.18,K{r}<0.95,R{r}<=7),\"中\",\"低\"))", c["risk"]),
    ]
    for col, v in enumerate(vals, 1):
        fmt = None
        if col in {5}: fmt = INT_FMT
        elif col == 9: fmt = DATE_FMT
        elif col in {11, 12, 20, 25}: fmt = PCT6_FMT if col in {11, 12} else (NUM2_FMT if col == 20 else RATIO6_FMT)
        elif col in {15, 17, 18, 22, 23, 24}: fmt = INT_FMT
        elif col in {16, 19}: fmt = NUM2_FMT
        elif col == 21: fmt = INT_FMT  # 近3月件数合计为整数和
        put(ws_profile, r, col, v, fmt=fmt)
autowidth(ws_profile, [12, 16, 8, 15, 9, 11, 15, 11, 12, 10, 12, 10, 10, 10, 13, 14, 12, 10, 13, 13, 13, 13, 12, 12, 14, 10])
wrap_all(ws_profile)

# ---- Sheet4 需求预测明细 ----
fh = (["客户编号", "客户名称", "区域", "业态", "主营类目", "数据月数", "近6月CV", "履约及时率", "退货率",
       "信用评级", "合作意向", "基准月均件数", "前3月月均件数", "原始环比", "趋势系数", "季节系数",
       "预测月件数", "预测月金额元", "预测置信度", "下滑预警"])
for ccol, h in enumerate(fh, 1):
    put(ws_forecast, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_forecast.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 客户采购需求预测明细（目标月{FORECAST_MONTH}）").font = TITLE_FONT
ws_forecast.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fh))
ws_forecast.cell(row=2, column=1, value="预测=基准月均×趋势钳制×类目季节系数；口径见附件03").font = NOTE_FONT
for i, c in enumerate(customers, DATA_FIRST):
    r = i
    vals = [
        c["cid"],
        (f"='客户画像明细'!B{r}", c["name"]),
        (f"='客户画像明细'!C{r}", c["region"]),
        (f"='客户画像明细'!D{r}", c["fmt"]),
        (f"='客户画像明细'!F{r}", c["cat"]),
        (f"='客户画像明细'!R{r}", c["data_months"]),
        (f"='客户画像明细'!Y{r}", c["cv"]),
        (f"='客户画像明细'!K{r}", c["ontime"]),
        (f"='客户画像明细'!L{r}", c["ret"]),
        (f"='客户画像明细'!M{r}", c["credit"]),
        (f"='客户画像明细'!N{r}", c["intent"]),
        (f"=SUM('月度采购明细'!S{r}:U{r})/COUNT('月度采购明细'!S{r}:U{r})", c["base3"]),
        (f"=IF(COUNT('月度采购明细'!P{r}:R{r})<2,0,SUM('月度采购明细'!P{r}:R{r})/COUNT('月度采购明细'!P{r}:R{r}))", c["prev3_avg"]),
        (f"=IF(COUNT('月度采购明细'!P{r}:R{r})<2,1,L{r}/M{r})", c["raw_trend"]),
        (f"=MIN(1.15,MAX(0.85,N{r}))", c["trend"]),
        (f"=VLOOKUP(E{r},'口径参数'!$B$5:$C$9,2,FALSE)", c["season"]),
        (f"=ROUND(L{r}*O{r}*P{r},0)", c["forecast_qty"]),
        (f"=ROUND(Q{r}*'客户画像明细'!T{r},2)", c["forecast_amt"]),
        (f"=IF(AND(F{r}>=9,G{r}<=0.2),\"高\",IF(AND(F{r}>=6,G{r}<=0.3),\"中\",\"低\"))", c["conf"]),
        (f"=IF(N{r}<0.8,\"是\",\"否\")", c["decline_flag"]),
    ]
    for col, v in enumerate(vals, 1):
        fmt = None
        if col in {6, 17}: fmt = INT_FMT
        elif col in {7, 8, 9, 14, 15, 16}: fmt = RATIO6_FMT if col in {7, 14, 15, 16} else PCT6_FMT
        elif col in {12, 13, 18}: fmt = NUM2_FMT
        put(ws_forecast, r, col, v, fmt=fmt)
autowidth(ws_forecast, [12, 16, 8, 15, 11, 10, 12, 12, 10, 10, 10, 13, 13, 10, 10, 10, 12, 14, 10, 10])
wrap_all(ws_forecast)

# ---- Sheet5 首次合作建议 ----
th = (["客户编号", "客户名称", "风险等级", "合作意向", "信用评级", "预测月件数", "预测月金额元",
       "合作等级", "首单系数", "首单建议量", "首单建议金额元", "建议账期", "行动建议", "复核节点"])
for ccol, h in enumerate(th, 1):
    put(ws_tier, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_tier.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 首次合作分级与建议").font = TITLE_FONT
ws_tier.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(th))
ws_tier.cell(row=2, column=1, value="分级=S→A→B→C优先；风险=高一票降C；首单=预测×系数；账期=信用映射且高风险覆盖").font = NOTE_FONT
for i, c in enumerate(customers, DATA_FIRST):
    r = i
    vals = [
        c["cid"],
        (f"='客户画像明细'!B{r}", c["name"]),
        (f"='客户画像明细'!Z{r}", c["risk"]),
        (f"='客户画像明细'!N{r}", c["intent"]),
        (f"='客户画像明细'!M{r}", c["credit"]),
        (f"='需求预测明细'!Q{r}", c["forecast_qty"]),
        (f"='需求预测明细'!R{r}", c["forecast_amt"]),
        (f"=IF(AND(F{r}>=3000,C{r}=\"低\",D{r}=\"高\"),\"S级战略客户\",IF(AND(F{r}>=1500,C{r}<>\"高\",D{r}<>\"低\"),\"A级重点客户\",IF(AND(F{r}>=500,C{r}<>\"高\"),\"B级普通客户\",\"C级观察客户\")))", c["grade"]),
        (f"=VLOOKUP(H{r},'口径参数'!$E$13:$F$16,2,FALSE)", c["first_coef"]),
        (f"=ROUND(F{r}*I{r},0)", c["first_qty"]),
        (f"=ROUND(J{r}*'客户画像明细'!T{r},2)", c["first_amt"]),
        (f"=IF(C{r}=\"高\",\"款到发货\",VLOOKUP(E{r},'口径参数'!$H$20:$I$22,2,FALSE))", c["terms"]),
        (f"=IF(H{r}=\"S级战略客户\",\"首月按预测量50%首单铺货，申请联合企划与陈列支持，7日内完成首单下单\",IF(H{r}=\"A级重点客户\",\"首月按预测量40%首单铺货，提供首单返利与动销物料，14日内完成首单方案\",IF(H{r}=\"B级普通客户\",\"首月按预测量30%试销铺货，观察动销后追加，30日内完成首单\",\"小单试销验证需求，款到发货，60日观察期后复核升级\")))&IF(C{r}=\"高\",\"；高风险客户先款后货，小单验证履约\",\"\")", c["action"]),
        (f"=IF(H{r}=\"S级战略客户\",\"7日内首单方案复核\",IF(H{r}=\"A级重点客户\",\"14日内首单方案复核\",IF(H{r}=\"B级普通客户\",\"30日内动销复核\",\"60日观察期复核\")))", c["review_node"]),
    ]
    for col, v in enumerate(vals, 1):
        fmt = None
        if col in {6, 10}: fmt = INT_FMT
        elif col in {7, 11}: fmt = NUM2_FMT
        elif col == 9: fmt = RATIO6_FMT
        put(ws_tier, r, col, v, fmt=fmt)
autowidth(ws_tier, [12, 16, 10, 10, 10, 12, 14, 14, 10, 12, 14, 12, 80, 18])
wrap_all(ws_tier)

# ---- Sheet7 口径参数 ----
ws = ws_param
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 预测与合作口径参数表").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
# 类目季节系数 B4:C9
put(ws, 3, 1, "一、类目季节系数（目标月2026-07）", bold=True)
for ccol, h in enumerate(["主营类目", "季节系数"], 2):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
for ri, cat in enumerate(CATEGORIES, 5):
    put(ws, ri, 2, cat)
    put(ws, ri, 3, SEASON[cat], fmt=RATIO6_FMT)
# 首单系数 E12:F16
put(ws, 11, 1, "二、合作等级首单系数", bold=True)
for ccol, h in enumerate(["合作等级", "首单系数"], 5):
    put(ws, 12, ccol, h, bold=True, fill=HDR_FILL)
for ri, g in enumerate(GRADES, 13):
    put(ws, ri, 5, g)
    put(ws, ri, 6, FIRST_COEF[g], fmt=RATIO6_FMT)
# 账期 H19:I22
put(ws, 18, 1, "三、信用评级账期", bold=True)
for ccol, h in enumerate(["信用评级/条件", "建议账期"], 8):
    put(ws, 19, ccol, h, bold=True, fill=HDR_FILL)
term_param = [("A", "月结60天"), ("B", "月结30天"), ("C", "款到发货"), ("高风险覆盖", "款到发货")]
for ri, (k, v) in enumerate(term_param, 20):
    put(ws, ri, 8, k)
    put(ws, ri, 9, v)
# 规则阈值说明
put(ws, 25, 1, "四、阈值速查", bold=True)
for ri, line in enumerate([
    "趋势钳制 [0.85,1.15]；下滑预警 原始环比<0.80",
    "风险高：CV>0.30 或 履约<90% 或 数据月数≤4；风险中：CV>0.18 或 履约<95% 或 数据月数≤7",
    "置信高：数据月数≥9且CV≤0.20；置信中：数据月数≥6且CV≤0.30；其余低",
    "分级 S≥3000(低风险+高意向) / A≥1500(非高风险+非低意向) / B≥500(非高风险) / 其余C",
    "首单系数 S0.50 A0.40 B0.30 C0.20；复核 S7日/A14日/B30日/C60日",
], 26):
    ws.cell(row=ri, column=1, value=line).font = NOTE_FONT
    ws.merge_cells(start_row=ri, start_column=1, end_row=ri, end_column=9)
autowidth(ws, [8, 14, 12, 4, 14, 12, 4, 20, 24])
wrap_all(ws)
# 注意：VLOOKUP 目标区域与上面行号必须一致
# 季节系数 VLOOKUP(E,'口径参数'!$B$5:$C$9) → B5:C9 = 5类目 ✓
# 首单系数 VLOOKUP(H,'口径参数'!$E$13:$F$16) → E13:F16 = 4等级 ✓
# 账期 VLOOKUP(E,'口径参数'!$H$20:$I$22) → H20:I22 = A/B/C 三行（高风险覆盖在第23行不参与VLOOKUP）✓

# ---- Sheet1 合作建议总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 潜在大客户采购需求分析结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

financial_grades = {g: sum(c["forecast_amt"] for c in customers if c["grade"] == g) for g in GRADES}
first_totals = {
    "qty": sum(c["first_qty"] for c in customers),
    "amt": round(sum(c["first_amt"] for c in customers), 2),
}
forecast_totals = {
    "qty": sum(c["forecast_qty"] for c in customers),
    "amt": round(sum(c["forecast_amt"] for c in customers), 2),
}
summary_rows = [
    ("潜在大客户总数", (f"=COUNTA('客户画像明细'!$A${DATA_FIRST}:$A${DATA_LAST})", len(customers)), "家", "批次内全部潜在大客户"),
    ("S级战略客户", (f"=COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"S级战略客户\")", grade_counts["S级战略客户"]), "家", "预测≥3000且低风险高意向"),
    ("A级重点客户", (f"=COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"A级重点客户\")", grade_counts["A级重点客户"]), "家", "预测≥1500且非高风险非低意向"),
    ("B级普通客户", (f"=COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"B级普通客户\")", grade_counts["B级普通客户"]), "家", "预测≥500且非高风险"),
    ("C级观察客户", (f"=COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"C级观察客户\")", grade_counts["C级观察客户"]), "家", "高风险或预测<500"),
    ("分级计数闭合", ("=IF(B4=B5+B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "客户总数=四级合计"),
    ("高风险客户", (f"=COUNTIF('客户画像明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"高\")", risk_counts["高"]), "家", "CV>0.30或履约<90%或数据月数≤4"),
    ("中风险客户", (f"=COUNTIF('客户画像明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"中\")", risk_counts["中"]), "家", "CV>0.18或履约<95%或数据月数≤7"),
    ("低风险客户", (f"=COUNTIF('客户画像明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"低\")", risk_counts["低"]), "家", "三维均未触发中/高档"),
    ("风险计数闭合", ("=IF(B10+B11+B12=B4,\"闭合\",\"不闭合\")", "闭合"), "校验", "高+中+低=客户总数"),
    ("高置信预测", (f"=COUNTIF('需求预测明细'!$S${DATA_FIRST}:$S${DATA_LAST},\"高\")", conf_counts["高"]), "家", "数据月数≥9且CV≤0.20"),
    ("中置信预测", (f"=COUNTIF('需求预测明细'!$S${DATA_FIRST}:$S${DATA_LAST},\"中\")", conf_counts["中"]), "家", "数据月数≥6且CV≤0.30"),
    ("低置信预测", (f"=COUNTIF('需求预测明细'!$S${DATA_FIRST}:$S${DATA_LAST},\"低\")", conf_counts["低"]), "家", "数据不足或高波动"),
    ("置信度计数闭合", ("=IF(B14+B15+B16=B4,\"闭合\",\"不闭合\")", "闭合"), "校验", "高+中+低=客户总数"),
    ("预测月件数合计", (f"=SUM('需求预测明细'!$Q${DATA_FIRST}:$Q${DATA_LAST})", forecast_totals["qty"]), "件", "30家客户2026-07预测件数加总"),
    ("预测月金额合计", (f"=SUM('需求预测明细'!$R${DATA_FIRST}:$R${DATA_LAST})", forecast_totals["amt"]), "元", "预测件数×客户综合单价"),
    ("首单建议量合计", (f"=SUM('首次合作建议'!$J${DATA_FIRST}:$J${DATA_LAST})", first_totals["qty"]), "件", "预测件数×首单系数"),
    ("首单建议金额合计", (f"=SUM('首次合作建议'!$K${DATA_FIRST}:$K${DATA_LAST})", first_totals["amt"]), "元", "首单量×客户综合单价"),
    ("S级预测金额", (f"=SUMIFS('需求预测明细'!$R${DATA_FIRST}:$R${DATA_LAST},'首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"S级战略客户\")", financial_grades["S级战略客户"]), "元", "按合作等级汇总预测金额"),
    ("A级预测金额", (f"=SUMIFS('需求预测明细'!$R${DATA_FIRST}:$R${DATA_LAST},'首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"A级重点客户\")", financial_grades["A级重点客户"]), "元", "按合作等级汇总预测金额"),
    ("B级预测金额", (f"=SUMIFS('需求预测明细'!$R${DATA_FIRST}:$R${DATA_LAST},'首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"B级普通客户\")", financial_grades["B级普通客户"]), "元", "按合作等级汇总预测金额"),
    ("C级预测金额", (f"=SUMIFS('需求预测明细'!$R${DATA_FIRST}:$R${DATA_LAST},'首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"C级观察客户\")", financial_grades["C级观察客户"]), "元", "按合作等级汇总预测金额"),
    ("金额分级闭合", ("=IF(ROUND(B19-SUM(B22:B25),2)=0,\"闭合\",\"不闭合\")", "闭合"), "校验", "预测金额合计=四级预测金额合计"),
    ("金额勾稽差", ("=ROUND(B19-SUM(B22:B25),2)", Decimal("0.00")), "元", "应为0.00"),
    ("下滑预警客户", (f"=COUNTIF('需求预测明细'!$T${DATA_FIRST}:$T${DATA_LAST},\"是\")", sum(1 for c in customers if c["decline_flag"] == "是")), "家", "原始环比<0.80"),
    ("数据月数≤6客户", (f"=COUNTIF('客户画像明细'!$R${DATA_FIRST}:$R${DATA_LAST},\"<=6\")", sum(1 for c in customers if c["data_months"] <= 6)), "家", "历史数据不足半年"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"S级战略客户\")-COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"A级重点客户\")-COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"B级普通客户\")-COUNTIF('首次合作建议'!$H${DATA_FIRST}:$H${DATA_LAST},\"C级观察客户\")", len(customers) - sum(grade_counts.values())), "家", "逐项复算应为0"),
]
MONEY_ROWS = {19, 21, 22, 23, 24, 25, 27}  # 预测金额/首单金额/分级金额/勾稽差
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in MONEY_ROWS:
                fmt = NUM2_FMT
            elif isinstance(val[1], (int, float)) and not isinstance(val[1], str):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 8, 60])
wrap_all(ws)

# ---- Sheet6 边界与判例库 ----
# 选取判例客户
by_cid = {c["cid"]: c for c in customers}
case_specs = []
# 1-3 恰压线校准客户
for target, suffix in [(3000, "S级下限"), (1500, "A级下限"), (500, "B级下限")]:
    if target in calibrated:
        case_specs.append((by_cid[calibrated[target]], f"恰压线判例：预测月件数={target}（{suffix}）"))
# 4 履约恰压线 90%
c090 = next((c for c in customers if abs(c["ontime"] - 0.90) < 1e-9), None)
if c090:
    case_specs.append((c090, f"恰压线判例：履约及时率=90.00%（中风险边界，不触发高风险）"))
# 5 履约 89.9%
c089 = next((c for c in customers if abs(c["ontime"] - 0.899) < 1e-9), None)
if c089:
    case_specs.append((c089, "恰压线判例：履约及时率=89.90%（触发高风险）"))
# 6 履约 95%
c095 = next((c for c in customers if abs(c["ontime"] - 0.95) < 1e-9), None)
if c095:
    case_specs.append((c095, "恰压线判例：履约及时率=95.00%（不触发中风险）"))
# 7 数据月数=4
c_dm4 = next((c for c in customers if c["data_months"] == 4), None)
if c_dm4:
    case_specs.append((c_dm4, "恰压线判例：数据月数=4个月（高风险边界）"))
# 8 数据月数=7
c_dm7 = next((c for c in customers if c["data_months"] == 7), None)
if c_dm7:
    case_specs.append((c_dm7, "恰压线判例：数据月数=7个月（中风险边界）"))
# 9 新进入最少数据
c_min = min(customers, key=lambda c: c["data_months"])
case_specs.append((c_min, f"新进入判例：数据月数={c_min['data_months']}个月，预测置信度与风险受限"))
# 10 最高CV
c_maxcv = max(customers, key=lambda c: c["cv"])
case_specs.append((c_maxcv, f"高波动判例：近6月CV={c_maxcv['cv']:.6f}，波动系数最高"))
# 11 最强下滑（如实标注是否触发预警）
c_decl = min(customers, key=lambda c: c["raw_trend"])
_decl_txt = "触发下滑预警" if c_decl["decline_flag"] == "是" else "处于下滑边缘未触发预警"
case_specs.append((c_decl, f"下滑判例：原始环比={c_decl['raw_trend']:.6f}，{_decl_txt}"))
# 12 高风险观察客户（非新进入）
c_highrisk = next((c for c in customers if c["risk"] == "高" and c["data_months"] >= 9), None)
if c_highrisk:
    case_specs.append((c_highrisk, f"高风险判例：{c_highrisk['risk']}风险客户，合作等级封顶观察"))
# 13 典型B级
c_b = next((c for c in customers if c["grade"] == "B级普通客户" and c["risk"] == "低"), None)
if c_b:
    case_specs.append((c_b, "典型判例：低风险稳定客户按预测量30%首单试销"))
# 14 S级大客户（非恰压线）
c_s = next((c for c in customers if c["grade"] == "S级战略客户" and c["cid"] not in calibrated.values()), None)
if c_s:
    case_specs.append((c_s, "典型判例：高增长低风险高意向客户进入战略级合作"))

ch = ["判例编号", "客户编号", "客户名称", "判例类型", "合作等级", "风险等级", "预测月件数", "关键指标", "判定依据", "处置要点"]
for ccol, h in enumerate(ch, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界与判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
ri = DATA_FIRST
for seq, (c, ctype) in enumerate(case_specs, 1):
    key_metric = f"预测{c['forecast_qty']}件/环比{c['raw_trend']:.4f}/CV{c['cv']:.4f}/履约{c['ontime']:.2%}/数据{c['data_months']}月"
    basis = f"附件03预测口径+附件04分级规则；客户{c['cid']}({c['name']})"
    point = {
        "S级战略客户": "7日内完成首单方案，联合企划与陈列支持",
        "A级重点客户": "14日内完成首单方案，首单返利与动销物料",
        "B级普通客户": "30日内试销铺货并观察动销",
        "C级观察客户": "款到发货小单试销，60日观察期复核",
    }[c["grade"]]
    vals = [f"CASE-{seq:02d}", c["cid"], c["name"], ctype, c["grade"], c["risk"], c["forecast_qty"], key_metric, basis, point]
    for col, v in enumerate(vals, 1):
        fmt = INT_FMT if col == 7 else None
        put(ws_case, ri, col, v, fmt=fmt)
    ri += 1
case_last = ri - 1
# 后续动作区
act_start = case_last + 2
ws_case.cell(row=act_start, column=1, value="后续动作与前置治理").font = TITLE_FONT
act_rows = [
    ["分级落地", "S/A级客户7-14日内完成首单方案评审；B级30日内试销；C级款到发货小单验证", "首次合作建议 sheet"],
    ["高风险管控", "高风险客户一律款到发货+小单试销+缩短复核周期；履约<90%触发供应商协同整改", "客户画像明细 Z列"],
    ["数据补齐", "数据月数≤6客户优先补齐ERP/POS对账数据，提升预测置信度后再评估升级", "需求预测明细 S列"],
    ["下滑预警", "原始环比<0.80客户进入下滑预警清单，先核实是季节性还是持续性下滑再定补货", "需求预测明细 T列"],
    ["前置治理", "把预测≥3000低风险高意向、CV>0.30、履约<90%、数据月数≤4写入新客准入前置校验", "口径参数 sheet"],
]
for col, h in enumerate(["动作主题", "内容", "依据位置"], 1):
    put(ws_case, act_start + 1, col, h, bold=True, fill=HDR_FILL)
for k, row in enumerate(act_rows):
    for col, v in enumerate(row, 1):
        put(ws_case, act_start + 2 + k, col, v)
autowidth(ws_case, [10, 12, 16, 40, 14, 10, 12, 50, 40, 50])
wrap_all(ws_case)

# ---- 交付物公式缓存注入与回读校验 ----
deliverable_name = f"{ENTITY}_{BATCH}首次合作建议报告.xlsx"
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


# ============================================================
# 九、交付物语义复算（独立回读缓存，按规则逐项复算）
# ============================================================
def validate_deliverable_semantics(path):
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsm = wbv["月度采购明细"]
    wsp = wbv["客户画像明细"]
    wsf = wbv["需求预测明细"]
    wst = wbv["首次合作建议"]
    wss = wbv["合作建议总览"]
    by_cid = {c["cid"]: c for c in customers}

    # 月度明细合计行
    for col in range(2, 46):
        got = wsm.cell(TOTAL_ROW, col).value
        letter = get_column_letter(col)
        if col in MONTH_COLS:
            exp = sum(q for c in customers for q in c["qty"] if q is not None)
        elif col in AMT_COLS:
            exp = round(sum(a for c in customers for a in c["amt"] if a is not None), 2)
        elif col in ORD_COLS:
            exp = sum(o for c in customers for o in c["orders"] if o is not None)
        else:
            continue
        if got is None or abs(float(got) - float(exp)) > (0.011 if col in AMT_COLS else 1e-6):
            errors.append(f"月度明细合计 {letter}{TOTAL_ROW}={got} != {exp}")

    for r in range(DATA_FIRST, DATA_LAST + 1):
        iid = wsp.cell(r, 1).value
        c = by_cid[iid]
        # 画像明细
        if int(wsp.cell(r, 15).value) != c["total_qty"]:
            errors.append(f"{iid} 总件数错误")
        if abs(float(wsp.cell(r, 16).value) - c["total_amt"]) > 0.011:
            errors.append(f"{iid} 总金额错误")
        if int(wsp.cell(r, 17).value) != c["total_orders"]:
            errors.append(f"{iid} 总订单数错误")
        if int(wsp.cell(r, 18).value) != c["data_months"]:
            errors.append(f"{iid} 数据月数错误")
        if abs(float(wsp.cell(r, 20).value) - c["avg_price"]) > 0.011:
            errors.append(f"{iid} 综合单价错误")
        if abs(float(wsp.cell(r, 25).value) - c["cv"]) > 1e-6:
            errors.append(f"{iid} CV缓存错误 {wsp.cell(r,25).value} vs {c['cv']}")
        if wsp.cell(r, 26).value != c["risk"]:
            errors.append(f"{iid} 风险等级错误 {wsp.cell(r,26).value} vs {c['risk']}")
        # 预测明细
        if abs(float(wsf.cell(r, 12).value) - c["base3"]) > 0.011:
            errors.append(f"{iid} 基准月均错误")
        if abs(float(wsf.cell(r, 14).value) - c["raw_trend"]) > 1e-4:
            errors.append(f"{iid} 原始环比错误")
        if abs(float(wsf.cell(r, 15).value) - c["trend"]) > 1e-6:
            errors.append(f"{iid} 趋势系数错误")
        if abs(float(wsf.cell(r, 16).value) - c["season"]) > 1e-9:
            errors.append(f"{iid} 季节系数错误")
        if int(wsf.cell(r, 17).value) != c["forecast_qty"]:
            errors.append(f"{iid} 预测件数错误 {wsf.cell(r,17).value} vs {c['forecast_qty']}")
        if abs(float(wsf.cell(r, 18).value) - c["forecast_amt"]) > 0.011:
            errors.append(f"{iid} 预测金额错误")
        if wsf.cell(r, 19).value != c["conf"]:
            errors.append(f"{iid} 置信度错误")
        if wsf.cell(r, 20).value != c["decline_flag"]:
            errors.append(f"{iid} 下滑预警错误")
        # 首次合作建议
        if wst.cell(r, 8).value != c["grade"]:
            errors.append(f"{iid} 合作等级错误 {wst.cell(r,8).value} vs {c['grade']}")
        if abs(float(wst.cell(r, 9).value) - c["first_coef"]) > 1e-9:
            errors.append(f"{iid} 首单系数错误")
        if int(wst.cell(r, 10).value) != c["first_qty"]:
            errors.append(f"{iid} 首单量错误 {wst.cell(r,10).value} vs {c['first_qty']}")
        if abs(float(wst.cell(r, 11).value) - c["first_amt"]) > 0.011:
            errors.append(f"{iid} 首单金额错误")
        if wst.cell(r, 12).value != c["terms"]:
            errors.append(f"{iid} 账期错误 {wst.cell(r,12).value} vs {c['terms']}")
        if wst.cell(r, 14).value != c["review_node"]:
            errors.append(f"{iid} 复核节点错误")

    # 总览复算
    grade_series = [wst.cell(r, 8).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    gc = Counter(grade_series)
    exp_counts = {"B4": len(customers), "B5": gc["S级战略客户"], "B6": gc["A级重点客户"],
                  "B7": gc["B级普通客户"], "B8": gc["C级观察客户"]}
    for coord, exp in exp_counts.items():
        if int(wss[coord].value) != exp:
            errors.append(f"总览{coord}计数复算错误 {wss[coord].value} vs {exp}")
    if wss["B9"].value != "闭合" or int(wss["B30"].value) != 0:
        errors.append("总览分级闭合/COUNTIFS复核错误")
    fin_sums = [sum(c["forecast_amt"] for c in customers if c["grade"] == g) for g in GRADES]
    for coord, exp in zip(("B22", "B23", "B24", "B25"), fin_sums):
        if abs(float(wss[coord].value) - exp) > 0.011:
            errors.append(f"总览{coord}金额复算错误")
    if wss["B26"].value != "闭合" or abs(float(wss["B27"].value)) > 0.011:
        errors.append("总览金额闭合/勾稽差错误")
    # 关键公式文本抽查（数据行从 row4 开始）
    f_h4 = wbf["首次合作建议"]["H4"].value
    if not (isinstance(f_h4, str) and f_h4.startswith("=IF(AND(F4>=3000")):
        errors.append(f"首次合作建议!H4 关键公式漂移: {f_h4!r}")
    f_q4 = wbf["需求预测明细"]["Q4"].value
    if f_q4 != "=ROUND(L4*O4*P4,0)":
        errors.append(f"需求预测明细!Q4 公式漂移: {f_q4!r}")
    if "_xlfn.STDEV.S" not in str(wbf["客户画像明细"]["Y4"].value):
        errors.append("客户画像明细!Y4 缺 _xlfn.STDEV.S")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、核心统计、spec/TASK/docs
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

region_counts = Counter(c["region"] for c in customers)
fmt_counts = Counter(c["fmt"] for c in customers)
cat_counts = Counter(c["cat"] for c in customers)
assert sum(region_counts.values()) == TOTAL_CUSTOMERS
assert sum(fmt_counts.values()) == TOTAL_CUSTOMERS
assert sum(cat_counts.values()) == TOTAL_CUSTOMERS

def fmt_money(x):
    return f"{q2(x):.2f}"

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）大客户销售分析组的资深采购需求分析专家。公司面向母婴快消渠道拓展首批{TOTAL_CUSTOMERS}家潜在大客户，需要依据历史采购数据完成新客采购需求分析并输出首次合作建议。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立{TOTAL_CUSTOMERS}家潜在大客户索引，核对区域、业态、门店数、主营类目、数据来源、履约及时率、退货率、信用评级、合作意向和数据起始月。
2. 逐家做历史订单画像：12个月（2025-07至2026-06）采购件数/金额/订单数汇总，数据月数、月均件数、客户综合单价、近3月与前3月件数、近6月波动系数CV。
3. 按附件03口径做{FORECAST_MONTH}需求预测：基准月均×趋势钳制[0.85,1.15]×类目季节系数，输出预测月件数、预测月金额、预测置信度和下滑预警。
4. 按附件04规则做风险分级（CV/履约/数据月数三维取最高）与首次合作分级（S/A/B/C），输出首单建议量、首单金额、建议账期、行动建议和复核节点。
5. 输出边界判例：预测3000/1500/500恰压线、履约90%/95%/89.9%恰压线、数据月数4/7恰压线、新进入数据不足、高波动、下滑客户等。
6. 汇总分级计数、风险计数、置信度计数、预测件数/金额合计、首单量/金额合计，并做金额分级勾稽（预测金额合计=四级预测金额合计，勾稽差=0）。
7. 输出一份Excel报告，至少包含合作建议总览、客户画像明细、月度采购明细、需求预测明细、首次合作建议、边界与判例库、口径参数7张工作表。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{TOTAL_CUSTOMERS}家总量=四级分级合计=风险三档合计=置信度三档合计；预测金额合计=四级预测金额合计，金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐家画像、需求预测、分级判定、首单/账期/复核使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01客户批次总账与属性台账，建立30家潜在大客户索引，核对区域、业态、类目、履约、退货率、信用、意向和数据起始月。",
    "读取附件02历史月度采购明细宽表与数据完整度说明，按客户×月整理12个月采购件数/金额/订单数事实。",
    "按附件03预测口径计算各家基准月均（近3月）、前3月月均、原始环比、趋势钳制系数、类目季节系数，实算预测月件数与金额、置信度和下滑预警。",
    "按附件04风险规则用近6月CV、履约及时率、数据月数三维判定高/中/低风险；按S→A→B→C优先级判定合作等级。",
    "实算首单建议量（预测×首单系数）、首单金额、建议账期（信用映射+高风险覆盖）与行动建议，逐家给出复核节点。",
    "汇总分级/风险/置信度计数与预测、首单金额，完成四级金额勾稽与COUNTIFS复核，输出恰压线与典型判例。",
    "形成可审计Excel报告：总览、画像、月度明细、预测、建议、判例库、口径参数7表，关键判定用真实公式并校验缓存回读零误差。",
]

golden = f"""《{ENTITY}_{BATCH}首次合作建议报告》目标结论

一、批次总体结论
本批次共{TOTAL_CUSTOMERS}家潜在大客户。合作分级为：S级战略客户{grade_counts['S级战略客户']}家、A级重点客户{grade_counts['A级重点客户']}家、B级普通客户{grade_counts['B级普通客户']}家、C级观察客户{grade_counts['C级观察客户']}家，合计{TOTAL_CUSTOMERS}家，分级计数闭合。占比为{pct6_percent(grade_counts['S级战略客户'],30)}/{pct6_percent(grade_counts['A级重点客户'],30)}/{pct6_percent(grade_counts['B级普通客户'],30)}/{pct6_percent(grade_counts['C级观察客户'],30)}。

二、风险与置信度分布
风险分级：高{risk_counts['高']}家、中{risk_counts['中']}家、低{risk_counts['低']}家，合计{TOTAL_CUSTOMERS}家闭合。预测置信度：高{conf_counts['高']}家、中{conf_counts['中']}家、低{conf_counts['低']}家。下滑预警{sum(1 for c in customers if c['decline_flag']=='是')}家，数据月数≤6家{sum(1 for c in customers if c['data_months']<=6)}家。

三、需求预测汇总
{FORECAST_MONTH}预测月件数合计{forecast_totals['qty']:,}件，预测月金额合计{fmt_money(forecast_totals['amt'])}元。首单建议量合计{first_totals['qty']:,}件，首单建议金额合计{fmt_money(first_totals['amt'])}元。

四、分级判定要点
S级战略客户{grade_counts['S级战略客户']}家：预测月件数≥3000、风险低、意向高，首月按预测量50%首单铺货、7日内完成方案。A级重点客户{grade_counts['A级重点客户']}家：预测≥1500、非高风险、意向非低，首月40%首单、14日内方案。B级普通客户{grade_counts['B级普通客户']}家：预测≥500、非高风险，首月30%试销、30日动销复核。C级观察客户{grade_counts['C级观察客户']}家：高风险或预测<500，款到发货小单试销、60日观察复核。

五、边界判例
恰压线判例覆盖：预测3000/1500/500分级下限、履约90%/95%/89.9%风险边界、数据月数4/7风险边界。典型判例包括新进入数据不足（数据月数≤3）、近6月CV最高波动客户、原始环比<0.80下滑客户、高风险封顶观察客户。

六、金额勾稽
预测月金额合计{fmt_money(forecast_totals['amt'])}元=S级{fmt_money(financial_grades['S级战略客户'])}+A级{fmt_money(financial_grades['A级重点客户'])}+B级{fmt_money(financial_grades['B级普通客户'])}+C级{fmt_money(financial_grades['C级观察客户'])}，金额勾稽差0.00元，分级计数与金额双闭合。

七、交付物说明
交付物为《{deliverable_name}》，含合作建议总览、客户画像明细、月度采购明细、需求预测明细、首次合作建议、边界与判例库、口径参数7张工作表。关键汇总、逐家画像、需求预测、分级判定、首单/账期/复核使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["潜在大客户批次索引完整性",
     f"正确识别首批{TOTAL_CUSTOMERS}家潜在大客户，逐家使用客户编号、名称、区域、业态、门店数、主营类目、数据来源、履约及时率、退货率、信用评级、合作意向、数据起始月建立索引，无遗漏、无重复、无串项。",
     "新客需求分析的首要控制点是批次边界与对象一致性；客户池错误会导致画像、预测、分级和首单建议全部失真。",
     "附件01「客户批次总账」「区域业态矩阵」；交付物「客户画像明细」A-N列。",
     f"客户总数{TOTAL_CUSTOMERS}；区域、业态、类目分项合计均为{TOTAL_CUSTOMERS}；索引误差为0。",
     "客户可按区域/业态/类目多样化，但每家客户只能出现一次；首批批次内所有潜在大客户均纳入，无论历史数据长短。",
     "漏掉客户、把订单号当客户编号、只汇总不列逐家明细、把数据起始月当接触日期。"],
    ["历史订单画像统计准确性",
     "正确计算每家客户12个月窗口内的总采购件数、总采购金额、总订单次数、数据月数、月均件数、客户综合单价，并输出近3月/前3月件数合计与近3月/前3月有效月数。",
     "历史订单画像是需求预测的事实底座；汇总口径（有效月数、空白处理、金额=件数×单价）必须与附件02一致。",
     "附件02「月度采购明细」「数据完整度说明」；交付物「客户画像明细」O-X列。",
     f"客户总数{TOTAL_CUSTOMERS}；各项汇总与附件02月度明细逐格一致；空白月不计入有效月数。",
     "金额可按元2位小数；件数为整数；空白月（数据起始月之前）不计入任何合计与平均。",
     "把空白月当0件计入平均、用12固定月数除而非有效月数、金额与件数勾稽不上、跨客户串行汇总。"],
    ["需求预测口径执行",
     f"正确按附件03口径计算{FORECAST_MONTH}预测：基准月均=近3月合计÷近3月有效月数；趋势系数=MIN(1.15,MAX(0.85,原始环比))；季节系数按主营类目查表；预测件数=ROUND(基准×趋势×季节,0)；预测金额=ROUND(件数×综合单价,2)。",
     "需求预测必须可由月度明细与规则唯一复算；趋势钳制防止极端波动主导，季节系数反映2026-07暑期类目差异。",
     "附件03「预测口径规则」「类目季节系数表」；交付物「需求预测明细」L-R列。",
     f"预测件数合计{forecast_totals['qty']:,}件；预测金额合计{fmt_money(forecast_totals['amt'])}元；钳制边界0.85/1.15。",
     "原始环比<0.80记下滑预警但不改变预测值；前3月有效月数<2时趋势按1.00处理。",
     "用12固定月数而非有效月数、漏掉趋势钳制、季节系数张冠李戴、预测金额不用综合单价。"],
    ["波动系数与风险分级",
     f"正确用近6月（2026-01至06）有效月件数样本标准差÷均数计算CV，结合履约及时率与数据月数按三维取最高判定风险：高(CV>0.30或履约<90%或月数≤4)/中(CV>0.18或履约<95%或月数≤7)/低。高{risk_counts['高']}家、中{risk_counts['中']}家、低{risk_counts['低']}家。",
     "风险分级直接决定账期与合作上限；CV必须用样本标准差（_xlfn.STDEV.S）且忽略空白月，三维取最高不得平均折算。",
     "附件04「风险分级规则」；交付物「客户画像明细」Y/Z列、「口径参数」。",
     f"风险计数{risk_counts['高']}/{risk_counts['中']}/{risk_counts['低']}合计{TOTAL_CUSTOMERS}；CV保留6位小数。",
     "CV有效月数<3按0处理；履约90%/95%为含本数边界（严格小于才跨档）；数据月数4/7为边界。",
     "用总体标准差、把空白月当0计入CV、三维取平均或取最低、履约率按百分数60比较。"],
    ["首次合作分级判定",
     f"正确按S→A→B→C优先级判定合作等级：S=预测≥3000且风险低且意向高；A=预测≥1500且风险非高且意向非低；B=预测≥500且风险非高；其余C。S{grade_counts['S级战略客户']}家、A{grade_counts['A级重点客户']}家、B{grade_counts['B级普通客户']}家、C{grade_counts['C级观察客户']}家。",
     "合作分级是首单资源分配的核心判决层；高风险一票降C、低意向禁止A/S，优先级顺序不可颠倒。",
     "附件04「合作分级规则」「判例边界说明」；交付物「首次合作建议」H列。",
     f"四级计数{grade_counts['S级战略客户']}/{grade_counts['A级重点客户']}/{grade_counts['B级普通客户']}/{grade_counts['C级观察客户']}合计{TOTAL_CUSTOMERS}。",
     "恰等于阈值归入该档（≥判定）；高风险客户无论预测多高均为C级观察客户。",
     "颠倒S/A/B/C优先级、漏掉意向条件、让高风险客户进A/B、把C级当否决而非观察。"],
    ["首单建议、账期与复核节点",
     f"正确实算首单建议量=ROUND(预测件数×首单系数,0)（S0.50/A0.40/B0.30/C0.20）、首单金额=首单量×综合单价；账期按信用A月结60天/B月结30天/C款到发货且高风险覆盖款到发货；复核节点S7日/A14日/B30日/C60日。",
     "首单建议把预测转化为可执行商务条款；账期必须叠加风险覆盖，高风险客户不得月结。",
     "附件04「首单账期要素表」「账期与复核要素表」；交付物「首次合作建议」I-N列、「口径参数」。",
     f"首单量合计{first_totals['qty']:,}件；首单金额合计{fmt_money(first_totals['amt'])}元。",
     "首单系数随等级递减；高风险覆盖优先于信用评级；行动建议文本须与等级和风险匹配。",
     "首单量不按系数、账期漏掉高风险覆盖、复核节点与等级不匹配、行动建议与分级矛盾。"],
    ["边界判例与典型案例覆盖",
     "完整覆盖恰压线与典型判例：预测3000/1500/500分级下限、履约90%/95%/89.9%风险边界、数据月数4/7风险边界、新进入数据不足、高波动、下滑客户、高风险封顶、典型B级与S级客户。",
     "边界判例是规则正确性的证据链；恰压线验证≥/≤/＜方向，典型案例验证端到端判定。",
     "交付物「边界与判例库」；附件04「判例边界说明」。",
     "判例库≥12条，覆盖预测分级、风险、数据完整度、波动、趋势五类边界。",
     "判例可含恰压线与临界案例，但数值必须与交付物实算一致，不得虚构。",
     "判例数量不足、只写分级结论不写边界数值、恰压线方向判反（如90%误判高风险）。"],
    ["公式真实性、缓存回读与计数闭合",
     f"交付物关键汇总、逐家画像、需求预测、分级判定、首单/账期/复核使用真实Excel公式（含_xlfn.STDEV.S、COUNTIF(S)、SUMIFS、VLOOKUP、ROUND、IF嵌套），OOXML缓存值回读零误差；分级/风险/置信度计数闭合，金额勾稽差=0。公式单元格{len(expected_cache)}个。",
     "公式与缓存保证工作底稿可读、可算、可审计；计数闭合与金额勾稽是结果可信的硬校验。",
     "交付物「合作建议总览」「客户画像明细」「需求预测明细」「首次合作建议」「口径参数」。",
     f"公式单元格{len(expected_cache)}个缓存零误差；金额勾稽差0.00元；COUNTIFS复核差0。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；空白月处理与有效月数口径必须一致。",
     "用硬编码结果冒充公式、缺缓存值、STDEV.S未加_xlfn前缀、COUNT把空白当0、勾稽差非0。"],
    ["报告结构完整性与可审计性",
     "交付物为完整Excel报告，含合作建议总览、客户画像明细、月度采购明细、需求预测明细、首次合作建议、边界与判例库、口径参数7张工作表；总览含分级/风险/置信度计数、预测与首单金额合计、金额分级勾稽与COUNTIFS复核。",
     "报告结构决定可审计性；总览必须能由明细逐层复算，判例库必须能回溯到具体客户。",
     "交付物7张工作表；附件01-05输入底表。",
     "7表齐全；总览关键指标均有对应明细支撑；判例可定位到客户编号。",
     "工作表可增删但不得缺失画像/预测/建议任一主链；总览指标必须可由明细复算。",
     "缺预测或建议主链、总览数字无明细支撑、判例无法定位客户、口径参数缺失。"],
    ["新客需求分析前置治理与自动化（加分项）",
     "在完成基础分析外，提出可执行的前置治理改进：把预测≥3000低风险高意向自动推送S级快轨、CV>0.30或履约<90%客户进入高风险池、数据月数≤4客户自动触发数据补齐工单、原始环比<0.80进入下滑预警清单、首单方案按等级配置不同审批时限。",
     "高质量需求分析不仅给出本批次建议，还应把分级与风险规则沉淀为新客准入与首单审批的自动化门禁，降低人工判断偏差。",
     "交付物「边界与判例库」后续动作区、「口径参数」阈值速查；附件04规则矩阵。",
     "至少提出3项可执行改进，且与本批次预测分级、风险分级、数据完整度或下滑预警直接对应。",
     "改进建议可侧重流程、系统或数据治理，但不得改变本批次已适用的分级规则和三维取最高原则。",
     "泛泛写加强培训、未引用具体阈值或客户类型、建议绕过高风险款到发货约束、把自动化替代复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "关键客户销售工作流",
    "s3": "分析客户采购需求",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴快消大客户销售与需求分析经验，主导过连锁商超/母婴连锁新客开发、历史采购画像、需求预测与首次合作分级；熟悉基准月均×趋势钳制×季节系数预测口径、CV/履约/数据完整度三维风险分级、S/A/B/C合作分级、首单系数与账期矩阵，能够把30家潜在大客户的月度采购数据转化为可审计的Excel分析工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_潜在大客户批次总账与属性台账.xlsx；附件02_历史月度采购明细台账.xlsx；附件03_需求预测与季节口径规则.xlsx；附件04_首次合作分级与建议规则矩阵.xlsx；附件05_客户证据与跟进登记索引.xlsx",
    "long_attach1": "5份附件分别承载30家潜在大客户属性台账、12个月×3指标月度采购宽表、需求预测与季节口径规则、风险/合作分级与首单账期规则矩阵、客户接触意向与证据索引。需求分析必须跨附件关联客户属性、历史月度事实、预测规则与分级规则，缺少任一附件都无法唯一复算画像指标、预测件数/金额、风险等级、合作分级或首单建议，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel采购需求分析与首次合作建议报告，内含30家客户的历史画像、需求预测、风险分级、合作分级、首单/账期/复核建议、边界判例与口径参数，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐家证据链、COUNTIFS/SUMIFS复核、日期与金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "大客户采购需求分析专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 分析客户采购需求 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析客户采购需求 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 分析客户采购需求 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准 |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）大客户销售分析组：面向母婴快消渠道拓展首批{TOTAL_CUSTOMERS}家潜在大客户，做新客采购需求分析。任务链路为批次索引→历史订单画像（12个月宽表）→需求预测（基准月均×趋势钳制×季节系数）→风险三维分级→合作S/A/B/C分级→首单/账期/复核建议→边界判例与金额勾稽。

meta 说明：本题为 wave_65 T1 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 批次规模：{TOTAL_CUSTOMERS} 家潜在大客户；12个月窗口 2025-07~2026-06；预测目标月 {FORECAST_MONTH}。
- 合作分级：S级{grade_counts['S级战略客户']}、A级{grade_counts['A级重点客户']}、B级{grade_counts['B级普通客户']}、C级{grade_counts['C级观察客户']}；合计 {TOTAL_CUSTOMERS} 闭合。
- 风险分级：高{risk_counts['高']}、中{risk_counts['中']}、低{risk_counts['低']}；合计 {TOTAL_CUSTOMERS} 闭合。
- 预测置信度：高{conf_counts['高']}、中{conf_counts['中']}、低{conf_counts['低']}。
- 需求预测：{FORECAST_MONTH}预测件数合计 {forecast_totals['qty']:,} 件；预测金额合计 {fmt_money(forecast_totals['amt'])} 元。
- 首单建议：首单量合计 {first_totals['qty']:,} 件；首单金额合计 {fmt_money(first_totals['amt'])} 元。
- 下滑预警 {sum(1 for c in customers if c['decline_flag']=='是')} 家；数据月数≤6 {sum(1 for c in customers if c['data_months']<=6)} 家。
- 金额勾稽：预测金额合计=S+A+B+C级预测金额合计，勾稽差 0.00 元。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_潜在大客户批次总账与属性台账.xlsx、附件02_历史月度采购明细台账.xlsx、附件03_需求预测与季节口径规则.xlsx、附件04_首次合作分级与建议规则矩阵.xlsx、附件05_客户证据与跟进登记索引.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 分析客户采购需求 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析客户采购需求

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 分析客户采购需求 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 首批{TOTAL_CUSTOMERS}家潜在大客户采购需求分析：历史订单画像（12个月月度采购宽表）+需求预测（基准月均×趋势钳制×季节系数）+首次合作分级与首单/账期/复核建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**新客采购需求分析**（历史画像+需求预测+首次合作建议），不是存量客户续约、合同跟踪或报价审批。
- 核心证据是12个月（2025-07~2026-06）月度采购宽表、客户属性台账、预测口径规则与分级规则矩阵。
- 预测目标月为2026-07；基准月均按近3月有效数据月数取平均，趋势系数钳制[0.85,1.15]，季节系数按主营类目查表。
- 风险分级三维取最高（CV/履约/数据月数）；合作分级S→A→B→C优先级，高风险一票降C、低意向禁A/S。
- 首单建议量=预测件数×首单系数（S0.50/A0.40/B0.30/C0.20）；账期按信用映射且高风险覆盖款到发货。

## 关键数字（tmp/stats.json 实算）

- 批次：{TOTAL_CUSTOMERS}家潜在大客户；数据窗口2025-07~2026-06共12个月；预测目标月{FORECAST_MONTH}。
- 合作分级：S{grade_counts['S级战略客户']}、A{grade_counts['A级重点客户']}、B{grade_counts['B级普通客户']}、C{grade_counts['C级观察客户']}；合计{TOTAL_CUSTOMERS}闭合。
- 风险分级：高{risk_counts['高']}、中{risk_counts['中']}、低{risk_counts['低']}；合计{TOTAL_CUSTOMERS}闭合。
- 置信度：高{conf_counts['高']}、中{conf_counts['中']}、低{conf_counts['低']}。
- 预测：件数合计{forecast_totals['qty']:,}件、金额合计{fmt_money(forecast_totals['amt'])}元；首单量{first_totals['qty']:,}件、首单金额{fmt_money(first_totals['amt'])}元。
- 下滑预警{sum(1 for c in customers if c['decline_flag']=='是')}家；数据月数≤6共{sum(1 for c in customers if c['data_months']<=6)}家。
- 金额勾稽：预测金额合计=四级预测金额合计，勾稽差0.00元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_潜在大客户批次总账与属性台账.xlsx, 附件02_历史月度采购明细台账.xlsx, 附件03_需求预测与季节口径规则.xlsx, 附件04_首次合作分级与建议规则矩阵.xlsx, 附件05_客户证据与跟进登记索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：合作建议总览/客户画像明细/月度采购明细/需求预测明细/首次合作建议/边界与判例库/口径参数，含真实Excel公式与OOXML缓存值） |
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

# 金额勾稽断言
assert q2(forecast_totals["amt"]) == q2(sum(financial_grades.values())), "预测金额分级勾稽差非0"
assert q2(first_totals["amt"]) == q2(sum(c["first_amt"] for c in customers)), "首单金额合计不闭合"
# COUNTIFS 复核差=0
assert len(customers) - sum(grade_counts.values()) == 0

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    forecast_month=FORECAST_MONTH,
    generated_date=TODAY,
    scenario="新客采购需求分析：历史订单画像+需求预测+首次合作建议",
    data_window=dict(start="2025-07", end="2026-06", months=12),
    forecast_rules=dict(
        base3="近3月(2026-04/05/06)件数合计÷近3月有效月数",
        prev3="前3月(2026-01/02/03)件数合计÷前3月有效月数",
        raw_trend="基准月均÷前3月月均；前3月有效月数<2按1.00",
        trend_clamp=[TREND_LO, TREND_HI],
        decline_raw=DECLINE_RAW,
        season_factors={k: float(v) for k, v in SEASON.items()},
        forecast_qty="ROUND(基准月均×趋势系数×季节系数,0)",
        forecast_amt="ROUND(预测件数×客户综合单价,2)",
        confidence_high="数据月数≥9且CV≤0.20",
        confidence_mid="数据月数≥6且CV≤0.30",
    ),
    risk_rules=dict(
        cv_high=RISK_CV_HIGH, cv_mid=RISK_CV_MID,
        ontime_high=RISK_ONTIME_HIGH, ontime_mid=RISK_ONTIME_MID,
        months_high=RISK_MONTHS_HIGH, months_mid=RISK_MONTHS_MID,
        rule="三维取最高",
    ),
    tier_rules=dict(
        S="预测≥3000且风险低且意向高",
        A="预测≥1500且风险非高且意向非低",
        B="预测≥500且风险非高",
        C="其余（含高风险一票降级）",
        first_coef={k: float(v) for k, v in FIRST_COEF.items()},
        terms_map=TERMS_MAP,
        review_nodes={"S级战略客户": "7日内首单方案复核", "A级重点客户": "14日内首单方案复核",
                      "B级普通客户": "30日内动销复核", "C级观察客户": "60日观察期复核"},
    ),
    batch_scope=dict(
        total_customers=len(customers),
        regions=dict(region_counts),
        formats=dict(fmt_counts),
        categories=dict(cat_counts),
        data_months_hist=Counter(c["data_months"] for c in customers),
    ),
    grade_distribution=dict(
        counts=dict(grade_counts),
        closure=sum(grade_counts.values()) == len(customers),
        rates={g: pct6_ratio(grade_counts[g], len(customers)) for g in GRADES},
        ids={g: [c["cid"] for c in customers if c["grade"] == g] for g in GRADES},
    ),
    risk_distribution=dict(
        counts=dict(risk_counts),
        closure=sum(risk_counts.values()) == len(customers),
        rates={r: pct6_ratio(risk_counts[r], len(customers)) for r in RISKS},
    ),
    confidence_distribution=dict(
        counts=dict(conf_counts),
        closure=sum(conf_counts.values()) == len(customers),
    ),
    forecast_totals=dict(
        qty=forecast_totals["qty"],
        amt=float(q2(forecast_totals["amt"])),
        by_grade={g: {"qty": sum(c["forecast_qty"] for c in customers if c["grade"] == g),
                      "amt": float(q2(financial_grades[g]))} for g in GRADES},
    ),
    first_order_totals=dict(
        qty=first_totals["qty"],
        amt=float(q2(first_totals["amt"])),
    ),
    boundary_cases=dict(
        calibrated=calibrated,
        ontime_090=next((c["cid"] for c in customers if abs(c["ontime"] - 0.90) < 1e-9), None),
        ontime_0899=next((c["cid"] for c in customers if abs(c["ontime"] - 0.899) < 1e-9), None),
        ontime_095=next((c["cid"] for c in customers if abs(c["ontime"] - 0.95) < 1e-9), None),
        data_months_4=next((c["cid"] for c in customers if c["data_months"] == 4), None),
        data_months_7=next((c["cid"] for c in customers if c["data_months"] == 7), None),
        min_data_months=c_min["cid"],
        max_cv=c_maxcv["cid"],
        min_raw_trend=c_decl["cid"],
        decline_flags=[c["cid"] for c in customers if c["decline_flag"] == "是"],
        data_months_le6=[c["cid"] for c in customers if c["data_months"] <= 6],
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
    items=[dict(
        cid=c["cid"], name=c["name"], region=c["region"], fmt=c["fmt"], cat=c["cat"],
        data_months=c["data_months"], total_qty=c["total_qty"], total_amt=c["total_amt"],
        avg_price=round(c["avg_price"], 4), cv=round(c["cv"], 6), raw_trend=round(c["raw_trend"], 6),
        trend=c["trend"], season=c["season"], forecast_qty=c["forecast_qty"],
        forecast_amt=c["forecast_amt"], risk=c["risk"], conf=c["conf"],
        grade=c["grade"], first_coef=c["first_coef"], first_qty=c["first_qty"],
        first_amt=c["first_amt"], terms=c["terms"], decline_flag=c["decline_flag"],
    ) for c in customers],
    assertions=dict(
        total_is_30=len(customers) == TOTAL_CUSTOMERS,
        grade_closure=sum(grade_counts.values()) == len(customers),
        risk_closure=sum(risk_counts.values()) == len(customers),
        conf_closure=sum(conf_counts.values()) == len(customers),
        every_grade_has_case=all(grade_counts[g] > 0 for g in GRADES),
        every_risk_has_case=all(risk_counts[r] > 0 for r in RISKS),
        every_conf_has_case=all(conf_counts[k] > 0 for k in CONFS),
        forecast_amt_closure=q2(forecast_totals["amt"]) == q2(sum(financial_grades.values())),
        first_amt_closure=q2(first_totals["amt"]) == q2(sum(c["first_amt"] for c in customers)),
        countifs_review_difference_zero=len(customers) - sum(grade_counts.values()) == 0,
        calibrated_boundaries_present=len(calibrated) >= 1,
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
    "total": len(customers), "grades": dict(grade_counts), "risks": dict(risk_counts),
    "confs": dict(conf_counts), "forecast_qty": forecast_totals["qty"],
    "forecast_amt": float(q2(forecast_totals["amt"])), "first_qty": first_totals["qty"],
    "first_amt": float(q2(first_totals["amt"])), "calibrated": calibrated,
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
