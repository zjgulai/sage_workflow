#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037500568325931 搜索与站内流量运营工作流 > 配置站内流量资源（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 暑期档（2026-07-01~07-14）站内资源位配置——
      24 个坑位（首页10/搜索直达8/分类页6）承接 52 份营销活动申请，
      覆盖准入六项规则、同坑位同时段互斥仲裁、页面族预算占比约束、
      既有排期占用核验与曝光-点击-GMV 流量预估。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037500568325931"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026暑期档"
WIN_START = date(2026, 7, 1)
WIN_END = date(2026, 7, 14)
WIN_DAYS = 14
PLAN_FREEZE = date(2026, 6, 28)
APPLY_DEADLINE = date(2026, 6, 30)
ARBITRATE_DATE = date(2026, 7, 1)
GO_LIVE = date(2026, 7, 1)
REVIEW_DATE = date(2026, 7, 20)
REPORT_DATE = date(2026, 6, 25)

POOL_YUAN = 5_600_000          # 站内资源总预算池 560万元
FAMILY_CAP_RATIO = {"首页": Decimal("0.46"), "搜索直达": Decimal("0.32"), "分类页": Decimal("0.22")}
# 活动类型：代码, 名称, 预算占比上限(占预算池), 类型CTR系数, 类型客单价基准
TYPES = {
    "LD": ("大促", Decimal("0.12"), Decimal("1.15"), Decimal("268.00")),
    "XS": ("上新", Decimal("0.09"), Decimal("1.05"), Decimal("320.00")),
    "QC": ("清仓", Decimal("0.07"), Decimal("0.95"), Decimal("189.00")),
    "HY": ("会员日", Decimal("0.055"), Decimal("0.90"), Decimal("245.00")),
    "NR": ("内容种草", Decimal("0.045"), Decimal("0.85"), Decimal("158.00")),
}
assert abs(sum(v[1] for v in TYPES.values()) - Decimal("0.38")) < Decimal("0.000001")
assert abs(sum(FAMILY_CAP_RATIO.values()) - Decimal("1")) < Decimal("0.000001")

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
PCT6_FMT = "0.000000%"
PCT2_FMT = "0.00%"
WEIGHT_FMT = "0.00"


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


def round0(x):
    """与 Excel ROUND(x,0) 一致：四舍五入到整数（正数半进）。"""
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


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
# 二、资源位台账（24坑位）与既有排期占用（7条）
# ============================================================
# 坑位: code, 页面, 名称, 层级, 目标品类, 日均UV, 基准CTR, 基准CVR,
#       权重下限, 权重上限, 可用开始日偏移, 可用结束日偏移
SLOT_DEFS = [
    # ---- 首页坑位（10）----
    ("HM01", "首页", "首屏大Banner坑", "S", "", 200000, Decimal("0.045"), Decimal("0.032"),
     Decimal("0.80"), Decimal("1.00"), 1, 14),
    ("HM02", "首页", "焦点图左坑", "A", "", 120000, Decimal("0.038"), Decimal("0.024"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("HM03", "首页", "焦点图右坑", "A", "", 120000, Decimal("0.038"), Decimal("0.024"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("HM04", "首页", "金刚区坑-左", "B", "", 80000, Decimal("0.060"), Decimal("0.016"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("HM05", "首页", "金刚区坑-右", "B", "", 80000, Decimal("0.060"), Decimal("0.016"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("HM06", "首页", "楼层坑-上新", "A", "", 150000, Decimal("0.032"), Decimal("0.024"),
     Decimal("0.70"), Decimal("1.00"), 1, 14),
    ("HM07", "首页", "楼层坑-清仓", "A", "", 150000, Decimal("0.032"), Decimal("0.024"),
     Decimal("0.70"), Decimal("1.00"), 1, 14),
    ("HM08", "首页", "楼层坑-会员", "B", "", 100000, Decimal("0.030"), Decimal("0.018"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("HM09", "首页", "底部通栏坑", "B", "", 60000, Decimal("0.025"), Decimal("0.016"),
     Decimal("0.40"), Decimal("0.70"), 1, 14),
    ("HM10", "首页", "新客首屏坑", "S", "", 90000, Decimal("0.050"), Decimal("0.030"),
     Decimal("0.70"), Decimal("1.00"), 1, 7),
    # ---- 搜索直达（8）----
    ("SE01", "搜索直达", "搜索直达主推词卡", "S", "", 260000, Decimal("0.055"), Decimal("0.034"),
     Decimal("0.80"), Decimal("1.00"), 1, 14),
    ("SE02", "搜索直达", "搜索直达清仓词卡", "A", "", 200000, Decimal("0.050"), Decimal("0.026"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("SE03", "搜索直达", "搜索热搜词坑", "A", "", 180000, Decimal("0.070"), Decimal("0.022"),
     Decimal("0.50"), Decimal("0.90"), 1, 14),
    ("SE04", "搜索直达", "搜索结果置顶坑", "S", "", 300000, Decimal("0.040"), Decimal("0.030"),
     Decimal("0.80"), Decimal("1.00"), 1, 14),
    ("SE05", "搜索直达", "搜索联想词坑", "B", "", 140000, Decimal("0.080"), Decimal("0.018"),
     Decimal("0.40"), Decimal("0.80"), 1, 14),
    ("SE06", "搜索直达", "搜索直达上新词卡", "A", "", 200000, Decimal("0.052"), Decimal("0.026"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("SE07", "搜索直达", "分类搜索直达坑", "B", "", 110000, Decimal("0.055"), Decimal("0.020"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("SE08", "搜索直达", "搜索底部推荐坑", "B", "", 90000, Decimal("0.035"), Decimal("0.016"),
     Decimal("0.40"), Decimal("0.70"), 10, 14),
    # ---- 分类页资源（6）----
    ("CT01", "分类页", "奶粉品类页Banner坑", "A", "奶粉", 110000, Decimal("0.035"), Decimal("0.026"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("CT02", "分类页", "纸尿裤品类页Banner坑", "A", "纸尿裤", 130000, Decimal("0.036"), Decimal("0.027"),
     Decimal("0.60"), Decimal("0.90"), 1, 14),
    ("CT03", "分类页", "喂养品类页楼层坑", "B", "喂养", 70000, Decimal("0.030"), Decimal("0.020"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("CT04", "分类页", "洗护品类页Banner坑", "B", "洗护", 65000, Decimal("0.032"), Decimal("0.021"),
     Decimal("0.50"), Decimal("0.80"), 1, 14),
    ("CT05", "分类页", "寝居品类页楼层坑", "B", "寝居", 60000, Decimal("0.028"), Decimal("0.019"),
     Decimal("0.40"), Decimal("0.70"), 1, 14),
    ("CT06", "分类页", "出行用品页Banner坑", "B", "出行", 55000, Decimal("0.030"), Decimal("0.020"),
     Decimal("0.40"), Decimal("0.70"), 1, 14),
]
SLOT_BY_CODE = {}
for sd in SLOT_DEFS:
    code, page, name, level, cat, uv, ctr, cvr, wmin, wmax, ws, we = sd
    SLOT_BY_CODE[code] = dict(
        code=code, page=page, name=name, level=level, cat=cat, uv=uv, ctr=ctr, cvr=cvr,
        wmin=wmin, wmax=wmax, wstart=date(2026, 7, ws), wend=date(2026, 7, we),
        wdays=we - ws + 1)
assert len(SLOT_BY_CODE) == 24
assert sum(1 for s in SLOT_BY_CODE.values() if s["page"] == "首页") == 10
assert sum(1 for s in SLOT_BY_CODE.values() if s["page"] == "搜索直达") == 8
assert sum(1 for s in SLOT_BY_CODE.values() if s["page"] == "分类页") == 6

# 既有排期占用：坑位, 占用名称, 类型, 开始偏移, 结束偏移, 原因
OCC_DEFS = [
    ("HM03", "母亲节档期·品牌日", "大促", 1, 3, "上档期未撤除的品牌露出"),
    ("SE06", "母亲节档期·上新词", "上新", 2, 3, "上档期搜索直达词卡余量"),
    ("HM04", "清仓承接·尾货", "清仓", 9, 14, "上月清仓活动顺延"),
    ("CT02", "品类日预热·纸尿裤", "大促", 1, 3, "品类日预热资源占用"),
    ("CT05", "寝居品类日", "会员日", 12, 14, "品类会员日排期"),
    ("SE05", "节气词·清凉", "内容种草", 1, 4, "节气内容联想词"),
    ("HM09", "应用下载·新客", "内容种草", 1, 4, "新客承接通栏"),
]

# ============================================================
# 三、营销活动申请台账（52份申请）
# ============================================================
# 活动: code, 名称, 类型码, 目标品类, 目标页面, 申请坑位, 起始日偏移, 结束日偏移,
#       预算万元, 申请权重, 状态
APP_DEFS = [
    # ---- 首页申请（16）----
    ("HD-001", "暑期大促·纸尿裤主推", "LD", "纸尿裤", "首页", "HM01", 1, 7, 37.6, 0.95, "已审核通过"),
    ("HD-002", "夏季上新·连体衣", "XS", "棉品服饰", "首页", "HM06", 3, 9, 23.0, 0.85, "已审核通过"),
    ("HD-003", "夏季清仓·床品尾货", "QC", "寝居", "首页", "HM07", 1, 14, 19.5, 0.80, "已审核通过"),
    ("HD-004", "会员日·全场券", "HY", "综合", "首页", "HM08", 8, 14, 14.4, 0.70, "已审核通过"),
    ("HD-005", "内容种草·暑期育儿指南", "NR", "综合", "首页", "HM09", 5, 11, 25.2, 0.60, "已审核通过"),
    ("HD-006", "大促·喂养专题日", "LD", "喂养", "首页", "HM02", 1, 7, 30.2, 0.75, "已审核通过"),
    ("HD-007", "上新·防晒洗护", "XS", "洗护", "首页", "HM03", 4, 10, 21.2, 0.70, "已审核通过"),
    ("HD-008", "清仓·尾货睡袋", "QC", "寝居", "首页", "HM02", 8, 14, 16.4, 0.65, "已审核通过"),
    ("HD-009", "会员·老客专享", "HY", "综合", "首页", "HM10", 1, 7, 26.0, 0.90, "已审核通过"),
    ("HD-010", "大促·满减会场", "LD", "综合", "首页", "HM01", 8, 14, 32.9, 0.90, "已审核通过"),
    ("HD-011", "清仓·开学预热", "QC", "棉品服饰", "首页", "HM04", 2, 8, 15.7, 0.60, "已审核通过"),
    ("HD-012", "内容·专家直播", "NR", "综合", "首页", "HM05", 6, 12, 8.5, 0.55, "已审核通过"),
    ("HD-013", "上新·孕产营养", "XS", "孕产", "首页", "HM06", 8, 14, 22.2, 0.75, "已审核通过"),
    ("HD-014", "大促·品类日", "LD", "奶粉", "首页", "HM03", 11, 14, 28.5, 0.85, "已审核通过"),
    ("HD-015", "会员·积分翻倍", "HY", "综合", "首页", "HM08", 1, 7, 12.3, 0.65, "已审核通过"),
    ("HD-016", "清仓·尾货棉品", "QC", "棉品服饰", "首页", "HM07", 1, 5, 18.1, 0.72, "已审核通过"),
    # ---- 搜索直达申请（11）----
    ("HD-017", "搜索直达·大促主词", "LD", "综合", "搜索直达", "SE01", 1, 14, 38.4, 0.95, "已审核通过"),
    ("HD-018", "搜索直达·清仓词", "QC", "寝居", "搜索直达", "SE02", 1, 10, 19.7, 0.80, "已审核通过"),
    ("HD-019", "搜索热搜·暑期词", "NR", "综合", "搜索直达", "SE03", 3, 9, 16.8, 0.90, "已审核通过"),
    ("HD-020", "搜索置顶·大促会场", "LD", "综合", "搜索直达", "SE04", 1, 14, 36.2, 0.90, "已审核通过"),
    ("HD-021", "搜索联想·长尾词", "NR", "综合", "搜索直达", "SE05", 5, 11, 9.1, 0.60, "已审核通过"),
    ("HD-022", "搜索直达·上新词", "XS", "洗护", "搜索直达", "SE06", 4, 10, 18.7, 0.75, "已审核通过"),
    ("HD-023", "分类搜索·奶粉词", "XS", "奶粉", "搜索直达", "SE07", 2, 8, 11.1, 0.70, "已审核通过"),
    ("HD-024", "搜索底部·内容推荐", "NR", "综合", "搜索直达", "SE08", 10, 14, 20.5, 0.55, "已审核通过"),
    ("HD-025", "搜索直达·会员词", "HY", "综合", "搜索直达", "SE01", 8, 14, 24.7, 0.85, "已审核通过"),
    ("HD-026", "搜索置顶·清仓会场", "QC", "棉品服饰", "搜索直达", "SE04", 6, 12, 20.0, 0.82, "已审核通过"),
    ("HD-027", "搜索热搜·品类词", "XS", "纸尿裤", "搜索直达", "SE03", 10, 14, 15.3, 0.70, "已审核通过"),
    # ---- 分类页申请（10）----
    ("HD-028", "奶粉品类页·大促", "LD", "奶粉", "分类页", "CT01", 1, 7, 17.5, 0.80, "已审核通过"),
    ("HD-029", "纸尿裤品类页·上新", "XS", "纸尿裤", "分类页", "CT02", 4, 10, 16.7, 0.75, "已审核通过"),
    ("HD-030", "喂养品类页·清仓", "QC", "喂养", "分类页", "CT03", 2, 8, 10.1, 0.50, "已审核通过"),
    ("HD-031", "洗护品类页·会员", "HY", "洗护", "分类页", "CT04", 8, 14, 8.8, 0.60, "已审核通过"),
    ("HD-032", "寝居品类页·内容", "NR", "寝居", "分类页", "CT05", 5, 11, 9.7, 0.55, "已审核通过"),
    ("HD-033", "出行用品页·上新", "XS", "出行", "分类页", "CT06", 6, 12, 12.2, 0.65, "已审核通过"),
    ("HD-034", "奶粉品类页·清仓", "QC", "奶粉", "分类页", "CT01", 8, 14, 13.1, 0.70, "已审核通过"),
    ("HD-035", "纸尿裤品类页·大促", "LD", "纸尿裤", "分类页", "CT02", 11, 14, 18.9, 0.85, "已审核通过"),
    ("HD-036", "喂养品类页·上新", "XS", "喂养", "分类页", "CT03", 9, 14, 10.8, 0.70, "已审核通过"),
    ("HD-037", "洗护品类页·大促", "LD", "洗护", "分类页", "CT04", 1, 7, 14.2, 0.78, "已审核通过"),
    # ---- 设计失败申请（15）----
    ("HD-038", "待审·新品预热", "XS", "棉品服饰", "首页", "HM05", 3, 9, 20.3, 0.60, "待审核"),
    ("HD-039", "驳回·清仓专题", "QC", "寝居", "首页", "HM09", 2, 8, 17.4, 0.55, "已驳回"),
    ("HD-040", "暂停·会员活动", "HY", "综合", "搜索直达", "SE05", 4, 10, 15.0, 0.55, "已暂停"),
    ("HD-041", "品类页活动错投首页坑", "XS", "奶粉", "分类页", "HM04", 3, 9, 21.0, 0.60, "已审核通过"),
    ("HD-042", "首页活动错投品类坑", "LD", "纸尿裤", "首页", "CT01", 2, 8, 19.0, 0.70, "已审核通过"),
    ("HD-043", "品类错配·奶粉投尿布坑", "XS", "奶粉", "分类页", "CT02", 5, 11, 23.5, 0.72, "已审核通过"),
    ("HD-044", "品类错配·喂养投寝居坑", "NR", "喂养", "分类页", "CT05", 6, 12, 14.0, 0.55, "已审核通过"),
    ("HD-045", "排期超窗·新客坑", "HY", "综合", "首页", "HM10", 5, 11, 19.4, 0.75, "已审核通过"),
    ("HD-046", "排期超窗·底部坑", "NR", "综合", "搜索直达", "SE08", 8, 13, 13.8, 0.55, "已审核通过"),
    ("HD-047", "权重越界·首屏坑", "LD", "综合", "首页", "HM01", 9, 14, 31.0, 1.20, "已审核通过"),
    ("HD-048", "权重越界·出行坑", "XS", "出行", "分类页", "CT06", 3, 9, 17.6, 0.35, "已审核通过"),
    ("HD-049", "预算超限·大促会场", "LD", "综合", "首页", "HM05", 10, 14, 70.0, 0.70, "已审核通过"),
    ("HD-050", "预算超限·内容推荐", "NR", "综合", "搜索直达", "SE08", 10, 14, 26.5, 0.60, "已审核通过"),
    ("HD-051", "既有占用冲突·品类日", "XS", "奶粉", "首页", "HM03", 1, 6, 25.0, 0.70, "已审核通过"),
    ("HD-052", "既有占用冲突·上新词", "XS", "洗护", "搜索直达", "SE06", 1, 3, 28.0, 0.72, "已审核通过"),
]
assert len(APP_DEFS) == 52


def d_of(off):
    return date(2026, 7, off)


def overlap(a1, a2, b1, b2):
    """闭区间日期重叠：max(start)<=min(end)。"""
    return max(a1, b1) <= min(a2, b2)


# ---- 生成活动对象并推导判定 ----
apps = []
for idx, ad in enumerate(APP_DEFS):
    code, name, tcode, cat, page, slot, s, e, bwan, w, status = ad
    slot_d = SLOT_BY_CODE[slot]
    tname, tcap_ratio, tctr, taov = TYPES[tcode]
    a = dict(
        idx=idx, code=code, name=name, tcode=tcode, tname=tname, cat=cat, page=page,
        slot=slot, slot_d=slot_d, start=d_of(s), end=d_of(e), days=e - s + 1,
        budget=D(str(bwan)) * 10000, budget_wan=D(str(bwan)), weight=D(str(w)), status=status,
        type_cap=D(POOL_YUAN) * tcap_ratio,
        fam_cap=D(POOL_YUAN) * FAMILY_CAP_RATIO[slot_d["page"]],
        approver=["流量运营负责人", "品类运营经理", "增长策略组"][idx % 3],
        approve_date=date(2026, 6, 20) + timedelta(days=idx % 9),
        ticket=f"SP-2026-0701-{idx + 1:03d}",
    )
    assert a["start"] >= WIN_START and a["end"] <= WIN_END, code
    assert D(str(w)) == D(str(w)).quantize(Decimal("0.01"))
    apps.append(a)

budgets = [a["budget"] for a in apps]
assert len(set(budgets)) == len(budgets), "预算金额必须全局唯一（优先级唯一性）"

# ---- 准入判定（与交付物公式同口径，固定顺序取首个失败原因）----
def qualify(a):
    """返回 (qualified, reason)。检查顺序：状态→页面→品类→排期→权重→单活动预算→既有占用。"""
    sd = a["slot_d"]
    if a["status"] != "已审核通过":
        return False, "剔除-活动状态"
    if a["page"] != sd["page"]:
        return False, "剔除-页面不匹配"
    if sd["page"] == "分类页" and a["cat"] != sd["cat"]:
        return False, "剔除-品类不匹配"
    if a["start"] < sd["wstart"] or a["end"] > sd["wend"]:
        return False, "剔除-排期超窗"
    if a["weight"] < sd["wmin"] or a["weight"] > sd["wmax"]:
        return False, "剔除-权重越界"
    if a["budget"] > a["type_cap"]:
        return False, "剔除-预算占比超限"
    for oc in OCC_DEFS:
        if oc[0] == a["slot"] and overlap(a["start"], a["end"], d_of(oc[3]), d_of(oc[4])):
            return False, "剔除-既有排期冲突"
    return True, ""


for a in apps:
    a["qualified"], a["q_reason"] = qualify(a)

qualified = [a for a in apps if a["qualified"]]
assert len(qualified) == 37, len(qualified)

# ---- 互斥仲裁：同坑位存在更高优先级（预算更高，全局唯一）且时间重叠的资质申请 → 冲突剔除 ----
for a in apps:
    a["conflict"] = False
    if not a["qualified"]:
        continue
    for b in qualified:
        if b is a or b["slot"] != a["slot"]:
            continue
        if b["budget"] > a["budget"] and overlap(a["start"], a["end"], b["start"], b["end"]):
            a["conflict"] = True
            break

# ---- 页面族预算占比：族内资质申请按预算降序序贯锁定，累计>族上限 → 剔除 ----
for a in apps:
    a["budget_fail"] = False
    if not a["qualified"]:
        continue
    fam = a["slot_d"]["page"]
    prefix = sum(b["budget"] for b in qualified
                 if b["slot_d"]["page"] == fam and b["budget"] >= a["budget"])
    a["budget_prefix"] = prefix
    if prefix > a["fam_cap"]:
        a["budget_fail"] = True

# ---- 最终判定与剔除原因（冲突归因先于预算占比）----
for a in apps:
    if not a["qualified"]:
        a["final"] = "剔除"
        a["reason"] = a["q_reason"]
    elif a["conflict"]:
        a["final"] = "剔除"
        a["reason"] = "剔除-同坑位同时段冲突"
    elif a["budget_fail"]:
        a["final"] = "剔除"
        a["reason"] = "剔除-页面预算占比超限"
    else:
        a["final"] = "配置"
        a["reason"] = ""
    a["conf_w"] = a["weight"] if a["final"] == "配置" else Decimal("0")
    a["eff_exp"] = (D(a["slot_d"]["uv"]) * a["conf_w"] * a["days"]).quantize(Decimal("1"), rounding=ROUND_HALF_UP) if a["final"] == "配置" else Decimal("0")
    a["est_click"] = (a["eff_exp"] * a["slot_d"]["ctr"] * TYPES[a["tcode"]][2]).quantize(Decimal("1"), rounding=ROUND_HALF_UP) if a["final"] == "配置" else Decimal("0")
    a["est_gmv"] = (a["est_click"] * a["slot_d"]["cvr"] * TYPES[a["tcode"]][3]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if a["final"] == "配置" else Decimal("0")

configured = [a for a in apps if a["final"] == "配置"]
excluded = [a for a in apps if a["final"] == "剔除"]
assert len(configured) == 22, len(configured)
assert len(excluded) == 30, len(excluded)

# ---- 汇总统计 ----
fam_of = lambda a: a["slot_d"]["page"]
fam_cfg = Counter(fam_of(a) for a in configured)
fam_qual = Counter(fam_of(a) for a in qualified)
fam_lock_budget = {}
fam_lock_cnt = {}
for fam in FAMILY_CAP_RATIO:
    qs = [b for b in qualified if fam_of(b) == fam]
    fam_lock_budget[fam] = q2(sum(b["budget"] for b in qs if not b["budget_fail"]))
    fam_lock_cnt[fam] = sum(1 for b in qs if not b["budget_fail"])
fam_cfg_budget = {fam: q2(sum(a["budget"] for a in configured if fam_of(a) == fam)) for fam in FAMILY_CAP_RATIO}
reason_cnt = Counter(a["reason"] for a in excluded if a["reason"])
assert sum(reason_cnt.values()) == 30
assert reason_cnt["剔除-活动状态"] == 3
assert reason_cnt["剔除-页面不匹配"] == 2
assert reason_cnt["剔除-品类不匹配"] == 2
assert reason_cnt["剔除-排期超窗"] == 2
assert reason_cnt["剔除-权重越界"] == 2
assert reason_cnt["剔除-预算占比超限"] == 2
assert reason_cnt["剔除-既有排期冲突"] == 2
assert reason_cnt["剔除-同坑位同时段冲突"] == 4
assert reason_cnt["剔除-页面预算占比超限"] == 11

# 同坑位配置活动两两不重叠校验
slot_cfg = defaultdict(list)
for a in configured:
    slot_cfg[a["slot"]].append(a)
for sc, lst in slot_cfg.items():
    for i in range(len(lst)):
        for j in range(i + 1, len(lst)):
            assert not overlap(lst[i]["start"], lst[i]["end"], lst[j]["start"], lst[j]["end"]), (sc, lst[i]["code"], lst[j]["code"])
# 每坑位配置天数合计 ≤ 可用天数
for sc, lst in slot_cfg.items():
    sd = SLOT_BY_CODE[sc]
    assert sum(x["days"] for x in lst) <= sd["wdays"], sc
# 族锁定预算 ≤ 族上限；配置预算 ≤ 锁定预算
for fam, cap in ((f, D(POOL_YUAN) * FAMILY_CAP_RATIO[f]) for f in FAMILY_CAP_RATIO):
    assert fam_lock_budget[fam] <= cap, (fam, fam_lock_budget[fam], cap)
    assert fam_cfg_budget[fam] <= fam_lock_budget[fam]
# 冲突对手唯一性：每个冲突剔除者恰有1个更高优先级重叠对手
conflict_losers = [a for a in excluded if a["reason"] == "剔除-同坑位同时段冲突"]
assert len(conflict_losers) == 4
for a in conflict_losers:
    blockers = [b for b in qualified if b["slot"] == a["slot"] and b["budget"] > a["budget"]
                and overlap(a["start"], a["end"], b["start"], b["end"])]
    assert len(blockers) >= 1
    a["blocker"] = max(blockers, key=lambda b: b["budget"])

# 流量汇总
tot = dict(
    apps=len(apps), qualified=len(qualified), configured=len(configured), excluded=len(excluded),
    eff_exp=sum(a["eff_exp"] for a in configured),
    clicks=sum(a["est_click"] for a in configured),
    gmv=sum(a["est_gmv"] for a in configured),
    cfg_budget=sum(a["budget"] for a in configured),
    all_budget=sum(a["budget"] for a in apps),
    exc_budget=sum(a["budget"] for a in excluded),
    cfg_days=sum(a["days"] for a in configured),
)
assert q2(tot["cfg_budget"] + tot["exc_budget"]) == q2(tot["all_budget"])
assert tot["eff_exp"] > 0 and tot["clicks"] > 0 and tot["gmv"] > 0
print("gen ok:", tot["apps"], "apps,", tot["qualified"], "qualified,", tot["configured"], "configured")
print("families cfg:", dict(fam_cfg), "locked:", {k: float(v) for k, v in fam_lock_budget.items()})
print("reasons:", dict(reason_cnt))
print("traffic: exp", tot["eff_exp"], "clicks", tot["clicks"], "gmv", tot["gmv"])

# ============================================================
# 四、附件01 站内资源位台账与排期总览
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资源位台账"
slot_rows = []
for sd in SLOT_DEFS:
    d = SLOT_BY_CODE[sd[0]]
    slot_rows.append([d["code"], d["page"], d["name"], d["level"], d["cat"] or "—",
                      d["uv"], d["ctr"], d["cvr"], d["wmin"], d["wmax"],
                      d["wstart"], d["wend"], d["wdays"], "同坑位同时段互斥（容量=1）"])
write_table(ws, 1,
            ["坑位编码", "所属页面", "坑位名称", "层级", "目标品类", "日均基准UV", "基准CTR",
             "基准CVR", "权重下限", "权重上限", "可用开始", "可用结束", "可用天数", "互斥规则"],
            slot_rows,
            fmts={6: INT_FMT, 7: PCT2_FMT, 8: PCT2_FMT, 9: WEIGHT_FMT, 10: WEIGHT_FMT,
                  11: DATE_FMT, 12: DATE_FMT, 13: INT_FMT},
            widths=[10, 10, 20, 8, 10, 13, 10, 10, 10, 10, 12, 12, 10, 26],
            title=f"{ENTITY} · 附件01 {BATCH} 站内资源位台账（24个坑位）",
            notes=["口径：日均基准UV/CTR/CVR为近30天同坑位均值；权重区间为该坑位允许的分配权重闭区间；"
                   "可用窗口为坑位本档期可排期区间；同一坑位同一时段仅允许1个活动（互斥容量=1），不同时段可顺延排期。"])
ws2 = wb.create_sheet("批次节点")
node_rows = [
    ["立项审批", date(2026, 6, 10), "增长策略组", "暑期档站内资源配置立项获批"],
    ["规则冻结", PLAN_FREEZE, "流量运营组", "配置规则R1-R8与判定口径冻结"],
    ["申请截止", APPLY_DEADLINE, "品类运营组", "52份活动申请全部提交并完成资质审核"],
    ["仲裁配置", ARBITRATE_DATE, "流量运营组", "互斥仲裁+预算占比校验+流量预估，形成配置方案"],
    ["上线日", GO_LIVE, "技术中台", "配置方案全量上线"],
    ["档期复盘", REVIEW_DATE, "流量运营组", "档期流量与GMV达成复盘"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[14, 12, 16, 60],
            title=f"{ENTITY} · 附件01 {BATCH} 配置批次节点")
ws3 = wb.create_sheet("页面族概览")
fam_rows = []
for fam in ["首页", "搜索直达", "分类页"]:
    slots = [d for d in SLOT_BY_CODE.values() if d["page"] == fam]
    fam_rows.append([fam, len(slots), sum(d["uv"] for d in slots),
                     FAMILY_CAP_RATIO[fam], D(POOL_YUAN) * FAMILY_CAP_RATIO[fam],
                     "、".join(sorted(d["code"] for d in slots))])
write_table(ws3, 1, ["页面族", "坑位数", "日均基准UV合计", "预算上限占比", "预算上限金额元", "坑位清单"],
            fam_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT},
            widths=[12, 10, 18, 12, 16, 60],
            title=f"{ENTITY} · 附件01 页面族与预算池概览（预算池{POOL_YUAN}元）",
            notes=["口径：预算上限占比合计100%，三个页面族上限之和=站内资源总预算池；"
                   "族预算按资质通过申请的优先级序贯锁定，互斥失败不释放已锁定额度。"],
            bold_last=True)
ws4 = wb.create_sheet("字段口径")
fd_rows = [
    ["日均基准UV", "近30天该坑位日均曝光机会数（UV），不含本档期活动加成"],
    ["基准CTR", "近30天该坑位基准点击率（点击/曝光）"],
    ["基准CVR", "近30天该坑位基准成交转化率（成交/点击）"],
    ["分配权重", "活动在坑位内获得的曝光权重系数∈[权重下限,权重上限]，有效曝光=日均UV×权重×配置天数"],
    ["可用窗口", "坑位本档期允许排期的日期闭区间；活动起止必须完整落在窗口内"],
    ["互斥容量", "同一坑位同一日期至多1个配置活动；不重叠的活动可顺延排期"],
    ["页面族", "首页/搜索直达/分类页三族，分别对应首页坑位、搜索直达、分类页资源"],
]
write_table(ws4, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件01 字段口径")
wb.save(os.path.join(ATT, "附件01_站内资源位台账与排期总览.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 站内流量资源配置规则与判定口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "配置规则"
rule_rows = [
    ["R1", "活动状态", "仅「已审核通过」状态申请可进入配置；待审核/已驳回/已暂停一律剔除", "剔除-活动状态"],
    ["R2", "页面匹配", "活动目标页面必须=申请坑位所属页面（首页/搜索直达/分类页）；分类页坑位另需活动目标品类=坑位目标品类", "剔除-页面不匹配/剔除-品类不匹配"],
    ["R3", "排期匹配", "活动起止日期必须完整落在坑位可用窗口内（闭区间，恰等于窗口边界算通过）", "剔除-排期超窗"],
    ["R4", "权重区间", "申请权重∈[坑位权重下限,坑位权重上限]闭区间；恰等于边界算通过", "剔除-权重越界"],
    ["R5", "单活动预算占比", "活动预算≤预算池×该活动类型预算占比上限；恰等于上限算通过", "剔除-预算占比超限"],
    ["R6", "既有排期占用", "申请排期与附件05既有占用记录时间重叠（闭区间）即剔除", "剔除-既有排期冲突"],
    ["R7", "同坑位互斥仲裁", "同一坑位内，资质通过申请按优先级（预算金额降序→申请权重降序→活动编码升序）仲裁：存在优先级更高且时间重叠的资质申请即判冲突剔除；一次仲裁定案，不做二次复活", "剔除-同坑位同时段冲突"],
    ["R8", "页面族预算占比", "同一页面族内资质通过申请按优先级序贯锁定预算额度，累计锁定预算≤族预算上限；恰等于上限算通过；互斥失败不释放已锁定额度", "剔除-页面预算占比超限"],
]
write_table(ws, 1, ["规则编号", "规则维度", "判定口径", "剔除原因文本"], rule_rows,
            widths=[10, 16, 100, 30],
            title=f"{ENTITY} · 附件02 站内流量资源配置规则（R1-R8）",
            notes=["口径：R1-R6为准入规则（合取，按固定顺序取首个失败原因）；R7-R8为仲裁规则；"
                   "本批次预算金额全局唯一，优先级实际按预算金额降序判定，权重/编码为兜底键。"])
ws2 = wb.create_sheet("判定口径")
crit_rows = [
    ["恰压线口径", "排期=坑位窗口边界、权重=区间边界、预算=类型上限/族上限、占用相邻不重叠，均按通过/不冲突处理（闭区间）"],
    ["优先级定义", "优先级=预算金额降序→申请权重降序→活动编码升序；本批次预算全局唯一，实际仅按预算金额判定"],
    ["仲裁顺序", "先执行R1-R6准入，再执行R7互斥仲裁，最后执行R8预算占比校验；剔除原因归因顺序：准入原因>互斥冲突>预算占比超限"],
    ["互斥语义", "同坑位同时段互斥=同一日期至多1个配置活动；首尾相接（前一活动结束日+1=后一活动开始日）不算重叠"],
    ["预算锁定", "R8按资质通过申请的优先级序贯锁定额度；互斥仲裁失败的申请不释放已锁定预算（保守口径，避免预算超支）"],
    ["流量预估", "有效曝光=坑位日均UV×配置权重×配置天数；预估点击=有效曝光×基准CTR×类型CTR系数；预估GMV=预估点击×基准CVR×类型客单价基准"],
    ["比例精度", "占比/覆盖率保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位；点击/曝光量四舍五入取整"],
    ["闭合口径", "申请总数=配置数+剔除数；各页面族配置数合计=配置总数；配置预算+剔除预算=申请预算总额，勾稽差=0"],
]
write_table(ws2, 1, ["判定主题", "口径说明"], crit_rows, widths=[18, 120],
            title=f"{ENTITY} · 附件02 配置判定口径")
ws3 = wb.create_sheet("预算约束表")
type_rows = []
for code, (tname, capr, coef, aov) in TYPES.items():
    type_rows.append([tname, capr, D(POOL_YUAN) * capr, coef, aov,
                      "大促/上新/清仓/会员日/内容种草五类活动"])
write_table(ws3, 1, ["活动类型", "预算占比上限", "单活动预算上限元", "类型CTR系数", "类型客单价基准元", "说明"],
            type_rows,
            fmts={2: PCT6_FMT, 3: NUM2_FMT, 4: "0.00", 5: NUM2_FMT},
            widths=[12, 14, 18, 12, 16, 40],
            title=f"{ENTITY} · 附件02 活动类型预算与流量系数表（预算池{POOL_YUAN}元）",
            notes=["口径：单活动预算上限=预算池×类型占比上限；类型CTR系数与客单价用于流量预估；"
                   "类型占比上限合计38%，余量留给未申请类型与机动预算。"])
fam_rows = []
for fam in ["首页", "搜索直达", "分类页"]:
    fam_rows.append([fam, FAMILY_CAP_RATIO[fam], D(POOL_YUAN) * FAMILY_CAP_RATIO[fam],
                     "页面族预算硬约束，序贯锁定校验"])
write_table(ws3, 12, ["页面族", "预算上限占比", "族预算上限元", "约束说明"], fam_rows,
            fmts={2: PCT6_FMT, 3: NUM2_FMT}, widths=[12, 14, 18, 40],
            title=f"{ENTITY} · 附件02 页面族预算占比约束（合计=预算池100%）")
wb.save(os.path.join(ATT, "附件02_站内流量资源配置规则与判定口径.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 暑期档营销活动申请台账（52行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动申请明细"
rows = []
for a in apps:
    sd = a["slot_d"]
    rows.append([a["code"], a["name"], a["tname"], a["cat"], a["page"], a["slot"], sd["name"],
                 a["start"], a["end"], a["days"], a["budget"], a["weight"], a["status"],
                 a["ticket"], a["approver"], a["approve_date"],
                 f"申请坑位{sd['code']}({sd['name']})，档期{BATCH}"])
write_table(ws, 1,
            ["活动编码", "活动名称", "活动类型", "目标品类", "目标页面", "申请坑位编码", "申请坑位名称",
             "活动开始日", "活动结束日", "申请天数", "预算金额元", "申请权重", "活动状态",
             "审批单号", "审批人", "审批日期", "备注"],
            rows,
            fmts={8: DATE_FMT, 9: DATE_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: WEIGHT_FMT, 16: DATE_FMT},
            widths=[10, 22, 10, 10, 10, 12, 18, 12, 12, 10, 14, 10, 10, 16, 14, 12, 40],
            title=f"{ENTITY} · 附件03 {BATCH} 营销活动申请台账（{len(apps)}份申请）",
            notes=["口径：本表为申请输入事实，不含配置结论；预算金额单位元；"
                   "审批状态=已审核通过方可进入配置仲裁；目标页面与申请坑位页面的匹配由配置规则判定。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["目标页面", "活动申请投放的页面族：首页/搜索直达/分类页，须与申请坑位所属页面一致"],
    ["目标品类", "活动关联商品品类；分类页坑位仅承接同品类活动"],
    ["申请权重", "活动申请的坑位曝光权重，须落在坑位权重区间内"],
    ["活动状态", "已审核通过/待审核/已驳回/已暂停；非通过状态不进入仲裁"],
    ["预算金额", "活动申请的站内资源预算（元），参与单活动占比、互斥优先级与族预算锁定"],
    ["审批单号", "流量运营组审批系统单号，可回查审批链"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_暑期档营销活动申请台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 活动类型基准与流量系数
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动类型基准"
type_rows = []
for code, (tname, capr, coef, aov) in TYPES.items():
    type_rows.append([tname, capr, D(POOL_YUAN) * capr, coef, aov,
                      {"LD": "大促节点活动，流量弹性最高",
                       "XS": "新品首发活动，客单价基准较高",
                       "QC": "清仓活动，折扣敏感、转化系数折减",
                       "HY": "会员日活动，限会员人群",
                       "NR": "内容种草活动，以种草为主、直接转化较弱"}[code]])
write_table(ws, 1, ["活动类型", "预算占比上限", "单活动预算上限元", "类型CTR系数", "类型客单价基准元", "类型说明"],
            type_rows,
            fmts={2: PCT6_FMT, 3: NUM2_FMT, 4: "0.00", 5: NUM2_FMT},
            widths=[12, 14, 18, 12, 16, 44],
            title=f"{ENTITY} · 附件04 活动类型流量基准（{BATCH}）",
            notes=["口径：类型CTR系数与客单价为近3个档期同类型活动均值；"
                   "流量预估=坑位基准×配置权重×类型系数，不向上取整以外的额外加成。"])
ws2 = wb.create_sheet("页面族预算约束")
fam_rows = []
for fam in ["首页", "搜索直达", "分类页"]:
    hist = {"首页": "上档期消耗约52%预算池", "搜索直达": "上档期消耗约31%预算池",
            "分类页": "上档期消耗约24%预算池"}[fam]
    fam_rows.append([fam, FAMILY_CAP_RATIO[fam], D(POOL_YUAN) * FAMILY_CAP_RATIO[fam], hist,
                     "族预算上限为硬约束，序贯锁定校验"])
write_table(ws2, 1, ["页面族", "预算上限占比", "族预算上限元", "历史档期消耗参考", "约束说明"],
            fam_rows,
            fmts={2: PCT6_FMT, 3: NUM2_FMT}, widths=[12, 14, 18, 30, 40],
            title=f"{ENTITY} · 附件04 页面族预算占比约束（预算池{POOL_YUAN}元）",
            notes=["口径：三个页面族上限占比合计100%；历史消耗仅作参考，不参与本次判定。"])
ws3 = wb.create_sheet("坑位层级定义")
lv_rows = [
    ["S", "首屏/置顶核心坑位，日均UV与基准CTR最高，权重区间上限1.00", "HM01、HM10、SE01、SE04"],
    ["A", "焦点/楼层/直达主力坑位，承接主推与品类活动", "HM02、HM03、HM06、HM07、SE02、SE03、SE06、CT01、CT02"],
    ["B", "金刚区/联想/底部/品类页坑位，承接长尾与内容活动", "HM04、HM05、HM08、HM09、SE05、SE07、SE08、CT03、CT04、CT05、CT06"],
]
write_table(ws3, 1, ["层级", "定义", "坑位清单"], lv_rows, widths=[8, 80, 70],
            title=f"{ENTITY} · 附件04 坑位层级定义",
            notes=["口径：层级仅用于流量预估参考与坑位组合设计，不改变互斥与预算约束。"])
wb.save(os.path.join(ATT, "附件04_活动类型基准与流量系数.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 既有排期占用与预算历史台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "既有排期占用"
occ_rows = []
for i, oc in enumerate(OCC_DEFS):
    slot, name, tname, s, e, reason = oc
    occ_rows.append([f"OC-{i + 1:02d}", slot, SLOT_BY_CODE[slot]["name"], name,
                     TYPES[{"大促": "LD", "上新": "XS", "清仓": "QC", "会员日": "HY", "内容种草": "NR"}[tname]][0],
                     d_of(s), d_of(e), e - s + 1, reason, "上档期/品类日排期系统导出"])
write_table(ws, 1,
            ["占用编号", "坑位编码", "坑位名称", "占用活动名称", "占用类型", "占用开始", "占用结束",
             "占用天数", "占用原因", "证据来源"],
            occ_rows,
            fmts={6: DATE_FMT, 7: DATE_FMT, 8: INT_FMT},
            widths=[10, 10, 20, 20, 10, 12, 12, 10, 40, 30],
            title=f"{ENTITY} · 附件05 既有排期占用台账（{len(OCC_DEFS)}条）",
            notes=["口径：既有占用为上档期/品类日未撤除的排期占用；本档期申请与占用时间重叠（闭区间）即判剔除；"
                   "占用记录不释放、不协商，配置方案必须绕开。"])
ws2 = wb.create_sheet("预算历史参考")
hist_rows = [
    ["首页", "上档期配置预算约291万元", "本档期上限257.6万元", "参考"],
    ["搜索直达", "上档期配置预算约173万元", "本档期上限179.2万元", "参考"],
    ["分类页", "上档期配置预算约115万元", "本档期上限123.2万元", "参考"],
    ["站内合计", "上档期配置预算约579万元", "本档期预算池560万元", "参考"],
]
write_table(ws2, 1, ["页面族", "上档期配置预算", "本档期上限", "性质"], hist_rows,
            widths=[12, 24, 18, 10],
            title=f"{ENTITY} · 附件05 页面族预算历史参考",
            notes=["口径：历史数据仅作预算约束校准参考，不参与本次配置判定。"])
ws3 = wb.create_sheet("审批与合规说明")
ap_rows = [
    ["审批链", "活动申请→品类运营初审→流量运营复审→增长策略组终审，状态=已审核通过方可进入仲裁"],
    ["资质红线", "待审核/已驳回/已暂停活动不得配置；页面/品类/排期/权重/预算任一不满足即剔除"],
    ["互斥公示", "同坑位冲突以优先级仲裁结果为准并在配置方案中公示，让位方可在下个排期窗口重新申请"],
    ["预算纪律", "族预算上限为硬约束；锁定额度不因互斥失败释放，避免档期中预算超支"],
]
write_table(ws3, 1, ["主题", "说明"], ap_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 审批与合规说明")
wb.save(os.path.join(ATT, "附件05_既有排期占用与预算历史台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：站内资源位配置方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "配置结论总览"
ws_det = wb.create_sheet("活动申请判定明细")
ws_slot = wb.create_sheet("坑位资源分配核验")
ws_fam = wb.create_sheet("页面族预算占比核验")
ws_con = wb.create_sheet("排期互斥与冲突核验")
ws_tra = wb.create_sheet("流量预估汇总")
ws_occ = wb.create_sheet("既有排期占用台账")
ws_rep = wb.create_sheet("配置报告与后续动作")

DET = "'活动申请判定明细'"
OCC = "'既有排期占用台账'"
D_FIRST, D_LAST = 4, 4 + len(apps) - 1          # 4..55
SLOT_FIRST, SLOT_LAST = 4, 4 + len(SLOT_DEFS) - 1   # 4..27
FAM_FIRST, FAM_LAST = 4, 6                      # 3族+合计
OCC_FIRST, OCC_LAST = 4, 4 + len(OCC_DEFS) - 1  # 4..10
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 活动申请判定明细 ----
det_head = ["活动编码", "活动名称", "活动类型", "目标品类", "目标页面", "申请坑位编码", "申请坑位名称",
            "坑位页面", "坑位目标品类", "活动开始日", "活动结束日", "配置天数", "预算金额", "申请权重",
            "活动状态", "日均基准UV", "基准CTR", "基准CVR", "权重下限", "权重上限", "坑位可用开始",
            "坑位可用结束", "类型预算上限", "页面族预算上限", "准入判定", "准入剔除原因",
            "互斥仲裁判定", "预算占比判定", "最终判定", "最终剔除原因", "配置权重", "有效曝光",
            "预估点击", "预估GMV", "类型CTR系数", "类型客单价", "优先级分", "证据位置"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH} 站内资源位配置·活动申请判定明细（{len(apps)}份申请）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, a in enumerate(apps, D_FIRST):
    sd = a["slot_d"]
    tname, tcap_ratio, tctr, taov = TYPES[a["tcode"]]
    vals = [
        a["code"], a["name"], a["tname"], a["cat"], a["page"], a["slot"], sd["name"],
        sd["page"], sd["cat"] or "—",
        a["start"], a["end"],
        (f"=K{i}-J{i}+1", a["days"]),
        a["budget"], a["weight"], a["status"],
        sd["uv"], sd["ctr"], sd["cvr"], sd["wmin"], sd["wmax"], sd["wstart"], sd["wend"],
        a["type_cap"], a["fam_cap"],
        # Y 准入判定
        (f'=IF(O{i}<>"已审核通过","剔除",IF(OR(E{i}<>H{i},AND(H{i}="分类页",D{i}<>I{i})),"剔除",'
         f'IF(OR(J{i}<U{i},K{i}>V{i}),"剔除",IF(OR(N{i}<S{i},N{i}>T{i}),"剔除",'
         f'IF(M{i}>W{i},"剔除",IF(COUNTIFS({OCC}!$B${OCC_FIRST}:$B${OCC_LAST},F{i},'
         f'{OCC}!$E${OCC_FIRST}:$E${OCC_LAST},"<="&K{i},{OCC}!$F${OCC_FIRST}:$F${OCC_LAST},">="&J{i})>0,"剔除","通过"))))))',
         "通过" if a["qualified"] else "剔除"),
        # Z 准入剔除原因
        (f'=IF(Y{i}="通过","",IF(O{i}<>"已审核通过","剔除-活动状态",'
         f'IF(E{i}<>H{i},"剔除-页面不匹配",'
         f'IF(AND(H{i}="分类页",D{i}<>I{i}),"剔除-品类不匹配",'
         f'IF(OR(J{i}<U{i},K{i}>V{i}),"剔除-排期超窗",'
         f'IF(OR(N{i}<S{i},N{i}>T{i}),"剔除-权重越界",'
         f'IF(M{i}>W{i},"剔除-预算占比超限","剔除-既有排期冲突")))))))',
         "" if a["qualified"] else a["q_reason"]),
        # AA 互斥仲裁判定
        (f'=IF(Y{i}<>"通过","",IF(COUNTIFS({R("F")},F{i},{R("Y")},"通过",{R("M")},">"&M{i},'
         f'{R("J")},"<="&K{i},{R("K")},">="&J{i})>0,"剔除","通过"))',
         "" if not a["qualified"] else ("剔除" if a["conflict"] else "通过")),
        # AB 预算占比判定
        (f'=IF(Y{i}<>"通过","",IF(SUMIFS({R("M")},{R("H")},H{i},{R("Y")},"通过",{R("M")},">="&M{i})>X{i},"剔除","通过"))',
         "" if not a["qualified"] else ("剔除" if a["budget_fail"] else "通过")),
        # AC 最终判定
        (f'=IF(Y{i}<>"通过","剔除",IF(OR(AA{i}="剔除",AB{i}="剔除"),"剔除","配置"))', a["final"]),
        # AD 最终剔除原因
        (f'=IF(AC{i}="配置","",IF(Z{i}<>"",Z{i},IF(AA{i}="剔除","剔除-同坑位同时段冲突","剔除-页面预算占比超限")))',
         a["reason"]),
        # AE 配置权重
        (f'=IF(AC{i}="配置",N{i},"")', a["conf_w"]),
        # AF 有效曝光
        (f'=IF(AC{i}="配置",ROUND(P{i}*AE{i}*L{i},0),"")', a["eff_exp"] if a["final"] == "配置" else ""),
        # AG 预估点击
        (f'=IF(AC{i}="配置",ROUND(AF{i}*Q{i}*AI{i},0),"")', a["est_click"] if a["final"] == "配置" else ""),
        # AH 预估GMV
        (f'=IF(AC{i}="配置",ROUND(AG{i}*R{i}*AJ{i},2),"")', a["est_gmv"] if a["final"] == "配置" else ""),
        tctr, taov,
        (f"=M{i}", a["budget"]),
        f"附件03/R{a['idx'] + 2}",
    ]
    fmts = {10: DATE_FMT, 11: DATE_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: WEIGHT_FMT,
            16: INT_FMT, 17: PCT2_FMT, 18: PCT2_FMT, 19: WEIGHT_FMT, 20: WEIGHT_FMT,
            21: DATE_FMT, 22: DATE_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 31: WEIGHT_FMT,
            32: INT_FMT, 33: INT_FMT, 34: NUM2_FMT, 35: "0.00", 36: NUM2_FMT, 37: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 20, 10, 9, 9, 11, 17, 9, 10, 11, 11, 9, 12, 9, 9, 11, 9, 9,
                   9, 9, 11, 11, 12, 14, 9, 22, 11, 14, 9, 20, 9, 12, 11, 12, 10, 11, 11, 15])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet7 既有排期占用台账（供明细公式引用，置于明细之后但公式可前向引用）----
occ_head = ["占用编号", "坑位编码", "占用活动名称", "占用类型", "占用开始", "占用结束", "占用天数", "波及申请数"]
for ccol, h in enumerate(occ_head, 1):
    put(ws_occ, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_occ.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH} 既有排期占用台账（{len(OCC_DEFS)}条，配置须绕开）").font = TITLE_FONT
ws_occ.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(occ_head))
tname_of = {"大促": "LD", "上新": "XS", "清仓": "QC", "会员日": "HY", "内容种草": "NR"}
for i, oc in enumerate(OCC_DEFS, OCC_FIRST):
    slot, name, tname, s, e, reason = oc
    vals = [
        f"OC-{i - OCC_FIRST + 1:02d}", slot, name, tname, d_of(s), d_of(e),
        (f"=F{i}-E{i}+1", e - s + 1),
        (f'=COUNTIFS({R("F")},B{i},{R("J")},"<="&F{i},{R("K")},">="&E{i})',
         sum(1 for a in apps if a["slot"] == slot and overlap(a["start"], a["end"], d_of(s), d_of(e)))),
    ]
    fmts = {5: DATE_FMT, 6: DATE_FMT, 7: INT_FMT, 8: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_occ, i, col, val, fmt=fmts.get(col))
autowidth(ws_occ, [10, 10, 20, 10, 12, 12, 10, 12])
wrap_all(ws_occ)
print("occ sheet done")

# ---- Sheet3 坑位资源分配核验 ----
slot_head = ["坑位编码", "坑位名称", "所属页面", "层级", "日均基准UV", "可用开始", "可用结束",
             "可用天数", "配置活动数", "配置天数合计", "排期覆盖率", "覆盖判定",
             "预估曝光合计", "预估点击合计", "预估GMV合计", "互斥冲突损失数"]
for ccol, h in enumerate(slot_head, 1):
    put(ws_slot, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_slot.cell(row=1, column=1,
             value=f"{ENTITY} · {BATCH} 坑位资源分配与排期覆盖核验（24个坑位）").font = TITLE_FONT
ws_slot.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(slot_head))
slot_stats = {}
for ri, sd in enumerate(SLOT_DEFS, SLOT_FIRST):
    d = SLOT_BY_CODE[sd[0]]
    cfg = [a for a in configured if a["slot"] == d["code"]]
    days_sum = sum(a["days"] for a in cfg)
    cov = pct6_ratio(days_sum, d["wdays"])
    verdict = "饱和" if days_sum / d["wdays"] >= 0.9 else ("正常" if days_sum / d["wdays"] >= 0.6 else "低利用")
    slot_stats[d["code"]] = dict(cfg_cnt=len(cfg), days=days_sum, cov=cov, verdict=verdict,
                                exp=sum(a["eff_exp"] for a in cfg),
                                clicks=sum(a["est_click"] for a in cfg),
                                gmv=sum(a["est_gmv"] for a in cfg),
                                conf_loss=sum(1 for a in apps if a["slot"] == d["code"] and a["reason"] == "剔除-同坑位同时段冲突"))
    vals = [
        d["code"], d["name"], d["page"], d["level"], d["uv"], d["wstart"], d["wend"],
        (f"=G{ri}-F{ri}+1", d["wdays"]),
        (f'=COUNTIFS({R("F")},A{ri},{R("AC")},"配置")', len(cfg)),
        (f'=SUMIFS({R("L")},{R("F")},A{ri},{R("AC")},"配置")', days_sum),
        (f"=IF(H{ri}>0,ROUND(J{ri}/H{ri},6),0)", cov),
        (f'=IF(K{ri}>=0.9,"饱和",IF(K{ri}>=0.6,"正常","低利用"))', verdict),
        (f'=SUMIFS({R("AF")},{R("F")},A{ri},{R("AC")},"配置")', sum(a["eff_exp"] for a in cfg)),
        (f'=SUMIFS({R("AG")},{R("F")},A{ri},{R("AC")},"配置")', sum(a["est_click"] for a in cfg)),
        (f'=SUMIFS({R("AH")},{R("F")},A{ri},{R("AC")},"配置")', sum(a["est_gmv"] for a in cfg)),
        (f'=COUNTIFS({R("F")},A{ri},{R("AD")},"剔除-同坑位同时段冲突")', slot_stats[d["code"]]["conf_loss"]),
    ]
    fmts = {5: INT_FMT, 6: DATE_FMT, 7: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
            11: PCT6_FMT, 13: INT_FMT, 14: INT_FMT, 15: NUM2_FMT, 16: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_slot, ri, col, val, fmt=fmts.get(col))
str_ = SLOT_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(H{SLOT_FIRST}:H{SLOT_LAST})", sum(d["wdays"] for d in SLOT_BY_CODE.values()), INT_FMT),
        (f"=SUM(I{SLOT_FIRST}:I{SLOT_LAST})", len(configured), INT_FMT),
        (f"=SUM(J{SLOT_FIRST}:J{SLOT_LAST})", tot["cfg_days"], INT_FMT),
        (f"=J{str_}/H{str_}", pct6_ratio(tot["cfg_days"], sum(d["wdays"] for d in SLOT_BY_CODE.values())), PCT6_FMT),
        (f'=COUNTIF(L{SLOT_FIRST}:L{SLOT_LAST},"饱和")', sum(1 for v in slot_stats.values() if v["verdict"] == "饱和"), INT_FMT),
        (f"=SUM(M{SLOT_FIRST}:M{SLOT_LAST})", tot["eff_exp"], INT_FMT),
        (f"=SUM(N{SLOT_FIRST}:N{SLOT_LAST})", tot["clicks"], INT_FMT),
        (f"=SUM(O{SLOT_FIRST}:O{SLOT_LAST})", tot["gmv"], NUM2_FMT),
        (f"=SUM(P{SLOT_FIRST}:P{SLOT_LAST})", len(conflict_losers), INT_FMT),
], 1):
    if f:
        put(ws_slot, str_, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_slot, str_, col, "", bold=True)
put(ws_slot, str_, 2, "合计", bold=True)
autowidth(ws_slot, [10, 18, 10, 8, 12, 12, 12, 10, 12, 12, 11, 10, 14, 13, 14, 14])
wrap_all(ws_slot)
print("slot sheet done")

# ---- Sheet4 页面族预算占比核验 ----
fam_head = ["页面族", "预算池总额元", "族预算上限占比", "族预算上限元", "资质通过申请数",
            "资质通过预算合计元", "预算锁定数", "锁定预算合计元", "锁定占比", "实际配置数",
            "实际配置预算元", "配置预算占池比", "判定"]
for ccol, h in enumerate(fam_head, 1):
    put(ws_fam, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_fam.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH} 页面族预算占比核验（预算池{POOL_YUAN}元）").font = TITLE_FONT
ws_fam.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fam_head))
fam_rows_calc = []
for ri, fam in enumerate(["首页", "搜索直达", "分类页"], FAM_FIRST):
    cap = D(POOL_YUAN) * FAMILY_CAP_RATIO[fam]
    q_f = [a for a in qualified if fam_of(a) == fam]
    lock = [a for a in q_f if not a["budget_fail"]]
    cfg_f = [a for a in configured if fam_of(a) == fam]
    q_budget = q2(sum(a["budget"] for a in q_f))
    lock_budget = q2(sum(a["budget"] for a in lock))
    cfg_budget = q2(sum(a["budget"] for a in cfg_f))
    lock_ratio = pct6_ratio(lock_budget, cap)
    verdict = "达标" if lock_budget <= cap else "超限"
    fam_rows_calc.append(dict(fam=fam, cap=cap, q_cnt=len(q_f), q_budget=q_budget,
                              lock_cnt=len(lock), lock_budget=lock_budget, lock_ratio=lock_ratio,
                              cfg_cnt=len(cfg_f), cfg_budget=cfg_budget, verdict=verdict))
    vals = [
        fam, POOL_YUAN, FAMILY_CAP_RATIO[fam], cap,
        (f'=COUNTIFS({R("H")},A{ri},{R("Y")},"通过")', len(q_f)),
        (f'=SUMIFS({R("M")},{R("H")},A{ri},{R("Y")},"通过")', q_budget),
        (f'=COUNTIFS({R("H")},A{ri},{R("Y")},"通过",{R("AB")},"通过")', len(lock)),
        (f'=SUMIFS({R("M")},{R("H")},A{ri},{R("Y")},"通过",{R("AB")},"通过")', lock_budget),
        (f"=IF(D{ri}>0,ROUND(H{ri}/D{ri},6),0)", lock_ratio),
        (f'=COUNTIFS({R("H")},A{ri},{R("AC")},"配置")', len(cfg_f)),
        (f'=SUMIFS({R("M")},{R("H")},A{ri},{R("AC")},"配置")', cfg_budget),
        (f"=IF(B{ri}>0,ROUND(K{ri}/B{ri},6),0)", pct6_ratio(cfg_budget, POOL_YUAN)),
        (f'=IF(I{ri}<=1,"达标","超限")', verdict),
    ]
    fmts = {2: NUM2_FMT, 3: PCT6_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: PCT6_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_fam, ri, col, val, fmt=fmts.get(col))
ftr = FAM_LAST + 1
put(ws_fam, ftr, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (None, None, None),
        (f"=SUM(C{FAM_FIRST}:C{FAM_LAST})", Decimal("1.000000"), PCT6_FMT),
        (f"=SUM(D{FAM_FIRST}:D{FAM_LAST})", D(POOL_YUAN), NUM2_FMT),
        (f"=SUM(E{FAM_FIRST}:E{FAM_LAST})", len(qualified), INT_FMT),
        (f"=SUM(F{FAM_FIRST}:F{FAM_LAST})", q2(sum(a["budget"] for a in qualified)), NUM2_FMT),
        (f"=SUM(G{FAM_FIRST}:G{FAM_LAST})", len(qualified) - 11, INT_FMT),
        (f"=SUM(H{FAM_FIRST}:H{FAM_LAST})", q2(sum(fam_lock_budget.values())), NUM2_FMT),
        (f"=H{ftr}/D{ftr}", pct6_ratio(sum(fam_lock_budget.values()), D(POOL_YUAN)), PCT6_FMT),
        (f"=SUM(J{FAM_FIRST}:J{FAM_LAST})", len(configured), INT_FMT),
        (f"=SUM(K{FAM_FIRST}:K{FAM_LAST})", tot["cfg_budget"], NUM2_FMT),
        (f"=K{ftr}/B{ftr}", pct6_ratio(tot["cfg_budget"], POOL_YUAN), PCT6_FMT),
        (f'=COUNTIF(M{FAM_FIRST}:M{FAM_LAST},"超限")', 0, INT_FMT),
], 1):
    if f:
        put(ws_fam, ftr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_fam, ftr, col, "", bold=True)
autowidth(ws_fam, [12, 14, 13, 15, 13, 17, 11, 16, 11, 11, 16, 14, 10])
wrap_all(ws_fam)
print("fam sheet done")

# ---- Sheet5 排期互斥与冲突核验 ----
ws = ws_con
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 排期互斥仲裁与冲突核验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
put(ws, 3, 1, "一、互斥冲突仲裁明细（让位方）", bold=True)
con_head = ["让位活动编码", "申请坑位", "让位活动起", "让位活动止", "对手活动编码", "对手活动起",
            "对手活动止", "重叠天数", "对手预算元", "仲裁结果"]
for ccol, h in enumerate(con_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
for ri, a in enumerate(conflict_losers, 5):
    b = a["blocker"]
    ov_days = (min(a["end"], b["end"]) - max(a["start"], b["start"])).days + 1
    vals = [a["code"], a["slot"], a["start"], a["end"], b["code"], b["start"], b["end"],
            (f"=MIN(G{ri},D{ri})-MAX(F{ri},C{ri})+1", ov_days), b["budget"], "冲突让位-更高优先级占用"]
    fmts = {3: DATE_FMT, 4: DATE_FMT, 6: DATE_FMT, 7: DATE_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
con_last = 4 + len(conflict_losers)
put(ws, con_last + 2, 1, "二、同坑位互斥压力核验（资质申请数 vs 配置数）", bold=True)
press_head = ["坑位编码", "坑位名称", "所属页面", "资质申请数", "配置活动数", "互斥冲突剔除数",
              "既有占用剔除数", "预算占比剔除数", "仲裁后空置天数"]
for ccol, h in enumerate(press_head, 1):
    put(ws, con_last + 3, ccol, h, bold=True, fill=HDR_FILL)
press_first = con_last + 4
for ri, sd in enumerate(SLOT_DEFS, press_first):
    d = SLOT_BY_CODE[sd[0]]
    q_cnt = sum(1 for a in qualified if a["slot"] == d["code"])
    c_cnt = slot_stats[d["code"]]["cfg_cnt"]
    conf_cnt = slot_stats[d["code"]]["conf_loss"]
    occ_cnt = sum(1 for a in apps if a["slot"] == d["code"] and a["reason"] == "剔除-既有排期冲突")
    bud_cnt = sum(1 for a in apps if a["slot"] == d["code"] and a["reason"] == "剔除-页面预算占比超限")
    idle = d["wdays"] - slot_stats[d["code"]]["days"]
    vals = [d["code"], d["name"], d["page"],
            (f'=COUNTIFS({R("F")},A{ri},{R("Y")},"通过")', q_cnt),
            (f'=COUNTIFS({R("F")},A{ri},{R("AC")},"配置")', c_cnt),
            (f'=COUNTIFS({R("F")},A{ri},{R("AD")},"剔除-同坑位同时段冲突")', conf_cnt),
            (f'=COUNTIFS({R("F")},A{ri},{R("AD")},"剔除-既有排期冲突")', occ_cnt),
            (f'=COUNTIFS({R("F")},A{ri},{R("AD")},"剔除-页面预算占比超限")', bud_cnt),
            idle]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
press_last = press_first + len(SLOT_DEFS) - 1
ptr = press_last + 2
put(ws, ptr, 1, "三、既有占用冲突核验", bold=True)
occ_head2 = ["占用编号", "坑位编码", "占用名称", "占用区间", "冲突申请编码", "冲突申请区间", "核验结论"]
for ccol, h in enumerate(occ_head2, 1):
    put(ws, ptr + 1, ccol, h, bold=True, fill=HDR_FILL)
occ_viction = [(a, oc) for a in apps if a["reason"] == "剔除-既有排期冲突"
               for oc in OCC_DEFS if oc[0] == a["slot"] and overlap(a["start"], a["end"], d_of(oc[3]), d_of(oc[4]))]
assert len(occ_viction) == 2
for ri, (a, oc) in enumerate(occ_viction, ptr + 2):
    vals = [f"OC-{OCC_DEFS.index(oc) + 1:02d}", oc[0], oc[1], f"{d_of(oc[3])}~{d_of(oc[4])}",
            a["code"], f"{a['start']}~{a['end']}", "申请排期与既有占用重叠，按R6剔除"]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val)
autowidth(ws, [12, 18, 12, 12, 12, 12, 13, 13, 13, 24])
wrap_all(ws)
print("conflict sheet done")

# ---- Sheet6 流量预估汇总 ----
ws = ws_tra
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 站内资源流量预估汇总（仅配置活动）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
put(ws, 3, 1, "一、分页面族汇总", bold=True)
fam_tra_head = ["页面族", "配置活动数", "配置天数合计", "有效曝光", "预估点击", "预估GMV元", "点击率(点击/曝光)", "单均GMV"]
for ccol, h in enumerate(fam_tra_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
fam_order = ["首页", "搜索直达", "分类页"]
for ri, fam in enumerate(fam_order, 5):
    cf = [a for a in configured if fam_of(a) == fam]
    exp = sum(a["eff_exp"] for a in cf)
    clk = sum(a["est_click"] for a in cf)
    gmv = sum(a["est_gmv"] for a in cf)
    vals = [
        fam,
        (f'=COUNTIFS({R("H")},A{ri},{R("AC")},"配置")', len(cf)),
        (f'=SUMIFS({R("L")},{R("H")},A{ri},{R("AC")},"配置")', sum(a["days"] for a in cf)),
        (f'=SUMIFS({R("AF")},{R("H")},A{ri},{R("AC")},"配置")', exp),
        (f'=SUMIFS({R("AG")},{R("H")},A{ri},{R("AC")},"配置")', clk),
        (f'=SUMIFS({R("AH")},{R("H")},A{ri},{R("AC")},"配置")', gmv),
        (f'=IF(D{ri}>0,ROUND(E{ri}/D{ri},6),0)', pct6_ratio(clk, exp)),
        (f'=IF(E{ri}>0,ROUND(F{ri}/E{ri},2),0)', q2(gmv / clk) if clk else Decimal("0")),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: PCT6_FMT, 8: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr = 8
put(ws, tr, 1, "合计", bold=True)
fam_exp = sum(a["eff_exp"] for a in configured)
fam_clk = sum(a["est_click"] for a in configured)
fam_gmv = sum(a["est_gmv"] for a in configured)
fam_days = sum(a["days"] for a in configured)
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B5:B7)", len(configured), INT_FMT),
        (f"=SUM(C5:C7)", fam_days, INT_FMT),
        (f"=SUM(D5:D7)", fam_exp, INT_FMT),
        (f"=SUM(E5:E7)", fam_clk, INT_FMT),
        (f"=SUM(F5:F7)", fam_gmv, NUM2_FMT),
        (f"=IF(D{tr}>0,ROUND(E{tr}/D{tr},6),0)", pct6_ratio(fam_clk, fam_exp), PCT6_FMT),
        (f"=IF(E{tr}>0,ROUND(F{tr}/E{tr},2),0)", q2(fam_gmv / fam_clk), NUM2_FMT),
], 1):
    if f:
        put(ws, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, tr, col, "", bold=True)
put(ws, tr + 2, 1, "二、分活动类型汇总", bold=True)
type_tra_head = ["活动类型", "配置活动数", "有效曝光", "预估点击", "预估GMV元", "平均配置权重", "平均单活动GMV元"]
for ccol, h in enumerate(type_tra_head, 1):
    put(ws, tr + 3, ccol, h, bold=True, fill=HDR_FILL)
type_order = ["大促", "上新", "清仓", "会员日", "内容种草"]
for ri, tname in enumerate(type_order, tr + 4):
    ct = [a for a in configured if a["tname"] == tname]
    texp = sum(a["eff_exp"] for a in ct)
    tclk = sum(a["est_click"] for a in ct)
    tgmv = sum(a["est_gmv"] for a in ct)
    vals = [
        tname,
        (f'=COUNTIFS({R("C")},A{ri},{R("AC")},"配置")', len(ct)),
        (f'=SUMIFS({R("AF")},{R("C")},A{ri},{R("AC")},"配置")', texp),
        (f'=SUMIFS({R("AG")},{R("C")},A{ri},{R("AC")},"配置")', tclk),
        (f'=SUMIFS({R("AH")},{R("C")},A{ri},{R("AC")},"配置")', tgmv),
        (f'=IF(B{ri}>0,ROUND(AVERAGEIFS({R("AE")},{R("C")},A{ri},{R("AC")},"配置"),4),0)',
         float(q4(sum(a["conf_w"] for a in ct) / len(ct))) if ct else 0),
        (f'=IF(B{ri}>0,ROUND(E{ri}/B{ri},2),0)', q2(tgmv / len(ct)) if ct else Decimal("0")),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: "0.0000", 7: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tt = tr + 4 + len(type_order)
put(ws, tt, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{tr + 4}:B{tt - 1})", len(configured), INT_FMT),
        (f"=SUM(C{tr + 4}:C{tt - 1})", fam_exp, INT_FMT),
        (f"=SUM(D{tr + 4}:D{tt - 1})", fam_clk, INT_FMT),
        (f"=SUM(E{tr + 4}:E{tt - 1})", fam_gmv, NUM2_FMT),
        (None, "—", None),
        (f"=IF(B{tt}>0,ROUND(E{tt}/B{tt},2),0)", q2(fam_gmv / len(configured)), NUM2_FMT),
], 1):
    if f:
        put(ws, tt, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, tt, col, cache if cache is not None else "", bold=True)
put(ws, tt + 2, 1, "三、流量效率指标", bold=True)
eff_head = ["指标", "数值", "口径"]
for ccol, h in enumerate(eff_head, 1):
    put(ws, tt + 3, ccol, h, bold=True, fill=HDR_FILL)
eff_rows = [
    ("整体点击率", (f"=ROUND(E{tr}/D{tr},6)", pct6_ratio(fam_clk, fam_exp)), PCT6_FMT,
     "预估点击/有效曝光"),
    ("实现单均GMV", (f"=ROUND(F{tr}/E{tr},2)", q2(fam_gmv / fam_clk)), NUM2_FMT,
     "预估GMV/预估点击"),
    ("配置天数占比", (f"=ROUND(C{tr}/(24*{WIN_DAYS}),6)",
      pct6_ratio(fam_days, 24 * WIN_DAYS)), PCT6_FMT, "配置天数/(24坑位×14天)"),
    ("曝光权重均值", ("", ""), "0.0000", "配置权重算术平均（见分类型表）"),
]
for ri, (name, fv, fmt, note) in enumerate(eff_rows, tt + 4):
    if fv[0]:
        put(ws, ri, 1, name)
        put(ws, ri, 2, fv, fmt=fmt)
        put(ws, ri, 3, note)
autowidth(ws, [12, 13, 14, 14, 13, 14, 14, 14])
wrap_all(ws)
print("traffic sheet done")

# ---- Sheet1 配置结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 站内资源位配置结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
type_cfg_cnt = Counter(a["tname"] for a in configured)
max_lock_ratio = max(float(fam_rows_calc[i]["lock_ratio"]) for i in range(3))
min_lock_ratio = min(float(fam_rows_calc[i]["lock_ratio"]) for i in range(3))
# 总览行位：B4申请 B5资质 B6配置 B7剔除 B8准入剔除 B9互斥剔除 B10族预算剔除
# B11配置率 B12剔除率 B13-15族配置 B16族校验 B17-19预算三段 B20勾稽差 B21配置天数
# B22-25坑位计数 B26覆盖率 B27-30族锁定 B31-33流量 B34-35效率 B36-40类型配置
# B41类型校验 B42计数闭合 B43资格闭合
summary_rows = [
    ("申请总数", (f'=COUNTA({R("A")})', len(apps)), "份", "附件03全部申请"),
    ("资质通过数", (f'=COUNTIF({R("Y")},"通过")', len(qualified)), "份", "R1-R6准入通过"),
    ("配置活动数", (f'=COUNTIF({R("AC")},"配置")', len(configured)), "份", "通过全部规则与仲裁"),
    ("剔除活动数", (f'=COUNTIF({R("AC")},"剔除")', len(excluded)), "份", "任一规则失败"),
    ("准入剔除数", (f'=COUNTIF({R("Z")},"剔除-活动状态")+COUNTIF({R("Z")},"剔除-页面不匹配")+COUNTIF({R("Z")},"剔除-品类不匹配")+COUNTIF({R("Z")},"剔除-排期超窗")+COUNTIF({R("Z")},"剔除-权重越界")+COUNTIF({R("Z")},"剔除-预算占比超限")+COUNTIF({R("Z")},"剔除-既有排期冲突")', 15), "份", "R1-R6准入失败合计"),
    ("互斥冲突剔除数", (f'=COUNTIF({R("AD")},"剔除-同坑位同时段冲突")', len(conflict_losers)), "份", "R7仲裁让位"),
    ("族预算超限剔除数", (f'=COUNTIF({R("AD")},"剔除-页面预算占比超限")', 11), "份", "R8序贯锁定超限"),
    ("配置率", ("=ROUND(B6/B4,6)", pct6_ratio(len(configured), len(apps))), "比例", "配置/申请总数"),
    ("剔除率", ("=ROUND(B7/B4,6)", pct6_ratio(len(excluded), len(apps))), "比例", "剔除/申请总数"),
    ("首页配置数", (f'=COUNTIFS({R("H")},"首页",{R("AC")},"配置")', fam_cfg["首页"]), "份", "页面族分布"),
    ("搜索直达配置数", (f'=COUNTIFS({R("H")},"搜索直达",{R("AC")},"配置")', fam_cfg["搜索直达"]), "份", "页面族分布"),
    ("分类页配置数", (f'=COUNTIFS({R("H")},"分类页",{R("AC")},"配置")', fam_cfg["分类页"]), "份", "页面族分布"),
    ("族配置合计校验", ("=B13+B14+B15-B6", 0), "份", "三族配置合计-配置总数"),
    ("申请预算合计", (f"=SUM({R('M')})", tot["all_budget"]), "元", "52份申请预算总额"),
    ("配置预算合计", (f'=SUMIFS({R("M")},{R("AC")},"配置")', tot["cfg_budget"]), "元", "配置活动预算"),
    ("剔除预算合计", (f'=SUMIFS({R("M")},{R("AC")},"剔除")', tot["exc_budget"]), "元", "剔除活动预算"),
    ("预算勾稽差", ("=ROUND(B18+B19-B17,2)", Decimal("0.00")), "元", "配置+剔除-申请总额，应为0"),
    ("配置天数合计", (f'=SUMIFS({R("L")},{R("AC")},"配置")', tot["cfg_days"]), "天", "配置活动占用天数"),
    ("坑位总数", ("=COUNTA('坑位资源分配核验'!$A$4:$A$27)", 24), "个", "24个资源位"),
    ("有配置坑位数", ("=COUNTIF('坑位资源分配核验'!$I$4:$I$27,\">0\")", sum(1 for v in slot_stats.values() if v["cfg_cnt"] > 0)), "个", "至少1个配置活动的坑位"),
    ("饱和坑位数", ("=COUNTIF('坑位资源分配核验'!$L$4:$L$27,\"饱和\")", sum(1 for v in slot_stats.values() if v["verdict"] == "饱和")), "个", "覆盖率≥90%"),
    ("低利用坑位数", ("=COUNTIF('坑位资源分配核验'!$L$4:$L$27,\"低利用\")", sum(1 for v in slot_stats.values() if v["verdict"] == "低利用")), "个", "覆盖率<60%"),
    ("总体排期覆盖率", ("=ROUND('坑位资源分配核验'!J28/'坑位资源分配核验'!H28,6)", pct6_ratio(tot["cfg_days"], sum(d["wdays"] for d in SLOT_BY_CODE.values()))), "比例", "配置天数/总可用天数"),
    ("预算锁定合计", ("=SUM('页面族预算占比核验'!$H$4:$H$6)", q2(sum(fam_lock_budget.values()))), "元", "R8锁定预算合计"),
    ("锁定占比最高", ("=MAX('页面族预算占比核验'!$I$4:$I$6)", max_lock_ratio), "比例", "族锁定/族上限最大值"),
    ("锁定占比最低", ("=MIN('页面族预算占比核验'!$I$4:$I$6)", min_lock_ratio), "比例", "族锁定/族上限最小值"),
    ("超限族数", ("=COUNTIF('页面族预算占比核验'!$M$4:$M$6,\"超限\")", 0), "个", "锁定占比>100%的页面族"),
    ("有效曝光合计", (f'=SUMIFS({R("AF")},{R("AC")},"配置")', tot["eff_exp"]), "次", "Σ坑位UV×权重×天数"),
    ("预估点击合计", (f'=SUMIFS({R("AG")},{R("AC")},"配置")', tot["clicks"]), "次", "Σ曝光×CTR×类型系数"),
    ("预估GMV合计", (f'=SUMIFS({R("AH")},{R("AC")},"配置")', tot["gmv"]), "元", "Σ点击×CVR×客单价"),
    ("整体点击率", ("=ROUND(B32/B31,6)", pct6_ratio(tot["clicks"], tot["eff_exp"])), "比例", "点击/曝光"),
    ("实现单均GMV", ("=ROUND(B33/B32,2)", q2(tot["gmv"] / tot["clicks"])), "元", "GMV/点击"),
    ("大促配置数", (f'=COUNTIFS({R("C")},"大促",{R("AC")},"配置")', type_cfg_cnt["大促"]), "份", "按活动类型"),
    ("上新配置数", (f'=COUNTIFS({R("C")},"上新",{R("AC")},"配置")', type_cfg_cnt["上新"]), "份", "按活动类型"),
    ("清仓配置数", (f'=COUNTIFS({R("C")},"清仓",{R("AC")},"配置")', type_cfg_cnt["清仓"]), "份", "按活动类型"),
    ("会员日配置数", (f'=COUNTIFS({R("C")},"会员日",{R("AC")},"配置")', type_cfg_cnt["会员日"]), "份", "按活动类型"),
    ("内容种草配置数", (f'=COUNTIFS({R("C")},"内容种草",{R("AC")},"配置")', type_cfg_cnt["内容种草"]), "份", "按活动类型"),
    ("类型配置合计校验", ("=B36+B37+B38+B39+B40-B6", 0), "份", "五类配置合计-配置总数"),
    ("计数闭合差", ("=B4-B6-B7", 0), "份", "申请=配置+剔除"),
    ("资格通过闭合差", ("=B5-B9-B10-B6", 0), "份", "配置=资质通过-仲裁剔除"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            unit = row[2]
            if unit in ("份", "个", "天", "次"):
                fmt = INT_FMT
            elif unit == "元":
                fmt = NUM2_FMT
            elif unit == "比例":
                fmt = PCT6_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws_sum, [22, 20, 8, 56])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet8 配置报告与后续动作 ----
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
gap_fams = "、".join(f for f in fam_order
                    if float(fam_rows_calc[fam_order.index(f)]["lock_ratio"]) > 0.95)
report_rows = [
    ["配置结论", f"{BATCH}站内资源配置：{len(apps)}份申请，资质通过{len(qualified)}份，最终配置{len(configured)}份（配置率{pct6_ratio(len(configured), len(apps)):.6f}），剔除{len(excluded)}份；配置预算{fmt_wan(tot['cfg_budget'])}万元，占预算池{pct6_ratio(tot['cfg_budget'], POOL_YUAN):.6f}。", "配置结论总览"],
    ["准入执行", f"R1-R6准入剔除{15}份：状态{reason_cnt['剔除-活动状态']}、页面不匹配{reason_cnt['剔除-页面不匹配']}、品类不匹配{reason_cnt['剔除-品类不匹配']}、排期超窗{reason_cnt['剔除-排期超窗']}、权重越界{reason_cnt['剔除-权重越界']}、单活动预算超限{reason_cnt['剔除-预算占比超限']}、既有占用冲突{reason_cnt['剔除-既有排期冲突']}。", "活动申请判定明细Y-Z列"],
    ["互斥仲裁", f"R7同坑位同时段互斥仲裁剔除{len(conflict_losers)}份（{'、'.join(a['code'] for a in conflict_losers)}），均为更高预算申请在同坑位重叠时段占用；仲裁后24坑位中{sum(1 for v in slot_stats.values() if v['cfg_cnt'] > 0)}个坑位有配置，{sum(1 for v in slot_stats.values() if v['verdict'] == '饱和')}个饱和、{sum(1 for v in slot_stats.values() if v['verdict'] == '低利用')}个低利用。", "排期互斥与冲突核验"],
    ["预算占比", f"R8页面族预算序贯锁定：首页锁定{fmt_wan(fam_lock_budget['首页'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['首页'])}万（{float(fam_rows_calc[0]['lock_ratio']):.6f}）、搜索直达{fmt_wan(fam_lock_budget['搜索直达'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['搜索直达'])}万（{float(fam_rows_calc[1]['lock_ratio']):.6f}）、分类页{fmt_wan(fam_lock_budget['分类页'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['分类页'])}万（{float(fam_rows_calc[2]['lock_ratio']):.6f}）；族预算超限剔除{reason_cnt['剔除-页面预算占比超限']}份，为本次最大剔除来源。", "页面族预算占比核验"],
    ["流量预估", f"配置活动合计有效曝光{tot['eff_exp']}次、预估点击{tot['clicks']}次、预估GMV{fmt_wan(tot['gmv'])}万元；整体点击率{pct6_ratio(tot['clicks'], tot['eff_exp']):.6f}，实现单均GMV{q2(tot['gmv'] / tot['clicks']):.2f}元。", "流量预估汇总"],
    ["边界判例", "恰压线通过：HD-005预算=内容种草类型上限25.2万、HD-009/HD-024排期=坑位窗口边界、HD-030权重=CT03下限0.50、HD-032族预算前缀=分类页上限123.2万恰等于、HD-001/HD-010等同坑位首尾相接不冲突；恰压线失败：无（边界值均按闭区间通过）。", "活动申请判定明细"],
    ["既有占用", f"附件05既有占用{len(OCC_DEFS)}条中{len(occ_viction)}条产生冲突（{'、'.join(a['code'] for a, _ in occ_viction)}），均按R6剔除；其余占用与申请不重叠。", "既有排期占用台账"],
    ["后续动作", "让位活动（HD-013/016/025/026）可在下个排期窗口重新申请；低利用坑位（覆盖率<60%）建议补充长尾内容或品类活动；饱和坑位评估是否拆分副坑位；族预算超限的11份申请建议压缩预算或拆分至下档期。", "坑位资源分配核验"],
    ["前置治理", "将R1-R8规则、优先级仲裁与族预算锁定口径写入站内资源配置门禁；申请系统增加预算唯一性与窗口校验前置，减少仲裁返工。", "活动申请判定明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 26],
            title=f"{ENTITY} · {BATCH} 站内资源位配置报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}{'流量运营组'}；编制基准日{REPORT_DATE.isoformat()}，上线日{GO_LIVE.isoformat()}。"])

def formula_paren_errors(wb_obj):
    """扫描全部公式单元格做括号配平（忽略双引号字符串内括号）。"""
    errs = []
    for wsx in wb_obj.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    depth, instr = 0, False
                    for ch in v[1:]:
                        if ch == '"':
                            instr = not instr
                        elif not instr:
                            if ch == "(":
                                depth += 1
                            elif ch == ")":
                                depth -= 1
                                if depth < 0:
                                    errs.append(f"{wsx.title}!{cell.coordinate} 括号失衡")
                                    break
                    if depth != 0 and f"{wsx.title}!{cell.coordinate}" not in errs:
                        errs.append(f"{wsx.title}!{cell.coordinate} 括号失衡 depth={depth}")
    return errs


paren_errs = formula_paren_errors(wb)
assert not paren_errs, paren_errs[:10]
print(f"formula paren check ok: {len(FORMULA_CACHE)} formula cells")

deliverable_name = f"{ENTITY}_{BATCH}_站内资源位配置方案.xlsx"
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


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv["活动申请判定明细"]
    wss = wbv["坑位资源分配核验"]
    wsf = wbv["页面族预算占比核验"]
    wsc = wbv["排期互斥与冲突核验"]
    wst = wbv["流量预估汇总"]
    wso = wbv["既有排期占用台账"]
    by_code = {a["code"]: a for a in apps}
    def cell_eq(got, exp):
        """缓存值比对：空串/None等价，数值容差0.01。"""
        if exp == "":
            return got in (None, "")
        if isinstance(exp, Decimal):
            return got is not None and abs(D(got) - exp) <= Decimal("0.01")
        if isinstance(exp, float):
            return got is not None and abs(D(got) - D(exp)) <= Decimal("0.01")
        return got == exp

    for r in range(D_FIRST, D_LAST + 1):
        a = by_code[wsd.cell(r, 1).value]
        # 明细列位：25准入判定 26准入原因 27互斥判定 28预算判定 29最终判定 30剔除原因
        if wsd.cell(r, 25).value != ("通过" if a["qualified"] else "剔除"):
            errors.append(f"{a['code']} 准入判定缓存错误")
        if not cell_eq(wsd.cell(r, 26).value, "" if a["qualified"] else a["q_reason"]):
            errors.append(f"{a['code']} 准入原因缓存错误")
        exp_aa = "" if not a["qualified"] else ("剔除" if a["conflict"] else "通过")
        exp_ab = "" if not a["qualified"] else ("剔除" if a["budget_fail"] else "通过")
        if not cell_eq(wsd.cell(r, 27).value, exp_aa) or not cell_eq(wsd.cell(r, 28).value, exp_ab):
            errors.append(f"{a['code']} 互斥/预算判定缓存错误")
        if wsd.cell(r, 29).value != a["final"]:
            errors.append(f"{a['code']} 最终判定缓存错误")
        if not cell_eq(wsd.cell(r, 30).value, a["reason"]):
            errors.append(f"{a['code']} 剔除原因缓存错误")
        if a["final"] == "配置":
            if not cell_eq(wsd.cell(r, 33).value, a["est_click"]) or not cell_eq(wsd.cell(r, 34).value, a["est_gmv"]):
                errors.append(f"{a['code']} 流量预估缓存错误")
    for r in range(SLOT_FIRST, SLOT_LAST + 1):
        code = wss.cell(r, 1).value
        st = slot_stats[code]
        if int(wss.cell(r, 9).value) != st["cfg_cnt"] or int(wss.cell(r, 10).value) != st["days"]:
            errors.append(f"{code} 配置数/天数缓存错误")
        if wss.cell(r, 12).value != st["verdict"]:
            errors.append(f"{code} 覆盖判定缓存错误")
    for r in range(FAM_FIRST, FAM_LAST):
        fam = wsf.cell(r, 1).value
        calc = next(x for x in fam_rows_calc if x["fam"] == fam)
        if int(wsf.cell(r, 10).value) != calc["cfg_cnt"]:
            errors.append(f"{fam} 配置数缓存错误")
        if abs(D(wsf.cell(r, 8).value) - calc["lock_budget"]) > Decimal("0.01"):
            errors.append(f"{fam} 锁定预算缓存错误")
    for r in range(OCC_FIRST, OCC_LAST + 1):
        if int(wso.cell(r, 8).value) < 0:
            errors.append(f"占用{r} 波及申请数异常")
    # 总览行位：B4申请 B5资质 B6配置 B7剔除 B8准入剔除 B9互斥剔除 B10族预算剔除
    # B13-15族配置 B16族校验 B17-19预算 B20勾稽差 B21天数 B22-25坑位 B26覆盖率
    # B27-30族锁定 B31-33流量 B34-35效率 B36-40类型配置 B41-43校验
    wsum = wbv["配置结论总览"]
    checks = {"B4": len(apps), "B5": len(qualified), "B6": len(configured),
              "B7": len(excluded), "B8": 15, "B9": len(conflict_losers), "B10": 11,
              "B13": fam_cfg["首页"], "B14": fam_cfg["搜索直达"], "B15": fam_cfg["分类页"],
              "B16": 0, "B21": tot["cfg_days"], "B22": 24,
              "B23": sum(1 for v in slot_stats.values() if v["cfg_cnt"] > 0),
              "B24": sum(1 for v in slot_stats.values() if v["verdict"] == "饱和"),
              "B25": sum(1 for v in slot_stats.values() if v["verdict"] == "低利用"),
              "B27": float(q2(sum(fam_lock_budget.values()))),
              "B30": 0,
              "B31": tot["eff_exp"], "B32": tot["clicks"], "B33": tot["gmv"],
              "B41": 0, "B42": 0, "B43": 0}
    for coord, exp in checks.items():
        got = wsum[coord].value
        if isinstance(exp, (int, float, Decimal)) and not isinstance(exp, bool):
            if got is None or abs(D(got) - D(exp)) > Decimal("0.01"):
                errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
        elif got != exp:
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    if q2(D(wsum["B18"].value) + D(wsum["B19"].value) - D(wsum["B17"].value)) != Decimal("0.00"):
        errors.append("总览预算勾稽差非0")
    for coord in ("B16", "B20", "B41", "B42", "B43"):
        if D(wsum[coord].value) != Decimal("0"):
            errors.append(f"总览{coord}闭合校验非0: {wsum[coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、spec/TASK/docs/stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()

def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"

prompt = f"""你是{ENTITY}站内流量运营与资源配置组的资深流量运营专家。{BATCH}（{WIN_START.isoformat()}~{WIN_END.isoformat()}，共{WIN_DAYS}天）需要完成站内资源位配置：24个坑位（首页10个、搜索直达8个、分类页6个）承接{len(apps)}份营销活动申请，出具完整Excel配置方案。请仅依据附件01-05独立完成配置，不要使用外部资料。

必须完成的工作：
1. 建立{len(apps)}份申请的活动/类型/品类/页面/坑位/排期/预算/权重/状态索引，核对审批单号与坑位台账字段口径。
2. 按附件02规则R1-R6逐份申请执行准入判定：活动状态（已审核通过）、目标页面=坑位页面且分类页坑位品类匹配、活动起止⊆坑位可用窗口（闭区间）、申请权重∈坑位权重区间、预算≤预算池×类型占比上限、与附件05既有占用不重叠。
3. 执行R7同坑位同时段互斥仲裁：同坑位存在更高优先级（预算降序→权重降序→编码升序）且时间重叠的资质申请即判冲突剔除，一次仲裁定案不做二次复活。
4. 执行R8页面族预算占比校验：族内资质申请按优先级序贯锁定额度，累计≤族预算上限（首页46%/搜索直达32%/分类页22%），恰等于上限算通过，互斥失败不释放额度。
5. 对配置成功活动实算有效曝光、预估点击、预估GMV（曝光=日均UV×权重×天数，点击=曝光×基准CTR×类型CTR系数，GMV=点击×基准CVR×类型客单价），输出分坑位/分页面族/分活动类型汇总。
6. 核验24个坑位的配置活动数、配置天数、排期覆盖率与冲突损失，识别饱和/正常/低利用坑位。
7. 输出一份Excel配置方案，至少包含配置结论总览、活动申请判定明细、坑位资源分配核验、页面族预算占比核验、排期互斥与冲突核验、流量预估汇总、既有排期占用台账、配置报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{len(apps)}份申请总数=配置+剔除；三个页面族配置数合计=配置总数；配置预算+剔除预算=申请预算总额，勾稽差=0；各族锁定预算≤族预算上限。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐申请判定、互斥仲裁、预算占比、流量预估和勾稽校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01资源位台账与批次节点，确认24个坑位（首页10/搜索直达8/分类页6）、可用窗口、权重区间与页面族预算上限。",
    "读取附件03活动申请台账与审批信息，建立52份申请的活动/类型/品类/页面/坑位/排期/预算/权重/状态索引。",
    "按附件02规则R1-R6逐份申请执行准入判定，识别状态、页面/品类、排期、权重、单活动预算、既有占用六类剔除原因。",
    "执行R7同坑位互斥仲裁：按预算优先级识别同坑位重叠冲突，让位方判剔除；执行R8页面族预算序贯锁定校验。",
    "对配置成功活动实算有效曝光、预估点击、预估GMV，输出分坑位/分页面族/分活动类型流量预估汇总。",
    "核验24坑位配置数、配置天数、排期覆盖率与冲突损失，完成COUNTIFS逐项复核、计数闭合与预算勾稽校验。",
    "形成可审计Excel配置方案，输出配置结论、判定明细、核验表与后续动作建议。",
]

golden = f"""《{ENTITY}_{BATCH}_站内资源位配置方案》目标结论

一、总体结论
本档期站内资源配置共受理{len(apps)}份活动申请（预算池{D(POOL_YUAN) / D(10000):.0f}万元）。资质通过{len(qualified)}份，最终配置{len(configured)}份，剔除{len(excluded)}份，配置率{pct6_percent(len(configured), len(apps))}，剔除率{pct6_percent(len(excluded), len(apps))}。配置预算{fmt_wan(tot['cfg_budget'])}万元，占预算池{pct6_percent(tot['cfg_budget'], POOL_YUAN)}；申请预算合计{fmt_wan(tot['all_budget'])}万元，配置+剔除预算勾稽差0.00元。

二、准入与仲裁
R1-R6准入剔除15份：活动状态{reason_cnt['剔除-活动状态']}、页面不匹配{reason_cnt['剔除-页面不匹配']}、品类不匹配{reason_cnt['剔除-品类不匹配']}、排期超窗{reason_cnt['剔除-排期超窗']}、权重越界{reason_cnt['剔除-权重越界']}、单活动预算超限{reason_cnt['剔除-预算占比超限']}、既有占用冲突{reason_cnt['剔除-既有排期冲突']}。R7互斥仲裁剔除{len(conflict_losers)}份（{'、'.join(a['code'] for a in conflict_losers)}），R8页面族预算占比剔除{reason_cnt['剔除-页面预算占比超限']}份，为最大剔除来源。

三、页面族分布与预算
配置分布：首页{fam_cfg['首页']}份、搜索直达{fam_cfg['搜索直达']}份、分类页{fam_cfg['分类页']}份，合计{len(configured)}闭合。族预算锁定：首页{fmt_wan(fam_lock_budget['首页'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['首页'])}万（{float(fam_rows_calc[0]['lock_ratio']):.6f}）、搜索直达{fmt_wan(fam_lock_budget['搜索直达'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['搜索直达'])}万（{float(fam_rows_calc[1]['lock_ratio']):.6f}）、分类页{fmt_wan(fam_lock_budget['分类页'])}万/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['分类页'])}万（{float(fam_rows_calc[2]['lock_ratio']):.6f}），全部达标。

四、坑位与排期
24个坑位中{sum(1 for v in slot_stats.values() if v['cfg_cnt'] > 0)}个有配置；排期覆盖率总体{pct6_percent(tot['cfg_days'], 24 * WIN_DAYS)}；饱和坑位{sum(1 for v in slot_stats.values() if v['verdict'] == '饱和')}个、低利用坑位{sum(1 for v in slot_stats.values() if v['verdict'] == '低利用')}个。

五、流量预估
配置活动合计有效曝光{tot['eff_exp']}次、预估点击{tot['clicks']}次、预估GMV{fmt_wan(tot['gmv'])}万元；整体点击率{pct6_percent(tot['clicks'], tot['eff_exp'])}，实现单均GMV{q2(tot['gmv'] / tot['clicks']):.2f}元。

六、交付物说明
交付物为《{deliverable_name}》，含配置结论总览、活动申请判定明细、坑位资源分配核验、页面族预算占比核验、排期互斥与冲突核验、流量预估汇总、既有排期占用台账、配置报告与后续动作8张工作表。关键汇总、逐申请判定、互斥仲裁、预算占比、流量预估和勾稽校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["申请台账索引与资源位核对完整性",
     f"正确识别{len(apps)}份活动申请、24个资源位坑位（首页10/搜索直达8/分类页6），逐份建立活动编码、类型、品类、目标页面、申请坑位、起止日期、预算、权重、状态与审批单号索引，无遗漏、无重复、无串项。",
     "配置的首要控制点是申请对象与坑位边界一致性；申请或坑位索引错误会导致准入、仲裁、流量预估全部失真。",
     "附件01「资源位台账」、附件03「活动申请明细」；交付物「活动申请判定明细」A-O列。",
     f"申请总数{len(apps)}；坑位24个（10+8+6）；索引误差为0。",
     "坑位编码与申请坑位编码一一对应；审批单号仅作证据引用；目标页面取值=首页/搜索直达/分类页。",
     "漏申请、把坑位名称当编码、审批状态与活动状态混淆、把预算万元当元。"],
    ["准入规则R1-R6执行与剔除原因",
     f"正确识别资质通过{len(qualified)}份、准入剔除15份；剔除原因分布：状态{reason_cnt['剔除-活动状态']}、页面不匹配{reason_cnt['剔除-页面不匹配']}、品类不匹配{reason_cnt['剔除-品类不匹配']}、排期超窗{reason_cnt['剔除-排期超窗']}、权重越界{reason_cnt['剔除-权重越界']}、单活动预算超限{reason_cnt['剔除-预算占比超限']}、既有占用冲突{reason_cnt['剔除-既有排期冲突']}；每份申请最多命中一条准入原因（固定顺序取首个）。",
     "R1-R6是配置硬边界；页面/品类匹配、排期窗口、权重区间、单活动预算、既有占用是站内资源投放的合规前提，必须逐申请判定而非抽样。",
     "附件02「配置规则」「判定口径」、附件03「活动申请明细」、附件05「既有排期占用」；交付物「活动申请判定明细」Y-Z列。",
     f"资质通过{len(qualified)}、准入剔除15，合计{len(apps)}；七类原因合计15。",
     "恰等于窗口边界/权重边界/类型预算上限按通过处理（闭区间）；相邻不重叠不算冲突；原因按固定顺序归因。",
     "把待审核当通过、分类页活动错投首页坑位未识别、品类不匹配漏判、把排期超窗当可协商、权重越界漏检。"],
    ["同坑位互斥仲裁与冲突识别",
     f"正确执行R7仲裁：识别同坑位同时段互斥冲突{len(conflict_losers)}起（{'、'.join(a['code'] for a in conflict_losers)}），让位方均为预算更低的资质申请；仲裁后同坑位配置活动两两不重叠、配置天数合计≤坑位可用天数。",
     "互斥是坑位资源的物理约束；优先级仲裁保证高价值活动优先获得曝光，一次仲裁定案避免反复让位。",
     "附件02「配置规则」R7、「判定口径」；交付物「排期互斥与冲突核验」「活动申请判定明细」AA/AD列。",
     f"冲突剔除{len(conflict_losers)}份；24坑位配置活动两两零重叠；配置天数合计{tot['cfg_days']}天。",
     "重叠判定为闭区间（含首尾同日）；优先级=预算降序→权重降序→编码升序；首尾相接不算重叠。",
     "把不重叠活动误判冲突、优先级用申请权重而非预算、让位后又复活、同坑位配置活动时间重叠未发现。"],
    ["页面族预算占比约束执行",
     f"正确执行R8序贯锁定：三个页面族锁定预算合计{fmt_wan(sum(fam_lock_budget.values()))}万元，首页{fmt_wan(fam_lock_budget['首页'])}/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['首页'])}万、搜索直达{fmt_wan(fam_lock_budget['搜索直达'])}/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['搜索直达'])}万、分类页{fmt_wan(fam_lock_budget['分类页'])}/上限{fmt_wan(D(POOL_YUAN) * FAMILY_CAP_RATIO['分类页'])}万，全部≤上限；族预算超限剔除{reason_cnt['剔除-页面预算占比超限']}份。",
     "预算占比是档期资源的总量约束；序贯锁定防止单族抢占预算池，恰等于上限算通过，互斥失败不释放额度是保守防超支口径。",
     "附件02「预算约束表」、附件04「页面族预算约束」；交付物「页面族预算占比核验」「活动申请判定明细」AB列。",
     f"锁定合计{fmt_wan(sum(fam_lock_budget.values()))}万≤预算池{D(POOL_YUAN) / D(10000):.0f}万；超限剔除{reason_cnt['剔除-页面预算占比超限']}份；恰压线案例HD-032前缀=123.2万=上限。",
     "锁定口径=资质通过申请按预算降序的前缀和；上限=预算池×族占比（46%/32%/22%）；恰等于上限通过。",
     "把族预算当申请总预算校验、互斥失败释放额度、恰等于上限误判超限、只算配置预算不算锁定预算。"],
    ["流量预估链路实算",
     f"正确实算配置活动流量：有效曝光{tot['eff_exp']}次、预估点击{tot['clicks']}次、预估GMV{fmt_wan(tot['gmv'])}万元；口径=曝光(日均UV×配置权重×配置天数)→点击(×基准CTR×类型CTR系数)→GMV(×基准CVR×类型客单价)，分坑位/分页面族/分活动类型汇总闭合。",
     "流量预估是配置价值的量化输出；三段式口径与附件01/04基准一致，分组汇总必须与明细逐行加总一致。",
     "附件01「资源位台账」、附件04「活动类型基准」；交付物「流量预估汇总」「活动申请判定明细」AF-AH列。",
     f"曝光{tot['eff_exp']}次、点击{tot['clicks']}次、GMV{fmt_wan(tot['gmv'])}万；点击/曝光={pct6_percent(tot['clicks'], tot['eff_exp'])}。",
     "配置权重=申请权重（已在区间内）；类型系数取附件04；金额2位小数、量取整。",
     "用申请权重而非配置权重、漏乘类型系数、把CTR当点击率直接乘曝光、分组汇总与明细不一致。"],
    ["坑位分配与排期覆盖核验",
     f"正确核验24个坑位：有配置坑位{sum(1 for v in slot_stats.values() if v['cfg_cnt'] > 0)}个，配置天数合计{tot['cfg_days']}天，饱和{sum(1 for v in slot_stats.values() if v['verdict'] == '饱和')}个、低利用{sum(1 for v in slot_stats.values() if v['verdict'] == '低利用')}个；各坑位配置活动两两不重叠、天数合计≤可用天数。",
     "坑位分配是配置落地的空间维度；覆盖率反映档期排期饱和度，饱和/低利用判定直接影响后续坑位扩容与活动补充决策。",
     "附件01「资源位台账」、附件05「既有排期占用」；交付物「坑位资源分配核验」「排期互斥与冲突核验」。",
     f"配置天数{tot['cfg_days']}天/总可用{24 * WIN_DAYS}天；饱和≥90%、低利用<60%判定阈值。",
     "覆盖率=配置天数/坑位可用天数（非活动数/容量）；互斥保证同坑位配置不重叠。",
     "用活动数当覆盖率、忽略可用窗口差异（HM10/SE08仅部分天数）、把低利用当异常。"],
    ["既有排期占用核验",
     f"正确核验附件05既有占用{len(OCC_DEFS)}条：与申请重叠产生冲突{len(occ_viction)}起（{'、'.join(a['code'] for a, _ in occ_viction)}），均按R6剔除；其余占用与申请不重叠、不误伤。",
     "既有占用是上档期遗留的硬约束；占用核验防止新配置与在投资源撞期，是冲突检查不可缺的一环。",
     "附件05「既有排期占用」；交付物「既有排期占用台账」「活动申请判定明细」Y/Z列。",
     f"占用{len(OCC_DEFS)}条、冲突{len(occ_viction)}起；重叠判定为闭区间。",
     "占用不释放不协商；申请与占用首尾相接不算重叠；占用检查在权重/预算之后、互斥仲裁之前。",
     "把占用当可协商资源、相邻日期误判重叠、占用冲突未识别或误伤不重叠申请。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{len(apps)}份申请逐条判定、24坑位分配核验、3页面族预算核验、{len(conflict_losers)}起冲突仲裁、{len(OCC_DEFS)}条占用核验、流量预估三维汇总；计数闭合（申请{len(apps)}=配置{len(configured)}+剔除{len(excluded)}）、族合计=配置总数、预算勾稽差=0；OOXML缓存回读零误差。",
     "配置方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「配置结论总览」B4-B40；「活动申请判定明细」L-AK列。",
     f"配置{len(configured)}+剔除{len(excluded)}={len(apps)}；配置预算{fmt_wan(tot['cfg_budget'])}万+剔除预算{fmt_wan(tot['exc_budget'])}万=申请预算{fmt_wan(tot['all_budget'])}万；容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐申请判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与审批口径交叉核验",
     f"逐申请判定须携带证据位置且与附件03台账一一对应（审批单号SP-2026-0701-XXX）；坑位参数须与附件01台账一致；类型系数与预算上限须与附件02/04一致；占用核验须与附件05一一对应。",
     "证据链是配置结论可审计、可复核的前提；审批状态、坑位参数、类型基准三源交叉验证防止口径漂移。",
     "附件01「资源位台账」、附件03「审批单号/审批人/审批日期」、附件04「活动类型基准」、附件05「既有排期占用」；交付物「活动申请判定明细」AL列与各核验表。",
     f"{len(apps)}份申请证据位置非空率100%；审批单号格式SP-2026-0701-###连续；口径矛盾数=0。",
     "证据位置可采用附件03行号或审批单号等可复核引用方式；基准参数以附件台账为准。",
     "缺失证据位置无法回查、审批状态与台账矛盾未识别、坑位参数引用错误、只给结论不给证据链。"],
    ["配置报告与后续动作建议（加分项）",
     "在完成基础配置外，给出可执行的档期运营建议：让位活动下窗重新申请、低利用坑位补充长尾/品类活动、饱和坑位评估拆分副坑位、族预算超限申请压缩预算或拆分下档期、申请系统前置预算唯一性与窗口校验。",
     "高质量配置不仅完成本次分配，还应把仲裁结果与资源缺口转化为下档期优化输入，降低资源位闲置与冲突返工。",
     "交付物「配置报告与后续动作」「坑位资源分配核验」「页面族预算占比核验」。",
     "至少提出3项可执行建议，且与本次冲突/低利用/超限/饱和数据直接对应。",
     "建议可侧重流程、系统或坑位治理，但不得改变本次已适用的R1-R8规则与预算上限。",
     "泛泛写加强运营、未引用具体坑位/活动/数字、建议绕过互斥或预算约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "搜索与站内流量运营工作流",
    "s3": "配置站内流量资源",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上电商站内流量运营经验，主导过首页/搜索/分类页资源位配置与大促档期排期；熟悉资源位互斥仲裁、页面族预算占比约束、权重区间管理与曝光-点击-GMV流量预估口径，能够把多来源申请台账转化为可审计的Excel配置工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_站内资源位台账与排期总览.xlsx；附件02_站内流量资源配置规则与判定口径.xlsx；附件03_暑期档营销活动申请台账.xlsx；附件04_活动类型基准与流量系数.xlsx；附件05_既有排期占用与预算历史台账.xlsx",
    "long_attach1": "5份附件分别承载24个资源位的页面/层级/基准流量/权重区间/可用窗口、R1-R8配置规则与判定口径、52份活动申请台账、活动类型流量系数与页面族预算约束、7条既有排期占用与预算历史。站内资源配置必须跨附件关联申请台账、坑位参数、规则口径、类型基准和占用清单，缺少任一附件都无法唯一复算准入判定、互斥仲裁、预算锁定或流量预估，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel站内资源位配置方案，内含52份申请的准入/仲裁/预算判定与剔除原因、24坑位分配与排期覆盖核验、3页面族预算锁定核验、4起互斥冲突仲裁明细、7条既有占用核验、流量预估三维汇总和勾稽校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐申请证据链、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "站内流量运营与资源配置专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 配置站内流量资源 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置站内流量资源 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 配置站内流量资源 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {BATCH}（{WIN_START.isoformat()}~{WIN_END.isoformat()}）站内资源位配置：24 个坑位（首页 10/搜索直达 8/分类页 6）承接 52 份营销活动申请，覆盖准入六项规则（R1-R6）、同坑位同时段互斥仲裁（R7）、页面族预算占比约束（R8）、既有排期占用核验与曝光-点击-GMV 流量预估。任务链路为台账索引→准入判定→互斥仲裁→预算锁定→流量预估→坑位覆盖核验→勾稽闭合。

meta 说明：本题为 wave_72 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 申请：{len(apps)} 份（预算池 {D(POOL_YUAN) / D(10000):.0f} 万元）；资质通过 {len(qualified)}、配置 {len(configured)}、剔除 {len(excluded)}。
- 剔除原因：状态 3、页面不匹配 2、品类不匹配 2、排期超窗 2、权重越界 2、单活动预算超限 2、既有占用冲突 2、同坑位冲突 4、页面族预算超限 11。
- 页面族配置：首页 {fam_cfg['首页']}、搜索直达 {fam_cfg['搜索直达']}、分类页 {fam_cfg['分类页']}；锁定预算占比最高 {max_lock_ratio:.6f}、最低 {min_lock_ratio:.6f}，全部达标。
- 坑位：24 坑位中 {sum(1 for v in slot_stats.values() if v['cfg_cnt'] > 0)} 个有配置；饱和 {sum(1 for v in slot_stats.values() if v['verdict'] == '饱和')}、低利用 {sum(1 for v in slot_stats.values() if v['verdict'] == '低利用')}；总体排期覆盖率 {pct6_percent(tot['cfg_days'], 24 * WIN_DAYS)}。
- 流量预估：曝光 {tot['eff_exp']} 次、点击 {tot['clicks']} 次、GMV {fmt_wan(tot['gmv'])} 万元；点击率 {pct6_percent(tot['clicks'], tot['eff_exp'])}。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_站内资源位台账与排期总览.xlsx、附件02_站内流量资源配置规则与判定口径.xlsx、附件03_暑期档营销活动申请台账.xlsx、附件04_活动类型基准与流量系数.xlsx、附件05_既有排期占用与预算历史台账.xlsx
- `deliverables/`（1）：{deliverable_name}（8 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 配置站内流量资源 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置站内流量资源

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 配置站内流量资源 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH} 站内资源位配置：24 坑位（首页10/搜索直达8/分类页6）承接 52 份申请，按 R1-R8 规则完成准入、互斥仲裁、族预算锁定与流量预估，输出可审计 Excel 配置方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**站内资源位配置**（坑位分配+权重+排期+预算约束+冲突仲裁），与同 s2 的 T1/T2 题（搜索词分析：否定词/收割词/品类基准/节省测算）、T3 题（关键词排名周度监控）、T4 题（广告搜索词报告结构化解析与效率归因）**工序不同**：本题不做搜索词质量分析或排名监测，只做站内坑位资源的申请受理、规则仲裁与流量预估。
- 与同 wave P2 的 T6（评估搜索流量转化：UV→点击→成交漏斗与词级归因）、T7（优化商品搜索标题：关键词布局与字符约束）**对象不同**：本题配置的是坑位资源与活动排期，不是流量归因分析或标题优化。
- R1-R6 为合取准入（固定顺序取首个失败原因）；R7 互斥为「更高优先级重叠即让位」的一次性仲裁，不做二次复活；R8 族预算按资质申请优先级序贯锁定，互斥失败不释放额度。
- 恰压线口径：排期/权重/预算边界、相邻不重叠、占用首尾相接均按通过/不冲突处理（闭区间）。

## 关键数字（tmp/stats.json 实算）

- 申请：{len(apps)} 份；资质通过 {len(qualified)}、配置 {len(configured)}、剔除 {len(excluded)}；配置率 {pct6_percent(len(configured), len(apps))}。
- 剔除原因：状态 {reason_cnt['剔除-活动状态']}、页面不匹配 {reason_cnt['剔除-页面不匹配']}、品类不匹配 {reason_cnt['剔除-品类不匹配']}、排期超窗 {reason_cnt['剔除-排期超窗']}、权重越界 {reason_cnt['剔除-权重越界']}、单活动预算超限 {reason_cnt['剔除-预算占比超限']}、既有占用冲突 {reason_cnt['剔除-既有排期冲突']}、同坑位冲突 {len(conflict_losers)}、页面族预算超限 {reason_cnt['剔除-页面预算占比超限']}。
- 页面族：配置 首页 {fam_cfg['首页']}/搜索直达 {fam_cfg['搜索直达']}/分类页 {fam_cfg['分类页']}；锁定预算 {fmt_wan(sum(fam_lock_budget.values()))} 万元，锁定占比 {min_lock_ratio:.6f}~{max_lock_ratio:.6f} 全部达标。
- 坑位：24 坑位有配置 {sum(1 for v in slot_stats.values() if v['cfg_cnt'] > 0)} 个；饱和 {sum(1 for v in slot_stats.values() if v['verdict'] == '饱和')}、低利用 {sum(1 for v in slot_stats.values() if v['verdict'] == '低利用')}；配置天数 {tot['cfg_days']} 天。
- 流量预估：曝光 {tot['eff_exp']} 次、点击 {tot['clicks']} 次、GMV {fmt_wan(tot['gmv'])} 万元；点击率 {pct6_percent(tot['clicks'], tot['eff_exp'])}。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_站内资源位台账与排期总览.xlsx, 附件02_站内流量资源配置规则与判定口径.xlsx, 附件03_暑期档营销活动申请台账.xlsx, 附件04_活动类型基准与流量系数.xlsx, 附件05_既有排期占用与预算历史台账.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8 表：配置结论总览/活动申请判定明细/坑位资源分配核验/页面族预算占比核验/排期互斥与冲突核验/流量预估汇总/既有排期占用台账/配置报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)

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
    doc_path = os.path.join(doc_dir, f"{TID}.md")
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

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY, batch=BATCH,
    generated_date=TODAY,
    window=dict(start=WIN_START.isoformat(), end=WIN_END.isoformat(), days=WIN_DAYS),
    plan_freeze=PLAN_FREEZE.isoformat(), apply_deadline=APPLY_DEADLINE.isoformat(),
    report_date=REPORT_DATE.isoformat(), go_live=GO_LIVE.isoformat(),
    scenario="站内资源位配置：24坑位（首页10/搜索直达8/分类页6）×52份申请，准入R1-R6+互斥R7+族预算R8+流量预估",
    budget=dict(pool_yuan=POOL_YUAN,
                family_caps={f: float(FAMILY_CAP_RATIO[f]) for f in FAMILY_CAP_RATIO},
                family_cap_yuan={f: float(D(POOL_YUAN) * FAMILY_CAP_RATIO[f]) for f in FAMILY_CAP_RATIO},
                type_caps={c: float(TYPES[c][1]) for c in TYPES},
                type_cap_yuan={c: float(D(POOL_YUAN) * TYPES[c][1]) for c in TYPES}),
    slots=dict(total=len(SLOT_DEFS),
               per_page={p: sum(1 for s in SLOT_DEFS if s[1] == p) for p in ["首页", "搜索直达", "分类页"]},
               per_code={s[0]: SLOT_BY_CODE[s[0]]["wdays"] for s in SLOT_DEFS}),
    applications=dict(
        total=len(apps), qualified=len(qualified), configured=len(configured), excluded=len(excluded),
        configured_rate=pct6_ratio(len(configured), len(apps)),
        excluded_rate=pct6_ratio(len(excluded), len(apps)),
        per_family_configured=dict(fam_cfg),
        reason_counts=dict(reason_cnt),
        conflict_losers=[a["code"] for a in conflict_losers],
        budget_family_losers=[a["code"] for a in excluded if a["reason"] == "剔除-页面预算占比超限"],
    ),
    family_budget=dict(
        rows=[dict(fam=r["fam"], cap_yuan=float(r["cap"]), q_cnt=r["q_cnt"],
                   q_budget_yuan=float(r["q_budget"]), lock_cnt=r["lock_cnt"],
                   lock_budget_yuan=float(r["lock_budget"]), lock_ratio=float(r["lock_ratio"]),
                   cfg_cnt=r["cfg_cnt"], cfg_budget_yuan=float(r["cfg_budget"]),
                   verdict=r["verdict"]) for r in fam_rows_calc],
        locked_total_yuan=float(q2(sum(fam_lock_budget.values()))),
        configured_total_yuan=float(tot["cfg_budget"]),
        max_lock_ratio=max_lock_ratio, min_lock_ratio=min_lock_ratio,
        all_within_cap=all(fam_lock_budget[f] <= D(POOL_YUAN) * FAMILY_CAP_RATIO[f] for f in FAMILY_CAP_RATIO),
    ),
    slots_stats=dict(
        with_config=sum(1 for v in slot_stats.values() if v["cfg_cnt"] > 0),
        saturated=[k for k, v in slot_stats.items() if v["verdict"] == "饱和"],
        normal=[k for k, v in slot_stats.items() if v["verdict"] == "正常"],
        low=[k for k, v in slot_stats.items() if v["verdict"] == "低利用"],
        total_config_days=tot["cfg_days"], total_available_days=24 * WIN_DAYS,
        coverage=pct6_ratio(tot["cfg_days"], 24 * WIN_DAYS),
        per_slot={k: dict(cfg_cnt=v["cfg_cnt"], days=v["days"], coverage=v["cov"],
                         verdict=v["verdict"], conf_loss=v["conf_loss"]) for k, v in slot_stats.items()},
    ),
    occupancy=dict(total=len(OCC_DEFS), conflicts=len(occ_viction),
                   victim_ids=[a["code"] for a, _ in occ_viction]),
    traffic=dict(
        eff_exposure=int(tot["eff_exp"]), est_clicks=int(tot["clicks"]), est_gmv=float(tot["gmv"]),
        ctr=pct6_ratio(tot["clicks"], tot["eff_exp"]),
        aov=float(q2(tot["gmv"] / tot["clicks"])),
        per_family={f: dict(cfg_cnt=fam_cfg[f],
                            exp=int(sum(a["eff_exp"] for a in configured if fam_of(a) == f)),
                            clicks=int(sum(a["est_click"] for a in configured if fam_of(a) == f)),
                            gmv=float(sum(a["est_gmv"] for a in configured if fam_of(a) == f)))
                    for f in FAMILY_CAP_RATIO},
        per_type={t: dict(cfg_cnt=type_cfg_cnt[t],
                          exp=int(sum(a["eff_exp"] for a in configured if a["tname"] == t)),
                          clicks=int(sum(a["est_click"] for a in configured if a["tname"] == t)),
                          gmv=float(sum(a["est_gmv"] for a in configured if a["tname"] == t)))
                  for t in ["大促", "上新", "清仓", "会员日", "内容种草"]},
    ),
    financial=dict(
        all_budget_yuan=float(tot["all_budget"]), configured_budget_yuan=float(tot["cfg_budget"]),
        excluded_budget_yuan=float(tot["exc_budget"]),
        closure_diff=float(q2(tot["cfg_budget"] + tot["exc_budget"] - tot["all_budget"])),
    ),
    boundary_cases=dict(
        schedule_equals_window="HD-009/HD-024排期=坑位可用窗口边界判通过",
        weight_equals_bound="HD-030权重=CT03下限0.50、HD-019权重=SE03上限0.90判通过",
        budget_equals_type_cap="HD-005预算=内容种草类型上限25.2万判通过",
        family_prefix_equals_cap="HD-032族预算前缀=分类页上限123.2万恰等于判通过",
        adjacent_no_overlap="HD-001/HD-010等同坑位首尾相接不算重叠",
        occupancy_adjacent="既有占用与申请首尾相接不算冲突",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name, attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        code=a["code"], name=a["name"], type=a["tname"], cat=a["cat"], page=a["page"],
        slot=a["slot"], slot_name=a["slot_d"]["name"], start=a["start"].isoformat(),
        end=a["end"].isoformat(), days=a["days"], budget_yuan=float(a["budget"]),
        weight=float(a["weight"]), status=a["status"], qualified=a["qualified"],
        q_reason=a["q_reason"], conflict=a["conflict"], budget_fail=a["budget_fail"],
        final=a["final"], reason=a["reason"], conf_weight=float(a["conf_w"]),
        eff_exp=float(a["eff_exp"]), est_clicks=int(a["est_click"]), est_gmv=float(a["est_gmv"]),
    ) for a in apps],
    assertions=dict(
        apps_is_52=len(apps) == 52,
        slots_is_24=len(SLOT_DEFS) == 24,
        qualified_is_37=len(qualified) == 37,
        configured_is_22=len(configured) == 22,
        excluded_is_30=len(excluded) == 30,
        budgets_unique=len(set(budgets)) == len(budgets),
        closure_apps=len(configured) + len(excluded) == len(apps),
        closure_families=sum(fam_cfg.values()) == len(configured),
        closure_budget=q2(tot["cfg_budget"] + tot["exc_budget"]) == q2(tot["all_budget"]),
        conflict_count_is_4=len(conflict_losers) == 4,
        budget_family_count_is_11=reason_cnt["剔除-页面预算占比超限"] == 11,
        hard_fail_count_is_15=sum(reason_cnt[k] for k in reason_cnt if k.startswith("剔除-") and k not in ("剔除-同坑位同时段冲突", "剔除-页面预算占比超限")) == 15,
        slot_pairwise_no_overlap=all(
            not overlap(x["start"], x["end"], y["start"], y["end"])
            for lst in slot_cfg.values() for i, x in enumerate(lst) for y in lst[i + 1:]),
        slot_days_within_window=all(
            sum(x["days"] for x in lst) <= SLOT_BY_CODE[sc]["wdays"] for sc, lst in slot_cfg.items()),
        family_lock_within_cap=all(
            fam_lock_budget[f] <= D(POOL_YUAN) * FAMILY_CAP_RATIO[f] for f in FAMILY_CAP_RATIO),
        configured_budget_within_lock=all(
            fam_cfg_budget[f] <= fam_lock_budget[f] for f in FAMILY_CAP_RATIO),
        occupancy_conflicts_is_2=len(occ_viction) == 2,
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
    "apps": len(apps), "qualified": len(qualified), "configured": len(configured),
    "excluded": len(excluded),
    "conflict": [a["code"] for a in conflict_losers],
    "fam_cfg": dict(fam_cfg),
    "traffic": {"exp": int(tot["eff_exp"]), "clicks": int(tot["clicks"]), "gmv": float(tot["gmv"])},
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
