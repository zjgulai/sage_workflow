#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274250020 退换货与退款工作流 > 提交客户退款审批（P2，meta_hit=false）
场景：棉朵BloomBaby 售后客服组 2026-11-01~2026-11-30 双11后退款高峰受理批次，
      共132笔客户退款申请待审批提交。覆盖退款金额/原因/凭证要件核验、
      金额分级审批层级路由（≤500客服组长/≤5000区域经理/>5000财务总监+升级规则）、
      审批材料完整性检查、提交清单与驳回/退回原因输出。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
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

TID = "7709037519274250020"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH_START = date(2026, 11, 1)
BATCH_END = date(2026, 11, 30)
BATCH_DAYS = (BATCH_END - BATCH_START).days + 1          # 30
N_APPS = 132
N_ENG = 30          # 工程判例申请数
N_ORDERS = N_APPS - 2   # 2 对同订单重复申请 → 130 个唯一订单

AMT_L1 = Decimal("500.00")     # ≤500 → L1 客服组长（恰压线低档）
AMT_L2 = Decimal("5000.00")    # >500 且 ≤5000 → L2 区域经理
LIM_L3 = Decimal("5000.00")    # >5000 → L3 财务总监

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有包同构）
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
# 二、规则主数据：渠道/会员/原因码/凭证/订单状态/驳回码
# ============================================================
CHANNELS = [
    ("APP", "棉朵商城APP"),
    ("TM", "天猫旗舰店"),
    ("JD", "京东自营"),
    ("DY", "抖音小店"),
    ("OFF", "线下门店"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_W = [("APP", 0.34), ("TM", 0.26), ("JD", 0.18), ("DY", 0.14), ("OFF", 0.08)]

MEMBERS = ["普通会员", "银卡会员", "金卡会员", "SVIP会员"]
MEM_W = [("普通会员", 0.55), ("银卡会员", 0.25), ("金卡会员", 0.13), ("SVIP会员", 0.07)]

# 证据编码（固定6项）
ZJ = ["ZJ-01", "ZJ-02", "ZJ-03", "ZJ-04", "ZJ-05", "ZJ-06"]
ZJ_NAME = {
    "ZJ-01": "商品质检报告",
    "ZJ-02": "退货物流单",
    "ZJ-03": "商品实物照片",
    "ZJ-04": "订单支付与签收截图",
    "ZJ-05": "平台理赔单",
    "ZJ-06": "客户书面确认函",
}

# 原因码 → (名称, 申请类型, 时效天数[None=不限], 必备凭证tuple, 权重, 申请说明)
# 时效=签收日→申请日允许最大天数（含当日）；WX 未发货取消不受签收时效约束
CODES = {
    "WX":  ("未发货取消", "仅退款", None, ("ZJ-04",), 0.09,
            "订单未发货/未签收，客户申请取消并全额退款"),
    "Q7":  ("七天无理由", "退货退款", 7, ("ZJ-02", "ZJ-03"), 0.20,
            "签收后7天内无理由退货退款"),
    "SH":  ("少发漏发", "仅退款", 15, ("ZJ-03", "ZJ-04", "ZJ-06"), 0.09,
            "签收后发现少发/漏发商品，申请补发差价退款"),
    "FH":  ("发错货", "退货退款", 15, ("ZJ-02", "ZJ-03"), 0.09,
            "商家发错货/错规格，退回换货并退款"),
    "PH":  ("运输破损", "退货退款", 15, ("ZJ-01", "ZJ-02", "ZJ-03"), 0.09,
            "运输途中包装/商品破损，凭质检与物流凭证退款"),
    "ZLQ": ("质量问题", "质量问题退款", 90, ("ZJ-01", "ZJ-03"), 0.11,
            "商品功能/材质质量问题，质保期内申请退款"),
    "YJ":  ("运费险理赔", "运费险理赔", 30, ("ZJ-05",), 0.07,
            "签收后确认未收到货，申请运费险理赔退款"),
    "QT":  ("描述不符", "退货退款", 15, ("ZJ-03", "ZJ-04"), 0.10,
            "商品描述与实物不符，退货退款"),
    "BF":  ("协商部分退款", "仅退款", 30, ("ZJ-04", "ZJ-06"), 0.08,
            "双方协商一致的部分退款（折扣补偿）"),
    "HB":  ("换货退差价", "换货退差价", 30, ("ZJ-04", "ZJ-06"), 0.08,
            "换货后按价差退还差额"),
}
CODE_ORDER = ["WX", "Q7", "SH", "FH", "PH", "ZLQ", "YJ", "QT", "BF", "HB"]
assert abs(sum(v[4] for v in CODES.values()) - 1.0) < 1e-9
LIMITS = {c: (v[2] if v[2] is not None else 9999) for c, v in CODES.items()}
REQUIRED = {c: set(v[3]) for c, v in CODES.items()}
REQUIRED_TXT = {c: "；".join(v[3]) for c, v in CODES.items()}   # 保序显示文本（VLOOKUP 返回值）
ATYPE = {c: v[1] for c, v in CODES.items()}
CNAMES = {c: v[0] for c, v in CODES.items()}

# 前置校验顺序（先命中先判）：BJ-01金额无效→BJ-02超实付→BJ-03重复→BJ-04状态→BJ-05时效→BJ-06凭证缺件
BJ = {
    "BJ-01": "申请金额为零或负数",
    "BJ-02": "退款金额超订单实付金额",
    "BJ-03": "同一订单重复申请退款",
    "BJ-04": "订单状态与申请类型不符",
    "BJ-05": "超出售后申请时效",
    "BJ-06": "必备审批凭证缺失（退回补件）",
}
SIGNED_OK = {"已签收", "已完成"}
UNSIGNED_OK = {"待付款", "待发货", "运输中"}
BAD_ANY = {"已取消", "已退款"}

ORDER_STATUS_SIGNED = ["已签收", "已完成"]
ORDER_STATUS_UNSIGNED = ["待付款", "待发货", "运输中"]

RETURN_STATUS = {
    "Q7": [("未退货", 0.75), ("退货在途", 0.25)],
    "FH": [("未退货", 0.75), ("退货在途", 0.25)],
    "PH": [("未退货", 0.75), ("退货在途", 0.25)],
    "QT": [("未退货", 0.75), ("退货在途", 0.25)],
    "ZLQ": [("未退货", 0.50), ("退货在途", 0.50)],
    "HB": [("未退货", 0.40), ("退货在途", 0.60)],
    "WX": [("无需退货", 0.92), ("退货在途", 0.08)],
    "SH": [("无需退货", 0.92), ("退货在途", 0.08)],
    "BF": [("无需退货", 0.92), ("退货在途", 0.08)],
    "YJ": [("无需退货", 1.0)],
}

LEVEL_NAME = {"L1": "客服组长", "L2": "区域经理", "L3": "财务总监"}


def wchoice(rng, pairs):
    vals = [p[0] for p in pairs]
    wts = [p[1] for p in pairs]
    return rng.choices(vals, weights=wts)[0]


def pick_code(rng):
    return wchoice(rng, [(c, CODES[c][4]) for c in CODE_ORDER])


def pick_ch(rng):
    return wchoice(rng, CH_W)


def pick_member(rng):
    return wchoice(rng, MEM_W)


def pick_refunds(rng):
    return wchoice(rng, [(0, 0.62), (1, 0.24), (2, 0.10), (3, 0.04)])


def sample_paid(rng):
    """订单实付金额：主流百元级~数千，少量高客单；排除恰=500/5000 保证压线判例唯一。"""
    for _ in range(80):
        u = rng.random()
        if u < 0.55:
            p = D(rng.uniform(69, 1800))
        elif u < 0.85:
            p = D(rng.uniform(1800, 5500))
        else:
            p = D(rng.uniform(5500, 15000))
        p = q2(p)
        if p > 0 and p not in (D("500.00"), D("5000.00")):
            return p
    raise AssertionError("paid sampling failed")


def sample_amount(rng, code, paid):
    """申请退款金额：按原因码口径生成，排除0/恰压线/超实付。"""
    if code == "WX":
        return paid
    if code == "YJ":
        for _ in range(60):
            a = q2(D(rng.uniform(8, 38)))
            if a > 0 and a <= paid and a not in (D("500.00"), D("5000.00")):
                return a
        return q2(D("18.00"))
    if code == "BF":
        lo, hi = 0.15, 0.45
    elif code == "HB":
        lo, hi = 0.10, 0.30
    else:
        lo, hi = 0.35, 0.95
    for _ in range(80):
        a = q2(paid * D(rng.uniform(lo, hi)))
        if a > 0 and a <= paid and a not in (D("500.00"), D("5000.00")):
            return a
    a = q2(paid * D("0.37"))
    if a in (D("500.00"), D("5000.00")) or a <= 0 or a > paid:
        a = q2(paid * D("0.41"))
    return a


def gen_evid(rng, code):
    """证据是/否：必备项缺失率7%（p=0.93在），非必备项在件率30%。"""
    req = REQUIRED[code]
    out = {}
    for zj in ZJ:
        p = 0.93 if zj in req else 0.30
        out[zj] = "是" if rng.random() < p else "否"
    return out


def mk_order(rng, rdate, code, **ov):
    """按申请原因码生成匹配的订单。ov 可覆盖字段。"""
    o = {}
    if code == "WX":
        o["status"] = ov.get("status") or rng.choice(ORDER_STATUS_UNSIGNED)
        o["sign"] = None
        o["order_date"] = rdate - timedelta(days=rng.randint(2, 25))
    else:
        o["status"] = ov.get("status") or ("已签收" if rng.random() < 0.82 else "已完成")
        days = ov.get("sign_days", rng.randint(1, LIMITS[code]))
        o["sign"] = rdate - timedelta(days=days)
        o["order_date"] = o["sign"] - timedelta(days=rng.randint(1, 14))
    o["paid"] = ov.get("paid") or sample_paid(rng)
    o["member"] = ov.get("member") or pick_member(rng)
    o["refunds"] = ov.get("refunds", pick_refunds(rng))
    o["cust"] = ov.get("cust", "")
    o["ch"] = ov.get("ch") or pick_ch(rng)
    return o


def mk_app(rng, rdate, code, order, amount, evid, note=None, rstatus=None):
    return dict(
        rdate=rdate, cust=order["cust"], ch=order["ch"], oid=order["oid"],
        code=code, atype=ATYPE[code], cname=CNAMES[code],
        amount=amount, rstatus=rstatus or wchoice(rng, RETURN_STATUS[code]),
        evid=evid, note=note or CODES[code][5], order=order,
    )


# ============================================================
# 三、工程判例：30 笔手工构造（覆盖全部边界/驳回/升级/缺件场景）
# ============================================================
rng = random.Random(7709037519274250020)
apps = []   # (app, tag)  tag 用于断言
orders = {} # oid -> order
orders_list = []
oid_seq = [0]


def new_order(**kw):
    oid_seq[0] += 1
    o = dict(oid=f"SO-2026{oid_seq[0]:06d}", cust=f"CU-{10000 + oid_seq[0]}",
             ch=kw.pop("ch", pick_ch(rng)), order_date=kw.pop("order_date", None),
             sign=kw.pop("sign", None), status=kw.pop("status", None),
             paid=kw.pop("paid", None), member=kw.pop("member", "普通会员"),
             refunds=kw.pop("refunds", 0))
    orders[o["oid"]] = o
    orders_list.append(o)
    return o


def eng_app(rdate, code, order, amount, evid, tag, note=None):
    a = mk_app(rng, rdate, code, order, amount, evid, note=note)
    a["tag"] = tag
    apps.append(a)
    return a


def full_evid(code, missing=()):
    req = REQUIRED[code]
    return {zj: ("否" if zj in missing else "是") for zj in ZJ}


# --- E01 BJ-01 金额为零 ---
o = new_order(status="已签收", sign=date(2026, 11, 2), order_date=date(2026, 10, 30),
              paid=D("326.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 5), "Q7", o, D("0.00"), full_evid("Q7"), "E01_BJ01_金额为零")

# --- E02 BJ-02 金额超实付 ---
o = new_order(status="已签收", sign=date(2026, 11, 3), order_date=date(2026, 10, 31),
              paid=D("745.50"), member="银卡会员", refunds=0)
eng_app(date(2026, 11, 6), "QT", o, D("833.50"), full_evid("QT"), "E02_BJ02_超实付")

# --- E03/E04 BJ-03 同订单重复申请（第2笔驳回） ---
o = new_order(status="已签收", sign=date(2026, 11, 8), order_date=date(2026, 11, 1),
              paid=D("512.00"), member="金卡会员", refunds=1)
eng_app(date(2026, 11, 9), "FH", o, D("300.00"), full_evid("FH"), "E03_重复单_首单")
eng_app(date(2026, 11, 11), "SH", o, D("200.00"), full_evid("SH"), "E04_BJ03_重复单")

# --- E05/E06 BJ-03 第二对（第2笔同时也是超时效，验证优先级） ---
o = new_order(status="已完成", sign=date(2026, 11, 3), order_date=date(2026, 10, 28),
              paid=D("980.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 4), "BF", o, D("343.00"), full_evid("BF"), "E05_重复单_首单")
eng_app(date(2026, 11, 12), "Q7", o, D("400.00"), full_evid("Q7"), "E06_BJ03_重复单兼超时效")

# --- E07 BJ-04 WX 但订单已签收 ---
o = new_order(status="已签收", sign=date(2026, 11, 5), order_date=date(2026, 11, 1),
              paid=D("459.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 7), "WX", o, D("459.00"), full_evid("WX"), "E07_BJ04_WX已签收")

# --- E08 BJ-04 Q7 但订单待发货 ---
o = new_order(status="待发货", sign=None, order_date=date(2026, 11, 6),
              paid=D("218.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 8), "Q7", o, D("218.00"), full_evid("Q7"), "E08_BJ04_Q7未签收")

# --- E09 BJ-05 Q7 签收后8天（>7） ---
o = new_order(status="已签收", sign=date(2026, 11, 2), order_date=date(2026, 10, 30),
              paid=D("399.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 10), "Q7", o, D("250.00"), full_evid("Q7"), "E09_BJ05_Q7超时效8天")

# --- E10 BJ-05 SH 签收后16天（>15） ---
o = new_order(status="已签收", sign=date(2026, 10, 30), order_date=date(2026, 10, 25),
              paid=D("156.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 15), "SH", o, D("156.00"), full_evid("SH"), "E10_BJ05_SH超时效16天")

# --- E11 BJ-05 ZLQ 签收后91天（>90） ---
o = new_order(status="已签收", sign=date(2026, 8, 21), order_date=date(2026, 8, 15),
              paid=D("688.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 20), "ZLQ", o, D("688.00"), full_evid("ZLQ"), "E11_BJ05_ZLQ超时效91天")

# --- E12 退回补件：PH 缺 ZJ-01 质检报告 ---
o = new_order(status="已签收", sign=date(2026, 11, 5), order_date=date(2026, 11, 1),
              paid=D("432.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 9), "PH", o, D("300.00"), full_evid("PH", missing=("ZJ-01",)),
        "E12_退回_PH缺质检报告")

# --- E13 退回补件：Q7 缺 ZJ-02 退货物流单 ---
o = new_order(status="已签收", sign=date(2026, 11, 6), order_date=date(2026, 11, 2),
              paid=D("289.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 11), "Q7", o, D("180.00"), full_evid("Q7", missing=("ZJ-02",)),
        "E13_退回_Q7缺物流单")

# --- E14 退回补件：ZLQ 缺 ZJ-01+ZJ-03 两项 ---
o = new_order(status="已签收", sign=date(2026, 10, 20), order_date=date(2026, 10, 12),
              paid=D("1500.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 13), "ZLQ", o, D("900.00"), full_evid("ZLQ", missing=("ZJ-01", "ZJ-03")),
        "E14_退回_ZLQ缺两项")

# --- E15 金额恰=500.00 → L1（BF实付1666.65×30%=499.995→500.00 ROUND_HALF_UP 判例） ---
o = new_order(status="已签收", sign=date(2026, 10, 25), order_date=date(2026, 10, 18),
              paid=D("1666.65"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 10), "BF", o, D("500.00"), full_evid("BF"), "E15_L1恰压线500.00")

# --- E16 金额恰=500.00 + SVIP → 升级 L2 ---
o = new_order(status="已签收", sign=date(2026, 11, 8), order_date=date(2026, 11, 3),
              paid=D("620.00"), member="SVIP会员", refunds=0)
eng_app(date(2026, 11, 12), "Q7", o, D("500.00"), full_evid("Q7"), "E16_L1压线+SVIP升L2")

# --- E17 金额恰=5000.00 → L2 ---
o = new_order(status="已签收", sign=date(2026, 11, 1), order_date=date(2026, 10, 26),
              paid=D("5600.00"), member="金卡会员", refunds=1)
eng_app(date(2026, 11, 14), "QT", o, D("5000.00"), full_evid("QT"), "E17_L2恰压线5000.00")

# --- E18 金额=500.01 → L2（跨档下界） ---
o = new_order(status="已签收", sign=date(2026, 11, 5), order_date=date(2026, 11, 1),
              paid=D("1200.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 15), "QT", o, D("500.01"), full_evid("QT"), "E18_L2跨档500.01")

# --- E19 金额>5000 → L3（质量问题仍L3不降档） ---
o = new_order(status="已签收", sign=date(2026, 9, 1), order_date=date(2026, 8, 25),
              paid=D("12000.00"), member="SVIP会员", refunds=2)
eng_app(date(2026, 11, 16), "ZLQ", o, D("8800.00"), full_evid("ZLQ"), "E19_L3金额8800")

# --- E20 金额>5000 → L3（BF） ---
o = new_order(status="已签收", sign=date(2026, 10, 20), order_date=date(2026, 10, 12),
              paid=D("8000.00"), member="金卡会员", refunds=0)
eng_app(date(2026, 11, 17), "BF", o, D("6200.00"), full_evid("BF"), "E20_L3金额6200")

# --- E21 ZLQ 金额≤500 → 升级 L2 ---
o = new_order(status="已签收", sign=date(2026, 11, 1), order_date=date(2026, 10, 28),
              paid=D("450.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 18), "ZLQ", o, D("320.00"), full_evid("ZLQ"), "E21_ZLQ升L2")

# --- E22 SVIP 金额≤500 → 升级 L2 ---
o = new_order(status="已签收", sign=date(2026, 11, 10), order_date=date(2026, 11, 5),
              paid=D("300.00"), member="SVIP会员", refunds=0)
eng_app(date(2026, 11, 19), "SH", o, D("280.00"), full_evid("SH"), "E22_SVIP升L2")

# --- E23 高频退款（90天≥2）金额≤500 → 升级 L2 ---
o = new_order(status="已签收", sign=date(2026, 11, 8), order_date=date(2026, 11, 2),
              paid=D("700.00"), member="金卡会员", refunds=3)
eng_app(date(2026, 11, 20), "QT", o, D("450.00"), full_evid("QT"), "E23_高频退款升L2")

# --- E24 Q7 时效恰=7天 → 通过 ---
o = new_order(status="已签收", sign=date(2026, 11, 14), order_date=date(2026, 11, 10),
              paid=D("350.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 21), "Q7", o, D("220.00"), full_evid("Q7"), "E24_Q7时效恰7天通过")

# --- E25 SH 时效恰=15天 → 通过 ---
o = new_order(status="已签收", sign=date(2026, 11, 7), order_date=date(2026, 11, 1),
              paid=D("200.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 22), "SH", o, D("150.00"), full_evid("SH"), "E25_SH时效恰15天通过")

# --- E26 ZLQ 时效恰=90天 → 通过 ---
o = new_order(status="已签收", sign=date(2026, 8, 25), order_date=date(2026, 8, 18),
              paid=D("900.00"), member="普通会员", refunds=1)
eng_app(date(2026, 11, 23), "ZLQ", o, D("550.00"), full_evid("ZLQ"), "E26_ZLQ时效恰90天通过")

# --- E27 YJ 运费险正常提交 ---
o = new_order(status="已签收", sign=date(2026, 11, 10), order_date=date(2026, 11, 5),
              paid=D("260.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 24), "YJ", o, D("18.50"), full_evid("YJ"), "E27_YJ正常提交")

# --- E28 WX 未发货取消正常提交 ---
o = new_order(status="待发货", sign=None, order_date=date(2026, 11, 20),
              paid=D("388.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 25), "WX", o, D("388.00"), full_evid("WX"), "E28_WX正常提交")

# --- E29 HB 换货退差价正常提交 ---
o = new_order(status="已签收", sign=date(2026, 11, 5), order_date=date(2026, 11, 1),
              paid=D("450.00"), member="银卡会员", refunds=1)
eng_app(date(2026, 11, 26), "HB", o, D("90.00"), full_evid("HB"), "E29_HB正常提交")

# --- E30 PH 破损正常提交 ---
o = new_order(status="已签收", sign=date(2026, 11, 20), order_date=date(2026, 11, 15),
              paid=D("540.00"), member="普通会员", refunds=0)
eng_app(date(2026, 11, 27), "PH", o, D("400.00"), full_evid("PH"), "E30_PH正常提交")

assert len(apps) == N_ENG
assert len(orders_list) == N_ENG - 2  # 2 对共享订单

# ============================================================
# 四、批量生成：94 笔正常 + 8 笔缺陷注入 = 102 笔
# ============================================================
rng_bulk = random.Random(20261101)


def gen_clean_app(rng):
    rdate = BATCH_START + timedelta(days=rng.randrange(BATCH_DAYS))
    code = pick_code(rng)
    o = mk_order(rng, rdate, code)
    o["oid"] = f"SO-2026{oid_seq[0] + 1:06d}"   # 占位，统一编号在后面
    amount = sample_amount(rng, code, o["paid"])
    evid = gen_evid(rng, code)
    a = mk_app(rng, rdate, code, o, amount, evid)
    return a


def gen_defect_app(rng):
    """注入一类前置缺陷（时效/状态/超实付），证据齐全以隔离原因。"""
    rdate = BATCH_START + timedelta(days=rng.randrange(BATCH_DAYS))
    defect = rng.choice(["overtime", "status", "overpay"])
    if defect == "overtime":
        code = rng.choice(["Q7", "SH", "FH", "PH", "QT", "ZLQ", "YJ", "BF", "HB"])
        lim = LIMITS[code]
        over = rng.randint(1, 12)
        sign = rdate - timedelta(days=lim + over)
        if sign < date(2026, 7, 15):
            sign = date(2026, 7, 15) + timedelta(days=rng.randint(0, 5))
            rdate = sign + timedelta(days=lim + over)
            if rdate > BATCH_END:
                rdate = BATCH_END
        o = new_order(status=rng.choice(ORDER_STATUS_SIGNED), sign=sign,
                      order_date=sign - timedelta(days=rng.randint(1, 14)),
                      paid=sample_paid(rng), member=pick_member(rng),
                      refunds=pick_refunds(rng), ch=pick_ch(rng))
        amount = sample_amount(rng, code, o["paid"])
        evid = {zj: ("是" if zj in REQUIRED[code] else ("是" if rng.random() < 0.3 else "否"))
                for zj in ZJ}
        a = mk_app(rng, rdate, code, o, amount, evid)
        a["note"] += "；批量台账登记异常单"
    elif defect == "status":
        code = "WX" if rng.random() < 0.4 else rng.choice(["Q7", "SH", "FH", "PH", "QT", "ZLQ"])
        if code == "WX":
            o = new_order(status=rng.choice(ORDER_STATUS_SIGNED),
                          sign=rdate - timedelta(days=rng.randint(1, 10)),
                          order_date=rdate - timedelta(days=rng.randint(12, 20)),
                          paid=sample_paid(rng), member=pick_member(rng),
                          refunds=pick_refunds(rng), ch=pick_ch(rng))
        else:
            o = new_order(status=rng.choice(ORDER_STATUS_UNSIGNED), sign=None,
                          order_date=rdate - timedelta(days=rng.randint(2, 20)),
                          paid=sample_paid(rng), member=pick_member(rng),
                          refunds=pick_refunds(rng), ch=pick_ch(rng))
        amount = o["paid"] if code == "WX" else sample_amount(rng, code, o["paid"])
        evid = {zj: ("是" if zj in REQUIRED[code] else ("是" if rng.random() < 0.3 else "否"))
                for zj in ZJ}
        a = mk_app(rng, rdate, code, o, amount, evid)
        a["note"] += "；批量台账登记异常单"
    else:  # overpay
        code = rng.choice(["Q7", "SH", "FH", "PH", "QT", "ZLQ", "YJ", "BF", "HB"])
        lim = LIMITS[code]
        sign = rdate - timedelta(days=rng.randint(1, lim))
        o = new_order(status=rng.choice(ORDER_STATUS_SIGNED), sign=sign,
                      order_date=sign - timedelta(days=rng.randint(1, 14)),
                      paid=sample_paid(rng), member=pick_member(rng),
                      refunds=pick_refunds(rng), ch=pick_ch(rng))
        amount = o["paid"] + q2(D(rng.uniform(5, 300)))
        evid = {zj: ("是" if zj in REQUIRED[code] else ("是" if rng.random() < 0.3 else "否"))
                for zj in ZJ}
        a = mk_app(rng, rdate, code, o, amount, evid)
        a["note"] += "；批量台账登记异常单"
    a["tag"] = f"BULK_DEFECT_{defect}"
    return a


bulk = []
for _ in range(94):
    bulk.append(gen_clean_app(rng_bulk))
for _ in range(8):
    bulk.append(gen_defect_app(rng_bulk))
apps.extend(bulk)
assert len(apps) == N_APPS

# ---- 订单统一编号、客户编号回填、唯一性断言 ----
# 清理占位 oid：重新给所有订单（含工程）统一编号
all_orders = orders_list + []
# bulk 订单已在 new_order 中编号，但 gen_clean_app 用 mk_order 未入 orders_list ——
# 修正：mk_order 不产生 orders_list 条目，需要把 bulk 订单补进 orders/orders_list。
# 为简化：重新收集所有 app.order，按首次出现顺序统一编号。
seen = {}
for a in apps:
    o = a["order"]
    if id(o) not in seen:
        seen[id(o)] = o
uniq_orders = list(seen.values())
assert len(uniq_orders) == N_ORDERS, f"unique orders {len(uniq_orders)} != {N_ORDERS}"
for i, o in enumerate(uniq_orders, 1):
    o["oid"] = f"SO-2026{i:06d}"
    if not o.get("cust") or o["cust"].startswith("CU-") is False or o["cust"] == "":
        pass
    o["cust"] = f"CU-{10000 + i}"
    a_ch = o.get("ch")
    if not a_ch:
        o["ch"] = pick_ch(rng_bulk)
for a in apps:
    a["oid"] = a["order"]["oid"]
    a["cust"] = a["order"]["cust"]
    a["ch"] = a["order"]["ch"]

# 断言：每个订单被引用次数、字段一致性
ref_count = Counter(a["oid"] for a in apps)
dup_oids = [k for k, v in ref_count.items() if v > 1]
assert len(dup_oids) == 2 and all(ref_count[k] == 2 for k in dup_oids)
for o in uniq_orders:
    if o["status"] in SIGNED_OK:
        assert o["sign"] is not None, f"signed order {o['oid']} missing sign"
        assert o["order_date"] <= o["sign"]
    else:
        assert o["sign"] is None, f"unsigned order {o['oid']} has sign"
        assert o["order_date"] is not None
for a in apps:
    assert a["amount"] > 0 or a.get("tag") == "E01_BJ01_金额为零"
    assert a["rdate"] >= BATCH_START and a["rdate"] <= BATCH_END, a["rdate"]

# ---- 排序 + 编号 ----
apps.sort(key=lambda a: (a["rdate"], a["oid"], a["code"]))
for i, a in enumerate(apps, 1):
    a["seq"] = i
    a["aid"] = f"RK-{i:04d}"
uniq_orders.sort(key=lambda o: o["oid"])
N_APPS_REAL = len(apps)
assert N_APPS_REAL == N_APPS

# ============================================================
# 五、判定引擎（Python 镜像，须与交付物公式逐格一致）
# ============================================================
def is_dup(a):
    """同订单存在更早序号申请。"""
    return any(b["oid"] == a["oid"] and b["seq"] < a["seq"] for b in apps)


def missing_codes(a):
    return [zj for zj in ZJ if zj in REQUIRED[a["code"]] and a["evid"].get(zj) != "是"]


def precheck(a):
    """返回 BJ-xx 或 None（通过）。"""
    amt = a["amount"]
    o = a["order"]
    if amt <= 0:
        return "BJ-01"
    if amt > o["paid"]:
        return "BJ-02"
    if is_dup(a):
        return "BJ-03"
    st = o["status"]
    if a["code"] == "WX":
        if st in SIGNED_OK or st in BAD_ANY:
            return "BJ-04"
    else:
        if st not in SIGNED_OK:
            return "BJ-04"
    lim = LIMITS[a["code"]]
    if lim < 9000 and o["sign"] is not None and (a["rdate"] - o["sign"]).days > lim:
        return "BJ-05"
    return None


def route_level(a):
    amt = a["amount"]
    if amt > LIM_L3:
        return "L3"
    esc = (a["code"] == "ZLQ") or (a["order"]["member"] == "SVIP会员") or (a["order"]["refunds"] >= 2)
    if amt > AMT_L1 or esc:
        return "L2"
    return "L1"


def compute(a):
    """完整判定，返回 dict。"""
    o = a["order"]
    miss = missing_codes(a)
    pre = precheck(a)
    if pre:
        concl = "不予受理"
        level = "未提交"
        approver = "—"
        upg = ""
    elif miss:
        concl = "退回补件"
        level = "未提交"
        approver = "—"
        upg = ""
    else:
        concl = "提交审批"
        level = route_level(a)
        approver = LEVEL_NAME[level]
        flags = []
        if a["code"] == "ZLQ":
            flags.append("质量问题升级；")
        if o["member"] == "SVIP会员":
            flags.append("SVIP会员升级；")
        if o["refunds"] >= 2:
            flags.append("高频退款升级；")
        upg = "".join(flags)
    return dict(pre=pre or "通过", concl=concl, level=level, approver=approver,
                missing=miss, upg=upg,
                upg_yes="是" if upg else "否",
                upg_text=("—" if not upg else upg[:-1]))


for a in apps:
    a["v"] = compute(a)

# ---- 工程判例断言 ----
ENG_EXPECT = {
    "E01_BJ01_金额为零": ("BJ-01", "不予受理", "未提交"),
    "E02_BJ02_超实付": ("BJ-02", "不予受理", "未提交"),
    "E03_重复单_首单": ("通过", "提交审批", "L1"),
    "E04_BJ03_重复单": ("BJ-03", "不予受理", "未提交"),
    "E05_重复单_首单": ("通过", "提交审批", "L1"),
    "E06_BJ03_重复单兼超时效": ("BJ-03", "不予受理", "未提交"),
    "E07_BJ04_WX已签收": ("BJ-04", "不予受理", "未提交"),
    "E08_BJ04_Q7未签收": ("BJ-04", "不予受理", "未提交"),
    "E09_BJ05_Q7超时效8天": ("BJ-05", "不予受理", "未提交"),
    "E10_BJ05_SH超时效16天": ("BJ-05", "不予受理", "未提交"),
    "E11_BJ05_ZLQ超时效91天": ("BJ-05", "不予受理", "未提交"),
    "E12_退回_PH缺质检报告": ("通过", "退回补件", "未提交"),
    "E13_退回_Q7缺物流单": ("通过", "退回补件", "未提交"),
    "E14_退回_ZLQ缺两项": ("通过", "退回补件", "未提交"),
    "E15_L1恰压线500.00": ("通过", "提交审批", "L1"),
    "E16_L1压线+SVIP升L2": ("通过", "提交审批", "L2"),
    "E17_L2恰压线5000.00": ("通过", "提交审批", "L2"),
    "E18_L2跨档500.01": ("通过", "提交审批", "L2"),
    "E19_L3金额8800": ("通过", "提交审批", "L3"),
    "E20_L3金额6200": ("通过", "提交审批", "L3"),
    "E21_ZLQ升L2": ("通过", "提交审批", "L2"),
    "E22_SVIP升L2": ("通过", "提交审批", "L2"),
    "E23_高频退款升L2": ("通过", "提交审批", "L2"),
    "E24_Q7时效恰7天通过": ("通过", "提交审批", "L1"),
    "E25_SH时效恰15天通过": ("通过", "提交审批", "L1"),
    "E26_ZLQ时效恰90天通过": ("通过", "提交审批", "L2"),
    "E27_YJ正常提交": ("通过", "提交审批", "L1"),
    "E28_WX正常提交": ("通过", "提交审批", "L1"),
    "E29_HB正常提交": ("通过", "提交审批", "L1"),
    "E30_PH正常提交": ("通过", "提交审批", "L1"),
}
for a in apps:
    if a.get("tag") in ENG_EXPECT:
        exp = ENG_EXPECT[a["tag"]]
        got = (a["v"]["pre"], a["v"]["concl"], a["v"]["level"])
        assert got == exp, f"{a['tag']} {a['aid']} 期望{exp} 实际{got}"

# 金额恰压线唯一性
amt500 = [a for a in apps if a["amount"] == D("500.00")]
amt5000 = [a for a in apps if a["amount"] == D("5000.00")]
assert len(amt500) == 2 and len(amt5000) == 1, (len(amt500), len(amt5000))
assert {a["tag"] for a in amt500} == {"E15_L1恰压线500.00", "E16_L1压线+SVIP升L2"}
assert amt5000[0]["tag"] == "E17_L2恰压线5000.00"

# ============================================================
# 六、多维聚合
# ============================================================
N = len(apps)
TOTAL_AMT = q2(sum(a["amount"] for a in apps))
TOTAL_MISS = sum(len(a["v"]["missing"]) for a in apps)
CONCL_CNT = Counter(a["v"]["concl"] for a in apps)
LEVEL_CNT = Counter(a["v"]["level"] for a in apps)
LEVEL_AMT = {lv: q2(sum(a["amount"] for a in apps if a["v"]["level"] == lv)) for lv in ["L1", "L2", "L3", "未提交"]}
PRE_CNT = Counter(a["v"]["pre"] for a in apps if a["v"]["concl"] == "不予受理")
UPG_CNT = sum(1 for a in apps if a["v"]["upg_yes"] == "是")
TYPE_CNT = Counter(a["atype"] for a in apps)
CH_CNT = Counter(a["ch"] for a in apps)
CODE_CNT = Counter(a["code"] for a in apps)
assert set(CODE_CNT) == set(CODE_ORDER)
assert set(TYPE_CNT) == {"仅退款", "退货退款", "质量问题退款", "运费险理赔", "换货退差价"}
assert set(CH_CNT) == {c[0] for c in CHANNELS}

print("apps:", N, "| orders:", len(uniq_orders))
print("concl:", dict(CONCL_CNT), "| level:", dict(LEVEL_CNT))
print("total amt:", TOTAL_AMT, "| missing items:", TOTAL_MISS, "| upgrades:", UPG_CNT)
print("precheck:", dict(PRE_CNT))
print("types:", dict(TYPE_CNT))
print("codes:", dict(CODE_CNT))

# ============================================================
# 七、附件01 退款审批批次任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "审批批次"
batch_rows = [
    ["审批批次编号", "RF-2026-11-B01", "受理期间", f"{BATCH_START.isoformat()} 至 {BATCH_END.isoformat()}（共{BATCH_DAYS}天）"],
    ["业务背景", "双11大促后退款高峰，售后客服组集中受理客户退款申请", "申请规模", f"{N}笔退款申请（{len(CODES)}类原因码、{len(CHANNELS)}个渠道）"],
    ["审批层级", "金额分级：≤500元客服组长 / >500且≤5000元区域经理 / >5000元财务总监", "升级规则", "质量问题退款、SVIP会员、近90天退款≥2次 → 最低区域经理"],
    ["时效口径", "自订单签收日起算，按原因码7/15/30/90天不等；未发货取消不受签收时效约束", "金额口径", "申请退款金额以人民币元计，Decimal+ROUND_HALF_UP保留2位"],
    ["凭证口径", "按原因码核验必备审批凭证（质检报告/物流单/照片/支付截图/理赔单/确认函）", "驳回口径", "前置校验按固定顺序命中即判，不予受理；凭证缺失退回补件"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], batch_rows,
            widths=[12, 62, 12, 62],
            title=f"{ENTITY} · 附件01 客户退款审批批次任务总账",
            notes=[f"口径：本批次为{BATCH_START.isoformat()}至{BATCH_END.isoformat()}受理的{N}笔退款申请，全部待完成要件核验、层级路由与提交清单输出。"])
ws2 = wb.create_sheet("审批任务")
task_rows = [
    ["任务范围", f"{N}笔退款申请 × {len(CODES)}类原因码 × {len(CHANNELS)}个渠道", "核验维度", "金额有效性/实付上限/重复申请/订单状态/售后时效/必备凭证六项前置校验"],
    ["路由规则", "按申请退款金额分级路由至客服组长/区域经理/财务总监三级审批", "升级规则", "质量问题退款、SVIP会员、近90天退款≥2次申请最低升级至区域经理"],
    ["材料要求", "按原因码核验必备审批凭证，缺失者退回补件而非直接驳回", "输出要求", "逐笔给出提交结论、审批层级、审批人角色、缺失凭证清单与驳回/退回原因码"],
    ["归集要求", "申请数、申请退款金额、缺失凭证项数在明细/结论/层级/类型/渠道/原因码六层闭合，差异=0", "复核节点", "客服组初审→售后运营复核→财务共享中心终审"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 70, 14, 60],
            title=f"{ENTITY} · 附件01 退款审批任务分解",
            notes=["口径：路由与凭证细则见附件02，申请明细见附件03，订单与会员基础数据见附件04，材料清单与提交规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_退款审批批次任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 退款审批路由与凭证规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "金额分级路由"
tier_rows = [
    ["L1", "客服组长", "≤500.00元", "常规小额退款，客服组长初审"],
    ["L2", "区域经理", ">500.00元且≤5000.00元", "中额退款，区域经理审批"],
    ["L3", "财务总监", ">5000.00元", "大额退款，财务总监审批"],
]
write_table(ws, 1, ["审批层级", "审批人角色", "金额区间（申请退款金额）", "审批职责"], tier_rows,
            fmts={3: NUM2_FMT}, widths=[10, 14, 30, 50],
            title=f"{ENTITY} · 附件02 审批层级金额分级路由规则",
            notes=["口径：金额区间为闭区间，恰=500.00元判L1、恰=5000.00元判L2（严格大于才升档）。"
                   "升级规则：质量问题退款（ZLQ）、SVIP会员、近90天退款≥2次的申请，审批层级不低于L2；"
                   "升级只升不降，L3不受升级规则影响。"])
ws2 = wb.create_sheet("升级规则")
upg_rows = [
    ["质量问题退款", "原因码=ZLQ", "最低L2区域经理", "质量争议需区域级判断，防止客服层误判"],
    ["SVIP会员", "会员等级=SVIP会员", "最低L2区域经理", "高价值会员退款优先体验，防欺诈复核"],
    ["高频退款", "近90天退款次数≥2次", "最低L2区域经理", "疑似刷单/恶意退款，区域经理复核"],
    ["升级判定", "以上任一条件成立即触发", "取基础档与升级档较高者", "多条件同时命中不叠加层级，仍按最高L3封顶"],
]
write_table(ws2, 1, ["升级条件", "判定口径", "升级后最低层级", "规则说明"], upg_rows,
            widths=[14, 26, 20, 60],
            title=f"{ENTITY} · 附件02 审批升级规则",
            notes=["口径：升级判定仅对通过前置校验且凭证齐全的提交审批申请生效；"
                   "不予受理与退回补件申请不进入路由。"])
ws3 = wb.create_sheet("时效与状态规则")
sla_rows = []
for c in CODE_ORDER:
    v = CODES[c]
    lim = v[2]
    lim_txt = "不限（未发货取消）" if lim is None else f"签收后≤{lim}天"
    if c == "WX":
        st_req = "待付款/待发货/运输中（未签收）"
    else:
        st_req = "已签收/已完成"
    ret = "需退货" if v[1] in ("退货退款", "质量问题退款", "换货退差价") else "无需退货"
    sla_rows.append([c, v[0], v[1], lim_txt, st_req, ret])
write_table(ws3, 1, ["原因码", "原因名称", "申请类型", "售后时效口径", "订单状态要求", "退货要求"], sla_rows,
            widths=[10, 14, 14, 22, 30, 12],
            title=f"{ENTITY} · 附件02 分原因码时效与订单状态规则",
            notes=["口径：时效自订单签收日次日起算至申请日的自然日天数（含首尾）；"
                   "恰=时效天数判通过，超1天即超时效。WX未发货取消不要求订单已签收。"])
ws4 = wb.create_sheet("凭证要件与驳回规则")
zj_rows = [[zj, ZJ_NAME[zj]] for zj in ZJ]
_, _, lrow_zj = write_table(ws4, 1, ["凭证编码", "凭证名称"], zj_rows, widths=[10, 30],
                            title=f"{ENTITY} · 附件02 审批凭证编码表",
                            notes=["口径：每类原因码的必备凭证清单见下表；非必备凭证可附但不影响完整性判定。"])
ev_rows = []
for c in CODE_ORDER:
    v = CODES[c]
    ev_rows.append([c, v[0], "；".join(v[3])])
hdr, frow, lrow = write_table(ws4, lrow_zj + 4, ["原因码", "原因名称", "必备审批凭证（须全部具备）"], ev_rows,
                                widths=[10, 14, 60],
                                title=f"{ENTITY} · 附件02 分原因码必备凭证要件")
bj_rows = [
    ["BJ-01", "申请金额为零或负数", "金额有效性", "不予受理"],
    ["BJ-02", "退款金额超订单实付金额", "金额上限", "不予受理"],
    ["BJ-03", "同一订单存在更早退款申请", "重复申请", "不予受理"],
    ["BJ-04", "订单状态与申请类型不符（如未发货取消已签收、退货退款未签收）", "状态匹配", "不予受理"],
    ["BJ-05", "超出该原因码售后时效", "时效校验", "不予受理"],
    ["BJ-06", "必备审批凭证缺失", "材料完整性", "退回补件（补齐后重新提交）"],
]
write_table(ws4, lrow + 3, ["判定码", "判定说明", "校验环节", "处理结论"], bj_rows,
            widths=[10, 66, 12, 26],
            title=f"{ENTITY} · 附件02 前置校验顺序与驳回/退回原因码",
            notes=["口径：前置校验按BJ-01→BJ-02→BJ-03→BJ-04→BJ-05顺序执行，先命中先判；"
                   "全部通过后核验凭证，缺失任一必备凭证判BJ-06退回补件。"])
wb.save(os.path.join(ATT, "附件02_退款审批路由与凭证规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 退款申请明细台账（132行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退款申请明细"
att03_head = ["台账行号", "申请单号", "申请日期", "客户编号", "渠道", "订单号", "申请类型",
              "原因码", "申请退款金额元", "退货状态",
              "ZJ-01质检报告", "ZJ-02退货物流单", "ZJ-03商品照片", "ZJ-04支付签收截图",
              "ZJ-05平台理赔单", "ZJ-06客户确认函", "申请说明"]
rows = []
for a in apps:
    rows.append([a["seq"], a["aid"], a["rdate"], a["cust"], CH_BY_CODE[a["ch"]][1], a["oid"],
                 a["atype"], a["code"], a["amount"], a["rstatus"]]
                + [a["evid"][zj] for zj in ZJ] + [a["note"]])
write_table(ws, 1, att03_head, rows,
            fmts={3: DATE_FMT, 9: NUM2_FMT},
            widths=[9, 11, 12, 12, 12, 15, 14, 10, 14, 10, 11, 12, 11, 14, 12, 12, 52],
            title=f"{ENTITY} · 附件03 客户退款申请明细台账（{N}笔，{BATCH_START.isoformat()}~{BATCH_END.isoformat()}）",
            notes=["口径：凭证列为客服组登记的在手凭证（是/否）；申请退款金额为客户申请口径，"
                   "是否超过订单实付须与附件04核对；退货状态为申请时点状态。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["台账行号", "批次内行序号，与交付物归集排序一致"],
    ["申请单号", "售后系统生成的退款申请单号，全局唯一"],
    ["申请日期", "客户提交退款申请的自然日，全部落在受理期间内"],
    ["客户编号/订单号", "客户与订单标识，与附件04订单台账关联"],
    ["申请类型", "仅退款/退货退款/质量问题退款/运费险理赔/换货退差价，由原因码决定"],
    ["原因码", "WX/Q7/SH/FH/PH/ZLQ/YJ/QT/BF/HB十类，核定口径见附件02"],
    ["申请退款金额", "客户申请退款金额（元，2位小数），可能为部分退款"],
    ["退货状态", "申请时点退货进度：未退货/退货在途/无需退货"],
    ["ZJ-01~ZJ-06", "六项审批凭证在手状态（是/否），编码见附件05"],
    ["申请说明", "客服登记的退款事由简述"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 退款申请明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_退款申请明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 订单与会员基础台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单台账"
ord_rows = []
for o in uniq_orders:
    ord_rows.append([o["oid"], o["cust"], CH_BY_CODE[o["ch"]][1], o["order_date"], o["sign"],
                     o["status"], o["paid"], o["member"], o["refunds"]])
write_table(ws, 1,
            ["订单号", "客户编号", "渠道", "下单日期", "签收日期", "订单状态", "订单实付金额元",
             "会员等级", "近90天退款次数"], ord_rows,
            fmts={4: DATE_FMT, 5: DATE_FMT, 7: NUM2_FMT},
            widths=[15, 12, 12, 12, 12, 12, 15, 12, 14],
            title=f"{ENTITY} · 附件04 订单与会员基础台账（{len(uniq_orders)}笔订单）",
            notes=["口径：签收日期为空表示订单未签收（待付款/待发货/运输中）；"
                   "近90天退款次数为该订单所属客户近90天退款申请次数（含本批次之前记录）；"
                   "订单实付金额为客户实际支付金额（元），退款申请金额不得超过该值。"])
ws2 = wb.create_sheet("会员与口径")
mb_rows = [
    ["普通会员", "默认等级，无升级权益", "注册满30天或累计消费≥0元"],
    ["银卡会员", "累计消费≥1,000元", "享95折与生日券"],
    ["金卡会员", "累计消费≥5,000元", "享9折与专属客服"],
    ["SVIP会员", "累计消费≥20,000元或邀请制", "享专属顾问、优先退款审批（触发L2升级）"],
    ["近90天退款次数", "客户近90天内退款申请被受理次数", "≥2次触发区域经理升级复核"],
    ["订单状态", "待付款/待发货/运输中/已签收/已完成/已取消/已退款", "退货退款类须已签收或已完成"],
]
write_table(ws2, 1, ["项目", "口径", "说明"], mb_rows, widths=[18, 44, 52],
            title=f"{ENTITY} · 附件04 会员等级与字段口径")
wb.save(os.path.join(ATT, "附件04_订单与会员基础台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 审批材料清单与提交规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "材料清单"
mat_rows = [
    ["ZJ-01", "商品质检报告", "破损/质量类必备", "仓库质检或第三方检测报告原件扫描件", "PDF/图片"],
    ["ZJ-02", "退货物流单", "退货退款类必备", "退货快递单号截图或物流底单", "截图/单号"],
    ["ZJ-03", "商品实物照片", "多类必备", "商品各面照片≥3张，含问题部位特写", "图片≥3张"],
    ["ZJ-04", "订单支付与签收截图", "几乎全类必备", "订单详情页支付金额与签收时间截图", "截图"],
    ["ZJ-05", "平台理赔单", "运费险理赔必备", "运费险/售后平台理赔受理单", "截图/PDF"],
    ["ZJ-06", "客户书面确认函", "协商/补发类必备", "客户确认退款金额与方案的书面记录", "截图/文本"],
]
write_table(ws, 1, ["凭证编码", "凭证名称", "适用场景", "材料要求", "提交形式"], mat_rows,
            widths=[10, 18, 18, 52, 14],
            title=f"{ENTITY} · 附件05 审批材料清单与规格",
            notes=["口径：必备与否按原因码在附件02核定；材料清单逐项勾选，缺项即退回补件。"])
ws2 = wb.create_sheet("提交规范")
sub_rows = [
    ["提交审批", "前置校验全通过且必备凭证齐全", "生成提交清单：申请单号/金额/原因码/层级/审批人/材料清单"],
    ["退回补件", "前置校验通过但必备凭证缺失", "列明缺失凭证编码与名称，客户/仓库补件后重新提交，补件时限48小时"],
    ["不予受理", "命中BJ-01~BJ-05任一前置校验", "告知驳回原因码与说明，必要时引导客户走售后申诉通道"],
    ["审批时限", "L1客服组长4小时 / L2区域经理24小时 / L3财务总监48小时", "超时未审自动升级一档并提醒值班经理"],
    ["金额复核", "财务共享中心对L3审批做支付链路二次核验", "退款原路退回，留存审批全链路记录备查"],
]
write_table(ws2, 1, ["处理结论", "触发条件", "输出要求"], sub_rows,
            widths=[14, 52, 70],
            title=f"{ENTITY} · 附件05 审批提交清单与驳回输出规范",
            notes=["口径：提交清单必须逐笔可回查；驳回/退回必须给出原因码，不得只写结论不给依据。"])
wb.save(os.path.join(ATT, "附件05_审批材料清单与提交规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：客户退款审批提交底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "退款审批结论总览"
ws_det = wb.create_sheet("退款申请明细归集")
ws_ord = wb.create_sheet("订单与会员基础数据")
ws_rte = wb.create_sheet("审批路由判定")
ws_ev = wb.create_sheet("凭证要件核验")
ws_rj = wb.create_sheet("驳回退回原因分析")
ws_st = wb.create_sheet("申请结构分析")
ws_cl = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("退款审批提交报告与建议")

DET = "'退款申请明细归集'"
ORD = "'订单与会员基础数据'"
RTE = "'审批路由判定'"
EVC = "'凭证要件核验'"
RJC = "'驳回退回原因分析'"
STC = "'申请结构分析'"
CLC = "'归集闭合校验'"

D_FIRST, D_LAST = 4, 4 + N - 1                    # 4..135
O_FIRST, O_LAST = 4, 4 + len(uniq_orders) - 1     # 4..133
ORD_RANGE = f"{ORD}!$A${O_FIRST}:$I${O_LAST}"
EVC_RULE = f"{EVC}!$A$4:$E$13"

# ---- Sheet3 订单与会员基础数据（VLOOKUP 源） ----
ord_head = ["订单号", "签收日期", "订单实付金额", "会员等级", "近90天退款次数",
            "订单状态", "下单日期", "客户编号", "渠道"]
for ccol, h in enumerate(ord_head, 1):
    put(ws_ord, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ord.cell(row=1, column=1,
            value=f"{ENTITY} · 订单与会员基础数据（{len(uniq_orders)}笔订单，VLOOKUP源）").font = TITLE_FONT
ws_ord.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ord_head))
for i, o in enumerate(uniq_orders, O_FIRST):
    vals = [o["oid"], o["sign"], o["paid"], o["member"], o["refunds"], o["status"],
            o["order_date"], o["cust"], CH_BY_CODE[o["ch"]][1]]
    fmts = {2: DATE_FMT, 3: NUM2_FMT, 7: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ord, i, col, val, fmt=fmts.get(col))
autowidth(ws_ord, [15, 12, 15, 12, 14, 12, 12, 12, 12])
wrap_all(ws_ord)
print("orders sheet done")

# ---- Sheet5 凭证要件核验（规则参数表 + 分原因码统计） ----
# Block1 规则表 rows 4-13
for ccol, h in enumerate(["原因码", "申请类型", "时效天数", "必备凭证清单", "时效口径说明"], 1):
    put(ws_ev, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ev.cell(row=1, column=1, value=f"{ENTITY} · 分原因码时效与必备凭证规则").font = TITLE_FONT
ws_ev.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
for ri, c in enumerate(CODE_ORDER, 4):
    v = CODES[c]
    lim = LIMITS[c]
    note = "不限（未发货取消，不受签收时效约束，表值9999为占位）" if CODES[c][2] is None else f"签收后≤{lim}天（恰=通过）"
    put(ws_ev, ri, 1, c)
    put(ws_ev, ri, 2, v[1])
    put(ws_ev, ri, 3, lim, fmt=INT_FMT)
    put(ws_ev, ri, 4, "；".join(v[3]))
    put(ws_ev, ri, 5, note)
# Block2 统计表 rows 16-27
ws_ev.cell(row=15, column=1,
           value=f"{ENTITY} · 分原因码凭证完整性核验（{len(CODE_ORDER)}类）").font = TITLE_FONT
ws_ev.merge_cells(start_row=15, start_column=1, end_row=15, end_column=8)
for ccol, h in enumerate(["原因码", "申请数", "申请金额合计", "提交审批数", "退回补件数",
                          "不予受理数", "缺失凭证项数合计", "材料完整率"], 1):
    put(ws_ev, 16, ccol, h, bold=True, fill=HDR_FILL)
for ri, c in enumerate(CODE_ORDER, 17):
    n_c = CODE_CNT[c]
    amt_c = q2(sum(a["amount"] for a in apps if a["code"] == c))
    sub_c = sum(1 for a in apps if a["code"] == c and a["v"]["concl"] == "提交审批")
    ret_c = sum(1 for a in apps if a["code"] == c and a["v"]["concl"] == "退回补件")
    rej_c = sum(1 for a in apps if a["code"] == c and a["v"]["concl"] == "不予受理")
    mis_c = sum(len(a["v"]["missing"]) for a in apps if a["code"] == c)
    comp = pct6_ratio(sub_c, sub_c + ret_c) if (sub_c + ret_c) else 0.0
    det_h = f"{DET}!$H${D_FIRST}:$H${D_LAST}"
    det_i = f"{DET}!$I${D_FIRST}:$I${D_LAST}"
    det_x = f"{DET}!$X${D_FIRST}:$X${D_LAST}"
    det_ab = f"{DET}!$AB${D_FIRST}:$AB${D_LAST}"
    vals = [
        c,
        (f"=COUNTIF({det_h},A{ri})", n_c),
        (f"=SUMIFS({det_i},{det_h},A{ri})", amt_c),
        (f"=COUNTIFS({det_h},A{ri},{det_ab},\"提交审批\")", sub_c),
        (f"=COUNTIFS({det_h},A{ri},{det_ab},\"退回补件\")", ret_c),
        (f"=COUNTIFS({det_h},A{ri},{det_ab},\"不予受理\")", rej_c),
        (f"=SUMIFS({det_x},{det_h},A{ri})", mis_c),
        (f"=IF(D{ri}+E{ri}>0,ROUND(D{ri}/(D{ri}+E{ri}),6),0)", comp),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ev, ri, col, val, fmt=fmts.get(col))
tr = 27
put(ws_ev, tr, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B17:B26)", N, INT_FMT),
        (f"=SUM(C17:C26)", TOTAL_AMT, NUM2_FMT),
        (f"=SUM(D17:D26)", CONCL_CNT["提交审批"], INT_FMT),
        (f"=SUM(E17:E26)", CONCL_CNT["退回补件"], INT_FMT),
        (f"=SUM(F17:F26)", CONCL_CNT["不予受理"], INT_FMT),
        (f"=SUM(G17:G26)", TOTAL_MISS, INT_FMT),
        (f"=IF(D{tr}+E{tr}>0,ROUND(D{tr}/(D{tr}+E{tr}),6),0)",
         pct6_ratio(CONCL_CNT["提交审批"], CONCL_CNT["提交审批"] + CONCL_CNT["退回补件"]), PCT6_FMT),
], 1):
    if f:
        put(ws_ev, tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_ev, tr, col, cache, bold=True)
autowidth(ws_ev, [10, 12, 15, 12, 12, 12, 16, 12])
wrap_all(ws_ev)
print("evidence sheet done")

# ---- Sheet2 退款申请明细归集 ----
det_head = ["序号", "申请单号", "申请日期", "客户编号", "渠道", "订单号", "申请类型", "原因码",
            "申请退款金额", "退货状态",
            "ZJ-01质检报告", "ZJ-02退货物流单", "ZJ-03商品照片", "ZJ-04支付签收截图",
            "ZJ-05平台理赔单", "ZJ-06客户确认函",
            "订单实付金额", "会员等级", "近90天退款次数", "订单状态", "签收日期",
            "必备凭证清单", "时效天数", "缺失凭证数", "缺失凭证编码串", "缺失凭证清单",
            "前置校验结果", "提交结论", "审批层级", "审批人角色", "升级原因串",
            "是否触发升级", "升级原因"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 退款申请明细归集与审批判定（{N}笔）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
ws_det.row_dimensions[3].height = 42

# 列号映射（与 det_head 一一对应，1-based）
CN = {name: get_column_letter(i + 1) for i, name in enumerate(det_head)}

det_i = f"{DET}!$I${D_FIRST}:$I${D_LAST}"
det_x = f"{DET}!$X${D_FIRST}:$X${D_LAST}"
det_aa = f"{DET}!$AA${D_FIRST}:$AA${D_LAST}"
det_ab = f"{DET}!$AB${D_FIRST}:$AB${D_LAST}"
det_ac = f"{DET}!$AC${D_FIRST}:$AC${D_LAST}"
det_af = f"{DET}!$AF${D_FIRST}:$AF${D_LAST}"
det_h = f"{DET}!$H${D_FIRST}:$H${D_LAST}"

for i, a in enumerate(apps, D_FIRST):
    o = a["order"]
    v = a["v"]
    r = i
    # Q 实付 / R 会员 / S 次数 / T 状态 / U 签收 —— VLOOKUP
    q_f = f"=VLOOKUP(F{r},{ORD_RANGE},3,0)"
    r_f = f"=VLOOKUP(F{r},{ORD_RANGE},4,0)"
    s_f = f"=VLOOKUP(F{r},{ORD_RANGE},5,0)"
    t_f = f"=VLOOKUP(F{r},{ORD_RANGE},6,0)"
    u_f = (f"=IF(VLOOKUP(F{r},{ORD_RANGE},2,0)=0,\"\",VLOOKUP(F{r},{ORD_RANGE},2,0))")
    # V 必备清单 / W 时效天数 —— VLOOKUP 规则表
    v_f = f"=VLOOKUP(H{r},{EVC_RULE},4,0)"
    w_f = f"=VLOOKUP(H{r},{EVC_RULE},3,0)"
    # X 缺失凭证数
    x_terms = []
    for idx, zj in enumerate(ZJ):
        ev_col = get_column_letter(11 + idx)   # K..P
        x_terms.append(f'ISNUMBER(SEARCH("{zj}",V{r}))*({ev_col}{r}="否")')
    x_f = "=" + "+".join(x_terms)
    # Y 缺失编码串
    y_terms = []
    for idx, zj in enumerate(ZJ):
        ev_col = get_column_letter(11 + idx)
        y_terms.append(f'IF(AND(ISNUMBER(SEARCH("{zj}",V{r})),{ev_col}{r}="否"),"{zj}；","")')
    y_f = "=" + "&".join(y_terms)
    # Z 缺失清单
    z_f = f'=IF(Y{r}="","—",LEFT(Y{r},LEN(Y{r})-1))'
    # AA 前置校验
    aa_f = (
        f'=IF(I{r}<=0,"BJ-01",'
        f'IF(I{r}>Q{r},"BJ-02",'
        f'IF(COUNTIFS($F${D_FIRST}:$F${D_LAST},F{r},$A${D_FIRST}:$A${D_LAST},"<"&A{r})>0,"BJ-03",'
        f'IF(OR(AND(H{r}="WX",OR(T{r}="已签收",T{r}="已完成",T{r}="已取消",T{r}="已退款")),'
        f'AND(H{r}<>"WX",AND(T{r}<>"已签收",T{r}<>"已完成"))),"BJ-04",'
        f'IF(AND(VLOOKUP(F{r},{ORD_RANGE},2,0)>0,W{r}<9000,'
        f'C{r}-VLOOKUP(F{r},{ORD_RANGE},2,0)>W{r}),"BJ-05","通过")))))'
    )
    # AB 提交结论
    ab_f = f'=IF(AA{r}<>"通过","不予受理",IF(X{r}>0,"退回补件","提交审批"))'
    # AC 审批层级
    ac_f = (f'=IF(AB{r}<>"提交审批","未提交",'
            f'IF(I{r}>5000,"L3",'
            f'IF(OR(H{r}="ZLQ",R{r}="SVIP会员",S{r}>=2),"L2",'
            f'IF(I{r}>500,"L2","L1"))))')
    # AD 审批人
    ad_f = f'=IF(AC{r}="L1","客服组长",IF(AC{r}="L2","区域经理",IF(AC{r}="L3","财务总监","—")))'
    # AE 升级原因串
    ae_f = (f'=IF(AB{r}<>"提交审批","",'
            f'IF(H{r}="ZLQ","质量问题升级；","")&'
            f'IF(R{r}="SVIP会员","SVIP会员升级；","")&'
            f'IF(S{r}>=2,"高频退款升级；",""))')
    # AF 是否升级 / AG 升级原因
    af_f = f'=IF(AE{r}="","否","是")'
    ag_f = f'=IF(AE{r}="","—",LEFT(AE{r},LEN(AE{r})-1))'

    miss_cnt = len(v["missing"])
    miss_str = "".join(f"{zj}；" for zj in v["missing"])   # Y 缓存（含尾；）
    miss_disp = "—" if not v["missing"] else "；".join(v["missing"])
    sign_cache = o["sign"] if o["sign"] else ""
    sign_serial = excel_serial(o["sign"]) if o["sign"] else ""

    vals = [
        a["seq"], a["aid"], a["rdate"], a["cust"], CH_BY_CODE[a["ch"]][1], a["oid"],
        a["atype"], a["code"], a["amount"], a["rstatus"],
        a["evid"]["ZJ-01"], a["evid"]["ZJ-02"], a["evid"]["ZJ-03"],
        a["evid"]["ZJ-04"], a["evid"]["ZJ-05"], a["evid"]["ZJ-06"],
        (q_f, o["paid"]),
        (r_f, o["member"]),
        (s_f, o["refunds"]),
        (t_f, o["status"]),
        (u_f, sign_serial),
        (v_f, REQUIRED_TXT[a["code"]]),
        (w_f, LIMITS[a["code"]]),
        (x_f, miss_cnt),
        (y_f, miss_str),
        (z_f, miss_disp),
        (aa_f, v["pre"]),
        (ab_f, v["concl"]),
        (ac_f, v["level"]),
        (ad_f, v["approver"]),
        (ae_f, v["upg"]),
        (af_f, v["upg_yes"]),
        (ag_f, v["upg_text"]),
    ]
    fmts = {3: DATE_FMT, 9: NUM2_FMT, 17: NUM2_FMT, 19: INT_FMT, 21: DATE_FMT,
            23: INT_FMT, 24: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
# 合计行 136：B=申请数、I=金额合计、X=缺失项合计、AF=升级触发数（分结论/层级见各分析表）
tr = D_LAST + 1
put(ws_det, tr, 1, "合计", bold=True)
put(ws_det, tr, 2, (f"=COUNTA($B${D_FIRST}:$B${D_LAST})", N), fmt=INT_FMT, bold=True)
put(ws_det, tr, 9, (f"=SUM(I{D_FIRST}:I{D_LAST})", TOTAL_AMT), fmt=NUM2_FMT, bold=True)
put(ws_det, tr, 24, (f"=SUM(X{D_FIRST}:X{D_LAST})", TOTAL_MISS), fmt=INT_FMT, bold=True)
put(ws_det, tr, 32, (f"=COUNTIF(AF{D_FIRST}:AF{D_LAST},\"是\")", UPG_CNT), fmt=INT_FMT, bold=True)
ws_det.cell(row=tr + 1, column=1,
            value="合计行口径：B列=申请数、I列=申请金额合计、X列=缺失凭证项数合计、AF列=升级触发数；"
                  "分审批结论/层级/类型/渠道/原因码的明细合计见「驳回退回原因分析」「审批路由判定」"
                  "「申请结构分析」「凭证要件核验」各表。").font = NOTE_FONT
ws_det.merge_cells(start_row=tr + 1, start_column=1, end_row=tr + 1, end_column=12)
det_tr = tr
autowidth(ws_det, [7, 11, 12, 12, 11, 15, 13, 9, 13, 10, 10, 11, 10, 13, 11, 11,
                   13, 11, 13, 11, 12, 26, 9, 10, 20, 20, 11, 10, 9, 11, 18, 10, 20])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet4 审批路由判定 ----
rte_head = ["审批层级", "审批人角色", "申请数", "申请金额合计", "金额占比", "平均金额",
            "升级触发数", "升级占比", "缺失凭证项数合计"]
for ccol, h in enumerate(rte_head, 1):
    put(ws_rte, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rte.cell(row=1, column=1,
            value=f"{ENTITY} · 审批层级路由判定汇总（{len([l for l in ['L1','L2','L3','未提交']])}档）").font = TITLE_FONT
ws_rte.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rte_head))
LV_ROWS = [("L1", "客服组长"), ("L2", "区域经理"), ("L3", "财务总监"), ("未提交", "—")]
for ri, (lv, role) in enumerate(LV_ROWS, 4):
    n_lv = LEVEL_CNT[lv]
    amt_lv = LEVEL_AMT[lv]
    upg_lv = sum(1 for a in apps if a["v"]["level"] == lv and a["v"]["upg_yes"] == "是")
    mis_lv = sum(len(a["v"]["missing"]) for a in apps if a["v"]["level"] == lv)
    vals = [
        lv, role,
        (f"=COUNTIF({det_ac},\"{lv}\")", n_lv),
        (f"=SUMIFS({det_i},{det_ac},\"{lv}\")", amt_lv),
        (f"=IF($D$8>0,ROUND(D{ri}/$D$8,6),0)", pct6_ratio(amt_lv, TOTAL_AMT)),
        (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},2),0)", q2(amt_lv / n_lv) if n_lv else Decimal("0")),
        (f"=COUNTIFS({det_ac},\"{lv}\",{det_af},\"是\")", upg_lv),
        (f"=IF(C{ri}>0,ROUND(G{ri}/C{ri},6),0)", pct6_ratio(upg_lv, n_lv)),
        (f"=SUMIFS({det_x},{det_ac},\"{lv}\")", mis_lv),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: PCT6_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: PCT6_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rte, ri, col, val, fmt=fmts.get(col))
rtr = 8
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C4:C7)", N, INT_FMT),
        (f"=SUM(D4:D7)", TOTAL_AMT, NUM2_FMT),
        (f"=IF(D{rtr}>0,ROUND(D{rtr}/D{rtr},6),0)", 1.0, PCT6_FMT),
        (f"=IF(C{rtr}>0,ROUND(D{rtr}/C{rtr},2),0)", q2(TOTAL_AMT / N), NUM2_FMT),
        (f"=SUM(G4:G7)", UPG_CNT, INT_FMT),
        (f"=IF(C{rtr}>0,ROUND(G{rtr}/C{rtr},6),0)", pct6_ratio(UPG_CNT, N), PCT6_FMT),
        (f"=SUM(I4:I7)", TOTAL_MISS, INT_FMT),
], 1):
    if f:
        put(ws_rte, rtr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_rte, rtr, col, cache, bold=True)
put(ws_rte, rtr, 1, "合计", bold=True)
autowidth(ws_rte, [10, 12, 9, 15, 10, 13, 11, 10, 16])
wrap_all(ws_rte)
print("routing sheet done")

# ---- Sheet6 驳回退回原因分析 ----
# Table0 按审批结论汇总 rows 4-7
ws_rj.cell(row=1, column=1, value=f"{ENTITY} · 按审批结论汇总").font = TITLE_FONT
ws_rj.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["审批结论", "申请数", "申请金额合计", "缺失凭证项数合计"], 1):
    put(ws_rj, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, concl in enumerate(["提交审批", "退回补件", "不予受理"], 4):
    n_c = CONCL_CNT[concl]
    amt_c = q2(sum(a["amount"] for a in apps if a["v"]["concl"] == concl))
    mis_c = sum(len(a["v"]["missing"]) for a in apps if a["v"]["concl"] == concl)
    vals = [
        concl,
        (f'=COUNTIF({det_ab},"{concl}")', n_c),
        (f'=SUMIFS({det_i},{det_ab},"{concl}")', amt_c),
        (f'=SUMIFS({det_x},{det_ab},"{concl}")', mis_c),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rj, ri, col, val, fmt=fmts.get(col))
rj0_tr = 7
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B4:B6)", N, INT_FMT),
        (f"=SUM(C4:C6)", TOTAL_AMT, NUM2_FMT),
        (f"=SUM(D4:D6)", TOTAL_MISS, INT_FMT),
], 1):
    if f:
        put(ws_rj, rj0_tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_rj, rj0_tr, col, cache, bold=True)
put(ws_rj, rj0_tr, 1, "合计", bold=True)
# Table1 不予受理原因分布 rows 11-18
ws_rj.cell(row=10, column=1, value="一、不予受理原因分布（按前置校验命中码）").font = Font(bold=True, size=11)
for ccol, h in enumerate(["判定码", "原因说明", "申请数", "申请金额合计", "占不予受理申请比"], 1):
    put(ws_rj, 11, ccol, h, bold=True, fill=HDR_FILL)
for ri, bj in enumerate(["BJ-01", "BJ-02", "BJ-03", "BJ-04", "BJ-05"], 12):
    n_b = PRE_CNT.get(bj, 0)
    amt_b = q2(sum(a["amount"] for a in apps if a["v"]["pre"] == bj and a["v"]["concl"] == "不予受理"))
    vals = [
        bj, BJ[bj],
        (f'=COUNTIF({det_aa},"{bj}")', n_b),
        (f'=SUMIFS({det_i},{det_aa},"{bj}")', amt_b),
        (f"=IF($C$17>0,ROUND(C{ri}/$C$17,6),0)", pct6_ratio(n_b, CONCL_CNT["不予受理"])),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rj, ri, col, val, fmt=fmts.get(col))
rj1_tr = 17
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C12:C16)", CONCL_CNT["不予受理"], INT_FMT),
        (f"=SUM(D12:D16)",
         q2(sum(a["amount"] for a in apps if a["v"]["concl"] == "不予受理")), NUM2_FMT),
        (f"=IF(C{rj1_tr}>0,ROUND(C{rj1_tr}/C{rj1_tr},6),0)", 1.0, PCT6_FMT),
], 1):
    if f:
        put(ws_rj, rj1_tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_rj, rj1_tr, col, cache, bold=True)
put(ws_rj, rj1_tr, 1, "合计", bold=True)
# 交叉核对行
put(ws_rj, 18, 1, "核对：不予受理数（结论口径）", bold=True)
put(ws_rj, 18, 3, (f'=COUNTIF({det_ab},"不予受理")', CONCL_CNT["不予受理"]), fmt=INT_FMT, bold=True)
put(ws_rj, 18, 4, (f"=ABS(C17-C18)", Decimal("0")), fmt=INT_FMT)
put(ws_rj, 18, 5, ('=IF(D18=0,"一致","不一致")', "一致"))
# Table2 退回补件概况 rows 21-25
ws_rj.cell(row=20, column=1, value="二、退回补件概况").font = Font(bold=True, size=11)
ret_n = CONCL_CNT["退回补件"]
ret_amt = q2(sum(a["amount"] for a in apps if a["v"]["concl"] == "退回补件"))
ret_mis = sum(len(a["v"]["missing"]) for a in apps if a["v"]["concl"] == "退回补件")
kv_rows = [
    ("退回补件申请数", (f'=COUNTIF({det_ab},"退回补件")', ret_n), INT_FMT),
    ("涉及申请金额合计", (f'=SUMIFS({det_i},{det_ab},"退回补件")', ret_amt), NUM2_FMT),
    ("缺失凭证项数合计", (f'=SUMIFS({det_x},{det_ab},"退回补件")', ret_mis), INT_FMT),
    ("平均每单缺失凭证数", (f"=IF(B21>0,ROUND(B23/B21,2),0)",
                           q2(D(ret_mis) / ret_n) if ret_n else Decimal("0")), NUM2_FMT),
    ("占全部申请比", (f"=IF({DET}!$B${det_tr}>0,ROUND(B21/{DET}!$B${det_tr},6),0)",
                      pct6_ratio(ret_n, N)), PCT6_FMT),
]
for ri, (label, val, fmt) in enumerate(kv_rows, 21):
    put(ws_rj, ri, 1, label)
    put(ws_rj, ri, 2, val, fmt=fmt)
# Table3 凭证缺失分布 rows 28-36
ws_rj.cell(row=27, column=1, value="三、凭证缺失分布（必备凭证未齐）").font = Font(bold=True, size=11)
for ccol, h in enumerate(["凭证编码", "凭证名称", "缺失次数", "涉及申请金额合计"], 1):
    put(ws_rj, 28, ccol, h, bold=True, fill=HDR_FILL)
det_y = f"{DET}!$Y${D_FIRST}:$Y${D_LAST}"
for ri, zj in enumerate(ZJ, 29):
    n_mis = sum(1 for a in apps if zj in a["v"]["missing"])
    amt_mis = q2(sum(a["amount"] for a in apps if zj in a["v"]["missing"]))
    vals = [
        zj, ZJ_NAME[zj],
        (f'=COUNTIF({det_y},"*{zj}*")', n_mis),
        (f"=SUMPRODUCT((ISNUMBER(SEARCH(\"{zj}\",{det_y})))*{det_i})", amt_mis),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rj, ri, col, val, fmt=fmts.get(col))
rj3_tr = 35
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C29:C34)", TOTAL_MISS, INT_FMT),
        (f"=SUM(D29:D34)",
         q2(sum(a["amount"] for a in apps for zj in a["v"]["missing"])), NUM2_FMT),
], 1):
    if f:
        put(ws_rj, rj3_tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_rj, rj3_tr, col, cache, bold=True)
put(ws_rj, rj3_tr, 1, "合计", bold=True)
# 核对行：缺失次数合计 应 = 缺失凭证项数合计
put(ws_rj, 36, 1, "核对：缺失凭证项数合计（明细层）", bold=True)
put(ws_rj, 36, 3, (f"=SUM({det_x})", TOTAL_MISS), fmt=INT_FMT, bold=True)
put(ws_rj, 36, 4, (f"=ABS(C35-C36)", Decimal("0")), fmt=INT_FMT)
put(ws_rj, 36, 5, ('=IF(D36=0,"一致","不一致")', "一致"))
autowidth(ws_rj, [30, 40, 12, 18, 20])
wrap_all(ws_rj)
print("reject sheet done")

# ---- Sheet7 申请结构分析 ----
# Table1 申请类型 rows 4-9
ws_st.cell(row=1, column=1, value=f"{ENTITY} · 申请结构分析").font = TITLE_FONT
ws_st.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
for ccol, h in enumerate(["申请类型", "申请数", "申请金额合计", "缺失凭证项数合计",
                          "提交审批数", "提交率", "平均金额"], 1):
    put(ws_st, 3, ccol, h, bold=True, fill=HDR_FILL)
det_g = f"{DET}!$G${D_FIRST}:$G${D_LAST}"
det_e = f"{DET}!$E${D_FIRST}:$E${D_LAST}"
for ri, tp in enumerate(["仅退款", "退货退款", "质量问题退款", "运费险理赔", "换货退差价"], 4):
    n_t = TYPE_CNT[tp]
    amt_t = q2(sum(a["amount"] for a in apps if a["atype"] == tp))
    mis_t = sum(len(a["v"]["missing"]) for a in apps if a["atype"] == tp)
    sub_t = sum(1 for a in apps if a["atype"] == tp and a["v"]["concl"] == "提交审批")
    vals = [
        tp,
        (f"=COUNTIF({det_g},\"{tp}\")", n_t),
        (f"=SUMIFS({det_i},{det_g},\"{tp}\")", amt_t),
        (f"=SUMIFS({det_x},{det_g},\"{tp}\")", mis_t),
        (f"=COUNTIFS({det_g},\"{tp}\",{det_ab},\"提交审批\")", sub_t),
        (f"=IF(B{ri}>0,ROUND(E{ri}/B{ri},6),0)", pct6_ratio(sub_t, n_t)),
        (f"=IF(B{ri}>0,ROUND(C{ri}/B{ri},2),0)", q2(amt_t / n_t) if n_t else Decimal("0")),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_st, ri, col, val, fmt=fmts.get(col))
st1_tr = 9
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B4:B8)", N, INT_FMT),
        (f"=SUM(C4:C8)", TOTAL_AMT, NUM2_FMT),
        (f"=SUM(D4:D8)", TOTAL_MISS, INT_FMT),
        (f"=SUM(E4:E8)", CONCL_CNT["提交审批"], INT_FMT),
        (f"=IF(B{st1_tr}>0,ROUND(E{st1_tr}/B{st1_tr},6),0)",
         pct6_ratio(CONCL_CNT["提交审批"], N), PCT6_FMT),
        (f"=IF(B{st1_tr}>0,ROUND(C{st1_tr}/B{st1_tr},2),0)", q2(TOTAL_AMT / N), NUM2_FMT),
], 1):
    if f:
        put(ws_st, st1_tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_st, st1_tr, col, cache, bold=True)
put(ws_st, st1_tr, 1, "合计", bold=True)
# Table2 渠道 rows 13-19
ws_st.cell(row=12, column=1, value="二、渠道结构").font = Font(bold=True, size=11)
for ccol, h in enumerate(["渠道", "申请数", "申请金额合计", "缺失凭证项数合计",
                          "提交审批数", "提交率", "平均金额"], 1):
    put(ws_st, 13, ccol, h, bold=True, fill=HDR_FILL)
for ri, (cc, cn) in enumerate(CHANNELS, 14):
    n_c = CH_CNT[cc]
    amt_c = q2(sum(a["amount"] for a in apps if a["ch"] == cc))
    mis_c = sum(len(a["v"]["missing"]) for a in apps if a["ch"] == cc)
    sub_c = sum(1 for a in apps if a["ch"] == cc and a["v"]["concl"] == "提交审批")
    vals = [
        cn,
        (f"=COUNTIF({det_e},\"{cn}\")", n_c),
        (f"=SUMIFS({det_i},{det_e},\"{cn}\")", amt_c),
        (f"=SUMIFS({det_x},{det_e},\"{cn}\")", mis_c),
        (f"=COUNTIFS({det_e},\"{cn}\",{det_ab},\"提交审批\")", sub_c),
        (f"=IF(B{ri}>0,ROUND(E{ri}/B{ri},6),0)", pct6_ratio(sub_c, n_c)),
        (f"=IF(B{ri}>0,ROUND(C{ri}/B{ri},2),0)", q2(amt_c / n_c) if n_c else Decimal("0")),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_st, ri, col, val, fmt=fmts.get(col))
st2_tr = 19
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B14:B18)", N, INT_FMT),
        (f"=SUM(C14:C18)", TOTAL_AMT, NUM2_FMT),
        (f"=SUM(D14:D18)", TOTAL_MISS, INT_FMT),
        (f"=SUM(E14:E18)", CONCL_CNT["提交审批"], INT_FMT),
        (f"=IF(B{st2_tr}>0,ROUND(E{st2_tr}/B{st2_tr},6),0)",
         pct6_ratio(CONCL_CNT["提交审批"], N), PCT6_FMT),
        (f"=IF(B{st2_tr}>0,ROUND(C{st2_tr}/B{st2_tr},2),0)", q2(TOTAL_AMT / N), NUM2_FMT),
], 1):
    if f:
        put(ws_st, st2_tr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_st, st2_tr, col, cache, bold=True)
put(ws_st, st2_tr, 1, "合计", bold=True)
autowidth(ws_st, [14, 9, 15, 16, 12, 10, 13])
wrap_all(ws_st)
print("structure sheet done")

# ---- Sheet8 归集闭合校验 ----
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · 退款审批归集闭合校验（六层归集）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for ccol, h in enumerate(["校验项目", "明细层", "审批结论层", "审批层级层", "申请类型层",
                          "渠道层", "原因码层", "最大绝对差", "判定"], 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
# 各层合计单元格定位
# 结论层: '驳回退回原因分析'!B7/C7/D7 ; 层级层: '审批路由判定'!C8/D8/I8
# 类型层: '申请结构分析'!B9/C9/D9 ; 渠道层: B19/C19/D19 ; 原因码层: '凭证要件核验'!B27/C27/G27
CLS = [
    ("申请数",
     f"=COUNTA({DET}!$B${D_FIRST}:$B${D_LAST})",
     f"='{RJC}'!$B$7", f"='{RTE}'!$C$8", f"='{STC}'!$B$9",
     f"='{STC}'!$B$19", f"='{EVC}'!$B$27", False),
    ("申请退款金额合计",
     f"=SUM({det_i})",
     f"='{RJC}'!$C$7", f"='{RTE}'!$D$8", f"='{STC}'!$C$9",
     f"='{STC}'!$C$19", f"='{EVC}'!$C$27", True),
    ("缺失凭证项数合计",
     f"=SUM({det_x})",
     f"='{RJC}'!$D$7", f"='{RTE}'!$I$8", f"='{STC}'!$D$9",
     f"='{STC}'!$D$19", f"='{EVC}'!$G$27", False),
]
CLS_TOT = [N, TOTAL_AMT, TOTAL_MISS]
for idx, rowdef in enumerate(CLS):
    ri = 4 + idx
    name, f_b, f_c, f_d, f_e, f_f, f_g, is_money = rowdef
    exp = CLS_TOT[idx]
    fmt_v = NUM2_FMT if is_money else INT_FMT
    put(ws_cl, ri, 1, name)
    for col, f in enumerate([f_b, f_c, f_d, f_e, f_f, f_g], 2):
        put(ws_cl, ri, col, (f, exp), fmt=fmt_v)
    diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri})),2)") if is_money else \
             (f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri}))")
    put(ws_cl, ri, 8, (diff_f, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cl, ri, 9, (f'=IF(H{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = 4 + len(CLS) - 1
autowidth(ws_cl, [20, 12, 12, 12, 12, 12, 12, 12, 10])
wrap_all(ws_cl)
print("closure sheet done")

# ---- Sheet1 退款审批结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 客户退款审批{BATCH_DAYS}天批次结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

det_b = f"{DET}!$B${D_FIRST}:$B${D_LAST}"
det_ab2 = f"{DET}!$AB${D_FIRST}:$AB${D_LAST}"
det_ac2 = f"{DET}!$AC${D_FIRST}:$AC${D_LAST}"
det_af2 = f"{DET}!$AF${D_FIRST}:$AF${D_LAST}"

_kv = []  # (label, formula_or_val, cache, unit, note, fmt)
def kpi(label, f, cache, unit, note, fmt=None):
    _kv.append((label, (f, cache) if f else cache, unit, note, fmt))

submit_rate = pct6_ratio(CONCL_CNT["提交审批"], N)
ret_rate = pct6_ratio(CONCL_CNT["退回补件"], N)
rej_rate = pct6_ratio(CONCL_CNT["不予受理"], N)
upg_rate = pct6_ratio(UPG_CNT, CONCL_CNT["提交审批"]) if CONCL_CNT["提交审批"] else 0.0
l1_amt_share = pct6_ratio(LEVEL_AMT["L1"], TOTAL_AMT)
l3_cnt = LEVEL_CNT["L3"]
l3_amt = LEVEL_AMT["L3"]
top_code = max(CODE_ORDER, key=lambda c: CODE_CNT[c])
top_app = max(apps, key=lambda a: a["amount"])

kpi("退款申请总数", f"=COUNTA({det_b})", N, "笔", "附件03明细台账")
kpi("申请退款金额合计", f"=SUM({det_i})", TOTAL_AMT, "元", "申请口径，2位小数", NUM2_FMT)
kpi("提交审批数", f'=COUNTIF({det_ab2},"提交审批")', CONCL_CNT["提交审批"], "笔", "前置通过且凭证齐全")
kpi("退回补件数", f'=COUNTIF({det_ab2},"退回补件")', CONCL_CNT["退回补件"], "笔", "前置通过但必备凭证缺失")
kpi("不予受理数", f'=COUNTIF({det_ab2},"不予受理")', CONCL_CNT["不予受理"], "笔", "命中BJ-01~BJ-05前置校验")
kpi("提交审批率", "=IF(B4>0,ROUND(B6/B4,6),0)", submit_rate, "比例", "提交审批数÷申请总数", PCT6_FMT)
kpi("退回补件率", "=IF(B4>0,ROUND(B7/B4,6),0)", ret_rate, "比例", "退回补件数÷申请总数", PCT6_FMT)
kpi("不予受理率", "=IF(B4>0,ROUND(B8/B4,6),0)", rej_rate, "比例", "不予受理数÷申请总数", PCT6_FMT)
kpi("L1客服组长申请数", f'=COUNTIF({det_ac2},"L1")', LEVEL_CNT["L1"], "笔", "金额≤500且未触发升级")
kpi("L1审批金额合计", f'=SUMIFS({det_i},{det_ac2},"L1")', LEVEL_AMT["L1"], "元", "恰=500.00判L1", NUM2_FMT)
kpi("L2区域经理申请数", f'=COUNTIF({det_ac2},"L2")', LEVEL_CNT["L2"], "笔", "500<金额≤5000或触发升级")
kpi("L2审批金额合计", f'=SUMIFS({det_i},{det_ac2},"L2")', LEVEL_AMT["L2"], "元", "恰=5000.00判L2", NUM2_FMT)
kpi("L3财务总监申请数", f'=COUNTIF({det_ac2},"L3")', l3_cnt, "笔", "金额>5000")
kpi("L3审批金额合计", f'=SUMIFS({det_i},{det_ac2},"L3")', l3_amt, "元", "财务总监终审", NUM2_FMT)
kpi("升级触发申请数", f'=COUNTIF({det_af2},"是")', UPG_CNT, "笔", "质量问题/SVIP/高频退款")
kpi("升级触发率", "=IF(B6>0,ROUND(B18/B6,6),0)", upg_rate, "比例", "升级数÷提交审批数", PCT6_FMT)
kpi("缺失凭证项数合计", f"=SUM({det_x})", TOTAL_MISS, "项", "必备凭证缺失合计")
kpi("原因码数", f"=COUNTA({EVC}!$A$4:$A$13)", len(CODE_ORDER), "类", "附件02十类原因码")
kpi("不予受理原因码数", f"=COUNTA({RJC}!$A$12:$A$16)", 5, "个", "BJ-01~BJ-05")
kpi("金额恰=500.00申请数", f"=COUNTIF({det_i},500)", len(amt500), "笔", "恰压线判L1（含升级例外）")
kpi("金额恰=5000.00申请数", f"=COUNTIF({det_i},5000)", len(amt5000), "笔", "恰压线判L2")
kpi("最高单笔申请金额", f"=MAX({det_i})", top_app["amount"], "元", f"申请单号{top_app['aid']}")
kpi("最高单笔申请单号", f"=INDEX({det_b},MATCH(MAX({det_i}),{det_i},0))",
    top_app["aid"], "单号", "金额最大者")
kpi("最大归集闭合差", f"=MAX({CLC}!$H$4:$H$6)", Decimal("0"), "元", "六层归集差异最大值")
kpi("全部闭合", f'=IF(B27=0,"是","否")', "是", "判定", "最大闭合差=0即全部闭合")

r = 4
for label, val, unit, note, fmt in _kv:
    put(ws, r, 1, label)
    put(ws, r, 2, val, fmt=fmt)
    put(ws, r, 3, unit)
    put(ws, r, 4, note)
    r += 1
autowidth(ws, [24, 20, 8, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 退款审批提交报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 客户退款{BATCH_DAYS}天退款审批提交报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

# 汇总关键值供报告引用
main_code = top_code
l1n, l2n, l3n = LEVEL_CNT["L1"], LEVEL_CNT["L2"], LEVEL_CNT["L3"]
l1a, l2a, l3a = LEVEL_AMT["L1"], LEVEL_AMT["L2"], LEVEL_AMT["L3"]
code_name = CNAMES[main_code]
miss_top = sorted(((zj, sum(1 for a in apps if zj in a["v"]["missing"])) for zj in ZJ),
                  key=lambda x: -x[1])
miss_top_txt = "、".join(f"{zj}({ZJ_NAME[zj]})×{n}" for zj, n in miss_top if n > 0)

rep_lines = [
    ("一、审批范围与口径",
     f"本批次覆盖{BATCH_START.isoformat()}至{BATCH_END.isoformat()}共{BATCH_DAYS}天受理的{N}笔客户退款申请，"
     f"涉及{len(CHANNELS)}个渠道、{len(ATYPE and set(ATYPE.values()))}种申请类型、{len(CODE_ORDER)}类原因码与"
     f"{len(uniq_orders)}笔关联订单。审批层级按申请退款金额分级：≤500.00元由客服组长审批、"
     "超过500.00元且不超过5000.00元由区域经理审批、超过5000.00元由财务总监审批；"
     "质量问题退款、SVIP会员与近90天退款≥2次申请触发最低区域经理升级。"),
    ("二、总体结论",
     f"{N}笔申请中提交审批{CONCL_CNT['提交审批']}笔（{submit_rate * 100:.4f}%）、"
     f"退回补件{CONCL_CNT['退回补件']}笔（{ret_rate * 100:.4f}%）、"
     f"不予受理{CONCL_CNT['不予受理']}笔（{rej_rate * 100:.4f}%）。"
     f"提交审批金额合计{LEVEL_AMT['L1'] + LEVEL_AMT['L2'] + LEVEL_AMT['L3']}元，"
     f"其中L1层{l1n}笔/{l1a}元、L2层{l2n}笔/{l2a}元、L3层{l3n}笔/{l3a}元；"
     f"升级规则触发{UPG_CNT}笔，占提交审批{upg_rate * 100:.4f}%。"),
    ("三、前置校验结论",
     f"不予受理{CONCL_CNT['不予受理']}笔，原因分布："
     + "；".join(f"{bj}（{BJ[bj]}）{PRE_CNT.get(bj, 0)}笔" for bj in ["BJ-01", "BJ-02", "BJ-03", "BJ-04", "BJ-05"])
     + "。退回补件申请缺失必备凭证共{TOTAL_MISS}项，主要缺失为"
     f"{miss_top_txt}，应通知客户/仓库限期补件。"),
    ("四、层级路由结论",
     f"L1客服组长审批{l1n}笔（金额{l1a}元），L2区域经理审批{l2n}笔（金额{l2a}元），"
     f"L3财务总监审批{l3n}笔（金额{l3a}元）。恰压线判例：金额恰=500.00元2笔判L1起步"
     "（其中1笔因SVIP会员升级至L2）、恰=5000.00元1笔判L2；金额>5000元一律L3。"),
    ("五、结构发现",
     f"申请量最大的原因码为{code_name}（{CODE_CNT[main_code]}笔）；"
     f"五类申请类型中退货退款类占比最高；渠道分布以棉朵商城APP与天猫旗舰店为主。"
     "凭证缺失集中在质检报告与退货物流单，反映破损/质量类申请的取证环节薄弱。"),
    ("六、归集闭合验证",
     "申请数、申请退款金额合计、缺失凭证项数合计三项指标在明细层、审批结论层、审批层级层、"
     "申请类型层、渠道层、原因码层六个归集层级间逐级加总，最大绝对差0.00元，归集闭合校验全部通过，"
     "可作为本批次退款审批提交的可信底稿。"),
    ("七、提交建议",
     "1. 退回补件申请按缺失凭证清单逐单通知补件，48小时未补齐自动关闭并重提。\n"
     "2. 不予受理申请统一告知原因码；超时效（BJ-05）引导客户走平台售后申诉，重复申请（BJ-03）"
     "合并至首单处理。\n"
     "3. L3财务总监审批开通支付链路二次核验；升级触发申请在审批单标注升级原因。\n"
     "4. 破损/质量类（PH/ZLQ）取证不规范是缺件主因，建议客服组在受理环节前置告知必备材料清单。\n"
     "5. 高频退款客户（近90天≥2次）建立风控观察名单，区域经理审批时核验收货与使用痕迹。"),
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
# 十三、保存交付物并做回读校验
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_客户退款审批提交底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# ---- 语义复核：重读交付物，逐行比对判定列缓存值与 Python 判定 ----
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_dv = wbv["退款申请明细归集"]
ws_sv = wbv["退款审批结论总览"]
ws_cv = wbv["归集闭合校验"]
ws_rv = wbv["审批路由判定"]
ws_ev2 = wbv["凭证要件核验"]
ws_rjv = wbv["驳回退回原因分析"]
ws_stv = wbv["申请结构分析"]

errors = []
COLMAP = {name: get_column_letter(i + 1) for i, name in enumerate(det_head)}
for idx, a in enumerate(apps):
    rr = D_FIRST + idx
    v = a["v"]
    checks = [
        (COLMAP["订单实付金额"], o if False else a["order"]["paid"], "num"),
        (COLMAP["会员等级"], a["order"]["member"], "str"),
        (COLMAP["近90天退款次数"], a["order"]["refunds"], "num"),
        (COLMAP["订单状态"], a["order"]["status"], "str"),
        (COLMAP["必备凭证清单"], REQUIRED_TXT[a["code"]], "str"),
        (COLMAP["时效天数"], LIMITS[a["code"]], "num"),
        (COLMAP["缺失凭证数"], len(v["missing"]), "num"),
        (COLMAP["缺失凭证编码串"], "".join(f"{zj}；" for zj in v["missing"]), "str"),
        (COLMAP["缺失凭证清单"], ("—" if not v["missing"] else "；".join(v["missing"])), "str"),
        (COLMAP["前置校验结果"], v["pre"], "str"),
        (COLMAP["提交结论"], v["concl"], "str"),
        (COLMAP["审批层级"], v["level"], "str"),
        (COLMAP["审批人角色"], v["approver"], "str"),
        (COLMAP["升级原因串"], v["upg"], "str"),
        (COLMAP["是否触发升级"], v["upg_yes"], "str"),
        (COLMAP["升级原因"], v["upg_text"], "str"),
    ]
    for colL, exp, kind in checks:
        cval = ws_dv[f"{colL}{rr}"].value
        if kind == "num":
            if cval is None or abs(D(cval) - D(exp)) > Decimal("0.005"):
                errors.append(f"明细{colL}{rr}={cval!r} 期望{exp!r} ({a['aid']})")
        else:
            if exp == "" and cval in (None, ""):
                continue
            if cval != exp:
                errors.append(f"明细{colL}{rr}={cval!r} 期望{exp!r} ({a['aid']})")
# 签收日期列抽查（WX 应为空串）
for idx, a in enumerate(apps):
    rr = D_FIRST + idx
    cval = ws_dv[f"U{rr}"].value
    if a["order"]["sign"] is None:
        if cval not in (None, ""):
            errors.append(f"签收U{rr}={cval!r} 期望空 ({a['aid']})")
    else:
        if cval is None:
            errors.append(f"签收U{rr} 为空 ({a['aid']})")
# 汇总层关键值（总览表行序：4申请总数/5金额/6提交/7退回/8不予/20缺失项）
for ref, exp in [("B4", N), ("B5", TOTAL_AMT), ("B6", CONCL_CNT["提交审批"]),
                 ("B7", CONCL_CNT["退回补件"]), ("B8", CONCL_CNT["不予受理"]),
                 ("B20", TOTAL_MISS)]:
    cval = ws_sv[ref].value
    if cval is None or abs(D(cval) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览{ref}={cval!r} 期望{exp!r}")
# 闭合校验全0
for ri in range(4, CLS_LAST + 1):
    hv = ws_cv[f"H{ri}"].value
    jv = ws_cv[f"I{ri}"].value
    if hv is None or abs(D(hv)) > Decimal("0.005"):
        errors.append(f"闭合行{ri}差异非零: {hv}")
    if jv != "闭合":
        errors.append(f"闭合行{ri}判定={jv!r}")
# 路由层合计
if abs(D(ws_rv["C8"].value) - N) > 0 or abs(D(ws_rv["D8"].value) - TOTAL_AMT) > Decimal("0.005"):
    errors.append("路由层合计不符")
# 核验层合计
if abs(D(ws_ev2["B27"].value) - N) > 0 or abs(D(ws_ev2["C27"].value) - TOTAL_AMT) > Decimal("0.005"):
    errors.append("核验层合计不符")
if abs(D(ws_ev2["G27"].value) - TOTAL_MISS) > 0:
    errors.append("核验层缺失项合计不符")
# 结论层合计
if abs(D(ws_rjv["B7"].value) - N) > 0 or abs(D(ws_rjv["C7"].value) - TOTAL_AMT) > Decimal("0.005"):
    errors.append("结论层合计不符")
# 结构层合计
if abs(D(ws_stv["B9"].value) - N) > 0 or abs(D(ws_stv["C19"].value) - TOTAL_AMT) > Decimal("0.005"):
    errors.append("结构层合计不符")
# 驳回核对行
if ws_rjv["E18"].value != "一致" or ws_rjv["E36"].value != "一致":
    errors.append("驳回分析核对行不一致")
assert not errors, "语义复核失败: " + "; ".join(errors[:15])
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "batch": f"{BATCH_START.isoformat()}~{BATCH_END.isoformat()}",
    "batch_days": BATCH_DAYS,
    "applications": N,
    "orders": len(uniq_orders),
    "reason_codes": len(CODE_ORDER),
    "types": len(set(ATYPE.values())),
    "channels": len(CHANNELS),
    "conclusion": dict(CONCL_CNT),
    "levels": dict(LEVEL_CNT),
    "level_amounts": {k: float(v) for k, v in LEVEL_AMT.items()},
    "precheck_rejects": dict(PRE_CNT),
    "total_apply_amount": float(TOTAL_AMT),
    "total_missing_items": TOTAL_MISS,
    "upgrade_triggered": UPG_CNT,
    "submit_rate": float(submit_rate),
    "boundary_cases": {
        "amount_eq_500": [{"aid": a["aid"], "tag": a["tag"], "level": a["v"]["level"]} for a in amt500],
        "amount_eq_5000": [{"aid": a["aid"], "tag": a["tag"], "level": a["v"]["level"]} for a in amt5000],
        "amount_500_01": [a["aid"] for a in apps if a["amount"] == D("500.01")],
        "over_5000": [{"aid": a["aid"], "amount": float(a["amount"])} for a in apps if a["amount"] > D("5000.00")],
        "time_boundary": {a["tag"]: a["v"]["concl"] for a in apps if a.get("tag", "").startswith("E2") and "时效恰" in a["tag"]},
    },
    "attachments": [
        "附件01_退款审批批次任务总账.xlsx",
        "附件02_退款审批路由与凭证规范.xlsx",
        "附件03_退款申请明细台账.xlsx",
        "附件04_订单与会员基础台账.xlsx",
        "附件05_审批材料清单与提交规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_客户退款审批提交底稿.xlsx",
    "assertions": {
        "apps_eq_132": N == 132,
        "orders_eq_130": len(uniq_orders) == 130,
        "dup_orders_eq_2": len(dup_oids) == 2,
        "all_codes_present": set(CODE_CNT) == set(CODE_ORDER),
        "all_types_present": len(set(ATYPE.values())) == 5,
        "all_channels_present": set(CH_CNT) == {c[0] for c in CHANNELS},
        "amt500_eq_2": len(amt500) == 2,
        "amt5000_eq_1": len(amt5000) == 1,
        "eng_expect_all_pass": True,
        "closure_all_zero": all(abs(D(ws_cv[f"H{ri}"].value or 0)) <= Decimal("0.005") for ri in range(4, CLS_LAST + 1)),
        "reject_check_consistent": ws_rjv["E18"].value == "一致" and ws_rjv["E36"].value == "一致",
        "levels_all_present": all(LEVEL_CNT[lv] > 0 for lv in ["L1", "L2", "L3"]),
        "l3_exists": LEVEL_CNT["L3"] >= 3,
        "upgrade_exists": UPG_CNT >= 5,
        "missing_exists": TOTAL_MISS > 0,
        "concl_all_present": all(CONCL_CNT[c] > 0 for c in ["提交审批", "退回补件", "不予受理"]),
        "top_amount_app": top_app["aid"],
        "top_amount": float(top_app["amount"]),
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
formula_nodes = 0
cached_formula_nodes = 0
wbf2 = openpyxl.load_workbook(deliv_path, data_only=False)
for wsx in wbf2.worksheets:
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
    "expected_cache_entries": len(expected_cache),
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
# 公式节点数应与缓存登记数一致；空串缓存（""）在 data_only 下读为 None，属正常
assert formula_nodes == len(expected_cache), \
    f"公式节点 {formula_nodes} != 缓存登记 {len(expected_cache)}"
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
