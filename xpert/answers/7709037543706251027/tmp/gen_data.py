#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037543706251027 商家主动退出协商清退方案、结算系数与保证金年限系数退还。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037543706251027"
ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q4主动退出协商清退批次"
FREEZE = date(2026, 11, 25)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s):
    return date.fromisoformat(s)
def yn(v):
    return "是" if v else "否"
def fnum(x):
    if isinstance(x, Decimal):
        return float(x)
    if isinstance(x, (date, datetime)):
        return float(to_excel(x))
    return x
def fmt_money(x):
    return f"{D(x):.2f}"
def pct6_str(n, d):
    return f"{(D(n) / D(d) * 100):.6f}%"

# ============================================================
# 一、输入数据：商家申请、保证金、结算流水参数与规则表
# ============================================================
# docs/auth 为材料状态；open_orders/aftersales/complaints 为冻结日残余义务。
MERCHANT_INPUT = [
    dict(mid="M-01", entry="2022-08-14", apply="2026-11-03", category="喂养用品", reason="经营战略收缩", deposit="60000.00", docs=True, auth=True, open_orders=0, aftersales=0, complaints=0, minor=0, completed="18640.25", transit="0", frozen="0", charge="2360.40", adj_type=None, adj_amount="0"),
    dict(mid="M-02", entry="2023-02-09", apply="2026-11-04", category="婴童服饰", reason="主体合并", deposit="45000.00", docs=True, auth=True, open_orders=0, aftersales=0, complaints=0, minor=0, completed="12480.60", transit="0", frozen="0", charge="1980.25", adj_type=None, adj_amount="0"),
    dict(mid="M-03", entry="2023-10-30", apply="2026-11-04", category="喂养用品", reason="供应链迁移", deposit="80000.00", docs=True, auth=True, open_orders=2, aftersales=1, complaints=0, minor=0, completed="15720.10", transit="2140.00", frozen="850.00", charge="3260.75", adj_type="物流补贴调整", adj_amount="420.00"),
    dict(mid="M-04", entry="2024-01-18", apply="2026-11-05", category="寝居用品", reason="经营战略收缩", deposit="52000.00", docs=True, auth=True, open_orders=0, aftersales=0, complaints=0, minor=0, completed="9860.00", transit="0", frozen="0", charge="1510.30", adj_type=None, adj_amount="0"),
    dict(mid="M-05", entry="2024-05-06", apply="2026-11-05", category="婴童服饰", reason="线下渠道转型", deposit="38000.00", docs=True, auth=True, open_orders=8, aftersales=2, complaints=0, minor=1, completed="22340.70", transit="4890.00", frozen="1680.00", charge="4860.90", adj_type=None, adj_amount="0"),
    dict(mid="M-06", entry="2024-09-22", apply="2026-11-06", category="玩具用品", reason="经营主体调整", deposit="66000.00", docs=True, auth=True, open_orders=14, aftersales=3, complaints=1, minor=0, completed="30120.40", transit="7230.00", frozen="2960.00", charge="6840.55", adj_type="广告费用调整", adj_amount="-950.00"),
    dict(mid="M-07", entry="2025-01-14", apply="2026-11-08", category="出行用品", reason="经营战略收缩", deposit="55000.00", docs=True, auth=True, open_orders=4, aftersales=1, complaints=0, minor=0, completed="11980.20", transit="1860.00", frozen="730.00", charge="2740.80", adj_type=None, adj_amount="0"),
    dict(mid="M-08", entry="2025-04-03", apply="2026-11-08", category="喂养用品", reason="停止线上经营", deposit="43000.00", docs=True, auth=True, open_orders=23, aftersales=6, complaints=2, minor=1, completed="17450.30", transit="9820.00", frozen="4280.00", charge="32180.00", adj_type="物流补贴调整", adj_amount="1500.00"),
    dict(mid="M-09", entry="2025-07-19", apply="2026-11-09", category="寝居用品", reason="主体注销", deposit="30000.00", docs=False, auth=False, open_orders=0, aftersales=0, complaints=0, minor=0, completed="8420.00", transit="0", frozen="0", charge="1480.60", adj_type=None, adj_amount="0"),
    dict(mid="M-10", entry="2025-10-08", apply="2026-11-10", category="玩具用品", reason="经营战略收缩", deposit="50000.00", docs=True, auth=True, open_orders=6, aftersales=2, complaints=0, minor=0, completed="14860.75", transit="3020.00", frozen="1160.00", charge="3590.45", adj_type=None, adj_amount="0"),
    dict(mid="M-11", entry="2026-01-23", apply="2026-11-11", category="喂养用品", reason="供应链迁移", deposit="36000.00", docs=True, auth=True, open_orders=0, aftersales=0, complaints=0, minor=0, completed="7680.40", transit="0", frozen="0", charge="990.20", adj_type=None, adj_amount="0"),
    dict(mid="M-12", entry="2026-05-11", apply="2026-11-12", category="婴童服饰", reason="停止线上经营", deposit="42000.00", docs=True, auth=True, open_orders=24, aftersales=5, complaints=2, minor=1, completed="13240.60", transit="8940.00", frozen="3860.00", charge="64000.00", adj_type="物流补贴调整", adj_amount="1000.00"),
    dict(mid="M-13", entry="2026-08-31", apply="2026-11-13", category="寝居用品", reason="主体合并", deposit="28000.00", docs=True, auth=False, open_orders=0, aftersales=0, complaints=0, minor=0, completed="6540.30", transit="0", frozen="0", charge="1220.50", adj_type=None, adj_amount="0"),
    dict(mid="M-14", entry="2022-12-20", apply="2026-11-15", category="出行用品", reason="经营战略收缩", deposit="90000.00", docs=True, auth=True, open_orders=1, aftersales=0, complaints=0, minor=0, completed="19860.00", transit="1260.00", frozen="0", charge="2890.00", adj_type="广告费用调整", adj_amount="-680.00"),
    dict(mid="M-15", entry="2024-02-25", apply="2026-11-16", category="喂养用品", reason="线下渠道转型", deposit="62000.00", docs=True, auth=True, open_orders=0, aftersales=1, complaints=0, minor=0, completed="11230.20", transit="0", frozen="980.00", charge="2140.40", adj_type=None, adj_amount="0"),
]

SETTLEMENT_COEFFS = {
    "已完成订单净额": Decimal("1.00"),
    "在途订单货值": Decimal("0.65"),
    "售后冻结余额": Decimal("0.40"),
    "退款与费用冲回": Decimal("1.00"),
    "物流补贴调整": Decimal("0.80"),
    "广告费用调整": Decimal("1.00"),
}
COEFF_EXPLAIN = {
    "已完成订单净额": "已过售后期且无冻结，100%计入待结",
    "在途订单货值": "未确认签收，按65%计入当前测算，清零后复核",
    "售后冻结余额": "售后处置未完成，按40%计入当前测算",
    "退款与费用冲回": "退款、平台服务费与费用冲回按100%扣减",
    "物流补贴调整": "协商批次内已确认补贴按80%计入",
    "广告费用调整": "已确认广告费用调整按100%计入或扣减",
}
TENURE_BANDS = [
    ("满36个月", "≥36", Decimal("1.00"), "抵扣后可退保证金100%进入即时退还"),
    ("24至35个月", "24~35", Decimal("0.95"), "95%即时退还，5%延后释放"),
    ("12至23个月", "12~23", Decimal("0.88"), "88%即时退还，12%延后释放"),
    ("不足12个月", "0~11", Decimal("0.80"), "80%即时退还，20%延后释放"),
]
NODE_TEMPLATES = {
    "L1快速协商": [
        (1, "协商退出确认", "清退专员", 1, "退出申请", "协商纪要"),
        (2, "商品下架与截点", "商家运营", 3, "节点1", "商品下架清单"),
        (3, "结算复核", "财务结算", 8, "节点2", "结算复核表"),
        (4, "保证金退还审批", "财务结算", 13, "节点3", "保证金退还审批单"),
        (5, "权限关闭与资料归档", "平台治理", 21, "节点4", "归档封套"),
    ],
    "L2标准协商": [
        (1, "协商退出确认", "清退专员", 2, "退出申请", "协商纪要"),
        (2, "材料与授权复核", "合规专员", 5, "节点1", "材料复核记录"),
        (3, "在途订单清零", "商家运营", 10, "节点2", "在途订单清零证明"),
        (4, "售后投诉处置", "客服运营", 17, "节点3", "售后投诉处置表"),
        (5, "结算复核", "财务结算", 22, "节点4", "结算复核表"),
        (6, "保证金退还审批", "财务结算", 27, "节点5", "保证金退还审批单"),
        (7, "权限关闭与资料归档", "平台治理", 35, "节点6", "归档封套"),
    ],
    "L3审慎协商": [
        (1, "协商退出确认", "清退专员", 2, "退出申请", "协商纪要"),
        (2, "材料补正", "合规专员", 7, "节点1", "材料补正记录"),
        (3, "在途订单清零", "商家运营", 14, "节点2", "在途订单清零证明"),
        (4, "售后投诉复核", "客服运营", 21, "节点3", "售后投诉复核表"),
        (5, "结算复核", "财务结算", 28, "节点4", "结算复核表"),
        (6, "保证金处置复核", "财务结算", 33, "节点5", "保证金处置复核单"),
        (7, "权限关闭", "平台治理", 40, "节点6", "权限关闭记录"),
        (8, "资料归档", "平台治理", 45, "节点7", "归档封套"),
    ],
}
LEVEL_MAX_DAYS = {"L1快速协商": 21, "L2标准协商": 35, "L3审慎协商": 45}
LEVEL_NODE_COUNT = {k: len(v) for k, v in NODE_TEMPLATES.items()}
LEVEL_ARCHIVE_COUNT = {"L1快速协商": 6, "L2标准协商": 8, "L3审慎协商": 10}
ARCHIVE_ITEMS = {
    "L1快速协商": ["主动退出申请书", "授权代表证明", "协商纪要", "结算确认书", "保证金处置确认书", "权限关闭记录"],
    "L2标准协商": ["主动退出申请书", "授权代表证明", "协商纪要", "结算确认书", "保证金处置确认书", "权限关闭记录", "在途订单清零证明", "售后投诉处置表"],
    "L3审慎协商": ["主动退出申请书", "授权代表证明", "协商纪要", "结算确认书", "保证金处置确认书", "权限关闭记录", "材料补正记录", "在途订单清零证明", "售后投诉复核表", "财务复核签章"],
}

# ============================================================
# 二、自下而上计算：触发、级别、结算净额、保证金处置
# ============================================================
def full_months(start, end):
    months = (end.year - start.year) * 12 + end.month - start.month
    if end.day < start.day:
        months -= 1
    return months

def tenure_coeff(months):
    if months >= 36:
        return Decimal("1.00")
    if months >= 24:
        return Decimal("0.95")
    if months >= 12:
        return Decimal("0.88")
    return Decimal("0.80")

def is_conditional(m):
    return (not m["docs"]) or (not m["auth"]) or m["open_orders"] > 20 or m["aftersales"] >= 5 or m["complaints"] >= 2

def decide_level(m):
    if m["open_orders"] > 20 or m["aftersales"] >= 5 or m["complaints"] >= 2 or ((not m["docs"]) and (not m["auth"])):
        return "L3审慎协商"
    if m["open_orders"] == 0 and m["aftersales"] == 0 and m["complaints"] == 0 and m["docs"] and m["auth"]:
        return "L1快速协商"
    return "L2标准协商"

def make_ledger_rows():
    rows = []
    seq = 1
    for m in MERCHANT_INPUT:
        items = [
            ("已完成订单净额", D(m["completed"]), "已完成销售扣减基础费用后的净额"),
        ]
        if D(m["transit"]) != 0:
            items.append(("在途订单货值", D(m["transit"]), "冻结日已发货未确认签收订单"))
        if D(m["frozen"]) != 0:
            items.append(("售后冻结余额", D(m["frozen"]), "售后工单未关闭而冻结的结算余额"))
        items.append(("退款与费用冲回", -D(m["charge"]), "退款、平台服务费与费用冲回"))
        if m["adj_type"]:
            items.append((m["adj_type"], D(m["adj_amount"]), "协商批次内确认的附加调整"))
        for typ, amount, note in items:
            coeff = SETTLEMENT_COEFFS[typ]
            rows.append(dict(
                line_id=f"S-{seq:03d}", mid=m["mid"], type=typ, amount=money(amount), coeff=coeff,
                weighted=money(amount * coeff), booked=FREEZE - timedelta(days=(seq * 3) % 18 + 1), note=note,
            ))
            seq += 1
    return rows

LEDGER = make_ledger_rows()
NET_BY_MERCHANT = defaultdict(lambda: Decimal("0.00"))
for row in LEDGER:
    NET_BY_MERCHANT[row["mid"]] += row["weighted"]

MERCHANTS = []
for src in MERCHANT_INPUT:
    m = dict(src)
    m["entry_date"] = dt(src["entry"])
    m["apply_date"] = dt(src["apply"])
    m["deposit"] = money(src["deposit"])
    m["tenure_months"] = full_months(m["entry_date"], FREEZE)
    m["coeff"] = tenure_coeff(m["tenure_months"])
    m["trigger"] = "附条件触发" if is_conditional(m) else "标准触发"
    m["level"] = decide_level(m)
    m["net"] = money(NET_BY_MERCHANT[m["mid"]])
    negative_need = max(-m["net"], Decimal("0.00"))
    m["offset"] = money(min(negative_need, m["deposit"]))
    m["repayment"] = money(max(negative_need - m["deposit"], Decimal("0.00")))
    m["refundable"] = money(m["deposit"] - m["offset"])
    m["immediate_refund"] = money(m["refundable"] * m["coeff"])
    m["deferred_release"] = money(m["refundable"] - m["immediate_refund"])
    m["positive_net"] = money(max(m["net"], Decimal("0.00")))
    m["cash_now"] = money(m["positive_net"] + m["immediate_refund"])
    m["forfeit"] = money(m["deposit"] - m["offset"] - m["refundable"])
    m["node_count"] = LEVEL_NODE_COUNT[m["level"]]
    m["archive_count"] = LEVEL_ARCHIVE_COUNT[m["level"]]
    m["max_days"] = LEVEL_MAX_DAYS[m["level"]]
    m["completion_date"] = FREEZE + timedelta(days=m["max_days"])
    m["deferred_date"] = m["completion_date"] + timedelta(days=30)
    if m["repayment"] > 0:
        m["action"] = "先补缴后进入节点；8节点审慎协商"
    elif m["offset"] > 0:
        m["action"] = "保证金抵扣负净额；按级别节点执行"
    elif m["level"] == "L1快速协商":
        m["action"] = "5节点快速协商；完成结算后关闭权限"
    elif m["level"] == "L2标准协商":
        m["action"] = "7节点标准协商；先清零在途与售后"
    else:
        m["action"] = "8节点审慎协商；材料补正与财务复核前置"
    if m["repayment"] > 0:
        m["treatment"] = "商家补缴后重启退还"
    elif m["offset"] > 0:
        m["treatment"] = "负净额已抵扣；剩余按系数退还"
    elif m["deferred_release"] > 0:
        m["treatment"] = "按系数即时退还并形成延后释放"
    else:
        m["treatment"] = "保证金全额即时退还"
    MERCHANTS.append(m)

TR_CNT = Counter(m["trigger"] for m in MERCHANTS)
LEVEL_CNT = Counter(m["level"] for m in MERCHANTS)
COEFF_CNT = Counter(f"{m['coeff']:.2f}" for m in MERCHANTS)
assert len(MERCHANTS) == 15
assert len(LEDGER) == 51
assert TR_CNT == {"标准触发": 11, "附条件触发": 4}, TR_CNT
assert LEVEL_CNT == {"L1快速协商": 4, "L2标准协商": 8, "L3审慎协商": 3}, LEVEL_CNT
assert COEFF_CNT == {"1.00": 4, "0.95": 4, "0.88": 4, "0.80": 3}, COEFF_CNT

sumd = lambda key: sum((m[key] for m in MERCHANTS), Decimal("0.00"))
DEPOSIT_TOTAL = sumd("deposit")
NET_TOTAL = sumd("net")
POSITIVE_NET_TOTAL = sumd("positive_net")
OFFSET_TOTAL = sumd("offset")
REPAY_TOTAL = sumd("repayment")
REFUNDABLE_TOTAL = sumd("refundable")
IMMEDIATE_TOTAL = sumd("immediate_refund")
DEFERRED_TOTAL = sumd("deferred_release")
CASH_TOTAL = sumd("cash_now")
FORFEIT_TOTAL = sumd("forfeit")
LEDGER_NET_TOTAL = sum((r["weighted"] for r in LEDGER), Decimal("0.00"))
LEDGER_POSITIVE_TOTAL = sum((r["weighted"] for r in LEDGER if r["weighted"] > 0), Decimal("0.00"))
LEDGER_NEGATIVE_TOTAL = sum((-r["weighted"] for r in LEDGER if r["weighted"] < 0), Decimal("0.00"))
NODE_TOTAL = sum(m["node_count"] for m in MERCHANTS)
ARCHIVE_TOTAL = sum(m["archive_count"] for m in MERCHANTS)
assert NET_TOTAL == LEDGER_NET_TOTAL
assert DEPOSIT_TOTAL == OFFSET_TOTAL + REFUNDABLE_TOTAL
assert REFUNDABLE_TOTAL == IMMEDIATE_TOTAL + DEFERRED_TOTAL
assert CASH_TOTAL == POSITIVE_NET_TOTAL + IMMEDIATE_TOTAL
assert FORFEIT_TOTAL == 0
assert NODE_TOTAL == 100 and ARCHIVE_TOTAL == 118

# ============================================================
# 三、xlsx 写入、公式缓存注入与公式语义独立复算
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"), top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM4_FMT = "0.0000"
PCT6_FMT = "0.000000%"

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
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
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[3].height = 30
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, note in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, note).font = NOTE_FONT
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_with_cache(wb, path):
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
        target = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = target if target.startswith("xl/") else "xl/" + target
    sheet_to_xml = {e.attrib["name"]: rid_to_target[e.attrib[f"{{{rel_ns}}}id"]] for e in wb_root.iter(f"{{{ns}}}sheet")}
    by_xml = defaultdict(dict)
    for (sheet, coord), val in expected.items():
        by_xml[sheet_to_xml[sheet]][coord] = val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref not in cmap:
                continue
            val = cmap[ref]
            if isinstance(val, str):
                c_el.attrib["t"] = "str"
            else:
                c_el.attrib.pop("t", None)
            v_el = c_el.find(f"{{{ns}}}v")
            if v_el is None:
                v_el = ET.SubElement(c_el, f"{{{ns}}}v")
            v_el.text = val if isinstance(val, str) else repr(float(val))
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected

class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def criteria_match(value, criteria):
    if isinstance(criteria, str):
        match = re.match(r'^(<=|>=|<>|=|<|>)(.+)$', criteria)
        if match:
            op, raw = match.groups()
            try:
                rhs = float(raw)
            except ValueError:
                rhs = raw
            if op == "=":
                return value == rhs
            if op == "<>":
                return value != rhs
            try:
                left = float(value)
                right = float(rhs)
            except (TypeError, ValueError):
                return False
            return {"<": left < right, ">": left > right, "<=": left <= right, ">=": left >= right}[op]
    return value == criteria

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if criteria_match(value, criteria))

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng=None):
    values = flatten(rng)
    sums = flatten(rng if sumrng is None else sumrng)
    return sum((s for value, s in zip(values, sums) if criteria_match(value, criteria)), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals) - 1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {
        'CELL': cell,
        'IF': lambda condition, yes, no: yes if condition else no,
        'IFERROR': lambda value, fallback: value,
        'AND': lambda *args: all(flatten(args)),
        'OR': lambda *args: any(flatten(args)),
        'ROUND': xl_round,
        'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        'COUNTIF': xcountif,
        'COUNTIFS': xcountifs,
        'SUMIF': xsumif,
        'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
        'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        'MIN': lambda *args: min(flatten(args)),
        'MAX': lambda *args: max(flatten(args)),
        'STDEV_S': stdev_s,
        'ABS': abs,
        'VLOOKUP': xvlookup,
    }
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb, expected_map):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = set(expected_map)
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = expected_map[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:8]
    return max_error

# ============================================================
# 四、五份附件
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "任务书", f"{ENTITY} · {BATCH}任务书", ["项目", "内容"], [
    ["审核主体", f"{LEGAL_ENTITY}（品牌：{ENTITY}）"],
    ["批次", BATCH],
    ["冻结时点", "2026-11-25 09:00"],
    ["对象", "15家主动申请退出商家；51条结算流水；15份保证金台账"],
    ["任务", "核验触发条件、判定协商级别、测算净待结、安排保证金退还、编排流程节点与资料归档"],
    ["交付物", "主动退出商家协商清退方案与结算测算报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [24, 110])
sheet_table(wb, "触发与分级规则", f"{ENTITY} · 主动退出触发与协商分级规则", ["规则", "项目", "执行口径"], [
    ["TR-01", "主动退出基础触发", "商家或其授权代表提交书面退出申请；本批次15家均为商家主动退出"],
    ["TR-02", "附条件触发", "资料不齐、授权不完备、未结订单>20、售后中工单≥5或90日投诉≥2时，先补正或复核再执行"],
    ["TR-03", "排除强制清退", "本批次无售假强制清退、无平台罚没、无消费者赔付顺位"],
    ["LV-01", "L1快速协商", "资料与授权完备，且未结订单、售后中工单、90日投诉均为0；5节点，最长21天"],
    ["LV-02", "L2标准协商", "存在一般残余义务或单项材料补正，但未达到L3条件；7节点，最长35天"],
    ["LV-03", "L3审慎协商", "未结订单>20、售后中工单≥5、90日投诉≥2，或资料与授权均不完备；8节点，最长45天"],
], [12, 24, 100])
sheet_table(wb, "无罚没口径", f"{ENTITY} · 协商清退无罚没口径", ["项目", "口径"], [
    ["保证金所有权", "保证金本金只用于结算抵扣和按规则退还；不得作为罚没收入"],
    ["年限系数", "年限系数只决定即时退还与延后释放的时间结构，不改变商家最终所有权"],
    ["延后释放", "延后部分在资料归档完成后进入30天观察期；无新增合法索赔即释放"],
    ["结算抵扣", "净待结为负时先以保证金抵扣；保证金不足部分形成商家补缴"],
    ["禁止事项", "不得套用售假强制清退的罚没、消费者赔付顺位或90天强制节点"],
], [24, 108])
wb.save(os.path.join(ATT, "附件01_协商清退任务书与分级规则.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
merchant_rows = [[
    m["mid"], m["entry_date"], m["apply_date"], m["category"], m["reason"], m["tenure_months"], float(m["deposit"]),
    yn(m["docs"]), yn(m["auth"]), m["open_orders"], m["aftersales"], m["complaints"], m["minor"],
] for m in MERCHANTS]
sheet_table(wb, "商家申请台账", f"{ENTITY} · 15家主动退出申请台账", ["商家ID", "入驻日期", "申请日期", "经营类目", "退出原因", "经营月数", "保证金本金", "资料齐备", "授权完备", "未结订单数", "售后中工单数", "90日投诉数", "轻微违规数"], merchant_rows, [12, 14, 14, 16, 18, 12, 16, 12, 12, 12, 14, 12, 12], {2: DATE_FMT, 3: DATE_FMT, 6: INT_FMT, 7: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT})
sheet_table(wb, "保证金台账", f"{ENTITY} · 保证金本金台账", ["商家ID", "保证金本金", "保证金状态", "冻结日口径"], [[m["mid"], float(m["deposit"]), "在保", "主动退出协商批次；不罚没"] for m in MERCHANTS], [14, 18, 14, 54], {2: NUM2_FMT})
sheet_table(wb, "材料状态", f"{ENTITY} · 材料与残余义务状态", ["商家ID", "资料状态", "授权状态", "残余义务摘要", "协商提示"], [[
    m["mid"], yn(m["docs"]), yn(m["auth"]), f"未结{m['open_orders']}单/售后{m['aftersales']}件/投诉{m['complaints']}件",
    "需补正或审慎复核" if m["trigger"] == "附条件触发" else "可按协商节点推进",
] for m in MERCHANTS], [14, 14, 14, 44, 42])
wb.save(os.path.join(ATT, "附件02_商家申请与保证金台账.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "结算流水", f"{ENTITY} · 51条结算流水", ["流水ID", "商家ID", "结算类型", "原始净额", "记账日", "说明"], [[
    r["line_id"], r["mid"], r["type"], float(r["amount"]), r["booked"], r["note"],
] for r in LEDGER], [12, 12, 20, 16, 14, 58], {4: NUM2_FMT, 5: DATE_FMT}, ["金额为 signed amount：正数表示平台应结给商家，负数表示商家应冲回或扣减。"])
sheet_table(wb, "结算系数", f"{ENTITY} · 结算类型系数", ["结算类型", "系数", "口径"], [[k, float(v), COEFF_EXPLAIN[k]] for k, v in SETTLEMENT_COEFFS.items()], [22, 12, 88], {2: NUM4_FMT})
sheet_table(wb, "测算口径", f"{ENTITY} · 净待结测算口径", ["项目", "口径"], [
    ["逐笔加权", "加权净额=原始净额×结算类型系数，Decimal+ROUND_HALF_UP保留2位"],
    ["净待结", "同一商家51条流水按商家ID归集；正数为平台应结给商家，负数为商家应冲回"],
    ["保证金联动", "负净额先抵扣保证金；保证金不足部分形成商家补缴"],
    ["复算要求", "SUMIF/COUNTIFS必须逐笔复算，不得只引用汇总表"],
], [22, 106])
wb.save(os.path.join(ATT, "附件03_结算流水与系数口径.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "年限系数表", f"{ENTITY} · 保证金年限系数表", ["经营年限", "月数口径", "系数", "退还安排"], [[a, b, float(c), d] for a, b, c, d in TENURE_BANDS], [20, 14, 12, 78], {3: NUM4_FMT})
sheet_table(wb, "处置规则", f"{ENTITY} · 保证金处置规则", ["步骤", "公式或动作", "说明"], [
    ["1", "负净额=-min(结算净额,0)", "只在净待结为负时形成抵扣需求"],
    ["2", "保证金抵扣=min(负净额,保证金本金)", "抵扣是债务清偿，不是罚没"],
    ["3", "商家补缴=max(负净额-保证金本金,0)", "保证金不足时由商家补缴后重启流程"],
    ["4", "抵扣后可退保证金=保证金本金-保证金抵扣", "该余额最终全部归属商家"],
    ["5", "即时退还=ROUND(抵扣后可退保证金×年限系数,2)", "Decimal+ROUND_HALF_UP"],
    ["6", "延后释放=抵扣后可退保证金-即时退还", "差额用于吸收舍入，保证闭合"],
    ["7", "罚没金额=0", "协商主动退出不适用罚没"],
], [10, 56, 70])
sheet_table(wb, "边界判例", f"{ENTITY} · 保证金边界判例", ["判例", "处理"], [
    ["系数为1.00", "即时退还=抵扣后可退保证金，延后释放为0"],
    ["负净额小于保证金", "先抵扣，剩余保证金仍按年限系数拆分"],
    ["负净额大于保证金", "保证金全额抵扣，差额为商家补缴，不产生平台罚没"],
    ["延后释放", "资料归档后进入30天观察期；无新增合法索赔即释放"],
], [30, 96])
wb.save(os.path.join(ATT, "附件04_保证金年限系数与处置规则.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
node_rows = []
for level, nodes in NODE_TEMPLATES.items():
    for seq, name, owner, offset, dep, artifact in nodes:
        node_rows.append([level, seq, name, owner, offset, dep, artifact])
sheet_table(wb, "节点模板", f"{ENTITY} · 协商清退节点模板", ["级别", "节点序号", "节点名称", "责任方", "偏移天数", "前置依赖", "归档输出"], node_rows, [18, 12, 26, 16, 12, 18, 34], {2: INT_FMT, 5: INT_FMT}, ["偏移天数以2026-11-25冻结日为T0；L1/L2/L3最长节点分别为21/35/45天。"])
archive_rows = []
for level, items in ARCHIVE_ITEMS.items():
    for i, item in enumerate(items, 1):
        archive_rows.append([level, i, item, "归档封套", "缺失则不得关闭归档节点"])
sheet_table(wb, "归档清单", f"{ENTITY} · 资料归档清单", ["级别", "序号", "材料名称", "归档载体", "门禁"], archive_rows, [18, 10, 34, 18, 54], {2: INT_FMT})
sheet_table(wb, "统计口径", f"{ENTITY} · 统计与勾稽口径", ["项目", "口径", "闭合要求"], [
    ["触发类型", "标准触发/附条件触发", "两类合计=15"],
    ["协商级别", "L1/L2/L3", "三级合计=15"],
    ["年限系数", "1.00/0.95/0.88/0.80", "四组合计=15"],
    ["节点", "逐商家按级别展开", "节点行数=Σ商家节点数"],
    ["归档", "逐商家按级别配置", "归档材料数=Σ商家归档数"],
    ["保证金", "本金=抵扣+抵扣后可退；抵扣后可退=即时+延后", "勾稽差=0"],
    ["百分比", "数量/15", "格式0.000000%"],
], [22, 70, 44])
wb.save(os.path.join(ATT, "附件05_流程节点资料归档与统计口径.xlsx"))

# ============================================================
# 五、交付物：8张工作表，真实公式+OOXML缓存
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "方案总览"
ws.cell(1, 1, f"{ENTITY} · 主动退出商家协商清退方案与结算测算报告").font = TITLE_FONT
ws.merge_cells("A1:D1")
put(ws, 3, 1, "冻结日", bold=True)
put(ws, 3, 2, FREEZE, fmt=DATE_FMT)
put(ws, 3, 3, "所有节点日期以冻结日为T0")
put(ws, 4, 1, "批次", bold=True)
put(ws, 4, 2, BATCH)
put(ws, 4, 3, "主动退出协商清退；无罚没")
M_FIRST, M_LAST = 4, 3 + len(MERCHANTS)
L_FIRST, L_LAST = 4, 3 + len(LEDGER)
NODE_COUNT_TOTAL = NODE_TOTAL
N_FIRST, N_LAST = 4, 3 + NODE_COUNT_TOTAL
merchant_range = lambda col: f"'商家逐户方案'!${col}${M_FIRST}:${col}${M_LAST}"
ledger_range = lambda col: f"'结算流水测算'!${col}${L_FIRST}:${col}${L_LAST}"
node_range = lambda col: f"'级别节点编排'!${col}${N_FIRST}:${col}${N_LAST}"
overview_rows = [
    (5, "商家总数", (f"=COUNTA({merchant_range('A')})", len(MERCHANTS)), INT_FMT, "逐商家生成方案"),
    (6, "结算流水条数", (f"=COUNTA({ledger_range('A')})", len(LEDGER)), INT_FMT, "逐笔加权"),
    (7, "触发分布", (f"=COUNTIF({merchant_range('O')},\"标准触发\")&\"标准 / \"&COUNTIF({merchant_range('O')},\"附条件触发\")&\"附条件\"", f"{TR_CNT['标准触发']}标准 / {TR_CNT['附条件触发']}附条件"), None, "合计15"),
    (8, "级别分布", (f"=COUNTIF({merchant_range('P')},\"L1快速协商\")&\"L1 / \"&COUNTIF({merchant_range('P')},\"L2标准协商\")&\"L2 / \"&COUNTIF({merchant_range('P')},\"L3审慎协商\")&\"L3\"", f"{LEVEL_CNT['L1快速协商']}L1 / {LEVEL_CNT['L2标准协商']}L2 / {LEVEL_CNT['L3审慎协商']}L3"), None, "5/7/8节点"),
    (9, "保证金本金合计", (f"=SUM({merchant_range('G')})", float(DEPOSIT_TOTAL)), NUM2_FMT, "只在结算中抵扣，不罚没"),
    (10, "结算净额合计", (f"=SUM({merchant_range('Q')})", float(NET_TOTAL)), NUM2_FMT, "正负净额代数和"),
    (11, "保证金抵扣合计", (f"=SUM({merchant_range('R')})", float(OFFSET_TOTAL)), NUM2_FMT, "负净额抵扣"),
    (12, "抵扣后可退合计", (f"=SUM({merchant_range('T')})", float(REFUNDABLE_TOTAL)), NUM2_FMT, "保证金本金-抵扣"),
    (13, "即时退还合计", (f"=SUM({merchant_range('U')})", float(IMMEDIATE_TOTAL)), NUM2_FMT, "按年限系数"),
    (14, "延后释放合计", (f"=SUM({merchant_range('V')})", float(DEFERRED_TOTAL)), NUM2_FMT, "归档后30天观察"),
    (15, "商家补缴合计", (f"=SUM({merchant_range('S')})", float(REPAY_TOTAL)), NUM2_FMT, "保证金不足部分"),
    (16, "本期应拨现金合计", (f"=SUM({merchant_range('X')})", float(CASH_TOTAL)), NUM2_FMT, "正向净待结+即时退还"),
    (17, "罚没金额合计", (f"=SUM({merchant_range('Y')})", float(FORFEIT_TOTAL)), NUM2_FMT, "协商主动退出固定为0"),
    (18, "节点总数", (f"=SUM({merchant_range('Z')})", NODE_TOTAL), INT_FMT, "L1=5/L2=7/L3=8"),
    (19, "归档材料总数", (f"=SUM({merchant_range('AA')})", ARCHIVE_TOTAL), INT_FMT, "L1=6/L2=8/L3=10"),
    (20, "最晚计划完成日", (f"=MAX({merchant_range('AB')})", float(to_excel(max(m["completion_date"] for m in MERCHANTS)))), DATE_FMT, "L3为45天"),
]
for row, label, val, fmt, note in overview_rows:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
    put(ws, row, 3, note)
put(ws, 22, 1, "核心口径", bold=True)
put(ws, 22, 2, "本批次为主动退出协商清退；保证金年限系数只决定即时/延后时间结构，不形成罚没；不得套用售假强制清退节点。")
autowidth(ws, [24, 38, 54, 18])
wrap_all(ws, 1)

ws = wb.create_sheet("结算流水测算")
headers = ["流水ID", "商家ID", "结算类型", "原始净额", "结算系数", "加权净额", "记账日", "方向", "说明"]
ws.cell(1, 1, f"{ENTITY} · 结算流水逐笔系数测算").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
COEFF_TABLE = "'口径说明与源数据快照'!$A$13:$B$18"
for row, item in enumerate(LEDGER, L_FIRST):
    put(ws, row, 1, item["line_id"])
    put(ws, row, 2, item["mid"])
    put(ws, row, 3, item["type"])
    put(ws, row, 4, float(item["amount"]), fmt=NUM2_FMT)
    put(ws, row, 5, (f"=VLOOKUP(C{row},{COEFF_TABLE},2,FALSE)", float(item["coeff"])), fmt=NUM4_FMT)
    put(ws, row, 6, (f"=ROUND(D{row}*E{row},2)", float(item["weighted"])), fmt=NUM2_FMT)
    put(ws, row, 7, item["booked"], fmt=DATE_FMT)
    direction = "平台应结给商家" if item["amount"] >= 0 else "商家应冲回/扣减"
    put(ws, row, 8, (f'=IF(D{row}>=0,"平台应结给商家","商家应冲回/扣减")', direction))
    put(ws, row, 9, item["note"])
autowidth(ws, [12, 12, 20, 16, 12, 16, 14, 22, 58])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

ws = wb.create_sheet("商家逐户方案")
headers = ["商家ID", "入驻日期", "经营月数", "经营类目", "申请日", "退出原因", "保证金本金", "资料齐备", "授权完备", "未结订单数", "售后中工单数", "90日投诉数", "轻微违规数", "年限系数", "触发类型", "清退级别", "结算净额", "保证金抵扣", "商家补缴", "抵扣后可退保证金", "即时退还保证金", "延后释放保证金", "正向净待结", "本期应拨现金", "罚没金额", "节点数", "归档材料数", "计划完成日", "延后释放预计日", "方案动作"]
ws.cell(1, 1, f"{ENTITY} · 15家商家逐户协商清退方案").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
for row, m in enumerate(MERCHANTS, M_FIRST):
    base = [m["mid"], m["entry_date"], m["tenure_months"], m["category"], m["apply_date"], m["reason"], float(m["deposit"]), yn(m["docs"]), yn(m["auth"]), m["open_orders"], m["aftersales"], m["complaints"], m["minor"]]
    for col, val in enumerate(base, 1):
        put(ws, row, col, val, fmt=DATE_FMT if col in (2, 5) else NUM2_FMT if col == 7 else INT_FMT if col in (3, 10, 11, 12, 13) else None)
    formulas = [
        (14, f'=IF(C{row}>=36,1,IF(C{row}>=24,0.95,IF(C{row}>=12,0.88,0.8)))', float(m["coeff"]), NUM4_FMT),
        (15, f'=IF(OR(H{row}="否",I{row}="否",J{row}>20,K{row}>=5,L{row}>=2),"附条件触发","标准触发")', m["trigger"], None),
        (16, f'=IF(OR(J{row}>20,K{row}>=5,L{row}>=2,AND(H{row}="否",I{row}="否")),"L3审慎协商",IF(AND(J{row}=0,K{row}=0,L{row}=0,H{row}="是",I{row}="是"),"L1快速协商","L2标准协商"))', m["level"], None),
        (17, f"=ROUND(SUMIF({ledger_range('B')},A{row},{ledger_range('F')}),2)", float(m["net"]), NUM2_FMT),
        (18, f'=MIN(MAX(-Q{row},0),G{row})', float(m["offset"]), NUM2_FMT),
        (19, f'=MAX(-Q{row}-G{row},0)', float(m["repayment"]), NUM2_FMT),
        (20, f'=G{row}-R{row}', float(m["refundable"]), NUM2_FMT),
        (21, f'=ROUND(T{row}*N{row},2)', float(m["immediate_refund"]), NUM2_FMT),
        (22, f'=T{row}-U{row}', float(m["deferred_release"]), NUM2_FMT),
        (23, f'=MAX(Q{row},0)', float(m["positive_net"]), NUM2_FMT),
        (24, f'=W{row}+U{row}', float(m["cash_now"]), NUM2_FMT),
        (25, f'=ROUND(G{row}-R{row}-T{row},2)', float(m["forfeit"]), NUM2_FMT),
        (26, f'=IF(P{row}="L1快速协商",5,IF(P{row}="L2标准协商",7,8))', m["node_count"], INT_FMT),
        (27, f'=IF(P{row}="L1快速协商",6,IF(P{row}="L2标准协商",8,10))', m["archive_count"], INT_FMT),
        (28, f"='方案总览'!$B$3+IF(P{row}=\"L1快速协商\",21,IF(P{row}=\"L2标准协商\",35,45))", float(to_excel(m["completion_date"])), DATE_FMT),
        (29, f'=AB{row}+30', float(to_excel(m["deferred_date"])), DATE_FMT),
        (30, f'=IF(S{row}>0,"先补缴后进入节点；8节点审慎协商",IF(R{row}>0,"保证金抵扣负净额；按级别节点执行",IF(P{row}="L1快速协商","5节点快速协商；完成结算后关闭权限",IF(P{row}="L2标准协商","7节点标准协商；先清零在途与售后","8节点审慎协商；材料补正与财务复核前置"))))', m["action"], None),
    ]
    for col, formula, expected, fmt in formulas:
        put(ws, row, col, (formula, expected), fmt=fmt)
autowidth(ws, [12, 14, 12, 16, 14, 18, 16, 12, 12, 12, 14, 12, 12, 12, 16, 18, 16, 16, 16, 18, 18, 18, 16, 18, 14, 10, 12, 14, 16, 52])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

ws = wb.create_sheet("保证金处置明细")
headers = ["商家ID", "保证金本金", "年限系数", "结算净额", "保证金抵扣", "商家补缴", "抵扣后可退", "即时退还", "延后释放", "正向净待结", "本期应拨现金", "罚没金额", "延后释放预计日", "处置结论"]
ws.cell(1, 1, f"{ENTITY} · 保证金年限系数退还与净待结处置").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
source_cols = ["A", "G", "N", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "AC"]
for idx, m in enumerate(MERCHANTS):
    row = idx + 4
    src = idx + M_FIRST
    expected_values = [m["mid"], float(m["deposit"]), float(m["coeff"]), float(m["net"]), float(m["offset"]), float(m["repayment"]), float(m["refundable"]), float(m["immediate_refund"]), float(m["deferred_release"]), float(m["positive_net"]), float(m["cash_now"]), float(m["forfeit"]), float(to_excel(m["deferred_date"]))]
    for col, (source_col, expected) in enumerate(zip(source_cols, expected_values), 1):
        put(ws, row, col, (f"='商家逐户方案'!{source_col}{src}", expected), fmt=DATE_FMT if col == 13 else NUM4_FMT if col == 3 else NUM2_FMT if col in (2, 4, 5, 6, 7, 8, 9, 10, 11, 12) else None)
    put(ws, row, 14, (f'=IF(F{row}>0,"商家补缴后重启退还",IF(E{row}>0,"负净额已抵扣；剩余按系数退还",IF(I{row}>0,"按系数即时退还并形成延后释放","保证金全额即时退还")))', m["treatment"]))
put(ws, 20, 1, "合计", bold=True)
for col, key in [(2, "deposit"), (5, "offset"), (6, "repayment"), (7, "refundable"), (8, "immediate_refund"), (9, "deferred_release"), (10, "positive_net"), (11, "cash_now"), (12, "forfeit")]:
    letter = get_column_letter(col)
    put(ws, 20, col, (f"=SUM({letter}4:{letter}18)", float(sumd(key))), fmt=NUM2_FMT, bold=True)
autowidth(ws, [12, 16, 12, 16, 16, 16, 16, 16, 16, 16, 18, 14, 16, 44])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

ws = wb.create_sheet("级别节点编排")
headers = ["商家ID", "清退级别", "节点序号", "节点名称", "责任方", "偏移天数", "计划日期", "前置依赖", "归档输出"]
ws.cell(1, 1, f"{ENTITY} · 逐商家流程节点编排").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
node_rows_out = []
for midx, m in enumerate(MERCHANTS):
    src = midx + M_FIRST
    for seq, name, owner, offset, dep, artifact in NODE_TEMPLATES[m["level"]]:
        node_rows_out.append((m, src, seq, name, owner, offset, dep, artifact))
assert len(node_rows_out) == NODE_TOTAL
for row, (m, src, seq, name, owner, offset, dep, artifact) in enumerate(node_rows_out, N_FIRST):
    put(ws, row, 1, (f"='商家逐户方案'!A{src}", m["mid"]))
    put(ws, row, 2, (f"='商家逐户方案'!P{src}", m["level"]))
    put(ws, row, 3, seq, fmt=INT_FMT)
    put(ws, row, 4, name)
    put(ws, row, 5, owner)
    put(ws, row, 6, offset, fmt=INT_FMT)
    expected_day = FREEZE + timedelta(days=offset)
    put(ws, row, 7, (f"='方案总览'!$B$3+F{row}", float(to_excel(expected_day))), fmt=DATE_FMT)
    put(ws, row, 8, dep)
    put(ws, row, 9, artifact)
autowidth(ws, [12, 18, 12, 28, 16, 12, 14, 18, 34])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

ws = wb.create_sheet("统计汇总与勾稽")
ws.cell(1, 1, f"{ENTITY} · 触发、级别、金额统计与闭合校验").font = TITLE_FONT
ws.merge_cells("A1:F1")
for j, h in enumerate(["指标", "数量", "占比", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
summary_rows = []
for label, key in [("标准触发", "标准触发"), ("附条件触发", "附条件触发")]:
    summary_rows.append((label, f'=COUNTIF({merchant_range("O")},"{key}")', TR_CNT[key], "主动退出触发核验"))
for label in ["L1快速协商", "L2标准协商", "L3审慎协商"]:
    summary_rows.append((label, f'=COUNTIF({merchant_range("P")},"{label}")', LEVEL_CNT[label], "协商级别判定"))
summary_positions = [4, 5, 7, 8, 9]
for row, (label, formula, count, note) in zip(summary_positions, summary_rows):
    put(ws, row, 1, label)
    put(ws, row, 2, (formula, count), fmt=INT_FMT)
    put(ws, row, 3, (f"=B{row}/15", count / 15), fmt=PCT6_FMT)
    put(ws, row, 4, note)
coeff_positions = {"1.00": 11, "0.95": 12, "0.88": 13, "0.80": 14}
for coeff, row in coeff_positions.items():
    put(ws, row, 1, f"年限系数{coeff}")
    put(ws, row, 2, (f'=COUNTIF({merchant_range("N")},{coeff})', COEFF_CNT[coeff]), fmt=INT_FMT)
    put(ws, row, 3, (f"=B{row}/15", COEFF_CNT[coeff] / 15), fmt=PCT6_FMT)
    put(ws, row, 4, "经营月数分档")
level_rates = [LEVEL_CNT["L1快速协商"] / 15, LEVEL_CNT["L2标准协商"] / 15, LEVEL_CNT["L3审慎协商"] / 15]
level_mean = sum(level_rates) / 3
level_stdev = (sum((v - level_mean) ** 2 for v in level_rates) / 2) ** 0.5
put(ws, 16, 1, "级别占比样本标准差", bold=True)
put(ws, 16, 2, ("=_xlfn.STDEV.S(C7:C9)", level_stdev), fmt=PCT6_FMT)
money_rows = [
    (19, "保证金本金合计", "G", DEPOSIT_TOTAL),
    (20, "加权结算正向总额", None, LEDGER_POSITIVE_TOTAL),
    (21, "加权结算冲回总额", None, LEDGER_NEGATIVE_TOTAL),
    (22, "结算净额合计", "Q", NET_TOTAL),
    (23, "正向净待结合计", "W", POSITIVE_NET_TOTAL),
    (24, "保证金抵扣合计", "R", OFFSET_TOTAL),
    (25, "商家补缴合计", "S", REPAY_TOTAL),
    (26, "抵扣后可退合计", "T", REFUNDABLE_TOTAL),
    (27, "即时退还合计", "U", IMMEDIATE_TOTAL),
    (28, "延后释放合计", "V", DEFERRED_TOTAL),
    (29, "本期应拨现金合计", "X", CASH_TOTAL),
    (30, "罚没金额合计", "Y", FORFEIT_TOTAL),
]
put(ws, 18, 1, "金额指标", bold=True, fill=HDR_FILL)
put(ws, 18, 2, "金额", bold=True, fill=HDR_FILL)
put(ws, 18, 3, "说明", bold=True, fill=HDR_FILL)
for row, label, col, val in money_rows:
    put(ws, row, 1, label)
    if label == "加权结算正向总额":
        formula = f'=SUMIF({ledger_range("F")},">0")'
    elif label == "加权结算冲回总额":
        formula = f'=-SUMIF({ledger_range("F")},"<0")'
    else:
        formula = f"=SUM({merchant_range(col)})"
    put(ws, row, 2, (formula, float(val)), fmt=NUM2_FMT)
    put(ws, row, 3, "Decimal+ROUND_HALF_UP；金额保留2位")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1):
    put(ws, 33, j, h, bold=True, fill=HDR_FILL)
checks = [
    ("商家数", f"=COUNTA({merchant_range('A')})", len(MERCHANTS), "=15", len(MERCHANTS), "15家全覆盖"),
    ("结算流水数", f"=COUNTA({ledger_range('A')})", len(LEDGER), "=51", len(LEDGER), "51条逐笔加权"),
    ("触发合计", f"=COUNTIF({merchant_range('O')},\"标准触发\")+COUNTIF({merchant_range('O')},\"附条件触发\")", len(MERCHANTS), "=15", len(MERCHANTS), "标准+附条件"),
    ("级别合计", f"=COUNTIF({merchant_range('P')},\"L1快速协商\")+COUNTIF({merchant_range('P')},\"L2标准协商\")+COUNTIF({merchant_range('P')},\"L3审慎协商\")", len(MERCHANTS), "=15", len(MERCHANTS), "L1+L2+L3"),
    ("系数组合计", "=SUM(B11:B14)", len(MERCHANTS), "=15", len(MERCHANTS), "四个年限系数分档"),
    ("L1且标准触发", f"=COUNTIFS({merchant_range('P')},\"L1快速协商\",{merchant_range('O')},\"标准触发\")", 4, "=4", 4, "快速协商判例"),
    ("L3且附条件触发", f"=COUNTIFS({merchant_range('P')},\"L3审慎协商\",{merchant_range('O')},\"附条件触发\")", 3, "=3", 3, "审慎协商判例"),
    ("节点行数", f"=COUNTA({node_range('A')})", NODE_TOTAL, f"=SUM({merchant_range('Z')})", NODE_TOTAL, "逐商家节点展开闭合"),
    ("归档材料数", f"=SUM({merchant_range('AA')})", ARCHIVE_TOTAL, f"={ARCHIVE_TOTAL}", ARCHIVE_TOTAL, "L1/L2/L3归档清单"),
    ("结算净额桥", f"=SUM({merchant_range('Q')})", float(NET_TOTAL), f"=SUM({ledger_range('F')})", float(LEDGER_NET_TOTAL), "商家归集=流水逐笔"),
    ("保证金所有权", f"=SUM({merchant_range('G')})", float(DEPOSIT_TOTAL), f"=SUM({merchant_range('R')})+SUM({merchant_range('T')})", float(OFFSET_TOTAL + REFUNDABLE_TOTAL), "本金=抵扣+可退"),
    ("保证金拆分", f"=SUM({merchant_range('T')})", float(REFUNDABLE_TOTAL), f"=SUM({merchant_range('U')})+SUM({merchant_range('V')})", float(IMMEDIATE_TOTAL + DEFERRED_TOTAL), "可退=即时+延后"),
    ("现金拨付", f"=SUM({merchant_range('X')})", float(CASH_TOTAL), f"=SUM({merchant_range('W')})+SUM({merchant_range('U')})", float(POSITIVE_NET_TOTAL + IMMEDIATE_TOTAL), "现金=正向净待结+即时退还"),
    ("保证金抵扣跨表", f"=SUM({merchant_range('R')})", float(OFFSET_TOTAL), "=SUM('保证金处置明细'!E4:E18)", float(OFFSET_TOTAL), "明细表与方案表一致"),
    ("罚没为零", f"=SUM({merchant_range('Y')})", float(FORFEIT_TOTAL), "=0", 0, "主动协商清退无罚没"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 34):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2_FMT)
    put(ws, row, 3, (rf, rv), fmt=NUM2_FMT)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=NUM2_FMT)
    put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
    put(ws, row, 6, note)
autowidth(ws, [26, 18, 16, 22, 18, 20, 58])
wrap_all(ws, 1)

ws = wb.create_sheet("风险与行动清单")
headers = ["商家ID", "事项", "清退级别", "商家补缴", "保证金抵扣", "延后释放", "责任方", "完成期限", "动作"]
ws.cell(1, 1, f"{ENTITY} · 协商清退风险与行动队列").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
queue = []
for idx, m in enumerate(MERCHANTS):
    items = []
    if m["trigger"] == "附条件触发":
        items.append("附条件触发补正")
    if m["repayment"] > 0:
        items.append("保证金不足需补缴")
    if m["offset"] > 0:
        items.append("负净额保证金抵扣")
    if m["deferred_release"] > 0:
        items.append("延后释放跟踪")
    if not items:
        continue
    owner = "财务结算" if m["repayment"] > 0 or m["offset"] > 0 else "合规专员" if m["trigger"] == "附条件触发" else "平台治理"
    action = "完成补缴后重启保证金节点" if m["repayment"] > 0 else "先完成抵扣复核再放行退还" if m["offset"] > 0 else "补齐材料并跟踪归档观察期" if m["trigger"] == "附条件触发" else "归档后30天观察并释放余款"
    queue.append((idx, m, "；".join(items), owner, action))
for row, (idx, m, issue, owner, action) in enumerate(queue, 4):
    src = idx + M_FIRST
    put(ws, row, 1, (f"='商家逐户方案'!A{src}", m["mid"]))
    put(ws, row, 2, issue)
    put(ws, row, 3, (f"='商家逐户方案'!P{src}", m["level"]))
    put(ws, row, 4, (f"='商家逐户方案'!S{src}", float(m["repayment"])), fmt=NUM2_FMT)
    put(ws, row, 5, (f"='商家逐户方案'!R{src}", float(m["offset"])), fmt=NUM2_FMT)
    put(ws, row, 6, (f"='商家逐户方案'!V{src}", float(m["deferred_release"])), fmt=NUM2_FMT)
    put(ws, row, 7, owner)
    put(ws, row, 8, (f"='商家逐户方案'!AB{src}", float(to_excel(m["completion_date"]))), fmt=DATE_FMT)
    put(ws, row, 9, action)
summary_row = 5 + len(queue)
put(ws, summary_row, 1, "队列条数", bold=True)
put(ws, summary_row, 2, (f"=COUNTA(A4:A{3 + len(queue)})", len(queue)), fmt=INT_FMT, bold=True)
autowidth(ws, [12, 44, 18, 16, 16, 16, 16, 14, 48])
wrap_all(ws, 1)

ws = wb.create_sheet("口径说明与源数据快照")
ws.cell(1, 1, f"{ENTITY} · 口径说明与源数据快照").font = TITLE_FONT
ws.merge_cells("A1:I1")
notes = [
    ("触发口径", "主动退出申请均成立；资料、授权、订单、售后、投诉触发附条件分流"),
    ("级别口径", "L1/L2/L3分别对应5/7/8节点与21/35/45天最长完成期限"),
    ("结算口径", "逐笔原始净额×结算系数，按商家归集为正负净待结"),
    ("保证金口径", "本金先抵扣负净额；抵扣后可退余额按年限系数拆分为即时与延后"),
    ("无罚没", "延后释放不是罚没；罚没金额闭合为0"),
    ("舍入", "金额用Decimal+ROUND_HALF_UP保留2位；百分比用0.000000%"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for j, h in enumerate(["规则", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR_FILL)
for row, (a, b) in enumerate(notes, 4):
    put(ws, row, 1, a)
    put(ws, row, 2, b)
for j, h in enumerate(["结算类型", "系数", "说明"], 1):
    put(ws, 12, j, h, bold=True, fill=HDR_FILL)
for row, (typ, coeff) in enumerate(SETTLEMENT_COEFFS.items(), 13):
    put(ws, row, 1, typ)
    put(ws, row, 2, float(coeff), fmt=NUM4_FMT)
    put(ws, row, 3, COEFF_EXPLAIN[typ])
for j, h in enumerate(["经营年限", "月数口径", "系数", "退还安排"], 1):
    put(ws, 21, j, h, bold=True, fill=HDR_FILL)
for row, vals in enumerate(TENURE_BANDS, 22):
    put(ws, row, 1, vals[0])
    put(ws, row, 2, vals[1])
    put(ws, row, 3, float(vals[2]), fmt=NUM4_FMT)
    put(ws, row, 4, vals[3])
for j, h in enumerate(["级别", "节点数", "归档材料数", "最长天数", "结构说明"], 1):
    put(ws, 28, j, h, bold=True, fill=HDR_FILL)
for row, level in enumerate(["L1快速协商", "L2标准协商", "L3审慎协商"], 29):
    put(ws, row, 1, level)
    put(ws, row, 2, LEVEL_NODE_COUNT[level], fmt=INT_FMT)
    put(ws, row, 3, LEVEL_ARCHIVE_COUNT[level], fmt=INT_FMT)
    put(ws, row, 4, LEVEL_MAX_DAYS[level], fmt=INT_FMT)
    put(ws, row, 5, "主动协商简化节点；不适用强制清退90天节点")
for j, h in enumerate(["级别", "节点序号", "节点名称", "责任方", "偏移天数", "前置依赖", "归档输出"], 1):
    put(ws, 34, j, h, bold=True, fill=HDR_FILL)
for row, vals in enumerate(node_rows, 35):
    for col, val in enumerate(vals, 1):
        put(ws, row, col, val, fmt=INT_FMT if col in (2, 5) else None)
for j, h in enumerate(["级别", "序号", "材料名称", "归档载体", "门禁"], 1):
    put(ws, 58, j, h, bold=True, fill=HDR_FILL)
for row, vals in enumerate(archive_rows, 59):
    for col, val in enumerate(vals, 1):
        put(ws, row, col, val, fmt=INT_FMT if col == 2 else None)
autowidth(ws, [24, 16, 30, 20, 14, 20, 34, 20, 20])
wrap_all(ws, 1)

# 公式语义验证、缓存注入、回读验证
expected_map = dict(FORMULA_CACHE)
formula_count = len(expected_map)
formula_semantics_max_error = validate_formula_semantics(wb, expected_map)
deliverable_name = "主动退出商家协商清退方案与结算测算报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
assert len(expected_cache) == formula_count
wf = openpyxl.load_workbook(deliverable_path, data_only=False)
wv = openpyxl.load_workbook(deliverable_path, data_only=True)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
readback_errors = []
for (sheet, coord), expected in expected_cache.items():
    got = wv[sheet][coord].value
    if isinstance(got, (date, datetime)):
        got = float(to_excel(got))
    if isinstance(expected, str):
        ok = got == expected
    else:
        ok = got is not None and abs(float(got) - float(expected)) < 1e-8
    if not ok:
        readback_errors.append((sheet, coord, expected, got))
assert not readback_errors, readback_errors[:8]
# 用回读值独立重算关键结论，不从生成对象直接信任。
ms = wv["商家逐户方案"]
for idx, m in enumerate(MERCHANTS):
    row = idx + M_FIRST
    coeff = 1 if ms.cell(row, 3).value >= 36 else 0.95 if ms.cell(row, 3).value >= 24 else 0.88 if ms.cell(row, 3).value >= 12 else 0.8
    assert abs(ms.cell(row, 14).value - coeff) < 1e-9
    conditional = ms.cell(row, 8).value == "否" or ms.cell(row, 9).value == "否" or ms.cell(row, 10).value > 20 or ms.cell(row, 11).value >= 5 or ms.cell(row, 12).value >= 2
    assert ms.cell(row, 15).value == ("附条件触发" if conditional else "标准触发")
    net = round(sum(r["weighted"] for r in LEDGER if r["mid"] == m["mid"]), 2)
    assert abs(ms.cell(row, 17).value - float(net)) < 1e-8
    refundable = ms.cell(row, 7).value - ms.cell(row, 18).value
    assert abs(refundable - ms.cell(row, 20).value) < 1e-8
    assert abs((ms.cell(row, 21).value + ms.cell(row, 22).value) - ms.cell(row, 20).value) < 1e-8
    assert ms.cell(row, 25).value == 0
assert sum(wv["统计汇总与勾稽"].cell(r, 4).value for r in range(34, 49)) == 0
# XML 公式缓存完整性
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_count = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_count += 1
assert cached_count == formula_count, (cached_count, formula_count)
# 附件不得存在误存公式。
all_attachments = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(all_attachments) == 5
for p in all_attachments:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = [f"{wsx.title}!{cell.coordinate}" for wsx in wb_check.worksheets for row in wsx.iter_rows() for cell in row if cell.data_type == "f"]
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

# ============================================================
# 六、spec、TASK、docs、禁用词扫描与 stats
# ============================================================
TODAY = date.today().isoformat()
trigger_ids = {k: [m["mid"] for m in MERCHANTS if m["trigger"] == k] for k in ["标准触发", "附条件触发"]}
level_ids = {k: [m["mid"] for m in MERCHANTS if m["level"] == k] for k in ["L1快速协商", "L2标准协商", "L3审慎协商"]}
coeff_ids = {k: [m["mid"] for m in MERCHANTS if f"{m['coeff']:.2f}" == k] for k in ["1.00", "0.95", "0.88", "0.80"]}
negative_ids = [m["mid"] for m in MERCHANTS if m["net"] < 0]
repay_ids = [m["mid"] for m in MERCHANTS if m["repayment"] > 0]
deferred_count = sum(1 for m in MERCHANTS if m["deferred_release"] > 0)
skill_desc = "商家清退工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核查、清退级别判定、未结订单识别、待结款项计算、保证金处置、流程节点与清退方案输出的全链路质量门禁。"
roles = "清退专员、风控运营、平台治理经理、商家运营、合规专员"
ability_options = "清退触发条件核验 ||| 清退级别判定 ||| 保证金年限系数计算 ||| 结算系数测算 ||| 净待结与保证金处置 ||| 流程节点编排 ||| 统计汇总 [7/7]"
attach_names = [
    "附件01_协商清退任务书与分级规则.xlsx",
    "附件02_商家申请与保证金台账.xlsx",
    "附件03_结算流水与系数口径.xlsx",
    "附件04_保证金年限系数与处置规则.xlsx",
    "附件05_流程节点资料归档与统计口径.xlsx",
]
steps = [
    "锁定口径：以2026-11-25 09:00为冻结时点，15家商家均按主动退出协商清退处理；排除售假强制清退、罚没和消费者赔付顺位，平台能力选项数量/顺序以领取时为准。",
    "核验触发：逐户检查退出申请、资料齐备、授权完备、未结订单、售后中工单和90日投诉；资料或授权缺口、未结订单>20、售后中工单≥5、投诉≥2判附条件触发，其余判标准触发。",
    "判定级别：达到高残余或材料双缺条件判L3审慎协商；无残余义务且资料授权完备判L1快速协商；其余判L2标准协商，并分别套用5/7/8节点结构。",
    "测算结算：51条流水逐笔按结算类型系数加权，正数为平台应结给商家，负数为商家应冲回；同商家SUMIF归集，金额用Decimal+ROUND_HALF_UP保留2位。",
    "处置保证金：负净额先抵扣保证金，不足部分为商家补缴；抵扣后可退保证金=本金-抵扣，即时退还=抵扣后可退×年限系数，延后释放=抵扣后可退-即时退还，罚没金额恒为0。",
    "编排节点与归档：L1/L2/L3分别最长21/35/45天，节点总数与逐商家节点数闭合；按级别配置6/8/10项归档材料，延后释放部分在归档后进入30天观察期。",
    "统计闭合：触发、级别、年限系数、流水、保证金、现金拨付、节点和归档全部复算；COUNTIFS/SUMIF逐笔核对，百分比用0.000000%格式，勾稽差为0。",
]
golden = f"""《主动退出商家协商清退方案与结算测算报告》目标结论
（{ENTITY} · {BATCH} · 冻结时点2026-11-25 09:00）

一、总体结论
15家主动申请退出商家全部按协商清退生成方案；标准触发{TR_CNT['标准触发']}家、附条件触发{TR_CNT['附条件触发']}家，合计15家。级别分布为L1快速协商{LEVEL_CNT['L1快速协商']}家、L2标准协商{LEVEL_CNT['L2标准协商']}家、L3审慎协商{LEVEL_CNT['L3审慎协商']}家，合计15家。本批次不是售假强制清退，不适用罚没或消费者赔付顺位，罚没金额合计{fmt_money(FORFEIT_TOTAL)}元。

二、触发与级别判例
标准触发为{ '、'.join(trigger_ids['标准触发']) }；附条件触发为{ '、'.join(trigger_ids['附条件触发']) }。L1快速协商为{ '、'.join(level_ids['L1快速协商']) }；L2标准协商为{ '、'.join(level_ids['L2标准协商']) }；L3审慎协商为{ '、'.join(level_ids['L3审慎协商']) }。M-08与M-12因高残余义务进入L3，M-09因资料与授权均不完备进入L3。

三、结算系数与净待结
51条结算流水逐笔加权，加权结算正向总额{fmt_money(LEDGER_POSITIVE_TOTAL)}元、冲回总额{fmt_money(LEDGER_NEGATIVE_TOTAL)}元，代数和后结算净额合计{fmt_money(NET_TOTAL)}元。正向净待结合计{fmt_money(POSITIVE_NET_TOTAL)}元；负净额商家为{ '、'.join(negative_ids) }，负净额合计{fmt_money(-sum(m['net'] for m in MERCHANTS if m['net'] < 0))}元。M-12负净额超过保证金本金，形成商家补缴{fmt_money(REPAY_TOTAL)}元。

四、保证金年限系数退还
保证金本金合计{fmt_money(DEPOSIT_TOTAL)}元；保证金抵扣合计{fmt_money(OFFSET_TOTAL)}元，抵扣后可退合计{fmt_money(REFUNDABLE_TOTAL)}元。年限系数分布为1.00系数{COEFF_CNT['1.00']}家、0.95系数{COEFF_CNT['0.95']}家、0.88系数{COEFF_CNT['0.88']}家、0.80系数{COEFF_CNT['0.80']}家。即时退还合计{fmt_money(IMMEDIATE_TOTAL)}元，延后释放合计{fmt_money(DEFERRED_TOTAL)}元；延后释放不是罚没，归档完成并经过30天观察期且无新增合法索赔后释放。

五、节点与归档
节点总数{NODE_TOTAL}个，其中L1每商家5节点、L2每商家7节点、L3每商家8节点；最长完成期限分别为21/35/45天，最晚计划完成日为{max(m['completion_date'] for m in MERCHANTS).isoformat()}。归档材料总数{ARCHIVE_TOTAL}项，L1/L2/L3分别按6/8/10项归档。本期应拨现金合计{fmt_money(CASH_TOTAL)}元，构成为正向净待结{fmt_money(POSITIVE_NET_TOTAL)}元+即时退还{fmt_money(IMMEDIATE_TOTAL)}元。所有计数、金额、节点与归档勾稽差均为0。"""
spec = {
    "tid": TID,
    "s2": "商家清退工作流",
    "s3": "生成商家清退方案",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": skill_desc,
    "roles": roles,
    "ability_options": ability_options,
    "ability_pick": [0, 1, 2, 3, 4, 5, 6],
    "qualification": "8年电商平台商家治理、清退结算与保证金处置经验，主导过主动退出、协商退出与强制清退分通道方案设计；熟悉触发条件核验、清退级别判定、结算系数、保证金年限系数、净待结抵扣、节点编排、资料归档和统计勾稽；能够把商家退出方案转化为财务、客服、合规和平台治理可执行的节点清单。",
    "prompt": f"你是{ENTITY}平台清退专员。2026-11-25 09:00为{BATCH}冻结时点，需对15家主动申请退出商家逐户核验触发条件、判定协商级别、测算51条结算流水、安排保证金年限系数退还并编排流程节点，输出《主动退出商家协商清退方案与结算测算报告.xlsx》，供平台治理、财务结算、合规归档、客服和商家运营执行。\n\n现提供：附件01协商清退任务书与分级规则；附件02商家申请与保证金台账（15家，含入驻日期、经营月数、保证金、材料授权、未结订单、售后、投诉）；附件03结算流水与系数口径（51条，含已完成、在途、售后冻结、退款费用冲回及调整）；附件04保证金年限系数与处置规则；附件05流程节点、资料归档与统计口径。\n\n请完成：①核验主动退出触发条件，识别标准触发与附条件触发；②按残余义务和材料状态判定L1快速协商、L2标准协商、L3审慎协商；③按经营月数适用1.00/0.95/0.88/0.80年限系数；④51条流水逐笔乘以结算系数并按商家归集净待结；⑤负净额先抵扣保证金，不足部分列商家补缴，抵扣后可退保证金按年限系数拆分即时退还与延后释放；⑥明确本批次为主动退出协商清退，无罚没、无售假强制清退消费者赔付顺位，延后释放不是罚没；⑦按L1/L2/L3编排5/7/8节点和6/8/10项归档材料，完成计数、金额、节点、归档勾稽。\n\n注意：金额用Decimal+ROUND_HALF_UP保留2位；百分比用0.000000%；COUNTIFS/SUMIF必须逐笔复算；不得以汇总表代替流水；平台能力选项数量/顺序以领取时为准。",
    "attach_list": "；".join(attach_names) + "（5份）",
    "long_attach1": "本题需要5份附件，因为主动退出协商清退不是单表退款计算。附件01固定主动退出、附条件触发、三级协商和无罚没边界；附件02提供15家商家的经营月数、保证金本金、材料授权与残余义务；附件03提供51条结算流水和类型系数，支撑净待结逐笔复算；附件04提供年限系数、抵扣、补缴、即时退还与延后释放公式；附件05提供5/7/8节点模板、6/8/10项归档清单和统计勾稽口径。缺任一附件，触发判例、级别、净待结、保证金退还或节点归档均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "主动退出商家协商清退方案与结算测算报告.xlsx（deliverables/，8个工作表：方案总览/结算流水测算/商家逐户方案/保证金处置明细/级别节点编排/统计汇总与勾稽/风险与行动清单/口径说明与源数据快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含8张工作表：总览固定冻结时点、批次和核心金额；流水表逐笔计算51条原始净额×结算系数；逐户方案完成触发、级别、保证金和节点字段；保证金明细桥接本金、抵扣、补缴、即时与延后；节点编排展开100个节点；统计表用COUNTIF/COUNTIFS/SUMIF闭合计数和金额；行动清单列出补正、抵扣、补缴和延后释放责任；口径快照保存系数、年限、节点和归档依据。该底稿是财务付款、权限关闭和归档验收的执行依据，压缩会丢失协商清退证据链。",
    "rubrics": [
        ["主动退出触发条件核验正确", f"15家均须先确认主动退出申请；标准触发{TR_CNT['标准触发']}家、附条件触发{TR_CNT['附条件触发']}家；附条件判例为{'、'.join(trigger_ids['附条件触发'])}", "触发核验决定能否进入协商执行以及是否需要补正前置", "附件01 TR-01~03、附件02材料状态、交付物商家逐户方案", f"标准/附条件数量{TR_CNT['标准触发']}/{TR_CNT['附条件触发']}且合计15，容差±0家", "允许按单字段列证据后汇总，但必须指出触发缺口", "把15家全部直接放行、忽略授权不完备或高残余义务——触发核验错误"],
        ["清退级别判定正确", f"L1快速协商{LEVEL_CNT['L1快速协商']}家、L2标准协商{LEVEL_CNT['L2标准协商']}家、L3审慎协商{LEVEL_CNT['L3审慎协商']}家；L3为{'、'.join(level_ids['L3审慎协商'])}", "级别决定节点深度、财务复核和归档要求", "附件01 LV-01~03、附件02残余义务、交付物商家逐户方案", f"三级数量{LEVEL_CNT['L1快速协商']}/{LEVEL_CNT['L2标准协商']}/{LEVEL_CNT['L3审慎协商']}，合计15，容差±0家", "允许先列触发再列级别，但L3优先级不得降低", "把M-08/M-12高残余义务或M-09材料双缺判为快速/标准通道——级别错误"],
        ["保证金年限系数适用正确", f"经营月数≥36为1.00、24~35为0.95、12~23为0.88、0~11为0.80；分布为{COEFF_CNT['1.00']}/{COEFF_CNT['0.95']}/{COEFF_CNT['0.88']}/{COEFF_CNT['0.80']}家", "年限系数决定即时退还与延后释放的时间结构", "附件02经营月数、附件04年限系数表、交付物商家逐户方案", f"1.00/0.95/0.88/0.80四组为{COEFF_CNT['1.00']}/{COEFF_CNT['0.95']}/{COEFF_CNT['0.88']}/{COEFF_CNT['0.80']}家，合计15", "允许使用完整月数表，但必须按冻结日口径且不得按自然年粗算", "按入驻年份取整、混淆月数档位或把系数当作罚没比例——系数错误"],
        ["结算系数与净待结逐笔测算正确", f"51条流水逐笔按类型系数加权；加权正向总额{fmt_money(LEDGER_POSITIVE_TOTAL)}元、冲回总额{fmt_money(LEDGER_NEGATIVE_TOTAL)}元、净额合计{fmt_money(NET_TOTAL)}元", "在途、售后冻结、已完成与冲回的释放程度不同，必须逐笔加权", "附件03结算流水与系数、交付物结算流水测算", f"流水51条；正向{fmt_money(LEDGER_POSITIVE_TOTAL)}、冲回{fmt_money(LEDGER_NEGATIVE_TOTAL)}、净额{fmt_money(NET_TOTAL)}，金额容差±0.01元", "允许先按类型小计再归集商家，但每笔系数和符号必须可追溯", "把在途或售后冻结按100%计入、忽略负号或只抄汇总——结算错误"],
        ["净待结与保证金处置勾稽正确", f"保证金本金{fmt_money(DEPOSIT_TOTAL)}元、抵扣{fmt_money(OFFSET_TOTAL)}元、商家补缴{fmt_money(REPAY_TOTAL)}元、抵扣后可退{fmt_money(REFUNDABLE_TOTAL)}元；本金=抵扣+可退", "抵扣是债务清偿，保证金不足才形成商家补缴", "附件04处置规则、交付物保证金处置明细、统计汇总与勾稽", f"抵扣{fmt_money(OFFSET_TOTAL)}、补缴{fmt_money(REPAY_TOTAL)}、可退{fmt_money(REFUNDABLE_TOTAL)}，闭合差0.00", "允许分表表达，但负净额、抵扣、补缴和可退必须桥接", "把负净额直接当罚没、漏算M-12补缴或本金桥接差非0——处置错误"],
        ["即时退还与延后释放计算正确", f"即时退还=ROUND(抵扣后可退×年限系数,2)，延后释放=可退-即时；即时{fmt_money(IMMEDIATE_TOTAL)}元、延后{fmt_money(DEFERRED_TOTAL)}元", "延后释放吸收系数与舍入差，保证所有权闭合", "附件04公式、交付物保证金处置明细", f"即时{fmt_money(IMMEDIATE_TOTAL)}、延后{fmt_money(DEFERRED_TOTAL)}、两者合计{fmt_money(REFUNDABLE_TOTAL)}，容差±0.01元", "允许逐户四舍五入后汇总，但必须用ROUND_HALF_UP并逐户闭合", "用银行家舍入、先汇总再乘系数或把延后部分记罚没——退还错误"],
        ["无罚没口径与姊妹场景区隔正确", f"本批次罚没金额为{fmt_money(FORFEIT_TOTAL)}元；不得套用售假强制清退的罚没方向、消费者赔付顺位或90天强制节点", "主动退出协商清退与强制清退的法律和财务口径不同", "附件01无罚没口径、附件04边界判例、交付物方案总览", "罚没合计0.00；所有保证金只能抵扣、即时退还或延后释放", "允许说明延后释放的观察期，但不得称其为扣除或没收", "出现罚没、违约没收、消费者赔付优先顺位或90天强制清退节点——场景区隔错误"],
        ["流程节点编排正确", f"L1/L2/L3分别5/7/8节点，最长21/35/45天；节点总数{NODE_TOTAL}个，最晚完成日{max(m['completion_date'] for m in MERCHANTS).isoformat()}", "协商清退节点比强制清退更简，但仍须保留依赖顺序", "附件05节点模板、交付物级别节点编排", f"节点{NODE_TOTAL}个；4×5+8×7+3×8={NODE_TOTAL}；最长天数21/35/45", "允许调整责任方表述，但节点顺序、数量和日期不得变", "所有商家套用同一节点、遗漏在途清零/售后复核或使用90天节点——编排错误"],
        ["统计汇总、归档与闭合校验正确", f"归档材料总数{ARCHIVE_TOTAL}项；触发、级别、系数、流水、保证金、现金、节点、归档全部闭合，占比用0.000000%", "统计闭合保证方案可被财务、合规和平台治理共同验收", "附件05统计口径、交付物统计汇总与勾稽、归档清单", f"归档{ARCHIVE_TOTAL}项；本期应拨现金{fmt_money(CASH_TOTAL)}元=正向净待结{fmt_money(POSITIVE_NET_TOTAL)}元+即时退还{fmt_money(IMMEDIATE_TOTAL)}元；勾稽差0.00", "允许增加校验项，但不得改变COUNTIFS/SUMIF逐笔复算口径", "只核对总数、不复算COUNTIFS/SUMIF、百分比不到6位或勾稽差非0——统计错误"],
        ["协商执行建议与风险治理洞察（加分项）", f"至少提出1条数据驱动建议，如M-12先补缴{fmt_money(REPAY_TOTAL)}元后重启节点、M-08完成负净额抵扣复核、{deferred_count}家建立延后释放台账、L3三家优先清零售后投诉", "加分项考察把计算结果转化为协商执行和风险控制动作的能力", "交付物方案总览、保证金处置明细、风险与行动清单", "建议必须引用具体商家、金额、节点或归档数量", "允许其他等价洞察，如把附条件触发商家列入材料补正看板", "只复述总数、无数据支撑或建议罚没保证金——不构成加分"],
    ],
    "online": False,
    "difficulty": "high",
    "position": "平台清退专员",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_table = ability_options.replace("|", "\\|")
task_md = f"""---
title: 生成商家清退方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 生成商家清退方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 生成商家清退方案 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_table} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {BATCH}。冻结时点为2026-11-25 09:00，对象是15家主动申请退出商家、51条结算流水和15份保证金台账。任务链路为主动退出触发核验→协商级别判定→结算系数逐笔测算→净待结与保证金抵扣→年限系数拆分即时/延后退还→5/7/8节点编排→资料归档。该批次无罚没、无消费者赔付顺位。

## 与姊妹题区隔

- 本题是商家主动退出协商清退，方向是保证金退还和资料归档。
- 姊妹题7709037506008534820是售假强制清退，方向是罚没、消费者赔付顺位和更重的强制节点。
- 本题节点最长45天，L1/L2/L3为5/7/8节点；不得套用强制清退90天节点。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4,5,6]`。能力串已逐字含后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 商家：15家；结算流水：51条；触发：标准{TR_CNT['标准触发']}、附条件{TR_CNT['附条件触发']}。
- 级别：L1 {LEVEL_CNT['L1快速协商']}、L2 {LEVEL_CNT['L2标准协商']}、L3 {LEVEL_CNT['L3审慎协商']}；节点总数{NODE_TOTAL}，归档材料{ARCHIVE_TOTAL}项。
- 年限系数分布：1.00/0.95/0.88/0.80 = {COEFF_CNT['1.00']}/{COEFF_CNT['0.95']}/{COEFF_CNT['0.88']}/{COEFF_CNT['0.80']}家。
- 结算：加权正向{fmt_money(LEDGER_POSITIVE_TOTAL)}元、冲回{fmt_money(LEDGER_NEGATIVE_TOTAL)}元、净额{fmt_money(NET_TOTAL)}元。
- 保证金：本金{fmt_money(DEPOSIT_TOTAL)}元、抵扣{fmt_money(OFFSET_TOTAL)}元、补缴{fmt_money(REPAY_TOTAL)}元、即时退还{fmt_money(IMMEDIATE_TOTAL)}元、延后释放{fmt_money(DEFERRED_TOTAL)}元、罚没{fmt_money(FORFEIT_TOTAL)}元。
- 本期应拨现金：{fmt_money(CASH_TOTAL)}元；勾稽差全部0.00。
- 交付物：8个工作表，公式{formula_count}个，OOXML缓存{cached_count}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：{'、'.join(attach_names)}
- `deliverables/`（1）：主动退出商家协商清退方案与结算测算报告.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f"""---
title: 生成商家清退方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 生成商家清退方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 生成商家清退方案 |
| 场景 | 商家主动退出协商清退：保证金年限系数退还、资料归档、无罚没、协商节点结构 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：清退触发条件核验、清退级别判定、保证金年限系数计算、结算系数测算、净待结与保证金处置、流程节点编排、统计汇总。
- ability_pick=[0,1,2,3,4,5,6]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-25 09:00；批次：{BATCH}。
- 对象：15家主动退出商家、51条结算流水、15份保证金台账。
- 触发：标准触发{TR_CNT['标准触发']}家、附条件触发{TR_CNT['附条件触发']}家。
- 级别：L1快速协商{LEVEL_CNT['L1快速协商']}家、L2标准协商{LEVEL_CNT['L2标准协商']}家、L3审慎协商{LEVEL_CNT['L3审慎协商']}家。
- 结算：金额按Decimal+ROUND_HALF_UP保留2位；百分比按0.000000%展示。
- 保证金：本金先抵扣负净额；抵扣后可退余额按年限系数拆分为即时退还与延后释放；延后释放不是罚没。

## 与姊妹题 7709037506008534820 的区隔

| 维度 | 本题：主动退出协商清退 | 姊妹题：售假强制清退 |
|---|---|---|
| 清退性质 | 商家主动申请，协商退出 | 售假违规触发，平台强制 |
| 保证金方向 | 结算抵扣后按年限系数退还，延后部分到期释放 | 罚没方向，保证金作为处罚与赔付来源 |
| 消费者赔付 | 无消费者赔付顺位 | 消费者赔付优先顺位 |
| 节点结构 | L1/L2/L3为5/7/8节点，最长45天 | 强制清退节点更重，含90天处置结构 |
| 罚没口径 | 罚没金额恒为0 | 罚没金额是核心计算对象 |
| 归档重点 | 主动退出申请、协商纪要、结算确认、退还审批、权限关闭 | 售假证据、处罚审批、赔付执行、强制关闭证据 |

## 关键数字（stats.json实算）

- 触发：标准{TR_CNT['标准触发']}、附条件{TR_CNT['附条件触发']}；闭合差0。
- 级别：L1 {LEVEL_CNT['L1快速协商']}、L2 {LEVEL_CNT['L2标准协商']}、L3 {LEVEL_CNT['L3审慎协商']}；闭合差0。
- 年限系数：1.00/0.95/0.88/0.80 = {COEFF_CNT['1.00']}/{COEFF_CNT['0.95']}/{COEFF_CNT['0.88']}/{COEFF_CNT['0.80']}家；闭合差0。
- 结算流水：51条；加权正向{fmt_money(LEDGER_POSITIVE_TOTAL)}元、冲回{fmt_money(LEDGER_NEGATIVE_TOTAL)}元、净额{fmt_money(NET_TOTAL)}元。
- 负净额商家：{'、'.join(negative_ids)}；商家补缴合计{fmt_money(REPAY_TOTAL)}元。
- 保证金：本金{fmt_money(DEPOSIT_TOTAL)}元、抵扣{fmt_money(OFFSET_TOTAL)}元、抵扣后可退{fmt_money(REFUNDABLE_TOTAL)}元、即时退还{fmt_money(IMMEDIATE_TOTAL)}元、延后释放{fmt_money(DEFERRED_TOTAL)}元、罚没{fmt_money(FORFEIT_TOTAL)}元。
- 节点：总数{NODE_TOTAL}个；归档材料{ARCHIVE_TOTAL}项；最晚计划完成日{max(m['completion_date'] for m in MERCHANTS).isoformat()}。
- 现金：本期应拨现金{fmt_money(CASH_TOTAL)}元=正向净待结{fmt_money(POSITIVE_NET_TOTAL)}元+即时退还{fmt_money(IMMEDIATE_TOTAL)}元。
- 公式：{formula_count}个；OOXML缓存：{cached_count}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：{'、'.join(attach_names)}
- deliverables/：主动退出商家协商清退方案与结算测算报告.xlsx（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# 禁用词扫描：扫描器字面量变形，避免源码自身误命中。
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
def scan_text(text, label):
    hits = []
    lower = text.lower()
    for word in BANNED:
        if word.lower() in lower:
            hits.append((label, word))
    return hits

def scan_file(path):
    if path.endswith(".xlsx"):
        chunks = []
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.endswith((".xml", ".rels")):
                    chunks.append(zf.read(name).decode("utf-8", "ignore"))
        return scan_text("\n".join(chunks), os.path.basename(path))
    return scan_text(open(path, encoding="utf-8", errors="ignore").read(), os.path.basename(path))
scan_paths = []
for base, dirs, files in os.walk(PKG):
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in files:
        scan_paths.append(os.path.join(base, fn))
scan_paths.append(doc_path)
brand_hits = []
for p in dict.fromkeys(scan_paths):
    brand_hits.extend(scan_file(p))
assert not brand_hits, brand_hits[:8]

# 计数闭合差全部由实算对象重新汇总。
closure_diffs = {
    "trigger_count": sum(TR_CNT.values()) - len(MERCHANTS),
    "level_count": sum(LEVEL_CNT.values()) - len(MERCHANTS),
    "coeff_count": sum(COEFF_CNT.values()) - len(MERCHANTS),
    "ledger_net": LEDGER_NET_TOTAL - NET_TOTAL,
    "deposit_owner": DEPOSIT_TOTAL - OFFSET_TOTAL - REFUNDABLE_TOTAL,
    "refund_split": REFUNDABLE_TOTAL - IMMEDIATE_TOTAL - DEFERRED_TOTAL,
    "cash_bridge": CASH_TOTAL - POSITIVE_NET_TOTAL - IMMEDIATE_TOTAL,
    "node_count": NODE_TOTAL - sum(LEVEL_NODE_COUNT[m["level"]] for m in MERCHANTS),
    "archive_count": ARCHIVE_TOTAL - sum(LEVEL_ARCHIVE_COUNT[m["level"]] for m in MERCHANTS),
    "forfeit_zero": FORFEIT_TOTAL,
}
assert all(v == 0 for v in closure_diffs.values()), closure_diffs
stats = {
    "tid": TID,
    "generated_date": TODAY,
    "freeze_date": FREEZE.isoformat(),
    "batch": BATCH,
    "merchant_total": len(MERCHANTS),
    "ledger_total": len(LEDGER),
    "trigger_counts": dict(TR_CNT),
    "trigger_ids": trigger_ids,
    "level_counts": dict(LEVEL_CNT),
    "level_ids": level_ids,
    "coefficient_counts": dict(COEFF_CNT),
    "coefficient_ids": coeff_ids,
    "trigger_rates_pct6": {k: pct6_str(v, len(MERCHANTS)) for k, v in TR_CNT.items()},
    "level_rates_pct6": {k: pct6_str(v, len(MERCHANTS)) for k, v in LEVEL_CNT.items()},
    "settlement": {
        "weighted_positive_total": float(LEDGER_POSITIVE_TOTAL),
        "weighted_negative_total": float(LEDGER_NEGATIVE_TOTAL),
        "net_total": float(NET_TOTAL),
        "positive_net_total": float(POSITIVE_NET_TOTAL),
        "negative_net_total": float(-sum(m["net"] for m in MERCHANTS if m["net"] < 0)),
        "negative_merchant_ids": negative_ids,
    },
    "deposit": {
        "principal_total": float(DEPOSIT_TOTAL),
        "offset_total": float(OFFSET_TOTAL),
        "merchant_repayment_total": float(REPAY_TOTAL),
        "repayment_merchant_ids": repay_ids,
        "refundable_after_offset_total": float(REFUNDABLE_TOTAL),
        "immediate_refund_total": float(IMMEDIATE_TOTAL),
        "deferred_release_total": float(DEFERRED_TOTAL),
        "deferred_release_merchant_count": deferred_count,
        "forfeit_total": float(FORFEIT_TOTAL),
    },
    "cash_now_total": float(CASH_TOTAL),
    "nodes": {
        "total": NODE_TOTAL,
        "per_level": LEVEL_NODE_COUNT,
        "max_days": LEVEL_MAX_DAYS,
        "latest_completion_date": max(m["completion_date"] for m in MERCHANTS).isoformat(),
    },
    "archive": {"total_items": ARCHIVE_TOTAL, "per_level": LEVEL_ARCHIVE_COUNT},
    "closure_differences": {k: float(v) for k, v in closure_diffs.items()},
    "formula_count": formula_count,
    "formula_cached_count": cached_count,
    "formula_readback_errors": len(readback_errors),
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6,
    "money_rounding": "Decimal+ROUND_HALF_UP, 2dp",
    "brand_scan_hits": brand_hits,
    "merchants": [
        {
            "mid": m["mid"], "tenure_months": m["tenure_months"], "coefficient": float(m["coeff"]),
            "trigger": m["trigger"], "level": m["level"], "net": float(m["net"]),
            "deposit": float(m["deposit"]), "offset": float(m["offset"]), "repayment": float(m["repayment"]),
            "refundable": float(m["refundable"]), "immediate_refund": float(m["immediate_refund"]),
            "deferred_release": float(m["deferred_release"]), "cash_now": float(m["cash_now"]),
            "node_count": m["node_count"], "archive_count": m["archive_count"],
            "completion_date": m["completion_date"].isoformat(),
        } for m in MERCHANTS
    ],
}
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "formulas": formula_count,
    "cached": cached_count,
    "readback_errors": len(readback_errors),
    "formula_semantics_errors": 0,
    "trigger": dict(TR_CNT),
    "levels": dict(LEVEL_CNT),
    "deposit_total": float(DEPOSIT_TOTAL),
    "immediate_refund_total": float(IMMEDIATE_TOTAL),
    "deferred_release_total": float(DEFERRED_TOTAL),
    "forfeit_total": float(FORFEIT_TOTAL),
}, ensure_ascii=False))
