#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487876837183 商家清退前置全量订单扫描与未结订单识别。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037487876837183"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
SCAN_DATE = date(2026, 11, 20)
BATCH_NAME = "2026-H2-EXIT-11"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s):
    return date.fromisoformat(s)
def pct6_text(x):
    return f"{float(x) * 100:.6f}%"

# merchant_id, type, account_days, service_rate, exit_owner, exit_reason
MERCHANT_ROWS = [
    ("M101", "旗舰店", 7, Decimal("0.050"), "清退一组", "主动退出复核"),
    ("M102", "专卖店", 15, Decimal("0.055"), "清退一组", "长期休眠"),
    ("M103", "专营店", 30, Decimal("0.060"), "清退二组", "违规累积"),
    ("M104", "工厂店", 7, Decimal("0.048"), "清退二组", "主动退出复核"),
    ("M105", "集合店", 15, Decimal("0.052"), "清退三组", "违规累积"),
    ("M106", "跨境店", 30, Decimal("0.065"), "清退三组", "长期休眠"),
]
MERCHANTS = {
    r[0]: dict(merchant_id=r[0], merchant_type=r[1], account_days=r[2], service_rate=r[3], owner=r[4], reason=r[5])
    for r in MERCHANT_ROWS
}

# order_id, merchant, created, status, goods, confirmed_refund, deduction, complete_or_expected,
# auto_confirm, aftersale, refund_status, risk_hold, settlement_status, evidence_note
ORDER_ROWS = [
    ("ORD-26001", "M101", dt("2026-10-21"), "已完成", D("326.00"), D("20.00"), D("0.00"), dt("2026-10-28"), dt("2026-10-28"), "已关闭", "退款完成", "否", "已结算", "售后关闭且退款完成"),
    ("ORD-26002", "M101", dt("2026-11-13"), "已发货", D("458.00"), D("0.00"), D("4.50"), dt("2026-11-25"), dt("2026-11-25"), "无", "无", "否", "未结算", "运输在途"),
    ("ORD-26003", "M101", dt("2026-10-31"), "已完成", D("219.90"), D("0.00"), D("0.00"), dt("2026-11-08"), dt("2026-11-08"), "处理中", "未发起", "否", "未结算", "退货退款售后未结案"),
    ("ORD-26004", "M101", dt("2026-11-08"), "已完成", D("389.50"), D("0.00"), D("0.00"), dt("2026-11-15"), dt("2026-11-15"), "无", "无", "否", "未结算", "账期未到边界"),
    ("ORD-26005", "M101", dt("2026-10-25"), "已完成", D("268.00"), D("80.00"), D("0.00"), dt("2026-11-02"), dt("2026-11-02"), "已关闭", "退款中", "否", "未结算", "售后关闭但退款未到账"),
    ("ORD-26006", "M101", dt("2026-10-23"), "已完成", D("199.00"), D("0.00"), D("0.00"), dt("2026-10-30"), dt("2026-10-30"), "已关闭", "无", "否", "已结算", "历史售后已关闭"),
    ("ORD-26007", "M102", dt("2026-10-17"), "已完成", D("529.00"), D("0.00"), D("0.00"), dt("2026-10-25"), dt("2026-10-25"), "无", "无", "否", "已结算", "风控曾冻结已解除"),
    ("ORD-26008", "M102", dt("2026-10-25"), "已完成", D("689.00"), D("0.00"), D("12.00"), dt("2026-11-01"), dt("2026-11-01"), "无", "无", "是", "未结算", "异常交易复核冻结"),
    ("ORD-26009", "M102", dt("2026-11-11"), "已发货", D("349.90"), D("0.00"), D("5.00"), dt("2026-11-26"), dt("2026-11-26"), "无", "无", "否", "未结算", "运输在途"),
    ("ORD-26010", "M102", dt("2026-10-27"), "已完成", D("459.00"), D("0.00"), D("0.00"), dt("2026-11-03"), dt("2026-11-03"), "处理中", "未发起", "否", "未结算", "退货退款售后未结案"),
    ("ORD-26011", "M102", dt("2026-11-03"), "已完成", D("279.50"), D("0.00"), D("0.00"), dt("2026-11-10"), dt("2026-11-10"), "无", "无", "否", "未结算", "账期未到"),
    ("ORD-26012", "M102", dt("2026-10-30"), "已取消", D("0.00"), D("0.00"), D("0.00"), dt("2026-11-01"), dt("2026-11-01"), "无", "无", "否", "无义务", "取消未支付"),
    ("ORD-26013", "M103", dt("2026-10-01"), "已完成", D("738.00"), D("0.00"), D("0.00"), dt("2026-10-10"), dt("2026-10-10"), "无", "无", "否", "已结算", "T+30已结算"),
    ("ORD-26014", "M103", dt("2026-10-05"), "已完成", D("615.00"), D("0.00"), D("10.00"), dt("2026-10-15"), dt("2026-10-15"), "无", "无", "否", "未结算", "账期已到未结"),
    ("ORD-26015", "M103", dt("2026-11-14"), "待发货", D("299.00"), D("0.00"), D("4.00"), dt("2026-11-28"), dt("2026-11-28"), "无", "无", "否", "未结算", "待发货"),
    ("ORD-26016", "M103", dt("2026-10-11"), "已完成", D("428.50"), D("0.00"), D("0.00"), dt("2026-10-20"), dt("2026-10-20"), "处理中", "未发起", "否", "未结算", "售后优先于账期逾期"),
    ("ORD-26017", "M103", dt("2026-10-18"), "已完成", D("538.00"), D("0.00"), D("0.00"), dt("2026-10-25"), dt("2026-10-25"), "无", "无", "否", "未结算", "T+30账期未到"),
    ("ORD-26018", "M104", dt("2026-10-25"), "已完成", D("248.00"), D("0.00"), D("0.00"), dt("2026-11-01"), dt("2026-11-01"), "无", "无", "否", "已结算", "T+7已结算"),
    ("ORD-26019", "M104", dt("2026-10-22"), "已完成", D("398.00"), D("0.00"), D("6.00"), dt("2026-10-30"), dt("2026-10-30"), "无", "无", "否", "未结算", "账期已到未结"),
    ("ORD-26020", "M104", dt("2026-10-20"), "已完成", D("468.00"), D("120.00"), D("0.00"), dt("2026-10-28"), dt("2026-10-28"), "已关闭", "退款中", "否", "未结算", "退款通道未闭环"),
    ("ORD-26021", "M104", dt("2026-11-09"), "已完成", D("318.00"), D("0.00"), D("0.00"), dt("2026-11-16"), dt("2026-11-16"), "无", "无", "否", "未结算", "账期未到"),
    ("ORD-26022", "M104", dt("2026-11-10"), "已签收", D("218.00"), D("0.00"), D("3.50"), dt("2026-11-23"), dt("2026-11-23"), "无", "无", "否", "未结算", "签收但自动确认未到"),
    ("ORD-26023", "M105", dt("2026-10-12"), "已完成", D("518.00"), D("0.00"), D("0.00"), dt("2026-10-20"), dt("2026-10-20"), "无", "无", "否", "已结算", "T+15已结算"),
    ("ORD-26024", "M105", dt("2026-10-20"), "已完成", D("668.00"), D("0.00"), D("15.00"), dt("2026-10-28"), dt("2026-10-28"), "无", "无", "是", "未结算", "资质复核冻结"),
    ("ORD-26025", "M105", dt("2026-10-29"), "已完成", D("358.00"), D("0.00"), D("0.00"), dt("2026-11-06"), dt("2026-11-06"), "处理中", "未发起", "否", "未结算", "换货售后处理中"),
    ("ORD-26026", "M105", dt("2026-10-08"), "已完成", D("448.00"), D("0.00"), D("8.00"), dt("2026-10-18"), dt("2026-10-18"), "无", "无", "否", "未结算", "账期已到未结"),
    ("ORD-26027", "M105", dt("2026-11-04"), "已完成", D("598.00"), D("0.00"), D("0.00"), dt("2026-11-12"), dt("2026-11-12"), "无", "无", "否", "未结算", "账期未到"),
    ("ORD-26028", "M106", dt("2026-09-26"), "已完成", D("828.00"), D("0.00"), D("0.00"), dt("2026-10-05"), dt("2026-10-05"), "无", "无", "否", "已结算", "T+30已结算"),
    ("ORD-26029", "M106", dt("2026-09-29"), "已完成", D("758.00"), D("0.00"), D("0.00"), dt("2026-10-08"), dt("2026-10-08"), "无", "无", "否", "已结算", "T+30已结算"),
    ("ORD-26030", "M106", dt("2026-11-16"), "已发货", D("368.00"), D("0.00"), D("5.50"), dt("2026-12-02"), dt("2026-12-02"), "无", "无", "否", "未结算", "跨境运输在途"),
    ("ORD-26031", "M106", dt("2026-10-03"), "已完成", D("658.00"), D("0.00"), D("0.00"), dt("2026-10-12"), dt("2026-10-12"), "无", "无", "否", "已结算", "T+30已结算"),
    ("ORD-26032", "M106", dt("2026-10-06"), "已完成", D("558.00"), D("0.00"), D("0.00"), dt("2026-10-15"), dt("2026-10-15"), "无", "无", "否", "已结算", "T+30已结算"),
]

CLASS_ORDER = ["在途未完结", "售后处理中", "账期未到", "账期已到未结", "退款未闭环", "风控冻结", "已结清", "已取消无结算义务"]
BLOCKING_CLASSES = CLASS_ORDER[:6]
ACTIONS = {
    "在途未完结": "履约跟踪；自动确认后进入账期",
    "售后处理中": "售后结案后重算净额并排期结算",
    "账期未到": "到期批次自动结算；到期前持续监控",
    "账期已到未结": "立即补打结算批次并复核失败原因",
    "退款未闭环": "退款通道闭环后重算净额再结算",
    "风控冻结": "风控解除后复核订单与结算资格",
    "已结清": "不阻断清零；归档结算凭证",
    "已取消无结算义务": "不阻断清零；归档取消证据",
}

# aftersale_id, order, type, status, opened, closed, claim_amount, resolution
AFTERSALE_ROWS = [
    ("AS-26001", "ORD-26003", "退货退款", "处理中", dt("2026-11-12"), None, D("119.90"), "待商家举证"),
    ("AS-26002", "ORD-26010", "退货退款", "处理中", dt("2026-11-15"), None, D("159.00"), "平台介入中"),
    ("AS-26003", "ORD-26016", "仅退款", "处理中", dt("2026-11-10"), None, D("128.50"), "待消费者退回凭证"),
    ("AS-26004", "ORD-26025", "换货", "处理中", dt("2026-11-18"), None, D("0.00"), "换货商品在途"),
    ("AS-26005", "ORD-26005", "退货退款", "已关闭", dt("2026-11-04"), dt("2026-11-08"), D("80.00"), "退款责任已确认"),
    ("AS-26006", "ORD-26020", "退货退款", "已关闭", dt("2026-10-30"), dt("2026-11-03"), D("120.00"), "退款责任已确认"),
    ("AS-26007", "ORD-26001", "退货退款", "已关闭", dt("2026-10-25"), dt("2026-10-27"), D("20.00"), "退款已完成"),
    ("AS-26008", "ORD-26006", "换货", "已关闭", dt("2026-10-25"), dt("2026-10-28"), D("0.00"), "换货完成"),
]
# refund_id, order, amount, status, initiated, completed, channel
REFUND_ROWS = [
    ("RF-26001", "ORD-26005", D("80.00"), "退款中", dt("2026-11-09"), None, "原路退回"),
    ("RF-26002", "ORD-26020", D("120.00"), "退款中", dt("2026-11-05"), None, "原路退回"),
    ("RF-26003", "ORD-26001", D("20.00"), "退款完成", dt("2026-10-28"), dt("2026-10-29"), "原路退回"),
]
# risk_id, order, status, type, frozen, released, note
RISK_ROWS = [
    ("RH-26001", "ORD-26008", "冻结中", "异常交易复核", dt("2026-11-14"), None, "待风控二审"),
    ("RH-26002", "ORD-26024", "冻结中", "资质复核", dt("2026-11-11"), None, "待补充主体材料"),
    ("RH-26003", "ORD-26007", "已解除", "交易抽检", dt("2026-11-01"), dt("2026-11-05"), "解除后正常结算"),
]

# ---------- enrichment and assertions ----------
ORDERS = []
for row in ORDER_ROWS:
    (oid, mid, created, status, goods, refund, deduction, complete_expected, auto_confirm,
     aftersale, refund_status, risk, settlement_status, note) = row
    m = MERCHANTS[mid]
    fee = money(goods * m["service_rate"])
    net = money(goods - refund - fee - deduction)
    due = complete_expected + timedelta(days=m["account_days"])
    if status == "已取消" and goods == 0:
        cls = "已取消无结算义务"
    elif risk == "是":
        cls = "风控冻结"
    elif aftersale == "处理中":
        cls = "售后处理中"
    elif refund_status == "退款中":
        cls = "退款未闭环"
    elif status in ("待发货", "已发货") or (status == "已签收" and auto_confirm > SCAN_DATE):
        cls = "在途未完结"
    elif settlement_status == "已结算":
        cls = "已结清"
    elif due > SCAN_DATE:
        cls = "账期未到"
    else:
        cls = "账期已到未结"
    blocking = cls in BLOCKING_CLASSES
    paid = net if settlement_status == "已结算" else money(0)
    gap = net if blocking else money(0)
    overdue_days = max((SCAN_DATE - due).days, 0) if blocking and due < SCAN_DATE else 0
    remaining_days = (due - SCAN_DATE).days if cls == "账期未到" else ((auto_confirm - SCAN_DATE).days if cls == "在途未完结" else 0)
    batch = f"STL-{oid[-2:]}" if settlement_status == "已结算" else "未生成"
    paid_date = due if settlement_status == "已结算" else None
    ORDERS.append(dict(
        order_id=oid, merchant_id=mid, created=created, status=status, goods=goods, refund=refund,
        deduction=deduction, complete_expected=complete_expected, auto_confirm=auto_confirm,
        aftersale=aftersale, refund_status=refund_status, risk=risk, settlement_status=settlement_status,
        fee=fee, net=net, due=due, classification=cls, blocking=blocking, paid=paid, gap=gap,
        overdue_days=overdue_days, remaining_days=remaining_days, batch=batch, paid_date=paid_date,
        note=note, action=ACTIONS[cls],
    ))

CNT = Counter(o["classification"] for o in ORDERS)
MERCHANT_CNT = Counter(o["merchant_id"] for o in ORDERS)
assert len(ORDERS) == 32
assert CNT == {
    "已结清": 10, "在途未完结": 5, "售后处理中": 4, "账期未到": 5,
    "账期已到未结": 3, "退款未闭环": 2, "风控冻结": 2, "已取消无结算义务": 1,
}, CNT
assert MERCHANT_CNT == {"M101": 6, "M102": 6, "M103": 5, "M104": 5, "M105": 5, "M106": 5}, MERCHANT_CNT

TOTAL_GOODS = sum((o["goods"] for o in ORDERS), D(0))
TOTAL_REFUND = sum((o["refund"] for o in ORDERS), D(0))
TOTAL_DEDUCTION = sum((o["deduction"] for o in ORDERS), D(0))
TOTAL_FEE = sum((o["fee"] for o in ORDERS), D(0))
TOTAL_NET = sum((o["net"] for o in ORDERS), D(0))
TOTAL_PAID = sum((o["paid"] for o in ORDERS), D(0))
TOTAL_GAP = sum((o["gap"] for o in ORDERS), D(0))
BLOCKING_COUNT = sum(1 for o in ORDERS if o["blocking"])
NONBLOCKING_COUNT = len(ORDERS) - BLOCKING_COUNT
assert TOTAL_GOODS - TOTAL_REFUND - TOTAL_FEE - TOTAL_DEDUCTION == TOTAL_NET
assert TOTAL_NET - TOTAL_PAID - TOTAL_GAP == 0
assert BLOCKING_COUNT == 21 and NONBLOCKING_COUNT == 11
assert sum(CNT[c] for c in BLOCKING_CLASSES) == BLOCKING_COUNT

CLASS_STATS = {}
for cls in CLASS_ORDER:
    xs = [o for o in ORDERS if o["classification"] == cls]
    CLASS_STATS[cls] = dict(
        count=len(xs), ids=[o["order_id"] for o in xs],
        theoretical_net=float(sum((o["net"] for o in xs), D(0))),
        paid=float(sum((o["paid"] for o in xs), D(0))),
        gap=float(sum((o["gap"] for o in xs), D(0))),
    )
MERCHANT_STATS = {}
for mid in MERCHANTS:
    xs = [o for o in ORDERS if o["merchant_id"] == mid]
    MERCHANT_STATS[mid] = dict(
        order_count=len(xs), blocking_count=sum(1 for o in xs if o["blocking"]),
        theoretical_net=float(sum((o["net"] for o in xs), D(0))),
        paid=float(sum((o["paid"] for o in xs), D(0))),
        gap=float(sum((o["gap"] for o in xs), D(0))),
        closure_diff=float(sum((o["net"] - o["paid"] - o["gap"] for o in xs), D(0))),
    )
assert all(v["closure_diff"] == 0 for v in MERCHANT_STATS.values())

BLOCKING_RATE = D(BLOCKING_COUNT) / D(len(ORDERS))
GAP_AMOUNT_RATE = TOTAL_GAP / TOTAL_NET
PAID_AMOUNT_RATE = TOTAL_PAID / TOTAL_NET
PCT_VALUES = [D(CNT[c]) / D(len(ORDERS)) for c in CLASS_ORDER]
PCT_MEAN = sum(PCT_VALUES, D(0)) / D(len(PCT_VALUES))
PCT_STDEV = (sum(((p - PCT_MEAN) ** 2 for p in PCT_VALUES), D(0)) / D(len(PCT_VALUES) - 1)).sqrt()

BOUNDARY_ROWS = [
    ("BD-01", "ORD-26004", "完成日2026-11-15，M101为T+7，到期日2026-11-22晚于扫描日", "到期日晚于扫描截止日才判账期未到", "账期未到"),
    ("BD-02", "ORD-26014", "完成日2026-10-15，M103为T+30，到期日2026-11-14早于扫描日且未结算", "到期日早于扫描截止日且无更高优先级阻断", "账期已到未结"),
    ("BD-03", "ORD-26016", "售后处理中，且账期到期日2026-11-19早于扫描日", "售后处理中优先级高于账期逾期", "售后处理中"),
    ("BD-04", "ORD-26022", "订单已签收，但自动确认截止日2026-11-23晚于扫描日", "签收不等于履约完成，自动确认未达仍判在途", "在途未完结"),
    ("BD-05", "ORD-26012", "订单取消且未捕获支付", "无支付义务，不纳入未结清零缺口", "已取消无结算义务"),
    ("BD-06", "ORD-26008", "存在冻结中的异常交易复核，且账期已到", "风控冻结优先级高于账期状态", "风控冻结"),
    ("BD-07", "ORD-26005", "售后已关闭但退款流水仍为退款中", "售后关闭不等于退款闭环", "退款未闭环"),
    ("BD-08", "ORD-26001", "历史售后关闭且退款完成，结算已支付", "历史已闭环事项不回溯判未结", "已结清"),
]
assert len(BOUNDARY_ROWS) == 8

# Derived display strings: every downstream count/amount label is generated from the order-level data.
ids_text = {c: "、".join(CLASS_STATS[c]["ids"]) for c in CLASS_ORDER}
merchant_gap_lines = "；".join(f"{mid}缺口{MERCHANT_STATS[mid]['gap']:.2f}元/阻断{MERCHANT_STATS[mid]['blocking_count']}笔" for mid in MERCHANTS)
merchant_gap_requirement = "、".join(f"{mid} {MERCHANT_STATS[mid]['gap']:.2f}" for mid in MERCHANTS)
top_gap_merchant = max(MERCHANT_STATS, key=lambda mid: MERCHANT_STATS[mid]["gap"])
top_gap_amount = MERCHANT_STATS[top_gap_merchant]["gap"]
top_gap_blocking = MERCHANT_STATS[top_gap_merchant]["blocking_count"]
lowest_gap_merchant = min(MERCHANT_STATS, key=lambda mid: MERCHANT_STATS[mid]["gap"])
lowest_gap_blocking = MERCHANT_STATS[lowest_gap_merchant]["blocking_count"]
classification_distribution_text = " / ".join(f"{cls} {CNT[cls]}" for cls in BLOCKING_CLASSES)
ord26004 = next(o for o in ORDERS if o["order_id"] == "ORD-26004")
ord26004_fee_example = f"ORD-26004服务费{ord26004['goods']:.2f}×{float(MERCHANTS[ord26004['merchant_id']]['service_rate']) * 100:.1f}%={ord26004['fee']:.2f}"

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE = {}
EXPECT = {}
NUM2 = "0.00"
PCT6 = "0.000000%"
INT = "#,##0"
RATE = "0.0000"
DATEFMT = "yyyy-mm-dd"


def cache_value(v):
    if isinstance(v, Decimal):
        return float(v)
    if isinstance(v, date):
        return float(to_excel(v))
    return v


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = cache_value(val[1])
        EXPECT[key] = cache_value(val[1])
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c


def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws


def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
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


def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)


def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))


def xsumif(rng, criteria, sumrng):
    values = flatten(rng)
    sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)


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
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "&" and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts


def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return "".join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)


def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0))
        return f"__L{len(literals)-1}__"
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace("_xlfn.STDEV.S", "STDEV_S")
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace("$", "")
        last = match.group(3) or match.group(5)
        if last:
            return f"CELL({sheet!r},{first!r},{last.replace('$','')!r})"
        return f"CELL({sheet!r},{first!r})"
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr)
    expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f"__L{i}__", literal)

    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack:
                raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, date):
            return float(to_excel(raw))
        return raw

    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)

    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5

    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
        "AND": lambda *args: all(flatten(args)),
        "OR": lambda *args: any(flatten(args)),
        "ROUND": xl_round,
        "SUM": lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        "COUNTIF": xcountif,
        "COUNTIFS": xcountifs,
        "SUMIF": xsumif,
        "COUNTA": lambda *args: sum(1 for v in flatten(args) if v not in (None, "")),
        "AVERAGE": lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        "MIN": lambda *args: min(flatten(args)),
        "MAX": lambda *args: max(flatten(args)),
        "STDEV_S": stdev_s,
        "ABS": abs,
        "VLOOKUP": xvlookup,
    }
    return eval(expr, {"__builtins__": {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "扫描任务书", f"{ENTITY} · 清退前置全量订单扫描任务书", ["项目", "内容"], [
    ["扫描主体", f"{COMPANY}（平台项目：{ENTITY}）"],
    ["清退批次", BATCH_NAME],
    ["扫描截止", "2026-11-20 09:00"],
    ["扫描对象", "6个清退候选商家的32笔订单"],
    ["扫描范围", "订单状态、售后状态、退款流水、风控冻结、账期配置、结算流水"],
    ["交付物", "清退前置未结订单全量扫描报告.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [26,112])
sheet_table(wb, "判定规则", f"{ENTITY} · 未结订单判定规则RJ-01~10", ["规则", "项目", "执行口径"], [
    ["RJ-01", "全量覆盖", "6个商家32笔订单逐笔核对，不得抽样替代"],
    ["RJ-02", "取消排除", "已取消且未捕获支付的订单为已取消无结算义务，不进入清零缺口"],
    ["RJ-03", "风控优先", "扫描时点存在冻结中的风控记录即判风控冻结，优先于售后、退款、在途和账期"],
    ["RJ-04", "售后优先", "售后状态为处理中即判售后处理中，优先于账期是否到期"],
    ["RJ-05", "退款闭环", "售后关闭但退款流水仍为退款中，判退款未闭环"],
    ["RJ-06", "在途口径", "待发货、已发货，或已签收但自动确认截止日晚于扫描日，判在途未完结"],
    ["RJ-07", "已结清", "无更高优先级阻断且结算状态为已结算，判已结清"],
    ["RJ-08", "账期口径", "结算到期日=完成/预计完成日+商家账期天数；到期日晚于扫描日判账期未到，否则判账期已到未结"],
    ["RJ-09", "清零缺口", "六类阻断订单的理论净额形成金额缺口，阻断订单数形成笔数缺口"],
    ["RJ-10", "金额舍入", "服务费=ROUND(订单金额×服务费率,2)；理论净额=订单金额-确认退款-服务费-履约扣款；Decimal+ROUND_HALF_UP"],
], [12,18,106])
sheet_table(wb, "分类动作", f"{ENTITY} · 分类、阻断属性与动作", ["分类", "是否阻断清零", "处置动作"], [
    [cls, "阻断" if cls in BLOCKING_CLASSES else "不阻断", ACTIONS[cls]] for cls in CLASS_ORDER
], [20,18,82], notes=["判定优先级：取消无义务→风控冻结→售后处理中→退款未闭环→在途未完结→已结清→账期未到/账期已到未结。"])
wb.save(os.path.join(ATT, "附件01_清退扫描任务书与判定规则.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
order_table = [[
    o["order_id"], o["merchant_id"], o["created"], o["status"], float(o["goods"]), float(o["refund"]), float(o["deduction"]),
    o["complete_expected"], o["auto_confirm"], o["aftersale"], o["refund_status"], o["risk"], o["settlement_status"],
    float(o["paid"]), o["paid_date"], o["batch"], o["note"]
] for o in ORDERS]
sheet_table(wb, "全量订单台账", f"{ENTITY} · 32笔清退前置全量订单台账", [
    "订单号", "商家ID", "下单日", "订单状态", "订单金额", "确认退款金额", "履约扣款", "完成/预计完成日", "自动确认截止日",
    "售后状态", "退款状态", "当前风控冻结", "结算状态", "已结算金额", "结算支付日", "结算批次", "证据备注"
], order_table, [14,10,13,12,13,14,12,16,16,12,12,14,12,14,13,14,38],
{3: DATEFMT, 5: NUM2, 6: NUM2, 7: NUM2, 8: DATEFMT, 9: DATEFMT, 14: NUM2, 15: DATEFMT},
notes=["完成/预计完成日：已完成订单为实际完成日；在途订单为按自动确认或履约预计得到的预计完成日；取消订单为取消日。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 订单字段口径", ["字段", "说明"], [
    ["订单金额", "消费者实际捕获支付金额；取消未支付订单为0"],
    ["确认退款金额", "扫描时点已确认应由订单净额扣减的退款，不含售后处理中的争议金额"],
    ["履约扣款", "已由平台确认的运费、赔付或服务扣款"],
    ["售后状态", "处理中优先于账期状态；已关闭事项需继续看退款是否闭环"],
    ["退款状态", "退款中表示资金通道未闭环；退款完成不构成未结"],
    ["当前风控冻结", "只统计扫描时点仍冻结中的记录，已解除不阻断"],
    ["已结算金额", "已结算订单的实际支付净额；未结算订单为0"],
], [22,104])
wb.save(os.path.join(ATT, "附件02_全量订单台账.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "售后记录", f"{ENTITY} · 售后记录台账", ["售后单号", "订单号", "售后类型", "状态", "发起日", "关闭日", "争议金额", "当前进展"],
            AFTERSALE_ROWS, [13,14,14,12,13,13,13,34], {5: DATEFMT, 6: DATEFMT, 7: NUM2})
sheet_table(wb, "退款流水", f"{ENTITY} · 退款流水台账", ["退款流水号", "订单号", "退款金额", "状态", "发起日", "完成日", "通道"],
            REFUND_ROWS, [14,14,13,12,13,13,20], {3: NUM2, 5: DATEFMT, 6: DATEFMT},
            notes=["退款中即使售后已关闭，仍然阻断清退清零。"])
sheet_table(wb, "风控冻结", f"{ENTITY} · 风控冻结台账", ["风控单号", "订单号", "状态", "冻结类型", "冻结日", "解除日", "说明"],
            RISK_ROWS, [13,14,12,18,13,13,42], {5: DATEFMT, 6: DATEFMT},
            notes=["仅冻结中记录阻断；已解除记录作为审计证据保留。"])
wb.save(os.path.join(ATT, "附件03_售后退款与风控记录.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "商家账期配置", f"{ENTITY} · 商家账期与服务费配置", ["商家ID", "商家类型", "账期天数", "服务费率", "清退责任组", "清退原因"],
            [[m["merchant_id"], m["merchant_type"], m["account_days"], float(m["service_rate"]), m["owner"], m["reason"]] for m in MERCHANTS.values()],
            [12,14,12,12,16,24], {3: INT, 4: RATE}, notes=["结算到期日=完成/预计完成日+账期天数；服务费率按订单金额计提。"])
settle_rows = [[o["batch"], o["order_id"], o["merchant_id"], o["due"], o["paid_date"], float(o["paid"]), "已支付"] for o in ORDERS if o["settlement_status"] == "已结算"]
sheet_table(wb, "结算流水", f"{ENTITY} · 已结算订单流水", ["结算批次", "订单号", "商家ID", "结算到期日", "支付日", "支付净额", "状态"],
            settle_rows, [14,14,10,14,13,13,12], {4: DATEFMT, 5: DATEFMT, 6: NUM2},
            notes=[f"共{len(settle_rows)}条已支付流水；支付净额须与订单净额逐笔一致。"])
sheet_table(wb, "扣款项目", f"{ENTITY} · 履约扣款项目", ["订单号", "扣款类型", "金额", "说明"], [
    ["ORD-26002", "运费扣款", 4.50, "大件履约补扣"],
    ["ORD-26008", "消费者赔付", 12.00, "延迟履约赔付"],
    ["ORD-26009", "运费扣款", 5.00, "大件履约补扣"],
    ["ORD-26014", "消费者赔付", 10.00, "延迟履约赔付"],
    ["ORD-26015", "运费扣款", 4.00, "大件履约补扣"],
    ["ORD-26019", "消费者赔付", 6.00, "延迟履约赔付"],
    ["ORD-26022", "运费扣款", 3.50, "大件履约补扣"],
    ["ORD-26024", "消费者赔付", 15.00, "资质复核前赔付"],
    ["ORD-26026", "消费者赔付", 8.00, "延迟履约赔付"],
    ["ORD-26030", "运费扣款", 5.50, "跨境履约补扣"],
], [14,18,12,42], {3: NUM2})
wb.save(os.path.join(ATT, "附件04_账期费率与结算流水.xlsx"))

wb = openpyxl.Workbook()
wb.remove(wb.active)
sheet_table(wb, "边界判例", f"{ENTITY} · 边界口径判例", ["判例ID", "订单号", "边界事实", "口径适用", "正确分类"], BOUNDARY_ROWS,
            [12,14,56,52,18], notes=["判例用于校准口径；最终仍须回到32笔订单逐笔核对。"])
sheet_table(wb, "统计口径", f"{ENTITY} · 统计与清零口径", ["项目", "口径", "闭合要求"], [
    ["订单覆盖", "32笔订单全量扫描", "明细数=分类合计=商家合计=32"],
    ["未结笔数缺口", "六类阻断分类订单数", "在途+售后+账期未到+账期已到未结+退款未闭环+风控冻结=扫描阻断订单数"],
    ["理论净额", "订单金额-确认退款-服务费-履约扣款", "分项合计=理论净额合计"],
    ["已结算金额", "已支付结算流水逐笔汇总", "理论净额-已结算金额=清零缺口金额"],
    ["清零金额缺口", "六类阻断订单理论净额", "分类缺口合计=商家缺口合计=明细缺口合计"],
    ["百分比", "数量/32或金额/理论净额", "0.000000%"],
    ["舍入", "Decimal+ROUND_HALF_UP，金额2位", "逐项复算，勾稽差=0"],
], [22,68,62])
sheet_table(wb, "清零验收", f"{ENTITY} · 清退清零验收门槛", ["门槛", "验收口径", "未达标处理"], [
    ["笔数清零", "六类阻断订单数必须为0", "存在任一阻断订单不得进入清退执行"],
    ["金额清零", "清零缺口金额必须为0.00", "缺口金额须完成结算、退款闭环或财务挂账审批"],
    ["证据闭环", "每笔订单均能回溯订单、售后、退款、风控、账期和结算证据", "证据缺失先补齐再复审"],
    ["边界一致", "边界判例全部通过", "任一判例失败即重跑全量扫描"],
], [18,62,64])
wb.save(os.path.join(ATT, "附件05_边界判例与统计口径.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "扫描结论总览"
ws.cell(1, 1, f"{ENTITY} · 清退前置未结订单全量扫描报告").font = TF
ws.merge_cells("A1:F1")
overview_inputs = [
    (3, "扫描截止日", SCAN_DATE, DATEFMT),
    (4, "清退批次", BATCH_NAME, None),
]
for row, label, val, fmt in overview_inputs:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
overview_formulas = [
    (5, "清退商家数", ("=COUNTA('扫描说明'!A15:A20)", len(MERCHANTS)), INT, "6个候选商家"),
    (6, "全量订单数", ("=COUNTA('订单逐笔核对'!A4:A35)", len(ORDERS)), INT, "逐笔扫描"),
    (7, "阻断清零订单", ("=COUNTIF('订单逐笔核对'!T4:T35,\"阻断\")", BLOCKING_COUNT), INT, "六类未结合计"),
    (8, "未结订单占比", ("=B7/B6", float(BLOCKING_RATE)), PCT6, "阻断订单/全量订单"),
    (9, "理论净额合计", ("=SUM('订单逐笔核对'!I4:I35)", float(TOTAL_NET)), NUM2, "订单金额-退款-服务费-扣款"),
    (10, "已结算金额", ("=SUM('订单逐笔核对'!R4:R35)", float(TOTAL_PAID)), NUM2, "已支付流水"),
    (11, "清零缺口金额", ("=SUM('订单逐笔核对'!U4:U35)", float(TOTAL_GAP)), NUM2, "六类阻断订单净额"),
    (12, "金额勾稽差", ("=ROUND(B9-B10-B11,2)", 0), NUM2, "理论净额-已结算-缺口"),
]
for row, label, val, fmt, note in overview_formulas:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, val, fmt=fmt)
    put(ws, row, 3, note)
for j, h in enumerate(["模块", "结论", "依据"], 1):
    put(ws, 15, j, h, bold=True, fill=HDR)
overview_rows = [
    ["订单覆盖", ("='扫描结论总览'!B6", len(ORDERS)), "32笔订单全量逐笔核对"],
    ["阻断笔数", ("='扫描结论总览'!B7", BLOCKING_COUNT), "清退执行前必须清零"],
    ["分类分布", ("='分类统计与缺口'!A4&\" \"&'分类统计与缺口'!C4&\" / \"&'分类统计与缺口'!A5&\" \"&'分类统计与缺口'!C5&\" / \"&'分类统计与缺口'!A6&\" \"&'分类统计与缺口'!C6&\" / \"&'分类统计与缺口'!A7&\" \"&'分类统计与缺口'!C7&\" / \"&'分类统计与缺口'!A8&\" \"&'分类统计与缺口'!C8&\" / \"&'分类统计与缺口'!A9&\" \"&'分类统计与缺口'!C9", classification_distribution_text), "六类阻断分类"],
    ["金额缺口", ("='扫描结论总览'!B11", float(TOTAL_GAP)), "清零缺口金额"],
    ["最高缺口商家", top_gap_merchant, f"缺口{top_gap_amount:.2f}元，阻断{top_gap_blocking}笔"],
    ["即刻处置", f"账期已到未结{CNT['账期已到未结']}笔须补打结算批次", ids_text["账期已到未结"].replace("、", "/")],
    ["边界复核", f"{len(BOUNDARY_ROWS)}个判例全部通过", "签收未确认、售后优先、退款未闭环、风控优先"],
]
for i, row in enumerate(overview_rows, 16):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, fmt=NUM2 if i in (17, 19) and j == 2 else None)
autowidth(ws, [24, 78, 48])
wrap_all(ws, 1)

# Detail sheet
ws = wb.create_sheet("订单逐笔核对")
headers = [
    "订单号", "商家ID", "订单状态", "订单金额", "确认退款金额", "履约扣款", "服务费率", "服务费", "理论净额",
    "完成/预计完成日", "账期天数", "结算到期日", "自动确认截止日", "售后状态", "退款状态", "当前风控冻结",
    "结算状态", "已结算金额", "未结分类", "清零阻断", "清零缺口金额", "逾期天数", "预计剩余天数", "处置动作", "证据备注"
]
ws.cell(1, 1, f"{ENTITY} · 32笔订单逐笔核对与未结分类").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for j, h in enumerate(headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
SCAN_REF = "'扫描结论总览'!$B$3"
CONFIG_RANGE = "'扫描说明'!$A$15:$F$20"
for row, o in enumerate(ORDERS, 4):
    static_vals = [
        o["order_id"], o["merchant_id"], o["status"], float(o["goods"]), float(o["refund"]), float(o["deduction"])
    ]
    for j, v in enumerate(static_vals, 1):
        put(ws, row, j, v, fmt=NUM2 if j in (4, 5, 6) else None)
    put(ws, row, 7, (f"=VLOOKUP(B{row},{CONFIG_RANGE},3,FALSE)", float(MERCHANTS[o["merchant_id"]]["service_rate"])), fmt=RATE)
    put(ws, row, 8, (f"=ROUND(D{row}*G{row},2)", float(o["fee"])), fmt=NUM2)
    put(ws, row, 9, (f"=ROUND(D{row}-E{row}-H{row}-F{row},2)", float(o["net"])), fmt=NUM2)
    put(ws, row, 10, o["complete_expected"], fmt=DATEFMT)
    put(ws, row, 11, (f"=VLOOKUP(B{row},{CONFIG_RANGE},2,FALSE)", MERCHANTS[o["merchant_id"]]["account_days"]), fmt=INT)
    put(ws, row, 12, (f"=J{row}+K{row}", float(to_excel(o["due"]))), fmt=DATEFMT)
    static2 = [o["auto_confirm"], o["aftersale"], o["refund_status"], o["risk"], o["settlement_status"], float(o["paid"])]
    for offset, v in enumerate(static2, 13):
        put(ws, row, offset, v, fmt=DATEFMT if offset == 13 else NUM2 if offset == 18 else None)
    cls_formula = (
        f"=IF(C{row}=\"已取消\",\"已取消无结算义务\","
        f"IF(P{row}=\"是\",\"风控冻结\","
        f"IF(N{row}=\"处理中\",\"售后处理中\","
        f"IF(O{row}=\"退款中\",\"退款未闭环\","
        f"IF(OR(C{row}=\"待发货\",C{row}=\"已发货\",AND(C{row}=\"已签收\",M{row}>{SCAN_REF})),\"在途未完结\","
        f"IF(Q{row}=\"已结算\",\"已结清\","
        f"IF(L{row}>{SCAN_REF},\"账期未到\",\"账期已到未结\")))))))"
    )
    put(ws, row, 19, (cls_formula, o["classification"]))
    blocking_formula = (
        f"=IF(OR(S{row}=\"在途未完结\",S{row}=\"售后处理中\",S{row}=\"账期未到\","
        f"S{row}=\"账期已到未结\",S{row}=\"退款未闭环\",S{row}=\"风控冻结\"),\"阻断\",\"不阻断\")"
    )
    put(ws, row, 20, (blocking_formula, "阻断" if o["blocking"] else "不阻断"))
    put(ws, row, 21, (f"=IF(T{row}=\"阻断\",I{row},0)", float(o["gap"])), fmt=NUM2)
    put(ws, row, 22, (f"=IF(AND(T{row}=\"阻断\",L{row}<{SCAN_REF}),{SCAN_REF}-L{row},0)", o["overdue_days"]), fmt=INT)
    put(ws, row, 23, (f"=IF(S{row}=\"账期未到\",L{row}-{SCAN_REF},IF(S{row}=\"在途未完结\",M{row}-{SCAN_REF},0))", o["remaining_days"]), fmt=INT)
    action_formula = (
        f"=IF(S{row}=\"在途未完结\",\"{ACTIONS['在途未完结']}\","
        f"IF(S{row}=\"售后处理中\",\"{ACTIONS['售后处理中']}\","
        f"IF(S{row}=\"账期未到\",\"{ACTIONS['账期未到']}\","
        f"IF(S{row}=\"账期已到未结\",\"{ACTIONS['账期已到未结']}\","
        f"IF(S{row}=\"退款未闭环\",\"{ACTIONS['退款未闭环']}\","
        f"IF(S{row}=\"风控冻结\",\"{ACTIONS['风控冻结']}\",\"不阻断清零；归档证据\"))))))"
    )
    put(ws, row, 24, (action_formula, o["action"] if o["blocking"] else "不阻断清零；归档证据"))
    put(ws, row, 25, o["note"])
autowidth(ws, [14,10,12,13,14,12,11,12,13,16,10,14,16,12,12,14,12,14,18,12,14,10,12,46,34])
wrap_all(ws, 1)
ws.freeze_panes = "A4"

# Merchant summary
ws = wb.create_sheet("商家汇总")
mh = ["商家ID", "账期天数", "服务费率", "订单数", "已结清", "在途未完结", "售后处理中", "账期未到", "账期已到未结", "退款未闭环", "风控冻结", "取消无义务", "阻断订单数", "理论净额", "已结算金额", "清零缺口金额", "勾稽差", "处置优先级"]
ws.cell(1, 1, f"{ENTITY} · 商家维度未结订单汇总").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
class_to_col = {"已结清": 5, "在途未完结": 6, "售后处理中": 7, "账期未到": 8, "账期已到未结": 9, "退款未闭环": 10, "风控冻结": 11, "已取消无结算义务": 12}
for row, mid in enumerate(MERCHANTS, 4):
    ms = MERCHANT_STATS[mid]
    put(ws, row, 1, mid)
    put(ws, row, 2, (f"=VLOOKUP(A{row},{CONFIG_RANGE},2,FALSE)", MERCHANTS[mid]["account_days"]), fmt=INT)
    put(ws, row, 3, (f"=VLOOKUP(A{row},{CONFIG_RANGE},3,FALSE)", float(MERCHANTS[mid]["service_rate"])), fmt=RATE)
    put(ws, row, 4, (f"=COUNTIF('订单逐笔核对'!$B$4:$B$35,A{row})", ms["order_count"]), fmt=INT)
    for cls, col in class_to_col.items():
        cnt = sum(1 for o in ORDERS if o["merchant_id"] == mid and o["classification"] == cls)
        put(ws, row, col, (f"=COUNTIFS('订单逐笔核对'!$B$4:$B$35,A{row},'订单逐笔核对'!$S$4:$S$35,\"{cls}\")", cnt), fmt=INT)
    put(ws, row, 13, (f"=COUNTIFS('订单逐笔核对'!$B$4:$B$35,A{row},'订单逐笔核对'!$T$4:$T$35,\"阻断\")", ms["blocking_count"]), fmt=INT)
    put(ws, row, 14, (f"=SUMIF('订单逐笔核对'!$B$4:$B$35,A{row},'订单逐笔核对'!$I$4:$I$35)", ms["theoretical_net"]), fmt=NUM2)
    put(ws, row, 15, (f"=SUMIF('订单逐笔核对'!$B$4:$B$35,A{row},'订单逐笔核对'!$R$4:$R$35)", ms["paid"]), fmt=NUM2)
    put(ws, row, 16, (f"=SUMIF('订单逐笔核对'!$B$4:$B$35,A{row},'订单逐笔核对'!$U$4:$U$35)", ms["gap"]), fmt=NUM2)
    put(ws, row, 17, (f"=ROUND(N{row}-O{row}-P{row},2)", 0), fmt=NUM2)
    priority = "优先清零" if ms["gap"] > 1000 else "常规跟踪"
    put(ws, row, 18, (f"=IF(P{row}>1000,\"优先清零\",\"常规跟踪\")", priority))
put(ws, 10, 1, "合计", bold=True)
for col in range(4, 18):
    letter = get_column_letter(col)
    expected = {
        4: len(ORDERS), 5: CNT["已结清"], 6: CNT["在途未完结"], 7: CNT["售后处理中"], 8: CNT["账期未到"],
        9: CNT["账期已到未结"], 10: CNT["退款未闭环"], 11: CNT["风控冻结"], 12: CNT["已取消无结算义务"],
        13: BLOCKING_COUNT, 14: float(TOTAL_NET), 15: float(TOTAL_PAID), 16: float(TOTAL_GAP), 17: 0,
    }[col]
    put(ws, 10, col, (f"=SUM({letter}4:{letter}9)", expected), fmt=NUM2 if col in (14, 15, 16, 17) else INT, bold=True)
autowidth(ws, [12,10,10,10,10,12,12,10,14,12,10,12,12,14,14,14,12,14])
wrap_all(ws, 1)

# Classification statistics
ws = wb.create_sheet("分类统计与缺口")
ch = ["分类", "是否阻断", "订单数", "订单占比", "理论净额", "已结算金额", "清零缺口金额", "处置口径"]
ws.cell(1, 1, f"{ENTITY} · 未结分类统计与清零缺口").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, cls in enumerate(CLASS_ORDER, 4):
    st = CLASS_STATS[cls]
    put(ws, row, 1, cls)
    put(ws, row, 2, "阻断" if cls in BLOCKING_CLASSES else "不阻断")
    put(ws, row, 3, (f"=COUNTIF('订单逐笔核对'!$S$4:$S$35,A{row})", st["count"]), fmt=INT)
    put(ws, row, 4, (f"=C{row}/'扫描结论总览'!$B$6", st["count"] / len(ORDERS)), fmt=PCT6)
    put(ws, row, 5, (f"=SUMIF('订单逐笔核对'!$S$4:$S$35,A{row},'订单逐笔核对'!$I$4:$I$35)", st["theoretical_net"]), fmt=NUM2)
    put(ws, row, 6, (f"=SUMIF('订单逐笔核对'!$S$4:$S$35,A{row},'订单逐笔核对'!$R$4:$R$35)", st["paid"]), fmt=NUM2)
    put(ws, row, 7, (f"=SUMIF('订单逐笔核对'!$S$4:$S$35,A{row},'订单逐笔核对'!$U$4:$U$35)", st["gap"]), fmt=NUM2)
    put(ws, row, 8, ACTIONS[cls])
put(ws, 12, 1, "合计", bold=True)
for col, expected in [(3, len(ORDERS)), (4, 1.0), (5, float(TOTAL_NET)), (6, float(TOTAL_PAID)), (7, float(TOTAL_GAP))]:
    letter = get_column_letter(col)
    put(ws, 12, col, (f"=SUM({letter}4:{letter}11)", expected), fmt=PCT6 if col == 4 else NUM2 if col in (5, 6, 7) else INT, bold=True)
summary_stats = [
    (15, "阻断订单合计", "=SUM(C4:C9)", BLOCKING_COUNT, INT),
    (16, "阻断订单占比", "=B15/'扫描结论总览'!$B$6", float(BLOCKING_RATE), PCT6),
    (17, "金额清零率", "='扫描结论总览'!$B$10/'扫描结论总览'!$B$9", float(PAID_AMOUNT_RATE), PCT6),
    (18, "缺口金额占比", "='扫描结论总览'!$B$11/'扫描结论总览'!$B$9", float(GAP_AMOUNT_RATE), PCT6),
    (19, "分类占比样本标准差", "=_xlfn.STDEV.S(D4:D11)", float(PCT_STDEV), PCT6),
]
for row, label, formula, val, fmt in summary_stats:
    put(ws, row, 1, label, bold=True)
    put(ws, row, 2, (formula, val), fmt=fmt)
autowidth(ws, [24,12,12,14,15,15,15,52])
wrap_all(ws, 1)

# Boundary cases
ws = wb.create_sheet("边界口径判例")
bh = ["判例ID", "订单号", "边界事实", "口径适用", "正确分类", "扫描分类", "校验", "说明"]
ws.cell(1, 1, f"{ENTITY} · 边界口径判例复核").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bh))
for j, h in enumerate(bh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
for row, (bid, oid, fact, rule, expected_cls) in enumerate(BOUNDARY_ROWS, 4):
    actual_cls = next(o["classification"] for o in ORDERS if o["order_id"] == oid)
    vals = [bid, oid, fact, rule, expected_cls]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v)
    put(ws, row, 6, (f"=VLOOKUP(B{row},'订单逐笔核对'!$A$4:$Y$35,19,FALSE)", actual_cls))
    put(ws, row, 7, (f"=IF(F{row}=E{row},\"通过\",\"失败\")", "通过" if actual_cls == expected_cls else "失败"))
    put(ws, row, 8, "判例用于验证分类优先级与边界日期口径")
put(ws, 13, 1, "通过判例数", bold=True)
put(ws, 13, 2, ("=COUNTIF(G4:G11,\"通过\")", len(BOUNDARY_ROWS)), fmt=INT, bold=True)
autowidth(ws, [12,14,58,54,18,18,10,38])
wrap_all(ws, 1)

# Closure checks
ws = wb.create_sheet("清零勾稽校验")
kh = ["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"]
ws.cell(1, 1, f"{ENTITY} · 计数、金额与清零勾稽校验").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(kh))
for j, h in enumerate(kh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
checks = [
    ("订单总数", "=COUNTA('订单逐笔核对'!A4:A35)", len(ORDERS), "=COUNTA('扫描说明'!A25:A56)", len(ORDERS), "明细=订单快照"),
    ("分类订单合计", "='分类统计与缺口'!C12", len(ORDERS), "=COUNTA('订单逐笔核对'!A4:A35)", len(ORDERS), "分类互斥且全覆盖"),
    ("商家订单合计", "='商家汇总'!D10", len(ORDERS), "=COUNTA('订单逐笔核对'!A4:A35)", len(ORDERS), "商家合计=明细"),
    ("阻断笔数", "=COUNTIF('订单逐笔核对'!T4:T35,\"阻断\")", BLOCKING_COUNT, "='分类统计与缺口'!B15", BLOCKING_COUNT, "六类阻断合计"),
    ("非阻断笔数", "=COUNTIF('订单逐笔核对'!T4:T35,\"不阻断\")", NONBLOCKING_COUNT, f"={NONBLOCKING_COUNT}", NONBLOCKING_COUNT, "已结清10+取消1"),
    ("理论净额", "=SUM('订单逐笔核对'!I4:I35)", float(TOTAL_NET), "='分类统计与缺口'!E12", float(TOTAL_NET), "明细=分类"),
    ("已结算金额", "=SUM('订单逐笔核对'!R4:R35)", float(TOTAL_PAID), "='商家汇总'!O10", float(TOTAL_PAID), "明细=商家"),
    ("清零缺口金额", "=SUM('订单逐笔核对'!U4:U35)", float(TOTAL_GAP), "='分类统计与缺口'!G12", float(TOTAL_GAP), "明细=分类"),
    ("商家缺口金额", "='商家汇总'!P10", float(TOTAL_GAP), "='分类统计与缺口'!G12", float(TOTAL_GAP), "商家=分类"),
    ("金额桥接", "='扫描结论总览'!B9-'扫描结论总览'!B10", float(TOTAL_GAP), "='扫描结论总览'!B11", float(TOTAL_GAP), "理论净额-已结算=缺口"),
    ("净额口径", "=ROUND(SUM('订单逐笔核对'!D4:D35)-SUM('订单逐笔核对'!E4:E35)-SUM('订单逐笔核对'!F4:F35)-SUM('订单逐笔核对'!H4:H35),2)", float(TOTAL_NET), "=SUM('订单逐笔核对'!I4:I35)", float(TOTAL_NET), "金额-退款-扣款-服务费=净额"),
    ("商家勾稽差", "='商家汇总'!Q10", 0, "=0", 0, "逐商家理论净额-已结算-缺口"),
    ("边界判例", "='边界口径判例'!B13", len(BOUNDARY_ROWS), "=COUNTA('边界口径判例'!A4:A11)", len(BOUNDARY_ROWS), "8个判例全部通过"),
    ("缺口分类合计", "=SUM('分类统计与缺口'!G4:G9)", float(TOTAL_GAP), "='分类统计与缺口'!G12", float(TOTAL_GAP), "六类阻断缺口=缺口总额"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, row, 1, name)
    put(ws, row, 2, (lf, lv), fmt=NUM2)
    put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=NUM2)
    put(ws, row, 5, (f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")", "通过"))
    put(ws, row, 6, note)
autowidth(ws, [24,20,20,14,12,58])
wrap_all(ws, 1)

# Action queue
ws = wb.create_sheet("处置队列")
qh = ["序号", "订单号", "商家ID", "未结分类", "清零缺口金额", "逾期天数", "预计剩余天数", "处置动作", "责任方", "目标日期"]
ws.cell(1, 1, f"{ENTITY} · 未结订单清零处置队列").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(qh))
for j, h in enumerate(qh, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
priority_order = {"风控冻结": 1, "退款未闭环": 2, "账期已到未结": 3, "售后处理中": 4, "在途未完结": 5, "账期未到": 6}
queue = sorted([o for o in ORDERS if o["blocking"]], key=lambda x: (priority_order[x["classification"]], -x["overdue_days"], x["order_id"]))
for idx, o in enumerate(queue, 1):
    row = idx + 3
    src = ORDERS.index(o) + 4
    put(ws, row, 1, idx, fmt=INT)
    refs = [
        (2, "A", o["order_id"]), (3, "B", o["merchant_id"]), (4, "S", o["classification"]),
        (5, "U", float(o["gap"])), (6, "V", o["overdue_days"]), (7, "W", o["remaining_days"]), (8, "X", o["action"]),
    ]
    for col, letter, expected in refs:
        put(ws, row, col, (f"='订单逐笔核对'!{letter}{src}", expected), fmt=NUM2 if col == 5 else INT if col in (6, 7) else None)
    owner = {"风控冻结": "风控运营", "退款未闭环": "支付结算", "账期已到未结": "结算运营", "售后处理中": "售后运营", "在途未完结": "履约运营", "账期未到": "结算运营"}[o["classification"]]
    target = SCAN_DATE + timedelta(days={1: 3, 2: 5, 3: 2, 4: 7, 5: 10, 6: 15}[priority_order[o["classification"]]])
    put(ws, row, 9, owner)
    put(ws, row, 10, target, fmt=DATEFMT)
total_row = len(queue) + 5
put(ws, total_row, 1, "队列条数", bold=True)
put(ws, total_row, 2, (f"=COUNTA(B4:B{len(queue)+3})", len(queue)), fmt=INT, bold=True)
put(ws, total_row, 4, "缺口合计", bold=True)
put(ws, total_row, 5, (f"=SUM(E4:E{len(queue)+3})", float(TOTAL_GAP)), fmt=NUM2, bold=True)
autowidth(ws, [8,14,10,18,15,10,12,48,14,14])
wrap_all(ws, 1)

# Notes and snapshots
ws = wb.create_sheet("扫描说明")
ws.cell(1, 1, f"{ENTITY} · 扫描说明、优先级与源数据快照").font = TF
ws.merge_cells("A1:H1")
notes = [
    ("判定优先级", "取消无义务→风控冻结→售后处理中→退款未闭环→在途未完结→已结清→账期未到/账期已到未结"),
    ("账期", "结算到期日=完成/预计完成日+商家账期天数；晚于扫描日为账期未到"),
    ("清零缺口", "六类阻断订单的理论净额；笔数与金额均须清零"),
    ("金额口径", "理论净额=订单金额-确认退款-服务费-履约扣款；服务费按订单金额×服务费率，ROUND_HALF_UP保留2位"),
    ("比例口径", "数量占比分母为32笔；金额占比分母为理论净额合计；格式0.000000%"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 3):
    put(ws, row, 1, a, bold=True)
    put(ws, row, 2, b)
put(ws, 13, 1, "商家配置快照", bold=True)
for j, h in enumerate(["商家ID", "账期天数", "服务费率", "商家类型", "清退责任组", "清退原因"], 1):
    put(ws, 14, j, h, bold=True, fill=HDR)
for row, m in enumerate(MERCHANTS.values(), 15):
    vals = [m["merchant_id"], m["account_days"], float(m["service_rate"]), m["merchant_type"], m["owner"], m["reason"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=INT if j == 2 else RATE if j == 3 else None)
put(ws, 23, 1, "订单快照", bold=True)
for j, h in enumerate(["订单号", "商家ID", "订单状态", "完成/预计完成日", "自动确认截止日", "结算状态"], 1):
    put(ws, 24, j, h, bold=True, fill=HDR)
for row, o in enumerate(ORDERS, 25):
    vals = [o["order_id"], o["merchant_id"], o["status"], o["complete_expected"], o["auto_confirm"], o["settlement_status"]]
    for j, v in enumerate(vals, 1):
        put(ws, row, j, v, fmt=DATEFMT if j in (4, 5) else None)
put(ws, 59, 1, "源附件", bold=True)
put(ws, 59, 2, "附件01规则、附件02订单、附件03售后退款风控、附件04账期费率结算、附件05边界与统计口径")
autowidth(ws, [24,18,14,16,16,16,16,30])
wrap_all(ws, 1)

# Save and independently validate deliverable formulas.
deliverable_name = "清退前置未结订单全量扫描报告.xlsx"
path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, date):
        got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok:
        errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute classifications from read-back cells rather than generation objects.
s = wv["订单逐笔核对"]
scan_serial = float(to_excel(SCAN_DATE))
for row in range(4, 36):
    status = s.cell(row, 3).value
    risk = s.cell(row, 16).value
    aftersale = s.cell(row, 14).value
    refund_status = s.cell(row, 15).value
    settle = s.cell(row, 17).value
    auto_serial = float(to_excel(s.cell(row, 13).value)) if isinstance(s.cell(row, 13).value, date) else float(s.cell(row, 13).value)
    due_raw = s.cell(row, 12).value
    due_serial = float(to_excel(due_raw)) if isinstance(due_raw, date) else float(due_raw)
    if status == "已取消":
        expected_cls = "已取消无结算义务"
    elif risk == "是":
        expected_cls = "风控冻结"
    elif aftersale == "处理中":
        expected_cls = "售后处理中"
    elif refund_status == "退款中":
        expected_cls = "退款未闭环"
    elif status in ("待发货", "已发货") or (status == "已签收" and auto_serial > scan_serial):
        expected_cls = "在途未完结"
    elif settle == "已结算":
        expected_cls = "已结清"
    elif due_serial > scan_serial:
        expected_cls = "账期未到"
    else:
        expected_cls = "账期已到未结"
    assert expected_cls == s.cell(row, 19).value, (row, expected_cls, s.cell(row, 19).value)
    assert money(D(str(s.cell(row, 4).value)) * D(str(s.cell(row, 7).value))) == money(D(str(s.cell(row, 8).value)))
    assert abs((s.cell(row, 4).value - s.cell(row, 5).value - s.cell(row, 8).value - s.cell(row, 6).value) - s.cell(row, 9).value) < 1e-8
assert sum(wv["分类统计与缺口"].cell(r, 3).value for r in range(4, 12)) == len(ORDERS)
assert all(wv["清零勾稽校验"].cell(r, 4).value == 0 for r in range(4, 18))
boundary_passed = sum(1 for r in range(4, 12) if wv["边界口径判例"].cell(r, 7).value == "通过")
assert boundary_passed == len(BOUNDARY_ROWS), (boundary_passed, len(BOUNDARY_ROWS))
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)
# Attachments must not contain accidental formulas.
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
for p in attachment_paths:
    wa = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wa.worksheets:
        for rowx in wsx.iter_rows():
            for cellx in rowx:
                if cellx.data_type == "f":
                    accidental.append(f"{wsx.title}!{cellx.coordinate}")
    assert not accidental, f"{p} accidental formulas: {accidental[:5]}"

# ---------- spec, docs, stats and scans ----------
TODAY = date.today().isoformat()
ability_options = "未结订单规则判定 ||| 全量订单逐笔核对 ||| 分类统计汇总 ||| 清零缺口识别 ||| 边界口径适用 ||| 识别报告编制 [6/6]"
ability_options_md = ability_options.replace("|||", "\\|\\|\\|")
skill_desc = "商家清退工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家清退条件核验、未结订单识别、待结款项测算与清退执行的全链路质量门禁。"
roles = "平台清退专员、商家结算专员、风控运营专员、合规专员、财务结算专员、商家运营经理"

blocking_pct = pct6_text(BLOCKING_RATE)
gap_amount_pct = pct6_text(GAP_AMOUNT_RATE)
paid_amount_pct = pct6_text(PAID_AMOUNT_RATE)

prompt = f"""你是{ENTITY}平台清退专员。{BATCH_NAME}批次拟对6个清退候选商家执行清退前置全量订单扫描，扫描截止时点为2026-11-20 09:00。请基于5份附件逐笔识别32笔订单的未结状态，输出《清退前置未结订单全量扫描报告.xlsx》，供清退放行、结算补批、售后/退款闭环和风控解除协同使用。

现提供：附件01清退扫描任务书与判定规则；附件02全量订单台账（32笔，含订单状态、金额、退款、扣款、完成/预计完成日、自动确认、售后、退款、风控、结算状态）；附件03售后退款与风控记录；附件04账期费率与结算流水；附件05边界判例与统计口径。

请完成：①逐笔核对32笔订单，不得抽样；②按RJ-01~10执行分类优先级：取消无义务→风控冻结→售后处理中→退款未闭环→在途未完结→已结清→账期未到/账期已到未结；③结算到期日=完成/预计完成日+商家账期天数，扫描日为2026-11-20；到期日晚于扫描日判账期未到，到期日不晚于扫描日且未结算判账期已到未结；④服务费=ROUND(订单金额×服务费率,2)，理论净额=订单金额-确认退款-服务费-履约扣款，金额使用Decimal+ROUND_HALF_UP保留2位；⑤已结算金额只统计已支付流水，六类阻断订单的理论净额形成清零金额缺口，阻断订单数形成笔数缺口；⑥按订单、商家、分类三个维度汇总并完成计数、金额、桥接和边界判例闭合校验。

注意：已签收但自动确认截止日未到仍在途；售后处理中优先于账期逾期；售后关闭但退款中为退款未闭环；冻结中的风控记录优先于其他状态；已取消且未捕获支付不形成结算义务。输出必须保留订单级证据链，不得只给汇总结论。"""

steps = [
    "锁定扫描口径：以2026-11-20 09:00为截止时点，覆盖6个清退候选商家32笔订单；统一使用附件01的分类优先级和附件05的清零口径。",
    "逐笔核对订单事实：读取订单状态、完成/预计完成日、自动确认截止日、售后状态、退款状态、风控冻结、结算状态和已结算金额；取消未支付订单单独归档，不进入缺口。",
    "计算账期与净额：结算到期日=完成/预计完成日+商家账期天数；服务费=ROUND(订单金额×服务费率,2)；理论净额=订单金额-确认退款-服务费-履约扣款，Decimal+ROUND_HALF_UP保留2位。",
    "执行分类判定：按取消无义务、风控冻结、售后处理中、退款未闭环、在途未完结、已结清、账期未到、账期已到未结的优先级逐笔分类，并对8个边界判例回验。",
    "汇总清零缺口：按六类阻断分类统计笔数、理论净额和清零缺口；按商家汇总订单数、阻断订单数、已结算金额和缺口金额；理论净额-已结算金额必须等于清零缺口金额。",
    "输出处置队列：风控、退款、账期逾期、售后、在途、账期未到分别落责任方和目标日期；完成计数、金额、商家、分类、边界判例勾稽，所有勾稽差为0。",
]

golden = f"""《清退前置未结订单全量扫描报告》目标结论
（{ENTITY} · {BATCH_NAME} · 扫描截止2026-11-20 09:00）

一、总体结论
6个清退候选商家共扫描{len(ORDERS)}笔订单。已结清{CNT['已结清']}笔、已取消无结算义务{CNT['已取消无结算义务']}笔，不阻断清零合计{NONBLOCKING_COUNT}笔；六类阻断订单合计{BLOCKING_COUNT}笔，未结订单占比{blocking_pct}。订单理论净额{TOTAL_NET:.2f}元，已结算金额{TOTAL_PAID:.2f}元，清零缺口金额{TOTAL_GAP:.2f}元；金额桥接为{TOTAL_NET:.2f}-{TOTAL_PAID:.2f}={TOTAL_GAP:.2f}，勾稽差0.00。金额清零率{paid_amount_pct}，缺口金额占比{gap_amount_pct}。

二、未结分类
在途未完结{CNT['在途未完结']}笔，缺口{CLASS_STATS['在途未完结']['gap']:.2f}元：{ids_text['在途未完结']}。售后处理中{CNT['售后处理中']}笔，缺口{CLASS_STATS['售后处理中']['gap']:.2f}元：{ids_text['售后处理中']}。账期未到{CNT['账期未到']}笔，缺口{CLASS_STATS['账期未到']['gap']:.2f}元：{ids_text['账期未到']}。账期已到未结{CNT['账期已到未结']}笔，缺口{CLASS_STATS['账期已到未结']['gap']:.2f}元：{ids_text['账期已到未结']}。退款未闭环{CNT['退款未闭环']}笔，缺口{CLASS_STATS['退款未闭环']['gap']:.2f}元：{ids_text['退款未闭环']}。风控冻结{CNT['风控冻结']}笔，缺口{CLASS_STATS['风控冻结']['gap']:.2f}元：{ids_text['风控冻结']}。

三、边界口径判例
ORD-26004到期日2026-11-22晚于扫描日，判账期未到；ORD-26014到期日2026-11-14早于扫描日且未结算，判账期已到未结；ORD-26016虽账期已到但售后处理中优先；ORD-26022已签收但自动确认截止日2026-11-23未到，仍在途；ORD-26012取消未支付，不形成结算义务；ORD-26008风控冻结优先于账期；ORD-26005售后关闭但退款中，判退款未闭环；ORD-26001历史售后关闭且退款完成并已结算，不回溯判未结。8个判例全部通过。

四、商家维度
{merchant_gap_lines}。{top_gap_merchant}缺口金额最高，须优先处理风控冻结、账期逾期、售后和账期未到组合；{lowest_gap_merchant}阻断{lowest_gap_blocking}笔，缺口金额最低但仍须持续跟踪自动确认。所有商家的“理论净额-已结算金额-清零缺口金额”逐商家勾稽差均为0.00。

五、执行建议
第一优先级为风控冻结2笔和退款未闭环2笔，分别在风控解除/退款通道闭环后重算净额；第二优先级为账期已到未结3笔，立即补打结算批次；售后处理中4笔结案后再进入结算；在途5笔按自动确认截止日监控；账期未到5笔到期自动结算。未达到“阻断笔数0且缺口金额0.00”前，不得进入清退执行。"""

rubrics = [
    [
        "全量订单逐笔覆盖正确",
        f"必须逐笔核对{len(ORDERS)}笔订单，覆盖6个商家；订单数、分类合计、商家合计均为{len(ORDERS)}，不得抽样或漏数",
        "清退前置扫描是放行门禁，任何漏单都会把未结义务带入清退执行",
        "附件02全量订单台账、交付物订单逐笔核对/清零勾稽校验",
        f"{len(ORDERS)}笔全覆盖；商家订单数6/6/5/5/5/5，合计{len(ORDERS)}，容差±0笔",
        "允许改变列顺序或增加辅助列，但必须能回溯到订单号",
        "只汇总数千级台账、漏掉取消单或把抽样当全量——覆盖失败",
    ],
    [
        "分类优先级与最终分类正确",
        f"分类必须为在途{CNT['在途未完结']}、售后{CNT['售后处理中']}、账期未到{CNT['账期未到']}、账期已到未结{CNT['账期已到未结']}、退款未闭环{CNT['退款未闭环']}、风控冻结{CNT['风控冻结']}、已结清{CNT['已结清']}、取消无义务{CNT['已取消无结算义务']}；优先级不得颠倒",
        "风控、售后、退款和在途是状态阻断，账期只是结算时间状态；优先级决定判例是否一致",
        "附件01 RJ-01~10、交付物订单逐笔核对/分类统计与缺口",
        f"八类数量5/4/5/3/2/2/10/1，合计{len(ORDERS)}，容差±0笔",
        "允许合并展示非阻断两类，但明细分类必须完整",
        "把售后中订单判账期逾期、把退款中判已结清或忽略风控优先级——分类错误",
    ],
    [
        "在途边界识别正确",
        f"在途未完结必须为{CNT['在途未完结']}笔：{ids_text['在途未完结']}；ORD-26022已签收但自动确认截止日2026-11-23晚于扫描日，仍判在途",
        "签收不等于交易完成，自动确认未达仍可能发生履约或售后变化",
        "附件01 RJ-06、附件02自动确认截止日、交付物边界口径判例",
        f"在途{CNT['在途未完结']}笔且5个订单号完整；ORD-26022不得判账期类",
        "允许用预计完成日辅助说明，但不得替代自动确认边界",
        "把已签收直接当完成、漏掉待发货/已发货订单——在途口径错误",
    ],
    [
        "售后与退款闭环识别正确",
        f"售后处理中必须为{CNT['售后处理中']}笔：{ids_text['售后处理中']}；退款未闭环必须为{CNT['退款未闭环']}笔：{ids_text['退款未闭环']}；ORD-26001退款完成并已结算不得回溯判未结",
        "售后关闭只表示争议责任关闭，资金退款未到账时仍不能清退清零",
        "附件03售后记录/退款流水、附件01 RJ-04/05、交付物边界口径判例",
        f"售后4笔、退款未闭环2笔，订单号容差±0；退款完成记录不计入未结",
        "允许将争议金额列为风险备注，但缺口金额仍以确认退款后的理论净额为准",
        "把售后关闭等同资金闭环，或因历史已闭环售后把已结清订单判未结——闭环错误",
    ],
    [
        "账期计算与到期分类正确",
        f"结算到期日=完成/预计完成日+商家账期天数；账期未到必须为{CNT['账期未到']}笔：{ids_text['账期未到']}；账期已到未结必须为{CNT['账期已到未结']}笔：{ids_text['账期已到未结']}",
        "T+7/T+15/T+30差异直接决定到期日，不能用统一账期或当前系统日期",
        "附件04商家账期配置、附件01 RJ-08、交付物订单逐笔核对",
        "扫描日固定2026-11-20；ORD-26004到期2026-11-22判未到，ORD-26014到期2026-11-14判已到未结，日期容差±0天",
        "允许并列展示预计剩余天数和逾期天数，但不得改变扫描截止日",
        "用下单日代替完成日、所有商家统一T+7或把到期日晚于扫描日判逾期——账期错误",
    ],
    [
        "风控冻结与取消边界正确",
        f"风控冻结必须为{CNT['风控冻结']}笔：{ids_text['风控冻结']}；ORD-26012取消未捕获支付判已取消无结算义务，不计入缺口；已解除风控不得阻断",
        "冻结中的风控记录代表付款资格被暂停，取消未支付则没有结算义务，两者方向相反",
        "附件03风控冻结、附件01 RJ-02/03、交付物边界口径判例",
        f"风控冻结2笔、取消无义务1笔；ORD-26008/ORD-26024必须命中，ORD-26007不得因已解除记录误判",
        "允许在风控类中注明底层账期状态，但最终分类仍为风控冻结",
        "把取消单计入缺口、把已解除风控当阻断或漏判冻结中订单——边界错误",
    ],
    [
        "净额、服务费与舍入口径正确",
        f"服务费=ROUND(订单金额×服务费率,2)，理论净额=订单金额-确认退款-服务费-履约扣款；总订单金额{TOTAL_GOODS:.2f}、确认退款{TOTAL_REFUND:.2f}、服务费{TOTAL_FEE:.2f}、履约扣款{TOTAL_DEDUCTION:.2f}、理论净额{TOTAL_NET:.2f}",
        "服务费率按商家配置计提，确认退款和履约扣款逐项扣减；统一ROUND_HALF_UP避免尾差",
        "附件02金额字段、附件04费率/扣款、交付物订单逐笔核对/清零勾稽校验",
        f"理论净额{TOTAL_NET:.2f}元；如{ord26004_fee_example}；金额容差±0.01，总勾稽差±0.00",
        "允许先列公式再汇总，但不得用银行家舍入或把退费后再计服务费",
        "费率用错、漏扣退款/履约扣款、净额分项无法闭合——金额错误",
    ],
    [
        "清零缺口与金额桥接正确",
        f"六类阻断订单合计{BLOCKING_COUNT}笔，清零缺口金额{TOTAL_GAP:.2f}元；已结算金额{TOTAL_PAID:.2f}元；理论净额-已结算金额=清零缺口金额，勾稽差0.00",
        "清零缺口是清退执行前必须消除的笔数和金额，不是全部订单理论净额",
        "附件05统计口径、交付物扫描结论总览/分类统计与缺口/清零勾稽校验",
        f"缺口分类金额：在途{CLASS_STATS['在途未完结']['gap']:.2f}、售后{CLASS_STATS['售后处理中']['gap']:.2f}、账期未到{CLASS_STATS['账期未到']['gap']:.2f}、账期已到未结{CLASS_STATS['账期已到未结']['gap']:.2f}、退款{CLASS_STATS['退款未闭环']['gap']:.2f}、风控{CLASS_STATS['风控冻结']['gap']:.2f}；合计{TOTAL_GAP:.2f}",
        "允许按商家或分类两种路径展示，但两条路径必须相等",
        "把已取消或已结清金额计入缺口、只报笔数不报金额或桥接差非零——缺口错误",
    ],
    [
        "商家汇总、占比与闭合校验正确",
        f"商家缺口须为{merchant_gap_requirement}；未结订单占比{blocking_pct}，缺口金额占比{gap_amount_pct}；计数和金额全部闭合",
        "商家维度决定清退责任组优先级，占比必须使用6位小数且不得替代逐笔明细",
        "交付物商家汇总/分类统计与缺口/清零勾稽校验",
        "百分比格式0.000000%；商家订单数、阻断数、理论净额、已结算、缺口和勾稽差全部准确，容差金额±0.01、笔数±0",
        "允许增加账龄或责任组矩阵，但不得减少商家×分类核心汇总",
        "商家合计与明细不一致、百分比只有2位、勾稽差未归零——统计错误",
    ],
    [
        "清退执行优先级与治理洞察（加分项）",
        f"提出至少1条基于实算结果的执行建议，如先处理风控{CNT['风控冻结']}笔/退款{CNT['退款未闭环']}笔、账期已到未结{CNT['账期已到未结']}笔立即补批、{top_gap_merchant}缺口最高优先清零、在途订单按自动确认日排期",
        "加分项考察把未结识别转化为跨团队清退执行序列的能力",
        "交付物扫描结论总览/处置队列/商家汇总",
        "建议必须引用具体订单、笔数、商家或金额，不得为空泛表述",
        "允许其他等价洞察，如将8个边界判例固化为扫描器回归用例",
        "只复述总数、无责任方/目标日期，或建议在缺口未清零时直接执行清退——不构成加分",
    ],
]

spec = {
    "tid": TID,
    "s2": "商家清退工作流",
    "s3": "识别商家未结订单",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": skill_desc,
    "roles": roles,
    "ability_options": ability_options,
    "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年平台商家治理、结算清算与清退专项经验，主导过多轮商家退出前全量订单扫描；熟悉订单履约、售后退款、风控冻结、T+N账期、结算流水、清零缺口和跨团队处置队列设计；能够把订单级事实核对转化为可审计的清退放行门禁，并用COUNTIFS/SUMIF、Decimal+ROUND_HALF_UP和勾稽校验保证笔数与金额闭合。",
    "prompt": prompt,
    "attach_list": "附件01_清退扫描任务书与判定规则.xlsx；附件02_全量订单台账.xlsx；附件03_售后退款与风控记录.xlsx；附件04_账期费率与结算流水.xlsx；附件05_边界判例与统计口径.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为未结订单识别不是单表状态筛选。附件01固化分类优先级、账期、清零缺口和舍入规则；附件02提供32笔订单的履约、退款、扣款、售后、风控和结算事实；附件03区分售后处理中、售后已关闭、退款中与退款完成，并识别冻结中/已解除风控；附件04提供T+7/T+15/T+30账期、服务费率、扣款和已支付结算流水；附件05给出边界判例、统计分母和清零验收门槛。缺任一附件，分类优先级、到期日、净额、清零缺口或边界判例均无法唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": f"清退前置未结订单全量扫描报告.xlsx（deliverables/，{len(wb.sheetnames)}个工作表：{'/'.join(wb.sheetnames)}，真实公式含OOXML缓存）",
    "long_attach2": f"交付物含{len(wb.sheetnames)}张工作表：总览给出扫描口径、阻断笔数、金额桥接和结论；订单逐笔核对保留{len(ORDERS)}笔订单的服务费、理论净额、到期日、分类、阻断属性、缺口与动作；商家汇总和分类统计分别形成两条汇总路径；边界判例回验签收未确认、售后优先、退款未闭环、风控优先、账期边界和取消单；清零勾稽校验证明计数与金额闭合；处置队列给出责任方和目标日期；说明表保留优先级和源数据快照。该底稿是清退放行门禁，压缩会丢失逐笔证据链。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "平台清退专员",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# TASK.md
TASK_MD = f"""---
title: 识别商家未结订单 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别商家未结订单 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 识别商家未结订单 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_options_md} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}平台的{BATCH_NAME}批次清退前置全量订单扫描。扫描截止时点为2026-11-20 09:00，对象是{len(MERCHANTS)}个清退候选商家的{len(ORDERS)}笔订单。任务链路为订单逐笔核对→风控/售后/退款/在途/账期优先级判定→未结分类统计→清零缺口识别→边界口径回验→处置队列输出。

## 与同波其他题区隔

- 本题只做**未结订单识别与清零缺口扫描**，不核验商家是否满足清退条件，不生成清退方案，不计算最终待结款项，也不执行权限关闭或审批提交。
- 输出对象是全量订单级分类与缺口，不是商家级清退等级或保证金处置。
- 核心边界是在途、售后处理中、账期未到/已到、退款未闭环、风控冻结、取消无支付义务之间的优先级。
- 金额只用于识别清零缺口和勾稽，不扩展为完整清算拨付方案。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用 wave55 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4,5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 全量订单：{len(ORDERS)}笔；商家：{len(MERCHANTS)}个；商家订单数：6/6/5/5/5/5。
- 分类：已结清{CNT['已结清']}、在途{CNT['在途未完结']}、售后中{CNT['售后处理中']}、账期未到{CNT['账期未到']}、账期已到未结{CNT['账期已到未结']}、退款未闭环{CNT['退款未闭环']}、风控冻结{CNT['风控冻结']}、取消无义务{CNT['已取消无结算义务']}。
- 阻断清零订单：{BLOCKING_COUNT}笔，占比{blocking_pct}；非阻断{NONBLOCKING_COUNT}笔。
- 理论净额：{TOTAL_NET:.2f}元；已结算金额：{TOTAL_PAID:.2f}元；清零缺口金额：{TOTAL_GAP:.2f}元；桥接差0.00。
- 缺口分类金额：在途{CLASS_STATS['在途未完结']['gap']:.2f}、售后{CLASS_STATS['售后处理中']['gap']:.2f}、账期未到{CLASS_STATS['账期未到']['gap']:.2f}、账期已到{CLASS_STATS['账期已到未结']['gap']:.2f}、退款{CLASS_STATS['退款未闭环']['gap']:.2f}、风控{CLASS_STATS['风控冻结']['gap']:.2f}。
- 商家缺口：{merchant_gap_lines}。
- 边界判例：{len(BOUNDARY_ROWS)}个全部通过。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_清退扫描任务书与判定规则.xlsx、附件02_全量订单台账.xlsx、附件03_售后退款与风控记录.xlsx、附件04_账期费率与结算流水.xlsx、附件05_边界判例与统计口径.xlsx
- `deliverables/`（1）：清退前置未结订单全量扫描报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(TASK_MD)

# docs/tasks/<tid>.md
DOC_MD = f"""---
title: 识别商家未结订单 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别商家未结订单

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商家清退工作流 |
| 三级Skill | 识别商家未结订单 |
| 场景 | 清退前置全量扫描：订单逐笔核对、未结分类统计、清零缺口与边界口径判例 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：未结订单规则判定、全量订单逐笔核对、分类统计汇总、清零缺口识别、边界口径适用、识别报告编制。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 扫描截止：2026-11-20 09:00；批次：{BATCH_NAME}。
- 对象：{len(MERCHANTS)}个清退候选商家、{len(ORDERS)}笔订单。
- 判定优先级：取消无义务→风控冻结→售后处理中→退款未闭环→在途未完结→已结清→账期未到/账期已到未结。
- 结算到期日=完成/预计完成日+商家账期天数；扫描日固定为2026-11-20。
- 理论净额=订单金额-确认退款-服务费-履约扣款；服务费=ROUND(订单金额×服务费率,2)。
- 清零口径：六类阻断订单数与金额均须清零；已取消且未捕获支付不构成结算义务。

## 与同波题目的实质区隔

| 维度 | 本题T5 | T1核验清退条件 | T2/T3生成清退方案 | T4计算待结款项 |
|---|---|---|---|---|
| 核心对象 | 订单级未结状态与清零缺口 | 商家是否满足清退条件 | 清退级别、保证金与节点方案 | 订单净额、退款冲回与现金清算 |
| 输出 | 全量扫描报告+处置队列 | 条件核验结论 | 清退方案 | 清算测算表 |
| 关键边界 | 在途/售后/账期/退款/风控/取消 | 否决项与通道适用 | 强制/协商路径 | A/B/D/E/U分类与保证金抵扣 |
| 本题不做 | 不判清退资格、不编排节点、不执行关闭 | — | — | — |

## 关键数字（stats.json实算）

- 分类：在途{CNT['在途未完结']}、售后{CNT['售后处理中']}、账期未到{CNT['账期未到']}、账期已到未结{CNT['账期已到未结']}、退款未闭环{CNT['退款未闭环']}、风控冻结{CNT['风控冻结']}、已结清{CNT['已结清']}、取消无义务{CNT['已取消无结算义务']}；合计{len(ORDERS)}，闭合差0。
- 阻断订单：{BLOCKING_COUNT}笔，占比{blocking_pct}；非阻断{NONBLOCKING_COUNT}笔。
- 金额：订单金额{TOTAL_GOODS:.2f}、确认退款{TOTAL_REFUND:.2f}、服务费{TOTAL_FEE:.2f}、履约扣款{TOTAL_DEDUCTION:.2f}、理论净额{TOTAL_NET:.2f}。
- 已结算金额{TOTAL_PAID:.2f}；清零缺口{TOTAL_GAP:.2f}；桥接差{TOTAL_NET - TOTAL_PAID - TOTAL_GAP:.2f}。
- 缺口占比{gap_amount_pct}；金额清零率{paid_amount_pct}。
- 商家缺口：{merchant_gap_lines}。
- 边界判例{len(BOUNDARY_ROWS)}个全部通过；公式{formula_count}个，OOXML缓存{cached}个，缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_清退扫描任务书与判定规则.xlsx、附件02_全量订单台账.xlsx、附件03_售后退款与风控记录.xlsx、附件04_账期费率与结算流水.xlsx、附件05_边界判例与统计口径.xlsx
- deliverables/：清退前置未结订单全量扫描报告.xlsx（{len(wb.sheetnames)}表）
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
open(doc_path, "w", encoding="utf-8").write(DOC_MD)

# Forbidden-brand scan. Tokens are split to avoid self-hit.
BAD_TOKENS = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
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
            with zipfile.ZipFile(p) as z:
                text = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        low = text.lower()
        for word in BAD_TOKENS:
            if word.lower() in low:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

# Remove transient residue inside the package if the platform created it.
for base, dirs, files in os.walk(PKG):
    for fn in files:
        if fn == ".DS_Store":
            os.unlink(os.path.join(base, fn))
    for dn in list(dirs):
        if dn == "__pycache__":
            pyc = os.path.join(base, dn)
            for root2, dirs2, files2 in os.walk(pyc, topdown=False):
                for fn in files2:
                    os.unlink(os.path.join(root2, fn))
                for dn2 in dirs2:
                    os.rmdir(os.path.join(root2, dn2))
            os.rmdir(pyc)

CLOSURE_DIFFS = {
    "classification_count": sum(CNT.values()) - len(ORDERS),
    "merchant_count": sum(MERCHANT_CNT.values()) - len(ORDERS),
    "blocking_count": sum(CNT[c] for c in BLOCKING_CLASSES) - BLOCKING_COUNT,
    "net_components": float(TOTAL_GOODS - TOTAL_REFUND - TOTAL_FEE - TOTAL_DEDUCTION - TOTAL_NET),
    "amount_bridge": float(TOTAL_NET - TOTAL_PAID - TOTAL_GAP),
    "merchant_gap": float(sum((D(str(v["gap"])) for v in MERCHANT_STATS.values()), D(0)) - TOTAL_GAP),
    "class_gap": float(sum((D(str(CLASS_STATS[c]["gap"])) for c in BLOCKING_CLASSES), D(0)) - TOTAL_GAP),
    "merchant_order_count": sum(v["order_count"] for v in MERCHANT_STATS.values()) - len(ORDERS),
    "boundary_pass": len(BOUNDARY_ROWS) - boundary_passed,
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

stats = {
    "tid": TID,
    "generated_date": TODAY,
    "scan_date": SCAN_DATE.isoformat(),
    "batch": BATCH_NAME,
    "merchant_total": len(MERCHANTS),
    "order_total": len(ORDERS),
    "merchant_order_counts": dict(MERCHANT_CNT),
    "classification_counts": {c: CNT[c] for c in CLASS_ORDER},
    "classification_ids": {c: CLASS_STATS[c]["ids"] for c in CLASS_ORDER},
    "blocking_classes": BLOCKING_CLASSES,
    "blocking_order_count": BLOCKING_COUNT,
    "blocking_order_rate": float(BLOCKING_RATE),
    "blocking_order_rate_pct6": blocking_pct,
    "nonblocking_order_count": NONBLOCKING_COUNT,
    "amounts": {
        "goods": float(TOTAL_GOODS),
        "confirmed_refund": float(TOTAL_REFUND),
        "service_fee": float(TOTAL_FEE),
        "deduction": float(TOTAL_DEDUCTION),
        "theoretical_net": float(TOTAL_NET),
        "settled_paid": float(TOTAL_PAID),
        "clearance_gap": float(TOTAL_GAP),
        "gap_amount_rate": float(GAP_AMOUNT_RATE),
        "gap_amount_rate_pct6": gap_amount_pct,
        "paid_amount_rate": float(PAID_AMOUNT_RATE),
        "paid_amount_rate_pct6": paid_amount_pct,
    },
    "class_stats": CLASS_STATS,
    "merchant_stats": MERCHANT_STATS,
    "boundary_cases": {
        "total": len(BOUNDARY_ROWS),
        "passed": boundary_passed,
        "ids": [r[0] for r in BOUNDARY_ROWS],
    },
    "closure_differences": CLOSURE_DIFFS,
    "rounding": "Decimal+ROUND_HALF_UP, money 2dp; percentages 6dp",
    "percentage_precision": 6,
    "classification_percentage_sample_stdev": float(PCT_STDEV),
    "formula_count": formula_count,
    "formula_cached_count": cached,
    "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error,
    "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "files": {
        "attachments": [os.path.basename(p) for p in attachment_paths],
        "deliverable": deliverable_name,
        "attachment_count": len(attachment_paths),
        "deliverable_count": 1,
    },
    "brand_scan_hits": brand_hits,
}
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({
    "orders": len(ORDERS),
    "classifications": stats["classification_counts"],
    "blocking_orders": BLOCKING_COUNT,
    "theoretical_net": float(TOTAL_NET),
    "settled_paid": float(TOTAL_PAID),
    "clearance_gap": float(TOTAL_GAP),
    "formulas": formula_count,
    "cached": cached,
    "readback_errors": 0,
    "formula_semantics_errors": 0,
}, ensure_ascii=False))
