#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037517752880915 零售数据治理工作流 > 追踪数据血缘关系（P1，meta_hit=true）
场景：棉朵BloomBaby OMS→WMS 系统切换迁移期，履约域数据血缘重建专项。
      新旧系统并行期（2026-01-12~2026-01-18）断链/错链修复、字段映射覆盖度评估、
      切换窗口（2026-01-19 20:00~2026-01-20 06:00）数据完整性校验。
差异化：不是双11报表台账、不是ERP字段变更影响分析、不是年终财报口径核查；
      本题聚焦履约执行链路的实例级订单/出库/退货/库存血缘迁移。
产出：attachments/ 5份xlsx + deliverables/ 1份8-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037517752880915"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BASE_TS = "2026-01-20 08:00"
PARALLEL_WINDOW = "2026-01-12 00:00~2026-01-18 23:59"
CUTOVER_WINDOW = "2026-01-19 20:00~2026-01-20 06:00"
ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"


def d2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def dsum(xs):
    return float(sum((Decimal(str(x)) for x in xs), Decimal("0")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(qty, price):
    return float((Decimal(str(qty)) * Decimal(str(price))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============================================================
# 一、履约域原始事实：OMS订单、支付/取消事件、物理履约真值
# ============================================================
PRODUCTS = {
    "NB-DB01": "纸尿裤日用NB",
    "FW-80": "婴儿湿巾80抽",
    "BF-150": "防胀气奶瓶150ml",
    "CM-50": "护臀膏50ml",
    "NP-01": "婴儿床围护栏",
    "BB-1000": "轻便婴儿车",
    "CS-200": "提篮式安全座椅",
    "SC-250": "吸管杯250ml",
    "MB-300": "新生儿提篮",
    "BS-300": "二类婴儿洗发沐浴",
    "BS-4P": "婴儿床品4件套",
    "FM-02": "辅食料理机",
    "TK-100": "早教积木100pcs",
    "SW-60": "婴儿感统球",
}

# line tuple: line_no, sku, qty_ordered, unit_price, qty_shipped_truth, qty_picked, qty_cancelled, qty_returned, note
def L(line_no, sku, qty, price, ship, pick=None, cancel=0, ret=0, note=""):
    return dict(line_no=line_no, sku=sku, qty=qty, price=price, ship=ship,
                pick=ship if pick is None else pick, cancel=cancel, ret=ret, note=note)


ORDERS = [
    dict(order_id="ORD-260112-001", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-12 09:12", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "NB-DB01", 2, 69.90, 2),
        L("L2", "SC-250", 1, 39.90, 1),
    ]),
    dict(order_id="ORD-260112-002", order_type="NORMAL", channel="京东自营", order_ts="2026-01-12 10:05", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "BF-150", 2, 59.90, 2),
    ]),
    dict(order_id="ORD-260112-003", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-12 11:26", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "FW-80", 4, 14.90, 4, note="拆分为3+1两个子出库单"),
        L("L2", "CM-50", 1, 22.90, 1),
    ]),
    dict(order_id="ORD-260113-004", order_type="NORMAL", channel="微信小程序私域", order_ts="2026-01-13 09:18", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "BB-1000", 2, 899.00, 0, pick=0, cancel=2, note="拣货前客户取消，应拦截"),
    ]),
    dict(order_id="ORD-260113-005", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-13 10:41", payment="UNPAID_HOLD", warehouse="HZ-01", lines=[
        L("L1", "CS-200", 1, 599.00, 0, pick=0, note="支付风控暂扣，不应进入可分配池"),
    ]),
    dict(order_id="ORD-260113-006", order_type="NORMAL", channel="京东自营", order_ts="2026-01-13 14:03", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "NP-01", 3, 129.00, 3),
    ]),
    dict(order_id="ORD-260114-007", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-14 09:52", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "SC-250", 2, 39.90, 2, ret=1, note="出库后1件退货入库"),
    ]),
    dict(order_id="ORD-260114-008", order_type="NORMAL", channel="微信小程序私域", order_ts="2026-01-14 11:20", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "NB-DB01", 5, 69.90, 3, note="缺货部分保留2件真实待分配"),
    ]),
    dict(order_id="ORD-260114-009", order_type="NORMAL", channel="抖音旗舰店", order_ts="2026-01-14 15:36", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "TK-100", 2, 69.90, 2),
    ]),
    dict(order_id="ORD-260115-010", order_type="STORE_PICKUP", channel="O2O即时零售", order_ts="2026-01-15 09:07", payment="PAID", warehouse="SH-S01", lines=[
        L("L1", "MB-300", 1, 449.00, 1, note="门店自提类型在新系统枚举映射缺失"),
        L("L2", "BS-300", 2, 29.90, 2),
    ]),
    dict(order_id="ORD-260115-011", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-15 10:29", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "SW-60", 1, 49.90, 1),
        L("L2", "FM-02", 1, 269.00, 1, note="接口实例序号1215在NG落地缺失"),
    ]),
    dict(order_id="ORD-260115-012", order_type="NORMAL", channel="京东自营", order_ts="2026-01-15 13:44", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "BS-4P", 3, 119.80, 3),
    ]),
    dict(order_id="ORD-260116-013", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-16 09:15", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "BB-1000", 1, 899.00, 0, pick=0, cancel=1, note="部分行取消，应只保留L2"),
        L("L2", "NB-DB01", 2, 69.90, 2),
    ]),
    dict(order_id="ORD-260116-014", order_type="NORMAL", channel="抖音旗舰店", order_ts="2026-01-16 11:33", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "FM-02", 1, 269.00, 1),
    ]),
    dict(order_id="ORD-260117-015", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-17 10:04", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "CS-200", 1, 599.00, 1, ret=1, note="安全座椅1件退货入库"),
        L("L2", "FW-80", 2, 14.90, 2),
    ]),
    dict(order_id="ORD-260117-016", order_type="MANUAL_REVIEW", channel="微信小程序私域", order_ts="2026-01-17 13:25", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "BF-150", 4, 59.90, 4, note="人工复核单；迁移监控台被手工补录表直连"),
    ]),
    dict(order_id="ORD-260118-017", order_type="NORMAL", channel="京东自营", order_ts="2026-01-18 09:48", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "NP-01", 2, 129.00, 2),
    ]),
    dict(order_id="ORD-260118-018", order_type="NORMAL", channel="天猫旗舰店", order_ts="2026-01-18 14:16", payment="PAID", warehouse="HZ-01", lines=[
        L("L1", "SC-250", 4, 39.90, 3, pick=4, note="拣4件实出3件，残损1件待补发；NG错用picked_qty当shipped_qty"),
        L("L2", "CM-50", 2, 22.90, 2),
    ]),
]

MISSING_NG_ORDERS = {"ORD-260115-010"}
MISSING_NG_LINES = {("ORD-260115-011", "L2")}
SPLIT_SHIPMENTS = {("ORD-260112-003", "L1"): [3, 1]}
MISSING_SPLIT_SEGMENT = {("ORD-260112-003", "L1", 2)}  # segment_index 1-based
PICK_AS_SHIP_LINES = {("ORD-260118-018", "L1")}

OMS_LINES = []
for oi, order in enumerate(ORDERS, 1):
    for li, line in enumerate(order["lines"], 1):
        row = dict(order)
        row.pop("lines")
        row.update(line)
        row["line_id"] = f"{order['order_id']}-{line['line_no']}"
        row["seq"] = 2600 + len(OMS_LINES) + 1
        row["product"] = PRODUCTS[line["sku"]]
        row["ordered_amt"] = money(line["qty"], line["price"])
        row["shipped_amt"] = money(line["ship"], line["price"])
        row["cancel_amt"] = money(line["cancel"], line["price"])
        row["return_amt"] = money(line["ret"], line["price"])
        OMS_LINES.append(row)

ORDER_BY_ID = {o["order_id"]: o for o in ORDERS}
LINE_BY_KEY = {(r["order_id"], r["line_no"]): r for r in OMS_LINES}

# ============================================================
# 二、字段映射契约与迁移台账（6接口×43个必需映射）
# ============================================================
def M(interface, interface_name, field, source, target, status, case="", note=""):
    return dict(interface=interface, interface_name=interface_name, field=field,
                source=source, target=target, status=status, case=case, note=note)


MAPPING_ROWS = [
    # I-01 订单下发 8
    M("I-01", "订单下发", "order_id", "oms_order.order_id", "ng_order.order_id", "正确", note="订单头幂等键"),
    M("I-01", "订单下发", "order_line_id", "oms_order_line.line_id", "ng_order_line.line_id", "正确", note="行级幂等键"),
    M("I-01", "订单下发", "order_type", "oms_order.order_type", "ng_order.order_type", "错链", "RC-02", "枚举映射漏STORE_PICKUP"),
    M("I-01", "订单下发", "pay_status", "oms_payment.pay_status", "ng_order.pay_status", "缺失", "RC-01", "支付状态未接入"),
    M("I-01", "订单下发", "receiver_name", "oms_order.receiver_name", "ng_order.receiver_name", "正确"),
    M("I-01", "订单下发", "receiver_mobile", "oms_order.receiver_mobile", "ng_order.receiver_mobile", "正确"),
    M("I-01", "订单下发", "warehouse_code", "oms_order.warehouse_code", "ng_order.warehouse_code", "正确"),
    M("I-01", "订单下发", "promise_ts", "oms_order.promise_ts", "ng_order.promise_ts", "正确"),
    # I-02 分配结果 7
    M("I-02", "分配结果", "order_id", "ng_order.order_id", "ng_alloc_task.order_id", "正确"),
    M("I-02", "分配结果", "order_line_id", "ng_order_line.line_id", "ng_alloc_task.line_id", "正确"),
    M("I-02", "分配结果", "warehouse_code", "ng_order.warehouse_code", "ng_alloc_task.warehouse_code", "正确"),
    M("I-02", "分配结果", "allocated_qty", "ng_alloc_detail.allocated_qty", "ng_alloc_task.allocated_qty", "正确"),
    M("I-02", "分配结果", "allocation_status", "ng_alloc_detail.status", "ng_alloc_task.status", "正确"),
    M("I-02", "分配结果", "payment_hold_flag", "oms_payment.hold_flag", "ng_alloc_task.payment_hold_flag", "缺失", "RC-01", "支付暂扣未阻断分配"),
    M("I-02", "分配结果", "task_group_id", "ng_alloc_detail.task_group_id", "ng_alloc_task.task_group_id", "正确"),
    # I-03 出库回传 8
    M("I-03", "出库回传", "shipment_id", "ng_shipment.shipment_id", "int_shipment.shipment_id", "正确"),
    M("I-03", "出库回传", "parent_shipment_id", "ng_shipment.parent_shipment_id", "int_shipment.parent_shipment_id", "缺失", "RC-04", "拆单子单无法挂接父单"),
    M("I-03", "出库回传", "order_line_id", "ng_shipment.line_id", "int_shipment.line_id", "正确"),
    M("I-03", "出库回传", "picked_qty", "ng_shipment.picked_qty", "int_shipment.picked_qty", "正确"),
    M("I-03", "出库回传", "shipped_qty", "ng_shipment.shipped_qty", "int_shipment.shipped_qty", "错链", "RC-05", "当前错取picked_qty"),
    M("I-03", "出库回传", "carrier_code", "ng_shipment.carrier_code", "int_shipment.carrier_code", "缺失", "RC-09", "承运商字段未注册"),
    M("I-03", "出库回传", "tracking_no", "ng_shipment.tracking_no", "int_shipment.tracking_no", "正确"),
    M("I-03", "出库回传", "ship_ts", "ng_shipment.ship_ts", "int_shipment.ship_ts", "正确"),
    # I-04 库存快照 7
    M("I-04", "库存快照", "sku", "ng_inventory.sku", "dwd_inventory.sku", "正确"),
    M("I-04", "库存快照", "warehouse_code", "ng_inventory.warehouse_code", "dwd_inventory.warehouse_code", "正确"),
    M("I-04", "库存快照", "onhand_qty", "ng_inventory.onhand_qty", "dwd_inventory.onhand_qty", "正确"),
    M("I-04", "库存快照", "allocated_qty", "ng_inventory.allocated_qty", "dwd_inventory.allocated_qty", "正确"),
    M("I-04", "库存快照", "locked_qty", "ng_inventory.locked_qty", "dwd_inventory.locked_qty", "正确"),
    M("I-04", "库存快照", "damaged_qty", "ng_inventory.damaged_qty", "dwd_inventory.damaged_qty", "正确"),
    M("I-04", "库存快照", "safety_stock", "ng_inventory.safety_stock", "dwd_inventory.safety_stock", "正确", note="安全库存保留量"),
    M("I-04", "库存快照", "available_qty", "ng_inventory.available_qty", "dwd_inventory.available_qty", "错链", "RC-08", "公式漏扣locked+damaged+safety"),
    # I-05 退货入库 6
    M("I-05", "退货入库", "rma_id", "ng_return.rma_id", "int_return.rma_id", "正确"),
    M("I-05", "退货入库", "order_line_id", "ng_return.line_id", "int_return.line_id", "正确"),
    M("I-05", "退货入库", "return_qty", "ng_return.return_qty", "int_return.return_qty", "正确"),
    M("I-05", "退货入库", "receipt_status", "ng_return.receipt_status", "int_return.receipt_status", "正确"),
    M("I-05", "退货入库", "warehouse_code", "ng_return.warehouse_code", "int_return.warehouse_code", "正确"),
    M("I-05", "退货入库", "return_event_ts", "ng_return.event_ts", "int_return.event_ts", "缺失", "RC-07", "事件时间缺失致接口不落仓"),
    # I-06 取消关闭 6
    M("I-06", "取消关闭", "order_id", "oms_cancel.order_id", "ng_cancel.order_id", "正确"),
    M("I-06", "取消关闭", "order_line_id", "oms_cancel.line_id", "ng_cancel.line_id", "正确"),
    M("I-06", "取消关闭", "cancel_flag", "oms_cancel.cancel_flag", "ng_cancel.cancel_flag", "错链", "RC-06", "旧码C99被错映射为关闭成功"),
    M("I-06", "取消关闭", "cancel_reason", "oms_cancel.cancel_reason", "ng_cancel.cancel_reason", "缺失", "RC-06", "取消原因未登记"),
    M("I-06", "取消关闭", "cancel_ts", "oms_cancel.cancel_ts", "ng_cancel.cancel_ts", "正确"),
    M("I-06", "取消关闭", "close_type", "oms_cancel.close_type", "ng_cancel.close_type", "正确"),
]

# ============================================================
# 三、血缘节点与边、库存快照、切换窗口控制事实
# ============================================================
LINEAGE_NODES = [
    ("N-01", "源系统", "OMS订单主档", "oms_order / oms_order_line", "订单头行实例", "在用"),
    ("N-02", "源系统", "OMS支付状态流水", "oms_payment", "支付状态/风控暂扣", "在用"),
    ("N-03", "源系统", "OMS取消关闭事件", "oms_cancel_event", "取消行/取消原因", "在用"),
    ("N-04", "旧系统", "WMS-LEG履约执行", "leg_shipment", "旧系统真实出库执行", "并行期主用"),
    ("N-05", "旧系统", "WMS-LEG库存快照", "leg_inventory_snapshot", "切换冻结库存", "并行期主用"),
    ("N-06", "接口层", "INT-ORDER订单下发接口", "int_order_create", "OMS→NG订单复制", "待修复"),
    ("N-07", "新系统", "WMS-NG订单池", "ng_order / ng_order_line", "新系统订单副本", "并行影子"),
    ("N-08", "新系统", "WMS-NG分配任务", "ng_alloc_task", "可分配/拦截任务", "并行影子"),
    ("N-09", "新系统", "WMS-NG出库单", "ng_shipment", "拣货/出库/拆单", "并行影子"),
    ("N-10", "接口层", "INT-SHIP出库回传接口", "int_shipment_confirm", "NG→数仓出库事件", "待修复"),
    ("N-11", "新系统", "WMS-NG退货入库", "ng_return_receipt", "RMA入库事件", "并行影子"),
    ("N-12", "新系统", "WMS-NG库存快照", "ng_inventory_snapshot", "库存数量与可用量", "并行影子"),
    ("N-13", "数仓层", "DWD履约明细", "dwd_fulfillment_detail", "订单行×出库事件明细", "在用"),
    ("N-14", "数仓层", "DWD库存快照", "dwd_inventory_snapshot", "库存快照明细", "在用"),
    ("N-15", "数仓层", "DWM履约日汇总", "dwm_fulfillment_daily", "日度履约汇总", "在用"),
    ("N-16", "消费层", "ADS履约时效看板", "ads_fulfillment_sla", "出库/履约SLA", "在用"),
    ("N-17", "消费层", "ADS库存可用量看板", "ads_inventory_available", "可售库存", "在用"),
    ("N-18", "消费层", "ADS迁移监控台", "ads_migration_monitor", "切换指挥监控", "在用"),
    ("N-19", "手工层", "手工补录Excel", "manual_patch.xlsx", "人工复核单补录", "未登记"),
    ("N-20", "主数据", "承运商主数据", "dim_carrier", "carrier_code/承运商", "在用"),
]

LINEAGE_EDGES = [
    ("E-01", "N-01 OMS订单主档", "N-06 INT-ORDER订单下发接口", "订单复制", "正常", "主订单头按order_id幂等复制", ""),
    ("E-02", "N-06 INT-ORDER订单下发接口", "N-07 WMS-NG订单池", "类型枚举/实例落地", "错链", "STORE_PICKUP枚举漏配且序号1215缺失", "RC-02/RC-03"),
    ("E-03", "N-02 OMS支付状态流水", "N-06 INT-ORDER订单下发接口", "支付状态传递", "断链", "pay_status未接入", "RC-01"),
    ("E-04", "N-03 OMS取消关闭事件", "N-08 WMS-NG分配任务", "取消拦截", "错链", "C99旧码被映射为关闭成功", "RC-06"),
    ("E-05", "N-07 WMS-NG订单池", "N-08 WMS-NG分配任务", "可分配计算", "正常", "订单池生成任务", ""),
    ("E-06", "N-08 WMS-NG分配任务", "N-09 WMS-NG出库单", "拣货执行", "正常", "任务生成拣货单", ""),
    ("E-07", "N-09 WMS-NG出库单", "N-10 INT-SHIP出库回传接口", "出库字段映射", "错链", "shipped_qty错取picked_qty且parent_shipment_id缺失", "RC-04/RC-05"),
    ("E-08", "N-10 INT-SHIP出库回传接口", "N-13 DWD履约明细", "出库落仓", "断链", "拆单子单与实例序号1215缺失", "RC-03/RC-04"),
    ("E-09", "N-11 WMS-NG退货入库", "N-13 DWD履约明细", "退货事件落仓", "断链", "return_event_ts缺失，RMA未入仓", "RC-07"),
    ("E-10", "N-11 WMS-NG退货入库", "N-10 INT-SHIP出库回传接口", "退货接口注册", "断链", "退货接口作业停用", "RC-07"),
    ("E-11", "N-12 WMS-NG库存快照", "N-14 DWD库存快照", "库存可用量计算", "错链", "available_qty漏扣锁定/残损/安全库存", "RC-08"),
    ("E-12", "N-04 WMS-LEG履约执行", "N-13 DWD履约明细", "旧系统出库落仓", "正常", "旧系统仍是物理履约真值", ""),
    ("E-13", "N-05 WMS-LEG库存快照", "N-18 ADS迁移监控台", "切换冻结对照", "正常", "冻结快照供控制台核验", ""),
    ("E-14", "N-13 DWD履约明细", "N-15 DWM履约日汇总", "日汇总", "正常", "明细到汇总", ""),
    ("E-15", "N-15 DWM履约日汇总", "N-16 ADS履约时效看板", "指标发布", "正常", "履约SLA看板", ""),
    ("E-16", "N-14 DWD库存快照", "N-17 ADS库存可用量看板", "指标发布", "正常", "库存看板", ""),
    ("E-17", "N-19 手工补录Excel", "N-18 ADS迁移监控台", "手工直连", "未登记", "人工复核单绕过接口直连监控台", "RC-10"),
    ("E-18", "N-01 OMS订单主档", "N-04 WMS-LEG履约执行", "旧链路下发", "正常", "旧系统主链路", ""),
    ("E-19", "N-20 承运商主数据", "N-10 INT-SHIP出库回传接口", "承运商维度补齐", "断链", "carrier_code未注册，承运商时效无法归因", "RC-09"),
]

# sku, warehouse, onhand, allocated, locked, damaged, safety
INVENTORY_ROWS = [
    ("NB-DB01", "HZ-01", 520, 74, 12, 4, 20),
    ("BF-150", "HZ-01", 310, 58, 8, 2, 15),
    ("FW-80", "HZ-01", 880, 96, 15, 6, 30),
    ("CM-50", "HZ-01", 460, 52, 5, 1, 10),
    ("NP-01", "HZ-01", 240, 31, 6, 0, 8),
    ("BB-1000", "HZ-01", 85, 9, 2, 1, 4),
    ("CS-200", "HZ-01", 64, 7, 1, 0, 3),
    ("SC-250", "HZ-01", 210, 28, 4, 2, 6),
]

# object, source_count, ng_initial, missing, extra, value_mismatch, postrepair_target
CUTOVER_CONTROLS = [
    ("订单头", 128, 126, 2, 0, 0, 128),
    ("订单行", 342, 336, 6, 0, 0, 342),
    ("出库单行", 510, 503, 7, 0, 1, 510),
    ("待分配任务", 57, 60, 0, 3, 0, 57),
    ("库存快照行", 96, 96, 0, 0, 8, 96),
    ("未关闭RMA", 14, 12, 2, 0, 0, 14),
    ("批次/序列号", 410, 410, 0, 0, 0, 410),
]

CUTOVER_TIMELINE = [
    ("2026-01-19 20:00", "冻结旧系统库存与未结订单", "完成", "冻结快照96行，批次/序列号410行"),
    ("2026-01-19 20:15", "抽取OMS/LEG全量控制总数", "完成", "订单头128、订单行342、出库单行510"),
    ("2026-01-19 21:05", "执行OMS→NG字段映射转换", "完成", f"按{len(MAPPING_ROWS)}个必需映射转换，缺失映射按空值落地"),
    ("2026-01-19 22:20", "NG初始装载完成", "完成", "初始装载1,543行控制对象"),
    ("2026-01-19 23:10", "第一轮完整性校验", "失败", "缺失17、额外3、值不一致9，缺陷29"),
    ("2026-01-19 23:40", "应用订单/取消/支付热修复", "完成", "补齐订单头行并修正取消拦截"),
    ("2026-01-20 01:15", "重放拆单出库与退货事件", "完成", "补齐拆单子单与2条RMA"),
    ("2026-01-20 02:10", "修正库存可用量公式", "完成", "8条库存快照值差异归零"),
    ("2026-01-20 02:30", "第二轮完整性校验", "通过", "缺失0、额外0、值不一致0"),
    ("2026-01-20 04:00", "业务抽检签认", "通过", "订单/库存/退货三类样本签认"),
    ("2026-01-20 05:30", "路由切换至WMS-NG", "完成", "旧系统转只读"),
    ("2026-01-20 06:00", "进入Hypercare", "完成", "监控24小时双跑差异"),
]

# ============================================================
# 四、计算层：NG复制结果、并行期差异、覆盖度、切换校验
# ============================================================
def is_missing_ng_line(row):
    return row["order_id"] in MISSING_NG_ORDERS or (row["order_id"], row["line_no"]) in MISSING_NG_LINES


def truth_shipment_segments():
    segs = []
    for row in OMS_LINES:
        if row["ship"] <= 0:
            continue
        key = (row["order_id"], row["line_no"])
        parts = SPLIT_SHIPMENTS.get(key, [row["ship"]])
        assert sum(parts) == row["ship"]
        for idx, qty in enumerate(parts, 1):
            suffix = chr(64 + idx) if len(parts) > 1 else ""
            ship_id = f"SHP-{row['order_id'][-3:]}-{row['line_no']}{suffix}"
            segs.append(dict(
                shipment_id=ship_id, segment_index=idx, order_id=row["order_id"], line_no=row["line_no"],
                line_id=row["line_id"], sku=row["sku"], product=row["product"], warehouse=row["warehouse"],
                actual_qty=qty, picked_qty=row["pick"] if len(parts) == 1 else qty,
                unit_price=row["price"], actual_amt=money(qty, row["price"]),
                carrier="顺丰速运" if row["price"] >= 200 else "中通快递",
                channel=row["channel"],
            ))
    return segs


TRUTH_SHIPMENTS = truth_shipment_segments()

NG_SHIPMENTS = []
for seg in TRUTH_SHIPMENTS:
    line_key = (seg["order_id"], seg["line_no"])
    missing = False
    defect = ""
    if seg["order_id"] in MISSING_NG_ORDERS or line_key in MISSING_NG_LINES:
        missing = True
        defect = "RC-02/RC-03"
    if (seg["order_id"], seg["line_no"], seg["segment_index"]) in MISSING_SPLIT_SEGMENT:
        missing = True
        defect = "RC-04"
    reported_qty = seg["actual_qty"]
    if line_key in PICK_AS_SHIP_LINES:
        row = LINE_BY_KEY[line_key]
        reported_qty = row["pick"]
        defect = "RC-05"
    if not missing:
        r = dict(seg)
        r["reported_qty"] = reported_qty
        r["reported_amt"] = money(reported_qty, seg["unit_price"])
        r["qty_variance"] = reported_qty - seg["actual_qty"]
        r["defect"] = defect
        r["carrier_in_ng"] = ""
        NG_SHIPMENTS.append(r)

# 订单复制指标
NG_PRESENT_LINES = [r for r in OMS_LINES if not is_missing_ng_line(r)]
ng_order_ids = {r["order_id"] for r in NG_PRESENT_LINES}
order_count = len(ORDERS)
line_count = len(OMS_LINES)
ordered_qty = sum(r["qty"] for r in OMS_LINES)
ordered_amt = dsum(r["ordered_amt"] for r in OMS_LINES)
cancel_qty = sum(r["cancel"] for r in OMS_LINES)
cancel_amt = dsum(r["cancel_amt"] for r in OMS_LINES)
ng_line_count = len(NG_PRESENT_LINES)
ng_order_count = len(ng_order_ids)
ng_ordered_qty = sum(r["qty"] for r in NG_PRESENT_LINES)
ng_ordered_amt = dsum(r["ordered_amt"] for r in NG_PRESENT_LINES)
missing_order_lines = [r for r in OMS_LINES if is_missing_ng_line(r)]
missing_order_line_qty = sum(r["qty"] for r in missing_order_lines)
missing_order_line_amt = dsum(r["ordered_amt"] for r in missing_order_lines)

# 履约真值与NG回传差异
truth_ship_qty = sum(s["actual_qty"] for s in TRUTH_SHIPMENTS)
truth_ship_amt = dsum(s["actual_amt"] for s in TRUTH_SHIPMENTS)
ng_ship_qty = sum(s["reported_qty"] for s in NG_SHIPMENTS)
ng_ship_amt = dsum(s["reported_amt"] for s in NG_SHIPMENTS)

missing_shipment_segments = []
for seg in TRUTH_SHIPMENTS:
    key = (seg["order_id"], seg["line_no"], seg["segment_index"])
    line_key = (seg["order_id"], seg["line_no"])
    if seg["order_id"] in MISSING_NG_ORDERS or line_key in MISSING_NG_LINES or key in MISSING_SPLIT_SEGMENT:
        missing_shipment_segments.append(seg)
missing_ship_qty = sum(s["actual_qty"] for s in missing_shipment_segments)
missing_ship_amt = dsum(s["actual_amt"] for s in missing_shipment_segments)
over_ship_qty = sum(max(0, s["reported_qty"] - s["actual_qty"]) for s in NG_SHIPMENTS)
over_ship_amt = dsum(money(max(0, s["reported_qty"] - s["actual_qty"]), s["unit_price"]) for s in NG_SHIPMENTS)
ship_net_qty_diff = ng_ship_qty - truth_ship_qty
ship_net_amt_diff = d2(ng_ship_amt - truth_ship_amt)
ship_gross_qty_diff = missing_ship_qty + over_ship_qty
ship_gross_amt_diff = d2(missing_ship_amt + over_ship_amt)

# 退货
RETURN_ROWS = []
for row in OMS_LINES:
    if row["ret"] > 0:
        RETURN_ROWS.append(dict(
            rma_id=f"RMA-{row['order_id'][-3:]}-{row['line_no']}", order_id=row["order_id"], line_no=row["line_no"],
            line_id=row["line_id"], sku=row["sku"], product=row["product"], return_qty=row["ret"],
            return_amt=row["return_amt"], warehouse=row["warehouse"], status="已收货", ng_ingested=False,
        ))
return_qty_truth = sum(r["return_qty"] for r in RETURN_ROWS)
return_amt_truth = dsum(r["return_amt"] for r in RETURN_ROWS)
return_qty_ng = 0
return_amt_ng = 0.0

# 真实待分配 vs NG虚假待分配
true_open_rows = []
for row in OMS_LINES:
    if row["payment"] == "PAID":
        open_qty = max(0, row["qty"] - row["cancel"] - row["ship"])
        if open_qty:
            true_open_rows.append((row, open_qty, "真实缺货待分配"))
true_open_qty = sum(x[1] for x in true_open_rows)
true_open_amt = dsum(money(x[1], x[0]["price"]) for x in true_open_rows)
true_open_note = "；".join(f"{x[0]['order_id']}-{x[0]['line_no']}:{x[1]}件" for x in true_open_rows)

false_open_rows = []
for row in OMS_LINES:
    if row["cancel"] > 0:
        false_open_rows.append((row, row["cancel"], "取消行被错放行为待分配", "RC-06"))
    if row["payment"] == "UNPAID_HOLD":
        false_open_rows.append((row, row["qty"], "支付暂扣单被错放行为待分配", "RC-01"))
false_open_qty = sum(x[1] for x in false_open_rows)
false_open_amt = dsum(money(x[1], x[0]["price"]) for x in false_open_rows)
ng_open_qty = true_open_qty + false_open_qty
ng_open_amt = d2(true_open_amt + false_open_amt)

# 库存
INVENTORY_CALC = []
for sku, wh, onhand, allocated, locked, damaged, safety in INVENTORY_ROWS:
    correct = onhand - allocated - locked - damaged - safety
    ng_now = onhand - allocated
    INVENTORY_CALC.append(dict(
        sku=sku, product=PRODUCTS[sku], warehouse=wh, onhand=onhand, allocated=allocated,
        locked=locked, damaged=damaged, safety=safety, correct_available=correct,
        ng_available=ng_now, overstatement=ng_now - correct,
    ))
inv_correct_total = sum(r["correct_available"] for r in INVENTORY_CALC)
inv_ng_total = sum(r["ng_available"] for r in INVENTORY_CALC)
inv_overstatement = sum(r["overstatement"] for r in INVENTORY_CALC)
assert inv_ng_total - inv_correct_total == inv_overstatement

# 映射覆盖度
map_by_if = defaultdict(list)
for m in MAPPING_ROWS:
    map_by_if[(m["interface"], m["interface_name"])].append(m)
MAP_SUMMARY = []
for (iid, iname), rows in sorted(map_by_if.items()):
    req = len(rows)
    correct = sum(1 for x in rows if x["status"] == "正确")
    wrong = sum(1 for x in rows if x["status"] == "错链")
    missing = sum(1 for x in rows if x["status"] == "缺失")
    registered = correct + wrong
    MAP_SUMMARY.append(dict(interface=iid, name=iname, required=req, registered=registered,
                            correct=correct, wrong=wrong, missing=missing,
                            registered_rate=registered / req, correct_rate=correct / req))
map_required = sum(x["required"] for x in MAP_SUMMARY)
map_registered = sum(x["registered"] for x in MAP_SUMMARY)
map_correct = sum(x["correct"] for x in MAP_SUMMARY)
map_wrong = sum(x["wrong"] for x in MAP_SUMMARY)
map_missing = sum(x["missing"] for x in MAP_SUMMARY)
assert map_required == len(MAPPING_ROWS)
assert map_registered == map_correct + map_wrong
assert map_required == map_registered + map_missing

# 血缘边统计
edge_counts = Counter(e[4] for e in LINEAGE_EDGES)
node_layer_counts = Counter(n[1] for n in LINEAGE_NODES)

# 修复判例（影响值全部由上方实算结果填充）
missing_storepick = [r for r in missing_order_lines if r["order_id"] == "ORD-260115-010"]
missing_storepick_qty = sum(r["qty"] for r in missing_storepick)
missing_storepick_amt = dsum(r["ordered_amt"] for r in missing_storepick)
missing_1215 = LINE_BY_KEY[("ORD-260115-011", "L2")]
split_missing_qty = sum(s["actual_qty"] for s in missing_shipment_segments if s["order_id"] == "ORD-260112-003")
split_missing_amt = dsum(s["actual_amt"] for s in missing_shipment_segments if s["order_id"] == "ORD-260112-003")
cancel_false_qty = sum(x[1] for x in false_open_rows if x[3] == "RC-06")
cancel_false_amt = dsum(money(x[1], x[0]["price"]) for x in false_open_rows if x[3] == "RC-06")
unpaid_false_qty = sum(x[1] for x in false_open_rows if x[3] == "RC-01")
unpaid_false_amt = dsum(money(x[1], x[0]["price"]) for x in false_open_rows if x[3] == "RC-01")
manual_row = LINE_BY_KEY[("ORD-260117-016", "L1")]
carrier_affected_rows = len(NG_SHIPMENTS)
carrier_affected_qty = sum(s["reported_qty"] for s in NG_SHIPMENTS)

REPAIR_CASES = [
    dict(case_id="RC-01", dtype="断链", severity="P0", object="pay_status / payment_hold_flag", edge="E-03",
         impact=f"支付暂扣单ORD-260113-005被错放行：{unpaid_false_qty}件/¥{unpaid_false_amt:.2f}",
         detection="订单下发接口无pay_status，分配结果无payment_hold_flag",
         repair="接入OMS支付状态流水并以hold_flag阻断分配；重放暂扣单状态", owner="BI开发工程师", sla="4小时",
         acceptance="UNPAID_HOLD订单在NG待分配池为0件"),
    dict(case_id="RC-02", dtype="错链", severity="P0", object="order_type枚举映射", edge="E-02",
         impact=f"STORE_PICKUP订单ORD-260115-010整单缺失：1单/2行/{missing_storepick_qty}件/¥{missing_storepick_amt:.2f}",
         detection="NG订单池无ORD-260115-010，接口枚举映射表无STORE_PICKUP",
         repair="补录枚举映射并幂等重放缺失订单头行", owner="数据管理员", sla="4小时",
         acceptance="NG订单头=18、订单行=25"),
    dict(case_id="RC-03", dtype="断链", severity="P0", object="订单行实例序号1215", edge="E-02/E-08",
         impact=f"ORD-260115-011-L2缺失：1行/{missing_1215['qty']}件/¥{missing_1215['ordered_amt']:.2f}",
         detection="OMS事件序号2600~2624中1215对应行在NG落地缺失",
         repair="按line_id幂等重放缺失实例，并增加序号连续性门禁", owner="BI开发工程师", sla="4小时",
         acceptance="序号连续且ORD-260115-011两行齐全"),
    dict(case_id="RC-04", dtype="断链", severity="P1", object="parent_shipment_id / 拆单子单", edge="E-07/E-08",
         impact=f"ORD-260112-003拆分出库子单缺失：{split_missing_qty}件/¥{split_missing_amt:.2f}",
         detection="拆分为3+1的子出库单中1件子单无parent_shipment_id",
         repair="注册parent_shipment_id并重放子单；父子单合计必须等于订单行出库数", owner="数据管理员", sla="24小时",
         acceptance="拆分子单1件落仓且父子单合计4件"),
    dict(case_id="RC-05", dtype="错链", severity="P1", object="shipped_qty字段映射", edge="E-07",
         impact=f"ORD-260118-018-L1拣4实出3，NG错报4件：高估{over_ship_qty}件/¥{over_ship_amt:.2f}",
         detection="shipped_qty当前错取picked_qty",
         repair="改映射为shipped_qty；picked_qty仅作过程字段保留", owner="BI开发工程师", sla="24小时",
         acceptance="NG出库数量与物理出库数量差为0"),
    dict(case_id="RC-06", dtype="错链", severity="P0", object="cancel_flag / cancel_reason", edge="E-04",
         impact=f"取消行被错放行：{len([x for x in false_open_rows if x[3]=='RC-06'])}行/{cancel_false_qty}件/¥{cancel_false_amt:.2f}",
         detection="旧码C99被映射为关闭成功，取消原因未登记",
         repair="重建取消码值映射，C99映射为已取消并阻断分配", owner="数据治理专员", sla="4小时",
         acceptance="取消行在NG待分配池为0件且原因可追溯"),
    dict(case_id="RC-07", dtype="断链", severity="P1", object="return_event_ts / RMA入库事件", edge="E-09/E-10",
         impact=f"退货入库事件未落仓：{len(RETURN_ROWS)}条/{return_qty_truth}件/¥{return_amt_truth:.2f}",
         detection="return_event_ts缺失且退货接口作业停用",
         repair="补齐事件时间并启用退货接口，按rma_id幂等重放", owner="数据管理员", sla="24小时",
         acceptance="DWD退货明细RMA=2条、数量=2件"),
    dict(case_id="RC-08", dtype="错链", severity="P1", object="available_qty库存可用量公式", edge="E-11",
         impact=f"库存可用量高估：{len(INVENTORY_CALC)}个SKU合计高估{inv_overstatement}件（{inv_ng_total} vs {inv_correct_total}）",
         detection="available_qty漏扣locked_qty、damaged_qty、safety_stock",
         repair="公式修正为onhand-allocated-locked-damaged-safety并回刷快照", owner="BI开发工程师", sla="24小时",
         acceptance="8个SKU可用量与旧系统冻结快照逐行一致"),
    dict(case_id="RC-09", dtype="断链", severity="P2", object="carrier_code承运商字段", edge="E-19",
         impact=f"承运商维度缺失：影响NG已回传出库行{carrier_affected_rows}行/{carrier_affected_qty}件",
         detection="出库回传接口未注册carrier_code",
         repair="登记carrier_code并关联承运商主数据回刷", owner="数据管理员", sla="3个工作日",
         acceptance="承运商时效报表carrier_code非空率100%"),
    dict(case_id="RC-10", dtype="未登记", severity="P2", object="手工补录Excel直连", edge="E-17",
         impact=f"人工复核单ORD-260117-016被手工表直连监控台：{manual_row['ship']}件/¥{manual_row['shipped_amt']:.2f}",
         detection="ADS迁移监控台存在手工补录Excel直连，无接口作业支撑",
         repair="改为接口化补录或登记临时手工血缘并设到期日", owner="数据治理专员", sla="3个工作日",
         acceptance="监控台无未登记直连；临时血缘有owner与失效日期"),
]
repair_type_counts = Counter(c["dtype"] for c in REPAIR_CASES)
repair_severity_counts = Counter(c["severity"] for c in REPAIR_CASES)

# 切换窗口控制总数
cutover_total_source = sum(x[1] for x in CUTOVER_CONTROLS)
cutover_total_initial = sum(x[2] for x in CUTOVER_CONTROLS)
cutover_total_missing = sum(x[3] for x in CUTOVER_CONTROLS)
cutover_total_extra = sum(x[4] for x in CUTOVER_CONTROLS)
cutover_total_mismatch = sum(x[5] for x in CUTOVER_CONTROLS)
cutover_total_defects = cutover_total_missing + cutover_total_extra + cutover_total_mismatch
cutover_total_post = sum(x[6] for x in CUTOVER_CONTROLS)
cutover_post_residual = cutover_total_post - cutover_total_source
assert cutover_post_residual == 0
assert cutover_total_source - cutover_total_initial == cutover_total_missing - cutover_total_extra

# 零残差断言与派生比率
order_qty_closure = truth_ship_qty + cancel_qty + true_open_qty + unpaid_false_qty
order_amt_closure = d2(truth_ship_amt + cancel_amt + true_open_amt + unpaid_false_amt)
assert order_qty_closure == ordered_qty
assert order_amt_closure == ordered_amt
assert ship_net_qty_diff == -missing_ship_qty + over_ship_qty
assert d2(ship_net_amt_diff) == d2(-missing_ship_amt + over_ship_amt)
assert ng_open_qty - true_open_qty == false_open_qty
assert len(REPAIR_CASES) == 10

# ============================================================
# 五、xlsx样式与公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
BAD_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2F0D9")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
BOLD_FONT = Font(bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
WRAP = Alignment(wrap_text=True, vertical="top")
FORMULA_CACHE = {}
PCT1 = "0.0%"
PCT2 = "0.00%"
MONEY = "#,##0.00"
NUM = "#,##0"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = BOLD_FONT
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if fmt else "left")
    return cell


def title_notes(ws, title, notes, ncols=8):
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    r = 2
    for note in notes:
        c = ws.cell(row=r, column=1, value=note)
        c.font = NOTE_FONT
        c.alignment = WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1
    return r + 1


def table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows, 1):
        rr = start_row + i
        is_last = bold_last and i == len(rows)
        for j, v in enumerate(row, 1):
            fmt = fmts.get(j) if fmts else None
            fill = SUB_FILL if is_last else None
            put(ws, rr, j, v, fmt=fmt, bold=is_last, fill=fill)
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


# ============================================================
# 六、生成附件01：迁移血缘验收规则.xlsx
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "验收规则"
r = title_notes(ws, f"{ENTITY} · OMS→WMS切换迁移期履约域血缘重建与验收规则", [
    f"主体：{COMPANY}；并行期：{PARALLEL_WINDOW}；切换窗口：{CUTOVER_WINDOW}；分析基准：{BASE_TS}。",
    "本附件是全部判定的唯一规则来源。物理履约真值以OMS事件与WMS-LEG执行结果为准，WMS-NG为并行影子系统。",
], ncols=7)
RULE_META = [
    ["迁移范围", "OMS订单/支付/取消 → WMS-NG订单池/分配/出库/退货/库存 → DWD/DWM/ADS", "仅履约域，不含财务结算口径"],
    ["并行期权威真值", "OMS事件 + WMS-LEG物理执行", "NG用于影子复制与差异比对"],
    ["覆盖度阈值", "切换前修复后正确映射覆盖率≥95%，且不得存在P0断链/错链", "现状只做评估，不等于准入"],
    ["完整性阈值", "缺失数=0、额外数=0、值不一致数=0", "第二轮切换校验必须归零"],
    ["净额与毛差", "净差与绝对毛差都必须披露", "正负抵消不得掩盖实例级断链"],
]
table(ws, r, ["规则维度", "权威设定", "执行说明"], RULE_META, widths=[24, 66, 50])

ws2 = wb.create_sheet("血缘判定规则")
RULES = [
    ("LG-M01", "血缘粒度", "必须同时登记表级、字段级、实例级血缘。仅有表级血缘不得判定完整。", "全部链路"),
    ("LG-M02", "断链认定", "源对象存在但下游无对应实例、接口作业停用、必需字段未注册、事件序号缺号，均判断链。", "订单/出库/退货/承运商"),
    ("LG-M03", "错链认定", "目标字段取值来源错误、枚举码值映射错误、公式引用错误、父子单挂接错误，均判错链。", "类型/取消/出库数量/库存可用量"),
    ("LG-M04", "未登记认定", "手工Excel、临时脚本、直连看板且无接口作业与owner登记的链路，判未登记。", "迁移监控台"),
    ("LG-M05", "映射覆盖度", "登记覆盖率=已登记映射数/必需映射数；正确覆盖率=正确映射数/必需映射数。错链不算正确。", f"6接口{map_required}映射"),
    ("LG-M06", "并行差异", "OMS+LEG物理真值与NG影子副本按单/行/数量/金额/待分配/退货逐项核对；净差与绝对毛差均须披露。", "并行期订单"),
    ("LG-M07", "切换完整性", "控制对象同时核对缺失数、额外数、值不一致数；第二轮复验三项全部为0才可切换。", "切换窗口"),
    ("LG-M08", "优先级", "P0=订单/支付/取消失真，4小时内修复；P1=出库/退货/库存失真，24小时内修复；P2=维度缺失或未登记，3个工作日内治理。", "修复工单"),
]
table(ws2, 1, ["规则编号", "规则名称", "规则定义", "适用范围"], RULES, widths=[12, 20, 96, 30])

ws3 = wb.create_sheet("门禁分级")
GATES = [
    ("G-01", "P0阻断", "订单头行缺失、支付状态断链、取消拦截错链", "存在任一未关闭P0即禁止切换", "4小时"),
    ("G-02", "P1高优", "出库数量错链、拆单子单断链、退货断链、库存公式错链", "切换前必须修复并复验", "24小时"),
    ("G-03", "P2治理", "承运商字段缺失、手工直连未登记", "可有条件切换，但需owner+到期日", "3个工作日"),
    ("G-04", "复验门槛", "第二轮缺失/额外/值不一致均为0", "否则不得切换", "切换窗口内"),
    ("G-05", "覆盖度门槛", "修复后正确覆盖率≥95%", f"现状{map_correct / map_required * 100:.1f}%不满足直接切换", "切换前"),
]
table(ws3, 1, ["门禁编号", "门禁级别", "触发条件", "处置要求", "时限"], GATES, widths=[12, 16, 50, 48, 18])
wb.save(os.path.join(ATT, "附件01_迁移血缘验收规则.xlsx"))

# ============================================================
# 七、生成附件02：系统对象与血缘链路.xlsx
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "血缘总览"
r = title_notes(ws, "附件02 · 新旧系统对象与履约域血缘链路", [
    f"血缘节点{len(LINEAGE_NODES)}个、预期血缘边{len(LINEAGE_EDGES)}条。现状：正常{edge_counts['正常']}条、断链{edge_counts['断链']}条、错链{edge_counts['错链']}条、未登记{edge_counts['未登记']}条。",
    "本附件只描述系统结构与现状，不给出修复后结论；修复判例需结合附件03~05复算。",
], ncols=8)
layer_rows = [[k, v, " / ".join(n[2] for n in LINEAGE_NODES if n[1] == k)] for k, v in node_layer_counts.items()]
table(ws, r, ["层级", "节点数", "节点"], layer_rows, widths=[16, 10, 110])

ws2 = wb.create_sheet("节点清单")
table(ws2, 1, ["节点ID", "层级", "节点名称", "对象/表", "血缘对象", "现状"], LINEAGE_NODES,
      widths=[10, 12, 28, 34, 34, 16])

ws3 = wb.create_sheet("血缘边现状")
table(ws3, 1, ["边ID", "上游节点", "下游节点", "链路类型", "现状", "证据", "关联判例"], LINEAGE_EDGES,
      widths=[9, 34, 36, 22, 12, 56, 16])

ws4 = wb.create_sheet("消费报表清单")
REPORTS = [
    ("RPT-F01", "履约时效看板", "N-16 ADS履约时效看板", "出库数量/承诺时效", "受RC-03/04/05影响", "出库数量需以shipped_qty为准"),
    ("RPT-F02", "库存可用量看板", "N-17 ADS库存可用量看板", "可售库存", "受RC-08影响", "available_qty公式必须扣锁定/残损/安全库存"),
    ("RPT-F03", "取消拦截监控", "N-08 WMS-NG分配任务", "取消行拦截", "受RC-06影响", "C99码值不得映射为关闭成功"),
    ("RPT-F04", "售后退货入库看板", "N-13 DWD履约明细", "RMA收货", "受RC-07影响", "2条RMA当前未落仓"),
    ("RPT-F05", "承运商时效报表", "N-10 INT-SHIP出库回传接口", "承运商/运单时效", "受RC-09影响", "carrier_code非空率须100%"),
    ("RPT-F06", "迁移监控台", "N-18 ADS迁移监控台", "切换控制总数", "受RC-10影响", "手工补录直连必须登记"),
]
table(ws4, 1, ["报表ID", "报表名称", "消费节点", "核心指标", "血缘风险", "核查要求"], REPORTS,
      widths=[12, 24, 34, 24, 26, 58])
wb.save(os.path.join(ATT, "附件02_系统对象与血缘链路.xlsx"))

# ============================================================
# 八、生成附件03：OMS订单履约流水.xlsx
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title_notes(ws, "附件03 · OMS订单、支付取消事件与WMS-LEG物理履约真值", [
    f"并行期样本：{order_count}张订单、{line_count}条订单行、下单{ordered_qty}件/¥{ordered_amt:,.2f}；物理出库{truth_ship_qty}件/¥{truth_ship_amt:,.2f}。",
    "物理履约真值代表仓库实际拣货/出库/退货结果；WMS-NG影子系统的复制偏差见附件04。",
], ncols=8)
summary_rows = [
    ["OMS订单头", order_count, "18张并行期履约订单"],
    ["OMS订单行", line_count, "含1张门店自提单、1张人工复核单"],
    ["下单数量/金额", f"{ordered_qty}件 / ¥{ordered_amt:,.2f}", "未扣取消"],
    ["取消数量/金额", f"{cancel_qty}件 / ¥{cancel_amt:,.2f}", "ORD-260113-004整单2件+ORD-260116-013-L1 1件"],
    ["物理出库数量/金额", f"{truth_ship_qty}件 / ¥{truth_ship_amt:,.2f}", "WMS-LEG实际执行"],
    ["退货入库数量/金额", f"{return_qty_truth}件 / ¥{return_amt_truth:,.2f}", "2条RMA已收货"],
    ["真实待分配数量/金额", f"{true_open_qty}件 / ¥{true_open_amt:,.2f}", true_open_note],
]
table(ws, r, ["统计项", "数值", "口径说明"], summary_rows, widths=[28, 30, 70])

ws2 = wb.create_sheet("订单行真值")
order_rows = []
for row in OMS_LINES:
    order_rows.append([
        row["order_id"], row["line_no"], row["seq"], row["order_type"], row["channel"], row["order_ts"],
        row["payment"], row["warehouse"], row["sku"], row["product"], row["qty"], row["price"],
        row["ordered_amt"], row["cancel"], row["ship"], row["pick"], row["ret"], row["note"] or "—",
    ])
table(ws2, 1,
      ["order_id", "line_no", "事件序号", "订单类型", "渠道", "下单时间", "支付状态", "仓库", "SKU", "品名", "下单数", "单价CNY", "下单金额CNY", "取消数", "实出数", "拣货数", "退货数", "备注"],
      order_rows,
      fmts={12: MONEY, 13: MONEY}, widths=[20, 9, 10, 15, 16, 18, 14, 10, 12, 20, 9, 12, 14, 9, 9, 9, 9, 42])

ws3 = wb.create_sheet("物理出库流水")
truth_rows = []
for seg in TRUTH_SHIPMENTS:
    truth_rows.append([seg["shipment_id"], seg["order_id"], seg["line_no"], seg["segment_index"], seg["sku"], seg["product"],
                       seg["warehouse"], seg["actual_qty"], seg["actual_amt"], seg["carrier"], seg["channel"]])
table(ws3, 1, ["shipment_id", "order_id", "line_no", "子单序号", "SKU", "品名", "仓库", "实出数量", "实出金额CNY", "承运商", "渠道"],
      truth_rows, fmts={9: MONEY}, widths=[22, 20, 9, 10, 12, 20, 10, 10, 14, 14, 16])

ws4 = wb.create_sheet("退货入库真值")
ret_rows = [[rma["rma_id"], rma["order_id"], rma["line_no"], rma["sku"], rma["product"], rma["return_qty"],
             rma["return_amt"], rma["warehouse"], rma["status"], "NG未落仓"] for rma in RETURN_ROWS]
table(ws4, 1, ["rma_id", "order_id", "line_no", "SKU", "品名", "退货数量", "退货金额CNY", "仓库", "收货状态", "NG同步状态"],
      ret_rows, fmts={7: MONEY}, widths=[20, 20, 9, 12, 20, 10, 14, 10, 12, 14])

ws5 = wb.create_sheet("支付取消事件")
pc_rows = [
    ["PAY-001", "ORD-260113-005", "—", "支付风控暂扣", "UNPAID_HOLD", "2026-01-13 10:42", "支付状态应阻断分配", "RC-01"],
    ["CAN-001", "ORD-260113-004", "L1", "客户取消", "CANCELLED", "2026-01-13 09:31", "整单取消2件，应拦截", "RC-06"],
    ["CAN-002", "ORD-260116-013", "L1", "客户部分取消", "CANCELLED", "2026-01-16 09:44", "L1取消1件，L2保留", "RC-06"],
]
table(ws5, 1, ["事件ID", "order_id", "line_no", "事件类型", "状态码", "事件时间", "权威处置", "关联判例"], pc_rows,
      widths=[12, 20, 9, 18, 16, 18, 48, 12])
wb.save(os.path.join(ATT, "附件03_OMS订单履约流水.xlsx"))

# ============================================================
# 九、生成附件04：WMS映射与并行流水.xlsx
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "映射覆盖度输入"
r = title_notes(ws, "附件04 · WMS-NG字段映射台账与并行期复制流水", [
    f"6个接口共{map_required}个必需映射：已登记{map_registered}、正确{map_correct}、错链{map_wrong}、缺失{map_missing}。",
    "映射状态为迁移台账事实；覆盖度公式与判定在交付物中复算。",
], ncols=8)
map_stat_rows = [[x["interface"], x["name"], x["required"], x["registered"], x["correct"], x["wrong"], x["missing"]]
                 for x in MAP_SUMMARY]
map_stat_rows.append(["合计", "全部接口", map_required, map_registered, map_correct, map_wrong, map_missing])
table(ws, r, ["接口ID", "接口名称", "必需映射数", "已登记数", "正确数", "错链数", "缺失数"], map_stat_rows,
      widths=[12, 20, 12, 12, 12, 12, 12], bold_last=True)

ws2 = wb.create_sheet("字段映射台账")
map_rows = [[m["interface"], m["interface_name"], m["field"], m["source"], m["target"], m["status"], m["case"] or "—", m["note"] or "—"]
            for m in MAPPING_ROWS]
table(ws2, 1, ["接口ID", "接口名称", "目标字段", "源字段", "目标位置", "映射状态", "关联判例", "备注"], map_rows,
      widths=[10, 14, 22, 34, 34, 12, 14, 52])

ws3 = wb.create_sheet("NG订单复制结果")
ng_order_rows = []
for row in OMS_LINES:
    ng_order_rows.append([
        row["order_id"], row["line_no"], row["seq"], row["order_type"], row["sku"], row["qty"], row["ordered_amt"],
        "缺失" if is_missing_ng_line(row) else "已复制",
        "RC-02" if row["order_id"] in MISSING_NG_ORDERS else ("RC-03" if (row["order_id"], row["line_no"]) in MISSING_NG_LINES else "—"),
    ])
table(ws3, 1, ["order_id", "line_no", "事件序号", "订单类型", "SKU", "下单数", "下单金额CNY", "NG复制状态", "关联判例"],
      ng_order_rows, fmts={7: MONEY}, widths=[20, 9, 10, 15, 12, 10, 14, 14, 12])

ws4 = wb.create_sheet("NG出库回传")
ng_ship_rows = []
for seg in NG_SHIPMENTS:
    ng_ship_rows.append([seg["shipment_id"], seg["order_id"], seg["line_no"], seg["segment_index"], seg["sku"],
                         seg["actual_qty"], seg["reported_qty"], seg["qty_variance"], seg["reported_amt"],
                         seg["carrier_in_ng"] or "NULL", seg["defect"] or "—"])
table(ws4, 1, ["shipment_id", "order_id", "line_no", "子单序号", "SKU", "物理实出数", "NG回报出库数", "数量差异", "NG回报金额CNY", "NG承运商", "关联判例"],
      ng_ship_rows, fmts={9: MONEY}, widths=[22, 20, 9, 10, 12, 11, 13, 10, 15, 12, 12])

ws5 = wb.create_sheet("缺失出库证据")
missing_rows = []
for seg in missing_shipment_segments:
    case = "RC-04" if seg["order_id"] == "ORD-260112-003" else ("RC-02" if seg["order_id"] in MISSING_NG_ORDERS else "RC-03")
    missing_rows.append([seg["shipment_id"], seg["order_id"], seg["line_no"], seg["segment_index"], seg["sku"],
                         seg["actual_qty"], seg["actual_amt"], case])
table(ws5, 1, ["shipment_id", "order_id", "line_no", "子单序号", "SKU", "缺失实出数", "缺失金额CNY", "关联判例"],
      missing_rows, fmts={7: MONEY}, widths=[22, 20, 9, 10, 12, 11, 14, 12])

ws6 = wb.create_sheet("库存快照对比")
inv_rows = []
for x in INVENTORY_CALC:
    inv_rows.append([x["sku"], x["product"], x["warehouse"], x["onhand"], x["allocated"], x["locked"], x["damaged"], x["safety"],
                     x["correct_available"], x["ng_available"], x["overstatement"]])
inv_rows.append(["合计", "全部SKU", "HZ-01", sum(x["onhand"] for x in INVENTORY_CALC), sum(x["allocated"] for x in INVENTORY_CALC),
                 sum(x["locked"] for x in INVENTORY_CALC), sum(x["damaged"] for x in INVENTORY_CALC), sum(x["safety"] for x in INVENTORY_CALC),
                 inv_correct_total, inv_ng_total, inv_overstatement])
table(ws6, 1, ["SKU", "品名", "仓库", "现存量", "已分配", "锁定", "残损", "安全库存", "正确可用量", "NG当前可用量", "高估量"],
      inv_rows, widths=[12, 20, 10, 10, 10, 9, 9, 11, 12, 14, 10], bold_last=True)
wb.save(os.path.join(ATT, "附件04_WMS映射与并行流水.xlsx"))

# ============================================================
# 十、生成附件05：切换窗口校验底稿.xlsx
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "切换控制总数"
r = title_notes(ws, "附件05 · OMS→WMS切换窗口数据完整性校验底稿", [
    f"切换窗口：{CUTOVER_WINDOW}。控制对象{cutover_total_source}行；初始装载{cutover_total_initial}行。",
    f"第一轮缺陷：缺失{cutover_total_missing}、额外{cutover_total_extra}、值不一致{cutover_total_mismatch}，合计{cutover_total_defects}；第二轮复验残留0。",
], ncols=9)
cut_rows = []
for obj, source, initial, missing, extra, mismatch, post in CUTOVER_CONTROLS:
    cut_rows.append([obj, source, initial, missing, extra, mismatch, missing + extra + mismatch, post, post - source])
cut_rows.append(["合计", cutover_total_source, cutover_total_initial, cutover_total_missing, cutover_total_extra,
                 cutover_total_mismatch, cutover_total_defects, cutover_total_post, cutover_post_residual])
table(ws, r, ["控制对象", "源系统应有行数", "NG初始行数", "缺失数", "额外数", "值不一致数", "缺陷合计", "修复后行数", "复验残留"],
      cut_rows, widths=[20, 14, 14, 10, 10, 12, 10, 12, 10], bold_last=True)

ws2 = wb.create_sheet("接口序列证据")
seq_rows = []
for row in OMS_LINES:
    missing = is_missing_ng_line(row)
    seq_rows.append([row["seq"], row["order_id"], row["line_no"], row["order_type"],
                     "缺失" if missing else "已接收",
                     "RC-02" if row["order_id"] in MISSING_NG_ORDERS else ("RC-03" if missing else "—")])
table(ws2, 1, ["OMS事件序号", "order_id", "line_no", "订单类型", "NG接收状态", "关联判例"], seq_rows,
      widths=[14, 20, 9, 15, 14, 12])

ws3 = wb.create_sheet("切换时间线")
table(ws3, 1, ["时间", "动作", "状态", "证据/结果"], CUTOVER_TIMELINE, widths=[20, 42, 12, 72])

ws4 = wb.create_sheet("手工补录登记检查")
manual_rows = [
    ["MP-001", "ORD-260117-016", "人工复核单补录", "手工补录Excel", "ADS迁移监控台", "未登记", "无owner/无到期日/无接口作业", "RC-10"],
    ["MP-002", "切换控制台日报", "控制总数复核", "接口化抽取", "ADS迁移监控台", "已登记", "JOB-MIG-CONTROL-01", "—"],
]
table(ws4, 1, ["登记ID", "对象", "用途", "来源", "去向", "登记状态", "证据", "关联判例"], manual_rows,
      widths=[12, 24, 24, 22, 22, 12, 48, 12])
wb.save(os.path.join(ATT, "附件05_切换窗口校验底稿.xlsx"))

# ============================================================
# 十一、生成交付物：履约域OMS-WMS迁移血缘重建报告.xlsx（8 Sheet，含公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
DELIVERABLE = os.path.join(DEL, "棉朵BloomBaby履约域OMS-WMS迁移血缘重建报告.xlsx")

# ---- Sheet1 结论总览 ----
ws = wb.active
ws.title = "结论总览"
r = title_notes(ws, f"{ENTITY} · 履约域OMS→WMS系统切换迁移期数据血缘重建报告", [
    f"并行期：{PARALLEL_WINDOW}；切换窗口：{CUTOVER_WINDOW}；分析基准：{BASE_TS}。",
    "结论：当前状态不满足直接切换门禁。完成10项修复判例并复验后，第二轮控制总数缺失/额外/值不一致均归零，可有条件切换。",
], ncols=7)
summary_headers = ["指标", "数值", "判定/含义", "证据位置"]
summary_rows = [
    ["必需字段映射", map_required, "6个接口的迁移契约总数", "映射覆盖度"],
    ["已登记映射", map_registered, f"登记覆盖率{map_registered/map_required*100:.1f}%", "映射覆盖度"],
    ["正确映射", map_correct, f"正确覆盖率{map_correct/map_required*100:.1f}%", "映射覆盖度"],
    ["错链/缺失映射", f"{map_wrong}/{map_missing}", "错链不算正确；缺失未注册", "映射覆盖度"],
    ["血缘边现状", f"正常{edge_counts['正常']}/断链{edge_counts['断链']}/错链{edge_counts['错链']}/未登记{edge_counts['未登记']}", f"共{len(LINEAGE_EDGES)}条预期边", "血缘重建图谱"],
    ["修复判例", len(REPAIR_CASES), f"断链{repair_type_counts['断链']}、错链{repair_type_counts['错链']}、未登记{repair_type_counts['未登记']}；P0 {repair_severity_counts['P0']}项", "断链错链判例"],
    ["OMS订单样本", f"{order_count}单/{line_count}行/{ordered_qty}件", f"下单金额¥{ordered_amt:,.2f}", "并行期差异"],
    ["物理出库真值", f"{truth_ship_qty}件/¥{truth_ship_amt:,.2f}", "OMS+WMS-LEG权威口径", "并行期差异"],
    ["NG回传出库", f"{ng_ship_qty}件/¥{ng_ship_amt:,.2f}", f"净差{ship_net_qty_diff}件/¥{ship_net_amt_diff:,.2f}；绝对毛差{ship_gross_qty_diff}件/¥{ship_gross_amt_diff:,.2f}", "并行期差异"],
    ["真实/NG待分配", f"{true_open_qty}/{ng_open_qty}件", f"虚假待分配{false_open_qty}件/¥{false_open_amt:,.2f}", "并行期差异"],
    ["退货入库", f"真值{return_qty_truth}件/NG{return_qty_ng}件", f"缺失{len(RETURN_ROWS)}条RMA/¥{return_amt_truth:,.2f}", "断链错链判例"],
    ["库存可用量", f"正确{inv_correct_total}/NG{inv_ng_total}件", f"8个SKU高估{inv_overstatement}件", "并行期差异"],
    ["切换第一轮缺陷", cutover_total_defects, f"缺失{cutover_total_missing}+额外{cutover_total_extra}+值不一致{cutover_total_mismatch}", "切换完整性"],
    ["切换第二轮残留", cutover_post_residual, "修复后缺失/额外/值不一致均归零", "切换完整性"],
    ["切换门禁结论", "不通过直接切换；修复复验后有条件通过", "P0须全关闭，P2需owner与到期日", "修复工单门禁"],
]
r = table(ws, r, summary_headers, summary_rows, widths=[26, 38, 70, 24])
# 交叉引用公式区
ws.cell(row=r + 2, column=1, value="公式复算锚点").font = SECT_FONT
formula_anchor_row = r + 3
put(ws, formula_anchor_row, 1, "正确映射覆盖率（跨表公式）")
put(ws, formula_anchor_row, 2, ("='映射覆盖度'!I11", map_correct / map_required), fmt=PCT1)
put(ws, formula_anchor_row + 1, 1, "出库数量净差（跨表公式）")
put(ws, formula_anchor_row + 1, 2, ("='并行期差异'!D9", ship_net_qty_diff), fmt=NUM)
put(ws, formula_anchor_row + 2, 1, "切换复验残留（跨表公式）")
put(ws, formula_anchor_row + 2, 2, ("='切换完整性'!J12", cutover_post_residual), fmt=NUM)
autowidth(ws, [28, 30, 70, 24, 20, 20, 20])

# ---- Sheet2 血缘重建图谱 ----
ws = wb.create_sheet("血缘重建图谱")
r = title_notes(ws, "端到端血缘重建图谱与边状态", [
    f"节点{len(LINEAGE_NODES)}个，预期边{len(LINEAGE_EDGES)}条。断链/错链/未登记边均映射到RC判例。",
], ncols=7)
edge_stat_rows = [
    ["正常", edge_counts["正常"], "链路已登记且实例可追"],
    ["断链", edge_counts["断链"], "实例缺失/接口停用/字段未注册"],
    ["错链", edge_counts["错链"], "来源字段/枚举/公式错误"],
    ["未登记", edge_counts["未登记"], "手工直连无登记"],
    ["合计", len(LINEAGE_EDGES), "预期血缘边总数"],
]
r = table(ws, r, ["边状态", "数量", "治理含义"], edge_stat_rows, widths=[16, 12, 70], bold_last=True)
ws.cell(row=r + 2, column=1, value="血缘边明细").font = SECT_FONT
table(ws, r + 3, ["边ID", "上游节点", "下游节点", "链路类型", "现状", "证据", "关联判例"], LINEAGE_EDGES,
      widths=[9, 34, 36, 22, 12, 58, 16])

# ---- Sheet3 断链错链判例 ----
ws = wb.create_sheet("断链错链判例")
r = title_notes(ws, "断链/错链/未登记修复判例清单（10项）", [
    "每项判例均给出实例级影响、定位证据、修复动作、责任岗位与验收口径。",
], ncols=11)
case_rows = []
for c in REPAIR_CASES:
    case_rows.append([c["case_id"], c["dtype"], c["severity"], c["object"], c["edge"], c["impact"], c["detection"], c["repair"], c["owner"], c["sla"], c["acceptance"]])
case_table_start = r
r = table(ws, r, ["判例ID", "类型", "严重级", "对象", "血缘边", "实例级影响", "定位证据", "修复动作", "责任岗位", "SLA", "验收口径"],
          case_rows, widths=[10, 10, 10, 28, 14, 48, 48, 54, 18, 14, 50])
case_data_start = case_table_start + 1
case_data_end = case_table_start + len(case_rows)
ws.cell(row=r + 2, column=1, value="类型计数公式").font = SECT_FONT
count_start = r + 3
put(ws, count_start, 1, "断链判例数")
put(ws, count_start, 2, (f'=COUNTIF(B{case_data_start}:B{case_data_end},"断链")', repair_type_counts["断链"]), fmt=NUM)
put(ws, count_start + 1, 1, "错链判例数")
put(ws, count_start + 1, 2, (f'=COUNTIF(B{case_data_start}:B{case_data_end},"错链")', repair_type_counts["错链"]), fmt=NUM)
put(ws, count_start + 2, 1, "未登记判例数")
put(ws, count_start + 2, 2, (f'=COUNTIF(B{case_data_start}:B{case_data_end},"未登记")', repair_type_counts["未登记"]), fmt=NUM)

# ---- Sheet4 映射覆盖度 ----
ws = wb.create_sheet("映射覆盖度")
r = title_notes(ws, f"字段级映射覆盖度评估（6接口×{map_required}必需映射）", [
    "登记覆盖率=已登记/必需；正确覆盖率=正确/必需。错链不计入正确映射。",
], ncols=9)
headers = ["接口ID", "接口名称", "必需映射数", "已登记数", "正确数", "错链数", "缺失数", "登记覆盖率", "正确覆盖率"]
start = r
# 数据行固定为start+1~start+6；合计行start+7
summary_rows = []
for idx, x in enumerate(MAP_SUMMARY, 1):
    rr = start + idx
    summary_rows.append([x["interface"], x["name"], x["required"], x["registered"], x["correct"], x["wrong"], x["missing"],
                         (f"=D{rr}/C{rr}", x["registered_rate"]), (f"=E{rr}/C{rr}", x["correct_rate"])])
total_row = start + len(MAP_SUMMARY) + 1
summary_rows.append(["合计", "全部接口", map_required, map_registered, map_correct, map_wrong, map_missing,
                     (f"=D{total_row}/C{total_row}", map_registered / map_required),
                     (f"=E{total_row}/C{total_row}", map_correct / map_required)])
fmts = {8: PCT1, 9: PCT1}
r = table(ws, start, headers, summary_rows, fmts=fmts, widths=[12, 18, 12, 12, 10, 10, 10, 14, 14], bold_last=True)
ws.cell(row=r + 2, column=1, value="错链/缺失映射明细").font = SECT_FONT
bad_map_rows = [[m["interface"], m["field"], m["status"], m["case"], m["source"], m["target"], m["note"]]
                for m in MAPPING_ROWS if m["status"] != "正确"]
table(ws, r + 3, ["接口ID", "目标字段", "状态", "判例", "源字段", "目标位置", "问题说明"], bad_map_rows,
      widths=[10, 24, 10, 12, 36, 36, 58])

# ---- Sheet5 并行期差异 ----
ws = wb.create_sheet("并行期差异")
r = title_notes(ws, "新旧系统并行期履约差异对账（OMS+LEG物理真值 vs WMS-NG影子副本）", [
    "净差与绝对毛差同时披露，防止正负差异相互抵消。",
], ncols=8)
headers = ["对账指标", "权威真值", "NG影子", "净差", "净差率", "缺失/少报", "高估/多报", "绝对毛差"]
start = r
parallel_defs = [
    ("订单头数量", order_count, ng_order_count, order_count - ng_order_count, 0, "ORD-260115-010整单缺失"),
    ("订单行数量", line_count, ng_line_count, len(missing_order_lines), 0, "ORD-010两行+ORD-011-L2缺失"),
    ("下单数量(件)", ordered_qty, ng_ordered_qty, missing_order_line_qty, 0, "缺失订单行下单数"),
    ("下单金额(CNY)", ordered_amt, ng_ordered_amt, missing_order_line_amt, 0.0, "缺失订单行金额"),
    ("出库数量(件)", truth_ship_qty, ng_ship_qty, missing_ship_qty, over_ship_qty, f"缺失{missing_ship_qty}件/高估{over_ship_qty}件"),
    ("出库金额(CNY)", truth_ship_amt, ng_ship_amt, missing_ship_amt, over_ship_amt, f"缺失¥{missing_ship_amt:,.2f}/高估¥{over_ship_amt:,.2f}"),
    ("待分配数量(件)", true_open_qty, ng_open_qty, 0, false_open_qty, f"取消/暂扣虚假放行{false_open_qty}件"),
    ("退货入库数量(件)", return_qty_truth, return_qty_ng, return_qty_truth - return_qty_ng, 0, f"{return_qty_truth - return_qty_ng}件退货未落仓"),
    ("库存可用量(件)", inv_correct_total, inv_ng_total, 0, inv_overstatement, f"{len(INVENTORY_CALC)}个SKU高估{inv_overstatement}件"),
]
parallel_rows = []
for idx, (metric, truth, ngval, missing, over, note) in enumerate(parallel_defs, 1):
    rr = start + idx
    net = ngval - truth
    gross = missing + over
    parallel_rows.append([metric, truth, ngval, (f"=C{rr}-B{rr}", net),
                          (f"=IF(B{rr}=0,0,D{rr}/B{rr})", net / truth if truth else 0),
                          missing, over, (f"=F{rr}+G{rr}", gross)])
r = table(ws, start, headers, parallel_rows,
          fmts={2: MONEY, 3: MONEY, 4: MONEY, 5: PCT1, 6: MONEY, 7: MONEY, 8: MONEY},
          widths=[24, 16, 16, 14, 12, 14, 14, 14])
ws.cell(row=r + 2, column=1, value="关键实例差异").font = SECT_FONT
impact_rows = [
    ["RC-01", "ORD-260113-005", "支付暂扣单错放行", f"{unpaid_false_qty}件/¥{unpaid_false_amt:.2f}", "待分配虚高"],
    ["RC-02", "ORD-260115-010", "STORE_PICKUP整单缺失", f"1单/2行/{missing_storepick_qty}件/¥{missing_storepick_amt:.2f}", "订单头行与出库缺失"],
    ["RC-03", "ORD-260115-011-L2", "接口实例序号1215缺失", f"1行/{missing_1215['qty']}件/¥{missing_1215['ordered_amt']:.2f}", "订单行与出库缺失"],
    ["RC-04", "ORD-260112-003-L1子单", "拆分出库子单缺失", f"{split_missing_qty}件/¥{split_missing_amt:.2f}", "出库少报"],
    ["RC-05", "ORD-260118-018-L1", "picked_qty错作shipped_qty", f"高估{over_ship_qty}件/¥{over_ship_amt:.2f}", "出库多报"],
    ["RC-06", "ORD-260113-004+ORD-260116-013-L1", "取消行错放行", f"{cancel_false_qty}件/¥{cancel_false_amt:.2f}", "待分配虚高"],
    ["RC-07", "RMA两条", "退货入库未落仓", f"{return_qty_truth}件/¥{return_amt_truth:.2f}", "售后链路断裂"],
]
table(ws, r + 3, ["判例", "实例", "问题", "影响", "后果"], impact_rows, widths=[10, 34, 34, 34, 30])

# ---- Sheet6 切换完整性 ----
ws = wb.create_sheet("切换完整性")
r = title_notes(ws, "切换窗口数据完整性校验（第一轮缺陷→修复→第二轮归零）", [
    "完整性校验同时检查缺失、额外与值不一致；仅行数相等不足以证明数据一致。",
], ncols=11)
headers = ["控制对象", "源系统应有", "NG初始", "缺失", "额外", "值不一致", "缺陷合计", "初始净差", "修复后", "复验残留", "结论"]
start = r
cut_formula_rows = []
for idx, (obj, source, initial, missing, extra, mismatch, post) in enumerate(CUTOVER_CONTROLS, 1):
    rr = start + idx
    cut_formula_rows.append([obj, source, initial, missing, extra, mismatch,
                             (f"=D{rr}+E{rr}+F{rr}", missing + extra + mismatch),
                             (f"=C{rr}-B{rr}", initial - source),
                             post, (f"=I{rr}-B{rr}", post - source),
                             "通过" if post == source and missing + extra + mismatch == 0 else "修复后通过"])
trr = start + len(CUTOVER_CONTROLS) + 1
cut_formula_rows.append(["合计", cutover_total_source, cutover_total_initial, cutover_total_missing, cutover_total_extra, cutover_total_mismatch,
                         (f"=D{trr}+E{trr}+F{trr}", cutover_total_defects),
                         (f"=C{trr}-B{trr}", cutover_total_initial - cutover_total_source),
                         cutover_total_post, (f"=I{trr}-B{trr}", cutover_post_residual), "复验通过"])
r = table(ws, start, headers, cut_formula_rows, widths=[18, 13, 12, 9, 9, 11, 10, 10, 11, 10, 14], bold_last=True)
ws.cell(row=r + 2, column=1, value="切换窗口时间线").font = SECT_FONT
table(ws, r + 3, ["时间", "动作", "状态", "证据/结果"], CUTOVER_TIMELINE, widths=[20, 42, 12, 74])

# ---- Sheet7 修复工单门禁 ----
ws = wb.create_sheet("修复工单门禁")
r = title_notes(ws, "修复工单、SLA与切换门禁", [
    "P0全部关闭是切换硬门槛；P1须在切换前复验；P2可有条件切换但必须有owner、登记和到期日。",
], ncols=10)
fix_rows = []
for c in REPAIR_CASES:
    deadline = "2026-01-19 23:40" if c["severity"] == "P0" else ("2026-01-20 02:10" if c["severity"] == "P1" else "2026-01-23 18:00")
    fix_rows.append([c["case_id"], c["severity"], c["dtype"], c["owner"], c["sla"], deadline, c["repair"], c["acceptance"],
                     "切换阻断" if c["severity"] in ("P0", "P1") else "有条件放行", "修复后复验通过" if c["severity"] in ("P0", "P1") else "挂账治理"])
r = table(ws, r, ["判例", "严重级", "类型", "责任岗位", "SLA", "完成死线", "修复动作", "验收口径", "门禁属性", "状态"], fix_rows,
          widths=[10, 10, 10, 18, 14, 20, 56, 52, 16, 18])
ws.cell(row=r + 2, column=1, value="切换门禁判定").font = SECT_FONT
gate_rows = [
    ["P0判例", repair_severity_counts["P0"], "未修复前禁止切换", "RC-01/02/03/06涉及订单、支付、取消"],
    ["P1判例", repair_severity_counts["P1"], "须修复并复验", "RC-04/05/07/08涉及出库、退货、库存"],
    ["P2判例", repair_severity_counts["P2"], "可有条件放行", "RC-09/10须登记owner与到期日"],
    ["复验结果", cutover_post_residual, "第二轮残留为0", "缺失/额外/值不一致均归零"],
    ["最终结论", "有条件通过", "仅在10项修复均按门禁处置后成立", "直接切换=不通过"],
]
table(ws, r + 3, ["门禁项", "数量/结果", "处置", "说明"], gate_rows, widths=[18, 18, 34, 74])

# ---- Sheet8 口径与统计自洽 ----
ws = wb.create_sheet("口径与统计自洽")
r = title_notes(ws, "口径说明与统计自洽证据", [
    "本Sheet列明全部核心口径与零残差校验。所有数字均可回溯至附件03~05原始明细。",
], ncols=8)
selfcheck_rows = [
    ["订单数量金额闭合", f"出库{truth_ship_qty}+取消{cancel_qty}+真实待分配{true_open_qty}+支付暂扣{unpaid_false_qty}={order_qty_closure}件", f"金额桥：¥{truth_ship_amt:,.2f}+¥{cancel_amt:,.2f}+¥{true_open_amt:,.2f}+¥{unpaid_false_amt:,.2f}=¥{order_amt_closure:,.2f}", "零残差"],
    ["订单样本闭合", f"{order_count}单/{line_count}行/{ordered_qty}件/¥{ordered_amt:,.2f}", "附件03订单行真值逐行加总", "通过"],
    ["NG订单复制", f"{ng_order_count}单/{ng_line_count}行/{ng_ordered_qty}件/¥{ng_ordered_amt:,.2f}", f"缺失{len(missing_order_lines)}行/{missing_order_line_qty}件/¥{missing_order_line_amt:,.2f}", "通过"],
    ["出库数量桥", f"NG{ng_ship_qty} - 真值{truth_ship_qty} = {ship_net_qty_diff}", f"桥接：-缺失{missing_ship_qty}+高估{over_ship_qty}；绝对毛差{ship_gross_qty_diff}", "零残差"],
    ["出库金额桥", f"NG¥{ng_ship_amt:,.2f} - 真值¥{truth_ship_amt:,.2f} = ¥{ship_net_amt_diff:,.2f}", f"桥接：-缺失¥{missing_ship_amt:,.2f}+高估¥{over_ship_amt:,.2f}；绝对毛差¥{ship_gross_amt_diff:,.2f}", "零残差"],
    ["待分配桥", f"NG{ng_open_qty} - 真实{true_open_qty} = 虚假{false_open_qty}", f"虚假金额¥{false_open_amt:,.2f}", "零残差"],
    ["退货桥", f"真值{return_qty_truth}件 - NG{return_qty_ng}件 = 缺失{return_qty_truth - return_qty_ng}件", f"缺失金额¥{return_amt_truth:,.2f}", "零残差"],
    ["库存桥", f"NG{inv_ng_total} - 正确{inv_correct_total} = 高估{inv_overstatement}", "逐SKU高估合计一致", "零残差"],
    ["映射计数", f"必需{map_required}=已登记{map_registered}+缺失{map_missing}；已登记=正确{map_correct}+错链{map_wrong}", f"6接口{map_required}字段", "闭合"],
    ["切换控制", f"源{cutover_total_source}-初始{cutover_total_initial}=缺失{cutover_total_missing}-额外{cutover_total_extra}", f"第一轮缺陷{cutover_total_defects}；第二轮残留{cutover_post_residual}", "闭合"],
]
table(ws, r, ["校验主题", "左侧口径", "右侧/桥接说明", "结果"], selfcheck_rows, widths=[20, 58, 72, 12])

wb_formula_count_before = len(FORMULA_CACHE)
save_with_cache(wb, DELIVERABLE)

# ============================================================
# 十二、公式缓存验证与stats.json
# ============================================================
def count_formula_cells(path):
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    total = 0
    cached = 0
    missing = []
    for s in wbf.sheetnames:
        for row in wbf[s].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    total += 1
                    v = wbv[s][c.coordinate].value
                    if v is not None:
                        cached += 1
                    else:
                        missing.append(f"{s}!{c.coordinate}")
    return total, cached, missing


formula_total, formula_cached, formula_missing = count_formula_cells(DELIVERABLE)
assert formula_total > 0
assert formula_total == formula_cached, f"formula cache missing: {formula_missing}"

stats = {
    "tid": TID,
    "scenario": "OMS→WMS系统切换迁移期履约域数据血缘重建",
    "base_ts": BASE_TS,
    "parallel_window": PARALLEL_WINDOW,
    "cutover_window": CUTOVER_WINDOW,
    "orders": {
        "order_count": order_count,
        "line_count": line_count,
        "ordered_qty": ordered_qty,
        "ordered_amt": ordered_amt,
        "cancel_qty": cancel_qty,
        "cancel_amt": cancel_amt,
        "ng_order_count": ng_order_count,
        "ng_line_count": ng_line_count,
        "ng_ordered_qty": ng_ordered_qty,
        "ng_ordered_amt": ng_ordered_amt,
        "missing_order_lines": len(missing_order_lines),
        "missing_order_line_qty": missing_order_line_qty,
        "missing_order_line_amt": missing_order_line_amt,
        "ng_order_coverage_pct": round(ng_order_count / order_count * 100, 2),
        "ng_line_coverage_pct": round(ng_line_count / line_count * 100, 2),
        "ng_qty_coverage_pct": round(ng_ordered_qty / ordered_qty * 100, 2),
        "qty_closure": order_qty_closure,
        "amt_closure": order_amt_closure,
    },
    "shipment": {
        "truth_segments": len(TRUTH_SHIPMENTS),
        "ng_reported_rows": len(NG_SHIPMENTS),
        "truth_qty": truth_ship_qty,
        "truth_amt": truth_ship_amt,
        "ng_qty": ng_ship_qty,
        "ng_amt": ng_ship_amt,
        "net_qty_diff": ship_net_qty_diff,
        "net_amt_diff": ship_net_amt_diff,
        "missing_qty": missing_ship_qty,
        "missing_amt": missing_ship_amt,
        "over_qty": over_ship_qty,
        "over_amt": over_ship_amt,
        "gross_qty_diff": ship_gross_qty_diff,
        "gross_amt_diff": ship_gross_amt_diff,
        "net_qty_variance_pct": round(ship_net_qty_diff / truth_ship_qty * 100, 2),
        "net_amt_variance_pct": round(ship_net_amt_diff / truth_ship_amt * 100, 2),
    },
    "open_allocation": {
        "true_qty": true_open_qty,
        "true_amt": true_open_amt,
        "ng_qty": ng_open_qty,
        "ng_amt": ng_open_amt,
        "false_qty": false_open_qty,
        "false_amt": false_open_amt,
        "false_rows": len(false_open_rows),
        "unpaid_false_qty": unpaid_false_qty,
        "unpaid_false_amt": unpaid_false_amt,
        "cancel_false_qty": cancel_false_qty,
        "cancel_false_amt": cancel_false_amt,
    },
    "returns": {
        "truth_rows": len(RETURN_ROWS),
        "truth_qty": return_qty_truth,
        "truth_amt": return_amt_truth,
        "ng_rows": 0,
        "ng_qty": return_qty_ng,
        "ng_amt": return_amt_ng,
    },
    "inventory": {
        "sku_rows": len(INVENTORY_CALC),
        "correct_available_total": inv_correct_total,
        "ng_available_total": inv_ng_total,
        "overstatement_total": inv_overstatement,
        "overstatement_pct": round(inv_overstatement / inv_correct_total * 100, 2),
        "by_sku": INVENTORY_CALC,
    },
    "mapping": {
        "interfaces": len(MAP_SUMMARY),
        "required": map_required,
        "registered": map_registered,
        "correct": map_correct,
        "wrong": map_wrong,
        "missing": map_missing,
        "registered_rate": round(map_registered / map_required * 100, 2),
        "correct_rate": round(map_correct / map_required * 100, 2),
        "wrong_rate": round(map_wrong / map_required * 100, 2),
        "missing_rate": round(map_missing / map_required * 100, 2),
        "by_interface": MAP_SUMMARY,
    },
    "lineage": {
        "nodes": len(LINEAGE_NODES),
        "edges": len(LINEAGE_EDGES),
        "normal_edges": edge_counts["正常"],
        "broken_edges": edge_counts["断链"],
        "wrong_edges": edge_counts["错链"],
        "unregistered_edges": edge_counts["未登记"],
        "node_layers": dict(node_layer_counts),
    },
    "repair_cases": {
        "total": len(REPAIR_CASES),
        "by_type": dict(repair_type_counts),
        "by_severity": dict(repair_severity_counts),
        "cases": REPAIR_CASES,
    },
    "cutover": {
        "source_rows": cutover_total_source,
        "initial_rows": cutover_total_initial,
        "initial_missing": cutover_total_missing,
        "initial_extra": cutover_total_extra,
        "initial_mismatch": cutover_total_mismatch,
        "initial_defects": cutover_total_defects,
        "post_rows": cutover_total_post,
        "post_residual": cutover_post_residual,
        "initial_count_completeness_pct": round(cutover_total_initial / cutover_total_source * 100, 2),
        "initial_defect_rate_pct": round(cutover_total_defects / cutover_total_source * 100, 2),
        "objects": [
            dict(object=o, source=s, initial=i, missing=m, extra=e, mismatch=v, post=p)
            for o, s, i, m, e, v, p in CUTOVER_CONTROLS
        ],
    },
    "formula_validation": {
        "formula_cells": formula_total,
        "cached_cells": formula_cached,
        "missing_cache": formula_missing,
        "zero_cache_miss": formula_total == formula_cached,
    },
    "quality_assertions": {
        "order_qty_closed": order_qty_closure == ordered_qty,
        "order_amt_closed": order_amt_closure == ordered_amt,
        "shipment_qty_bridge_zero_residual": ship_net_qty_diff == -missing_ship_qty + over_ship_qty,
        "shipment_amt_bridge_zero_residual": d2(ship_net_amt_diff) == d2(-missing_ship_amt + over_ship_amt),
        "inventory_bridge_zero_residual": inv_ng_total - inv_correct_total == inv_overstatement,
        "cutover_second_pass_zero_residual": cutover_post_residual == 0,
        "mapping_count_closed": map_required == map_registered + map_missing and map_registered == map_correct + map_wrong,
    },
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"attachments written: {len(os.listdir(ATT))}")
print(f"deliverable written: {os.path.basename(DELIVERABLE)}")
print(f"orders={order_count}/{line_count}/{ordered_qty}, ship truth={truth_ship_qty}/¥{truth_ship_amt:.2f}, NG={ng_ship_qty}/¥{ng_ship_amt:.2f}")
print(f"mapping {map_registered}/{map_required} registered, {map_correct}/{map_required} correct; repair cases={len(REPAIR_CASES)}")
print(f"cutover defects={cutover_total_defects}, post residual={cutover_post_residual}; formulas cached={formula_cached}/{formula_total}")
print(f"stats written: {os.path.join(TMP, 'stats.json')}")
