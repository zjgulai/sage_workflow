#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467601473316 核验商品订单状态（售后关联场景，P2 meta_hit=false）。

场景：棉朵BloomBaby（棉朵（上海）母婴科技有限公司）售后关联订单状态核验。
对 2026-02-01~2026-04-01 申请的 36 张退换货/退款售后单，回溯核验其关联商品订单
（72 笔，2026-01-05~2026-03-31 下单）的状态一致性：售后类型与下单时订单状态兼容性、
售后节点时间单调性、退款金额勾稽、售后状态机合法性，以及售后动作
（退货入库/退款到账/换货发出）对订单状态的影响判定与状态冲突识别。
与同波 T3（基础订单状态核验）区隔：本题只做售后关联回溯与冲突识别。

产出：attachments/ 5 份 xlsx + deliverables/ 1 份真实公式+OOXML缓存 xlsx
      + tmp/spec.json + TASK.md + docs/tasks/<tid>.md + tmp/stats.json
"""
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
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467601473316"
TODAY = date.today().isoformat()
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BASE_DATE = date(2026, 4, 5)                 # 核验基准日
ORD_S, ORD_E = date(2026, 1, 5), date(2026, 3, 31)   # 订单下单窗口
CASE_S, CASE_E = date(2026, 2, 1), date(2026, 4, 1)   # 售后申请窗口
AUTO_DONE_DAYS = 15                          # 签收后自动完成天数（口径）
BASE_SERIAL = float((BASE_DATE - date(1899, 12, 30)).days)
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x):
    return f"{float(x)*100:.6f}%"
def dt(y, m, d):
    return date(y, m, d)

# ---------- 领域常量 ----------
CHANNELS = [("TM", "天猫国际"), ("JD", "京东国际"), ("SD", "独立站"), ("YD", "抖音小店")]
CH_NAME = dict(CHANNELS)
ORDER_STATUSES = ["待付款", "待发货", "已发货", "已签收", "已完成", "已取消", "交易关闭"]
OS_PENDING = {"待付款", "待发货", "已发货", "已签收", "已完成"}
CASE_TYPES = ["退货退款", "仅退款", "换货"]
CASE_STATUSES = ["受理中", "审核通过", "退货物流中", "退货已签收", "质检中",
                 "退款执行中", "换货执行中", "已退款", "已完成", "已拒绝"]
INFLIGHT = {"受理中", "审核通过", "退货物流中", "退货已签收", "质检中", "退款执行中", "换货执行中"}
TERMINAL = {"已退款", "已完成", "已拒绝"}
# 各售后类型允许的售后状态
TYPE_STATUSES = {
    "退货退款": ["受理中", "审核通过", "退货物流中", "退货已签收", "质检中", "退款执行中", "已退款", "已拒绝"],
    "仅退款": ["受理中", "审核通过", "退款执行中", "已退款", "已拒绝"],
    "换货": ["受理中", "审核通过", "退货物流中", "退货已签收", "质检中", "换货执行中", "已完成", "已拒绝"],
}
# 各售后类型在申请时允许的订单状态（按节点回溯）
APPLY_OK = {
    "退货退款": {"已发货", "已签收", "已完成"},
    "仅退款": {"待发货", "已发货", "已签收", "已完成"},
    "换货": {"已发货", "已签收", "已完成"},
}
# 售后节点规范顺序（用于时序核验）
NODE_SEQ = ["apply", "approve", "return_ship", "warehouse_in", "qc",
            "refund_exec", "exchange_ship", "refund_arrive", "exchange_arrive", "close"]
NODE_HEAD = {"apply": "申请时间", "approve": "审核时间", "return_ship": "退货发出时间",
             "warehouse_in": "退货入库时间", "qc": "质检时间", "refund_exec": "退款执行时间",
             "exchange_ship": "换货发出时间", "refund_arrive": "退款到账时间",
             "exchange_arrive": "换货签收时间", "close": "售后关闭时间"}
# 各售后状态对应的前沿节点（该状态要求此前全部节点已填、其后为空）
STATUS_FRONTIER = {
    "受理中": "apply", "审核通过": "approve", "退货物流中": "return_ship",
    "退货已签收": "warehouse_in", "质检中": "qc", "退款执行中": "refund_exec",
    "换货执行中": "exchange_ship", "已退款": "refund_arrive", "已完成": "exchange_arrive",
    "已拒绝": "close",
}
# 各类型路径（节点有序子集）
TYPE_PATH = {
    "退货退款": ["apply", "approve", "return_ship", "warehouse_in", "qc", "refund_exec", "refund_arrive"],
    "仅退款": ["apply", "approve", "refund_exec", "refund_arrive"],
    "换货": ["apply", "approve", "return_ship", "warehouse_in", "qc", "exchange_ship", "exchange_arrive"],
}
REASONS = {
    "退货退款": ["质量问题", "尺码不符", "发错商品", "物流破损", "商品与描述不符"],
    "仅退款": ["不想要了", "拍错商品", "效期临期", "价保申请", "少发漏发"],
    "换货": ["尺码不符", "色差异议", "质量轻微瑕疵", "配件缺失"],
}
SKUS = ["NB-DB01", "NB-DB02", "CM-90", "MB-300", "FM-02", "BT-240", "ST-01", "LT-06"]
SKU_PRICE = {"NB-DB01": 69.0, "NB-DB02": 79.0, "CM-90": 399.0, "MB-300": 449.0,
             "FM-02": 329.0, "BT-240": 129.0, "ST-01": 899.0, "LT-06": 49.0}
CH_F = {"TM": 1.0, "JD": 0.98, "SD": 1.05, "YD": 0.92}
# 判定结论（互斥优先级顺序）
VERDICTS = ["孤儿售后单", "订单状态异常", "类型状态不兼容", "售后时间倒挂", "金额超限",
            "售后状态机异常", "售后已退款订单未关闭", "换货完成订单未完成",
            "订单交易关闭缺退款依据", "售后在途订单已终态", "一致"]
CONFLICT_LABELS = [v for v in VERDICTS if v != "一致"]
ADVICE = {
    "孤儿售后单": "核查售后单关联订单号来源：补录订单台账或作废售后单，24小时内闭环",
    "订单状态异常": "先纠正关联订单状态-时间戳矛盾，再复核售后单判定，24小时内完成",
    "类型状态不兼容": "核对售后申请时点订单履约状态，退货/换货类须已发货；不兼容单转人工复核",
    "售后时间倒挂": "按节点规范重排售后时间戳，倒挂节点须有原始单据佐证，48小时内修正",
    "金额超限": "退款金额不得超过订单实付金额，超限部分退回重审，24小时内处理",
    "售后状态机异常": "按售后类型状态机复核节点与状态对应关系，异常单暂停流转待核实",
    "售后已退款订单未关闭": "退款到账后订单应流转交易关闭，触发订单状态回写，24小时内完成",
    "换货完成订单未完成": "换货签收后订单应置已完成，核对履约回写，24小时内完成",
    "订单交易关闭缺退款依据": "交易关闭必须有已退款售后单支撑，缺失时回查关闭来源并补登",
    "售后在途订单已终态": "订单已取消/交易关闭但售后单仍在途，冻结售后流转并人工核查",
    "一致": "状态一致，归档核验结论，无需追加动作",
}

# ============================================================
# 订单状态回溯（Python 镜像，供断言/统计；Excel 侧用嵌套 IF 同规则）
# ============================================================
def backtrace_status(o, T):
    """按订单时间戳回推 T 时刻订单状态；o 为订单 dict。"""
    if o["cancel"] and T >= o["cancel"]:
        return "已取消"
    if not o["pay"] or T < o["pay"]:
        return "待付款"
    if not o["ship"] or T < o["ship"]:
        return "待发货"
    if not o["receive"] or T < o["receive"]:
        return "已发货"
    if not o["finish"] or T < o["finish"]:
        return "已签收"
    return "已完成"


def order_self_ok(o):
    """订单状态-时间戳自洽判定（附件02口径）。"""
    s = o["status"]
    has = lambda k: o[k] is not None
    if s == "待付款":
        return not any(has(k) for k in ("pay", "ship", "receive", "finish", "cancel"))
    if s == "待发货":
        return has("pay") and not any(has(k) for k in ("ship", "receive", "finish", "cancel"))
    if s == "已发货":
        return has("pay") and has("ship") and not any(has(k) for k in ("receive", "finish", "cancel"))
    if s == "已签收":
        return has("pay") and has("ship") and has("receive") and not has("finish") and not has("cancel")
    if s == "已完成":
        return has("pay") and has("ship") and has("receive") and has("finish") and not has("cancel")
    if s == "已取消":
        return has("cancel") and not any(has(k) for k in ("ship", "receive", "finish"))
    if s == "交易关闭":
        return has("pay") and not has("cancel")
    return False


# ============================================================
# 一、商品订单台账生成（72 笔）
# ============================================================
def gen_orders():
    # 状态配额（合计72）：待付款6 待发货10 已发货12 已签收14 已完成19 已取消5 交易关闭6
    quota = (["待付款"] * 6 + ["待发货"] * 10 + ["已发货"] * 12 + ["已签收"] * 14
             + ["已完成"] * 19 + ["已取消"] * 5 + ["交易关闭"] * 6)
    assert len(quota) == 72
    rng = __import__("random").Random(770903)
    statuses = quota[:]
    rng.shuffle(statuses)          # 全局配额精确，渠道交错分布
    orders = []
    seq = {c: 0 for c, _ in CHANNELS}
    for i, st in enumerate(statuses):
        code, cname = CHANNELS[i % 4]          # 每渠道恰18单
        seq[code] += 1
        orders.append(dict(oid=f"{code}2026-{seq[code]:04d}", ch=code, ch_name=cname,
                           status=st, seq=i + 1, order_time=None, pay=None, ship=None,
                           receive=None, finish=None, cancel=None, amount=None,
                           items=0, sku="", case_id="", case_status="",
                           case_status_v="", group=""))
    return orders


def fill_order_times(o, rng):
    """按订单状态生成一致的时间戳（date 级）。"""
    s = o["status"]
    # 下单时间：已完成订单需早到保证 finish<=BASE；已签收需近到未自动完成
    if s == "已完成":
        o["order_time"] = ORD_S + timedelta(days=rng.randrange(0, 62))
        if o["order_time"] > date(2026, 3, 10):
            o["order_time"] = date(2026, 3, 10) - timedelta(days=rng.randrange(0, 20))
    elif s == "已签收":
        # 签收须在 BASE-14 天后（否则早已自动完成）
        recv = BASE_DATE - timedelta(days=rng.randrange(1, AUTO_DONE_DAYS))
        o["receive"] = recv
        o["ship"] = recv - timedelta(days=rng.randrange(1, 6))
        o["pay"] = o["ship"] - timedelta(days=rng.randrange(0, 3))
        o["order_time"] = o["pay"] - timedelta(days=rng.randrange(0, 2))
        if o["order_time"] < ORD_S:
            o["order_time"] = ORD_S
        return o
    elif s == "已发货":
        ship = date(2026, 2, 15) + timedelta(days=rng.randrange(0, 48))
        o["ship"] = ship
        o["pay"] = ship - timedelta(days=rng.randrange(0, 3))
        o["order_time"] = o["pay"] - timedelta(days=rng.randrange(0, 2))
        if o["order_time"] < ORD_S:
            o["order_time"] = ORD_S
        return o
    elif s == "待发货":
        pay = ORD_S + timedelta(days=rng.randrange(0, 80))
        if pay > date(2026, 4, 3):
            pay = date(2026, 4, 3)
        o["pay"] = pay
        o["order_time"] = pay - timedelta(days=rng.randrange(0, 2))
        if o["order_time"] < ORD_S:
            o["order_time"] = ORD_S
        return o
    elif s == "待付款":
        o["order_time"] = ORD_S + timedelta(days=rng.randrange(0, 86))
        if o["order_time"] > date(2026, 4, 4):
            o["order_time"] = date(2026, 4, 4)
        return o
    elif s == "交易关闭":
        # 履约到签收后被退款关闭，或仅退款未发货关闭；付款时间收紧保证售后节点可闭合
        if rng.random() < 0.7:
            recv = date(2026, 2, 10) + timedelta(days=rng.randrange(0, 39))
            if recv > date(2026, 3, 20):
                recv = date(2026, 3, 20)
            o["receive"] = recv
            o["ship"] = recv - timedelta(days=rng.randrange(1, 6))
            o["pay"] = o["ship"] - timedelta(days=rng.randrange(0, 3))
        else:
            pay = date(2026, 2, 15) + timedelta(days=rng.randrange(0, 34))
            if pay > date(2026, 3, 20):
                pay = date(2026, 3, 20)
            o["pay"] = pay
        o["order_time"] = o["pay"] - timedelta(days=rng.randrange(0, 2))
        if o["order_time"] < ORD_S:
            o["order_time"] = ORD_S
        # 少量交易关闭带 finish（完成后退款）
        if o["receive"] and rng.random() < 0.4:
            fin = o["receive"] + timedelta(days=rng.randrange(8, 16))
            if fin <= BASE_DATE:
                o["finish"] = fin
        return o
    # 已取消 / 已完成 走通用链
    o["order_time"] = ORD_S + timedelta(days=rng.randrange(0, 80))
    if o["order_time"] > date(2026, 3, 25):
        o["order_time"] = date(2026, 3, 25)
    if s == "已取消":
        if rng.random() < 0.5:      # 未付款超时取消
            o["cancel"] = o["order_time"] + timedelta(days=rng.randrange(2, 5))
        else:                        # 付款后发货前取消
            o["pay"] = o["order_time"] + timedelta(days=rng.randrange(0, 2))
            o["cancel"] = o["pay"] + timedelta(days=rng.randrange(0, 2))
        if o["cancel"] > BASE_DATE:
            o["cancel"] = BASE_DATE
        return o
    # 已完成
    o["pay"] = o["order_time"] + timedelta(days=rng.randrange(0, 2))
    o["ship"] = o["pay"] + timedelta(days=rng.randrange(0, 3))
    o["receive"] = o["ship"] + timedelta(days=rng.randrange(1, 6))
    o["finish"] = o["receive"] + timedelta(days=rng.randrange(8, 16))
    if o["finish"] > BASE_DATE:
        # 回拨 receive/ship/pay/order 保证 finish<=BASE
        shift = (o["finish"] - BASE_DATE).days + 1
        o["finish"] = BASE_DATE
        o["receive"] = o["finish"] - timedelta(days=rng.randrange(8, 16))
        o["ship"] = o["receive"] - timedelta(days=rng.randrange(1, 6))
        o["pay"] = o["ship"] - timedelta(days=rng.randrange(0, 3))
        o["order_time"] = o["pay"] - timedelta(days=rng.randrange(0, 2))
        if o["order_time"] < ORD_S:
            o["order_time"] = ORD_S
    return o


def fill_order_amount(o, rng):
    items = rng.choice([1, 1, 2, 2, 3])
    sku = rng.choice(SKUS)
    base = SKU_PRICE[sku] * items * CH_F[o["ch"]]
    amt = base * (0.92 + rng.random() * 0.2)
    o["amount"] = float(money(amt))
    o["items"] = items
    o["sku"] = sku
    return o


ORDERS = gen_orders()
for ci, (code, cname) in enumerate(CHANNELS):
    rng = __import__("random").Random(770903 + ci * 977)
    for o in [x for x in ORDERS if x["ch"] == code]:
        fill_order_times(o, rng)
        fill_order_amount(o, rng)
assert len(ORDERS) == 72
for o in ORDERS:
    assert order_self_ok(o) or o["status"] == "交易关闭", (o["oid"], o["status"])
# 交易关闭订单的自洽由 O 列勾稽判定（pay必填、cancel空），自检放宽
CNT_OST = Counter(o["status"] for o in ORDERS)
print("orders by status:", dict(CNT_OST))

# ============================================================
# 二、售后单台账生成（36 张，含 15 张冲突判例 + 1 笔订单级异常）
# ============================================================
# 订单角色索引（按状态挑选）
def pick(status, exclude=()):
    cands = [o for o in ORDERS if o["status"] == status and o["oid"] not in exclude]
    return cands


used = set()
# 各售后深度对应的订单付款时间上限（保证节点可在基准日前闭合）
PB_RT_TERM, PB_RF_TERM, PB_EX_TERM = date(2026, 3, 21), date(2026, 3, 28), date(2026, 3, 23)
PB_REJ, PB_DEEP, PB_SHALLOW = date(2026, 3, 26), date(2026, 3, 26), date(2026, 3, 31)


def pay_limit(ctype, st):
    if st == "已退款":
        return PB_RT_TERM if ctype == "退货退款" else PB_RF_TERM
    if st == "已完成":
        return PB_EX_TERM
    if st == "已拒绝":
        return PB_REJ
    if st in ("退货已签收", "质检中", "退款执行中", "换货执行中"):
        return PB_DEEP
    return PB_SHALLOW


def take(status, tag="", pay_by=None):
    cands = [o for o in ORDERS if o["status"] == status and o["oid"] not in used]
    if pay_by is not None:
        ok = [o for o in cands if (o["pay"] or o["order_time"] or ORD_S) <= pay_by]
        if ok:
            cands = ok
    assert cands, f"no order for {status} {tag} pay_by={pay_by}"
    o = cands[0]
    used.add(o["oid"])
    return o


# ---- 特殊角色订单（预分配） ----
OC = [take("交易关闭", pay_by=PB_RF_TERM) for _ in range(4)]
OC += [take("交易关闭"), take("交易关闭")]     # OC5 在途冲突, OC6 无单异常
O_DONE1 = take("已完成", pay_by=PB_RT_TERM)   # A7 RT已退款未关闭
O_DONE2 = take("已完成", pay_by=PB_RF_TERM)   # A7 RF已退款未关闭
O_DONE3 = take("已完成", pay_by=PB_EX_TERM)   # EX已完成一致
O_DONE4 = take("已完成", pay_by=PB_EX_TERM)   # EX已完成一致
O_DONE5 = take("已完成", pay_by=PB_REJ)       # EX已拒绝
O_RECV1 = take("已签收", pay_by=PB_RF_TERM)   # A7 RF已退款未关闭
O_RECV2 = take("已签收", pay_by=PB_EX_TERM)   # A9 EX已完成订单未完成
O_RECV3 = take("已签收", pay_by=PB_REJ)       # RF已拒绝
O_SHIP1 = take("已发货", pay_by=PB_REJ)       # RT已拒绝
O_SHIP2 = take("已发货", pay_by=PB_DEEP)      # RT退款执行中 A5 金额超限
O_SHIP3 = take("已发货", pay_by=PB_DEEP)      # RT退款执行中 A3a apply<pay
O_SHIP4 = take("已发货", pay_by=PB_SHALLOW)   # 一致 RT退货物流中
O_UNPAY1 = take("待付款")                     # A4 RF类型不兼容
O_WAIT1 = take("待发货", pay_by=PB_DEEP)      # A4 RT类型不兼容（质检中）
# O_CANCEL1：已取消订单中挑一笔「付款后取消」（pay 有值），供 RF 在途冲突
# 需 cancel>pay（留待发货回溯窗口）且 cancel 足够晚（申请窗口内可回溯）
_cancel_paid = [o for o in ORDERS if o["status"] == "已取消" and o["pay"] and o["oid"] not in used]
assert _cancel_paid, "no paid-cancel order"
O_CANCEL1 = max(_cancel_paid, key=lambda x: x["cancel"] or date.min)
if not (O_CANCEL1["cancel"] > O_CANCEL1["pay"]):
    O_CANCEL1["cancel"] = O_CANCEL1["pay"] + timedelta(days=1)
if O_CANCEL1["cancel"] < date(2026, 2, 10):
    _sh = (date(2026, 2, 12) - O_CANCEL1["cancel"]).days
    for _k in ("order_time", "pay", "cancel"):
        O_CANCEL1[_k] += timedelta(days=_sh)
used.add(O_CANCEL1["oid"])
O_BADMILE = take("已完成", pay_by=PB_RT_TERM) # A6 状态机异常
# O_BADORD：已发货单注入 finish（已发货却有完成时间→自洽异常）
_bad = take("已发货")
_bad["finish"] = (_bad["ship"] or _bad["pay"]) + timedelta(days=10)
O_BADORD = _bad
used.add(O_BADORD["oid"])

# ---- 一致售后单（21 张） ----
CASES = []
def add_case(otype, ostatus, order, anomaly=None, **ov):
    CASES.append(dict(type=otype, status=ostatus, order=order, anomaly=anomaly or "", **ov))

add_case("退货退款", "已退款", OC[0])
add_case("退货退款", "已退款", OC[1])
add_case("仅退款", "已退款", OC[2])
add_case("仅退款", "已退款", OC[3])
add_case("换货", "已完成", O_DONE3)
add_case("换货", "已完成", O_DONE4)
add_case("退货退款", "已拒绝", O_SHIP1)
add_case("仅退款", "已拒绝", O_RECV3)
add_case("换货", "已拒绝", O_DONE5)
add_case("退货退款", "受理中", take("已发货", pay_by=PB_SHALLOW))
add_case("退货退款", "审核通过", take("已签收", pay_by=PB_SHALLOW))
add_case("退货退款", "退货物流中", O_SHIP4)
add_case("退货退款", "质检中", take("已完成", pay_by=PB_DEEP))
for st in ("受理中", "审核通过", "退款执行中"):
    if st == "退款执行中":
        add_case("仅退款", st, take("已发货", pay_by=pay_limit("仅退款", st)))
    else:
        add_case("仅退款", st, take("待发货", pay_by=pay_limit("仅退款", st)))
for st in ("受理中", "审核通过", "退货物流中", "质检中", "换货执行中"):
    host = "已发货" if st == "退货物流中" else "已签收"
    add_case("换货", st, take(host, pay_by=pay_limit("换货", st)))

# ---- 冲突售后单（15 张） ----
add_case("退货退款", "退货物流中", OC[4], "A8")          # 在途订单已终态（交易关闭）
add_case("仅退款", "审核通过", O_CANCEL1, "A8")         # 在途订单已终态（已取消）
add_case("仅退款", "受理中", None, "A1")                # 孤儿售后单
add_case("退货退款", "退货物流中", None, "A1")          # 孤儿售后单
add_case("退货退款", "退货已签收", O_BADORD, "A2")      # 关联订单状态异常
add_case("退货退款", "退款执行中", O_SHIP3, "A3")       # 退款执行<质检 时间倒挂
add_case("退货退款", "退货已签收", take("已签收", pay_by=PB_DEEP), "A3N")  # 入库<退货发出
add_case("仅退款", "受理中", O_UNPAY1, "A4")            # 仅退款申请时订单=待付款
add_case("退货退款", "质检中", O_WAIT1, "A4")           # 退货退款申请时订单=待发货
add_case("退货退款", "退款执行中", O_SHIP2, "A5")       # 退款>订单实付
add_case("退货退款", "已退款", O_BADMILE, "A6")         # 已退款但 refund_arrive 缺失
add_case("退货退款", "已退款", O_DONE1, "A7")           # 已退款订单未关闭（已完成）
add_case("仅退款", "已退款", O_RECV1, "A7")             # 已退款订单未关闭（已签收）
add_case("仅退款", "已退款", O_DONE2, "A7")             # 已退款订单未关闭（已完成）
add_case("换货", "已完成", O_RECV2, "A9")               # 换货完成订单未完成（已签收）

assert len(CASES) == 36, len(CASES)
CNT_CST = Counter(c["status"] for c in CASES)
CNT_CTY = Counter(c["type"] for c in CASES)
print("cases by status:", dict(CNT_CST))
print("cases by type:", dict(CNT_CTY))
print("anomalies:", Counter(c["anomaly"] for c in CASES if c["anomaly"]))

# ============================================================
# 三、售后单时间戳与金额生成
# ============================================================
def fit_within_base(nodes):
    """若任一节点晚于基准日，整体前移 apply 并保持节点间隔（下限 CASE_S）。"""
    filled = [n for n in NODE_SEQ if nodes.get(n)]
    if not filled:
        return
    last = max(nodes[n] for n in filled)
    if last <= BASE_DATE:
        return
    gaps = []
    prevd = nodes["apply"]
    for n in filled[1:]:
        gaps.append((nodes[n] - prevd).days)
        prevd = nodes[n]
    shift = (last - BASE_DATE).days
    nodes["apply"] = max(CASE_S, nodes["apply"] - timedelta(days=shift))
    prevd = nodes["apply"]
    for n, g in zip(filled[1:], gaps):
        prevd = prevd + timedelta(days=g)
        nodes[n] = min(prevd, BASE_DATE)


def gen_case_times(case, idx):
    """生成售后单 apply 与各节点时间；返回 dict(node->date|None)。"""
    o = case["order"]
    rng = __import__("random").Random(880000 + idx * 131)
    st = case["status"]
    ctype = case["type"]
    nodes = {n: None for n in NODE_SEQ}
    # apply 窗口：一致单要求回溯状态∈APPLY_OK[type]；冲突单按 anomaly 处理
    if o is None:
        apply_d = CASE_S + timedelta(days=rng.randrange(0, 55))
    else:
        lo = CASE_S
        # 回溯约束：apply 须使 backtrace ∈ APPLY_OK[type]
        ok_dates = []
        d = max(lo, o["pay"] or o["order_time"] or CASE_S)
        while d <= CASE_E:
            if backtrace_status(o, d) in APPLY_OK[ctype]:
                ok_dates.append(d)
            d += timedelta(days=1)
        if case["anomaly"] == "A4":
            # 不兼容：apply 落在不允许状态（待付款/待发货）
            if o["pay"]:
                apply_d = o["pay"] + timedelta(days=rng.randrange(0, 2))  # 待发货窗口
            else:
                apply_d = (o["order_time"] or CASE_S) + timedelta(days=rng.randrange(1, 4))
        elif ok_dates:
            apply_d = ok_dates[rng.randrange(len(ok_dates))]
        else:
            apply_d = max(lo, o["pay"] or o["order_time"] or CASE_S)
            if apply_d > CASE_E:
                apply_d = CASE_E
    nodes["apply"] = apply_d
    # 前沿节点决定应填到哪一级
    frontier = STATUS_FRONTIER[st]
    path = TYPE_PATH[ctype]
    # 已拒绝：填到路径中随机前缀 + close
    if st == "已拒绝":
        k = path.index("approve") + rng.choice([0, 1, 2])
        k = min(k, len(path) - 2)
        fill_nodes = path[1:k + 1]           # approve..某前缀
        prev = apply_d
        for n in fill_nodes:
            gap = {"approve": rng.randrange(0, 2), "return_ship": rng.randrange(1, 4),
                   "warehouse_in": rng.randrange(2, 6), "qc": rng.randrange(0, 2),
                   "refund_exec": rng.randrange(0, 2), "exchange_ship": rng.randrange(1, 4)}.get(n, 1)
            prev = prev + timedelta(days=gap)
            nodes[n] = prev
        nodes["close"] = prev + timedelta(days=rng.randrange(0, 3))
        fit_within_base(nodes)
        return nodes
    # 常规：填到 frontier（含）
    fi = path.index(frontier)
    prev = apply_d
    for n in path[1:fi + 1]:
        gap = {"approve": rng.randrange(0, 2), "return_ship": rng.randrange(1, 4),
               "warehouse_in": rng.randrange(2, 6), "qc": rng.randrange(0, 2),
               "refund_exec": rng.randrange(0, 2), "exchange_ship": rng.randrange(1, 4),
               "refund_arrive": rng.randrange(1, 4), "exchange_arrive": rng.randrange(2, 6)}.get(n, 1)
        prev = prev + timedelta(days=gap)
        nodes[n] = prev
    fit_within_base(nodes)
    return nodes


for i, c in enumerate(CASES):
    c["nodes"] = gen_case_times(c, i)

# ---- A3N 时间倒挂注入：warehouse_in < return_ship ----
for c in CASES:
    if c["anomaly"] == "A3N":
        n = c["nodes"]
        # 让入库时间早于退货发出 2 天
        n["warehouse_in"] = n["return_ship"] - timedelta(days=2)
        # 保证仍 ≥ apply
        if n["warehouse_in"] < n["apply"]:
            n["warehouse_in"] = n["apply"] + timedelta(days=1)
            n["return_ship"] = n["warehouse_in"] + timedelta(days=2)

# ---- A3 时间倒挂注入：退款执行时间早于质检时间（apply 回溯保持兼容） ----
for c in CASES:
    if c["anomaly"] == "A3":
        n = c["nodes"]
        assert n.get("qc") and n.get("refund_exec"), c["cid"]
        n["refund_exec"] = n["qc"] - timedelta(days=1)
        assert n["apply"] < n["refund_exec"] < n["qc"], (c["cid"], n["apply"], n["refund_exec"], n["qc"])

# ---- A6 状态机异常注入：已退款但 refund_arrive 缺失 ----
for c in CASES:
    if c["anomaly"] == "A6":
        c["nodes"]["refund_arrive"] = None
        # refund_exec 保留 → 派生状态=退款执行中 ≠ 已退款

# ---- 金额生成 ----
for i, c in enumerate(CASES):
    o = c["order"]
    ctype = c["type"]
    if ctype == "换货":
        c["refund"] = 0.0
    elif o is None:
        c["refund"] = float(money(199.0 + i * 37))
    else:
        oa = D(str(o["amount"]))
        if c["anomaly"] == "A5":
            c["refund"] = float(money(oa * D("1.20")))       # 超限
        elif ctype == "退货退款":
            c["refund"] = float(money(oa * D("0.85") if i % 3 == 0 else oa))
        else:  # 仅退款：部分/全额混合
            rate = [D("0.30"), D("0.50"), D("0.70"), D("1.00")][i % 4]
            c["refund"] = float(money(oa * rate))
    c["reason"] = REASONS[ctype][i % len(REASONS[ctype])]

# ============================================================
# 四、核验判定（Python 镜像）
# ============================================================
def node_dt(c, n):
    v = c["nodes"].get(n)
    return v


def time_logic_ok(c):
    """时间逻辑：apply>=pay(若有)；节点按规范序单调；全部<=BASE。"""
    n = c["nodes"]
    o = c["order"]
    if o is not None and o["pay"] and n["apply"] < o["pay"]:
        return False
    # 节点单调：每个已填节点 >= 其规范序前驱中最后一个已填节点
    filled = [x for x in NODE_SEQ if n.get(x)]
    pos = {x: i for i, x in enumerate(NODE_SEQ)}
    for i in range(1, len(filled)):
        a, b = filled[i - 1], filled[i]
        if pos[a] < pos[b] and n[b] < n[a]:
            return False
    for x in filled:
        if n[x] > BASE_DATE:
            return False
    return True


def derived_status(c):
    """按节点时间回推售后状态（最新已填节点→状态）。"""
    n = c["nodes"]
    if n.get("close"):
        return "已拒绝"
    if n.get("refund_arrive"):
        return "已退款"
    if n.get("exchange_arrive"):
        return "已完成"
    if n.get("refund_exec"):
        return "退款执行中"
    if n.get("exchange_ship"):
        return "换货执行中"
    if n.get("qc"):
        return "质检中"
    if n.get("warehouse_in"):
        return "退货已签收"
    if n.get("return_ship"):
        return "退货物流中"
    if n.get("approve"):
        return "审核通过"
    return "受理中"


def case_verdict(c, order_by_id):
    """返回 (verdict, detail dict)。与 Excel 公式同规则。"""
    oid = c.get("oid") or (c["order"]["oid"] if c["order"] else "")
    o = order_by_id.get(oid)
    d = dict(order_exists=o is not None)
    if o is None:
        return "孤儿售后单", d
    d["order_self_ok"] = order_self_ok(o)
    if not d["order_self_ok"]:
        return "订单状态异常", d
    # 类型兼容（申请时回溯状态）
    apply_st = backtrace_status(o, c["nodes"]["apply"])
    d["apply_status"] = apply_st
    if apply_st not in APPLY_OK[c["type"]]:
        return "类型状态不兼容", d
    if not time_logic_ok(c):
        return "售后时间倒挂", d
    if float(c["refund"]) > float(o["amount"]) + 1e-9:
        return "金额超限", d
    # 状态机：类型允许集 + 声明状态=节点派生状态
    d["derived"] = derived_status(c)
    if c["status"] not in TYPE_STATUSES[c["type"]] or c["status"] != d["derived"]:
        return "售后状态机异常", d
    # 终态联动
    ost = o["status"]
    st = c["status"]
    if st == "已退款":
        if ost != "交易关闭":
            return "售后已退款订单未关闭", d
    elif st == "已完成":
        if ost != "已完成":
            return "换货完成订单未完成", d
    elif st == "已拒绝":
        if ost == "交易关闭":
            return "订单交易关闭缺退款依据", d
    else:
        if ost in ("已取消", "交易关闭"):
            return "售后在途订单已终态", d
    return "一致", d


# 孤儿单 order_id
ORPHAN_IDS = ["TM2026-9999", "JD2026-9998"]
for i, c in enumerate(CASES):
    c["seq"] = i + 1
    c["cid"] = f"SH2026-{i + 1:04d}"
    if c["order"] is None:
        c["oid"] = ORPHAN_IDS[i % 2]
    else:
        c["oid"] = c["order"]["oid"]

order_by_id = {o["oid"]: o for o in ORDERS}
for c in CASES:
    c["verdict"], c["detail"] = case_verdict(c, order_by_id)
    if c["order"] is not None:
        c["order"]["case_id"] = c["cid"]
        c["order"]["case_status"] = c["status"]

CNT_VERD = Counter(c["verdict"] for c in CASES)
print("verdicts:", dict(CNT_VERD))
for c in CASES:
    if c["anomaly"]:
        print("  ANOM", c["cid"], c["anomaly"], c["type"], c["status"],
              "->", c["verdict"], "| apply=", c["nodes"]["apply"],
              "| apply_st=", c["detail"].get("apply_status"),
              "| oid=", c["oid"], "| order_status=", c["order"]["status"] if c["order"] else None,
              "| pay=", c["order"]["pay"] if c["order"] else None,
              "| cancel=", c["order"]["cancel"] if c["order"] else None,
              "| finish=", c["order"]["finish"] if c["order"] else None)
assert sum(CNT_VERD.values()) == 36
# 一致性：anomaly 标签与 verdict 对应（判定优先级互斥，先命中先定）
EXPECT = {"A1": "孤儿售后单", "A2": "订单状态异常", "A3": "售后时间倒挂",
          "A3N": "售后时间倒挂", "A4": "类型状态不兼容", "A5": "金额超限",
          "A6": "售后状态机异常", "A7": "售后已退款订单未关闭",
          "A8": "售后在途订单已终态", "A9": "换货完成订单未完成"}
for c in CASES:
    if c["anomaly"]:
        assert c["verdict"] == EXPECT[c["anomaly"]], (c["cid"], c["anomaly"], c["type"], c["status"], c["verdict"], c["detail"])
    else:
        assert c["verdict"] == "一致", (c["cid"], c["type"], c["status"], c["verdict"], c["detail"])

# 订单级异常统计
order_anomaly = []
for o in ORDERS:
    ok_self = order_self_ok(o)
    if not ok_self:
        order_anomaly.append((o["oid"], "订单状态异常"))
    if o["status"] == "交易关闭":
        has_refund_case = any(c["oid"] == o["oid"] and c["status"] == "已退款" for c in CASES)
        if not has_refund_case:
            order_anomaly.append((o["oid"], "交易关闭缺退款单"))
print("order anomalies:", order_anomaly)

# ============================================================
# 五、金额勾稽：已退款单均金额命中 ROUND_HALF_UP .xx5 边界
# ============================================================
refunded = [c for c in CASES if c["status"] == "已退款"]
total_refund = sum(D(str(c["refund"])) for c in refunded)
N_REF = len(refunded)
avg_raw = total_refund / D(N_REF)          # 未舍入均值：判 .xx5 边界用原始商
avg_ref = money(avg_raw)                  # 展示/落库用 ROUND_HALF_UP 2dp
print("refunded n=", N_REF, "total=", total_refund, "avg_raw=", avg_raw, "avg=", avg_ref)
# 若未舍入均值非 .xx5（原始商第3位小数=5），微调一张一致退款单 ±0.01 直至命中
if (avg_raw * 1000) % 10 != 5:
    adj = next(c for c in refunded if c["anomaly"] == "" and c["type"] == "退货退款")
    for delta in (D("0.01"), D("-0.01"), D("0.02"), D("-0.02"), D("0.03"), D("-0.03"),
                  D("0.04"), D("-0.04"), D("0.05"), D("-0.05"), D("0.06"), D("-0.06")):
        new_r = money(D(str(adj["refund"])) + delta)
        if new_r <= D(str(adj["order"]["amount"])) and new_r > 0:
            ttotal = total_refund - D(str(adj["refund"])) + new_r
            tavg_raw = ttotal / D(N_REF)
            if (tavg_raw * 1000) % 10 == 5:
                adj["refund"] = float(new_r)
                total_refund = ttotal
                avg_raw = tavg_raw
                avg_ref = money(avg_raw)
                break
assert (avg_raw * 1000) % 10 == 5, f"均值未命中0.005边界: avg_raw={avg_raw}"
print("avg refund tuned: raw=", avg_raw, "display=", avg_ref)

TOTAL_REFUND_ALL = sum(D(str(c["refund"])) for c in CASES)
GRAND_ORDER_AMT = sum(D(str(o["amount"])) for o in ORDERS)
LINKED_AMT = sum(D(str(c["order"]["amount"])) for c in CASES if c["order"])

# ============================================================
# 六、附件01：核验任务总账
# ============================================================
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE = {}
NUM2, PCT6, INT, HRS = '0.00', '0.000000%', '#,##0', '0.00'
DATEF = "yyyy-mm-dd"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
    return c


def table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 30
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws


wb = openpyxl.Workbook(); wb.remove(wb.active)
table(wb, "核验任务总账", f"{ENTITY} · 售后关联订单状态核验任务总账",
      ["项目", "内容"], [
        ["核验主体", f"{COMPANY}（品牌：{ENTITY}）售后运营核验条线"],
        ["核验对象", "退换货与退款售后单台账 36 张 × 关联商品订单台账 72 笔"],
        ["核验窗口-订单", f"{ORD_S.isoformat()} 至 {ORD_E.isoformat()}（下单口径）"],
        ["核验窗口-售后", f"{CASE_S.isoformat()} 至 {CASE_E.isoformat()}（申请口径）"],
        ["核验基准日", BASE_DATE.isoformat()],
        ["订单状态集", "待付款/待发货/已发货/已签收/已完成/已取消/交易关闭 七态"],
        ["售后类型", "退货退款/仅退款/换货 三类"],
        ["售后状态集", "受理中/审核通过/退货物流中/退货已签收/质检中/退款执行中/换货执行中/已退款/已完成/已拒绝 十态"],
        ["关联口径", "售后单与订单一一对应；孤儿售后单单独判定"],
        ["输出", "售后关联订单状态核验底稿.xlsx（8 表，真实公式+缓存）"],
      ], [16, 110])
table(wb, "核验口径总览", f"{ENTITY} · 核验口径总览", ["口径项", "规则", "说明"], [
    ["订单状态机", "待付款→待发货→已发货→已签收→已完成；发货前可取消；售后退款完成置交易关闭",
     "交易关闭为售后退款驱动终态，必须有已退款售后单支撑"],
    ["售后类型-申请状态兼容", "退货退款/换货：申请时订单须为已发货/已签收/已完成；仅退款：另允许待发货",
     "按订单时间戳回溯申请时点状态判定"],
    ["售后状态机", "各类型节点路径见附件02；声明状态须等于节点时间回推状态",
     "退货退款/仅退款终态为已退款；换货终态为已完成；三类共用已拒绝"],
    ["售后动作-订单影响", "退款到账→订单应交易关闭；换货签收→订单应已完成；售后在途→订单不得已取消/交易关闭",
     "退货入库不改变订单主状态"],
    ["金额勾稽", "售后退款金额≤订单实付金额；换货退款金额=0", "部分退款按实付比例，ROUND_HALF_UP 2位"],
    ["统计闭合", "售后单数=类型合计=状态合计=结论合计；订单数=有售后+无售后",
     "所有勾稽差必须为0"],
    ["精度口径", "金额 Decimal+ROUND_HALF_UP 2位；比例保留6位小数", "日期为 date 级"],
], [18, 66, 60])
wb.save(os.path.join(ATT, "附件01_售后关联订单状态核验任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02：订单与售后状态机规范
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
ost_rows = [
    ["待付款", "订单已创建未支付", "仅下单时间", "无"],
    ["待发货", "已支付待仓库发货", "付款时间", "发货时间"],
    ["已发货", "已交承运商在途", "发货时间", "签收时间"],
    ["已签收", "顾客已签收，待自动完成", "签收时间", f"完成时间（签收后{AUTO_DONE_DAYS}天自动完成）"],
    ["已完成", "订单履约完成", "完成时间", "售后申请截止参考"],
    ["已取消", "发货前取消（未付款超时/付款后取消）", "取消时间", "发货时间必须为空"],
    ["交易关闭", "售后退款完成驱动关闭", "须有已退款售后单", "退款到账时间"],
]
table(wb, "订单状态机", f"{ENTITY} · 商品订单状态机规范",
      ["订单状态", "定义", "必备时间戳", "说明"], ost_rows, [12, 40, 30, 44])
cs_rows = []
for t in CASE_TYPES:
    cs_rows.append([t, "、".join(TYPE_STATUSES[t]), "、".join(TYPE_PATH[t]),
                    {"退货退款": "退回实物退款", "仅退款": "未发货/无需退货直接退款", "换货": "退回后换发同价商品"}[t]])
table(wb, "售后类型与状态机", f"{ENTITY} · 售后类型与状态机规范",
      ["售后类型", "允许售后状态", "节点路径", "业务含义"], cs_rows, [12, 60, 70, 30])
impact_rows = [
    ["退货入库（退货已签收）", "订单主状态不变", "退货商品回库质检，订单仍处售后流程"],
    ["退款到账（已退款）", "订单→交易关闭", "全额退款完成，订单终态关闭"],
    ["换货发出（换货执行中）", "订单主状态不变", "换货件在途，订单保持原履约状态"],
    ["换货签收（已完成）", "订单→已完成", "换货履约完成，订单置完成"],
    ["售后拒绝（已拒绝）", "订单状态不受影响", "订单按原履约状态继续"],
    ["售后在途（受理中~执行中）", "订单不得已取消/交易关闭", "订单终态会使在途售后失去履约基础"],
]
table(wb, "售后动作影响矩阵", f"{ENTITY} · 售后动作对订单状态影响矩阵",
      ["售后动作/节点", "订单状态影响", "判定说明"], impact_rows, [22, 26, 70])
cf_rows = [
    ["孤儿售后单", "售后单关联订单号在订单台账不存在", "数据完整性"],
    ["订单状态异常", "关联订单状态与其时间戳矛盾（如已发货却有完成时间）", "订单回溯"],
    ["类型状态不兼容", "售后申请时回溯订单状态不在该类型允许集", "申请兼容"],
    ["售后时间倒挂", "申请早于付款，或节点时间非单调/晚于基准日", "时间逻辑"],
    ["金额超限", "售后退款金额>订单实付金额", "金额勾稽"],
    ["售后状态机异常", "声明售后状态不在类型允许集，或≠节点回推状态", "状态机"],
    ["售后已退款订单未关闭", "售后单已退款但订单未置交易关闭", "终态联动"],
    ["换货完成订单未完成", "换货售后单已完成但订单未置已完成", "终态联动"],
    ["订单交易关闭缺退款依据", "订单交易关闭但关联售后单非已退款（含无单）", "终态联动"],
    ["售后在途订单已终态", "售后单在途但订单已取消/交易关闭", "终态联动"],
]
table(wb, "冲突类型定义", f"{ENTITY} · 状态冲突类型定义", ["冲突类型", "判定条件", "类别"], cf_rows, [24, 70, 14])
wb.save(os.path.join(ATT, "附件02_订单与售后状态机规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03：商品订单台账
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
ord_rows = []
for o in ORDERS:
    ord_rows.append([o["oid"], o["ch_name"], o["order_time"], o["pay"], o["ship"],
                     o["receive"], o["finish"], o["cancel"], o["status"],
                     o["amount"], o["items"], o["sku"], o["case_id"] or "—"])
table(wb, "订单明细", f"{ENTITY} · 商品订单台账（{ORD_S}~{ORD_E}，{len(ORDERS)}笔）",
      ["订单号", "渠道", "下单时间", "付款时间", "发货时间", "签收时间", "完成时间",
       "取消时间", "订单状态", "订单实付金额(元)", "商品件数", "主商品SKU", "关联售后单号"],
      ord_rows, [14, 12, 12, 12, 12, 12, 12, 12, 10, 14, 10, 11, 14],
      {3: DATEF, 4: DATEF, 5: DATEF, 6: DATEF, 7: DATEF, 8: DATEF, 10: NUM2},
      ["口径：时间戳为 date 级；交易关闭由售后退款驱动，时间戳保留履约链；"
       "关联售后单号为本期在册售后单，— 表示无售后。"])
table(wb, "字段口径", f"{ENTITY} · 订单台账字段口径", ["字段", "口径说明"], [
    ["订单号", "渠道前缀+年份+流水，全局唯一"],
    ["渠道", "天猫国际/京东国际/独立站/抖音小店 四渠道"],
    ["下单/付款/发货/签收/完成/取消时间", "订单生命周期时间戳，date 级；未发生节点为空"],
    ["订单状态", "七态互斥；交易关闭须由已退款售后单驱动"],
    ["订单实付金额", "含税实付金额（元），2位小数，Decimal+ROUND_HALF_UP"],
    ["商品件数/主商品SKU", "件数与主销SKU编码（品牌SKU族）"],
    ["关联售后单号", "本期售后台账中关联本订单的售后单号，一单至多一单"],
], [18, 100])
wb.save(os.path.join(ATT, "附件03_商品订单台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04：退换货退款售后单台账
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
case_rows = []
for c in CASES:
    n = c["nodes"]
    case_rows.append([c["cid"], c["oid"], c["type"], c["status"], n["apply"], n["approve"],
                      n["return_ship"], n["warehouse_in"], n["qc"], n["refund_exec"],
                      n["refund_arrive"], n["exchange_ship"], n["exchange_arrive"],
                      n["close"], c["refund"], c["reason"]])
table(wb, "售后单明细", f"{ENTITY} · 退换货与退款售后单台账（{CASE_S}~{CASE_E}申请，{len(CASES)}张）",
      ["售后单号", "关联订单号", "售后类型", "售后状态", "申请时间", "审核时间",
       "退货发出时间", "退货入库时间", "质检时间", "退款执行时间", "退款到账时间",
       "换货发出时间", "换货签收时间", "售后关闭时间", "退款金额(元)", "售后原因"],
      case_rows, [13, 14, 10, 10, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 13, 14],
      {5: DATEF, 6: DATEF, 7: DATEF, 8: DATEF, 9: DATEF, 10: DATEF, 11: DATEF,
       12: DATEF, 13: DATEF, 14: DATEF, 15: NUM2},
      ["口径：节点时间为 date 级，未到节点为空；退款金额为申请退款金额（元），"
       "换货单为0；退货入库=退货已签收节点。"])
table(wb, "字段口径", f"{ENTITY} · 售后单台账字段口径", ["字段", "口径说明"], [
    ["售后单号", "售后单唯一编号 SH2026-XXXX"],
    ["关联订单号", "对应商品订单号；孤儿单指向台账外订单号"],
    ["售后类型", "退货退款/仅退款/换货"],
    ["售后状态", "十态互斥；终态为已退款/已完成/已拒绝"],
    ["申请~关闭时间", "售后生命周期节点时间戳，按类型路径填充"],
    ["退款金额", "本次售后申请退款金额；换货为0元（差价另计）"],
    ["售后原因", "顾客申请原因分类"],
], [18, 100])
wb.save(os.path.join(ATT, "附件04_退换货退款售后单台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05：核验规则与判定矩阵
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
table(wb, "核验规则", f"{ENTITY} · 售后关联订单状态核验规则", ["规则", "内容", "判定"], [
    ["R1 订单存在性", "售后单关联订单号必须在订单台账存在", "缺失→孤儿售后单"],
    ["R2 订单状态自洽", "订单状态与其生命周期时间戳一致（七态口径）", "矛盾→订单状态异常"],
    ["R3 类型兼容", "按申请时间回溯订单状态，须在售后类型允许集", "不允许→类型状态不兼容"],
    ["R4 时间逻辑", "申请≥付款；节点按规范序单调；全部节点≤核验基准日", "违例→售后时间倒挂"],
    ["R5 金额勾稽", "退款金额≤订单实付金额", "超限→金额超限"],
    ["R6 状态机", "声明售后状态∈类型允许集 且 =节点时间回推状态", "不符→售后状态机异常"],
    ["R7 终态联动", "已退款→订单交易关闭；已完成→订单已完成；已拒绝→订单非交易关闭；在途→订单非已取消/交易关闭", "不符→对应冲突"],
    ["判定优先级", "孤儿→订单异常→类型兼容→时间→金额→状态机→联动", "互斥，先命中先定"],
], [16, 90, 30])
table(wb, "判定矩阵", f"{ENTITY} · 核验判定矩阵", ["核验项", "通过条件", "失败判定"], [
    ["订单存在", "COUNTIF订单台账订单号>0", "孤儿售后单"],
    ["订单自洽", "订单状态-时间戳规则全满足", "订单状态异常"],
    ["类型兼容", "回溯申请状态∈{退货退款/换货:已发货,已签收,已完成;仅退款:+待发货}", "类型状态不兼容"],
    ["时间逻辑", "apply≥pay；节点单调；≤2026-04-05", "售后时间倒挂"],
    ["金额勾稽", "refund≤order_amount", "金额超限"],
    ["状态机", "status∈TYPE_STATUSES[type] 且 status=derived_status", "售后状态机异常"],
    ["终态联动", "见R7映射", "四类联动冲突"],
], [14, 90, 24])
table(wb, "闭合校验口径", f"{ENTITY} · 统计闭合与核验口径", ["项目", "口径", "闭合要求"], [
    ["售后单覆盖", "售后台账全量36张", "逐项判定行数=36"],
    ["类型闭合", "退货退款+仅退款+换货=售后单总数", "差异=0"],
    ["状态闭合", "十态分布互斥", "合计=售后单总数"],
    ["结论闭合", "十一类判定互斥", "合计=售后单总数"],
    ["订单闭合", "有售后订单+无售后订单=订单总数72", "差异=0"],
    ["退款勾稽", "退款金额合计=类型分项合计=状态分项合计", "差异=0.00元"],
    ["交易关闭勾稽", "交易关闭订单=已退款售后单对应订单（去重）+异常项", "差异=0"],
    ["精度", "金额2位小数、比例6位小数、日期date级", "无浮点尾差"],
], [18, 56, 50])
table(wb, "边界判例", f"{ENTITY} · 边界判例清单", ["判例", "说明"], [
    ["申请=付款同日", "apply_date=pay_date，时序判定为通过（含本数）"],
    ["全额退款", "退货退款 refund=订单实付，金额勾稽为一致（含本数）"],
    ["最小超限", "refund=订单实付+0.01，金额超限判例"],
    ["零退款", "换货单 refund=0.00，不参与超限判定"],
    ["签收当日申请", "apply=receive_date，回溯状态=已签收属兼容边界"],
    ["0.005舍入", "已退款单均金额按ROUND_HALF_UP保留2位，恰命中x.xx5"],
    ["在途临界", "核验基准日2026-04-05，节点≤基准日为有效"],
], [18, 100])
wb.save(os.path.join(ATT, "附件05_售后关联核验规则与判定矩阵.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：售后关联订单状态核验底稿（真实公式+缓存）
# ============================================================
# 工作表布局
# S1 核验结论总览 / S2 订单状态回溯核验 / S3 售后单逐项核验 / S4 状态冲突清单
# S5 类型与状态分布 / S6 分布矩阵 / S7 核验口径与规则 / S8 统计与核验
CACHE.clear()
wb = openpyxl.Workbook(); wb.remove(wb.active)
OSHEET = "订单状态回溯核验"
CSHEET = "售后单逐项核验"

# ---- 订单状态回溯核验（72行） ----
ws_o = wb.create_sheet(OSHEET)
oh = ["订单号", "渠道", "下单时间", "付款时间", "发货时间", "签收时间", "完成时间", "取消时间",
      "订单状态", "订单实付金额(元)", "商品件数", "主商品SKU", "关联售后单号",
      "状态-时间戳自洽判定", "交易关闭勾稽判定", "订单综合判定",
      "关联售后状态", "售后关联分组"]
ws_o.cell(1, 1, f"{ENTITY} · 商品订单状态回溯核验（{len(ORDERS)}笔）").font = TF
ws_o.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(oh))
for j, h in enumerate(oh, 1):
    put(ws_o, 3, j, h, bold=True, fill=HDR)
ws_o.row_dimensions[3].height = 30
OR0, OR1 = 4, 3 + len(ORDERS)          # 4..75
CR0, CR1 = 4, 3 + len(CASES)          # 4..39
OS = f"'{OSHEET}'"
CS = f"'{CSHEET}'"


def order_group(o):
    if not o["case_id"]:
        return "无售后"
    return "售后在途" if o["case_status"] in INFLIGHT else o["case_status"]
# 自洽判定公式（嵌套IF，七态）
def self_ok_f(r):
    I, D_, E, F, G, H = f"I{r}", f"D{r}", f"E{r}", f"F{r}", f"G{r}", f"H{r}"
    return (f'=IF({I}="待付款",IF(AND({D_}="",{E}="",{F}="",{G}="",{H}=""),"一致","异常"),'
            f'IF({I}="待发货",IF(AND({D_}<>"",{E}="",{F}="",{G}="",{H}=""),"一致","异常"),'
            f'IF({I}="已发货",IF(AND({D_}<>"",{E}<>"",{F}="",{G}="",{H}=""),"一致","异常"),'
            f'IF({I}="已签收",IF(AND({D_}<>"",{E}<>"",{F}<>"",{G}="",{H}=""),"一致","异常"),'
            f'IF({I}="已完成",IF(AND({D_}<>"",{E}<>"",{F}<>"",{G}<>"",{H}=""),"一致","异常"),'
            f'IF({I}="已取消",IF(AND({E}="",{F}="",{G}="",{H}<>""),"一致","异常"),'
            f'IF({I}="交易关闭",IF(AND({D_}<>"",{H}=""),"一致","异常"),"未知状态")))))))')
for i, o in enumerate(ORDERS):
    r = OR0 + i
    lits = [o["oid"], o["ch_name"], o["order_time"], o["pay"], o["ship"], o["receive"],
            o["finish"], o["cancel"], o["status"], o["amount"], o["items"], o["sku"],
            o["case_id"] or "—"]
    for j, v in enumerate(lits, 1):
        put(ws_o, r, j, v, fmt=DATEF if j in (3, 4, 5, 6, 7, 8) else (NUM2 if j == 10 else INT if j == 11 else None))
    put(ws_o, r, 14, (self_ok_f(r), "一致" if order_self_ok(o) else "异常"))
    # 交易关闭勾稽：交易关闭须有已退款售后单
    f_close = (f'=IF(I{r}="交易关闭",'
               f'IF(COUNTIFS({CS}!$B${CR0}:$B${CR1},A{r},{CS}!$D${CR0}:$D${CR1},"已退款")>0,"一致","冲突-关闭缺退款单"),'
               f'"不适用")')
    exp_close = "不适用"
    if o["status"] == "交易关闭":
        has_ref = any(c["oid"] == o["oid"] and c["status"] == "已退款" for c in CASES)
        exp_close = "一致" if has_ref else "冲突-关闭缺退款单"
    put(ws_o, r, 15, (f_close, exp_close))
    put(ws_o, r, 16, (f'=IF(OR(N{r}="异常",O{r}="冲突-关闭缺退款单"),"异常","一致")',
                      "异常" if (not order_self_ok(o) or exp_close.startswith("冲突")) else "一致"))
    # Q 关联售后状态（按售后单号回查）、R 售后关联分组（在途/终态/无售后）
    exp_q = o["case_status"] if o["case_id"] else "无售后"
    exp_r = order_group(o)
    put(ws_o, r, 17, (f'=IF(M{r}="—","无售后",IFERROR(VLOOKUP(M{r},{CS}!$A${CR0}:$D${CR1},4,FALSE),"无售后"))', exp_q))
    put(ws_o, r, 18, (f'=IF(Q{r}="无售后","无售后",IF(OR(Q{r}="受理中",Q{r}="审核通过",Q{r}="退货物流中",Q{r}="退货已签收",Q{r}="质检中",Q{r}="退款执行中",Q{r}="换货执行中"),"售后在途",Q{r}))', exp_r))
autowidth(ws_o, [14, 12, 12, 12, 12, 12, 12, 12, 10, 14, 10, 11, 14, 16, 18, 12, 12, 12])
wrap_all(ws_o, 1); ws_o.freeze_panes = "A4"
print("order sheet done")

# ---- 售后单逐项核验（36行） ----
ws_c = wb.create_sheet(CSHEET)
ch = ["售后单号", "关联订单号", "售后类型", "售后状态", "申请时间", "审核时间", "退货发出时间",
      "退货入库时间", "质检时间", "退款执行时间", "退款到账时间", "换货发出时间", "换货签收时间",
      "售后关闭时间", "退款金额(元)", "退款原因",
      "订单实付金额", "订单当前状态", "订单付款时间", "订单发货时间", "订单签收时间",
      "订单完成时间", "订单取消时间", "订单自洽判定", "订单存在判定",
      "申请时订单状态", "类型兼容判定", "时间逻辑判定", "金额勾稽判定", "派生售后状态",
      "状态机判定", "终态联动判定", "综合结论", "是否冲突", "处置建议"]
ws_c.cell(1, 1, f"{ENTITY} · 售后单逐项核验（{len(CASES)}张）").font = TF
ws_c.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1):
    put(ws_c, 3, j, h, bold=True, fill=HDR)
ws_c.row_dimensions[3].height = 42
ORD_V = f"{OS}!$A$4:$P${OR1}"
# 列号速查（case sheet）
C_CID, C_OID, C_TYP, C_ST = "A", "B", "C", "D"
C_AP, C_APR, C_RS, C_WI, C_QC, C_RE, C_RA, C_XS, C_XA, C_CL = "E", "F", "G", "H", "I", "J", "K", "L", "M", "N"
C_RF, C_RSN = "O", "P"
# VLOOKUP 列：订单号→金额10 状态9 付款4 发货5 签收6 完成7 取消8 自洽14
# 日期列经 0 归一：VLOOKUP 命中空单元格返回 0 → 转 ""（真实日期序列号恒>0）
VL = lambda col_idx, r: f'=IFERROR(VLOOKUP(${C_OID}{r},{ORD_V},{col_idx},FALSE),"")'
VLD = lambda col_idx, r: (f'=IF(IFERROR(VLOOKUP(${C_OID}{r},{ORD_V},{col_idx},FALSE),0)=0,"",'
                        f'IFERROR(VLOOKUP(${C_OID}{r},{ORD_V},{col_idx},FALSE),0))')

def dco(ref):
    return f'IF({ref}="",{BASE_SERIAL:.0f},{ref})'
def nco(ref):
    return f'IF({ref}="",0,{ref})'
def ge(a, b):
    return f'IF(OR({a}="",{b}=""),TRUE,IF({a}="",0,{a})>=IF({b}="",0,{b}))'

# apply_status 回溯公式（E=apply,S=pay,T=ship,U=receive,V=finish,W=cancel）
def apply_status_f(r):
    E, S, T, U, V, W = f"{C_AP}{r}", f"S{r}", f"T{r}", f"U{r}", f"V{r}", f"W{r}"
    # 取消优先（含未付款超时取消）：W=""→dco→+inf→条件假；T=""且未取消已付款→待发货
    return (f'=IF({E}>={dco(W)},"已取消",'
            f'IF({E}<{dco(S)},"待付款",'
            f'IF({T}="","待发货",'
            f'IF({E}<{dco(T)},"待发货",'
            f'IF({U}="","已发货",'
            f'IF({E}<{dco(U)},"已发货",'
            f'IF({V}="","已签收",'
            f'IF({E}<{dco(V)},"已签收","已完成"))))))))')

# 时间逻辑：apply>=pay + 节点相邻对 + close>=各前驱 + 全部<=BASE
def time_logic_f(r):
    E = f"{C_AP}{r}"
    S = f"S{r}"
    conds = [f'IF({S}="",TRUE,{E}>={nco(S)})']
    # 相邻节点对（canonical）：approve>=apply, rs>=approve, wi>=rs, qc>=wi,
    # refund_exec>=qc & >=approve, exchange_ship>=qc, refund_arrive>=refund_exec,
    # exchange_arrive>=exchange_ship, close>=refund_arrive/exchange_ship/refund_exec/exchange_ship/apply
    pairs = [("F", "E"), ("G", "F"), ("H", "G"), ("I", "H"), ("J", "I"), ("J", "F"),
             ("L", "I"), ("K", "J"), ("M", "L"),
             ("N", "E"), ("N", "F"), ("N", "G"), ("N", "H"), ("N", "I"),
             ("N", "J"), ("N", "L"), ("N", "K"), ("N", "M")]
    for a, b in pairs:
        conds.append(ge(f"{a}{r}", f"{b}{r}"))
    # 全部节点 <= BASE
    for col in ["E", "F", "G", "H", "I", "J", "K", "L", "M", "N"]:
        conds.append(f'IF({col}{r}="",TRUE,IF({col}{r}="",0,{col}{r})<={BASE_SERIAL:.0f})')
    return "=IF(AND(" + ",".join(conds) + '),"正常","倒挂")'

# 派生售后状态（节点最新优先）
def derived_f(r):
    return (f'=IF({C_CL}{r}<>"","已拒绝",'
            f'IF({C_RA}{r}<>"","已退款",'
            f'IF({C_XA}{r}<>"","已完成",'
            f'IF({C_RE}{r}<>"","退款执行中",'
            f'IF({C_XS}{r}<>"","换货执行中",'
            f'IF({C_QC}{r}<>"","质检中",'
            f'IF({C_WI}{r}<>"","退货已签收",'
            f'IF({C_RS}{r}<>"","退货物流中",'
            f'IF({C_APR}{r}<>"","审核通过","受理中")))))))))')

# 类型允许集
def type_ok_f(r):
    C, Dd = f"{C_TYP}{r}", f"{C_ST}{r}"
    rt = '"受理中","审核通过","退货物流中","退货已签收","质检中","退款执行中","已退款","已拒绝"'
    rf = '"受理中","审核通过","退款执行中","已退款","已拒绝"'
    ex = '"受理中","审核通过","退货物流中","退货已签收","质检中","换货执行中","已完成","已拒绝"'
    return (f'=IF(OR(AND({C}="退货退款",OR({Dd}={rt.replace(",", ",") })),'
            f'AND({C}="仅退款",OR({Dd}={rf})),'
            f'AND({C}="换货",OR({Dd}={ex}))),TRUE,FALSE)')
# 上面拼接太绕，改为显式
def type_ok_f2(r):
    C, Dd = f"{C_TYP}{r}", f"{C_ST}{r}"
    rt = ",".join(f'{Dd}="{s}"' for s in TYPE_STATUSES["退货退款"])
    rf = ",".join(f'{Dd}="{s}"' for s in TYPE_STATUSES["仅退款"])
    ex = ",".join(f'{Dd}="{s}"' for s in TYPE_STATUSES["换货"])
    return (f'=IF(OR(AND({C}="退货退款",OR({rt})),AND({C}="仅退款",OR({rf})),'
            f'AND({C}="换货",OR({ex}))),TRUE,FALSE)')

# 类型兼容（Z=apply_status）
def compat_f(r):
    Z, C = f"Z{r}", f"{C_TYP}{r}"
    return (f'=IF(OR(AND({C}="退货退款",OR({Z}="已发货",{Z}="已签收",{Z}="已完成")),'
            f'AND({C}="仅退款",OR({Z}="待发货",{Z}="已发货",{Z}="已签收",{Z}="已完成")),'
            f'AND({C}="换货",OR({Z}="已发货",{Z}="已签收",{Z}="已完成"))),"兼容","不兼容")')

# 金额勾稽
def amt_f(r):
    Q, O = f"Q{r}", f"{C_RF}{r}"
    return f'=IF({Q}="","—",IF({O}<={nco(Q)},"一致","超限"))'

# 状态机判定 = 类型允许集 AND 声明=派生
def statem_f(r):
    Dd, AD = f"{C_ST}{r}", f"AD{r}"
    return f'=IF(AND({type_ok_f2(r)[1:]},{Dd}={AD}),"合法","异常")'

# 终态联动
def linkage_f(r):
    C, Dd, R, Y = f"{C_TYP}{r}", f"{C_ST}{r}", f"R{r}", f"Y{r}"
    return (f'=IF({Y}="缺失","—",'
            f'IF({Dd}="已退款",IF({R}="交易关闭","一致","售后已退款订单未关闭"),'
            f'IF({Dd}="已完成",IF({R}="已完成","一致","换货完成订单未完成"),'
            f'IF({Dd}="已拒绝",IF({R}="交易关闭","订单交易关闭缺退款依据","一致"),'
            f'IF(OR({R}="已取消",{R}="交易关闭"),"售后在途订单已终态","一致")))))')

# 综合结论
def verdict_f(r):
    return (f'=IF(Y{r}="缺失","孤儿售后单",'
            f'IF(X{r}="异常","订单状态异常",'
            f'IF(AA{r}="不兼容","类型状态不兼容",'
            f'IF(AB{r}="倒挂","售后时间倒挂",'
            f'IF(AC{r}="超限","金额超限",'
            f'IF(AE{r}="异常","售后状态机异常",'
            f'IF(AF{r}="一致","一致",AF{r})))))))')

# Python 侧期望值（与公式同规则，来自 case_verdict）
for i, c in enumerate(CASES):
    r = CR0 + i
    n = c["nodes"]
    o = c["order"]
    lits = [c["cid"], c["oid"], c["type"], c["status"], n["apply"], n["approve"],
            n["return_ship"], n["warehouse_in"], n["qc"], n["refund_exec"],
            n["refund_arrive"], n["exchange_ship"], n["exchange_arrive"], n["close"],
            c["refund"], c["reason"]]
    fmts = {j: DATEF for j in range(5, 15)}
    fmts[15] = NUM2
    for j, v in enumerate(lits, 1):
        put(ws_c, r, j, v, fmt=fmts.get(j))
    # Q-W VLOOKUP 订单字段（日期列用 VLD 做 0→"" 归一）
    vlook = [
        (VL(10, r), float(o["amount"]) if o else ""),          # Q 实付
        (VL(9, r), o["status"] if o else ""),                  # R 状态
        (VLD(4, r), o["pay"] if o else ""),                    # S 付款
        (VLD(5, r), o["ship"] if o else ""),                   # T 发货
        (VLD(6, r), o["receive"] if o else ""),                # U 签收
        (VLD(7, r), o["finish"] if o else ""),                 # V 完成
        (VLD(8, r), o["cancel"] if o else ""),                 # W 取消
        (VL(14, r), "一致" if (o and order_self_ok(o)) else ("异常" if o else "")),  # X 自洽
    ]
    for j, (f, exp) in enumerate(vlook, 17):
        fmt = NUM2 if j == 17 else (DATEF if j in (19, 20, 21, 22, 23) else None)
        put(ws_c, r, j, (f, exp), fmt=fmt)
    # Y 订单存在
    put(ws_c, r, 25, (f'=IF(COUNTIF({OS}!$A${OR0}:$A${OR1},B{r})>0,"存在","缺失")',
                      "存在" if o else "缺失"))
    # Z apply_status
    exp_z = backtrace_status(o, n["apply"]) if o else "待付款"
    put(ws_c, r, 26, (apply_status_f(r), exp_z))
    # AA 兼容
    exp_aa = "—" if not o else ("兼容" if exp_z in APPLY_OK[c["type"]] else "不兼容")
    put(ws_c, r, 27, (compat_f(r), exp_aa if o else "不兼容"))
    # AB 时间逻辑
    exp_ab = "倒挂" if (o and c["verdict"] == "售后时间倒挂") else "正常"
    # 注意：兼容/孤儿单的 AB 仍按公式真实计算——用 Python time_logic_ok 判定
    exp_ab = ("倒挂" if (o and not time_logic_ok(c)) else "正常") if o else "正常"
    put(ws_c, r, 28, (time_logic_f(r), exp_ab))
    # AC 金额
    exp_ac = "—" if not o else ("超限" if float(c["refund"]) > float(o["amount"]) + 1e-9 else "一致")
    put(ws_c, r, 29, (amt_f(r), exp_ac))
    # AD 派生状态
    put(ws_c, r, 30, (derived_f(r), derived_status(c)))
    # AE 状态机
    exp_ae = "异常" if (c["status"] not in TYPE_STATUSES[c["type"]] or c["status"] != derived_status(c)) else "合法"
    put(ws_c, r, 31, (statem_f(r), exp_ae))
    # AF 联动（组件级判定，独立于综合结论——与 linkage_f 同规则镜像）
    if not o:
        exp_af = "—"
    else:
        _ost, _st = o["status"], c["status"]
        if _st == "已退款":
            exp_af = "一致" if _ost == "交易关闭" else "售后已退款订单未关闭"
        elif _st == "已完成":
            exp_af = "一致" if _ost == "已完成" else "换货完成订单未完成"
        elif _st == "已拒绝":
            exp_af = "订单交易关闭缺退款依据" if _ost == "交易关闭" else "一致"
        else:
            exp_af = "售后在途订单已终态" if _ost in ("已取消", "交易关闭") else "一致"
    put(ws_c, r, 32, (linkage_f(r), exp_af))
    # AG 综合结论
    put(ws_c, r, 33, (verdict_f(r), c["verdict"]))
    # AH 是否冲突
    put(ws_c, r, 34, (f'=IF(AG{r}="一致","否","是")', "否" if c["verdict"] == "一致" else "是"))
    # AI 处置建议（字面量）
    put(ws_c, r, 35, ADVICE[c["verdict"]])
autowidth(ws_c, [12, 14, 9, 9, 11, 11, 11, 11, 10, 11, 11, 11, 11, 11, 12, 12,
                 12, 10, 11, 11, 11, 11, 11, 12, 10, 12, 10, 10, 10, 11, 10, 16, 18, 9, 60])
wrap_all(ws_c, 1); ws_c.freeze_panes = "A4"
print("case sheet done")

# ---- 状态冲突清单 ----
ws_k = wb.create_sheet("状态冲突清单")
ws_k.cell(1, 1, f"{ENTITY} · 状态冲突清单（判定≠一致的售后单+订单级异常）").font = TF
ws_k.merge_cells("A1:I1")
kh = ["售后单号/订单号", "对象类型", "关联订单号", "售后类型/订单状态", "售后状态/判定",
      "冲突类型", "关键证据", "处置建议", "责任时限"]
for j, h in enumerate(kh, 1):
    put(ws_k, 3, j, h, bold=True, fill=HDR)
ws_k.row_dimensions[3].height = 30
conf_cases = [c for c in CASES if c["verdict"] != "一致"]
kr = 4
for c in conf_cases:
    o = c["order"]
    ev = ""
    if c["verdict"] == "孤儿售后单":
        ev = f"订单号{c['oid']}不在订单台账"
    elif c["verdict"] == "订单状态异常":
        ev = f"订单{o['oid']}状态{c['detail'].get('ost','')}与时间戳矛盾"
    elif c["verdict"] == "类型状态不兼容":
        ev = f"申请时回溯订单状态={c['detail'].get('apply_status','')}"
    elif c["verdict"] == "售后时间倒挂":
        ev = "节点时间非单调或早于付款/晚于基准日"
    elif c["verdict"] == "金额超限":
        ev = f"退款{c['refund']:.2f}>实付{o['amount']:.2f}"
    elif c["verdict"] == "售后状态机异常":
        ev = f"声明{c['status']}≠节点回推{c['detail'].get('derived','')}"
    elif c["verdict"] == "售后已退款订单未关闭":
        ev = f"售后已退款但订单仍为{o['status']}"
    elif c["verdict"] == "换货完成订单未完成":
        ev = f"换货已完成但订单仍为{o['status']}"
    elif c["verdict"] == "订单交易关闭缺退款依据":
        ev = f"订单交易关闭但售后单状态={c['status']}"
    elif c["verdict"] == "售后在途订单已终态":
        ev = f"售后在途但订单已{o['status']}"
    row = [c["cid"], "售后单", c["oid"], c["type"], c["status"], c["verdict"], ev,
           ADVICE[c["verdict"]], "24小时内"]
    for j, v in enumerate(row, 1):
        put(ws_k, kr, j, v)
    kr += 1
# 订单级异常
for oid, label in order_anomaly:
    o = order_by_id[oid]
    ev = "订单状态与时间戳矛盾" if label == "订单状态异常" else "交易关闭无已退款售后单支撑"
    row = [oid, "订单", oid, o["status"], "—", label, ev,
           ADVICE.get(label, "核查订单状态与售后关联，24小时内闭环"), "24小时内"]
    for j, v in enumerate(row, 1):
        put(ws_k, kr, j, v)
    kr += 1
put(ws_k, kr + 1, 1, "合计", bold=True)
put(ws_k, kr + 1, 2, (f"=COUNTA(A4:A{kr - 1})", len(conf_cases) + len(order_anomaly)), fmt=INT, bold=True)
autowidth(ws_k, [16, 10, 16, 14, 12, 20, 50, 60, 12])
wrap_all(ws_k, 1); ws_k.freeze_panes = "A4"
print("conflict sheet done")

# ---- 类型与状态分布 ----
ws_d = wb.create_sheet("类型与状态分布")
ws_d.cell(1, 1, f"{ENTITY} · 售后类型/状态/结论分布").font = TF
ws_d.merge_cells("A1:G1")
# 数据区引用
put(ws_d, 3, 1, "售后类型×售后状态 计数矩阵", bold=True); ws_d.merge_cells("A3:G3")
theads = ["售后类型"] + CASE_STATUSES
for j, h in enumerate(theads, 1):
    put(ws_d, 4, j, h, bold=True, fill=HDR)
for i, t in enumerate(CASE_TYPES):
    r = 5 + i
    put(ws_d, r, 1, t)
    for j, s in enumerate(CASE_STATUSES, 2):
        cnt = sum(1 for c in CASES if c["type"] == t and c["status"] == s)
        put(ws_d, r, j, (f'=COUNTIFS({CS}!$C${CR0}:$C${CR1},$A{r},{CS}!$D${CR0}:$D${CR1},{get_column_letter(j)}$4)', cnt), fmt=INT)
tr = 8
put(ws_d, tr, 1, "合计", bold=True)
for j in range(2, len(theads) + 1):
    s = CASE_STATUSES[j - 2]
    put(ws_d, tr, j, (f"=SUM({get_column_letter(j)}5:{get_column_letter(j)}7)",
                      CNT_CST[s]), fmt=INT, bold=True)
# 类型×结论
put(ws_d, 10, 1, "售后类型×核验结论 计数矩阵", bold=True); ws_d.merge_cells("A10:G10")
vheads = ["售后类型"] + VERDICTS[:6] + ["一致"]
# 简化：类型×是否冲突+主要冲突
put(ws_d, 11, 1, "售后类型", bold=True, fill=HDR); put(ws_d, 11, 2, "售后单数", bold=True, fill=HDR)
put(ws_d, 11, 3, "一致数", bold=True, fill=HDR); put(ws_d, 11, 4, "冲突数", bold=True, fill=HDR)
put(ws_d, 11, 5, "退款金额合计(元)", bold=True, fill=HDR)
for i, t in enumerate(CASE_TYPES):
    r = 12 + i
    n_t = sum(1 for c in CASES if c["type"] == t)
    n_ok = sum(1 for c in CASES if c["type"] == t and c["verdict"] == "一致")
    n_cf = n_t - n_ok
    amt = sum(D(str(c["refund"])) for c in CASES if c["type"] == t)
    put(ws_d, r, 1, t)
    put(ws_d, r, 2, (f'=COUNTIF({CS}!$C${CR0}:$C${CR1},A{r})', n_t), fmt=INT)
    put(ws_d, r, 3, (f'=COUNTIFS({CS}!$C${CR0}:$C${CR1},A{r},{CS}!$AG${CR0}:$AG${CR1},"一致")', n_ok), fmt=INT)
    put(ws_d, r, 4, (f'=COUNTIFS({CS}!$C${CR0}:$C${CR1},A{r},{CS}!$AH${CR0}:$AH${CR1},"是")', n_cf), fmt=INT)
    put(ws_d, r, 5, (f'=SUMIFS({CS}!$O${CR0}:$O${CR1},{CS}!$C${CR0}:$C${CR1},A{r})', float(amt)), fmt=NUM2)
tr2 = 15
put(ws_d, tr2, 1, "合计", bold=True)
for j, f, e, fmt in [(2, f"=SUM(B12:B14)", len(CASES), INT),
                     (3, "=SUM(C12:C14)", sum(1 for c in CASES if c['verdict']=='一致'), INT),
                     (4, "=SUM(D12:D14)", sum(1 for c in CASES if c['verdict']!='一致'), INT),
                     (5, "=SUM(E12:E14)", float(TOTAL_REFUND_ALL), NUM2)]:
    put(ws_d, tr2, j, (f, e), fmt=fmt, bold=True)
autowidth(ws_d, [14] + [10] * 9 + [16])
wrap_all(ws_d, 1); ws_d.freeze_panes = "A4"
print("dist sheet done")

# ---- 分布矩阵 ----
ws_m = wb.create_sheet("分布矩阵")
ws_m.cell(1, 1, f"{ENTITY} · 订单状态×售后关联 / 订单状态×售后类型 矩阵").font = TF
ws_m.merge_cells("A1:H1")
put(ws_m, 3, 1, "矩阵1：订单状态 × 售后单状态（仅有关联售后单的订单）", bold=True); ws_m.merge_cells("A3:H3")
m1h = ["订单状态"] + CASE_STATUSES
for j, h in enumerate(m1h, 1):
    put(ws_m, 4, j, h, bold=True, fill=HDR)
ws_m.row_dimensions[4].height = 30
for i, ost in enumerate(ORDER_STATUSES):
    r = 5 + i
    put(ws_m, r, 1, ost)
    for j, st in enumerate(CASE_STATUSES, 2):
        cnt = sum(1 for c in CASES if c["order"] and c["order"]["status"] == ost and c["status"] == st)
        put(ws_m, r, j, (f'=COUNTIFS({CS}!$R${CR0}:$R${CR1},$A{r},{CS}!$D${CR0}:$D${CR1},{get_column_letter(j)}$4)', cnt), fmt=INT)
mr = 12
put(ws_m, mr, 1, "合计", bold=True)
for j in range(2, len(m1h) + 1):
    s = CASE_STATUSES[j - 2]
    cnt_s = sum(1 for c in CASES if c["order"] and c["status"] == s)
    put(ws_m, mr, j, (f"=SUM({get_column_letter(j)}5:{get_column_letter(j)}11)",
                      cnt_s), fmt=INT, bold=True)
# 矩阵2：订单状态 × 售后关联分组（全量72）
put(ws_m, 14, 1, "矩阵2：订单状态 × 售后关联分组（全量72笔）", bold=True); ws_m.merge_cells("A14:H14")
groups = ["无售后", "售后在途", "已退款", "已完成", "已拒绝"]
m2h = ["订单状态"] + groups
for j, h in enumerate(m2h, 1):
    put(ws_m, 15, j, h, bold=True, fill=HDR)
for i, ost in enumerate(ORDER_STATUSES):
    r = 16 + i
    put(ws_m, r, 1, ost)
    for j, g in enumerate(groups, 2):
        cnt = sum(1 for o in ORDERS if o["status"] == ost and order_group(o) == g)
        put(ws_m, r, j, (f'=COUNTIFS({OS}!$I${OR0}:$I${OR1},$A{r},{OS}!$R${OR0}:$R${OR1},{get_column_letter(j)}$15)', cnt), fmt=INT)
mr2 = 23
put(ws_m, mr2, 1, "说明", bold=True)
ws_m.cell(mr2, 2, "矩阵2口径：售后关联分组按关联售后单状态归类（在途=受理中~换货执行中；"
                  "终态=已退款/已完成/已拒绝）；分组见订单表R列辅助列。行合计=各订单状态笔数。").font = NF
ws_m.merge_cells(start_row=mr2, start_column=2, end_row=mr2, end_column=8)
autowidth(ws_m, [12] + [10] * 9)
wrap_all(ws_m, 1); ws_m.freeze_panes = "A4"
print("matrix sheet done")

# ---- 核验口径与规则 ----
ws_r = wb.create_sheet("核验口径与规则")
ws_r.cell(1, 1, f"{ENTITY} · 核验口径与规则快照").font = TF
ws_r.merge_cells("A1:D1")
put(ws_r, 3, 1, "参数", bold=True, fill=HDR); put(ws_r, 3, 2, "值", bold=True, fill=HDR)
params = [("核验基准日", BASE_DATE, DATEF),
          ("订单下单窗口起", ORD_S, DATEF), ("订单下单窗口止", ORD_E, DATEF),
          ("售后申请窗口起", CASE_S, DATEF), ("售后申请窗口止", CASE_E, DATEF),
          ("签收自动完成天数", AUTO_DONE_DAYS, INT),
          ("订单总数", len(ORDERS), INT), ("售后单总数", len(CASES), INT)]
for i, (k, v, fmt) in enumerate(params):
    put(ws_r, 4 + i, 1, k, bold=True); put(ws_r, 4 + i, 2, v, fmt=fmt)
put(ws_r, 13, 1, "判定结论优先级（互斥）", bold=True)
prio = "孤儿售后单→订单状态异常→类型状态不兼容→售后时间倒挂→金额超限→售后状态机异常→终态联动冲突→一致"
ws_r.cell(14, 1, prio).font = NF
ws_r.merge_cells("A14:D14")
put(ws_r, 16, 1, "售后类型-申请订单状态允许集", bold=True, fill=HDR)
put(ws_r, 16, 2, "退货退款/换货", bold=True, fill=HDR); put(ws_r, 16, 3, "仅退款", bold=True, fill=HDR)
for i, t in enumerate(CASE_TYPES):
    put(ws_r, 17 + i, 1, t)
    put(ws_r, 17 + i, 2, "已发货/已签收/已完成")
    put(ws_r, 17 + i, 3, "待发货/已发货/已签收/已完成" if t == "仅退款" else "已发货/已签收/已完成")
put(ws_r, 21, 1, "终态联动映射", bold=True, fill=HDR)
link_rows = [
    ["已退款", "订单应=交易关闭", "否则 售后已退款订单未关闭"],
    ["已完成(换货)", "订单应=已完成", "否则 换货完成订单未完成"],
    ["已拒绝", "订单≠交易关闭", "否则 订单交易关闭缺退款依据"],
    ["在途", "订单∉{已取消,交易关闭}", "否则 售后在途订单已终态"],
]
for i, row in enumerate(link_rows):
    for j, v in enumerate(row, 1):
        put(ws_r, 22 + i, j, v)
notes_r = ["口径备注：",
           "1. 订单状态回溯：按订单时间戳链回推申请时点状态（未付款→待付款；付款未发货→待发货；发货未签收→已发货；签收未完成→已签收；完成→已完成；取消时间后→已取消）。",
           "2. 售后派生状态：按节点时间最新优先回推（关闭→已拒绝；退款到账→已退款；换货签收→已完成；退款执行→退款执行中；换货发出→换货执行中；质检→质检中；入库→退货已签收；退货发出→退货物流中；审核→审核通过；否则受理中）。",
           "3. 金额勾稽：退款≤实付；换货=0；部分退款按实付比例 ROUND_HALF_UP 2位。",
           "4. 交易关闭订单必须有已退款售后单支撑；售后在途期间订单不得进入已取消/交易关闭。",
           "5. 判定互斥按优先级先命中先定；金额2位、比例6位、日期date级。"]
for k, n in enumerate(notes_r, 27):
    ws_r.cell(k, 1, n).font = NF
    ws_r.merge_cells(start_row=k, start_column=1, end_row=k, end_column=4)
autowidth(ws_r, [30, 40, 40, 40]); wrap_all(ws_r, 1); ws_r.freeze_panes = "A4"
print("rules sheet done")

# ---- 统计与核验 ----
ws_s = wb.create_sheet("统计与核验")
ws_s.cell(1, 1, f"{ENTITY} · 统计闭合与核验").font = TF
ws_s.merge_cells("A1:F1")
for j, h in enumerate(["核验项", "公式结果", "期望值", "差异", "结果", "说明"], 1):
    put(ws_s, 3, j, h, bold=True, fill=HDR)
# 期望值
N_CASE = len(CASES); N_ORD = len(ORDERS)
N_OK = sum(1 for c in CASES if c["verdict"] == "一致")
N_CF = N_CASE - N_OK
N_WITH = sum(1 for o in ORDERS if o["case_id"])
N_WITHOUT = N_ORD - N_WITH
CNT_TYPE = {t: sum(1 for c in CASES if c["type"] == t) for t in CASE_TYPES}
AMT_TYPE = {t: float(sum(D(str(c["refund"])) for c in CASES if c["type"] == t)) for t in CASE_TYPES}
N_ORD_EXCEPT = sum(1 for o in ORDERS if (not order_self_ok(o)) or
                   (o["status"] == "交易关闭" and not any(c["oid"] == o["oid"] and c["status"] == "已退款" for c in CASES)))
checks = [
    ("售后单逐项判定行数", (f"=COUNTA({CS}!A{CR0}:A{CR1})", N_CASE), N_CASE, "售后台账全量"),
    ("订单核验行数", (f"=COUNTA({OS}!A{OR0}:A{OR1})", N_ORD), N_ORD, "订单台账全量"),
    ("一致判定数", (f'=COUNTIF({CS}!AG{CR0}:AG{CR1},"一致")', N_OK), N_OK, "核验通过"),
    ("冲突判定数", (f'=COUNTIF({CS}!AH{CR0}:AH{CR1},"是")', N_CF), N_CF, "判定≠一致"),
    ("类型闭合-退货退款", (f'=COUNTIF({CS}!C{CR0}:C{CR1},"退货退款")', CNT_TYPE["退货退款"]), CNT_TYPE["退货退款"], "类型计数"),
    ("类型闭合-仅退款", (f'=COUNTIF({CS}!C{CR0}:C{CR1},"仅退款")', CNT_TYPE["仅退款"]), CNT_TYPE["仅退款"], "类型计数"),
    ("类型闭合-换货", (f'=COUNTIF({CS}!C{CR0}:C{CR1},"换货")', CNT_TYPE["换货"]), CNT_TYPE["换货"], "类型计数"),
    ("状态闭合-已退款", (f'=COUNTIF({CS}!D{CR0}:D{CR1},"已退款")', CNT_CST["已退款"]), CNT_CST["已退款"], "状态计数"),
    ("订单-有售后", (f'=COUNTIF({OS}!M{OR0}:M{OR1},"<>—")', N_WITH), N_WITH, "关联售后单"),
    ("订单-无售后", (f'=COUNTIF({OS}!M{OR0}:M{OR1},"—")', N_WITHOUT), N_WITHOUT, "无关联售后"),
    ("订单异常数", (f'=COUNTIF({OS}!P{OR0}:P{OR1},"异常")', N_ORD_EXCEPT), N_ORD_EXCEPT, "订单级异常"),
    ("退款金额合计", (f"=SUM({CS}!O{CR0}:O{CR1})", float(TOTAL_REFUND_ALL)), float(TOTAL_REFUND_ALL), "售后退款总额"),
    ("已退款单均金额", (f'=ROUND(SUMIFS({CS}!O{CR0}:O{CR1},{CS}!D{CR0}:D{CR1},"已退款")/COUNTIF({CS}!D{CR0}:D{CR1},"已退款"),2)', float(avg_ref)), float(avg_ref), "0.005边界"),
    ("订单金额合计", (f"=SUM({OS}!J{OR0}:J{OR1})", float(GRAND_ORDER_AMT)), float(GRAND_ORDER_AMT), "订单实付总额"),
]
for i, (name, (fml, exp), expv, note) in enumerate(checks, 4):
    put(ws_s, i, 1, name); put(ws_s, i, 2, (fml, exp))
    put(ws_s, i, 3, expv); put(ws_s, i, 4, ("=ROUND(B" + str(i) + "-C" + str(i) + ",6)", 0.0))
    put(ws_s, i, 5, ('=IF(ABS(D' + str(i) + ')<0.000001,"通过","失败")', "通过"))
    put(ws_s, i, 6, note)
notes_s = ["勾稽要求：售后单/订单计数闭合；退款金额类型分项合计=总计；订单有/无售后合计=72。",
           "交易关闭订单须有已退款售后单；售后在途订单不得已取消/交易关闭；判定互斥按优先级。",
           "金额Decimal+ROUND_HALF_UP 2位；比例6位小数；已退款单均金额命中0.005舍入边界。"]
for k, n in enumerate(notes_s, 4 + len(checks) + 2):
    ws_s.cell(k, 1, n).font = NF; ws_s.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6)
autowidth(ws_s, [24, 14, 14, 12, 8, 50]); wrap_all(ws_s, 1); ws_s.freeze_panes = "A4"

# ---- 核验结论总览（首页） ----
ws_v = wb.create_sheet("核验结论总览", 0)
ws_v.cell(1, 1, f"{ENTITY} · 售后关联订单状态核验结论总览").font = TF
ws_v.merge_cells("A1:D1")
ws_v.cell(3, 1, f"核验窗口：订单{ORD_S}~{ORD_E}，售后申请{CASE_S}~{CASE_E}，基准日{BASE_DATE}；"
                "判定互斥优先级：孤儿→订单异常→类型兼容→时间→金额→状态机→联动→一致。").font = NF
ws_v.merge_cells("A3:D3"); ws_v.row_dimensions[3].height = 30
for j, h in enumerate(["指标", "结果", "说明", ""], 1):
    put(ws_v, 5, j, h, bold=True, fill=HDR)
metrics = [
    ("商品订单总数", (f"=COUNTA({OS}!A{OR0}:A{OR1})", N_ORD), INT, "订单台账"),
    ("售后单总数", (f"=COUNTA({CS}!A{CR0}:A{CR1})", N_CASE), INT, "售后台账"),
    ("有关联售后订单数", (f'=COUNTIF({OS}!M{OR0}:M{OR1},"<>—")', N_WITH), INT, "一单一售后"),
    ("无售后订单数", (f'=COUNTIF({OS}!M{OR0}:M{OR1},"—")', N_WITHOUT), INT, "未发起售后"),
    ("核验一致售后单数", (f'=COUNTIF({CS}!AG{CR0}:AG{CR1},"一致")', N_OK), INT, "全部核验通过"),
    ("核验冲突售后单数", (f'=COUNTIF({CS}!AH{CR0}:AH{CR1},"是")', N_CF), INT, "判定≠一致"),
    ("售后冲突率", (f"=IF(B7>0,ROUND(B11/B7,6),0)", round(N_CF / N_CASE, 6)), PCT6, "冲突单/售后单"),
    ("已退款售后单数", (f'=COUNTIF({CS}!D{CR0}:D{CR1},"已退款")', CNT_CST["已退款"]), INT, "退款类终态"),
    ("售后退款金额合计(元)", (f"=SUM({CS}!O{CR0}:O{CR1})", float(TOTAL_REFUND_ALL)), NUM2, "申请退款口径"),
    ("已退款单均金额(元)", (f'=ROUND(SUMIFS({CS}!O{CR0}:O{CR1},{CS}!D{CR0}:D{CR1},"已退款")/COUNTIF({CS}!D{CR0}:D{CR1},"已退款"),2)', float(avg_ref)), NUM2, "ROUND_HALF_UP"),
    ("交易关闭订单数", (f'=COUNTIF({OS}!I{OR0}:I{OR1},"交易关闭")', CNT_OST["交易关闭"]), INT, "退款驱动终态"),
    ("订单级异常数", (f'=COUNTIF({OS}!P{OR0}:P{OR1},"异常")', sum(1 for o in ORDERS if (not order_self_ok(o)) or (o["status"]=="交易关闭" and not any(c["oid"]==o["oid"] and c["status"]=="已退款" for c in CASES)))), INT, "自洽+勾稽异常"),
    ("售后类型数", (f'=IF(COUNTIF({CS}!C{CR0}:C{CR1},"退货退款")>0,1,0)+IF(COUNTIF({CS}!C{CR0}:C{CR1},"仅退款")>0,1,0)+IF(COUNTIF({CS}!C{CR0}:C{CR1},"换货")>0,1,0)', 3), INT, "去重类型数"),
]
for i, (name, (fml, exp), fmt, note) in enumerate(metrics, 6):
    put(ws_v, i, 1, name); put(ws_v, i, 2, (fml, exp), fmt=fmt); put(ws_v, i, 3, note)
# 结论分布块
put(ws_v, 19, 1, "核验结论分布", bold=True); ws_v.merge_cells("A19:D19")
for j, h in enumerate(["结论", "售后单数", "占比", ""], 1):
    put(ws_v, 20, j, h, bold=True, fill=HDR)
for k, v in enumerate(VERDICTS):
    r = 21 + k
    cnt = CNT_VERD.get(v, 0)
    put(ws_v, r, 1, v)
    put(ws_v, r, 2, (f'=COUNTIF({CS}!AG{CR0}:AG{CR1},"{v}")', cnt), fmt=INT)
    put(ws_v, r, 3, (f"=IF(B7>0,ROUND(B{r}/B7,6),0)", round(cnt / N_CASE, 6)), fmt=PCT6)
put(ws_v, 32, 1, "合计", bold=True)
put(ws_v, 32, 2, (f"=SUM(B21:B31)", N_CASE), fmt=INT, bold=True)
put(ws_v, 32, 3, ("=SUM(C21:C31)",
                  sum(round(CNT_VERD.get(v, 0) / N_CASE, 6) for v in VERDICTS)), fmt=PCT6, bold=True)
autowidth(ws_v, [24, 18, 14, 40]); wrap_all(ws_v, 1); ws_v.freeze_panes = "A6"
# 把总览移到第一个 sheet（已在创建时指定 index=0）
print("summary sheet done")

# ============================================================
# 十三、交付物保存 + OOXML 公式缓存注入
# ============================================================
DEL_FILE = os.path.join(DEL, "售后关联订单状态核验底稿.xlsx")
wb.save(DEL_FILE)


def _ser(v):
    if isinstance(v, bool):
        return ("b", "1" if v else "0")
    if isinstance(v, (int, float)):
        if isinstance(v, float) and v.is_integer():
            return ("n", str(int(v)))
        return ("n", repr(v))
    if isinstance(v, (date, datetime)):
        return ("n", repr(float(to_excel(v))))
    return ("str", str(v))


tmp_x = DEL_FILE + ".tmp"
with zipfile.ZipFile(DEL_FILE) as zin, zipfile.ZipFile(tmp_x, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.namelist():
        data = zin.read(item)
        if re.match(r"xl/worksheets/sheet\d+\.xml$", item):
            idx = int(re.search(r"sheet(\d+)\.xml", item).group(1))
            sheetname = wb.sheetnames[idx - 1]
            xml = data.decode("utf-8")

            def _inj(mm):
                cell = mm.group(0)
                cm = re.search(r'r="([A-Z]+\d+)"', cell)
                if not cm:
                    return cell
                exp = CACHE.get((sheetname, cm.group(1)))
                if exp is None:
                    return cell
                typ, val = _ser(exp)
                inner = re.sub(r"<v\s*/>|<v>.*?</v>", "", cell, count=1)
                esc = val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                head = inner.split(">", 1)[0]
                if typ in ("str", "b") and f't="{typ}"' not in head:
                    inner = inner.replace("<c ", f'<c t="{typ}" ', 1)
                inner = inner[:-4] + "<v>" + esc + "</v></c>"
                return inner

            xml = re.sub(r'<c\b[^>]*>(?:(?!</c>).)*?<f>.*?</f>.*?</c>', _inj, xml, flags=re.S)
            data = xml.encode("utf-8")
        zout.writestr(item, data)
os.replace(tmp_x, DEL_FILE)
print("deliverable saved + cache injected")

# ============================================================
# 十四、公式语义验证（独立 Python 复算全部公式 vs 缓存期望）
# ============================================================
def _colnum(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _colname(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _norm(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, (date, datetime)):
        return float(to_excel(v))
    return v


GRID = {}
for _ws in wb.worksheets:
    _g = {}
    for _row in _ws.iter_rows():
        for _cell in _row:
            if _cell.value is None:
                continue
            _v = _cell.value
            if isinstance(_v, str) and _v.startswith("="):
                _v = CACHE.get((_ws.title, _cell.coordinate))
            _g[_cell.coordinate] = _norm(_v)
    GRID[_ws.title] = _g


class XR:
    __slots__ = ("sheet", "r1", "c1", "r2", "c2")

    def __init__(self, sheet, ref):
        self.sheet = sheet
        a, b = ref.replace("$", "").split(":")
        m1 = re.match(r"([A-Z]+)(\d+)", a)
        m2 = re.match(r"([A-Z]+)(\d+)", b)
        self.c1, self.r1 = _colnum(m1.group(1)), int(m1.group(2))
        self.c2, self.r2 = _colnum(m2.group(1)), int(m2.group(2))


def _xr_rows(xr):
    g = GRID.get(xr.sheet, {})
    for r in range(xr.r1, xr.r2 + 1):
        yield [g.get(f"{_colname(c)}{r}", "") for c in range(xr.c1, xr.c2 + 1)]


def _flat(args):
    for a in args:
        if isinstance(a, XR):
            for row in _xr_rows(a):
                for v in row:
                    yield v
        elif isinstance(a, (list, tuple)):
            yield from _flat(a)
        else:
            yield a


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _crit(value, crit):
    if isinstance(crit, str):
        if crit.startswith("<>"):
            return value != crit[2:]
        for op in ("<=", ">="):
            if crit.startswith(op):
                rhs = crit[2:]
                rf = None
                try:
                    rf = float(rhs)
                except ValueError:
                    pass
                if rf is not None and _num(value):
                    return value <= rf if op == "<=" else value >= rf
                return (value <= rhs) if op == "<=" else (value >= rhs)
        if crit[:1] in ("<", ">"):
            op, rhs = crit[0], crit[1:]
            rf = None
            try:
                rf = float(rhs)
            except ValueError:
                pass
            if rf is not None and _num(value):
                return value < rf if op == "<" else value > rf
            return (value < rhs) if op == "<" else (value > rhs)
        if crit.startswith("=") and not crit.startswith("=="):
            return value == crit[1:]
    return value == crit


def xif(c, a, b):
    return a if c else b


def xand(*a):
    return all(bool(x) for x in a)


def xor(*a):
    return any(bool(x) for x in a)


def xround(v, n=0):
    return float(Decimal(str(v)).quantize(Decimal(1).scaleb(-int(n)), rounding=ROUND_HALF_UP))


def xsum(*a):
    return sum(x for x in _flat(a) if _num(x))


def xcounta(*a):
    return sum(1 for x in _flat(a) if x not in ("", None))


def xcountif(rng, crit):
    return sum(1 for v in _flat((rng,)) if _crit(v, crit))


def xcountifs(*a):
    pairs = [(a[i], a[i + 1]) for i in range(0, len(a), 2)]
    lists = [list(_flat((r,))) for r, _ in pairs]
    if not lists:
        return 0
    n = min(len(l) for l in lists)
    return sum(1 for i in range(n) if all(_crit(lists[k][i], pairs[k][1]) for k in range(len(pairs))))


def xsumif(rng_sum, rng_crit, crit):
    sv = list(_flat((rng_sum,)))
    cv = list(_flat((rng_crit,)))
    return sum(_num(sv[i]) and sv[i] or 0 for i in range(min(len(sv), len(cv))) if _crit(cv[i], crit))


def xsumifs(sumr, *a):
    sv = list(_flat((sumr,)))
    pairs = [(a[i], a[i + 1]) for i in range(0, len(a), 2)]
    cl = [list(_flat((r,))) for r, _ in pairs]
    n = min([len(sv)] + [len(c) for c in cl])
    return sum(sv[i] for i in range(n) if _num(sv[i]) and all(_crit(cl[k][i], pairs[k][1]) for k in range(len(pairs))))


def xvlookup(key, rng, idx, exact=True):
    for row in _xr_rows(rng):
        if row and row[0] == key:
            return row[idx - 1] if idx - 1 < len(row) else ""
    return ""


ENV = {"IF": xif, "AND": xand, "OR": xor, "ROUND": xround, "SUM": xsum,
       "COUNTIF": xcountif, "COUNTIFS": xcountifs, "SUMIF": xsumif, "SUMIFS": xsumifs,
       "COUNTA": xcounta, "MAX": lambda *a: max((x for x in _flat(a) if _num(x)), default=0),
       "MIN": lambda *a: min((x for x in _flat(a) if _num(x)), default=0),
       "ABS": abs, "VLOOKUP": xvlookup, "IFERROR": lambda v, f: v,
       "TRUE": True, "FALSE": False}


def _translate(f, sheet):
    body = f[1:] if f.startswith("=") else f
    strs = []

    def _srep(m):
        strs.append(m.group(0)[1:-1])
        return f"__STR{len(strs) - 1}__"

    body = re.sub(r'"[^"]*"', _srep, body)

    def _sref(m):
        sh = m.group(1) or m.group(2)
        c1, r1, c2, r2 = m.group(3), m.group(4), m.group(5), m.group(6)
        if c2:
            return f'XR("{sh}","{c1}{r1}:{c2}{r2}")'
        return f'CV("{sh}","{c1}{r1}")'

    body = re.sub(r"(?:'([^']+)'|([A-Za-z_一-龥][\w一-龥]*))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?", _sref, body)
    parts = re.split(r'("(?:[^"]*)")', body)
    xrs = []
    for i, p in enumerate(parts):
        if p.startswith('"'):
            continue

        def _rng(m):
            xrs.append((sheet, f"{m.group(1)}:{m.group(2)}"))
            return f"__XR{len(xrs) - 1}__"

        p = re.sub(r"(?<![A-Za-z0-9_$!])(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)", _rng, p)
        p = re.sub(r"(?<![A-Za-z0-9_])\$?([A-Z]{1,3})\$?(\d+)(?![A-Za-z0-9_])",
                   lambda m: f'CV("{sheet}","{m.group(1)}{m.group(2)}")', p)
        p = p.replace("<>", "!=")
        p = re.sub(r"(?<![<>=!])=(?!=)", "==", p)
        parts[i] = p
    body = "".join(parts)
    for i, (sh, ref) in enumerate(xrs):
        body = body.replace(f"__XR{i}__", f'XR("{sh}","{ref}")')
    env = dict(ENV)
    env["CV"] = lambda sh, ref: GRID.get(sh, {}).get(ref.replace("$", ""), "")
    env["XR"] = lambda sh, ref: XR(sh, ref)
    for i, s in enumerate(strs):
        env[f"__STR{i}__"] = s
    return body, env


FORMULA_ERRORS = []
FORMULA_COUNT = 0
for _ws in wb.worksheets:
    for _row in _ws.iter_rows():
        for _cell in _row:
            if not (isinstance(_cell.value, str) and _cell.value.startswith("=")):
                continue
            FORMULA_COUNT += 1
            try:
                expr, env = _translate(_cell.value, _ws.title)
                got = eval(expr, {"__builtins__": {}}, env)
                exp = _norm(CACHE.get((_ws.title, _cell.coordinate)))
                ok = (got == exp) if not (_num(got) and _num(exp)) else abs(got - exp) < 1e-9
                if isinstance(exp, str) and isinstance(got, str):
                    ok = got == exp
                if not ok:
                    FORMULA_ERRORS.append((_ws.title, _cell.coordinate, _cell.value[:80], got, exp))
            except Exception as e:
                FORMULA_ERRORS.append((_ws.title, _cell.coordinate, _cell.value[:80], f"ERR:{e}", None))
print(f"formula check: {FORMULA_COUNT} formulas, {len(FORMULA_ERRORS)} mismatches")
for e in FORMULA_ERRORS[:20]:
    print("  MISMATCH:", e)
assert not FORMULA_ERRORS, "formula semantic mismatches found"

# ============================================================
# 十五、统计指标汇总（供 spec/docs/stats）
# ============================================================
N_CASE, N_ORD = len(CASES), len(ORDERS)
N_OK = sum(1 for c in CASES if c["verdict"] == "一致")
N_CF = N_CASE - N_OK
N_WITH = sum(1 for o in ORDERS if o["case_id"])
N_WITHOUT = N_ORD - N_WITH
N_ORD_EXC = sum(1 for o in ORDERS if (not order_self_ok(o)) or
                (o["status"] == "交易关闭" and not any(c["oid"] == o["oid"] and c["status"] == "已退款" for c in CASES)))
REFUND_TOTAL = float(TOTAL_REFUND_ALL)
CASE_VD = {v: CNT_VERD.get(v, 0) for v in VERDICTS}
TYPE_CNT = {t: CNT_CTY.get(t, 0) for t in CASE_TYPES}
ORD_ST_CNT = {s: CNT_OST.get(s, 0) for s in ORDER_STATUSES}
REFUNDED_N = CNT_CST.get("已退款", 0)
INFLIGHT_N = sum(CNT_CST.get(s, 0) for s in INFLIGHT)
TERM_N = sum(CNT_CST.get(s, 0) for s in TERMINAL)

# ============================================================
# 十六、spec.json / TASK.md / docs / stats.json / 品牌扫描
# ============================================================
STATS = {
    "tid": TID,
    "orders": N_ORD, "cases": N_CASE,
    "orders_by_status": ORD_ST_CNT,
    "cases_by_type": TYPE_CNT,
    "cases_by_status": dict(CNT_CST),
    "verdicts": CASE_VD,
    "consistent": N_OK, "conflicts": N_CF,
    "conflict_rate": round(N_CF / N_CASE, 6),
    "orders_with_case": N_WITH, "orders_without_case": N_WITHOUT,
    "order_exceptions": N_ORD_EXC,
    "refund_total": REFUND_TOTAL,
    "refunded_cases": REFUNDED_N,
    "avg_refund_refunded": float(avg_ref),
    "inflight_cases": INFLIGHT_N, "terminal_cases": TERM_N,
    "linked_order_amount": float(LINKED_AMT),
    "order_amount_total": float(GRAND_ORDER_AMT),
    "formula_count": FORMULA_COUNT, "formula_errors": len(FORMULA_ERRORS),
}
json.dump(STATS, open(os.path.join(HERE, "stats.json"), "w"), ensure_ascii=False, indent=2)
print("stats.json written")

# ---------- spec.json ----------
GOLDEN = f"""《售后关联订单状态核验底稿》目标结论

一、总体结论
本核验期订单下单窗口{ORD_S}至{ORD_E}、售后申请窗口{CASE_S}至{CASE_E}，核验基准日{BASE_DATE}。商品订单台账共{N_ORD}笔，售后单台账共{N_CASE}张（退货退款{TYPE_CNT['退货退款']}、仅退款{TYPE_CNT['仅退款']}、换货{TYPE_CNT['换货']}）。经逐项核验，{N_OK}张售后单判一致，{N_CF}张判冲突，冲突率{pct6(N_CF/N_CASE)}；订单侧另检出{N_ORD_EXC}笔订单级异常。

二、售后状态分布
受理中{CNT_CST.get('受理中',0)}、审核通过{CNT_CST.get('审核通过',0)}、退货物流中{CNT_CST.get('退货物流中',0)}、退货已签收{CNT_CST.get('退货已签收',0)}、质检中{CNT_CST.get('质检中',0)}、退款执行中{CNT_CST.get('退款执行中',0)}、换货执行中{CNT_CST.get('换货执行中',0)}、已退款{REFUNDED_N}、已完成{CNT_CST.get('已完成',0)}、已拒绝{CNT_CST.get('已拒绝',0)}；在途{INFLIGHT_N}张、终态{TERM_N}张。

三、冲突类型分布（判定互斥按优先级）
孤儿售后单{CASE_VD.get('孤儿售后单',0)}、订单状态异常{CASE_VD.get('订单状态异常',0)}、类型状态不兼容{CASE_VD.get('类型状态不兼容',0)}、售后时间倒挂{CASE_VD.get('售后时间倒挂',0)}、金额超限{CASE_VD.get('金额超限',0)}、售后状态机异常{CASE_VD.get('售后状态机异常',0)}、售后已退款订单未关闭{CASE_VD.get('售后已退款订单未关闭',0)}、换货完成订单未完成{CASE_VD.get('换货完成订单未完成',0)}、订单交易关闭缺退款依据{CASE_VD.get('订单交易关闭缺退款依据',0)}、售后在途订单已终态{CASE_VD.get('售后在途订单已终态',0)}。

四、金额与订单勾稽
售后退款金额合计{REFUND_TOTAL:,.2f}元；已退款售后单{REFUNDED_N}张、退款合计按ROUND_HALF_UP保留2位，已退款单均金额恰命中x.xx5舍入边界；关联订单实付金额合计{float(LINKED_AMT):,.2f}元，全量订单实付合计{float(GRAND_ORDER_AMT):,.2f}元；交易关闭订单{ORD_ST_CNT.get('交易关闭',0)}笔须有已退款售后单支撑。

五、关键判例
1. 售后已退款但订单未关闭：退款到账后订单应流转交易关闭，订单滞留已完成/已签收即冲突；
2. 换货完成订单未完成：换货签收后订单应置已完成；
3. 订单交易关闭缺退款依据：交易关闭必须有已退款售后单，无单或售后非已退款均异常；
4. 售后在途订单已终态：订单已取消/交易关闭但售后单仍在途，冻结流转；
5. 类型-申请状态兼容：退货退款/换货申请时订单须已发货/已签收/已完成，待发货订单仅退款可受理；
6. 孤儿售后单：关联订单号不在订单台账，判数据完整性异常。"""

PROMPT = f"""你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）的售后订单状态核验专员。请依据附件完成「售后关联订单状态核验」并产出Excel底稿。

【任务背景】
公司多渠道（天猫国际/京东国际/独立站/抖音小店）销售母婴商品，售后台账沉淀了{CASE_S}至{CASE_E}申请的{N_CASE}张退换货与退款售后单。需要核验每张售后单与其关联商品订单（{ORD_S}至{ORD_E}下单、共{N_ORD}笔）的状态一致性，识别售后动作对订单状态的影响是否正确落地。

【输入附件】（均为只读输入，不得改动）
- 附件01_售后关联订单状态核验任务总账.xlsx：核验范围、口径与输出要求；
- 附件02_订单与售后状态机规范.xlsx：订单七态状态机、售后三类型十态状态机、售后动作对订单状态影响矩阵、冲突类型定义；
- 附件03_商品订单台账.xlsx：{N_ORD}笔订单的渠道/下单/付款/发货/签收/完成/取消时间戳、订单状态、实付金额、SKU与关联售后单号；
- 附件04_退换货退款售后单台账.xlsx：{N_CASE}张售后单的类型/状态/申请及各节点时间戳/退款金额/原因；
- 附件05_售后关联核验规则与判定矩阵.xlsx：R1-R7核验规则、判定矩阵、闭合校验口径与边界判例。

【核验要求】
1. 订单存在性：售后单关联订单号必须在订单台账存在，否则判孤儿售后单；
2. 订单状态自洽：订单状态与生命周期时间戳一致（七态口径），矛盾判订单状态异常；
3. 类型兼容：按申请时间回溯订单状态（未付款→待付款；付款未发货→待发货；发货未签收→已发货；签收未完成→已签收；完成→已完成；取消时间后→已取消），退货退款/换货须为已发货/已签收/已完成，已发货/已签收/已完成，已发货/已签收/已完成；仅退款另允许待发货；
4. 时间逻辑：申请≥付款；节点按规范序单调（退货发出→入库→质检→退款/换货各节点）；全部节点≤核验基准日{BASE_DATE}；
5. 金额勾稽：退款金额≤订单实付金额，换货退款金额=0；
6. 状态机：声明售后状态须在类型允许集内且等于节点时间回推状态；
7. 终态联动：已退款→订单应交易关闭；已完成(换货)→订单应已完成；已拒绝→订单非交易关闭；在途→订单不得已取消/交易关闭；
8. 判定互斥按优先级先命中先定：孤儿→订单异常→类型兼容→时间→金额→状态机→联动→一致。

【交付物】
《售后关联订单状态核验底稿.xlsx》，至少包含：核验结论总览、订单状态回溯核验、售后单逐项核验、状态冲突清单、类型与状态分布、分布矩阵、核验口径与规则、统计与核验等工作表；逐项判定须用真实公式（VLOOKUP/COUNTIF(S)/SUMIF(S)等）并写入缓存值，金额保留2位小数（Decimal+ROUND_HALF_UP）、比例保留6位小数、日期为date级。

【硬性约束】
- 所有统计必须可由底稿公式复算，禁止在文本中给出与底稿不一致的数字；
- 附件只读，不得修改；不得泄露附件中不存在的结果数字；
- 结论须覆盖全部{N_CASE}张售后单与{N_ORD}笔订单，不得抽样。"""

RUBRICS = [
    ["核验范围与台账完整性", f"正确识别订单台账{N_ORD}笔、售后单台账{N_CASE}张及四渠道/三类型/十状态口径，逐单建立订单号-售后单号索引，无遗漏、无重复、无串项，期间边界{CASE_S}~{CASE_E}与基准日{BASE_DATE}使用正确。", "范围错误会导致后续回溯、兼容、联动判定全部失真，是核验首要控制点。", "附件01任务总账；附件03订单台账；附件04售后单台账；交付物逐项核验表。", f"订单{N_ORD}笔、售后单{N_CASE}张全覆盖；索引误差为0；窗口与基准日引用正确。", "渠道可在四类间分布、售后类型与状态组合可多样化，但每张售后单只能判定一次，孤儿单须单独列示。", "漏单、把售后单号当订单号、把申请日当订单日、只汇总不列逐条、把基准日误用为窗口截止日。"],
    ["订单状态回溯正确性", "按订单时间戳链回推售后申请时点订单状态：未付款→待付款、付款未发货→待发货、发货未签收→已发货、签收未完成→已签收、完成→已完成、取消时间后→已取消，且与订单七态自洽判定一致。", "回溯状态是类型兼容判定的唯一依据，回溯错误会把兼容单误判为冲突或反之。", "附件02订单状态机；附件03订单台账；交付物申请时订单状态列。", "回溯状态七态取值正确；边界（申请=付款日、签收当日申请）判定含本数；与订单自洽判定联动一致。", "把当前状态当申请时状态、忽略取消时间分支、把交易关闭当回溯终态、漏掉未付款分支。", "用订单当前状态直接代替回溯状态；把已取消订单的售后申请按正常状态判兼容。"],
    ["售后类型-状态兼容判定", f"按类型判定申请时订单状态兼容性：退货退款/换货仅允许已发货/已签收/已完成，已发货/已签收/已完成，已发货/已签收/已完成；仅退款另允许待发货；待付款/已取消一律不兼容。", "类型与履约阶段错配是售后受理的核心风控点，兼容判定须基于申请时点而非当前状态。", "附件02售后类型与状态机；交付物类型兼容判定列。", f"三类售后{N_CASE}张逐一判定；不兼容单数与冲突清单一致；待发货订单的仅退款判兼容、退货退款判不兼容。", "同一订单在不同时点可因回溯状态不同而兼容性不同；已取消订单对任何类型均不兼容。", "用订单当前状态代替回溯状态、让退货退款在待发货订单上判兼容、漏掉仅退款的待发货豁免。"],
    ["售后节点时间逻辑", "核验申请≥付款、节点按规范序单调（退货发出→入库→质检→退款/换货各节点）、全部节点≤基准日{BASE_DATE}，识别时间倒挂与未来时间戳。", "时间倒挂破坏售后状态机证据链，是独立冲突类型，须与类型兼容区分。", "附件04售后单台账节点时间列；交付物时间逻辑判定列。", "倒挂单数与清单一致；同日节点判通过（含本数）；基准日边界正确。", "日期为date级；节点未到为时为空；同日申请与付款不算倒挂。", "把同日判为倒挂、忽略未付款订单的申请-付款检查、把晚于基准日的节点当正常。"],
    ["金额勾稽与舍入", f"核验退款金额≤订单实付金额（换货=0），超限判金额超限；金额按Decimal+ROUND_HALF_UP保留2位，比例保留6位小数；已退款单均金额命中x.xx5舍入边界。", "金额越界直接造成资损，舍入口径不一致会导致复算尾差。", "附件03订单实付金额；附件04退款金额；交付物金额勾稽判定列。", f"超限单数与清单一致；全额退款判一致、超0.01元判超限；退款合计{REFUND_TOTAL:,.2f}元与分项合计闭合。", "部分退款按实付比例；换货单0元不参与超限；均值舍入用ROUND_HALF_UP而非截断。", "用float直接比较、把全额退款误判超限、换货单按非零校验、舍入用四舍五入以外口径。"],
    ["售后状态机合法性", "核验声明售后状态在类型允许集内（退货退款8态/仅退款5态/换货8态）且等于节点时间回推状态，识别状态机异常。", "声明状态与节点证据不符意味着台账状态不可信，须先于终态联动判定。", "附件02售后状态机；附件04节点时间戳；交付物派生售后状态与状态机判定列。", f"已退款{REFUNDED_N}张、已完成{CNT_CST.get('已完成',0)}张、已拒绝{CNT_CST.get('已拒绝',0)}张等状态分布与判定一致；派生状态回推规则覆盖十态。", "派生状态按最新已填节点判定；已拒绝看关闭节点；类型允许集按类型区分。", "用声明状态直接当证据、漏掉类型允许集检查、把退款到账误判为已完成。"],
    ["终态联动与冲突识别", f"按售后动作判定订单状态影响：已退款→订单应交易关闭、已完成(换货)→订单应已完成、已拒绝→订单非交易关闭、在途→订单不得已取消/交易关闭；订单侧交易关闭须有已退款售后单支撑。", "售后完成但订单未关闭、订单关闭缺退款依据是本题核心冲突场景，影响订单履约口径。", "附件02售后动作影响矩阵；附件05判定矩阵；交付物终态联动判定列与冲突清单。", f"四类联动冲突单数与清单一致；已退款未关闭{CASE_VD.get('售后已退款订单未关闭',0)}张、换货完成未完成{CASE_VD.get('换货完成订单未完成',0)}张、关闭缺依据{CASE_VD.get('订单交易关闭缺退款依据',0)}张、在途已终态{CASE_VD.get('售后在途订单已终态',0)}张。", "联动判定按售后单终态映射订单应有状态；订单侧勾稽独立成列。", "把已退款订单未关闭当一致、忽略订单侧缺退款单校验、把在途订单终态当正常流转。"],
    ["判定优先级与互斥性", "判定按孤儿→订单异常→类型兼容→时间→金额→状态机→联动优先级互斥先命中先定，{N_CASE}张售后单结论合计={N_CASE}，与一致数{N_OK}+冲突数{N_CF}闭合。", "多重异常并存时须按统一优先级定唯一结论，否则统计无法闭合。", "附件05判定矩阵；交付物综合结论列与统计与核验表。", f"结论分布{len(VERDICTS)}类互斥；一致{N_OK}+冲突{N_CF}={N_CASE}；优先级顺序与附件05一致。", "同一售后单只出一个结论；优先级顺序固定；冲突清单与结论分布一致。", "让一单多重判定、优先级顺序与规范不一致、结论合计≠售后单总数。"],
    ["统计闭合与勾稽校验", f"完成类型/状态/结论/订单有无售后/退款金额多维闭合：售后单{N_CASE}=类型合计=状态合计=结论合计；订单{N_ORD}=有售后{N_WITH}+无售后{N_WITHOUT}；退款合计{REFUND_TOTAL:,.2f}元与分项闭合；交易关闭订单与已退款单勾稽。", "闭合校验是核验可信度的最终证明，任何一层不闭合即说明存在遗漏或重复。", "附件05闭合校验口径；交付物统计与核验表。", f"各层合计差异=0；订单异常{N_ORD_EXC}笔单独列示；公式复算结果与缓存值一致。", "闭合维度覆盖计数与金额两类；差异必须为0；订单异常含自洽异常与关闭缺单两类。", "只做计数闭合不做金额闭合、把订单异常混入售后冲突、差异非零仍判通过。"],
    ["Excel底稿公式真实性", "交付物须为真实Excel公式（VLOOKUP/COUNTIF(S)/SUMIF(S)/ROUND/IF等）并写入缓存值，全部公式可独立复算，关键列（回溯状态、兼容、时间、金额、状态机、联动、结论）均为公式驱动而非硬编码。", "公式驱动是底稿可审计性的核心，硬编码结果无法复核。", "交付物全部工作表公式与缓存值。", "逐项核验{len(CASES)}行关键判定列均为公式；统计表COUNTIF(S)/SUMIF(S)闭合；无硬编码判定结果。", "跨表引用订单状态回溯核验表；判定列用嵌套IF/COUNTIFS实现；缓存值与公式结果一致。", "判定结果直接写死文本、公式引用错误区域、缓存值与公式不符、有公式无缓存。"],
]

spec = {
    "tid": TID, "s2": "退换货与退款工作流", "s3": "核验商品订单状态",
    "industry": "零售电商", "meta_hit": False, "skill_desc": "", "roles": "",
    "ability_options": "", "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [], "difficulty": "high", "online": False,
    "position": "售后订单状态核验专员",
    "qualification": "8年以上母婴零售电商售后运营、订单履约与退换货退款管理经验，主导过多渠道售后台账建设、售后类型与状态机设计、售后动作对订单状态影响判定、售后-订单关联回溯核验与状态冲突识别；熟悉退货退款/仅退款/换货全流程节点、交易关闭与已完成终态口径、恰压线判定和Excel实算底稿，能够把售后异常转化为可审计的核验工作底稿。",
    "prompt": PROMPT, "attach_list": "附件01_售后关联订单状态核验任务总账.xlsx；附件02_订单与售后状态机规范.xlsx；附件03_商品订单台账.xlsx；附件04_退换货退款售后单台账.xlsx；附件05_售后关联核验规则与判定矩阵.xlsx",
    "long_attach1": f"5份附件分别承载{N_ORD}笔订单×{N_CASE}张售后单的核验任务总账与窗口口径、订单七态与售后三类型十态状态机规范、售后动作对订单状态影响矩阵与冲突类型定义、结构化订单台账（渠道/生命周期时间戳/实付金额/关联售后单号）、结构化售后单台账（类型/状态/节点时间戳/退款金额）及R1-R7核验规则与判定矩阵。核验必须跨附件关联订单时间戳、售后节点、类型兼容集与判定阈值，缺少任一附件都无法唯一复算回溯状态、兼容判定、时间逻辑、金额勾稽、状态机与终态联动结论，因此必须作为长附件提供。",
    "steps": [
        f"读取附件01任务总账与附件02状态机规范，锁定{N_ORD}笔订单、{N_CASE}张售后单、{ORD_S}~{ORD_E}下单窗口、{CASE_S}~{CASE_E}申请窗口与{BASE_DATE}基准日口径：订单七态、售后三类型十态、售后动作对订单状态影响矩阵。",
        f"读取附件03订单台账{N_ORD}笔与附件04售后单台账{N_CASE}张，建立订单号-售后单号索引，逐单复核渠道、下单/付款/发货/签收/完成/取消时间戳、订单状态、实付金额与售后类型/状态/节点时间戳/退款金额。",
        "先做订单存在性与订单状态-时间戳自洽判定：孤儿售后单单独判定，订单状态与时间戳矛盾判订单状态异常。",
        "按申请时间回溯订单状态（未付款→待付款；付款未发货→待发货；发货未签收→已发货；签收未完成→已签收；完成→已完成；取消后→已取消），按售后类型判定申请状态兼容性。",
        "核验时间逻辑：申请≥付款、节点按规范序单调、全部节点≤基准日；核验金额勾稽：退款≤实付、换货=0。",
        "核验售后状态机：声明状态∈类型允许集且=节点回推状态；核验终态联动：已退款→交易关闭、已完成→已完成、已拒绝→非交易关闭、在途→非已取消/交易关闭；订单侧交易关闭须有已退款单支撑。",
        f"按优先级互斥判定{N_CASE}张售后单结论，输出订单状态回溯核验、售后单逐项核验、状态冲突清单、类型与状态分布、分布矩阵、核验口径与规则、统计与核验等工作表，并完成计数/金额/勾稽多维闭合校验。",
    ],
    "golden": GOLDEN,
    "deliverable": "售后关联订单状态核验底稿.xlsx",
    "long_attach2": f"理想回复附件是完整Excel核验底稿，内含{N_CASE}张售后单的记录级逐项判定（订单存在/自洽/回溯状态/类型兼容/时间逻辑/金额勾稽/状态机/终态联动/综合结论）、{N_ORD}笔订单的状态回溯与交易关闭勾稽、{N_CF}张冲突单与{N_ORD_EXC}笔订单异常的冲突清单、类型×状态×结论多维分布矩阵、六项以上统计闭合校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐条证据链、VLOOKUP/COUNTIFS复核、日期边界判定和金额勾稽，因此必须提供。",
    "rubrics": RUBRICS,
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w"), ensure_ascii=False, indent=2)
print("spec.json written")

# ---------- TASK.md ----------
TASK = f"""# TASK · {TID} · 售后关联订单状态核验（P2 / wave_73 T4 / s2=退换货与退款工作流 / s3=核验商品订单状态）

- **题目**：核验商品订单状态（售后关联场景）
- **主体**：{COMPANY}（品牌 {ENTITY}）
- **难度**：high ｜ **meta_hit**：false ｜ **产物**：`deliverables/售后关联订单状态核验底稿.xlsx`（真实公式+缓存）
- **场景区隔**：同波 T3（7709037393492528937）做基础订单状态核验；本题只做**售后关联回溯**与**售后动作对订单状态影响判定**、**状态冲突识别**，不重复基础状态核验。

## 输入（5 附件，只读）
| 附件 | 内容 |
|---|---|
| 附件01 | 核验任务总账：窗口/基准日/口径/输出要求 |
| 附件02 | 订单七态状态机 + 售后三类型十态状态机 + 售后动作影响矩阵 + 冲突类型定义 |
| 附件03 | 商品订单台账 {N_ORD} 笔（四渠道，生命周期时间戳+实付+关联售后单号） |
| 附件04 | 退换货退款售后单台账 {N_CASE} 张（类型/状态/节点时间戳/退款金额） |
| 附件05 | R1-R7 核验规则 + 判定矩阵 + 闭合校验口径 + 边界判例 |

## 核心口径
- 窗口：订单 {ORD_S}~{ORD_E} 下单；售后 {CASE_S}~{CASE_E} 申请；基准日 {BASE_DATE}
- 订单七态：待付款/待发货/已发货/已签收/已完成/已取消/交易关闭
- 售后：退货退款/仅退款/换货 × 受理中~已拒绝十态
- 申请时订单状态回溯：未付款→待付款；付款未发货→待发货；发货未签收→已发货；签收未完成→已签收；完成→已完成；取消后→已取消
- 类型兼容：退货退款/换货须已发货/已签收/已完成；仅退款另允许待发货
- 终态联动：已退款→交易关闭；已完成(换货)→已完成；已拒绝→非交易关闭；在途→非已取消/交易关闭
- 判定优先级互斥：孤儿→订单异常→类型兼容→时间→金额→状态机→联动→一致

## 关键数字（生成后回填）
- 订单 {N_ORD} 笔 / 售后单 {N_CASE} 张；一致 {N_OK} / 冲突 {N_CF}（冲突率 {pct6(N_CF/N_CASE)}）
- 类型分布：退货退款 {TYPE_CNT['退货退款']} / 仅退款 {TYPE_CNT['仅退款']} / 换货 {TYPE_CNT['换货']}
- 状态分布：{dict(CNT_CST)}
- 冲突分布：{CASE_VD}
- 订单异常 {N_ORD_EXC} 笔；售后退款合计 {REFUND_TOTAL:,.2f} 元；已退款单均 {float(avg_ref):,.2f} 元（0.005 边界）
- 有售后订单 {N_WITH} / 无售后 {N_WITHOUT}

## 产物
- `attachments/` 5 份输入台账（只读）
- `deliverables/售后关联订单状态核验底稿.xlsx` 8 表：核验结论总览/订单状态回溯核验/售后单逐项核验/状态冲突清单/类型与状态分布/分布矩阵/核验口径与规则/统计与核验
- `tmp/spec.json` + `tmp/stats.json`
"""
open(os.path.join(PKG, "TASK.md"), "w").write(TASK)

# ---------- docs/tasks/<tid>.md ----------
DOC = f"""---
title: 售后关联订单状态核验
doc_type: other
module: answers
topic: 7709037467601473316
status: stable
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# {TID} · 售后关联订单状态核验（P2 / wave_73 T4）

## 基本信息
| 项 | 值 |
|---|---|
| tid | {TID} |
| s2 / s3 | 退换货与退款工作流 / 核验商品订单状态 |
| industry | 零售电商 |
| difficulty | high |
| meta_hit | false |
| position | 售后订单状态核验专员 |
| 主体 | {COMPANY}（{ENTITY}） |
| 产物 | deliverables/售后关联订单状态核验底稿.xlsx |

## 作答配置
- 附件 5 份（任务总账/状态机规范/订单台账/售后单台账/核验规则矩阵），均只读
- 交付物 1 份 xlsx，8 工作表，真实公式+OOXML缓存
- spec.json：meta_hit=false，ability=spec-pending，rubrics 10×7

## 场景区隔
- 同波 T3（7709037393492528937）= 基础订单状态核验；本题=售后关联回溯+售后动作对订单状态影响判定+状态冲突识别，不重复基础核验。

## 关键数字
- 订单 {N_ORD} / 售后单 {N_CASE}；一致 {N_OK} / 冲突 {N_CF}（{pct6(N_CF/N_CASE)}）
- 订单状态：{ORD_ST_CNT}
- 售后类型：{TYPE_CNT}；售后状态：{dict(CNT_CST)}
- 冲突类型：{CASE_VD}
- 订单异常 {N_ORD_EXC}；退款合计 {REFUND_TOTAL:,.2f}；均额 {float(avg_ref):,.2f}（0.005）
- 有售后 {N_WITH} / 无售后 {N_WITHOUT}；在途 {INFLIGHT_N} / 终态 {TERM_N}

## 产物清单
- attachments/ ×5、deliverables/ ×1、tmp/spec.json + tmp/stats.json + tmp/gen_data.py

## 生成与验证记录
- gen_data.py 一次生成全部产物；{FORMULA_COUNT} 条公式全部通过独立 Python 复算（0 mismatch）
- QA：qa_package.py 目标 0 FAIL / 2 WARN（spec-pending + meta_hit=false 为预期 WARN）
"""
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w").write(DOC)
print("TASK.md + docs written")

# ---------- 品牌禁词扫描（xlsx XML 全量） ----------
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
hits = []
for dp, _, fns in os.walk(PKG):
    for fn in fns:
        if not fn.endswith((".xlsx", ".xlsm")):
            continue
        p = os.path.join(dp, fn)
        try:
            with zipfile.ZipFile(p) as z:
                for nm in z.namelist():
                    if nm.endswith(".xml") or nm.endswith(".rels"):
                        t = z.read(nm).decode("utf-8", "ignore")
                        for b in BANNED:
                            if b in t:
                                hits.append((p, nm, b))
        except Exception as e:
            hits.append((p, "READ-ERR", str(e)))
print("brand scan hits:", hits if hits else "NONE")
assert not hits, hits

# ---------- 收尾断言 ----------
assert FORMULA_COUNT > 200, FORMULA_COUNT
assert len(CASES) == 36 and len(ORDERS) == 72
assert N_CF == sum(1 for c in CASES if c["verdict"] != "一致")
# xlsx 附件计数
att_x = [f for f in os.listdir(ATT) if f.endswith(".xlsx")]
del_x = [f for f in os.listdir(DEL) if f.endswith(".xlsx")]
assert len(att_x) == 5 and len(del_x) == 1, (att_x, del_x)
print("ALL DONE")
