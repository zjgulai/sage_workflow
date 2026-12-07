#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037425339567908 识别数据质量异常（Wave 50 · T4 · P2 meta_hit=false）
场景：棉朵BloomBaby 订单交易域 2026-04 月度批量质检。
内容：完整性/一致性/及时性/有效性四维规则引擎、异常分级处置与修复建议输出。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json。
"""
import json
import os
import random
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, autowidth, write_title  # noqa: E402

TID = "7709037425339567908"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = os.path.join(PKG, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BATCH_MONTH = "2026-04"
MONTH_START = datetime(2026, 4, 1, 0, 0, 0)
MONTH_END = datetime(2026, 5, 1, 0, 0, 0)
CUTOFF = datetime(2026, 5, 2, 9, 0, 0)
WINDOW_TEXT = "2026-04-01 00:00:00 ~ 2026-04-30 23:59:59"
CUTOFF_TEXT = "2026-05-02 09:00:00"

# -----------------------------
# 基础样式与xlsx工具
# -----------------------------
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E79")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def money(v):
    return Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fnum(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def xval(v):
    if isinstance(v, Decimal):
        return float(v)
    return v


def put_note(ws, row, text, ncol=8):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None):
    """写表头与数据行。公式单元格以 (formula, cached_value) 元组传入。"""
    ncol = len(headers)
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 30

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, raw_val in enumerate(row_vals, 1):
            if isinstance(raw_val, tuple) and len(raw_val) == 2 and isinstance(raw_val[0], str) and raw_val[0].startswith("="):
                formula_str, cached_val = raw_val
                cell = ws.cell(row=r, column=c_idx, value=formula_str)
                if formula_cache is not None and sheet_name is not None:
                    coord = f"{get_column_letter(c_idx)}{r}"
                    formula_cache[(sheet_name, coord)] = cached_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=xval(raw_val))
            cell.border = THIN_BORDER
            if is_last:
                cell.font = HDR_FONT
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    """保存openpyxl工作簿，并把公式缓存值写入OOXML <v>节点。"""
    wb.save(path)
    if not formula_cache:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt

    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        name = s_el.attrib["name"]
        rid = s_el.attrib[f"{{{r_ns}}}id"]
        sheet_to_xml[name] = rid_to_target[rid]

    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
        by_xml[sheet_to_xml[sname]][coord] = cval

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


def write_simple_sheet(wb, name, title, headers, rows, widths, fmts=None):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    write_sheet_table(ws, 2, headers, rows, widths=widths, fmts=fmts)
    ws.freeze_panes = "A3"
    return ws


# -----------------------------
# 业务维度与规则目录
# -----------------------------
CHANNELS = [
    ("TM", "天猫旗舰店", 36),
    ("JD", "京东自营", 24),
    ("DY", "抖音电商", 48),
    ("PD", "拼多多旗舰店", 48),
    ("XHS", "小红书商城", 48),
    ("WX", "微信小程序", 24),
]
CHANNEL_NAME = {c[0]: c[1] for c in CHANNELS}
CHANNEL_SLA = {c[0]: c[2] for c in CHANNELS}
VALID_CHANNEL_CODES = set(CHANNEL_NAME)

VALID_STATUSES = ["待支付", "已支付", "已发货", "已完成", "已取消", "部分退款", "已退款"]
PAID_STATUSES = {"已支付", "已发货", "已完成", "部分退款", "已退款"}
SHIP_STATUSES = {"已发货", "已完成", "部分退款", "已退款"}
REFUND_STATUSES = {"部分退款", "已退款"}
VALID_WAREHOUSES = {"SH-QP", "GZ-HP", "CD-SL"}
VALID_CARRIERS = {"SF", "ZTO", "YT", "JD"}

PRODUCTS = [
    ("NB-Pull", "拉拉裤NB", "纸尿裤/拉拉裤", Decimal("92.00")),
    ("NB-DB01", "纸尿裤日用NB", "纸尿裤/拉拉裤", Decimal("70.00")),
    ("CS-200", "提篮式安全座椅", "出行大件", Decimal("988.00")),
    ("FW-80", "婴儿湿巾80抽", "耗材洗护", Decimal("35.00")),
    ("BF-150", "防胀气奶瓶150ml", "喂养用品", Decimal("63.00")),
    ("BS-300", "二类婴儿洗发沐浴", "耗材洗护", Decimal("63.00")),
    ("SW-60", "婴儿恒温睡袋", "睡眠家居", Decimal("159.00")),
    ("BT-120", "新生儿棉柔床品套件", "睡眠家居", Decimal("229.00")),
]
PRODUCT_INFO = {p[0]: p for p in PRODUCTS}
WAREHOUSE_LIST = ["SH-QP", "GZ-HP", "CD-SL"]
CARRIER_LIST = ["SF", "ZTO", "YT", "JD"]
REGIONS = ["上海", "江苏", "浙江", "广东", "北京", "四川", "湖北", "山东"]
PAY_CHANNELS = ["支付宝", "微信支付", "银联云闪付", "京东支付", "抖音支付"]

RULES = [
    dict(rule_id="DQ-C-01", dimension="完整性", name="订单头必填字段完整", severity="L3-一般",
         scope="全部订单头记录",
         logic="订单号/渠道/下单时间/买家/区域/状态/币种/金额/运费/应付/入仓时间/来源系统均非空",
         threshold="缺失字段数=0", owner="订单域数据Owner", sla="T+3批量修复",
         action="补全OMS主档字段并回写质检批次", root_cause="OMS接口字段映射缺省或上游档案回填失败"),
    dict(rule_id="DQ-C-02", dimension="完整性", name="非取消订单明细覆盖", severity="L2-严重",
         scope="订单状态≠已取消的订单",
         logic="每笔非取消订单至少存在1行订单明细", threshold="缺失明细订单数=0",
         owner="OMS接口运维组", sla="T+1修复并复核",
         action="重跑订单明细采集批次并核对接口分页", root_cause="订单明细接口分页漏拉或消息消费丢失"),
    dict(rule_id="DQ-C-03", dimension="完整性", name="支付流水覆盖", severity="L1-致命",
         scope="已支付/已发货/已完成/部分退款/已退款订单",
         logic="每笔支付必需订单必须存在支付成功流水", threshold="缺失支付流水订单数=0",
         owner="支付清结算Owner", sla="T+0 4小时止血",
         action="冻结异常订单清分并回捞支付网关流水重建", root_cause="支付网关回调丢失或清分批次断档"),
    dict(rule_id="DQ-C-04", dimension="完整性", name="履约事件覆盖", severity="L2-严重",
         scope="已发货/已完成/部分退款/已退款订单",
         logic="每笔履约必需订单必须存在WMS发货回传事件", threshold="缺失履约事件订单数=0",
         owner="仓储履约数据Owner", sla="T+1修复并复核",
         action="补偿重传WMS发货事件并复核消息队列", root_cause="WMS回传消息积压或事件ID映射失败"),
    dict(rule_id="DQ-K-01", dimension="一致性", name="订单头与明细金额一致", severity="L1-致命",
         scope="存在订单明细的订单",
         logic="订单应付金额=Σ(明细应付)+运费-订单券，容差≤0.01元", threshold="差异绝对值≤0.01元",
         owner="交易数据工程组", sla="T+0 4小时止血",
         action="重算促销分摊并更正订单应付金额", root_cause="优惠分摊引擎尾差或订单头快照未刷新"),
    dict(rule_id="DQ-K-02", dimension="一致性", name="支付金额与应付一致", severity="L1-致命",
         scope="存在支付成功流水的订单",
         logic="支付成功金额与订单应付金额差异≤0.01元", threshold="差异绝对值≤0.01元",
         owner="支付清结算Owner", sla="T+0 4小时止血",
         action="冻结差异订单结算并发起支付流水回捞对账", root_cause="支付通道 partial capture 或重复扣款冲正未回写"),
    dict(rule_id="DQ-K-03", dimension="一致性", name="退款金额三方一致", severity="L1-致命",
         scope="部分退款/已退款且明细与支付流水齐全的订单",
         logic="支付退款金额=订单明细退款金额合计，容差≤0.01元", threshold="差异绝对值≤0.01元",
         owner="售后退款Owner", sla="T+0 4小时止血",
         action="逐笔核对售后单、支付退款单与明细退款行并修正", root_cause="售后系统退款金额与支付退款指令不同步"),
    dict(rule_id="DQ-K-04", dimension="一致性", name="发货数量与明细一致", severity="L2-严重",
         scope="存在WMS发货事件且明细齐全的订单",
         logic="WMS发货数量=订单明细商品数量合计", threshold="数量差异=0",
         owner="仓储履约数据Owner", sla="T+1修复并复核",
         action="复核WMS出库数量并补偿重发明细级包裹事件", root_cause="拆合包裹回传数量聚合错误或漏拣冲正未同步"),
    dict(rule_id="DQ-T-01", dimension="及时性", name="交易数据入仓及时", severity="L3-一般",
         scope="全部订单头记录",
         logic="ODS入仓时间-下单时间≤2小时", threshold="延迟≤2小时",
         owner="数据平台运维组", sla="T+3批量修复",
         action="补跑ODS增量消费并排查Kafka消费滞后", root_cause="交易Topic消费lag或批量调度窗口拥堵"),
    dict(rule_id="DQ-T-02", dimension="及时性", name="支付确认及时", severity="L3-一般",
         scope="存在支付成功流水的订单",
         logic="支付成功时间-下单时间≤30分钟", threshold="延迟≤30分钟",
         owner="支付清结算Owner", sla="T+3批量修复",
         action="补扫支付异步通知并核查支付回调链路", root_cause="支付异步通知延迟或主动查询补偿任务漏扫"),
    dict(rule_id="DQ-T-03", dimension="及时性", name="履约发货及时", severity="L2-严重",
         scope="同时具备支付成功流水与WMS发货事件的订单",
         logic="发货时间-支付成功时间≤渠道承诺SLA（24/36/48小时）", threshold="超出SLA小时数=0",
         owner="仓储履约运营组", sla="T+1修复并复核",
         action="触发仓库SLA复盘并对延迟订单补发履约预警", root_cause="大促波次拣货排队或仓间调拨回传延迟"),
    dict(rule_id="DQ-T-04", dimension="及时性", name="售后退款到账及时", severity="L3-一般",
         scope="存在退款申请与退款成功时间的售后订单",
         logic="退款成功时间-退款申请时间≤72小时", threshold="延迟≤72小时",
         owner="售后退款Owner", sla="T+3批量修复",
         action="督办退款通道并执行失败重试/人工出款复核", root_cause="支付通道退款排队或银行卡通道失败重试滞后"),
    dict(rule_id="DQ-V-01", dimension="有效性", name="订单号格式与渠道前缀有效", severity="L2-严重",
         scope="全部订单头记录",
         logic="订单号必须为<渠道编码>-<8位日期>-<6位序列>，且前缀与订单渠道一致", threshold="无效订单号=0",
         owner="OMS接口运维组", sla="T+1修复并复核",
         action="修复订单号生成器前缀校验并重建异常映射", root_cause="渠道订单号生成器版本混用或前缀映射错配"),
    dict(rule_id="DQ-V-02", dimension="有效性", name="批次边界与枚举值有效", severity="L2-严重",
         scope="全部订单头记录",
         logic="下单时间必须落在2026-04且不晚于质检截止；状态枚举与币种CNY合法", threshold="越界/非法枚举=0",
         owner="交易数据工程组", sla="T+1修复并复核",
         action="剔除越界记录并修复状态/币种枚举映射", root_cause="月度批次边界参数错误或字典版本未同步"),
    dict(rule_id="DQ-V-03", dimension="有效性", name="明细数量金额取值有效", severity="L1-致命",
         scope="全部订单明细行",
         logic="数量>0、单价≥0、优惠∈[0,明细总额]、退款数量/金额不超可退范围", threshold="无效明细行=0",
         owner="交易数据工程组", sla="T+0 4小时止血",
         action="回冲错误明细并上线金额数量入参拦截", root_cause="售后/促销接口负值校验缺失或单位换算错误"),
    dict(rule_id="DQ-V-04", dimension="有效性", name="仓配枚举有效", severity="L3-一般",
         scope="全部WMS发货事件",
         logic="仓库编码∈{SH-QP,GZ-HP,CD-SL}且承运商∈{SF,ZTO,YT,JD}", threshold="非法仓配枚举=0",
         owner="仓储履约数据Owner", sla="T+3批量修复",
         action="同步仓配枚举字典并重传非法事件", root_cause="新仓/新承运商字典未发布或WMS测试编码流入生产"),
]
RULE_BY_ID = {r["rule_id"]: r for r in RULES}

# -----------------------------
# 1. 自下而上生成基础交易数据
# -----------------------------
rng = random.Random(20260430)
ORDER_COUNT = 360
statuses = (
    ["已完成"] * 224 + ["已发货"] * 38 + ["已支付"] * 28 +
    ["部分退款"] * 28 + ["已退款"] * 12 + ["待支付"] * 12 + ["已取消"] * 18
)
assert len(statuses) == ORDER_COUNT
rng.shuffle(statuses)

orders = []
lines = []
payments = {}
warehouses = {}

for i in range(1, ORDER_COUNT + 1):
    row_key = f"OROW{i:04d}"
    status = statuses[i - 1]
    ch_code, ch_name, sla_h = CHANNELS[(i * 5 + i // 7) % len(CHANNELS)]
    if status in REFUND_STATUSES:
        day = ((i * 5) % 24) + 1
    else:
        day = ((i * 7) % 30) + 1
    hour = 8 + ((i * 11) % 15)  # 08..22
    minute = (i * 13) % 60
    second = (i * 17) % 60
    ot = datetime(2026, 4, day, hour, minute, second)
    oid = f"{ch_code}-{ot:%Y%m%d}-{200000 + i:06d}"
    order = dict(
        row_key=row_key,
        order_id=oid,
        channel_code=ch_code,
        channel_name=ch_name,
        order_time=ot,
        buyer_id=f"BUY{(760000 + i * 37):08d}",
        receiver_region=REGIONS[(i * 3) % len(REGIONS)],
        order_status=status,
        currency="CNY",
        item_gross_amount=Decimal("0.00"),
        item_discount_amount=Decimal("0.00"),
        order_coupon_amount=Decimal("0.00"),
        shipping_fee=Decimal("0.00"),
        order_payable_amount=Decimal("0.00"),
        data_landed_time=ot + timedelta(minutes=8 + (i * 7) % 92),
        source_system="OMS-A" if i % 3 else "OMS-B",
        batch_month=BATCH_MONTH,
    )
    orders.append(order)

    # 每笔订单生成1~3行明细。取消订单也保留下单快照明细。
    u = rng.random()
    n_lines = 1 if u < 0.55 else (2 if u < 0.85 else 3)
    chosen = rng.sample(PRODUCTS, n_lines)
    for ln, (sku, pname, cat, price) in enumerate(chosen, 1):
        qty = 1 + ((i + ln * 2) % 3)
        if sku == "CS-200":
            qty = 1
        gross = money(price * qty)
        disc_rate = Decimal("0.00")
        if (i + ln) % 5 == 0:
            disc_rate = Decimal("0.05")
        elif (i + ln) % 11 == 0:
            disc_rate = Decimal("0.08")
        discount = money(gross * disc_rate)
        payable = money(gross - discount)
        wh = WAREHOUSE_LIST[(i + ln) % len(WAREHOUSE_LIST)]
        lines.append(dict(
            row_key=row_key,
            line_id=f"{oid}-L{ln:02d}",
            order_id=oid,
            line_no=ln,
            sku=sku,
            product_name=pname,
            category=cat,
            qty=qty,
            unit_price=money(price),
            line_gross_amount=gross,
            line_discount_amount=discount,
            line_payable_amount=payable,
            refund_qty=0,
            refund_amount=Decimal("0.00"),
            warehouse_code=wh,
            line_status="正常",
        ))

    def refresh_amounts(o):
        ls = [x for x in lines if x["row_key"] == o["row_key"]]
        gross = sum((x["line_gross_amount"] for x in ls), Decimal("0.00"))
        disc = sum((x["line_discount_amount"] for x in ls), Decimal("0.00"))
        net = money(gross - disc)
        coupon = Decimal("20.00") if net >= Decimal("299.00") else (Decimal("10.00") if net >= Decimal("159.00") else Decimal("0.00"))
        ship_fee = Decimal("0.00") if net - coupon >= Decimal("99.00") else Decimal("8.00")
        o["item_gross_amount"] = money(gross)
        o["item_discount_amount"] = money(disc)
        o["order_coupon_amount"] = money(coupon)
        o["shipping_fee"] = money(ship_fee)
        o["order_payable_amount"] = money(net - coupon + ship_fee)

    refresh_amounts(order)

    # 支付成功流水：待支付/已取消无支付成功流水。
    if status in PAID_STATUSES:
        pay_time = ot + timedelta(minutes=3 + (i * 7) % 22)
        fee = money(order["order_payable_amount"] * Decimal("0.006"))
        payments[row_key] = dict(
            row_key=row_key,
            payment_id=f"PAY-{202604000000 + i:08d}",
            order_id=oid,
            payment_channel=PAY_CHANNELS[(i * 2) % len(PAY_CHANNELS)],
            payment_status="成功",
            pay_success_time=pay_time,
            pay_amount=order["order_payable_amount"],
            channel_fee=fee,
            refund_apply_time=None,
            refund_success_time=None,
            refund_amount_payment=Decimal("0.00"),
            refund_status="无退款",
            settlement_batch_id=f"SET-202604{(i % 30) + 1:02d}",
        )

    # 售后退款明细：部分退款退首行1件；已退款退全部商品行。
    if status in REFUND_STATUSES:
        ls = [x for x in lines if x["row_key"] == row_key]
        if status == "部分退款":
            target = ls[0]
            target["refund_qty"] = 1
            target["refund_amount"] = money(target["line_payable_amount"] / Decimal(str(target["qty"])))
            target["line_status"] = "部分退款"
        else:
            for target in ls:
                target["refund_qty"] = target["qty"]
                target["refund_amount"] = target["line_payable_amount"]
                target["line_status"] = "已退款"
        refund_sum = sum((x["refund_amount"] for x in ls), Decimal("0.00"))
        apply_time = ot + timedelta(days=2 + (i % 4), hours=(i * 3) % 9)
        success_time = apply_time + timedelta(hours=12 + (i * 5) % 34)
        if success_time > CUTOFF - timedelta(hours=2):
            success_time = CUTOFF - timedelta(hours=2)
        payments[row_key]["refund_apply_time"] = apply_time
        payments[row_key]["refund_success_time"] = success_time
        payments[row_key]["refund_amount_payment"] = money(refund_sum)
        payments[row_key]["refund_status"] = "退款成功"

    # WMS发货事件：支付后按渠道SLA内发货。
    if status in SHIP_STATUSES:
        pay_time = payments[row_key]["pay_success_time"]
        ship_time = pay_time + timedelta(hours=8 + (i % 15), minutes=(i * 3) % 60)
        qty_sum = sum(x["qty"] for x in lines if x["row_key"] == row_key)
        warehouses[row_key] = dict(
            row_key=row_key,
            ship_event_id=f"SHP-{30400000 + i:08d}",
            order_id=oid,
            warehouse_code=WAREHOUSE_LIST[i % len(WAREHOUSE_LIST)],
            ship_time=ship_time,
            ship_qty=qty_sum,
            carrier_code=CARRIER_LIST[(i * 3) % len(CARRIER_LIST)],
            shipment_status="已发货",
            event_received_time=ship_time + timedelta(minutes=12 + (i % 18)),
            parcel_count=1 if qty_sum <= 3 else 2,
        )

lines_by_order = defaultdict(list)
for ln in lines:
    lines_by_order[ln["row_key"]].append(ln)
order_by_key = {o["row_key"]: o for o in orders}


def order_qty_sum(row_key):
    return sum(x["qty"] for x in lines_by_order.get(row_key, []))


def order_line_payable_sum(row_key):
    return sum((x["line_payable_amount"] for x in lines_by_order.get(row_key, [])), Decimal("0.00"))


def order_refund_line_sum(row_key):
    return sum((x["refund_amount"] for x in lines_by_order.get(row_key, [])), Decimal("0.00"))


# -----------------------------
# 2. 注入可解释的确定性异常（底层生成，不用结果硬编码）
# -----------------------------
used_keys = set()
mutation_notes = defaultdict(list)


def pick_orders(n, predicate, label):
    chosen = [o for o in orders if predicate(o) and o["row_key"] not in used_keys]
    assert len(chosen) >= n, f"{label}: 可选订单不足 {len(chosen)}<{n}"
    out = chosen[:n]
    for o in out:
        used_keys.add(o["row_key"])
    return out


# C01：7笔订单头安全字段缺失。
c01_orders = pick_orders(7, lambda o: True, "C01")
for idx, o in enumerate(c01_orders):
    field = ["buyer_id", "receiver_region", "source_system"][idx % 3]
    o[field] = None
    mutation_notes[o["row_key"]].append(f"C01缺失:{field}")

# C02：5笔待支付订单明细整批缺失。
c02_orders = pick_orders(5, lambda o: o["order_status"] == "待支付", "C02")
for o in c02_orders:
    for ln in list(lines_by_order[o["row_key"]]):
        lines.remove(ln)
    lines_by_order[o["row_key"]] = []
    mutation_notes[o["row_key"]].append("C02明细缺失")

# C03：4笔已支付订单支付流水缺失。
c03_orders = pick_orders(4, lambda o: o["order_status"] == "已支付", "C03")
for o in c03_orders:
    payments.pop(o["row_key"], None)
    mutation_notes[o["row_key"]].append("C03支付流水缺失")

# C04：6笔已发货订单WMS事件缺失。
c04_orders = pick_orders(6, lambda o: o["order_status"] == "已发货", "C04")
for o in c04_orders:
    warehouses.pop(o["row_key"], None)
    mutation_notes[o["row_key"]].append("C04履约事件缺失")

# K01：8笔订单头应付与明细不一致；支付跟随错误订单头，避免与K02混淆。
k01_orders = pick_orders(8, lambda o: o["row_key"] in payments and len(lines_by_order[o["row_key"]]) > 0, "K01")
for idx, o in enumerate(k01_orders):
    delta = Decimal("4.70") + Decimal(idx) * Decimal("0.30")
    o["order_payable_amount"] = money(o["order_payable_amount"] + delta)
    if o["row_key"] in payments:
        payments[o["row_key"]]["pay_amount"] = money(payments[o["row_key"]]["pay_amount"] + delta)
    mutation_notes[o["row_key"]].append(f"K01头明细差异:{delta}")

# K02：7笔支付金额与应付不一致。
k02_orders = pick_orders(7, lambda o: o["row_key"] in payments, "K02")
for idx, o in enumerate(k02_orders):
    delta = Decimal("3.20") + Decimal(idx) * Decimal("0.40")
    sign = Decimal("1") if idx % 2 == 0 else Decimal("-1")
    payments[o["row_key"]]["pay_amount"] = money(payments[o["row_key"]]["pay_amount"] + sign * delta)
    mutation_notes[o["row_key"]].append(f"K02支付差异:{sign * delta}")

# K03：5笔售后订单支付退款与明细退款不一致。
k03_orders = pick_orders(5, lambda o: o["order_status"] in REFUND_STATUSES and o["row_key"] in payments, "K03")
for idx, o in enumerate(k03_orders):
    delta = Decimal("2.50") + Decimal(idx) * Decimal("0.50")
    payments[o["row_key"]]["refund_amount_payment"] = money(payments[o["row_key"]]["refund_amount_payment"] + delta)
    mutation_notes[o["row_key"]].append(f"K03退款差异:{delta}")

# K04：5笔WMS发货数量与明细数量不一致。
k04_orders = pick_orders(5, lambda o: o["row_key"] in warehouses and order_qty_sum(o["row_key"]) >= 2, "K04")
for idx, o in enumerate(k04_orders):
    wh = warehouses[o["row_key"]]
    wh["ship_qty"] = max(1, wh["ship_qty"] + (1 if idx % 2 == 0 else -1))
    mutation_notes[o["row_key"]].append("K04发货数量差异")

# T01：9笔交易数据入仓延迟。
t01_orders = pick_orders(9, lambda o: True, "T01")
for idx, o in enumerate(t01_orders):
    o["data_landed_time"] = o["order_time"] + timedelta(hours=2, minutes=18 + idx * 4)
    mutation_notes[o["row_key"]].append("T01入仓延迟")

# T02：8笔已支付订单支付确认延迟；选未履约状态避免污染T03。
t02_orders = pick_orders(8, lambda o: o["order_status"] == "已支付" and o["row_key"] in payments, "T02")
for idx, o in enumerate(t02_orders):
    payments[o["row_key"]]["pay_success_time"] = o["order_time"] + timedelta(minutes=38 + idx * 3)
    mutation_notes[o["row_key"]].append("T02支付确认延迟")

# T03：11笔履约发货超渠道SLA；限定早期订单保证截止前已回传。
t03_orders = pick_orders(
    11,
    lambda o: o["row_key"] in warehouses and o["row_key"] in payments and o["order_time"] < datetime(2026, 4, 27),
    "T03",
)
for idx, o in enumerate(t03_orders):
    pay = payments[o["row_key"]]
    wh = warehouses[o["row_key"]]
    wh["ship_time"] = pay["pay_success_time"] + timedelta(hours=CHANNEL_SLA[o["channel_code"]] + 3 + idx % 6, minutes=17)
    wh["event_received_time"] = wh["ship_time"] + timedelta(minutes=20)
    mutation_notes[o["row_key"]].append("T03发货超SLA")

# T04：6笔售后退款到账超72小时；限定早期订单保证截止前已到账。
t04_orders = pick_orders(
    6,
    lambda o: o["order_status"] in REFUND_STATUSES and o["row_key"] in payments and o["order_time"] < datetime(2026, 4, 23),
    "T04",
)
for idx, o in enumerate(t04_orders):
    pay = payments[o["row_key"]]
    pay["refund_success_time"] = pay["refund_apply_time"] + timedelta(hours=78 + idx * 3)
    mutation_notes[o["row_key"]].append("T04退款到账延迟")


def rename_order(row_key, new_oid):
    o = order_by_key[row_key]
    old_oid = o["order_id"]
    o["order_id"] = new_oid
    for ln in lines_by_order.get(row_key, []):
        ln["order_id"] = new_oid
        ln["line_id"] = ln["line_id"].replace(old_oid, new_oid)
    if row_key in payments:
        payments[row_key]["order_id"] = new_oid
    if row_key in warehouses:
        warehouses[row_key]["order_id"] = new_oid


# V01：6笔订单号格式/渠道前缀异常，跨表同步异常号以保持可关联。
v01_orders = pick_orders(6, lambda o: True, "V01")
for idx, o in enumerate(v01_orders):
    old = o["order_id"]
    parts = old.split("-")
    if idx == 0:
        new = old.lower()
    elif idx == 1:
        new = "XX-" + parts[1] + "-" + parts[2]
    elif idx == 2:
        new = parts[0] + "-" + parts[1] + "-" + parts[2][:5]
    elif idx == 3:
        new = parts[0] + "_" + parts[1] + "-" + parts[2]
    elif idx == 4:
        new = parts[0] + parts[1] + "-" + parts[2]
    else:
        other = "JD" if o["channel_code"] != "JD" else "TM"
        new = other + "-" + parts[1] + "-" + parts[2]
    rename_order(o["row_key"], new)
    mutation_notes[o["row_key"]].append("V01订单号无效")


def shift_order_times(row_key, new_order_time):
    o = order_by_key[row_key]
    delta = new_order_time - o["order_time"]
    o["order_time"] = new_order_time
    if o["data_landed_time"]:
        o["data_landed_time"] += delta
    if row_key in payments:
        p = payments[row_key]
        for fld in ("pay_success_time", "refund_apply_time", "refund_success_time"):
            if p.get(fld):
                p[fld] += delta
    if row_key in warehouses:
        w = warehouses[row_key]
        for fld in ("ship_time", "event_received_time"):
            if w.get(fld):
                w[fld] += delta


# V02：7笔批次边界/枚举异常。
v02_time_candidates = pick_orders(7, lambda o: True, "V02")
for idx, o in enumerate(v02_time_candidates):
    if idx in (0, 1):
        o["currency"] = "USD"
        mutation_notes[o["row_key"]].append("V02币种非法")
    elif idx in (2, 3):
        o["order_status"] = "已关闭"
        mutation_notes[o["row_key"]].append("V02状态非法")
    elif idx == 4:
        shift_order_times(o["row_key"], datetime(2026, 3, 31, 22, 40, 0))
        mutation_notes[o["row_key"]].append("V02上月越界")
    elif idx == 5:
        shift_order_times(o["row_key"], datetime(2026, 5, 1, 23, 20, 0))
        mutation_notes[o["row_key"]].append("V02下月越界")
    else:
        shift_order_times(o["row_key"], datetime(2026, 5, 2, 10, 5, 0))
        mutation_notes[o["row_key"]].append("V02晚于截止")

# V03：8行明细数量/金额取值无效。选已支付订单，避免仓储数量联动。
v03_orders = pick_orders(8, lambda o: o["order_status"] == "已支付" and len(lines_by_order[o["row_key"]]) > 0, "V03")
v03_line_ids = []
for idx, o in enumerate(v03_orders):
    ln = lines_by_order[o["row_key"]][0]
    if idx == 0:
        ln["qty"] = 0
    elif idx == 1:
        ln["qty"] = -1
    elif idx == 2:
        ln["unit_price"] = Decimal("-0.01")
    elif idx == 3:
        ln["line_discount_amount"] = money(ln["line_gross_amount"] + Decimal("1.00"))
    elif idx == 4:
        ln["refund_qty"] = ln["qty"] + 1
    elif idx == 5:
        ln["refund_amount"] = Decimal("-1.00")
    elif idx == 6:
        ln["refund_amount"] = money(ln["line_payable_amount"] + Decimal("1.00"))
    else:
        ln["qty"] = 0
        ln["line_discount_amount"] = Decimal("0.00")
    ln["line_gross_amount"] = money(ln["unit_price"] * Decimal(str(ln["qty"])))
    if idx == 3:
        # 保留“优惠大于明细总额”的原始证据，不覆盖注入值。
        pass
    else:
        ln["line_discount_amount"] = money(ln["line_discount_amount"])
    ln["line_payable_amount"] = money(ln["line_gross_amount"] - ln["line_discount_amount"])
    v03_line_ids.append(ln["line_id"])

    ls = lines_by_order[o["row_key"]]
    gross = sum((x["line_gross_amount"] for x in ls), Decimal("0.00"))
    disc = sum((x["line_discount_amount"] for x in ls), Decimal("0.00"))
    o["item_gross_amount"] = money(gross)
    o["item_discount_amount"] = money(disc)
    o["order_payable_amount"] = money(gross - disc + o["shipping_fee"] - o["order_coupon_amount"])
    if o["row_key"] in payments:
        payments[o["row_key"]]["pay_amount"] = o["order_payable_amount"]
    mutation_notes[o["row_key"]].append("V03明细取值无效")

# V04：6条仓配枚举非法。
v04_orders = pick_orders(6, lambda o: o["row_key"] in warehouses, "V04")
for idx, o in enumerate(v04_orders):
    wh = warehouses[o["row_key"]]
    if idx % 2 == 0:
        wh["warehouse_code"] = "SZ-TEST"
        mutation_notes[o["row_key"]].append("V04仓库非法")
    else:
        wh["carrier_code"] = "TESTEXP"
        mutation_notes[o["row_key"]].append("V04承运商非法")

# -----------------------------
# 3. 四维规则引擎实算
# -----------------------------
def valid_order_id(order):
    oid = order["order_id"]
    m = re.match(r"^([A-Z]{2,3})-(\d{8})-(\d{6})$", oid or "")
    return bool(m and m.group(1) == order["channel_code"])


def hours_between(later, earlier):
    return (later - earlier).total_seconds() / 3600.0


def minutes_between(later, earlier):
    return (later - earlier).total_seconds() / 60.0


eval_counts = {r["rule_id"]: 0 for r in RULES}
hit_counts = {r["rule_id"]: 0 for r in RULES}
hits = []


def add_hit(rule_id, obj_type, obj_id, order, fact, measured, threshold):
    rule = RULE_BY_ID[rule_id]
    hit_counts[rule_id] += 1
    hits.append(dict(
        rule_id=rule_id,
        dimension=rule["dimension"],
        severity=rule["severity"],
        object_type=obj_type,
        object_id=obj_id,
        row_key=order["row_key"],
        order_id=order["order_id"],
        channel=order["channel_name"],
        status=order["order_status"],
        fact=fact,
        measured=measured,
        threshold=threshold,
        owner=rule["owner"],
        sla=rule["sla"],
        action=rule["action"],
        root_cause=rule["root_cause"],
        recheck_status="待修复复核",
    ))


required_fields = [
    ("order_id", "订单号"), ("channel_code", "渠道编码"), ("order_time", "下单时间"),
    ("buyer_id", "买家ID"), ("receiver_region", "收货区域"), ("order_status", "订单状态"),
    ("currency", "币种"), ("item_gross_amount", "商品总额"), ("item_discount_amount", "明细优惠"),
    ("order_coupon_amount", "订单券"), ("shipping_fee", "运费"), ("order_payable_amount", "订单应付"),
    ("data_landed_time", "ODS入仓时间"), ("source_system", "来源系统"),
]

for o in orders:
    rk = o["row_key"]
    ls = lines_by_order.get(rk, [])
    pay = payments.get(rk)
    wh = warehouses.get(rk)

    # C01
    eval_counts["DQ-C-01"] += 1
    missing = [label for fld, label in required_fields if o.get(fld) in (None, "")]
    if missing:
        add_hit("DQ-C-01", "订单头", rk, o, "必填字段缺失：" + "、".join(missing), len(missing), "缺失字段数=0")

    # C02
    if o["order_status"] != "已取消":
        eval_counts["DQ-C-02"] += 1
        if len(ls) == 0:
            add_hit("DQ-C-02", "订单头", rk, o, "非取消订单无订单明细行", 0, "明细行数≥1")

    # C03
    if o["order_status"] in PAID_STATUSES:
        eval_counts["DQ-C-03"] += 1
        if not pay:
            add_hit("DQ-C-03", "订单头", rk, o, "支付必需订单无支付成功流水", 0, "支付流水数≥1")

    # C04
    if o["order_status"] in SHIP_STATUSES:
        eval_counts["DQ-C-04"] += 1
        if not wh:
            add_hit("DQ-C-04", "订单头", rk, o, "履约必需订单无WMS发货回传事件", 0, "履约事件数≥1")

    # K01
    if ls:
        eval_counts["DQ-K-01"] += 1
        recalculated = money(order_line_payable_sum(rk) + o["shipping_fee"] - o["order_coupon_amount"])
        diff = money(o["order_payable_amount"] - recalculated)
        if abs(diff) > Decimal("0.01"):
            add_hit("DQ-K-01", "订单头", rk, o,
                    f"订单应付{o['order_payable_amount']} vs 明细重算{recalculated}，差异{diff}",
                    float(diff), "绝对差异≤0.01元")

    # K02
    if pay:
        eval_counts["DQ-K-02"] += 1
        diff = money(pay["pay_amount"] - o["order_payable_amount"])
        if abs(diff) > Decimal("0.01"):
            add_hit("DQ-K-02", "支付流水", pay["payment_id"], o,
                    f"支付金额{pay['pay_amount']} vs 订单应付{o['order_payable_amount']}，差异{diff}",
                    float(diff), "绝对差异≤0.01元")

    # K03
    if o["order_status"] in REFUND_STATUSES and pay and ls:
        eval_counts["DQ-K-03"] += 1
        line_refund = money(order_refund_line_sum(rk))
        diff = money(pay["refund_amount_payment"] - line_refund)
        if abs(diff) > Decimal("0.01"):
            add_hit("DQ-K-03", "支付流水", pay["payment_id"], o,
                    f"支付退款{pay['refund_amount_payment']} vs 明细退款{line_refund}，差异{diff}",
                    float(diff), "绝对差异≤0.01元")

    # K04
    if wh and ls:
        eval_counts["DQ-K-04"] += 1
        qty_diff = wh["ship_qty"] - order_qty_sum(rk)
        if qty_diff != 0:
            add_hit("DQ-K-04", "履约事件", wh["ship_event_id"], o,
                    f"WMS发货数量{wh['ship_qty']} vs 明细数量{order_qty_sum(rk)}，差异{qty_diff}",
                    qty_diff, "数量差异=0")

    # T01
    eval_counts["DQ-T-01"] += 1
    landing_h = hours_between(o["data_landed_time"], o["order_time"])
    if landing_h > 2:
        add_hit("DQ-T-01", "订单头", rk, o,
                f"ODS入仓耗时{landing_h:.2f}小时，超过2小时阈值",
                round(landing_h, 2), "≤2小时")

    # T02
    if pay:
        eval_counts["DQ-T-02"] += 1
        pay_m = minutes_between(pay["pay_success_time"], o["order_time"])
        if pay_m > 30:
            add_hit("DQ-T-02", "支付流水", pay["payment_id"], o,
                    f"支付确认耗时{pay_m:.1f}分钟，超过30分钟阈值",
                    round(pay_m, 1), "≤30分钟")

    # T03
    if pay and wh:
        eval_counts["DQ-T-03"] += 1
        sla_h = CHANNEL_SLA[o["channel_code"]]
        ship_h = hours_between(wh["ship_time"], pay["pay_success_time"])
        if ship_h > sla_h:
            add_hit("DQ-T-03", "履约事件", wh["ship_event_id"], o,
                    f"支付后{ship_h:.2f}小时发货，超过{o['channel_name']}SLA {sla_h}小时",
                    round(ship_h - sla_h, 2), f"≤{sla_h}小时")

    # T04
    if pay and pay.get("refund_apply_time") and pay.get("refund_success_time"):
        eval_counts["DQ-T-04"] += 1
        refund_h = hours_between(pay["refund_success_time"], pay["refund_apply_time"])
        if refund_h > 72:
            add_hit("DQ-T-04", "支付流水", pay["payment_id"], o,
                    f"退款到账耗时{refund_h:.2f}小时，超过72小时阈值",
                    round(refund_h, 2), "≤72小时")

    # V01
    eval_counts["DQ-V-01"] += 1
    if not valid_order_id(o):
        add_hit("DQ-V-01", "订单头", rk, o,
                f"订单号{o['order_id']}不符合<渠道编码>-<8位日期>-<6位序列>或前缀与渠道{o['channel_code']}不一致",
                o["order_id"], "格式合法且前缀一致")

    # V02
    eval_counts["DQ-V-02"] += 1
    v02_bad = []
    if o["order_time"] < MONTH_START or o["order_time"] >= MONTH_END:
        v02_bad.append("下单时间不在2026-04批次")
    if o["order_time"] > CUTOFF:
        v02_bad.append("下单时间晚于质检截止")
    if o["order_status"] not in VALID_STATUSES:
        v02_bad.append(f"非法状态{o['order_status']}")
    if o["currency"] != "CNY":
        v02_bad.append(f"非法币种{o['currency']}")
    if v02_bad:
        add_hit("DQ-V-02", "订单头", rk, o, "；".join(v02_bad), len(v02_bad), "批次内/截止前/CNY/合法状态")

# V03：逐明细行
for ln in lines:
    o = order_by_key[ln["row_key"]]
    eval_counts["DQ-V-03"] += 1
    bad = []
    if ln["qty"] <= 0:
        bad.append("数量≤0")
    if ln["unit_price"] < 0:
        bad.append("单价<0")
    if ln["line_discount_amount"] < 0 or ln["line_discount_amount"] > ln["line_gross_amount"]:
        bad.append("优惠越界")
    if ln["refund_qty"] < 0 or ln["refund_qty"] > ln["qty"]:
        bad.append("退款数量越界")
    if ln["refund_amount"] < 0 or ln["refund_amount"] > ln["line_payable_amount"]:
        bad.append("退款金额越界")
    if bad:
        add_hit("DQ-V-03", "订单明细", ln["line_id"], o,
                f"{ln['line_id']}：" + "、".join(bad), "、".join(bad), "数量/金额/退款取值合法")

# V04：逐履约事件
for wh in warehouses.values():
    o = order_by_key[wh["row_key"]]
    eval_counts["DQ-V-04"] += 1
    bad = []
    if wh["warehouse_code"] not in VALID_WAREHOUSES:
        bad.append(f"非法仓库{wh['warehouse_code']}")
    if wh["carrier_code"] not in VALID_CARRIERS:
        bad.append(f"非法承运商{wh['carrier_code']}")
    if bad:
        add_hit("DQ-V-04", "履约事件", wh["ship_event_id"], o,
                "、".join(bad), "、".join(bad), "仓库/承运商枚举合法")

EXPECTED_HITS = {
    "DQ-C-01": 7, "DQ-C-02": 5, "DQ-C-03": 4, "DQ-C-04": 6,
    "DQ-K-01": 8, "DQ-K-02": 7, "DQ-K-03": 5, "DQ-K-04": 5,
    "DQ-T-01": 9, "DQ-T-02": 8, "DQ-T-03": 11, "DQ-T-04": 6,
    "DQ-V-01": 6, "DQ-V-02": 7, "DQ-V-03": 8, "DQ-V-04": 6,
}
assert hit_counts == EXPECTED_HITS, f"异常注入闭环失败: {hit_counts}"

rule_order = {r["rule_id"]: idx for idx, r in enumerate(RULES)}
hits.sort(key=lambda h: (rule_order[h["rule_id"]], h["object_id"]))
for idx, h in enumerate(hits, 1):
    h["hit_id"] = f"DQH-{idx:04d}"

dimension_hit_counts = defaultdict(int)
severity_hit_counts = defaultdict(int)
rule_hit_rows = []
for r in RULES:
    cnt = hit_counts[r["rule_id"]]
    ev = eval_counts[r["rule_id"]]
    dimension_hit_counts[r["dimension"]] += cnt
    severity_hit_counts[r["severity"]] += cnt
    rule_hit_rows.append(dict(
        rule_id=r["rule_id"], dimension=r["dimension"], name=r["name"],
        severity=r["severity"], eval_records=ev, hit_records=cnt,
        hit_rate_pct=round(cnt / ev * 100, 2) if ev else 0.0,
        owner=r["owner"], sla=r["sla"], action=r["action"], root_cause=r["root_cause"],
    ))

affected_keys = []
seen_keys = set()
for h in hits:
    if h["row_key"] not in seen_keys:
        seen_keys.add(h["row_key"])
        affected_keys.append(h["row_key"])
affected_order_count = len(affected_keys)
affected_payable = sum((order_by_key[k]["order_payable_amount"] for k in affected_keys), Decimal("0.00"))
total_payable = sum((o["order_payable_amount"] for o in orders), Decimal("0.00"))
total_gross = sum((o["item_gross_amount"] for o in orders), Decimal("0.00"))
total_refund_pay = sum((p["refund_amount_payment"] for p in payments.values()), Decimal("0.00"))
total_eval_records = sum(eval_counts.values())
total_hits = sum(hit_counts.values())

# -----------------------------
# 4. 生成5份输入附件
# -----------------------------
def generate_attachments():
    # 附件01：订单交易主表与状态流水
    wb1 = openpyxl.Workbook()
    wb1.remove(wb1.active)
    rows1 = []
    for o in orders:
        rows1.append([
            o["row_key"], o["order_id"], o["channel_code"], o["channel_name"], o["order_time"],
            o["buyer_id"], o["receiver_region"], o["order_status"], o["currency"],
            o["item_gross_amount"], o["item_discount_amount"], o["order_coupon_amount"],
            o["shipping_fee"], o["order_payable_amount"], o["data_landed_time"],
            o["source_system"], o["batch_month"], "；".join(mutation_notes.get(o["row_key"], [])) or "常规记录",
        ])
    write_simple_sheet(
        wb1, "订单主表流水",
        "棉朵BloomBaby 订单交易域2026-04月度批量质检订单主表流水（360行）",
        ["行键", "订单号", "渠道编码", "渠道名称", "下单时间", "买家ID", "收货区域", "订单状态", "币种",
         "商品总额(CNY)", "明细优惠(CNY)", "订单券(CNY)", "运费(CNY)", "订单应付(CNY)",
         "ODS入仓时间", "来源系统", "批次月份", "备注"],
        rows1,
        [12, 22, 10, 14, 19, 14, 10, 12, 8, 14, 14, 12, 10, 14, 19, 12, 10, 28],
        fmts={5: "yyyy-mm-dd hh:mm:ss", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "yyyy-mm-dd hh:mm:ss"},
    )
    enum_rows = [
        ["质检月份", BATCH_MONTH, "仅2026-04订单交易域记录进入本月批量质检"],
        ["质检截止", CUTOFF_TEXT, "晚于截止时点的记录属于批次边界异常"],
        ["有效订单状态", "、".join(VALID_STATUSES), "其他状态值均触发DQ-V-02"],
        ["有效币种", "CNY", "本题全部采用人民币单一核算口径"],
        ["支付必需状态", "、".join(sorted(PAID_STATUSES)), "触发DQ-C-03适用范围"],
        ["履约必需状态", "、".join(sorted(SHIP_STATUSES)), "触发DQ-C-04适用范围"],
    ]
    write_simple_sheet(
        wb1, "批次与枚举口径",
        "订单交易主表批次边界、状态与币种枚举口径",
        ["口径项", "权威值", "说明"], enum_rows, [20, 72, 54],
    )
    wb1.save(os.path.join(ATT, "附件01_订单交易主表与状态流水.xlsx"))

    # 附件02：订单明细与SKU金额流水
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)
    rows2 = []
    for ln in sorted(lines, key=lambda x: (x["row_key"], x["line_no"])):
        rows2.append([
            ln["line_id"], ln["order_id"], ln["line_no"], ln["sku"], ln["product_name"], ln["category"],
            ln["qty"], ln["unit_price"], ln["line_gross_amount"], ln["line_discount_amount"],
            ln["line_payable_amount"], ln["refund_qty"], ln["refund_amount"], ln["warehouse_code"], ln["line_status"],
        ])
    write_simple_sheet(
        wb2, "订单明细金额流水",
        "订单明细与SKU金额流水（逐行数量/金额/退款口径）",
        ["明细行ID", "订单号", "行号", "SKU编码", "商品名称", "品类", "数量", "单价(CNY)",
         "明细总额(CNY)", "明细优惠(CNY)", "明细应付(CNY)", "退款数量", "退款金额(CNY)", "发货仓库", "行状态"],
        rows2,
        [25, 22, 8, 12, 22, 14, 8, 12, 14, 14, 14, 10, 14, 12, 12],
        fmts={8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 13: "#,##0.00"},
    )
    sku_rows = [[p[0], p[1], p[2], p[3], "棉朵BloomBaby自营"] for p in PRODUCTS]
    write_simple_sheet(
        wb2, "SKU价目与枚举",
        "SKU价目、品类与品牌归属枚举",
        ["SKU编码", "商品名称", "品类", "标准单价(CNY)", "品牌归属"],
        sku_rows, [14, 24, 16, 16, 24], fmts={4: "#,##0.00"},
    )
    wb2.save(os.path.join(ATT, "附件02_订单明细与SKU金额流水.xlsx"))

    # 附件03：支付清分与退款流水
    wb3 = openpyxl.Workbook()
    wb3.remove(wb3.active)
    rows3 = []
    for p in sorted(payments.values(), key=lambda x: x["row_key"]):
        rows3.append([
            p["payment_id"], p["order_id"], p["payment_channel"], p["payment_status"], p["pay_success_time"],
            p["pay_amount"], p["channel_fee"], p["refund_apply_time"], p["refund_success_time"],
            p["refund_amount_payment"], p["refund_status"], p["settlement_batch_id"],
        ])
    write_simple_sheet(
        wb3, "支付清分退款流水",
        "支付清分与退款流水（成功支付、退款申请/到账、清分批次）",
        ["支付流水号", "订单号", "支付渠道", "支付状态", "支付成功时间", "支付金额(CNY)", "通道费(CNY)",
         "退款申请时间", "退款成功时间", "支付退款金额(CNY)", "退款状态", "清分批次号"],
        rows3,
        [18, 22, 14, 10, 19, 14, 12, 19, 19, 16, 12, 16],
        fmts={5: "yyyy-mm-dd hh:mm:ss", 6: "#,##0.00", 7: "#,##0.00", 8: "yyyy-mm-dd hh:mm:ss", 9: "yyyy-mm-dd hh:mm:ss", 10: "#,##0.00"},
    )
    pay_note_rows = [
        ["支付确认阈值", "30分钟", "支付成功时间-下单时间≤30分钟"],
        ["退款到账阈值", "72小时", "退款成功时间-退款申请时间≤72小时"],
        ["支付金额一致性", "容差≤0.01元", "支付金额与订单应付金额逐笔核对"],
        ["退款金额一致性", "容差≤0.01元", "支付退款金额与订单明细退款金额合计逐笔核对"],
    ]
    write_simple_sheet(
        wb3, "支付口径说明",
        "支付清分与售后退款核对口径",
        ["口径项", "阈值/公式", "说明"], pay_note_rows, [24, 28, 62],
    )
    wb3.save(os.path.join(ATT, "附件03_支付清分与退款流水.xlsx"))

    # 附件04：仓储履约与发货回传流水
    wb4 = openpyxl.Workbook()
    wb4.remove(wb4.active)
    rows4 = []
    for w in sorted(warehouses.values(), key=lambda x: x["row_key"]):
        rows4.append([
            w["ship_event_id"], w["order_id"], w["warehouse_code"], w["ship_time"], w["ship_qty"],
            w["carrier_code"], w["shipment_status"], w["event_received_time"], w["parcel_count"],
        ])
    write_simple_sheet(
        wb4, "仓储履约回传流水",
        "仓储履约与发货回传流水（WMS发货事件、承运商与数量口径）",
        ["履约事件ID", "订单号", "仓库编码", "发货时间", "发货数量", "承运商", "履约状态", "事件接收时间", "包裹数"],
        rows4,
        [18, 22, 12, 19, 10, 10, 12, 19, 8],
        fmts={4: "yyyy-mm-dd hh:mm:ss", 8: "yyyy-mm-dd hh:mm:ss"},
    )
    enum4 = [
        ["上海青浦仓", "SH-QP", "有效仓库"],
        ["广州黄埔仓", "GZ-HP", "有效仓库"],
        ["成都双流仓", "CD-SL", "有效仓库"],
        ["顺丰", "SF", "有效承运商"],
        ["中通", "ZTO", "有效承运商"],
        ["圆通", "YT", "有效承运商"],
        ["京东物流", "JD", "有效承运商"],
    ]
    write_simple_sheet(
        wb4, "仓配枚举字典",
        "仓库与承运商有效枚举字典",
        ["名称", "编码", "有效性说明"], enum4, [22, 14, 26],
    )
    wb4.save(os.path.join(ATT, "附件04_仓储履约与发货回传流水.xlsx"))

    # 附件05：规则引擎与处置矩阵
    wb5 = openpyxl.Workbook()
    wb5.remove(wb5.active)
    rule_rows = [[
        r["rule_id"], r["dimension"], r["name"], r["scope"], r["logic"], r["threshold"],
        r["severity"], r["owner"], r["sla"], r["action"], r["root_cause"],
    ] for r in RULES]
    write_simple_sheet(
        wb5, "四维质检规则目录",
        "订单交易域四维数据质量规则引擎目录（DQ-C/K/T/V · 16条）",
        ["规则编号", "质量维度", "规则名称", "适用记录范围", "判定逻辑", "阈值", "异常分级", "责任方", "修复SLA", "修复建议动作", "根因归集"],
        rule_rows, [12, 10, 22, 34, 58, 24, 12, 20, 16, 46, 48],
    )
    matrix_rows = [
        ["L1-致命", "资金/履约事实错误或关键链路断档", "T+0 4小时止血", "冻结清分/回冲错误明细/重建支付流水", "质检负责人即时升级交易数据工程组与财务结算"],
        ["L2-严重", "影响履约、跨表关联或批次可用性", "T+1修复并复核", "接口重跑/事件补传/字典修复", "业务Owner次日复核并留存修复凭证"],
        ["L3-一般", "影响时效或局部完整性，不直接改变资金事实", "T+3批量修复", "批量补录/调度补偿/监控加固", "数据平台周度复盘并关闭"],
    ]
    write_simple_sheet(
        wb5, "异常分级处置矩阵",
        "异常分级处置矩阵（L1/L2/L3）",
        ["分级", "判定原则", "处置SLA", "标准动作", "升级与复核要求"],
        matrix_rows, [12, 42, 18, 42, 52],
    )
    ac_rows = [
        ["AC-01", "四维规则覆盖", "16条规则必须覆盖完整性/一致性/及时性/有效性且每条含适用范围、阈值、分级、责任方", "附件05/交付物Sheet8"],
        ["AC-02", "质检记录可复算", "质检记录数=16条规则适用记录数之和；每笔订单/明细/支付/履约均可回溯原始附件", "交付物Sheet1"],
        ["AC-03", "异常命中可复算", "每条命中必须有对象ID、证据、实测值、阈值；分布按维度与分级自动汇总", "交付物Sheet7"],
        ["AC-04", "分级处置闭环", "L1 T+0 4小时止血、L2 T+1修复复核、L3 T+3批量修复；修复建议不得为空", "交付物Sheet7/Sheet8"],
        ["AC-05", "公式审计", "交付物关键判定、汇总、分布与修复映射均由真实Excel公式驱动并带OOXML缓存值", "交付物全簿"],
    ]
    write_simple_sheet(
        wb5, "交付验收标准AC",
        "订单交易域月度批量质检交付验收标准 AC-01~05",
        ["验收编号", "核验维度", "客观合格标准", "核验落点"],
        ac_rows, [12, 22, 78, 28],
    )
    wb5.save(os.path.join(ATT, "附件05_订单质检规则引擎与处置矩阵.xlsx"))


# -----------------------------
# 5. 生成交付工作簿（真实公式 + OOXML缓存值）
# -----------------------------
def generate_deliverable():
    wb = openpyxl.Workbook()
    fcache = {}
    S1 = "质检总览与处置看板"
    S2 = "订单主表完整性与有效性"
    S3 = "链路完整性核验"
    S4 = "金额一致性核验"
    S5 = "时效性核验"
    S6 = "有效性明细核验"
    S7 = "异常命中明细与处置"
    S8 = "口径说明与规则索引"

    ws1 = wb.active
    ws1.title = S1
    ws2 = wb.create_sheet(S2)
    ws3 = wb.create_sheet(S3)
    ws4 = wb.create_sheet(S4)
    ws5 = wb.create_sheet(S5)
    ws6 = wb.create_sheet(S6)
    ws7 = wb.create_sheet(S7)
    ws8 = wb.create_sheet(S8)

    sorted_lines = sorted(lines, key=lambda x: (x["row_key"], x["line_no"]))
    sorted_wh = sorted(warehouses.values(), key=lambda x: x["row_key"])
    n_orders = len(orders)
    order_start = 5
    order_end = order_start + n_orders - 1
    line_start = 5
    line_end = line_start + len(sorted_lines) - 1
    wh_table_header = line_end + 3
    wh_start = wh_table_header + 1
    wh_end = wh_start + len(sorted_wh) - 1

    # Sheet2：订单主表完整性与有效性
    write_title(ws2, "订单主表完整性与有效性核验（360行 · DQ-C-01/DQ-V-01/DQ-V-02）", 20)
    put_note(ws2, 2, "口径：静态字段来自附件01；判定列为真实Excel公式。订单号规则为<渠道编码>-<8位日期>-<6位序列>。", 20)
    s2_headers = [
        "行键", "订单号", "渠道编码", "渠道名称", "下单时间", "买家ID", "收货区域", "订单状态", "币种",
        "商品总额(CNY)", "明细优惠(CNY)", "订单券(CNY)", "运费(CNY)", "订单应付(CNY)",
        "ODS入仓时间", "来源系统", "C01必填完整判定", "V01订单号格式判定", "V02批次/枚举判定", "主表命中数",
    ]
    s2_rows = []
    for idx, o in enumerate(orders):
        r = order_start + idx
        missing = [label for fld, label in required_fields if o.get(fld) in (None, "")]
        c01_cache = "命中" if missing else "通过"
        v01_cache = "通过" if valid_order_id(o) else "命中"
        v02_bad = []
        if o["order_time"] < MONTH_START or o["order_time"] >= MONTH_END:
            v02_bad.append("month")
        if o["order_time"] > CUTOFF:
            v02_bad.append("cutoff")
        if o["order_status"] not in VALID_STATUSES:
            v02_bad.append("status")
        if o["currency"] != "CNY":
            v02_bad.append("currency")
        v02_cache = "命中" if v02_bad else "通过"
        hitn = sum(1 for x in (c01_cache, v01_cache, v02_cache) if x == "命中")
        c01_formula = (
            f'=IF(OR(B{r}="",C{r}="",E{r}="",F{r}="",G{r}="",H{r}="",I{r}="",J{r}="",K{r}="",L{r}="",M{r}="",N{r}="",O{r}="",P{r}=""),"命中","通过")'
        )
        v01_formula = (
            f'=IF(AND(LEN(B{r})=LEN(C{r})+16,LEFT(B{r},LEN(C{r}))=C{r},MID(B{r},LEN(C{r})+1,1)="-",'
            f'IFERROR(ISNUMBER(VALUE(MID(B{r},LEN(C{r})+2,8))),FALSE),MID(B{r},LEN(C{r})+10,1)="-",'
            f'IFERROR(ISNUMBER(VALUE(MID(B{r},LEN(C{r})+11,6))),FALSE)),"通过","命中")'
        )
        valid_cond = ",".join([f'H{r}<>"{s}"' for s in VALID_STATUSES])
        v02_formula = (
            f'=IF(OR(E{r}<DATE(2026,4,1),E{r}>=DATE(2026,5,1),E{r}>DATE(2026,5,2)+TIME(9,0,0),I{r}<>"CNY",AND({valid_cond})),"命中","通过")'
        )
        s2_rows.append([
            o["row_key"], o["order_id"], o["channel_code"], o["channel_name"], o["order_time"],
            o["buyer_id"], o["receiver_region"], o["order_status"], o["currency"],
            o["item_gross_amount"], o["item_discount_amount"], o["order_coupon_amount"], o["shipping_fee"], o["order_payable_amount"],
            o["data_landed_time"], o["source_system"],
            (c01_formula, c01_cache), (v01_formula, v01_cache), (v02_formula, v02_cache),
            (f'=COUNTIF(Q{r}:S{r},"命中")', hitn),
        ])
    write_sheet_table(
        ws2, 4, s2_headers, s2_rows,
        widths=[11, 22, 9, 13, 19, 14, 10, 11, 8, 13, 13, 11, 10, 13, 19, 11, 15, 17, 17, 11],
        fmts={5: "yyyy-mm-dd hh:mm:ss", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00", 15: "yyyy-mm-dd hh:mm:ss"},
        formula_cache=fcache, sheet_name=S2,
    )
    ws2.freeze_panes = "B5"

    # Sheet6先生成，因为Sheet3/4公式引用其区域
    write_title(ws6, "订单明细数值有效性与仓配枚举有效性核验（DQ-V-03/DQ-V-04）", 14)
    put_note(ws6, 2, "上半表逐明细行核验数量/金额/退款取值；下半表逐WMS事件核验仓库与承运商枚举。", 14)
    ws6.cell(row=3, column=1, value=f"一、订单明细金额取值有效性（{len(sorted_lines)}行 · rows {line_start}..{line_end}）").font = SECT_FONT
    s6_line_headers = [
        "明细行ID", "订单号", "SKU编码", "商品名称", "数量", "单价(CNY)", "明细总额(CNY)", "明细优惠(CNY)",
        "明细应付(CNY)", "退款数量", "退款金额(CNY)", "发货仓库", "行状态", "V03数量金额有效判定",
    ]
    s6_line_rows = []
    line_eval_cache = {}
    for idx, ln in enumerate(sorted_lines):
        r = line_start + idx
        bad = []
        if ln["qty"] <= 0:
            bad.append("数量≤0")
        if ln["unit_price"] < 0:
            bad.append("单价<0")
        if ln["line_discount_amount"] < 0 or ln["line_discount_amount"] > ln["line_gross_amount"]:
            bad.append("优惠越界")
        if ln["refund_qty"] < 0 or ln["refund_qty"] > ln["qty"]:
            bad.append("退款数量越界")
        if ln["refund_amount"] < 0 or ln["refund_amount"] > ln["line_payable_amount"]:
            bad.append("退款金额越界")
        cache = "命中" if bad else "通过"
        line_eval_cache[ln["line_id"]] = cache
        formula = (
            f'=IF(OR(E{r}<=0,F{r}<0,H{r}<0,H{r}>G{r},J{r}<0,J{r}>E{r},K{r}<0,K{r}>I{r}),"命中","通过")'
        )
        s6_line_rows.append([
            ln["line_id"], ln["order_id"], ln["sku"], ln["product_name"], ln["qty"], ln["unit_price"],
            ln["line_gross_amount"], ln["line_discount_amount"], ln["line_payable_amount"],
            ln["refund_qty"], ln["refund_amount"], ln["warehouse_code"], ln["line_status"], (formula, cache),
        ])
    write_sheet_table(
        ws6, 4, s6_line_headers, s6_line_rows,
        widths=[25, 22, 12, 22, 8, 12, 14, 14, 14, 10, 14, 12, 12, 18],
        fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 11: "#,##0.00"},
        formula_cache=fcache, sheet_name=S6,
    )

    ws6.cell(row=wh_table_header - 1, column=1, value=f"二、WMS仓配枚举有效性（{len(sorted_wh)}行 · rows {wh_start}..{wh_end}）").font = SECT_FONT
    s6_wh_headers = ["履约事件ID", "订单号", "仓库编码", "承运商", "发货数量", "发货时间", "事件接收时间", "V04仓配枚举有效判定"]
    s6_wh_rows = []
    for idx, w in enumerate(sorted_wh):
        r = wh_start + idx
        bad = []
        if w["warehouse_code"] not in VALID_WAREHOUSES:
            bad.append("warehouse")
        if w["carrier_code"] not in VALID_CARRIERS:
            bad.append("carrier")
        cache = "命中" if bad else "通过"
        formula = (
            f'=IF(OR(AND(C{r}<>"SH-QP",C{r}<>"GZ-HP",C{r}<>"CD-SL"),AND(D{r}<>"SF",D{r}<>"ZTO",D{r}<>"YT",D{r}<>"JD")),"命中","通过")'
        )
        s6_wh_rows.append([
            w["ship_event_id"], w["order_id"], w["warehouse_code"], w["carrier_code"], w["ship_qty"],
            w["ship_time"], w["event_received_time"], (formula, cache),
        ])
    write_sheet_table(
        ws6, wh_table_header, s6_wh_headers, s6_wh_rows,
        widths=[18, 22, 12, 12, 10, 19, 19, 20],
        fmts={6: "yyyy-mm-dd hh:mm:ss", 7: "yyyy-mm-dd hh:mm:ss"},
        formula_cache=fcache, sheet_name=S6,
    )
    ws6.freeze_panes = "A5"

    # Sheet3：链路完整性核验
    write_title(ws3, "订单交易链路完整性核验（360行 · DQ-C-02/DQ-C-03/DQ-C-04）", 14)
    put_note(ws3, 2, "口径：非取消订单需有明细；支付必需订单需有支付成功流水；履约必需订单需有WMS发货事件。", 14)
    s3_headers = [
        "行键", "订单号", "订单状态", "C02适用范围", "明细行数", "C02明细覆盖判定",
        "C03适用范围", "支付流水数", "C03支付覆盖判定", "C04适用范围", "履约事件数", "C04履约覆盖判定",
        "缺失链路摘要", "链路完整性命中数",
    ]
    s3_rows = []
    for idx, o in enumerate(orders):
        r = order_start + idx
        ls_n = len(lines_by_order.get(o["row_key"], []))
        has_pay = 1 if o["row_key"] in payments else 0
        has_wh = 1 if o["row_key"] in warehouses else 0
        c02_app = "适用" if o["order_status"] != "已取消" else "不适用"
        c02_cache = "不适用" if c02_app == "不适用" else ("通过" if ls_n else "命中")
        c03_app = "适用" if o["order_status"] in PAID_STATUSES else "不适用"
        c03_cache = "不适用" if c03_app == "不适用" else ("通过" if has_pay else "命中")
        c04_app = "适用" if o["order_status"] in SHIP_STATUSES else "不适用"
        c04_cache = "不适用" if c04_app == "不适用" else ("通过" if has_wh else "命中")
        missing_parts = []
        if c02_cache == "命中":
            missing_parts.append("明细")
        if c03_cache == "命中":
            missing_parts.append("支付")
        if c04_cache == "命中":
            missing_parts.append("履约")
        miss_cache = "、".join(missing_parts) if missing_parts else "无缺失"
        hitn = sum(1 for x in (c02_cache, c03_cache, c04_cache) if x == "命中")
        s3_rows.append([
            o["row_key"], o["order_id"], o["order_status"],
            (f'=IF(C{r}<>"已取消","适用","不适用")', c02_app),
            (f"=COUNTIFS('{S6}'!$B${line_start}:$B${line_end},B{r})", ls_n),
            (f'=IF(D{r}="不适用","不适用",IF(E{r}>0,"通过","命中"))', c02_cache),
            (f'=IF(OR(C{r}="已支付",C{r}="已发货",C{r}="已完成",C{r}="部分退款",C{r}="已退款"),"适用","不适用")', c03_app),
            (f"=COUNTIFS('{S5}'!$A${order_start}:$A${order_end},B{r},'{S5}'!$H${order_start}:$H${order_end},\"<>\")", has_pay),
            (f'=IF(G{r}="不适用","不适用",IF(H{r}>0,"通过","命中"))', c03_cache),
            (f'=IF(OR(C{r}="已发货",C{r}="已完成",C{r}="部分退款",C{r}="已退款"),"适用","不适用")', c04_app),
            (f"=COUNTIFS('{S5}'!$A${order_start}:$A${order_end},B{r},'{S5}'!$P${order_start}:$P${order_end},\"<>\")", has_wh),
            (f'=IF(J{r}="不适用","不适用",IF(K{r}>0,"通过","命中"))', c04_cache),
            (f'=IF(N{r}=0,"无缺失",TRIM(IF(F{r}="命中","明细 ","")&IF(I{r}="命中","支付 ","")&IF(L{r}="命中","履约","")))', miss_cache),
            (f'=IF(F{r}="命中",1,0)+IF(I{r}="命中",1,0)+IF(L{r}="命中",1,0)', hitn),
        ])
    write_sheet_table(
        ws3, 4, s3_headers, s3_rows,
        widths=[11, 22, 11, 12, 10, 15, 12, 10, 15, 12, 10, 15, 18, 14],
        formula_cache=fcache, sheet_name=S3,
    )
    ws3.freeze_panes = "B5"

    # Sheet4：金额一致性核验
    write_title(ws4, "订单金额、退款与发货数量跨表一致性核验（360行 · DQ-K-01~04）", 19)
    put_note(ws4, 2, "口径：订单应付=Σ明细应付+运费-订单券；支付/退款金额容差0.01元；发货数量差异为0。", 19)
    s4_headers = [
        "行键", "订单号", "订单状态", "订单应付(CNY)", "运费(CNY)", "订单券(CNY)", "明细行数", "明细应付合计(CNY)",
        "明细重算应付(CNY)", "K01头明细一致判定", "支付金额(CNY)", "K02支付一致判定", "明细退款合计(CNY)",
        "支付退款金额(CNY)", "K03退款一致判定", "明细数量合计", "WMS发货数量", "K04发货数量一致判定", "一致性命中数",
    ]
    s4_rows = []
    for idx, o in enumerate(orders):
        r = order_start + idx
        rk = o["row_key"]
        ls_n = len(lines_by_order.get(rk, []))
        lp = money(order_line_payable_sum(rk))
        recalc = money(lp + o["shipping_fee"] - o["order_coupon_amount"]) if ls_n else None
        k01_diff = money(o["order_payable_amount"] - recalc) if recalc is not None else None
        k01_cache = "不适用" if not ls_n else ("命中" if abs(k01_diff) > Decimal("0.01") else "通过")
        pay = payments.get(rk)
        wh = warehouses.get(rk)
        pay_amt = pay["pay_amount"] if pay else None
        k02_cache = "不适用" if not pay else ("命中" if abs(money(pay["pay_amount"] - o["order_payable_amount"])) > Decimal("0.01") else "通过")
        refund_line = money(order_refund_line_sum(rk))
        pay_refund = pay["refund_amount_payment"] if pay else None
        k03_applicable = o["order_status"] in REFUND_STATUSES and pay and ls_n
        k03_cache = "不适用" if not k03_applicable else ("命中" if abs(money(pay["refund_amount_payment"] - refund_line)) > Decimal("0.01") else "通过")
        qty_sum = order_qty_sum(rk)
        ship_qty = wh["ship_qty"] if wh else None
        k04_applicable = bool(wh and ls_n)
        k04_cache = "不适用" if not k04_applicable else ("命中" if ship_qty != qty_sum else "通过")
        hitn = sum(1 for x in (k01_cache, k02_cache, k03_cache, k04_cache) if x == "命中")
        s4_rows.append([
            o["row_key"], o["order_id"], o["order_status"], o["order_payable_amount"], o["shipping_fee"], o["order_coupon_amount"],
            (f"=COUNTIFS('{S6}'!$B${line_start}:$B${line_end},B{r})", ls_n),
            (f"=SUMIFS('{S6}'!$I${line_start}:$I${line_end},'{S6}'!$B${line_start}:$B${line_end},B{r})", float(lp)),
            (f'=IF(G{r}=0,"—",ROUND(H{r}+E{r}-F{r},2))', float(recalc) if recalc is not None else "—"),
            (f'=IF(G{r}=0,"不适用",IF(ABS(D{r}-I{r})<=0.01,"通过","命中"))', k01_cache),
            pay_amt,
            (f'=IF(K{r}="","不适用",IF(ABS(K{r}-D{r})<=0.01,"通过","命中"))', k02_cache),
            (f"=SUMIFS('{S6}'!$K${line_start}:$K${line_end},'{S6}'!$B${line_start}:$B${line_end},B{r})", float(refund_line)),
            pay_refund if pay else None,
            (f'=IF(OR(AND(C{r}<>"部分退款",C{r}<>"已退款"),N{r}="",G{r}=0),"不适用",IF(ABS(M{r}-N{r})<=0.01,"通过","命中"))', k03_cache),
            (f"=SUMIFS('{S6}'!$E${line_start}:$E${line_end},'{S6}'!$B${line_start}:$B${line_end},B{r})", qty_sum),
            ship_qty,
            (f'=IF(OR(Q{r}="",G{r}=0),"不适用",IF(Q{r}=P{r},"通过","命中"))', k04_cache),
            (f'=IF(J{r}="命中",1,0)+IF(L{r}="命中",1,0)+IF(O{r}="命中",1,0)+IF(R{r}="命中",1,0)', hitn),
        ])
    write_sheet_table(
        ws4, 4, s4_headers, s4_rows,
        widths=[11, 22, 11, 13, 10, 10, 10, 15, 15, 17, 13, 15, 15, 15, 15, 12, 12, 17, 12],
        fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 11: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"},
        formula_cache=fcache, sheet_name=S4,
    )
    ws4.freeze_panes = "B5"

    # Sheet5：时效性核验
    write_title(ws5, "交易入仓、支付确认、履约发货与退款到账及时性核验（360行 · DQ-T-01~04）", 21)
    put_note(ws5, 2, "口径：入仓≤2h；支付确认≤30min；发货≤渠道SLA；退款到账≤72h。空白表示上游链路缺失，由完整性规则先行命中。", 21)
    s5_headers = [
        "订单号", "订单状态", "渠道编码", "下单时间", "ODS入仓时间", "入仓耗时(h)", "T01入仓及时判定",
        "支付流水号", "支付成功时间", "支付确认耗时(min)", "T02支付及时判定", "退款申请时间", "退款成功时间",
        "退款到账耗时(h)", "T04退款及时判定", "履约事件ID", "发货时间", "发货耗时(h)", "渠道SLA(h)", "T03发货及时判定", "时效命中数",
    ]
    s5_rows = []
    for idx, o in enumerate(orders):
        r = order_start + idx
        pay = payments.get(o["row_key"])
        wh = warehouses.get(o["row_key"])
        landing_h = round(hours_between(o["data_landed_time"], o["order_time"]), 2)
        t01_cache = "命中" if landing_h > 2 else "通过"
        if pay:
            pay_m = round(minutes_between(pay["pay_success_time"], o["order_time"]), 1)
            t02_cache = "命中" if pay_m > 30 else "通过"
        else:
            pay_m = "—"
            t02_cache = "不适用"
        if pay and pay.get("refund_apply_time") and pay.get("refund_success_time"):
            refund_h = round(hours_between(pay["refund_success_time"], pay["refund_apply_time"]), 2)
            t04_cache = "命中" if refund_h > 72 else "通过"
        else:
            refund_h = "—"
            t04_cache = "不适用"
        if pay and wh:
            ship_h = round(hours_between(wh["ship_time"], pay["pay_success_time"]), 2)
            sla = CHANNEL_SLA[o["channel_code"]]
            t03_cache = "命中" if ship_h > sla else "通过"
        else:
            ship_h = "—"
            sla = CHANNEL_SLA[o["channel_code"]]
            t03_cache = "不适用"
        hitn = sum(1 for x in (t01_cache, t02_cache, t03_cache, t04_cache) if x == "命中")
        s5_rows.append([
            o["order_id"], o["order_status"], o["channel_code"], o["order_time"], o["data_landed_time"],
            (f'=IF(OR(D{r}="",E{r}=""),"—",ROUND((E{r}-D{r})*24,2))', landing_h),
            (f'=IF(OR(D{r}="",E{r}=""),"命中",IF(F{r}>2,"命中","通过"))', t01_cache),
            pay["payment_id"] if pay else None,
            pay["pay_success_time"] if pay else None,
            (f'=IF(I{r}="","—",ROUND((I{r}-D{r})*24*60,1))', pay_m),
            (f'=IF(I{r}="","不适用",IF(J{r}>30,"命中","通过"))', t02_cache),
            pay.get("refund_apply_time") if pay else None,
            pay.get("refund_success_time") if pay else None,
            (f'=IF(OR(L{r}="",M{r}=""),"—",ROUND((M{r}-L{r})*24,2))', refund_h),
            (f'=IF(OR(L{r}="",M{r}=""),"不适用",IF(N{r}>72,"命中","通过"))', t04_cache),
            wh["ship_event_id"] if wh else None,
            wh["ship_time"] if wh else None,
            (f'=IF(OR(I{r}="",Q{r}=""),"—",ROUND((Q{r}-I{r})*24,2))', ship_h),
            sla,
            (f'=IF(OR(I{r}="",Q{r}=""),"不适用",IF(R{r}>S{r},"命中","通过"))', t03_cache),
            (f'=IF(G{r}="命中",1,0)+IF(K{r}="命中",1,0)+IF(O{r}="命中",1,0)+IF(T{r}="命中",1,0)', hitn),
        ])
    write_sheet_table(
        ws5, 4, s5_headers, s5_rows,
        widths=[22, 11, 9, 19, 19, 12, 15, 17, 19, 15, 15, 19, 19, 14, 15, 17, 19, 12, 11, 15, 11],
        fmts={4: "yyyy-mm-dd hh:mm:ss", 5: "yyyy-mm-dd hh:mm:ss", 9: "yyyy-mm-dd hh:mm:ss", 12: "yyyy-mm-dd hh:mm:ss", 13: "yyyy-mm-dd hh:mm:ss", 17: "yyyy-mm-dd hh:mm:ss"},
        formula_cache=fcache, sheet_name=S5,
    )
    ws5.freeze_panes = "A5"

    # Sheet8：口径说明与规则索引（先生成，供Sheet7/S1 lookup）
    write_title(ws8, "订单交易域四维质检规则索引、异常分级处置矩阵与验收口径", 11)
    put_note(ws8, 2, "本表是交付物内规则元数据唯一权威索引；异常明细与看板通过VLOOKUP实时引用。", 11)
    s8_headers = ["规则编号", "质量维度", "规则名称", "适用记录范围", "判定逻辑/阈值", "异常分级", "责任方", "修复SLA", "修复建议动作", "根因归集", "证据落点"]
    evidence_map = {
        "DQ-C-01": "Sheet2订单主表", "DQ-C-02": "Sheet3链路完整性", "DQ-C-03": "Sheet3链路完整性", "DQ-C-04": "Sheet3链路完整性",
        "DQ-K-01": "Sheet4金额一致性", "DQ-K-02": "Sheet4金额一致性", "DQ-K-03": "Sheet4金额一致性", "DQ-K-04": "Sheet4金额一致性",
        "DQ-T-01": "Sheet5时效性", "DQ-T-02": "Sheet5时效性", "DQ-T-03": "Sheet5时效性", "DQ-T-04": "Sheet5时效性",
        "DQ-V-01": "Sheet2订单主表", "DQ-V-02": "Sheet2订单主表", "DQ-V-03": "Sheet6明细有效性", "DQ-V-04": "Sheet6仓配有效性",
    }
    s8_rows = [[
        r["rule_id"], r["dimension"], r["name"], r["scope"], r["logic"] + "；" + r["threshold"],
        r["severity"], r["owner"], r["sla"], r["action"], r["root_cause"], evidence_map[r["rule_id"]],
    ] for r in RULES]
    write_sheet_table(
        ws8, 4, s8_headers, s8_rows,
        widths=[12, 10, 23, 34, 66, 12, 20, 16, 46, 46, 22],
        formula_cache=fcache, sheet_name=S8,
    )
    matrix_start = 22
    ws8.cell(row=matrix_start - 1, column=1, value="二、异常分级处置矩阵").font = SECT_FONT
    matrix_rows = [
        ["L1-致命", "资金/履约事实错误或关键链路断档", "T+0 4小时止血", "冻结清分/回冲错误明细/重建支付流水", "即时升级交易数据工程组与财务结算"],
        ["L2-严重", "影响履约、跨表关联或批次可用性", "T+1修复并复核", "接口重跑/事件补传/字典修复", "业务Owner次日复核并留存凭证"],
        ["L3-一般", "影响时效或局部完整性，不直接改变资金事实", "T+3批量修复", "批量补录/调度补偿/监控加固", "数据平台周度复盘关闭"],
    ]
    write_sheet_table(
        ws8, matrix_start, ["分级", "判定原则", "处置SLA", "标准动作", "升级与复核要求"], matrix_rows,
        widths=[12, 44, 18, 46, 46], formula_cache=fcache, sheet_name=S8,
    )
    ac_start = matrix_start + 6
    ws8.cell(row=ac_start - 1, column=1, value="三、验收标准 AC-01~05").font = SECT_FONT
    ac_rows = [
        ["AC-01", "16条四维规则均有适用范围、阈值、分级、责任方与修复动作", "规则索引表逐行核对"],
        ["AC-02", "质检记录数=各规则适用记录数之和，异常命中数=各判定列“命中”之和", "Sheet1规则汇总"],
        ["AC-03", "每笔命中均有对象ID、证据、实测值、阈值、责任方、SLA与修复建议", "Sheet7异常明细"],
        ["AC-04", "L1/L2/L3处置数与规则分级一致；异常订单数去重", "Sheet1看板"],
        ["AC-05", "关键判定、汇总、映射均由真实Excel公式驱动并写入OOXML缓存值", "全簿公式审计"],
    ]
    write_sheet_table(
        ws8, ac_start, ["验收编号", "客观合格标准", "核验落点"], ac_rows,
        widths=[12, 86, 30], formula_cache=fcache, sheet_name=S8,
    )
    ws8.freeze_panes = "A5"

    # Sheet7：异常命中明细与处置
    write_title(ws7, "数据质量异常命中明细、分级处置与修复建议（逐命中台账）", 18)
    put_note(ws7, 2, "口径：每行代表一次规则命中；责任方、SLA、动作与根因由规则索引公式实时 lookup；异常订单金额只在首次出现行计入。", 18)
    hit_start = 5
    hit_end = hit_start + len(hits) - 1
    s7_headers = [
        "命中ID", "规则编号", "质量维度", "异常分级", "对象类型", "对象ID", "订单号", "渠道", "异常事实/证据",
        "实测值", "阈值/预期", "责任方", "修复SLA", "修复建议动作", "根因归集", "复核状态", "异常订单首次出现", "首次命中订单应付(CNY)",
    ]
    s7_rows = []
    seen_oid = set()
    for idx, h in enumerate(hits):
        r = hit_start + idx
        first = 1 if h["order_id"] not in seen_oid else 0
        seen_oid.add(h["order_id"])
        payable_first = float(order_by_key[h["row_key"]]["order_payable_amount"]) if first else 0.0
        s7_rows.append([
            h["hit_id"], h["rule_id"],
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,2,FALSE)", h["dimension"]),
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,6,FALSE)", h["severity"]),
            h["object_type"], h["object_id"], h["order_id"], h["channel"], h["fact"], h["measured"], h["threshold"],
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,7,FALSE)", h["owner"]),
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,8,FALSE)", h["sla"]),
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,9,FALSE)", h["action"]),
            (f"=VLOOKUP(B{r},'{S8}'!$A$5:$K$20,10,FALSE)", h["root_cause"]),
            h["recheck_status"],
            (f"=IF(COUNTIF($G${hit_start}:G{r},G{r})=1,1,0)", first),
            (f"=IF(Q{r}=1,VLOOKUP(G{r},'{S2}'!$B${order_start}:$N${order_end},13,FALSE),0)", payable_first),
        ])
    write_sheet_table(
        ws7, 4, s7_headers, s7_rows,
        widths=[11, 11, 10, 11, 11, 24, 22, 13, 58, 18, 28, 20, 16, 46, 46, 12, 14, 16],
        fmts={18: "#,##0.00"},
        formula_cache=fcache, sheet_name=S7,
    )
    ws7.freeze_panes = "A5"

    # Sheet1：质检总览与处置看板
    write_title(ws1, "棉朵BloomBaby 订单交易域2026-04月度批量质检与异常分级处置看板", 9)
    put_note(ws1, 2, f"批次窗口：{WINDOW_TEXT}；质检截止：{CUTOFF_TEXT}；金额均为CNY。全部核心数字由后续核验表公式汇总。", 9)
    summary_header_row = 25
    summary_start = summary_header_row + 1
    summary_end = summary_start + len(RULES) - 1

    # 规则判定列位置映射
    rng_map = {
        "DQ-C-01": (S2, "Q", order_start, order_end),
        "DQ-C-02": (S3, "F", order_start, order_end),
        "DQ-C-03": (S3, "I", order_start, order_end),
        "DQ-C-04": (S3, "L", order_start, order_end),
        "DQ-K-01": (S4, "J", order_start, order_end),
        "DQ-K-02": (S4, "L", order_start, order_end),
        "DQ-K-03": (S4, "O", order_start, order_end),
        "DQ-K-04": (S4, "R", order_start, order_end),
        "DQ-T-01": (S5, "G", order_start, order_end),
        "DQ-T-02": (S5, "K", order_start, order_end),
        "DQ-T-03": (S5, "T", order_start, order_end),
        "DQ-T-04": (S5, "O", order_start, order_end),
        "DQ-V-01": (S2, "R", order_start, order_end),
        "DQ-V-02": (S2, "S", order_start, order_end),
        "DQ-V-03": (S6, "N", line_start, line_end),
        "DQ-V-04": (S6, "H", wh_start, wh_end),
    }

    kpi_rows = [
        ["输入规模", "订单头记录数", (f"=COUNTA('{S2}'!$A${order_start}:$A${order_end})", len(orders)), "附件01订单主表流水"],
        ["输入规模", "订单明细行数", (f"=COUNTA('{S6}'!$A${line_start}:$A${line_end})", len(sorted_lines)), "附件02订单明细金额流水"],
        ["输入规模", "支付流水记录数", (f"=COUNTA('{S5}'!$H${order_start}:$H${order_end})", len(payments)), "附件03支付清分退款流水"],
        ["输入规模", "履约事件记录数", (f"=COUNTA('{S5}'!$P${order_start}:$P${order_end})", len(warehouses)), "附件04仓储履约回传流水"],
        ["规则引擎", "四维规则数", (f"=COUNTA('{S8}'!$A$5:$A$20)", len(RULES)), "完整性4/一致性4/及时性4/有效性4"],
        ["规则引擎", "质检记录数", (f"=SUM(D{summary_start}:D{summary_end})", total_eval_records), "16条规则适用记录数之和"],
        ["异常识别", "异常命中总数", (f"=SUM(E{summary_start}:E{summary_end})", total_hits), "命中明细逐行可回溯"],
        ["异常识别", "整体异常命中率", ("=C11/C10", total_hits / total_eval_records), "异常命中总数÷质检记录数"],
        ["维度分布", "完整性命中", (f"=SUMIF($B${summary_start}:$B${summary_end},\"完整性\",$E${summary_start}:$E${summary_end})", dimension_hit_counts["完整性"]), "C01~C04"],
        ["维度分布", "一致性命中", (f"=SUMIF($B${summary_start}:$B${summary_end},\"一致性\",$E${summary_start}:$E${summary_end})", dimension_hit_counts["一致性"]), "K01~K04"],
        ["维度分布", "及时性命中", (f"=SUMIF($B${summary_start}:$B${summary_end},\"及时性\",$E${summary_start}:$E${summary_end})", dimension_hit_counts["及时性"]), "T01~T04"],
        ["维度分布", "有效性命中", (f"=SUMIF($B${summary_start}:$B${summary_end},\"有效性\",$E${summary_start}:$E${summary_end})", dimension_hit_counts["有效性"]), "V01~V04"],
        ["分级处置", "L1-致命处置数", (f"=SUMIF($F${summary_start}:$F${summary_end},\"L1-致命\",$E${summary_start}:$E${summary_end})", severity_hit_counts["L1-致命"]), "T+0 4小时止血"],
        ["分级处置", "L2-严重处置数", (f"=SUMIF($F${summary_start}:$F${summary_end},\"L2-严重\",$E${summary_start}:$E${summary_end})", severity_hit_counts["L2-严重"]), "T+1修复并复核"],
        ["分级处置", "L3-一般处置数", (f"=SUMIF($F${summary_start}:$F${summary_end},\"L3-一般\",$E${summary_start}:$E${summary_end})", severity_hit_counts["L3-一般"]), "T+3批量修复"],
        ["业务影响", "异常订单数（去重）", (f"=SUM('{S7}'!$Q${hit_start}:$Q${hit_end})", affected_order_count), "同一订单多次命中只计一次"],
        ["业务影响", "异常订单应付金额（去重CNY）", (f"=SUM('{S7}'!$R${hit_start}:$R${hit_end})", float(affected_payable)), "首次出现行才计入"],
    ]
    write_sheet_table(
        ws1, 4, ["指标模块", "核心指标", "实算数值/结论", "口径与数据血缘说明"], kpi_rows,
        widths=[13, 28, 20, 56], fmts={3: "#,##0.00"}, formula_cache=fcache, sheet_name=S1,
    )
    # 覆盖KPI格式：整数与百分比
    for rr in range(5, 12):
        ws1.cell(row=rr, column=3).number_format = "#,##0"
    ws1.cell(row=12, column=3).number_format = "0.00%"
    for rr in range(13, 21):
        ws1.cell(row=rr, column=3).number_format = "#,##0"
    ws1.cell(row=21, column=3).number_format = "#,##0.00"

    ws1.cell(row=23, column=1, value="二、16条四维规则质检记录、异常命中与修复责任汇总").font = SECT_FONT
    sum_rows = []
    for idx, rr in enumerate(rule_hit_rows):
        r = summary_start + idx
        sheet_name, col, rs, re_ = rng_map[rr["rule_id"]]
        eval_formula = f'=COUNTIF(\'{sheet_name}\'!${col}${rs}:${col}${re_},"通过")+COUNTIF(\'{sheet_name}\'!${col}${rs}:${col}${re_},"命中")'
        hit_formula = f'=COUNTIF(\'{sheet_name}\'!${col}${rs}:${col}${re_},"命中")'
        sum_rows.append([
            rr["rule_id"],
            (f"=VLOOKUP(A{r},'{S8}'!$A$5:$K$20,2,FALSE)", rr["dimension"]),
            (f"=VLOOKUP(A{r},'{S8}'!$A$5:$K$20,3,FALSE)", rr["name"]),
            (eval_formula, rr["eval_records"]),
            (hit_formula, rr["hit_records"]),
            (f"=VLOOKUP(A{r},'{S8}'!$A$5:$K$20,6,FALSE)", rr["severity"]),
            (f"=IF(D{r}=0,0,E{r}/D{r})", rr["hit_records"] / rr["eval_records"] if rr["eval_records"] else 0),
            (f"=VLOOKUP(A{r},'{S8}'!$A$5:$K$20,9,FALSE)", rr["action"]),
            evidence_map[rr["rule_id"]],
        ])
    write_sheet_table(
        ws1, summary_header_row,
        ["规则编号", "质量维度", "规则名称", "质检记录数", "异常命中数", "异常分级", "命中率", "修复建议动作", "证据落点"],
        sum_rows,
        widths=[12, 10, 24, 13, 13, 12, 10, 50, 22],
        fmts={4: "#,##0", 5: "#,##0", 7: "0.00%"},
        formula_cache=fcache, sheet_name=S1,
    )
    ws1.freeze_panes = "A5"

    # 视觉强调：L1规则行
    for idx, rr in enumerate(rule_hit_rows):
        if rr["severity"] == "L1-致命":
            row_no = summary_start + idx
            for col in range(1, 10):
                ws1.cell(row=row_no, column=col).fill = ALERT_FILL

    del_path = os.path.join(DEL, "订单交易域月度批量质检与异常分级处置报告.xlsx")
    save_workbook_with_cache(wb, del_path, fcache)
    return del_path, fcache, dict(
        line_start=line_start, line_end=line_end, wh_start=wh_start, wh_end=wh_end,
        hit_start=hit_start, hit_end=hit_end, summary_start=summary_start, summary_end=summary_end,
    )


# -----------------------------
# 6. 回读验证与stats.json
# -----------------------------
def verify_deliverable(del_path):
    for fn in sorted(os.listdir(ATT)):
        p = os.path.join(ATT, fn)
        assert os.path.getsize(p) >= 3000, f"附件过小: {fn}"
    assert os.path.getsize(del_path) >= 3000, "交付物过小"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 8, wb_f.sheetnames
    formula_count = 0
    missing = []
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for row_f, row_v in zip(ws_f.iter_rows(), ws_v.iter_rows()):
            for cf, cv in zip(row_f, row_v):
                if isinstance(cf.value, str) and cf.value.startswith("="):
                    formula_count += 1
                    if cv.value is None:
                        missing.append(f"{sname}!{cf.coordinate}")
    assert not missing, f"公式缓存缺失: {missing[:10]}"
    assert formula_count >= 250, f"公式数量过少: {formula_count}"

    ws1v = wb_v["质检总览与处置看板"]
    assert int(ws1v["C10"].value) == total_eval_records
    assert int(ws1v["C11"].value) == total_hits
    assert int(ws1v["C13"].value) == dimension_hit_counts["完整性"]
    assert int(ws1v["C14"].value) == dimension_hit_counts["一致性"]
    assert int(ws1v["C15"].value) == dimension_hit_counts["及时性"]
    assert int(ws1v["C16"].value) == dimension_hit_counts["有效性"]
    assert int(ws1v["C17"].value) == severity_hit_counts["L1-致命"]
    assert int(ws1v["C18"].value) == severity_hit_counts["L2-严重"]
    assert int(ws1v["C19"].value) == severity_hit_counts["L3-一般"]
    assert int(ws1v["C20"].value) == affected_order_count
    assert abs(float(ws1v["C21"].value) - float(affected_payable)) < 0.01
    return formula_count


def build_stats(formula_count):
    status_counts = defaultdict(int)
    for o in orders:
        status_counts[o["order_status"]] += 1
    channel_counts = defaultdict(int)
    for o in orders:
        channel_counts[o["channel_name"]] += 1

    action_counts = defaultdict(int)
    owner_counts = defaultdict(int)
    for h in hits:
        action_counts[h["action"]] += 1
        owner_counts[h["owner"]] += 1

    stats = {
        "tid": TID,
        "scenario": "棉朵BloomBaby订单交易域2026-04月度批量质检：完整性/一致性/及时性/有效性四维规则引擎、异常分级处置与修复建议输出",
        "brand": "棉朵BloomBaby",
        "company": "棉朵（上海）母婴科技有限公司",
        "currency": "CNY",
        "batch_month": BATCH_MONTH,
        "window": WINDOW_TEXT,
        "cutoff": CUTOFF_TEXT,
        "formula_count": formula_count,
        "input_scale": {
            "order_headers": len(orders),
            "order_lines": len(lines),
            "payment_rows": len(payments),
            "warehouse_events": len(warehouses),
            "channels": len(CHANNELS),
            "skus": len(PRODUCTS),
        },
        "rule_engine": {
            "rule_count": len(RULES),
            "quality_records": total_eval_records,
            "hit_total": total_hits,
            "hit_rate_pct": round(total_hits / total_eval_records * 100, 2),
            "dimension_eval_counts": {
                dim: sum(x["eval_records"] for x in rule_hit_rows if x["dimension"] == dim)
                for dim in ["完整性", "一致性", "及时性", "有效性"]
            },
            "dimension_hit_counts": dict(dimension_hit_counts),
            "severity_hit_counts": dict(severity_hit_counts),
            "rules": rule_hit_rows,
        },
        "business_impact": {
            "affected_order_count": affected_order_count,
            "affected_order_payable_cny": float(money(affected_payable)),
            "total_order_payable_cny": float(money(total_payable)),
            "total_item_gross_cny": float(money(total_gross)),
            "affected_payable_share_pct": round(float(affected_payable / total_payable) * 100, 2),
            "payment_refund_total_cny": float(money(total_refund_pay)),
        },
        "repair_dispatch": {
            "by_action": dict(action_counts),
            "by_owner": dict(owner_counts),
            "sla_counts": {
                "T+0 4小时止血": sum(1 for h in hits if h["sla"] == "T+0 4小时止血"),
                "T+1修复并复核": sum(1 for h in hits if h["sla"] == "T+1修复并复核"),
                "T+3批量修复": sum(1 for h in hits if h["sla"] == "T+3批量修复"),
            },
        },
        "status_counts": dict(status_counts),
        "channel_counts": dict(channel_counts),
        "hit_details": hits,
    }
    return stats


def main():
    generate_attachments()
    del_path, fcache, layout = generate_deliverable()
    formula_count = verify_deliverable(del_path)
    stats = build_stats(formula_count)
    stats_path = os.path.join(TMP, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write("\n")

    print("generated attachments=5 deliverables=1 stats=", stats_path)
    print("input_scale:", json.dumps(stats["input_scale"], ensure_ascii=False))
    print("rule_engine_summary:", json.dumps({k: v for k, v in stats["rule_engine"].items() if k != "rules"}, ensure_ascii=False))
    print("business_impact:", json.dumps(stats["business_impact"], ensure_ascii=False))
    print("repair_dispatch:", json.dumps(stats["repair_dispatch"], ensure_ascii=False))
    for rr in stats["rule_engine"]["rules"]:
        print(rr["rule_id"], rr["dimension"], rr["severity"], f"eval={rr['eval_records']}", f"hit={rr['hit_records']}", f"rate={rr['hit_rate_pct']}%")


if __name__ == "__main__":
    main()
