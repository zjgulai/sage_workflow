#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467471286052 支付对账与差错工作流 > 生成支付调账建议（P2，meta_hit=false）
场景：棉朵BloomBaby 常规月结口径——2026-10 常规经营期支付宝/微信支付/银联/京东支付/抖音支付
      5 类支付通道的账单差异调账建议。输入手续费差异、退款未同步、跨期结算、支付成功订单取消、
      部分退款、账单缺失、内部重复入账、金额尾差、结算净额差异九类差异；按会计科目、借贷方向、
      调整金额、证据充分性、金额重要性、是否影响资金头寸分类，输出逐笔调账建议、批量汇总凭证
      建议、暂估/冲回建议与不可调账升级清单。本题为常规月结口径，不覆盖大促复杂支付机制（T4）。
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

TID = "7709037467471286052"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 10, 1)
PERIOD_END = date(2026, 10, 31)
SETTLE_CUTOFF = date(2026, 11, 3)          # 月结对账完成日
REPORT_DATE = date(2026, 11, 6)            # 调账建议出具日
CROSS_START = date(2026, 9, 25)            # 跨期差异允许溯及的交易起始日

MAT_MAJOR = Decimal("50000.00")            # 单笔差异≥5万 判重大
MAT_IMPORTANT = Decimal("5000.00")         # 单笔差异≥5000 判重要（恰=5000按重要，闭区间）
TAIL_MAX = Decimal("100.00")               # 金额尾差上限（恰=100仍属尾差）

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
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q4(D(a) / D(b))) if b else 0.0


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
# 二、支付通道主数据与内部流水台账生成（附件04事实源）
# ============================================================
# 通道：code, 名称, 合同手续费率（内部口径费率）
CHANNELS = [
    ("ALIPAY", "支付宝", Decimal("0.006")),
    ("WECHAT", "微信支付", Decimal("0.006")),
    ("UNIONPAY", "银联", Decimal("0.005")),
    ("JDPAY", "京东支付", Decimal("0.006")),
    ("DOUYIN", "抖音支付", Decimal("0.010")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

# 差异类型：code, 名称, 定义摘要, 允许差异方向
D_TYPES = [
    ("FEE", "手续费差异", "渠道实际扣收手续费与合同费率测算不一致", ["渠道少付", "渠道多付"]),
    ("REFUND_NOSYNC", "退款未同步", "退款在渠道与内部一侧已完成、另一侧未同步扣款/确认", ["渠道少付", "渠道多付"]),
    ("CROSS_PERIOD", "跨期结算", "交易与结算分属不同会计期间，造成本期净额错配", ["渠道少付", "渠道多付"]),
    ("PAY_CANCEL", "支付成功订单取消", "支付成功后订单取消，渠道款项未退回或已扣回", ["渠道少付", "渠道多付"]),
    ("PART_REFUND", "部分退款", "部分退款金额在渠道扣款与内部确认口径不一致", ["渠道少付", "渠道多付"]),
    ("BILL_MISSING", "账单缺失", "渠道月结账单缺失或批次不完整，无法核验结算明细", ["渠道少付", "渠道多付"]),
    ("DUP_ENTRY", "内部重复入账", "内部账务将同一渠道结算款重复入账或漏记", ["内部多记", "内部少记"]),
    ("TAIL_DIFF", "金额尾差", "分笔结算金额四舍五入产生的尾差", ["渠道少付", "渠道多付"]),
    ("NET_DIFF", "结算净额差异", "渠道结算净额与内部应收净额之间的未分解残差", ["渠道少付", "渠道多付"]),
]
DT_BY_CODE = {t[0]: t for t in D_TYPES}
DT_CODES = [t[0] for t in D_TYPES]

# 各通道内部流水规模（支付订单笔数、退款笔数）
ORDER_COUNT = {"ALIPAY": 56, "WECHAT": 50, "UNIONPAY": 42, "JDPAY": 40, "DOUYIN": 46}
REFUND_COUNT = {"ALIPAY": 18, "WECHAT": 15, "UNIONPAY": 12, "JDPAY": 11, "DOUYIN": 14}


def gen_internal_ledger():
    """生成附件04内部订单与退款流水。返回 (orders, refunds, per_channel 汇总)。

    orders: dict per record；refunds 同。金额全部 Decimal 2dp 实算。
    PAY_c = Σ支付订单交易金额；FEE_c = Σ合同手续费（=金额×合同费率 ROUND_HALF_UP）；
    REF_c = Σ退款流水中状态=已完成 的退款金额。
    """
    rng = random.Random(7709037052)
    orders = []
    refunds = []
    for ci, (code, cname, rate) in enumerate(CHANNELS):
        n_ord = ORDER_COUNT[code]
        ord_seqs = list(range(1, n_ord + 1))
        # 订单金额：280~3600 元，首尾与中间穿插大额单
        amounts = []
        for k in range(n_ord):
            if k == 0:
                amt = Decimal("16800.00")          # 期间首日大额单边界
            elif k == n_ord - 1:
                amt = Decimal("12400.00")          # 期间末日边界
            elif k == n_ord // 2:
                amt = Decimal("14600.00")
            else:
                amt = q2(D(rng.randint(90000, 1280000)) / D(100))
            amounts.append(amt)
        for k, amt in enumerate(amounts):
            dt = PERIOD_START + timedelta(days=rng.randrange(31))
            if k == 0:
                dt = PERIOD_START
            elif k == n_ord - 1:
                dt = PERIOD_END
            fee = q2(amt * rate)
            batch = f"SETTLE-{PERIOD_START:%Y%m}-{code}-{(dt.day - 1) // 7 + 1:02d}"
            oid = f"BD{PERIOD_START:%Y%m}{dt.day:02d}{k + 1:03d}"
            orders.append(dict(
                seq=len(orders) + 1, ch=code, ch_name=cname, order_id=oid,
                pay_id=f"PAY{PERIOD_START:%Y%m}{code}{k + 1:04d}",
                amount=amt, fee=fee, dt=dt, batch=batch, status="支付成功",
            ))
        # 退款流水：状态 已完成/退款中；金额 60~2600，少量大额
        n_ref = REFUND_COUNT[code]
        used_orders = rng.sample(orders[-n_ord:], min(n_ref, n_ord))
        # 需要同通道订单：重取本通道订单
        ch_orders = [o for o in orders if o["ch"] == code]
        used_orders = rng.sample(ch_orders, min(n_ref, len(ch_orders)))
        for k, o in enumerate(used_orders):
            if k % 9 == 8:
                amt = q2(D(rng.randint(300000, 560000)) / D(100))   # 偶发大额退款 3000~5600
            else:
                amt = q2(D(rng.randint(6000, 260000)) / D(100))
            amt = min(amt, o["amount"])
            status = "退款中" if k % 4 == 3 else "已完成"
            rdt = min(PERIOD_END, o["dt"] + timedelta(days=rng.randint(1, 9)))
            refunds.append(dict(
                seq=len(refunds) + 1, ch=code, ch_name=cname,
                ref_id=f"RF{PERIOD_START:%Y%m}{code}{k + 1:04d}",
                order_id=o["order_id"], order_amount=o["amount"],
                amount=amt, dt=rdt, status=status,
                reason=rng.choice(["商品质量问题", "尺码不合适", "发错商品", "七天无理由", "物流破损"]),
            ))
    # 汇总
    summary = {}
    for code, cname, rate in CHANNELS:
        ch_orders = [o for o in orders if o["ch"] == code]
        ch_refs = [r for r in refunds if r["ch"] == code]
        pay = q2(sum(o["amount"] for o in ch_orders))
        fee = q2(sum(o["fee"] for o in ch_orders))
        ref_done = q2(sum(r["amount"] for r in ch_refs if r["status"] == "已完成"))
        ref_doing = q2(sum(r["amount"] for r in ch_refs if r["status"] == "退款中"))
        correct_net = q2(pay - fee - ref_done)     # 内部正确口径应收净额（未含账务差错）
        summary[code] = dict(pay=pay, fee=fee, ref_done=ref_done, ref_doing=ref_doing,
                             correct_net=correct_net, n_orders=len(ch_orders), n_refunds=len(ch_refs))
    return orders, refunds, summary


ORDERS, REFUNDS, CH_SUM = gen_internal_ledger()
N_ORDERS = len(ORDERS)
N_REFUNDS = len(REFUNDS)
TOTAL_PAY = q2(sum(CH_SUM[c]["pay"] for c in CH_CODES))
TOTAL_FEE = q2(sum(CH_SUM[c]["fee"] for c in CH_CODES))
TOTAL_REF = q2(sum(CH_SUM[c]["ref_done"] for c in CH_CODES))
print("orders:", N_ORDERS, "refunds:", N_REFUNDS, "pay:", TOTAL_PAY, "fee:", TOTAL_FEE, "ref:", TOTAL_REF)

# ============================================================
# 三、差异明细台账生成（附件03事实源）
# ============================================================
# 每通道×差异类型配额（合计104条）；NET_DIFF 每通道2条，其中1条为渠道差异净额plug
CH_TYPE_QUOTA = {
    "ALIPAY":   {"FEE": 4, "REFUND_NOSYNC": 3, "CROSS_PERIOD": 3, "PAY_CANCEL": 2,
                 "PART_REFUND": 3, "BILL_MISSING": 2, "DUP_ENTRY": 2, "TAIL_DIFF": 3, "NET_DIFF": 2},
    "WECHAT":   {"FEE": 3, "REFUND_NOSYNC": 3, "CROSS_PERIOD": 2, "PAY_CANCEL": 2,
                 "PART_REFUND": 2, "BILL_MISSING": 2, "DUP_ENTRY": 1, "TAIL_DIFF": 2, "NET_DIFF": 2},
    "UNIONPAY": {"FEE": 4, "REFUND_NOSYNC": 2, "CROSS_PERIOD": 3, "PAY_CANCEL": 2,
                 "PART_REFUND": 3, "BILL_MISSING": 1, "DUP_ENTRY": 2, "TAIL_DIFF": 3, "NET_DIFF": 2},
    "JDPAY":    {"FEE": 3, "REFUND_NOSYNC": 3, "CROSS_PERIOD": 2, "PAY_CANCEL": 2,
                 "PART_REFUND": 2, "BILL_MISSING": 2, "DUP_ENTRY": 1, "TAIL_DIFF": 2, "NET_DIFF": 2},
    "DOUYIN":   {"FEE": 4, "REFUND_NOSYNC": 3, "CROSS_PERIOD": 2, "PAY_CANCEL": 2,
                 "PART_REFUND": 2, "BILL_MISSING": 1, "DUP_ENTRY": 2, "TAIL_DIFF": 2, "NET_DIFF": 2},
}
N_DIFF = sum(sum(q.values()) for q in CH_TYPE_QUOTA.values())
assert N_DIFF == 104, N_DIFF

# 证据充分性×金额确认状态 计划（按类型全局计数），决定处理路径
# path: 证据不足→升级；无法确认→升级；DUP→冲回；待确认→暂估；其余→可调账
EVIDENCE_PLAN = {
    "FEE":           [("证据充分", "已确认")] * 14 + [("证据部分", "已确认")] * 2
                     + [("证据充分", "待确认")] * 1 + [("证据不足", "已确认")] * 1,
    "REFUND_NOSYNC": [("证据充分", "已确认")] * 10 + [("证据部分", "已确认")] * 2
                     + [("证据充分", "待确认")] * 1 + [("证据不足", "已确认")] * 1,
    "CROSS_PERIOD":  [("证据充分", "已确认")] * 7 + [("证据部分", "已确认")] * 2
                     + [("证据充分", "待确认")] * 3,
    "PAY_CANCEL":    [("证据充分", "已确认")] * 6 + [("证据部分", "已确认")] * 2
                     + [("证据部分", "待确认")] * 2,
    "PART_REFUND":   [("证据充分", "已确认")] * 9 + [("证据部分", "已确认")] * 2
                     + [("证据充分", "待确认")] * 1,
    "BILL_MISSING":  [("证据不足", "无法确认")] * 8,
    "DUP_ENTRY":     [("证据充分", "已确认")] * 5 + [("证据部分", "已确认")] * 3,
    "TAIL_DIFF":     [("证据充分", "已确认")] * 10 + [("证据部分", "已确认")] * 2,
    "NET_DIFF":      [("证据充分", "已确认")] * 7 + [("证据部分", "已确认")] * 1
                     + [("证据充分", "待确认")] * 1 + [("证据不足", "无法确认")] * 1,
}
for t, plan in EVIDENCE_PLAN.items():
    total_quota = sum(q[t] for q in CH_TYPE_QUOTA.values())
    assert len(plan) == total_quota, (t, len(plan), total_quota)

# 各类型差异金额生成区间（元）
AMT_RANGE = {
    "FEE": (Decimal("12.00"), Decimal("1800.00")),
    "REFUND_NOSYNC": (Decimal("80.00"), Decimal("4500.00")),
    "CROSS_PERIOD": (Decimal("300.00"), Decimal("8000.00")),
    "PAY_CANCEL": (Decimal("120.00"), Decimal("3800.00")),
    "PART_REFUND": (Decimal("60.00"), Decimal("2400.00")),
    "BILL_MISSING": (Decimal("800.00"), Decimal("15000.00")),
    "DUP_ENTRY": (Decimal("500.00"), Decimal("10000.00")),
    "TAIL_DIFF": (Decimal("5.00"), Decimal("99.99")),
    "NET_DIFF": (Decimal("50.00"), Decimal("30000.00")),
}

# 各通道目标差异净额率（渠道结算净额-内部账面应收净额）/ PAY，带符号
TARGET_GAP_RATE = {
    "ALIPAY": D("0.0030"), "WECHAT": D("-0.0025"), "UNIONPAY": D("0.0040"),
    "JDPAY": D("-0.0018"), "DOUYIN": D("0.0022"),
}


def rand_amt(rng, lo, hi):
    """[lo,hi] 区间随机 2dp 金额。"""
    return q2(D(rng.randint(int(lo * 100), int(hi * 100))) / D(100))


def signed_amt(rec):
    """差异对（渠道结算净额-内部账面应收净额）的有符号贡献。"""
    if rec["amt"] is None:
        return Decimal("0")
    if rec["dir"] in ("渠道多付", "内部少记"):
        return rec["amt"]
    return -rec["amt"]


def path_of(dtype, evidence, status):
    if evidence == "证据不足":
        return "升级"
    if status == "无法确认":
        return "升级"
    if dtype == "DUP_ENTRY":
        return "冲回"
    if status == "待确认":
        return "暂估"
    return "可调账"


def materiality(amt):
    a = abs(D(amt))
    if a >= MAT_MAJOR:
        return "重大"
    if a >= MAT_IMPORTANT:
        return "重要"
    return "一般"


NOTE_T = {
    "FEE": [
        "渠道手续费实扣与合同费率测算不一致，按合同费率{rate}重算存在差异",
        "渠道账单手续费栏与费率协议不符，需按协议费率追差",
        "费率协议季度调整未在渠道侧同步，导致手续费多扣/少扣",
    ],
    "REFUND_NOSYNC": [
        "退款已在{side}完成，渠道结算未同步扣回/内部未确认，跨期挂账",
        "渠道退款扣款与内部退款台账不同步，需按退款原单核对",
        "退款批次结算延迟导致渠道扣款未同步，形成未同步差异",
    ],
    "CROSS_PERIOD": [
        "交易发生与渠道结算分属不同会计期间，本期净额错配",
        "T+1结算批次跨月，10月交易于11月到账/9月交易于10月到账",
        "渠道结算周期与公司月结口径不一致，需按权责发生制重分类",
    ],
    "PAY_CANCEL": [
        "支付成功后订单取消，渠道款项未退回或已扣回，需确认退款路径",
        "取消订单支付款滞留渠道结算，内部收入已冲回，需追退",
        "渠道对已取消订单仍按成功支付结算，需发起争议核实",
    ],
    "PART_REFUND": [
        "部分退款金额渠道扣款与内部批准口径不一致",
        "部分退款拆分扣款未同步，差额需核对原退款单",
        "多次部分退款合并结算导致扣款口径差异",
    ],
    "BILL_MISSING": [
        "渠道月结账单缺失/批次不完整，无法核验结算明细，需渠道补发",
        "渠道账单文件未按时推送，内部流水已归集，差异金额为测算待核实",
        "渠道对账单接口异常导致账单缺失，需人工调取渠道后台",
    ],
    "DUP_ENTRY": [
        "内部账务将同一渠道结算款重复入账，需红字冲回",
        "渠道到账回单与手工凭证重复登记，需冲销多记部分",
        "日终自动入账与手工补录重复，需核对原始回单",
    ],
    "TAIL_DIFF": [
        "分笔结算金额四舍五入尾差，按尾差口径处理",
        "多笔小额交易汇总舍入产生尾差，金额不重大",
        "渠道按分笔四舍五入与公司汇总口径差异，属尾差",
    ],
    "NET_DIFF": [
        "渠道结算净额与内部应收净额残差，未能分解至具体类型",
        "扣除已识别差异后仍有净额残差，需渠道出具结算明细核对",
        "结算净额差异为多类型差异轧差后的残余，需逐项排查",
    ],
}


def gen_diff_records():
    """生成全部差异记录。架构：骨架→金额→方向平衡→口径→plug→断言。

    记录字段：rid, ch, ch_name, dtype, dir, amt, ch_amt, int_amt,
              occ_date, find_date, ref_no, evidence, status, funds, note,
              link_ref, is_plug, seq
    """
    rng = random.Random(7709037052001)
    records = []
    seq = 0

    # ---------- 1) 骨架：类型×通道配额 ----------
    for ch in CH_CODES:
        cname = CH_BY_CODE[ch][1]
        for dtype, cnt in CH_TYPE_QUOTA[ch].items():
            for k in range(cnt):
                seq += 1
                is_plug = (dtype == "NET_DIFF" and k == cnt - 1)
                records.append(dict(
                    rid=f"TMP{seq:04d}", ch=ch, ch_name=cname, dtype=dtype,
                    dir=None, amt=None, ch_amt=None, int_amt=None,
                    occ_date=None, find_date=None, ref_no=None,
                    evidence=None, status=None, funds=None, note=None,
                    link_ref=None, is_plug=is_plug, seq=seq,
                ))
    assert len(records) == N_DIFF == 104

    # DUP_ENTRY 方向：全局 内部多记5/内部少记3
    dups = [r for r in records if r["dtype"] == "DUP_ENTRY"]
    rng.shuffle(dups)
    for i, r in enumerate(dups):
        r["dir"] = "内部多记" if i < 5 else "内部少记"

    # 其余类型方向：初始伪随机（渠道少付/渠道多付），平衡步再调整
    for r in records:
        if r["dir"] is None and not r["is_plug"]:
            r["dir"] = ["渠道少付", "渠道多付"][(r["seq"] * 7 + CH_CODES.index(r["ch"])) % 2]

    # 证据/状态分配：每类型计划洗牌后发放；plug 固定（证据充分，已确认）
    by_type = defaultdict(list)
    for r in records:
        by_type[r["dtype"]].append(r)
    for dtype, plan in EVIDENCE_PLAN.items():
        pool = list(plan)
        rng.shuffle(pool)
        recs = by_type[dtype]
        # 所有 plug（每通道1条）先各自分配（证据充分，已确认）→ 保证可调账路径
        for p in [r for r in recs if r["is_plug"]]:
            idx = pool.index(("证据充分", "已确认"))
            p["evidence"], p["status"] = pool.pop(idx)
        for r in recs:
            if r["evidence"] is None:
                r["evidence"], r["status"] = pool.pop()
        assert not pool, (dtype, len(pool))

    # ---------- 2) 金额生成 ----------
    done_refs = defaultdict(list)
    doing_refs = defaultdict(list)
    for rf in REFUNDS:
        (done_refs if rf["status"] == "已完成" else doing_refs)[rf["ch"]].append(rf)
    for v in done_refs.values():
        rng.shuffle(v)
    for v in doing_refs.values():
        rng.shuffle(v)
    used_ref_ids = set()

    def take_ref(ch, want_done):
        pool = done_refs[ch] if want_done else doing_refs[ch]
        while pool:
            rf = pool.pop()
            if rf["ref_id"] not in used_ref_ids and rf["amount"] <= D("6500"):
                used_ref_ids.add(rf["ref_id"])
                return rf
        return None

    linked_nosync = set()
    for r in records:
        dtype = r["dtype"]
        if r["is_plug"]:
            continue
        ch = r["ch"]
        lo, hi = AMT_RANGE[dtype]
        if dtype == "REFUND_NOSYNC":
            want_done = (r["dir"] == "渠道多付")
            rf = take_ref(ch, want_done)
            if rf is not None:
                r["link_ref"] = rf["ref_id"]
                r["amt"] = rf["amount"]
                linked_nosync.add(r["rid"])
            else:
                r["amt"] = rand_amt(rng, lo, hi)
        else:
            r["amt"] = rand_amt(rng, lo, hi)

    # ---------- 3) 边界金额注入（平移前） ----------
    boundary_marks = {}
    cand = next(r for r in records
                if r["dtype"] == "CROSS_PERIOD" and not r["is_plug"]
                and path_of(r["dtype"], r["evidence"], r["status"]) == "可调账"
                and r["amt"] != Decimal("5000.00"))
    cand["amt"] = Decimal("5000.00")
    boundary_marks[cand["rid"]] = "exact_5000"

    cand = next(r for r in records
                if r["dtype"] == "NET_DIFF" and not r["is_plug"]
                and r["evidence"] == "证据充分" and r["status"] == "已确认"
                and r["amt"] != Decimal("50000.00"))
    cand["amt"] = Decimal("50000.00")
    boundary_marks[cand["rid"]] = "exact_50000"

    cand = next(r for r in records
                if r["dtype"] == "TAIL_DIFF" and r["evidence"] == "证据充分"
                and r["status"] == "已确认" and r["amt"] != Decimal("100.00"))
    cand["amt"] = Decimal("100.00")
    boundary_marks[cand["rid"]] = "tail_100"
    for r in records:
        if r["dtype"] == "TAIL_DIFF" and r["amt"] is not None \
                and Decimal("100.00") <= r["amt"] < Decimal("100.01") \
                and boundary_marks.get(r["rid"]) != "tail_100":
            r["amt"] = q2(r["amt"] - Decimal("0.01"))

    # ---------- 4) 方向平衡：每通道贪心翻转使 Σsigned(非升级,非plug) 最小 ----------
    FLIP_PAIR = {"渠道少付": "渠道多付", "渠道多付": "渠道少付",
                 "内部多记": "内部少记", "内部少记": "内部多记"}

    def flippable(r):
        if r["is_plug"]:
            return False
        if r["dtype"] == "REFUND_NOSYNC" and r["rid"] in linked_nosync:
            return False
        return r["dir"] in FLIP_PAIR

    for ch in CH_CODES:
        ch_recs = [r for r in records if r["ch"] == ch]
        cands = [r for r in ch_recs
                 if flippable(r) and path_of(r["dtype"], r["evidence"], r["status"]) != "升级"]

        def ssum():
            return q2(sum(signed_amt(r) for r in ch_recs
                          if not r["is_plug"]
                          and path_of(r["dtype"], r["evidence"], r["status"]) != "升级"))

        best = None
        for restart in range(60):
            r2 = random.Random(880000 + CH_CODES.index(ch) * 977 + restart)
            for r in cands:
                r["dir"] = r2.choice(["内部多记", "内部少记"]) if r["dtype"] == "DUP_ENTRY" \
                    else ("渠道少付" if r2.random() < 0.5 else "渠道多付")
            cur = ssum()
            improved, it = True, 0
            while improved and it < 400:
                improved = False
                it += 1
                for r in cands:
                    r["dir"] = FLIP_PAIR[r["dir"]]
                    new = ssum()
                    if abs(new) < abs(cur):
                        cur = new
                        improved = True
                    else:
                        r["dir"] = FLIP_PAIR[r["dir"]]
            if best is None or abs(cur) < abs(best[0]):
                best = (cur, {r["rid"]: r["dir"] for r in cands})
        for r in cands:
            r["dir"] = best[1][r["rid"]]
        print(f"  ch {ch}: balanced |S_excl|={abs(best[0])} cands={len(cands)}")

    # ---------- 4.5) 账单口径合理性修复 ----------
    # 渠道手续费实际=合同费-ΣFEE signed、渠道退款扣款实际=已完成退款-Σ退款类 signed。
    # 方向平衡只管差异净额，不管账单列合理性；此处翻转 FEE/REFUND_NOSYNC/PART_REFUND
    # 方向，使两列实际额落在合同口径的 [0.4,1.8] 倍区间（不为负、不失真）。
    # plug 在第6步才计算，翻转只改变 s_excl，差异净额闭合不受影响。
    REF_GROUP = ("REFUND_NOSYNC", "PART_REFUND")

    def bill_state(ch):
        recs = [r for r in records if r["ch"] == ch and not r["is_plug"]]
        fee = CH_SUM[ch]["fee"]
        refd = CH_SUM[ch]["ref_done"]
        fs = q2(sum(signed_amt(r) for r in recs if r["dtype"] == "FEE"))
        rs = q2(sum(signed_amt(r) for r in recs if r["dtype"] in REF_GROUP))
        return fee - fs, refd - rs   # fee_actual, ref_actual

    def bill_violation(ch):
        fa, ra = bill_state(ch)
        fee = CH_SUM[ch]["fee"]
        refd = CH_SUM[ch]["ref_done"]
        v = Decimal("0")
        for act, base in ((fa, fee), (ra, refd)):
            lo, hi = base * D("0.4"), base * D("1.8")
            if act < lo:
                v += lo - act
            elif act > hi:
                v += act - hi
        return v

    for ch in CH_CODES:
        ch_recs = [r for r in records if r["ch"] == ch and not r["is_plug"]
                   and r["dtype"] in ("FEE",) + REF_GROUP and flippable(r)]
        best_v = bill_violation(ch)
        best_dirs = {r["rid"]: r["dir"] for r in ch_recs}
        for _ in range(300):
            v = bill_violation(ch)
            if v < best_v:
                best_v = v
                best_dirs = {r["rid"]: r["dir"] for r in ch_recs}
            if v <= 0:
                break
            # 枚举所有可翻转候选，选使违规最小者
            base_fa, base_ra = bill_state(ch)
            fee = CH_SUM[ch]["fee"]
            refd = CH_SUM[ch]["ref_done"]
            recs_all = [r for r in records if r["ch"] == ch and not r["is_plug"]]
            fs = q2(sum(signed_amt(r) for r in recs_all if r["dtype"] == "FEE"))
            rs = q2(sum(signed_amt(r) for r in recs_all if r["dtype"] in REF_GROUP))

            def viol_of(fa, ra):
                vv = Decimal("0")
                for act, base in ((fa, fee), (ra, refd)):
                    lo, hi = base * D("0.4"), base * D("1.8")
                    if act < lo:
                        vv += lo - act
                    elif act > hi:
                        vv += act - hi
                return vv

            cur_v = viol_of(base_fa, base_ra)
            best_move, best_mv = None, cur_v
            for r in ch_recs:
                s = signed_amt(r)
                if s == 0:
                    continue
                nfs = fs - 2 * s if r["dtype"] == "FEE" else fs
                nrs = rs - 2 * s if r["dtype"] in REF_GROUP else rs
                mv = viol_of(fee - nfs, refd - nrs)
                if mv < best_mv or (mv == best_mv and best_move is not None
                                    and r["amt"] > best_move["amt"]):
                    best_mv, best_move = mv, r
            if best_move is None or best_mv >= cur_v:
                break
            best_move["dir"] = FLIP_PAIR[best_move["dir"]]
        # 回滚到历史最优方向
        for r in ch_recs:
            r["dir"] = best_dirs[r["rid"]]
        fa, ra = bill_state(ch)
        print(f"  ch {ch}: bill fee_act={fa} ref_act={ra} viol={bill_violation(ch)}")

    # ---------- 5) 口径金额生成（方向已定） ----------
    for r in records:
        if r["is_plug"] or r["amt"] is None:
            continue
        dtype = r["dtype"]
        amt = r["amt"]
        if dtype == "REFUND_NOSYNC":
            if r["dir"] == "渠道多付":
                r["ch_amt"], r["int_amt"] = Decimal("0.00"), amt
            else:
                r["ch_amt"], r["int_amt"] = amt, Decimal("0.00")
        elif dtype == "PAY_CANCEL":
            if r["dir"] == "渠道多付":
                r["ch_amt"], r["int_amt"] = amt, Decimal("0.00")
            else:
                r["ch_amt"], r["int_amt"] = Decimal("0.00"), amt
        elif dtype == "CROSS_PERIOD":
            if r["dir"] == "渠道少付":
                r["ch_amt"], r["int_amt"] = Decimal("0.00"), amt
            else:
                r["ch_amt"], r["int_amt"] = amt, Decimal("0.00")
        elif dtype == "DUP_ENTRY":
            base = rand_amt(rng, amt + Decimal("200"), amt + Decimal("8000"))
            if r["dir"] == "内部多记":
                r["ch_amt"], r["int_amt"] = base, q2(base + amt)
            else:
                r["int_amt"] = q2(base - amt)
                if r["int_amt"] < 0:
                    r["int_amt"] = Decimal("0.00")
                r["ch_amt"] = base
        elif dtype == "BILL_MISSING":
            base = rand_amt(rng, Decimal("500"), Decimal("15000"))
            if r["dir"] == "渠道少付":
                r["ch_amt"], r["int_amt"] = Decimal("0.00"), amt
            else:
                r["ch_amt"], r["int_amt"] = q2(base + amt), base
        else:
            # FEE / PART_REFUND / TAIL_DIFF / NET_DIFF(非plug)：双边正值、差=amt
            base = rand_amt(rng, amt + Decimal("30"), amt + Decimal("12000"))
            if r["dir"] == "渠道少付":
                r["ch_amt"], r["int_amt"] = q2(base + amt), base
            else:
                r["ch_amt"], r["int_amt"] = base, q2(base + amt)
        assert abs(q2(D(r["ch_amt"]) - D(r["int_amt"]))) == amt, \
            (r["dtype"], r["dir"], r["ch_amt"], r["int_amt"], amt)

    # ---------- 6) plug：每通道最后一条 NET_DIFF 吸收残差至目标净额 ----------
    plugs = {}
    for ch in CH_CODES:
        ch_recs = [r for r in records if r["ch"] == ch]
        plug = next(r for r in ch_recs if r["is_plug"])
        s_excl = q2(sum(signed_amt(r) for r in ch_recs
                        if not r["is_plug"]
                        and path_of(r["dtype"], r["evidence"], r["status"]) != "升级"))
        target = q2(CH_SUM[ch]["pay"] * TARGET_GAP_RATE[ch])
        needed = q2(target - s_excl)
        assert needed != 0, ch
        plug["dir"] = "渠道多付" if needed > 0 else "渠道少付"
        plug["amt"] = abs(needed)
        base = rand_amt(rng, plug["amt"] + Decimal("500"), plug["amt"] + Decimal("25000"))
        if plug["dir"] == "渠道少付":
            plug["ch_amt"], plug["int_amt"] = q2(base + plug["amt"]), base
        else:
            plug["ch_amt"], plug["int_amt"] = base, q2(base + plug["amt"])
        plugs[ch] = dict(target=target, s_excl=s_excl, plug_amt=plug["amt"], plug_dir=plug["dir"])
        print(f"  plug {ch}: target={target} s_excl={s_excl} plug_amt={plug['amt']}")

    # ---------- 7) 日期/单号/资金头寸/说明 ----------
    for r in records:
        dtype = r["dtype"]
        ch = r["ch"]
        rd = random.Random(7709037 + r["seq"] * 131)
        if dtype == "CROSS_PERIOD" and r["dir"] == "渠道多付":
            occ = CROSS_START + timedelta(days=rd.randrange(6))
        elif dtype == "BILL_MISSING":
            occ = PERIOD_START + timedelta(days=rd.randrange(28, 31))
        else:
            occ = PERIOD_START + timedelta(days=rd.randrange(31))
        find = SETTLE_CUTOFF + timedelta(days=rd.randrange(5))
        r["occ_date"], r["find_date"] = occ, find
        if dtype in ("DUP_ENTRY", "TAIL_DIFF"):
            r["funds"] = "否"
        elif dtype == "CROSS_PERIOD":
            r["funds"] = "否" if r["seq"] % 5 == 0 else "是"
        else:
            r["funds"] = "是"
        r["ref_no"] = r["link_ref"] if r["link_ref"] else f"{dtype[:3].upper()}-{ch}-{r['seq']:03d}"
        note_pool = NOTE_T[dtype]
        note = note_pool[r["seq"] % len(note_pool)]
        rate = CH_BY_CODE[ch][2]
        note = note.replace("{rate}", f"{rate * 100:.2f}%").replace("{side}", "渠道/内部")
        if r["is_plug"]:
            note += "；本记录为渠道差异净额轧差核对项"
        r["note"] = note

    # 期间/发现边界注入
    r_first = next(r for r in records if r["dtype"] == "FEE" and r["ch"] == "ALIPAY"
                   and not r["is_plug"])
    r_first["occ_date"] = PERIOD_START
    r_first["note"] += "；发生日期为核算期首日"
    boundary_marks[r_first["rid"]] = "period_first"

    r_last = next(r for r in records if r["dtype"] == "NET_DIFF" and not r["is_plug"]
                  and r["ch"] == "DOUYIN")
    r_last["occ_date"] = PERIOD_END
    r_last["note"] += "；发生日期为核算期末日"
    boundary_marks[r_last["rid"]] = "period_last"

    r_fd = next(r for r in records if r["dtype"] == "REFUND_NOSYNC" and r["ch"] == "WECHAT"
                and not r["is_plug"])
    r_fd["find_date"] = SETTLE_CUTOFF
    r_fd["note"] += "；发现日期为月结对账完成当日"
    boundary_marks[r_fd["rid"]] = "find_cutoff"

    # 边界金额注记（note_tail 在重编号后仍保留，标记写入 note）
    for r in records:
        mark = boundary_marks.get(r["rid"])
        if mark == "exact_5000":
            r["note"] += "；差异金额恰为重要性阈值5000.00元"
        elif mark == "exact_50000":
            r["note"] += "；差异金额恰为重大性阈值50000.00元"
        elif mark == "tail_100":
            r["note"] += "；尾差金额恰为100.00元上限"

    # ---------- 8) 断言 + 重编号 ----------
    for r in records:
        assert abs(q2(D(r["ch_amt"]) - D(r["int_amt"]))) == r["amt"], r["rid"]
    for ch, p in plugs.items():
        assert Decimal("50.00") <= p["plug_amt"] <= Decimal("60000.00"), (ch, p)
        assert p["plug_amt"] not in (Decimal("5000.00"), Decimal("50000.00"),
                                     Decimal("100.00")), (ch, p)
    for bv in (Decimal("5000.00"), Decimal("50000.00")):
        hits = [r["rid"] for r in records if r["amt"] == bv]
        assert len(hits) == 1, (bv, hits)
    # 每通道差异净额闭合验证（plug 后）
    for ch in CH_CODES:
        ch_recs = [r for r in records if r["ch"] == ch]
        s = q2(sum(signed_amt(r) for r in ch_recs
                   if path_of(r["dtype"], r["evidence"], r["status"]) != "升级"))
        _pl = next(r for r in ch_recs if r["is_plug"])
        print(f"  DBG {ch}: s={s} target={plugs[ch]['target']} plug amt={_pl['amt']} "
              f"dir={_pl['dir']} path={path_of(_pl['dtype'], _pl['evidence'], _pl['status'])} "
              f"signed={signed_amt(_pl)}")
        assert s == plugs[ch]["target"], (ch, s, plugs[ch]["target"])
    # 重编号：按通道+发生日期+类型排序后统一 ADJ 编号
    records.sort(key=lambda r: (r["ch"], r["occ_date"], r["dtype"], r["seq"]))
    for i, r in enumerate(records, 1):
        r["rid"] = f"ADJ{PERIOD_START:%Y%m}{i:04d}"
        r["seq"] = i
    path_cnt = Counter(path_of(r["dtype"], r["evidence"], r["status"]) for r in records)
    print("diff records:", len(records), "paths:", dict(path_cnt))
    boundary = {
        "exact_5000": next(r["rid"] for r in records if r["amt"] == Decimal("5000.00")),
        "exact_50000": next(r["rid"] for r in records if r["amt"] == Decimal("50000.00")),
        "tail_100": next(r["rid"] for r in records
                         if r["dtype"] == "TAIL_DIFF" and r["amt"] == Decimal("100.00")),
        "period_first": next(r["rid"] for r in records if r["occ_date"] == PERIOD_START
                             and "核算期首日" in r["note"]),
        "period_last": next(r["rid"] for r in records if r["occ_date"] == PERIOD_END
                            and "核算期末日" in r["note"]),
        "find_cutoff": next(r["rid"] for r in records if r["find_date"] == SETTLE_CUTOFF
                           and "月结对账完成当日" in r["note"]),
    }
    return records, plugs, boundary


DIFFS, PLUGS, BOUNDARY = gen_diff_records()

# ============================================================
# 四、分录口径对照表（类型×方向 → 借/贷科目）——附件05与交付物共用事实源
# ============================================================
ACCT = {
    "OREC": "其他应收款-渠道差异",
    "OPAY": "其他应付款-渠道差异",
    "REC": "应收账款-支付渠道",
    "PAY": "应付账款-支付渠道",
    "BANK": "银行存款-渠道清算",
    "FEE": "财务费用-渠道手续费",
    "TAIL": "财务费用-结算尾差",
    "REV": "主营业务收入-在线销售",
    "REFPAY": "应付账款-客户退款",
}
# (dtype, dir) -> (借方科目key, 贷方科目key, 口径说明)
ENTRY_MAP = {
    ("FEE", "渠道少付"): ("OREC", "FEE", "渠道多扣手续费，差额挂应收渠道并冲减多计费用"),
    ("FEE", "渠道多付"): ("FEE", "OPAY", "渠道少扣手续费，补提费用并挂应付渠道"),
    ("REFUND_NOSYNC", "渠道少付"): ("REFPAY", "BANK", "渠道已扣款内部未确认退款，确认退款负债并冲减渠道清算"),
    ("REFUND_NOSYNC", "渠道多付"): ("OPAY", "BANK", "渠道未扣款形成多付结算款，挂应付渠道待下期扣回"),
    ("CROSS_PERIOD", "渠道少付"): ("REC", "BANK", "本期交易下期结算，清算款重分类为应收渠道"),
    ("CROSS_PERIOD", "渠道多付"): ("BANK", "REC", "上期交易本期到账，确认收款并结转应收渠道"),
    ("PAY_CANCEL", "渠道少付"): ("OREC", "REV", "渠道已扣取消订单款，挂应收渠道并冲减收入"),
    ("PAY_CANCEL", "渠道多付"): ("REV", "REFPAY", "渠道未退取消订单款，冲减收入并确认退款负债"),
    ("PART_REFUND", "渠道少付"): ("REFPAY", "BANK", "渠道多扣部分退款，确认退款负债并冲减渠道清算"),
    ("PART_REFUND", "渠道多付"): ("OPAY", "BANK", "渠道少扣部分退款，挂应付渠道待下期扣回"),
    ("BILL_MISSING", "渠道少付"): ("OREC", "BANK", "账单缺失暂估渠道少付，挂应收渠道待账单核实"),
    ("BILL_MISSING", "渠道多付"): ("BANK", "OPAY", "账单缺失暂估渠道多付，确认收款并挂应付渠道"),
    ("DUP_ENTRY", "内部多记"): ("REV", "BANK", "内部重复入账冲回：冲减多记收入并冲减渠道清算"),
    ("DUP_ENTRY", "内部少记"): ("BANK", "REV", "内部漏记补记：确认收款并补记收入"),
    ("TAIL_DIFF", "渠道少付"): ("OREC", "TAIL", "尾差渠道少付，挂应收渠道并计财务费用尾差"),
    ("TAIL_DIFF", "渠道多付"): ("TAIL", "OPAY", "尾差渠道多付，计财务费用尾差并挂应付渠道"),
    ("NET_DIFF", "渠道少付"): ("OREC", "BANK", "净额差异渠道少付，挂应收渠道待分解核实"),
    ("NET_DIFF", "渠道多付"): ("BANK", "OPAY", "净额差异渠道多付，确认收款并挂应付渠道待查"),
}
ENTRY_ROWS = [(dt, dr) for (dt, dr) in ENTRY_MAP]


def entry_of(r):
    return ENTRY_MAP[(r["dtype"], r["dir"])]


def rec_path(r):
    return path_of(r["dtype"], r["evidence"], r["status"])


def rec_mat(r):
    return materiality(r["amt"])


# 为每条记录补齐派生字段（供聚合与交付物使用）
for r in DIFFS:
    r["path"] = rec_path(r)
    r["mat"] = rec_mat(r)
    r["sgn"] = signed_amt(r)
    r["dr_acct"], r["cr_acct"], r["entry_note"] = entry_of(r)

N_ADJ = len(DIFFS)
PATH_CNT = Counter(r["path"] for r in DIFFS)
MAT_CNT = Counter(r["mat"] for r in DIFFS)
TYPE_CNT = Counter(r["dtype"] for r in DIFFS)
assert N_ADJ == 104

# 金额合计
TOT_AMT = q2(sum(r["amt"] for r in DIFFS))
TOT_SGN = q2(sum(r["sgn"] for r in DIFFS if r["path"] != "升级"))
TOT_SIGNED_ALL = q2(sum(r["sgn"] for r in DIFFS))
# 各路径金额
PATH_AMT = {p: q2(sum(r["amt"] for r in DIFFS if r["path"] == p)) for p in PATH_CNT}
# 可调账/暂估/冲回 的调整金额合计（=借=贷，借贷平衡）
ACTION_AMT = q2(sum(r["amt"] for r in DIFFS if r["path"] in ("可调账", "暂估", "冲回")))
ESC_AMT = q2(sum(r["amt"] for r in DIFFS if r["path"] == "升级"))
# 资金头寸影响
FUNDS_YES = sum(1 for r in DIFFS if r["funds"] == "是")
FUNDS_NO = sum(1 for r in DIFFS if r["funds"] == "否")
# 最大单笔
MAX_AMT_REC = max(DIFFS, key=lambda r: r["amt"])
MIN_AMT_REC = min(DIFFS, key=lambda r: r["amt"])

# 渠道汇总：记录数/差异金额/净额贡献(=差异净额)/账面应收净额/正确口径净额/差错影响
CH_AGG = {}
for code, cname, rate in CHANNELS:
    recs = [r for r in DIFFS if r["ch"] == code]
    dup_signed = q2(sum(r["sgn"] for r in recs if r["dtype"] == "DUP_ENTRY"))
    # 内部账面应收净额 = 正确口径 - Σ_DUP signed（多记signed为负→账面=正确+多记额）
    book_net = q2(CH_SUM[code]["correct_net"] - dup_signed)
    gap = q2(CH_SUM[code]["channel_net"] - book_net) if "channel_net" in CH_SUM[code] else None
    CH_AGG[code] = dict(
        recs=recs, n=len(recs),
        amt=q2(sum(r["amt"] for r in recs)),
        signed=q2(sum(r["sgn"] for r in recs if r["path"] != "升级")),
        pay=CH_SUM[code]["pay"], fee=CH_SUM[code]["fee"], ref=CH_SUM[code]["ref_done"],
        correct_net=CH_SUM[code]["correct_net"], dup_signed=dup_signed, book_net=book_net,
    )
# 渠道结算净额 = 账面应收净额 + 差异净额(target)；差异净额=Σsigned(非升级)
for code in CH_CODES:
    CH_AGG[code]["gap"] = CH_AGG[code]["signed"]          # = target（已断言）
    CH_AGG[code]["channel_net"] = q2(CH_AGG[code]["book_net"] + CH_AGG[code]["gap"])
    CH_AGG[code]["gap_rate"] = pct6_ratio(CH_AGG[code]["gap"], CH_AGG[code]["pay"])

# 账单口径派生列：渠道手续费实际 / 渠道退款扣款实际
for code in CH_CODES:
    recs = [r for r in DIFFS if r["ch"] == code]
    fee_signed = q2(sum(r["sgn"] for r in recs if r["dtype"] == "FEE"))
    ref_signed = q2(sum(r["sgn"] for r in recs if r["dtype"] in ("REFUND_NOSYNC", "PART_REFUND")))
    CH_AGG[code]["fee_actual"] = q2(CH_SUM[code]["fee"] - fee_signed)
    CH_AGG[code]["ref_actual"] = q2(CH_SUM[code]["ref_done"] - ref_signed)
    CH_AGG[code]["fee_diff"] = q2(CH_AGG[code]["fee_actual"] - CH_SUM[code]["fee"])
    CH_AGG[code]["ref_diff"] = q2(CH_AGG[code]["ref_actual"] - CH_SUM[code]["ref_done"])
    # 其他类差异 = 差异净额 - (-fee_diff) - (-ref_diff)?? 按 signed 口径直接合计
    other_signed = q2(CH_AGG[code]["signed"]
                      - sum(r["sgn"] for r in recs if r["path"] != "升级" and r["dtype"] == "FEE")
                      - sum(r["sgn"] for r in recs if r["path"] != "升级"
                            and r["dtype"] in ("REFUND_NOSYNC", "PART_REFUND")))
    CH_AGG[code]["other_signed"] = other_signed

# 科目对汇总（批量凭证）：(dr_key, cr_key) -> 笔数/金额/路径分布/通道
PAIR_AGG = {}
for r in DIFFS:
    if r["path"] == "升级":
        continue
    key = (r["dr_acct"], r["cr_acct"])
    PAIR_AGG.setdefault(key, []).append(r)

# 按类型汇总
TYPE_AGG = {t: [r for r in DIFFS if r["dtype"] == t] for t in DT_CODES}

print("paths:", dict(PATH_CNT), "| mat:", dict(MAT_CNT))
print("TOT_AMT:", TOT_AMT, "| TOT_SGN(confirmed):", TOT_SGN, "| ACTION_AMT:", ACTION_AMT,
      "| ESC_AMT:", ESC_AMT)
print("channel gaps:", {c: (CH_AGG[c]["gap"], CH_AGG[c]["gap_rate"]) for c in CH_CODES})
print("pairs:", len(PAIR_AGG), "| funds yes/no:", FUNDS_YES, FUNDS_NO)

# ============================================================
# 五、附件01 支付调账任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}", "支付通道", "支付宝/微信支付/银联/京东支付/抖音支付 5类"],
    ["结算口径", "渠道月结账单 vs 内部订单/退款/流水账面，权责发生制月结", "差异类型", "手续费差异/退款未同步/跨期结算/支付成功订单取消/部分退款/账单缺失/内部重复入账/金额尾差/结算净额差异 共9类"],
    ["差异规模", f"{N_ADJ}条差异明细（附件03）", "调账路径", "可调账/暂估/冲回/不可调账升级 四类"],
    ["分类维度", "会计科目、借贷方向、调整金额、证据充分性、金额重要性、是否影响资金头寸", "金额精度", "Decimal+ROUND_HALF_UP保留2位（元）"],
    ["重要性阈值", "单笔差异≥50000.00元判重大；≥5000.00元判重要；<5000.00元判一般（恰压线闭区间）", "尾差口径", "单笔≤100.00元金额尾差按财务费用-结算尾差处理"],
    ["复核节点", f"渠道账单归集{date(2026,11,1).isoformat()}→对账核验{SETTLE_CUTOFF.isoformat()}→调账建议{REPORT_DATE.isoformat()}", "责任部门", "财务共享中心结算组牵头，渠道运营与资金管理复核"],
    ["口径边界", "常规月结口径：不含大促合并支付/分期/平台补贴/跨店满减等复杂支付机制专项", "勾稽要求", "差异净额=渠道结算净额-内部账面应收净额，逐通道闭合差异=0"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 78, 14, 60],
            title=f"{ENTITY} · 附件01 支付调账任务总账（2026-10常规月结）",
            notes=["口径：本附件只提供核算范围与任务安排；差异分类计价规则见附件05，账单汇总见附件02，差异明细见附件03，内部流水见附件04。"])
ws2 = wb.create_sheet("通道清单")
ch_rows = []
for code, cname, rate in CHANNELS:
    ch_rows.append([code, cname, f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
                    f"{rate * 100:.2f}%", CH_SUM[code]["n_orders"], CH_SUM[code]["n_refunds"],
                    "纳入本期调账核算"])
write_table(ws2, 1, ["通道编码", "通道名称", "结算周期", "合同手续费率", "支付订单笔数", "退款笔数", "核算状态"],
            ch_rows, fmts={4: PCT2_FMT, 5: INT_FMT, 6: INT_FMT},
            widths=[10, 12, 24, 14, 12, 10, 16],
            title=f"{ENTITY} · 附件01 支付通道清单与合同费率",
            notes=["口径：合同手续费率为内部账面计提口径；渠道实际扣费以渠道账单为准，差异见附件02/03。"])
wb.save(os.path.join(ATT, "附件01_支付调账任务总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 渠道结算账单汇总
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道账单汇总"
bill_rows = []
for code, cname, rate in CHANNELS:
    a = CH_AGG[code]
    bill_rows.append([code, cname, a["pay"], a["fee_actual"], a["ref_actual"],
                      a["channel_net"], a["book_net"], a["gap"], a["gap_rate"], "已到账"])
write_table(ws, 1,
            ["通道编码", "通道名称", "交易总额元", "渠道手续费元", "渠道退款扣款元",
             "渠道结算净额元", "内部账面应收净额元", "差异净额元", "差异净额率", "账单状态"],
            bill_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
                  8: NUM2_FMT, 9: PCT6_FMT},
            widths=[10, 12, 15, 15, 15, 15, 17, 13, 11, 10], bold_last=True,
            title=f"{ENTITY} · 附件02 渠道结算账单汇总（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：差异净额=渠道结算净额-内部账面应收净额；内部账面应收净额含内部账务差错（重复入账/漏记）影响，正确口径净额见差异类型分布表。差异净额由附件03差异明细逐类型分解，逐通道勾稽闭合。"])
ws2 = wb.create_sheet("差异类型分布")
dt_rows = []
for code, cname, rate in CHANNELS:
    recs = [r for r in DIFFS if r["ch"] == code]
    for dtype in DT_CODES:
        sub = [r for r in recs if r["dtype"] == dtype]
        if not sub:
            continue
        dt_rows.append([code, cname, DT_BY_CODE[dtype][1], len(sub),
                        q2(sum(r["amt"] for r in sub)),
                        q2(sum(r["sgn"] for r in sub if r["path"] != "升级"))])
write_table(ws2, 1, ["通道编码", "通道名称", "差异类型", "差异笔数", "差异金额合计元", "净额贡献合计元"],
            dt_rows, fmts={4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT},
            widths=[10, 12, 14, 10, 15, 15],
            title=f"{ENTITY} · 附件02 差异类型分布（通道×类型，事实分解）",
            notes=["口径：净额贡献合计=Σ有符号差异（渠道多付/内部少记为正，渠道少付/内部多记为负，升级清单不计入已确认差异净额）；各通道净额贡献合计=渠道账单汇总表差异净额。"])
wb.save(os.path.join(ATT, "附件02_渠道结算账单汇总.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 支付差异明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "差异明细台账"
rows = []
for r in DIFFS:
    rows.append([r["rid"], r["ch"], r["ch_name"], DT_BY_CODE[r["dtype"]][1], r["dir"],
                 r["ch_amt"], r["int_amt"], r["amt"], r["occ_date"], r["find_date"],
                 r["ref_no"], r["evidence"], r["status"], r["funds"], r["note"]])
write_table(ws, 1,
            ["差异编号", "通道编码", "通道名称", "差异类型", "差异方向", "渠道口径金额元",
             "内部口径金额元", "差异金额元", "差异发生日期", "发现日期", "关联单号",
             "证据充分性", "金额确认状态", "影响资金头寸", "差异说明"],
            rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: DATE_FMT, 10: DATE_FMT},
            widths=[14, 10, 12, 14, 10, 14, 14, 13, 12, 12, 22, 10, 10, 11, 52],
            title=f"{ENTITY} · 附件03 支付差异明细台账（{N_ADJ}条，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：渠道口径金额=该差异事项在渠道账单/结算口径下本期已确认金额（未到账/未扣款/未同步为0.00）；内部口径金额=内部账面本期已确认金额（未处理/未入账为0.00）；差异金额=|渠道口径-内部口径|，即本期需调账的差异额。本表只提供差异事实，不含调账分类结果。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["差异编号", "对账差异唯一编号，按通道+发生日期排序编制"],
    ["差异类型", "九类之一：手续费差异/退款未同步/跨期结算/支付成功订单取消/部分退款/账单缺失/内部重复入账/金额尾差/结算净额差异"],
    ["差异方向", "渠道少付=渠道结算净额低于内部账面应收；渠道多付=渠道结算净额高于内部账面应收；内部多记/内部少记=内部账务差错方向"],
    ["渠道口径金额", "渠道账单/结算口径下本期已确认金额，未到账未扣款未同步记0.00"],
    ["内部口径金额", "内部账面本期已确认金额，未处理未入账记0.00"],
    ["差异金额", "|渠道口径金额-内部口径金额|，Decimal+ROUND_HALF_UP保留2位"],
    ["证据充分性", "证据充分=渠道账单+内部流水+回单三方齐备；证据部分=缺一项佐证；证据不足=仅有单方记录"],
    ["金额确认状态", "已确认=金额可复算确定；待确认=需渠道/内部补充确认；无法确认=证据不足无法确定"],
    ["影响资金头寸", "是=涉及渠道结算款收付或应收应付渠道余额变动；否=内部账务差错或不重大尾差"],
    ["关联单号", "关联的退款流水号/订单号/差异单编号，可回查原始凭证"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 差异明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_支付差异明细台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 内部订单与退款流水台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "支付订单流水"
o_rows = []
for o in ORDERS:
    o_rows.append([o["pay_id"], o["ch"], o["ch_name"], o["order_id"], o["amount"],
                   o["fee"], o["dt"], o["batch"], o["status"]])
write_table(ws, 1,
            ["支付流水号", "通道编码", "通道名称", "订单号", "交易金额元", "合同手续费元",
             "交易时间", "结算批次", "订单状态"],
            o_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: DATE_FMT},
            widths=[18, 10, 12, 16, 13, 13, 12, 24, 10],
            title=f"{ENTITY} · 附件04 支付订单流水（{N_ORDERS}笔，{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：支付订单流水为账面确认的支付成功订单；合同手续费=交易金额×合同费率ROUND_HALF_UP。支付成功后取消订单的收入已冲回，不在本表，相关渠道结算差异见附件03。"])
ws2 = wb.create_sheet("退款流水")
r_rows = []
for rf in REFUNDS:
    r_rows.append([rf["ref_id"], rf["ch"], rf["ch_name"], rf["order_id"], rf["order_amount"],
                   rf["amount"], rf["dt"], rf["status"], rf["reason"]])
write_table(ws2, 1,
            ["退款流水号", "通道编码", "通道名称", "原订单号", "原订单金额元", "退款金额元",
             "退款时间", "退款状态", "退款原因"],
            r_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: DATE_FMT},
            widths=[18, 10, 12, 16, 14, 12, 12, 10, 14],
            title=f"{ENTITY} · 附件04 退款流水（{N_REFUNDS}笔）",
            notes=["口径：退款状态=已完成计入内部已确认退款；退款中为已申请未完成，不计入内部应收净额扣减。渠道实际扣款以渠道账单为准。"])
ws3 = wb.create_sheet("口径说明")
n_rows = [
    ["支付订单流水", f"{N_ORDERS}笔支付成功订单，交易时间全部落在{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}"],
    ["退款流水", f"{N_REFUNDS}笔退款，已完成/退款中两种状态"],
    ["内部应收净额", "=支付订单交易金额合计-合同手续费合计-已完成退款金额合计（正确口径，不含账务差错）"],
    ["内部账面应收净额", "=内部应收净额+内部账务差错净影响（重复入账调增/漏记调减），见附件02渠道账单汇总"],
    ["合同手续费", "按通道合同费率对每笔订单交易金额分别计提，ROUND_HALF_UP保留2位"],
    ["勾稽关系", "附件02渠道账单汇总之交易总额=本表支付订单金额合计；差异净额由附件03逐类型分解"],
]
write_table(ws3, 1, ["项目", "口径说明"], n_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件04 内部流水台账口径说明")
wb.save(os.path.join(ATT, "附件04_内部订单与退款流水台账.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 调账分类与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "差异类型定义"
dt_def_rows = []
for code, name, define, dirs in D_TYPES:
    dt_def_rows.append([name, code, define, "、".join(dirs)])
write_table(ws, 1, ["差异类型", "类型编码", "类型定义", "允许差异方向"], dt_def_rows,
            widths=[14, 14, 70, 24],
            title=f"{ENTITY} · 附件05 九类支付差异定义与方向口径",
            notes=["口径：差异方向四类——渠道少付/渠道多付为渠道结算净额相对内部账面应收净额的方向；内部多记/内部少记为内部账务差错方向。"])
ws2 = wb.create_sheet("分录口径对照")
em_rows = []
for (dt, dr), (da, ca, note) in ENTRY_MAP.items():
    em_rows.append([DT_BY_CODE[dt][1], dr, ACCT[da], ACCT[ca], note])
write_table(ws2, 1, ["差异类型", "差异方向", "借方科目", "贷方科目", "分录口径说明"],
            em_rows, widths=[14, 10, 22, 22, 70],
            title=f"{ENTITY} · 附件05 调账分录口径对照表（18组合）",
            notes=["口径：每条可调账/暂估/冲回差异按此表生成一笔借贷对等调整分录，调整金额=差异金额（暂估按估计金额）；不可调账升级清单不生成分录。"])
ws3 = wb.create_sheet("判定规则")
rule_rows = [
    ["处理路径判定", "证据不足→不可调账升级；金额无法确认→不可调账升级；内部重复入账→冲回；金额待确认→暂估；其余→可调账",
     "优先级：证据/金额状态判定先于类型判定；同一记录只归入一条路径"],
    ["金额重要性", "单笔差异金额≥50000.00元判重大；≥5000.00元且<50000.00元判重要；<5000.00元判一般；恰=阈值按高档（闭区间）",
     "重要性按差异金额绝对值判定，与借贷方向、处理路径无关"],
    ["资金头寸影响", "涉及渠道结算款收付、应收/应付渠道余额或银行存款-渠道清算变动的判是；内部账务差错（重复入账/漏记）与不重大尾差判否",
     "影响资金头寸=是的差异优先排期处理，纳入资金头寸滚动预测"],
    ["暂估口径", "金额待确认但证据部分/充分的差异，按差异金额暂估挂账，待渠道补发账单或内部确认后转正式调账",
     "暂估分录与正式分录同科目口径，摘要标注暂估"],
    ["冲回口径", "内部重复入账生成红字/冲销分录，借贷方向与原入账相反，金额=差异金额",
     "冲回不影响渠道结算，属内部账务更正"],
    ["升级口径", "证据不足或金额无法确认的差异不生成调账分录，列入不可调账升级清单，注明升级对象与补证要求",
     "升级清单差异不计入已确认差异净额，待取得证据后补登差异台账"],
    ["借贷平衡", "全部建议分录借方合计=贷方合计，差异=0.00元；逐笔、分路径、分科目对三个层级均须平衡",
     "借贷不平衡说明分录口径映射错误，须回查附件05对照表"],
    ["差异净额勾稽", "逐通道 Σ有符号差异（非升级）=渠道结算净额-内部账面应收净额，差异=0.00元",
     "有符号口径：渠道多付/内部少记为正，渠道少付/内部多记为负"],
    ["批量汇总凭证", "同一借贷科目对的多笔差异可合并为一张批量汇总凭证，摘要注明包含差异编号范围",
     "汇总凭证金额=该科目对全部建议分录金额合计"],
    ["边界判例", "差异金额恰=5000.00/50000.00元按闭区间判重要/重大；尾差恰=100.00元仍属尾差；期间首末日差异纳入本期",
     "恰压线一律按高档/包含处理，不得按从严或从宽另行解释"],
]
write_table(ws3, 1, ["判定主题", "判定口径", "执行要求"], rule_rows,
            widths=[14, 80, 60],
            title=f"{ENTITY} · 附件05 调账判定规则与勾稽要求",
            notes=["口径：本规范为调账建议的唯一判定依据；差异类型定义见'差异类型定义'表，分录科目见'分录口径对照'表。"])
wb.save(os.path.join(ATT, "附件05_调账分类与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：支付调账建议表.xlsx（9表，真实公式+OOXML缓存）
# ============================================================
DEL_FILE = os.path.join(DEL, "支付调账建议表.xlsx")
wb = openpyxl.Workbook()

# ---- 1) 任务概览 ----
ws = wb.active
ws.title = "任务概览"
ov_rows = [
    ["项目", "内容", "备注"],
    ["核算主体", ENTITY, LEGAL_ENTITY],
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}",
     "常规月结口径，不含大促复杂支付机制专项"],
    ["支付通道", "支付宝/微信支付/银联/京东支付/抖音支付", "5类通道全覆盖"],
    ["差异类型", "手续费差异/退款未同步/跨期结算/支付成功订单取消/部分退款/账单缺失/内部重复入账/金额尾差/结算净额差异", "九类全覆盖"],
    ["差异明细", f"{N_ADJ}条", "见'差异明细'表"],
    ["处理路径", f"可调账{PATH_CNT.get('可调账',0)} / 暂估{PATH_CNT.get('暂估',0)} / 冲回{PATH_CNT.get('冲回',0)} / 升级{PATH_CNT.get('升级',0)}", "见'勾稽校验'表"],
    ["调账建议分录", f"{sum(1 for r in DIFFS if r['path'] != '升级')}笔", "借贷对等，见'调账建议分录'表"],
    ["批量汇总凭证", f"{len(PAIR_AGG)}张", "同科目对合并，见'批量汇总凭证'表"],
    ["不可调账升级", f"{PATH_CNT.get('升级',0)}条", "见'不可调账升级清单'表"],
    ["重要性分布", f"重大{MAT_CNT.get('重大',0)} / 重要{MAT_CNT.get('重要',0)} / 一般{MAT_CNT.get('一般',0)}", "单笔差异金额口径"],
    ["资金头寸", f"影响{FUNDS_YES}条 / 不影响{FUNDS_NO}条", "涉及渠道结算款收付判影响"],
    ["差异金额合计(元)", ("=SUM('差异明细'!$I$4:$I$107)", TOT_AMT), "=ABS(渠道口径-内部口径)合计"],
    ["调账调整金额合计(元)", ("=SUM('差异明细'!$U$4:$U$107)", ACTION_AMT), "升级清单不计入"],
    ["分录借贷差额(元)", ("=SUM('调账建议分录'!$I$4:$I$96)-SUM('调账建议分录'!$J$4:$J$96)", Decimal("0.00")), "应为0"],
    ["差异净额合计(元)", ("=SUM('渠道汇总'!$J$4:$J$8)", TOT_SGN), "=Σ渠道结算净额-内部账面应收净额"],
    ["出具日期", REPORT_DATE.isoformat(), "月结对账完成日" + SETTLE_CUTOFF.isoformat()],
]
write_table(ws, 1, ["项目", "内容", "备注"], ov_rows, widths=[20, 80, 40],
            title=f"{ENTITY} · 支付调账建议表（2026-10常规月结）",
            notes=["口径：本表为常规月结口径调账建议，不含大促合并支付/分期/平台补贴等复杂支付机制专项；判定依据见附件05与'判定规范'表。"])

# ---- 2) 差异明细（事实+派生公式列）----
ws = wb.create_sheet("差异明细")
det_headers = ["差异编号", "通道编码", "通道名称", "差异类型编码", "差异类型名称", "差异方向",
               "渠道口径金额", "内部口径金额", "差异金额", "净额贡献",
               "发生日期", "发现日期", "关联单号", "证据充分性", "金额确认状态",
               "处理路径", "金额重要性", "影响资金头寸", "借方科目(分录口径)",
               "贷方科目(分录口径)", "调整金额", "差异说明"]
det_fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 11: DATE_FMT, 12: DATE_FMT, 21: NUM2_FMT}
det_rows = []
row_of = {}
for i, r in enumerate(DIFFS):
    rr = 4 + i
    row_of[r["rid"]] = rr
    p = r["path"]
    det_rows.append([
        r["rid"], r["ch"], r["ch_name"], r["dtype"], DT_BY_CODE[r["dtype"]][1], r["dir"],
        r["ch_amt"], r["int_amt"],
        (f"=ABS(G{rr}-H{rr})", r["amt"]),
        (f"=IF(P{rr}=\"升级\",0,IF(OR(F{rr}=\"渠道多付\",F{rr}=\"内部少记\"),I{rr},-I{rr}))",
         Decimal("0") if p == "升级" else r["sgn"]),
        r["occ_date"], r["find_date"], r["ref_no"], r["evidence"], r["status"],
        (f"=IF(OR(N{rr}=\"证据不足\",O{rr}=\"无法确认\"),\"升级\","
         f"IF(D{rr}=\"DUP_ENTRY\",\"冲回\",IF(O{rr}=\"待确认\",\"暂估\",\"可调账\")))", p),
        (f"=IF(I{rr}>=50000,\"重大\",IF(I{rr}>=5000,\"重要\",\"一般\"))", r["mat"]),
        r["funds"],
        (f"=IF(P{rr}=\"升级\",\"\",INDEX('分录口径对照'!$C$4:$C$21,"
         f"MATCH(D{rr}&\"|\"&F{rr},'分录口径对照'!$A$4:$A$21,0)))",
         "" if p == "升级" else ACCT[r["dr_acct"]]),
        (f"=IF(P{rr}=\"升级\",\"\",INDEX('分录口径对照'!$D$4:$D$21,"
         f"MATCH(D{rr}&\"|\"&F{rr},'分录口径对照'!$A$4:$A$21,0)))",
         "" if p == "升级" else ACCT[r["cr_acct"]]),
        (f"=IF(P{rr}=\"升级\",0,I{rr})", Decimal("0") if p == "升级" else r["amt"]),
        r["note"],
    ])
write_table(ws, 1, det_headers, det_rows, fmts=det_fmts,
            widths=[14, 9, 10, 12, 12, 9, 12, 12, 11, 11, 11, 11, 20, 10, 10, 9, 9, 9, 20, 20, 11, 56],
            title=f"{ENTITY} · 差异明细（{N_ADJ}条，含处理路径/重要性/分录口径公式列）",
            notes=["口径：差异金额=ABS(渠道口径-内部口径)；净额贡献=渠道多付/内部少记为正、渠道少付/内部多记为负、升级清单为0；处理路径/重要性/借贷科目/调整金额由公式实时计算，与附件05判定规范一致。"])

# ---- 3) 调账建议分录 ----
ws = wb.create_sheet("调账建议分录")
act = [r for r in DIFFS if r["path"] != "升级"]
ent_headers = ["分录编号", "差异编号", "通道编码", "类型名称", "差异方向", "处理路径",
               "借方科目", "贷方科目", "借方金额", "贷方金额", "金额重要性", "调整说明"]
ent_fmts = {9: NUM2_FMT, 10: NUM2_FMT}
ent_rows = []
for i, r in enumerate(act):
    rr = 4 + i
    mr = row_of[r["rid"]]
    ent_rows.append([
        f"JV{PERIOD_START:%Y%m}{i + 1:04d}", r["rid"], r["ch"], DT_BY_CODE[r["dtype"]][1],
        r["dir"],
        (f"='差异明细'!P{mr}", r["path"]),
        (f"='差异明细'!S{mr}", ACCT[r["dr_acct"]]),
        (f"='差异明细'!T{mr}", ACCT[r["cr_acct"]]),
        (f"='差异明细'!U{mr}", r["amt"]),
        (f"='差异明细'!U{mr}", r["amt"]),
        (f"='差异明细'!Q{mr}", r["mat"]),
        ("暂估分录，待渠道补发账单或内部确认后转正式调账" if r["path"] == "暂估"
         else ("冲回分录，红字冲销原入账" if r["path"] == "冲回" else r["note"])),
    ])
write_table(ws, 1, ent_headers, ent_rows, fmts=ent_fmts,
            widths=[16, 14, 9, 12, 9, 9, 22, 22, 12, 12, 9, 60],
            title=f"{ENTITY} · 调账建议分录（{len(act)}笔，借贷对等）",
            notes=["口径：每笔分录借方金额=贷方金额=差异金额；暂估/冲回在调整说明标注；升级清单不生成分录。分录金额均引用'差异明细'表，保证勾稽一致。"])

# ---- 4) 批量汇总凭证 ----
ws = wb.create_sheet("批量汇总凭证")
pz_headers = ["凭证号", "借方科目", "贷方科目", "分录笔数", "金额合计",
              "涉及通道", "涉及差异编号", "摘要"]
pz_rows = []
for i, ((dr, cr), recs) in enumerate(sorted(PAIR_AGG.items()), 1):
    rr = 4 + i - 1
    amt_sum = q2(sum(r["amt"] for r in recs))
    chs = "、".join(sorted({r["ch_name"] for r in recs}))
    rids = "、".join(r["rid"] for r in recs)
    pz_rows.append([
        f"HZ{PERIOD_START:%Y%m}{i:04d}", ACCT[dr], ACCT[cr],
        (f"=COUNTIFS('调账建议分录'!$G$4:$G${3 + len(act)},$B{rr},"
         f"'调账建议分录'!$H$4:$H${3 + len(act)},$C{rr})", len(recs)),
        (f"=SUMIFS('调账建议分录'!$I$4:$I${3 + len(act)},'调账建议分录'!$G$4:$G${3 + len(act)},$B{rr},"
         f"'调账建议分录'!$H$4:$H${3 + len(act)},$C{rr})", amt_sum),
        chs, rids,
        f"借:{ACCT[dr]}/贷:{ACCT[cr]}，合并{len(recs)}笔差异调整，合计{amt_sum}元",
    ])
_, pz_first, pz_last = write_table(ws, 1, pz_headers, pz_rows,
                                 fmts={4: INT_FMT, 5: NUM2_FMT},
                                 widths=[16, 22, 22, 10, 14, 30, 80, 60],
                                 title=f"{ENTITY} · 批量汇总凭证建议（{len(PAIR_AGG)}张）",
                                 notes=["口径：同一借贷科目对的多笔差异合并为一张批量汇总凭证；金额=该科目对全部建议分录金额合计；涉及差异编号可回查'调账建议分录'表。"])
pz_total_row = pz_last + 1
put(ws, pz_total_row, 1, "合计", bold=True)
put(ws, pz_total_row, 4, f"=SUM(D{pz_first}:D{pz_last})", fmt=INT_FMT, bold=True)
put(ws, pz_total_row, 5, f"=SUM(E{pz_first}:E{pz_last})", fmt=NUM2_FMT, bold=True)
FORMULA_CACHE[(ws.title, f"D{pz_total_row}")] = len(act)
FORMULA_CACHE[(ws.title, f"E{pz_total_row}")] = fnum(ACTION_AMT)

# ---- 5) 渠道汇总 ----
ws = wb.create_sheet("渠道汇总")
ch_headers = ["通道编码", "通道名称", "支付订单笔数", "退款笔数", "交易总额", "合同手续费",
              "已完成退款", "正确口径净额", "账面应收净额", "差异净额", "渠道结算净额",
              "差异净额率", "差异明细笔数", "可调账笔数", "暂估笔数", "冲回笔数",
              "升级笔数", "影响资金头寸笔数"]
ch_fmts = {5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
           11: NUM2_FMT, 12: PCT6_FMT, 3: INT_FMT, 4: INT_FMT, 13: INT_FMT, 14: INT_FMT,
           15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT}
ch_rows = []
for code, cname, rate in CHANNELS:
    a = CH_AGG[code]
    pc = Counter(r["path"] for r in a["recs"])
    rr = 4 + len(ch_rows)
    ch_rows.append([
        code, cname, a["recs"] and CH_SUM[code]["n_orders"], CH_SUM[code]["n_refunds"],
        CH_SUM[code]["pay"], CH_SUM[code]["fee"], CH_SUM[code]["ref_done"],
        CH_SUM[code]["correct_net"],
        (f"=H{rr}-SUMIFS('差异明细'!$J$4:$J$107,'差异明细'!$B$4:$B$107,$A{rr},"
         f"'差异明细'!$D$4:$D$107,\"DUP_ENTRY\")", a["book_net"]),
        (f"=SUMIFS('差异明细'!$J$4:$J$107,'差异明细'!$B$4:$B$107,$A{rr})", a["gap"]),
        (f"=I{rr}+J{rr}", a["channel_net"]),
        (f"=J{rr}/E{rr}", a["gap_rate"]),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr})", a["n"]),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr},'差异明细'!$P$4:$P$107,\"可调账\")",
         pc.get("可调账", 0)),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr},'差异明细'!$P$4:$P$107,\"暂估\")",
         pc.get("暂估", 0)),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr},'差异明细'!$P$4:$P$107,\"冲回\")",
         pc.get("冲回", 0)),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr},'差异明细'!$P$4:$P$107,\"升级\")",
         pc.get("升级", 0)),
        (f"=COUNTIFS('差异明细'!$B$4:$B$107,$A{rr},'差异明细'!$R$4:$R$107,\"是\")",
         sum(1 for r in a["recs"] if r["funds"] == "是")),
    ])
# 合计行
tot_pay = q2(sum(CH_SUM[c]["pay"] for c in CH_CODES))
tot_gap = q2(sum(CH_AGG[c]["gap"] for c in CH_CODES))
tot_book = q2(sum(CH_AGG[c]["book_net"] for c in CH_CODES))
tot_ch_net = q2(sum(CH_AGG[c]["channel_net"] for c in CH_CODES))
ch_rows.append([
    "合计", "", N_ORDERS, N_REFUNDS, tot_pay,
    q2(sum(CH_SUM[c]["fee"] for c in CH_CODES)),
    q2(sum(CH_SUM[c]["ref_done"] for c in CH_CODES)),
    q2(sum(CH_SUM[c]["correct_net"] for c in CH_CODES)),
    ("=SUM(I4:I8)", tot_book),
    ("=SUM(J4:J8)", tot_gap),
    ("=SUM(K4:K8)", tot_ch_net),
    ("=J9/E9", pct6_ratio(tot_gap, tot_pay)),
    ("=SUM(M4:M8)", N_ADJ),
    ("=SUM(N4:N8)", PATH_CNT.get("可调账", 0)),
    ("=SUM(O4:O8)", PATH_CNT.get("暂估", 0)),
    ("=SUM(P4:P8)", PATH_CNT.get("冲回", 0)),
    ("=SUM(Q4:Q8)", PATH_CNT.get("升级", 0)),
    ("=SUM(R4:R8)", FUNDS_YES),
])
write_table(ws, 1, ch_headers, ch_rows, fmts=ch_fmts,
            widths=[10, 12, 11, 10, 14, 13, 13, 15, 16, 12, 15, 12, 12, 11, 10, 10, 10, 14],
            bold_last=True,
            title=f"{ENTITY} · 渠道汇总（差异净额=渠道结算净额-内部账面应收净额，逐通道闭合）",
            notes=["口径：账面应收净额=正确口径净额-内部重复入账/漏记净影响（公式自'差异明细'净额贡献列扣减）；差异净额=Σ净额贡献（升级清单不计入）；渠道结算净额=账面应收净额+差异净额=交易总额-渠道手续费-渠道退款扣款。"])

# ---- 6) 不可调账升级清单 ----
ws = wb.create_sheet("不可调账升级清单")
esc = [r for r in DIFFS if r["path"] == "升级"]
esc_headers = ["差异编号", "通道编码", "通道名称", "类型名称", "差异方向", "差异金额",
               "渠道口径金额", "内部口径金额", "证据充分性", "金额确认状态",
               "升级原因", "需补充证据", "责任部门", "预计完成日期", "差异说明"]
esc_rows = []
for r in esc:
    reason = ("证据不足，差异事实与金额无法核实" if r["evidence"] == "证据不足"
              else "金额无法确认，需渠道/内部补充确认")
    need = ("渠道月结明细账单+内部流水+银行回单三方佐证" if r["evidence"] == "证据不足"
            else "渠道结算明细或内部确认单，明确差异金额")
    dept = {"BILL_MISSING": "渠道运营", "NET_DIFF": "资金管理", "REFUND_NOSYNC": "渠道结算"}.get(
        r["dtype"], "财务共享中心")
    esc_rows.append([
        r["rid"], r["ch"], r["ch_name"], DT_BY_CODE[r["dtype"]][1], r["dir"], r["amt"],
        r["ch_amt"], r["int_amt"], r["evidence"], r["status"], reason, need, dept,
        (SETTLE_CUTOFF + timedelta(days=14)).isoformat(), r["note"],
    ])
write_table(ws, 1, esc_headers, esc_rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[14, 9, 10, 12, 9, 11, 12, 12, 10, 10, 30, 34, 14, 13, 56],
            title=f"{ENTITY} · 不可调账升级清单（{len(esc)}条）",
            notes=["口径：证据不足或金额无法确认的差异不生成调账分录，列入本清单；升级清单差异不计入已确认差异净额与调整金额合计，待补证后补登差异台账再行调账。"])

# ---- 7) 勾稽校验 ----
ws = wb.create_sheet("勾稽校验")
n_act = len(act)
checks = []
def add_check(item, formula, expected, cache):
    checks.append([item, (formula, cache), expected])
add_check("差异明细总条数", "=COUNTA('差异明细'!$A$4:$A$107)", N_ADJ, N_ADJ)
add_check("调账建议分录总笔数", f"=COUNTA('调账建议分录'!$A$4:$A${3 + n_act})", n_act, n_act)
add_check("分录借方合计-贷方合计", f"=SUM('调账建议分录'!$I$4:$I${3 + n_act})"
          f"-SUM('调账建议分录'!$J$4:$J${3 + n_act})", Decimal("0.00"), Decimal("0.00"))
add_check("明细调整金额合计-分录金额合计", "=SUM('差异明细'!$U$4:$U$107)"
          f"-SUM('调账建议分录'!$I$4:$I${3 + n_act})", ACTION_AMT, ACTION_AMT)
for code in CH_CODES:
    add_check(f"{code}差异净额闭合(渠道结算净额-内部账面应收净额)",
              f"=SUMIFS('差异明细'!$J$4:$J$107,'差异明细'!$B$4:$B$107,\"{code}\")",
              PLUGS[code]["target"], PLUGS[code]["target"])
add_check("渠道结算净额=账面应收净额+差异净额 勾稽",
          "=SUM('渠道汇总'!$K$4:$K$8)-SUM('渠道汇总'!$I$4:$I$8)-SUM('渠道汇总'!$J$4:$J$8)",
          Decimal("0.00"), Decimal("0.00"))
add_check("差异金额恰=5000.00元条数", "=COUNTIFS('差异明细'!$I$4:$I$107,5000)", 1, 1)
add_check("差异金额恰=50000.00元条数", "=COUNTIFS('差异明细'!$I$4:$I$107,50000)", 1, 1)
add_check("尾差恰=100.00元条数", "=COUNTIFS('差异明细'!$I$4:$I$107,100,'差异明细'!$D$4:$D$107,\"TAIL_DIFF\")",
          1, 1)
add_check("重要性-重大条数", "=COUNTIFS('差异明细'!$Q$4:$Q$107,\"重大\")",
          MAT_CNT.get("重大", 0), MAT_CNT.get("重大", 0))
add_check("重要性-重要条数", "=COUNTIFS('差异明细'!$Q$4:$Q$107,\"重要\")",
          MAT_CNT.get("重要", 0), MAT_CNT.get("重要", 0))
add_check("重要性-一般条数", "=COUNTIFS('差异明细'!$Q$4:$Q$107,\"一般\")",
          MAT_CNT.get("一般", 0), MAT_CNT.get("一般", 0))
for t in DT_CODES:
    add_check(f"差异类型-{DT_BY_CODE[t][1]}条数",
              f"=COUNTIFS('差异明细'!$D$4:$D$107,\"{t}\")",
              TYPE_CNT.get(t, 0), TYPE_CNT.get(t, 0))
for p in ("可调账", "暂估", "冲回", "升级"):
    add_check(f"处理路径-{p}条数",
              f"=COUNTIFS('差异明细'!$P$4:$P$107,\"{p}\")",
              PATH_CNT.get(p, 0), PATH_CNT.get(p, 0))
add_check("影响资金头寸=是条数", "=COUNTIFS('差异明细'!$R$4:$R$107,\"是\")",
          FUNDS_YES, FUNDS_YES)
chk_rows = []
for i, (item, formula, expected) in enumerate(checks):
    rr = 4 + i
    exp_v = expected
    diff_v = fnum(q2(D(str(fnum(formula[1]))) - D(str(fnum(exp_v)))))
    chk_rows.append([
        item, formula, exp_v,
        (f"=B{rr}-C{rr}", diff_v),
        (f"=IF(ABS(D{rr})<0.005,\"通过\",\"不通过\")", "通过"),
    ])
write_table(ws, 1, ["校验项", "实计算", "期望值", "差异", "结论"], chk_rows,
            fmts={2: NUM2_FMT, 3: NUM2_FMT, 4: NUM2_FMT},
            widths=[46, 60, 16, 12, 10],
            title=f"{ENTITY} · 勾稽校验（全部应为'通过'）",
            notes=["口径：实计算列为Excel公式实时计算结果，期望值为Python实算基准；差异<0.005判通过。任一'不通过'说明分录口径映射或差异净额勾稽存在错误，须回查'判定规范'与'分录口径对照'。"])

# ---- 8) 判定规范 ----
ws = wb.create_sheet("判定规范")
rule_rows = [
    ["处理路径判定", "证据不足→不可调账升级；金额无法确认→不可调账升级；内部重复入账→冲回；金额待确认→暂估；其余→可调账",
     "优先级：证据/金额状态判定先于类型判定；同一记录只归入一条路径"],
    ["金额重要性", "单笔差异金额≥50000.00元判重大；≥5000.00元且<50000.00元判重要；<5000.00元判一般；恰=阈值按高档（闭区间）",
     "重要性按差异金额绝对值判定，与借贷方向、处理路径无关"],
    ["资金头寸影响", "涉及渠道结算款收付、应收/应付渠道余额或银行存款-渠道清算变动的判是；内部账务差错（重复入账/漏记）与不重大尾差判否",
     "影响资金头寸=是的差异优先排期处理，纳入资金头寸滚动预测"],
    ["暂估口径", "金额待确认但证据部分/充分的差异，按差异金额暂估挂账，待渠道补发账单或内部确认后转正式调账",
     "暂估分录与正式分录同科目口径，摘要标注暂估"],
    ["冲回口径", "内部重复入账生成红字/冲销分录，借贷方向与原入账相反，金额=差异金额",
     "冲回不影响渠道结算，属内部账务更正"],
    ["升级口径", "证据不足或金额无法确认的差异不生成调账分录，列入不可调账升级清单，注明升级对象与补证要求",
     "升级清单差异不计入已确认差异净额，待取得证据后补登差异台账"],
    ["借贷平衡", "全部建议分录借方合计=贷方合计，差异=0.00元；逐笔、分路径、分科目对三个层级均须平衡",
     "借贷不平衡说明分录口径映射错误，须回查'分录口径对照'表"],
    ["差异净额勾稽", "逐通道 Σ有符号差异（非升级）=渠道结算净额-内部账面应收净额，差异=0.00元",
     "有符号口径：渠道多付/内部少记为正，渠道少付/内部多记为负"],
    ["批量汇总凭证", "同一借贷科目对的多笔差异可合并为一张批量汇总凭证，摘要注明包含差异编号范围",
     "汇总凭证金额=该科目对全部建议分录金额合计"],
    ["边界判例", "差异金额恰=5000.00/50000.00元按闭区间判重要/重大；尾差恰=100.00元仍属尾差；期间首末日差异纳入本期",
     "恰压线一律按高档/包含处理，不得按从严或从宽另行解释"],
]
write_table(ws, 1, ["判定主题", "判定口径", "执行要求"], rule_rows,
            widths=[14, 90, 60],
            title=f"{ENTITY} · 调账判定规范（与附件05一致）",
            notes=["口径：本规范为调账建议的唯一判定依据；差异类型定义见附件05'差异类型定义'，分录科目见'分录口径对照'表。"])

# ---- 9) 分录口径对照 ----
ws = wb.create_sheet("分录口径对照")
em_rows = []
for (dt, dr), (da, ca, note) in ENTRY_MAP.items():
    em_rows.append([f"{dt}|{dr}", DT_BY_CODE[dt][1], dr, ACCT[da], ACCT[ca], note])
write_table(ws, 1, ["组合键", "差异类型", "差异方向", "借方科目", "贷方科目", "分录口径说明"],
            em_rows, widths=[20, 14, 10, 22, 22, 70],
            title=f"{ENTITY} · 调账分录口径对照表（18组合）",
            notes=["口径：差异明细表借贷科目列通过组合键=差异类型编码|差异方向 在本表匹配；升级清单不生成分录。"])

# ---- 保存 + 公式缓存回读校验 ----
expected = save_with_cache(wb, DEL_FILE)
errors = verify_formula_cache(DEL_FILE, expected)
assert not errors, errors[:10]
print("deliverable done, formula cells:", len(expected))

# ============================================================
# 十一、语义复核 + 禁词扫描 + stats.json
# ============================================================
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith((".xml", ".rels")):
                data = z.read(n)
                for b in BANNED:
                    if b.encode("utf-8") in data:
                        hits.append((os.path.basename(path), n, b))
    return hits

all_files = [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")]
all_files.append(DEL_FILE)
banned_hits = []
for f in all_files:
    banned_hits += scan_xlsx(f)
assert not banned_hits, banned_hits
# 附件不得泄露调账结果：凭证号(JV/HZ)与逐笔调账结果只允许出现在交付物中
import re as _re
_voucher_pat = _re.compile(r"^(JV|HZ)20\d{6}\d{4}$")
for f in all_files[:5]:
    wbx = openpyxl.load_workbook(f, read_only=True)
    for wsx in wbx.worksheets:
        for row in wsx.iter_rows(values_only=True):
            for v in row:
                if isinstance(v, str) and _voucher_pat.match(v.strip()):
                    raise AssertionError(f"附件泄露凭证号: {f} {v}")
    wbx.close()

stats = {
    "tid": TID, "entity": ENTITY, "legal_entity": LEGAL_ENTITY,
    "period_start": PERIOD_START.isoformat(), "period_end": PERIOD_END.isoformat(),
    "settle_cutoff": SETTLE_CUTOFF.isoformat(), "report_date": REPORT_DATE.isoformat(),
    "cross_start": CROSS_START.isoformat(),
    "orders": N_ORDERS, "refunds": N_REFUNDS,
    "total_pay": float(TOTAL_PAY), "total_fee": float(TOTAL_FEE), "total_ref_done": float(TOTAL_REF),
    "n_diff": N_ADJ,
    "path_counts": dict(PATH_CNT), "mat_counts": dict(MAT_CNT), "type_counts": dict(TYPE_CNT),
    "funds_yes": FUNDS_YES, "funds_no": FUNDS_NO,
    "tot_amt": float(TOT_AMT), "tot_sgn": float(TOT_SGN),
    "tot_signed_all": float(TOT_SIGNED_ALL),
    "action_amt": float(ACTION_AMT), "esc_amt": float(ESC_AMT),
    "n_action": len(act), "n_esc": len(esc), "n_pairs": len(PAIR_AGG),
    "channels": {},
    "boundary": BOUNDARY,
    "max_amt": {"rid": MAX_AMT_REC["rid"], "amt": float(MAX_AMT_REC["amt"]),
                "ch": MAX_AMT_REC["ch"], "dtype": MAX_AMT_REC["dtype"]},
    "min_amt": {"rid": MIN_AMT_REC["rid"], "amt": float(MIN_AMT_REC["amt"]),
                "ch": MIN_AMT_REC["ch"], "dtype": MIN_AMT_REC["dtype"]},
    "path_amt": {k: float(v) for k, v in PATH_AMT.items()},
    "formula_cells": len(expected),
    "attachments": [os.path.basename(f) for f in all_files[:5]],
    "deliverable": os.path.basename(DEL_FILE),
}
for code, cname, rate in CHANNELS:
    a = CH_AGG[code]
    pc = Counter(r["path"] for r in a["recs"])
    stats["channels"][code] = {
        "name": cname, "rate": float(rate),
        "pay": float(a["pay"]), "fee": float(a["fee"]), "ref_done": float(a["ref"]),
        "correct_net": float(a["correct_net"]), "book_net": float(a["book_net"]),
        "channel_net": float(a["channel_net"]), "gap": float(a["gap"]),
        "gap_rate": a["gap_rate"], "n_orders": CH_SUM[code]["n_orders"],
        "n_refunds": CH_SUM[code]["n_refunds"], "n_diff": a["n"],
        "path_counts": dict(pc),
        "fee_actual": float(a["fee_actual"]), "ref_actual": float(a["ref_actual"]),
        "fee_diff": float(a["fee_diff"]), "ref_diff": float(a["ref_diff"]),
        "plug": {"amt": float(PLUGS[code]["plug_amt"]), "dir": PLUGS[code]["plug_dir"],
                 "target": float(PLUGS[code]["target"]), "s_excl": float(PLUGS[code]["s_excl"])},
    }
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json done | banned hits:", len(banned_hits), "| files:", len(all_files))



