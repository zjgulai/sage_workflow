#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037487876820799 平台商家结算工作流 > 归集商家交易流水（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-11 平台商家交易流水归集——覆盖天猫/京东/抖音/小程序/小红书
      5个销售阵地与支付宝/微信支付/京东支付/抖音支付/银联云闪付5类支付通道；
      输入平台订单流水、支付流水、退款流水、结算流水、平台补贴、店铺券分摊、
      跨店满减分摊、支付手续费、平台佣金、运费、发票状态、结算批次和资金到账记录；
      统一订单号/支付单号/退款单号/结算批次号、交易时间、币种、借贷方向、金额口径
      和费用科目，执行去重、跨表关联、缺失补齐、正负金额冲销和批次控制数校验，
      输出标准化商家交易流水总账、未匹配流水清单、重复流水清单和结算归集完整性报告。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import random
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

TID = "7709037487876820799"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 11, 1)
PERIOD_END = date(2026, 11, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1          # 30
BASELINE_DATE = date(2026, 12, 8)                            # 归集基准日
ORDER_START = datetime(2026, 11, 1, 8, 0)
ORDER_END = datetime(2026, 11, 29, 22, 0)
EVENT_CAP = datetime(2026, 11, 30, 23, 30)                   # 经营类流水时间上限
CURRENCY = "CNY"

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
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
PCT2_FMT = "0.00%"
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


def clamp_nov(dt):
    return min(dt, EVENT_CAP)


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
            if (cdate - date(1899, 12, 30)).days != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、阵地、通道、费率与主数据
# ============================================================
# 阵地：code, 名称, 订单数, (已支付/待支付/已取消), 通道权重, 平台佣金率, 订单金额区间
PLATFORMS = [
    ("TM",   "棉朵BloomBaby天猫旗舰店",     30, (26, 2, 2),
     {"ALIPAY": 0.42, "WECHAT": 0.38, "UNIONPAY": 0.12, "JDPAY": 0.08},
     Decimal("0.050"), (199, 3599)),
    ("JD",   "棉朵BloomBaby京东自营旗舰店", 26, (23, 2, 1),
     {"JDPAY": 0.55, "WECHAT": 0.28, "ALIPAY": 0.12, "UNIONPAY": 0.05},
     Decimal("0.060"), (169, 3299)),
    ("DY",   "棉朵BloomBaby抖音直播间",     24, (21, 2, 1),
     {"DYPAY": 0.70, "WECHAT": 0.16, "ALIPAY": 0.14},
     Decimal("0.100"), (99, 1999)),
    ("MINI", "棉朵BloomBaby微信小程序商城", 22, (20, 1, 1),
     {"WECHAT": 0.86, "ALIPAY": 0.14},
     Decimal("0.025"), (129, 2599)),
    ("XHS",  "棉朵BloomBaby小红书精品店",   18, (15, 1, 2),
     {"ALIPAY": 0.48, "WECHAT": 0.44, "UNIONPAY": 0.08},
     Decimal("0.080"), (149, 2299)),
]
PLAT_BY_CODE = {p[0]: p for p in PLATFORMS}
PLAT_CODES = [p[0] for p in PLATFORMS]
N_ORDERS = sum(p[2] for p in PLATFORMS)                      # 120

# 支付通道：code, 名称, 手续费率
CHANNELS = [
    ("ALIPAY",   "支付宝",   Decimal("0.0060")),
    ("WECHAT",   "微信支付", Decimal("0.0060")),
    ("JDPAY",    "京东支付", Decimal("0.0050")),
    ("DYPAY",    "抖音支付", Decimal("0.0038")),
    ("UNIONPAY", "银联云闪付", Decimal("0.0045")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

# 交易类型 -> (借贷方向, 费用科目)（与附件05口径一致）
TX_META = {
    "订单实收":     ("贷", "应收账款-平台代收货款"),
    "平台补贴":     ("贷", "其他收益-平台补贴"),
    "退款":         ("借", "应收账款-平台代收货款（退款冲减）"),
    "店铺券分摊":   ("借", "销售费用-店铺券分摊"),
    "跨店满减分摊": ("借", "销售费用-跨店满减分摊"),
    "支付手续费":   ("借", "财务费用-支付手续费"),
    "平台佣金":     ("借", "销售费用-平台佣金"),
    "运费":         ("借", "销售费用-运费（商家承担）"),
    "结算划转":     ("借", "其他货币资金-平台结算款"),
    "资金到账":     ("借", "银行存款-平台到账"),
}
TX_ORDER = {t: i for i, t in enumerate(TX_META)}

# 支付缺失判例：以下阵地各有1笔“已支付”订单无支付流水
MISSING_PAY_PLATS = ["TM", "JD", "DY", "XHS"]
SUB_TYPES = [
    ("平台大促膨胀金补贴", 0.30), ("直播坑位费返还", 0.20),
    ("新品首发扶持", 0.20), ("店铺评分提升补贴", 0.15), ("季节性专项补贴", 0.15),
]
ACTIVITIES = ["ACT-202611-01双11跨店满减", "ACT-202611-02品牌日跨店满减", "ACT-202611-03周末跨店满减"]
REFUND_REASONS = ["七天无理由退货", "商品质量问题", "拍错重拍", "物流包装破损", "效期与批次问题"]
BATCH_PERIOD = "2026-11"

# ============================================================
# 三、订单流水生成（120条：105已支付/8待支付/7已取消）
# ============================================================
def gen_orders():
    orders = []
    rng = random.Random(7709037487)
    span_min = int((ORDER_END - ORDER_START).total_seconds() // 60)
    for p in PLATFORMS:
        code, name, n, (pn, qn, cn), chw, comm, (lo, hi) = p
        statuses = ["已支付"] * pn + ["待支付"] * qn + ["已取消"] * cn
        rng.shuffle(statuses)
        for i in range(n):
            amt = q2(D(rng.uniform(lo, hi)))
            ot = ORDER_START + timedelta(minutes=rng.randrange(0, span_min))
            orders.append(dict(
                order_no=f"ORD-{code}-{i + 1:04d}", platform=code, store=name,
                order_time=ot, order_amount=amt, item_qty=rng.randint(1, 3),
                status=statuses[i], idx=i))
    assert len(orders) == N_ORDERS == 120
    return orders


ORDERS = gen_orders()
ORDER_BY_NO = {o["order_no"]: o for o in ORDERS}
PLAT_ORDERS = {c: [o for o in ORDERS if o["platform"] == c] for c in PLAT_CODES}

# 支付缺失判例：每个指定阵地取最后一笔“已支付”订单
MISSING_ORDERS = {}
for code in MISSING_PAY_PLATS:
    cands = [o for o in PLAT_ORDERS[code] if o["status"] == "已支付"]
    MISSING_ORDERS[code] = max(cands, key=lambda o: o["order_no"])
MISSING_SET = {o["order_no"] for o in MISSING_ORDERS.values()}
VALID_PAID = [o for o in ORDERS if o["status"] == "已支付" and o["order_no"] not in MISSING_SET]
VALID_PAID_SET = {o["order_no"] for o in VALID_PAID}
PAID_STATUS = [o for o in ORDERS if o["status"] == "已支付"]
PENDING_ORDERS = [o for o in ORDERS if o["status"] == "待支付"]
CANCELLED_ORDERS = [o for o in ORDERS if o["status"] == "已取消"]
assert len(PAID_STATUS) == 105 and len(VALID_PAID) == 101
assert len(PENDING_ORDERS) == 8 and len(CANCELLED_ORDERS) == 7

# ============================================================
# 四、优惠/补贴/运费计划与实付金额（先于支付流水，实付=订单-券-满减-平台活动）
# ============================================================
def plan_adjustments():
    """为101笔有效支付订单决定券/满减/补贴/运费（定额采样保证计数确定），
    并回填实付金额=订单金额-券面值-满减总额-平台活动折扣。"""
    rng = random.Random(7709037488)
    coupon_set = {o["order_no"] for o in rng.sample(VALID_PAID, 24)}
    cross_set = {o["order_no"] for o in rng.sample(VALID_PAID, 12)}
    subsidy_set = {o["order_no"] for o in rng.sample(VALID_PAID, 14)}
    freight_set = {o["order_no"] for o in rng.sample(VALID_PAID, 15)}
    adj = {}
    for o in VALID_PAID:
        amt = o["order_amount"]
        coupon = cross = subsidy = freight = None
        if o["order_no"] in coupon_set:
            face = min(q2(amt * D(rng.uniform(0.03, 0.12))), Decimal("300.00"))
            coupon = dict(face=face, mshare=q2(face * D(rng.uniform(0.70, 1.00))))
        if o["order_no"] in cross_set:
            tot = min(q2(amt * D(rng.uniform(0.02, 0.08))), Decimal("200.00"))
            cross = dict(total=tot, mshare=q2(tot * D(rng.uniform(0.30, 0.70))))
        promo = q2(amt * D(rng.uniform(0.0, 0.04)))
        paid = q2(amt - (coupon["face"] if coupon else Decimal(0))
                  - (cross["total"] if cross else Decimal(0)) - promo)
        if paid < Decimal("50.00"):
            paid = q2(amt * Decimal("0.60"))
        if o["order_no"] in subsidy_set:
            st = rng.choices([s[0] for s in SUB_TYPES],
                             weights=[s[1] for s in SUB_TYPES])[0]
            subsidy = dict(amount=q2(D(rng.uniform(50, 1500))), stype=st)
        if o["order_no"] in freight_set:
            freight = q2(D(rng.uniform(8, 45)))
        adj[o["order_no"]] = dict(coupon=coupon, cross=cross, promo=promo,
                                  paid=paid, subsidy=subsidy, freight=freight)
    return adj


ADJ = plan_adjustments()

# ============================================================
# 五、支付流水（101有效+2重复行+1孤儿=104行）
# ============================================================
def gen_payments():
    rng = random.Random(7709037489)
    pays, dups = [], []
    seq = defaultdict(int)
    for o in ORDERS:
        if o["order_no"] not in VALID_PAID_SET:
            continue
        code = o["platform"]
        chw = PLAT_BY_CODE[code][4]
        ch = rng.choices(list(chw.keys()), weights=[float(v) for v in chw.values()])[0]
        pt = clamp_nov(o["order_time"] + timedelta(minutes=rng.randint(3, 90)))
        seq[code] += 1
        pays.append(dict(pay_no=f"PAY-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         channel=ch, pay_time=pt, pay_amount=ADJ[o["order_no"]]["paid"],
                         status="支付成功", _dup=False))
    # 2组重复：各复制1条有效支付（同pay_no/金额/时间/通道）
    for idx in rng.sample(range(len(pays)), 2):
        d = dict(pays[idx]); d["_dup"] = True
        dups.append(d)
    # 孤儿支付：订单号在订单表不存在
    orphan = dict(pay_no="PAY-ORPH-0001", order_no="ORD-TM-9999", channel="WECHAT",
                  pay_time=datetime(2026, 11, 18, 15, 24), pay_amount=Decimal("528.00"),
                  status="支付成功", _dup=False, _orphan=True)
    pays.append(orphan)
    pays.extend(dups)
    return pays, dups


PAYMENTS, PAY_DUP_ROWS = gen_payments()
PAY_BY_NO = {}
for p in PAYMENTS:
    if not p.get("_dup") and not p.get("_orphan"):
        PAY_BY_NO[p["order_no"]] = p          # 有效支付按订单索引
PAY_BY_PAYNO = {p["pay_no"]: p for p in PAYMENTS}
VALID_PAY_LIST = [p for p in PAYMENTS if not p.get("_dup") and not p.get("_orphan")]
ORPHAN_PAYS = [p for p in PAYMENTS if p.get("_orphan")]
assert len(PAYMENTS) == 104 and len(VALID_PAY_LIST) == 101
assert len(PAY_DUP_ROWS) == 2 and len(ORPHAN_PAYS) == 1

# ============================================================
# 六、退款流水（17有效+1重复+1孤儿+1无源=20行）
# ============================================================
def make_refund(o, amount, rtime, rseq):
    code = o["platform"]
    return dict(refund_no=f"REF-{code}-{rseq:04d}", order_no=o["order_no"],
                refund_time=clamp_nov(rtime), refund_amount=q2(amount),
                status="退款成功", reason=rng_reason(rseq),
                _dup=False, _orphan=False, _nosource=False)


_rng_reason = random.Random(7709037490)
REFUND_REASONS_C = REFUND_REASONS


def rng_reason(i):
    return REFUND_REASONS_C[i % len(REFUND_REASONS_C)]


def gen_refunds():
    rng = random.Random(7709037491)
    pool = VALID_PAID[:]
    rng.shuffle(pool)
    chosen = pool[:15]
    refs, dups = [], []
    seq = defaultdict(int)
    for i, o in enumerate(chosen):
        code = o["platform"]
        paid = ADJ[o["order_no"]]["paid"]
        pt = PAY_BY_NO[o["order_no"]]["pay_time"]
        n_ref = 2 if i < 2 else 1
        parts = []
        if n_ref == 1:
            parts = [q2(paid * D(rng.uniform(0.15, 0.45)))]
        else:
            parts = [q2(paid * D(rng.uniform(0.08, 0.16))),
                     q2(paid * D(rng.uniform(0.08, 0.16)))]
        for k, amt in enumerate(parts):
            seq[code] += 1
            rt = pt + timedelta(days=rng.randint(1, 8) + k)
            refs.append(make_refund(o, amt, rt, seq[code]))
    assert len(refs) == 17
    # 1组重复退款
    d = dict(refs[0]); d["_dup"] = True
    dups.append(d)
    # 孤儿退款：订单号不存在
    refs.append(dict(refund_no="REF-ORPH-0001", order_no="ORD-JD-9999",
                     refund_time=datetime(2026, 11, 20, 10, 15),
                     refund_amount=Decimal("199.00"), status="退款成功",
                     reason="七天无理由退货", _dup=False, _orphan=True, _nosource=False))
    # 无源退款：订单存在但为“待支付”，无成功支付
    pend = PENDING_ORDERS[0]
    seq[pend["platform"]] += 1
    refs.append(dict(refund_no=f"REF-{pend['platform']}-{seq[pend['platform']]:04d}",
                     order_no=pend["order_no"],
                     refund_time=datetime(2026, 11, 15, 9, 40),
                     refund_amount=Decimal("159.00"), status="退款成功",
                     reason="拍错重拍", _dup=False, _orphan=False, _nosource=True))
    refs.extend(dups)
    return refs, dups


REFUNDS, REF_DUP_ROWS = gen_refunds()
VALID_REF_LIST = [r for r in REFUNDS if not r.get("_dup") and not r.get("_orphan")
                  and not r.get("_nosource")]
assert len(REFUNDS) == 20 and len(VALID_REF_LIST) == 17
REF_BY_ORDER = defaultdict(list)
for r in VALID_REF_LIST:
    REF_BY_ORDER[r["order_no"]].append(r)

# ============================================================
# 七、平台补贴 / 店铺券分摊 / 跨店满减分摊 / 运费
# ============================================================
def gen_subsidies():
    rng = random.Random(7709037492)
    rows, orphans = [], []
    seq = defaultdict(int)
    for o in VALID_PAID:
        s = ADJ[o["order_no"]]["subsidy"]
        if not s:
            continue
        code = o["platform"]
        seq[code] += 1
        rows.append(dict(subsidy_no=f"SUB-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         stype=s["stype"], amount=s["amount"],
                         sub_time=clamp_nov(o["order_time"] + timedelta(hours=rng.randint(1, 20))),
                         _orphan=False))
    orphans.append(dict(subsidy_no="SUB-ORPH-0001", order_no="ORD-DY-9999",
                        stype="平台大促膨胀金补贴",
                        amount=Decimal("300.00"),
                        sub_time=datetime(2026, 11, 12, 11, 0), _orphan=True))
    rows.extend(orphans)
    return rows


SUBSIDIES = gen_subsidies()
VALID_SUBS = [s for s in SUBSIDIES if not s.get("_orphan")]
assert len(SUBSIDIES) == 15 and len(VALID_SUBS) == 14


def gen_coupons():
    rng = random.Random(7709037493)
    rows = []
    seq = defaultdict(int)
    for o in VALID_PAID:
        c = ADJ[o["order_no"]]["coupon"]
        if not c:
            continue
        code = o["platform"]
        seq[code] += 1
        rows.append(dict(alloc_no=f"CPN-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         coupon_no=f"SHOPCP-{code}-{seq[code]:03d}",
                         face=c["face"], mshare=c["mshare"],
                         alloc_time=clamp_nov(o["order_time"] + timedelta(minutes=rng.randint(5, 40))),
                         _orphan=False))
    return rows


COUPONS = gen_coupons()
assert len(COUPONS) >= 20


def gen_cross():
    rng = random.Random(7709037494)
    rows = []
    seq = defaultdict(int)
    for o in VALID_PAID:
        c = ADJ[o["order_no"]]["cross"]
        if not c:
            continue
        code = o["platform"]
        seq[code] += 1
        rows.append(dict(disc_no=f"XFD-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         activity=rng.choice(ACTIVITIES),
                         total=c["total"], mshare=c["mshare"],
                         alloc_time=clamp_nov(o["order_time"] + timedelta(minutes=rng.randint(5, 40))),
                         _orphan=False))
    return rows


CROSS = gen_cross()
assert len(CROSS) >= 8


def gen_freight():
    rng = random.Random(7709037495)
    rows = []
    seq = defaultdict(int)
    for o in VALID_PAID:
        f = ADJ[o["order_no"]]["freight"]
        if not f:
            continue
        code = o["platform"]
        seq[code] += 1
        rows.append(dict(freight_no=f"FRT-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         amount=f, bearer="商家承担",
                         freight_time=clamp_nov(o["order_time"] + timedelta(days=rng.randint(1, 3))),
                         _orphan=False))
    return rows


FREIGHT = gen_freight()
assert len(FREIGHT) >= 10

print("orders:", len(ORDERS), "| paid-status:", len(PAID_STATUS), "| valid-paid:", len(VALID_PAID),
      "| payments:", len(PAYMENTS), "| refunds:", len(REFUNDS), "| subsidies:", len(SUBSIDIES),
      "| coupons:", len(COUPONS), "| cross:", len(CROSS), "| freight:", len(FREIGHT))
print("missing-payment orders:", {k: v["order_no"] for k, v in MISSING_ORDERS.items()})

# ============================================================
# 八、支付手续费（98行表内+3笔计提补齐=101笔）与平台佣金（101行）
# ============================================================
def gen_fees():
    """每笔有效支付一笔手续费=ROUND_HALF_UP(实付×通道费率,2)；
    其中3笔支付缺手续费记录，由归集按通道费率计提补齐。"""
    rng = random.Random(7709037496)
    rows, accrued = [], []
    seq = defaultdict(int)
    skip = set(rng.sample(range(len(VALID_PAY_LIST)), 3))
    for i, p in enumerate(VALID_PAY_LIST):
        ch = p["channel"]
        rate = CH_BY_CODE[ch][2]
        fee = q2(p["pay_amount"] * rate)
        o = ORDER_BY_NO[p["order_no"]]
        code = o["platform"]
        if i in skip:
            accrued.append(dict(fee_no=f"FEE-ACC-{i + 1:03d}", pay_no=p["pay_no"],
                                order_no=p["order_no"], platform=code, channel=ch,
                                rate=rate, amount=fee, fee_time=p["pay_time"],
                                _accrued=True))
            continue
        seq[code] += 1
        rows.append(dict(fee_no=f"FEE-{code}-{seq[code]:04d}", pay_no=p["pay_no"],
                         order_no=p["order_no"], platform=code, channel=ch,
                         rate=rate, amount=fee,
                         fee_time=p["pay_time"], _accrued=False))
    return rows, accrued, skip


FEES, FEE_ACCRUED, FEE_SKIP_IDX = gen_fees()
assert len(FEES) == 98 and len(FEE_ACCRUED) == 3


def gen_commissions():
    rng = random.Random(7709037497)
    rows = []
    seq = defaultdict(int)
    for o in VALID_PAID:
        code = o["platform"]
        rate = PLAT_BY_CODE[code][5]
        comm = q2(ADJ[o["order_no"]]["paid"] * rate)
        seq[code] += 1
        ct = clamp_nov(PAY_BY_NO[o["order_no"]]["pay_time"] + timedelta(days=rng.randint(1, 4)))
        rows.append(dict(comm_no=f"COM-{code}-{seq[code]:04d}", order_no=o["order_no"],
                         rate=rate, amount=comm, comm_time=ct, _orphan=False))
    return rows


COMMISSIONS = gen_commissions()
assert len(COMMISSIONS) == 101

# ============================================================
# 九、发票状态（120条属性数据）
# ============================================================
def gen_invoices():
    rng = random.Random(7709037498)
    rows = []
    seq = defaultdict(int)
    refunded_orders = set(REF_BY_ORDER.keys())
    for o in ORDERS:
        code = o["platform"]
        seq[code] += 1
        ono = o["order_no"]
        if ono in refunded_orders:
            refs = REF_BY_ORDER[ono]
            full = sum(r["refund_amount"] for r in refs) >= ADJ[ono]["paid"] * Decimal("0.9") \
                if ono in ADJ else False
            itype = "增值税普通发票"
            status = "已红冲" if full else "已开具（红字发票已开）"
        elif ono in VALID_PAID_SET:
            r = rng.random()
            if r < 0.82:
                itype, status = "增值税普通发票", "已开具"
            elif r < 0.92:
                itype, status = "增值税专用发票", "已开具"
            elif r < 0.97:
                itype, status = "增值税普通发票", "未开具"
            else:
                itype, status = "—", "无需开具（个人抬头）"
        else:
            itype = "增值税普通发票"
            status = "未开具" if rng.random() < 0.7 else "无需开具（个人抬头）"
        amt = ADJ[ono]["paid"] if ono in ADJ else o["order_amount"]
        it = clamp_nov(PAY_BY_NO[ono]["pay_time"] + timedelta(days=rng.randint(0, 4))) \
            if ono in PAY_BY_NO else clamp_nov(o["order_time"] + timedelta(days=rng.randint(1, 5)))
        rows.append(dict(inv_no=f"INV-{code}-{seq[code]:04d}", order_no=ono,
                         itype=itype, status=status, amount=q2(amt), inv_time=it))
    return rows


INVOICES = gen_invoices()
assert len(INVOICES) == 120

# ============================================================
# 十、归集聚合：按阵地汇总有效流水，得出各批次控制数
# ============================================================
def plat_of_order(order_no):
    o = ORDER_BY_NO.get(order_no)
    return o["platform"] if o else None


def plat_of_pay(pay_no):
    p = PAY_BY_PAYNO.get(pay_no)
    return plat_of_order(p["order_no"]) if p else None


# 各表有效记录按阵地归集（仅订单号可解析到平台的记录计入阵地合计）
AGG = {c: dict(paid=Decimal(0), refund=Decimal(0), subsidy=Decimal(0), coupon=Decimal(0),
               cross=Decimal(0), fee=Decimal(0), comm=Decimal(0), freight=Decimal(0),
               pay_cnt=0, settle_cnt=0) for c in PLAT_CODES}

for p in VALID_PAY_LIST:
    c = plat_of_order(p["order_no"])
    AGG[c]["paid"] += p["pay_amount"]
    AGG[c]["pay_cnt"] += 1
    AGG[c]["settle_cnt"] += 1
for r in VALID_REF_LIST:
    AGG[plat_of_order(r["order_no"])]["refund"] += r["refund_amount"]
for s in VALID_SUBS:
    AGG[plat_of_order(s["order_no"])]["subsidy"] += s["amount"]
for cpn in COUPONS:
    AGG[plat_of_order(cpn["order_no"])]["coupon"] += cpn["mshare"]
for x in CROSS:
    AGG[plat_of_order(x["order_no"])]["cross"] += x["mshare"]
for f in FEES:
    AGG[f["platform"]]["fee"] += f["amount"]
for a in FEE_ACCRUED:
    AGG[a["platform"]]["fee"] += a["amount"]
for m in COMMISSIONS:
    AGG[plat_of_order(m["order_no"])]["comm"] += m["amount"]
for fr in FREIGHT:
    AGG[plat_of_order(fr["order_no"])]["freight"] += fr["amount"]

# 结算批次：每阵地1批，控制数=有效流水重算值；结算时间与状态按阵地差异化
SETTLE_TIME = {"TM": datetime(2026, 12, 1, 9, 0), "JD": datetime(2026, 12, 1, 15, 30),
               "DY": datetime(2026, 12, 7, 10, 0), "MINI": datetime(2026, 12, 2, 9, 30),
               "XHS": datetime(2026, 12, 2, 14, 0)}
SETTLE_STATUS = {"DY": "已结算-待到账"}
SETTLEMENTS = {}
for c in PLAT_CODES:
    a = AGG[c]
    adj_net = a["subsidy"] - a["coupon"] - a["cross"] - a["fee"] - a["comm"] - a["freight"]
    settle = q2(a["paid"] - a["refund"] + adj_net)
    assert settle > 0, (c, settle)
    SETTLEMENTS[c] = dict(
        batch_no=f"STL-{c}-{BATCH_PERIOD.replace('-', '')}", platform=c,
        period=BATCH_PERIOD, order_cnt=a["settle_cnt"],
        paid_total=q2(a["paid"]), refund_total=q2(a["refund"]),
        subsidy_total=q2(a["subsidy"]), coupon_total=q2(a["coupon"]),
        cross_total=q2(a["cross"]), fee_total=q2(a["fee"]),
        comm_total=q2(a["comm"]), freight_total=q2(a["freight"]),
        adj_net=q2(adj_net), settle_amount=settle,
        settle_time=SETTLE_TIME[c],
        status=SETTLE_STATUS.get(c, "已结算-已到账"))

# 到账记录：4阵地到账=结算金额；抖音批次归集基准日前未到账；另有1笔孤儿到账
ARRIVALS = []
_arr_seq = defaultdict(int)
for c in ["TM", "JD", "MINI", "XHS"]:
    s = SETTLEMENTS[c]
    _arr_seq[c] += 1
    ARRIVALS.append(dict(arr_no=f"ARR-{c}-{_arr_seq[c]:04d}", batch_no=s["batch_no"],
                         account="基本户-招商银行 7559****2210",
                         arr_time=s["settle_time"] + timedelta(days=1),
                         amount=s["settle_amount"], bank_ref=f"BANK{c}2026120{_arr_seq[c]}",
                         status="已到账", _orphan=False))
ARRIVALS.append(dict(arr_no="ARR-ORPH-0001", batch_no="STL-XHS-202610",
                     account="基本户-招商银行 7559****2210",
                     arr_time=datetime(2026, 12, 3, 10, 30),
                     amount=Decimal("76432.18"), bank_ref="BANKXHS20261088",
                     status="已到账", _orphan=True))


BATCH_BY_NO = {s["batch_no"]: s for s in SETTLEMENTS.values()}
BATCH_MASTER = [
    dict(batch_no=s["batch_no"], platform=s["platform"], period=s["period"],
         plan_date={"TM": date(2026, 12, 1), "JD": date(2026, 12, 1),
                    "DY": date(2026, 12, 7), "MINI": date(2026, 12, 2),
                    "XHS": date(2026, 12, 2)}[s["platform"]],
         status="已结算" if s["platform"] == "DY" else "已到账")
    for s in SETTLEMENTS.values()]

# 归集前断言：结算控制数勾稽（应结算=实收-退款+补贴-券-满减-手续费-佣金-运费）
for c in PLAT_CODES:
    s = SETTLEMENTS[c]
    a = AGG[c]
    expect = q2(a["paid"] - a["refund"] + a["subsidy"] - a["coupon"] - a["cross"]
                - a["fee"] - a["comm"] - a["freight"])
    assert s["settle_amount"] == expect

print("settlements:", {c: (str(SETTLEMENTS[c]["settle_amount"]),
                          str(SETTLEMENTS[c]["paid_total"])) for c in PLAT_CODES})
print("total paid:", q2(sum(AGG[c]["paid"] for c in PLAT_CODES)),
      "| total settle:", q2(sum(SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES)))

# ============================================================
# 十一、标准化商家交易流水总账装配（去重后全量，含未匹配标记）
# ============================================================
FLOWS = []


def plat_label(code):
    return code if code else "未归属"


def add_flow(doc_type, doc_no, link_no, platform, channel, tx_type, amount, tx_time,
             status="已归集", remark=""):
    direction, subject = TX_META[tx_type]
    FLOWS.append(dict(doc_type=doc_type, doc_no=doc_no, link_no=link_no,
                      platform=plat_label(platform), channel=channel or "—",
                      tx_type=tx_type, direction=direction, subject=subject,
                      amount=q2(amount), tx_time=tx_time, currency=CURRENCY,
                      status=status, remark=remark))


# 支付单 -> 订单实收（贷）
for p in VALID_PAY_LIST:
    o = ORDER_BY_NO[p["order_no"]]
    add_flow("支付单", p["pay_no"], p["order_no"], o["platform"], p["channel"],
             "订单实收", p["pay_amount"], p["pay_time"],
             remark=f"支付通道{CH_BY_CODE[p['channel']][1]}")
for p in ORPHAN_PAYS:
    add_flow("支付单", p["pay_no"], p["order_no"], None, p["channel"],
             "订单实收", p["pay_amount"], p["pay_time"], status="未匹配",
             remark="订单号ORD-TM-9999在订单表不存在，孤儿支付待核实")
# 退款单 -> 退款（借）
for r in VALID_REF_LIST:
    o = ORDER_BY_NO[r["order_no"]]
    pay = PAY_BY_NO.get(r["order_no"])
    ch = pay["channel"] if pay else "—"
    add_flow("退款单", r["refund_no"], r["order_no"], o["platform"], ch,
             "退款", r["refund_amount"], r["refund_time"],
             remark=f"退款原因：{r['reason']}")
for r in REFUNDS:
    if r.get("_orphan"):
        add_flow("退款单", r["refund_no"], r["order_no"], None, "—",
                 "退款", r["refund_amount"], r["refund_time"], status="未匹配",
                 remark="订单号ORD-JD-9999在订单表不存在，孤儿退款待核实")
    elif r.get("_nosource"):
        o = ORDER_BY_NO[r["order_no"]]
        add_flow("退款单", r["refund_no"], r["order_no"], o["platform"], "—",
                 "退款", r["refund_amount"], r["refund_time"], status="未匹配",
                 remark="对应订单为待支付状态，无成功支付流水，退款无源待核实")
# 补贴单 -> 平台补贴（贷）
for s in SUBSIDIES:
    if s.get("_orphan"):
        add_flow("补贴单", s["subsidy_no"], s["order_no"], None, "—",
                 "平台补贴", s["amount"], s["sub_time"], status="未匹配",
                 remark=f"{s['stype']}；订单号ORD-DY-9999在订单表不存在")
    else:
        add_flow("补贴单", s["subsidy_no"], s["order_no"],
                 plat_of_order(s["order_no"]), "—", "平台补贴", s["amount"],
                 s["sub_time"], remark=s["stype"])
# 券分摊单 -> 店铺券分摊（借）
for c in COUPONS:
    add_flow("券分摊单", c["alloc_no"], c["order_no"], plat_of_order(c["order_no"]),
             "—", "店铺券分摊", c["mshare"], c["alloc_time"],
             remark=f"店铺券{c['coupon_no']}面值{c['face']:.2f}元，商家分摊")
# 满减分摊单 -> 跨店满减分摊（借）
for x in CROSS:
    add_flow("满减分摊单", x["disc_no"], x["order_no"], plat_of_order(x["order_no"]),
             "—", "跨店满减分摊", x["mshare"], x["alloc_time"],
             remark=f"{x['activity']}满减总额{x['total']:.2f}元，商家分摊")
# 手续费单 -> 支付手续费（借）；3笔计提补齐
for f in FEES:
    add_flow("手续费单", f["fee_no"], f["pay_no"], f["platform"], f["channel"],
             "支付手续费", f["amount"], f["fee_time"],
             remark=f"通道费率{f['rate'] * 100:.2f}%")
for a in FEE_ACCRUED:
    add_flow("手续费单", a["fee_no"], a["pay_no"], a["platform"], a["channel"],
             "支付手续费", a["amount"], a["fee_time"], status="计提补齐",
             remark=f"支付流水缺手续费记录，按通道费率{a['rate'] * 100:.2f}%×实付额计提补齐")
# 佣金单 -> 平台佣金（借）
for m in COMMISSIONS:
    add_flow("佣金单", m["comm_no"], m["order_no"], plat_of_order(m["order_no"]),
             "—", "平台佣金", m["amount"], m["comm_time"],
             remark=f"平台佣金率{m['rate'] * 100:.2f}%")
# 运费单 -> 运费（借）
for fr in FREIGHT:
    add_flow("运费单", fr["freight_no"], fr["order_no"], plat_of_order(fr["order_no"]),
             "—", "运费", fr["amount"], fr["freight_time"], remark="商家承担运费")
# 结算单 -> 结算划转（借）
for c in PLAT_CODES:
    s = SETTLEMENTS[c]
    add_flow("结算单", s["batch_no"], s["batch_no"], c, "—", "结算划转",
             s["settle_amount"], s["settle_time"], remark=f"结算状态：{s['status']}")
# 到账单 -> 资金到账（借）
for a in ARRIVALS:
    b = BATCH_BY_NO.get(a["batch_no"])
    if a.get("_orphan"):
        add_flow("到账单", a["arr_no"], a["batch_no"], None, "—",
                 "资金到账", a["amount"], a["arr_time"], status="未匹配",
                 remark="批次号STL-XHS-202610不属于本期归集批次，疑似上期重复到账")
    else:
        add_flow("到账单", a["arr_no"], a["batch_no"], b["platform"], "—",
                 "资金到账", a["amount"], a["arr_time"], remark=a["account"])

# 排序并编号
FLOWS.sort(key=lambda f: (f["tx_time"], TX_ORDER[f["tx_type"]], f["doc_no"]))
for i, f in enumerate(FLOWS, 1):
    f["gl"] = f"GL-{i:04d}"
N_FLOWS = len(FLOWS)
N_UNMATCHED = sum(1 for f in FLOWS if f["status"] == "未匹配")
N_ACCRUED = sum(1 for f in FLOWS if f["status"] == "计提补齐")
assert N_FLOWS == 399 and N_UNMATCHED == 5 and N_ACCRUED == 3
print("flows:", N_FLOWS, "| unmatched:", N_UNMATCHED, "| accrued:", N_ACCRUED)

# 未匹配清单（10项：5条总账内未匹配流水 + 4笔支付缺失订单 + 1笔待到账批次）
UNMATCHED_ITEMS = []
for f in FLOWS:
    if f["status"] == "未匹配":
        UNMATCHED_ITEMS.append(dict(kind="流水未匹配", doc=f["doc_no"], link=f["link_no"],
                                    platform=f["platform"], channel=f["channel"],
                                    amount=f["amount"], basis="归集金额（元）",
                                    time=f["tx_time"], reason=f["remark"]))
for code, o in MISSING_ORDERS.items():
    UNMATCHED_ITEMS.append(dict(kind="支付缺失", doc=o["order_no"], link=o["order_no"],
                                platform=code, channel="—", amount=o["order_amount"],
                                basis="订单金额（实付未知）", time=o["order_time"],
                                reason="订单状态为已支付但支付流水表无对应支付记录，实收金额无法确认"))
UNMATCHED_ITEMS.append(dict(
    kind="到账缺失", doc=SETTLEMENTS["DY"]["batch_no"], link=SETTLEMENTS["DY"]["batch_no"],
    platform="DY", channel="—", amount=SETTLEMENTS["DY"]["settle_amount"],
    basis="应到账金额（元）", time=SETTLEMENTS["DY"]["settle_time"],
    reason="结算批次已生成但归集基准日2026-12-08前未到账（抖音T+7结算周期，待跟进）"))
assert len(UNMATCHED_ITEMS) == 10

# 重复流水清单（3组：支付2组+退款1组，各剔除1行）
DUP_GROUPS = []
for p in PAY_DUP_ROWS:
    DUP_GROUPS.append(dict(doc_type="支付单", doc_no=p["pay_no"], link=p["order_no"],
                           platform=ORDER_BY_NO.get(p["order_no"], {}).get("platform", "未归属"),
                           amount=p["pay_amount"], time=p["pay_time"], rows=2))
for r in REF_DUP_ROWS:
    DUP_GROUPS.append(dict(doc_type="退款单", doc_no=r["refund_no"], link=r["order_no"],
                           platform=ORDER_BY_NO.get(r["order_no"], {}).get("platform", "未归属"),
                           amount=r["refund_amount"], time=r["refund_time"], rows=2))
assert len(DUP_GROUPS) == 3

# ============================================================
# 十二、附件01 平台商家结算归集任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "阵地通道矩阵"
mx_rows = []
for p in PLATFORMS:
    code, name = p[0], p[1]
    chw = p[4]
    mx_rows.append([name, code,
                    "、".join(f"{CH_BY_CODE[c][1]}({w:.0%})" for c, w in chw.items()),
                    f"{p[2]}单", "纳入本期归集"])
write_table(ws, 1, ["销售阵地", "阵地编码", "主用支付通道及订单占比", "本期订单数", "归集状态"],
            mx_rows, fmts={4: INT_FMT}, widths=[30, 10, 60, 10, 12],
            title=f"{ENTITY} · 附件01 五销售阵地×五支付通道覆盖矩阵",
            notes=["口径：支付通道占比为该阵地历史订单通道分布权重；5类支付通道（支付宝/微信支付/京东支付/抖音支付/银联云闪付）全部覆盖。"])
ws2 = wb.create_sheet("归集任务")
task_rows = [
    ["归集期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，含首尾）", "归集基准日", BASELINE_DATE.isoformat()],
    ["归集范围", "5个销售阵地 × 5类支付通道 × 13类输入流水", "币种", "全部为人民币CNY"],
    ["输入流水", "订单/支付/退款/结算/平台补贴/店铺券分摊/跨店满减分摊/支付手续费/平台佣金/运费/发票状态/结算批次/资金到账", "金额口径", "人民币元，2位小数，Decimal+ROUND_HALF_UP"],
    ["结算批次", "每阵地1个结算批次，共5批，批次号见附件04", "借贷方向", "贷=增加商家可结算资金；借=减少"],
    ["归集要求", "去重→跨表关联→缺失补齐→正负冲销→批次控制数校验", "处理规则", "详见附件05归集口径与判定规范"],
    ["责任部门", f"{LEGAL_ENTITY} 财务共享中心商家结算组", "交付物", "标准化商家交易流水总账+未匹配清单+重复清单+结算归集完整性报告"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 78, 14, 60],
            title=f"{ENTITY} · 附件01 平台商家交易流水归集任务总账",
            notes=["口径：本附件只提供归集范围、阵地通道覆盖与任务安排；各流水明细见附件02-04，统一口径与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_平台商家结算归集任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十三、附件02 平台订单与支付流水台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "平台订单流水"
ord_rows = [[o["order_no"], o["platform"], o["store"], o["order_time"],
             o["order_amount"], o["item_qty"], o["status"]] for o in ORDERS]
write_table(ws, 1, ["订单号", "销售阵地", "店铺名称", "下单时间", "订单金额（元）", "商品件数", "订单状态"],
            ord_rows, fmts={4: DT_FMT, 5: NUM2_FMT, 6: INT_FMT},
            widths=[16, 8, 30, 18, 14, 10, 10],
            title=f"{ENTITY} · 附件02 平台订单流水（{len(ORDERS)}笔，2026-11）",
            notes=["口径：订单金额为商品总额（不含运费）；订单状态含已支付/待支付/已取消；实付金额以支付流水为准。"],
            bold_last=True)
ws2 = wb.create_sheet("支付流水")
pay_rows = [[p["pay_no"], p["order_no"], p["channel"], p["pay_time"],
             p["pay_amount"], p["status"]] for p in PAYMENTS]
write_table(ws2, 1, ["支付单号", "订单号", "支付通道", "支付时间", "支付金额（元）", "支付状态"],
            pay_rows, fmts={3: DT_FMT, 4: DT_FMT, 5: NUM2_FMT},
            widths=[16, 16, 12, 18, 14, 10],
            title=f"{ENTITY} · 附件02 支付流水（{len(PAYMENTS)}行，含重复与孤儿记录）",
            notes=["口径：支付通道为收单渠道；同一支付单号+同金额+同时间出现多行属重复推送，归集时去重；支付金额为客户实付。"],
            bold_last=True)
ws3 = wb.create_sheet("字段口径")
fld = [
    ["订单号", "平台订单号，全局唯一，格式ORD-阵地编码-序号"],
    ["销售阵地", "天猫/京东/抖音/小程序/小红书五类阵地编码TM/JD/DY/MINI/XHS"],
    ["订单金额", "商品总额（元，2位小数），不含运费与平台优惠"],
    ["订单状态", "已支付/待支付/已取消；已支付以支付流水为最终依据"],
    ["支付单号", "支付渠道流水号，格式PAY-阵地编码-序号；孤儿支付单号无法关联订单"],
    ["支付通道", "支付宝/微信支付/京东支付/抖音支付/银联云闪付五类之一"],
    ["支付金额", "客户实付金额（元，2位小数）=订单金额-店铺券-跨店满减-平台活动折扣"],
    ["支付时间", "渠道确认支付时间，归集期内均为2026-11"],
]
write_table(ws3, 1, ["字段", "口径说明"], fld, widths=[14, 110],
            title=f"{ENTITY} · 附件02 订单与支付流水字段口径")
wb.save(os.path.join(ATT, "附件02_平台订单与支付流水台账.xlsx"))
print("att02 done")

# ============================================================
# 十四、附件03 退款补贴与费用分摊流水
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退款流水"
ref_rows = [[r["refund_no"], r["order_no"], r["refund_time"], r["refund_amount"],
             r["status"], r["reason"]] for r in REFUNDS]
write_table(ws, 1, ["退款单号", "订单号", "退款时间", "退款金额（元）", "退款状态", "退款原因"],
            ref_rows, fmts={3: DT_FMT, 4: NUM2_FMT}, widths=[16, 16, 18, 14, 10, 18],
            title=f"{ENTITY} · 附件03 退款流水（{len(REFUNDS)}行）",
            notes=["口径：退款按订单号关联订单与原支付；退款金额为退回客户金额，归集时以借方冲减；同退款单号+同金额+同时间多行属重复。"],
            bold_last=True)
ws2 = wb.create_sheet("平台补贴")
sub_rows = [[s["subsidy_no"], s["order_no"], s["stype"], s["amount"], s["sub_time"],
             "订单号在订单表不存在" if s.get("_orphan") else "平台活动补贴"]
            for s in SUBSIDIES]
write_table(ws2, 1, ["补贴单号", "订单号", "补贴类型", "补贴金额（元）", "补贴时间", "备注"],
            sub_rows, fmts={4: DT_FMT, 5: NUM2_FMT}, widths=[16, 16, 22, 14, 18, 30],
            title=f"{ENTITY} · 附件03 平台补贴（{len(SUBSIDIES)}行）",
            notes=["口径：平台补贴为平台让利商家部分，归集时以贷方计入；按订单号关联平台归属。"],
            bold_last=True)
ws3 = wb.create_sheet("店铺券分摊")
cpn_rows = [[c["alloc_no"], c["order_no"], c["coupon_no"], c["face"], c["mshare"],
             c["alloc_time"]] for c in COUPONS]
write_table(ws3, 1, ["券分摊单号", "订单号", "店铺券号", "券面值（元）", "商家分摊额（元）", "分摊时间"],
            cpn_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: DT_FMT},
            widths=[16, 16, 20, 13, 16, 18],
            title=f"{ENTITY} · 附件03 店铺券分摊（{len(COUPONS)}行）",
            notes=["口径：商家分摊额为店铺券中由商家承担部分，归集时以借方计入；券面值为客户实付减免总额。"],
            bold_last=True)
ws4 = wb.create_sheet("跨店满减分摊")
xfd_rows = [[x["disc_no"], x["order_no"], x["activity"], x["total"], x["mshare"],
             x["alloc_time"]] for x in CROSS]
write_table(ws4, 1, ["满减分摊单号", "订单号", "活动编号", "满减总额（元）", "商家分摊额（元）", "分摊时间"],
            xfd_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: DT_FMT},
            widths=[16, 16, 26, 14, 16, 18],
            title=f"{ENTITY} · 附件03 跨店满减分摊（{len(CROSS)}行）",
            notes=["口径：跨店满减总额为平台活动客户减免总额，商家分摊额为商家承担部分，归集时以借方计入。"],
            bold_last=True)
ws5 = wb.create_sheet("支付手续费")
fee_rows = [[f["fee_no"], f["pay_no"], f["rate"], f["amount"], f["fee_time"]] for f in FEES]
write_table(ws5, 1, ["手续费单号", "支付单号", "费率", "手续费金额（元）", "计费时间"],
            fee_rows, fmts={3: PCT2_FMT, 4: NUM2_FMT, 5: DT_FMT},
            widths=[16, 16, 10, 16, 18],
            title=f"{ENTITY} · 附件03 支付手续费（{len(FEES)}行）",
            notes=["口径：手续费=支付金额×通道费率（ROUND_HALF_UP）；个别支付流水缺手续费记录，归集时按同费率计提补齐。"],
            bold_last=True)
ws6 = wb.create_sheet("平台佣金")
com_rows = [[m["comm_no"], m["order_no"], m["rate"], m["amount"], m["comm_time"]]
            for m in COMMISSIONS]
write_table(ws6, 1, ["佣金单号", "订单号", "佣金率", "佣金金额（元）", "计提时间"],
            com_rows, fmts={3: PCT2_FMT, 4: NUM2_FMT, 5: DT_FMT},
            widths=[16, 16, 10, 16, 18],
            title=f"{ENTITY} · 附件03 平台佣金（{len(COMMISSIONS)}行）",
            notes=["口径：佣金=实付金额×平台佣金率（ROUND_HALF_UP）；按订单号关联平台归属，归集时以借方计入。"],
            bold_last=True)
ws7 = wb.create_sheet("运费")
fr_rows = [[f["freight_no"], f["order_no"], f["amount"], f["bearer"], f["freight_time"]]
           for f in FREIGHT]
write_table(ws7, 1, ["运费单号", "订单号", "运费金额（元）", "承担方", "费用时间"],
            fr_rows, fmts={3: NUM2_FMT, 5: DT_FMT}, widths=[16, 16, 14, 12, 18],
            title=f"{ENTITY} · 附件03 运费（{len(FREIGHT)}行，商家承担）",
            notes=["口径：本表仅收录商家承担运费；平台/客户承担运费不属于商家结算成本，不在归集范围。"],
            bold_last=True)
ws8 = wb.create_sheet("字段口径")
fld3 = [
    ["退款单号", "退款流水号，格式REF-阵地编码-序号；退款按订单号回链"],
    ["补贴单号", "平台补贴单号，格式SUB-阵地编码-序号；孤儿补贴订单号无法关联"],
    ["券分摊单号/店铺券号", "店铺券分摊记录号与券号；商家分摊额为商家承担部分"],
    ["满减分摊单号/活动编号", "跨店满减分摊记录号与平台活动号；商家分摊额为商家承担部分"],
    ["手续费单号/支付单号", "手续费记录号与对应支付单号；费率为通道费率"],
    ["佣金单号/订单号", "佣金记录号与订单号；佣金率为平台佣金率"],
    ["运费单号/承担方", "运费记录号与承担方；本表仅商家承担"],
    ["公共字段", "金额均为人民币元2位小数；时间均为2026-11经营期内"],
]
write_table(ws8, 1, ["字段", "口径说明"], fld3, widths=[22, 110],
            title=f"{ENTITY} · 附件03 退款与费用分摊流水字段口径")
wb.save(os.path.join(ATT, "附件03_退款补贴与费用分摊流水.xlsx"))
print("att03 done")

# ============================================================
# 十五、附件04 结算批次发票与资金到账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结算流水"
stl_head = ["结算批次号", "销售阵地", "归集期间", "结算订单数", "订单实收合计（元）",
            "退款合计（元）", "补贴合计（元）", "券分摊合计（元）", "满减分摊合计（元）",
            "手续费合计（元）", "佣金合计（元）", "运费合计（元）", "应结算金额（元）",
            "结算金额（元）", "结算时间", "结算状态"]
stl_rows = [[s["batch_no"], s["platform"], s["period"], s["order_cnt"],
             s["paid_total"], s["refund_total"], s["subsidy_total"], s["coupon_total"],
             s["cross_total"], s["fee_total"], s["comm_total"], s["freight_total"],
             s["settle_amount"], s["settle_amount"], s["settle_time"], s["status"]]
            for s in SETTLEMENTS.values()]
write_table(ws, 1, stl_head, stl_rows,
            fmts={5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
                  10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
                  15: DT_FMT},
            widths=[18, 8, 10, 10, 15, 14, 14, 14, 16, 15, 14, 14, 16, 16, 18, 14],
            title=f"{ENTITY} · 附件04 平台结算流水（{len(SETTLEMENTS)}个批次控制数）",
            notes=["口径：各合计列为平台结算单控制数；应结算金额=实收-退款+补贴-券分摊-满减分摊-手续费-佣金-运费；结算金额=应结算金额。"],
            bold_last=True)
ws2 = wb.create_sheet("结算批次")
bat_rows = [[b["batch_no"], b["platform"], b["period"], b["plan_date"], b["status"]]
            for b in BATCH_MASTER]
write_table(ws2, 1, ["批次号", "销售阵地", "归集期间", "计划结算日", "批次状态"],
            bat_rows, fmts={4: DATE_FMT}, widths=[18, 8, 10, 12, 12],
            title=f"{ENTITY} · 附件04 结算批次（{len(BATCH_MASTER)}批）",
            notes=["口径：每阵地一个结算批次，批次号=STL-阵地编码-202611；抖音批次T+7结算周期较长。"],
            bold_last=True)
ws3 = wb.create_sheet("资金到账记录")
arr_rows = [[a["arr_no"], a["batch_no"], a["account"], a["arr_time"], a["amount"],
             a["bank_ref"], a["status"]] for a in ARRIVALS]
write_table(ws3, 1, ["到账单号", "结算批次号", "到账账户", "到账时间", "到账金额（元）",
                     "银行流水号", "到账状态"],
            arr_rows, fmts={4: DT_FMT, 5: NUM2_FMT},
            widths=[16, 18, 30, 18, 15, 20, 10],
            title=f"{ENTITY} · 附件04 资金到账记录（{len(ARRIVALS)}行）",
            notes=["口径：到账金额应与对应结算批次结算金额一致；抖音批次归集基准日前未到账，无到账记录。"],
            bold_last=True)
ws4 = wb.create_sheet("发票状态")
inv_rows = [[v["inv_no"], v["order_no"], v["itype"], v["status"], v["amount"], v["inv_time"]]
            for v in INVOICES]
write_table(ws4, 1, ["发票号码", "订单号", "发票类型", "开票状态", "发票金额（元）", "开票时间"],
            inv_rows, fmts={5: NUM2_FMT, 6: DT_FMT},
            widths=[16, 16, 18, 20, 14, 18],
            title=f"{ENTITY} · 附件04 发票状态（{len(INVOICES)}条）",
            notes=["口径：发票按订单维度登记；全额退款订单发票红冲，部分退款订单开红字发票；未支付/已取消订单多为未开具。"],
            bold_last=True)
ws5 = wb.create_sheet("字段口径")
fld4 = [
    ["结算批次号", "平台结算批次号，格式STL-阵地编码-202611；每阵地一批"],
    ["结算订单数", "纳入该批次结算的有效支付订单数（不含支付缺失订单）"],
    ["各合计列", "平台结算单载明控制数，与附件02-03明细流水勾稽"],
    ["应结算金额", "实收-退款+补贴-券分摊-满减分摊-手续费-佣金-运费"],
    ["结算金额", "平台实际结算划转金额，本期=应结算金额"],
    ["到账单号/批次号", "资金到账记录与结算批次关联；孤儿到账批次号不属于本期"],
    ["发票号码/开票状态", "发票为订单属性数据，已开具/未开具/已红冲/无需开具"],
]
write_table(ws5, 1, ["字段", "口径说明"], fld4, widths=[18, 110],
            title=f"{ENTITY} · 附件04 结算批次发票与资金到账字段口径")
wb.save(os.path.join(ATT, "附件04_结算批次发票与资金到账.xlsx"))
print("att04 done")

# ============================================================
# 十六、附件05 归集口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "统一编号与字段"
num_rows = [
    ["订单号", "ORD-阵地编码-4位序号", "平台订单主键，跨表关联起点"],
    ["支付单号", "PAY-阵地编码-4位序号", "支付渠道流水号，关联订单号"],
    ["退款单号", "REF-阵地编码-4位序号", "退款流水号，关联订单号"],
    ["补贴单号", "SUB-阵地编码-4位序号", "平台补贴单号，关联订单号"],
    ["券/满减分摊单号", "CPN-/XFD-阵地编码-4位序号", "费用分摊记录号，关联订单号"],
    ["手续费单号", "FEE-阵地编码-4位序号", "手续费记录号，关联支付单号"],
    ["佣金单号", "COM-阵地编码-4位序号", "佣金记录号，关联订单号"],
    ["运费单号", "FRT-阵地编码-4位序号", "运费记录号，关联订单号"],
    ["结算批次号", "STL-阵地编码-202611", "结算批次主键，关联结算与到账"],
    ["到账单号", "ARR-阵地编码-4位序号", "资金到账记录号，关联结算批次号"],
    ["交易时间", "各流水发生时间", "归集期2026-11-01~11-30；结算/到账在12月"],
    ["币种", "人民币元CNY", "全部流水统一CNY"],
    ["借贷方向", "贷=增加商家可结算资金；借=减少", "订单实收/平台补贴为贷，其余为借"],
    ["金额口径", "人民币元2位小数", "Decimal+ROUND_HALF_UP"],
]
write_table(ws, 1, ["单据/字段", "编号规则或取值", "说明"], num_rows,
            widths=[18, 34, 70], title=f"{ENTITY} · 附件05 统一编号与字段口径",
            notes=["孤儿单号（ORD-*-9999、*-ORPH-*）为无法关联主数据的异常记录，用于未匹配判定。"])
ws2 = wb.create_sheet("费用科目")
subj_rows = [[t, TX_META[t][0], TX_META[t][1]] for t in TX_META]
write_table(ws2, 1, ["交易类型", "借贷方向", "费用科目"], subj_rows,
            widths=[16, 10, 44],
            title=f"{ENTITY} · 附件05 交易类型-借贷方向-费用科目对照",
            notes=["归集总账每笔流水按本表统一借贷方向与费用科目；结算划转/资金到账为结算环节重分类，不计入经营归集额。"])
ws3 = wb.create_sheet("归集处理规则")
rule_rows = [
    ["去重", "同一单据号+同金额+同交易时间+同阵地出现多行判为重复；保留首条，其余剔除并列入重复流水清单，不参与归集"],
    ["跨表关联", "支付/退款/补贴/券/满减/佣金/运费/发票按订单号关联订单表得阵地；手续费按支付单号关联支付表再回订单；结算/到账按结算批次号关联批次表"],
    ["缺失补齐", "支付流水缺手续费记录的，按该笔支付通道费率×实付金额ROUND_HALF_UP计提补齐，归集状态标记为计提补齐"],
    ["正负冲销", "退款、券分摊、满减分摊、手续费、佣金、商家运费以借方冲减；平台补贴以贷方增加；净影响=贷方金额-借方金额"],
    ["未匹配判定", "订单号/支付单号/批次号在主数据表不存在、退款对应订单无成功支付、批次无到账记录，均判未匹配并列入清单"],
    ["重复判定", "同单据号同额同时间多行判重复；重复行不参与归集，重复组列入重复流水清单"],
    ["待支付/已取消订单", "无支付流水属正常状态，不列未匹配；其订单金额不进入结算控制数"],
]
write_table(ws3, 1, ["处理环节", "规则口径"], rule_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 归集处理规则（去重/关联/补齐/冲销/判定）")
ws4 = wb.create_sheet("控制数校验")
chk_rows = [
    ["订单实收合计", "Σ订单实收（已归集+计提补齐，排除未匹配）按阵地汇总", "附件04结算流水-订单实收合计"],
    ["退款合计", "Σ退款（已归集）按阵地汇总", "附件04结算流水-退款合计"],
    ["补贴合计", "Σ平台补贴（已归集）按阵地汇总", "附件04结算流水-补贴合计"],
    ["券分摊合计", "Σ店铺券商家分摊额（已归集）按阵地汇总", "附件04结算流水-券分摊合计"],
    ["满减分摊合计", "Σ跨店满减商家分摊额（已归集）按阵地汇总", "附件04结算流水-满减分摊合计"],
    ["手续费合计", "Σ支付手续费（含计提补齐）按阵地汇总", "附件04结算流水-手续费合计"],
    ["佣金合计", "Σ平台佣金（已归集）按阵地汇总", "附件04结算流水-佣金合计"],
    ["运费合计", "Σ商家承担运费（已归集）按阵地汇总", "附件04结算流水-运费合计"],
    ["应结算金额", "实收-退款+补贴-券分摊-满减分摊-手续费-佣金-运费", "附件04结算流水-应结算金额"],
    ["资金到账", "Σ资金到账（已归集）按阵地汇总，应=结算金额", "附件04资金到账记录"],
    ["差异容差", "金额差异=0.00元（ROUND_HALF_UP后逐分核对）；计数差异=0", "任一差异非零即不闭合，回查明细"],
]
write_table(ws4, 1, ["校验项", "归集重算口径", "对照控制数"], chk_rows,
            widths=[16, 80, 50], title=f"{ENTITY} · 附件05 批次控制数校验口径")
ws5 = wb.create_sheet("异常判定")
exc_rows = [
    ["未匹配-孤儿流水", "关联键在主数据表不存在（如订单号ORD-*-9999）", "列入未匹配流水清单，金额不计入结算控制数，提交平台/渠道核实"],
    ["未匹配-支付缺失", "订单状态已支付但无支付流水", "列入未匹配清单，实收金额待渠道补单确认"],
    ["未匹配-退款无源", "退款对应订单无成功支付流水", "列入未匹配清单，暂停结算归集并核查退款真实性"],
    ["未匹配-到账缺失", "结算批次已生成但基准日前无到账记录", "列入未匹配清单，按结算周期跟进到账"],
    ["重复流水", "同单据号+同金额+同时间多行", "保留首条剔除其余，列入重复流水清单备查"],
    ["计提补齐", "支付流水缺手续费记录", "按通道费率×实付额ROUND_HALF_UP计提，标记计提补齐"],
    ["控制数差异", "归集重算与平台控制数差异≠0.00", "逐级回查对应流水层定位差异来源"],
]
write_table(ws5, 1, ["异常类型", "判定口径", "处置建议"], exc_rows,
            widths=[18, 70, 70], title=f"{ENTITY} · 附件05 未匹配/重复/差异判定规范")
wb.save(os.path.join(ATT, "附件05_归集口径与判定规范.xlsx"))
print("att05 done")
print("ALL ATTACHMENTS DONE")

# ============================================================
# 十七、交付物：平台商家交易流水归集底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
DELIV_DIR = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV_DIR, exist_ok=True)

wb = openpyxl.Workbook()
ws_led = wb.active
ws_led.title = "交易流水总账"
ws_unm = wb.create_sheet("未匹配流水清单")
ws_dup = wb.create_sheet("重复流水清单")
ws_chk = wb.create_sheet("批次控制数校验")
ws_rep = wb.create_sheet("结算归集完整性报告")
ws_adv = wb.create_sheet("归集报告与建议")

LED = "'交易流水总账'"
D_FIRST, D_LAST = 4, 4 + N_FLOWS - 1                      # 4..402
RL = lambda col: f"{LED}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet1 交易流水总账 ----
led_head = ["交易流水号", "源单据类型", "源单据号", "关联单号", "销售阵地", "支付通道",
            "交易类型", "借贷方向", "费用科目", "金额（元）", "交易时间", "币种",
            "归集状态", "备注", "净影响额（元）"]
for ccol, h in enumerate(led_head, 1):
    put(ws_led, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_led.cell(row=1, column=1,
            value=f"{ENTITY} · 标准化商家交易流水总账（{N_FLOWS}笔，去重后全量归集）").font = TITLE_FONT
ws_led.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(led_head))
for i, f in enumerate(FLOWS, D_FIRST):
    net = f["amount"] if f["direction"] == "贷" else -f["amount"]
    vals = [f["gl"], f["doc_type"], f["doc_no"], f["link_no"], f["platform"], f["channel"],
            f["tx_type"], f["direction"], f["subject"], f["amount"], f["tx_time"],
            f["currency"], f["status"], f["remark"],
            (f'=IF(H{i}="贷",J{i},-J{i})', net)]
    fmts = {10: NUM2_FMT, 11: DT_FMT, 15: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_led, i, col, val, fmt=fmts.get(col))
autowidth(ws_led, [11, 11, 15, 15, 9, 11, 13, 9, 32, 13, 17, 7, 10, 52, 14])
wrap_all(ws_led)
print("ledger sheet done:", N_FLOWS, "rows")

# ---- Sheet2 未匹配流水清单 ----
unm_head = ["序号", "异常类型", "源单据号", "关联单号", "销售阵地", "支付通道",
            "金额口径", "金额（元）", "交易时间", "异常说明", "处理建议"]
for ccol, h in enumerate(unm_head, 1):
    put(ws_unm, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_unm.cell(row=1, column=1,
            value=f"{ENTITY} · 未匹配流水清单（{len(UNMATCHED_ITEMS)}项）").font = TITLE_FONT
ws_unm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(unm_head))
ADVICE = {
    "孤儿支付": "提交支付渠道核实订单归属，确认后补录订单或冲正",
    "孤儿退款": "提交退款渠道核实退款真实性，确认无效则冲正",
    "退款无源": "暂停该笔退款结算，核查订单支付状态后决定是否纳入",
    "孤儿补贴": "联系平台运营核实补贴归属订单",
    "孤儿到账": "核对银行流水与批次台账，确认是否上期重复到账",
    "支付缺失": "向支付渠道调取该订单实付流水，补齐后重新归集",
    "到账缺失": "按抖音T+7结算周期跟进，到账后补登到账记录并复核",
}
for i, u in enumerate(UNMATCHED_ITEMS, 4):
    kind_short = u["kind"]
    advice = ("列入未匹配清单，金额不计入结算控制数" if "流水" in kind_short
              else ADVICE.get(kind_short, "核实后处理"))
    vals = [i - 3, u["kind"], u["doc"], u["link"], u["platform"], u["channel"],
            u["basis"], u["amount"], u["time"], u["reason"], advice]
    for col, val in enumerate(vals, 1):
        put(ws_unm, i, col, val, fmt=NUM2_FMT if col == 8 else (DT_FMT if col == 9 else None))
autowidth(ws_unm, [6, 10, 16, 16, 9, 11, 18, 14, 17, 60, 46])
wrap_all(ws_unm)
print("unmatched sheet done:", len(UNMATCHED_ITEMS))

# ---- Sheet3 重复流水清单 ----
dup_head = ["重复组号", "源单据类型", "源单据号", "关联单号", "销售阵地",
            "重复次数", "涉及金额（元）", "交易时间", "处理方式", "说明"]
for ccol, h in enumerate(dup_head, 1):
    put(ws_dup, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dup.cell(row=1, column=1,
            value=f"{ENTITY} · 重复流水清单（{len(DUP_GROUPS)}组）").font = TITLE_FONT
ws_dup.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dup_head))
for i, g in enumerate(DUP_GROUPS, 4):
    vals = [f"RPT-{i - 3:02d}", g["doc_type"], g["doc_no"], g["link"], g["platform"],
            g["rows"], g["amount"], g["time"],
            "保留首条，剔除重复行不参与归集",
            "同单据号+同金额+同交易时间+同阵地多行，判为重复推送"]
    for col, val in enumerate(vals, 1):
        put(ws_dup, i, col, val, fmt=NUM2_FMT if col == 7 else (DT_FMT if col == 8 else None))
autowidth(ws_dup, [9, 11, 15, 15, 9, 9, 14, 17, 30, 50])
wrap_all(ws_dup)
print("dup sheet done:", len(DUP_GROUPS))

# ---- Sheet4 批次控制数校验 ----
chk_head = ["销售阵地", "校验项", "归集重算值（元）", "批次控制数（元）", "差异（元）", "判定"]
for ccol, h in enumerate(chk_head, 1):
    put(ws_chk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chk.cell(row=1, column=1,
            value=f"{ENTITY} · 批次控制数校验（5阵地×10项=50项勾稽）").font = TITLE_FONT
ws_chk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chk_head))

CHECK_TXT = ["订单实收合计", "退款合计", "补贴合计", "券分摊合计", "满减分摊合计",
             "手续费合计", "佣金合计", "运费合计", "应结算金额（重算）", "资金到账合计"]
CHECK_TX = ["订单实收", "退款", "平台补贴", "店铺券分摊", "跨店满减分摊",
            "支付手续费", "平台佣金", "运费"]
CHK_CTRL_KEYS = ["paid_total", "refund_total", "subsidy_total", "coupon_total",
                 "cross_total", "fee_total", "comm_total", "freight_total"]
AGG_KEYS = ["paid", "refund", "subsidy", "coupon", "cross", "fee", "comm", "freight"]

ARR_BY_PLAT = defaultdict(Decimal)
for a in ARRIVALS:
    if not a.get("_orphan"):
        ARR_BY_PLAT[BATCH_BY_NO[a["batch_no"]]["platform"]] += a["amount"]

CHK_LAST = 3
for pi, c in enumerate(PLAT_CODES):
    s = SETTLEMENTS[c]
    br = 4 + pi * 10
    CHK_LAST = br + 9
    for k in range(8):
        r = br + k
        tx = CHECK_TX[k]
        f_sum = (f"=SUMIFS({RL('J')},{RL('E')},$A{r},{RL('G')},\"{tx}\","
                 f"{RL('M')},\"<>未匹配\")")
        put(ws_chk, r, 1, c)
        put(ws_chk, r, 2, CHECK_TXT[k])
        put(ws_chk, r, 3, (f_sum, AGG[c][AGG_KEYS[k]]), fmt=NUM2_FMT)
        put(ws_chk, r, 4, s[CHK_CTRL_KEYS[k]], fmt=NUM2_FMT)
        put(ws_chk, r, 5, (f"=ROUND(C{r}-D{r},2)", q2(AGG[c][AGG_KEYS[k]] - s[CHK_CTRL_KEYS[k]])),
            fmt=NUM2_FMT)
        put(ws_chk, r, 6, (f'=IF(E{r}=0,"一致","不一致")', "一致"))
    # 应结算金额（重算）= 实收-退款+补贴-券-满减-手续费-佣金-运费
    r = br + 8
    f_settle = (f"=ROUND(C{br}-C{br+1}+C{br+2}-C{br+3}-C{br+4}-C{br+5}-C{br+6}-C{br+7},2)")
    put(ws_chk, r, 1, c)
    put(ws_chk, r, 2, CHECK_TXT[8])
    put(ws_chk, r, 3, (f_settle, s["settle_amount"]), fmt=NUM2_FMT)
    put(ws_chk, r, 4, s["settle_amount"], fmt=NUM2_FMT)
    put(ws_chk, r, 5, (f"=ROUND(C{r}-D{r},2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws_chk, r, 6, (f'=IF(E{r}=0,"一致","不一致")', "一致"))
    # 资金到账合计
    r = br + 9
    arr_sum = ARR_BY_PLAT[c]
    f_arr = (f"=SUMIFS({RL('J')},{RL('E')},$A{r},{RL('G')},\"资金到账\","
             f"{RL('M')},\"<>未匹配\")")
    put(ws_chk, r, 1, c)
    put(ws_chk, r, 2, CHECK_TXT[9])
    put(ws_chk, r, 3, (f_arr, arr_sum), fmt=NUM2_FMT)
    put(ws_chk, r, 4, s["settle_amount"], fmt=NUM2_FMT)
    put(ws_chk, r, 5, (f"=ROUND(C{r}-D{r},2)", q2(arr_sum - s["settle_amount"])), fmt=NUM2_FMT)
    verdict = "到账一致" if arr_sum == s["settle_amount"] else "待到账"
    put(ws_chk, r, 6, (f'=IF(E{r}=0,"到账一致",IF(C{r}=0,"待到账-结算周期未至","到账不一致"))',
                       verdict))
autowidth(ws_chk, [9, 20, 16, 16, 12, 20])
wrap_all(ws_chk)
print("check sheet done")

# ---- Sheet5 结算归集完整性报告 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 结算归集完整性报告（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(row=3, column=1, value="一、流水计数桥接（输入行数 = 归集计入 - 计提补齐 + 重复剔除 + 未匹配）").font = Font(bold=True, size=11)
bridge_head = ["源表", "输入行数", "归集计入", "其中计提补齐", "重复剔除", "未匹配", "闭合差异", "判定"]
for ccol, h in enumerate(bridge_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
BRIDGE = [
    ("支付单", len(PAYMENTS), 2),
    ("退款单", len(REFUNDS), 1),
    ("补贴单", len(SUBSIDIES), 0),
    ("券分摊单", len(COUPONS), 0),
    ("满减分摊单", len(CROSS), 0),
    ("手续费单", len(FEES), 0),
    ("佣金单", len(COMMISSIONS), 0),
    ("运费单", len(FREIGHT), 0),
    ("结算单", len(SETTLEMENTS), 0),
    ("到账单", len(ARRIVALS), 0),
]
BR_FIRST = 5
for i, (dt, nin, ndup) in enumerate(BRIDGE):
    r = BR_FIRST + i
    put(ws, r, 1, dt)
    put(ws, r, 2, nin, fmt=INT_FMT)
    put(ws, r, 3, (f'=COUNTIFS({RL("B")},"{dt}",{RL("M")},"<>未匹配")',
                   sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] != "未匹配")),
        fmt=INT_FMT)
    put(ws, r, 4, (f'=COUNTIFS({RL("B")},"{dt}",{RL("M")},"计提补齐")',
                   sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] == "计提补齐")),
        fmt=INT_FMT)
    put(ws, r, 5, ndup, fmt=INT_FMT)
    put(ws, r, 6, (f'=COUNTIFS({RL("B")},"{dt}",{RL("M")},"未匹配")',
                   sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] == "未匹配")),
        fmt=INT_FMT)
    put(ws, r, 7, (f"=B{r}-(C{r}-D{r})-E{r}-F{r}",
                   nin - (sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] != "未匹配")
                          - sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] == "计提补齐"))
                   - ndup
                   - sum(1 for f in FLOWS if f["doc_type"] == dt and f["status"] == "未匹配")),
        fmt=INT_FMT)
    put(ws, r, 8, (f'=IF(G{r}=0,"闭合","不闭合")', "闭合"))
BR_LAST = BR_FIRST + len(BRIDGE) - 1
br = BR_LAST + 1
_tot_in = sum(b[1] for b in BRIDGE)
_tot_in_ledger = sum(1 for f in FLOWS if f["status"] != "未匹配")
_tot_accrued = sum(1 for f in FLOWS if f["status"] == "计提补齐")
_tot_dup = sum(b[2] for b in BRIDGE)
_tot_unm = sum(1 for f in FLOWS if f["status"] == "未匹配")
_tot_diff = _tot_in - (_tot_in_ledger - _tot_accrued) - _tot_dup - _tot_unm
put(ws, br, 1, "合计", bold=True)
for col, (f, cache) in [(2, (f"=SUM(B{BR_FIRST}:B{BR_LAST})", _tot_in)),
                        (3, (f"=SUM(C{BR_FIRST}:C{BR_LAST})", _tot_in_ledger)),
                        (4, (f"=SUM(D{BR_FIRST}:D{BR_LAST})", _tot_accrued)),
                        (5, (f"=SUM(E{BR_FIRST}:E{BR_LAST})", _tot_dup)),
                        (6, (f"=SUM(F{BR_FIRST}:F{BR_LAST})", _tot_unm)),
                        (7, (f"=SUM(G{BR_FIRST}:G{BR_LAST})", _tot_diff))]:
    put(ws, br, col, (f, cache), fmt=INT_FMT, bold=True)
assert _tot_diff == 0, _tot_diff
put(ws, br, 8, (f'=IF(G{br}=0,"全部闭合","存在差异")', "全部闭合"), bold=True)
ws.cell(row=br + 2, column=1,
        value="注：订单流水120条为主数据、发票状态120条为订单属性数据、结算批次5条为批次主数据，不产生总账流水行；"
              "其中订单覆盖=已支付105（有效支付101+支付缺失4）+待支付8+已取消7。").font = NOTE_FONT
ws.merge_cells(start_row=br + 2, start_column=1, end_row=br + 2, end_column=8)

# 二、金额勾稽汇总
r0 = br + 4
ws.cell(row=r0, column=1, value="二、批次金额勾稽汇总（归集重算 vs 平台控制数 vs 资金到账）").font = Font(bold=True, size=11)
amt_head = ["销售阵地", "应结算重算（元）", "结算控制数（元）", "到账金额（元）", "到账差异（元）", "勾稽判定"]
for ccol, h in enumerate(amt_head, 1):
    put(ws, r0 + 1, ccol, h, bold=True, fill=HDR_FILL)
AMT_FIRST = r0 + 2
for pi, c in enumerate(PLAT_CODES):
    r = AMT_FIRST + pi
    brk = 4 + pi * 10
    s = SETTLEMENTS[c]
    put(ws, r, 1, c)
    put(ws, r, 2, (f"='批次控制数校验'!C{brk + 8}", s["settle_amount"]), fmt=NUM2_FMT)
    put(ws, r, 3, (f"='批次控制数校验'!D{brk + 8}", s["settle_amount"]), fmt=NUM2_FMT)
    put(ws, r, 4, (f"='批次控制数校验'!C{brk + 9}", ARR_BY_PLAT[c]), fmt=NUM2_FMT)
    put(ws, r, 5, (f"='批次控制数校验'!E{brk + 9}", q2(ARR_BY_PLAT[c] - s["settle_amount"])), fmt=NUM2_FMT)
    verdict = "到账一致" if ARR_BY_PLAT[c] == s["settle_amount"] else "待到账"
    put(ws, r, 6, (f"='批次控制数校验'!F{brk + 9}", verdict))
AMT_LAST = AMT_FIRST + len(PLAT_CODES) - 1
ar = AMT_LAST + 1
put(ws, ar, 1, "合计", bold=True)
for col, cache in [(2, q2(sum(SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES))),
                   (3, q2(sum(SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES))),
                   (4, q2(sum(ARR_BY_PLAT[c] for c in PLAT_CODES))),
                   (5, q2(sum(ARR_BY_PLAT[c] - SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES)))]:
    put(ws, ar, col, (f"=SUM({get_column_letter(col)}{AMT_FIRST}:{get_column_letter(col)}{AMT_LAST})",
                      cache), fmt=NUM2_FMT, bold=True)
put(ws, ar, 6, (f'=IF(E{ar}=0,"全部到账一致","存在待到账")',
                "存在待到账" if any(ARR_BY_PLAT[c] != SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES)
                else "全部到账一致"), bold=True)

# 三、阵地×通道覆盖矩阵
r1 = ar + 3
ws.cell(row=r1, column=1, value="三、阵地×支付通道覆盖矩阵（有效订单实收笔数）").font = Font(bold=True, size=11)
cov_head = ["销售阵地"] + [CH_BY_CODE[c][1] for c in CH_CODES] + ["合计"]
for ccol, h in enumerate(cov_head, 1):
    put(ws, r1 + 1, ccol, h, bold=True, fill=HDR_FILL)
COV_FIRST = r1 + 2
# 预计算阵地×通道有效支付笔数
cov_cnt = {(p, ch): 0 for p in PLAT_CODES for ch in CH_CODES}
for f in FLOWS:
    if f["doc_type"] == "支付单" and f["status"] != "未匹配":
        o = ORDER_BY_NO.get(f["link_no"])
        if o:
            cov_cnt[(o["platform"], f["channel"])] += 1
for pi, p in enumerate(PLAT_CODES):
    r = COV_FIRST + pi
    put(ws, r, 1, p)
    for ci, ch in enumerate(CH_CODES):
        col = 2 + ci
        put(ws, r, col, (f'=COUNTIFS({RL("E")},$A{r},{RL("F")},"{ch}",'
                         f'{RL("G")},"订单实收",{RL("M")},"<>未匹配")',
                         cov_cnt[(p, ch)]), fmt=INT_FMT)
    put(ws, r, 7, (f"=SUM(B{r}:F{r})", sum(cov_cnt[(p, ch)] for ch in CH_CODES)), fmt=INT_FMT, bold=True)
COV_LAST = COV_FIRST + len(PLAT_CODES) - 1
cr = COV_LAST + 1
put(ws, cr, 1, "合计", bold=True)
for ci in range(5):
    col = 2 + ci
    letter = get_column_letter(col)
    put(ws, cr, col, (f"=SUM({letter}{COV_FIRST}:{letter}{COV_LAST})",
                      sum(cov_cnt[(p, CH_CODES[ci])] for p in PLAT_CODES)), fmt=INT_FMT, bold=True)
put(ws, cr, 7, (f"=SUM(G{COV_FIRST}:G{COV_LAST})", sum(cov_cnt.values())), fmt=INT_FMT, bold=True)

# 四、订单与发票覆盖
r2 = cr + 3
ws.cell(row=r2, column=1, value="四、订单与发票覆盖").font = Font(bold=True, size=11)
inv_stats = defaultdict(int)
for v in INVOICES:
    inv_stats[v["status"]] += 1
issued = sum(v for k, v in inv_stats.items() if k.startswith("已开具"))
total_inv = len(INVOICES)
cover_lines = [
    f"订单覆盖：共{len(ORDERS)}笔 = 已支付{len(PAID_STATUS)}（有效支付{len(VALID_PAID)}+支付缺失{len(MISSING_SET)}）"
    f"+ 待支付{len(PENDING_ORDERS)} + 已取消{len(CANCELLED_ORDERS)}；未支付订单不产生结算流水。",
    f"发票覆盖：共{total_inv}条 = 已开具{issued} + 未开具{inv_stats.get('未开具', 0)}"
    f" + 已红冲{inv_stats.get('已红冲', 0)} + 红字发票已开{inv_stats.get('已开具（红字发票已开）', 0)}"
    f" + 无需开具{inv_stats.get('无需开具（个人抬头）', 0)}；发票为订单属性数据，不产生总账流水行。",
    f"阵地×通道：5阵地×5通道共25组合，本期有效支付覆盖{sum(1 for v in cov_cnt.values() if v > 0)}个组合，"
    f"有效支付合计{sum(cov_cnt.values())}笔。",
]
for i, line in enumerate(cover_lines):
    c = ws.cell(row=r2 + 1 + i, column=1, value=line)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r2 + 1 + i, start_column=1, end_row=r2 + 1 + i, end_column=8)

# 五、结论
r3 = r2 + 1 + len(cover_lines) + 1
ws.cell(row=r3, column=1, value="五、归集结论").font = Font(bold=True, size=11)
concl = (
    f"本期归集{N_FLOWS}笔标准化商家交易流水：已归集{N_FLOWS - N_UNMATCHED - N_ACCRUED}笔、"
    f"计提补齐{N_ACCRUED}笔、未匹配{N_UNMATCHED}笔；剔除重复{len(PAY_DUP_ROWS) + len(REF_DUP_ROWS)}行"
    f"（{len(DUP_GROUPS)}组）。10类输入流水计数桥接全部闭合，闭合差异均为0。"
    f"5个结算批次控制数勾稽：应结算金额合计{q2(sum(SETTLEMENTS[c]['settle_amount'] for c in PLAT_CODES))}元，"
    f"其中4批已到账一致，抖音批次{SETTLEMENTS['DY']['settle_amount']}元待到账（T+7周期未至），"
    f"另有1笔孤儿到账已剔除。结算归集完整性报告可作为月度商家结算归集的可信底稿。")
c = ws.cell(row=r3 + 1, column=1, value=concl)
c.alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(start_row=r3 + 1, start_column=1, end_row=r3 + 1, end_column=8)
ws.row_dimensions[r3 + 1].height = 90
autowidth(ws, [10, 14, 14, 14, 13, 13, 13, 13])
wrap_all(ws)
print("report sheet done")

# ---- Sheet6 归集报告与建议 ----
ws = ws_adv
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 平台商家交易流水归集报告（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

_tot_paid = q2(sum(AGG[c]["paid"] for c in PLAT_CODES))
_tot_refund = q2(sum(AGG[c]["refund"] for c in PLAT_CODES))
_tot_sub = q2(sum(AGG[c]["subsidy"] for c in PLAT_CODES))
_tot_cpn = q2(sum(AGG[c]["coupon"] for c in PLAT_CODES))
_tot_xfd = q2(sum(AGG[c]["cross"] for c in PLAT_CODES))
_tot_fee = q2(sum(AGG[c]["fee"] for c in PLAT_CODES))
_tot_com = q2(sum(AGG[c]["comm"] for c in PLAT_CODES))
_tot_frt = q2(sum(AGG[c]["freight"] for c in PLAT_CODES))
_tot_settle = q2(sum(SETTLEMENTS[c]["settle_amount"] for c in PLAT_CODES))
_tot_arr = q2(sum(ARR_BY_PLAT[c] for c in PLAT_CODES))
_cov_combos = sum(1 for v in cov_cnt.values() if v > 0)
_dy_settle = SETTLEMENTS["DY"]["settle_amount"]

rep_lines = [
    ("一、归集范围与口径",
     f"本次归集覆盖{len(PLAT_CODES)}个销售阵地（天猫/京东/抖音/小程序/小红书）与"
     f"{len(CH_CODES)}类支付通道（支付宝/微信支付/京东支付/抖音支付/银联云闪付），"
     f"归集期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天，"
     f"归集基准日{BASELINE_DATE.isoformat()}。输入13类流水：订单{len(ORDERS)}笔、支付{len(PAYMENTS)}行、"
     f"退款{len(REFUNDS)}行、结算{len(SETTLEMENTS)}批、补贴{len(SUBSIDIES)}行、券分摊{len(COUPONS)}行、"
     f"满减分摊{len(CROSS)}行、手续费{len(FEES)}行、佣金{len(COMMISSIONS)}行、运费{len(FREIGHT)}行、"
     f"发票{len(INVOICES)}条、批次{len(BATCH_MASTER)}条、到账{len(ARRIVALS)}行。"),
    ("二、归集执行结果",
     f"去重：剔除重复{len(PAY_DUP_ROWS) + len(REF_DUP_ROWS)}行（{len(DUP_GROUPS)}组，支付单2组+退款单1组），"
     f"重复组详见重复流水清单。跨表关联：支付/退款/补贴/券/满减/佣金/运费/发票按订单号回链阵地，"
     f"手续费按支付单号回链，结算/到账按批次号回链。缺失补齐：3笔支付缺手续费记录，"
     f"按通道费率×实付金额ROUND_HALF_UP计提补齐（合计{_tot_fee - q2(sum(f['amount'] for f in FEES))}元）。"
     f"正负冲销：订单实收{_tot_paid}元与平台补贴{_tot_sub}元为贷方，退款{_tot_refund}元、"
     f"券分摊{_tot_cpn}元、满减分摊{_tot_xfd}元、手续费{_tot_fee}元、佣金{_tot_com}元、"
     f"商家运费{_tot_frt}元为借方冲减。"),
    ("三、未匹配与异常",
     f"未匹配{len(UNMATCHED_ITEMS)}项：孤儿支付1笔（PAY-ORPH-0001，528.00元）、孤儿退款1笔（REF-ORPH-0001，199.00元）、"
     f"退款无源1笔（待支付订单退款159.00元）、孤儿补贴1笔（SUB-ORPH-0001，300.00元）、"
     f"支付缺失4笔（已支付订单无支付流水，订单金额待渠道确认）、"
     f"到账缺失1项（抖音批次应结{_dy_settle}元，T+7周期未至）、孤儿到账1笔（ARR-ORPH-0001，76,432.18元，上期批次）。"
     f"未匹配流水金额不计入结算控制数，已列入未匹配流水清单待核实。"),
    ("四、批次控制数校验",
     f"5个结算批次×10项勾稽共50项：订单实收、退款、补贴、券分摊、满减分摊、手续费、佣金、运费8项明细"
     f"及应结算金额、资金到账2项合计，归集重算与平台控制数差异全部=0.00元。"
     f"应结算金额合计{_tot_settle}元=实收{_tot_paid}-退款{_tot_refund}+补贴{_tot_sub}"
     f"-券{_tot_cpn}-满减{_tot_xfd}-手续费{_tot_fee}-佣金{_tot_com}-运费{_tot_frt}。"
     f"到账核对：4批到账金额与结算金额一致，抖音批次{_dy_settle}元待到账。"),
    ("五、归集完整性",
     f"10类输入流水计数桥接全部闭合：支付104=归集101+未匹配1+重复2；退款20=归集17+未匹配2+重复1；"
     f"补贴15=归集14+未匹配1；券{len(COUPONS)}、满减{len(CROSS)}、佣金{len(COMMISSIONS)}、运费{len(FREIGHT)}行全部归集；"
     f"手续费98行归集+3笔计提补齐=101；结算5批、到账5行（4归集+1未匹配）全部闭合。"
     f"阵地×通道覆盖{_cov_combos}/25组合，有效支付{sum(cov_cnt.values())}笔。"),
    ("六、整改建议",
     "1. 4笔已支付订单缺支付流水，提交支付渠道调取实付凭证，补齐后重跑归集。\n"
     "2. 孤儿支付/退款/补贴/到账4笔提交对应平台或渠道核实归属，确认前不计入结算。\n"
     "3. 抖音批次按T+7周期跟进到账，到账后补登并复核差异。\n"
     "4. 3笔手续费计提补齐建议推动支付渠道侧补齐手续费明细推送，降低人工计提。\n"
     "5. 建立单据号+金额+时间三要素去重前置校验，避免重复推送进入归集链路。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report&advice sheet done")

# ============================================================
# 十八、保存交付物并做语义复核
# ============================================================
deliv_path = os.path.join(DELIV_DIR, "棉朵BloomBaby_平台商家交易流水归集底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_l2 = wb2["交易流水总账"]
ws_u2 = wb2["未匹配流水清单"]
ws_d2 = wb2["重复流水清单"]
ws_c2 = wb2["批次控制数校验"]
ws_r2 = wb2["结算归集完整性报告"]
ws_vl = wbv["交易流水总账"]
ws_vc = wbv["批次控制数校验"]
ws_vr = wbv["结算归集完整性报告"]
ws_va = wbv["归集报告与建议"]

errors = []
# 1) 总账行数；已匹配经营类流水净影响合计=应结算合计（贷-借）
OP_TYPES = {"订单实收", "平台补贴", "退款", "店铺券分摊", "跨店满减分摊",
            "支付手续费", "平台佣金", "运费"}
n_led = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_l2.cell(row=i, column=1).value)
if n_led != N_FLOWS:
    errors.append(f"总账行数 {n_led} != {N_FLOWS}")
sum_op_net = sum(D(ws_vl.cell(row=i, column=15).value or 0) for i in range(D_FIRST, D_LAST + 1)
                 if ws_l2.cell(row=i, column=7).value in OP_TYPES
                 and ws_l2.cell(row=i, column=13).value != "未匹配")
if abs(sum_op_net - _tot_settle) > Decimal("0.005"):
    errors.append(f"经营类净影响合计 {sum_op_net} != 应结算 {_tot_settle}")
# 2) 未匹配/重复清单行数
n_unm = sum(1 for i in range(4, 4 + len(UNMATCHED_ITEMS)) if ws_u2.cell(row=i, column=1).value)
if n_unm != len(UNMATCHED_ITEMS):
    errors.append(f"未匹配清单 {n_unm} != {len(UNMATCHED_ITEMS)}")
n_dup = sum(1 for i in range(4, 4 + len(DUP_GROUPS)) if ws_d2.cell(row=i, column=1).value)
if n_dup != len(DUP_GROUPS):
    errors.append(f"重复清单 {n_dup} != {len(DUP_GROUPS)}")
# 3) 校验表：50项中49项差异=0，DY到账差异=-settle
for i in range(4, CHK_LAST + 1):
    diff = ws_vc.cell(row=i, column=5).value
    verdict = ws_vc.cell(row=i, column=6).value
    if i % 10 == 3 and PLAT_CODES[(i - 4) // 10] == "DY":
        continue  # DY到账行单独判
    if diff is None or abs(D(diff)) > Decimal("0.005"):
        errors.append(f"校验表行{i}差异非零: {diff}")
        break
# DY到账行差异=-settle
dy_row = 4 + PLAT_CODES.index("DY") * 10 + 9
if abs(D(ws_vc.cell(row=dy_row, column=5).value) + SETTLEMENTS["DY"]["settle_amount"]) > Decimal("0.005"):
    errors.append("DY到账差异 != -settle_amount")
# 4) 报告表桥接合计差异=0
br_total_row = BR_LAST + 1
if abs(D(ws_vr.cell(row=br_total_row, column=7).value or 0)) > Decimal("0.005"):
    errors.append(f"桥接合计差异非零: {ws_vr.cell(row=br_total_row, column=7).value}")
# 5) 报告表金额合计=应结算合计
if abs(D(ws_vr.cell(row=AMT_LAST + 1, column=2).value) - _tot_settle) > Decimal("0.005"):
    errors.append("报告应结算合计与总额不符")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十九、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "baseline_date": BASELINE_DATE.isoformat(),
    "scale": {
        "platforms": len(PLAT_CODES),
        "channels": len(CH_CODES),
        "orders": len(ORDERS),
        "orders_paid_status": len(PAID_STATUS),
        "orders_valid_paid": len(VALID_PAID),
        "orders_missing_payment": len(MISSING_SET),
        "orders_pending": len(PENDING_ORDERS),
        "orders_cancelled": len(CANCELLED_ORDERS),
        "payment_rows": len(PAYMENTS),
        "payment_valid": len(VALID_PAY_LIST),
        "payment_dup_rows": len(PAY_DUP_ROWS),
        "payment_orphan": len(ORPHAN_PAYS),
        "refund_rows": len(REFUNDS),
        "refund_valid": len(VALID_REF_LIST),
        "refund_dup_rows": len(REF_DUP_ROWS),
        "subsidy_rows": len(SUBSIDIES),
        "subsidy_valid": len(VALID_SUBS),
        "coupon_rows": len(COUPONS),
        "cross_rows": len(CROSS),
        "fee_rows": len(FEES),
        "fee_accrued": len(FEE_ACCRUED),
        "commission_rows": len(COMMISSIONS),
        "freight_rows": len(FREIGHT),
        "invoice_rows": len(INVOICES),
        "settlement_batches": len(SETTLEMENTS),
        "arrival_rows": len(ARRIVALS),
        "ledger_flows": N_FLOWS,
        "unmatched_items": len(UNMATCHED_ITEMS),
        "unmatched_in_ledger": N_UNMATCHED,
        "accrued_in_ledger": N_ACCRUED,
        "dup_groups": len(DUP_GROUPS),
        "dup_rows_removed": len(PAY_DUP_ROWS) + len(REF_DUP_ROWS),
    },
    "amounts": {
        "total_paid": float(_tot_paid),
        "total_refund": float(_tot_refund),
        "total_subsidy": float(_tot_sub),
        "total_coupon_mshare": float(_tot_cpn),
        "total_cross_mshare": float(_tot_xfd),
        "total_fee": float(_tot_fee),
        "total_commission": float(_tot_com),
        "total_freight": float(_tot_frt),
        "total_settle": float(_tot_settle),
        "total_arrival": float(_tot_arr),
        "per_platform": {c: {
            "paid": float(AGG[c]["paid"]), "refund": float(AGG[c]["refund"]),
            "subsidy": float(AGG[c]["subsidy"]), "coupon": float(AGG[c]["coupon"]),
            "cross": float(AGG[c]["cross"]), "fee": float(AGG[c]["fee"]),
            "comm": float(AGG[c]["comm"]), "freight": float(AGG[c]["freight"]),
            "settle": float(SETTLEMENTS[c]["settle_amount"]),
            "arrival": float(ARR_BY_PLAT[c]),
        } for c in PLAT_CODES},
    },
    "coverage": {
        "platform_channel_combos_active": _cov_combos,
        "valid_payments": sum(cov_cnt.values()),
        "channel_payment_counts": {CH_BY_CODE[ch][1]: sum(cov_cnt[(p, ch)] for p in PLAT_CODES)
                                   for ch in CH_CODES},
        "invoice_status": dict(inv_stats),
    },
    "attachments": [
        "附件01_平台商家结算归集任务总账.xlsx",
        "附件02_平台订单与支付流水台账.xlsx",
        "附件03_退款补贴与费用分摊流水.xlsx",
        "附件04_结算批次发票与资金到账.xlsx",
        "附件05_归集口径与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_平台商家交易流水归集底稿.xlsx",
    "assertions": {
        "orders_eq_120": len(ORDERS) == 120,
        "paid_status_eq_105": len(PAID_STATUS) == 105,
        "valid_paid_eq_101": len(VALID_PAID) == 101,
        "missing_payment_eq_4": len(MISSING_SET) == 4,
        "pending_eq_8": len(PENDING_ORDERS) == 8,
        "cancelled_eq_7": len(CANCELLED_ORDERS) == 7,
        "payment_rows_eq_104": len(PAYMENTS) == 104,
        "payment_valid_eq_101": len(VALID_PAY_LIST) == 101,
        "payment_dups_eq_2": len(PAY_DUP_ROWS) == 2,
        "payment_orphan_eq_1": len(ORPHAN_PAYS) == 1,
        "refund_rows_eq_20": len(REFUNDS) == 20,
        "refund_valid_eq_17": len(VALID_REF_LIST) == 17,
        "refund_dup_eq_1": len(REF_DUP_ROWS) == 1,
        "subsidy_rows_eq_15": len(SUBSIDIES) == 15,
        "subsidy_valid_eq_14": len(VALID_SUBS) == 14,
        "fee_rows_eq_98": len(FEES) == 98,
        "fee_accrued_eq_3": len(FEE_ACCRUED) == 3,
        "commission_rows_eq_101": len(COMMISSIONS) == 101,
        "invoice_rows_eq_120": len(INVOICES) == 120,
        "settle_batches_eq_5": len(SETTLEMENTS) == 5,
        "arrival_rows_eq_5": len(ARRIVALS) == 5,
        "ledger_flows_eq_399": N_FLOWS == 399,
        "unmatched_items_eq_10": len(UNMATCHED_ITEMS) == 10,
        "unmatched_in_ledger_eq_5": N_UNMATCHED == 5,
        "accrued_eq_3": N_ACCRUED == 3,
        "dup_groups_eq_3": len(DUP_GROUPS) == 3,
        "dup_rows_eq_3": len(PAY_DUP_ROWS) + len(REF_DUP_ROWS) == 3,
        "settle_all_positive": all(SETTLEMENTS[c]["settle_amount"] > 0 for c in PLAT_CODES),
        "arrival_match_4": all(ARR_BY_PLAT[c] == SETTLEMENTS[c]["settle_amount"]
                               for c in ["TM", "JD", "MINI", "XHS"]),
        "dy_pending": ARR_BY_PLAT["DY"] == 0 and SETTLEMENTS["DY"]["settle_amount"] > 0,
        "bridge_total_diff_zero": _tot_diff == 0,
        "ledger_op_net_eq_settle": abs(sum_op_net - _tot_settle) <= Decimal("0.005"),
        "coverage_5x5": len(PLAT_CODES) == 5 and len(CH_CODES) == 5,
        "combos_active_ge_14": _cov_combos >= 14,
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb2.worksheets:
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
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
# 禁用品牌词扫描（xlsx 内部 XML 全量；清单用拼接变形避免字面量残留）
BANNED = ["朵" + "芽", "Dooya", "dooya", "乐购" + "优品"]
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
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
