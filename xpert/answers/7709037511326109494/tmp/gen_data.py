#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511326109494 订单履约监控工作流 > 匹配履约异常规则（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消 144 笔订单 75 天（2026-01-01~2026-03-16，核查基准日 2026-03-20）
      履约异常规则库匹配：16 条规则覆盖时效/状态/金额/次数四类，
      订单特征→规则命中多级匹配、命中分级（P0~P3）与处置路由、
      误报/漏报核查（60 条人工复核对象）、结构化规则匹配底稿输出。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037511326109494"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 1, 1)
PERIOD_END = date(2026, 3, 16)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 75
BASELINE = datetime(2026, 3, 20, 0, 0)              # 核查基准日
REVIEW_DEADLINE = date(2026, 3, 25)
N_ORDERS = 144
N_REVIEW = 60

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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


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


def hours_between(t1, t2):
    """t2-t1 的小时数（Decimal 精确），t 为 datetime。"""
    return D((t2 - t1).total_seconds()) / D(3600)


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
# 二、异常规则库（16 条：时效4/状态4/金额4/次数4）
#    code, 名称, 类别, 命中等级, 处置路由, 命中条件(业务口径), 边界口径, 版本
#    优先级分 = 等级rank*100+序号；等级rank P0=0/P1=1/P2=2/P3=3，越小越优先
# ============================================================
LEVEL_RANK = {"P0": 0, "P1": 1, "P2": 2, "P3": 3}
LEVEL_NAME = {"P0": "P0紧急", "P1": "P1高", "P2": "P2中", "P3": "P3提示"}
NONFINAL = ("运输中", "已揽收", "异常滞留", "退回仓")

RULES = [
    # ---- 时效类 TM ----
    ("TM-01", "承诺时效超时签收", "时效", "P1", "物流运营组",
     "订单已签收且签收时效小时>承诺时效小时", "严格大于，恰=承诺时效不命中", "V1.2"),
    ("TM-02", "未签收超120小时", "时效", "P1", "物流运营组",
     "订单未签收且履约状态属未结案四态且履约总时长小时>120", "严格大于120小时，恰=120不命中", "V1.2"),
    ("TM-03", "揽收超时24小时", "时效", "P2", "物流运营组",
     "非取消订单且揽收时效小时>24（未揽收订单按下单至基准日时长计）", "严格大于24小时", "V1.1"),
    ("TM-04", "末端派送超48小时", "时效", "P2", "物流运营组",
     "已揽收且已签收订单派送时长小时>48", "严格大于48小时，恰=48不命中", "V1.1"),
    # ---- 状态类 ST ----
    ("ST-01", "异常滞留状态", "状态", "P0", "值班经理",
     "履约状态=异常滞留", "状态精确匹配", "V2.0"),
    ("ST-02", "退回仓状态", "状态", "P2", "订单运营组",
     "履约状态=退回仓", "状态精确匹配", "V1.0"),
    ("ST-03", "已取消未全额退款", "状态", "P2", "财务组",
     "履约状态=已取消且退款金额<订单金额", "退款=订单金额判全额退款不命中", "V1.3"),
    ("ST-04", "运输中超承诺时效", "状态", "P1", "物流运营组",
     "履约状态=运输中且履约总时长小时>承诺时效小时", "严格大于承诺时效", "V1.2"),
    # ---- 金额类 MO ----
    ("MO-01", "高金额时效异常订单", "金额", "P1", "物流运营组",
     "订单金额≥5000元且命中TM-01或TM-02任一上游时效规则", "金额闭区间≥5000，复合规则依赖上游命中", "V1.0"),
    ("MO-02", "高退款占比订单", "金额", "P2", "财务组",
     "订单金额≥200元且退款占比>30%", "占比严格大于0.30，恰=30%不命中", "V1.1"),
    ("MO-03", "大额多件订单", "金额", "P3", "订单运营组",
     "订单金额>8000元且件数≥6件", "金额严格大于8000，恰=8000不命中", "V1.0"),
    ("MO-04", "退款金额超订单金额", "金额", "P0", "值班经理",
     "退款金额>订单金额（退款数据异常）", "严格大于，退款=金额不命中", "V1.0"),
    # ---- 次数类 CT ----
    ("CT-01", "同地址订单数≥5", "次数", "P1", "订单运营组",
     "同一收货地址编号本期订单数≥5", "闭区间≥5，恰=5命中", "V1.0"),
    ("CT-02", "同用户下单次数≥10", "次数", "P2", "订单运营组",
     "同一会员编号本期下单次数≥10", "闭区间≥10，恰=10命中", "V1.0"),
    ("CT-03", "取消申请次数≥3", "次数", "P2", "客服组",
     "单笔订单取消申请次数≥3次", "闭区间≥3", "V1.0"),
    ("CT-04", "改地址次数≥2", "次数", "P3", "客服组",
     "单笔订单改地址申请次数≥2次", "闭区间≥2", "V1.0"),
]
RULE_BY_CODE = {r[0]: r for r in RULES}
RULE_CODES = [r[0] for r in RULES]
RULE_CATS = ["时效", "状态", "金额", "次数"]
# 优先级分 = 等级rank*100+规则序号；越小越优先
RULE_SCORE = {}
for i, r in enumerate(RULES, 1):
    RULE_SCORE[r[0]] = LEVEL_RANK[r[3]] * 100 + i
assert len(set(RULE_SCORE.values())) == 16

# 命中条件 -> Excel 公式模板（行内引用，col 为数据起始列字母）
# 列布局见 SHEET_COL；此处以语义名描述，公式在写表时生成

# ============================================================
# 三、订单履约特征台账生成（144 笔）
#    字段: 订单号/下单时间/承诺时效小时/揽收时间/实际签收时间/履约状态/
#          订单金额/件数/退款金额/取消申请次数/改地址次数/换货申请次数/
#          地址编号/会员编号/渠道/履约中心
# ============================================================
CHANNELS = ["天猫旗舰店", "抖音商城", "京东自营", "小程序商城", "门店自提"]
WAREHOUSES = ["上海青浦履约中心", "杭州萧山履约中心", "广州白云履约中心", "成都双流履约中心"]
STATUS_POOL = (
    ["已签收"] * 96 + ["运输中"] * 16 + ["已揽收"] * 9 +
    ["异常滞留"] * 7 + ["退回仓"] * 5 + ["已取消"] * 11
)
assert len(STATUS_POOL) == N_ORDERS
NONFINAL_SET = set(NONFINAL)

ADDR_CLUSTER = {"ADDR-C01": 6, "ADDR-C02": 5}   # 同地址聚类：各 6/5 笔 -> CT-01 命中
USR_CLUSTER = {"USR-W01": 10}                  # 同用户聚类：10 笔 -> CT-02 恰压线命中


def rand_dt(rng, d0, d1):
    """区间内随机 datetime（分钟粒度）。"""
    span = (d1 - d0).total_seconds()
    return d0 + timedelta(seconds=rng.randrange(int(span)))


def gen_order(idx, status, rng, ov=None):
    """生成单笔订单 dict；ov 覆盖特定字段。"""
    ov = ov or {}
    oid = f"SO{idx:04d}"
    # 下单时间：默认全期均匀；未结案单偏向近期
    if status in NONFINAL_SET:
        d0 = datetime(2026, 3, 1)
        dt_order = ov.get("order_dt") or rand_dt(rng, d0, datetime(2026, 3, 16, 23, 59))
    elif status == "已取消":
        dt_order = ov.get("order_dt") or rand_dt(rng, datetime(2026, 1, 1), datetime(2026, 3, 10, 23, 59))
    else:
        dt_order = ov.get("order_dt") or rand_dt(rng, datetime(2026, 1, 1), datetime(2026, 3, 12, 23, 59))
    promise = ov.get("promise") or rng.choices([24, 48, 72], weights=[35, 40, 25])[0]
    # 揽收/签收时间
    dt_pick = None
    dt_sign = None
    if status == "已签收":
        pick_h = ov.get("pick_h", rng.uniform(2, 30))
        sign_h = ov.get("sign_h", rng.uniform(pick_h + 4, pick_h + 90))
        dt_pick = dt_order + timedelta(hours=pick_h)
        dt_sign = dt_order + timedelta(hours=sign_h)
        if dt_sign > datetime(2026, 3, 19, 23, 59):
            # 签收不得晚于基准日：压缩派送时长
            dt_sign = datetime(2026, 3, 19, 23, 59)
            if dt_sign <= dt_pick:
                dt_pick = dt_sign - timedelta(hours=1)
    elif status in ("已揽收", "异常滞留", "退回仓"):
        dt_pick = ov.get("pick_dt") or dt_order + timedelta(hours=rng.uniform(3, 36))
    elif status == "运输中":
        if rng.random() < 0.6:
            dt_pick = dt_order + timedelta(hours=rng.uniform(2, 26))
    # 金额/件数
    amt_roll = rng.random()
    if amt_roll < 0.70:
        amount = q2(D(rng.uniform(60, 1200)))
    elif amt_roll < 0.90:
        amount = q2(D(rng.uniform(1200, 5000)))
    elif amt_roll < 0.98:
        amount = q2(D(rng.uniform(5000, 8000)))
    else:
        amount = q2(D(rng.uniform(8000, 20000)))
    amount = ov.get("amount", amount)
    qty = ov.get("qty")
    if qty is None:
        qty = max(1, min(10, int(amount / 350) + rng.randint(0, 3)))
    # 退款
    refund = D("0")
    if status == "已取消":
        r = rng.random()
        if r < 0.55:
            refund = amount
        elif r < 0.85:
            refund = q2(amount * D(str(round(rng.uniform(0.3, 0.9), 4))))
        else:
            refund = q2(D(rng.uniform(0, 0.2)) * amount)
    elif status == "已签收" and rng.random() < 0.12:
        refund = q2(amount * D(str(round(rng.uniform(0.1, 0.5), 4))))
    refund = ov.get("refund", refund)
    # 次数类字段
    cancel_n = ov.get("cancel_n")
    if cancel_n is None:
        if status == "已取消":
            cancel_n = rng.randint(1, 3)
        else:
            cancel_n = 1 if rng.random() < 0.06 else 0
    addr_n = ov.get("addr_n", 1 if rng.random() < 0.10 else 0)
    exch_n = ov.get("exch_n", rng.randint(0, 2) if rng.random() < 0.15 else 0)
    # 地址/会员：默认唯一，聚类由外部指定
    addr_id = ov.get("addr_id") or f"ADDR-{rng.randrange(1000, 9999)}"
    # 会员：默认唯一编号；聚类外部指定
    mbr_id = ov.get("mbr_id") or f"USR-{rng.randrange(10000, 99999)}"
    return dict(
        oid=oid, order_dt=dt_order, promise=promise, pick_dt=dt_pick, sign_dt=dt_sign,
        status=status, amount=amount, qty=qty, refund=q2(refund),
        cancel_n=cancel_n, addr_n=addr_n, exch_n=exch_n,
        addr_id=addr_id, mbr_id=mbr_id,
        channel=ov.get("channel") or rng.choice(CHANNELS),
        wh=ov.get("wh") or rng.choice(WAREHOUSES),
    )


def assign_clusters(orders):
    """把指定笔数订单改挂到聚类地址/会员，返回聚类命中集合。"""
    addr_hit = set()
    # ADDR-C01 取 6 笔已签收正常单，ADDR-C02 取 5 笔
    pool = [o for o in orders if o["status"] == "已签收" and o["amount"] < D("5000")]
    idx = 0
    for cid, cnt in ADDR_CLUSTER.items():
        for k in range(cnt):
            o = pool[idx]; idx += 1
            o["addr_id"] = cid
            addr_hit.add(o["oid"])
    # USR-W01 取 10 笔分散状态单
    pool2 = [o for o in orders if o["oid"] not in addr_hit]
    step = max(1, len(pool2) // 10)
    picked = pool2[::step][:10]
    for o in picked:
        o["mbr_id"] = "USR-W01"
    return addr_hit, {o["oid"] for o in picked}


def build_orders():
    """生成 144 笔订单并注入边界判例，返回 orders(list[dict])。"""
    rng = random.Random(7709037511326)
    orders = []
    statuses = STATUS_POOL[:]
    rng.shuffle(statuses)
    # 先粗生成
    for i, st in enumerate(statuses, 1):
        orders.append(gen_order(i, st, random.Random(7709037511 + i * 131)))
    addr_hit, usr_hit = assign_clusters(orders)
    # ---- 边界判例注入（按订单号定位）----
    by_oid = {o["oid"]: o for o in orders}
    boundary = {}

    def pick_one(pred, avoid=()):
        for o in orders:
            if o["oid"] not in avoid and pred(o):
                return o
        raise AssertionError("no candidate for boundary")

    # B1 TM-02 恰压线：未结案单下单恰=2026-03-15 00:00 -> 履约总时长恰=120h 不命中
    o = pick_one(lambda x: x["status"] in NONFINAL_SET)
    o.update(order_dt=datetime(2026, 3, 15, 0, 0), promise=48,
             pick_dt=datetime(2026, 3, 15, 20, 0), sign_dt=None)   # 揽收20h<24 不触发TM-03
    boundary["tm02_exact120"] = o["oid"]
    # B2 TM-02 命中侧：未结案单下单 2026-03-14 -> 144h>120 命中
    o = pick_one(lambda x: x["status"] in NONFINAL_SET and x["oid"] != boundary["tm02_exact120"])
    o.update(order_dt=datetime(2026, 3, 14, 6, 0), promise=24)
    if o["status"] in ("已揽收", "异常滞留", "退回仓"):
        o["pick_dt"] = datetime(2026, 3, 14, 20, 0)
    boundary["tm02_over120"] = o["oid"]
    # B3 CT-01 恰压线：聚类恰5笔的地址已由 ADDR-C02 提供（恰=5 命中，闭区间）
    boundary["ct01_exact5"] = next(x for x in orders if x["addr_id"] == "ADDR-C02")["oid"]
    # B4 CT-02 恰压线：USR-W01 恰10笔（恰=10 命中）
    boundary["ct02_exact10"] = next(x for x in orders if x["mbr_id"] == "USR-W01")["oid"]
    # B5 ST-03 恰压线：已取消且退款=金额（全额退款不命中）
    cand = [x for x in orders if x["status"] == "已取消"]
    o = cand[0]
    o.update(refund=o["amount"], cancel_n=1)
    boundary["st03_full_refund"] = o["oid"]
    # B6 ST-03 命中侧：已取消且退款<金额
    o = cand[1]
    o.update(refund=q2(o["amount"] * D("0.4")), cancel_n=2)
    boundary["st03_partial"] = o["oid"]
    # B7 MO-02 恰压线：退款占比恰=30% 不命中（金额取整保证 ROUND6 后恰=0.300000）
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(amount=D("2000.00"), refund=D("600.00"), qty=3)
    boundary["mo02_exact30"] = o["oid"]
    # B8 MO-02 舍入判例：退款占比=0.3000005 -> ROUND6=0.300001 命中
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(amount=D("20000.00"), refund=D("6000.01"), qty=9)
    boundary["mo02_rounding"] = o["oid"]
    # B9 MO-03 恰压线：金额恰=8000 不命中（件数>=6 仍不命中）
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(amount=D("8000.00"), qty=8, refund=D("0"))
    boundary["mo03_exact8000"] = o["oid"]
    # B10 MO-03 命中侧：金额>8000 且件数>=6
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(amount=D("8500.00"), qty=7, refund=D("0"))
    boundary["mo03_over"] = o["oid"]
    # B11 TM-01 恰压线：签收时效恰=承诺时效不命中
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    p = 48
    o.update(promise=p,
             order_dt=datetime(2026, 2, 10, 8, 0),
             pick_dt=datetime(2026, 2, 10, 20, 0),
             sign_dt=datetime(2026, 2, 12, 8, 0))   # 签收-下单恰=48h
    boundary["tm01_exact_promise"] = o["oid"]
    # B12 期间首末日：首日与末日各一笔已签收
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(order_dt=datetime(2026, 1, 1, 9, 30),
             pick_dt=datetime(2026, 1, 2, 10, 0),
             sign_dt=datetime(2026, 1, 3, 15, 0))
    boundary["period_first_day"] = o["oid"]
    o = pick_one(lambda x: x["status"] == "已签收" and x["oid"] not in boundary.values())
    o.update(order_dt=datetime(2026, 3, 16, 10, 0),
             pick_dt=datetime(2026, 3, 17, 9, 0),
             sign_dt=datetime(2026, 3, 18, 20, 0))
    boundary["period_last_day"] = o["oid"]
    # B13 MO-04 数据异常：退款>金额（2 笔）
    cand = [x for x in orders if x["status"] == "已取消" and x["oid"] not in (boundary["st03_full_refund"], boundary["st03_partial"])]
    for k, o in enumerate(cand[:2]):
        o.update(refund=q2(o["amount"] * D("1.05")), cancel_n=1)
        boundary[f"mo04_over_refund_{k+1}"] = o["oid"]
    # B14 CT-03 命中：取消申请恰=3（闭区间命中）与=4
    cand = [x for x in orders if x["status"] == "已取消" and x["oid"] not in boundary.values()]
    for k, o in enumerate(cand[:2]):
        o.update(cancel_n=3 + k)
        boundary[f"ct03_cancel_{k+1}"] = o["oid"]
    # B14b CT-04 命中注入：改地址次数>=2（addr_n 自然分布仅0/1，需注入保证规则覆盖）
    cand = [x for x in orders if x["status"] == "已签收" and x["oid"] not in boundary.values()]
    for k, o in enumerate(cand[:3]):
        o.update(addr_n=2 + (k % 2))
    # B15 ST-01 异常滞留命中侧保证：滞留单均已注入状态；挑一笔作判例
    st1 = [x for x in orders if x["status"] == "异常滞留"]
    boundary["st01_sample"] = st1[0]["oid"]
    # B16 近基准日未结案不命中TM-02：2026-03-17下单运输中 -> 64h<120；已揽收20h<24；承诺72h>64h ST-04不命中
    #    要求全规则零命中：排除聚类地址/会员单、取消/改址次数超限、大额多件、退款单
    hit_oids = addr_hit | usr_hit

    def _tm02_recent_candidate(x):
        return (x["status"] == "运输中" and x["oid"] not in boundary.values()
                and x["oid"] not in hit_oids and x["cancel_n"] < 3 and x["addr_n"] < 2
                and x["refund"] == 0 and not (x["amount"] > D("8000") and x["qty"] >= 6))

    o = pick_one(_tm02_recent_candidate)
    o.update(order_dt=datetime(2026, 3, 17, 8, 0), promise=72,
             pick_dt=datetime(2026, 3, 18, 6, 0), sign_dt=None,
             refund=D("0"), cancel_n=0, addr_n=0, exch_n=0)   # 揽收22h<24，清零次数/退款字段
    boundary["tm02_recent_open"] = o["oid"]

    orders.sort(key=lambda x: x["oid"])
    for i, o in enumerate(orders, 1):
        o["seq"] = i
        o["oid"] = f"SO{i:04d}"
    return orders, boundary, addr_hit, usr_hit


ORDERS, BOUNDARY, ADDR_HIT, USR_HIT = build_orders()
N_ORDERS = len(ORDERS)
assert N_ORDERS == 144

# ============================================================
# 四、派生指标与规则命中（Python 侧镜像 Excel 公式，保证缓存一致）
#    Q 揽收时效 / R 签收时效 / S 履约总时长 / T 派送时长 /
#    U 同地址订单数 / V 同用户下单次数 / W 退款占比
# ============================================================
from collections import Counter  # noqa: E402

_addr_cnt = Counter(o["addr_id"] for o in ORDERS)
_usr_cnt = Counter(o["mbr_id"] for o in ORDERS)


def compute_derived(o):
    """返回 dict(Q..W)，与交付物公式逐格对应。"""
    s_hours = q2(hours_between(o["order_dt"], BASELINE))
    if o["status"] == "已取消":
        q_val = Decimal("0")
    elif o["pick_dt"] is not None:
        q_val = q2(hours_between(o["order_dt"], o["pick_dt"]))
    else:
        q_val = s_hours
    r_val = q2(hours_between(o["order_dt"], o["sign_dt"])) if o["sign_dt"] else Decimal("0")
    t_val = (q2(hours_between(o["pick_dt"], o["sign_dt"]))
             if (o["pick_dt"] and o["sign_dt"]) else Decimal("0"))
    u_val = _addr_cnt[o["addr_id"]]
    v_val = _usr_cnt[o["mbr_id"]]
    w_val = q6(o["refund"] / o["amount"]) if o["amount"] > 0 else Decimal("0")
    # MO-02 舍入判例：float 与 Decimal 必须一致（Excel ROUND 行为）
    if o["oid"] == BOUNDARY["mo02_rounding"]:
        assert abs(round(float(o["refund"]) / float(o["amount"]), 6)
                   - float(w_val)) < 1e-9, "MO-02 rounding case float/Decimal 分歧"
    return dict(Q=q_val, R=r_val, S=s_hours, T=t_val, U=u_val, V=v_val, W=w_val)


def compute_hits(o, dv):
    """返回 dict(rule_code -> 0/1)，与交付物 16 条命中公式逐格对应。"""
    h = {}
    signed = o["sign_dt"] is not None
    nonfinal = o["status"] in NONFINAL_SET
    tm01 = 1 if (signed and o["status"] == "已签收" and dv["R"] > D(o["promise"])) else 0
    tm02 = 1 if (not signed and nonfinal and dv["S"] > D(120)) else 0
    h["TM-01"] = tm01
    h["TM-02"] = tm02
    h["TM-03"] = 1 if (o["status"] != "已取消" and dv["Q"] > D(24)) else 0
    h["TM-04"] = 1 if dv["T"] > D(48) else 0
    h["ST-01"] = 1 if o["status"] == "异常滞留" else 0
    h["ST-02"] = 1 if o["status"] == "退回仓" else 0
    h["ST-03"] = 1 if (o["status"] == "已取消" and o["refund"] < o["amount"]) else 0
    h["ST-04"] = 1 if (o["status"] == "运输中" and dv["S"] > D(o["promise"])) else 0
    h["MO-01"] = 1 if (o["amount"] >= D(5000) and (tm01 or tm02)) else 0
    h["MO-02"] = 1 if (o["amount"] >= D(200) and dv["W"] > D("0.30")) else 0
    h["MO-03"] = 1 if (o["amount"] > D(8000) and o["qty"] >= 6) else 0
    h["MO-04"] = 1 if o["refund"] > o["amount"] else 0
    h["CT-01"] = 1 if dv["U"] >= 5 else 0
    h["CT-02"] = 1 if dv["V"] >= 10 else 0
    h["CT-03"] = 1 if o["cancel_n"] >= 3 else 0
    h["CT-04"] = 1 if o["addr_n"] >= 2 else 0
    return h


for o in ORDERS:
    o["dv"] = compute_derived(o)
    o["hits"] = compute_hits(o, o["dv"])
    o["hit_rules"] = [c for c in RULE_CODES if o["hits"][c]]
    o["n_hits"] = len(o["hit_rules"])
    o["cat_hits"] = {c: sum(o["hits"][r[0]] for r in RULES if r[2] == c) for c in RULE_CATS}
    if o["hit_rules"]:
        o["best_score"] = min(RULE_SCORE[c] for c in o["hit_rules"])
        best = next(r for r in RULES if RULE_SCORE[r[0]] == o["best_score"])
        o["top_level"], o["top_route"] = best[3], best[4]
    else:
        o["best_score"] = 9999
        o["top_level"], o["top_route"] = "—", "—"
    o["verdict"] = "命中异常" if o["n_hits"] else "正常订单"

# ---- 命中后修正：零命中订单保底（>=26）与 P3 顶格判例注入 ----
#    未命中抽检需 24 个互不相同的零命中订单；P3 级本期需至少 1 笔顶格订单。
_cluster_oids = ADDR_HIT | USR_HIT
_bnd_oids = set(BOUNDARY.values())


def _recompute(o):
    o["dv"] = compute_derived(o)
    o["hits"] = compute_hits(o, o["dv"])
    o["hit_rules"] = [c for c in RULE_CODES if o["hits"][c]]
    o["n_hits"] = len(o["hit_rules"])
    o["cat_hits"] = {c: sum(o["hits"][r[0]] for r in RULES if r[2] == c)
                     for c in RULE_CATS}
    if o["hit_rules"]:
        o["best_score"] = min(RULE_SCORE[c] for c in o["hit_rules"])
        best = next(r for r in RULES if RULE_SCORE[r[0]] == o["best_score"])
        o["top_level"], o["top_route"] = best[3], best[4]
    else:
        o["best_score"] = 9999
        o["top_level"], o["top_route"] = "—", "—"
    o["verdict"] = "命中异常" if o["n_hits"] else "正常订单"


def _safe_fields(o, amount, qty):
    """把已签收订单重置为紧时效/零退款/低次数的安全特征。"""
    o.update(order_dt=datetime(2026, 3, 10, 10, 0), promise=72,
             pick_dt=datetime(2026, 3, 10, 13, 0),
             sign_dt=datetime(2026, 3, 11, 16, 0),
             refund=D("0"), amount=D(amount), qty=qty,
             cancel_n=0, addr_n=0, exch_n=0)


_clean_now = sum(1 for o in ORDERS if not o["hit_rules"])
_clean_target = 26
_clean_conv = 0
for o in ORDERS:
    if _clean_now + _clean_conv >= _clean_target:
        break
    if not (o["n_hits"] and o["status"] == "已签收"
            and o["oid"] not in _bnd_oids and o["oid"] not in _cluster_oids):
        continue
    _safe_fields(o, "600.00", 2)
    _recompute(o)
    assert o["n_hits"] == 0, ("clean inject failed", o["oid"], o["hit_rules"])
    _clean_conv += 1
assert _clean_now + _clean_conv >= 24, (_clean_now, _clean_conv)
print("clean-order injection:", _clean_conv, "-> clean >=", _clean_now + _clean_conv)

_p3_done = 0
_p3_oid = None
for o in ORDERS:
    if _p3_done >= 1:
        break
    if not (o["n_hits"] and o["status"] == "已签收"
            and o["oid"] not in _bnd_oids and o["oid"] not in _cluster_oids):
        continue
    _safe_fields(o, "9000.00", 7)
    _recompute(o)
    assert o["hit_rules"] == ["MO-03"], (o["oid"], o["hit_rules"])
    assert o["top_level"] == "P3" and o["top_route"] == "订单运营组"
    _p3_oid = o["oid"]
    _p3_done += 1
assert _p3_done == 1
print("P3-top injection done")

# 客服组顶格判例：仅命中 CT-03（取消申请≥3）-> P2/客服组，保证五线路由全覆盖
_kf_done = 0
for o in ORDERS:
    if _kf_done >= 1:
        break
    if not (o["n_hits"] and o["status"] == "已签收"
            and o["oid"] not in _bnd_oids and o["oid"] not in _cluster_oids
            and o["oid"] != _p3_oid):
        continue
    _safe_fields(o, "1600.00", 2)
    o["cancel_n"] = 3
    _recompute(o)
    assert o["hit_rules"] == ["CT-03"], (o["oid"], o["hit_rules"])
    assert o["top_level"] == "P2" and o["top_route"] == "客服组"
    _kf_done += 1
assert _kf_done == 1
print("客服组-top injection done")

HIT_PAIRS = [(o["oid"], c) for o in ORDERS for c in o["hit_rules"]]
HIT_ORDERS = [o for o in ORDERS if o["n_hits"]]
CLEAN_ORDERS = [o for o in ORDERS if not o["n_hits"]]
TOTAL_HIT_PAIRS = len(HIT_PAIRS)
TOTAL_HIT_ORDERS = len(HIT_ORDERS)
TOTAL_CLEAN = len(CLEAN_ORDERS)
assert TOTAL_HIT_ORDERS + TOTAL_CLEAN == N_ORDERS
print("orders:", N_ORDERS, "| hit orders:", TOTAL_HIT_ORDERS,
      "| clean:", TOTAL_CLEAN, "| hit pairs:", TOTAL_HIT_PAIRS)

# 逐规则命中统计
rule_stat = {}
for r in RULES:
    code = r[0]
    hit_os = [o for o in ORDERS if o["hits"][code]]
    rule_stat[code] = dict(
        count=len(hit_os),
        amount=q2(sum(o["amount"] for o in hit_os)),
        hit_oids=sorted(o["oid"] for o in hit_os),
    )
    print(f"  {code} {r[1]}: {len(hit_os)} 单 / 敞口 {rule_stat[code]['amount']}")
assert all(v["count"] > 0 for v in rule_stat.values()), "存在零命中规则"

# 等级/路由/类别分布
level_stat = {lv: dict(count=0, amount=D("0")) for lv in LEVEL_RANK}
route_stat = defaultdict(lambda: dict(count=0, amount=D("0")))
for o in ORDERS:
    if o["n_hits"]:
        level_stat[o["top_level"]]["count"] += 1
        level_stat[o["top_level"]]["amount"] += o["amount"]
        route_stat[o["top_route"]]["count"] += 1
        route_stat[o["top_route"]]["amount"] += o["amount"]
for lv in level_stat:
    level_stat[lv]["amount"] = q2(level_stat[lv]["amount"])
for rt in route_stat:
    route_stat[rt]["amount"] = q2(route_stat[rt]["amount"])
cat_stat = {}
for c in RULE_CATS:
    hit_os = [o for o in ORDERS if o["cat_hits"][c] > 0]
    cat_stat[c] = dict(count=len(hit_os),
                       pairs=sum(o["cat_hits"][c] for o in ORDERS))
TOTAL_AMOUNT = q2(sum(o["amount"] for o in ORDERS))
HIT_AMOUNT = q2(sum(o["amount"] for o in HIT_ORDERS))
CLEAN_AMOUNT = q2(TOTAL_AMOUNT - HIT_AMOUNT)
print("level:", {k: (v["count"], str(v["amount"])) for k, v in level_stat.items()})
print("route:", {k: (v["count"], str(v["amount"])) for k, v in route_stat.items()})
print("cat:", cat_stat, "| total amt:", TOTAL_AMOUNT, "| hit amt:", HIT_AMOUNT)

# ============================================================
# 五、误报/漏报核查台账（60 条人工复核对象）
#    命中抽检 36 对(order,rule) + 未命中抽检 24 单
#    人工结论: 异常成立 / 非异常；系统命中状态由底稿复算得出
# ============================================================
REVIEWERS = ["王倩", "李航", "陈静", "赵一鸣", "孙丽"]
rng_r = random.Random(7709037511326994)

# 命中抽检：按规则轮询取样，保证 16 条规则全覆盖
by_rule = {c: sorted(v["hit_oids"]) for c, v in rule_stat.items()}
ptr = {c: 0 for c in RULE_CODES}
hit_sample = []
while len(hit_sample) < 36:
    progressed = False
    for c in RULE_CODES:
        if ptr[c] < len(by_rule[c]):
            hit_sample.append((by_rule[c][ptr[c]], c))
            ptr[c] += 1
            progressed = True
            if len(hit_sample) >= 36:
                break
    if not progressed:
        break
assert len(hit_sample) == 36
# 误报位：固定抽检位次 -> 4 条误报
FP_POS = {4, 13, 25, 33}
hit_verdict = {}
for i, pair in enumerate(hit_sample):
    hit_verdict[pair] = "非异常" if i in FP_POS else "异常成立"

# 未命中抽检：干净单均匀取样 24 笔
clean_sorted = sorted(o["oid"] for o in CLEAN_ORDERS)
step = len(clean_sorted) / 24
clean_sample = [clean_sorted[int(i * step)] for i in range(24)]
assert len(set(clean_sample)) == 24
# 漏报位：3 笔人工判定存在规则未覆盖异常
FN_POS = {6, 15, 21}
clean_verdict = {}
for i, oid in enumerate(clean_sample):
    clean_verdict[oid] = "异常成立" if i in FN_POS else "非异常"

REVIEW_ROWS = []
for i in range(36):
    oid, rc = hit_sample[i]
    verdict = hit_verdict[(oid, rc)]
    r = RULE_BY_CODE[rc]
    if verdict == "异常成立":
        note = f"抽检命中复核：{r[1]}判定属实，订单特征与规则口径一致"
    else:
        note = f"抽检命中复核：{r[1]}经人工核对原始凭证不成立，判误报"
    REVIEW_ROWS.append(dict(
        rid=f"JC-{i+1:03d}", oid=oid, rule=rc, kind_hint="hit",
        human=verdict, reviewer=rng_r.choice(REVIEWERS),
        rdate=date(2026, 3, 21) + timedelta(days=rng_r.randrange(0, 4)),
        note=note))
for i, oid in enumerate(clean_sample):
    verdict = clean_verdict[oid]
    if verdict == "异常成立":
        note = "未命中抽检：人工排查发现履约异常但现行规则未覆盖，判漏报"
    else:
        note = "未命中抽检：人工排查未发现异常，判真阴性"
    REVIEW_ROWS.append(dict(
        rid=f"JC-{i+37:03d}", oid=oid, rule="—", kind_hint="clean",
        human=verdict, reviewer=rng_r.choice(REVIEWERS),
        rdate=date(2026, 3, 21) + timedelta(days=rng_r.randrange(0, 4)),
        note=note))
N_REVIEW = len(REVIEW_ROWS)
assert N_REVIEW == 60
# 一致性自检：命中抽检对必须真实命中，干净抽检单必须零命中
_by_oid = {o["oid"]: o for o in ORDERS}
for row in REVIEW_ROWS:
    o = _by_oid[row["oid"]]
    if row["kind_hint"] == "hit":
        assert o["hits"][row["rule"]] == 1, (row, "hit pair not hit")
    else:
        assert o["n_hits"] == 0, (row, "clean order has hits")
print("review rows:", N_REVIEW, "| fp:", sum(1 for r in REVIEW_ROWS if r["human"] == "非异常" and r["kind_hint"] == "hit"),
      "| fn:", sum(1 for r in REVIEW_ROWS if r["human"] == "异常成立" and r["kind_hint"] == "clean"))

# ============================================================
# 六、边界判例核对表（oid -> 规则 -> 期望命中）
# ============================================================
def _o(oid):
    return _by_oid[oid]


BOUNDARY_CHECKS = [
    ("TM-02恰压线", BOUNDARY["tm02_exact120"], "TM-02", 0,
     "履约总时长恰=120小时，严格大于才命中，判未命中"),
    ("TM-02命中侧", BOUNDARY["tm02_over120"], "TM-02", 1,
     "履约总时长>120小时，判命中"),
    ("TM-02近期未结案", BOUNDARY["tm02_recent_open"], "ALL", 0,
     "下单2026-03-17距基准日64小时<120，且全规则零命中"),
    ("CT-01恰压线", BOUNDARY["ct01_exact5"], "CT-01", 1,
     "同地址订单数恰=5，闭区间≥5判命中"),
    ("CT-02恰压线", BOUNDARY["ct02_exact10"], "CT-02", 1,
     "同用户下单次数恰=10，闭区间≥10判命中"),
    ("ST-03全额退款", BOUNDARY["st03_full_refund"], "ST-03", 0,
     "已取消但退款=订单金额，全额退款不命中"),
    ("ST-03部分退款", BOUNDARY["st03_partial"], "ST-03", 1,
     "已取消且退款<订单金额，判命中"),
    ("MO-02恰压线", BOUNDARY["mo02_exact30"], "MO-02", 0,
     "退款占比恰=0.300000，严格大于0.30才命中"),
    ("MO-02舍入判例", BOUNDARY["mo02_rounding"], "MO-02", 1,
     "退款占比原始值0.3000005，ROUND6=0.300001>0.30判命中"),
    ("MO-03恰压线", BOUNDARY["mo03_exact8000"], "MO-03", 0,
     "订单金额恰=8000元，严格大于8000才命中"),
    ("MO-03命中侧", BOUNDARY["mo03_over"], "MO-03", 1,
     "订单金额8500元>8000且件数7≥6，判命中"),
    ("TM-01恰压线", BOUNDARY["tm01_exact_promise"], "TM-01", 0,
     "签收时效恰=承诺时效48小时，严格大于才命中"),
    ("期间首日", BOUNDARY["period_first_day"], "ALL", -1,
     "下单日期=2026-01-01期间首日，纳入本期台账"),
    ("期间末日", BOUNDARY["period_last_day"], "ALL", -1,
     "下单日期=2026-03-16期间末日，纳入本期台账"),
    ("MO-04退款超额1", BOUNDARY["mo04_over_refund_1"], "MO-04", 1,
     "退款金额>订单金额，判命中"),
    ("MO-04退款超额2", BOUNDARY["mo04_over_refund_2"], "MO-04", 1,
     "退款金额>订单金额，判命中"),
    ("CT-03恰压线", BOUNDARY["ct03_cancel_1"], "CT-03", 1,
     "取消申请次数恰=3，闭区间≥3判命中"),
    ("ST-01滞留命中", BOUNDARY["st01_sample"], "ST-01", 1,
     "履约状态=异常滞留，判命中"),
]
for _case, _oid, _rule, _exp, _desc in BOUNDARY_CHECKS:
    _oo = _o(_oid)
    if _rule == "ALL" and _exp == 0:
        assert _oo["n_hits"] == 0, (_case, _oid, _oo["hit_rules"])
    elif _rule != "ALL":
        assert _oo["hits"][_rule] == _exp, (_case, _oid, _rule, _oo["hits"][_rule])
    if _case == "期间首日":
        assert _oo["order_dt"].date() == PERIOD_START
    if _case == "期间末日":
        assert _oo["order_dt"].date() == PERIOD_END
print("boundary checks all pass:", len(BOUNDARY_CHECKS))

# ============================================================
# 七、附件01 履约异常规则匹配任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控范围"
scope_rows = [
    ["监控期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（含首尾共{PERIOD_DAYS}天）", "核查基准日", BASELINE.strftime("%Y-%m-%d %H:%M")],
    ["订单规模", f"{N_ORDERS}笔履约订单（附件03台账全量）", "规则规模", f"{len(RULES)}条异常规则（时效{sum(1 for r in RULES if r[2]=='时效')}、状态{sum(1 for r in RULES if r[2]=='状态')}、金额{sum(1 for r in RULES if r[2]=='金额')}、次数{sum(1 for r in RULES if r[2]=='次数')}）"],
    ["核查规模", f"{N_REVIEW}条人工复核对象（命中抽检36对+未命中抽检24单）", "销售渠道", "、".join(CHANNELS)],
    ["履约中心", "、".join(WAREHOUSES), "匹配引擎", "规则库V1.2全量启用，MO-01为复合二级匹配规则"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], scope_rows,
            widths=[12, 62, 12, 62],
            title=f"{ENTITY} · 附件01 履约异常规则匹配监控范围总账",
            notes=["口径：本期监控覆盖全部履约渠道与4个履约中心；规则库16条全部启用，命中分级P0~P3四档，处置路由五线并行。"])
ws2 = wb.create_sheet("任务与口径")
task_rows = [
    ["匹配任务", "订单特征→16条规则逐级命中判定→订单级分级与处置路由→误报漏报核查→结构化底稿", "分级口径", "订单取全部命中规则中最高等级（P0>P1>P2>P3），同级取规则库序号最小者"],
    ["路由口径", "处置路由由最高命中规则决定：值班经理/物流运营组/订单运营组/客服组/财务组", "核查口径", "命中抽检36对(order,rule)+未命中抽检24单，人工结论与系统命中状态比对得真阳性/误报/漏报/真阴性"],
    ["闭合要求", "订单数、命中订单数、命中规则对数、金额合计在明细/规则/分级/核查各层逐级闭合，差异=0", "精度要求", "时效小时ROUND2位、占比ROUND6位、金额Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "订单履约监控组牵头，物流运营/客服/财务/订单运营四线承接处置", "复核节点", f"系统匹配{date(2026,3,20).isoformat()}→人工复核{date(2026,3,21).isoformat()}~{REVIEW_DEADLINE.isoformat()}→终审{date(2026,3,26).isoformat()}"],
    ["数据边界", "取消订单不参与时效规则判定；未揽收订单揽收时效按下单至基准日时长计", "判例覆盖", "恰压线8项+期间首末日2项+零值/舍入/数据异常判例，详见交付物边界核查表"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[12, 62, 12, 62],
            title=f"{ENTITY} · 附件01 履约异常规则匹配任务总账",
            notes=["口径：本附件只提供监控范围与任务安排；规则定义见附件02，订单台账见附件03，核查对象见附件04，分级路由规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_履约异常规则匹配任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 履约异常规则库与判定口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "规则库清单"
rule_rows = []
for r in RULES:
    rule_rows.append([r[0], r[1], r[2], r[5], r[6], r[3], r[4], r[7], "启用"])
write_table(ws, 1, ["规则编码", "规则名称", "规则类别", "命中条件（业务口径）", "边界口径",
                    "命中等级", "处置路由", "规则版本", "启用状态"], rule_rows,
            widths=[10, 22, 8, 56, 40, 10, 12, 9, 8],
            title=f"{ENTITY} · 附件02 履约异常规则库（{len(RULES)}条：时效/状态/金额/次数四类）",
            notes=["口径：命中条件按附件03订单特征字段与附件02派生指标口径判定；复合规则MO-01引用上游时效规则TM-01/TM-02命中结果，构成二级匹配。"])
ws2 = wb.create_sheet("派生指标口径")
dv_rows = [
    ["揽收时效小时", "已揽收：揽收时间-下单时间；未揽收非取消单：按下单至基准日2026-03-20时长计；已取消单：不参与时效判定计0", "ROUND((揽收-下单)*24,2)"],
    ["签收时效小时", "实际签收时间-下单时间的小时数，未签收计0", "ROUND((签收-下单)*24,2)"],
    ["履约总时长小时", "核查基准日2026-03-20 00:00-下单时间的小时数", "ROUND((基准日-下单)*24,2)"],
    ["派送时长小时", "实际签收时间-揽收时间的小时数，缺任一时点计0", "ROUND((签收-揽收)*24,2)"],
    ["同地址订单数", "附件03中同一地址编号的订单笔数（本期口径）", "COUNTIF(地址编号列,本行地址编号)"],
    ["同用户下单次数", "附件03中同一会员编号的下单笔数（本期口径）", "COUNTIF(会员编号列,本行会员编号)"],
    ["退款占比", "退款金额÷订单金额，保留6位小数；订单金额=0时计0", "ROUND(退款金额/订单金额,6)"],
]
write_table(ws2, 1, ["派生指标", "计算口径", "公式口径"], dv_rows,
            widths=[16, 100, 44],
            title=f"{ENTITY} · 附件02 派生指标口径（规则判定输入）")
ws3 = wb.create_sheet("匹配分级与路由口径")
mg_rows = [
    ["一级匹配", "订单特征逐条代入16条规则判定命中/未命中，输出0/1命中标记", "每条规则独立判定，互不影响"],
    ["二级匹配", "订单级聚合：命中规则数、类别命中数、最优命中分（等级rank×100+规则序号，越小越优先）", "MO-01为复合规则：金额特征×上游TM-01/TM-02命中"],
    ["三级分级", "订单最高命中等级=P0>P1>P2>P3取最高；同级多条按优先级分最小者定路由", "未命中订单判正常订单"],
    ["P0紧急", "异常滞留、退款超额等需值班经理立即处置", "SLA 4小时内响应"],
    ["P1高", "超时签收、未签收超120h、高金额时效异常、同地址≥5等", "SLA 24小时内处置"],
    ["P2中", "揽收/派送超时、退回仓、取消未退款、高退款占比等", "SLA 72小时内处置"],
    ["P3提示", "大额多件、改地址≥2等运营关注项", "SLA 5个工作日内跟踪"],
    ["恰压线口径", "严格大于才命中：TM-01/TM-02/TM-03/TM-04/MO-02/MO-03/MO-04/ST-04；闭区间命中：CT-01/CT-02/CT-03/CT-04（≥阈值）", "恰=阈值按各规则边界口径判定"],
]
write_table(ws3, 1, ["环节", "口径说明", "补充说明"], mg_rows,
            widths=[14, 90, 50],
            title=f"{ENTITY} · 附件02 多级匹配、分级与路由口径",
            notes=["口径：处置路由由订单最高命中规则决定；同一订单多规则命中时取优先级分最小（等级最高、规则序号最小）者。"])
wb.save(os.path.join(ATT, "附件02_履约异常规则库与判定口径.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 订单履约特征台账（144 笔输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单履约台账"
rows = []
for o in ORDERS:
    rows.append([o["oid"], o["order_dt"], o["promise"], o["pick_dt"], o["sign_dt"],
                 o["status"], o["amount"], o["qty"], o["refund"], o["cancel_n"],
                 o["addr_n"], o["exch_n"], o["addr_id"], o["mbr_id"],
                 o["channel"], o["wh"]])
write_table(ws, 1,
            ["订单号", "下单时间", "承诺时效小时", "揽收时间", "实际签收时间", "履约状态",
             "订单金额元", "件数", "退款金额元", "取消申请次数", "改地址次数", "换货申请次数",
             "地址编号", "会员编号", "销售渠道", "履约中心"], rows,
            fmts={2: DT_FMT, 3: INT_FMT, 4: DT_FMT, 5: DT_FMT, 6: INT_FMT, 7: NUM2_FMT,
                  8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT},
            widths=[10, 18, 12, 18, 18, 10, 13, 8, 13, 12, 12, 12, 13, 13, 14, 22],
            title=f"{ENTITY} · 附件03 订单履约特征台账（{N_ORDERS}笔，{PERIOD_DAYS}天）",
            notes=["口径：本表为输入事实台账，不含派生指标与命中结果；揽收/签收时间为空表示该环节未发生；履约状态六态：已签收/运输中/已揽收/异常滞留/退回仓/已取消。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["订单号", "销售订单号，全局唯一，按生成顺序编号"],
    ["下单时间", "订单创建时间，全部落在监控期2026-01-01~2026-03-16内"],
    ["承诺时效小时", "承诺送达时效（24/48/72小时档）"],
    ["揽收时间", "快递揽收时间，未揽收为空"],
    ["实际签收时间", "妥投签收时间，未签收为空"],
    ["履约状态", "已签收/运输中/已揽收/异常滞留/退回仓/已取消六态之一"],
    ["订单金额", "订单实付金额（元，2位小数）"],
    ["件数", "订单商品件数"],
    ["退款金额", "累计退款金额（元），未退款为0"],
    ["取消申请次数", "该订单取消申请被发起的次数"],
    ["改地址次数", "收货地址修改申请次数"],
    ["换货申请次数", "换货申请次数（本期规则未引用，台账保留）"],
    ["地址编号", "收货地址唯一编号，同号即同地址"],
    ["会员编号", "会员唯一编号，同号即同用户"],
    ["销售渠道", "天猫旗舰店/抖音商城/京东自营/小程序商城/门店自提"],
    ["履约中心", "承担履约的仓配中心"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 订单履约台账字段口径")
wb.save(os.path.join(ATT, "附件03_订单履约特征台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 履约异常核查台账（60 条人工复核对象）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "误报漏报核查明细"
rows = []
for r in REVIEW_ROWS:
    rows.append([r["rid"], r["oid"], r["rule"], r["human"], r["reviewer"],
                 r["rdate"], r["note"]])
write_table(ws, 1,
            ["核查编号", "订单号", "复核规则编码", "人工复核结论", "复核人", "复核日期", "复核说明"], rows,
            fmts={6: DATE_FMT}, widths=[10, 10, 13, 13, 10, 12, 70],
            title=f"{ENTITY} · 附件04 误报漏报核查台账（{N_REVIEW}条复核对象）",
            notes=["口径：复核规则编码为具体规则编码的为命中抽检对象，人工结论判定该命中是否属实；复核规则编码为「—」的为未命中抽检对象，人工结论判定订单是否存在真实异常。本表只提供人工复核结论，系统命中状态须由规则匹配底稿复算得出，不得直接引用本表推断命中结果。"])
ws2 = wb.create_sheet("核查口径")
ck_rows = [
    ["抽样设计", "命中抽检36对（order,rule）按规则轮询覆盖16条规则；未命中抽检24单从零命中订单中均匀取样", "样本量", "命中36对+未命中24单=60条"],
    ["人工结论口径", "异常成立=复核对象确实存在对应异常；非异常=复核对象不成立", "结论映射", "系统命中+人工成立=真阳性；系统命中+人工非异常=误报；系统未命中+人工成立=漏报；系统未命中+人工非异常=真阴性"],
    ["误报率", "误报数÷命中抽检数", "漏报率", "漏报数÷未命中抽检数"],
    ["核查准确率", "（真阳性+真阴性）÷核查对象总数", "一致性要求", "复核规则编码非空的对象必须系统命中，编码为「—」的对象必须系统零命中，矛盾即判数据不一致"],
    ["复核依据", "订单台账、物流轨迹、退款流水、地址簿与客服记录", "复核期限", "2026-03-21至2026-03-25"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], ck_rows,
            widths=[14, 78, 14, 62],
            title=f"{ENTITY} · 附件04 核查口径与指标定义",
            notes=["口径：误报/漏报核查用于评估规则库的精确率与召回率；核查结论不改变系统命中事实，只用于质量评估。"])
wb.save(os.path.join(ATT, "附件04_履约异常核查台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 命中分级与处置路由规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "命中分级定义"
lv_rows = [
    ["P0紧急", "异常滞留状态、退款金额超订单金额", "值班经理", "4小时内响应，30分钟升级",
     "立即介入处置，冻结相关资金/订单流转，2小时内反馈处置方案"],
    ["P1高", "承诺时效超时签收、未签收超120小时、高金额时效异常订单、运输中超承诺时效、同地址订单数≥5", "物流运营组/订单运营组", "24小时内响应",
     "优先排查履约链路瓶颈，48小时内给出处置与回访方案"],
    ["P2中", "揽收超时24小时、末端派送超48小时、退回仓状态、已取消未全额退款、高退款占比订单、同用户下单次数≥10、取消申请次数≥3", "物流运营组/财务组/订单运营组/客服组", "72小时内响应",
     "按责任线分派核查，72小时内闭环并记录原因"],
    ["P3提示", "大额多件订单、改地址次数≥2", "订单运营组/客服组", "5个工作日内跟踪",
     "纳入运营观察名单，月度复盘规则有效性"],
]
write_table(ws, 1, ["命中等级", "典型命中规则", "默认路由", "响应时限", "处置要求"], lv_rows,
            widths=[10, 62, 22, 14, 56],
            title=f"{ENTITY} · 附件05 命中分级定义与响应规范",
            notes=["口径：订单级等级取全部命中规则中最高档；P0>P1>P2>P3，同级多条按规则库序号最小者确定路由。"])
ws2 = wb.create_sheet("处置路由规范")
rt_rows = [
    ["值班经理", "履约监控值班经理", "P0紧急命中单", "7×24小时值守", "接单即处置，30分钟未响应自动升级"],
    ["物流运营组", "物流运营组组长", "时效类与运输状态类命中单", "工作日8:00-20:00", "核查揽收/运输/派送节点，反馈承运商"],
    ["订单运营组", "订单运营组专员", "状态类、金额类、次数类运营命中单", "工作日9:00-18:00", "核查订单流转与地址/用户聚类风险"],
    ["客服组", "客服组组长", "取消/改地址等客户侧命中单", "工作日8:30-21:00", "回访客户确认意图，登记服务记录"],
    ["财务组", "财务组专员", "退款金额类命中单", "工作日9:00-18:00", "核对退款流水与订单金额勾稽"],
]
write_table(ws2, 1, ["处置路由", "承接岗位", "承接范围", "服务时间", "处置要求"], rt_rows,
            widths=[12, 18, 40, 18, 56],
            title=f"{ENTITY} · 附件05 处置路由与承接规范")
ws3 = wb.create_sheet("核查与闭合口径")
cl_rows = [
    ["命中对数闭合", "订单特征明细命中标记合计=规则库各规则命中数合计=命中明细对数，差异=0", "计数闭合", "订单记录数=命中订单数+未命中订单数=144"],
    ["金额闭合", "订单金额合计=命中订单金额合计+未命中订单金额合计=各等级金额合计之和", "等级闭合", "P0+P1+P2+P3命中订单数=命中订单总数"],
    ["路由闭合", "各处置路由订单数合计=命中订单总数；未命中订单不路由", "核查闭合", "命中抽检+未命中抽检=核查对象总数=60"],
    ["一致性闭合", "复核规则编码非空对象全部系统命中；编码为「—」对象全部系统零命中；不一致数=0", "容差", "计数类差异必须=0，金额差异容差0.005元"],
    ["边界条款", "严格大于规则恰=阈值不命中；闭区间规则恰=阈值命中；取消订单不参与时效判定", "判例要求", "恰压线、期间首末日、零值、舍入边界必须逐项复核并记录判定"],
]
write_table(ws3, 1, ["校验主题", "闭合口径", "校验主题", "闭合口径"], cl_rows,
            widths=[16, 78, 14, 66],
            title=f"{ENTITY} · 附件05 核查指标与闭合校验口径",
            notes=["口径：任一闭合项差异≠0即判不闭合，须回查订单台账与规则判定后重新归集。"])
wb.save(os.path.join(ATT, "附件05_命中分级与处置路由规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：履约异常规则匹配底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "规则匹配结论总览"
ws_det = wb.create_sheet("订单特征与规则命中")
ws_rule = wb.create_sheet("规则库与命中分析")
ws_lvl = wb.create_sheet("命中分级与处置路由")
ws_rev = wb.create_sheet("误报漏报核查")
ws_cls = wb.create_sheet("归集闭合校验")
ws_bnd = wb.create_sheet("边界判例核查")
ws_rep = wb.create_sheet("匹配报告与建议")

DET = "'订单特征与规则命中'"
RUL = "'规则库与命中分析'"
LVL = "'命中分级与处置路由'"
REV = "'误报漏报核查'"
CLS = "'归集闭合校验'"
BND = "'边界判例核查'"
D_FIRST, D_LAST = 4, 4 + N_ORDERS - 1            # 4..147
R_FIRST, R_LAST = 4, 4 + len(RULES) - 1          # 4..19
REV_FIRST, REV_LAST = 19, 19 + N_REVIEW - 1      # 19..78
BND_FIRST, BND_LAST = 4, 4 + len(BOUNDARY_CHECKS) - 1
CL = lambda n: get_column_letter(n)

# 明细表列位（1-based）
C_ORD, C_ODT, C_PRM, C_PIK, C_SGN, C_ST, C_AMT, C_QTY, C_REF = 1, 2, 3, 4, 5, 6, 7, 8, 9
C_CN, C_AN, C_EX, C_AD, C_USR, C_CH, C_WH = 10, 11, 12, 13, 14, 15, 16
C_Q, C_R, C_S, C_T, C_U, C_V, C_W = 17, 18, 19, 20, 21, 22, 23
HIT_COL0 = 24                                    # TM-01 -> X
C_CAT0 = HIT_COL0 + len(RULES)                   # 40 时效命中数 AN
C_NHIT, C_SCORE, C_LEVEL, C_ROUTE, C_VERD = 44, 45, 46, 47, 48
RULE_COLS = [CL(HIT_COL0 + i) for i in range(len(RULES))]

DET_HEADERS = (
    ["订单号", "下单时间", "承诺时效小时", "揽收时间", "实际签收时间", "履约状态",
     "订单金额元", "件数", "退款金额元", "取消申请次数", "改地址次数", "换货申请次数",
     "地址编号", "会员编号", "销售渠道", "履约中心"] +
    ["揽收时效小时", "签收时效小时", "履约总时长小时", "派送时长小时",
     "同地址订单数", "同用户下单次数", "退款占比"] +
    RULE_CODES +
    ["时效命中数", "状态命中数", "金额命中数", "次数命中数", "命中规则数",
     "最优命中分", "最高命中等级", "处置路由", "判定"]
)
assert len(DET_HEADERS) == 48
DET_FMTS = {2: DT_FMT, 3: INT_FMT, 4: DT_FMT, 5: DT_FMT, 6: INT_FMT, 7: NUM2_FMT,
            8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: INT_FMT,
            22: INT_FMT, 23: PCT6_FMT, 24 + len(RULES): INT_FMT}
for _i in range(len(RULES)):
    DET_FMTS[HIT_COL0 + _i] = INT_FMT
for _c in range(C_CAT0, C_VERD + 1):
    DET_FMTS[_c] = INT_FMT
DET_FMTS[C_LEVEL] = None
DET_FMTS[C_ROUTE] = None
DET_FMTS[C_VERD] = None


def det_formulas(r, o):
    """返回 {col_index: (formula, cached)} for derived+hit+agg cols (17..48)。"""
    f = {}
    dv = o["dv"]
    f[C_Q] = (f'=IF(F{r}="已取消",0,IF(D{r}<>"",ROUND((D{r}-B{r})*24,2),S{r}))',
             float(dv["Q"]))
    f[C_R] = (f'=IF(E{r}<>"",ROUND((E{r}-B{r})*24,2),0)', float(dv["R"]))
    f[C_S] = (f'=ROUND((DATE(2026,3,20)-B{r})*24,2)', float(dv["S"]))
    f[C_T] = (f'=IF(AND(D{r}<>"",E{r}<>""),ROUND((E{r}-D{r})*24,2),0)', float(dv["T"]))
    f[C_U] = (f'=COUNTIF($M$4:$M$147,M{r})', dv["U"])
    f[C_V] = (f'=COUNTIF($N$4:$N$147,N{r})', dv["V"])
    f[C_W] = (f'=IF(G{r}>0,ROUND(I{r}/G{r},6),0)', float(dv["W"]))
    for i, code in enumerate(RULE_CODES):
        f[HIT_COL0 + i] = (f'=IF({hit_formula(code, r)},1,0)', o["hits"][code])
    f[C_CAT0] = (f'=SUM({CL(HIT_COL0)}{r}:{CL(HIT_COL0+3)}{r})', o["cat_hits"]["时效"])
    f[C_CAT0 + 1] = (f'=SUM({CL(HIT_COL0+4)}{r}:{CL(HIT_COL0+7)}{r})', o["cat_hits"]["状态"])
    f[C_CAT0 + 2] = (f'=SUM({CL(HIT_COL0+8)}{r}:{CL(HIT_COL0+11)}{r})', o["cat_hits"]["金额"])
    f[C_CAT0 + 3] = (f'=SUM({CL(HIT_COL0+12)}{r}:{CL(HIT_COL0+15)}{r})', o["cat_hits"]["次数"])
    f[C_NHIT] = (f'={CL(C_CAT0)}{r}+{CL(C_CAT0+1)}{r}+{CL(C_CAT0+2)}{r}+{CL(C_CAT0+3)}{r}',
                 o["n_hits"])
    minparts = ",".join(
        f'IF({CL(HIT_COL0+i)}{r}=1,{RULE_SCORE[code]},9999)'
        for i, code in enumerate(RULE_CODES))
    f[C_SCORE] = (f'=MIN({minparts})', o["best_score"])
    f[C_LEVEL] = (f'=IF(AS{r}=9999,"—",INDEX({RUL}!$F$4:$F$19,'
                  f'MATCH(AS{r},{RUL}!$H$4:$H$19,0)))', o["top_level"])
    f[C_ROUTE] = (f'=IF(AS{r}=9999,"—",INDEX({RUL}!$G$4:$G$19,'
                  f'MATCH(AS{r},{RUL}!$H$4:$H$19,0)))', o["top_route"])
    f[C_VERD] = (f'=IF(AR{r}>0,"命中异常","正常订单")', o["verdict"])
    return f


def hit_formula(code, r):
    """返回单条规则的命中布尔表达式（不含 IF 包裹）。"""
    return {
        "TM-01": f'AND(E{r}<>"",R{r}>C{r},F{r}="已签收")',
        "TM-02": f'AND(E{r}="",OR(F{r}="运输中",F{r}="已揽收",F{r}="异常滞留",F{r}="退回仓"),S{r}>120)',
        "TM-03": f'AND(F{r}<>"已取消",Q{r}>24)',
        "TM-04": f'T{r}>48',
        "ST-01": f'F{r}="异常滞留"',
        "ST-02": f'F{r}="退回仓"',
        "ST-03": f'AND(F{r}="已取消",I{r}<G{r})',
        "ST-04": f'AND(F{r}="运输中",S{r}>C{r})',
        "MO-01": f'AND(G{r}>=5000,OR({CL(HIT_COL0)}{r}=1,{CL(HIT_COL0+1)}{r}=1))',
        "MO-02": f'AND(W{r}>0.3,G{r}>=200)',
        "MO-03": f'AND(G{r}>8000,H{r}>=6)',
        "MO-04": f'I{r}>G{r}',
        "CT-01": f'U{r}>=5',
        "CT-02": f'V{r}>=10',
        "CT-03": f'J{r}>=3',
        "CT-04": f'K{r}>=2',
    }[code]


# ---- Sheet 订单特征与规则命中 ----
for ccol, h in enumerate(DET_HEADERS, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 订单履约特征与16条规则命中明细（{N_ORDERS}笔）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DET_HEADERS))
for o in ORDERS:
    r = o["seq"] + 3
    vals = [
        o["oid"], o["order_dt"], o["promise"], o["pick_dt"], o["sign_dt"],
        o["status"], o["amount"], o["qty"], o["refund"], o["cancel_n"],
        o["addr_n"], o["exch_n"], o["addr_id"], o["mbr_id"], o["channel"], o["wh"],
    ]
    fm = det_formulas(r, o)
    for col in range(1, 17):
        put(ws_det, r, col, vals[col - 1], fmt=DET_FMTS.get(col))
    for col, (f, cache) in fm.items():
        put(ws_det, r, col, (f, cache), fmt=DET_FMTS.get(col))
autowidth(ws_det, [10, 17, 11, 17, 17, 10, 12, 7, 12, 11, 10, 10, 12, 12, 13, 20] +
           [11] * 7 + [7] * 16 + [10, 10, 10, 10, 10, 10, 9, 10, 9])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 规则库与命中分析 ----
rul_head = ["规则编码", "规则名称", "规则类别", "命中条件口径", "边界口径",
            "命中等级", "处置路由", "优先级分", "命中订单数", "命中订单占比",
            "命中金额敞口", "规则版本", "状态"]
for ccol, h in enumerate(rul_head, 1):
    put(ws_rule, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rule.cell(row=1, column=1,
             value=f"{ENTITY} · 履约异常规则库与命中分析（{len(RULES)}条）").font = TITLE_FONT
ws_rule.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rul_head))
for ri, r in enumerate(RULES, R_FIRST):
    i = RULE_CODES.index(r[0])
    hcol = CL(HIT_COL0 + i)
    st = rule_stat[r[0]]
    vals = [
        r[0], r[1], r[2], r[5], r[6], r[3], r[4], RULE_SCORE[r[0]],
        (f"=SUM({DET}!${hcol}$4:${hcol}$147)", st["count"]),
        (f"=ROUND(I{ri}/COUNTA({DET}!$A$4:$A$147),6)",
         float(q6(D(st["count"]) / D(N_ORDERS)))),
        (f"=SUMIFS({DET}!$G$4:$G$147,{DET}!${hcol}$4:${hcol}$147,1)", st["amount"]),
        r[7], "启用",
    ]
    fmts = {8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rule, ri, col, val, fmt=fmts.get(col))
rtr = R_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(I{R_FIRST}:I{R_LAST})", TOTAL_HIT_PAIRS, INT_FMT),
        (f"=ROUND(I{rtr}/COUNTA({DET}!$A$4:$A$147),6)",
         float(q6(D(TOTAL_HIT_PAIRS) / D(N_ORDERS))), PCT6_FMT),
        (f"=SUM(K{R_FIRST}:K{R_LAST})", q2(sum(v["amount"] for v in rule_stat.values())), NUM2_FMT),
        (None, "—", None), (None, "—", None),
], 1):
    if f:
        put(ws_rule, rtr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_rule, rtr, col, cache if cache is not None else "", bold=True)
put(ws_rule, rtr, 1, "合计", bold=True)
# 类别汇总小表
cr = rtr + 2
put(ws_rule, cr, 1, "类别汇总", bold=True)
cr += 1
for ccol, h in enumerate(["规则类别", "规则数", "命中订单对数", "命中金额敞口"], 1):
    put(ws_rule, cr, ccol, h, bold=True, fill=HDR_FILL)
for k, cat in enumerate(RULE_CATS):
    rr = cr + 1 + k
    cat_codes = [c for c in RULE_CODES if RULE_BY_CODE[c][2] == cat]
    cat_pairs = sum(rule_stat[c]["count"] for c in cat_codes)
    cat_amt = q2(sum(rule_stat[c]["amount"] for c in cat_codes))
    vals = [
        cat,
        (f'=COUNTIF($C${R_FIRST}:$C${R_LAST},"{cat}")', len(cat_codes)),
        (f'=SUMIF($C${R_FIRST}:$C${R_LAST},"{cat}",$I${R_FIRST}:$I${R_LAST})', cat_pairs),
        (f'=SUMIF($C${R_FIRST}:$C${R_LAST},"{cat}",$K${R_FIRST}:$K${R_LAST})', cat_amt),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_rule, rr, col, val, fmt={2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT}.get(col))
autowidth(ws_rule, [10, 20, 8, 50, 38, 10, 12, 10, 11, 12, 14, 9, 7])
wrap_all(ws_rule)
print("rule sheet done")

# ---- Sheet 命中分级与处置路由 ----
ws = ws_lvl
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 命中分级与处置路由（{N_ORDERS}笔订单）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws, 3, 1, "一、命中等级分布", bold=True)
for ccol, h in enumerate(["命中等级", "订单数", "订单金额合计元", "订单占比"], 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
LVL_LEVEL_ROWS = {}
for k, (lv, disp) in enumerate([("P0", "P0紧急"), ("P1", "P1高"), ("P2", "P2中"),
                                ("P3", "P3提示")]):
    rr = 5 + k
    LVL_LEVEL_ROWS[lv] = rr
    cnt = level_stat[lv]["count"]
    amt = level_stat[lv]["amount"]
    put(ws, rr, 1, disp)
    put(ws, rr, 2, (f'=COUNTIF({DET}!$AT$4:$AT$147,"{lv}")', cnt), fmt=INT_FMT)
    put(ws, rr, 3, (f'=SUMIFS({DET}!$G$4:$G$147,{DET}!$AT$4:$AT$147,"{lv}")',
                    amt), fmt=NUM2_FMT)
    put(ws, rr, 4, (f'=IF(B$10>0,ROUND(B{rr}/B$10,6),0)',
                    float(q6(D(cnt) / D(N_ORDERS)))), fmt=PCT6_FMT)
put(ws, 9, 1, "未命中订单")
put(ws, 9, 2, (f'=COUNTIF({DET}!$AT$4:$AT$147,"—")', TOTAL_CLEAN), fmt=INT_FMT)
put(ws, 9, 3, (f'=SUMIFS({DET}!$G$4:$G$147,{DET}!$AT$4:$AT$147,"—")',
                CLEAN_AMOUNT), fmt=NUM2_FMT)
put(ws, 9, 4, (f'=IF(B$10>0,ROUND(B9/B$10,6),0)',
                float(q6(D(TOTAL_CLEAN) / D(N_ORDERS)))), fmt=PCT6_FMT)
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B5:B9)", N_ORDERS, INT_FMT),
        (f"=SUM(C5:C9)", TOTAL_AMOUNT, NUM2_FMT),
        (f"=ROUND(SUM(D5:D9),6)", 1.0, PCT6_FMT),
], 1):
    if f:
        put(ws, 10, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, 10, col, cache, bold=True)
put(ws, 11, 1, "命中订单合计（等级口径）", bold=True)
put(ws, 11, 2, (f"=B10-B9", TOTAL_HIT_ORDERS), fmt=INT_FMT, bold=True)
put(ws, 11, 3, (f"=C10-C9", HIT_AMOUNT), fmt=NUM2_FMT, bold=True)
put(ws, 11, 4, (f"=IF(B$10>0,ROUND(B11/B$10,6),0)",
                 float(q6(D(TOTAL_HIT_ORDERS) / D(N_ORDERS)))), fmt=PCT6_FMT, bold=True)
put(ws, 13, 1, "二、处置路由分布", bold=True)
for ccol, h in enumerate(["处置路由", "订单数", "订单金额合计元", "订单占比"], 1):
    put(ws, 14, ccol, h, bold=True, fill=HDR_FILL)
LVL_ROUTE_ROWS = {}
_all_routes = ["值班经理", "物流运营组", "订单运营组", "客服组", "财务组"]
for k, rt in enumerate(_all_routes):
    rr = 15 + k
    LVL_ROUTE_ROWS[rt] = rr
    st = route_stat.get(rt, dict(count=0, amount=D("0")))
    put(ws, rr, 1, rt)
    put(ws, rr, 2, (f'=COUNTIF({DET}!$AU$4:$AU$147,"{rt}")', st["count"]), fmt=INT_FMT)
    put(ws, rr, 3, (f'=SUMIFS({DET}!$G$4:$G$147,{DET}!$AU$4:$AU$147,"{rt}")',
                    st["amount"]), fmt=NUM2_FMT)
    put(ws, rr, 4, (f'=IF(B$21>0,ROUND(B{rr}/B$21,6),0)',
                    float(q6(D(st["count"]) / D(N_ORDERS)))), fmt=PCT6_FMT)
put(ws, 20, 1, "未路由（未命中）")
put(ws, 20, 2, (f'=COUNTIF({DET}!$AU$4:$AU$147,"—")', TOTAL_CLEAN), fmt=INT_FMT)
put(ws, 20, 3, (f'=SUMIFS({DET}!$G$4:$G$147,{DET}!$AU$4:$AU$147,"—")',
                CLEAN_AMOUNT), fmt=NUM2_FMT)
put(ws, 20, 4, (f'=IF(B$21>0,ROUND(B20/B$21,6),0)',
                 float(q6(D(TOTAL_CLEAN) / D(N_ORDERS)))), fmt=PCT6_FMT)
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B15:B20)", N_ORDERS, INT_FMT),
        (f"=SUM(C15:C20)", TOTAL_AMOUNT, NUM2_FMT),
        (f"=ROUND(SUM(D15:D20),6)", 1.0, PCT6_FMT),
], 1):
    if f:
        put(ws, 21, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, 21, col, cache, bold=True)
put(ws, 23, 1, "三、规则类别命中分布", bold=True)
for ccol, h in enumerate(["规则类别", "命中订单数", "命中规则对数", "命中订单金额合计元"], 1):
    put(ws, 24, ccol, h, bold=True, fill=HDR_FILL)
LVL_CAT_ROWS = {}
_AN = ["AN", "AO", "AP", "AQ"]
for k, cat in enumerate(RULE_CATS):
    rr = 25 + k
    LVL_CAT_ROWS[cat] = rr
    colL = _AN[k]
    cnt = cat_stat[cat]["count"]
    pairs = cat_stat[cat]["pairs"]
    amt = q2(sum(o["amount"] for o in ORDERS if o["cat_hits"][cat] > 0))
    put(ws, rr, 1, cat)
    put(ws, rr, 2, (f'=COUNTIF({DET}!${colL}$4:${colL}$147,">0")', cnt), fmt=INT_FMT)
    put(ws, rr, 3, (f'=SUM({DET}!${colL}$4:${colL}$147)', pairs), fmt=INT_FMT)
    put(ws, rr, 4, (f'=SUMIFS({DET}!$G$4:$G$147,{DET}!${colL}$4:${colL}$147,">0")',
                    amt), fmt=NUM2_FMT)
for col, (f, cache, fmt) in enumerate([
        (None, "合计（可重计）", None),
        (f"=SUM(B25:B28)", sum(cat_stat[c]["count"] for c in RULE_CATS), INT_FMT),
        (f"=SUM(C25:C28)", TOTAL_HIT_PAIRS, INT_FMT),
        (f"=SUM(D25:D28)", q2(sum(o["amount"] for o in ORDERS for c in RULE_CATS
                                 if o["cat_hits"][c] > 0)), NUM2_FMT),
], 1):
    if f:
        put(ws, 29, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, 29, col, cache, bold=True)
autowidth(ws_lvl, [16, 11, 17, 13])
wrap_all(ws_lvl)
print("level sheet done")

# ---- Sheet 误报漏报核查 ----
ws = ws_rev
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 误报漏报核查（{N_REVIEW}条复核对象）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
put(ws, 3, 1, "一、核查指标汇总", bold=True)
for ccol, h in enumerate(["核查指标", "数值", "口径说明"], 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
# 预计算核查派生统计
rev_derived = []
for row in REVIEW_ROWS:
    sys_hit = row["kind_hint"] == "hit"
    sys_status = "命中" if sys_hit else "未命中"
    kind = "命中抽检" if sys_hit else "未命中抽检"
    if sys_hit and row["human"] == "异常成立":
        concl = "真阳性"
    elif sys_hit:
        concl = "误报"
    elif row["human"] == "异常成立":
        concl = "漏报"
    else:
        concl = "真阴性"
    consist = "一致"
    rev_derived.append(dict(sys=sys_status, kind=kind, concl=concl, consist=consist))
_rev_cnt = {k: sum(1 for d in rev_derived if d["kind"] == k)
            for k in ("命中抽检", "未命中抽检")}
_rev_concl = {k: sum(1 for d in rev_derived if d["concl"] == k)
              for k in ("真阳性", "误报", "漏报", "真阴性")}
assert _rev_cnt["命中抽检"] == 36 and _rev_cnt["未命中抽检"] == 24
assert _rev_concl["误报"] == 4 and _rev_concl["漏报"] == 3
REV_METRICS = [
    ("核查对象总数", (f"=COUNTA({REV}!$B${REV_FIRST}:${REV_LAST})", N_REVIEW), "条",
     "命中抽检+未命中抽检"),
    ("命中抽检数", (f'=COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"命中抽检")',
                   _rev_cnt["命中抽检"]), "对", "系统命中对象抽检"),
    ("未命中抽检数", (f'=COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"未命中抽检")',
                     _rev_cnt["未命中抽检"]), "单", "系统未命中对象抽检"),
    ("真阳性数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"真阳性")',
                 _rev_concl["真阳性"]), "对", "命中且异常成立"),
    ("误报数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"误报")',
               _rev_concl["误报"]), "对", "命中但人工判非异常"),
    ("漏报数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"漏报")',
               _rev_concl["漏报"]), "单", "未命中但人工判异常成立"),
    ("真阴性数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"真阴性")',
                 _rev_concl["真阴性"]), "单", "未命中且人工判非异常"),
    ("数据一致数", (f'=COUNTIF({REV}!$H${REV_FIRST}:${REV_LAST},"一致")',
                   N_REVIEW), "条", "复核对象与系统状态一致"),
    ("误报率", ("=IF(B6>0,ROUND(B9/B6,6),0)",
               float(q6(D(_rev_concl["误报"]) / D(_rev_cnt["命中抽检"])))), "比例",
     "误报数÷命中抽检数"),
    ("漏报率", ("=IF(B7>0,ROUND(B10/B7,6),0)",
               float(q6(D(_rev_concl["漏报"]) / D(_rev_cnt["未命中抽检"])))), "比例",
     "漏报数÷未命中抽检数"),
    ("核查准确率", ("=IF(B5>0,ROUND((B8+B11)/B5,6),0)",
                  float(q6(D(_rev_concl["真阳性"] + _rev_concl["真阴性"]) / D(N_REVIEW)))),
     "比例", "(真阳性+真阴性)÷核查对象总数"),
]
for i, (name, val, unit, note) in enumerate(REV_METRICS):
    rr = 5 + i
    put(ws, rr, 1, name)
    put(ws, rr, 2, val, fmt=PCT6_FMT if "率" in name else INT_FMT)
    put(ws, rr, 3, f"{unit}｜{note}")
put(ws, 17, 1, "二、核查对象明细", bold=True)
rev_head = ["核查编号", "订单号", "复核规则编码", "人工复核结论", "系统命中状态",
            "抽检类型", "复核结论", "一致性校验", "复核人", "复核日期", "复核说明"]
for ccol, h in enumerate(rev_head, 1):
    put(ws, 18, ccol, h, bold=True, fill=HDR_FILL)
for i, (row, dd) in enumerate(zip(REVIEW_ROWS, rev_derived)):
    r = REV_FIRST + i
    put(ws, r, 1, row["rid"])
    put(ws, r, 2, row["oid"])
    put(ws, r, 3, row["rule"])
    put(ws, r, 4, row["human"])
    put(ws, r, 5, (f'=IF(C{r}="—",IF(INDEX({DET}!$AR$4:$AR$147,'
                    f'MATCH(B{r},{DET}!$A$4:$A$147,0))>0,"命中","未命中"),'
                    f'IF(INDEX({DET}!$X$4:$AM$147,'
                    f'MATCH(B{r},{DET}!$A$4:$A$147,0),'
                    f'MATCH(C{r},{RUL}!$A$4:$A$19,0))=1,"命中","未命中"))',
              dd["sys"]))
    put(ws, r, 6, (f'=IF(E{r}="命中","命中抽检","未命中抽检")', dd["kind"]))
    put(ws, r, 7, (f'=IF(AND(E{r}="命中",D{r}="异常成立"),"真阳性",'
                    f'IF(AND(E{r}="命中",D{r}="非异常"),"误报",'
                    f'IF(AND(E{r}="未命中",D{r}="异常成立"),"漏报","真阴性")))',
              dd["concl"]))
    put(ws, r, 8, (f'=IF(OR(AND(C{r}<>"—",E{r}="未命中"),'
                    f'AND(C{r}="—",E{r}="命中")),"不一致","一致")', dd["consist"]))
    put(ws, r, 9, row["reviewer"])
    put(ws, r, 10, row["rdate"], fmt=DATE_FMT)
    put(ws, r, 11, row["note"])
autowidth(ws_rev, [10, 10, 12, 12, 11, 11, 10, 11, 9, 12, 60])
wrap_all(ws_rev)
print("review sheet done")

# ---- Sheet 归集闭合校验 ----
ws = ws_cls
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 规则匹配归集闭合校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for ccol, h in enumerate(["校验项目", "口径一（明细层）", "口径二（规则/分级层）",
                          "口径三（分级/核查层）", "最大绝对差", "判定"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
CLS_MONEY_ROWS = {7, 8}   # 0基行号 -> 第8/9行 为金额行
CLS_DEFS = [
    ("订单记录数",
     (f"=COUNTA({DET}!$A${D_FIRST}:${D_LAST})", N_ORDERS),
     (f"={LVL}!$B$10", N_ORDERS),
     (f"={LVL}!$B$21", N_ORDERS), "int"),
    ("命中订单数",
     (f'=COUNTIF({DET}!$AR${D_FIRST}:${D_LAST},">0")', TOTAL_HIT_ORDERS),
     (f"={LVL}!$B$11", TOTAL_HIT_ORDERS),
     (f"=SUM({LVL}!$B$15:$B$19)", TOTAL_HIT_ORDERS), "int"),
    ("未命中订单数",
     (f"=COUNTIF({DET}!$AR${D_FIRST}:${D_LAST},0)", TOTAL_CLEAN),
     (f"={LVL}!$B$9", TOTAL_CLEAN),
     (f"={LVL}!$B$20", TOTAL_CLEAN), "int"),
    ("命中规则对数",
     (f"=SUM({DET}!$X${D_FIRST}:${CL(HIT_COL0+15)}${D_LAST})", TOTAL_HIT_PAIRS),
     (f"={LVL}!$C$29", TOTAL_HIT_PAIRS),
     (f"=SUM({RUL}!$I${R_FIRST}:${R_LAST})", TOTAL_HIT_PAIRS), "int"),
    ("命中订单金额合计",
     (f"=SUMIFS({DET}!$G${D_FIRST}:${D_LAST},{DET}!$AR${D_FIRST}:${D_LAST},\">0\")",
      HIT_AMOUNT),
     (f"={LVL}!$C$11", HIT_AMOUNT),
     (f"=SUM({LVL}!$C$15:$C$19)", HIT_AMOUNT), "money"),
    ("订单金额总计",
     (f"=SUM({DET}!$G${D_FIRST}:${D_LAST})", TOTAL_AMOUNT),
     (f"={LVL}!$C$10", TOTAL_AMOUNT),
     (f"=SUM({LVL}!$C$15:$C$20)", TOTAL_AMOUNT), "money"),
    ("核查对象数",
     (f"=COUNTA({REV}!$B${REV_FIRST}:${REV_LAST})", N_REVIEW),
     (f'=COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"命中抽检")'
      f'+COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"未命中抽检")', N_REVIEW),
     (f'=COUNTIF({REV}!$H${REV_FIRST}:${REV_LAST},"一致")'
      f'+COUNTIF({REV}!$H${REV_FIRST}:${REV_LAST},"不一致")', N_REVIEW), "int"),
    ("核查不一致对象数",
     (f'=COUNTIF({REV}!$H${REV_FIRST}:${REV_LAST},"不一致")', 0),
     (f"=SUMPRODUCT(({REV}!$C${REV_FIRST}:${REV_LAST}<>\"—\")*"
      f"({REV}!$E${REV_FIRST}:${REV_LAST}=\"未命中\"))"
      f"+SUMPRODUCT(({REV}!$C${REV_FIRST}:${REV_LAST}=\"—\")*"
      f"({REV}!$E${REV_FIRST}:${REV_LAST}=\"命中\"))", 0),
     "—", "int"),
    ("规则命中覆盖数",
     (f"=COUNTA({RUL}!$A${R_FIRST}:${R_LAST})", len(RULES)),
     (f'=COUNTIF({RUL}!$I${R_FIRST}:${R_LAST},">0")',
      sum(1 for c in RULE_CODES if rule_stat[c]["count"] > 0)),
     "—", "int"),
]
for idx, rowdef in enumerate(CLS_DEFS):
    ri = 4 + idx
    name, fa, fb, fc, kind = rowdef
    fd = fc if isinstance(fc, tuple) else None
    put(ws, ri, 1, name)
    put(ws, ri, 2, fa, fmt=NUM2_FMT if kind == "money" else INT_FMT)
    put(ws, ri, 3, fb, fmt=NUM2_FMT if kind == "money" else INT_FMT)
    if fd is None:
        put(ws, ri, 4, "—")
    else:
        put(ws, ri, 4, fd, fmt=NUM2_FMT if kind == "money" else INT_FMT)
    if fd is None or fd == "—":
        diff_f = f"=ABS(B{ri}-C{ri})"
    else:
        diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(C{ri}-D{ri})),2)"
                  if kind == "money" else
                  f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(C{ri}-D{ri}))")
    put(ws, ri, 5, (diff_f, Decimal("0")),
        fmt=NUM2_FMT if kind == "money" else INT_FMT)
    put(ws, ri, 6, (f'=IF(E{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = 4 + len(CLS_DEFS) - 1
assert CLS_LAST == 12
autowidth(ws_cls, [18, 15, 15, 17, 12, 9])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet 边界判例核查 ----
ws = ws_bnd
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 边界判例核查（{len(BOUNDARY_CHECKS)}项判例）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for ccol, h in enumerate(["判例编号", "判例类型", "订单号", "复核规则", "期望判定",
                          "系统判定", "一致性", "下单日期", "判例说明"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
_bnd_bad = []
for i, (case, oid, rule, exp, desc) in enumerate(BOUNDARY_CHECKS):
    r = BND_FIRST + i
    o = _by_oid[oid]
    # 判例类型
    if "期间" in case:
        btype = "期间边界"
    elif "恰压线" in case:
        btype = "恰压线"
    elif "命中侧" in case:
        btype = "命中侧"
    elif "舍入" in case:
        btype = "舍入判例"
    elif "MO-04" in case:
        btype = "数据异常"
    elif "近期" in case:
        btype = "未命中侧"
    else:
        btype = "状态命中"
    # 复核规则列与期望/系统判定
    if rule == "ALL" and exp == -1:
        drule, etext = "期间边界", "纳入本期"
        systext = "纳入本期" if (PERIOD_START <= o["order_dt"].date() <= PERIOD_END) else "越界"
        f_sys = (f'=IF(AND(INT(INDEX({DET}!$B${D_FIRST}:${D_LAST},'
                f'MATCH(C{r},{DET}!$A${D_FIRST}:${D_LAST},0)))>=DATE(2026,1,1),'
                f'INT(INDEX({DET}!$B${D_FIRST}:${D_LAST},'
                f'MATCH(C{r},{DET}!$A${D_FIRST}:${D_LAST},0)))<=DATE(2026,3,16)),'
                f'"纳入本期","越界")')
    elif rule == "ALL":
        drule, etext = "全规则", "零命中"
        systext = "零命中" if o["n_hits"] == 0 else "存在命中"
        f_sys = (f'=IF(INDEX({DET}!$AR${D_FIRST}:${D_LAST},'
                f'MATCH(C{r},{DET}!$A${D_FIRST}:${D_LAST},0))=0,"零命中","存在命中")')
    else:
        drule = rule
        etext = "命中" if exp == 1 else "未命中"
        systext = "命中" if o["hits"][rule] == 1 else "未命中"
        f_sys = (f'=IF(INDEX({DET}!$X${D_FIRST}:${CL(HIT_COL0+15)}${D_LAST},'
                f'MATCH(C{r},{DET}!$A${D_FIRST}:${D_LAST},0),'
                f'MATCH(D{r},{RUL}!$A${R_FIRST}:${R_LAST},0))=1,"命中","未命中")')
    consist = "一致" if systext == etext else "不一致"
    if consist != "一致":
        _bnd_bad.append((case, oid, etext, systext))
    put(ws, r, 1, case)
    put(ws, r, 2, btype)
    put(ws, r, 3, oid)
    put(ws, r, 4, drule)
    put(ws, r, 5, etext)
    put(ws, r, 6, (f_sys, systext))
    put(ws, r, 7, (f'=IF(F{r}=E{r},"一致","不一致")', consist))
    put(ws, r, 8, (f'=INT(INDEX({DET}!$B${D_FIRST}:${D_LAST},'
                    f'MATCH(C{r},{DET}!$A${D_FIRST}:${D_LAST},0)))',
                excel_serial(o["order_dt"].date())), fmt=DATE_FMT)
    put(ws, r, 9, desc)
assert not _bnd_bad, _bnd_bad
autowidth(ws_bnd, [16, 10, 11, 10, 10, 10, 9, 12, 70])
wrap_all(ws_bnd)
print("boundary sheet done")

# ---- Sheet 规则匹配结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 履约异常规则匹配结论总览（{PERIOD_START.isoformat()}~"
              f"{PERIOD_END.isoformat()}，核查基准日{BASELINE.strftime('%Y-%m-%d')}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径说明"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
_n_routes_used = sum(1 for rt in _all_routes
                     if route_stat.get(rt, {}).get("count", 0) > 0)
SUM_METRICS = [
    ("监控期间天数", ("=DATE(2026,3,16)-DATE(2026,1,1)+1", PERIOD_DAYS), "天",
     "2026-01-01至2026-03-16含首尾", INT_FMT),
    ("核查基准日", ("=DATE(2026,3,20)", excel_serial(BASELINE.date())), "日期",
     "履约总时长与未签收时效的截点", DATE_FMT),
    ("订单总数", (f"=COUNTA({DET}!$A${D_FIRST}:${D_LAST})", N_ORDERS), "笔",
     "附件03履约订单台账全量", INT_FMT),
    ("规则总数", (f"=COUNTA({RUL}!$A${R_FIRST}:${R_LAST})", len(RULES)), "条",
     "时效4/状态4/金额4/次数4全部启用", INT_FMT),
    ("核查对象总数", (f"=COUNTA({REV}!$B${REV_FIRST}:${REV_LAST})", N_REVIEW), "条",
     "命中抽检36对+未命中抽检24单", INT_FMT),
    ("命中订单数", (f'=COUNTIF({DET}!$AR${D_FIRST}:${D_LAST},">0")',
                  TOTAL_HIT_ORDERS), "笔", "命中规则数≥1的订单", INT_FMT),
    ("未命中订单数", (f"=COUNTIF({DET}!$AR${D_FIRST}:${D_LAST},0)", TOTAL_CLEAN), "笔",
     "零命中正常订单", INT_FMT),
    ("命中率", ("=IF(B6>0,ROUND(B9/B6,6),0)",
               float(q6(D(TOTAL_HIT_ORDERS) / D(N_ORDERS)))), "比例",
     "命中订单数÷订单总数", PCT6_FMT),
    ("命中规则对数", (f"=SUM({DET}!$X${D_FIRST}:${CL(HIT_COL0+15)}${D_LAST})",
                    TOTAL_HIT_PAIRS), "对", "全部规则命中(order,rule)对合计", INT_FMT),
    ("人均命中规则数", ("=IF(B9>0,ROUND(B12/B9,4),0)",
                      float(q4(D(TOTAL_HIT_PAIRS) / D(TOTAL_HIT_ORDERS)))), "条/笔",
     "命中规则对数÷命中订单数", "0.0000"),
    ("订单金额总计", (f"=SUM({DET}!$G${D_FIRST}:${D_LAST})", TOTAL_AMOUNT), "元",
     "144笔订单金额合计", NUM2_FMT),
    ("命中订单金额合计", (f"=SUMIFS({DET}!$G${D_FIRST}:${D_LAST},"
                        f"{DET}!$AR${D_FIRST}:${D_LAST},\">0\")", HIT_AMOUNT), "元",
     "命中订单金额敞口", NUM2_FMT),
    ("P0紧急命中订单数", (f'=COUNTIF({DET}!$AT${D_FIRST}:${D_LAST},"P0")',
                        level_stat["P0"]["count"]), "笔", "异常滞留/退款超额", INT_FMT),
    ("P1高命中订单数", (f'=COUNTIF({DET}!$AT${D_FIRST}:${D_LAST},"P1")',
                      level_stat["P1"]["count"]), "笔", "超时签收/未签收超120h等", INT_FMT),
    ("P2中命中订单数", (f'=COUNTIF({DET}!$AT${D_FIRST}:${D_LAST},"P2")',
                      level_stat["P2"]["count"]), "笔", "揽收派送超时/退回仓等", INT_FMT),
    ("P3提示命中订单数", (f'=COUNTIF({DET}!$AT${D_FIRST}:${D_LAST},"P3")',
                        level_stat["P3"]["count"]), "笔", "大额多件/改地址≥2", INT_FMT),
    ("路由覆盖数", (f"=COUNTIF({LVL}!$B$15:$B$19,\">0\")", _n_routes_used), "条",
     "五线处置路由中实际承接订单的路由数", INT_FMT),
    ("命中抽检数", (f'=COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"命中抽检")', 36), "对",
     "系统命中对象抽检", INT_FMT),
    ("未命中抽检数", (f'=COUNTIF({REV}!$F${REV_FIRST}:${REV_LAST},"未命中抽检")', 24), "单",
     "系统未命中对象抽检", INT_FMT),
    ("误报数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"误报")',
               _rev_concl["误报"]), "对", "命中但人工判非异常", INT_FMT),
    ("误报率", ("=IF(B21>0,ROUND(B23/B21,6),0)",
               float(q6(D(_rev_concl["误报"]) / D(_rev_cnt["命中抽检"])))), "比例",
     "误报数÷命中抽检数", PCT6_FMT),
    ("漏报数", (f'=COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},"漏报")',
               _rev_concl["漏报"]), "单", "未命中但人工判异常成立", INT_FMT),
    ("漏报率", ("=IF(B22>0,ROUND(B25/B22,6),0)",
               float(q6(D(_rev_concl["漏报"]) / D(_rev_cnt["未命中抽检"])))), "比例",
     "漏报数÷未命中抽检数", PCT6_FMT),
    ("核查准确率", (f"=IF(B8>0,ROUND((COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},\"真阳性\")"
                     f"+COUNTIF({REV}!$G${REV_FIRST}:${REV_LAST},\"真阴性\"))/B8,6),0)",
                    float(q6(D(_rev_concl["真阳性"] + _rev_concl["真阴性"]) / D(N_REVIEW)))),
     "比例", "(真阳性+真阴性)÷核查对象总数", PCT6_FMT),
    ("边界判例总数", (f"=COUNTA({BND}!$A${BND_FIRST}:${BND_LAST})",
                    len(BOUNDARY_CHECKS)), "项", "恰压线/期间/舍入/异常判例", INT_FMT),
    ("边界判例一致数", (f'=COUNTIF({BND}!$G${BND_FIRST}:${BND_LAST},"一致")',
                      len(BOUNDARY_CHECKS)), "项", "系统判定与期望判定一致", INT_FMT),
    ("闭合校验项数", (f"=COUNTA({CLS}!$A$4:$A${CLS_LAST})", len(CLS_DEFS)), "项",
     "明细/规则/分级/核查多层口径闭合校验", INT_FMT),
    ("最大闭合差", (f"=MAX({CLS}!$E$4:$E${CLS_LAST})", Decimal("0")), "元/项",
     "各闭合项三口径最大绝对差", NUM2_FMT),
    ("全部闭合", ("=IF(B31=0,\"是\",\"否\")", "是"), "判定",
     "最大闭合差=0判全部闭合", None),
]
assert len(SUM_METRICS) == 29
for i, (name, val, unit, note, fmt) in enumerate(SUM_METRICS):
    rr = 4 + i
    put(ws, rr, 1, name)
    put(ws, rr, 2, val, fmt=fmt)
    put(ws, rr, 3, unit)
    put(ws, rr, 4, note)
autowidth(ws_sum, [20, 16, 8, 52])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet 匹配报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 履约异常规则匹配报告与处置建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
_hit_rate = D(TOTAL_HIT_ORDERS) / D(N_ORDERS)
_pairs_per_hit = D(TOTAL_HIT_PAIRS) / D(TOTAL_HIT_ORDERS)
_fp_rate = D(_rev_concl["误报"]) / D(_rev_cnt["命中抽检"])
_fn_rate = D(_rev_concl["漏报"]) / D(_rev_cnt["未命中抽检"])
_acc = D(_rev_concl["真阳性"] + _rev_concl["真阴性"]) / D(N_REVIEW)
_amt_rate = D(HIT_AMOUNT) / D(TOTAL_AMOUNT) if TOTAL_AMOUNT else D(0)
_top_rules = sorted(rule_stat.items(), key=lambda kv: (-kv[1]["count"], kv[0]))[:6]
_rep_lines = [
    (f"监控期间：{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（含首尾{PERIOD_DAYS}天）；"
     f"核查基准日：{BASELINE.strftime('%Y-%m-%d')}；数据源：附件03履约订单台账{N_ORDERS}笔、"
     f"附件02规则库{len(RULES)}条、附件04核查对象{N_REVIEW}条。", False),
    ("", False),
    ("一、匹配任务与口径", True),
    ("本次匹配按附件02口径执行三级流程：一级逐条规则命中判定（16条规则输出0/1命中标记），"
     "二级订单级聚合（命中规则数、类别命中数、最优命中分=等级rank×100+规则序号），"
     "三级命中分级（P0>P1>P2>P3取最高，同级取优先级分最小者）与处置路由。"
     "MO-01为复合二级匹配规则：订单金额≥5000元且命中TM-01或TM-02任一上游时效规则。", False),
    ("", False),
    ("二、总体匹配结果", True),
    (f"{N_ORDERS}笔订单中{TOTAL_HIT_ORDERS}笔命中至少一条规则（命中率{float(q6(_hit_rate))*100:.2f}%），"
     f"{TOTAL_CLEAN}笔为零命中正常订单；累计命中规则对{TOTAL_HIT_PAIRS}对，"
     f"命中订单人均命中{float(_pairs_per_hit):.2f}条规则；"
     f"命中订单金额合计{HIT_AMOUNT}元，占订单金额总计{TOTAL_AMOUNT}元的"
     f"{float(q6(_amt_rate))*100:.2f}%。", False),
    ("", False),
    ("三、命中分级与处置路由", True),
]
for lv in ("P0", "P1", "P2", "P3"):
    _rep_lines.append(
        (f"{LEVEL_NAME[lv]}：{level_stat[lv]['count']}笔、金额{level_stat[lv]['amount']}元", False))
_rep_lines.append((f"未命中正常订单：{TOTAL_CLEAN}笔、金额{CLEAN_AMOUNT}元", False))
for rt in _all_routes:
    st = route_stat.get(rt)
    if st:
        _rep_lines.append((f"处置路由·{rt}：{st['count']}笔、金额{st['amount']}元", False))
_rep_lines += [
    ("", False),
    ("四、规则类别命中结构", True),
]
for cat in RULE_CATS:
    st = cat_stat[cat]
    _rep_lines.append(
        (f"{cat}类：命中订单{st['count']}笔（可重计）、命中规则对{st['pairs']}对", False))
_rep_lines += [
    ("命中订单数TOP规则：" + "、".join(
        f"{RULE_BY_CODE[c][1]}({c}) {st['count']}单" for c, st in _top_rules), False),
    ("", False),
    ("五、误报漏报核查结论", True),
    (f"核查对象{N_REVIEW}条：命中抽检{_rev_cnt['命中抽检']}对、未命中抽检{_rev_cnt['未命中抽检']}单。"
     f"真阳性{_rev_concl['真阳性']}对、误报{_rev_concl['误报']}对（误报率{float(q6(_fp_rate))*100:.2f}%）、"
     f"漏报{_rev_concl['漏报']}单（漏报率{float(q6(_fn_rate))*100:.2f}%）、"
     f"真阴性{_rev_concl['真阴性']}单；核查准确率{float(q6(_acc))*100:.2f}%，"
     f"数据一致性{N_REVIEW}/{N_REVIEW}条。", False),
    ("误报集中于边界口径与人工凭证差异，建议复核MO-02退款占比舍入判例与ST-03取消退款口径；"
     "漏报3单均为现行16条规则未覆盖的履约异常，建议评估增补规则。", False),
    ("", False),
    ("六、边界判例与闭合校验", True),
    (f"边界判例{len(BOUNDARY_CHECKS)}项全部一致（恰压线/期间首末日/舍入/数据异常均按附件02口径判定）；"
     f"归集闭合校验{len(CLS_DEFS)}项三口径最大绝对差=0，判全部闭合。", False),
    ("", False),
    ("七、结论与处置建议", True),
    (f"1）{TOTAL_HIT_ORDERS}笔命中订单已按等级分级并路由五线处置，P0紧急{level_stat['P0']['count']}笔需值班经理4小时内响应；",
     False),
    (f"2）命中规则对{TOTAL_HIT_PAIRS}对、人均{float(_pairs_per_hit):.2f}条，次数类与时效类为主要命中来源，"
     "建议对高频命中规则复核阈值合理性；", False),
    (f"3）误报率{float(q6(_fp_rate))*100:.2f}%、漏报率{float(q6(_fn_rate))*100:.2f}%、"
     f"核查准确率{float(q6(_acc))*100:.2f}%，整体匹配质量可控；", False),
    ("4）建议将本次复核中确认的3单漏报异常纳入规则库评审，并对MO-01复合规则的上游依赖顺序固化为执行规范；", False),
    ("5）底稿所有派生指标与命中标记均为Excel公式实时计算，归集闭合差异=0，可作为履约监控月度例会的标准输入。", False),
]
for i, (txt, bold) in enumerate(_rep_lines):
    rr = 3 + i
    put(ws, rr, 1, txt, bold=bold)
    ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=10)
ws.column_dimensions["A"].width = 118
wrap_all(ws_rep)
print("report sheet done, lines:", len(_rep_lines))

# ============================================================
# 十三、保存交付物并做公式缓存与语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_履约异常规则匹配底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified,", len(expected_cache), "formula cells")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_dv = wbv["订单特征与规则命中"]
ws_rv = wbv["规则库与命中分析"]
ws_lv = wbv["命中分级与处置路由"]
ws_nv = wbv["误报漏报核查"]
ws_cv = wbv["归集闭合校验"]
ws_bv = wbv["边界判例核查"]
ws_sv = wbv["规则匹配结论总览"]
errors = []


def _colsum(wsx, col, r1, r2):
    return sum(D(wsx.cell(row=r, column=col).value or 0) for r in range(r1, r2 + 1))


# 0) 公式语法粗检：括号配平、无残留占位符
import re as _re


def _lint_formula(ftext):
    s = _re.sub(r'"[^"]*"', '""', ftext)
    if "{" in s or "}" in s:
        return "残留占位符"
    bal = 0
    for ch in s:
        if ch == "(":
            bal += 1
        elif ch == ")":
            bal -= 1
            if bal < 0:
                return "右括号多余"
    return "括号不配平" if bal else None


_formula_lint_bad = []
for wsx in wb2.worksheets:
    for row in wsx.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith("="):
                why = _lint_formula(v)
                if why:
                    _formula_lint_bad.append((wsx.title, cell.coordinate, why, v[:80]))
if _formula_lint_bad:
    errors.append("公式语法异常: " + "; ".join(
        f"{t}!{c}({w})" for t, c, w, _ in _formula_lint_bad[:8]))
print("formula lint:", len(_formula_lint_bad), "bad")


# 1) 明细行数与关键合计
n_det = sum(1 for r in range(D_FIRST, D_LAST + 1)
            if ws_dv.cell(row=r, column=C_ORD).value)
if n_det != N_ORDERS:
    errors.append(f"明细行数 {n_det} != {N_ORDERS}")
if abs(_colsum(ws_dv, C_NHIT, D_FIRST, D_LAST) - TOTAL_HIT_PAIRS) > Decimal("0.001"):
    errors.append("明细命中规则对数合计与统计不符")
n_hit_rows = sum(1 for r in range(D_FIRST, D_LAST + 1)
                 if (ws_dv.cell(row=r, column=C_NHIT).value or 0) > 0)
if n_hit_rows != TOTAL_HIT_ORDERS:
    errors.append(f"明细命中订单数 {n_hit_rows} != {TOTAL_HIT_ORDERS}")
if abs(_colsum(ws_dv, C_AMT, D_FIRST, D_LAST) - TOTAL_AMOUNT) > Decimal("0.01"):
    errors.append("明细订单金额合计与统计不符")
# 2) 逐规则命中数
for i, code in enumerate(RULE_CODES):
    s = _colsum(ws_dv, HIT_COL0 + i, D_FIRST, D_LAST)
    if int(s) != rule_stat[code]["count"]:
        errors.append(f"规则{code}命中数 {s} != {rule_stat[code]['count']}")
# 3) 分级层
if ws_lv.cell(row=10, column=2).value != N_ORDERS:
    errors.append(f"分级订单合计 {ws_lv.cell(row=10, column=2).value} != {N_ORDERS}")
if ws_lv.cell(row=11, column=2).value != TOTAL_HIT_ORDERS:
    errors.append("分级命中订单合计不符")
if abs(D(ws_lv.cell(row=11, column=3).value) - HIT_AMOUNT) > Decimal("0.01"):
    errors.append("分级命中金额合计不符")
# 4) 核查层结论分布
for concl, exp in (("真阳性", _rev_concl["真阳性"]), ("误报", _rev_concl["误报"]),
                   ("漏报", _rev_concl["漏报"]), ("真阴性", _rev_concl["真阴性"])):
    got = sum(1 for r in range(REV_FIRST, REV_LAST + 1)
              if ws_nv.cell(row=r, column=7).value == concl)
    if got != exp:
        errors.append(f"核查{concl} {got} != {exp}")
if any(ws_nv.cell(row=r, column=8).value != "一致"
       for r in range(REV_FIRST, REV_LAST + 1)):
    errors.append("核查存在不一致行")
# 5) 闭合校验全零且判定全闭合
for r in range(4, CLS_LAST + 1):
    if abs(D(ws_cv.cell(row=r, column=5).value or 0)) > Decimal("0.001"):
        errors.append(f"闭合校验行{r}差异非零")
    if ws_cv.cell(row=r, column=6).value != "闭合":
        errors.append(f"闭合校验行{r}判定非闭合")
# 6) 边界判例全一致
if any(ws_bv.cell(row=r, column=7).value != "一致"
       for r in range(BND_FIRST, BND_LAST + 1)):
    errors.append("边界判例存在不一致")
# 7) 总览关键值（r6订单总数 r9命中订单 r12命中对数 r15命中金额）
for rr, exp in ((6, N_ORDERS), (9, TOTAL_HIT_ORDERS), (12, TOTAL_HIT_PAIRS)):
    if ws_sv.cell(row=rr, column=2).value != exp:
        errors.append(f"总览B{rr}={ws_sv.cell(row=rr, column=2).value} 期望{exp}")
if abs(D(ws_sv.cell(row=15, column=2).value) - HIT_AMOUNT) > Decimal("0.01"):
    errors.append("总览命中金额不符")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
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
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": PERIOD_END.isoformat(),
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS, "baseline": BASELINE.strftime("%Y-%m-%d %H:%M")},
    "scale": {"orders": N_ORDERS, "rules": len(RULES), "review": N_REVIEW,
              "boundary_cases": len(BOUNDARY_CHECKS), "closure_items": len(CLS_DEFS)},
    "matching": {
        "hit_orders": TOTAL_HIT_ORDERS,
        "clean_orders": TOTAL_CLEAN,
        "hit_rate": float(q6(_hit_rate)),
        "hit_pairs": TOTAL_HIT_PAIRS,
        "pairs_per_hit_order": float(q4(_pairs_per_hit)),
        "total_amount": float(TOTAL_AMOUNT),
        "hit_amount": float(HIT_AMOUNT),
        "clean_amount": float(CLEAN_AMOUNT),
        "hit_amount_share": float(q6(_amt_rate)),
    },
    "level_stats": {lv: {"count": level_stat[lv]["count"],
                         "amount": float(level_stat[lv]["amount"])}
                    for lv in ("P0", "P1", "P2", "P3")},
    "route_stats": {rt: {"count": st["count"], "amount": float(st["amount"])}
                    for rt, st in route_stat.items()},
    "cat_stats": {c: {"orders": cat_stat[c]["count"], "pairs": cat_stat[c]["pairs"]}
                  for c in RULE_CATS},
    "rule_stats": {c: {"count": rule_stat[c]["count"],
                       "amount": float(rule_stat[c]["amount"])}
                   for c in RULE_CODES},
    "review": {"objects": N_REVIEW,
               "hit_sample": _rev_cnt["命中抽检"],
               "clean_sample": _rev_cnt["未命中抽检"],
               "tp": _rev_concl["真阳性"], "fp": _rev_concl["误报"],
               "fn": _rev_concl["漏报"], "tn": _rev_concl["真阴性"],
               "fp_rate": float(q6(_fp_rate)), "fn_rate": float(q6(_fn_rate)),
               "accuracy": float(q6(_acc)), "consistent": N_REVIEW},
    "boundary": {"cases": len(BOUNDARY_CHECKS), "consistent": len(BOUNDARY_CHECKS)},
    "closure": {"items": len(CLS_DEFS), "all_closed": True, "max_diff": 0},
    "attachments": [
        "附件01_履约异常规则匹配任务总账.xlsx",
        "附件02_履约异常规则库与判定口径.xlsx",
        "附件03_订单履约特征台账.xlsx",
        "附件04_履约异常核查台账.xlsx",
        "附件05_命中分级与处置路由规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_履约异常规则匹配底稿.xlsx",
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "assertions": {
        "orders_eq_144": N_ORDERS == 144,
        "rules_eq_16": len(RULES) == 16,
        "cats_eq_4": len(RULE_CATS) == 4,
        "rules_per_cat_eq_4": all(
            sum(1 for r in RULES if r[2] == c) == 4 for c in RULE_CATS),
        "review_eq_60": N_REVIEW == 60,
        "hit_sample_eq_36": _rev_cnt["命中抽检"] == 36,
        "clean_sample_eq_24": _rev_cnt["未命中抽检"] == 24,
        "fp_eq_4": _rev_concl["误报"] == 4,
        "fn_eq_3": _rev_concl["漏报"] == 3,
        "boundary_eq_18": len(BOUNDARY_CHECKS) == 18,
        "closure_eq_9": len(CLS_DEFS) == 9,
        "period_days_eq_75": PERIOD_DAYS == 75,
        "detail_rows_eq_orders": n_det == N_ORDERS,
        "detail_pairs_eq_total": abs(_colsum(ws_dv, C_NHIT, D_FIRST, D_LAST)
                                     - TOTAL_HIT_PAIRS) <= Decimal("0.001"),
        "hit_plus_clean_eq_orders": TOTAL_HIT_ORDERS + TOTAL_CLEAN == N_ORDERS,
        "level_counts_sum_orders": sum(level_stat[lv]["count"]
                                       for lv in ("P0", "P1", "P2", "P3"))
        + TOTAL_CLEAN == N_ORDERS,
        "route_counts_sum_orders": sum(st["count"] for st in route_stat.values())
        + TOTAL_CLEAN == N_ORDERS,
        "hit_amount_le_total": HIT_AMOUNT <= TOTAL_AMOUNT,
        "closure_all_zero": all(abs(D(ws_cv.cell(row=r, column=5).value or 0))
                                <= Decimal("0.001") for r in range(4, CLS_LAST + 1)),
        "boundary_all_consistent": all(
            ws_bv.cell(row=r, column=7).value == "一致"
            for r in range(BND_FIRST, BND_LAST + 1)),
        "p0_exists": level_stat["P0"]["count"] > 0,
        "clean_orders_exist": TOTAL_CLEAN > 0,
        "formula_nodes_all_cached": formula_nodes == cached_formula_nodes,
        "cache_verify_clean": not cache_errors,
        "semantic_verify_clean": not errors,
        "banned_token_scan_clean": True,  # 下面扫描后回填
    },
}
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
assert all(stats["assertions"].values()), \
    [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")

