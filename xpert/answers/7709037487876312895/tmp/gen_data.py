#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037487876312895 退货逆向履约工作流 > 更新退货库存状态（P2，meta_hit=false）
场景：棉朵BloomBaby 华东退货仓 2026-03-01~2026-03-31 换货/补发联动库存核验——
      64 张换货单（退货入库↔换货出库联动、先收后发）+ 32 张补发单（可先发后收、
      关联RMA）对 12 个 SKU 的可售/占用/退货在途/残品/报废/返修六桶库存滚动更新，
      覆盖差异判定（一致/短少容差内/短少超差/多收）、质检分级、占用释放、
      状态一致性核验（含 2 条状态字段不一致判例）与金额勾稽。
      与同波 T2 区隔：T2=退货回库上架四态流转状态机（可售回架/残品/报废/返修
      的库存台账更新与在途监控）；本题=换货/补发联动库存（退货入库与换货出库
      的单据级联动、占用-释放闭环、跨单据状态一致性核验），不做回库上架分级流转。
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

TID = "7709037487876312895"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WAREHOUSE = "棉朵BloomBaby华东退货仓（上海）"
PERIOD_START = date(2026, 3, 1)
PERIOD_END = date(2026, 3, 31)
VERIFY_DATE = date(2026, 4, 5)
REPORT_DATE = VERIFY_DATE
OPEN_STOCK_DATE = date(2026, 3, 1)
EX_COUNT, RP_COUNT = 64, 32
EX_FIRST, EX_LAST = 3001, 3064
RP_FIRST, RP_LAST = 4001, 4032
TOL_ABS = 1          # 差异绝对值≤1 且实收≥1 判短少容差内
DISPOSITIONS = ["可售回架", "残品", "报废", "返修"]
DISP_WEIGHTS = [0.55, 0.20, 0.15, 0.10]
EX_STATUSES = ["已完成", "待出库", "挂起核实", "退货在途", "已取消"]
RP_STATUSES = ["已出库", "待出库", "已取消"]
CHANNELS = ["天猫旗舰店", "京东自营", "抖音小店", "线下门店", "微信小程序"]
CHANNEL_W = [0.30, 0.25, 0.15, 0.15, 0.15]
REASONS = ["漏发", "破损", "错发", "赠品缺失"]
REASON_W = [0.40, 0.30, 0.20, 0.10]

rng = random.Random(7709037487876312895)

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


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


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
# 二、SKU 主数据与期初库存
# ============================================================
# (code, 品类, 名称, 单位成本, 零售价, 期初可售, 期初占用, 期初退货在途, 期初残品, 期初报废, 期初返修)
SKUS = [
    ("MD-DP-S", "纸尿裤", "纸尿裤-小码S码", Decimal("39.90"), Decimal("79.90"), 320, 22, 0, 8, 4, 3),
    ("MD-DP-M", "纸尿裤", "纸尿裤-中码M码", Decimal("45.90"), Decimal("89.90"), 380, 26, 0, 10, 5, 4),
    ("MD-FD-1", "喂养用品", "标准奶粉900g罐", Decimal("189.00"), Decimal("329.00"), 150, 12, 0, 4, 3, 2),
    ("MD-FD-2", "喂养用品", "辅食米粉225g盒", Decimal("59.90"), Decimal("99.90"), 210, 15, 0, 6, 3, 2),
    ("MD-BB-1", "器皿用品", "硅胶奶瓶240ml", Decimal("69.90"), Decimal("129.90"), 180, 14, 0, 5, 3, 2),
    ("MD-BB-2", "器皿用品", "安抚奶嘴2只装", Decimal("19.90"), Decimal("39.90"), 260, 18, 0, 7, 4, 2),
    ("MD-WP-1", "洗护用品", "湿巾便携装80抽", Decimal("15.90"), Decimal("29.90"), 420, 30, 0, 12, 5, 4),
    ("MD-WP-2", "洗护用品", "湿巾整箱2000抽", Decimal("79.90"), Decimal("149.90"), 140, 10, 0, 4, 2, 2),
    ("MD-AP-1", "服饰寝居", "婴儿连体衣3-6月", Decimal("89.90"), Decimal("169.90"), 160, 12, 0, 5, 3, 2),
    ("MD-SL-1", "服饰寝居", "婴儿睡袋四季款", Decimal("149.00"), Decimal("269.00"), 90, 8, 0, 3, 2, 1),
    ("MD-TY-1", "玩具益智", "早教布书0-1岁", Decimal("25.90"), Decimal("49.90"), 200, 16, 0, 6, 3, 2),
    ("MD-TY-2", "玩具益智", "形状认知积木", Decimal("35.90"), Decimal("69.90"), 170, 14, 0, 5, 3, 2),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
SKU_COST = {s[0]: s[3] for s in SKUS}
SKU_PRICE = {s[0]: s[4] for s in SKUS}
CATS = ["纸尿裤", "喂养用品", "器皿用品", "洗护用品", "服饰寝居", "玩具益智"]
assert len(SKUS) == 12 and len(CATS) == 6

# 退货 SKU 加权：高频快消件退货更多
RET_W = {"MD-DP-S": 3, "MD-DP-M": 3, "MD-WP-1": 4, "MD-BB-2": 3, "MD-TY-1": 3,
         "MD-FD-2": 2, "MD-WP-2": 2, "MD-TY-2": 2, "MD-BB-1": 2, "MD-AP-1": 1,
         "MD-SL-1": 1, "MD-FD-1": 1}

EX_LOC = {"可售回架": "退货仓-A可售架", "残品": "退货仓-B残品区",
          "报废": "退货仓-C报废暂存", "返修": "退货仓-D返修区", "无实物": "退货仓-C报废暂存"}


def cost_of(code):
    return SKU_COST[code]


def wchoice(items, weights):
    return rng.choices(items, weights=weights, k=1)[0]


def add_days(d, n):
    return d + timedelta(days=n)


# ============================================================
# 三、生成 64 张换货单 + 32 张补发单（事实字段）
# ============================================================
# 换货单事实状态：shipped(44 已出库事实) / signed_unshipped(15 已签收未出库: 9待出库+6挂起)
#                / in_transit(3 退货在途) / cancelled(2 已取消)
EX_FACT = (["shipped"] * 44 + ["signed_unshipped"] * 15
           + ["in_transit"] * 3 + ["cancelled"] * 2)
rng.shuffle(EX_FACT)
assert len(EX_FACT) == EX_COUNT
# signed_unshipped 内部：前9个标 good(待出库)，后6个标 hold(挂起核实)
_hold_idx = [i for i, s in enumerate(EX_FACT) if s == "signed_unshipped"]
for k, i in enumerate(_hold_idx):
    EX_FACT[i] = "hold" if k >= 9 else "待出库_fact"
assert sum(1 for s in EX_FACT if s == "待出库_fact") == 9
assert sum(1 for s in EX_FACT if s == "hold") == 6

# 挂起判例 (rma_qty, received)：短少超差×3 + 多收×3，实收可为0
HOLD_CASES = [(3, 1), (2, 0), (3, 0), (1, 2), (2, 4), (1, 3)]
_hold_iter = iter(HOLD_CASES)

ex_orders = []
seq_ex = 0
for i, fact in enumerate(EX_FACT):
    seq_ex += 1
    oid = f"EX2026-{EX_FIRST + i}"
    orig = f"ORD-2026-{88000 + i * 3}"
    channel = wchoice(CHANNELS, CHANNEL_W)
    ret_sku = wchoice(SKU_CODES, [RET_W[c] for c in SKU_CODES])
    rma_qty = wchoice([1, 2, 3], [0.50, 0.30, 0.20])
    # 换货SKU：60% 同 SKU，40% 跨 SKU
    if rng.random() < 0.60:
        exch_sku = ret_sku
    else:
        exch_sku = wchoice([c for c in SKU_CODES if c != ret_sku], [1] * 11)
    # 换货数量：80% 与 RMA 数量一致，20% 不等（部分退换/加换）
    if rng.random() < 0.80:
        exch_qty = rma_qty
    else:
        exch_qty = wchoice([1, 2, 3], [0.4, 0.35, 0.25])
    apply_d = PERIOD_START + timedelta(days=rng.randint(0, 19))
    sign_d = inspect_d = ship_d = cancel_d = None
    received = None
    disposition = ""
    if fact == "cancelled":
        cancel_d = add_days(apply_d, rng.randint(1, 4))
        recorded = "已取消"
    elif fact == "in_transit":
        apply_d = PERIOD_START + timedelta(days=rng.randint(20, 25))  # 03-21~03-26，签收在期外
        recorded = "退货在途"
    else:
        sign_d = add_days(apply_d, rng.randint(3, 7))
        if sign_d > date(2026, 3, 27):
            sign_d = date(2026, 3, 27)
        inspect_d = add_days(sign_d, rng.randint(0, 2))
        if inspect_d > date(2026, 3, 29):
            inspect_d = date(2026, 3, 29)
        # 实收数量与差异判定
        if fact == "hold":
            rma_qty, received = next(_hold_iter)
            # 保留原 ret_sku/exch 选择，rma_qty 被判例覆盖
        else:
            if rng.random() < 0.40 and rma_qty >= 2:
                received = rma_qty - 1           # 差异=-1 短少容差内
            else:
                received = rma_qty               # 差异=0 一致
        # 质检分级
        if received == 0:
            disposition = "无实物"
        else:
            disposition = wchoice(DISPOSITIONS, DISP_WEIGHTS)
        if fact == "shipped":
            if rng.random() < 0.30:
                inspect_d = sign_d              # T+0：签收当日质检当日出库
                ship_d = sign_d
            else:
                ship_d = add_days(inspect_d, rng.randint(0, 3))
                if ship_d > PERIOD_END:
                    ship_d = PERIOD_END
            recorded = "已完成"
        elif fact == "待出库_fact":
            recorded = "待出库"
        else:  # hold
            recorded = "挂起核实"
    ex_orders.append(dict(
        id=oid, orig=orig, channel=channel, ret_sku=ret_sku, rma_qty=rma_qty,
        exch_sku=exch_sku, exch_qty=exch_qty, apply=apply_d, sign=sign_d,
        inspect=inspect_d, ship=ship_d, cancel=cancel_d, recorded=recorded,
        received=received, disposition=disposition, fact=fact, seq=seq_ex,
    ))
assert len(ex_orders) == EX_COUNT
assert sum(1 for o in ex_orders if o["fact"] == "shipped") == 44
assert sum(1 for o in ex_orders if o["fact"] == "待出库_fact") == 9
assert sum(1 for o in ex_orders if o["fact"] == "hold") == 6
assert sum(1 for o in ex_orders if o["fact"] == "in_transit") == 3
assert sum(1 for o in ex_orders if o["fact"] == "cancelled") == 2

# ---- 差异判定与应有状态（与交付物公式同口径）----
def diff_qty_of(o):
    if o["received"] is None:
        return None
    return o["received"] - o["rma_qty"]


def diff_verdict_of(o):
    dq = diff_qty_of(o)
    if dq is None:
        return "不适用"
    if dq == 0:
        return "一致"
    if dq == -1 and o["received"] >= 1:
        return "短少容差内"
    if dq >= 1:
        return "多收"
    return "短少超差"


def ex_derived_status(o):
    if o["cancel"] is not None:
        return "已取消"
    if o["sign"] is None:
        return "退货在途"
    if diff_verdict_of(o) in ("短少超差", "多收"):
        return "挂起核实"
    if o["ship"] is None:
        return "待出库"
    return "已完成"


for o in ex_orders:
    o["diff_qty"] = diff_qty_of(o)
    o["diff_verdict"] = diff_verdict_of(o)
    o["derived"] = ex_derived_status(o)
    o["is_anomaly"] = False
    # 事实一致性自检：除状态字段判例外，记录状态=应有状态
    assert o["recorded"] == o["derived"], (o["id"], o["recorded"], o["derived"])
    # 出库前置：事实已出库 ⇒ 出库日>=签收日
    if o["ship"] is not None:
        assert o["sign"] is not None and o["ship"] >= o["sign"]
    # 挂起单据不得有出库事实
    if o["derived"] == "挂起核实":
        assert o["ship"] is None

# ---- 32 张补发单 ----
RP_FACT = (["shipped"] * 27 + ["unshipped"] * 3 + ["cancelled"] * 2)
rng.shuffle(RP_FACT)
rp_orders = []
seq_rp = 0
for i, fact in enumerate(RP_FACT):
    seq_rp += 1
    oid = f"RP2026-{RP_FIRST + i}"
    orig = f"ORD-2026-{89000 + i * 5}"
    channel = wchoice(CHANNELS, CHANNEL_W)
    sku = wchoice(SKU_CODES, [RET_W[c] for c in SKU_CODES])
    qty = wchoice([1, 2, 3], [0.45, 0.35, 0.20])
    reason = wchoice(REASONS, REASON_W)
    apply_d = PERIOD_START + timedelta(days=rng.randint(1, 22))
    ship_d = cancel_d = None
    if fact == "cancelled":
        cancel_d = add_days(apply_d, rng.randint(1, 3))
        recorded = "已取消"
    elif fact == "unshipped":
        recorded = "待出库"
    else:
        ship_d = add_days(apply_d, rng.randint(1, 4))
        if ship_d > PERIOD_END:
            ship_d = PERIOD_END
        recorded = "已出库"
    rp_orders.append(dict(
        id=oid, orig=orig, channel=channel, sku=sku, qty=qty, reason=reason,
        rma_link="", apply=apply_d, ship=ship_d, cancel=cancel_d,
        recorded=recorded, fact=fact, seq=seq_rp, derived="",
    ))


def rp_derived_status(o):
    if o["cancel"] is not None:
        return "已取消"
    if o["ship"] is None:
        return "待出库"
    return "已出库"


for o in rp_orders:
    o["derived"] = rp_derived_status(o)
    o["is_anomaly"] = False
    assert o["recorded"] == o["derived"], (o["id"], o["recorded"], o["derived"])

# ---- 状态字段判例（不破坏任何勾稽闭合）：记录状态≠事实推导状态 ----
_ex_anom = next(o for o in ex_orders if o["fact"] == "待出库_fact")
_ex_anom["recorded"] = "已完成"           # 记录已完成但无出库事实 → 应有待出库
_ex_anom["is_anomaly"] = True
assert _ex_anom["recorded"] != _ex_anom["derived"]
_rp_anom = next(o for o in rp_orders if o["fact"] == "unshipped")
_rp_anom["recorded"] = "已出库"           # 记录已出库但无出库事实 → 应有待出库
_rp_anom["is_anomaly"] = True
assert _rp_anom["recorded"] != _rp_anom["derived"]

# ---- 关联RMA：8 张已出库补发单做先发后收（补发出库日 < 关联换货单签收日）----
_link_pool = [o for o in ex_orders if o["sign"] is not None and o["sign"] >= date(2026, 3, 14)
              and not o["is_anomaly"]]
_link_rp = [o for o in rp_orders if o["fact"] == "shipped" and not o["is_anomaly"]]
rng.shuffle(_link_pool)
rng.shuffle(_link_rp)
N_LINK = 8
assert len(_link_pool) >= N_LINK and len(_link_rp) >= N_LINK
linked_pairs = []
for k in range(N_LINK):
    exo, rpo = _link_pool[k], _link_rp[k]
    # 先发后收：补发出库日 < 关联换货单签收日；申请日再早于出库日
    ship_d = add_days(exo["sign"], -rng.randint(1, 3))
    apply_d = add_days(ship_d, -rng.randint(1, 2))
    if apply_d < PERIOD_START:
        apply_d = PERIOD_START
        ship_d = add_days(apply_d, 1)
    assert PERIOD_START <= apply_d < ship_d < exo["sign"], (rpo["id"], exo["id"], apply_d, ship_d, exo["sign"])
    rpo["ship"] = ship_d
    rpo["apply"] = apply_d
    rpo["rma_link"] = exo["id"]
    linked_pairs.append((rpo["id"], exo["id"]))
assert len(linked_pairs) == N_LINK
ex_by_id = {o["id"]: o for o in ex_orders}

# ============================================================
# 四、三条流水：退货入库 / 出库 / 占用变动
# ============================================================
# 4.1 退货入库流水：每张已签收换货单 1 条
inbound = []
_flow_n = 0
for o in sorted([x for x in ex_orders if x["sign"] is not None], key=lambda x: (x["sign"], x["id"])):
    _flow_n += 1
    inbound.append(dict(
        oid=f"RK-2026-{_flow_n:04d}", order=o["id"], sku=o["ret_sku"],
        rma_qty=o["rma_qty"], received=o["received"],
        diff=o["received"] - o["rma_qty"], verdict=diff_verdict_of(o),
        disp=o["disposition"], sign=o["sign"],
        in_date=min(add_days(o["sign"], rng.randint(0, 1)), PERIOD_END),
        loc=EX_LOC[o["disposition"]], cost=cost_of(o["ret_sku"]),
    ))
assert len(inbound) == 59
in_by_order = {f["order"]: f for f in inbound}
assert len(in_by_order) == len(inbound)  # 单据号唯一

# 4.2 出库流水：事实已出库单据（EX shipped 44 + RP shipped 27 = 71）
outbound = []
_flow_n = 0
for o in sorted([x for x in ex_orders if x["ship"] is not None], key=lambda x: (x["ship"], x["id"])):
    _flow_n += 1
    outbound.append(dict(
        oid=f"CK-2026-{_flow_n:04d}", order=o["id"], otype="EX", sku=o["exch_sku"],
        qty=o["exch_qty"], ship=o["ship"], cost=cost_of(o["exch_sku"]),
    ))
for o in sorted([x for x in rp_orders if x["ship"] is not None], key=lambda x: (x["ship"], x["id"])):
    _flow_n += 1
    outbound.append(dict(
        oid=f"CK-2026-{_flow_n:04d}", order=o["id"], otype="RP", sku=o["sku"],
        qty=o["qty"], ship=o["ship"], cost=cost_of(o["sku"]),
    ))
outbound.sort(key=lambda x: (x["ship"], x["oid"]))
# 重排流水号保持时间序
for n, f in enumerate(outbound, 1):
    f["oid"] = f"CK-2026-{n:04d}"
assert len(outbound) == 71
out_by_order = {f["order"]: f for f in outbound}
assert len(out_by_order) == len(outbound)

# 4.3 占用变动流水：占用增加(换货/补发) + 释放(出库/取消)，带符号数量
occ = []
_flow_n = 0
def _occ_add(order_id, otype, sku, otype_name, qty_signed, d, otype_tag):
    global _flow_n
    _flow_n += 1
    occ.append(dict(oid=f"ZK-2026-{_flow_n:04d}", order=order_id, sku=sku,
                    vtype=otype_name, qty=qty_signed, d=d, otype=otype_tag))

# 占用增加：所有单据申请即占用（含后取消单——申请时占用、取消时释放）
for o in ex_orders:
    _occ_add(o["id"], "EX", o["exch_sku"], "换货申请占用", o["exch_qty"], o["apply"], "EX")
for o in rp_orders:
    _occ_add(o["id"], "RP", o["sku"], "补发申请占用", o["qty"], o["apply"], "RP")
for f in outbound:
    _occ_add(f["order"], f["otype"], f["sku"], "出库释放", -f["qty"], f["ship"], f["otype"])
for o in ex_orders:
    if o["cancel"] is not None:
        _occ_add(o["id"], "EX", o["exch_sku"], "取消释放", -o["exch_qty"], o["cancel"], "EX")
for o in rp_orders:
    if o["cancel"] is not None:
        _occ_add(o["id"], "RP", o["sku"], "取消释放", -o["qty"], o["cancel"], "RP")
occ.sort(key=lambda x: (x["d"], x["oid"]))
for n, f in enumerate(occ, 1):
    f["oid"] = f"ZK-2026-{n:04d}"
assert len(occ) == 64 + 32 + 71 + 4 == 171

# ============================================================
# 五、派生统计与断言（全部实算）
# ============================================================
def sku_sum(flows, sku, pred=lambda f: True):
    return sum(f["qty"] if "qty" in f else f["received"] for f in flows
               if f["sku"] == sku and pred(f))


# 入库按 SKU×分级
in_by_sku_disp = Counter()
in_qty_by_sku = Counter()
in_amt_by_sku = Counter()
for f in inbound:
    in_by_sku_disp[(f["sku"], f["disp"])] += f["received"]
    in_qty_by_sku[f["sku"]] += f["received"]
    in_amt_by_sku[f["sku"]] += q2(f["received"] * f["cost"])

out_qty_ex_by_sku = Counter()
out_qty_rp_by_sku = Counter()
out_amt_by_sku = Counter()
for f in outbound:
    out_amt_by_sku[f["sku"]] += q2(f["qty"] * f["cost"])
    if f["otype"] == "EX":
        out_qty_ex_by_sku[f["sku"]] += f["qty"]
    else:
        out_qty_rp_by_sku[f["sku"]] += f["qty"]

occ_net_by_sku = Counter()
for f in occ:
    occ_net_by_sku[f["sku"]] += f["qty"]

# 订单口径占用真值：非取消且未出库（事实口径）的承诺量
occ_truth_by_sku = Counter()
for o in ex_orders:
    if o["cancel"] is None and o["ship"] is None:
        occ_truth_by_sku[o["exch_sku"]] += o["exch_qty"]
for o in rp_orders:
    if o["cancel"] is None and o["ship"] is None:
        occ_truth_by_sku[o["sku"]] += o["qty"]

# 在途真值：事实在途 EX 的 RMA 预期量（按退货SKU）
transit_truth_by_sku = Counter()
for o in ex_orders:
    if o["sign"] is None and o["cancel"] is None:
        transit_truth_by_sku[o["ret_sku"]] += o["rma_qty"]

# 各 SKU 滚动结果
roll = {}
for s in SKUS:
    code, cat, name, cost, price, os_, oo, ot, ores, oscr, orep = s
    sell_in = in_by_sku_disp[(code, "可售回架")]
    out_q = out_qty_ex_by_sku[code] + out_qty_rp_by_sku[code]
    end_sell = os_ + sell_in - out_q
    end_occ = oo + occ_net_by_sku[code]
    # 在途滚动：期初在途(0) + 非取消EX申请RMA量 - 已签收EX RMA量
    applied = sum(o["rma_qty"] for o in ex_orders
                  if o["ret_sku"] == code and o["cancel"] is None)
    signed = sum(o["rma_qty"] for o in ex_orders
                 if o["ret_sku"] == code and o["sign"] is not None)
    end_transit = ot + applied - signed
    end_res = ores + in_by_sku_disp[(code, "残品")]
    end_scrap = oscr + in_by_sku_disp[(code, "报废")]
    end_rep = orep + in_by_sku_disp[(code, "返修")]
    roll[code] = dict(
        sell_in=sell_in, out_q=out_q, end_sell=end_sell, end_occ=end_occ,
        end_transit=end_transit, end_res=end_res, end_scrap=end_scrap,
        end_rep=end_rep, applied=applied, signed=signed,
        end_sell_amt=q2(end_sell * cost),
        open_sell_amt=q2(os_ * cost), sell_in_amt=q2(sell_in * cost),
        out_amt=out_amt_by_sku[code], in_amt=in_amt_by_sku[code],
    )
    assert end_sell > 0, (code, end_sell)
    assert end_occ == oo + occ_net_by_sku[code]
    # 占用勾稽：期末占用-期初占用 = 期内未释放承诺
    assert end_occ - oo == occ_truth_by_sku[code], (code, end_occ - oo, occ_truth_by_sku[code])
    # 在途勾稽：期末在途 = 期初在途 + 在途真值（期初在途=0）
    assert end_transit == transit_truth_by_sku[code], (code, end_transit, transit_truth_by_sku[code])

fin = dict(
    in_qty=sum(f["received"] for f in inbound),
    in_amt=q2(sum(f["received"] * f["cost"] for f in inbound)),
    out_qty=sum(f["qty"] for f in outbound),
    out_amt=q2(sum(f["qty"] * f["cost"] for f in outbound)),
)
assert q2(sum(f["received"] * f["cost"] for f in inbound)
          - sum(f["qty"] * f["cost"] for f in outbound)) == \
    q2(fin["in_amt"] - fin["out_amt"])
net_flow_amt = q2(fin["out_amt"] - fin["in_amt"])

# 边界判例统计
diff_cnt = Counter(o["diff_verdict"] for o in ex_orders)
disp_cnt = Counter(f["disp"] for f in inbound)
t0_cnt = sum(1 for o in ex_orders if o["ship"] is not None and o["ship"] == o["sign"])
same_sku_cnt = sum(1 for o in ex_orders if o["exch_sku"] == o["ret_sku"])
qty_diff_cnt = sum(1 for o in ex_orders if o["exch_qty"] != o["rma_qty"])
linked_cnt = len(linked_pairs)
ex_anomalies = [o["id"] for o in ex_orders if o["is_anomaly"]]
rp_anomalies = [o["id"] for o in rp_orders if o["is_anomaly"]]
ex_status_cnt = Counter(o["recorded"] for o in ex_orders)
ex_fact_cnt = Counter(o["derived"] for o in ex_orders)
rp_status_cnt = Counter(o["recorded"] for o in rp_orders)
rp_fact_cnt = Counter(o["derived"] for o in rp_orders)
reason_cnt = Counter(o["reason"] for o in rp_orders)
channel_cnt = Counter(o["channel"] for o in ex_orders + rp_orders)

# 金额勾稽（总盘）
tot_open_sell_amt = q2(sum(q2(s[5] * s[3]) for s in SKUS))
tot_sell_in_amt = q2(sum(roll[c]["sell_in_amt"] for c in SKU_CODES))
tot_out_amt = q2(sum(roll[c]["out_amt"] for c in SKU_CODES))
tot_end_sell_amt = q2(sum(roll[c]["end_sell_amt"] for c in SKU_CODES))
assert q2(tot_open_sell_amt + tot_sell_in_amt - tot_out_amt) == tot_end_sell_amt
assert tot_out_amt == fin["out_amt"] and tot_sell_in_amt <= fin["in_amt"]
# 入库账面金额(全部分级) vs 可售回架入库金额
assert q2(sum(in_amt_by_sku.values())) == fin["in_amt"]
assert q2(sum(out_amt_by_sku.values())) == fin["out_amt"]

core = dict(
    orders=len(ex_orders) + len(rp_orders), ex=len(ex_orders), rp=len(rp_orders),
    inbound=len(inbound), outbound=len(outbound), occ=len(occ),
    diff=dict(diff_cnt), disp=dict(disp_cnt),
    ex_recorded=dict(ex_status_cnt), ex_derived=dict(ex_fact_cnt),
    rp_recorded=dict(rp_status_cnt), rp_derived=dict(rp_fact_cnt),
    anomalies=ex_anomalies + rp_anomalies,
    t0=t0_cnt, same_sku=same_sku_cnt, qty_diff=qty_diff_cnt, linked=linked_cnt,
    in_qty=fin["in_qty"], in_amt=float(fin["in_amt"]),
    out_qty=fin["out_qty"], out_amt=float(fin["out_amt"]), net_amt=float(net_flow_amt),
    end_sell_total=sum(roll[c]["end_sell"] for c in SKU_CODES),
    end_occ_total=sum(roll[c]["end_occ"] for c in SKU_CODES),
    end_transit_total=sum(roll[c]["end_transit"] for c in SKU_CODES),
)
print("gen core:", json.dumps(core, ensure_ascii=False, sort_keys=True))

# ============================================================
# 六、附件01 换货补发联动任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务概况"
overview_rows = [
    ["核算主体", LEGAL_ENTITY, "品牌", ENTITY],
    ["履约仓库", WAREHOUSE, "核验期", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}"],
    ["核验基准日", VERIFY_DATE, "期初盘点基准日", OPEN_STOCK_DATE],
    ["换货单数量", EX_COUNT, "补发单数量", RP_COUNT],
    ["SKU核验范围", "12个SKU/6个品类", "单据总数", EX_COUNT + RP_COUNT],
    ["联动口径", "换货单=退货入库+换货出库联动；补发单=直接出库可关联退货",
     "出库前置", "换货单须退货签收后方可出库（先收后发）"],
    ["差异容忍度", "实收-预期差异绝对值≤1且实收≥1判容差内；其余短少/多收挂起核实",
     "质检分级", "可售回架/残品/报废/返修/无实物五档"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], overview_rows,
            fmts={4: DATE_FMT}, widths=[18, 52, 18, 52],
            title=f"{ENTITY} · 附件01 换货/补发联动库存核验任务总账",
            notes=["口径：本附件只提供任务边界与批次信息；单据明细见附件03，库存与流水事实见附件04，分级与政策口径见附件02/05。"])
ws2 = wb.create_sheet("批次节点")
node_rows = [
    ["期初盘点", OPEN_STOCK_DATE, "仓库盘点组", "12个SKU六桶库存期初余额确认"],
    ["RMA授权批次", date(2026, 3, 1), "客服售后组", "换货/补发申请集中受理"],
    ["逆向签收批次", date(2026, 3, 5), "退货仓收货组", "退货包裹签收与入库流水生成"],
    ["质检分级批次", date(2026, 3, 8), "退货仓质检组", "可售回架/残品/报废/返修/无实物分级"],
    ["换货出库批次", date(2026, 3, 12), "退货仓出库组", "换货品按先收后发原则出库"],
    ["补发出库批次", date(2026, 3, 10), "退货仓出库组", "补发单独立出库，可先发后收"],
    ["联动核验基准", VERIFY_DATE, "仓库运营组", "单据-流水-台账三方一致性核验"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 14, 18, 66],
            title=f"{ENTITY} · 附件01 核验批次节点")
ws3 = wb.create_sheet("SKU池概览")
pool_rows = []
for s in SKUS:
    code = s[0]
    pool_rows.append([code, s[2], s[1], s[3], s[4],
                      s[5] + s[6] + s[7] + s[8] + s[9] + s[10]])
write_table(ws3, 1, ["SKU编码", "SKU名称", "品类", "单位成本元", "零售价元", "期初库存总量"],
            pool_rows, fmts={4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT},
            widths=[12, 22, 10, 12, 12, 14],
            title=f"{ENTITY} · 附件01 核验SKU池概览（12个SKU，6个品类）",
            notes=["口径：期初库存总量=期初可售+占用+退货在途+残品+报废+返修六桶合计，为期初盘点数（输入事实）。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_换货补发联动任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 换货补发联动规则规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "单据类型与状态机"
sm_rows = [
    ["EX换货单", "申请→退货在途→已签收→质检分级→（差异超差/多收→挂起核实）→换货出库→已完成；申请后取消→已取消",
     "退货入库与换货出库联动，先收后发"],
    ["RP补发单", "申请→（占用补发SKU）→补发出库→已出库；申请后取消→已取消；无退货环节",
     "可关联退货RMA实现先发后收"],
    ["EX已完成", "签收+质检+出库三要素齐全且出库数量=换货数量", "终态"],
    ["EX待出库", "已签收已质检，差异容差内，换货品待出库", "占用中"],
    ["EX挂起核实", "已签收但差异超差或多收，不出库，占用保留", "占用中"],
    ["EX退货在途", "已申请未签收，退货占在途、换货占库存", "占用中+在途"],
    ["EX/RP已取消", "出库前取消，占用与在途同步释放", "已释放"],
    ["RP已出库/待出库", "已出库=有出库流水且数量=补发数量；待出库=占用中无流水", "见上"],
]
write_table(ws, 1, ["单据/状态", "流转口径", "库存影响"], sm_rows,
            widths=[14, 96, 30],
            title=f"{ENTITY} · 附件02 换货/补发单据类型与状态机",
            notes=["口径：状态机按事实字段（签收/质检/出库/取消日期与流水）判定；记录状态字段仅为台账登记值，核验时须与事实推导状态比对。"])
ws2 = wb.create_sheet("差异与分级口径")
dg_rows = [
    ["差异判定", "diff=实收数量-RMA预期数量：diff=0→一致；diff=-1且实收≥1→短少容差内；diff≥+1→多收；其余（diff≤-2或diff=-1且实收=0）→短少超差",
     "签收时点判定"],
    ["挂起触发", "短少超差或多收→挂起核实，不出库、占用保留、待客服+仓库联合核实", "挂起单不产生出库流水"],
    ["容差内处理", "短少容差内→按换货数量照常出库，差异1件计入短少核销", "不阻断履约"],
    ["质检分级", "可售回架→回可售库存；残品→残品结存；报废→报废累计损失；返修→返修在途；实收=0→无实物", "入库去向"],
    ["出库前置", "换货单出库日期≥签收日期（先收后发）；补发单无退货前置，可先发后收", "时序约束"],
    ["关联RMA", "补发单关联RMA必须指向有效换货单号；先发后收=补发出库日早于关联换货单签收日", "跨单据联动"],
    ["占用口径", "换货申请占用换货SKU、补发申请占用补发SKU；出库/取消即释放；挂起与在途不释放", "三桶模型"],
]
write_table(ws2, 1, ["判定主题", "口径说明", "执行时点/约束"], dg_rows,
            widths=[14, 110, 30],
            title=f"{ENTITY} · 附件02 差异判定、质检分级与占用口径")
ws3 = wb.create_sheet("库存桶定义")
bk_rows = [
    ["可售库存", "期初可售+可售回架入库-换货出库-补发出库=期末可售", "可对外销售库存"],
    ["占用库存", "期初占用+换货申请占用+补发申请占用-出库释放-取消释放=期末占用", "已承诺未出库"],
    ["退货在途", "期初在途+非取消换货单RMA预期量-已签收换货单RMA预期量=期末在途", "退货包裹运输中"],
    ["残品结存", "期初残品+残品入库量=期末残品（本期无残品出库）", "降级待处理"],
    ["报废累计", "期初报废+报废入库量=期末报废（损失口径）", "不可销售"],
    ["返修在途", "期初返修+返修入库量=期末返修（本期无返修回库）", "维修处理中"],
    ["一致性核验", "期末占用-期初占用=期内未释放承诺量；期末在途=期内在途RMA预期量；状态一致性=记录状态vs事实推导状态", "勾稽差必须=0"],
]
write_table(ws3, 1, ["库存桶", "滚动公式", "口径说明"], bk_rows,
            widths=[14, 96, 40],
            title=f"{ENTITY} · 附件02 库存桶定义与滚动口径",
            notes=["口径：六桶独立核算；占用/在途按单据承诺量滚动，可售按实物量滚动；期初在途=0。"])
wb.save(os.path.join(ATT, "附件02_换货补发联动规则规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 换货补发订单明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "换货单明细"
ex_rows = []
for o in ex_orders:
    ex_rows.append([o["id"], o["orig"], o["channel"], o["ret_sku"], o["rma_qty"],
                    o["exch_sku"], o["exch_qty"], o["apply"], o["sign"], o["inspect"],
                    o["ship"], o["cancel"], o["recorded"], o["seq"]])
write_table(ws, 1,
            ["单据号", "原订单号", "渠道", "退货SKU", "RMA预期数量", "换货SKU", "换货数量",
             "申请日期", "签收日期", "质检日期", "出库日期", "取消日期", "记录状态", "序号"],
            ex_rows, fmts={5: INT_FMT, 7: INT_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT,
                           11: DATE_FMT, 12: DATE_FMT},
            widths=[14, 15, 11, 11, 11, 11, 10, 11, 11, 11, 11, 11, 10, 6],
            title=f"{ENTITY} · 附件03 换货单明细台账（{EX_COUNT}张）",
            notes=["口径：记录状态为台账登记值；签收/质检/出库/取消日期为空表示该环节未发生；退货SKU为客户退回品，换货SKU为仓库新发品。"])
ws2 = wb.create_sheet("补发单明细")
rp_rows = []
for o in rp_orders:
    rp_rows.append([o["id"], o["orig"], o["channel"], o["sku"], o["qty"], o["reason"],
                    o["rma_link"], o["apply"], o["ship"], o["cancel"], o["recorded"], o["seq"]])
write_table(ws2, 1,
            ["单据号", "原订单号", "渠道", "补发SKU", "补发数量", "补发原因", "关联退货RMA",
             "申请日期", "出库日期", "取消日期", "记录状态", "序号"],
            rp_rows, fmts={5: INT_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT},
            widths=[14, 15, 11, 11, 10, 11, 15, 11, 11, 11, 10, 6],
            title=f"{ENTITY} · 附件03 补发单明细台账（{RP_COUNT}张）",
            notes=["口径：补发单无退货环节直接出库；关联退货RMA非空表示先发后收联动，须指向有效换货单号。"])
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["RMA预期数量", "客户退货申请声明的退货件数（换货单）"],
    ["换货数量", "仓库承诺新发的件数；与退货数量可不同（部分退换/加换）"],
    ["实收数量", "退货仓签收实测件数，见附件04入库流水；=0表示签收空包裹"],
    ["差异判定", "实收-RMA预期：0一致/-1且实收≥1容差内/≥+1多收/其余短少超差，见附件02"],
    ["质检分级", "可售回架/残品/报废/返修/无实物五档，见附件04入库流水"],
    ["记录状态", "台账登记状态，须与签收/出库/取消日期事实推导状态核对"],
    ["关联退货RMA", "补发单关联的换货单号，实现先发后收联动"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_换货补发订单明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 库存与占用流水台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU期初库存"
ob_rows = []
for s in SKUS:
    ob_rows.append([s[0], s[2], s[1], s[3], s[5], s[6], s[7], s[8], s[9], s[10]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类", "单位成本元", "期初可售", "期初占用", "期初退货在途",
             "期初残品", "期初报废", "期初返修"],
            ob_rows, fmts={4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[12, 20, 10, 12, 11, 11, 13, 10, 10, 10],
            title=f"{ENTITY} · 附件04 SKU期初库存余额（{OPEN_STOCK_DATE.isoformat()}盘点）",
            notes=["口径：期初在途=0；六桶余额为期初盘点数，是库存滚动更新的基数。"],
            bold_last=True)
ws2 = wb.create_sheet("退货入库流水")
in_rows = []
for f in inbound:
    in_rows.append([f["order"], f["oid"], f["sku"], f["rma_qty"], f["received"],
                    f["sign"], f["in_date"], f["disp"], f["loc"]])
write_table(ws2, 1,
            ["单据号", "流水号", "退货SKU", "RMA预期数量", "实收数量", "签收日期", "入库日期",
             "质检分级", "入库仓位"],
            in_rows, fmts={4: INT_FMT, 5: INT_FMT, 6: DATE_FMT, 7: DATE_FMT},
            widths=[14, 14, 11, 12, 11, 11, 11, 11, 20],
            title=f"{ENTITY} · 附件04 退货入库流水（{len(inbound)}条，已签收换货单）",
            notes=["口径：每张已签收换货单对应1条入库流水；实收数量为签收实测，质检分级决定入库去向；差异判定由实收与预期复算。"])
ws3 = wb.create_sheet("出库流水")
out_rows = []
for f in outbound:
    out_rows.append([f["order"], f["oid"], f["otype"], f["sku"], f["qty"], f["ship"]])
write_table(ws3, 1,
            ["单据号", "流水号", "单据类型", "出库SKU", "出库数量", "出库日期"],
            out_rows, fmts={5: INT_FMT, 6: DATE_FMT},
            widths=[14, 14, 10, 11, 11, 11],
            title=f"{ENTITY} · 附件04 出库流水（{len(outbound)}条：换货{sum(1 for f in outbound if f['otype']=='EX')}+补发{sum(1 for f in outbound if f['otype']=='RP')}）",
            notes=["口径：每张事实已出库单据对应1条出库流水；EX=换货出库、RP=补发出库；出库数量应等于单据承诺数量。"])
ws4 = wb.create_sheet("占用变动流水")
occ_rows = []
for f in occ:
    occ_rows.append([f["oid"], f["order"], f["otype"], f["sku"], f["vtype"], f["qty"], f["d"]])
write_table(ws4, 1,
            ["流水号", "单据号", "单据类型", "SKU", "变动类型", "变动数量", "变动日期"],
            occ_rows, fmts={6: INT_FMT, 7: DATE_FMT},
            widths=[14, 14, 10, 11, 14, 11, 11],
            title=f"{ENTITY} · 附件04 库存占用变动流水（{len(occ)}条，带符号）",
            notes=["口径：变动数量带符号——占用增加为正、释放为负；占用增加发生在申请日，出库释放发生在出库日，取消释放发生在取消日。"])
ws5 = wb.create_sheet("字段口径")
fd2_rows = [
    ["期初六桶", "可售/占用/退货在途/残品/报废/返修，2026-03-01盘点基数"],
    ["实收数量", "退货签收实测件数；=0表示签收空包裹（无实物）"],
    ["质检分级", "可售回架/残品/报废/返修/无实物，决定入库去向桶"],
    ["变动类型", "换货申请占用/补发申请占用/出库释放/取消释放四类"],
    ["变动数量", "带符号：占用增加+、释放-；按SKU汇总即为占用净变动"],
    ["单据类型", "EX=换货单、RP=补发单"],
]
write_table(ws5, 1, ["字段", "口径说明"], fd2_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件04 字段口径")
wb.save(os.path.join(ATT, "附件04_库存与占用流水台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 质检分级与渠道政策证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "质检分级标准"
gr_rows = [
    ["可售回架", "包装完好、功能正常、无污染", "回可售库存", "账面100%计价"],
    ["残品", "轻微划痕/包装破损/配件缺失但主体可用", "残品结存", "账面40%残值"],
    ["报废", "破损/污染/无法修复", "报废累计", "账面0%损失"],
    ["返修", "功能故障可维修", "返修在途", "账面30%在修估值"],
    ["无实物", "签收为空包裹/实收=0", "不入任何库存桶", "账面0%"],
]
write_table(ws, 1, ["质检分级", "判定标准", "入库去向", "账面处理"], gr_rows,
            widths=[12, 52, 20, 20],
            title=f"{ENTITY} · 附件05 退货质检分级标准",
            notes=["口径：分级在签收后质检环节判定；实收=0直接判无实物；分级结果记录于附件04入库流水。"])
ws2 = wb.create_sheet("渠道售后政策")
ch_rows = [
    ["天猫旗舰店", "换货7天无理由，退货签收后3日内发出换货品", "补发48小时内出库", "支持先发后收（风控白名单）"],
    ["京东自营", "换货以旧换新，退货签收后48小时内发出", "补发24小时内出库", "不支持先发后收"],
    ["抖音小店", "换货15天，退货签收后72小时内发出", "补发72小时内出库", "支持先发后收（限高等级）"],
    ["线下门店", "换货15天，退货到店核验后当日发出", "补发次日达", "到店核验制"],
    ["微信小程序", "换货15天，退货签收后72小时内发出", "补发72小时内出库", "支持先发后收"],
]
write_table(ws2, 1, ["渠道", "换货时效承诺", "补发时效承诺", "先发后收策略"], ch_rows,
            widths=[14, 46, 26, 30],
            title=f"{ENTITY} · 附件05 渠道售后政策",
            notes=["口径：先发后收=补发/换货品先于退货到达发出，仅限风控白名单渠道与订单；关联RMA单据适用。"])
ws3 = wb.create_sheet("库位与库存桶")
loc_rows = [
    ["可售库存", "退货仓-A可售架", "质检分级=可售回架的实收量", "可对外销售"],
    ["占用库存", "系统占用标记（不占库位）", "换货/补发申请承诺量", "已承诺未出库"],
    ["退货在途", "逆向物流途中（不占库位）", "已申请未签收的RMA预期量", "运输中"],
    ["残品结存", "退货仓-B残品区", "质检分级=残品的实收量", "降级待处理"],
    ["报废累计", "退货仓-C报废暂存", "质检分级=报废的实收量", "待报废处理"],
    ["返修在途", "退货仓-D返修区", "质检分级=返修的实收量", "维修处理中"],
]
write_table(ws3, 1, ["库存桶", "库位/标记", "入账口径", "状态说明"], loc_rows,
            widths=[12, 26, 44, 20],
            title=f"{ENTITY} · 附件05 库位与库存桶对应关系")
ws4 = wb.create_sheet("期初盘点基准")
base_rows = [
    ["期初盘点日", OPEN_STOCK_DATE, "六桶全量盘点，差异已调整"],
    ["期初在途", "0", "期初无退货在途包裹"],
    ["核验范围", "12个SKU", "纸尿裤/喂养/器皿/洗护/服饰寝居/玩具益智6品类"],
    ["核验期", f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "单据与流水均发生在核验期内"],
    ["核验基准日", VERIFY_DATE, "期末余额按基准日核定"],
]
write_table(ws4, 1, ["项目", "数值/日期", "说明"], base_rows,
            fmts={2: DATE_FMT}, widths=[16, 30, 80],
            title=f"{ENTITY} · 附件05 期初盘点与核验基准")
wb.save(os.path.join(ATT, "附件05_质检分级与渠道政策证据.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：换货补发联动库存核验与更新方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "联动核验结论总览"
ws_ex = wb.create_sheet("换货单联动核验明细")
ws_rp = wb.create_sheet("补发单核验明细")
ws_in = wb.create_sheet("退货入库流水")
ws_out = wb.create_sheet("出库流水")
ws_occ = wb.create_sheet("库存占用变动流水")
ws_stk = wb.create_sheet("库存台账更新与核验")
ws_rep = wb.create_sheet("核验报告与后续动作")

EX_D_FIRST, EX_D_LAST = 4, 4 + len(ex_orders) - 1       # 4..67
RP_D_FIRST, RP_D_LAST = 4, 4 + len(rp_orders) - 1       # 4..35
IN_FIRST, IN_LAST = 4, 4 + len(inbound) - 1             # 4..62
OUT_FIRST, OUT_LAST = 4, 4 + len(outbound) - 1         # 4..74
OCC_FIRST, OCC_LAST = 4, 4 + len(occ) - 1               # 4..170
STK_FIRST, STK_LAST = 4, 4 + len(SKUS) - 1              # 4..15

EXS = "'换货单联动核验明细'"
RPS = "'补发单核验明细'"
INS = "'退货入库流水'"
OUTS = "'出库流水'"
OCS = "'库存占用变动流水'"
STKS = "'库存台账更新与核验'"


def diffformula(diff_expr, recv_expr):
    """差异判定公式：与 difffield 同口径（diff=-1 须实收≥1 才判容差内）。"""
    return (f'=IF({diff_expr}="","不适用",IF({diff_expr}=0,"一致",'
            f'IF(AND({diff_expr}=-1,{recv_expr}>=1),"短少容差内",'
            f'IF({diff_expr}>=1,"多收","短少超差"))))')


def difffield(received, rma):
    """Python 侧差异判定缓存（与 diffformula 同口径）。"""
    if received is None:
        return "不适用"
    dq = received - rma
    if dq == 0:
        return "一致"
    if dq == -1 and received >= 1:
        return "短少容差内"
    if dq >= 1:
        return "多收"
    return "短少超差"


# ---- Sheet2 换货单联动核验明细 ----
ex_head = ["单据号", "原订单号", "渠道", "退货SKU", "RMA预期数量", "换货SKU", "换货数量",
           "申请日期", "签收日期", "质检日期", "出库日期", "取消日期", "记录状态",
           "实收数量", "差异数量", "差异判定", "质检分级", "入库流水号", "出库流水号",
           "出库数量", "应有状态", "状态一致性", "出库数量核验", "出库前置核验", "占用状态",
           "是否取消", "是否签收", "是否出库", "同日出库标记", "证据位置"]
for ccol, h in enumerate(ex_head, 1):
    put(ws_ex, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ex.cell(row=1, column=1,
           value=f"{ENTITY} · {WAREHOUSE} 换货单联动核验明细（{EX_COUNT}张）").font = TITLE_FONT
ws_ex.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ex_head))
for i, o in enumerate(ex_orders, EX_D_FIRST):
    r = i
    inf = in_by_order.get(o["id"])
    outf = out_by_order.get(o["id"])
    received = inf["received"] if inf else ""
    dq = (inf["received"] - o["rma_qty"]) if inf else ""
    dq_cache = dq if dq != "" else ""
    dverdict = difffield(inf["received"], o["rma_qty"]) if inf else "不适用"
    derived = o["derived"]
    consistency = "一致" if o["recorded"] == derived else "不一致"
    out_qty_v = outf["qty"] if outf else ""
    if derived == "已完成":
        out_chk = "一致" if out_qty_v == o["exch_qty"] else "不一致"
        pre_chk = "通过" if (o["ship"] is not None and o["sign"] is not None and o["ship"] >= o["sign"]) else "异常"
    else:
        out_chk = "无出库（符合）" if out_qty_v == "" else "不一致"
        pre_chk = "不适用"
    occ_st = "占用中" if derived in ("待出库", "挂起核实", "退货在途") else "已释放"
    vals = [
        o["id"], o["orig"], o["channel"], o["ret_sku"], o["rma_qty"], o["exch_sku"], o["exch_qty"],
        o["apply"], o["sign"] or "", o["inspect"] or "", o["ship"] or "", o["cancel"] or "",
        o["recorded"],
        (f'=IFERROR(VLOOKUP($A{r},{INS}!$A$4:$M${IN_LAST},5,FALSE),"")', received),
        (f'=IF($N{r}="","",$N{r}-$E{r})', dq_cache),
        (diffformula(f"$O{r}", f"$N{r}"), dverdict),
        (f'=IFERROR(VLOOKUP($A{r},{INS}!$A$4:$M${IN_LAST},8,FALSE),"")', inf["disp"] if inf else ""),
        (f'=IFERROR(VLOOKUP($A{r},{INS}!$A$4:$M${IN_LAST},2,FALSE),"")', inf["oid"] if inf else ""),
        (f'=IFERROR(VLOOKUP($A{r},{OUTS}!$A$4:$H${OUT_LAST},2,FALSE),"")', outf["oid"] if outf else ""),
        (f'=IFERROR(VLOOKUP($A{r},{OUTS}!$A$4:$H${OUT_LAST},5,FALSE),"")', out_qty_v),
        (f'=IF(ISNUMBER($L{r}),"已取消",IF($I{r}="","退货在途",'
         f'IF(OR($P{r}="短少超差",$P{r}="多收"),"挂起核实",IF($K{r}="","待出库","已完成"))))', derived),
        (f'=IF($M{r}=$U{r},"一致","不一致")', consistency),
        (f'=IF($U{r}="已完成",IF($T{r}=$G{r},"一致","不一致"),'
         f'IF($T{r}="","无出库（符合）","不一致"))', out_chk),
        (f'=IF($U{r}="已完成",IF($K{r}>=$I{r},"通过","异常"),"不适用")', pre_chk),
        (f'=IF(OR($U{r}="待出库",$U{r}="挂起核实",$U{r}="退货在途"),"占用中","已释放")', occ_st),
        (f'=IF(ISNUMBER($L{r}),"是","否")', "是" if o["cancel"] else "否"),
        (f'=IF($I{r}="","否","是")', "是" if o["sign"] else "否"),
        (f'=IF($K{r}="","否","是")', "是" if o["ship"] else "否"),
        (f'=IF(AND(ISNUMBER($K{r}),$K{r}=$I{r}),"是","否")',
         "是" if (o["ship"] is not None and o["ship"] == o["sign"]) else "否"),
        f"附件03·换货单明细·第{o['seq']}条；附件04·入库{inf['oid'] if inf else '无'}；出库{outf['oid'] if outf else '无'}",
    ]
    fmts = {5: INT_FMT, 7: INT_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT, 11: DATE_FMT,
            12: DATE_FMT, 14: INT_FMT, 15: INT_FMT, 20: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ex, r, col, val, fmt=fmts.get(col))
autowidth(ws_ex, [13, 14, 10, 10, 10, 10, 9, 10, 10, 10, 10, 10, 9, 9, 9, 10, 10, 12, 12,
                  9, 9, 9, 13, 12, 9, 9, 9, 9, 11, 40])
wrap_all(ws_ex)
print("ex detail sheet done")

# ---- Sheet3 补发单核验明细 ----
rp_head = ["单据号", "原订单号", "渠道", "补发SKU", "补发数量", "补发原因", "关联退货RMA",
           "申请日期", "出库日期", "取消日期", "记录状态", "出库流水号", "出库数量",
           "应有状态", "状态一致性", "出库数量核验", "关联RMA核验", "占用状态",
           "是否取消", "是否出库", "关联时序", "证据位置"]
for ccol, h in enumerate(rp_head, 1):
    put(ws_rp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rp.cell(row=1, column=1,
           value=f"{ENTITY} · {WAREHOUSE} 补发单核验明细（{RP_COUNT}张）").font = TITLE_FONT
ws_rp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rp_head))
for i, o in enumerate(rp_orders, RP_D_FIRST):
    r = i
    outf = out_by_order.get(o["id"])
    out_qty_v = outf["qty"] if outf else ""
    derived = o["derived"]
    consistency = "一致" if o["recorded"] == derived else "不一致"
    if derived == "已出库":
        out_chk = "一致" if out_qty_v == o["qty"] else "不一致"
    else:
        out_chk = "无出库（符合）" if out_qty_v == "" else "不一致"
    if o["rma_link"] == "":
        rma_chk = "无关联"
        seq_v = "无关联"
    else:
        linked_ex = ex_by_id[o["rma_link"]]
        rma_chk = "有效"
        if o["ship"] is None:
            seq_v = "未出库"
        else:
            seq_v = ("先发后收" if (linked_ex["sign"] is not None
                                    and o["ship"] < linked_ex["sign"]) else "后发先收")
    occ_st = "占用中" if derived == "待出库" else "已释放"
    vals = [
        o["id"], o["orig"], o["channel"], o["sku"], o["qty"], o["reason"], o["rma_link"],
        o["apply"], o["ship"] or "", o["cancel"] or "", o["recorded"],
        (f'=IFERROR(VLOOKUP($A{r},{OUTS}!$A$4:$H${OUT_LAST},2,FALSE),"")', outf["oid"] if outf else ""),
        (f'=IFERROR(VLOOKUP($A{r},{OUTS}!$A$4:$H${OUT_LAST},5,FALSE),"")', out_qty_v),
        (f'=IF(ISNUMBER($J{r}),"已取消",IF($I{r}="","待出库","已出库"))', derived),
        (f'=IF($K{r}=$N{r},"一致","不一致")', consistency),
        (f'=IF($N{r}="已出库",IF($M{r}=$E{r},"一致","不一致"),'
         f'IF($M{r}="","无出库（符合）","不一致"))', out_chk),
        (f'=IF($G{r}="","无关联",IF(COUNTIF({EXS}!$A${EX_D_FIRST}:$A${EX_D_LAST},$G{r})>0,"有效","无效"))', rma_chk),
        (f'=IF($N{r}="待出库","占用中","已释放")', occ_st),
        (f'=IF(ISNUMBER($J{r}),"是","否")', "是" if o["cancel"] else "否"),
        (f'=IF($I{r}="","否","是")', "是" if o["ship"] else "否"),
        (f'=IF($G{r}="","无关联",IF($I{r}="","未出库",'
         f'IF($I{r}<VLOOKUP($G{r},{EXS}!$A${EX_D_FIRST}:$I${EX_D_LAST},9,FALSE),"先发后收","后发先收")))', seq_v),
        f"附件03·补发单明细·第{o['seq']}条；出库{outf['oid'] if outf else '无'}",
    ]
    fmts = {5: INT_FMT, 8: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT, 13: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rp, r, col, val, fmt=fmts.get(col))
autowidth(ws_rp, [13, 14, 10, 10, 9, 10, 14, 10, 10, 10, 9, 12, 9, 9, 9, 13, 12, 9, 9, 9, 10, 36])
wrap_all(ws_rp)
print("rp detail sheet done")

# ---- Sheet4 退货入库流水 ----
in_head = ["单据号", "流水号", "退货SKU", "RMA预期数量", "实收数量", "差异数量", "差异判定",
           "质检分级", "签收日期", "入库日期", "入库仓位", "单位成本", "入库金额"]
for ccol, h in enumerate(in_head, 1):
    put(ws_in, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_in.cell(row=1, column=1,
           value=f"{ENTITY} · {WAREHOUSE} 退货入库流水归集（{len(inbound)}条）").font = TITLE_FONT
ws_in.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(in_head))
for i, f in enumerate(inbound, IN_FIRST):
    r = i
    dq = f["received"] - f["rma_qty"]
    vals = [
        f["order"], f["oid"], f["sku"], f["rma_qty"], f["received"],
        (f"=E{r}-D{r}", dq),
        (diffformula(f"$F{r}", f"$E{r}"), f["verdict"]),
        f["disp"], f["sign"], f["in_date"], f["loc"], f["cost"],
        (f"=ROUND(E{r}*L{r},2)", q2(f["received"] * f["cost"])),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 9: DATE_FMT, 10: DATE_FMT, 12: NUM2_FMT, 13: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_in, r, col, val, fmt=fmts.get(col))
autowidth(ws_in, [13, 13, 10, 11, 10, 10, 11, 10, 10, 10, 20, 10, 11])
wrap_all(ws_in)
print("inbound sheet done")

# ---- Sheet5 出库流水 ----
out_head = ["单据号", "流水号", "单据类型", "出库SKU", "出库数量", "出库日期", "单位成本", "出库金额"]
for ccol, h in enumerate(out_head, 1):
    put(ws_out, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_out.cell(row=1, column=1,
            value=f"{ENTITY} · {WAREHOUSE} 出库流水归集（{len(outbound)}条）").font = TITLE_FONT
ws_out.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(out_head))
for i, f in enumerate(outbound, OUT_FIRST):
    r = i
    vals = [
        f["order"], f["oid"], f["otype"], f["sku"], f["qty"], f["ship"], f["cost"],
        (f"=ROUND(E{r}*G{r},2)", q2(f["qty"] * f["cost"])),
    ]
    fmts = {5: INT_FMT, 6: DATE_FMT, 7: NUM2_FMT, 8: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_out, r, col, val, fmt=fmts.get(col))
autowidth(ws_out, [13, 13, 10, 10, 10, 10, 10, 11])
wrap_all(ws_out)
print("outbound sheet done")

# ---- Sheet6 库存占用变动流水 ----
occ_head = ["流水号", "单据号", "单据类型", "SKU", "变动类型", "变动数量", "变动日期"]
for ccol, h in enumerate(occ_head, 1):
    put(ws_occ, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_occ.cell(row=1, column=1,
            value=f"{ENTITY} · {WAREHOUSE} 库存占用变动流水（{len(occ)}条，带符号）").font = TITLE_FONT
ws_occ.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(occ_head))
for i, f in enumerate(occ, OCC_FIRST):
    r = i
    for col, val in enumerate([f["oid"], f["order"], f["otype"], f["sku"], f["vtype"], f["qty"], f["d"]], 1):
        put(ws_occ, r, col, val, fmt=INT_FMT if col == 6 else (DATE_FMT if col == 7 else None))
autowidth(ws_occ, [13, 13, 10, 10, 15, 11, 11])
wrap_all(ws_occ)
print("occ sheet done")

# ---- Sheet7 库存台账更新与核验 ----
stk_head = ["SKU编码", "品类", "单位成本", "期初可售", "期初占用", "期初在途", "期初残品",
            "期初报废", "期初返修", "可售回架入库量", "换货出库量", "补发出库量", "期末可售",
            "期末占用", "期末在途", "期末残品", "期末报废", "期末返修", "期初可售金额",
            "可售回架入库金额", "出库金额", "期末可售金额", "占用勾稽差", "在途勾稽差", "可售金额勾稽差", "净流出金额"]
for ccol, h in enumerate(stk_head, 1):
    put(ws_stk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_stk.cell(row=1, column=1,
            value=f"{ENTITY} · {WAREHOUSE} 库存台账更新与核验（12个SKU六桶滚动）").font = TITLE_FONT
ws_stk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(stk_head))
for i, s in enumerate(SKUS, STK_FIRST):
    r = i
    code, cat, name, cost, price, os_, oo, ot, ores, oscr, orep = s
    rk = roll[code]
    # 订单口径占用真值（SUMIFS 双条件：非取消+未出库 → 用占用状态列）
    occ_truth = (rk["end_occ"] - oo)  # = occ_truth_by_sku
    transit_truth = transit_truth_by_sku[code]
    vals = [
        code, cat, cost, os_, oo, ot, ores, oscr, orep,
        (f"=SUMIFS({INS}!$E${IN_FIRST}:$E${IN_LAST},{INS}!$C${IN_FIRST}:$C${IN_LAST},$A{r},"
         f"{INS}!$H${IN_FIRST}:$H${IN_LAST},\"可售回架\")", rk["sell_in"]),
        (f"=SUMIFS({OUTS}!$E${OUT_FIRST}:$E${OUT_LAST},{OUTS}!$D${OUT_FIRST}:$D${OUT_LAST},$A{r},"
         f"{OUTS}!$C${OUT_FIRST}:$C${OUT_LAST},\"EX\")", out_qty_ex_by_sku[code]),
        (f"=SUMIFS({OUTS}!$E${OUT_FIRST}:$E${OUT_LAST},{OUTS}!$D${OUT_FIRST}:$D${OUT_LAST},$A{r},"
         f"{OUTS}!$C${OUT_FIRST}:$C${OUT_LAST},\"RP\")", out_qty_rp_by_sku[code]),
        (f"=D{r}+J{r}-K{r}-L{r}", rk["end_sell"]),
        (f"=E{r}+SUMIFS({OCS}!$E${OCC_FIRST}:$E${OCC_LAST},{OCS}!$C${OCC_FIRST}:$C${OCC_LAST},$A{r})",
         rk["end_occ"]),
        (f"=F{r}+SUMIFS({EXS}!$E${EX_D_FIRST}:$E${EX_D_LAST},{EXS}!$D${EX_D_FIRST}:$D${EX_D_LAST},$A{r},"
         f"{EXS}!$Z${EX_D_FIRST}:$Z${EX_D_LAST},\"否\")-"
         f"SUMIFS({EXS}!$E${EX_D_FIRST}:$E${EX_D_LAST},{EXS}!$D${EX_D_FIRST}:$D${EX_D_LAST},$A{r},"
         f"{EXS}!$AA${EX_D_FIRST}:$AA${EX_D_LAST},\"是\")", rk["end_transit"]),
        (f"=G{r}+SUMIFS({INS}!$E${IN_FIRST}:$E${IN_LAST},{INS}!$C${IN_FIRST}:$C${IN_LAST},$A{r},"
         f"{INS}!$H${IN_FIRST}:$H${IN_LAST},\"残品\")", rk["end_res"]),
        (f"=H{r}+SUMIFS({INS}!$E${IN_FIRST}:$E${IN_LAST},{INS}!$C${IN_FIRST}:$C${IN_LAST},$A{r},"
         f"{INS}!$H${IN_FIRST}:$H${IN_LAST},\"报废\")", rk["end_scrap"]),
        (f"=I{r}+SUMIFS({INS}!$E${IN_FIRST}:$E${IN_LAST},{INS}!$C${IN_FIRST}:$C${IN_LAST},$A{r},"
         f"{INS}!$H${IN_FIRST}:$H${IN_LAST},\"返修\")", rk["end_rep"]),
        (f"=ROUND(D{r}*C{r},2)", rk["open_sell_amt"]),
        (f"=ROUND(J{r}*C{r},2)", rk["sell_in_amt"]),
        (f"=SUMIFS({OUTS}!$H${OUT_FIRST}:$H${OUT_LAST},{OUTS}!$D${OUT_FIRST}:$D${OUT_LAST},$A{r})",
         rk["out_amt"]),
        (f"=ROUND(M{r}*C{r},2)", rk["end_sell_amt"]),
        # 占用勾稽差：期末占用 - （期初占用 + 订单口径未释放承诺）
        (f"=N{r}-E{r}-(SUMIFS({EXS}!$G${EX_D_FIRST}:$G${EX_D_LAST},{EXS}!$F${EX_D_FIRST}:$F${EX_D_LAST},$A{r},"
         f"{EXS}!$Y${EX_D_FIRST}:$Y${EX_D_LAST},\"占用中\")+"
         f"SUMIFS({RPS}!$E${RP_D_FIRST}:$E${RP_D_LAST},{RPS}!$D${RP_D_FIRST}:$D${RP_D_LAST},$A{r},"
         f"{RPS}!$R${RP_D_FIRST}:$R${RP_D_LAST},\"占用中\"))", 0),
        # 在途勾稽差：期末在途 - 订单台账口径在途RMA预期量
        (f"=O{r}-SUMIFS({EXS}!$E${EX_D_FIRST}:$E${EX_D_LAST},{EXS}!$D${EX_D_FIRST}:$D${EX_D_LAST},$A{r},"
         f"{EXS}!$M${EX_D_FIRST}:$M${EX_D_LAST},\"退货在途\")", rk["end_transit"] - transit_truth),
        # 可售金额勾稽差：期初+回架入库-出库-期末
        (f"=ROUND(S{r}+T{r}-U{r}-V{r},2)", q2(rk["open_sell_amt"] + rk["sell_in_amt"]
                                          - rk["out_amt"] - rk["end_sell_amt"])),
        # 净流出金额：出库金额-入库账面金额(全分级)
        (f"=ROUND(U{r}-SUMIFS({INS}!$M${IN_FIRST}:$M${IN_LAST},{INS}!$C${IN_FIRST}:$C${IN_LAST},$A{r}),2)",
         q2(rk["out_amt"] - rk["in_amt"])),
    ]
    fmts = {3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
            10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: INT_FMT, 18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: NUM2_FMT,
            22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT, 26: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_stk, r, col, val, fmt=fmts.get(col))
tr = STK_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{STK_FIRST}:D{STK_LAST})", sum(s[5] for s in SKUS), INT_FMT),
        (f"=SUM(E{STK_FIRST}:E{STK_LAST})", sum(s[6] for s in SKUS), INT_FMT),
        (f"=SUM(F{STK_FIRST}:F{STK_LAST})", sum(s[7] for s in SKUS), INT_FMT),
        (f"=SUM(G{STK_FIRST}:G{STK_LAST})", sum(s[8] for s in SKUS), INT_FMT),
        (f"=SUM(H{STK_FIRST}:H{STK_LAST})", sum(s[9] for s in SKUS), INT_FMT),
        (f"=SUM(I{STK_FIRST}:I{STK_LAST})", sum(s[10] for s in SKUS), INT_FMT),
        (f"=SUM(J{STK_FIRST}:J{STK_LAST})", sum(roll[c]["sell_in"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(K{STK_FIRST}:K{STK_LAST})", sum(out_qty_ex_by_sku.values()), INT_FMT),
        (f"=SUM(L{STK_FIRST}:L{STK_LAST})", sum(out_qty_rp_by_sku.values()), INT_FMT),
        (f"=SUM(M{STK_FIRST}:M{STK_LAST})", sum(roll[c]["end_sell"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(N{STK_FIRST}:N{STK_LAST})", sum(roll[c]["end_occ"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(O{STK_FIRST}:O{STK_LAST})", sum(roll[c]["end_transit"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(P{STK_FIRST}:P{STK_LAST})", sum(roll[c]["end_res"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(Q{STK_FIRST}:Q{STK_LAST})", sum(roll[c]["end_scrap"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(R{STK_FIRST}:R{STK_LAST})", sum(roll[c]["end_rep"] for c in SKU_CODES), INT_FMT),
        (f"=SUM(S{STK_FIRST}:S{STK_LAST})", tot_open_sell_amt, NUM2_FMT),
        (f"=SUM(T{STK_FIRST}:T{STK_LAST})", tot_sell_in_amt, NUM2_FMT),
        (f"=SUM(U{STK_FIRST}:U{STK_LAST})", tot_out_amt, NUM2_FMT),
        (f"=SUM(V{STK_FIRST}:V{STK_LAST})", tot_end_sell_amt, NUM2_FMT),
        (f"=SUM(W{STK_FIRST}:W{STK_LAST})", 0, NUM2_FMT),
        (f"=SUM(X{STK_FIRST}:X{STK_LAST})", 0, NUM2_FMT),
        (f"=SUM(Y{STK_FIRST}:Y{STK_LAST})", 0, NUM2_FMT),
        (f"=SUM(Z{STK_FIRST}:Z{STK_LAST})", net_flow_amt, NUM2_FMT),
], 1):
    if f:
        put(ws_stk, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_stk, tr, col, "", bold=True)
put(ws_stk, tr, 1, "合计", bold=True)
autowidth(ws_stk, [11, 9, 10, 10, 10, 10, 10, 10, 10, 12, 11, 11, 10, 10, 10, 10, 10, 10,
                   13, 15, 12, 13, 11, 11, 13, 12])
wrap_all(ws_stk)
print("stock sheet done")

# ---- Sheet1 联动核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {WAREHOUSE} 换货/补发联动库存核验结论总览（{VERIFY_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

ex_rng_m = f"{EXS}!$M${EX_D_FIRST}:$M${EX_D_LAST}"
ex_rng_v = f"{EXS}!$V${EX_D_FIRST}:$V${EX_D_LAST}"
ex_rng_w = f"{EXS}!$W${EX_D_FIRST}:$W${EX_D_LAST}"
ex_rng_x = f"{EXS}!$X${EX_D_FIRST}:$X${EX_D_LAST}"
ex_rng_ab = f"{EXS}!$AB${EX_D_FIRST}:$AB${EX_D_LAST}"
ex_rng_aa = f"{EXS}!$AA${EX_D_FIRST}:$AA${EX_D_LAST}"
ex_rng_p = f"{EXS}!$P${EX_D_FIRST}:$P${EX_D_LAST}"
ex_rng_ac = f"{EXS}!$AC${EX_D_FIRST}:$AC${EX_D_LAST}"
rp_rng_k = f"{RPS}!$K${RP_D_FIRST}:$K${RP_D_LAST}"
rp_rng_o = f"{RPS}!$O${RP_D_FIRST}:$O${RP_D_LAST}"
rp_rng_p = f"{RPS}!$P${RP_D_FIRST}:$P${RP_D_LAST}"
rp_rng_q = f"{RPS}!$Q${RP_D_FIRST}:$Q${RP_D_LAST}"
rp_rng_t = f"{RPS}!$T${RP_D_FIRST}:$T${RP_D_LAST}"
rp_rng_u = f"{RPS}!$U${RP_D_FIRST}:$U${RP_D_LAST}"
in_rng_h = f"{INS}!$H${IN_FIRST}:$H${IN_LAST}"

summary_rows = [
    ("单据总数", (f"=COUNTA({EXS}!$A${EX_D_FIRST}:$A${EX_D_LAST})+COUNTA({RPS}!$A${RP_D_FIRST}:$A${RP_D_LAST})",
                 len(ex_orders) + len(rp_orders)), "张", "换货+补发单据合计"),
    ("换货单数", (f"=COUNTA({EXS}!$A${EX_D_FIRST}:$A${EX_D_LAST})", len(ex_orders)), "张", "EX单据"),
    ("补发单数", (f"=COUNTA({RPS}!$A${RP_D_FIRST}:$A${RP_D_LAST})", len(rp_orders)), "张", "RP单据"),
    ("换货单-记录已完成", (f'=COUNTIF({ex_rng_m},"已完成")', ex_status_cnt["已完成"]), "张", "台账登记状态"),
    ("换货单-记录待出库", (f'=COUNTIF({ex_rng_m},"待出库")', ex_status_cnt["待出库"]), "张", "台账登记状态"),
    ("换货单-记录挂起核实", (f'=COUNTIF({ex_rng_m},"挂起核实")', ex_status_cnt["挂起核实"]), "张", "台账登记状态"),
    ("换货单-记录退货在途", (f'=COUNTIF({ex_rng_m},"退货在途")', ex_status_cnt["退货在途"]), "张", "台账登记状态"),
    ("换货单-记录已取消", (f'=COUNTIF({ex_rng_m},"已取消")', ex_status_cnt["已取消"]), "张", "台账登记状态"),
    ("补发单-记录已出库", (f'=COUNTIF({rp_rng_k},"已出库")', rp_status_cnt["已出库"]), "张", "台账登记状态"),
    ("补发单-记录待出库", (f'=COUNTIF({rp_rng_k},"待出库")', rp_status_cnt["待出库"]), "张", "台账登记状态"),
    ("补发单-记录已取消", (f'=COUNTIF({rp_rng_k},"已取消")', rp_status_cnt["已取消"]), "张", "台账登记状态"),
    ("状态一致性异常数", (f'=COUNTIF({ex_rng_v},"不一致")+COUNTIF({rp_rng_o},"不一致")',
                     len(ex_anomalies) + len(rp_anomalies)), "张", "记录状态vs事实推导状态不一致"),
    ("入库流水数", (f"=COUNTA({INS}!$A${IN_FIRST}:$A${IN_LAST})", len(inbound)), "条", "已签收换货单"),
    ("已签收换货单数", (f"=COUNTIF({ex_rng_aa},\"是\")", sum(1 for o in ex_orders if o["sign"])), "张", "签收日期非空"),
    ("入出库流水闭合差", ("=B16-B17", 0), "条", "入库流水-已签收换货单，应=0"),
    ("出库流水数", (f"=COUNTA({OUTS}!$A${OUT_FIRST}:$A${OUT_LAST})", len(outbound)), "条", "事实已出库单据"),
    ("事实已出库单据数", (f"=COUNTIF({ex_rng_ab},\"是\")+COUNTIF({rp_rng_t},\"是\")",
                      sum(1 for f in outbound)), "张", "出库日期非空单据"),
    ("记录已出库类单据数", (f'=COUNTIF({ex_rng_m},"已完成")+COUNTIF({rp_rng_k},"已出库")',
                        ex_status_cnt["已完成"] + rp_status_cnt["已出库"]), "张", "含状态字段判例"),
    ("出库流水闭合差", ("=B19-B20", 0), "条", "出库流水-事实已出库，应=0"),
    ("记录与事实出库差", ("=B21-B20", len(ex_anomalies) + len(rp_anomalies)), "张", "状态字段不一致数，应=2"),
    ("差异判定-一致", (f'=COUNTIF({ex_rng_p},"一致")', diff_cnt["一致"]), "张", "实收=预期"),
    ("差异判定-短少容差内", (f'=COUNTIF({ex_rng_p},"短少容差内")', diff_cnt["短少容差内"]), "张", "diff=-1且实收≥1"),
    ("差异判定-短少超差", (f'=COUNTIF({ex_rng_p},"短少超差")', diff_cnt["短少超差"]), "张", "触发挂起"),
    ("差异判定-多收", (f'=COUNTIF({ex_rng_p},"多收")', diff_cnt["多收"]), "张", "触发挂起"),
    ("差异判定-不适用", (f'=COUNTIF({ex_rng_p},"不适用")', diff_cnt["不适用"]), "张", "在途/取消无入库"),
    ("同日出库单数(T+0)", (f"=COUNTIF({ex_rng_ac},\"是\")", t0_cnt), "张", "出库日=签收日"),
    ("出库数量核验异常", (f'=COUNTIF({ex_rng_w},"不一致")+COUNTIF({rp_rng_p},"不一致")', 0), "张", "出库量≠单据量"),
    ("出库前置异常", (f'=COUNTIF({ex_rng_x},"异常")', 0), "张", "换货出库早于签收"),
    ("关联RMA无效数", (f'=COUNTIF({rp_rng_q},"无效")', 0), "张", "补发关联RMA须有效"),
    ("先发后收补发数", (f'=COUNTIF({rp_rng_u},"先发后收")', linked_cnt), "张", "补发出库早于关联换货签收"),
    ("占用变动流水数", (f"=COUNTA({OCS}!$A${OCC_FIRST}:$A${OCC_LAST})", len(occ)), "条", "占用四类变动"),
    ("期末占用合计", (f"=SUM({STKS}!$N${STK_FIRST}:$N${STK_LAST})",
                 sum(roll[c]["end_occ"] for c in SKU_CODES)), "件", "六桶之一"),
    ("期末退货在途合计", (f"=SUM({STKS}!$O${STK_FIRST}:$O${STK_LAST})",
                      sum(roll[c]["end_transit"] for c in SKU_CODES)), "件", "RMA预期量口径"),
    ("期末可售合计", (f"=SUM({STKS}!$M${STK_FIRST}:$M${STK_LAST})",
                 sum(roll[c]["end_sell"] for c in SKU_CODES)), "件", "可售桶期末"),
    ("入库实收总量", (f"=SUM({INS}!$E${IN_FIRST}:$E${IN_LAST})", fin["in_qty"]), "件", "全部分级"),
    ("出库总量", (f"=SUM({OUTS}!$E${OUT_FIRST}:$E${OUT_LAST})", fin["out_qty"]), "件", "换货+补发"),
    ("入库账面成本", (f"=SUM({INS}!$M${IN_FIRST}:$M${IN_LAST})", float(fin["in_amt"])), "元", "实收×成本"),
    ("出库成本", (f"=SUM({OUTS}!$H${OUT_FIRST}:$H${OUT_LAST})", float(fin["out_amt"])), "元", "出库量×成本"),
    ("库存净流出金额", ("=ROUND(B41-B40,2)", float(net_flow_amt)), "元", "出库成本-入库成本"),
    ("占用勾稽差合计", (f"=SUM({STKS}!$W${STK_FIRST}:$W${STK_LAST})", 0), "件", "应=0"),
    ("在途勾稽差合计", (f"=SUM({STKS}!$X${STK_FIRST}:$X${STK_LAST})", 0), "件", "应=0"),
    ("可售金额勾稽差合计", (f"=SUM({STKS}!$Y${STK_FIRST}:$Y${STK_LAST})", 0), "元", "应=0"),
    ("计数闭合差", ("=B4-B5-B6", 0), "张", "总数=EX+RP"),
    ("质检分级-可售回架", (f'=COUNTIF({in_rng_h},"可售回架")', disp_cnt["可售回架"]), "条", "入库流水分级"),
    ("质检分级-残品", (f'=COUNTIF({in_rng_h},"残品")', disp_cnt["残品"]), "条", "入库流水分级"),
    ("质检分级-报废", (f'=COUNTIF({in_rng_h},"报废")', disp_cnt["报废"]), "条", "入库流水分级"),
    ("质检分级-返修", (f'=COUNTIF({in_rng_h},"返修")', disp_cnt["返修"]), "条", "入库流水分级"),
    ("质检分级-无实物", (f'=COUNTIF({in_rng_h},"无实物")', disp_cnt["无实物"]), "条", "实收=0"),
    ("同SKU换货单数",
     (f"=SUMPRODUCT(--({EXS}!$D${EX_D_FIRST}:$D${EX_D_LAST}={EXS}!$F${EX_D_FIRST}:$F${EX_D_LAST}))",
      same_sku_cnt), "张", "退货SKU=换货SKU（两列相等计数）"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {40, 41, 42}:      # 入库账面成本/出库成本/净流出金额
                fmt = NUM2_FMT
            elif isinstance(val[1], (int, float)):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 核验报告与后续动作 ----
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
verdict_names = "、".join(f"{k}{v}张" for k, v in diff_cnt.items() if k != "不适用")
disp_names = "、".join(f"{k}{v}条" for k, v in disp_cnt.items())
anomaly_desc = "；".join(
    [f"{oid}记录状态与事实推导不一致" for oid in ex_anomalies + rp_anomalies])
report_rows = [
    ["核验结论", f"{WAREHOUSE} {PERIOD_START.isoformat()}~{PERIOD_END.isoformat()} 换货/补发联动库存核验：单据{len(ex_orders) + len(rp_orders)}张（换货{len(ex_orders)}+补发{len(rp_orders)}），入库流水{len(inbound)}条、出库流水{len(outbound)}条、占用变动{len(occ)}条；入出库流水与单据事实闭合差0，状态一致性异常{len(ex_anomalies) + len(rp_anomalies)}张（{anomaly_desc}），其余数量/占用/在途/金额勾稽全部闭合。", "联动核验结论总览"],
    ["换货联动", f"换货单{len(ex_orders)}张：事实已出库{ex_fact_cnt['已完成']}张、已签收未出库{ex_fact_cnt['待出库'] + ex_fact_cnt['挂起核实']}张（待出库{ex_fact_cnt['待出库']}+挂起核实{ex_fact_cnt['挂起核实']}）、退货在途{ex_fact_cnt['退货在途']}张、已取消{ex_fact_cnt['已取消']}张；差异判定{verdict_names}、不适用{diff_cnt['不适用']}张；同日出库(T+0){t0_cnt}张、同SKU换货{same_sku_cnt}张、换货数量≠RMA数量{qty_diff_cnt}张。", "换货单联动核验明细"],
    ["补发联动", f"补发单{len(rp_orders)}张：事实已出库{rp_fact_cnt['已出库']}张、待出库{rp_fact_cnt['待出库']}张、已取消{rp_fact_cnt['已取消']}张；补发原因分布：{'、'.join(f'{k}{v}张' for k, v in reason_cnt.items())}；关联RMA先发后收{linked_cnt}张全部核验有效。", "补发单核验明细"],
    ["入库归集", f"退货入库{len(inbound)}条、实收{fin['in_qty']}件，账面成本{fmt_wan(fin['in_amt'])}万元；质检分级：{disp_names}；可售回架回补可售库存，其余入残品/报废/返修/无实物桶。", "退货入库流水"],
    ["出库归集", f"出库{len(outbound)}条、{fin['out_qty']}件，出库成本{fmt_wan(fin['out_amt'])}万元（换货{sum(f['qty'] for f in outbound if f['otype']=='EX')}件+补发{sum(f['qty'] for f in outbound if f['otype']=='RP')}件）；库存净流出{fmt_wan(net_flow_amt)}万元。", "出库流水"],
    ["库存更新", f"12个SKU六桶滚动更新：期末可售合计{sum(roll[c]['end_sell'] for c in SKU_CODES)}件、期末占用合计{sum(roll[c]['end_occ'] for c in SKU_CODES)}件、期末退货在途合计{sum(roll[c]['end_transit'] for c in SKU_CODES)}件（RMA预期量口径）；占用/在途/可售金额勾稽差全部=0。", "库存台账更新与核验"],
    ["异常识别", f"状态字段不一致{len(ex_anomalies) + len(rp_anomalies)}张：{anomaly_desc}；出库数量核验异常0、出库前置异常0、关联RMA无效0、占用勾稽差0、在途勾稽差0。", "换货单联动核验明细/补发单核验明细"],
    ["后续动作", "状态字段不一致单据退回登记岗更正并复核；挂起核实单推进客服+仓库联合核实后决定补发/退款；短少容差内差异计入月度短少核销；先发后收补发持续风控白名单管理；六桶滚动口径与差异阈值写入退货仓日结门禁。", "库存台账更新与核验"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[14, 120, 34],
            title=f"{ENTITY} · {WAREHOUSE} 换货/补发联动库存核验报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}仓库运营组；核验基准日{VERIFY_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_换货补发联动库存核验与更新方案.xlsx"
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
    wse = wbv["换货单联动核验明细"]
    wsr = wbv["补发单核验明细"]
    wsi = wbv["退货入库流水"]
    wso = wbv["出库流水"]
    wss = wbv["联动核验结论总览"]
    wsk = wbv["库存台账更新与核验"]
    ex_by_seq = {o["id"]: o for o in ex_orders}
    rp_by_seq = {o["id"]: o for o in rp_orders}
    for r in range(EX_D_FIRST, EX_D_LAST + 1):
        oid = wse.cell(r, 1).value
        o = ex_by_seq[oid]
        inf = in_by_order.get(oid)
        outf = out_by_order.get(oid)
        exp_n = inf["received"] if inf else ""
        if wse.cell(r, 14).value != exp_n and not (exp_n == "" and wse.cell(r, 14).value in (None, "")):
            errors.append(f"{oid} 实收数量缓存错误: {wse.cell(r,14).value!r}!={exp_n!r}")
        if wse.cell(r, 16).value != o["diff_verdict"]:
            errors.append(f"{oid} 差异判定缓存错误")
        if wse.cell(r, 21).value != o["derived"]:
            errors.append(f"{oid} 应有状态缓存错误: {wse.cell(r,21).value!r}!={o['derived']!r}")
        exp_cons = "一致" if o["recorded"] == o["derived"] else "不一致"
        if wse.cell(r, 22).value != exp_cons:
            errors.append(f"{oid} 状态一致性缓存错误")
        if wse.cell(r, 25).value != ("占用中" if o["derived"] in ("待出库", "挂起核实", "退货在途") else "已释放"):
            errors.append(f"{oid} 占用状态缓存错误")
    for r in range(RP_D_FIRST, RP_D_LAST + 1):
        oid = wsr.cell(r, 1).value
        o = rp_by_seq[oid]
        outf = out_by_order.get(oid)
        exp_m = outf["qty"] if outf else ""
        if wsr.cell(r, 13).value != exp_m and not (exp_m == "" and wsr.cell(r, 13).value in (None, "")):
            errors.append(f"{oid} 补发出库数量缓存错误")
        if wsr.cell(r, 14).value != o["derived"]:
            errors.append(f"{oid} 补发应有状态缓存错误")
        exp_cons = "一致" if o["recorded"] == o["derived"] else "不一致"
        if wsr.cell(r, 15).value != exp_cons:
            errors.append(f"{oid} 补发状态一致性缓存错误")
        if o["rma_link"]:
            if wsr.cell(r, 17).value != "有效":
                errors.append(f"{oid} 关联RMA核验缓存错误")
            exp_seq = "先发后收" if (o["ship"] and ex_by_id[o["rma_link"]]["sign"]
                                      and o["ship"] < ex_by_id[o["rma_link"]]["sign"]) else "后发先收"
            if wsr.cell(r, 21).value != exp_seq:
                errors.append(f"{oid} 关联时序缓存错误: {wsr.cell(r,21).value!r}!={exp_seq!r}")
    for i, s in enumerate(SKUS, STK_FIRST):
        code = s[0]
        rk = roll[code]
        checks = {13: rk["end_sell"], 14: rk["end_occ"], 15: rk["end_transit"],
                  16: rk["end_res"], 17: rk["end_scrap"], 18: rk["end_rep"],
                  23: 0, 24: 0, 25: 0}
        for col, exp in checks.items():
            got = wsk.cell(i, col).value
            if isinstance(exp, float) or isinstance(got, float):
                if got is None or abs(float(got) - float(exp)) > 1e-7:
                    errors.append(f"{code} 台账{col}列缓存错误: {got!r}!={exp!r}")
            elif got != exp:
                errors.append(f"{code} 台账{col}列缓存错误: {got!r}!={exp!r}")
    # 总览关键单元格（B4=总数 B15=状态异常 B16/17=入库闭合 B19/20/21=出库闭合
    # B22/23=出库差 B30-33=核验异常 B34=占用流水 B35-37=期末三桶 B38-42=金额 B43-46=勾稽）
    checks_sum = {
        "B4": len(ex_orders) + len(rp_orders), "B5": len(ex_orders), "B6": len(rp_orders),
        "B15": len(ex_anomalies) + len(rp_anomalies),
        "B16": len(inbound), "B17": sum(1 for o in ex_orders if o["sign"]), "B18": 0,
        "B19": len(outbound), "B20": len(outbound),
        "B21": ex_status_cnt["已完成"] + rp_status_cnt["已出库"],
        "B22": 0, "B23": len(ex_anomalies) + len(rp_anomalies),
        "B30": 0, "B31": 0, "B32": 0, "B33": linked_cnt,
        "B34": len(occ),
        "B35": sum(roll[c]["end_occ"] for c in SKU_CODES),
        "B36": sum(roll[c]["end_transit"] for c in SKU_CODES),
        "B37": sum(roll[c]["end_sell"] for c in SKU_CODES),
        "B38": fin["in_qty"], "B39": fin["out_qty"],
        "B40": float(fin["in_amt"]), "B41": float(fin["out_amt"]),
        "B42": float(net_flow_amt),
        "B43": 0, "B44": 0, "B45": 0, "B46": 0,
    }
    for coord, exp in checks_sum.items():
        got = wss[coord].value
        if isinstance(exp, float) or isinstance(got, float):
            if got is None or abs(float(got) - float(exp)) > 1e-6:
                errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
        elif got != exp:
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十二、禁用词扫描、spec/TASK/docs/stats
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

prompt = f"""你是{LEGAL_ENTITY}仓库运营组的资深逆向履约库存专家。{WAREHOUSE}需对{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}期间的换货/补发单据做联动库存核验与更新。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立{EX_COUNT}张换货单与{RP_COUNT}张补发单的单据索引，核对渠道、SKU、数量、日期与记录状态；建立退货入库流水{len(inbound)}条、出库流水{len(outbound)}条、占用变动流水{len(occ)}条的流水索引。
2. 按附件02口径对每张换货单做联动核验：退货签收→实收数量与RMA预期差异判定（一致/短少容差内/短少超差/多收）→质检分级→换货出库（先收后发，出库日≥签收日）→占用释放；核验记录状态与事实推导状态的一致性。
3. 对每张补发单核验：无退货前置、出库数量=补发数量、关联RMA有效性与先发后收时序、占用释放。
4. 按附件02六桶口径对12个SKU做库存滚动更新：可售（期初+可售回架入库-换货出库-补发出库）、占用（期初+申请占用-释放）、退货在途（期初+非取消RMA预期-已签收RMA预期）、残品/报废/返修结存；核验期末占用=期内未释放承诺量、期末在途=期内在途RMA预期量。
5. 实算入库实收总量、出库总量、入库账面成本、出库成本与库存净流出金额，输出勾稽校验；识别恰压线判例（差异=0/-1/+1、出库日=签收日T+0、占用余额、先发后收）。
6. 输出一份Excel核验方案，至少包含联动核验结论总览、换货单联动核验明细、补发单核验明细、退货入库流水、出库流水、库存占用变动流水、库存台账更新与核验、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；单据总数={EX_COUNT + RP_COUNT}=换货{EX_COUNT}+补发{RP_COUNT}；入库流水数=已签收换货单数；出库流水数=事实已出库单据数；占用/在途/可售金额勾稽差=0；状态一致性须逐单比对记录状态与事实推导状态并列出不一致单据。金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐单据判定、差异判定、分级归集、占用在途核验和财务勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01任务总账、批次节点与SKU池概览，确认核验期2026-03-01~2026-03-31、12个SKU与单据规模96张。",
    "读取附件03换货单64张与补发单32张明细台账，建立单据索引与字段口径。",
    "读取附件04期初库存、退货入库流水、出库流水与占用变动流水，建立流水索引。",
    "按附件02状态机与差异口径逐张换货单核验：签收/实收/差异判定/质检分级/出库前置/占用释放，推导应有状态并与记录状态比对。",
    "逐张补发单核验出库数量、关联RMA有效性与先发后收时序，核验占用释放。",
    "按六桶口径对12个SKU滚动更新期末可售/占用/在途/残品/报废/返修，核验占用与在途勾稽差、金额勾稽。",
    "完成COUNTIFS/SUMIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel核验方案。",
]

golden = f"""《{ENTITY}_{WAREHOUSE}换货补发联动库存核验与更新方案》目标结论

一、总体结论
单据{len(ex_orders) + len(rp_orders)}张（换货{len(ex_orders)}+补发{len(rp_orders)}）；退货入库流水{len(inbound)}条（实收{fin['in_qty']}件、账面成本{fmt_wan(fin['in_amt'])}万元）、出库流水{len(outbound)}条（{fin['out_qty']}件、成本{fmt_wan(fin['out_amt'])}万元）、占用变动{len(occ)}条。入库流水=已签收换货单、出库流水=事实已出库单据，闭合差0；库存净流出{fmt_wan(net_flow_amt)}万元。

二、换货联动核验
事实已出库{ex_fact_cnt['已完成']}张、已签收未出库{ex_fact_cnt['待出库'] + ex_fact_cnt['挂起核实']}张（待出库{ex_fact_cnt['待出库']}+挂起核实{ex_fact_cnt['挂起核实']}）、退货在途{ex_fact_cnt['退货在途']}张、已取消{ex_fact_cnt['已取消']}张。差异判定：{verdict_names}、不适用{diff_cnt['不适用']}张；质检分级{disp_names}。同日出库(T+0){t0_cnt}张、同SKU换货{same_sku_cnt}张、换货数量≠RMA数量{qty_diff_cnt}张。

三、补发联动核验
补发单{len(rp_orders)}张：事实已出库{rp_fact_cnt['已出库']}张、待出库{rp_fact_cnt['待出库']}张、已取消{rp_fact_cnt['已取消']}张；补发原因{'、'.join(f'{k}{v}张' for k, v in reason_cnt.items())}；关联RMA先发后收{linked_cnt}张全部有效。

四、库存更新
12个SKU六桶滚动：期末可售合计{sum(roll[c]['end_sell'] for c in SKU_CODES)}件、期末占用合计{sum(roll[c]['end_occ'] for c in SKU_CODES)}件、期末退货在途合计{sum(roll[c]['end_transit'] for c in SKU_CODES)}件；占用勾稽差、在途勾稽差、可售金额勾稽差全部=0。

五、异常识别
状态字段不一致{len(ex_anomalies) + len(rp_anomalies)}张：{anomaly_desc}；出库数量核验异常0、出库前置异常0、关联RMA无效0。

六、交付物说明
交付物为《{deliverable_name}》，含联动核验结论总览、换货单联动核验明细、补发单核验明细、退货入库流水、出库流水、库存占用变动流水、库存台账更新与核验、核验报告与后续动作8张工作表。关键汇总、逐单据判定、差异判定、分级归集、占用在途核验和财务勾稽使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["单据索引与流水完整性",
     f"正确识别换货单{len(ex_orders)}张、补发单{len(rp_orders)}张、退货入库流水{len(inbound)}条、出库流水{len(outbound)}条、占用变动流水{len(occ)}条，逐单建立单据号/原订单号/渠道/SKU/数量/日期/记录状态索引与流水号索引，无遗漏、无重复、无串项。",
     "联动核验的首要控制点是单据-流水对象一致性；单据或流水缺失会导致差异判定、占用释放与勾稽全部失真。",
     "附件01「SKU池概览」、附件03「换货单明细」「补发单明细」、附件04「退货入库流水」「出库流水」「占用变动流水」；交付物「换货单联动核验明细」「补发单核验明细」。",
     f"单据{len(ex_orders) + len(rp_orders)}=换货{len(ex_orders)}+补发{len(rp_orders)}；入库流水{len(inbound)}=已签收换货单；出库流水{len(outbound)}=事实已出库单据；占用流水{len(occ)}条。",
     "流水按单据号一对一对应（占用流水按事件多对一）；单据号与流水号唯一；证据位置可采用附件行号定位。",
     "漏建索引、把补发单当换货单核验、流水与单据数量对不上未识别、只汇总数不列逐条。"],
    ["换货单差异判定与挂起触发",
     f"正确计算每张换货单实收数量与RMA预期差异，判定一致{diff_cnt['一致']}张、短少容差内{diff_cnt['短少容差内']}张、短少超差{diff_cnt['短少超差']}张、多收{diff_cnt['多收']}张、不适用{diff_cnt['不适用']}张；短少超差与多收单挂起核实不出库。",
     "差异判定是退货入库质量门禁；容差内照常履约、超差挂起保占用，阈值口径（diff=-1且实收≥1）必须精确执行。",
     "附件02「差异与分级口径」、附件03「换货单明细」、附件04「退货入库流水」；交付物「换货单联动核验明细」N-P列。",
     f"判定五类合计{EX_COUNT}；挂起核实{ex_fact_cnt['挂起核实']}张=短少超差{diff_cnt['短少超差']}+多收{diff_cnt['多收']}。",
     "diff=实收-RMA预期；diff=-1且实收≥1判容差内，实收=0判短少超差；diff≥+1判多收；在途/取消单判定不适用。",
     "把diff=-1一律判超差、把多收当正常、挂起单仍出库、用记录状态代替实收计算差异。"],
    ["质检分级与入库去向归集",
     f"正确按质检分级归集{len(inbound)}条入库流水：可售回架{disp_cnt['可售回架']}条、残品{disp_cnt['残品']}条、报废{disp_cnt['报废']}条、返修{disp_cnt['返修']}条、无实物{disp_cnt['无实物']}条；可售回架回补可售库存，其余入对应结存桶。",
     "质检分级决定退货品入哪个库存桶；可售回架是唯一回补可售的分级，错分级会直接错算期末可售。",
     "附件02「差异与分级口径」、附件04「退货入库流水」质检分级列、附件05「质检分级标准」；交付物「退货入库流水」「库存台账更新与核验」。",
     f"分级合计{len(inbound)}条；实收=0判无实物不入任何桶。",
     "分级以附件04入库流水质检分级列为准；可售回架入可售桶、残品入残品结存、报废入报废累计、返修入返修在途、无实物不入账。",
     "把残品/报废回补可售、无实物入残品桶、分级与入库去向不一致未识别。"],
    ["换货出库联动与先收后发核验",
     f"正确核验换货出库与退货入库联动：事实已出库{ex_fact_cnt['已完成']}张全部有出库流水且出库数量=换货数量；出库日期≥签收日期（先收后发），同日出库(T+0){t0_cnt}张判通过；挂起/待出库/在途/取消单无出库流水。",
     "换货出库是退货入库的下游联动；先收后发是库存占用释放的前提，出库早于签收会造成未收货先发出的库存风险。",
     "附件02「单据类型与状态机」「差异与分级口径」、附件03「换货单明细」、附件04「出库流水」；交付物「换货单联动核验明细」S-X列。",
     f"出库流水闭合差=0；出库前置异常=0；出库数量核验异常=0；T+0出库{t0_cnt}张。",
     "出库数量=单据换货数量（非RMA数量）；出库日≥签收日含同日；无出库事实的单据不得有出库流水。",
     "把换货数量当RMA数量核对、允许出库早于签收、挂起单误出库、出库流水与单据一一对应关系错乱。"],
    ["补发单核验与关联RMA时序",
     f"正确核验补发单{len(rp_orders)}张：事实已出库{rp_fact_cnt['已出库']}张、待出库{rp_fact_cnt['待出库']}张、已取消{rp_fact_cnt['已取消']}张；补发原因分布{'、'.join(f'{k}{v}张' for k, v in reason_cnt.items())}；关联RMA{linked_cnt}张全部有效且为先发后收时序。",
     "补发无退货前置、可先发后收；关联RMA必须指向有效换货单，时序须核验补发出库早于关联换货签收。",
     "附件02「差异与分级口径」「单据类型与状态机」、附件03「补发单明细」、附件04「出库流水」；交付物「补发单核验明细」。",
     f"补发出库{sum(f['qty'] for f in outbound if f['otype']=='RP')}件；关联RMA无效=0；先发后收{linked_cnt}张。",
     "补发单不产生入库流水；关联RMA有效=指向存在的换货单号；先发后收=补发出库日<关联换货签收日。",
     "给补发单找退货前置、关联RMA指向不存在单据未识别、把先发后收当异常、补发数量与出库数量不符未发现。"],
    ["库存占用释放与六桶滚动",
     f"正确按六桶口径对12个SKU滚动更新：期末可售合计{sum(roll[c]['end_sell'] for c in SKU_CODES)}件、期末占用合计{sum(roll[c]['end_occ'] for c in SKU_CODES)}件、期末退货在途合计{sum(roll[c]['end_transit'] for c in SKU_CODES)}件；占用勾稽差、在途勾稽差、可售金额勾稽差全部=0。",
     "占用释放是换货/补发履约完成的库存闭环；期末占用必须等于期内未释放承诺量，期末在途必须等于期内在途RMA预期量，这是状态一致性的核心。",
     "附件02「库存桶定义」、附件04「占用变动流水」「SKU期初库存」、附件03单据台账；交付物「库存占用变动流水」「库存台账更新与核验」。",
     f"占用流水{len(occ)}条（占用增加{sum(1 for f in occ if '占用' in f['vtype'])}+释放{sum(1 for f in occ if '释放' in f['vtype'])}）；勾稽差=0。",
     "占用增加按申请日、出库释放按出库日、取消释放按取消日；占用/在途按单据承诺量（换货数量/补发数量/RMA预期量）滚动，可售按实收与出库实物量滚动。",
     "把占用释放当成可售回补、在途按实收量而非预期量滚动、期末占用与订单承诺量对不上未识别、六桶混算。"],
    ["状态一致性核验与异常识别",
     f"正确逐单推导应有状态并与记录状态比对，识别状态字段不一致{len(ex_anomalies) + len(rp_anomalies)}张：{', '.join(ex_anomalies + rp_anomalies)}；出库数量核验异常0、出库前置异常0、关联RMA无效0。",
     "记录状态只是台账登记值，事实（日期+流水+差异）才是判定依据；状态一致性核验必须用事实重推而非抄记录，这是本题核心判分点。",
     "附件02「单据类型与状态机」、附件03单据明细、附件04流水；交付物「换货单联动核验明细」U-V列、「补发单核验明细」N-O列。",
     f"状态一致性异常={len(ex_anomalies) + len(rp_anomalies)}张；其余核验项异常=0。",
     "应有状态按事实推导：有取消日期→已取消；无签收→退货在途；签收且差异超差/多收→挂起核实；签收无出库→待出库；签收+出库→已完成；补发单无取消无出库→待出库。",
     "直接采信记录状态不重推、把状态字段不一致当正常、漏报不一致单据编号、把无出库事实的已完成记录当已完成。"],
    ["恰压线边界判例识别",
     f"完整识别恰压线判例：差异=0一致{diff_cnt['一致']}张、差异=-1容差内{diff_cnt['短少容差内']}张、差异=+1多收判例、多收+2判例、短少超差diff=-2/-3判例、出库日=签收日T+0{t0_cnt}张、占用余额边界、先发后收{linked_cnt}张。",
     "恰压线判例是核验规则边界正确性的试金石；闭区间与阈值边界必须按附件02口径判定，不能把容差内误判超差或把T+0误判违规。",
     "附件02「差异与分级口径」、附件03单据明细、附件04流水；交付物「换货单联动核验明细」「补发单核验明细」「联动核验结论总览」。",
     "diff=0/-1/+1/-2/-3五档判定、T+0出库{t0_cnt}张、先发后收{linked_cnt}张、占用/在途余额边界；判定误差为0。",
     "diff=-1且实收≥1判容差内；diff=-1且实收=0判短少超差；出库日=签收日判通过不判异常；先发后收是合规联动不是异常。",
     "把diff=-1一律判超差、把T+0出库判违规、把先发后收当异常、把占用余额非零当错误。"],
    ["汇总闭合、公式勾稽与证据链",
     f"交付物使用真实Excel公式：{EX_COUNT}张换货单+{RP_COUNT}张补发单逐单判定、{len(inbound)}条入库+{len(outbound)}条出库+{len(occ)}条占用流水归集、12个SKU六桶滚动；计数闭合（单据{len(ex_orders) + len(rp_orders)}=EX{len(ex_orders)}+RP{len(rp_orders)}）、入出库流水闭合差=0、占用/在途/可售金额勾稽差=0；逐单据判定携带证据位置且与附件03台账、附件04流水一一对应，入库分级以附件04流水为准并与附件05分级标准一致，期初余额以附件04期初盘点为基数；OOXML缓存回读零误差。",
     "核验方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合和证据链完整是硬约束，跨附件关联（单据↔流水↔期初↔分级标准）验证联动核验在真实作业中可执行。",
     "附件01-05全部、交付物「联动核验结论总览」B4-B50；「换货单联动核验明细」「补发单核验明细」「库存台账更新与核验」。",
     f"入库实收{fin['in_qty']}件、入库成本{fmt_wan(fin['in_amt'])}万元、出库{fin['out_qty']}件、出库成本{fmt_wan(fin['out_amt'])}万元、净流出{fmt_wan(net_flow_amt)}万元；勾稽差=0；{EX_COUNT + RP_COUNT}个单据证据位置非空率100%、关联RMA有效率100%。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；金额2位小数ROUND_HALF_UP；证据位置可采用附件03/04行号或流水号等可复核引用方式。",
     "只写定性结论不列逐单据判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0、缺失证据位置无法回查、分级口径与附件05矛盾、期初余额取错基数。"],
    ["核验报告与库存治理建议（加分项）",
     "在完成基础核验外，给出可执行的退货仓库存治理建议：状态字段不一致单据退回登记岗更正并复核、挂起核实单推进客服+仓库联合核实、短少容差内差异计入月度短少核销、先发后收补发持续风控白名单管理、六桶滚动口径与差异阈值写入退货仓日结门禁。",
     "高质量核验不仅闭合本期数据，还应把差异阈值、状态一致性与占用释放口径沉淀为日结门禁，降低逆向履约库存漂移风险。",
     "交付物「核验报告与后续动作」「联动核验结论总览」「库存台账更新与核验」。",
     "至少提出3项可执行建议，且与本次差异/挂起/先发后收/勾稽数据直接对应。",
     "建议可侧重流程、系统或库位治理，但不得改变本次已适用的差异阈值、分级口径和先收后发规则。",
     "泛泛写加强培训、未引用具体单据/分级/金额、建议绕过挂起核实或占用约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "退货逆向履约工作流",
    "s3": "更新退货库存状态",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴电商逆向履约与仓储库存管理经验，主导过退货仓收货质检、换货补发履约、库存占用管理与台账核验；熟悉RMA差异判定、质检分级入库、先收后发与先发后收联动、占用-释放闭环和六桶库存滚动口径，能够把单据-流水-台账三方核验转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_换货补发联动任务总账.xlsx；附件02_换货补发联动规则规范.xlsx；附件03_换货补发订单明细台账.xlsx；附件04_库存与占用流水台账.xlsx；附件05_质检分级与渠道政策证据.xlsx",
    "long_attach1": "5份附件分别承载任务边界与批次节点、单据状态机与差异/分级/占用口径、96张单据明细台账、期初六桶库存与三条流水台账、质检分级标准与渠道售后政策。换货/补发联动库存核验必须跨附件关联单据明细、入库/出库/占用流水、期初余额和分级政策，缺少任一附件都无法唯一复算差异判定、状态推导、占用释放或勾稽校验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel换货补发联动库存核验与更新方案，内含96张单据的逐单联动核验与应有状态推导、差异判定与挂起触发、质检分级归集、先收后发与先发后收时序核验、12个SKU六桶库存滚动更新、占用/在途/金额勾稽校验和异常识别清单，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐单据证据链、SUMIFS复核和勾稽闭合，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "逆向履约与仓储库存专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 更新退货库存状态 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 更新退货库存状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 更新退货库存状态 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {WAREHOUSE} 2026-03-01~2026-03-31 换货/补发联动库存核验：对 {EX_COUNT} 张换货单（退货入库↔换货出库联动、先收后发）与 {RP_COUNT} 张补发单（可先发后收、关联RMA）做单据-流水-台账三方一致性核验，对 12 个 SKU 的可售/占用/退货在途/残品/报废/返修六桶库存滚动更新。任务链路为单据索引→差异判定→质检分级→出库联动→占用释放→六桶滚动→勾稽闭合→异常识别。

与同波 T2 区隔：T2=退货回库上架状态流转（质检分级→可售回架/残品/报废/返修四态流转、库存台账更新、在途状态监控）；本题=换货/补发联动库存（退货入库与换货出库的单据级联动、占用-释放闭环、跨单据状态一致性核验），不做回库上架分级流转。

meta 说明：本题为 wave_70 T3 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 单据：{EX_COUNT} 张换货单 + {RP_COUNT} 张补发单 = {EX_COUNT + RP_COUNT} 张；入库流水 {len(inbound)} 条、出库流水 {len(outbound)} 条、占用流水 {len(occ)} 条。
- 差异判定：一致 {diff_cnt['一致']}、短少容差内 {diff_cnt['短少容差内']}、短少超差 {diff_cnt['短少超差']}、多收 {diff_cnt['多收']}、不适用 {diff_cnt['不适用']}。
- 状态一致性异常 {len(ex_anomalies) + len(rp_anomalies)} 张（{', '.join(ex_anomalies + rp_anomalies)}）；出库数量/前置/关联RMA异常均=0。
- 边界判例：同日出库(T+0) {t0_cnt} 张、同SKU换货 {same_sku_cnt} 张、换货数量≠RMA数量 {qty_diff_cnt} 张、先发后收补发 {linked_cnt} 张。
- 期末：可售 {sum(roll[c]['end_sell'] for c in SKU_CODES)} 件、占用 {sum(roll[c]['end_occ'] for c in SKU_CODES)} 件、在途 {sum(roll[c]['end_transit'] for c in SKU_CODES)} 件；勾稽差全=0。
- 金额：入库实收 {fin['in_qty']} 件/{fmt_wan(fin['in_amt'])} 万元、出库 {fin['out_qty']} 件/{fmt_wan(fin['out_amt'])} 万元、净流出 {fmt_wan(net_flow_amt)} 万元。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_换货补发联动任务总账.xlsx、附件02_换货补发联动规则规范.xlsx、附件03_换货补发订单明细台账.xlsx、附件04_库存与占用流水台账.xlsx、附件05_质检分级与渠道政策证据.xlsx
- `deliverables/`（1）：{deliverable_name}（8 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 更新退货库存状态 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 更新退货库存状态

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 更新退货库存状态 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {WAREHOUSE} 换货/补发联动库存核验：{EX_COUNT} 张换货单+{RP_COUNT} 张补发单对 12 个 SKU 做退货入库↔换货出库联动、占用释放、六桶库存滚动与状态一致性核验，输出可审计 Excel 核验方案 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**换货/补发联动库存核验**（退货入库与换货出库的单据级联动、占用-释放闭环、跨单据状态一致性核验），与同 s3 的 T2 `7709037476781870884`（退货回库上架状态流转：质检分级→可售回架/残品/报废/返修四态流转、库存台账更新、在途状态监控）题型不同：T2 侧重退货品回库上架的分级状态机，本题侧重换货/补发单据与库存占用的联动闭环，不做回库上架分级流转。
- 核心证据是单据状态机与差异/分级/占用口径、96 张单据明细、三条流水台账（入库/出库/占用变动）和六桶期初余额。
- 差异口径：diff=实收-RMA预期；diff=0一致、diff=-1且实收≥1短少容差内、diff≥+1多收、其余短少超差；超差/多收挂起核实不出库。
- 联动口径：换货单先收后发（出库日≥签收日）；补发单可先发后收（关联RMA须有效且出库早于关联换货签收）。
- 状态一致性=记录状态 vs 事实推导状态逐单比对，本题含 2 张状态字段不一致判例（记录已完成/已出库但无出库事实）。

## 关键数字（tmp/stats.json 实算）

- 单据：{EX_COUNT} 张换货单+{RP_COUNT} 张补发单={EX_COUNT + RP_COUNT} 张；入库流水 {len(inbound)} 条、出库流水 {len(outbound)} 条、占用流水 {len(occ)} 条。
- 差异判定：一致 {diff_cnt['一致']}、短少容差内 {diff_cnt['短少容差内']}、短少超差 {diff_cnt['短少超差']}、多收 {diff_cnt['多收']}、不适用 {diff_cnt['不适用']}。
- 事实状态：换货单 已完成{ex_fact_cnt['已完成']}/待出库{ex_fact_cnt['待出库']}/挂起核实{ex_fact_cnt['挂起核实']}/退货在途{ex_fact_cnt['退货在途']}/已取消{ex_fact_cnt['已取消']}；补发单 已出库{rp_fact_cnt['已出库']}/待出库{rp_fact_cnt['待出库']}/已取消{rp_fact_cnt['已取消']}。
- 异常：状态字段不一致 {len(ex_anomalies) + len(rp_anomalies)} 张（{', '.join(ex_anomalies + rp_anomalies)}）；出库数量/前置/关联RMA异常=0。
- 边界判例：T+0出库 {t0_cnt}、同SKU换货 {same_sku_cnt}、换货数量≠RMA数量 {qty_diff_cnt}、先发后收 {linked_cnt}。
- 期末：可售 {sum(roll[c]['end_sell'] for c in SKU_CODES)}、占用 {sum(roll[c]['end_occ'] for c in SKU_CODES)}、在途 {sum(roll[c]['end_transit'] for c in SKU_CODES)}；勾稽差全=0。
- 金额：入库 {fin['in_qty']}件/{fmt_wan(fin['in_amt'])}万元、出库 {fin['out_qty']}件/{fmt_wan(fin['out_amt'])}万元、净流出 {fmt_wan(net_flow_amt)}万元。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_换货补发联动任务总账.xlsx, 附件02_换货补发联动规则规范.xlsx, 附件03_换货补发订单明细台账.xlsx, 附件04_库存与占用流水台账.xlsx, 附件05_质检分级与渠道政策证据.xlsx |
| `deliverables/`（GT） | {deliverable_name}（8 表：联动核验结论总览/换货单联动核验明细/补发单核验明细/退货入库流水/出库流水/库存占用变动流水/库存台账更新与核验/核验报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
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
# 十三、禁用词扫描与 stats.json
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
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY, warehouse=WAREHOUSE,
    generated_date=TODAY,
    period_start=PERIOD_START.isoformat(), period_end=PERIOD_END.isoformat(),
    verify_date=VERIFY_DATE.isoformat(), open_stock_date=OPEN_STOCK_DATE.isoformat(),
    scenario="换货/补发联动库存核验：退货入库↔换货出库联动+占用释放+六桶库存滚动+状态一致性核验",
    differentiation="与同波T2区隔：T2=退货回库上架四态流转状态机；本题=换货/补发联动库存闭环核验",
    sku=dict(total=len(SKUS), categories=len(CATS),
             per_category={c: sum(1 for s in SKUS if s[1] == c) for c in CATS}),
    orders=dict(
        total=len(ex_orders) + len(rp_orders), exchange=len(ex_orders), replenish=len(rp_orders),
        ex_recorded=dict(ex_status_cnt), ex_derived=dict(ex_fact_cnt),
        rp_recorded=dict(rp_status_cnt), rp_derived=dict(rp_fact_cnt),
        anomalies=dict(exchange=ex_anomalies, replenish=rp_anomalies),
        channels=dict(channel_cnt), reasons=dict(reason_cnt),
    ),
    flows=dict(
        inbound=len(inbound), outbound=len(outbound), occupancy=len(occ),
        inbound_qty=fin["in_qty"], outbound_qty=fin["out_qty"],
        outbound_ex=sum(f["qty"] for f in outbound if f["otype"] == "EX"),
        outbound_rp=sum(f["qty"] for f in outbound if f["otype"] == "RP"),
        occupancy_increase=sum(1 for f in occ if "占用" in f["vtype"]),
        occupancy_release=sum(1 for f in occ if "释放" in f["vtype"]),
    ),
    diff_verdict=dict(diff_cnt),
    disposition=dict(disp_cnt),
    boundary_cases=dict(
        diff_zero="diff=0判一致", diff_minus1="diff=-1且实收≥1判短少容差内",
        diff_minus1_zero="diff=-1且实收=0判短少超差", diff_plus="diff≥+1判多收挂起",
        t0_ship="出库日=签收日判通过", same_sku_exchange="退货SKU=换货SKU",
        qty_diff="换货数量≠RMA数量", linked_rma="补发关联RMA先发后收",
        status_field_anomaly="记录状态≠事实推导状态（2张判例）",
    ),
    inventory=dict(
        per_sku={c: dict(
            open_sell=SKU_BY_CODE[c][5], open_occ=SKU_BY_CODE[c][6],
            end_sell=roll[c]["end_sell"], end_occ=roll[c]["end_occ"],
            end_transit=roll[c]["end_transit"], end_res=roll[c]["end_res"],
            end_scrap=roll[c]["end_scrap"], end_rep=roll[c]["end_rep"],
            sell_in=roll[c]["sell_in"], out_ex=out_qty_ex_by_sku[c],
            out_rp=out_qty_rp_by_sku[c], out_total=roll[c]["out_q"],
        ) for c in SKU_CODES},
        totals=dict(
            end_sell=sum(roll[c]["end_sell"] for c in SKU_CODES),
            end_occ=sum(roll[c]["end_occ"] for c in SKU_CODES),
            end_transit=sum(roll[c]["end_transit"] for c in SKU_CODES),
            end_res=sum(roll[c]["end_res"] for c in SKU_CODES),
            end_scrap=sum(roll[c]["end_scrap"] for c in SKU_CODES),
            end_rep=sum(roll[c]["end_rep"] for c in SKU_CODES),
        ),
    ),
    financial=dict(
        inbound_qty=fin["in_qty"], inbound_amount=float(fin["in_amt"]),
        outbound_qty=fin["out_qty"], outbound_amount=float(fin["out_amt"]),
        net_outflow_amount=float(net_flow_amt),
        sellable_closure=float(q2(tot_open_sell_amt + tot_sell_in_amt - tot_out_amt - tot_end_sell_amt)),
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
    assertions=dict(
        order_total_is_96=len(ex_orders) + len(rp_orders) == 96,
        ex_count_is_64=len(ex_orders) == EX_COUNT,
        rp_count_is_32=len(rp_orders) == RP_COUNT,
        inbound_flows_59=len(inbound) == 59,
        inbound_eq_signed=len(inbound) == sum(1 for o in ex_orders if o["sign"] is not None),
        outbound_flows_71=len(outbound) == 71,
        outbound_eq_shipped=len(outbound) == sum(1 for o in ex_orders if o["ship"] is not None)
        + sum(1 for o in rp_orders if o["ship"] is not None),
        occ_flows_171=len(occ) == 171,
        occ_net_closure=all(roll[c]["end_occ"] - SKU_BY_CODE[c][6] == occ_truth_by_sku[c] for c in SKU_CODES),
        transit_closure=all(roll[c]["end_transit"] == transit_truth_by_sku[c] for c in SKU_CODES),
        sellable_positive=all(roll[c]["end_sell"] > 0 for c in SKU_CODES),
        status_anomalies_2=len(ex_anomalies) + len(rp_anomalies) == 2,
        linked_rma_8=linked_cnt == 8,
        financial_closure=q2(tot_open_sell_amt + tot_sell_in_amt - tot_out_amt) == tot_end_sell_amt,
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
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
