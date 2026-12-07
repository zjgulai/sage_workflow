#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037393492528937 退换货与退款工作流 > 核验商品订单状态（P2，meta_hit=false）
场景：棉朵BloomBaby 订单状态核验批次 OB2026-0305（核验基准日 2026-03-05），
      对 6 渠道 120 笔订单（下单窗口 2026-01-05~2026-03-05 共 60 天）做订单生命周期
      状态核验：待付款/待发货/已发货/已签收/已完成/已取消六态状态机合法性、
      状态与实物证据（支付/发货/物流/签收/完成/取消/售后）一致性、
      金额勾稽（实付=商品-优惠+运费+其他）、时间逻辑与超时未关识别，
      异常订单分级处置与归集闭合校验，输出结构化 Excel 核验底稿。
      与同波 T4（7709037467601473316 售后关联订单状态回溯）区隔：
      本题只做基础订单生命周期状态核验，不回溯售后单对订单状态的影响。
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

TID = "7709037393492528937"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH_ID = "OB2026-0305"
CUTOFF = date(2026, 3, 5)               # 核验基准日（数据截点）
WIN_START = date(2026, 1, 5)            # 下单窗口起
WIN_END = date(2026, 3, 5)              # 下单窗口止（=基准日）
WIN_DAYS = (WIN_END - WIN_START).days + 1   # 60
N_ORDERS = 120
TIMEOUT_DAYS = 2                        # 待付款距基准日>=2天(48h)未关判超时未关
AMT_TOL = Decimal("0.005")              # 金额勾稽容差（元）

# 渠道：code, 名称, 渠道类型, 运营模式, 订单数（渠道×状态矩阵行合计）
CHANNELS = [
    ("TM", "天猫旗舰店", "货架电商", "平台自营旗舰", 26),
    ("JD", "京东旗舰店", "货架电商", "平台自营旗舰", 22),
    ("DY", "抖音小店", "内容电商", "平台自营店铺", 20),
    ("PDD", "拼多多店", "特卖电商", "平台自营店铺", 18),
    ("APP", "微信小程序商城", "私域商城", "品牌自营", 18),
    ("VX", "视频号小店", "内容电商", "平台自营店铺", 16),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

# 订单状态（展示序）：code, 名称, 定义
STATUSES = [
    ("待付款", "订单已创建待支付"),
    ("待发货", "已支付待仓库出库"),
    ("已发货", "已出库并由承运商揽收"),
    ("已签收", "已妥投签收"),
    ("已完成", "签收后确认收货或超时自动完成"),
    ("已取消", "订单关闭不再履约"),
]
STATUS_NAMES = [s[0] for s in STATUSES]
STATUS_DEFS = {s[0]: s[1] for s in STATUSES}

# 渠道×状态订单数矩阵（行=渠道，列=状态序：待付款/待发货/已发货/已签收/已完成/已取消）
STATUS_MATRIX = {
    "TM":  {"待付款": 1, "待发货": 3, "已发货": 4, "已签收": 5, "已完成": 10, "已取消": 3},
    "JD":  {"待付款": 1, "待发货": 3, "已发货": 3, "已签收": 4, "已完成": 9,  "已取消": 2},
    "DY":  {"待付款": 1, "待发货": 2, "已发货": 3, "已签收": 4, "已完成": 8,  "已取消": 2},
    "PDD": {"待付款": 1, "待发货": 2, "已发货": 3, "已签收": 3, "已完成": 8,  "已取消": 1},
    "APP": {"待付款": 1, "待发货": 2, "已发货": 3, "已签收": 3, "已完成": 8,  "已取消": 1},
    "VX":  {"待付款": 1, "待发货": 2, "已发货": 2, "已签收": 3, "已完成": 7,  "已取消": 1},
}
STATUS_TOTALS = {s: sum(STATUS_MATRIX[c][s] for c in CH_CODES) for s in STATUS_NAMES}
assert sum(STATUS_TOTALS.values()) == N_ORDERS == sum(c[4] for c in CHANNELS)
assert STATUS_TOTALS == {"待付款": 6, "待发货": 14, "已发货": 18, "已签收": 22, "已完成": 50, "已取消": 10}

# 物流公司：code, 名称, 运单号前缀
CARRIERS = [
    ("SF", "顺丰速运", "SF"),
    ("JD", "京东物流", "JD"),
    ("ZT", "中通快递", "ZT"),
    ("YT", "圆通速递", "YT"),
    ("YD", "韵达快递", "YD"),
    ("JT", "极兔速递", "JT"),
]
CAR_BY_CODE = {c[0]: c for c in CARRIERS}
SIGN_METHODS = ["本人签收", "家人代收", "快递柜签收", "驿站代收"]
CANCEL_REASONS = {
    "unpaid": ["超时未支付", "顾客主动取消", "商品下架"],
    "paid": ["顾客主动取消", "商品缺货", "价格调整"],
    "shipped": ["商品质量问题", "顾客拒收", "发错商品"],
}
AFTERSALE_NONE = "无售后"
ANOMALY_TYPES = ["证据缺失", "字段冲突", "非法流转", "金额不勾稽", "时间倒置", "超时未关"]

# 异常注入规格：(渠道, 状态, 序号) -> (异常类型, 判例键)
# 序号=该(渠道,状态)格内第几笔（1起）
ANOM_SPECS = {
    ("DY", "待发货", 1): ("字段冲突", "tracking_present"),       # 待发货却有物流单号
    ("TM", "已发货", 1): ("证据缺失", "missing_tracking"),      # 已发货无物流单号
    ("JD", "已发货", 1): ("金额不勾稽", "amt_p001"),
    ("PDD", "已签收", 1): ("证据缺失", "missing_sign_date"),    # 已签收无签收时间
    ("APP", "已签收", 1): ("时间倒置", "sign_before_ship"),
    ("TM", "已完成", 1): ("证据缺失", "missing_sign_date"),     # 已完成无签收时间
    ("JD", "已完成", 1): ("证据缺失", "missing_complete"),      # 已完成无完成时间
    ("DY", "已完成", 1): ("时间倒置", "complete_eq_sign"),
    ("PDD", "已完成", 1): ("金额不勾稽", "amt_m002"),
    ("TM", "已取消", 1): ("非法流转", "shipped_no_aftersale"),
    ("JD", "已取消", 1): ("非法流转", "shipped_no_aftersale"),
    ("DY", "已取消", 1): ("字段冲突", "complete_date_present"), # 已取消却有完成日期
    ("PDD", "已取消", 1): ("金额不勾稽", "amt_p100"),
}
# 超时未关：待付款订单下单日期=2026-03-03（恰=基准日-2天=48h，闭区间判超时）
TIMEOUT_CHANNELS = {"TM", "JD", "DY"}
# 已取消子类型：(渠道,序号) -> 子类型
CANC_SUBTYPE = {
    ("TM", 1): "shipped_illegal", ("TM", 2): "unpaid", ("TM", 3): "paid_unshipped",
    ("JD", 1): "shipped_illegal", ("JD", 2): "paid_unshipped",
    ("DY", 1): "shipped_full",    ("DY", 2): "shipped_consistent",
    ("PDD", 1): "paid_unshipped",
    ("APP", 1): "unpaid",
    ("VX", 1): "paid_unshipped",
}
# 金额不勾稽差值（实付-应付）：恰0.01最小越界 / -0.02 / +1.00
AMT_DELTA = {"amt_p001": Decimal("0.01"), "amt_m002": Decimal("-0.02"), "amt_p100": Decimal("1.00")}

ESC_MATRIX = [
    # 异常类型, 升级层级, 责任方, 处理时限h, 处理动作
    ("证据缺失", "L1数据补录", "订单运营专员", 24, "回查履约/物流系统补齐缺失证据字段并重跑核验"),
    ("字段冲突", "L2数据核实", "订单数据专员", 48, "核对系统状态与履约记录归属，修正错误登记"),
    ("非法流转", "L2流程核查", "售后流程专员", 48, "核查取消路径是否走退货退款，补登记售后凭证"),
    ("金额不勾稽", "L2财务核对", "财务结算专员", 48, "核对优惠/运费/实付分录，修正金额或补差价单"),
    ("时间倒置", "L1时序核查", "订单运营专员", 24, "核对各节点时间戳来源，修正倒置记录"),
    ("超时未关", "L1自动关单核查", "订单系统专员", 24, "确认超时未支付订单是否触发自动关单，补关单"),
]

# ============================================================
# 一、样式、公式缓存与通用写表工具（与已验证包同构）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
EPOCH = datetime(1899, 12, 30)

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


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


def excel_serial_full(d):
    if isinstance(d, date) and not isinstance(d, datetime):
        d = datetime.combine(d, datetime.min.time())
    return (d - EPOCH).total_seconds() / 86400.0


def dt(x):
    return datetime.combine(x, datetime.min.time()) if isinstance(x, date) and not isinstance(x, datetime) else x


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
    """回读公式与缓存值，要求零误差（日期缓存按完整 Excel serial 比对）。"""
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
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)) and not isinstance(cval, bool):
            if abs(float(cval) - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            if abs(excel_serial_full(cval) - float(exp)) > 1e-6:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、订单数据生成（渠道×状态矩阵 + 异常注入）
# ============================================================
# 商品金额区间（按渠道）：低价引流渠道客单低，旗舰店客单高
GOODS_RANGE = {
    "TM": (Decimal("99"), Decimal("1899")),
    "JD": (Decimal("69"), Decimal("1599")),
    "DY": (Decimal("39"), Decimal("899")),
    "PDD": (Decimal("29"), Decimal("599")),
    "APP": (Decimal("59"), Decimal("1299")),
    "VX": (Decimal("19"), Decimal("499")),
}
TAILS = [Decimal("0"), Decimal("0"), Decimal("0"), Decimal("0.50"), Decimal("0.90"), Decimal("0.99")]
# (运费, 权重)：0=包邮占比高
FREIGHT_OPTS = [(Decimal("0"), 42), (Decimal("8"), 14), (Decimal("10"), 12),
                (Decimal("12"), 10), (Decimal("15"), 8), (Decimal("20"), 6), (Decimal("25"), 8)]
# (其他费用, 权重)：0=无附加费；5=运费险；10=礼盒包装；15=上门安装指导
OTHER_OPTS = [(Decimal("0"), 58), (Decimal("5"), 20), (Decimal("10"), 12),
              (Decimal("15"), 6), (Decimal("30"), 4)]
# 状态日期窗口：(下单起, 下单止)，链路间隔上限（天）
DATE_WIN = {
    "已完成": (date(2026, 1, 5), date(2026, 2, 12), dict(pay=2, ship=3, sign=6, complete=9)),
    "已签收": (date(2026, 1, 5), date(2026, 2, 20), dict(pay=2, ship=3, sign=6)),
    "已发货": (date(2026, 1, 15), date(2026, 2, 28), dict(pay=2, ship=3)),
    "待发货": (date(2026, 2, 15), date(2026, 3, 4), dict(pay=1)),
}
CANC_WIN = {
    "unpaid": (date(2026, 2, 20), date(2026, 3, 4), 1),
    "paid_unshipped": (date(2026, 2, 10), date(2026, 3, 1), 2),
    "shipped_consistent": (date(2026, 1, 20), date(2026, 2, 20), 8),
    "shipped_illegal": (date(2026, 1, 20), date(2026, 2, 20), 8),
    "shipped_full": (date(2026, 1, 20), date(2026, 2, 15), 22),
}


def rand_date(rng, lo, hi):
    return lo + timedelta(days=rng.randrange((hi - lo).days + 1))


def pick_weighted(rng, opts):
    total = sum(w for _, w in opts)
    r = rng.uniform(0, total)
    acc = 0.0
    for v, w in opts:
        acc += w
        if r <= acc:
            return v
    return opts[-1][0]


def goods_of(rng, code):
    lo, hi = GOODS_RANGE[code]
    return q2(D(rng.randint(int(lo), int(hi))) + rng.choice(TAILS))


def discount_of(rng, goods):
    if rng.random() < 0.45:
        return Decimal("0.00")
    cap = min(goods * Decimal("0.25"), Decimal("150"))
    if cap <= 5:
        return Decimal("0.00")
    return q2(D(rng.uniform(5, float(cap))))


def carrier_of(idx):
    return CARRIERS[idx % len(CARRIERS)]


def tracking_no(carrier_code, idx):
    prefix = CAR_BY_CODE[carrier_code][2]
    return prefix + "".join(str((idx * 7 + k * 3 + 1) % 10) for k in range(10))


def sign_method_of(rng, idx):
    return SIGN_METHODS[(idx * 3 + rng.randrange(4)) % 4]


def build_dates_normal(status, order_date, rng):
    """正常状态链路日期：pay<=ship<=sign<complete，全部<=CUTOFF。"""
    gaps = DATE_WIN[status][2]
    d = dict(pay=None, ship=None, sign=None, complete=None)
    d["pay"] = order_date + timedelta(days=rng.randint(0, gaps["pay"]))
    if status in ("已发货", "已签收", "已完成"):
        d["ship"] = d["pay"] + timedelta(days=rng.randint(0, gaps["ship"]))
    if status in ("已签收", "已完成"):
        d["sign"] = d["ship"] + timedelta(days=rng.randint(1, gaps["sign"]))
    if status == "已完成":
        d["complete"] = d["sign"] + timedelta(days=rng.randint(3, gaps["complete"]))
    return d


def build_dates_canc(subtype, order_date, rng):
    """已取消子类型日期链。"""
    span = CANC_WIN[subtype][2]
    d = dict(pay=None, ship=None, sign=None, complete=None, cancel=None)
    if subtype == "unpaid":
        d["cancel"] = order_date + timedelta(days=rng.randint(0, span))
    elif subtype == "paid_unshipped":
        d["pay"] = order_date + timedelta(days=rng.randint(0, 1))
        d["cancel"] = d["pay"] + timedelta(days=rng.randint(0, span))
    elif subtype in ("shipped_consistent", "shipped_illegal"):
        d["pay"] = order_date + timedelta(days=rng.randint(0, 2))
        d["ship"] = d["pay"] + timedelta(days=rng.randint(0, 3))
        d["cancel"] = d["ship"] + timedelta(days=rng.randint(1, span))
    elif subtype == "shipped_full":
        d["pay"] = order_date + timedelta(days=rng.randint(0, 2))
        d["ship"] = d["pay"] + timedelta(days=rng.randint(0, 3))
        d["sign"] = d["ship"] + timedelta(days=rng.randint(1, 6))
        d["complete"] = d["sign"] + timedelta(days=rng.randint(3, 9))
        d["cancel"] = d["complete"] + timedelta(days=rng.randint(0, 2))
    return d


def gen_order(idx, ch_code, status, occ, anomaly, rng):
    """生成单笔订单记录（含异常注入）。返回 dict。"""
    ch = CH_BY_CODE[ch_code]
    spec = ANOM_SPECS.get((ch_code, status, occ))
    anom_type, anom_key = spec if spec else (None, None)
    rec = dict(idx=idx, ch_code=ch_code, ch_name=ch[1], status=status,
               order_date=None, goods=None, discount=None, freight=None, other=None,
               payable=None, paid=None, pay_status=None, pay_date=None, ship_date=None,
               tracking=None, carrier=None, sign_date=None, sign_method=None,
               complete_date=None, cancel_date=None, cancel_reason=None,
               aftersale=AFTERSALE_NONE, expect=anom_type or "一致", anom_key=anom_key,
               occ=occ)

    # ---- 下单日期 ----
    if status == "待付款":
        if ch_code in TIMEOUT_CHANNELS:
            rec["order_date"] = date(2026, 3, 3)      # 恰=基准日-2天 → 超时未关
        else:
            rec["order_date"] = date(2026, 3, 4) if idx % 2 else date(2026, 3, 5)
    elif status == "已取消":
        subtype = CANC_SUBTYPE[(ch_code, occ)]
        rec["canc_subtype"] = subtype
        win = CANC_WIN[subtype]
        rec["order_date"] = rand_date(rng, win[0], win[1])
    else:
        win = DATE_WIN[status]
        rec["order_date"] = rand_date(rng, win[0], win[1])
        rec["canc_subtype"] = None

    # ---- 金额 ----
    goods = goods_of(rng, ch_code)
    discount = discount_of(rng, goods)
    freight = pick_weighted(rng, FREIGHT_OPTS)
    other = pick_weighted(rng, OTHER_OPTS)
    payable = q2(goods - discount + freight + other)
    rec.update(goods=goods, discount=discount, freight=freight, other=other, payable=payable)

    # ---- 证据链日期与字段 ----
    paid_amount = payable
    if status == "待付款":
        rec.update(pay_status="未支付", paid=Decimal("0.00"))
    elif status == "待发货":
        rec.update(pay_status="已支付", paid=paid_amount, pay_date=rec["order_date"] + timedelta(days=rng.randint(0, 1)))
        if anom_key == "tracking_present":
            cc = carrier_of(idx)
            rec.update(tracking=tracking_no(cc[0], idx), carrier=cc[1])   # 字段冲突：待发货有物流单号
    elif status in ("已发货", "已签收", "已完成"):
        dd = build_dates_normal(status, rec["order_date"], rng)
        cc = carrier_of(idx)
        rec.update(pay_status="已支付", paid=paid_amount, pay_date=dd["pay"],
                   ship_date=dd["ship"], tracking=tracking_no(cc[0], idx), carrier=cc[1],
                   sign_date=dd["sign"], sign_method=(sign_method_of(rng, idx) if dd["sign"] else None),
                   complete_date=dd["complete"])
        # 异常注入
        if anom_key == "missing_tracking":
            rec["tracking"] = None                                # 已发货缺物流单号
        elif anom_key == "missing_sign_date":
            if status == "已签收":
                rec["sign_date"] = None                          # 已签收缺签收时间（签收方式保留）
            else:                                                # 已完成缺签收时间
                rec["sign_date"] = None
                rec["sign_method"] = None
        elif anom_key == "missing_complete":
            rec["complete_date"] = None                          # 已完成缺完成时间
        elif anom_key == "sign_before_ship":
            # 签收<发货：令 ship=pay+2, sign=pay+1（sign>pay 且 <ship，单点倒置）
            rec["pay_date"] = dd["pay"]
            rec["ship_date"] = dd["pay"] + timedelta(days=2)
            rec["sign_date"] = dd["pay"] + timedelta(days=1)
        elif anom_key == "complete_eq_sign":
            rec["complete_date"] = rec["sign_date"]              # 完成=签收（须严格晚于）
        elif anom_key and anom_key.startswith("amt_"):
            rec["paid"] = q2(paid_amount + AMT_DELTA[anom_key])  # 金额不勾稽
    elif status == "已取消":
        subtype = rec["canc_subtype"]
        dd = build_dates_canc(subtype, rec["order_date"], rng)
        is_paid = subtype != "unpaid"
        rec.update(pay_status="已支付" if is_paid else "未支付",
                   paid=(paid_amount if is_paid else Decimal("0.00")),
                   pay_date=dd["pay"], ship_date=dd["ship"],
                   sign_date=dd["sign"], complete_date=dd["complete"],
                   cancel_date=dd["cancel"])
        if dd["ship"]:
            cc = carrier_of(idx)
            rec.update(tracking=tracking_no(cc[0], idx), carrier=cc[1])
        if dd["sign"]:
            rec["sign_method"] = sign_method_of(rng, idx)
        # 取消原因按子类型
        pool = CANCEL_REASONS["unpaid" if subtype == "unpaid" else ("shipped" if "shipped" in subtype else "paid")]
        rec["cancel_reason"] = pool[rng.randrange(len(pool))]
        # 售后状态
        if subtype == "unpaid":
            rec["aftersale"] = AFTERSALE_NONE
        elif anom_key == "shipped_no_aftersale":
            rec["aftersale"] = AFTERSALE_NONE                    # 非法流转：发货后取消无售后
        else:
            rec["aftersale"] = "已退款"
        # 异常注入
        if anom_key == "complete_date_present":
            # 字段冲突：已取消却有签收/完成日期（全链路证据+取消）
            rec.update(status_evidence_full=True)
            dd2 = build_dates_normal("已完成", rec["order_date"], rng)
            rec.update(pay_date=dd2["pay"], ship_date=dd2["ship"],
                       sign_date=dd2["sign"], sign_method=sign_method_of(rng, idx),
                       complete_date=dd2["complete"])
            if dd2["ship"]:
                cc = carrier_of(idx)
                rec.update(tracking=tracking_no(cc[0], idx), carrier=cc[1])
            rec["cancel_date"] = dd2["complete"] + timedelta(days=rng.randint(0, 2))
            rec["cancel_reason"] = "系统误操作"
            rec["aftersale"] = "已退款"
        elif anom_key and anom_key.startswith("amt_"):
            rec["paid"] = q2(paid_amount + AMT_DELTA[anom_key])

    # ---- 售后状态多样性（仅已签收/已完成，约12笔非无售后，不影响状态判定）----
    if status in ("已签收", "已完成") and anom_key is None:
        if idx % 9 == 0:
            rec["aftersale"] = "退货退款中"
        elif idx % 17 == 0:
            rec["aftersale"] = "已退款"
        elif idx % 23 == 0:
            rec["aftersale"] = "换货中"

    # ---- 恰压线判例：一笔已签收 签收=发货同日（合法，sign>=ship 非严格）----
    if (ch_code, status, occ) == ("TM", "已签收", 2) and anom_key is None:
        rec["sign_date"] = rec["ship_date"]
    return rec


# ============================================================
# 三、生成全部订单并排序编号
# ============================================================
all_records = []
_gidx = 0
for ch in CH_CODES:
    for status in STATUS_NAMES:
        cnt = STATUS_MATRIX[ch][status]
        for occ in range(1, cnt + 1):
            _gidx += 1
            rng = random.Random(7709037393 + _gidx * 7919)
            all_records.append(gen_order(_gidx, ch, status, occ, None, rng))

# 全局排序：下单日期→渠道→状态→序号；随后统一编号与证据位置
all_records.sort(key=lambda r: (r["order_date"], r["ch_code"], r["status"], r["occ"], r["idx"]))
N_RECORDS = len(all_records)
assert N_RECORDS == N_ORDERS == 120
for i, r in enumerate(all_records, 1):
    r["seq"] = i
    r["order_no"] = f"BB{r['order_date']:%Y%m%d}-{i:04d}"
    r["evidence_pos"] = f"附件03-{i:03d}"

# ---- 边界断言：所有证据日期<=基准日 ----
for r in all_records:
    for f in ("order_date", "pay_date", "ship_date", "sign_date", "complete_date", "cancel_date"):
        if r[f] is not None:
            assert r[f] <= CUTOFF, (r["order_no"], f, r[f])

print("orders:", N_RECORDS, "| date range:",
      min(r["order_date"] for r in all_records), "~", max(r["order_date"] for r in all_records))


# ============================================================
# 四、核验判定（Python 侧，与交付物公式逐格同口径）
# ============================================================
FACT_DATE_FIELDS = ["pay_date", "ship_date", "sign_date", "complete_date", "cancel_date"]


def _nonempty(rec, f):
    v = rec.get(f)
    return v is not None and v != ""


def amt_verdict(rec):
    """金额判定：未支付→实付=0；已支付→|实付-应付|<=0.005。返回(判定,勾稽差)。"""
    if rec["pay_status"] == "未支付":
        diff = rec["paid"]
    else:
        diff = q2(rec["paid"] - rec["payable"])
    ok = abs(diff) <= AMT_TOL
    return ("一致" if ok else "金额不勾稽"), diff


def evid_verdict(rec):
    """状态证据判定：一致/证据缺失/字段冲突/非法流转（与Y列公式同口径）。"""
    s = rec["status"]
    K, J = rec["pay_status"], rec["paid"]
    if s == "待付款":
        ok = (K == "未支付" and J == 0
              and all(not _nonempty(rec, f) for f in FACT_DATE_FIELDS)
              and not _nonempty(rec, "tracking") and not _nonempty(rec, "carrier")
              and not _nonempty(rec, "sign_method") and not _nonempty(rec, "cancel_reason")
              and rec["aftersale"] == AFTERSALE_NONE)
        return "一致" if ok else "字段冲突"
    if s == "待发货":
        if not (K == "已支付" and J > 0 and _nonempty(rec, "pay_date")):
            return "证据缺失"
        if any(_nonempty(rec, f) for f in FACT_DATE_FIELDS[1:]):
            return "字段冲突"
        if _nonempty(rec, "tracking") or _nonempty(rec, "carrier") or _nonempty(rec, "sign_method"):
            return "字段冲突"
        return "一致"
    if s == "已发货":
        req = (K == "已支付" and J > 0 and _nonempty(rec, "pay_date")
               and _nonempty(rec, "ship_date") and _nonempty(rec, "tracking") and _nonempty(rec, "carrier"))
        if not req:
            return "证据缺失"
        if any(_nonempty(rec, f) for f in ["sign_date", "sign_method", "complete_date", "cancel_date", "cancel_reason"]):
            return "字段冲突"
        return "一致"
    if s == "已签收":
        req = (K == "已支付" and J > 0 and _nonempty(rec, "pay_date") and _nonempty(rec, "ship_date")
               and _nonempty(rec, "tracking") and _nonempty(rec, "carrier")
               and _nonempty(rec, "sign_date") and _nonempty(rec, "sign_method"))
        if not req:
            return "证据缺失"
        if any(_nonempty(rec, f) for f in ["complete_date", "cancel_date", "cancel_reason"]):
            return "字段冲突"
        return "一致"
    if s == "已完成":
        req = (K == "已支付" and J > 0 and _nonempty(rec, "pay_date") and _nonempty(rec, "ship_date")
               and _nonempty(rec, "tracking") and _nonempty(rec, "carrier")
               and _nonempty(rec, "sign_date") and _nonempty(rec, "sign_method")
               and _nonempty(rec, "complete_date"))
        if not req:
            return "证据缺失"
        if any(_nonempty(rec, f) for f in ["cancel_date", "cancel_reason"]):
            return "字段冲突"
        return "一致"
    if s == "已取消":
        if not (_nonempty(rec, "cancel_date") and _nonempty(rec, "cancel_reason")):
            return "证据缺失"
        if _nonempty(rec, "sign_date") or _nonempty(rec, "complete_date"):
            return "字段冲突"
        if (rec["ship_date"] is not None and rec["aftersale"] == AFTERSALE_NONE) or \
           (rec["paid"] > 0 and rec["aftersale"] == AFTERSALE_NONE):
            return "非法流转"
        return "一致"
    return "未知状态"


def time_verdict(rec):
    """时间逻辑：支付>=下单、发货>=支付、签收>=发货、完成>签收（严格）。"""
    seq = [("pay_date", "order_date"), ("ship_date", "pay_date"), ("sign_date", "ship_date")]
    for later, earlier in seq:
        lv, ev = rec.get(later), rec.get(earlier)
        if lv is not None and ev is not None and lv < ev:
            return "时间倒置"
    if rec.get("complete_date") and rec.get("sign_date") and rec["complete_date"] <= rec["sign_date"]:
        return "时间倒置"
    return "一致"


def timeout_flag(rec):
    return rec["status"] == "待付款" and (CUTOFF - rec["order_date"]).days >= TIMEOUT_DAYS


def classify(rec):
    """综合判定：金额→证据→时间→超时 首匹配（与AC列公式同口径）。"""
    amt_j, diff = amt_verdict(rec)
    ev = evid_verdict(rec)
    tv = time_verdict(rec)
    to = timeout_flag(rec)
    rec["amt_judge"], rec["amt_diff"] = amt_j, diff
    rec["evid_judge"], rec["time_judge"] = ev, tv
    rec["timeout_judge"] = "超时未关" if to else "一致"
    if amt_j == "一致" and ev == "一致" and tv == "一致" and not to:
        rec["conclusion"], rec["anomaly_type"] = "一致", "—"
    else:
        rec["conclusion"] = "异常"
        rec["anomaly_type"] = (amt_j if amt_j != "一致" else
                               ev if ev != "一致" else
                               tv if tv != "一致" else "超时未关")
    return rec


def build_reason(rec):
    t = rec["anomaly_type"]
    if t == "—":
        return "—"
    if t == "超时未关":
        days = (CUTOFF - rec["order_date"]).days
        return f"待付款订单距核验基准日{days}天>=2天(48h)未支付且未自动关闭"
    if t == "证据缺失":
        miss = []
        if rec["status"] == "已发货" and not rec.get("tracking"):
            miss.append("物流单号")
        if rec["status"] in ("已签收", "已完成") and not rec.get("sign_date"):
            miss.append("签收日期")
        if rec["status"] == "已完成" and not rec.get("complete_date"):
            miss.append("完成日期")
        return "状态=%s但缺失：%s" % (rec["status"], "、".join(miss) if miss else "必备证据")
    if t == "字段冲突":
        if rec["status"] == "待发货" and rec.get("tracking"):
            return "待发货状态已登记物流单号/承运商，状态与实物证据冲突"
        if rec["status"] == "已取消":
            return "已取消订单存在签收/完成日期记录，状态与履约证据冲突"
        return "状态字段与履约证据冲突"
    if t == "非法流转":
        return "订单存在发货/支付证据后被置为已取消且售后状态=无售后，疑似未走退货退款"
    if t == "金额不勾稽":
        return f"实付{rec['paid']:.2f}与应付{rec['payable']:.2f}勾稽差{rec['amt_diff']:.2f}元超0.005容差"
    if t == "时间倒置":
        if rec.get("sign_date") and rec.get("ship_date") and rec["sign_date"] < rec["ship_date"]:
            return f"签收日期{rec['sign_date']}早于发货日期{rec['ship_date']}"
        if rec.get("complete_date") and rec.get("sign_date") and rec["complete_date"] <= rec["sign_date"]:
            return f"完成日期{rec['complete_date']}未晚于签收日期{rec['sign_date']}"
        return "履约节点时间逻辑倒置"
    return "—"


# ---- 对全部订单执行判定并断言：干净单=一致，注入单=目标类型 ----
anomaly_cnt = Counter()
for r in all_records:
    classify(r)
    r["anomaly_reason"] = build_reason(r)
    anomaly_cnt[r["anomaly_type"]] += 1
    spec = ANOM_SPECS.get((r["ch_code"], r["status"], r["occ"]))
    if spec:
        assert r["anomaly_type"] == spec[0], (r["order_no"], r["anomaly_type"], spec)
    elif timeout_flag(r):
        assert r["anomaly_type"] == "超时未关", (r["order_no"], r["anomaly_type"])
    else:
        assert r["anomaly_type"] == "—", (r["order_no"], r["anomaly_type"])

N_ANOM = sum(1 for r in all_records if r["conclusion"] == "异常")
assert N_ANOM == 16, N_ANOM
assert anomaly_cnt["—"] == N_RECORDS - N_ANOM
for t in ANOMALY_TYPES:
    assert anomaly_cnt[t] > 0, t
print("anomaly:", dict(anomaly_cnt), "| consistent:", N_RECORDS - N_ANOM)

# ---- 多维聚合 ----
def agg(recs):
    return dict(
        count=len(recs),
        goods=q2(sum(r["goods"] for r in recs)),
        discount=q2(sum(r["discount"] for r in recs)),
        freight=q2(sum(r["freight"] for r in recs)),
        other=q2(sum(r["other"] for r in recs)),
        payable=q2(sum(r["payable"] for r in recs)),
        paid=q2(sum(r["paid"] for r in recs)),
        anomaly=sum(1 for r in recs if r["conclusion"] == "异常"),
    )


ch_agg = {c: agg([r for r in all_records if r["ch_code"] == c]) for c in CH_CODES}
st_agg = {s: agg([r for r in all_records if r["status"] == s]) for s in STATUS_NAMES}
sc_agg = {(c, s): agg([r for r in all_records if r["ch_code"] == c and r["status"] == s])
          for c in CH_CODES for s in STATUS_NAMES}

TOTAL = agg(all_records)
# 金额勾稽（已支付口径）：实付-应付，逐渠道/全局
for c in CH_CODES:
    paid_recs = [r for r in all_records if r["ch_code"] == c and r["pay_status"] == "已支付"]
    ch_agg[c]["amt_gap"] = q2(sum(r["amt_diff"] for r in paid_recs)) if paid_recs else Decimal("0")
ALL_PAID = [r for r in all_records if r["pay_status"] == "已支付"]
TOTAL_AMT_GAP = q2(sum(r["amt_diff"] for r in ALL_PAID))
TOTAL_PAYABLE_PAID = q2(sum(r["payable"] for r in ALL_PAID))
TOTAL_PAID_SUM = q2(sum(r["paid"] for r in ALL_PAID))
assert q2(TOTAL_PAID_SUM - TOTAL_PAYABLE_PAID) == TOTAL_AMT_GAP
assert TOTAL_AMT_GAP == Decimal("0.99"), TOTAL_AMT_GAP   # +0.01-0.02+1.00

# 渠道运营口径（附件04双源核对输入）：与明细同源，核对差应=0
ch_ops = {c: dict(
    orders=sum(1 for r in all_records if r["ch_code"] == c),
    goods=q2(sum(r["goods"] for r in all_records if r["ch_code"] == c)),
    paid=q2(sum(r["paid"] for r in all_records if r["ch_code"] == c)),
) for c in CH_CODES}

print("total:", TOTAL)
print("per-status:", {s: (st_agg[s]["count"], st_agg[s]["paid"], st_agg[s]["anomaly"]) for s in STATUS_NAMES})
print("per-channel:", {c: (ch_agg[c]["count"], ch_agg[c]["paid"], ch_agg[c]["anomaly"], ch_agg[c]["amt_gap"]) for c in CH_CODES})


# ============================================================
# 五、附件01 订单状态核验任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验批次概况"
batch_rows = [
    ["核验批次号", BATCH_ID, "核验基准日", CUTOFF],
    ["核验窗口", f"{WIN_START.isoformat()}~{WIN_END.isoformat()}", "窗口天数", WIN_DAYS],
    ["订单总数", N_RECORDS, "销售渠道数", len(CHANNELS)],
    ["订单状态数", len(STATUS_NAMES), "承运商数", len(CARRIERS)],
    ["责任组", "订单运营组+客服售后组", "核验方式", "状态机+证据一致性+金额勾稽+时序+超时五维核验"],
    ["超时阈值", f"待付款距基准日>={TIMEOUT_DAYS}天(48h)未关判超时未关", "金额容差", f"|勾稽差|<={AMT_TOL}元判一致"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], batch_rows,
            fmts={4: DATE_FMT, 8: DATE_FMT}, widths=[18, 52, 18, 52],
            title=f"{ENTITY} · 附件01 订单状态核验批次总账（{BATCH_ID}）",
            notes=["口径：本附件只提供核验批次边界与任务安排；状态机规则见附件02，订单明细见附件03，渠道运营与物流服务见附件04，判定阈值与处置规范见附件05。"])
ws2 = wb.create_sheet("核验节点")
node_sched = [
    ["订单窗口关闭", WIN_END, "订单系统", "下单数据冻结，进入核验批次"],
    ["物流回传冻结", date(2026, 3, 6), "物流中台", "签收/完成节点回传截止"],
    ["核验基准日", CUTOFF, "订单运营组", "以该日24:00为状态与证据数据截点"],
    ["异常复核", date(2026, 3, 9), "订单数据专员", "补录与状态修正单分派复核"],
    ["状态修正截止", date(2026, 3, 12), "订单运营组", "异常订单状态修正与凭证补齐"],
]
write_table(ws2, 1, ["节点", "日期", "责任角色", "说明"], node_sched,
            fmts={2: DATE_FMT}, widths=[16, 12, 16, 60],
            title=f"{ENTITY} · 附件01 核验批次节点")
ws3 = wb.create_sheet("渠道批次量")
ch_rows = []
for c in CHANNELS:
    code = c[0]
    ch_rows.append([code, c[1], c[2], c[3], c[4],
                    sum(1 for r in all_records if r["ch_code"] == code and r["conclusion"] == "异常"),
                    "纳入本批核验"])
write_table(ws3, 1, ["渠道编码", "渠道名称", "渠道类型", "运营模式", "批次订单数", "异常订单数", "核验状态"],
            ch_rows, fmts={5: INT_FMT, 6: INT_FMT}, widths=[10, 20, 12, 14, 12, 12, 12],
            title=f"{ENTITY} · 附件01 本批渠道结构（输入事实）",
            notes=["口径：批次订单数为渠道运营系统登记的订单总量（输入事实），异常订单数为核验参考列示，不替代核验结论；状态×渠道交叉分布见交付物渠道状态矩阵。"],
            bold_last=True)
wb.save(os.path.join(ATT, "附件01_订单状态核验任务总账.xlsx"))
print("att01 done")


# ============================================================
# 六、附件02 订单状态机与核验规则规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单状态定义"
st_rows = [[name, STATUS_DEFS[name], {
    "待付款": "进入：下单成功未支付；退出：支付成功→待发货，超时/主动→已取消",
    "待发货": "进入：支付成功；退出：仓库出库→已发货，未发货取消→已取消",
    "已发货": "进入：出库并回传物流单号；退出：妥投签收→已签收",
    "已签收": "进入：承运商妥投签收回传；退出：确认收货/自动完成→已完成，退货走售后（状态不变）",
    "已完成": "进入：签收后确认收货或超时自动完成；退出：售后期内退换（状态不变）",
    "已取消": "进入：未支付超时/顾客取消/未发货取消；退出：终态",
}[name]] for name, _ in STATUSES]
write_table(ws, 1, ["订单状态", "状态定义", "进入与退出条件"], st_rows,
            widths=[10, 40, 90],
            title=f"{ENTITY} · 附件02 订单生命周期六态定义",
            notes=["口径：售后状态字段（无售后/退货退款中/已退款/换货中）仅对已取消订单构成约束；已签收/已完成订单发生退换走售后流程，订单状态本身不变。"])
ws2 = wb.create_sheet("合法流转路径")
tr_rows = [
    ["待付款", "待发货", "支付成功回调", "实付金额>0且支付日期>=下单日期"],
    ["待付款", "已取消", "超时未支付自动关单/顾客主动取消", "须有取消日期与取消原因"],
    ["待发货", "已发货", "仓库出库并回传物流单号", "须有发货日期+物流单号+物流公司"],
    ["待发货", "已取消", "未发货取消", "已支付须有退款记录（售后=已退款）"],
    ["已发货", "已签收", "承运商妥投签收回传", "须有签收日期+签收方式"],
    ["已签收", "已完成", "确认收货或签收后自动完成", "完成日期须严格晚于签收日期"],
    ["已签收", "售后", "退货/换货申请", "订单状态不变，售后状态字段记录"],
    ["已完成", "售后", "售后期内退换申请", "订单状态不变，售后状态字段记录"],
]
write_table(ws2, 1, ["当前状态", "目标状态/去向", "触发条件", "证据要求"], tr_rows,
            widths=[10, 14, 40, 60],
            title=f"{ENTITY} · 附件02 订单状态合法流转路径",
            notes=["口径：已发货/已签收/已完成订单不得直接置为已取消；发货后取消必须走退货退款并留售后记录，否则判非法流转。"])
ws3 = wb.create_sheet("证据一致性矩阵")
ev_rows = [
    ["待付款", "下单日期、实付=0、支付状态=未支付", "支付/发货/物流/签收/完成/取消任何日期、物流单号、签收方式、售后标记（须=无售后）"],
    ["待发货", "支付状态=已支付、实付>0、支付日期", "发货/物流/签收/完成/取消任何日期、物流单号、物流公司、签收方式、取消原因"],
    ["已发货", "支付状态=已支付、实付>0、支付日期、发货日期、物流单号、物流公司", "签收/完成/取消日期、签收方式、取消原因"],
    ["已签收", "已发货全部必备+签收日期、签收方式", "完成/取消日期、取消原因"],
    ["已完成", "已签收全部必备+完成日期", "取消日期、取消原因"],
    ["已取消", "取消日期、取消原因；已支付须有支付日期；已发货须有物流单号+物流公司；已发货或已支付取消须有售后退款记录", "签收日期、签收方式、完成日期"],
]
write_table(ws3, 1, ["订单状态", "必备证据", "禁止证据"], ev_rows,
            widths=[10, 80, 80],
            title=f"{ENTITY} · 附件02 状态与实物证据一致性矩阵",
            notes=["口径：必备证据缺失判证据缺失；禁止证据存在判字段冲突；已取消订单存在发货/支付证据但售后=无售后判非法流转。"])
ws4 = wb.create_sheet("金额时间与超时口径")
mt_rows = [
    ["应付金额", "商品金额-优惠金额+运费金额+其他费用，ROUND_HALF_UP保留2位（元）"],
    ["金额勾稽", "支付状态=未支付：实付金额必须=0；支付状态=已支付：|实付-应付|<=0.005元判一致，否则判金额不勾稽"],
    ["时间逻辑", "下单日期<=支付日期<=发货日期<=签收日期，完成日期须严格晚于签收日期；任一相邻倒置判时间倒置"],
    ["超时未关", f"待付款订单距核验基准日{CUTOFF.isoformat()}>=2天(48h)仍未关闭判超时未关；恰=2天判超时，=1天判正常（闭区间）"],
    ["恰压线口径", "阈值边界按闭区间包含判定：=2天判超时、=0.005元判一致、完成=签收判时间倒置（须严格大于）"],
    ["核验基准日", CUTOFF],
]
write_table(ws4, 1, ["判定主题", "口径说明"], mt_rows, fmts={2: DATE_FMT}, widths=[16, 120],
            title=f"{ENTITY} · 附件02 金额/时间/超时判定口径")
wb.save(os.path.join(ATT, "附件02_订单状态机与核验规则规范.xlsx"))
print("att02 done")


# ============================================================
# 七、附件03 订单明细台账（120行输入事实，无核验结论列）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单明细台账"
det_rows = []
for r in all_records:
    det_rows.append([
        r["order_no"], r["ch_code"], r["ch_name"], r["order_date"], r["status"],
        r["goods"], r["discount"], r["freight"], r["other"], r["paid"],
        r["pay_status"], r["pay_date"], r["ship_date"],
        r["tracking"] or "(空)", r["carrier"] or "(空)",
        r["sign_date"], r["sign_method"] or "(空)", r["complete_date"],
        r["cancel_date"], r["cancel_reason"] or "(空)", r["aftersale"],
        r["evidence_pos"],
    ])
write_table(ws, 1,
            ["订单号", "渠道编码", "渠道名称", "下单日期", "系统订单状态", "商品金额元", "优惠金额元",
             "运费金额元", "其他费用元", "实付金额元", "支付状态", "支付日期", "发货日期",
             "物流单号", "物流公司", "签收日期", "签收方式", "完成日期", "取消日期",
             "取消原因", "售后状态", "证据位置"],
            det_rows,
            fmts={4: DATE_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
                  12: DATE_FMT, 13: DATE_FMT, 16: DATE_FMT, 18: DATE_FMT, 19: DATE_FMT},
            widths=[15, 9, 14, 11, 10, 11, 10, 10, 10, 11, 9, 11, 11, 14, 11, 11, 11, 11, 11, 12, 10, 12],
            title=f"{ENTITY} · 附件03 订单明细台账（{N_RECORDS}笔，核验批次{BATCH_ID}）",
            notes=["口径：物流单号/物流公司/签收方式/取消原因为空以'(空)'登记；日期为空表示截至基准日未发生；实付金额=支付成功实收，未支付订单=0；本表为系统登记原始事实，不含核验结论。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["订单号", "公司订单编号，格式BB+下单日期+流水号，全局唯一"],
    ["系统订单状态", "订单系统登记的生命周期状态（六态之一），为核验对象"],
    ["商品金额", "订单商品售价合计（元，2位小数）"],
    ["优惠金额", "平台券/店铺券/满减优惠合计（元）"],
    ["运费金额", "物流运费（元）；0=包邮"],
    ["其他费用", "运费险/礼盒包装/上门服务等附加费（元）"],
    ["实付金额", "支付成功实收金额（元）；未支付订单=0"],
    ["支付状态", "未支付/已支付"],
    ["签收方式", "本人签收/家人代收/快递柜签收/驿站代收"],
    ["售后状态", "无售后/退货退款中/已退款/换货中；仅对已取消订单构成约束"],
    ["取消原因", "超时未支付/顾客主动取消/商品缺货/价格调整/商品质量问题/顾客拒收/发错商品/商品下架/系统误操作"],
    ["证据位置", "附件03内明细行定位号，可回查原始登记行"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 字段口径")
wb.save(os.path.join(ATT, "附件03_订单明细台账.xlsx"))
print("att03 done")


# ============================================================
# 八、附件04 渠道运营与物流服务台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道运营汇总"
ops_rows = []
for c in CHANNELS:
    code = c[0]
    o = ch_ops[code]
    ops_rows.append([code, c[1], c[2], o["orders"], o["goods"], o["paid"],
                     f"订单运营系统截至{CUTOFF.isoformat()}登记口径", "与附件03明细台账核对用"])
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型", "订单数", "商品金额合计元", "实付金额合计元", "口径说明", "用途"],
            ops_rows, fmts={4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT}, widths=[10, 16, 10, 10, 14, 14, 46, 16],
            title=f"{ENTITY} · 附件04 渠道运营汇总（订单运营系统登记口径）",
            notes=["口径：订单数为全状态订单总量，实付金额合计含未支付订单实付=0；本表为渠道运营系统独立登记值，供与附件03明细台账双源核对。"])
ws2 = wb.create_sheet("物流公司名录")
car_rows = [[code, name, prefix, "母婴标品/大件均可承运", "签收回传T+1"] for code, name, prefix in CARRIERS]
write_table(ws2, 1, ["承运商编码", "物流公司", "运单号前缀", "服务范围", "签收回传时效"], car_rows,
            widths=[12, 12, 12, 26, 18], title=f"{ENTITY} · 附件04 合作物流公司名录")
ws3 = wb.create_sheet("枚举字典")
enum_rows = [
    ["支付状态", "未支付", "订单未完成支付"],
    ["支付状态", "已支付", "支付成功回调已记录"],
    ["签收方式", "本人签收", "收件人本人签收"],
    ["签收方式", "家人代收", "家庭成员代收"],
    ["签收方式", "快递柜签收", "智能快递柜投递签收"],
    ["签收方式", "驿站代收", "社区驿站代收"],
    ["售后状态", "无售后", "无退换记录"],
    ["售后状态", "退货退款中", "退货退款流程进行中"],
    ["售后状态", "已退款", "退款已完成"],
    ["售后状态", "换货中", "换货流程进行中"],
] + [["订单状态", s, STATUS_DEFS[s]] for s in STATUS_NAMES]
write_table(ws3, 1, ["字段", "枚举值", "说明"], enum_rows, widths=[10, 12, 80],
            title=f"{ENTITY} · 附件04 订单相关枚举字典")
wb.save(os.path.join(ATT, "附件04_渠道运营与物流服务台账.xlsx"))
print("att04 done")


# ============================================================
# 九、附件05 核验判定阈值与处置规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常类型与分级"
anom_rule_rows = [
    ["证据缺失", "状态要求的必备证据字段为空（如已发货缺物流单号、已签收缺签收日期、已完成缺完成日期）", "P1", "L1数据补录", "订单运营专员", 24,
     "回查履约/物流系统补齐缺失证据字段并重跑核验"],
    ["字段冲突", "状态禁止出现的证据字段存在（如待发货有物流单号、已取消有签收/完成日期）", "P1", "L2数据核实", "订单数据专员", 48,
     "核对系统状态与履约记录归属，修正错误登记"],
    ["非法流转", "已发货/已支付订单被置为已取消但无售后退款记录", "P0", "L2流程核查", "售后流程专员", 48,
     "核查取消路径是否走退货退款，补登记售后凭证"],
    ["金额不勾稽", "已支付订单实付金额与应付勾稽差超0.005元容差；未支付订单实付非0", "P1", "L2财务核对", "财务结算专员", 48,
     "核对优惠/运费/实付分录，修正金额或补差价单"],
    ["时间倒置", "支付/发货/签收/完成相邻节点时间倒置，或完成日期未严格晚于签收日期", "P2", "L1时序核查", "订单运营专员", 24,
     "核对各节点时间戳来源，修正倒置记录"],
    ["超时未关", "待付款订单距核验基准日>=2天(48h)仍未关闭", "P2", "L1自动关单核查", "订单系统专员", 24,
     "确认超时未支付订单是否触发自动关单，补关单"],
]
write_table(ws, 1, ["异常类型", "判定条件摘要", "严重级别", "升级层级", "责任方", "时限h", "处理动作"],
            anom_rule_rows, widths=[10, 60, 8, 12, 14, 8, 56],
            title=f"{ENTITY} · 附件05 异常类型分级与处置矩阵",
            notes=["优先级：同一订单命中多规则时按 金额不勾稽→证据缺失/字段冲突/非法流转→时间倒置→超时未关 首匹配取异常类型；严重级别P0>P1>P2。"])
ws2 = wb.create_sheet("归集闭合口径")
cls_rows = [
    ["订单数", "明细层=COUNTA订单号；渠道层=分渠道COUNTIFS合计；状态层=分状态COUNTIF合计；渠道×状态层=矩阵合计"],
    ["金额类（商品/优惠/运费/其他/实付）", "明细层=SUM全列；渠道层=分渠道SUMIFS合计；状态层=分状态SUMIFS合计；同指标各层合计须一致"],
    ["渠道运营核对", "附件04渠道订单数/商品金额/实付合计 与 明细层同口径聚合须逐渠道一致，差异须归零"],
    ["金额勾稽", "分渠道已支付口径：实付合计-应付推算合计=金额勾稽差，差异即未修正的金额异常合计"],
    ["闭合判定", "各校验项最大绝对差=0（金额类容差0.005元）判闭合，否则判不闭合并列差异明细"],
]
write_table(ws2, 1, ["校验项", "口径说明"], cls_rows, widths=[24, 130],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("判定口径汇总")
rule_rows = [
    ["数据截点", f"核验基准日{CUTOFF.isoformat()}24:00；其后发生的状态变更不计入本批"],
    ["日期粒度", "全部为自然日粒度，时差按整天计；48h=2个自然日"],
    ["金额精度", "分位计算ROUND_HALF_UP；勾稽容差|差|<=0.005元判一致"],
    ["恰压线", "超时=基准日-下单>=2天判超时；完成=签收判时间倒置（须严格晚于）；签收=发货同日判一致"],
    ["空值约定", "日期/单号为空=截至基准日未发生；'(空)'为附件03占位记号"],
    ["状态机", "待付款→待发货→已发货→已签收→已完成；已发货后取消须走售后退款"],
]
write_table(ws3, 1, ["主题", "口径"], rule_rows, widths=[14, 120],
            title=f"{ENTITY} · 附件05 判定口径汇总（恰压线与边界约定）")
wb.save(os.path.join(ATT, "附件05_核验判定阈值与处置规范.xlsx"))
print("att05 done")


# ============================================================
# 十、交付物：7表核验工作底稿
# ============================================================
DELIV = f"{ENTITY}_订单状态核验工作底稿.xlsx"
wb = openpyxl.Workbook()

# ---- 表1 核验结论总览 ----
ws = wb.active
ws.title = "核验结论总览"
put(ws, 2, 1, "核验批次号", bold=True); put(ws, 2, 2, BATCH_ID)
put(ws, 2, 3, "核验基准日", bold=True); put(ws, 3, 3, CUTOFF, fmt=DATE_FMT)
put(ws, 2, 4, "订单窗口", bold=True); put(ws, 2, 5, f"{WIN_START.isoformat()}~{WIN_END.isoformat()}")
put(ws, 3, 4, "窗口天数", bold=True); put(ws, 3, 5, WIN_DAYS)
put(ws, 4, 1, f"说明：{LEGAL_ENTITY} 电商全渠道订单状态核验；状态机+证据一致性+金额勾稽+时序+超时五维核验；明细见'订单状态核验明细'。", )
ws.merge_cells("A4:L4"); ws["A4"].font = NOTE_FONT
SUM = "核验结论总览"
DET = "'订单状态核验明细'"
MAT = "'渠道状态矩阵'"
LIF = "'状态生命周期分析'"

# 明细列号：A..AF(32)
# 1订单号 2渠道编码 3渠道名称 4下单日期 5系统状态 6商品 7优惠 8运费 9其他 10实付
# 11支付状态 12支付日期 13发货日期 14物流单号 15物流公司 16签收日期 17签收方式
# 18完成日期 19取消日期 20取消原因 21售后状态 22应付 23勾稽差 24金额判定
# 25证据判定 26时间判定 27超时判定 28核验结论 29异常类型 30异常说明 31证据位置 32货龄
A_rng = f"{DET}!$A$4:$A$123"
B_rng = f"{DET}!$B$4:$B$123"
E_rng = f"{DET}!$E$4:$E$123"
F_rng = f"{DET}!$F$4:$F$123"
G_rng = f"{DET}!$G$4:$G$123"
H_rng = f"{DET}!$H$4:$H$123"
I_rng = f"{DET}!$I$4:$I$123"
J_rng = f"{DET}!$J$4:$J$123"
K_rng = f"{DET}!$K$4:$K$123"
AB_rng = f"{DET}!$AB$4:$AB$123"
AC_rng = f"{DET}!$AC$4:$AC$123"
AF_rng = f"{DET}!$AF$4:$AF$123"


def cnt(col_rng, crit):
    return (f'=COUNTIF({col_rng},"{crit}")', None)  # 占位，缓存稍后统一注入


# 总览指标行（label, 公式, 缓存）；表头row6，数据自row7起
summary_rows = []
def S(label, formula, cache, fmt=None):
    summary_rows.append([label, (formula, cache), fmt])

tot_paid_sum = TOTAL["paid"]; tot_goods = TOTAL["goods"]
R0 = 7  # 首个数据行
r_ch, r_st, r_stok = R0+1, R0+2, R0+3
r_stat = list(range(R0+3, R0+9))           # 6状态 rows10-15
r_stok2 = R0+9                             # 状态合计校验 row16
r_ok, r_an, r_rate = R0+10, R0+11, R0+12   # 17,18,19
r_types = list(range(R0+13, R0+19))        # 6类异常 rows20-25
r_type_sum, r_type_chk = R0+19, R0+20      # 26,27
r_g, r_d, r_f, r_o, r_j = R0+21, R0+22, R0+23, R0+24, R0+25  # 28-32
r_v, r_jp, r_jn, r_gap = R0+26, R0+27, R0+28, R0+29          # 33-36
r_bc, r_fin = R0+30, R0+31                 # 37,38

S("订单总数", f"=COUNTA({A_rng})", N_RECORDS, INT_FMT)                                   # 7
S("销售渠道数", f"=COUNTA({MAT}!$A$4:$A$9)", len(CHANNELS), INT_FMT)                      # 8
S("订单状态数", f"=COUNTA({MAT}!$B$3:$G$3)", len(STATUS_NAMES), INT_FMT)                  # 9
for i, s in enumerate(STATUS_NAMES):
    S(f"{s}订单数", f'=COUNTIF({E_rng},"{s}")', st_agg[s]["count"], INT_FMT)              # 10-15
S("状态分布合计校验", f"=SUM(B{r_stat[0]}:B{r_stat[-1]})-B{R0}", 0, INT_FMT)               # 16
S("一致订单数", f'=COUNTIF({AB_rng},"一致")', N_RECORDS - N_ANOM, INT_FMT)                # 17
S("异常订单数", f'=COUNTIF({AB_rng},"异常")', N_ANOM, INT_FMT)                            # 18
S("异常率", f"=B{r_an}/B{R0}", pct6_ratio(N_ANOM, N_RECORDS), PCT6_FMT)                   # 19
for t in ANOMALY_TYPES:
    S(f"{t}订单数", f'=COUNTIF({AC_rng},"{t}")', anomaly_cnt[t], INT_FMT)                 # 20-25
S("异常类型合计", f"=SUM(B{r_types[0]}:B{r_types[-1]})", N_ANOM, INT_FMT)                # 26
S("异常类型合计校验", f"=B{r_type_sum}-B{r_an}", 0, INT_FMT)                             # 27
S("商品金额合计元", f"=SUM({F_rng})", fnum(tot_goods), NUM2_FMT)                         # 28
S("优惠金额合计元", f"=SUM({G_rng})", fnum(q2(sum(r["discount"] for r in all_records))), NUM2_FMT)  # 29
S("运费金额合计元", f"=SUM({H_rng})", fnum(q2(sum(r["freight"] for r in all_records))), NUM2_FMT)   # 30
S("其他费用合计元", f"=SUM({I_rng})", fnum(q2(sum(r["other"] for r in all_records))), NUM2_FMT)     # 31
S("实付金额合计元", f"=SUM({J_rng})", fnum(TOTAL["paid"]), NUM2_FMT)                     # 32
S("应付金额合计元(全口径)", f"=SUM({DET}!$V$4:$V$123)", fnum(TOTAL["payable"]), NUM2_FMT) # 33
S("已支付订单实付合计元", f'=SUMIFS({J_rng},{K_rng},"已支付")', fnum(TOTAL_PAID_SUM), NUM2_FMT)   # 34
S("已支付订单应付合计元", f'=SUMIFS({DET}!$V$4:$V$123,{K_rng},"已支付")', fnum(TOTAL_PAYABLE_PAID), NUM2_FMT)  # 35
S("金额勾稽差合计元(已支付)", f"=B{r_jp}-B{r_jn}", fnum(TOTAL_AMT_GAP), NUM2_FMT)        # 36
S("恰压线判例数", "=4", 4, INT_FMT)                                                     # 37
S("核验结论", f'=IF(AND(B{r_type_sum}=B{r_an},B{r_gap}=0),"批次核验完成：16笔异常已分级，归集闭合","待复核")',
  "批次核验完成：16笔异常已分级，归集闭合", None)                                       # 38

hdr, frow, lrow = write_table(ws, 6, ["核验指标", "数值", "口径/备注"],
                              [[s[0], s[1], ""] for s in summary_rows],
                              widths=[30, 20, 70],
                              title=f"{ENTITY} · 核验结论总览（批次{BATCH_ID}，基准日{CUTOFF.isoformat()}）")
# 按行补格式
for i, s in enumerate(summary_rows):
    rr = frow + i
    if s[2]:
        ws.cell(row=rr, column=2).number_format = s[2]
print("sheet1 done, data rows", frow, "-", lrow)


# ---- 表2 订单状态核验明细（32列：21事实+11核验列）----
ws = wb.create_sheet("订单状态核验明细")
det_hdr = ["订单号","渠道编码","渠道名称","下单日期","系统订单状态","商品金额","优惠金额","运费金额",
           "其他费用","实付金额","支付状态","支付日期","发货日期","物流单号","物流公司","签收日期",
           "签收方式","完成日期","取消日期","取消原因","售后状态","应付金额","金额勾稽差","金额判定",
           "状态证据判定","时间逻辑判定","超时未关判定","核验结论","异常类型","异常说明","证据位置","订单货龄天数"]

def evid_f(r):
    E,K,J,L,M,N,O,P,Q,R,S,T,U = (f"{c}{r}" for c in "EKJLMNOPQRSTU")
    return (f'=IF({E}="待付款",IF(AND({K}="未支付",{J}=0,{L}="",{M}="",{N}="",{O}="",{P}="",{Q}="",{R}="",{S}="",{T}="",{U}="无售后"),"一致","字段冲突"),'
      f'IF({E}="待发货",IF(OR({K}<>"已支付",{J}<=0,{L}=""),"证据缺失",IF(OR({M}<>"",{N}<>"",{O}<>"",{P}<>"",{Q}<>"",{R}<>"",{S}<>"",{T}<>""),"字段冲突","一致")),'
      f'IF({E}="已发货",IF(OR({K}<>"已支付",{J}<=0,{L}="",{M}="",{N}="",{O}=""),"证据缺失",IF(OR({P}<>"",{Q}<>"",{R}<>"",{S}<>"",{T}<>""),"字段冲突","一致")),'
      f'IF({E}="已签收",IF(OR({K}<>"已支付",{J}<=0,{L}="",{M}="",{N}="",{O}="",{P}="",{Q}=""),"证据缺失",IF(OR({R}<>"",{S}<>"",{T}<>""),"字段冲突","一致")),'
      f'IF({E}="已完成",IF(OR({K}<>"已支付",{J}<=0,{L}="",{M}="",{N}="",{O}="",{P}="",{Q}="",{R}=""),"证据缺失",IF(OR({S}<>"",{T}<>""),"字段冲突","一致")),'
      f'IF({E}="已取消",IF(OR({S}="",{T}=""),"证据缺失",IF(OR({P}<>"",{R}<>""),"字段冲突",IF(OR(AND({M}<>"",{U}="无售后"),AND({J}>0,{U}="无售后")),"非法流转","一致"))),"未知状态")))')

det_fmts = {4:DATE_FMT,6:NUM2_FMT,7:NUM2_FMT,8:NUM2_FMT,9:NUM2_FMT,10:NUM2_FMT,12:DATE_FMT,13:DATE_FMT,
            16:DATE_FMT,18:DATE_FMT,19:DATE_FMT,22:NUM2_FMT,23:NUM2_FMT,32:INT_FMT}
det_widths = [15,9,13,11,10,10,9,9,9,10,9,11,11,13,10,11,10,11,11,11,10,10,9,9,11,11,11,9,10,42,12,10]
hdr2, f2, l2 = write_table(ws, 1, det_hdr, [], widths=det_widths,
    title=f"{ENTITY} · 订单状态核验明细（{N_RECORDS}笔）")
# header_row=hdr2, data from hdr2+1; 但write_table空rows会把last=header，手动写数据
for i, r in enumerate(all_records):
    rr = f2 + i
    row = [r["order_no"], r["ch_code"], r["ch_name"], r["order_date"], r["status"],
           r["goods"], r["discount"], r["freight"], r["other"], r["paid"],
           r["pay_status"], r["pay_date"], r["ship_date"], r["tracking"], r["carrier"],
           r["sign_date"], r["sign_method"], r["complete_date"], r["cancel_date"],
           r["cancel_reason"], r["aftersale"]]
    for c, v in enumerate(row, 1):
        fmt = det_fmts.get(c)
        put(ws, rr, c, v, fmt=fmt)
    # V..AF 公式+缓存
    put(ws, rr, 22, (f"=ROUND(F{rr}-G{rr}+H{rr}+I{rr},2)", fnum(r["payable"])), fmt=NUM2_FMT)
    diff_cache = fnum(r["paid"]) if r["pay_status"]=="未支付" else fnum(r["amt_diff"])
    put(ws, rr, 23, (f'=IF(K{rr}="未支付",J{rr},ROUND(J{rr}-V{rr},2))', diff_cache), fmt=NUM2_FMT)
    put(ws, rr, 24, (f'=IF(ABS(W{rr})<=0.005,"一致","金额不勾稽")', "一致" if r["amt_judge"]=="一致" else "金额不勾稽"))
    put(ws, rr, 25, (evid_f(rr), r["evid_judge"]))
    put(ws, rr, 26, (f'=IF(OR(AND(L{rr}<>"",L{rr}<D{rr}),AND(M{rr}<>"",L{rr}<>"",M{rr}<L{rr}),AND(P{rr}<>"",M{rr}<>"",P{rr}<M{rr}),AND(R{rr}<>"",P{rr}<>"",R{rr}<=P{rr})),"时间倒置","一致")', r["time_judge"]))
    put(ws, rr, 27, (f'=IF(AND(E{rr}="待付款",{SUM}!$C$3-D{rr}>=2),"超时未关","一致")', r["timeout_judge"]))
    put(ws, rr, 28, (f'=IF(AND(X{rr}="一致",Y{rr}="一致",Z{rr}="一致",AA{rr}="一致"),"一致","异常")', r["conclusion"]))
    put(ws, rr, 29, (f'=IF(AB{rr}="一致","—",IF(X{rr}<>"一致",X{rr},IF(Y{rr}<>"一致",Y{rr},IF(Z{rr}<>"一致",Z{rr},AA{rr}))))', r["anomaly_type"]))
    put(ws, rr, 30, r["anomaly_reason"])
    put(ws, rr, 31, r["evidence_pos"])
    put(ws, rr, 32, (f"={SUM}!$C$3-D{rr}", (CUTOFF - r["order_date"]).days), fmt=INT_FMT)
print("sheet2 done")

# ---- 表3 渠道状态矩阵（6x6 COUNTIFS）----
ws = wb.create_sheet("渠道状态矩阵")
mh = ["渠道编码"] + STATUS_NAMES + ["订单合计"]
mrows = []
for c in CH_CODES:
    row = [c]
    for s in STATUS_NAMES:
        row.append((f'=COUNTIFS({B_rng},"{c}",{E_rng},"{s}")', sc_agg[(c,s)]["count"]))
    row.append((f"=SUM(B{len(mrows)+4}:G{len(mrows)+4})", sum(sc_agg[(c,s)]["count"] for s in STATUS_NAMES)))
    mrows.append(row)
mrows.append(["合计"] + [
    (f"=SUM({get_column_letter(2+j)}4:{get_column_letter(2+j)}9)", STATUS_TOTALS[s]) for j, s in enumerate(STATUS_NAMES)
] + [("=SUM(H4:H9)", N_RECORDS)])
write_table(ws, 1, mh, mrows, fmts={i:INT_FMT for i in range(2,9)}, widths=[10]+[10]*7,
    title=f"{ENTITY} · 渠道×状态订单分布矩阵（{N_RECORDS}笔）",
    notes=["口径：单元格=COUNTIFS(渠道编码,状态)双条件计数；行列合计=SUM；矩阵合计应=订单总数120。"])
print("sheet3 done")

# ---- 表4 状态生命周期分析 ----
ws = wb.create_sheet("状态生命周期分析")
lh = ["系统订单状态","订单数","商品金额合计","优惠金额合计","运费合计","其他费用合计",
      "实付合计","已支付订单数","平均实付(已支付)","平均货龄天数","异常订单数","金额不勾稽数","占比"]
lrows = []
for s in STATUS_NAMES:
    paid_n = sum(1 for r in all_records if r["status"]==s and r["pay_status"]=="已支付")
    avg_paid = (st_agg[s]["paid"]/paid_n) if paid_n else Decimal("0")
    avg_age = sum((CUTOFF-r["order_date"]).days for r in all_records if r["status"]==s)/st_agg[s]["count"]
    anom = sum(1 for r in all_records if r["status"]==s and r["conclusion"]=="异常")
    amt_bad = sum(1 for r in all_records if r["status"]==s and r["anomaly_type"]=="金额不勾稽")
    lrows.append([s,
        (f'=COUNTIF({E_rng},"{s}")', st_agg[s]["count"]),
        (f'=SUMIF({E_rng},"{s}",{F_rng})', fnum(st_agg[s]["goods"])),
        (f'=SUMIF({E_rng},"{s}",{G_rng})', fnum(st_agg[s]["discount"])),
        (f'=SUMIF({E_rng},"{s}",{H_rng})', fnum(st_agg[s]["freight"])),
        (f'=SUMIF({E_rng},"{s}",{I_rng})', fnum(st_agg[s]["other"])),
        (f'=SUMIF({E_rng},"{s}",{J_rng})', fnum(st_agg[s]["paid"])),
        (f'=COUNTIFS({E_rng},"{s}",{K_rng},"已支付")', paid_n),
        (f'=IF(H{len(lrows)+4}=0,"",ROUND(I{len(lrows)+4}/H{len(lrows)+4},2))', fnum(q2(avg_paid))),
        (f'=IF(B{len(lrows)+4}=0,"",ROUND(AVERAGEIFS({AF_rng},{E_rng},"{s}"),1))', round(avg_age,1)),
        (f'=COUNTIFS({E_rng},"{s}",{AB_rng},"异常")', anom),
        (f'=COUNTIFS({E_rng},"{s}",{AC_rng},"金额不勾稽")', amt_bad),
        (f'=B{len(lrows)+4}/COUNTA({A_rng})', pct6_ratio(st_agg[s]["count"], N_RECORDS)),
    ])
lrows.append(["合计",
    (f"=SUM(B4:B9)", N_RECORDS),
    (f"=SUM(C4:C9)", fnum(TOTAL["goods"])),(f"=SUM(D4:D9)", fnum(q2(sum(r['discount'] for r in all_records)))),
    (f"=SUM(E4:E9)", fnum(q2(sum(r['freight'] for r in all_records)))),(f"=SUM(F4:F9)", fnum(q2(sum(r['other'] for r in all_records)))),
    (f"=SUM(G4:G9)", fnum(TOTAL["paid"])),None,None,None,None,
    (f"=SUM(K4:K9)", N_ANOM),(f"=SUM(L4:L9)", anomaly_cnt["金额不勾稽"]),
    (f"=SUM(M4:M9)", 1.0)])
lfmts = {2:INT_FMT,3:NUM2_FMT,4:NUM2_FMT,5:NUM2_FMT,6:NUM2_FMT,7:NUM2_FMT,8:INT_FMT,9:NUM2_FMT,10:"0.0",11:INT_FMT,12:INT_FMT,13:PCT6_FMT}
write_table(ws, 1, lh, lrows, fmts=lfmts, widths=[12]+[11]*12,
    title=f"{ENTITY} · 状态生命周期分析（各状态订单规模/金额/异常分布）",
    notes=["口径：平均实付=SUMIFS实付/已支付订单数（AVERAGEIFS等价）；平均货龄=基准日-下单日期均值；占比=状态订单数/总数。"])
print("sheet4 done")

# ---- 表5 异常订单处置判定 ----
ws = wb.create_sheet("异常订单处置判定")
anom_recs = [r for r in all_records if r["conclusion"] == "异常"]
assert len(anom_recs) == N_ANOM
write_table(ws, 1, ["异常类型","升级层级","责任方","处理时限h","处理动作"],
            [list(e) for e in ESC_MATRIX], widths=[10,12,14,8,56],
            title=f"{ENTITY} · 异常订单处置判定（{N_ANOM}笔异常）",
            notes=["升级矩阵按附件05口径；明细VLOOKUP自'订单状态核验明细'取异常类型与说明。"])
# 矩阵写在rows3-8(header3,data4-9)；明细header row11, data 12+
hdr5, f5, l5 = write_table(ws, 11, ["订单号","渠道","系统状态","异常类型","异常说明","升级层级","责任方","处理时限h","预计完成时间","处理动作","核验状态"], [], widths=[15,9,9,10,44,12,14,9,16,50,9],
    title="异常订单处置明细")
for i, r in enumerate(anom_recs):
    rr = f5 + i
    put(ws, rr, 1, r["order_no"]); put(ws, rr, 2, r["ch_name"]); put(ws, rr, 3, r["status"])
    put(ws, rr, 4, (f"=VLOOKUP($A{rr},{DET}!$A$4:$AD$123,29,FALSE)", r["anomaly_type"]))
    put(ws, rr, 5, (f"=VLOOKUP($A{rr},{DET}!$A$4:$AD$123,30,FALSE)", r["anomaly_reason"]))
    put(ws, rr, 6, (f'=VLOOKUP($D{rr},$A$4:$E$9,2,FALSE)', dict((e[0],e[1]) for e in ESC_MATRIX)[r["anomaly_type"]]))
    put(ws, rr, 7, (f'=VLOOKUP($D{rr},$A$4:$E$9,3,FALSE)', dict((e[0],e[2]) for e in ESC_MATRIX)[r["anomaly_type"]]))
    put(ws, rr, 8, (f'=VLOOKUP($D{rr},$A$4:$E$9,4,FALSE)', dict((e[0],e[3]) for e in ESC_MATRIX)[r["anomaly_type"]]), fmt=INT_FMT)
    hrs = dict((e[0],e[3]) for e in ESC_MATRIX)[r["anomaly_type"]]
    put(ws, rr, 9, (f"={SUM}!$C$3+H{rr}/24", excel_serial_full(datetime.combine(CUTOFF, datetime.min.time())) + hrs/24.0), fmt=DT_FMT)
    put(ws, rr, 10, (f'=VLOOKUP($D{rr},$A$4:$E$9,5,FALSE)', dict((e[0],e[4]) for e in ESC_MATRIX)[r["anomaly_type"]]))
    put(ws, rr, 11, (f'=IF($D{rr}="证据缺失","待补录","待核实")', "待补录" if r["anomaly_type"]=="证据缺失" else "待核实"))
print("sheet5 done")

# ---- 表6 金额勾稽与归集闭合校验 ----
ws = wb.create_sheet("金额勾稽与归集闭合校验")
# Block1 渠道运营口径核对
write_table(ws, 1, ["渠道编码","渠道名称","附件04订单数","明细订单数","订单数差","附件04商品金额","明细商品金额","金额差","附件04实付合计","明细实付合计","实付差","核对判定"],
    [[c, CH_BY_CODE[c][1], ch_ops[c]["orders"],
      (f'=COUNTIFS({B_rng},"{c}")', ch_ops[c]["orders"]),
      "=C-D", fnum(ch_ops[c]["goods"]),
      (f'=SUMIFS({F_rng},{B_rng},"{c}")', fnum(ch_ops[c]["goods"])),
      "=G-F", fnum(ch_ops[c]["paid"]),
      (f'=SUMIFS({J_rng},{B_rng},"{c}")', fnum(ch_ops[c]["paid"])),
      "=J-I", None] for c in CH_CODES],
    fmts={3:INT_FMT,4:INT_FMT,6:NUM2_FMT,7:NUM2_FMT,8:NUM2_FMT,9:NUM2_FMT,10:NUM2_FMT,11:NUM2_FMT},
    widths=[9,14,11,11,9,13,13,10,13,13,9,10],
    title=f"{ENTITY} · 渠道运营口径核对（附件04 vs 明细台账）")
for i,c in enumerate(CH_CODES):
    rr = 4+i
    ws.cell(row=rr,column=3).number_format=INT_FMT; ws.cell(row=rr,column=3).border=THIN
    ws.cell(row=rr,column=6).number_format=NUM2_FMT; ws.cell(row=rr,column=6).border=THIN
    ws.cell(row=rr,column=9).number_format=NUM2_FMT; ws.cell(row=rr,column=9).border=THIN
    put(ws, rr, 5, (f"=C{rr}-D{rr}", 0), fmt=NUM2_FMT)
    put(ws, rr, 8, (f"=G{rr}-F{rr}", 0.0), fmt=NUM2_FMT)
    put(ws, rr, 11, (f"=J{rr}-I{rr}", 0.0), fmt=NUM2_FMT)
    put(ws, rr, 12, (f'=IF(AND(E{rr}=0,ABS(H{rr})<=0.005,ABS(K{rr})<=0.005),"一致","不一致")', "一致"))
# Block2 分渠道金额勾稽（已支付口径）
write_table(ws, 12, ["渠道编码","渠道名称","已支付订单数","商品金额(已支付)","优惠金额","运费金额","其他费用","应付推算","实付(已支付)","勾稽差","判定"],
    [[c, CH_BY_CODE[c][1],
      (f'=COUNTIFS({B_rng},"{c}",{K_rng},"已支付")', sum(1 for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付")),
      (f'=SUMIFS({F_rng},{B_rng},"{c}",{K_rng},"已支付")', fnum(sum(r["goods"] for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"))),
      (f'=SUMIFS({G_rng},{B_rng},"{c}",{K_rng},"已支付")', fnum(sum(r["discount"] for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"))),
      (f'=SUMIFS({H_rng},{B_rng},"{c}",{K_rng},"已支付")', fnum(sum(r["freight"] for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"))),
      (f'=SUMIFS({I_rng},{B_rng},"{c}",{K_rng},"已支付")', fnum(sum(r["other"] for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"))),
      "=D-E+F+G",
      (f'=SUMIFS({J_rng},{B_rng},"{c}",{K_rng},"已支付")', fnum(sum(r["paid"] for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"))),
      "=I-H",
      None] for c in CH_CODES],
    fmts={3:INT_FMT,4:NUM2_FMT,5:NUM2_FMT,6:NUM2_FMT,7:NUM2_FMT,8:NUM2_FMT,9:NUM2_FMT,10:NUM2_FMT},
    widths=[9,14,11,14,10,9,9,11,12,9,10],
    title=f"{ENTITY} · 分渠道金额勾稽（已支付口径）")
for i,c in enumerate(CH_CODES):
    rr = 13+i
    pr = [r for r in all_records if r["ch_code"]==c and r["pay_status"]=="已支付"]
    payable_c = q2(sum(r["payable"] for r in pr)); paid_c = q2(sum(r["paid"] for r in pr))
    put(ws, rr, 8, (f"=D{rr}-E{rr}+F{rr}+G{rr}", fnum(payable_c)), fmt=NUM2_FMT)
    put(ws, rr, 10, (f"=I{rr}-H{rr}", fnum(ch_agg[c]["amt_gap"])), fmt=NUM2_FMT)
    put(ws, rr, 11, (f'=IF(ABS(J{rr})<=0.005,"一致","存在差异")', "一致" if abs(ch_agg[c]["amt_gap"])<=AMT_TOL else "存在差异"))
# Block3 归集闭合校验
write_table(ws, 22, ["校验项目","明细层","渠道层","状态层","渠道×状态层","最大绝对差","判定"],
    [["订单数",
      (f"=COUNTA({A_rng})", N_RECORDS),
      (f'=COUNTIFS({B_rng},"TM")+COUNTIFS({B_rng},"JD")+COUNTIFS({B_rng},"DY")+COUNTIFS({B_rng},"PDD")+COUNTIFS({B_rng},"APP")+COUNTIFS({B_rng},"VX")', N_RECORDS),
      (f'=COUNTIF({E_rng},"待付款")+COUNTIF({E_rng},"待发货")+COUNTIF({E_rng},"已发货")+COUNTIF({E_rng},"已签收")+COUNTIF({E_rng},"已完成")+COUNTIF({E_rng},"已取消")', N_RECORDS),
      (f"={MAT}!$H$10", N_RECORDS), None, None]] + [
    [name,
     (f"=SUM({rng})", tot),
     (f"=SUMIFS({rng},{B_rng},\"TM\")+SUMIFS({rng},{B_rng},\"JD\")+SUMIFS({rng},{B_rng},\"DY\")+SUMIFS({rng},{B_rng},\"PDD\")+SUMIFS({rng},{B_rng},\"APP\")+SUMIFS({rng},{B_rng},\"VX\")", tot),
     (f"=SUMIFS({rng},{E_rng},\"待付款\")+SUMIFS({rng},{E_rng},\"待发货\")+SUMIFS({rng},{E_rng},\"已发货\")+SUMIFS({rng},{E_rng},\"已签收\")+SUMIFS({rng},{E_rng},\"已完成\")+SUMIFS({rng},{E_rng},\"已取消\")", tot),
     "—", None, None]
    for name, rng, tot in [
        ("商品金额合计", F_rng, fnum(TOTAL["goods"])),
        ("优惠金额合计", G_rng, fnum(q2(sum(r['discount'] for r in all_records)))),
        ("运费金额合计", H_rng, fnum(q2(sum(r['freight'] for r in all_records)))),
        ("其他费用合计", I_rng, fnum(q2(sum(r['other'] for r in all_records)))),
        ("实付金额合计", J_rng, fnum(TOTAL["paid"])),
    ]],
    fmts={2:INT_FMT,3:INT_FMT,4:INT_FMT,5:INT_FMT,6:NUM2_FMT}, widths=[16,13,15,15,15,12,10],
    title=f"{ENTITY} · 归集闭合校验（明细→渠道→状态→渠道×状态）")
# 闭合校验补 最大绝对差/判定 公式
for i in range(6):
    rr = 23+i
    if i == 0:
        put(ws, rr, 6, (f"=MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}),ABS(C{rr}-D{rr}),ABS(C{rr}-E{rr}),ABS(D{rr}-E{rr}))", 0), fmt=INT_FMT)
    else:
        put(ws, rr, 6, (f"=ROUND(MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(C{rr}-D{rr})),2)", 0.0), fmt=NUM2_FMT)
    put(ws, rr, 7, (f'=IF(F{rr}=0,"闭合","不闭合")', "闭合"))
print("sheet6 done")

# ---- 表7 核验报告与建议 ----
ws = wb.create_sheet("核验报告与建议")
gap_by_ch = {c: ch_agg[c]["amt_gap"] for c in CH_CODES}
bad_ch = [c for c in CH_CODES if abs(gap_by_ch[c])>AMT_TOL]
rep_rows = [
    ["核验范围", f"{BATCH_ID}批次{N_RECORDS}笔订单，{WIN_START.isoformat()}~{WIN_END.isoformat()}下单，基准日{CUTOFF.isoformat()}"],
    ["核验方法", "状态机合法性+状态与实物证据一致性+金额勾稽+时间逻辑+超时未关五维核验"],
    ["总体结论", f"{N_RECORDS}笔中{N_RECORDS-N_ANOM}笔一致，{N_ANOM}笔异常（异常率{pct6_percent(N_ANOM,N_RECORDS)}）"],
    ["异常分布", "、".join(f"{t}{anomaly_cnt[t]}笔" for t in ANOMALY_TYPES)],
    ["金额勾稽", f"已支付口径金额勾稽差合计{TOTAL_AMT_GAP:.2f}元，涉及渠道：{'、'.join(bad_ch) if bad_ch else '无'}"],
    ["状态分布", "、".join(f"{s}{st_agg[s]['count']}笔" for s in STATUS_NAMES)],
    ["处置建议", "P0非法流转2笔优先核查退款凭证；P1证据缺失/字段冲突/金额不勾稽12笔24-48h内补录核实；P2时间倒置/超时未关4笔当日处理"],
    ["闭环要求", "全部异常订单修正后重跑核验，归集闭合校验须归零后方可关闭批次"],
]
write_table(ws, 1, ["项目", "内容"], rep_rows, widths=[14, 120],
    title=f"{ENTITY} · 订单状态核验报告与处置建议（批次{BATCH_ID}）")

# ---- 保存+缓存验证 ----
del_path = os.path.join(DEL, DELIV)
expected = save_with_cache(wb, del_path)
errs = verify_formula_cache(del_path, expected)
assert not errs, errs[:10]
print("deliverable saved & verified:", DELIV, "| formula cells:", len(expected))


# ============================================================
# 十一、交付物语义独立复核（重算关键聚合，不复用生成变量）====
# ============================================================
wbv = openpyxl.load_workbook(del_path, data_only=True)
dws = wbv["订单状态核验明细"]
n_anom_v = sum(1 for row in dws.iter_rows(min_row=4, max_row=123, values_only=True) if row[27] == "异常")
n_ok_v = sum(1 for row in dws.iter_rows(min_row=4, max_row=123, values_only=True) if row[27] == "一致")
assert n_anom_v == N_ANOM and n_ok_v == N_RECORDS - N_ANOM, (n_anom_v, n_ok_v)
# 抽样核对异常类型计数
from collections import Counter as _C
tc = _C(row[28] for row in dws.iter_rows(min_row=4, max_row=123, values_only=True) if row[28] != "—")
assert tc["超时未关"] == 3 and tc["非法流转"] == 2 and tc["金额不勾稽"] == 3
# 矩阵合计
mws = wbv["渠道状态矩阵"]
assert mws["H10"].value == N_RECORDS
# 归集闭合
cws = wbv["金额勾稽与归集闭合校验"]
for rr in range(23, 29):
    assert cws.cell(row=rr, column=7).value == "闭合", (rr, cws.cell(row=rr, column=7).value)
print("semantic recheck OK")


# ============================================================
# 十二、spec.json / TASK.md / docs / stats.json / 禁词扫描
# ============================================================
DELIV_NAME = DELIV
ATTACH_LIST = [
    "附件01_订单状态核验任务总账.xlsx",
    "附件02_订单状态机与核验规则规范.xlsx",
    "附件03_订单明细台账.xlsx",
    "附件04_渠道运营与物流服务台账.xlsx",
    "附件05_核验判定阈值与处置规范.xlsx",
]
GOLDEN = (f"核验批次{BATCH_ID}（基准日{CUTOFF.isoformat()}）：{N_RECORDS}笔订单中{N_RECORDS-N_ANOM}笔一致、"
          f"{N_ANOM}笔异常（异常率{pct6_percent(N_ANOM,N_RECORDS)}）。异常分布："
          + "、".join(f"{t}{anomaly_cnt[t]}笔" for t in ANOMALY_TYPES)
          + f"。已支付口径金额勾稽差合计{TOTAL_AMT_GAP:.2f}元。渠道分布天猫{ch_agg['TM']['count']}/京东{ch_agg['JD']['count']}/"
          f"抖音{ch_agg['DY']['count']}/拼多多{ch_agg['PDD']['count']}/小程序{ch_agg['APP']['count']}/视频号{ch_agg['VX']['count']}。"
          f"状态分布：待付款{st_agg['待付款']['count']}/待发货{st_agg['待发货']['count']}/已发货{st_agg['已发货']['count']}/"
          f"已签收{st_agg['已签收']['count']}/已完成{st_agg['已完成']['count']}/已取消{st_agg['已取消']['count']}。"
          "归集闭合校验全部归零，渠道运营口径与明细台账逐渠道一致。")
STEPS = [
    "读取附件01-05，明确核验批次边界、六态状态机、证据一致性矩阵、金额/时间/超时口径与处置矩阵",
    "以附件03订单明细台账为事实底表，逐单核验状态合法性与必备/禁止证据",
    "金额勾稽：未支付实付=0、已支付|实付-应付|<=0.005元",
    "时间逻辑：下单<=支付<=发货<=签收<完成（完成须严格晚于签收）",
    "超时判定：待付款距基准日>=2天(48h)未关判超时未关",
    "按首匹配规则定异常类型，分级处置并回写明细",
    "汇总渠道×状态矩阵、状态生命周期、金额勾稽与归集闭合，输出核验报告",
]
PROMPT = (f"你是{LEGAL_ENTITY}电商订单运营核验专家。请对{BATCH_ID}订单状态核验批次"
          f"（{N_RECORDS}笔订单，{WIN_START.isoformat()}~{WIN_END.isoformat()}下单，核验基准日{CUTOFF.isoformat()}）"
          "完成订单生命周期状态核验：核验六态状态机合法性、状态与实物证据一致性、金额勾稽、"
          "时间逻辑与超时未关，识别并分级异常订单，输出结构化Excel核验底稿（含核验结论总览、"
          "订单状态核验明细、渠道状态矩阵、状态生命周期分析、异常订单处置判定、金额勾稽与归集闭合校验、核验报告）。"
          "判定口径以附件02状态机与证据矩阵、附件05阈值规范为准。")
RUBRIC_DEFS = [
 ("六态状态机与证据一致性核验","正确引用六态定义与合法流转；逐单核对必备/禁止证据字段","体现状态机+实物证据双重核验的专业判断","依据附件02状态机与证据矩阵、附件03明细台账","状态为六态之一、必备证据齐全、禁止证据为空","允许证据字段粒度不同但结论一致","仅核对状态枚举不核证据即失败"),
 ("金额勾稽核验","应付=商品-优惠+运费+其他；未支付实付=0；已支付|实付-应付|<=0.005元","金额勾稽口径与容差判断正确","依据附件02金额口径、附件05阈值","容差0.005元、ROUND_HALF_UP 2位","允许容差边界解释不同","漏算优惠/运费/其他任一分量即失败"),
 ("时间逻辑核验","下单<=支付<=发货<=签收，完成日期严格晚于签收","相邻节点时序与严格大于判断","依据附件02时间口径","完成=签收判时间倒置","允许同日签收=发货判一致","把完成=签收判一致即失败"),
 ("超时未关核验","待付款且距基准日>=2天(48h)未关判超时未关","48h闭区间边界判断","依据附件05超时口径、核验基准日","恰=2天判超时、=1天判正常","允许阈值表述为48h或2天","把恰=2天判正常即失败"),
 ("异常分类与分级处置","六类异常类型识别；首匹配优先级；分级P0/P1/P2与处置动作","异常定性与分级专业判断","依据附件05异常矩阵、明细判定列","16笔异常、类型计数正确","允许处置措辞不同","异常类型错分或漏判即失败"),
 ("渠道状态矩阵","6渠道×6状态交叉分布；COUNTIFS双条件计数","交叉分布核验方法","依据明细台账、矩阵合计=120","各格计数与合计正确","允许行列排列不同","矩阵合计不等于订单总数即失败"),
 ("状态生命周期分析","分状态订单数/金额分项/平均实付/货龄/异常数聚合","生命周期维度分析完整性","依据明细台账分状态聚合","各状态合计与总计一致","允许增减列","分状态合计与总数不符即失败"),
 ("金额勾稽与归集闭合","渠道运营口径核对；分渠道已支付勾稽；明细/渠道/状态/矩阵四层闭合","双源核对与闭合校验判断","依据附件04渠道汇总、归集闭合口径","各层最大绝对差=0","允许闭合判定形式不同","闭合差非零或漏核渠道口径即失败"),
 ("交付物完整性","7表结构齐全；明细32列含真实公式与缓存值；证据位置可回查","工作底稿规范性","依据交付物xlsx结构","公式单元格有缓存值可复核","允许表格顺序调整","缺表或明细无公式即失败"),
 ("规范引用与可审计性（加分）","正确引用附件02/05口径；恰压线边界说明；与T4场景区隔清晰","口径溯源与边界意识","依据附件02/05、TASK说明","恰压线4项判例说明","允许边界表述详略不同","无口径引用或与T4混淆即不得分"),
]
rubrics = [list(r) for r in RUBRIC_DEFS]
qual = ("8年以上电商订单运营与状态核验经验，主导过订单生命周期状态机核验、状态与履约证据一致性校验、"
        "金额勾稽与异常订单处置流程建设；熟悉六态流转、非法流转识别、超时关单规则和Excel实算底稿。")
spec = {
  "tid":TID,"s2":"退换货与退款工作流","s3":"核验商品订单状态","industry":"零售电商",
  "meta_hit":False,"skill_desc":"","roles":"","ability_options":"",
  "ability":"待领题后按平台技能能力选项勾选（spec-pending）","ability_pick":[],
  "qualification":qual,"prompt":PROMPT,"attach_list":ATTACH_LIST,
  "long_attach1":"提示词含完整核验任务、五维判定口径与交付物结构要求，需长上下文承载批次边界与判定规则。","steps":STEPS,"golden":GOLDEN,"deliverable":DELIV_NAME,
  "long_attach2":"交付物为含真实公式与OOXML缓存值的7表Excel核验底稿，需完整核验结论、明细判定、矩阵、生命周期、处置、勾稽闭合与报告，属长结构化附件。","rubrics":rubrics,"online":False,"difficulty":"high",
  "position":"订单状态核验与电商运营专家",
}
with open(os.path.join(TMP,"spec.json"),"w",encoding="utf-8") as f:
    json.dump(spec,f,ensure_ascii=False,indent=2)

# TASK.md
task_md = f"""---
title: 订单状态核验工作底稿
doc_type: task
topic: order-status-verification
status: stable
created: 2026-03-05
updated: 2026-03-05
owner: self
source: ai
---

# 任务 7709037393492528937 核验商品订单状态（P2）

## 题目卡片
| 项 | 值 |
| --- | --- |
| tid | 7709037393492528937 |
| s2 | 退换货与退款工作流 |
| s3 | 核验商品订单状态 |
| industry | 零售电商 |
| meta_hit | false（P2） |
| difficulty | high |
| deliverable | {DELIV_NAME} |
| attachments | {len(ATTACH_LIST)} 份 xlsx |

## 场景
{ENTITY}（{LEGAL_ENTITY}）订单状态核验批次 {BATCH_ID}，核验基准日 {CUTOFF.isoformat()}，下单窗口 {WIN_START.isoformat()}~{WIN_END.isoformat()}（{WIN_DAYS}天）。对 {N_RECORDS} 笔订单做六态状态机+证据一致性+金额勾稽+时间逻辑+超时未关五维核验，输出 7 表 Excel 核验底稿。

与同波 T4（7709037467601473316 售后关联订单状态回溯）区隔：本题只做基础订单生命周期状态核验，不回溯售后单对订单状态的影响。

## 关键数字
- 订单总数 {N_RECORDS}，渠道 {len(CHANNELS)}，状态 {len(STATUS_NAMES)}
- 状态分布：{'/'.join(f'{s}{st_agg[s]["count"]}' for s in STATUS_NAMES)}
- 异常 {N_ANOM} 笔（异常率 {pct6_percent(N_ANOM,N_RECORDS)}）：{'、'.join(f'{t}{anomaly_cnt[t]}' for t in ANOMALY_TYPES)}
- 一致 {N_RECORDS-N_ANOM} 笔；金额勾稽差合计(已支付) {TOTAL_AMT_GAP:.2f} 元
- 渠道分布：{'/'.join(f'{c}{ch_agg[c]["count"]}' for c in CH_CODES)}

## 产物清单
- attachments/：附件01~05（任务总账/状态机规则/订单明细台账/渠道运营与物流/判定阈值）
- deliverables/{DELIV_NAME}：7 表（结论总览/明细32列含真实公式/渠道状态矩阵/生命周期分析/异常处置/勾稽闭合/报告）

## meta 说明（P2）
skill_desc/roles/ability_options 留空；ability=「待领题后按平台技能能力选项勾选（spec-pending）」；ability_pick=[]。

## 生成与验证记录
- python3 -B tmp/gen_data.py 生成全部产物+stats.json
- python3 -B tmp/package_template/build_form_assets.py tmp/spec.json 生成表单资产
- python3 -B tmp/qa_package.py answers/{TID} 目标 0 FAIL/2 WARN
"""
with open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8") as f:
    f.write(task_md)

# docs/tasks/<tid>.md
doc_md = f"""---
title: 订单状态核验（核验商品订单状态）
doc_type: task
module: xpert
topic: order-status-verification
status: stable
created: 2026-03-05
updated: 2026-03-05
owner: self
source: ai
---

# docs/tasks/{TID} · 核验商品订单状态（P2）

## 概述
{ENTITY} 订单状态核验批次 {BATCH_ID}（基准日 {CUTOFF.isoformat()}），{N_RECORDS} 笔订单六态核验，产出 7 表 Excel 核验底稿。详见 `answers/{TID}/TASK.md`。

## 场景区隔（vs T4 7709037467601473316）
本题为**基础订单生命周期状态核验**：六态状态机合法性、状态与实物证据一致性、金额勾稽、时间逻辑、超时未关。
T4 为**售后关联订单状态回溯**：售后单对订单状态的影响回溯。本题不含售后回溯逻辑。

## 关键数字
- 异常 {N_ANOM}/{N_RECORDS}（{pct6_percent(N_ANOM,N_RECORDS)}）：{'、'.join(f'{t}{anomaly_cnt[t]}' for t in ANOMALY_TYPES)}
- 金额勾稽差合计(已支付) {TOTAL_AMT_GAP:.2f} 元；归集闭合全部归零

## 产物
- `answers/{TID}/attachments/` ×5、`deliverables/{DELIV_NAME}`、`tmp/`（spec/gen_data/stats+表单资产）
"""
docs_dir = os.path.join(ROOT,"docs","tasks")
os.makedirs(docs_dir,exist_ok=True)
with open(os.path.join(docs_dir,f"{TID}.md"),"w",encoding="utf-8") as f:
    f.write(doc_md)

# stats.json
stats = {
  "tid":TID,"entity":ENTITY,"batch":BATCH_ID,"cutoff":CUTOFF.isoformat(),
  "orders":N_RECORDS,"channels":len(CHANNELS),"statuses":len(STATUS_NAMES),
  "window_days":WIN_DAYS,"anomalies":N_ANOM,"consistent":N_RECORDS-N_ANOM,
  "anomaly_by_type":dict(anomaly_cnt),"status_counts":{s:st_agg[s]["count"] for s in STATUS_NAMES},
  "channel_counts":{c:ch_agg[c]["count"] for c in CH_CODES},
  "amount_gap_paid_total":float(TOTAL_AMT_GAP),
  "deliverable":DELIV_NAME,"formula_cells":len(expected),
  "assertions":{"orders_120":True,"anom_16":True,"closure_zero":True,"semantic_recheck":True},
}
with open(os.path.join(TMP,"stats.json"),"w",encoding="utf-8") as f:
    json.dump(stats,f,ensure_ascii=False,indent=2)

# 禁词扫描（xlsx XML + py 源码注释外文本）
banned = ["朵芽","Dooya","dooya","乐购优品"]
hits = []
for root_dir in (ATT, DEL):
    for fn in os.listdir(root_dir):
        if fn.endswith(".xlsx"):
            with zipfile.ZipFile(os.path.join(root_dir,fn)) as z:
                for n in z.namelist():
                    if n.endswith(".xml"):
                        t = z.read(n).decode("utf-8","ignore")
                        for b in banned:
                            if b in t: hits.append((fn,n,b))
print("banned-scan hits:", hits)
assert not hits
print("ALL DONE")
