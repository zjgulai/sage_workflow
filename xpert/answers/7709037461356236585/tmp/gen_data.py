#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461356236585 即时配送调度监控工作流 > 识别即时配送延误（P2，meta_hit=false）
场景：棉朵BloomBaby 常规日配即时配送延误识别——对上海/杭州/南京 3 城 12 个即时配送分区，
      监控日 2026-11-10（周二常规日）全天 96 个 15 分钟扫描批次的即时订单做延误识别，
      判定快照 2026-11-11 01:00。输入承诺送达时间、骑手分配时间、到店时间、取货时间、
      最后位置回传、签收时间、催单次数、门店备货状态与取消标记；识别未分配超时、到店滞留、
      配送中超时、签收超时与异常取消五类延误，按订单/门店/分区三级输出延误清单、
      根因分类与处置优先级（P0-P3）。
      与 T5 7709037509585669930 区隔：本题是常规日配全量监控，不做天气豁免判定与应急四清单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
"""
import json
import math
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

TID = "7709037461356236585"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
MON_DAY = date(2026, 11, 10)                      # 监控日（周二，常规日配）
WIN_START = datetime(2026, 11, 10, 0, 0)         # 监控窗口起点
WIN_END = datetime(2026, 11, 11, 0, 0)           # 监控窗口终点（96个15分钟批次）
SNAP = datetime(2026, 11, 11, 1, 0)              # 判定快照时刻（窗口关闭后统一判定）
CREATE_LO = datetime(2026, 11, 10, 7, 0)         # 订单创建时段起
CREATE_HI = datetime(2026, 11, 10, 23, 0)        # 订单创建时段止
N_SLOTS = 96                                     # 15分钟粒度扫描批次数
ORDERS_PER_ZONE = 100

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

DT_FMT = "yyyy-mm-dd hh:mm"
DT_FMT_D = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO6_FMT = "0.000000"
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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def minutes(td):
    """timedelta -> float 分钟。"""
    return td.total_seconds() / 60.0


def imin(td):
    """timedelta -> int 分钟（时间戳均为分钟级，取整）。"""
    return int(round(td.total_seconds() / 60.0))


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
# 二、分区、门店、判定阈值与枚举定义
# ============================================================
# 分区：code, 名称, 城市, 骑手在岗数, 运力状态, 日订单目标
ZONES = [
    ("SH-01", "徐汇五角场", "上海", 42, "充足"),
    ("SH-02", "浦东张江", "上海", 38, "告急"),
    ("SH-03", "静安南京西路", "上海", 40, "紧张"),
    ("SH-04", "黄浦外滩", "上海", 36, "充足"),
    ("HZ-01", "西湖文三路", "杭州", 38, "紧张"),
    ("HZ-02", "拱墅运河", "杭州", 34, "充足"),
    ("HZ-03", "滨江高新", "杭州", 36, "告急"),
    ("HZ-04", "余杭未来科技城", "杭州", 30, "紧张"),
    ("NJ-01", "鼓楼湖南路", "南京", 36, "紧张"),
    ("NJ-02", "玄武中山路", "南京", 32, "充足"),
    ("NJ-03", "建邺河西", "南京", 30, "充足"),
    ("NJ-04", "江宁东山", "南京", 26, "充足"),
]
ZONE_BY_CODE = {z[0]: z for z in ZONES}
ZONE_CODES = [z[0] for z in ZONES]
CITIES = ["上海", "杭州", "南京"]
CITY_ZONE_COUNT = {c: sum(1 for z in ZONES if z[2] == c) for c in CITIES}
assert CITY_ZONE_COUNT == {"上海": 4, "杭州": 4, "南京": 4}
assert len(ZONES) == 12
N_ORDERS = len(ZONES) * ORDERS_PER_ZONE
assert N_ORDERS == 1200

# 每分区门店数（3~5家），生成门店主数据
ZONE_STORE_COUNT = {"SH-01": 5, "SH-02": 4, "SH-03": 4, "SH-04": 3,
                    "HZ-01": 4, "HZ-02": 3, "HZ-03": 4, "HZ-04": 3,
                    "NJ-01": 4, "NJ-02": 3, "NJ-03": 3, "NJ-04": 3}
STORE_FORMATS = ["旗舰店", "社区店", "便利店", "母婴集合店"]
STORES = []   # dict: code,name,zone,city,format,prep_capability
_store_seq = defaultdict(int)
for z in ZONES:
    zc, zname, zcity = z[0], z[1], z[2]
    for si in range(ZONE_STORE_COUNT[zc]):
        _store_seq[zc] += 1
        scode = f"MD-{zc.split('-')[0]}{_store_seq[zc]:02d}"
        if si == 0:
            sname = f"{ENTITY}{zcity}{zname}旗舰店"
            fmt = "旗舰店"
        else:
            sname = f"{ENTITY}{zcity}{zname}{STORE_FORMATS[si % len(STORE_FORMATS)]}{si}"
            fmt = STORE_FORMATS[si % len(STORE_FORMATS)]
        STORES.append(dict(code=scode, name=sname, zone=zc, city=zcity, format=fmt))
STORE_BY_CODE = {s["code"]: s for s in STORES}
N_STORES = len(STORES)
ZONE_STORES = {zc: [s for s in STORES if s["zone"] == zc] for zc in ZONE_CODES}

# ============================================================
# 三、判定阈值与枚举（附件02/05权威口径，先固定后实算验证）
# ============================================================
SLA_ASSIGN = 15      # 创建→骑手分配 SLA（分钟），严格大于才判未分配超时
SLA_STORE = 10       # 到店→取货 SLA（分钟），严格大于才判到店滞留
SLA_PROMISE = 5      # 承诺送达宽限（分钟），签收/在途超过承诺+5判配送中超时
SLA_SIGN = 15        # 到达顾客→签收确认 SLA（分钟），严格大于才判签收超时

DL_UNASSIGN = "未分配超时"
DL_DWELL = "到店滞留"
DL_TRANSIT = "配送中超时"
DL_SIGN = "签收超时"
DL_CANCEL = "异常取消"
DL_NONE = "无延误"
DELAY_TYPES = [DL_UNASSIGN, DL_DWELL, DL_TRANSIT, DL_SIGN, DL_CANCEL]
DELAY_TYPES_ALL = DELAY_TYPES + [DL_NONE]

# 处置优先级阈值
PRI_P0_TIER = 4        # 延误档位>=4（超阈值>=46分钟）判P0
PRI_P0_URGE = 3        # 催单>=3 且 档位>=2 判P0
PRI_P0_AMT = Decimal("199.00")   # 异常取消且实付>=199元判P0
PRI_P0_SIGN_TIER = 3   # 签收超时且档位>=3判P0
PRI_P1_TIER = 2        # 档位>=2 判P1
PRI_P1_URGE = 2        # 催单>=2 判P1

# 分区/门店延误率判定阈值
ZONE_RATE_HIGH = Decimal("0.12")   # 分区延误率>12% 判高风险分区
ZONE_RATE_MID = Decimal("0.07")    # 分区延误率>7% 判关注分区
STORE_RATE_HIGH = Decimal("0.15")  # 门店延误率>15% 判高延误门店
STORE_RATE_MID = Decimal("0.10")   # 门店延误率>10% 判关注门店

# 枚举
CANCEL_NORM = "客户主动取消"
CANCEL_REASONS_ABN = ["骑手取消", "系统超时取消", "重复下单", "风控拦截"]
CANCEL_ALL = CANCEL_REASONS_ABN + [CANCEL_NORM]
PREP_STATUS = ["正常", "备货中", "打包慢", "缺货待补"]
SUPPLY_STATUS = ["充足", "紧张", "告急"]
PRIORITIES = ["P0", "P1", "P2", "P3"]

# 根因分类标签（必须与交付物公式输出逐字一致）
RC = {
    "assign_sys": "派单系统异常重试",
    "assign_cap": "分区运力供给不足",
    "assign_busy": "运力紧张抢单延迟",
    "assign_slow": "骑手响应慢",
    "store_stock": "门店缺货备货不足",
    "store_pack": "门店备货打包慢",
    "store_hand": "到店取货交接拥堵",
    "transit_signslow": "顾客签收确认偏慢",
    "transit_gps": "定位回传中断疑似绕路",
    "transit_cap": "运力不足配送超时",
    "transit_peak": "高峰运力紧张配送超时",
    "transit_traffic": "交通拥堵配送路径异常",
    "sign_away": "顾客不在线签收延迟",
    "sign_link": "签收链路确认延迟",
    "cancel_rider": "骑手途中放弃配送",
    "cancel_sys": "系统超时自动取消",
    "cancel_dup": "重复下单取消",
    "cancel_risk": "风控异常取消",
    "none": "—",
}
ROOT_CAUSES = [v for k, v in RC.items() if k != "none"]
CANCEL_ROOT_MAP = {"骑手取消": RC["cancel_rider"], "系统超时取消": RC["cancel_sys"],
                   "重复下单": RC["cancel_dup"], "风控拦截": RC["cancel_risk"]}

# ============================================================
# 四、订单生成：场景配额、时间线构造
# ============================================================
# 门店延误倾向（确定性伪随机，制造门店间延误率差异）
for _i, _s in enumerate(STORES):
    _s["prop"] = 0.75 + ((_i * 37 + 11) % 60) / 100.0   # 0.75~1.34


def _slot_weights():
    """96 个 15 分钟批次的下单权重：午晚餐高峰抬升，夜间低谷。"""
    w = []
    for s in range(N_SLOTS):
        m = s * 15
        if m < 420 or m >= 1380:      # 仅 07:00~23:00 有单
            w.append(0.0)
            continue
        h = m / 60.0
        if 11.5 <= h < 13.5 or 17.5 <= h < 20.0:
            w.append(3.0)
        elif 7 <= h < 9 or 12 <= h < 14 or 18 <= h < 21:
            w.append(1.6
        )
        else:
            w.append(1.0)
    return w


SLOT_W = _slot_weights()
PROMISE_MIX = {"充足": {30: 0.35, 45: 0.45, 60: 0.20},
               "紧张": {30: 0.30, 45: 0.45, 60: 0.25},
               "告急": {30: 0.20, 45: 0.40, 60: 0.40}}

# 每分区场景配额（100单/区）。告急16%、紧张10%、充足7%（=7%恰压线判正常）
ZONE_QUOTAS = {
    "告急": dict(unassigned_late=2, unassigned_stuck=2, dwell_done=2, dwell_stuck=1,
                 transit_signed=3, transit_stuck=2, sign_timeout=2,
                 cancel_abn=2, cancel_norm=1),
    "紧张": dict(unassigned_late=2, unassigned_stuck=1, dwell_done=2, dwell_stuck=0,
                 transit_signed=2, transit_stuck=1, sign_timeout=1,
                 cancel_abn=1, cancel_norm=1),
    "充足": dict(unassigned_late=1, unassigned_stuck=0, dwell_done=1, dwell_stuck=0,
                 transit_signed=1, transit_stuck=1, sign_timeout=1,
                 cancel_abn=1, cancel_norm=1),
}
# 全局延误类型目标量（供断言参考）
EXPECTED_DELAY_TOTAL = {"告急": 16, "紧张": 10, "充足": 7}


def sample_t0(rng, lo=CREATE_LO, hi=CREATE_HI):
    """按 15 分钟批次权重抽创建时刻；lo/hi 收窄时段用均匀抽样。"""
    if lo == CREATE_LO and hi == CREATE_HI:
        slot = rng.choices(range(N_SLOTS), weights=SLOT_W, k=1)[0]
        minute = slot * 15 + rng.randint(0, 14)
        return WIN_START + timedelta(minutes=minute)
    span = max(1, int((hi - lo).total_seconds() / 60))
    return lo + timedelta(minutes=rng.randint(0, span - 1))


def pick_store(zi, rng):
    stores = ZONE_STORES[ZONES[zi][0]]
    n = len(stores)
    if n == 1:
        return stores[0]
    base = [0.35] + [0.65 / (n - 1)] * (n - 1)   # 旗舰店约35%
    weights = [b * s["prop"] for b, s in zip(base, stores)]
    return rng.choices(stores, weights=weights, k=1)[0]


def pick_promise(z, rng):
    mix = PROMISE_MIX[z[4]]
    return rng.choices([30, 45, 60], weights=[mix[30], mix[45], mix[60]], k=1)[0]


def sample_amount(rng, force=None):
    if force is not None:
        return q2(force)
    if rng.random() < 0.15:
        return q2(Decimal(str(round(rng.uniform(199, 399.9), 2))))
    return q2(Decimal(str(round(rng.uniform(29.9, 198.9), 2))))


def prep_dwell(prep, rng, cap=None):
    if prep == "正常":
        d = rng.randint(2, 5)
    elif prep == "备货中":
        d = rng.randint(3, 7)
    elif prep == "打包慢":
        d = rng.randint(5, 9)
    else:  # 缺货待补
        d = rng.randint(8, 14)
    return min(d, cap) if cap else d


def rid(rng):
    return f"RID-{rng.randint(1, 420):04d}"


def new_order(zi, z, rng):
    store = pick_store(zi, rng)
    return dict(
        oid="", zi=zi, zone=z[0], zname=z[1], city=z[2],
        store_code=store["code"], store_name=store["name"],
        t0=None, promise=pick_promise(z, rng), P=None,
        t1=None, t2=None, t3=None, t4=None, t5=None, tc=None,
        rider=None, retry=rng.choice([0, 0, 0, 1, 1, 2]),
        prep=rng.choices(PREP_STATUS, weights=[72, 12, 10, 6], k=1)[0],
        urges=rng.choice([0, 0, 1, 1, 2]),
        amount=sample_amount(rng), items=rng.randint(1, 6),
        supply=z[4], arrived="否", cancel="否", cancel_reason="—",
        boundary=None,
    )


def set_t0(o, rng, lo=CREATE_LO, hi=CREATE_HI):
    o["t0"] = sample_t0(rng, lo, hi)
    o["P"] = o["t0"] + timedelta(minutes=o["promise"])


def _chain_to_pickup(o, rng, assign_gap=None, dwell=None, dwell_cap=None):
    """t0→t1→t2→t3 公共链路；assign_gap/dwell 可显式指定。"""
    o["t1"] = o["t0"] + timedelta(minutes=assign_gap if assign_gap is not None else rng.randint(2, 9))
    o["rider"] = rid(rng)
    o["t2"] = o["t1"] + timedelta(minutes=rng.randint(3, 9))
    d = dwell if dwell is not None else prep_dwell(o["prep"], rng, cap=dwell_cap)
    o["t3"] = o["t2"] + timedelta(minutes=d)


def _deliver(o, rng, travel=None, sign=None):
    """t3→t4(到达顾客回传)→t5(签收)；返回 (t4,t5)。"""
    tr = travel if travel is not None else rng.randint(15, 45)
    t4 = o["t3"] + timedelta(minutes=tr)
    sg = sign if sign is not None else rng.randint(1, 4)
    t5 = t4 + timedelta(minutes=sg)
    return t4, t5


def build_normal(o, rng, ov=None):
    """正常履约：保证 t5<=P+5。ov 可覆盖 assign_gap/dwell/sign_edge。"""
    ov = ov or {}
    set_t0(o, rng)
    for _try in range(300):
        _chain_to_pickup(o, rng,
                         assign_gap=ov.get("assign_gap"),
                         dwell=ov.get("dwell"),
                         dwell_cap=ov.get("dwell_cap"))
        e1 = imin(o["t3"] - o["t0"])
        need_promise = e1 + 13                     # 取货后至少 travel15+sign1+余量
        if o["promise"] < need_promise:
            bumped = next((p for p in (30, 45, 60) if p >= need_promise), None)
            if bumped is None:
                continue                            # 链条过长，重抽
            o["promise"] = bumped
            o["P"] = o["t0"] + timedelta(minutes=o["promise"])
        deadline = o["P"] + timedelta(minutes=SLA_PROMISE)
        avail = minutes(deadline - o["t3"])
        if avail < 18:
            continue
        if ov.get("sign_edge"):
            # B3：签收恰=承诺+5宽限
            t5 = deadline
            t4 = t5 - timedelta(minutes=2)
            if t4 <= o["t3"]:
                continue
            o["t4"], o["t5"], o["arrived"] = t4, t5, "是"
            return
        travel_hi = min(45, int(avail) - 2)
        if travel_hi < 15:
            continue
        travel = rng.randint(15, travel_hi)
        sign_hi = min(4, int(avail) - travel)
        if sign_hi < 1:
            continue
        t4 = o["t3"] + timedelta(minutes=travel)
        t5 = t4 + timedelta(minutes=rng.randint(1, sign_hi))
        if t5 > deadline:
            continue
        o["t4"], o["t5"], o["arrived"] = t4, t5, "是"
        return
    raise AssertionError(f"normal 订单构造失败 zi={o['zi']} idx={o.get('_idx')}")


def build_unassigned_late(o, rng, ov=None):
    """未分配超时-迟分配：t1-t0>15，之后正常履约（允许下游也超时）。"""
    set_t0(o, rng, CREATE_LO, datetime(2026, 11, 10, 22, 30))
    o["retry"] = rng.choice([1, 2, 2, 3, 3, 4, 5])
    o["urges"] = rng.choice([1, 2, 2, 3, 3, 4])
    gap = 15 + rng.randint(1, 25)
    o["t1"] = o["t0"] + timedelta(minutes=gap)
    o["rider"] = rid(rng)
    o["t2"] = o["t1"] + timedelta(minutes=rng.randint(3, 9))
    o["t3"] = o["t2"] + timedelta(minutes=prep_dwell(o["prep"], rng))
    # 续跑配送，保证 t5<=SNAP
    for _try in range(200):
        t4, t5 = _deliver(o, rng)
        if t5 <= SNAP:
            o["t4"], o["t5"], o["arrived"] = t4, t5, "是"
            return
    # 兜底：缩短配送时长
    t4 = o["t3"] + timedelta(minutes=15)
    t5 = min(t4 + timedelta(minutes=2), SNAP)
    if t4 >= SNAP:
        o["t4"], o["t5"], o["arrived"] = None, None, "否"
        o["t3"] = None
        o["status_hint"] = "stuck"
        return
    o["t4"], o["t5"], o["arrived"] = t4, t5, "是"


def build_unassigned_stuck(o, rng, ov=None):
    """未分配超时-仍未分配：t1~t5 全空，快照时仍待分配。"""
    set_t0(o, rng)
    o["retry"] = rng.choice([3, 3, 4, 4, 5, 6])
    o["urges"] = rng.choice([2, 3, 3, 4, 5])
    # t1..t5 保持 None


def build_dwell_done(o, rng, ov=None):
    """到店滞留-已恢复：t3-t2>10，之后完成配送。"""
    set_t0(o, rng, CREATE_LO, datetime(2026, 11, 10, 21, 30))
    o["retry"] = rng.choice([0, 1, 1, 2])
    o["urges"] = rng.choice([1, 2, 2, 3, 3, 4])
    if o["prep"] == "正常":
        o["prep"] = rng.choice(["备货中", "打包慢", "缺货待补", "缺货待补"])
    _chain_to_pickup(o, rng, assign_gap=rng.randint(2, 9))
    dwell = 10 + rng.randint(1, 20)
    o["t3"] = o["t2"] + timedelta(minutes=dwell)
    for _try in range(200):
        t4, t5 = _deliver(o, rng, travel=rng.randint(15, 40))
        if t5 <= SNAP:
            o["t4"], o["t5"], o["arrived"] = t4, t5, "是"
            return
    raise AssertionError("dwell_done t5>SNAP")


def build_dwell_stuck(o, rng, ov=None):
    """到店滞留-未取货：t2 后一直未取货，快照时仍在店。"""
    set_t0(o, rng, datetime(2026, 11, 10, 18, 0), CREATE_HI)
    o["retry"] = rng.choice([0, 1, 2])
    o["urges"] = rng.choice([2, 3, 3, 4, 5])
    if o["prep"] == "正常":
        o["prep"] = rng.choice(["备货中", "打包慢", "缺货待补"])
    o["t1"] = o["t0"] + timedelta(minutes=rng.randint(2, 9))
    o["rider"] = rid(rng)
    o["t2"] = o["t1"] + timedelta(minutes=rng.randint(3, 9))
    # t3..t5 保持 None；最后位置回传=到店时刻
    o["t4"] = o["t2"]


def build_transit_signed(o, rng, ov=None):
    """配送中超时-迟签收：t5=P+5+e，e 默认1~75；B6 e=46 恰压档位线。"""
    ov = ov or {}
    set_t0(o, rng, CREATE_LO, datetime(2026, 11, 10, 22, 30))
    o["retry"] = rng.choice([0, 1, 1, 2])
    o["urges"] = ov.get("urges", rng.choice([0, 1, 1, 2, 2, 3, 4]))
    _chain_to_pickup(o, rng)
    e = ov.get("excess", rng.randint(1, 75))
    t5 = o["P"] + timedelta(minutes=SLA_PROMISE + e)
    if t5 > SNAP:
        e = max(1, imin(SNAP - o["P"]) - SLA_PROMISE - 1)
        t5 = o["P"] + timedelta(minutes=SLA_PROMISE + e)
    t4 = t5 - timedelta(minutes=rng.randint(1, 4))
    if t4 <= o["t3"] + timedelta(minutes=10):
        t4 = o["t3"] + timedelta(minutes=rng.randint(11, 20))
        t5 = t4 + timedelta(minutes=rng.randint(1, 4))
        if t5 <= o["P"] + timedelta(minutes=SLA_PROMISE):
            t5 = o["P"] + timedelta(minutes=SLA_PROMISE + 1)
            t4 = t5 - timedelta(minutes=2)
    if t4 <= o["t3"]:
        raise AssertionError("transit_signed t4<=t3")
    if t5 > SNAP:
        raise AssertionError("transit_signed t5>SNAP")
    o["t4"], o["t5"], o["arrived"] = t4, t5, "是"


def build_transit_stuck(o, rng, ov=None):
    """配送中超时-在途：t5 空，快照时仍在配送；ping 新鲜/陈旧两种。"""
    set_t0(o, rng, datetime(2026, 11, 10, 21, 30), CREATE_HI)
    o["retry"] = rng.choice([0, 1, 2])
    o["urges"] = rng.choice([1, 1, 2, 2, 3, 4])
    _chain_to_pickup(o, rng)
    fresh = rng.random() < 0.5
    if fresh:
        # 新鲜回传（SNAP-t4<=9，不触发GPS根因）
        t4 = SNAP - timedelta(minutes=rng.randint(2, 9))
        if t4 <= o["t3"]:
            t4 = o["t3"] + timedelta(minutes=rng.randint(15, 40))
    else:
        # 陈旧回传（SNAP-t4>10，GPS/绕路根因）
        t4 = o["t3"] + timedelta(minutes=rng.randint(20, 55))
        if t4 >= SNAP - timedelta(minutes=11):
            t4 = SNAP - timedelta(minutes=rng.randint(12, 40))
        if t4 <= o["t3"]:
            t4 = o["t3"] + timedelta(minutes=20)
    o["t4"] = t4          # t5 保持 None


def build_sign_timeout(o, rng, ov=None):
    """签收超时：已到达顾客(X=是)未签收，SNAP-t4>15。"""
    ov = ov or {}
    set_t0(o, rng, datetime(2026, 11, 10, 20, 30), CREATE_HI)
    o["retry"] = rng.choice([0, 1, 2])
    o["urges"] = ov.get("urges", rng.choice([2, 2, 3, 3, 4, 5]))
    if o["prep"] == "缺货待补":
        o["prep"] = "打包慢"
    _chain_to_pickup(o, rng, dwell_cap=9)
    for _try in range(300):
        if ov.get("tier2"):
            # B9：SNAP-t4-15 ∈ [16,30] → 档位2
            t4 = SNAP - timedelta(minutes=rng.randint(31, 45))
        else:
            t4 = SNAP - timedelta(minutes=rng.randint(16, 120))
        travel = minutes(t4 - o["t3"])
        if 15 <= travel <= 140:
            break
    else:
        raise AssertionError("sign_timeout t4 构造失败")
    o["t4"] = t4
    o["arrived"] = "是"
    # t5 保持 None


def build_cancel(o, rng, ov=None):
    """取消单：异常取消(4类) / 客户主动取消(对照)。ov 指定 reason/amount/urges/stage。"""
    ov = ov or {}
    abnormal = ov.get("abnormal", True)
    reason = ov.get("reason") or (rng.choice(CANCEL_REASONS_ABN) if abnormal else CANCEL_NORM)
    o["cancel"] = "是"
    o["cancel_reason"] = reason
    set_t0(o, rng)
    o["urges"] = ov.get("urges", rng.choice([0, 1, 1, 2, 3]))
    if ov.get("amount") is not None:
        o["amount"] = q2(ov["amount"])
    stage = ov.get("stage")
    if stage is None:
        stage = {"重复下单": "early", "风控拦截": "early", "系统超时取消": "unassigned",
                 "骑手取消": "delivery", "客户主动取消": "any"}[reason]
    if stage == "early":
        o["tc"] = o["t0"] + timedelta(minutes=rng.randint(1 if reason == "风控拦截" else 2,
                                                         5 if reason == "风控拦截" else 8))
    elif stage == "unassigned":
        if rng.random() < 0.6:
            pass                                    # 始终未分配
        else:
            o["t1"] = o["t0"] + timedelta(minutes=rng.randint(16, 30))
            o["rider"] = rid(rng)
        o["tc"] = o["t0"] + timedelta(minutes=rng.randint(25, 50))
    elif stage == "store":
        o["t1"] = o["t0"] + timedelta(minutes=rng.randint(2, 9))
        o["rider"] = rid(rng)
        o["t2"] = o["t1"] + timedelta(minutes=rng.randint(3, 9))
        o["tc"] = o["t2"] + timedelta(minutes=rng.randint(5, 30))
    else:  # delivery：取货后配送途中取消
        _chain_to_pickup(o, rng)
        o["tc"] = o["t3"] + timedelta(minutes=rng.randint(5, 45))
        if rng.random() < 0.3:                     # 已到顾客附近取消
            o["t4"] = o["tc"] - timedelta(minutes=rng.randint(1, 5))
            if o["t4"] <= o["t3"]:
                o["t4"] = o["t3"] + timedelta(minutes=rng.randint(10, 20))
            o["arrived"] = "是"
    # 取消时刻之后的字段必须为空：统一按 tc 截断
    if o["t1"] is not None and o["t1"] >= o["tc"]:
        o["t1"] = o["t2"] = o["t3"] = o["t4"] = o["t5"] = None
        o["rider"] = None
        o["arrived"] = "否"
    if o["t2"] is not None and o["t2"] >= o["tc"]:
        o["t2"] = o["t3"] = o["t4"] = o["t5"] = None
        o["arrived"] = "否"
    if o["t3"] is not None and o["t3"] >= o["tc"]:
        o["t3"] = o["t4"] = o["t5"] = None
        o["arrived"] = "否"
    if o["t4"] is not None and o["t4"] >= o["tc"]:
        o["t4"] = None
        o["arrived"] = "否"


BUILDERS = {
    "normal": build_normal,
    "unassigned_late": build_unassigned_late,
    "unassigned_stuck": build_unassigned_stuck,
    "dwell_done": build_dwell_done,
    "dwell_stuck": build_dwell_stuck,
    "transit_signed": build_transit_signed,
    "transit_stuck": build_transit_stuck,
    "sign_timeout": build_sign_timeout,
    "cancel_abn": lambda o, r, ov=None: build_cancel(o, r, {**(ov or {}), "abnormal": True}),
    "cancel_norm": lambda o, r, ov=None: build_cancel(o, r, {**(ov or {}), "abnormal": False}),
    # 边界判例（独立 builder，参数化）
    "B1_assign15": lambda o, r, ov=None: build_normal(o, r, {"assign_gap": 15}),
    "B2_dwell10": lambda o, r, ov=None: build_normal(o, r, {"dwell": 10}),
    "B3_signedge": lambda o, r, ov=None: build_normal(o, r, {"sign_edge": True}),
    "B4_signedge15": lambda o, r, ov=None: build_sign_edge15(o, r),
    "B6_excess46": lambda o, r, ov=None: build_transit_signed(o, r, {"excess": 46}),
    "B7_cancel199": lambda o, r, ov=None: build_cancel(o, r, {"reason": "骑手取消",
                                                           "amount": "199.00", "urges": 1,
                                                           "stage": "delivery"}),
    "B9_signtier2": lambda o, r, ov=None: build_sign_timeout(o, r, {"tier2": True, "urges": 1}),
}


def build_sign_edge15(o, rng, ov=None):
    """B4：已到顾客未签收，SNAP-t4 恰=15min → 签收超时不触发，归配送中超时。"""
    o["urges"] = rng.choice([1, 2, 3])
    for _try in range(400):
        set_t0(o, rng, datetime(2026, 11, 10, 21, 0), CREATE_HI)
        _chain_to_pickup(o, rng, dwell_cap=9)
        t4 = SNAP - timedelta(minutes=SLA_SIGN)     # 恰 15 分钟
        travel = minutes(t4 - o["t3"])
        if 15 <= travel <= 150:
            o["t4"] = t4
            o["arrived"] = "是"
            return
    raise AssertionError("B4 构造失败")


# ============================================================
# 五、延误判定 / 根因 / 优先级（Python 权威实现，与交付物公式逐格镜像）
# ============================================================
def classify(o):
    """返回 (延误类型, 延误分钟)。判定顺序与交付物公式完全一致。"""
    if o["cancel"] == "是":
        if o["cancel_reason"] != CANCEL_NORM:
            return DL_CANCEL, imin(o["tc"] - o["t0"])
        return DL_NONE, 0
    # 未分配超时：未分配且 SNAP-t0>15，或分配迟滞 t1-t0>15
    if o["t1"] is None:
        if minutes(SNAP - o["t0"]) > SLA_ASSIGN:
            return DL_UNASSIGN, imin(SNAP - o["t0"]) - SLA_ASSIGN
    elif minutes(o["t1"] - o["t0"]) > SLA_ASSIGN:
        return DL_UNASSIGN, imin(o["t1"] - o["t0"]) - SLA_ASSIGN
    # 到店滞留：(取货或快照)-到店 >10
    if o["t2"] is not None:
        ref = o["t3"] if o["t3"] is not None else SNAP
        if minutes(ref - o["t2"]) > SLA_STORE:
            return DL_DWELL, imin(ref - o["t2"]) - SLA_STORE
    # 签收超时：未签收+已到顾客+SNAP-最后回传>15
    if (o["t5"] is None and o["arrived"] == "是" and o["t4"] is not None
            and minutes(SNAP - o["t4"]) > SLA_SIGN):
        return DL_SIGN, imin(SNAP - o["t4"]) - SLA_SIGN
    # 配送中超时：(签收或快照)-承诺 >5
    end_ref = o["t5"] if o["t5"] is not None else SNAP
    if minutes(end_ref - o["P"]) > SLA_PROMISE:
        return DL_TRANSIT, imin(end_ref - o["P"]) - SLA_PROMISE
    return DL_NONE, 0


def delay_tier(delay_min):
    return int(math.ceil(delay_min / 15)) if delay_min > 0 else 0


def root_cause(o, dtype):
    if dtype == DL_NONE:
        return RC["none"]
    if dtype == DL_UNASSIGN:
        if o["retry"] >= 3:
            return RC["assign_sys"]
        if o["supply"] == "告急":
            return RC["assign_cap"]
        if o["supply"] == "紧张":
            return RC["assign_busy"]
        return RC["assign_slow"]
    if dtype == DL_DWELL:
        if o["prep"] == "缺货待补":
            return RC["store_stock"]
        if o["prep"] in ("备货中", "打包慢"):
            return RC["store_pack"]
        return RC["store_hand"]
    if dtype == DL_TRANSIT:
        if o["t5"] is None and o["arrived"] == "是":
            return RC["transit_signslow"]
        if (o["t5"] is None and o["t4"] is not None
                and minutes(SNAP - o["t4"]) > 10):
            return RC["transit_gps"]
        if o["supply"] == "告急":
            return RC["transit_cap"]
        if o["supply"] == "紧张":
            return RC["transit_peak"]
        return RC["transit_traffic"]
    if dtype == DL_SIGN:
        return RC["sign_away"] if o["urges"] >= 3 else RC["sign_link"]
    if dtype == DL_CANCEL:
        return CANCEL_ROOT_MAP[o["cancel_reason"]]
    raise AssertionError(f"未知延误类型 {dtype}")


def priority(o, dtype, tier):
    if dtype == DL_NONE:
        return "—"
    if dtype == DL_CANCEL and o["cancel_reason"] in ("重复下单", "风控拦截"):
        return "P3"
    if (tier >= PRI_P0_TIER
            or (o["urges"] >= PRI_P0_URGE and tier >= 2)
            or (dtype == DL_CANCEL and o["amount"] >= PRI_P0_AMT)
            or (dtype == DL_SIGN and tier >= PRI_P0_SIGN_TIER)):
        return "P0"
    if (tier >= PRI_P1_TIER or o["urges"] >= PRI_P1_URGE or dtype == DL_CANCEL
            or (dtype == DL_DWELL and o["prep"] == "缺货待补")):
        return "P1"
    return "P2"


def derive_status(o):
    if o["cancel"] == "是":
        return "已取消"
    if o["t5"] is not None:
        return "已签收"
    if o["arrived"] == "是":
        return "已到达待签收"
    if o["t3"] is not None:
        return "配送中"
    if o["t2"] is not None:
        return "已到店待取货"
    if o["t1"] is not None:
        return "已派单待到店"
    return "待分配"


def batch_of(t0):
    return int(minutes(t0 - WIN_START) / 15) + 1


# ============================================================
# 六、场景计划与订单生成主循环
# ============================================================
# 边界判例落点：{分区idx: (查找场景, 替换标签, 断言标签)}
BOUNDARY_SPECS = [
    {"zi": 0, "find": "normal", "tag": "B1_assign15", "bid": "B1"},          # SH-01
    {"zi": 5, "find": "normal", "tag": "B2_dwell10", "bid": "B2"},          # HZ-02
    {"zi": 9, "find": "normal", "tag": "B3_signedge", "bid": "B3"},         # NJ-02
    {"zi": 2, "find": "transit_signed", "tag": "B4_signedge15", "bid": "B4"},  # SH-03
    {"zi": 4, "find": "transit_signed", "tag": "B6_excess46", "bid": "B6"}, # HZ-01
    {"zi": 10, "find": "cancel_abn", "tag": "B7_cancel199", "bid": "B7"},   # NJ-03
    {"zi": 3, "find": "sign_timeout", "tag": "B9_signtier2", "bid": "B9"},  # SH-04
]
# B5/B8 仅打标不改场景
BOUNDARY_MARK = [(7, "cancel_norm", "B5"), (8, "unassigned_stuck", "B8")]  # HZ-04 / NJ-01


def zone_plan(zi, z):
    """生成该分区 100 个场景标签（含边界替换），确定性 shuffle。"""
    quotas = ZONE_QUOTAS[z[4]]
    tags = []
    for sc, cnt in quotas.items():
        tags += [sc] * cnt
    tags += ["normal"] * (ORDERS_PER_ZONE - len(tags))
    rng = random.Random(770903 + zi * 131)
    rng.shuffle(tags)
    # 边界替换
    for spec in BOUNDARY_SPECS:
        if spec["zi"] != zi:
            continue
        for i, t in enumerate(tags):
            if t == spec["find"]:
                tags[i] = spec["tag"]
                break
        else:
            raise AssertionError(f"边界场景 {spec['tag']} 在分区{zi}无可替换项")
    return tags


def gen_all_orders():
    orders = []
    for zi, z in enumerate(ZONES):
        tags = zone_plan(zi, z)
        rng = random.Random(880000 + zi * 977)
        for idx, tag in enumerate(tags):
            o = new_order(zi, z, rng)
            o["_idx"] = idx
            BUILDERS[tag](o, rng)
            o["batch"] = batch_of(o["t0"])
            o["status"] = derive_status(o)
            o["delay_type"], o["delay_min"] = classify(o)
            o["tier"] = delay_tier(o["delay_min"])
            o["root"] = root_cause(o, o["delay_type"])
            o["pri"] = priority(o, o["delay_type"], o["tier"])
            o["_tag"] = tag
            orders.append(o)
    # B5/B8 打标（场景不变）
    for zi, find, bid in BOUNDARY_MARK:
        cands = [o for o in orders if o["zi"] == zi and o["_tag"] == find]
        assert cands, f"B标记 {bid} 无候选 zi={zi} {find}"
        cands[0]["boundary"] = bid
    # 边界标签回填
    for spec in BOUNDARY_SPECS:
        for o in orders:
            if o["zi"] == spec["zi"] and o["_tag"] == spec["tag"]:
                o["boundary"] = spec["bid"]
                break
    # 订单号
    for i, o in enumerate(orders, 1):
        o["oid"] = f"ORD-{i:04d}"
    return orders


# ============================================================
# 七、多维归集（分区/门店/类型/根因/优先级/城市/批次）
# ============================================================
def _grp_stats(rows_delayed, n_total):
    return dict(
        n=n_total, nd=len(rows_delayed),
        rate=pct6_ratio(len(rows_delayed), n_total) if n_total else 0.0,
        type_counts={t: sum(1 for o in rows_delayed if o["delay_type"] == t) for t in DELAY_TYPES},
        amount=sum(o["amount"] for o in rows_delayed),
        minutes=sum(o["delay_min"] for o in rows_delayed),
        p0=sum(1 for o in rows_delayed if o["pri"] == "P0"),
        p1=sum(1 for o in rows_delayed if o["pri"] == "P1"),
        p2=sum(1 for o in rows_delayed if o["pri"] == "P2"),
        p3=sum(1 for o in rows_delayed if o["pri"] == "P3"),
        cancel=sum(1 for o in rows_delayed if o["delay_type"] == DL_CANCEL),
        urges=sum(o["urges"] for o in rows_delayed),
    )


def zone_verdict(rate):
    r = D(rate)
    if r > ZONE_RATE_HIGH:
        return "高风险分区"
    if r > ZONE_RATE_MID:
        return "关注分区"
    return "正常分区"


def store_verdict(rate):
    r = D(rate)
    if r > STORE_RATE_HIGH:
        return "高延误门店"
    if r > STORE_RATE_MID:
        return "关注门店"
    return "正常门店"


def aggregate_orders(orders):
    A = {"orders": orders}
    A["delayed"] = [o for o in orders if o["delay_type"] != DL_NONE]
    A["n_orders"] = len(orders)
    A["n_delayed"] = len(A["delayed"])
    A["delay_rate"] = pct6_ratio(A["n_delayed"], A["n_orders"])
    A["by_type"] = Counter(o["delay_type"] for o in A["delayed"])
    A["by_root"] = Counter(o["root"] for o in A["delayed"])
    A["by_pri"] = Counter(o["pri"] for o in A["delayed"])
    A["delayed_amount"] = sum(o["amount"] for o in A["delayed"])
    A["delayed_minutes"] = sum(o["delay_min"] for o in A["delayed"])
    A["p0_n"] = A["by_pri"].get("P0", 0)
    A["p1_n"] = A["by_pri"].get("P1", 0)
    A["p2_n"] = A["by_pri"].get("P2", 0)
    A["p3_n"] = A["by_pri"].get("P3", 0)
    A["cancel_n"] = A["by_type"].get(DL_CANCEL, 0)
    # 分区
    A["zone"] = {}
    for z in ZONES:
        zc = z[0]
        zo = [o for o in orders if o["zone"] == zc]
        zd = [o for o in zo if o["delay_type"] != DL_NONE]
        st = _grp_stats(zd, len(zo))
        st.update(code=zc, name=z[1], city=z[2], supply=z[4], riders=z[3],
                  verdict=zone_verdict(st["rate"]))
        A["zone"][zc] = st
    # 门店
    A["store"] = {}
    for s in STORES:
        sc = s["code"]
        so = [o for o in orders if o["store_code"] == sc]
        sd = [o for o in so if o["delay_type"] != DL_NONE]
        st = _grp_stats(sd, len(so))
        st.update(code=sc, name=s["name"], zone=s["zone"], city=s["city"],
                  fmt=s["format"], verdict=store_verdict(st["rate"]))
        A["store"][sc] = st
    # 城市
    A["city"] = {}
    for c in CITIES:
        co = [o for o in orders if o["city"] == c]
        cd = [o for o in co if o["delay_type"] != DL_NONE]
        A["city"][c] = _grp_stats(cd, len(co))
    # 批次
    A["batch_delayed"] = Counter(o["batch"] for o in A["delayed"])
    A["batch_all"] = Counter(o["batch"] for o in orders)
    A["batch_covered"] = len(A["batch_all"])
    # 闭合六指标
    A["metrics"] = {
        "延误订单数": A["n_delayed"],
        "延误金额合计": A["delayed_amount"],
        "延误分钟合计": A["delayed_minutes"],
        "P0订单数": A["p0_n"],
        "P1订单数": A["p1_n"],
        "异常取消订单数": A["cancel_n"],
    }
    # 高风险统计
    A["zone_high"] = sum(1 for z in A["zone"].values() if z["verdict"] == "高风险分区")
    A["zone_mid"] = sum(1 for z in A["zone"].values() if z["verdict"] == "关注分区")
    A["zone_ok"] = sum(1 for z in A["zone"].values() if z["verdict"] == "正常分区")
    A["store_high"] = sum(1 for s in A["store"].values() if s["verdict"] == "高延误门店")
    A["store_mid"] = sum(1 for s in A["store"].values() if s["verdict"] == "关注门店")
    A["store_ok"] = sum(1 for s in A["store"].values() if s["verdict"] == "正常门店")
    A["root_kinds"] = len(A["by_root"])
    # 峰值批次
    if A["batch_delayed"]:
        top = A["batch_delayed"].most_common(5)
        A["peak_batch"] = top[0][0]
        A["peak_batch_n"] = top[0][1]
    return A


def check_invariants(orders, A):
    """生成后不变量断言（语义自洽）。"""
    errs = []
    for o in orders:
        # 时间戳一致性
        ts = [o["t0"], o["t1"], o["t2"], o["t3"], o["t4"], o["t5"]]
        ts = [t for t in ts if t is not None]
        if any(t < WIN_START or t > SNAP + timedelta(hours=2) for t in ts):
            errs.append(f"{o['oid']} 时间戳越界")
        # 顺序 t0<=t1<=t2<=t3<=t4<=t5<=SNAP
        order_ts = [("t0", o["t0"]), ("t1", o["t1"]), ("t2", o["t2"]),
                    ("t3", o["t3"]), ("t4", o["t4"]), ("t5", o["t5"])]
        prev = None
        for name, t in order_ts:
            if t is None:
                continue
            if prev is not None and t < prev:
                errs.append(f"{o['oid']} {name} 时间倒挂")
            prev = t
        if o["t5"] is not None and o["t5"] > SNAP:
            errs.append(f"{o['oid']} 签收晚于快照")
        if o["t4"] is not None and o["t4"] > SNAP:
            errs.append(f"{o['oid']} 回传晚于快照")
        # P=t0+promise
        if o["P"] != o["t0"] + timedelta(minutes=o["promise"]):
            errs.append(f"{o['oid']} 承诺时间不符")
        # 批次号
        if not (1 <= o["batch"] <= 96):
            errs.append(f"{o['oid']} 批次越界 {o['batch']}")
        # 已到顾客必有回传
        if o["arrived"] == "是" and o["t4"] is None:
            errs.append(f"{o['oid']} 到达顾客但无回传")
        # 取消单后无后续时间戳（tc 之后的字段应空）——由构造保证，此处抽查 t5
        if o["cancel"] == "是" and o["t5"] is not None:
            errs.append(f"{o['oid']} 取消单却有签收")
        # 延误类型合法
        if o["delay_type"] not in DELAY_TYPES_ALL:
            errs.append(f"{o['oid']} 非法延误类型 {o['delay_type']}")
        if o["delay_type"] == DL_NONE and o["delay_min"] != 0:
            errs.append(f"{o['oid']} 无延误但有分钟")
        if o["delay_type"] != DL_NONE and o["delay_min"] <= 0:
            errs.append(f"{o['oid']} 延误但分钟<=0")
        if o["pri"] not in PRIORITIES + ["—"]:
            errs.append(f"{o['oid']} 非法优先级 {o['pri']}")
    return errs


# ============================================================
# 八、附件 01-05（输入事实与规范，不含延误结论）
# ============================================================
def build_att01():
    """附件01 即时配送延误监控任务总账：窗口/快照/分区/门店/任务安排。"""
    path = os.path.join(ATT, "附件01_即时配送延误监控任务总账.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "监控任务总账"
    rows = [
        ("监控对象", f"{ENTITY}常规日配即时配送订单（上海/杭州/南京3城12分区）"),
        ("监控日", "2026-11-10（周二，常规日配日）"),
        ("监控窗口", "2026-11-10 00:00:00 ~ 2026-11-11 00:00:00（96个15分钟扫描批次）"),
        ("订单创建时段", "2026-11-10 07:00 ~ 23:00"),
        ("判定快照时刻", "2026-11-11 01:00:00（窗口关闭后统一判定，在途单按快照截断）"),
        ("分区数量", "12 个（上海4/杭州4/南京4）"),
        ("门店数量", f"{N_STORES} 家"),
        ("订单总量", f"{N_ORDERS} 单（每分区 {ORDERS_PER_ZONE} 单）"),
        ("识别延误类型", "未分配超时 / 到店滞留 / 配送中超时 / 签收超时 / 异常取消"),
        ("输出层级", "订单级 / 门店级 / 分区级 三级延误清单 + 根因分类 + 处置优先级"),
        ("判定阈值来源", "附件02 SLA与阈值规范、附件05 根因与优先级规范"),
        ("数据截止", "全部时间戳精确到分钟；金额单位人民币元"),
        ("复核要求", "订单数=门店合计=分区合计；延误清单五类计数闭合；金额勾稽差=0"),
        ("责任部门", "即时配送调度监控组 / 分区运营 / 门店运营 / 客服履约"),
        ("关联专项", "与 T5 暴雨事件驱动专项区隔：本题为常规日配全量监控，不做天气豁免与应急四清单"),
    ]
    write_table(ws, 1, ["项目", "内容"], rows,
                widths=[16, 90], title="即时配送延误监控任务总账")
    ws2 = wb.create_sheet("分区清单")
    zrows = []
    for z in ZONES:
        zc = z[0]
        zrows.append((zc, z[1], z[2], z[3], z[4], ZONE_STORE_COUNT[zc], ORDERS_PER_ZONE))
    write_table(ws2, 1, ["分区编码", "分区名称", "所属城市", "骑手在岗数", "运力状态", "门店数", "日订单目标"],
                zrows, widths=[10, 16, 8, 10, 10, 8, 10],
                title="监控分区清单（12个）",
                notes=["运力状态为分区级快照属性：充足/紧张/告急，作为未分配超时与配送中超时根因判定输入。"])
    ws3 = wb.create_sheet("门店清单")
    srows = [(s["code"], s["name"], s["zone"], s["city"], s["format"]) for s in STORES]
    write_table(ws3, 1, ["门店编码", "门店名称", "所属分区", "所属城市", "门店业态"],
                srows, widths=[12, 34, 10, 8, 12], title="监控门店清单",
                notes=[f"共 {N_STORES} 家门店；订单按门店归属分区，门店备货状态见订单台账。"])
    wb.save(path)
    return path


def build_att02():
    """附件02 延误判定SLA与阈值规范。"""
    path = os.path.join(ATT, "附件02_延误判定SLA与阈值规范.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SLA阈值"
    rows = [
        ("SLA-01 分配时效", "订单创建→骑手分配", f"{SLA_ASSIGN} 分钟", "严格大于才判未分配超时；恰=15判正常"),
        ("SLA-02 到店取货", "骑手到店→完成取货", f"{SLA_STORE} 分钟", "严格大于才判到店滞留；恰=10判正常"),
        ("SLA-03 承诺送达", "取货→签收 vs 承诺送达时间", f"承诺+{SLA_PROMISE} 分钟宽限", "超过承诺+5判配送中超时；恰=+5判正常"),
        ("SLA-04 签收确认", "到达顾客位置→签收确认", f"{SLA_SIGN} 分钟", "严格大于才判签收超时；恰=15判正常"),
        ("SLA-05 异常取消", "取消标记=异常取消", "下单至取消分钟数", "骑手取消/系统超时取消/重复下单/风控拦截；客户主动取消不计延误"),
    ]
    write_table(ws, 1, ["规则编号", "环节", "阈值", "判定口径"], rows,
                widths=[18, 30, 26, 46], title="即时配送延误判定 SLA 阈值规范",
                notes=["所有阈值严格大于才触发；恰压线一律判正常。判定基准=快照时刻，未完成环节按快照截断。"])
    ws2 = wb.create_sheet("延误类型判定规则")
    rows2 = [
        ("1", DL_UNASSIGN, "骑手分配超时：创建后超过15分钟未分配，或分配迟滞超过15分钟", "管线第1环"),
        ("2", DL_DWELL, "骑手到店后超过10分钟未取货（含快照时仍在店）", "管线第2环"),
        ("3", DL_SIGN, "已到达顾客位置但签收确认超15分钟未完成", "管线末端签收环"),
        ("4", DL_TRANSIT, "取货后未按承诺送达+5分钟宽限完成签收（含在途、迟签）", "承诺时效兜底"),
        ("5", DL_CANCEL, "异常取消：骑手取消/系统超时取消/重复下单/风控拦截", "取消优先"),
        ("—", DL_NONE, "以上均不触发，或客户主动取消", "无延误"),
    ]
    write_table(ws2, 1, ["优先级", "延误类型", "判定定义", "管线位置"], rows2,
                widths=[8, 14, 60, 18], title="延误类型判定规则（按序取首个触发）",
                notes=["判定顺序：异常取消→未分配超时→到店滞留→签收超时→配送中超时→无延误。"
                       "同一订单只取一个主延误类型，其余环节超时不重复计列。"])
    ws3 = wb.create_sheet("延误分钟与档位口径")
    rows3 = [
        (DL_UNASSIGN, "未分配仍未分配：(快照-创建)-15；迟分配：(分配-创建)-15", "分钟"),
        (DL_DWELL, "(取货或快照-到店)-10", "分钟"),
        (DL_SIGN, "(快照-最后位置回传)-15", "分钟"),
        (DL_TRANSIT, "(签收或快照-承诺送达)-5", "分钟"),
        (DL_CANCEL, "取消时间-创建时间（下单至取消滞留分钟）", "分钟"),
    ]
    write_table(ws3, 1, ["延误类型", "延误分钟口径", "单位"], rows3,
                widths=[14, 70, 8], title="延误分钟计算口径",
                notes=["延误档位 = 向上取整(延误分钟/15)，即15分钟粒度档位数；延误分钟<=0记0档。"])
    ws4 = wb.create_sheet("处置优先级判定")
    rows4 = [
        ("P0", "立即处置", "延误档位>=4（超阈值>=46分钟）；或催单>=3且档位>=2；或异常取消且实付>=199元；或签收超时且档位>=3", "即时调度/门店/客服三方联动，30分钟内响应"),
        ("P1", "优先处置", "延误档位>=2（16~45分钟）；或催单>=2；或异常取消（未达P0）；或到店滞留且门店备货=缺货待补", "2小时内完成根因处置并回访"),
        ("P2", "常规处置", "档位=1（1~15分钟）且催单<2，非异常取消/缺货滞留", "当日内归档并纳入门店备货/派单复盘"),
        ("P3", "观察归档", "异常取消且原因=重复下单或风控拦截（无需履约恢复）", "归档观察，不计入履约延误处置"),
        ("—", "无需处置", "无延误订单", "不输出到延误清单"),
    ]
    write_table(ws4, 1, ["优先级", "处置级别", "判定条件", "处置时限与动作"], rows4,
                widths=[8, 12, 70, 40], title="处置优先级判定规则（P3先判，再P0→P1→P2）",
                notes=["判定顺序：先P3（重复下单/风控取消），再P0，P1，余者P2；无延误记—。"])
    wb.save(path)
    return path


def build_att03(orders):
    """附件03 即时订单履约时间戳台账：全部订单原始字段（不含延误结论）。"""
    path = os.path.join(ATT, "附件03_即时订单履约时间戳台账.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "订单台账"
    headers = ["订单号", "城市", "分区编码", "分区名称", "门店编码", "门店名称",
               "创建时间", "承诺送达时间", "骑手分配时间", "到店时间", "取货时间",
               "最后位置回传时间", "签收时间", "扫描批次号", "催单次数", "门店备货状态",
               "取消标记", "取消原因", "取消时间", "实付金额", "骑手编号",
               "派单重试次数", "分区运力状态", "是否到达顾客", "当前履约状态"]
    rows = []
    for o in orders:
        rows.append((o["oid"], o["city"], o["zone"], o["zname"], o["store_code"], o["store_name"],
                     o["t0"], o["P"], o["t1"], o["t2"], o["t3"], o["t4"], o["t5"],
                     o["batch"], o["urges"], o["prep"], o["cancel"], o["cancel_reason"],
                     o["tc"], o["amount"], o["rider"], o["retry"], o["supply"],
                     o["arrived"], o["status"]))
    fmts = {7: DT_FMT, 8: DT_FMT, 9: DT_FMT, 10: DT_FMT, 11: DT_FMT, 12: DT_FMT,
            13: DT_FMT, 19: DT_FMT, 20: NUM2_FMT}
    write_table(ws, 1, headers, rows, fmts=fmts,
                widths=[10, 6, 9, 14, 11, 30, 17, 17, 17, 17, 17, 17, 17, 9, 8, 10, 8, 12, 17, 10, 10, 9, 11, 11, 12],
                title="即时订单履约时间戳台账（监控窗口全量订单）",
                notes=["时间戳精确到分钟，空值=该环节未发生；扫描批次号=创建时刻所在15分钟批次(1-96)。",
                       "本表为输入事实台账，不含延误判定结论；延误识别见交付物监控底稿。"])
    ws2 = wb.create_sheet("字段口径")
    frows = [
        ("创建时间 t0", "顾客下单时刻"), ("承诺送达时间 P", "t0+承诺时效(30/45/60分钟)"),
        ("骑手分配时间 t1", "系统派单成功时刻，空=未分配"),
        ("到店时间 t2", "骑手到达门店取货点时刻"), ("取货时间 t3", "骑手完成取货时刻"),
        ("最后位置回传 t4", "骑手最后一次GPS回传；到顾客处=到达回传"),
        ("签收时间 t5", "顾客签收确认时刻"), ("催单次数", "顾客催单累计次数"),
        ("门店备货状态", "正常/备货中/打包慢/缺货待补"),
        ("取消标记/原因", "是否取消及细分原因"), ("是否到达顾客", "骑手回传是否到达收货地址"),
        ("当前履约状态", "待分配/已派单待到店/已到店待取货/配送中/已到达待签收/已签收/已取消"),
    ]
    write_table(ws2, 1, ["字段", "口径说明"], frows, widths=[20, 70], title="字段口径")
    wb.save(path)
    return path


def build_att04():
    """附件04 分区与门店运力备货快照。"""
    path = os.path.join(ATT, "附件04_分区门店运力备货快照.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分区运力快照"
    zrows = []
    for z in ZONES:
        zc = z[0]
        peak = "午晚高峰" if zc in ("SH-02", "HZ-03", "SH-03", "NJ-01") else "全天均衡"
        zrows.append((zc, z[1], z[2], z[3], z[4], ZONE_STORE_COUNT[zc], ORDERS_PER_ZONE,
                      {"充足": "30/45/60混合", "紧张": "30/45为主", "告急": "45/60为主"}[z[4]], peak))
    write_table(ws, 1, ["分区编码", "分区名称", "城市", "骑手在岗数", "运力状态", "门店数", "日订单目标", "主力时效", "高峰特征"],
                zrows, widths=[10, 16, 8, 10, 10, 8, 10, 16, 12], title="分区运力快照（12个）",
                notes=["运力状态：充足=供需匹配；紧张=高峰供需缺口；告急=持续性运力不足。",
                       "骑手在岗数为快照时点在线可接单骑手数。"])
    ws2 = wb.create_sheet("门店备货能力")
    srows = []
    for s in STORES:
        cap = {"旗舰店": "A级", "母婴集合店": "A级", "社区店": "B级", "便利店": "B级"}[s["format"]]
        emergency = "是" if s["format"] in ("旗舰店", "母婴集合店") else "否"
        srows.append((s["code"], s["name"], s["zone"], s["city"], s["format"], cap, emergency))
    write_table(ws2, 1, ["门店编码", "门店名称", "分区", "城市", "业态", "备货能力等级", "应急商品支持"],
                srows, widths=[12, 34, 10, 8, 12, 12, 14], title="门店备货能力快照",
                notes=["备货能力等级影响到店取货时效；应急商品支持=能否履约母婴应急品类。"])
    wb.save(path)
    return path


def build_att05():
    """附件05 延误根因分类与处置路由规范。"""
    path = os.path.join(ATT, "附件05_延误根因分类与处置路由规范.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "延误类型定义"
    rows = [
        (DL_UNASSIGN, "骑手分配超时", "创建后15分钟未分配，或分配迟滞>15分钟", "派单组/分区运力", "重新派单、运力调度"),
        (DL_DWELL, "到店滞留", "到店后10分钟未取货（含快照仍在店）", "门店运营/履约", "催取货、备货核查"),
        (DL_TRANSIT, "配送中超时", "取货后未按承诺+5分钟宽限签收（含在途/迟签）", "配送调度/骑手", "改派、路径优化、安抚"),
        (DL_SIGN, "签收超时", "到达顾客后15分钟未完成签收确认", "客服/顾客", "签收确认、联系顾客"),
        (DL_CANCEL, "异常取消", "骑手/系统/重复/风控取消（客户主动取消除外）", "客服/风控", "取消归因、补偿、风控复核"),
    ]
    write_table(ws, 1, ["延误类型", "类型名称", "判定口径", "责任归口", "处置路由"], rows,
                widths=[14, 14, 50, 18, 30], title="五类延误定义与处置路由",
                notes=["每单只取一个主延误类型（按判定优先级），处置路由对应责任归口。"])
    ws2 = wb.create_sheet("根因分类规则")
    rows2 = [
        (DL_UNASSIGN, "派单系统异常重试", "派单重试次数>=3"),
        (DL_UNASSIGN, "分区运力供给不足", "分区运力=告急（且重试<3）"),
        (DL_UNASSIGN, "运力紧张抢单延迟", "分区运力=紧张（且重试<3）"),
        (DL_UNASSIGN, "骑手响应慢", "分区运力=充足（且重试<3）"),
        (DL_DWELL, "门店缺货备货不足", "门店备货状态=缺货待补"),
        (DL_DWELL, "门店备货打包慢", "门店备货状态=备货中或打包慢"),
        (DL_DWELL, "到店取货交接拥堵", "门店备货状态=正常"),
        (DL_TRANSIT, "顾客签收确认偏慢", "未签收且已到顾客(X=是)"),
        (DL_TRANSIT, "定位回传中断疑似绕路", "在途且最后回传距快照>10分钟"),
        (DL_TRANSIT, "运力不足配送超时", "分区运力=告急（非上述两类）"),
        (DL_TRANSIT, "高峰运力紧张配送超时", "分区运力=紧张（非上述两类）"),
        (DL_TRANSIT, "交通拥堵配送路径异常", "分区运力=充足（非上述两类）"),
        (DL_SIGN, "顾客不在线签收延迟", "催单次数>=3"),
        (DL_SIGN, "签收链路确认延迟", "催单次数<3"),
        (DL_CANCEL, "骑手途中放弃配送", "取消原因=骑手取消"),
        (DL_CANCEL, "系统超时自动取消", "取消原因=系统超时取消"),
        (DL_CANCEL, "重复下单取消", "取消原因=重复下单"),
        (DL_CANCEL, "风控异常取消", "取消原因=风控拦截"),
        (DL_NONE, "—（无需根因）", "无延误订单"),
    ]
    write_table(ws2, 1, ["延误类型", "根因分类", "触发条件"], rows2,
                widths=[14, 24, 60], title="根因分类判定规则",
                notes=["根因按延误类型与订单字段逐级判定；配送中超时先判签收偏慢/回传中断，再判运力/拥堵。"])
    ws3 = wb.create_sheet("处置优先级判定")
    rows3 = [
        ("P0", "立即处置", "档位>=4；或催单>=3且档位>=2；或异常取消且实付>=199元；或签收超时且档位>=3", "30分钟响应"),
        ("P1", "优先处置", "档位>=2；或催单>=2；或异常取消；或到店滞留且缺货待补", "2小时处置"),
        ("P2", "常规处置", "档位=1且催单<2，非异常取消/缺货滞留", "当日归档"),
        ("P3", "观察归档", "异常取消且原因=重复下单/风控拦截", "归档观察"),
        ("—", "无需处置", "无延误", "不输出"),
    ]
    write_table(ws3, 1, ["优先级", "级别", "判定条件", "时限"], rows3,
                widths=[8, 12, 66, 14], title="处置优先级判定（先P3再P0→P1→P2）")
    ws4 = wb.create_sheet("归集闭合口径")
    rows4 = [
        ("延误订单数", "订单级延误单数=门店级合计=分区级合计=类型级合计=根因级合计=优先级级合计"),
        ("延误金额合计", "延误订单实付金额合计，各层级一致"),
        ("延误分钟合计", "各延误订单延误分钟合计，各层级一致"),
        ("P0订单数", "P0处置订单数，各层级一致"),
        ("P1订单数", "P1处置订单数，各层级一致"),
        ("异常取消订单数", "异常取消类延误单数，各层级一致"),
    ]
    write_table(ws4, 1, ["闭合指标", "口径"], rows4, widths=[16, 90], title="归集闭合校验口径",
                notes=["六项指标在订单明细/门店/分区/类型/根因/优先级六层级必须勾稽一致，差异=0。"])
    ws5 = wb.create_sheet("异常分级判定")
    rows5 = [
        ("分区延误率", ">12% 高风险分区；>7% 关注分区；否则正常分区", "恰=7%判正常，恰=12%判关注"),
        ("门店延误率", ">15% 高延误门店；>10% 关注门店；否则正常门店", "按门店订单数为分母"),
        ("延误率分母", "分区/门店当日全部订单数（含无延误）", "延误率=延误订单数/订单总数"),
        ("恰压线口径", "所有SLA与分级阈值严格大于才升档", "恰=阈值判低一级"),
        ("15分钟粒度", "延误档位=ceil(延误分钟/15)", "对应15分钟扫描粒度"),
    ]
    write_table(ws5, 1, ["判定项", "阈值规则", "备注"], rows5, widths=[16, 60, 40], title="异常分级判定阈值")
    wb.save(path)
    return path


def build_attachments(orders):
    paths = [build_att01(), build_att02(), build_att03(orders),
             build_att04(), build_att05()]
    return paths
# ============================================================
# 九、交付物监控底稿（真实公式 + OOXML 缓存）
# ============================================================
S_SUM = "监控结论总览"
S_ZONE = "分区延误监控"
S_STORE = "门店延误汇总"
S_DET = "订单延误明细"
S_TYPE = "延误类型分布"
S_ROOT = "根因分类统计"
S_PRI = "处置优先级分布"
S_CLOSE = "归集闭合校验"
S_REPORT = "延误监控报告与建议"
# meta 表共9行(行3-11)，判定快照时刻为第4项 → B6
SNAP_REF = f"'{S_SUM}'!$B$6"
DET_LAST = 3 + N_ORDERS                      # 明细最后数据行 = 1203
DET = {
    "rng": lambda col: f"'{S_DET}'!${col}$4:${col}${DET_LAST}",
}
def _rng(col):
    return f"'{S_DET}'!${col}$4:${col}${DET_LAST}"
# 明细列号：A订单号 B城市 C分区 D分区名 E门店 F门店名 G创建 H承诺 I分配 J到店 K取货
#           L回传 M签收 N批次 O催单 P备货 Q取消 R原因 S取消时间 T金额 U骑手 V重试
#           W运力 X到达 Y类型 Z是否延误 AA分钟 AB档位 AC根因 AD优先级 AE状态
F_BATCH = "=INT(ROUND((G{r}-DATE(2026,11,10))*96,4))+1"
F_DTYPE = ("=IF(Q{r}=\"是\",IF(R{r}<>\"客户主动取消\",\"异常取消\",\"无延误\"),"
           "IF(OR(AND(I{r}=\"\",ROUND(({s}-G{r})*1440,0)>15),ROUND((I{r}-G{r})*1440,0)>15),"
           "\"未分配超时\",IF(AND(J{r}<>\"\",ROUND((IF(K{r}=\"\",{s},K{r})-J{r})*1440,0)>10),"
           "\"到店滞留\",IF(AND(M{r}=\"\",X{r}=\"是\",ROUND(({s}-L{r})*1440,0)>15),"
           "\"签收超时\",IF(ROUND((IF(M{r}=\"\",{s},M{r})-H{r})*1440,0)>5,"
           "\"配送中超时\",\"无延误\")))))").replace("{s}", SNAP_REF)
F_ISDELAY = "=IF(Y{r}=\"无延误\",\"否\",\"是\")"
F_DMIN = ("=IF(Y{r}=\"未分配超时\",IF(I{r}=\"\",ROUND(({s}-G{r})*1440,0)-15,"
          "ROUND((I{r}-G{r})*1440,0)-15),IF(Y{r}=\"到店滞留\","
          "ROUND((IF(K{r}=\"\",{s},K{r})-J{r})*1440,0)-10,IF(Y{r}=\"签收超时\","
          "ROUND(({s}-L{r})*1440,0)-15,IF(Y{r}=\"配送中超时\","
          "ROUND((IF(M{r}=\"\",{s},M{r})-H{r})*1440,0)-5,IF(Y{r}=\"异常取消\","
          "ROUND((S{r}-G{r})*1440,0),0)))))").replace("{s}", SNAP_REF)
F_TIER = "=IF(AA{r}>0,CEILING(AA{r}/15,1),0)"
F_ROOT = ("=IF(Y{r}=\"未分配超时\",IF(V{r}>=3,\"派单系统异常重试\",IF(W{r}=\"告急\",\"分区运力供给不足\","
          "IF(W{r}=\"紧张\",\"运力紧张抢单延迟\",\"骑手响应慢\"))),"
          "IF(Y{r}=\"到店滞留\",IF(P{r}=\"缺货待补\",\"门店缺货备货不足\","
          "IF(OR(P{r}=\"备货中\",P{r}=\"打包慢\"),\"门店备货打包慢\",\"到店取货交接拥堵\")),"
          "IF(Y{r}=\"配送中超时\",IF(AND(M{r}=\"\",X{r}=\"是\"),\"顾客签收确认偏慢\","
          "IF(AND(M{r}=\"\",L{r}<>\"\",ROUND(({s}-L{r})*1440,0)>10),\"定位回传中断疑似绕路\","
          "IF(W{r}=\"告急\",\"运力不足配送超时\",IF(W{r}=\"紧张\",\"高峰运力紧张配送超时\","
          "\"交通拥堵配送路径异常\")))),"
          "IF(Y{r}=\"签收超时\",IF(O{r}>=3,\"顾客不在线签收延迟\",\"签收链路确认延迟\"),"
          "IF(Y{r}=\"异常取消\",IF(R{r}=\"骑手取消\",\"骑手途中放弃配送\","
          "IF(R{r}=\"系统超时取消\",\"系统超时自动取消\",IF(R{r}=\"重复下单\",\"重复下单取消\","
          "\"风控异常取消\"))),\"—\")))))").replace("{s}", SNAP_REF)
F_PRI = ("=IF(Y{r}=\"无延误\",\"—\",IF(AND(Y{r}=\"异常取消\",OR(R{r}=\"重复下单\",R{r}=\"风控拦截\")),"
         "\"P3\",IF(OR(AB{r}>=4,AND(O{r}>=3,AB{r}>=2),AND(Y{r}=\"异常取消\",T{r}>=199),"
         "AND(Y{r}=\"签收超时\",AB{r}>=3)),\"P0\",IF(OR(AB{r}>=2,O{r}>=2,Y{r}=\"异常取消\","
         "AND(Y{r}=\"到店滞留\",P{r}=\"缺货待补\")),\"P1\",\"P2\"))))")

DET_HEADERS = ["订单号", "城市", "分区编码", "分区名称", "门店编码", "门店名称",
               "创建时间", "承诺送达时间", "骑手分配时间", "到店时间", "取货时间",
               "最后位置回传时间", "签收时间", "扫描批次号", "催单次数", "门店备货状态",
               "取消标记", "取消原因", "取消时间", "实付金额", "骑手编号",
               "派单重试次数", "分区运力状态", "是否到达顾客", "延误类型", "是否延误",
               "延误分钟", "延误档位", "根因分类", "处置优先级", "当前履约状态"]
DET_FMTS = {7: DT_FMT, 8: DT_FMT, 9: DT_FMT, 10: DT_FMT, 11: DT_FMT, 12: DT_FMT,
            13: DT_FMT, 14: INT_FMT, 15: INT_FMT, 19: DT_FMT, 20: NUM2_FMT,
            22: INT_FMT, 27: INT_FMT, 28: INT_FMT}
DET_WIDTHS = [10, 6, 9, 14, 11, 30, 17, 17, 17, 17, 17, 17, 17, 9, 8, 10, 8, 12,
              17, 10, 10, 9, 11, 9, 12, 9, 10, 9, 20, 10, 12]


def _det_row_vals(o, r):
    """返回明细行各列 (公式或值)。"""
    return [
        o["oid"], o["city"], o["zone"], o["zname"], o["store_code"], o["store_name"],
        o["t0"], o["P"], o["t1"], o["t2"], o["t3"], o["t4"], o["t5"],
        (F_BATCH.format(r=r), o["batch"]),
        o["urges"], o["prep"], o["cancel"], o["cancel_reason"], o["tc"],
        o["amount"], o["rider"], o["retry"], o["supply"], o["arrived"],
        (F_DTYPE.format(r=r), o["delay_type"]),
        (F_ISDELAY.format(r=r), "是" if o["delay_type"] != DL_NONE else "否"),
        (F_DMIN.format(r=r), o["delay_min"]),
        (F_TIER.format(r=r), o["tier"]),
        (F_ROOT.format(r=r), o["root"]),
        (F_PRI.format(r=r), o["pri"]),
        o["status"],
    ]


def build_sheet_sum(A):
    ws = wb.create_sheet(S_SUM)
    ws.cell(row=1, column=1, value=f"{ENTITY}即时配送延误识别监控底稿（常规日配）").font = TITLE_FONT
    ws.merge_cells("A1:F1")
    meta = [
        ("监控日", "2026-11-10（周二，常规日配日）"),
        ("监控窗口", "2026-11-10 00:00:00 ~ 2026-11-11 00:00:00（96个15分钟扫描批次）"),
        ("订单创建时段", "2026-11-10 07:00 ~ 23:00"),
        ("判定快照时刻", SNAP),
        ("判定基准", "快照时刻统一判定，在途/未完成环节按快照截断"),
        ("覆盖范围", f"上海/杭州/南京 3城 12分区 {N_STORES}门店"),
        ("识别类型", "未分配超时/到店滞留/配送中超时/签收超时/异常取消"),
        ("处置分级", "P0立即/P1优先/P2常规/P3观察；分区分级>12%高风险>7%关注"),
        ("归集要求", "订单=门店=分区=类型=根因=优先级 六层六指标勾稽差=0"),
    ]
    r = 3
    for k, v in meta:
        put(ws, r, 1, k, bold=True)
        if isinstance(v, datetime):
            put(ws, r, 2, v, fmt=DT_FMT)
        else:
            put(ws, r, 2, v)
        r += 1
    # B6 必须是 SNAP —— meta 第4项「判定快照时刻」落在第6行
    assert ws.cell(row=6, column=2).value == SNAP
    # KPI 表
    kpi_start = r + 1
    put(ws, kpi_start, 1, "核心监控指标", bold=True, fill=HDR_FILL)
    put(ws, kpi_start, 2, "数值", bold=True, fill=HDR_FILL)
    put(ws, kpi_start, 3, "口径", bold=True, fill=HDR_FILL)
    kpis = [
        ("订单总数", (f"=COUNTA('{S_DET}'!$A$4:$A${DET_LAST})", A["n_orders"]), "监控窗口全部订单"),
        ("扫描批次数", ("=96", N_SLOTS), "15分钟粒度，1-96批"),
        ("延误订单数", (f"=COUNTIF('{S_DET}'!$Z$4:$Z${DET_LAST},\"是\")", A["n_delayed"]), "五类延误合计"),
        ("延误率", (f"=IF(B{kpi_start+1}=0,0,B{kpi_start+3}/B{kpi_start+1})", A["delay_rate"]), "延误订单数/订单总数"),
        ("未分配超时数", (f"=COUNTIF('{S_DET}'!$Y$4:$Y${DET_LAST},\"未分配超时\")", A["by_type"].get(DL_UNASSIGN, 0)), ""),
        ("到店滞留数", (f"=COUNTIF('{S_DET}'!$Y$4:$Y${DET_LAST},\"到店滞留\")", A["by_type"].get(DL_DWELL, 0)), ""),
        ("配送中超时数", (f"=COUNTIF('{S_DET}'!$Y$4:$Y${DET_LAST},\"配送中超时\")", A["by_type"].get(DL_TRANSIT, 0)), ""),
        ("签收超时数", (f"=COUNTIF('{S_DET}'!$Y$4:$Y${DET_LAST},\"签收超时\")", A["by_type"].get(DL_SIGN, 0)), ""),
        ("异常取消数", (f"=COUNTIF('{S_DET}'!$Y$4:$Y${DET_LAST},\"异常取消\")", A["by_type"].get(DL_CANCEL, 0)), ""),
        ("P0订单数", (f"=COUNTIF('{S_DET}'!$AD$4:$AD${DET_LAST},\"P0\")", A["p0_n"]), "立即处置"),
        ("P1订单数", (f"=COUNTIF('{S_DET}'!$AD$4:$AD${DET_LAST},\"P1\")", A["p1_n"]), "优先处置"),
        ("P2订单数", (f"=COUNTIF('{S_DET}'!$AD$4:$AD${DET_LAST},\"P2\")", A["p2_n"]), "常规处置"),
        ("P3订单数", (f"=COUNTIF('{S_DET}'!$AD$4:$AD${DET_LAST},\"P3\")", A["p3_n"]), "观察归档"),
        ("高风险分区数", None, "见分区延误监控"),
        ("关注分区数", None, "见分区延误监控"),
        ("高延误门店数", None, "见门店延误汇总"),
        ("关注门店数", None, "见门店延误汇总"),
        ("根因类别数", None, "见根因分类统计"),
        ("延误金额合计(元)", (f"=SUMIFS('{S_DET}'!$T$4:$T${DET_LAST},'{S_DET}'!$Z$4:$Z${DET_LAST},\"是\")", A["delayed_amount"]), "延误订单实付"),
        ("延误分钟合计", (f"=SUMIFS('{S_DET}'!$AA$4:$AA${DET_LAST},'{S_DET}'!$Z$4:$Z${DET_LAST},\"是\")", A["delayed_minutes"]), "各类型SLA口径合计"),
        ("归集闭合差", None, "见归集闭合校验"),
    ]
    # 高风险/关注/根因/闭合差 引用对应表
    zone_high_ref = f"=COUNTIF('{S_ZONE}'!$P$4:$P$15,\"高风险分区\")"
    zone_mid_ref = f"=COUNTIF('{S_ZONE}'!$P$4:$P$15,\"关注分区\")"
    store_high_ref = f"=COUNTIF('{S_STORE}'!$M$4:$M${3+N_STORES},\"高延误门店\")"
    store_mid_ref = f"=COUNTIF('{S_STORE}'!$M$4:$M${3+N_STORES},\"关注门店\")"
    root_kinds_ref = f"=COUNTA('{S_ROOT}'!$A$4:$A${3+len(ROOT_CAUSES)})"
    close_diff_ref = f"=MAX('{S_CLOSE}'!$H$4:$H$9)"
    extra = {
        "高风险分区数": (zone_high_ref, A["zone_high"]),
        "关注分区数": (zone_mid_ref, A["zone_mid"]),
        "高延误门店数": (store_high_ref, A["store_high"]),
        "关注门店数": (store_mid_ref, A["store_mid"]),
        "根因类别数": (root_kinds_ref, A["root_kinds"]),
        "归集闭合差": (close_diff_ref, 0),
    }
    rr = kpi_start + 1
    for name, val, note in kpis:
        put(ws, rr, 1, name)
        if val is None:
            f, c = extra[name]
            put(ws, rr, 2, (f, c), fmt=INT_FMT if name != "归集闭合差" else None)
        else:
            f, c = val
            fmt = RATIO6_FMT if name == "延误率" else (NUM2_FMT if "金额" in name else INT_FMT)
            put(ws, rr, 2, (f, c), fmt=fmt)
        put(ws, rr, 3, note)
        rr += 1
    # 峰值批次信息
    put(ws, rr + 1, 1, "延误峰值批次", bold=True)
    put(ws, rr + 1, 2, f"第{A['peak_batch']}批（{A['peak_batch_n']}单）", fmt=None)
    put(ws, rr + 2, 1, "边界判例", bold=True)
    put(ws, rr + 2, 2, "9项恰压线/对照判例已逐单验证（见订单延误明细备注与 stats）")
    autowidth(ws, [18, 20, 60])
    return ws, kpi_start


def build_sheet_zone(A):
    ws = wb.create_sheet(S_ZONE)
    ZC = {"订单数": "D", "延误数": "E", "金额": "L", "分钟": "M", "P0": "N", "P1": "O", "判定": "P"}
    write_table.__wrapped__ if False else None
    # 手写表头（含公式列）
    ws.cell(row=1, column=1, value=f"分区延误监控（{len(ZONES)}个分区）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
    headers = ["分区编码", "分区名称", "城市", "订单数", "延误订单数", "延误率",
               "未分配超时", "到店滞留", "配送中超时", "签收超时", "异常取消数",
               "延误金额合计(元)", "延误分钟合计", "P0数", "P1数", "判定"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    last_ref = {}
    for i, z in enumerate(ZONES):
        r = 4 + i
        zc = z[0]
        st = A["zone"][zc]
        put(ws, r, 1, zc); put(ws, r, 2, z[1]); put(ws, r, 3, z[2])
        put(ws, r, 4, (f"=COUNTIF({_rng('C')},$A{r})", st["n"]), fmt=INT_FMT)
        put(ws, r, 5, (f"=COUNTIFS({_rng('C')},$A{r},{_rng('Z')},\"是\")", st["nd"]), fmt=INT_FMT)
        put(ws, r, 6, (f"=IF(D{r}=0,0,E{r}/D{r})", st["rate"]), fmt=PCT6_FMT)
        for j, t in enumerate(DELAY_TYPES):
            put(ws, r, 7 + j, (f"=COUNTIFS({_rng('C')},$A{r},{_rng('Y')},\"{t}\")",
                                 st["type_counts"][t]), fmt=INT_FMT)
        put(ws, r, 12, (f"=SUMIFS({_rng('T')},{_rng('C')},$A{r},{_rng('Z')},\"是\")", st["amount"]), fmt=NUM2_FMT)
        put(ws, r, 13, (f"=SUMIFS({_rng('AA')},{_rng('C')},$A{r},{_rng('Z')},\"是\")", st["minutes"]), fmt=INT_FMT)
        put(ws, r, 14, (f"=COUNTIFS({_rng('C')},$A{r},{_rng('AD')},\"P0\")", st["p0"]), fmt=INT_FMT)
        put(ws, r, 15, (f"=COUNTIFS({_rng('C')},$A{r},{_rng('AD')},\"P1\")", st["p1"]), fmt=INT_FMT)
        put(ws, r, 16, (f"=IF(F{r}>0.12,\"高风险分区\",IF(F{r}>0.07,\"关注分区\",\"正常分区\"))", st["verdict"]))
    tr = 4 + len(ZONES)
    put(ws, tr, 1, "合计", bold=True)
    totals = {
        4: (f"=SUM(D4:D{tr-1})", A["n_orders"], INT_FMT),
        5: (f"=SUM(E4:E{tr-1})", A["n_delayed"], INT_FMT),
        6: (f"=IF(D{tr}=0,0,E{tr}/D{tr})", A["delay_rate"], PCT6_FMT),
        7: (f"=SUM(G4:G{tr-1})", A["by_type"].get(DL_UNASSIGN, 0), INT_FMT),
        8: (f"=SUM(H4:H{tr-1})", A["by_type"].get(DL_DWELL, 0), INT_FMT),
        9: (f"=SUM(I4:I{tr-1})", A["by_type"].get(DL_TRANSIT, 0), INT_FMT),
        10: (f"=SUM(J4:J{tr-1})", A["by_type"].get(DL_SIGN, 0), INT_FMT),
        11: (f"=SUM(K4:K{tr-1})", A["by_type"].get(DL_CANCEL, 0), INT_FMT),
        12: (f"=SUM(L4:L{tr-1})", A["delayed_amount"], NUM2_FMT),
        13: (f"=SUM(M4:M{tr-1})", A["delayed_minutes"], INT_FMT),
        14: (f"=SUM(N4:N{tr-1})", A["p0_n"], INT_FMT),
        15: (f"=SUM(O4:O{tr-1})", A["p1_n"], INT_FMT),
        16: "合计",
    }
    for col, spec in totals.items():
        if isinstance(spec, str):
            put(ws, tr, col, spec)
        else:
            f, c, fmt = spec
            put(ws, tr, col, (f, c), fmt=fmt)
    autowidth(ws, [10, 15, 7, 8, 10, 9, 11, 10, 12, 9, 10, 15, 11, 7, 7, 10])
    TOTAL_REFS[S_ZONE] = {"tr": tr, "延误订单数": "E", "延误金额": "L", "延误分钟": "M",
                          "P0": "N", "P1": "O", "异常取消": "K"}
    return ws, tr


# 各汇总表「合计行」指标单元格引用（供归集闭合校验）
TOTAL_REFS = {}


def build_sheet_store(A):
    ws = wb.create_sheet(S_STORE)
    ws.cell(row=1, column=1, value=f"门店延误汇总（{N_STORES}家门店）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
    headers = ["门店编码", "门店名称", "分区编码", "城市", "订单数", "延误订单数", "延误率",
               "异常取消数", "延误金额合计(元)", "延误分钟合计", "P0数", "P1数", "判定"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    stores_sorted = sorted(STORES, key=lambda s: (s["zone"], s["code"]))
    for i, s in enumerate(stores_sorted):
        r = 4 + i
        sc = s["code"]
        st = A["store"][sc]
        put(ws, r, 1, sc); put(ws, r, 2, s["name"]); put(ws, r, 3, s["zone"]); put(ws, r, 4, s["city"])
        put(ws, r, 5, (f"=COUNTIF({_rng('E')},$A{r})", st["n"]), fmt=INT_FMT)
        put(ws, r, 6, (f"=COUNTIFS({_rng('E')},$A{r},{_rng('Z')},\"是\")", st["nd"]), fmt=INT_FMT)
        put(ws, r, 7, (f"=IF(E{r}=0,0,F{r}/E{r})", st["rate"]), fmt=PCT6_FMT)
        put(ws, r, 8, (f"=COUNTIFS({_rng('E')},$A{r},{_rng('Y')},\"异常取消\")", st["cancel"]), fmt=INT_FMT)
        put(ws, r, 9, (f"=SUMIFS({_rng('T')},{_rng('E')},$A{r},{_rng('Z')},\"是\")", st["amount"]), fmt=NUM2_FMT)
        put(ws, r, 10, (f"=SUMIFS({_rng('AA')},{_rng('E')},$A{r},{_rng('Z')},\"是\")", st["minutes"]), fmt=INT_FMT)
        put(ws, r, 11, (f"=COUNTIFS({_rng('E')},$A{r},{_rng('AD')},\"P0\")", st["p0"]), fmt=INT_FMT)
        put(ws, r, 12, (f"=COUNTIFS({_rng('E')},$A{r},{_rng('AD')},\"P1\")", st["p1"]), fmt=INT_FMT)
        put(ws, r, 13, (f"=IF(G{r}>0.15,\"高延误门店\",IF(G{r}>0.10,\"关注门店\",\"正常门店\"))", st["verdict"]))
    tr = 4 + N_STORES
    put(ws, tr, 1, "合计", bold=True)
    totals = {
        5: (f"=SUM(E4:E{tr-1})", A["n_orders"], INT_FMT),
        6: (f"=SUM(F4:F{tr-1})", A["n_delayed"], INT_FMT),
        7: (f"=IF(E{tr}=0,0,F{tr}/E{tr})", A["delay_rate"], PCT6_FMT),
        8: (f"=SUM(H4:H{tr-1})", A["cancel_n"], INT_FMT),
        9: (f"=SUM(I4:I{tr-1})", A["delayed_amount"], NUM2_FMT),
        10: (f"=SUM(J4:J{tr-1})", A["delayed_minutes"], INT_FMT),
        11: (f"=SUM(K4:K{tr-1})", A["p0_n"], INT_FMT),
        12: (f"=SUM(L4:L{tr-1})", A["p1_n"], INT_FMT),
        13: "合计",
    }
    for col, spec in totals.items():
        if isinstance(spec, str):
            put(ws, tr, col, spec)
        else:
            f, c, fmt = spec
            put(ws, tr, col, (f, c), fmt=fmt)
    autowidth(ws, [11, 32, 9, 6, 8, 10, 9, 10, 15, 11, 7, 7, 11])
    TOTAL_REFS[S_STORE] = {"tr": tr, "延误订单数": "F", "延误金额": "I", "延误分钟": "J",
                           "P0": "K", "P1": "L", "异常取消": "H"}
    return ws, tr


def build_sheet_det(orders):
    ws = wb.create_sheet(S_DET)
    ws.cell(row=1, column=1, value="订单延误明细（全量订单 × 延误判定/根因/优先级）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DET_HEADERS))
    hr = 3
    for c, h in enumerate(DET_HEADERS, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 32
    for i, o in enumerate(orders):
        r = 4 + i
        vals = _det_row_vals(o, r)
        for c, v in enumerate(vals, 1):
            fmt = DET_FMTS.get(c)
            put(ws, r, c, v, fmt=fmt)
    autowidth(ws, DET_WIDTHS)
    return ws


def build_sheet_type(A):
    ws = wb.create_sheet(S_TYPE)
    ws.cell(row=1, column=1, value="延误类型分布（五类延误 + 无延误对照）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
    headers = ["延误类型", "类型订单数", "其中延误数", "延误金额合计(元)", "延误分钟合计",
               "平均延误分钟", "P0数", "P1数", "异常取消数", "占延误订单比"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    type_rows = DELAY_TYPES_ALL   # 5类 + 无延误
    for i, t in enumerate(type_rows):
        r = 4 + i
        put(ws, r, 1, t)
        put(ws, r, 2, (f"=COUNTIF({_rng('Y')},$A{r})", A["by_type"].get(t, 0) if t != DL_NONE else A["n_orders"] - A["n_delayed"]), fmt=INT_FMT)
        put(ws, r, 3, (f"=COUNTIFS({_rng('Y')},$A{r},{_rng('Z')},\"是\")", A["by_type"].get(t, 0)), fmt=INT_FMT)
        put(ws, r, 4, (f"=SUMIFS({_rng('T')},{_rng('Y')},$A{r},{_rng('Z')},\"是\")",
                       sum(o["amount"] for o in A["delayed"] if o["delay_type"] == t)), fmt=NUM2_FMT)
        put(ws, r, 5, (f"=SUMIFS({_rng('AA')},{_rng('Y')},$A{r},{_rng('Z')},\"是\")",
                       sum(o["delay_min"] for o in A["delayed"] if o["delay_type"] == t)), fmt=INT_FMT)
        put(ws, r, 6, (f"=IF(C{r}=0,0,E{r}/C{r})",
                       (sum(o["delay_min"] for o in A["delayed"] if o["delay_type"] == t) /
                        A["by_type"][t]) if t != DL_NONE and A["by_type"].get(t) else 0), fmt="#,##0.0")
        put(ws, r, 7, (f"=COUNTIFS({_rng('Y')},$A{r},{_rng('AD')},\"P0\")",
                       sum(1 for o in A["delayed"] if o["delay_type"] == t and o["pri"] == "P0")), fmt=INT_FMT)
        put(ws, r, 8, (f"=COUNTIFS({_rng('Y')},$A{r},{_rng('AD')},\"P1\")",
                       sum(1 for o in A["delayed"] if o["delay_type"] == t and o["pri"] == "P1")), fmt=INT_FMT)
        put(ws, r, 9, (f"=IF($A{r}=\"异常取消\",C{r},0)", A["by_type"].get(DL_CANCEL, 0) if t == DL_CANCEL else 0), fmt=INT_FMT)
        put(ws, r, 10, (f"=IF(SUM($C$4:$C${3+len(type_rows)})=0,0,C{r}/SUM($C$4:$C${3+len(type_rows)}))",
                        (A["by_type"].get(t, 0) / A["n_delayed"]) if t != DL_NONE and A["n_delayed"] else 0), fmt=PCT6_FMT)
    tr = 4 + len(type_rows)
    put(ws, tr, 1, "合计", bold=True)
    totals = {
        2: (f"=SUM(B4:B{tr-1})", A["n_orders"], INT_FMT),
        3: (f"=SUM(C4:C{tr-1})", A["n_delayed"], INT_FMT),
        4: (f"=SUM(D4:D{tr-1})", A["delayed_amount"], NUM2_FMT),
        5: (f"=SUM(E4:E{tr-1})", A["delayed_minutes"], INT_FMT),
        6: (f"=IF(C{tr}=0,0,E{tr}/C{tr})",
            (A["delayed_minutes"] / A["n_delayed"]) if A["n_delayed"] else 0, "#,##0.0"),
        7: (f"=SUM(G4:G{tr-1})", A["p0_n"], INT_FMT),
        8: (f"=SUM(H4:H{tr-1})", A["p1_n"], INT_FMT),
        9: (f"=SUM(I4:I{tr-1})", A["cancel_n"], INT_FMT),
        10: (f"=IF(SUM($C$4:$C${tr-1})=0,0,SUM(C4:C{tr-1})/SUM($C$4:$C${tr-1}))", 1.0, PCT6_FMT),
    }
    for col, spec in totals.items():
        f, c, fmt = spec
        put(ws, tr, col, (f, c), fmt=fmt)
    autowidth(ws, [14, 11, 11, 16, 12, 12, 7, 7, 11, 14])
    TOTAL_REFS[S_TYPE] = {"tr": tr, "延误订单数": "C", "延误金额": "D", "延误分钟": "E",
                          "P0": "G", "P1": "H", "异常取消": "I"}
    return ws, tr


ROOT_ADVICE = {
    RC["assign_sys"]: "排查派单引擎重试逻辑，技术介入",
    RC["assign_cap"]: "向分区调增骑手运力/跨区协同",
    RC["assign_busy"]: "优化派单策略与抢单激励",
    RC["assign_slow"]: "骑手响应时效复盘，APP提醒优化",
    RC["store_stock"]: "门店补货、缺货品类预警",
    RC["store_pack"]: "门店打包流程优化、增配打包员",
    RC["store_hand"]: "取货动线/交接流程优化",
    RC["transit_signslow"]: "签收引导、APP签收流程简化",
    RC["transit_gps"]: "核查骑手定位与配送路径",
    RC["transit_cap"]: "运力调度、配送半径评估",
    RC["transit_peak"]: "高峰运力预案、错峰调度",
    RC["transit_traffic"]: "路径规划优化、拥堵预警",
    RC["sign_away"]: "联系顾客、灵活签收方案",
    RC["sign_link"]: "排查签收链路技术故障",
    RC["cancel_rider"]: "骑手履约规范、取消归因",
    RC["cancel_sys"]: "超时取消规则复核",
    RC["cancel_dup"]: "下单引导、合并订单提示",
    RC["cancel_risk"]: "风控规则复核、误判申诉通道",
}
CANCEL_ROOT_LABELS = [RC["cancel_rider"], RC["cancel_sys"], RC["cancel_dup"], RC["cancel_risk"]]


def build_sheet_root(A):
    ws = wb.create_sheet(S_ROOT)
    ws.cell(row=1, column=1, value="根因分类统计（延误订单根因分布）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
    headers = ["根因分类", "延误订单数", "延误金额合计(元)", "延误分钟合计",
               "P0数", "P1数", "异常取消数", "处置建议"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    for i, rc in enumerate(ROOT_CAUSES):
        r = 4 + i
        cnt = A["by_root"].get(rc, 0)
        amt = sum(o["amount"] for o in A["delayed"] if o["root"] == rc)
        mnt = sum(o["delay_min"] for o in A["delayed"] if o["root"] == rc)
        p0 = sum(1 for o in A["delayed"] if o["root"] == rc and o["pri"] == "P0")
        p1 = sum(1 for o in A["delayed"] if o["root"] == rc and o["pri"] == "P1")
        is_cancel_root = rc in CANCEL_ROOT_LABELS
        put(ws, r, 1, rc)
        put(ws, r, 2, (f"=COUNTIFS({_rng('AC')},$A{r},{_rng('Z')},\"是\")", cnt), fmt=INT_FMT)
        put(ws, r, 3, (f"=SUMIFS({_rng('T')},{_rng('AC')},$A{r},{_rng('Z')},\"是\")", amt), fmt=NUM2_FMT)
        put(ws, r, 4, (f"=SUMIFS({_rng('AA')},{_rng('AC')},$A{r},{_rng('Z')},\"是\")", mnt), fmt=INT_FMT)
        put(ws, r, 5, (f"=COUNTIFS({_rng('AC')},$A{r},{_rng('AD')},\"P0\")", p0), fmt=INT_FMT)
        put(ws, r, 6, (f"=COUNTIFS({_rng('AC')},$A{r},{_rng('AD')},\"P1\")", p1), fmt=INT_FMT)
        put(ws, r, 7, (f"=IF(OR($A{r}=\"{CANCEL_ROOT_LABELS[0]}\",$A{r}=\"{CANCEL_ROOT_LABELS[1]}\","
                      f"$A{r}=\"{CANCEL_ROOT_LABELS[2]}\",$A{r}=\"{CANCEL_ROOT_LABELS[3]}\"),B{r},0)",
                      cnt if is_cancel_root else 0), fmt=INT_FMT)
        put(ws, r, 8, ROOT_ADVICE.get(rc, ""))
    tr = 4 + len(ROOT_CAUSES)
    put(ws, tr, 1, "合计", bold=True)
    totals = {
        2: (f"=SUM(B4:B{tr-1})", A["n_delayed"], INT_FMT),
        3: (f"=SUM(C4:C{tr-1})", A["delayed_amount"], NUM2_FMT),
        4: (f"=SUM(D4:D{tr-1})", A["delayed_minutes"], INT_FMT),
        5: (f"=SUM(E4:E{tr-1})", A["p0_n"], INT_FMT),
        6: (f"=SUM(F4:F{tr-1})", A["p1_n"], INT_FMT),
        7: (f"=SUM(G4:G{tr-1})", A["cancel_n"], INT_FMT),
    }
    for col, spec in totals.items():
        f, c, fmt = spec
        put(ws, tr, col, (f, c), fmt=fmt)
    autowidth(ws, [22, 11, 16, 12, 7, 7, 11, 30])
    TOTAL_REFS[S_ROOT] = {"tr": tr, "延误订单数": "B", "延误金额": "C", "延误分钟": "D",
                          "P0": "E", "P1": "F", "异常取消": "G"}
    return ws, tr


PRI_ROWS = [("P0", "立即处置", "30分钟响应"), ("P1", "优先处置", "2小时处置"),
            ("P2", "常规处置", "当日归档"), ("P3", "观察归档", "归档观察"), ("—", "无需处置", "不输出")]


def build_sheet_pri(A):
    ws = wb.create_sheet(S_PRI)
    ws.cell(row=1, column=1, value="处置优先级分布（P0-P3 + 无需处置）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    headers = ["优先级", "涉及订单数", "延误订单数", "延误金额合计(元)", "延误分钟合计",
               "异常取消数", "监控订单金额合计(元)", "处置时限", "处置动作"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    pri_row_of = {}
    for i, (pri, lvl, _) in enumerate(PRI_ROWS):
        r = 4 + i
        pri_row_of[pri] = r
        involved = A["n_delayed"] if pri != "—" else A["n_orders"] - A["n_delayed"]
        # 涉及订单数 = COUNTIF(AD,pri)
        cnt_ad = sum(1 for o in A["orders"] if o["pri"] == pri)
        delayed_cnt = sum(1 for o in A["delayed"] if o["pri"] == pri)
        amt = sum(o["amount"] for o in A["delayed"] if o["pri"] == pri)
        mnt = sum(o["delay_min"] for o in A["delayed"] if o["pri"] == pri)
        canc = sum(1 for o in A["delayed"] if o["pri"] == pri and o["delay_type"] == DL_CANCEL)
        all_amt = sum(o["amount"] for o in A["orders"] if o["pri"] == pri)
        put(ws, r, 1, pri)
        put(ws, r, 2, (f"=COUNTIF({_rng('AD')},$A{r})", cnt_ad), fmt=INT_FMT)
        put(ws, r, 3, (f"=COUNTIFS({_rng('AD')},$A{r},{_rng('Z')},\"是\")", delayed_cnt), fmt=INT_FMT)
        put(ws, r, 4, (f"=SUMIFS({_rng('T')},{_rng('AD')},$A{r},{_rng('Z')},\"是\")", amt), fmt=NUM2_FMT)
        put(ws, r, 5, (f"=SUMIFS({_rng('AA')},{_rng('AD')},$A{r},{_rng('Z')},\"是\")", mnt), fmt=INT_FMT)
        put(ws, r, 6, (f"=COUNTIFS({_rng('AD')},$A{r},{_rng('Y')},\"异常取消\")", canc), fmt=INT_FMT)
        put(ws, r, 7, (f"=SUMIFS({_rng('T')},{_rng('AD')},$A{r})", all_amt), fmt=NUM2_FMT)
        put(ws, r, 8, PRI_ROWS[i][2])
        put(ws, r, 9, {"P0": "即时调度/门店/客服三方联动", "P1": "根因处置+顾客回访",
                        "P2": "归档并纳入复盘", "P3": "归档观察不计处置", "—": "—"}[pri])
    tr = 4 + len(PRI_ROWS)
    put(ws, tr, 1, "合计", bold=True)
    totals = {
        2: (f"=SUM(B4:B{tr-1})", A["n_orders"], INT_FMT),
        3: (f"=SUM(C4:C{tr-1})", A["n_delayed"], INT_FMT),
        4: (f"=SUM(D4:D{tr-1})", A["delayed_amount"], NUM2_FMT),
        5: (f"=SUM(E4:E{tr-1})", A["delayed_minutes"], INT_FMT),
        6: (f"=SUM(F4:F{tr-1})", A["cancel_n"], INT_FMT),
        7: (f"=SUM(G4:G{tr-1})", sum(o["amount"] for o in A["orders"]), NUM2_FMT),
    }
    for col, spec in totals.items():
        f, c, fmt = spec
        put(ws, tr, col, (f, c), fmt=fmt)
    autowidth(ws, [8, 11, 11, 16, 12, 11, 18, 12, 30])
    TOTAL_REFS[S_PRI] = {"tr": tr, "延误订单数": "C", "延误金额": "D", "延误分钟": "E",
                         "异常取消": "F", "P0_row": pri_row_of["P0"], "P1_row": pri_row_of["P1"]}
    return ws, tr


CLOSE_METRICS = ["延误订单数", "延误金额合计", "延误分钟合计", "P0订单数", "P1订单数", "异常取消订单数"]


_METRIC_KEY = {"延误金额合计": "延误金额", "延误分钟合计": "延误分钟",
               "P0订单数": "P0", "P1订单数": "P1", "异常取消订单数": "异常取消"}


def _level_ref(sheet, metric):
    """返回某汇总表合计行/特定行的指标单元格引用。"""
    info = TOTAL_REFS[sheet]
    if metric in ("P0订单数", "P1订单数") and sheet == S_PRI:
        row = info["P0_row"] if metric == "P0订单数" else info["P1_row"]
        return f"'{sheet}'!$C${row}"
    col = info[_METRIC_KEY.get(metric, metric)]
    return f"'{sheet}'!${col}${info['tr']}"


def build_sheet_close(A):
    ws = wb.create_sheet(S_CLOSE)
    ws.cell(row=1, column=1, value="归集闭合校验（六指标 × 六层级）").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    headers = ["闭合指标", "订单明细层", "门店汇总层", "分区汇总层",
               "延误类型层", "根因分类层", "处置优先级层", "最大差异", "闭合判定"]
    hr = 3
    for c, h in enumerate(headers, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[hr].height = 30
    levels = [S_STORE, S_ZONE, S_TYPE, S_ROOT, S_PRI]
    # 明细层公式（真值）
    det_truth = {
        "延误订单数": (f"=COUNTIF({_rng('Z')},\"是\")", A["n_delayed"]),
        "延误金额合计": (f"=SUMIFS({_rng('T')},{_rng('Z')},\"是\")", A["delayed_amount"]),
        "延误分钟合计": (f"=SUMIFS({_rng('AA')},{_rng('Z')},\"是\")", A["delayed_minutes"]),
        "P0订单数": (f"=COUNTIF({_rng('AD')},\"P0\")", A["p0_n"]),
        "P1订单数": (f"=COUNTIF({_rng('AD')},\"P1\")", A["p1_n"]),
        "异常取消订单数": (f"=COUNTIF({_rng('Y')},\"异常取消\")", A["cancel_n"]),
    }
    for i, metric in enumerate(CLOSE_METRICS):
        r = 4 + i
        put(ws, r, 1, metric)
        # B 明细层
        f, c = det_truth[metric]
        fmt = NUM2_FMT if "金额" in metric else INT_FMT
        put(ws, r, 2, (f, c), fmt=fmt)
        # C-G 各汇总层（六层闭合，缓存值=该层指标真值）
        level_cache = {"延误订单数": A["n_delayed"], "延误金额合计": A["delayed_amount"],
                       "延误分钟合计": A["delayed_minutes"], "P0订单数": A["p0_n"],
                       "P1订单数": A["p1_n"], "异常取消订单数": A["cancel_n"]}[metric]
        for j, sheet in enumerate(levels):
            ref = _level_ref(sheet, metric)
            put(ws, r, 3 + j, (f"={ref}", level_cache), fmt=fmt)
        # H 最大差异 = MAX(ABS(各层-明细层)) 显式展开
        cells = ",".join([f"ABS(C{r}-$B{r})", f"ABS(D{r}-$B{r})", f"ABS(E{r}-$B{r})",
                          f"ABS(F{r}-$B{r})", f"ABS(G{r}-$B{r})"])
        put(ws, r, 8, (f"=MAX({cells})", 0), fmt=INT_FMT)
        # 金额/分钟为浮点合计，允许 <=0.005 容差判闭合（计数指标仍为精确0）
        put(ws, r, 9, (f"=IF(H{r}<=0.005,\"闭合一致\",\"存在差异\")", "闭合一致"))
    autowidth(ws, [16, 13, 13, 13, 13, 13, 13, 10, 12])
    return ws


def build_sheet_report(A, orders):
    ws = wb.create_sheet(S_REPORT)
    ws.cell(row=1, column=1, value="延误监控报告与处置建议").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
    # 高风险分区/门店
    zhigh = sorted([z for z in A["zone"].values() if z["verdict"] == "高风险分区"],
                   key=lambda x: -x["rate"])
    zmid = sorted([z for z in A["zone"].values() if z["verdict"] == "关注分区"],
                  key=lambda x: -x["rate"])
    shigh = sorted([s for s in A["store"].values() if s["verdict"] == "高延误门店"],
                   key=lambda x: -x["rate"])
    smid = sorted([s for s in A["store"].values() if s["verdict"] == "关注门店"],
                  key=lambda x: -x["rate"])
    top_roots = A["by_root"].most_common(5)
    lines = []
    lines.append(("一、监控结论", "bold"))
    lines.append((f"监控日2026-11-10（周二常规日配），覆盖上海/杭州/南京3城12分区{N_STORES}门店"
                  f"{A['n_orders']}笔即时订单，按96个15分钟批次扫描，判定快照2026-11-11 01:00。"
                  f"共识别延误订单{A['n_delayed']}笔，延误率{A['delay_rate']*100:.2f}%，"
                  f"涉及延误金额{A['delayed_amount']:.2f}元、延误分钟合计{A['delayed_minutes']}分钟。"
                  f"六层六指标归集闭合差=0。", ""))
    lines.append(("二、延误类型分布", "bold"))
    type_str = "；".join(f"{t}{A['by_type'].get(t,0)}笔" for t in DELAY_TYPES)
    lines.append((f"五类延误：{type_str}。异常取消{A['cancel_n']}笔（其中P3归档"
                  f"{A['by_pri'].get('P3',0)}笔）。", ""))
    lines.append(("三、分区风险分布", "bold"))
    if zhigh:
        lines.append((f"高风险分区（延误率>12%）：" + "、".join(
            f"{z['name']}({z['city']}) {z['nd']}/{z['n']}={z['rate']*100:.2f}%" for z in zhigh) + "。", ""))
    else:
        lines.append(("无高风险分区。", ""))
    if zmid:
        lines.append((f"关注分区（>7%）：" + "、".join(
            f"{z['name']} {z['rate']*100:.2f}%" for z in zmid) + "。", ""))
    zok = [z for z in A["zone"].values() if z["verdict"] == "正常分区"]
    lines.append((f"正常分区{len(zok)}个（恰=7%压线判正常）。", ""))
    lines.append(("四、门店风险分布", "bold"))
    if shigh:
        lines.append((f"高延误门店（>15%）：" + "、".join(
            f"{s['name'][:20]} {s['nd']}/{s['n']}={s['rate']*100:.1f}%" for s in shigh[:5]) + "。", ""))
    if smid:
        lines.append((f"关注门店（>10%）：{len(smid)}家。", ""))
    lines.append(("五、根因TOP5", "bold"))
    lines.append(("、".join(f"{rc}({cnt}笔)" for rc, cnt in top_roots) + "。", ""))
    lines.append(("六、处置优先级分布", "bold"))
    lines.append((f"P0立即处置{A['p0_n']}笔、P1优先处置{A['p1_n']}笔、"
                  f"P2常规处置{A['p2_n']}笔、P3观察归档{A['p3_n']}笔。", ""))
    lines.append(("七、边界判例", "bold"))
    lines.append(("B1分配恰15min/B2滞留恰10min/B3签收恰承诺+5/B4签收等待恰15min/B5客户取消对照/"
                  "B6配送超时恰46min档位4/B7异常取消恰199元/B8未分配仍未分配/B9签收档位2，"
                  "共9项恰压线与对照判例已逐单验证。", ""))
    lines.append(("八、与T5专项区隔", "bold"))
    lines.append(("本题为常规日配全量监控，不做天气豁免判定与应急四清单（可豁免/需安抚/需增援/需关闭接单）；"
                  "T5暴雨专项仅覆盖气象预警生效分区与周末晚高峰场景。", ""))
    lines.append(("九、改进建议", "bold"))
    lines.append(("1) 对告急/紧张分区建立运力预警与跨区调度预案；2) 门店缺货待补品类纳入备货预警；"
                  "3) 签收链路与定位回传稳定性专项排查；4) 异常取消逐单归因并联动风控/客服复盘；"
                  "5) 延误档位>=4订单30分钟内闭环响应。", ""))
    r = 3
    for text, style in lines:
        c = ws.cell(row=r, column=1, value=text)
        if style == "bold":
            c.font = Font(bold=True, size=11, color="1F4E78")
        else:
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        ws.row_dimensions[r].height = 30 if style != "bold" else 20
        r += 1
    autowidth(ws, [100])
    return ws


def build_deliverable(orders, A):
    global wb
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    build_sheet_sum(A)
    build_sheet_zone(A)
    build_sheet_store(A)
    build_sheet_det(orders)
    build_sheet_type(A)
    build_sheet_root(A)
    build_sheet_pri(A)
    build_sheet_close(A)
    build_sheet_report(A, orders)
    path = os.path.join(DEL, f"{ENTITY}_即时配送延误识别监控底稿.xlsx")
    expected = save_with_cache(wb, path)
    return path, expected


# ============================================================
# 十三、主流程：生成→归集→断言→附件→交付物→缓存回读→语义复核
# ============================================================
def _close_rows_check(wbv):
    ws = wbv[S_CLOSE]
    bad = []
    for i in range(4, 4 + len(CLOSE_METRICS)):
        d = ws.cell(row=i, column=8).value
        v = ws.cell(row=i, column=9).value
        if d is None or abs(D(d)) > Decimal("0.005") or v != "闭合一致":
            bad.append((i, d, v))
    return bad


def semantic_recheck(deliv_path, A):
    """重读交付物，对缓存值复算关键指标，返回错误列表。"""
    wbv = openpyxl.load_workbook(deliv_path, data_only=True)
    errors = []
    # 1) 明细层：行数与延误数
    wsd = wbv[S_DET]
    n_rows = sum(1 for i in range(4, DET_LAST + 1) if wsd.cell(row=i, column=1).value)
    if n_rows != A["n_orders"]:
        errors.append(f"明细行数 {n_rows} != {A['n_orders']}")
    nd = sum(1 for i in range(4, DET_LAST + 1) if wsd.cell(row=i, column=26).value == "是")
    if nd != A["n_delayed"]:
        errors.append(f"明细延误数 {nd} != {A['n_delayed']}")
    amt = sum(D(wsd.cell(row=i, column=20).value or 0)
              for i in range(4, DET_LAST + 1)
              if wsd.cell(row=i, column=26).value == "是")
    if abs(amt - D(A["delayed_amount"])) > Decimal("0.01"):
        errors.append(f"明细延误金额 {amt} != {A['delayed_amount']}")
    # 2) 各汇总层合计行 = 全局指标
    zt = 4 + len(ZONES)
    st = 4 + N_STORES
    tt = 4 + len(DELAY_TYPES_ALL)
    rt = 4 + len(ROOT_CAUSES)
    pt = 4 + len(PRI_ROWS)
    wsz, wss, wst, wsr, wsp = (wbv[S_ZONE], wbv[S_STORE], wbv[S_TYPE],
                              wbv[S_ROOT], wbv[S_PRI])
    level_checks = [
        ("分区层延误数", wsz.cell(row=zt, column=5).value, A["n_delayed"], 0),
        ("分区层金额", wsz.cell(row=zt, column=12).value, A["delayed_amount"], "0.01"),
        ("分区层分钟", wsz.cell(row=zt, column=13).value, A["delayed_minutes"], 0),
        ("门店层订单数", wss.cell(row=st, column=5).value, A["n_orders"], 0),
        ("门店层延误数", wss.cell(row=st, column=6).value, A["n_delayed"], 0),
        ("门店层金额", wss.cell(row=st, column=9).value, A["delayed_amount"], "0.01"),
        ("类型层订单数", wst.cell(row=tt, column=2).value, A["n_orders"], 0),
        ("类型层延误数", wst.cell(row=tt, column=3).value, A["n_delayed"], 0),
        ("类型层金额", wst.cell(row=tt, column=4).value, A["delayed_amount"], "0.01"),
        ("根因层延误数", wsr.cell(row=rt, column=2).value, A["n_delayed"], 0),
        ("根因层金额", wsr.cell(row=rt, column=3).value, A["delayed_amount"], "0.01"),
        ("优先级层订单数", wsp.cell(row=pt, column=2).value, A["n_orders"], 0),
        ("优先级层延误数", wsp.cell(row=pt, column=3).value, A["n_delayed"], 0),
        ("优先级层金额", wsp.cell(row=pt, column=4).value, A["delayed_amount"], "0.01"),
    ]
    for name, got, exp, tol in level_checks:
        if got is None:
            errors.append(f"{name} 为空")
            continue
        if tol == 0:
            if int(got) != int(exp):
                errors.append(f"{name} {got} != {exp}")
        else:
            if abs(D(got) - D(exp)) > Decimal(tol):
                errors.append(f"{name} {got} != {exp}")
    # 3) 闭合校验全「闭合一致」
    bad = _close_rows_check(wbv)
    for i, d, v in bad:
        errors.append(f"闭合校验行{i} 差异={d} 判定={v}")
    # 4) 总览 KPI 抽查（meta 9行 + 表头1行 → 数据自第14行起）
    wssum = wbv[S_SUM]
    kpi = {14: A["n_orders"], 16: A["n_delayed"], 23: A["p0_n"],
           24: A["p1_n"], 25: A["p2_n"], 26: A["p3_n"],
           27: A["zone_high"], 28: A["zone_mid"],
           29: A["store_high"], 30: A["store_mid"], 31: A["root_kinds"]}
    for row, exp in kpi.items():
        got = wssum.cell(row=row, column=2).value
        if got is None or int(got) != int(exp):
            errors.append(f"总览B{row}={got} 期望{exp}")
    if abs(D(wssum.cell(row=17, column=2).value) - D(A["delay_rate"])) > Decimal("0.000001"):
        errors.append(f"总览延误率 {wssum.cell(row=17, column=2).value} != {A['delay_rate']}")
    if abs(D(wssum.cell(row=32, column=2).value) - D(A["delayed_amount"])) > Decimal("0.01"):
        errors.append("总览延误金额不符")
    if abs(D(wssum.cell(row=33, column=2).value) - D(A["delayed_minutes"])) > Decimal("0.01"):
        errors.append("总览延误分钟不符")
    if wssum.cell(row=34, column=2).value not in (0, 0.0):
        errors.append(f"总览闭合差 {wssum.cell(row=34, column=2).value} != 0")
    # 5) 分区判定抽查：每个分区 verdict 与 Python 一致
    for i, z in enumerate(ZONES):
        r = 4 + i
        got = wsz.cell(row=r, column=16).value
        exp = A["zone"][z[0]]["verdict"]
        if got != exp:
            errors.append(f"分区{z[0]}判定 {got} != {exp}")
    # 6) 类型分布：五类延误+无延误 合计=订单总数
    type_sum = sum(wst.cell(row=i, column=2).value or 0 for i in range(4, tt))
    if int(type_sum) != A["n_orders"]:
        errors.append(f"类型层订单数合计 {type_sum} != {A['n_orders']}")
    # 7) 优先级分布：涉及订单数合计=订单总数
    pri_sum = sum(wsp.cell(row=i, column=2).value or 0 for i in range(4, pt))
    if int(pri_sum) != A["n_orders"]:
        errors.append(f"优先级层订单数合计 {pri_sum} != {A['n_orders']}")
    # 8) 门店判定抽查
    for i, s in enumerate(sorted(STORES, key=lambda x: (x["zone"], x["code"]))):
        r = 4 + i
        got = wss.cell(row=r, column=13).value
        exp = A["store"][s["code"]]["verdict"]
        if got != exp:
            errors.append(f"门店{s['code']}判定 {got} != {exp}")
            break
    return errors


def main():
    orders = gen_all_orders()
    A = aggregate_orders(orders)
    inv_errs = check_invariants(orders, A)
    assert not inv_errs, "不变量断言失败: " + "; ".join(inv_errs[:20])
    print(f"orders={A['n_orders']} delayed={A['n_delayed']} "
          f"rate={A['delay_rate']:.6f} amount={A['delayed_amount']} "
          f"minutes={A['delayed_minutes']} p0={A['p0_n']} p1={A['p1_n']} "
          f"cancel={A['cancel_n']}")

    att_paths = build_attachments(orders)
    print("attachments:", [os.path.basename(p) for p in att_paths])

    deliv_path, expected = build_deliverable(orders, A)
    cache_errors = verify_formula_cache(deliv_path, expected)
    assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
    print("deliverable saved; formula cache verified")

    errors = semantic_recheck(deliv_path, A)
    assert not errors, "语义复核失败: " + "; ".join(errors[:20])
    print("semantic recheck OK")

    # ============================================================
    # 十四、统计与断言
    # ============================================================
    wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
    wbv = openpyxl.load_workbook(deliv_path, data_only=True)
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
    assert formula_nodes == cached_formula_nodes, \
        f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
    assert not errors

    # 边界判例订单号（每个判例唯一命中 boundary=bid 的订单）
    def _oid_of_boundary(bid):
        return next(o["oid"] for o in orders if o.get("boundary") == bid)

    B_OIDS = {bid: _oid_of_boundary(bid)
              for bid in [s["bid"] for s in BOUNDARY_SPECS] + [b for _, _, b in BOUNDARY_MARK]}

    stats = {
        "tid": TID,
        "entity": ENTITY,
        "legal_entity": LEGAL_ENTITY,
        "scenario": "棉朵BloomBaby 常规日配即时配送延误识别（3城12分区43门店，96个15分钟批次）",
        "monitor_day": "2026-11-10",
        "snapshot": SNAP.isoformat(sep=" "),
        "window": [WIN_START.isoformat(sep=" "), "2026-11-11 00:00:00"],
        "cities": CITIES,
        "zones": len(ZONES),
        "stores": N_STORES,
        "orders_per_zone": ORDERS_PER_ZONE,
        "orders": A["n_orders"],
        "slots": N_SLOTS,
        "delayed_orders": A["n_delayed"],
        "delay_rate": A["delay_rate"],
        "delay_rate_pct": round(A["delay_rate"] * 100, 6),
        "by_type": {t: A["by_type"].get(t, 0) for t in DELAY_TYPES},
        "by_root": dict(A["by_root"].most_common()),
        "by_pri": {p: A["by_pri"].get(p, 0) for p in ["P0", "P1", "P2", "P3"]},
        "delayed_amount": float(A["delayed_amount"]),
        "delayed_minutes": A["delayed_minutes"],
        "p0_n": A["p0_n"], "p1_n": A["p1_n"], "p2_n": A["p2_n"], "p3_n": A["p3_n"],
        "cancel_n": A["cancel_n"],
        "zone_verdicts": {z[0]: {"n": A["zone"][z[0]]["n"], "nd": A["zone"][z[0]]["nd"],
                                "rate": A["zone"][z[0]]["rate"],
                                "verdict": A["zone"][z[0]]["verdict"]} for z in ZONES},
        "zone_high": A["zone_high"], "zone_mid": A["zone_mid"], "zone_ok": A["zone_ok"],
        "store_high": A["store_high"], "store_mid": A["store_mid"], "store_ok": A["store_ok"],
        "root_kinds": A["root_kinds"],
        "peak_batch": A["peak_batch"], "peak_batch_n": A["peak_batch_n"],
        "boundary_cases": B_OIDS,
        "deliverable_sheets": wb2.sheetnames,
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_errors": cache_errors,
        "semantic_errors": errors,
        "attachments": [os.path.basename(p) for p in att_paths],
        "deliverable": os.path.basename(deliv_path),
        "assertions": {},
    }
    # 断言：规模、闭合、判定分布、边界判例
    stats["assertions"] = {
        "orders_eq_1200": A["n_orders"] == N_ORDERS == 1200,
        "zones_eq_12": len(ZONES) == 12,
        "stores_eq_43": N_STORES == 43,
        "slots_eq_96": N_SLOTS == 96,
        "delayed_positive": A["n_delayed"] > 0,
        "by_type_sum_eq_delayed": sum(A["by_type"].values()) == A["n_delayed"],
        "pri_sum_eq_delayed": sum(A["by_pri"].values()) == A["n_delayed"],
        "zone_nd_sum_eq_delayed": sum(z["nd"] for z in A["zone"].values()) == A["n_delayed"],
        "store_nd_sum_eq_delayed": sum(s["nd"] for s in A["store"].values()) == A["n_delayed"],
        "root_sum_eq_delayed": sum(A["by_root"].values()) == A["n_delayed"],
        "cancel_eq_by_type": A["cancel_n"] == A["by_type"].get(DL_CANCEL, 0),
        "closure_six_metrics": all(
            abs(D(wbv_cell) - D(exp)) <= Decimal("0.005")
            for wbv_cell, exp in [
                (wbv[S_CLOSE].cell(row=i, column=8).value, 0)
                for i in range(4, 4 + len(CLOSE_METRICS))]),
        "zone_high_exists": A["zone_high"] >= 1,
        "zone_mid_exists": A["zone_mid"] >= 1,
        "store_high_exists": A["store_high"] >= 1,
        "all_five_types_present": all(A["by_type"].get(t, 0) > 0 for t in DELAY_TYPES),
        "p0_p1_positive": A["p0_n"] > 0 and A["p1_n"] > 0,
        "cancel_positive": A["cancel_n"] > 0,
        "boundary_b1": B_OIDS.get("B1") is not None,
        "boundary_b2": B_OIDS.get("B2") is not None,
        "boundary_b3": B_OIDS.get("B3") is not None,
        "boundary_b4": B_OIDS.get("B4") is not None,
        "boundary_b5": B_OIDS.get("B5") is not None,
        "boundary_b6": B_OIDS.get("B6") is not None,
        "boundary_b7": B_OIDS.get("B7") is not None,
        "boundary_b8": B_OIDS.get("B8") is not None,
        "boundary_b9": B_OIDS.get("B9") is not None,
        "formula_cache_complete": formula_nodes == cached_formula_nodes,
    }
    assert all(stats["assertions"].values()), \
        {k: v for k, v in stats["assertions"].items() if not v}

    # ============================================================
    # 十五、spec.json（prompt/golden/rubrics 实算数字）
    # ============================================================
    _bt = {t: A["by_type"].get(t, 0) for t in DELAY_TYPES}
    _top_roots = A["by_root"].most_common(5)
    _top_root_l = "、".join(f"{rc}({cnt}笔)" for rc, cnt in _top_roots)
    _hi_zones = [z for z in ZONES if A["zone"][z[0]]["verdict"] == "高风险分区"]
    _mid_zones = [z for z in ZONES if A["zone"][z[0]]["verdict"] == "关注分区"]
    _ok_zones = [z for z in ZONES if A["zone"][z[0]]["verdict"] == "正常分区"]
    _hi_zones_l = "、".join(f"{A['zone'][z[0]]['name']}({A['zone'][z[0]]['city']})"
                           f"{A['zone'][z[0]]['nd']}/{A['zone'][z[0]]['n']}="
                           f"{A['zone'][z[0]]['rate'] * 100:.2f}%" for z in _hi_zones)
    _mid_zones_l = "、".join(f"{A['zone'][z[0]]['name']}"
                            f"{A['zone'][z[0]]['rate'] * 100:.2f}%" for z in _mid_zones)
    _hi_stores = sorted([s for s in STORES if A["store"][s["code"]]["verdict"] == "高延误门店"],
                        key=lambda s: -A["store"][s["code"]]["rate"])
    _mid_stores = [s for s in STORES if A["store"][s["code"]]["verdict"] == "关注门店"]
    _hi_stores_l = "、".join(f"{A['store'][s['code']]['name'][:16]}"
                            f"{A['store'][s['code']]['nd']}/{A['store'][s['code']]['n']}="
                            f"{A['store'][s['code']]['rate'] * 100:.1f}%" for s in _hi_stores[:4])
    _snap_str = SNAP.strftime("%Y-%m-%d %H:%M")

    prompt = f"""你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）即时配送监控组的资深延误识别专家。公司上海/杭州/南京3城12个分区{N_STORES}家门店在2026-11-10常规日配日的即时订单履约数据已归集完毕，判定快照时刻{_snap_str}，需要按15分钟粒度（96个扫描批次）识别配送延误并出具结构化Excel监控底稿。请仅依据附件01-05独立完成识别，不要使用外部资料。

必须完成的工作：
1. 建立3城12分区{N_STORES}门店、{N_ORDERS}笔订单、96个15分钟扫描批次的监控口径：未分配超时=创建后15分钟未分配或分配迟滞>15分钟；到店滞留=到店后10分钟未取货（含快照仍在店）；配送中超时=取货后未按承诺+5分钟宽限签收；签收超时=到达顾客后15分钟未完成签收确认；异常取消=骑手/系统/重复/风控取消（客户主动取消除外）。每单只取一个主延误类型，按上述判定优先级。
2. 逐单核验{N_ORDERS}笔订单的订单号、城市/分区/门店、创建/承诺/分配/到店/取货/回传/签收/取消时间戳、扫描批次号、催单次数、门店备货状态、取消原因、实付金额、骑手编号、派单重试次数、分区运力状态与到达顾客标记，确保订单级勾稽闭合。
3. 计算每单延误分钟（各类型按对应SLA口径：未分配=超时分钟-15、滞留=滞留分钟-10、配送中=超承诺分钟-5、签收=等待分钟-15、异常取消=取消时刻-创建时刻），延误档位=ceil(延误分钟/15)。
4. 按分区维度汇总订单数、延误订单数、延误率（保留6位小数）、五类延误计数、延误金额、延误分钟、P0/P1数并分级：延误率>12%判高风险分区、>7%且≤12%判关注分区、≤7%判正常（恰=7%判正常）。
5. 按门店维度执行同口径汇总并分级：延误率>15%判高延误门店、>10%且≤15%判关注门店、≤10%判正常。
6. 按延误类型分布统计五类延误+无延误对照的订单数、延误数、金额、分钟、平均分钟、P0/P1数、异常取消数与占延误订单比；按18类根因分类统计延误数、金额、分钟、P0/P1数、异常取消数与处置建议。
7. 按处置优先级分布统计P0立即/P1优先/P2常规/P3观察/无需处置的涉及订单数、延误订单数、金额、分钟、异常取消数、监控订单金额合计、处置时限与动作；P0=档位≥4或催单≥3且档位≥2或异常取消且实付≥199元或签收超时且档位≥3，P3=异常取消且原因=重复下单/风控拦截（先判P3再P0→P1→P2）。
8. 做归集闭合校验：延误订单数、延误金额合计、延误分钟合计、P0订单数、P1订单数、异常取消订单数六项指标在订单明细层、门店层、分区层、延误类型层、根因分类层、处置优先级层六个层级逐级加总，最大绝对差必须=0（金额/分钟容差0.005）。
9. 覆盖9项边界判例：{B_OIDS.get('B1')}分配迟滞恰15分钟判未分配超时不触发；{B_OIDS.get('B2')}到店滞留恰10分钟判滞留不触发；{B_OIDS.get('B3')}签收恰=承诺+5分钟宽限判配送中超时不触发；{B_OIDS.get('B4')}到达顾客回传距快照恰15分钟判签收超时不触发、归配送中超时；{B_OIDS.get('B5')}客户主动取消判无延误对照；{B_OIDS.get('B6')}配送超时恰46分钟判档位4=P0；{B_OIDS.get('B7')}异常取消实付恰199元判P0；{B_OIDS.get('B8')}未分配订单快照时仍未分配；{B_OIDS.get('B9')}签收超时档位恰2判P1。
10. 输出一份Excel监控底稿，至少包含监控结论总览、分区延误监控、门店延误汇总、订单延误明细、延误类型分布、根因分类统计、处置优先级分布、归集闭合校验、延误监控报告与建议9张工作表。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；六项指标六层闭合，最大绝对差=0；延误率/占比保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐单延误判定、各层分级、闭合差异和处置优先级使用真实Excel公式，并保留可回读的计算结果。"""

    golden = f"""《棉朵BloomBaby_即时配送延误识别监控底稿》目标结论

一、总体结论
监控日2026-11-10（周二常规日配），覆盖上海/杭州/南京3城12分区{N_STORES}门店{N_ORDERS}笔即时订单，按96个15分钟批次扫描，判定快照{_snap_str}。识别延误订单{A['n_delayed']}笔，延误率{A['delay_rate'] * 100:.4f}%，涉及延误金额{A['delayed_amount']:.2f}元、延误分钟合计{A['delayed_minutes']}分钟。六层六指标归集闭合差=0。

二、延误类型分布
未分配超时{_bt[DL_UNASSIGN]}笔、到店滞留{_bt[DL_DWELL]}笔、配送中超时{_bt[DL_TRANSIT]}笔、签收超时{_bt[DL_SIGN]}笔、异常取消{_bt[DL_CANCEL]}笔（客户主动取消不计入延误）。异常取消占延误订单{A['cancel_n'] / A['n_delayed'] * 100:.2f}%。

三、分区风险分布
高风险分区（延误率>12%）：{_hi_zones_l or '无'}；关注分区（>7%）：{_mid_zones_l or '无'}；正常分区{len(_ok_zones)}个（恰=7%压线判正常）。分区延误率分母为当日全部订单（含无延误）。

四、门店风险分布
高延误门店（>15%）：{_hi_stores_l or '无'}；关注门店（>10%）：{len(_mid_stores)}家；其余正常。

五、根因分类结论
18类根因按延误类型逐级判定，TOP5：{_top_root_l}。异常取消根因细分骑手途中放弃/系统超时/重复下单/风控拦截四类；无延误订单根因=—。

六、处置优先级分布
P0立即处置{A['p0_n']}笔（30分钟响应）、P1优先处置{A['p1_n']}笔（2小时处置）、P2常规处置{A['p2_n']}笔（当日归档）、P3观察归档{A['p3_n']}笔；先判P3（重复下单/风控拦截类异常取消）再判P0→P1→P2。

七、归集闭合校验
延误订单数、延误金额合计、延误分钟合计、P0订单数、P1订单数、异常取消订单数六项指标在订单明细层、门店层、分区层、延误类型层、根因分类层、处置优先级层六个归集层级逐级加总，最大绝对差0，全部判定闭合一致。

八、边界判例
9项恰压线与对照判例全部命中：分配恰15分钟/滞留恰10分钟/签收恰承诺+5/回传恰15分钟/客户主动取消对照/配送超时恰46分钟档位4/异常取消恰199元/未分配仍未分配/签收档位恰2，判定方向全部正确。

九、交付物说明
交付物为《棉朵BloomBaby_即时配送延误识别监控底稿.xlsx》，包含监控结论总览、分区延误监控、门店延误汇总、订单延误明细、延误类型分布、根因分类统计、处置优先级分布、归集闭合校验、延误监控报告与建议9张工作表。关键汇总、逐单延误判定、各层分级、闭合差异和处置优先级使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

    steps = [
        "读取附件01任务总账、附件02 SLA与阈值规范、附件04分区门店快照、附件05根因与处置路由规范，锁定3城12分区43门店、1200笔订单、96个15分钟批次的监控口径与五类延误SLA、分级阈值、根因规则、优先级规则和闭合口径。",
        "读取附件03订单履约时间戳台账1200笔，逐单核验订单号、分区门店归属、七类时间戳、批次号、催单/备货/取消/金额/骑手/重试/运力/到达标记，建立订单级索引。",
        "按判定优先级逐单识别主延误类型（未分配超时→到店滞留→签收超时→配送中超时→异常取消→无延误），计算各类型口径延误分钟与延误档位=ceil(分钟/15)，恰压线按低档。",
        "按分区/门店维度汇总订单数、延误数、延误率、五类计数、金额、分钟、P0/P1数并执行>12%/>7%、>15%/>10%分级；按类型/根因/优先级维度归集同口径指标。",
        "按P3优先、P0→P1→P2规则判定处置优先级，统计各级涉及订单数、延误数、金额、分钟、异常取消数、监控金额与处置时限。",
        "做六项指标×六层级归集闭合校验，最大绝对差必须=0；覆盖B1-B9全部边界判例并逐单验证判定方向。",
        "完成逐层复核与公式缓存校验，形成9表结构化Excel监控底稿：结论总览、分区监控、门店汇总、订单明细、类型分布、根因统计、优先级分布、闭合校验、报告建议。",
    ]

    rubrics = [
        ["监控范围与订单台账完整性",
         f"正确识别监控日2026-11-10、判定快照{_snap_str}、上海/杭州/南京3城12分区{N_STORES}门店、{N_ORDERS}笔订单、96个15分钟扫描批次（批次号1-96），逐单使用订单号、城市/分区/门店、七类时间戳、批次号、催单/备货/取消/金额/骑手/重试/运力/到达标记建立索引，无遗漏、无重复、无串项。",
         "即时配送延误识别的首要控制点是订单粒度与监控边界；明细池错误会导致五类延误判定、分区门店分级与六层闭合全部失真。",
         "附件01任务总账；附件03订单履约时间戳台账；交付物「订单延误明细」A-AE列。",
         f"订单总数{N_ORDERS}；分区12个、门店{N_STORES}家；批次号范围1-96；索引误差为0。",
         "门店可多选组合，但每笔订单必须唯一归属一个分区一个门店；时间戳精确到分钟，空值=环节未发生。",
         "把1200笔误作其他数量、批次号越界、时间戳串列（如把承诺时间当签收时间）、漏掉取消/到达标记列。"],
        ["五类延误识别与SLA判定执行",
         f"按判定优先级逐单识别主延误类型：未分配超时{_bt[DL_UNASSIGN]}笔（创建>15分钟未分配或分配迟滞>15分钟）、到店滞留{_bt[DL_DWELL]}笔（到店>10分钟未取货含快照在店）、配送中超时{_bt[DL_TRANSIT]}笔（取货后超承诺+5分钟宽限）、签收超时{_bt[DL_SIGN]}笔（到达顾客>15分钟未签收）、异常取消{_bt[DL_CANCEL]}笔（骑手/系统/重复/风控取消，客户主动取消除外）；每单只取一个主类型。",
         "五类延误的SLA口径与判定顺序是全部下游统计的分子来源；顺序或阈值错误会把同一订单重复计入多类或漏判。",
         "附件02 SLA与阈值规范；附件05延误类型定义；交付物「订单延误明细」Y/Z列。",
         f"延误订单合计{A['n_delayed']}笔；五类计数{_bt[DL_UNASSIGN]}/{_bt[DL_DWELL]}/{_bt[DL_TRANSIT]}/{_bt[DL_SIGN]}/{_bt[DL_CANCEL]}；客户主动取消判无延误。",
         "判定顺序可等价表述但必须保证未分配>滞留>签收>配送中>取消的优先级语义；恰=阈值判不触发。",
         "把客户主动取消计入异常取消、到店滞留与配送中超时重复计数、签收超时与配送中超时顺序颠倒、用≥判定恰压线。"],
        ["延误分钟与档位计算精度",
         f"逐单计算延误分钟：未分配=超时分钟-15、滞留=滞留分钟-10、配送中=超承诺分钟-5、签收=等待分钟-15、异常取消=取消时刻-创建时刻；延误档位=ceil(延误分钟/15)；全量延误分钟合计{A['delayed_minutes']}分钟。",
         "延误分钟是档位、优先级与分钟合计指标的唯一来源；口径错位会导致档位跳档与闭合差异。",
         "附件02判定口径；交付物「订单延误明细」AA/AB列。",
         f"延误分钟合计{A['delayed_minutes']}；档位=ceil(分钟/15)，恰15/30/45分钟对应档位1/2/3。",
         "分钟可用秒换算但须一致；档位可用ROUNDUP等价实现。",
         "各类型统一减15分钟、异常取消用签收时间而非取消时间、档位用floor或round而非ceil。"],
        ["分区/门店延误率分级判定",
         f"分区维度：延误率>12%判高风险分区、>7%且≤12%判关注分区、≤7%判正常（恰=7%判正常），共{A['zone_high']}个高风险、{A['zone_mid']}个关注、{A['zone_ok']}个正常；门店维度：>15%判高延误门店、>10%且≤15%判关注门店、≤10%判正常，共{A['store_high']}个高延误、{A['store_mid']}个关注。",
         "分区门店分级是运力调度与门店整改的直接依据；阈值边界与分母口径错误会导致风险对象错判。",
         "附件05异常分级判定；交付物「分区延误监控」「门店延误汇总」判定列。",
         f"分区层延误订单合计{A['n_delayed']}；门店层延误订单合计{A['n_delayed']}；延误率=延误订单数/当日全部订单。",
         "延误率可用百分数或小数比率表述但须一致；恰压线按低档；分母为该分区/门店当日全部订单（含无延误）。",
         "把7%/12%/10%/15%阈值混用、用延误订单数作分母、恰=阈值判高一档。"],
        ["根因分类判定执行",
         f"按延误类型与订单字段逐级判定18类根因：未分配按重试≥3/运力告急/紧张/充足分四类；到店滞留按缺货待补/备货中打包慢/正常分三类；配送中超时按已到顾客签收偏慢/回传中断>10分钟/运力告急/紧张/充足分五类；签收超时按催单≥3分两类；异常取消按骑手/系统/重复/风控分四类；无延误=—。TOP5：{_top_root_l}。",
         "根因把延误订单转化为可路由的责任对象；判定顺序与字段映射错误会导致归因结构失真。",
         "附件05根因分类规则；交付物「根因分类统计」表。",
         f"根因层延误订单合计{A['n_delayed']}；根因类别数{A['root_kinds']}；各根因延误数/金额/分钟/P0/P1/异常取消数齐全。",
         "根因标签可增删别名但必须与附件05规范逐字一致；配送中超时须先判签收偏慢/回传中断再判运力拥堵。",
         "把NORM类根因计入异常结构、关键词/字段映射颠倒、异常取消根因漏掉风控拦截。"],
        ["处置优先级分级判定",
         f"按先P3再P0→P1→P2判定：P3=异常取消且原因=重复下单/风控拦截；P0=档位≥4或催单≥3且档位≥2或异常取消且实付≥199元或签收超时且档位≥3；P1=档位≥2或催单≥2或异常取消或到店滞留且缺货待补；P2=其余延误；无延误=—。实算P0{A['p0_n']}笔、P1{A['p1_n']}笔、P2{A['p2_n']}笔、P3{A['p3_n']}笔。",
         "优先级决定30分钟/2小时/当日/归档的处置时限；判定顺序错误会把本应P3的订单误升P0。",
         "附件05处置优先级判定；交付物「处置优先级分布」表。",
         f"P0{A['p0_n']}/P1{A['p1_n']}/P2{A['p2_n']}/P3{A['p3_n']}；各级涉及订单数合计{N_ORDERS}。",
         "优先级标签可用P0-P3+—；判定条件可等价表述但P3必须先于P0判定。",
         "P3与P0顺序颠倒、异常取消一律判P1忽略金额/原因细分、无延误订单误赋优先级。"],
        ["归集闭合校验与勾稽验证",
         "延误订单数、延误金额合计、延误分钟合计、P0订单数、P1订单数、异常取消订单数六项指标在订单明细层、门店层、分区层、延误类型层、根因分类层、处置优先级层六个层级逐级加总，最大绝对差必须=0（金额/分钟容差0.005）。",
         "六层闭合是底稿可信度的门禁；任一层级差异非零说明归集口径或明细存在缺漏。",
         "附件05归集闭合口径；交付物「归集闭合校验」表。",
         f"六指标×六层级全部闭合一致；明细层延误{A['n_delayed']}笔、金额{A['delayed_amount']:.2f}元、分钟{A['delayed_minutes']}、P0{A['p0_n']}、P1{A['p1_n']}、异常取消{A['cancel_n']}。",
         "归因层只含真实根因（无延误=—不计入延误合计）；金额/分钟差异容差0.005，计数差异必须=0。",
         "只校验订单数不校验金额分钟、类型层漏掉无延误对照行导致订单总数不闭合、差异行判定写反。"],
        ["边界判例与恰压线处理",
         f"覆盖全部判例：{B_OIDS.get('B1')}分配迟滞恰15分钟判未分配超时不触发；{B_OIDS.get('B2')}到店滞留恰10分钟判滞留不触发；{B_OIDS.get('B3')}签收恰=承诺+5分钟宽限判配送中超时不触发；{B_OIDS.get('B4')}到达回传距快照恰15分钟判签收超时不触发归配送中超时；{B_OIDS.get('B5')}客户主动取消判无延误；{B_OIDS.get('B6')}配送超时恰46分钟判档位4=P0；{B_OIDS.get('B7')}异常取消实付恰199元判P0；{B_OIDS.get('B8')}未分配订单快照时仍未分配；{B_OIDS.get('B9')}签收超时档位恰2判P1。",
         "边界判例是口径正确性的试金石；恰压线方向判反或闭区间处理错误会直接判FAIL。",
         "附件02精度与边界；交付物「订单延误明细」相关行。",
         "9个判例全部命中且判定方向正确；所有SLA与阈值严格大于才升档，恰=阈值判低档/不触发。",
         "允许用等价时间表达（如秒换算）但判定方向不得改变；判例订单号可不同但判例类型必须齐全。",
         "恰压线判触发、客户主动取消误判异常取消、未分配仍未分配误判其他类型、199元/46分钟/15分钟边界方向反。"],
        ["交付物结构、真实公式与可复算性",
         f"交付物须为9表结构化Excel底稿（监控结论总览/分区延误监控/门店延误汇总/订单延误明细/延误类型分布/根因分类统计/处置优先级分布/归集闭合校验/延误监控报告与建议），关键汇总、逐单延误判定、各层分级、闭合差异使用真实Excel公式并保留可回读缓存值。",
         "真实公式+缓存是可审计复算的硬要求；纯数值粘贴无法支撑逐单证据链复核。",
         "交付物全部工作表；tmp/stats.json公式统计。",
         f"公式单元格{formula_nodes}个、缓存回读零误差、语义复核零误差。",
         "允许调整列顺序与表格版式，但判定口径、阈值、闭合层级不得改变。",
         "关键汇总写死数值无公式、公式无缓存值、工作表缺失或表名不符。"],
        ["即时配送延误治理建议与核算纪律（加分项）",
         "提出至少1条基于实算结果的执行建议，如告急/紧张分区运力预警与跨区调度预案、门店缺货待补品类备货预警、签收链路与定位回传稳定性专项排查、异常取消逐单归因联动风控/客服复盘、延误档位≥4订单30分钟内闭环响应。",
         "加分项考察把监控底稿转化为配送延误治理动作的能力。",
         "交付物「延误监控报告与建议」表。",
         "建议必须引用具体分区、门店、延误类型、根因或优先级分布数据，不得空泛。",
         "允许等价建议，如按根因路由至派单/门店/配送/客服专项组闭环。",
         "只复述总数、无数据支撑，或建议忽略SLA与阈值约束——不构成加分。"],
    ]

    spec = {
        "tid": TID,
        "s2": "即时配送调度监控工作流",
        "s3": "识别即时配送延误",
        "industry": "零售电商",
        "meta_hit": False,
        "skill_desc": "",
        "roles": "",
        "ability_options": "",
        "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
        "ability_pick": [],
        "qualification": "8年以上即时配送/同城零售履约监控经验，主导过多城市多分区即时配送延误识别体系建设、未分配/滞留/配送中/签收/取消五类延误SLA判定、延误率分区门店分级、根因归因与处置优先级分级、归集闭合校验；熟悉派单调度、门店备货打包、骑手配送、签收确认、异常取消全链路口径，能够把配送异常转化为可审计的监控工作底稿。",
        "prompt": prompt,
        "attach_list": "附件01_即时配送延误监控任务总账.xlsx；附件02_延误判定SLA与阈值规范.xlsx；附件03_即时订单履约时间戳台账.xlsx；附件04_分区门店运力备货快照.xlsx；附件05_延误根因分类与处置路由规范.xlsx",
        "long_attach1": "5份附件分别承载即时配送延误监控任务总账与期间口径、五类延误SLA与分区门店分级阈值、1200笔订单履约时间戳台账、12分区43门店运力备货快照、18类根因与P0-P3处置路由规范。延误识别必须跨附件关联时间事实、SLA阈值、根因规则、优先级规则和归集口径，缺少任一附件都无法唯一复算延误分钟、类型判定、分区门店分级、根因归因或六层闭合校验，因此必须作为长附件提供。",
        "steps": steps,
        "golden": golden,
        "deliverable": f"{ENTITY}_即时配送延误识别监控底稿.xlsx",
        "long_attach2": "理想回复附件是完整Excel延误监控底稿，内含1200笔订单的逐单延误类型/分钟/档位/根因/优先级复算、五类延误分布、12分区43门店延误率分级、18类根因统计、P0-P3处置优先级分布、六项指标六层闭合校验和9个边界判例，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐单证据链、COUNTIFS/SUMIFS复核、时间截断判定和金额勾稽，因此必须提供。",
        "rubrics": rubrics,
        "online": False,
        "difficulty": "high",
        "position": "即时配送监控专员",
    }
    with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=1)
    print("spec.json written")

    # ============================================================
    # 十六、TASK.md 与 docs/tasks 档案
    # ============================================================
    TODAY = date.today().isoformat()
    ability_text = "待领题后按平台技能能力选项勾选（spec-pending）"
    _bt_s = "、".join(f"{t}{_bt[t]}笔" for t in DELAY_TYPES)
    _pri_s = (f"P0立即处置{A['p0_n']}笔、P1优先处置{A['p1_n']}笔、"
              f"P2常规处置{A['p2_n']}笔、P3观察归档{A['p3_n']}笔")
    task_md = f'''---
title: 识别即时配送延误 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别即时配送延误 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 即时配送调度监控工作流 |
| 三级Skill | 识别即时配送延误 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10条为加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）即时配送监控组：对上海/杭州/南京3城12分区{N_STORES}门店在2026-11-10常规日配日的{N_ORDERS}笔即时订单做延误识别，按96个15分钟批次扫描、判定快照{_snap_str}。任务链路为订单台账核验→五类延误SLA判定→延误分钟与档位→分区/门店延误率分级→18类根因归因→P0-P3处置优先级→六项指标六层闭合校验→9项恰压线边界判例→9表结构化Excel监控底稿。

meta 说明：本题为 wave_85 P2（T4），`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 场景区隔

- 本题是**常规日配全量延误识别**（3城12分区1200单、五类延误SLA判定、分区门店分级、根因归因、处置优先级、六层闭合），与同波 T5 `7709037509585669930` 的**暴雨事件驱动专项**区隔：T5 仅覆盖气象预警生效分区与周末晚高峰场景，做天气豁免判定与应急四清单（可豁免/需安抚/需增援/需关闭接单）；本题不做天气豁免与应急分流，覆盖常规日配全量订单。
- 与同波其他即时配送题也不同：本题只做延误识别与监控底稿，不做运力调度指令下发或赔付测算。

## 关键数字（tmp/stats.json 实算）

- 监控规模：3城（上海/杭州/南京）12分区{N_STORES}门店、{N_ORDERS}笔订单、96个15分钟批次、订单创建时段07:00-23:00、判定快照{_snap_str}。
- 延误：延误订单{A['n_delayed']}笔、延误率{A['delay_rate'] * 100:.4f}%；类型分布{_bt_s}。
- 金额/分钟：延误金额合计{A['delayed_amount']:.2f}元、延误分钟合计{A['delayed_minutes']}分钟。
- 分区判定：高风险{A['zone_high']}个（{_hi_zones_l or '无'}）、关注{A['zone_mid']}个（{_mid_zones_l or '无'}）、正常{A['zone_ok']}个（恰=7%压线判正常）。
- 门店判定：高延误{A['store_high']}家、关注{A['store_mid']}家。
- 根因：{A['root_kinds']}类根因，TOP5 {_top_root_l}。
- 优先级：{_pri_s}。
- 闭合校验：六项指标×六层级全部闭合，最大绝对差0。
- 交付物公式：{formula_nodes}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_即时配送延误监控任务总账.xlsx、附件02_延误判定SLA与阈值规范.xlsx、附件03_即时订单履约时间戳台账.xlsx、附件04_分区门店运力备货快照.xlsx、附件05_延误根因分类与处置路由规范.xlsx
- `deliverables/`（1）：{ENTITY}_即时配送延误识别监控底稿.xlsx（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
    open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

    doc_md = f'''---
title: 识别即时配送延误 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 识别即时配送延误

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 即时配送调度监控工作流 |
| 三级Skill | 识别即时配送延误 |
| 场景 | 棉朵BloomBaby 3城12分区43门店1200笔即时订单常规日配延误识别：五类延误SLA判定、延误分钟与档位、分区门店延误率分级、18类根因归因、P0-P3处置优先级、六项指标六层闭合校验，输出9表结构化Excel监控底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题（T4）是**常规日配全量延误识别**：3城12分区1200单、未分配超时/到店滞留/配送中超时/签收超时/异常取消五类SLA判定、分区门店延误率分级（>12%/>7%、>15%/>10%）、18类根因归因、P0-P3处置优先级、六层闭合校验。
- T5 `7709037509585669930` 是**暴雨事件驱动专项**：仅覆盖气象预警生效分区与周末晚高峰场景，做天气豁免判定与应急四清单（可豁免/需安抚/需增援/需关闭接单），不做常规日配全量五类延误识别与六层闭合。
- 两题同波次但场景、口径、交付物均不同，答案资产独立。

## 关键数字（tmp/stats.json 实算）

- 规模：3城、12分区、{N_STORES}门店、{N_ORDERS}订单、96批次；监控日2026-11-10、快照{_snap_str}。
- 延误：{A['n_delayed']}笔、{A['delay_rate'] * 100:.4f}%；{_bt_s}。
- 金额/分钟：{A['delayed_amount']:.2f}元、{A['delayed_minutes']}分钟。
- 分区：高风险{A['zone_high']}（{_hi_zones_l or '无'}）、关注{A['zone_mid']}（{_mid_zones_l or '无'}）、正常{A['zone_ok']}。
- 门店：高延误{A['store_high']}、关注{A['store_mid']}。
- 根因：{A['root_kinds']}类，TOP5 {_top_root_l}。
- 优先级：{_pri_s}。
- 闭合：六项×六层最大绝对差0；公式{formula_nodes}个、缓存零误差。

## 边界判例

- {B_OIDS.get('B1')}：分配迟滞恰15分钟，未分配超时不触发（恰=阈值判低档）。
- {B_OIDS.get('B2')}：到店滞留恰10分钟，滞留不触发。
- {B_OIDS.get('B3')}：签收恰=承诺+5分钟宽限，配送中超时不触发。
- {B_OIDS.get('B4')}：到达顾客回传距快照恰15分钟，签收超时不触发、归配送中超时。
- {B_OIDS.get('B5')}：客户主动取消，判无延误对照。
- {B_OIDS.get('B6')}：配送超时恰46分钟，档位4=P0。
- {B_OIDS.get('B7')}：异常取消实付恰199元，判P0（≥199含边界）。
- {B_OIDS.get('B8')}：未分配订单快照时仍未分配，归未分配超时。
- {B_OIDS.get('B9')}：签收超时档位恰2，判P1（签收P0需档位≥3）。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_即时配送延误监控任务总账.xlsx, 附件02_延误判定SLA与阈值规范.xlsx, 附件03_即时订单履约时间戳台账.xlsx, 附件04_分区门店运力备货快照.xlsx, 附件05_延误根因分类与处置路由规范.xlsx |
| `deliverables/`（GT） | {ENTITY}_即时配送延误识别监控底稿.xlsx（9表：监控结论总览/分区延误监控/门店延误汇总/订单延误明细/延误类型分布/根因分类统计/处置优先级分布/归集闭合校验/延误监控报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
    doc_dir = os.path.join(ROOT, "docs", "tasks")
    os.makedirs(doc_dir, exist_ok=True)
    doc_path = os.path.join(doc_dir, f"{TID}.md")
    open(doc_path, "w", encoding="utf-8").write(doc_md)
    print("TASK.md + docs/tasks written")

    # ============================================================
    # 十七、禁用品牌词扫描（xlsx 内部 XML + 全部文本产物）
    # ============================================================
    BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]

    def scan_forbidden():
        hits, paths = [], []
        for base, dirs, files in os.walk(PKG):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            for fn in files:
                paths.append(os.path.join(base, fn))
        if os.path.exists(doc_path):
            paths.append(doc_path)
        for p in dict.fromkeys(paths):
            if p.endswith(".xlsx"):
                with zipfile.ZipFile(p) as z:
                    text = "\n".join(z.read(n).decode("utf-8", "ignore")
                                    for n in z.namelist() if n.endswith(".xml"))
            else:
                text = open(p, encoding="utf-8", errors="ignore").read()
            for word in BANNED:
                if word in text:
                    hits.append((os.path.relpath(p, PKG), word))
        return hits

    brand_hits = scan_forbidden()
    assert not brand_hits, brand_hits
    stats["banned_hits"] = brand_hits
    stats["assertions"]["banned_token_scan_clean"] = True
    assert all(stats["assertions"].values())
    with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
    print("stats.json written; assertions all pass")
    print("ALL DONE")
    return stats


if __name__ == "__main__":
    main()

