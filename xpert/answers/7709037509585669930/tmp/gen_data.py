#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509585669930 即时配送调度监控工作流 > 识别即时配送延误（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴即时零售暴雨天气叠加周末高峰延误专项——
      2026-03-14（周六）上海气象预警生效的6个高单量分区晚高峰（18:00-20:30下单）
      母婴应急商品订单延误识别；按降雨等级/路面积水/骑手出勤率/门店拣货打包时长/
      交通管制/用户催单/订单紧急度区分天气不可抗力/运力不足/门店备货慢/派单路径异常，
      输出可豁免延误/需主动安抚/需跨区增援/需升级关闭接单四类清单。
      与 T4（常规日配3城12分区15分钟粒度监控）区隔：本题是天气事件驱动专项，
      判定重点为豁免口径与应急处置动作。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import math
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime, time as dtime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037509585669930"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
EVENT_DATE = date(2026, 3, 14)          # 周六
WIN_LABEL = "18:00-20:30下单/23:00前完结复盘"
ORDER_WIN_LO, ORDER_WIN_HI = 0, 150    # 下单分钟区间（相对18:00）
PEAK_LO, PEAK_HI = 60, 120             # 晚高峰 19:00-20:00（相对18:00）
SLA_MIN = 45                           # 统一承诺时效（下单+45min=承诺送达）
EXEMPT_CAP = 60                        # 可豁免延误上限（分钟，含端点）
DISPATCH_ANOMALY_MIN = 45              # 派单等待>45min → 派单路径异常
PICK_EXCESS_MIN = 15                   # 取货腿 > 分区拣货基准+15min → 门店备货慢
ATTENDANCE_CAP = Decimal("0.80")       # 出勤率<80% → 运力不足（分区级）
PICK_NORM_MIN = 12                     # 拣货基准>=12min → 门店备货慢（分区级）
DETOUR_NORM = Decimal("1.25")          # 绕行系数>=1.25 → 派单路径异常（分区级）
W_THRESH = 5                           # 气象严重度>=5 → 天气不可抗力（分区级）
CLOSE_RATE = Decimal("0.95")           # 异常率>=95% → 需升级关闭接单
COMFORT_URGE = 2                       # 催单>=2 → 需主动安抚
HIGH_URGE = 3                          # 催单>=3 → 高风险单（阻断豁免）
EMERG_DELAY = 30                       # 应急商品延误>30min → 需主动安抚
MAIN_SHARE = Decimal("0.30")           # 根因异常占比>=30% → 主要根因
OCCUPY_MIN = 60                        # 单均骑手占用分钟（峰值运力测算口径）

CAUSE_WEATHER = "天气不可抗力"
CAUSE_CAPACITY = "运力不足"
CAUSE_STORE = "门店备货慢"
CAUSE_ROUTE = "派单路径异常"
CAUSES = [CAUSE_WEATHER, CAUSE_CAPACITY, CAUSE_STORE, CAUSE_ROUTE]
ACTION_EXEMPT = "可豁免延误"
ACTION_COMFORT = "需主动安抚"
ACTION_FOLLOW = "常规异常跟进"
ACTION_NORMAL = "正常履约"

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用近期干净包结构）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "hh:mm"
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


def t2f(m):
    """相对18:00的分钟数 -> Excel 时间小数（当日）。"""
    return (1080 + m) / 1440.0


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
        if isinstance(cval, (dtime, datetime)):
            # 时间格式单元格：openpyxl 按 number_format 将小数缓存还原为 time/datetime
            if isinstance(exp, (int, float)):
                frac = ((cval.hour * 3600 + cval.minute * 60 + cval.second
                         + getattr(cval, "microsecond", 0) / 1e6) / 86400.0)
                if abs(frac - float(exp)) > 1e-4:
                    errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
            else:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (date,)):
            if (cval - date(1899, 12, 30)).days != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、分区气象管制与运力基线（6个上海高单量分区）
# 字段：code,name,district,store_code,store_name,riders,attendance,spare,
#       pick_norm,detour,rain,rain_mm,water,control,n_orders,cancel_rate
# ============================================================
RAIN_SCORE = {"蓝色": 1, "黄色": 2, "橙色": 3, "红色": 4}
WATER_SCORE = {"无": 0, "轻微": 1, "中度": 2, "严重": 3}
CTRL_SCORE = {"无": 0, "局部": 1, "全域": 2}

ZONES = [
    dict(code="ZN-PD01", name="张江科学城分区", district="浦东新区",
         store_code="MD-PD01", store_name="棉朵BloomBaby上海张江店",
         riders=44, attendance=Decimal("0.78"), spare=1, pick_norm=10,
         detour=Decimal("1.18"), rain="橙色", rain_mm=46, water="中度", control="局部",
         n_orders=76, cancel_rate=0.060),
    dict(code="ZN-XH02", name="徐汇滨江分区", district="徐汇区",
         store_code="MD-XH02", store_name="棉朵BloomBaby上海徐汇滨江店",
         riders=38, attendance=Decimal("0.74"), spare=0, pick_norm=8,
         detour=Decimal("1.05"), rain="蓝色", rain_mm=12, water="无", control="无",
         n_orders=70, cancel_rate=0.045),
    dict(code="ZN-JA03", name="静安寺商圈分区", district="静安区",
         store_code="MD-JA03", store_name="棉朵BloomBaby上海静安寺店",
         riders=40, attendance=Decimal("0.90"), spare=4, pick_norm=14,
         detour=Decimal("1.08"), rain="黄色", rain_mm=28, water="轻微", control="局部",
         n_orders=76, cancel_rate=0.035),
    dict(code="ZN-PT04", name="普陀长寿路分区", district="普陀区",
         store_code="MD-PT04", store_name="棉朵BloomBaby上海长寿路店",
         riders=36, attendance=Decimal("0.93"), spare=5, pick_norm=7,
         detour=Decimal("1.25"), rain="蓝色", rain_mm=10, water="轻微", control="无",
         n_orders=66, cancel_rate=0.030),
    dict(code="ZN-MH05", name="莘庄商务分区", district="闵行区",
         store_code="MD-MH05", store_name="棉朵BloomBaby上海莘庄店",
         riders=34, attendance=Decimal("0.71"), spare=0, pick_norm=9,
         detour=Decimal("1.25"), rain="橙色", rain_mm=52, water="严重", control="全域",
         n_orders=62, cancel_rate=0.080),
    dict(code="ZN-BS06", name="宝山大华分区", district="宝山区",
         store_code="MD-BS06", store_name="棉朵BloomBaby上海大华店",
         riders=35, attendance=Decimal("0.96"), spare=3, pick_norm=8,
         detour=Decimal("1.12"), rain="黄色", rain_mm=30, water="中度", control="局部",
         n_orders=70, cancel_rate=0.055),
]
ZONE_BY_CODE = {z["code"]: z for z in ZONES}
ZONE_CODES = [z["code"] for z in ZONES]
N_ORDERS_TARGET = sum(z["n_orders"] for z in ZONES)

EMERG_CATS = ["婴儿奶粉", "纸尿裤", "婴幼儿辅食"]
NORM_CATS = ["婴童洗护", "寝居服饰", "益智玩具", "孕产用品"]

# 取消原因 -> 根因映射（附件05同口径）；16条原因文本全唯一，避免映射歧义
CANCEL_POOL = {
    CAUSE_WEATHER: [
        ("暴雨预警升级-区域管制无法履约", 0.55),
        ("恶劣天气骑手集中拒单", 0.25),
        ("门店断电备货中断", 0.10),
        ("雷雨天气道路积水无法通行", 0.10),
    ],
    CAUSE_CAPACITY: [
        ("长时间无法派单-运力耗尽", 0.55),
        ("骑手拒单-配送范围收缩", 0.20),
        ("门店拣货延迟无法按时取货", 0.15),
        ("派单系统异常-重复派单失败", 0.10),
    ],
    CAUSE_STORE: [
        ("门店拣货打包延迟-缺货复核", 0.45),
        ("高峰运力紧张无法派单", 0.30),
        ("派单系统异常-路径计算失败", 0.15),
        ("暴雨预警升级-局部管制", 0.10),
    ],
    CAUSE_ROUTE: [
        ("派单系统异常-绕行路径反复", 0.50),
        ("积水路段无法通行-改派失败", 0.25),
        ("长时间无法派单-运力紧张", 0.15),
        ("门店拣货延迟", 0.10),
    ],
}
CANCEL_MAP = {}
for _cause, _pool in CANCEL_POOL.items():
    for _reason, _w in _pool:
        CANCEL_MAP[_reason] = _cause
_all_reasons = [r for _pool in CANCEL_POOL.values() for r, _w in _pool]
assert len(_all_reasons) == len(set(_all_reasons)) == 16, "取消原因须全唯一"
assert set(CANCEL_MAP) == set(_all_reasons)
# 有序唯一映射表（附件05与交付物共用同一来源）
CANCEL_REASON_ROWS = [(r, CANCEL_MAP[r]) for r in _all_reasons]


def weather_score(z):
    return RAIN_SCORE[z["rain"]] + WATER_SCORE[z["water"]] + CTRL_SCORE[z["control"]]


def zone_primary(z):
    """分区主根因：与交付物「分区气象与运力底表」S列公式同口径。"""
    if weather_score(z) >= W_THRESH:
        return CAUSE_WEATHER
    if z["attendance"] < ATTENDANCE_CAP:
        return CAUSE_CAPACITY
    if z["pick_norm"] >= PICK_NORM_MIN:
        return CAUSE_STORE
    if D(z["detour"]) >= DETOUR_NORM:
        return CAUSE_ROUTE
    return CAUSE_CAPACITY  # 兜底（本数据不触发，断言兜底）


ZONE_PRIMARY = {z["code"]: zone_primary(z) for z in ZONES}

# ============================================================
# 三、订单监控明细生成（输入事实，不含派生结果）
# ============================================================
def gen_orders():
    rng = random.Random(20260314)
    orders = []
    seq = 0
    for z in ZONES:
        zc = z["code"]
        zp = ZONE_PRIMARY[zc]
        w = weather_score(z)
        # 分区气象/运力效果（与根因规则同源；W越高天气拖累越大）
        if w >= W_THRESH:
            wf = w - 4
            wait_extra = (2 + 2 * wf, 6 + 3 * wf)
            deliv_extra = (5 + 2 * wf, 8 + 3 * wf)
        elif z["attendance"] < ATTENDANCE_CAP:
            wait_extra = (3, 8)     # 50%概率正常等待；50%走下方长等待分支
            deliv_extra = (3, 8)
        elif D(z["detour"]) >= DETOUR_NORM:
            wait_extra = (3, 8)
            deliv_extra = (3, 9)
        else:
            wait_extra = (2, 7)     # 门店备货慢分区：拣货时长承担主延误
            deliv_extra = (1, 5)
        for _ in range(z["n_orders"]):
            seq += 1
            order_min = int(rng.triangular(ORDER_WIN_LO + 10, ORDER_WIN_HI, 85))
            # 避开晚高峰计数边界分钟（19:00/20:00整点）
            if order_min in (PEAK_LO, PEAK_HI):
                order_min += 1
            goods = "应急商品" if rng.random() < 0.09 else "常规商品"
            cat = rng.choice(EMERG_CATS if goods == "应急商品" else NORM_CATS)
            if goods == "应急商品":
                urgency = "高" if rng.random() < 0.75 else "中"
            else:
                urgency = rng.choices(["中", "低"], weights=[55, 45])[0]
            amount = q2(D(rng.uniform(120, 480)) if goods == "应急商品"
                        else D(rng.uniform(35, 260)))
            r = rng.random()
            urge = 0 if r < 0.55 else (1 if r < 0.80 else (2 if r < 0.92 else (3 if r < 0.97 else 4)))
            o = dict(
                oid=f"OD{EVENT_DATE:%m%d}-{seq:04d}", zone=zc, zone_name=z["name"],
                district=z["district"], store_code=z["store_code"], store_name=z["store_name"],
                goods=goods, cat=cat, urgency=urgency, amount=amount,
                order_min=order_min, promise_min=order_min + SLA_MIN,
                assign_min=None, pickup_min=None, sign_min=None,
                status="已签收", urge=urge, cancel_reason=None,
            )
            if rng.random() < z["cancel_rate"]:
                pool = CANCEL_POOL[zp]
                reasons = [p[0] for p in pool]
                weights = [p[1] for p in pool]
                o["status"] = "已取消"
                o["cancel_reason"] = rng.choices(reasons, weights=weights)[0]
                if rng.random() < 0.70:  # 约七成取消单已完成派单
                    o["assign_min"] = order_min + rng.randint(6, 30)
            else:
                if zp == CAUSE_CAPACITY and rng.random() < 0.50:
                    wait_add = rng.randint(10, 34)   # 运力耗尽时段长等待
                else:
                    wait_add = rng.randint(*wait_extra)
                assign_wait = rng.randint(2, 5) + wait_add
                travel = rng.randint(5, 8)
                pick = max(3, int(round(rng.gauss(z["pick_norm"], 2.0))))
                pickup_leg = travel + pick
                delivery = max(8, int(rng.uniform(11, 17) * float(z["detour"]))
                               + rng.randint(*deliv_extra) + rng.randint(0, 3))
                o["assign_min"] = order_min + assign_wait
                o["pickup_min"] = o["assign_min"] + pickup_leg
                o["sign_min"] = o["pickup_min"] + delivery
            orders.append(o)
    return orders


ORDERS = gen_orders()
assert len(ORDERS) == N_ORDERS_TARGET == 420, len(ORDERS)


def derive(o):
    """由原始时间字段派生腿长/延误/根因/处置（与交付物公式同口径）。"""
    z = ZONE_BY_CODE[o["zone"]]
    o["dispatch_wait"] = (o["assign_min"] - o["order_min"]
                          if o["assign_min"] is not None else None)
    o["pickup_leg"] = (o["pickup_min"] - o["assign_min"]
                       if (o["assign_min"] is not None and o["pickup_min"] is not None) else None)
    o["delivery_leg"] = (o["sign_min"] - o["pickup_min"]
                         if (o["pickup_min"] is not None and o["sign_min"] is not None) else None)
    o["delay"] = (o["sign_min"] - o["promise_min"]
                  if o["status"] == "已签收" else None)
    exception = (o["status"] == "已取消"
                 or (o["status"] == "已签收" and o["delay"] > 0))
    if not exception:
        o["cause"] = "—"
        o["action"] = ACTION_NORMAL
        return
    zp = ZONE_PRIMARY[o["zone"]]
    if o["status"] == "已取消":
        o["cause"] = CANCEL_MAP[o["cancel_reason"]]
    elif zp == CAUSE_WEATHER:
        o["cause"] = CAUSE_WEATHER
    elif o["dispatch_wait"] is not None and o["dispatch_wait"] > DISPATCH_ANOMALY_MIN:
        o["cause"] = CAUSE_ROUTE
    elif (o["pickup_leg"] is not None
          and o["pickup_leg"] > z["pick_norm"] + PICK_EXCESS_MIN):
        o["cause"] = CAUSE_STORE
    else:
        o["cause"] = zp
    high_touch = (o["urge"] >= HIGH_URGE
                  or (o["goods"] == "应急商品" and o["status"] == "已签收"
                      and (o["delay"] or 0) > EMERG_DELAY)
                  or (o["status"] == "已取消" and o["goods"] == "应急商品"))
    exempt = (o["status"] == "已签收" and o["cause"] == CAUSE_WEATHER
              and o["delay"] <= EXEMPT_CAP and not high_touch)
    comfort = (o["urge"] >= COMFORT_URGE
               or (o["goods"] == "应急商品" and o["status"] == "已签收"
                   and (o["delay"] or 0) > EMERG_DELAY)
               or (o["status"] == "已取消" and o["goods"] == "应急商品"))
    # 处置优先级：安抚（主动客户关怀）高于豁免（被动免考核）；豁免单若含高风险信号已被安抚拦截
    if comfort:
        o["action"] = ACTION_COMFORT
    elif exempt:
        o["action"] = ACTION_EXEMPT
    else:
        o["action"] = ACTION_FOLLOW


# ============================================================
# 四、边界判例工程（恰压线/恰超界判例，构成评分点）
# ============================================================
def find_order(pred, exclude=()):
    for o in ORDERS:
        if o["oid"] not in exclude and pred(o):
            return o
    return None


BOUNDARY = {}
_ex = set()

# B1 正常履约边界：延误恰=0（普陀分区，路线异常但准时送达）
o = find_order(lambda x: x["zone"] == "ZN-PT04" and x["status"] == "已签收"
               and x["sign_min"] - x["pickup_min"] >= 12
               and x["promise_min"] - x["pickup_min"] >= 15, _ex)
assert o is not None
o["sign_min"] = o["promise_min"]          # delay=0
o["_b"] = "B1_延误恰0min判正常履约"
_ex.add(o["oid"]); BOUNDARY["delay0"] = o

# B2 可豁免边界：天气分区延误恰=60min（张江，常规商品低催单）
o = find_order(lambda x: x["zone"] == "ZN-PD01" and x["status"] == "已签收"
               and x["goods"] == "常规商品" and x["urge"] <= 1
               and x["sign_min"] - x["pickup_min"] >= 15, _ex)
assert o is not None
o["sign_min"] = o["promise_min"] + EXEMPT_CAP   # delay=60
o["_b"] = "B2_天气延误恰60min判可豁免"
_ex.add(o["oid"]); BOUNDARY["exempt60"] = o

# B3 豁免上界外：天气分区延误恰=61min（张江，常规商品低催单→常规跟进）
o = find_order(lambda x: x["zone"] == "ZN-PD01" and x["status"] == "已签收"
               and x["goods"] == "常规商品" and x["urge"] <= 1
               and x["sign_min"] - x["pickup_min"] >= 15, _ex)
assert o is not None
o["sign_min"] = o["promise_min"] + EXEMPT_CAP + 1  # delay=61
o["_b"] = "B3_天气延误61min超豁免上限判常规跟进"
_ex.add(o["oid"]); BOUNDARY["delay61"] = o

# B4 派单等待恰=45min（徐汇运力分区→不触发路径异常，保持取货/配送腿不变→仍归运力不足）
o = find_order(lambda x: x["zone"] == "ZN-XH02" and x["status"] == "已签收"
               and x["assign_min"] is not None and x["pickup_min"] is not None
               and x["sign_min"] is not None
               and x["sign_min"] - x["promise_min"] > 15
               and x["pickup_min"] - x["assign_min"]
               <= ZONE_BY_CODE["ZN-XH02"]["pick_norm"] + PICK_EXCESS_MIN, _ex)
assert o is not None
_pl = o["pickup_min"] - o["assign_min"]
_dl = o["sign_min"] - o["pickup_min"]
o["assign_min"] = o["order_min"] + DISPATCH_ANOMALY_MIN      # dispatch_wait=45
o["pickup_min"] = o["assign_min"] + _pl
o["sign_min"] = o["pickup_min"] + _dl
o["_b"] = "B4_派单等待恰45min不触发路径异常仍归运力不足"
_ex.add(o["oid"]); BOUNDARY["dispatch45"] = o

# B5 派单等待=46min（徐汇→派单路径异常覆盖分区主因）
o = find_order(lambda x: x["zone"] == "ZN-XH02" and x["status"] == "已签收"
               and x["assign_min"] is not None and x["pickup_min"] is not None
               and x["sign_min"] is not None
               and x["sign_min"] - x["promise_min"] > 15, _ex)
assert o is not None
_pl = o["pickup_min"] - o["assign_min"]
_dl = o["sign_min"] - o["pickup_min"]
o["assign_min"] = o["order_min"] + DISPATCH_ANOMALY_MIN + 1  # dispatch_wait=46
o["pickup_min"] = o["assign_min"] + _pl
o["sign_min"] = o["pickup_min"] + _dl
o["_b"] = "B5_派单等待46min判派单路径异常"
_ex.add(o["oid"]); BOUNDARY["dispatch46"] = o

# B6 取货腿恰=分区拣货基准+15（普陀 pick_norm=7 → 22min，不触发备货慢覆盖→仍归路径异常）
o = find_order(lambda x: x["zone"] == "ZN-PT04" and x["status"] == "已签收"
               and x["assign_min"] is not None and x["pickup_min"] is not None
               and x["sign_min"] is not None
               and x["assign_min"] - x["order_min"] <= DISPATCH_ANOMALY_MIN, _ex)
assert o is not None
_pl = o["pickup_min"] - o["assign_min"]
_dl = o["sign_min"] - o["pickup_min"]
_tgt = ZONE_BY_CODE["ZN-PT04"]["pick_norm"] + PICK_EXCESS_MIN   # =22
o["pickup_min"] = o["assign_min"] + _tgt
o["sign_min"] = o["pickup_min"] + _dl
o["_b"] = "B6_取货腿恰22min不触发备货慢仍归路径异常"
_ex.add(o["oid"]); BOUNDARY["pickup22"] = o

# B7 取货腿=23min（普陀→门店备货慢覆盖路径异常）
o = find_order(lambda x: x["zone"] == "ZN-PT04" and x["status"] == "已签收"
               and x["assign_min"] is not None and x["pickup_min"] is not None
               and x["sign_min"] is not None
               and x["assign_min"] - x["order_min"] <= DISPATCH_ANOMALY_MIN, _ex)
assert o is not None
_pl = o["pickup_min"] - o["assign_min"]
_dl = o["sign_min"] - o["pickup_min"]
_tgt = ZONE_BY_CODE["ZN-PT04"]["pick_norm"] + PICK_EXCESS_MIN + 1  # =23
o["pickup_min"] = o["assign_min"] + _tgt
o["sign_min"] = o["pickup_min"] + _dl
o["_b"] = "B7_取货腿23min判门店备货慢"
_ex.add(o["oid"]); BOUNDARY["pickup23"] = o

# B8 催单恰=2（普陀延误常规商品→需主动安抚下界）
o = find_order(lambda x: x["zone"] == "ZN-PT04" and x["status"] == "已签收"
               and x["goods"] == "常规商品" and x["urge"] < COMFORT_URGE
               and x["sign_min"] - x["promise_min"] > 0
               and x["sign_min"] - x["promise_min"] <= 20, _ex)
assert o is not None
o["urge"] = COMFORT_URGE
o["_b"] = "B8_催单恰2次判需主动安抚"
_ex.add(o["oid"]); BOUNDARY["urge2"] = o

# B9 应急商品延误恰=30min（普陀→不触发应急安抚，判常规跟进）
o = find_order(lambda x: x["zone"] == "ZN-PT04" and x["status"] == "已签收"
               and x["goods"] == "应急商品" and x["urge"] == 0
               and x["sign_min"] - x["pickup_min"] >= 15, _ex)
assert o is not None
o["sign_min"] = o["promise_min"] + EMERG_DELAY   # delay=30
o["_b"] = "B9_应急商品延误恰30min不触发安抚判常规跟进"
_ex.add(o["oid"]); BOUNDARY["emerg30"] = o

# B10 天气分区应急商品延误35min（张江→高风险单阻断豁免转安抚）
o = find_order(lambda x: x["zone"] == "ZN-PD01" and x["status"] == "已签收"
               and x["goods"] == "应急商品" and x["urge"] <= 1
               and x["sign_min"] - x["pickup_min"] >= 15, _ex)
assert o is not None
o["sign_min"] = o["promise_min"] + EMERG_DELAY + 5  # delay=35
o["_b"] = "B10_天气应急延误35min阻断豁免判需安抚"
_ex.add(o["oid"]); BOUNDARY["emerg35"] = o

for o in ORDERS:
    derive(o)

# 时序合理性断言：已签收单 order<assign<pickup<sign 且腿长在合理区间
for o in ORDERS:
    if o["status"] == "已签收":
        assert o["order_min"] < o["assign_min"] < o["pickup_min"] < o["sign_min"], o["oid"]
        assert 0 < o["dispatch_wait"] <= 90, (o["oid"], o["dispatch_wait"])
        assert 5 <= o["pickup_leg"] <= 70, (o["oid"], o["pickup_leg"])
        assert 5 <= o["delivery_leg"] <= 90, (o["oid"], o["delivery_leg"])
    else:
        assert o["sign_min"] is None and o["pickup_min"] is None, o["oid"]
        if o["assign_min"] is not None:
            assert o["assign_min"] > o["order_min"], o["oid"]

# ============================================================
# 五、多维聚合（分区/根因/处置/延误带）
# ============================================================
def zone_agg(orders_z, z):
    n = len(orders_z)
    signed = sum(1 for o in orders_z if o["status"] == "已签收")
    delayed = [o for o in orders_z if o["status"] == "已签收" and o["delay"] > 0]
    cancelled = [o for o in orders_z if o["status"] == "已取消"]
    peak = sum(1 for o in orders_z if PEAK_LO <= o["order_min"] < PEAK_HI)
    available = int(z["riders"] * z["attendance"])
    required = math.ceil(peak * OCCUPY_MIN / 60)
    gap = max(0, required - available)
    exc_n = len(delayed) + len(cancelled)
    exc_rate = D(exc_n) / D(n)
    close = (z["control"] == "全域") or (exc_rate >= CLOSE_RATE)
    reinforce = (ZONE_PRIMARY[z["code"]] == CAUSE_CAPACITY) and (not close)
    return dict(
        n=n, signed=signed, delayed_n=len(delayed), cancelled_n=len(cancelled),
        exc_n=exc_n, exc_rate=pct6_ratio(exc_n, n),
        delay_min_total=sum(o["delay"] for o in delayed),
        delay_amt=q2(sum(o["amount"] for o in delayed)),
        total_amt=q2(sum(o["amount"] for o in orders_z)),
        cancelled_amt=q2(sum(o["amount"] for o in cancelled)),
        peak=peak, required=required, available=available, gap=gap,
        close=close, reinforce=reinforce,
    )


zone_orders = {zc: [o for o in ORDERS if o["zone"] == zc] for zc in ZONE_CODES}
zone_stats = {zc: zone_agg(zone_orders[zc], ZONE_BY_CODE[zc]) for zc in ZONE_CODES}

# 增援来源：机动骑手余量>=2 且未关闭接单 且非被增援分区自身，按余量降序取前2
donors = {}
for zc in ZONE_CODES:
    if not zone_stats[zc]["reinforce"]:
        continue
    cand = [z for z in ZONES
            if z["code"] != zc and z["spare"] >= 2
            and not zone_stats[z["code"]]["close"]]
    cand.sort(key=lambda z: (-z["spare"], zone_stats[z["code"]]["exc_rate"]))
    donors[zc] = "、".join(z["name"] for z in cand[:2])

closed_zones = [zc for zc in ZONE_CODES if zone_stats[zc]["close"]]
reinforce_zones = [zc for zc in ZONE_CODES if zone_stats[zc]["reinforce"]]

# 处置/根因汇总
cause_orders = {c: [o for o in ORDERS if o["cause"] == c] for c in CAUSES}
action_orders = {
    ACTION_EXEMPT: [o for o in ORDERS if o["action"] == ACTION_EXEMPT],
    ACTION_COMFORT: [o for o in ORDERS if o["action"] == ACTION_COMFORT],
    ACTION_FOLLOW: [o for o in ORDERS if o["action"] == ACTION_FOLLOW],
    ACTION_NORMAL: [o for o in ORDERS if o["action"] == ACTION_NORMAL],
}
exception_orders = [o for o in ORDERS if o["action"] != ACTION_NORMAL]
delayed_orders = [o for o in ORDERS if o["status"] == "已签收" and o["delay"] > 0]
cancelled_orders = [o for o in ORDERS if o["status"] == "已取消"]
TOTAL_AMOUNT = q2(sum(o["amount"] for o in ORDERS))
DELAY_AMOUNT = q2(sum(o["amount"] for o in delayed_orders))
CANCEL_AMOUNT = q2(sum(o["amount"] for o in cancelled_orders))
EXEMPT_AMOUNT = q2(sum(o["amount"] for o in action_orders[ACTION_EXEMPT]))
COMFORT_AMOUNT = q2(sum(o["amount"] for o in action_orders[ACTION_COMFORT]))
FOLLOW_AMOUNT = q2(sum(o["amount"] for o in action_orders[ACTION_FOLLOW]))
DELAY_MIN_TOTAL = sum(o["delay"] for o in delayed_orders)

# 延误分钟分级：轻度1-15 / 中度16-30 / 重度>30
bands = {"轻度延误(1-15min)": 0, "中度延误(16-30min)": 0, "重度延误(>30min)": 0}
for o in delayed_orders:
    if o["delay"] <= 15:
        bands["轻度延误(1-15min)"] += 1
    elif o["delay"] <= 30:
        bands["中度延误(16-30min)"] += 1
    else:
        bands["重度延误(>30min)"] += 1

for zc in ZONE_CODES:
    z = ZONE_BY_CODE[zc]
    s = zone_stats[zc]
    print(f"{zc} {z['name']}: W={weather_score(z)} primary={ZONE_PRIMARY[zc]} "
          f"n={s['n']} delayed={s['delayed_n']} cancelled={s['cancelled_n']} "
          f"exc_rate={s['exc_rate']:.4f} gap={s['gap']} close={s['close']} "
          f"reinforce={s['reinforce']} donors={donors.get(zc,'-')}")
print("causes:", {c: len(cause_orders[c]) for c in CAUSES})
print("actions:", {a: len(action_orders[a]) for a in action_orders})
print("closed:", closed_zones, "| reinforce:", reinforce_zones)
print("delayed:", len(delayed_orders), "delay_amt:", DELAY_AMOUNT,
      "| cancel:", len(cancelled_orders), CANCEL_AMOUNT,
      "| total_amt:", TOTAL_AMOUNT)
print("bands:", bands, "| delay_min_total:", DELAY_MIN_TOTAL)

# ============================================================
# 六、闭合断言（计数/金额/判例）
# ============================================================
assert len(delayed_orders) + len(cancelled_orders) == len(exception_orders)
assert sum(len(cause_orders[c]) for c in CAUSES) == len(exception_orders)
assert (len(action_orders[ACTION_EXEMPT]) + len(action_orders[ACTION_COMFORT])
        + len(action_orders[ACTION_FOLLOW])) == len(exception_orders)
assert sum(s["n"] for s in zone_stats.values()) == len(ORDERS)
assert sum(s["delayed_n"] for s in zone_stats.values()) == len(delayed_orders)
assert sum(s["cancelled_n"] for s in zone_stats.values()) == len(cancelled_orders)
assert q2(sum(s["delay_amt"] for s in zone_stats.values())) == DELAY_AMOUNT
assert q2(sum(s["total_amt"] for s in zone_stats.values())) == TOTAL_AMOUNT
assert q2(EXEMPT_AMOUNT + COMFORT_AMOUNT + FOLLOW_AMOUNT
          + sum(o["amount"] for o in cancelled_orders if o["action"] == ACTION_FOLLOW)
          ) >= Decimal("0")
# 处置金额勾稽：豁免+安抚+跟进 = 全部异常单金额 = 延误金额+取消金额
exc_amt = q2(sum(o["amount"] for o in exception_orders))
act_amt = q2(EXEMPT_AMOUNT + COMFORT_AMOUNT + FOLLOW_AMOUNT)
assert exc_amt == act_amt == q2(DELAY_AMOUNT + CANCEL_AMOUNT), (exc_amt, act_amt)
# 根因金额勾稽：各根因延误金额合计=延误金额合计（取消单无延误分钟不计入）
cause_delay_amt = q2(sum(o["amount"] for c in CAUSES for o in cause_orders[c]
                         if o["status"] == "已签收" and o["delay"] > 0))
assert cause_delay_amt == DELAY_AMOUNT, (cause_delay_amt, DELAY_AMOUNT)
# 分区主根因断言
assert ZONE_PRIMARY == {
    "ZN-PD01": CAUSE_WEATHER, "ZN-XH02": CAUSE_CAPACITY, "ZN-JA03": CAUSE_STORE,
    "ZN-PT04": CAUSE_ROUTE, "ZN-MH05": CAUSE_WEATHER, "ZN-BS06": CAUSE_WEATHER,
}, ZONE_PRIMARY
# 关键判定断言（数值在首轮运行后校准）
assert "ZN-MH05" in closed_zones, closed_zones
assert "ZN-XH02" in reinforce_zones, reinforce_zones
assert "ZN-XH02" not in closed_zones
assert donors.get("ZN-XH02"), "XH02 增援来源为空"
assert all(len(cause_orders[c]) > 0 for c in CAUSES), "四类根因须均有单"
assert len(action_orders[ACTION_EXEMPT]) > 0 and len(action_orders[ACTION_COMFORT]) > 0
assert len(action_orders[ACTION_FOLLOW]) > 0 and len(action_orders[ACTION_NORMAL]) > 0
# 边界判例断言
b = BOUNDARY
assert b["delay0"]["action"] == ACTION_NORMAL and b["delay0"]["delay"] == 0
assert b["exempt60"]["action"] == ACTION_EXEMPT and b["exempt60"]["delay"] == 60
assert b["delay61"]["action"] == ACTION_FOLLOW and b["delay61"]["delay"] == 61
assert b["dispatch45"]["cause"] == CAUSE_CAPACITY and b["dispatch45"]["dispatch_wait"] == 45
assert b["dispatch46"]["cause"] == CAUSE_ROUTE and b["dispatch46"]["dispatch_wait"] == 46
assert b["pickup22"]["cause"] == CAUSE_ROUTE and b["pickup22"]["pickup_leg"] == 22
assert b["pickup23"]["cause"] == CAUSE_STORE and b["pickup23"]["pickup_leg"] == 23
assert b["urge2"]["action"] == ACTION_COMFORT and b["urge2"]["urge"] == 2
assert b["emerg30"]["action"] == ACTION_FOLLOW and b["emerg30"]["delay"] == 30
assert b["emerg35"]["action"] == ACTION_COMFORT and b["emerg35"]["delay"] == 35
# 签收时刻不越界（当日23:00前）
assert all(o["sign_min"] is None or o["sign_min"] <= 300 for o in ORDERS)
print("ALL ASSERTIONS PASS (pre-attachment)")

# ============================================================
# 七、附件01 暴雨延误专项监控任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["专项名称", "2026-03-14上海暴雨天气叠加周末晚高峰即时配送延误专项监控", "监控窗口", WIN_LABEL],
    ["气象背景", "上海中心气象台2026-03-14 17:00发布暴雨黄色预警；18:00-22:00浦东、徐汇、静安、普陀、闵行、宝山区有大到暴雨，局部短时强降水", "预警等级", "暴雨黄色预警（分区橙色/黄色/蓝色分级见附件02）"],
    ["监控对象", f"{ENTITY}上海6个高单量即时零售分区母婴应急商品订单", "分区数量", f"{len(ZONES)}个"],
    ["监控时段", "周六晚高峰下单时段18:00-20:30；全部订单于23:00前完结复盘", "承诺时效", f"统一承诺时效{SLA_MIN}分钟（下单时刻+{SLA_MIN}分钟=承诺送达时刻）"],
    ["数据源", "即时零售订单中心、配送轨迹系统、气象预警平台、交通管制通报、门店POS拣货系统、客服催单工单", "订单规模", f"{len(ORDERS)}单（明细见附件03）"],
    ["判定口径", "延误分钟=签收时刻-承诺送达时刻；四类根因与四类清单判定规则见附件05", "处置清单", "可豁免延误/需主动安抚/需跨区增援/需升级关闭接单"],
    ["责任分工", "履约调度组牵头识别与分级；客服组执行安抚清单；区域运营执行跨区增援与关闭接单", "复盘时点", "2026-03-14 23:00 全量复盘"],
    ["关联附件", "附件02分区气象运力基线、附件03订单监控明细、附件04应急商品与紧急度规范、附件05判定规范", "交付要求", "结构化Excel延误识别底稿（真实公式+缓存）"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[12, 78, 12, 40],
            title=f"{ENTITY} · 附件01 暴雨延误专项监控任务总账",
            notes=["口径：本附件只提供专项背景、监控范围与任务安排；分区气象运力数据见附件02，订单明细见附件03，应急商品与紧急度规范见附件04，根因与处置判定规则见附件05。"])
ws2 = wb.create_sheet("监控数据项说明")
fd_rows = [
    ["订单号", "即时零售订单唯一单号，全局唯一，按下单时序编号"],
    ["分区/门店", "订单归属即时配送分区与前置仓门店，与附件02基线一一对应"],
    ["商品类型/类目", "应急商品（婴儿奶粉/纸尿裤/婴幼儿辅食）或常规商品，界定见附件04"],
    ["订单紧急度", "高/中/低三级，判定口径见附件04"],
    ["订单金额", "订单实付金额（元，2位小数）"],
    ["下单/承诺/分配/取货/签收时刻", "均为2026-03-14当日时刻；承诺送达=下单+45分钟"],
    ["订单状态", "已签收/已取消两类；取消单不产生签收与取货时刻"],
    ["催单次数", "客服系统记录的客户催单次数（次）"],
    ["取消原因", "已取消订单的人工归因原因，映射四类根因（见附件05）"],
]
write_table(ws2, 1, ["数据项", "口径说明"], fd_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件01 监控数据项口径",
            notes=["口径：附件03为输入事实台账，不含延误分钟、根因分类与处置类别等派生结果，须由答题方按附件05规则计算。"])
wb.save(os.path.join(ATT, "附件01_暴雨延误专项监控任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 分区气象管制与运力基线
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分区气象运力基线"
base_rows = []
for z in ZONES:
    base_rows.append([z["code"], z["name"], z["district"], z["store_code"], z["store_name"],
                      z["rain"], z["rain_mm"], z["water"], z["control"],
                      z["riders"], float(z["attendance"]), z["pick_norm"],
                      float(z["detour"]), z["spare"], z["n_orders"]])
write_table(ws, 1,
            ["分区编码", "分区名称", "所属区域", "门店编码", "门店名称", "降雨等级", "降水量mm/h",
             "路面积水", "交通管制", "基准骑手数", "实际出勤率", "门店拣货打包基准min",
             "绕行系数", "机动骑手余量", "监控订单预估"],
            base_rows,
            fmts={7: INT_FMT, 11: PCT6_FMT, 13: RATIO6_FMT},
            widths=[10, 16, 10, 10, 28, 8, 10, 8, 8, 10, 11, 14, 9, 11, 11],
            title=f"{ENTITY} · 附件02 分区气象管制与运力基线（{len(ZONES)}分区）",
            notes=["口径：降雨等级按蓝/黄/橙/红分级；积水按无/轻微/中度/严重；管制按无/局部/全域；"
                   "出勤率=实际出勤骑手÷基准骑手；绕行系数=实际配送里程÷基准里程；"
                   "机动骑手余量=预留机动运力（人）。"])
ws2 = wb.create_sheet("时效与产能口径")
cap_rows = [
    ["承诺时效", f"晚高峰统一承诺时效{SLA_MIN}分钟：承诺送达时刻=下单时刻+{SLA_MIN}分钟", "延误判定", "延误分钟=签收时刻-承诺送达时刻，>0即延误"],
    ["晚高峰窗口", "19:00-20:00（下单时段内），用于峰值运力测算", "运力测算", "峰值运力缺口=晚高峰订单数-ROUNDDOWN(基准骑手×出勤率)；单均骑手占用按60分钟计"],
    ["骑手出勤", "实际出勤率=实际出勤骑手数÷基准骑手数，分区级输入", "拣货打包", "门店拣货打包基准为分区级分钟数，订单取货腿含骑手到店+门店拣货打包"],
    ["气象严重度", "降雨评分(蓝1黄2橙3红4)+积水评分(无0轻1中2重3)+管制评分(无0局1全2)，合计>=5判天气主导", "绕行系数", ">=1.25提示派单路径异常风险"],
]
write_table(ws2, 1, ["口径项", "定义", "口径项", "定义"], cap_rows,
            widths=[12, 62, 12, 62],
            title=f"{ENTITY} · 附件02 时效与产能测算口径",
            notes=["口径：本表为测算前提，所有判定阈值的完整规则见附件05。"])
wb.save(os.path.join(ATT, "附件02_分区气象管制与运力基线.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 即时订单监控明细台账（420行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单监控明细"
rows = []
for o in ORDERS:
    rows.append([
        o["oid"], o["zone"], o["zone_name"], o["store_code"], o["store_name"],
        o["goods"], o["cat"], o["urgency"], o["amount"],
        t2f(o["order_min"]), t2f(o["promise_min"]),
        t2f(o["assign_min"]) if o["assign_min"] is not None else None,
        t2f(o["pickup_min"]) if o["pickup_min"] is not None else None,
        t2f(o["sign_min"]) if o["sign_min"] is not None else None,
        o["status"], o["urge"], o["cancel_reason"] or "",
    ])
write_table(ws, 1,
            ["订单号", "分区编码", "分区名称", "门店编码", "门店名称", "商品类型", "商品类目",
             "订单紧急度", "订单金额元", "下单时刻", "承诺送达时刻", "骑手分配时刻",
             "到店取货完成时刻", "签收时刻", "订单状态", "催单次数", "取消原因"],
            rows,
            fmts={9: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 12: DATE_FMT, 13: DATE_FMT,
                  14: DATE_FMT, 16: INT_FMT},
            widths=[13, 10, 15, 10, 26, 9, 11, 9, 11, 10, 12, 12, 13, 10, 9, 9, 34],
            title=f"{ENTITY} · 附件03 即时订单监控明细台账（{len(ORDERS)}单，{EVENT_DATE.isoformat()}）",
            notes=["口径：时刻均为当日时间；承诺送达=下单+45分钟；已取消订单无取货/签收时刻；"
                   "本表为输入事实，不含延误分钟、根因分类与处置类别等派生结果。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["订单号", "即时零售订单唯一单号，按下单时序全局编号"],
    ["商品类型/类目", "应急商品（婴儿奶粉/纸尿裤/婴幼儿辅食）或常规商品（洗护/寝居/玩具/孕产），界定见附件04"],
    ["订单紧急度", "高/中/低三级，判定口径见附件04"],
    ["订单金额", "订单实付金额（元，2位小数）"],
    ["下单时刻", "客户提交订单时刻（当日18:00-20:30）"],
    ["承诺送达时刻", "平台承诺送达时刻=下单时刻+45分钟"],
    ["骑手分配时刻", "系统完成骑手分配时刻；取消单部分无分配"],
    ["到店取货完成时刻", "骑手到店且门店拣货打包完成时刻"],
    ["签收时刻", "顾客签收时刻；已取消订单为空"],
    ["订单状态", "已签收/已取消"],
    ["催单次数", "客服系统记录的客户催单次数（次）"],
    ["取消原因", "已取消订单人工归因原因，四类映射见附件05"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件03 订单监控明细字段口径")
wb.save(os.path.join(ATT, "附件03_即时订单监控明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 应急商品与订单紧急度规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "应急商品界定"
goods_rows = [
    ["应急商品", "婴儿奶粉、纸尿裤、婴幼儿辅食", "暴雨/应急场景下用户刚需，优先保障；延误>30分钟即触发主动安抚"],
    ["常规商品", "婴童洗护、寝居服饰、益智玩具、孕产用品", "常规履约商品，按统一时效承诺"],
]
write_table(ws, 1, ["商品类型", "商品类目", "保障口径"], goods_rows,
            widths=[12, 40, 80],
            title=f"{ENTITY} · 附件04 应急商品界定规范",
            notes=["口径：应急商品清单以商品中心急送清单为准；本专项监控的420单中应急商品占比约9%。"])
ws2 = wb.create_sheet("紧急度与催单口径")
urg_rows = [
    ["订单紧急度-高", "应急商品订单默认高紧急度（75%），其余应急单为中", "应急商品延误>30分钟视为高风险，须主动安抚"],
    ["订单紧急度-中", "常规商品中等紧急度（55%）及少量应急商品", "常规跟踪"],
    ["订单紧急度-低", "常规商品低紧急度（45%）", "常规跟踪"],
    ["催单次数", "客服系统记录的客户主动催单次数", "催单>=2次触发主动安抚；>=3次视为高风险单（阻断豁免）"],
    ["安抚动作", "客服外呼/短信/补偿券/优先改派说明", "安抚清单由客服组在识别后30分钟内执行"],
]
write_table(ws2, 1, ["项目", "判定口径", "处置含义"], urg_rows,
            widths=[16, 70, 60],
            title=f"{ENTITY} · 附件04 订单紧急度与催单口径",
            notes=["口径：紧急度与催单是输入事实；安抚/豁免的最终判定按附件05规则执行。"])
wb.save(os.path.join(ATT, "附件04_应急商品与订单紧急度规范.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 延误识别与处置判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "根因分类与判定顺序"
cause_rows = [
    [CAUSE_WEATHER, "降雨等级/路面积水/交通管制叠加导致的履约延误；分区气象严重度=降雨评分+积水评分+管制评分>=5时分区主因归本类",
     "气象评分：蓝1黄2橙3红4；积水：无0轻1中2重3；管制：无0局1全2", "免除时效考核与客诉升级（豁免口径见处置规则）"],
    [CAUSE_CAPACITY, "骑手出勤率不足或运力耗尽导致的派单等待与配送延误；分区出勤率<80%且气象严重度<5时分区主因归本类",
     "出勤率=实际出勤÷基准骑手；订单级派单等待>45分钟转派单路径异常", "跨区增援、机动骑手调配"],
    [CAUSE_STORE, "门店拣货打包时长超基准导致的取货腿延误；分区拣货基准>=12分钟时分区主因归本类",
     "订单级取货腿>分区拣货基准+15分钟归本类", "门店拣货人力补充、打包动线优化"],
    [CAUSE_ROUTE, "派单路径异常（绕行/派单系统故障）导致的延误；分区绕行系数>=1.25时分区主因归本类",
     "订单级派单等待>45分钟归本类", "派单系统排查、路径重算、人工改派"],
]
write_table(ws, 1, ["根因分类", "定义", "判定口径", "处置方向"], cause_rows,
            widths=[14, 66, 52, 40],
            title=f"{ENTITY} · 附件05 四类延误根因定义与判定顺序",
            notes=["判定顺序：已取消订单按取消原因映射根因；已签收延误订单先看分区主因（气象严重度>=5判天气不可抗力），"
                   "再看订单级覆盖（派单等待>45分钟→派单路径异常；取货腿>分区拣货基准+15分钟→门店备货慢），否则取分区主因。"])
ws2 = wb.create_sheet("取消原因映射")
write_table(ws2, 1, ["取消原因", "映射根因"], CANCEL_REASON_ROWS,
            widths=[52, 14],
            title=f"{ENTITY} · 附件05 取消原因根因映射",
            notes=["口径：本期监测口径下取消单均已完成人工归因，取消原因映射至四类根因之一。"])
ws3 = wb.create_sheet("处置清单判定规则")
act_rows = [
    ["可豁免延误", "已签收延误单 且 根因=天气不可抗力 且 延误分钟<=60 且 非高风险单",
     "高风险单=催单>=3次 或 应急商品且延误>30分钟；豁免=免除时效考核，不免除客户关怀",
     "客服记录豁免标记，不计入延误考核"],
    ["需主动安抚", "异常单（延误或取消）且满足任一：催单>=2次 / 应急商品且延误>30分钟 / 应急商品取消",
     "安抚优先级高于豁免：同时满足豁免与安抚条件的单判需主动安抚；豁免=免除时效考核，不免除客户关怀",
     "客服30分钟内外呼/短信/补偿，记录安抚结果"],
    ["常规异常跟进", "异常单但不满足豁免与安抚条件", "常规延误/取消跟进", "调度组按根因分类跟进"],
    ["需跨区增援", "分区主因=运力不足 且 未关闭接单 且 出勤率<80%",
     "增援来源=机动骑手余量>=2人且未关闭接单的分区，按余量降序取前2个",
     "区域运营协调跨区骑手支援"],
    ["需升级关闭接单", "分区交通管制=全域 或 分区异常率>=95%",
     "异常率=(延误订单数+取消订单数)÷订单总数",
     "调度组升级值班经理，暂停该分区新订单接入并公告用户"],
]
write_table(ws3, 1, ["清单类别", "判定条件", "补充口径", "执行动作"], act_rows,
            widths=[14, 62, 52, 40],
            title=f"{ENTITY} · 附件05 四类处置清单判定规则",
            notes=["口径：异常率阈值95%为本专项判定口径；恰压线按闭区间处理（>=95%即关闭）。"])
ws4 = wb.create_sheet("归集闭合口径")
cl_rows = [
    ["计数闭合", "明细订单数=分区订单数合计；延误数/取消数/签收数各层一致", "差异必须为0"],
    ["金额闭合", "延误订单金额、订单金额合计在明细层与分区层一致", "金额容差0.00元"],
    ["清单闭合", "豁免/安抚清单行数=明细处置类别计数；处置类别合计=异常单总数", "豁免+安抚+跟进=异常单"],
    ["根因闭合", "四类根因异常单数合计=异常单总数；各根因延误金额合计=延误金额合计", "取消单不计入延误金额"],
    ["分区闭合", "分区测算表分区数=分区基线表分区数=6", "增援/关闭清单分区须来自测算表判定"],
]
write_table(ws4, 1, ["校验主题", "闭合口径", "容差"], cl_rows,
            widths=[12, 100, 24],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
wb.save(os.path.join(ATT, "附件05_延误识别与处置判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：暴雨延误识别与处置底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
N = len(ORDERS)
DET_FIRST, DET_LAST = 4, 4 + N - 1                    # 4..423
ZB_FIRST, ZB_LAST = 4, 4 + len(ZONES) - 1             # 4..9
ZC_FIRST, ZC_LAST = 4, 4 + len(ZONES) - 1             # 4..9
RT_FIRST, RT_LAST = 4, 4 + len(CAUSES) - 1            # 4..7
RT_MAP_FIRST = RT_LAST + 5                            # 映射表数据首行=12

wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "延误识别结论总览"
ws_zb = wb.create_sheet("分区气象与运力底表")
ws_det = wb.create_sheet("订单延误明细归集")
ws_rt = wb.create_sheet("根因分类统计")
ws_zc = wb.create_sheet("分区延误测算")
ws_cl = wb.create_sheet("四类处置清单")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("延误识别报告与建议")

DET = "'订单延误明细归集'"
ZB = "'分区气象与运力底表'"
ZC = "'分区延误测算'"
RTS = "'根因分类统计'"
CLSHT = "'四类处置清单'"

# ---- Sheet3 订单延误明细归集（先写，供他表引用）----
det_head = ["订单号", "分区编码", "分区名称", "门店编码", "门店名称", "商品类型", "商品类目",
            "订单紧急度", "订单金额元", "下单时刻", "承诺送达时刻", "骑手分配时刻",
            "到店取货完成时刻", "签收时刻", "订单状态", "催单次数", "取消原因",
            "派单等待分钟", "取货腿分钟", "配送腿分钟", "延误分钟", "根因分类", "处置类别"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 即时订单延误明细归集（{N}单，{EVENT_DATE.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
CAUSE_LOOKUP = (f"INDEX({ZB}!$S${ZB_FIRST}:$S${ZB_LAST},"
                f"MATCH(B{{r}},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))")
PICK_LOOKUP = (f"INDEX({ZB}!$L${ZB_FIRST}:$L${ZB_LAST},"
               f"MATCH(B{{r}},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))")
for i, o in enumerate(ORDERS, DET_FIRST):
    r = i
    cause_f = (
        f'=IF(AND(O{r}="已签收",U{r}<=0),"—",'
        f'IF(O{r}="已取消",VLOOKUP(Q{r},{RTS}!$A${RT_MAP_FIRST}:$B${RT_MAP_FIRST + len(CANCEL_REASON_ROWS) - 1},2,FALSE),'
        f'IF({CAUSE_LOOKUP.format(r=r)}="天气不可抗力","天气不可抗力",'
        f'IF(R{r}>45,"派单路径异常",'
        f'IF(AND(S{r}<>"",S{r}>{PICK_LOOKUP.format(r=r)}+15),"门店备货慢",'
        f'{CAUSE_LOOKUP.format(r=r)})))))'
    )
    action_f = (
        f'=IF(AND(O{r}="已签收",U{r}<=0),"正常履约",'
        f'IF(OR(P{r}>={COMFORT_URGE},AND(F{r}="应急商品",O{r}="已签收",U{r}>{EMERG_DELAY}),'
        f'AND(O{r}="已取消",F{r}="应急商品")),"需主动安抚",'
        f'IF(AND(O{r}="已签收",V{r}="天气不可抗力",U{r}<={EXEMPT_CAP},'
        f'NOT(OR(P{r}>={HIGH_URGE},AND(F{r}="应急商品",U{r}>{EMERG_DELAY})))),"可豁免延误","常规异常跟进")))'
    )
    vals = [
        o["oid"], o["zone"], o["zone_name"], o["store_code"], o["store_name"],
        o["goods"], o["cat"], o["urgency"], o["amount"],
        t2f(o["order_min"]), t2f(o["promise_min"]),
        t2f(o["assign_min"]) if o["assign_min"] is not None else None,
        t2f(o["pickup_min"]) if o["pickup_min"] is not None else None,
        t2f(o["sign_min"]) if o["sign_min"] is not None else None,
        o["status"], o["urge"], o["cancel_reason"] or "",
        (f'=IF(L{r}="","—",ROUND((L{r}-J{r})*1440,0))',
         o["dispatch_wait"] if o["dispatch_wait"] is not None else "—"),
        (f'=IF(OR(L{r}="",M{r}=""),"—",ROUND((M{r}-L{r})*1440,0))',
         o["pickup_leg"] if o["pickup_leg"] is not None else "—"),
        (f'=IF(OR(M{r}="",N{r}=""),"—",ROUND((N{r}-M{r})*1440,0))',
         o["delivery_leg"] if o["delivery_leg"] is not None else "—"),
        (f'=IF(O{r}="已签收",ROUND((N{r}-K{r})*1440,0),"—")',
         o["delay"] if o["delay"] is not None else "—"),
        (cause_f, o["cause"]),
        (action_f, o["action"]),
    ]
    fmts = {9: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 12: DATE_FMT, 13: DATE_FMT,
            14: DATE_FMT, 16: INT_FMT, 18: INT_FMT, 19: INT_FMT, 20: INT_FMT,
            21: INT_FMT, 22: None, 23: None}
    for col, val in enumerate(vals, 1):
        put(ws_det, r, col, val, fmt=fmts.get(col))
autowidth(ws_det, [13, 10, 15, 10, 26, 9, 11, 9, 11, 10, 12, 12, 13, 10, 9, 9, 34,
                   11, 10, 10, 9, 12, 12])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet2 分区气象与运力底表 ----
zb_head = ["分区编码", "分区名称", "所属区域", "门店编码", "门店名称", "降雨等级", "降水量mm/h",
           "路面积水", "交通管制", "基准骑手数", "实际出勤率", "门店拣货基准分钟",
           "绕行系数", "机动骑手余量", "降雨评分", "积水评分", "管制评分",
           "气象严重度W", "分区主根因"]
for ccol, h in enumerate(zb_head, 1):
    put(ws_zb, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_zb.cell(row=1, column=1,
           value=f"{ENTITY} · 分区气象管制与运力底表（{len(ZONES)}分区，{EVENT_DATE.isoformat()}）").font = TITLE_FONT
ws_zb.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(zb_head))
for ri, z in enumerate(ZONES, ZB_FIRST):
    vals = [
        z["code"], z["name"], z["district"], z["store_code"], z["store_name"],
        z["rain"], z["rain_mm"], z["water"], z["control"], z["riders"],
        z["attendance"], z["pick_norm"], z["detour"], z["spare"],
        (f'=IF(F{ri}="红色",4,IF(F{ri}="橙色",3,IF(F{ri}="黄色",2,1)))', RAIN_SCORE[z["rain"]]),
        (f'=IF(H{ri}="严重",3,IF(H{ri}="中度",2,IF(H{ri}="轻微",1,0)))', WATER_SCORE[z["water"]]),
        (f'=IF(I{ri}="全域",2,IF(I{ri}="局部",1,0))', CTRL_SCORE[z["control"]]),
        (f"=O{ri}+P{ri}+Q{ri}", weather_score(z)),
        (f'=IF(R{ri}>=5,"天气不可抗力",IF(K{ri}<0.8,"运力不足",'
         f'IF(L{ri}>=12,"门店备货慢",IF(M{ri}>=1.25,"派单路径异常","运力不足"))))',
         ZONE_PRIMARY[z["code"]]),
    ]
    fmts = {7: INT_FMT, 11: PCT6_FMT, 12: INT_FMT, 13: RATIO6_FMT, 14: INT_FMT,
            15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_zb, ri, col, val, fmt=fmts.get(col))
put(ws_zb, ZB_LAST + 2, 1,
    "口径：气象严重度W=降雨评分+积水评分+管制评分；分区主根因判定顺序=天气不可抗力(W>=5)→"
    "运力不足(出勤率<80%)→门店备货慢(拣货基准>=12min)→派单路径异常(绕行系数>=1.25)→运力不足(兜底)。",
    )
autowidth(ws_zb, [10, 15, 10, 10, 26, 8, 10, 8, 8, 10, 11, 13, 9, 11, 9, 9, 9, 11, 12])
wrap_all(ws_zb)
print("zone base sheet done")

# ---- Sheet5 分区延误测算 ----
zc_head = ["分区编码", "分区名称", "订单总数", "签收订单数", "延误订单数", "延误率",
           "取消订单数", "异常订单数", "异常率", "延误订单金额", "订单金额合计",
           "晚高峰订单数", "峰值运力缺口", "实际出勤率", "交通管制", "分区主根因",
           "天气不可抗力异常单数", "运力不足异常单数", "门店备货慢异常单数",
           "派单路径异常异常单数", "需升级关闭接单", "需跨区增援", "增援来源建议"]
for ccol, h in enumerate(zc_head, 1):
    put(ws_zc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_zc.cell(row=1, column=1,
           value=f"{ENTITY} · 分区延误测算与处置判定（{len(ZONES)}分区）").font = TITLE_FONT
ws_zc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(zc_head))
DET_B = f"{DET}!$B${DET_FIRST}:$B${DET_LAST}"
DET_O = f"{DET}!$O${DET_FIRST}:$O${DET_LAST}"
DET_U = f"{DET}!$U${DET_FIRST}:$U${DET_LAST}"
DET_I = f"{DET}!$I${DET_FIRST}:$I${DET_LAST}"
DET_J = f"{DET}!$J${DET_FIRST}:$J${DET_LAST}"
DET_V = f"{DET}!$V${DET_FIRST}:$V${DET_LAST}"
for ri, z in enumerate(ZONES, ZC_FIRST):
    zc = z["code"]
    s = zone_stats[zc]
    vals = [
        zc, z["name"],
        (f"=COUNTIFS({DET_B},$A{ri})", s["n"]),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_O},"已签收")', s["signed"]),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_U},">0")', s["delayed_n"]),
        (f"=IF(D{ri}>0,ROUND(E{ri}/D{ri},6),0)", pct6_ratio(s["delayed_n"], s["signed"])),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_O},"已取消")', s["cancelled_n"]),
        (f"=E{ri}+G{ri}", s["exc_n"]),
        (f"=IF(C{ri}>0,ROUND(H{ri}/C{ri},6),0)", s["exc_rate"]),
        (f'=SUMIFS({DET_I},{DET_B},$A{ri},{DET_U},">0")', fnum(s["delay_amt"])),
        (f"=SUMIFS({DET_I},{DET_B},$A{ri})", fnum(s["total_amt"])),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_J},">="&TIME(19,0,0),{DET_J},"<"&TIME(20,0,0))', s["peak"]),
        (f"=MAX(0,L{ri}-ROUNDDOWN(INDEX({ZB}!$J${ZB_FIRST}:$J${ZB_LAST},"
         f"MATCH($A{ri},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))"
         f"*INDEX({ZB}!$K${ZB_FIRST}:$K${ZB_LAST},"
         f"MATCH($A{ri},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0)),0))", s["gap"]),
        (f"=INDEX({ZB}!$K${ZB_FIRST}:$K${ZB_LAST},MATCH($A{ri},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))",
         z["attendance"]),
        (f"=INDEX({ZB}!$I${ZB_FIRST}:$I${ZB_LAST},MATCH($A{ri},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))",
         z["control"]),
        (f"=INDEX({ZB}!$S${ZB_FIRST}:$S${ZB_LAST},MATCH($A{ri},{ZB}!$A${ZB_FIRST}:$A${ZB_LAST},0))",
         ZONE_PRIMARY[zc]),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_V},"天气不可抗力")',
         sum(1 for o in cause_orders[CAUSE_WEATHER] if o["zone"] == zc)),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_V},"运力不足")',
         sum(1 for o in cause_orders[CAUSE_CAPACITY] if o["zone"] == zc)),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_V},"门店备货慢")',
         sum(1 for o in cause_orders[CAUSE_STORE] if o["zone"] == zc)),
        (f'=COUNTIFS({DET_B},$A{ri},{DET_V},"派单路径异常")',
         sum(1 for o in cause_orders[CAUSE_ROUTE] if o["zone"] == zc)),
        (f'=IF(OR(O{ri}="全域",I{ri}>={CLOSE_RATE}),"需升级关闭接单","—")',
         "需升级关闭接单" if s["close"] else "—"),
        (f'=IF(AND(P{ri}="运力不足",U{ri}="—"),"需跨区增援","—")',
         "需跨区增援" if s["reinforce"] else "—"),
        donors.get(zc, "—"),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: PCT6_FMT, 7: INT_FMT, 8: PCT6_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: INT_FMT, 12: INT_FMT, 13: PCT6_FMT,
            14: None, 15: None, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT,
            20: None, 21: None, 22: None}
    for col, val in enumerate(vals, 1):
        put(ws_zc, ri, col, val, fmt=fmts.get(col))
zc_tr = ZC_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{ZC_FIRST}:C{ZC_LAST})", N, INT_FMT),
        (f"=SUM(D{ZC_FIRST}:D{ZC_LAST})", sum(s["signed"] for s in zone_stats.values()), INT_FMT),
        (f"=SUM(E{ZC_FIRST}:E{ZC_LAST})", len(delayed_orders), INT_FMT),
        (f"=IF(D{zc_tr}>0,ROUND(E{zc_tr}/D{zc_tr},6),0)",
         pct6_ratio(len(delayed_orders), sum(s["signed"] for s in zone_stats.values())), PCT6_FMT),
        (f"=SUM(G{ZC_FIRST}:G{ZC_LAST})", len(cancelled_orders), INT_FMT),
        (f"=SUM(H{ZC_FIRST}:H{ZC_LAST})", len(exception_orders), INT_FMT),
        (f"=IF(C{zc_tr}>0,ROUND(H{zc_tr}/C{zc_tr},6),0)",
         pct6_ratio(len(exception_orders), N), PCT6_FMT),
        (f"=SUM(J{ZC_FIRST}:J{ZC_LAST})", fnum(DELAY_AMOUNT), NUM2_FMT),
        (f"=SUM(K{ZC_FIRST}:K{ZC_LAST})", fnum(TOTAL_AMOUNT), NUM2_FMT),
        (f"=SUM(L{ZC_FIRST}:L{ZC_LAST})", sum(s["peak"] for s in zone_stats.values()), INT_FMT),
        (f"=SUM(M{ZC_FIRST}:M{ZC_LAST})", sum(s["gap"] for s in zone_stats.values()), INT_FMT),
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(Q{ZC_FIRST}:Q{ZC_LAST})", len(cause_orders[CAUSE_WEATHER]), INT_FMT),
        (f"=SUM(R{ZC_FIRST}:R{ZC_LAST})", len(cause_orders[CAUSE_CAPACITY]), INT_FMT),
        (f"=SUM(S{ZC_FIRST}:S{ZC_LAST})", len(cause_orders[CAUSE_STORE]), INT_FMT),
        (f"=SUM(T{ZC_FIRST}:T{ZC_LAST})", len(cause_orders[CAUSE_ROUTE]), INT_FMT),
        (f"=COUNTIF(U{ZC_FIRST}:U{ZC_LAST},\"需升级关闭接单\")", len(closed_zones), INT_FMT),
        (f"=COUNTIF(V{ZC_FIRST}:V{ZC_LAST},\"需跨区增援\")", len(reinforce_zones), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_zc, zc_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_zc, zc_tr, col, cache if cache is not None else "", bold=True)
put(ws_zc, zc_tr, 1, "合计", bold=True)
autowidth(ws_zc, [10, 15, 9, 10, 10, 9, 10, 10, 9, 13, 13, 11, 11, 10, 10, 12,
                  14, 13, 14, 15, 12, 12, 30])
wrap_all(ws_zc)
print("zone measure sheet done")

# ---- Sheet4 根因分类统计 ----
rt_head = ["根因分类", "异常订单数", "延误订单数", "取消订单数", "延误订单金额",
           "平均延误分钟", "异常占比", "判定"]
for ccol, h in enumerate(rt_head, 1):
    put(ws_rt, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_rt.cell(row=1, column=1,
           value=f"{ENTITY} · 延误根因分类统计（{len(CAUSES)}类）").font = TITLE_FONT
ws_rt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rt_head))
DET_V = f"{DET}!$V${DET_FIRST}:$V${DET_LAST}"
for ri, cause in enumerate(CAUSES, RT_FIRST):
    exc = cause_orders[cause]
    dly = [o for o in exc if o["status"] == "已签收" and o["delay"] > 0]
    cxl = [o for o in exc if o["status"] == "已取消"]
    vals = [
        cause,
        (f"=COUNTIFS({DET_V},A{ri})", len(exc)),
        (f"=COUNTIFS({DET_V},A{ri},{DET_U},\">0\")", len(dly)),
        (f"=COUNTIFS({DET_V},A{ri},{DET_O},\"已取消\")", len(cxl)),
        (f"=SUMIFS({DET_I},{DET_V},A{ri},{DET_U},\">0\")", fnum(q2(sum(o["amount"] for o in dly)))),
        (f"=IF(C{ri}>0,ROUND(AVERAGEIFS({DET_U},{DET_V},A{ri},{DET_U},\">0\"),0),0)",
         int(round(sum(o["delay"] for o in dly) / len(dly)))) if dly else (None, 0),
        (f"=IF($B${RT_LAST + 1}>0,ROUND(B{ri}/$B${RT_LAST + 1},6),0)",
         pct6_ratio(len(exc), len(exception_orders))),
        (f"=IF(G{ri}>={MAIN_SHARE},\"主要根因\",\"一般根因\")",
         "主要根因" if D(pct6_ratio(len(exc), len(exception_orders))) >= MAIN_SHARE else "一般根因"),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_rt, ri, col, val, fmt=fmts.get(col))
rt_tr = RT_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{RT_FIRST}:B{RT_LAST})", len(exception_orders), INT_FMT),
        (f"=SUM(C{RT_FIRST}:C{RT_LAST})", len(delayed_orders), INT_FMT),
        (f"=SUM(D{RT_FIRST}:D{RT_LAST})", len(cancelled_orders), INT_FMT),
        (f"=SUM(E{RT_FIRST}:E{RT_LAST})", fnum(DELAY_AMOUNT), NUM2_FMT),
        (None, "—", None),
        (f"=ROUND(B{rt_tr}/B{rt_tr},6)", 1.0, PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_rt, rt_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_rt, rt_tr, col, cache if cache is not None else "", bold=True)
put(ws_rt, rt_tr, 1, "合计", bold=True)
# 取消原因根因映射块（VLOOKUP 数据源）
mp_t = rt_tr + 2                      # r=10
put(ws_rt, mp_t, 1, "取消原因根因映射（VLOOKUP数据源）").font = Font(bold=True, size=11)
put(ws_rt, mp_t + 1, 1, "取消原因", bold=True, fill=HDR_FILL)
put(ws_rt, mp_t + 1, 2, "映射根因", bold=True, fill=HDR_FILL)
for j, (reason, cause) in enumerate(CANCEL_REASON_ROWS):
    rr = mp_t + 2 + j
    put(ws_rt, rr, 1, reason)
    put(ws_rt, rr, 2, cause)
RT_MAP_LAST = mp_t + 1 + len(CANCEL_REASON_ROWS)   # 27
assert RT_MAP_FIRST == mp_t + 2 == 12 and RT_MAP_LAST == 27, (RT_MAP_FIRST, RT_MAP_LAST)
autowidth(ws_rt, [14, 11, 10, 10, 14, 12, 10, 10])
wrap_all(ws_rt)
print("cause sheet done")

# ---- Sheet6 四类处置清单 ----
# 订单级清单（豁免/安抚）：单元格全部为指向明细归集表的跨表引用公式
LIST_MAP = [  # 清单列 -> 明细列
    ("订单号", "A", None), ("分区编码", "B", None), ("分区名称", "C", None),
    ("门店名称", "E", None), ("商品类型", "F", None), ("订单紧急度", "H", None),
    ("订单金额元", "I", NUM2_FMT), ("承诺送达时刻", "K", DATE_FMT),
    ("签收时刻", "N", DATE_FMT), ("延误分钟", "U", INT_FMT),
    ("根因分类", "V", None), ("催单次数", "P", INT_FMT),
]
EX_LIST = action_orders[ACTION_EXEMPT]
CM_LIST = action_orders[ACTION_COMFORT]
det_row_of = {o["oid"]: DET_FIRST + i for i, o in enumerate(ORDERS)}
order_row_vals = {o["oid"]: o for o in ORDERS}


def put_order_block(ws, top_row, title, orders, note):
    """写一个订单清单块，返回 (title_row, header_row, first_data, last_data, total_row)。"""
    ws.cell(row=top_row, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=top_row, start_column=1, end_row=top_row, end_column=len(LIST_MAP))
    hr = top_row + 1
    for c, (h, _, _) in enumerate(LIST_MAP, 1):
        put(ws, hr, c, h, bold=True, fill=HDR_FILL)
    fr = hr + 1
    for j, o in enumerate(orders):
        rr = fr + j
        dr = det_row_of[o["oid"]]
        for c, (_, colL, fmt) in enumerate(LIST_MAP, 1):
            # 取消单无签收时刻：明细N列为空，跨表引用会得0，改写字面量"—"保持语义
            if colL == "N" and order_row_vals[o["oid"]]["sign_min"] is None:
                put(ws, rr, c, "—", fmt=fmt)
                continue
            coord = f"{colL}{dr}"
            src = order_row_vals[o["oid"]]
            # 缓存值=明细表对应单元格值
            if colL == "A":
                cv = src["oid"]
            elif colL == "B":
                cv = src["zone"]
            elif colL == "C":
                cv = src["zone_name"]
            elif colL == "E":
                cv = src["store_name"]
            elif colL == "F":
                cv = src["goods"]
            elif colL == "H":
                cv = src["urgency"]
            elif colL == "I":
                cv = fnum(src["amount"])
            elif colL == "K":
                cv = t2f(src["promise_min"])
            elif colL == "N":
                cv = t2f(src["sign_min"]) if src["sign_min"] is not None else "—"
            elif colL == "U":
                cv = src["delay"] if src["delay"] is not None else "—"
            elif colL == "V":
                cv = src["cause"]
            elif colL == "P":
                cv = src["urge"]
            put(ws, rr, c, (f"={DET}!${coord}", cv), fmt=fmt)
    lr = fr + len(orders) - 1 if orders else hr
    tr = lr + 1
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, (f"=COUNTA($A${fr}:$A${lr})", len(orders)), fmt=INT_FMT, bold=True)
    put(ws, tr, 7, (f"=SUM(G{fr}:G{lr})", fnum(q2(sum(o['amount'] for o in orders)))),
        fmt=NUM2_FMT, bold=True)
    if note:
        ws.cell(row=tr + 1, column=1, value=note).font = NOTE_FONT
        ws.merge_cells(start_row=tr + 1, start_column=1, end_row=tr + 1,
                       end_column=len(LIST_MAP))
    return fr, lr, tr


ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · 四类处置清单（豁免/安抚订单 + 增援/关闭分区）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
ex_fr, ex_lr, ex_tr = put_order_block(
    ws_cl, 3, "一、可豁免延误清单（已签收延误且根因=天气不可抗力且延误<=60分钟且非高风险单）",
    EX_LIST, "口径：豁免=免除时效考核，不免除客户关怀；高风险单=催单>=3次或应急商品延误>30分钟。")
cm_fr, cm_lr, cm_tr = put_order_block(
    ws_cl, ex_tr + 3, "二、需主动安抚清单（异常单且催单>=2次或应急商品延误>30分钟或应急商品取消，且不满足豁免）",
    CM_LIST, "口径：安抚优先级高于豁免；客服30分钟内执行外呼/短信/补偿。")

# 分区级清单：需跨区增援 / 需升级关闭接单
zone_list_head = ["分区编码", "分区名称", "实际出勤率", "异常率", "峰值运力缺口",
                  "分区主根因", "增援来源建议", "判定标记"]
reinforce_zone_rows = [z for z in ZONES if zone_stats[z["code"]]["reinforce"]]
closed_zone_rows = [z for z in ZONES if zone_stats[z["code"]]["close"]]
# 增援块
rb_t = cm_tr + 3
ws_cl.cell(row=rb_t, column=1,
           value="三、需跨区增援分区清单（分区主因=运力不足且未关闭接单且出勤率<80%）").font = Font(bold=True, size=11)
ws_cl.merge_cells(start_row=rb_t, start_column=1, end_row=rb_t, end_column=8)
rb_h = rb_t + 1
for c, h in enumerate(zone_list_head, 1):
    put(ws_cl, rb_h, c, h, bold=True, fill=HDR_FILL)
rb_fr = rb_h + 1
for j, z in enumerate(reinforce_zone_rows):
    rr = rb_fr + j
    zr = ZC_FIRST + ZONE_CODES.index(z["code"])   # 测算表行号
    refs = [
        (f"={ZC}!$A${zr}", z["code"], None),
        (f"={ZC}!$B${zr}", z["name"], None),
        (f"={ZC}!$N${zr}", z["attendance"], PCT6_FMT),
        (f"={ZC}!$I${zr}", zone_stats[z["code"]]["exc_rate"], PCT6_FMT),
        (f"={ZC}!$M${zr}", zone_stats[z["code"]]["gap"], INT_FMT),
        (f"={ZC}!$P${zr}", ZONE_PRIMARY[z["code"]], None),
        (f"={ZC}!$W${zr}", donors.get(z["code"], "—"), None),
        (f"={ZC}!$V${zr}", "需跨区增援", None),
    ]
    for c, (f, cv, fmt) in enumerate(refs, 1):
        put(ws_cl, rr, c, (f, cv), fmt=fmt)
rb_lr = rb_fr + len(reinforce_zone_rows) - 1
rb_tr = rb_lr + 1
put(ws_cl, rb_tr, 1, "合计", bold=True)
put(ws_cl, rb_tr, 5, (f"=SUM(E{rb_fr}:E{rb_lr})",
                      sum(zone_stats[z["code"]]["gap"] for z in reinforce_zone_rows)),
    fmt=INT_FMT, bold=True)
put(ws_cl, rb_tr, 8, (f'=COUNTIF(H{rb_fr}:H{rb_lr},"需跨区增援")',
                      len(reinforce_zone_rows)), fmt=INT_FMT, bold=True)

# 关闭块
cb_t = rb_tr + 3
ws_cl.cell(row=cb_t, column=1,
           value="四、需升级关闭接单分区清单（分区管制=全域或异常率>=95%）").font = Font(bold=True, size=11)
ws_cl.merge_cells(start_row=cb_t, start_column=1, end_row=cb_t, end_column=8)
cb_h = cb_t + 1
close_head = ["分区编码", "分区名称", "异常率", "交通管制", "分区主根因", "关闭原因", "判定标记"]
for c, h in enumerate(close_head, 1):
    put(ws_cl, cb_h, c, h, bold=True, fill=HDR_FILL)
cb_fr = cb_h + 1
for j, z in enumerate(closed_zone_rows):
    rr = cb_fr + j
    zr = ZC_FIRST + ZONE_CODES.index(z["code"])
    refs = [
        (f"={ZC}!$A${zr}", z["code"], None),
        (f"={ZC}!$B${zr}", z["name"], None),
        (f"={ZC}!$I${zr}", zone_stats[z["code"]]["exc_rate"], PCT6_FMT),
        (f"={ZC}!$O${zr}", z["control"], None),
        (f"={ZC}!$P${zr}", ZONE_PRIMARY[z["code"]], None),
        (f'=IF({ZC}!$O${zr}="全域","全域交通管制","异常率>=95%")',
         "全域交通管制" if z["control"] == "全域" else "异常率>=95%", None),
        (f"={ZC}!$U${zr}", "需升级关闭接单", None),
    ]
    for c, (f, cv, fmt) in enumerate(refs, 1):
        put(ws_cl, rr, c, (f, cv), fmt=fmt)
cb_lr = cb_fr + len(closed_zone_rows) - 1
cb_tr = cb_lr + 1
put(ws_cl, cb_tr, 1, "合计", bold=True)
put(ws_cl, cb_tr, 3, (f"=AVERAGE(C{cb_fr}:C{cb_lr})",
                      float(q6(sum(zone_stats[z["code"]]["exc_rate"] for z in closed_zone_rows)
                               / len(closed_zone_rows)))),
    fmt=PCT6_FMT, bold=True)
put(ws_cl, cb_tr, 7, (f'=COUNTIF(G{cb_fr}:G{cb_lr},"需升级关闭接单")',
                      len(closed_zone_rows)), fmt=INT_FMT, bold=True)
autowidth(ws_cl, [13, 15, 10, 10, 12, 14, 10, 16])
wrap_all(ws_cl)
print("action list sheet done")
LIST_RANGES = dict(exempt=(ex_fr, ex_lr), comfort=(cm_fr, cm_lr),
                   reinforce=(rb_fr, rb_lr), closed=(cb_fr, cb_lr))

# ---- Sheet7 归集闭合校验 ----
cls_head = ["校验项目", "订单明细层", "分区测算层", "根因统计层", "处置清单层",
            "结论总览层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 延误识别归集闭合校验（五级归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
SUMS = "'延误识别结论总览'"
CLSHT2 = "'四类处置清单'"
total_signed = sum(s["signed"] for s in zone_stats.values())
reinforce_gap_total = sum(zone_stats[z["code"]]["gap"] for z in reinforce_zone_rows)
# (项目, {列: (公式, 缓存, fmt)}, 数值列序列, 金额?)
CLS_DEFS = [
    ("订单总数",
     {"B": (f"=COUNTA({DET}!$A${DET_FIRST}:$A${DET_LAST})", N, INT_FMT),
      "C": (f"=SUM({ZC}!$C${ZC_FIRST}:$C${ZC_LAST})", N, INT_FMT),
      "F": (f"={SUMS}!$B$5", N, INT_FMT)}, ["B", "C", "F"], False),
    ("已签收订单数",
     {"B": (f'=COUNTIFS({DET}!$O${DET_FIRST}:$O${DET_LAST},"已签收")', total_signed, INT_FMT),
      "C": (f"=SUM({ZC}!$D${ZC_FIRST}:$D${ZC_LAST})", total_signed, INT_FMT),
      "F": (f"={SUMS}!$B$6", total_signed, INT_FMT)}, ["B", "C", "F"], False),
    ("取消订单数",
     {"B": (f'=COUNTIFS({DET}!$O${DET_FIRST}:$O${DET_LAST},"已取消")',
            len(cancelled_orders), INT_FMT),
      "C": (f"=SUM({ZC}!$G${ZC_FIRST}:$G${ZC_LAST})", len(cancelled_orders), INT_FMT),
      "D": (f"=SUM({RTS}!$D${RT_FIRST}:$D${RT_LAST})", len(cancelled_orders), INT_FMT),
      "F": (f"={SUMS}!$B$7", len(cancelled_orders), INT_FMT)}, ["B", "C", "D", "F"], False),
    ("延误订单数",
     {"B": (f'=COUNTIFS({DET}!$U${DET_FIRST}:$U${DET_LAST},">0")',
            len(delayed_orders), INT_FMT),
      "C": (f"=SUM({ZC}!$E${ZC_FIRST}:$E${ZC_LAST})", len(delayed_orders), INT_FMT),
      "D": (f"=SUM({RTS}!$C${RT_FIRST}:$C${RT_LAST})", len(delayed_orders), INT_FMT),
      "F": (f"={SUMS}!$B$8", len(delayed_orders), INT_FMT)}, ["B", "C", "D", "F"], False),
    ("异常订单数",
     {"B": (f'=COUNTIFS({DET}!$U${DET_FIRST}:$U${DET_LAST},">0")'
            f'+COUNTIFS({DET}!$O${DET_FIRST}:$O${DET_LAST},"已取消")',
            len(exception_orders), INT_FMT),
      "C": (f"=SUM({ZC}!$H${ZC_FIRST}:$H${ZC_LAST})", len(exception_orders), INT_FMT),
      "D": (f"=SUM({RTS}!$B${RT_FIRST}:$B${RT_LAST})", len(exception_orders), INT_FMT)},
     ["B", "C", "D"], False),
    ("延误订单金额",
     {"B": (f'=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},'
            f'{DET}!$U${DET_FIRST}:$U${DET_LAST},">0")', fnum(DELAY_AMOUNT), NUM2_FMT),
      "C": (f"=SUM({ZC}!$J${ZC_FIRST}:$J${ZC_LAST})", fnum(DELAY_AMOUNT), NUM2_FMT),
      "D": (f"=SUM({RTS}!$E${RT_FIRST}:$E${RT_LAST})", fnum(DELAY_AMOUNT), NUM2_FMT),
      "F": (f"={SUMS}!$B$10", fnum(DELAY_AMOUNT), NUM2_FMT)}, ["B", "C", "D", "F"], True),
    ("订单金额合计",
     {"B": (f"=SUM({DET}!$I${DET_FIRST}:$I${DET_LAST})", fnum(TOTAL_AMOUNT), NUM2_FMT),
      "C": (f"=SUM({ZC}!$K${ZC_FIRST}:$K${ZC_LAST})", fnum(TOTAL_AMOUNT), NUM2_FMT),
      "F": (f"={SUMS}!$B$11", fnum(TOTAL_AMOUNT), NUM2_FMT)}, ["B", "C", "F"], True),
    ("延误分钟合计",
     {"B": (f'=SUMIFS({DET}!$U${DET_FIRST}:$U${DET_LAST},'
            f'{DET}!$U${DET_FIRST}:$U${DET_LAST},">0")', DELAY_MIN_TOTAL, INT_FMT),
      "F": (f"={SUMS}!$B$12", DELAY_MIN_TOTAL, INT_FMT)}, ["B", "F"], False),
    ("可豁免延误清单订单数",
     {"B": (f'=COUNTIFS({DET}!$W${DET_FIRST}:$W${DET_LAST},"可豁免延误")',
            len(EX_LIST), INT_FMT),
      "E": (f"=COUNTA({CLSHT2}!$A${ex_fr}:$A${ex_lr})", len(EX_LIST), INT_FMT),
      "F": (f"={SUMS}!$B$14", len(EX_LIST), INT_FMT)}, ["B", "E", "F"], False),
    ("需主动安抚清单订单数",
     {"B": (f'=COUNTIFS({DET}!$W${DET_FIRST}:$W${DET_LAST},"需主动安抚")',
            len(CM_LIST), INT_FMT),
      "E": (f"=COUNTA({CLSHT2}!$A${cm_fr}:$A${cm_lr})", len(CM_LIST), INT_FMT),
      "F": (f"={SUMS}!$B$15", len(CM_LIST), INT_FMT)}, ["B", "E", "F"], False),
    ("常规异常跟进单数",
     {"B": (f'=COUNTIFS({DET}!$W${DET_FIRST}:$W${DET_LAST},"常规异常跟进")',
            len(action_orders[ACTION_FOLLOW]), INT_FMT),
      "F": (f"={SUMS}!$B$16", len(action_orders[ACTION_FOLLOW]), INT_FMT)},
     ["B", "F"], False),
    ("正常履约单数",
     {"B": (f'=COUNTIFS({DET}!$W${DET_FIRST}:$W${DET_LAST},"正常履约")',
            len(action_orders[ACTION_NORMAL]), INT_FMT),
      "F": (f"={SUMS}!$B$17", len(action_orders[ACTION_NORMAL]), INT_FMT)},
     ["B", "F"], False),
    ("需跨区增援分区数",
     {"C": (f'=COUNTIF({ZC}!$V${ZC_FIRST}:$V${ZC_LAST},"需跨区增援")',
            len(reinforce_zone_rows), INT_FMT),
      "E": (f"=COUNTA({CLSHT2}!$A${rb_fr}:$A${rb_lr})", len(reinforce_zone_rows), INT_FMT),
      "F": (f"={SUMS}!$B$24", len(reinforce_zone_rows), INT_FMT)},
     ["C", "E", "F"], False),
    ("需升级关闭接单分区数",
     {"C": (f'=COUNTIF({ZC}!$U${ZC_FIRST}:$U${ZC_LAST},"需升级关闭接单")',
            len(closed_zone_rows), INT_FMT),
      "E": (f"=COUNTA({CLSHT2}!$A${cb_fr}:$A${cb_lr})", len(closed_zone_rows), INT_FMT),
      "F": (f"={SUMS}!$B$23", len(closed_zone_rows), INT_FMT)},
     ["C", "E", "F"], False),
    ("可豁免延误清单金额",
     {"B": (f'=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},'
            f'{DET}!$W${DET_FIRST}:$W${DET_LAST},"可豁免延误")',
            fnum(EXEMPT_AMOUNT), NUM2_FMT),
      "E": (f"=SUM({CLSHT2}!$G${ex_fr}:$G${ex_lr})", fnum(EXEMPT_AMOUNT), NUM2_FMT),
      "F": (f"={SUMS}!$B$29", fnum(EXEMPT_AMOUNT), NUM2_FMT)}, ["B", "E", "F"], True),
    ("需主动安抚清单金额",
     {"B": (f'=SUMIFS({DET}!$I${DET_FIRST}:$I${DET_LAST},'
            f'{DET}!$W${DET_FIRST}:$W${DET_LAST},"需主动安抚")',
            fnum(COMFORT_AMOUNT), NUM2_FMT),
      "E": (f"=SUM({CLSHT2}!$G${cm_fr}:$G${cm_lr})", fnum(COMFORT_AMOUNT), NUM2_FMT),
      "F": (f"={SUMS}!$B$30", fnum(COMFORT_AMOUNT), NUM2_FMT)}, ["B", "E", "F"], True),
]
CLS_LAST = 3 + len(CLS_DEFS)
for idx, (name, cells, numcols, is_money) in enumerate(CLS_DEFS):
    ri = 4 + idx
    put(ws_cls, ri, 1, name)
    for colL, spec in cells.items():
        f, cache, fmt = spec
        put(ws_cls, ri, ord(colL) - 64, (f, cache), fmt=fmt)
    pairs = [f"ABS({numcols[i]}{ri}-{numcols[i + 1]}{ri})"
             for i in range(len(numcols) - 1)]
    diff_f = (f"=ROUND(MAX({','.join(pairs)}),2)" if is_money
              else f"=MAX({','.join(pairs)})")
    put(ws_cls, ri, 7, (diff_f, Decimal("0.00") if is_money else 0),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
_note = ws_cls.cell(row=CLS_LAST + 2, column=1, value="归集口径")
_note.font = Font(bold=True, size=11)
ws_cls.merge_cells(start_row=CLS_LAST + 2, start_column=1, end_row=CLS_LAST + 2, end_column=1)
_nc = ws_cls.cell(row=CLS_LAST + 3, column=1,
                  value="订单明细层=订单延误明细归集；分区测算层=分区延误测算合计行；"
                        "根因统计层=根因分类统计合计行；处置清单层=四类处置清单对应清单行数/金额；"
                        "结论总览层=延误识别结论总览。任一层级差异≠0即判不闭合，"
                        "须回查明细归集修正后重新汇总。")
_nc.alignment = Alignment(wrap_text=True, vertical="top")
_nc.font = NOTE_FONT
ws_cls.merge_cells(start_row=CLS_LAST + 3, start_column=1, end_row=CLS_LAST + 3,
                   end_column=len(cls_head))
ws_cls.row_dimensions[CLS_LAST + 3].height = 45
autowidth(ws_cls, [20, 14, 14, 14, 16, 14, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 延误识别结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 暴雨延误识别专项结论总览（{EVENT_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
DET_O_R = f"{DET}!$O${DET_FIRST}:$O${DET_LAST}"
DET_U_R = f"{DET}!$U${DET_FIRST}:$U${DET_LAST}"
DET_I_R = f"{DET}!$I${DET_FIRST}:$I${DET_LAST}"
DET_V_R = f"{DET}!$V${DET_FIRST}:$V${DET_LAST}"
DET_W_R = f"{DET}!$W${DET_FIRST}:$W${DET_LAST}"
main_cause = max(CAUSES, key=lambda c: len(cause_orders[c]))
worst_zone = max(ZONE_CODES, key=lambda c: zone_stats[c]["exc_rate"])
summary_rows = [
    ("监控分区数", (f"=COUNTA({ZB}!$A${ZB_FIRST}:$A${ZB_LAST})", len(ZONES)),
     "个", "附件02六个高单量分区"),
    ("订单总数", (f"=COUNTA({DET}!$A${DET_FIRST}:$A${DET_LAST})", N),
     "单", "附件03即时订单监控明细"),
    ("已签收订单数", (f'=COUNTIFS({DET_O_R},"已签收")', total_signed),
     "单", "剔除已取消订单"),
    ("取消订单数", (f'=COUNTIFS({DET_O_R},"已取消")', len(cancelled_orders)),
     "单", "人工归因原因映射四类根因"),
    ("延误订单数", (f'=COUNTIFS({DET_U_R},">0")', len(delayed_orders)),
     "单", "签收时刻-承诺送达时刻>0"),
    ("延误率", ("=IF(B6>0,ROUND(B8/B6,6),0)",
                pct6_ratio(len(delayed_orders), total_signed)),
     "比例", "延误订单数÷已签收订单数，6位小数"),
    ("延误订单金额", (f'=SUMIFS({DET_I_R},{DET_U_R},">0")', fnum(DELAY_AMOUNT)),
     "元", "延误订单金额合计"),
    ("订单金额合计", (f"=SUM({DET_I_R})", fnum(TOTAL_AMOUNT)),
     "元", "全部监控订单金额"),
    ("延误分钟合计", (f'=SUMIFS({DET_U_R},{DET_U_R},">0")', DELAY_MIN_TOTAL),
     "分钟", "仅累计正向延误分钟"),
    ("平均延误分钟", ("=IF(B8>0,ROUND(B12/B8,0),0)",
                      int(round(DELAY_MIN_TOTAL / len(delayed_orders)))),
     "分钟", "延误分钟合计÷延误订单数"),
    ("可豁免延误单数", (f'=COUNTIFS({DET_W_R},"可豁免延误")',
                        len(EX_LIST)), "单", "豁免清单订单数"),
    ("需主动安抚单数", (f'=COUNTIFS({DET_W_R},"需主动安抚")',
                        len(CM_LIST)), "单", "安抚清单订单数"),
    ("常规异常跟进单数", (f'=COUNTIFS({DET_W_R},"常规异常跟进")',
                          len(action_orders[ACTION_FOLLOW])),
     "单", "异常单中非豁免非安抚"),
    ("正常履约单数", (f'=COUNTIFS({DET_W_R},"正常履约")',
                      len(action_orders[ACTION_NORMAL])),
     "单", "未延误且未取消"),
    ("天气不可抗力异常单数", (f'=COUNTIFS({DET_V_R},"天气不可抗力")',
                               len(cause_orders[CAUSE_WEATHER])),
     "单", "含延误与取消"),
    ("运力不足异常单数", (f'=COUNTIFS({DET_V_R},"运力不足")',
                          len(cause_orders[CAUSE_CAPACITY])),
     "单", "含延误与取消"),
    ("门店备货慢异常单数", (f'=COUNTIFS({DET_V_R},"门店备货慢")',
                            len(cause_orders[CAUSE_STORE])),
     "单", "含延误与取消"),
    ("派单路径异常异常单数", (f'=COUNTIFS({DET_V_R},"派单路径异常")',
                              len(cause_orders[CAUSE_ROUTE])),
     "单", "含延误与取消"),
    ("主要根因", (f"=INDEX({RTS}!$A${RT_FIRST}:$A${RT_LAST},"
                  f"MATCH(MAX({RTS}!$G${RT_FIRST}:$G${RT_LAST}),"
                  f"{RTS}!$G${RT_FIRST}:$G${RT_LAST},0))", main_cause),
     "根因", "异常占比最大者"),
    ("需升级关闭接单分区数", (f'=COUNTIF({ZC}!$U${ZC_FIRST}:$U${ZC_LAST},'
                              f'"需升级关闭接单")', len(closed_zones)),
     "个", "管制=全域或异常率>=95%"),
    ("需跨区增援分区数", (f'=COUNTIF({ZC}!$V${ZC_FIRST}:$V${ZC_LAST},'
                          f'"需跨区增援")', len(reinforce_zones)),
     "个", "主根因=运力不足且未关闭"),
    ("增援运力缺口合计", (f'=SUMIF({ZC}!$V${ZC_FIRST}:$V${ZC_LAST},'
                          f'"需跨区增援",{ZC}!$M${ZC_FIRST}:$M${ZC_LAST})',
                          reinforce_gap_total), "骑手", "峰值运力缺口合计"),
    ("气象严重度≥5分区数", (f'=COUNTIF({ZB}!$R${ZB_FIRST}:$R${ZB_LAST},">=5")',
                            sum(1 for z in ZONES if weather_score(z) >= W_THRESH)),
     "个", "W=降雨+积水+管制评分"),
    ("恰压线判例数", 10, "项",
     "订单级10例：正常单delay=0、豁免上限60min、超限61min、派单等待45/46min、"
     "取货腿超基准15min边界22/23min、催单2/3次、应急商品延误30/35min；"
     "分区级1例：宝山大华异常率91.4286%未达95%判观察不关闭"),
    ("异常率最高分区", (f"=INDEX({ZC}!$B${ZC_FIRST}:$B${ZC_LAST},"
                        f"MATCH(MAX({ZC}!$I${ZC_FIRST}:$I${ZC_LAST}),"
                        f"{ZC}!$I${ZC_FIRST}:$I${ZC_LAST},0))",
                        ZONE_BY_CODE[worst_zone]["name"]),
     "分区", "异常率最大者"),
    ("可豁免延误金额", (f'=SUMIFS({DET_I_R},{DET_W_R},"可豁免延误")',
                        fnum(EXEMPT_AMOUNT)), "元", "豁免清单金额合计"),
    ("需主动安抚金额", (f'=SUMIFS({DET_I_R},{DET_W_R},"需主动安抚")',
                        fnum(COMFORT_AMOUNT)), "元", "安抚清单金额合计"),
    ("全部闭合", (f"=IF(MAX('归集闭合校验'!$G$4:$G${CLS_LAST})=0,"
                   f"\"是\",\"否\")", "是"),
     "判定", "五级归集最大绝对差=0"),
]
SUM_FMT_MAP = {9: PCT6_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 29: NUM2_FMT, 30: NUM2_FMT}
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = SUM_FMT_MAP.get(ri)
        if col == 2 and isinstance(val, tuple) and fmt is None:
            if isinstance(val[1], (int, float, Decimal)):
                fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        elif col == 2 and not isinstance(val, tuple) and isinstance(val, (int, float)):
            fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 延误识别报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 暴雨延误识别专项报告（{EVENT_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
closed_names = "、".join(ZONE_BY_CODE[c]["name"] for c in closed_zones)
reinforce_names = "、".join(z["name"] for z in reinforce_zone_rows)
donor_text = donors.get(reinforce_zone_rows[0]["code"], "—") if reinforce_zone_rows else "—"
cause_share_txt = "、".join(
    f"{c}{len(cause_orders[c])}单（占异常单{pct6_ratio(len(cause_orders[c]), len(exception_orders)) * 100:.1f}%）"
    for c in CAUSES)
band_txt = "、".join(f"{k.replace('延误', '')}{v}单" for k, v in bands.items())
rep_lines = [
    ("一、监控范围与气象背景",
     f"本次专项覆盖{len(ZONES)}个上海高单量即时配送分区（浦东张江科学城、徐汇滨江、静安寺商圈、"
     f"普陀长寿路、闵行莘庄、宝山大华），统计时段为{EVENT_DATE.isoformat()}（周六）晚高峰"
     f"18:00-20:30下单窗口，共监控订单{N}单（含应急商品与常规商品），"
     "背景为上海中心气象台暴雨黄色预警生效、部分分区发布橙色分区预警并伴随路面积水与局部交通管制。"),
    ("二、总体结论",
     f"监控期内已签收订单{total_signed}单，延误订单{len(delayed_orders)}单，延误率"
     f"{pct6_ratio(len(delayed_orders), total_signed) * 100:.2f}%；另有取消订单{len(cancelled_orders)}单。"
     f"异常订单合计{len(exception_orders)}单，延误订单金额{DELAY_AMOUNT}元，"
     f"累计延误{DELAY_MIN_TOTAL}分钟，平均每单延误{DELAY_MIN_TOTAL / len(delayed_orders):.0f}分钟。"
     f"延误分钟分布：{band_txt}。"),
    ("三、根因分布",
     f"按附件05判定规则归集，四类根因分布为：{cause_share_txt}。"
     f"{main_cause}为主要根因，主要由红色/橙色降雨预警、严重路面积水与全域交通管制叠加周末晚高峰"
     "所致；运力不足集中于骑手出勤率低于80%的徐汇滨江分区；门店备货慢集中于拣货打包基准时长偏长的"
     "静安寺商圈分区；派单路径异常集中于绕行系数达到1.25的普陀长寿路分区。"),
    ("四、分区处置判定",
     f"需升级关闭接单分区{len(closed_zones)}个：{closed_names}（管制=全域或异常率>=95%，"
     f"异常率分别为{'、'.join(format(zone_stats[c]['exc_rate'], '.4f') for c in closed_zones)}）。"
     f"需跨区增援分区{len(reinforce_zones)}个：{reinforce_names}（分区主根因=运力不足且未达关闭阈值，"
     f"峰值运力缺口{reinforce_gap_total}名骑手），建议由{donor_text}机动骑手余量支援。"
     f"宝山大华分区异常率{zone_stats['ZN-BS06']['exc_rate']:.4f}虽高但未达95%阈值且非全域管制，"
     "判定为持续观察而非关闭。"),
    ("五、四类处置清单要点",
     f"可豁免延误清单{len(EX_LIST)}单（金额{EXEMPT_AMOUNT}元）：已签收延误、根因=天气不可抗力、"
     "延误<=60分钟且非高风险单（催单<3次且非应急商品延误>30分钟），建议免除时效考核但保留客户关怀。"
     f"需主动安抚清单{len(CM_LIST)}单（金额{COMFORT_AMOUNT}元）：异常单中催单>=2次、"
     "应急商品延误>30分钟或应急商品取消，须30分钟内外呼/短信安抚并视情补偿。"
     f"常规异常跟进{len(action_orders[ACTION_FOLLOW])}单、正常履约{len(action_orders[ACTION_NORMAL])}单"
     "按常规SOP处理。"),
    ("六、归集闭合验证",
     "订单总数、已签收数、取消数、延误数、异常数、延误金额、订单金额、延误分钟、"
     "豁免/安抚清单订单数与金额、增援/关闭分区数共16项指标在订单明细层、分区测算层、"
     "根因统计层、处置清单层、结论总览层五个归集层级间逐级勾稽，最大绝对差0，"
     "归集闭合校验全部通过，可作为暴雨延误专项的可信底稿。"),
    ("七、改进建议",
     "1. 豁免口径固化：将'天气不可抗力+延误<=60分钟+非高风险单'写入考核规则，"
     "豁免单仍推送安抚话术避免客诉升级。\n"
     "2. 运力预案：气象橙色预警发布后2小时内向出勤率<80%分区调拨机动骑手，"
     "徐汇滨江类低出勤分区建立跨区增援白名单。\n"
     "3. 门店侧：静安寺商圈拣货打包基准>=12分钟，暴雨日提前1小时备货并增开打包位。\n"
     "4. 派单侧：绕行系数>=1.25分区启用动态改派与路径重算，派单等待>45分钟自动升级人工干预。\n"
     "5. 应急商品：婴儿奶粉/纸尿裤/辅食订单延误>30分钟触发优先派单与主动补偿，"
     "避免母婴高敏场景客诉。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_暴雨延误识别与处置底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wbv["订单延误明细归集"]
ws_z2 = wbv["分区延误测算"]
ws_r2 = wbv["根因分类统计"]
ws_c2 = wbv["四类处置清单"]
ws_k2 = wbv["归集闭合校验"]
ws_v2 = wbv["延误识别结论总览"]

errors = []
# 1) 明细行数
n_rows = sum(1 for i in range(DET_FIRST, DET_LAST + 1)
             if ws_d2.cell(row=i, column=1).value)
if n_rows != N:
    errors.append(f"明细行数 {n_rows} != {N}")
# 2) 明细延误分钟合计（仅正向，与SUMIFS(">0")同口径）
sum_u = sum(float(ws_d2.cell(row=i, column=21).value)
            for i in range(DET_FIRST, DET_LAST + 1)
            if isinstance(ws_d2.cell(row=i, column=21).value, (int, float))
            and ws_d2.cell(row=i, column=21).value > 0)
if abs(sum_u - DELAY_MIN_TOTAL) > 0.5:
    errors.append(f"明细延误分钟合计 {sum_u} != {DELAY_MIN_TOTAL}")
# 3) 根因/处置缓存值计数与 Python 派生一致
v_counts = defaultdict(int)
w_counts = defaultdict(int)
for i in range(DET_FIRST, DET_LAST + 1):
    v_counts[ws_d2.cell(row=i, column=22).value] += 1
    w_counts[ws_d2.cell(row=i, column=23).value] += 1
for c in CAUSES:
    if v_counts[c] != len(cause_orders[c]):
        errors.append(f"根因[{c}]缓存计数 {v_counts[c]} != {len(cause_orders[c])}")
for a in action_orders:
    if w_counts[a] != len(action_orders[a]):
        errors.append(f"处置[{a}]缓存计数 {w_counts[a]} != {len(action_orders[a])}")
# 4) 分区测算合计行
zc_tr = ZC_LAST + 1
if ws_z2.cell(row=zc_tr, column=3).value != N:
    errors.append(f"测算合计订单数 {ws_z2.cell(row=zc_tr, column=3).value} != {N}")
if ws_z2.cell(row=zc_tr, column=5).value != len(delayed_orders):
    errors.append("测算合计延误数不符")
if abs(float(ws_z2.cell(row=zc_tr, column=10).value) - float(DELAY_AMOUNT)) > 0.01:
    errors.append("测算合计延误金额不符")
# 5) 根因统计合计行
rt_tr = RT_LAST + 1
if ws_r2.cell(row=rt_tr, column=2).value != len(exception_orders):
    errors.append("根因合计异常数不符")
if abs(float(ws_r2.cell(row=rt_tr, column=5).value) - float(DELAY_AMOUNT)) > 0.01:
    errors.append("根因合计延误金额不符")
# 6) 清单行数缓存
if ws_c2.cell(row=ex_tr, column=2).value != len(EX_LIST):
    errors.append(f"豁免清单行数 {ws_c2.cell(row=ex_tr, column=2).value} != {len(EX_LIST)}")
if ws_c2.cell(row=cm_tr, column=2).value != len(CM_LIST):
    errors.append("安抚清单行数不符")
if ws_c2.cell(row=rb_tr, column=8).value != len(reinforce_zone_rows):
    errors.append("增援分区数不符")
if ws_c2.cell(row=cb_tr, column=7).value != len(closed_zone_rows):
    errors.append("关闭分区数不符")
# 7) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_k2.cell(row=i, column=7).value
    if v is None or abs(float(v)) > 0.005:
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 8) 总览关键值
checks = [
    (5, N), (8, len(delayed_orders)), (23, len(closed_zones)),
    (24, len(reinforce_zones)), (14, len(EX_LIST)), (15, len(CM_LIST)),
    (16, len(action_orders[ACTION_FOLLOW])), (17, len(action_orders[ACTION_NORMAL])),
]
for rr, exp in checks:
    v = ws_v2.cell(row=rr, column=2).value
    if v is None or int(float(v)) != exp:
        errors.append(f"总览B{rr}={v} 期望{exp}")
for rr, exp in [(10, DELAY_AMOUNT), (11, TOTAL_AMOUNT), (29, EXEMPT_AMOUNT),
                (30, COMFORT_AMOUNT)]:
    v = ws_v2.cell(row=rr, column=2).value
    if v is None or abs(float(v) - float(exp)) > 0.01:
        errors.append(f"总览B{rr}={v} 期望{exp}")
if ws_v2.cell(row=31, column=2).value != "是":
    errors.append(f"总览B31={ws_v2.cell(row=31, column=2).value} 期望'是'")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "event_date": EVENT_DATE.isoformat(),
    "window": "18:00-20:30下单/23:00前完结复盘",
    "orders": N,
    "zones": len(ZONES),
    "zone_stats": {zc: {k: (float(v) if isinstance(v, Decimal) else v)
                        for k, v in s.items()} for zc, s in zone_stats.items()},
    "closed_zones": closed_zones,
    "reinforce_zones": reinforce_zones,
    "donors": donors,
    "causes": {c: len(cause_orders[c]) for c in CAUSES},
    "actions": {a: len(action_orders[a]) for a in action_orders},
    "delayed_orders": len(delayed_orders),
    "cancelled_orders": len(cancelled_orders),
    "exception_orders": len(exception_orders),
    "delay_amount": float(DELAY_AMOUNT),
    "cancel_amount": float(CANCEL_AMOUNT),
    "total_amount": float(TOTAL_AMOUNT),
    "delay_min_total": DELAY_MIN_TOTAL,
    "delay_rate": float(pct6_ratio(len(delayed_orders), total_signed)),
    "bands": bands,
    "boundary_cases": {k: {"cause": v["cause"], "action": v["action"],
                           "delay": v.get("delay"), "dispatch_wait": v.get("dispatch_wait"),
                           "pickup_leg": v.get("pickup_leg"), "urge": v.get("urge")}
                       for k, v in BOUNDARY.items()},
    "attachments": [
        "附件01_暴雨延误专项监控任务总账.xlsx",
        "附件02_分区气象管制与运力基线.xlsx",
        "附件03_即时订单监控明细台账.xlsx",
        "附件04_应急商品与订单紧急度规范.xlsx",
        "附件05_延误识别与处置判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_暴雨延误识别与处置底稿.xlsx",
    "assertions": {
        "orders_eq_420": N == 420,
        "zones_eq_6": len(ZONES) == 6,
        "delayed_eq_320": len(delayed_orders) == 320,
        "cancelled_eq_17": len(cancelled_orders) == 17,
        "delay_amt_eq_50950_04": DELAY_AMOUNT == Decimal("50950.04"),
        "total_amt_eq_66259_78": TOTAL_AMOUNT == Decimal("66259.78"),
        "causes_all_present": all(len(cause_orders[c]) > 0 for c in CAUSES),
        "actions_all_present": all(len(action_orders[a]) > 0 for a in action_orders),
        "closed_zones_eq_2": len(closed_zones) == 2,
        "reinforce_zones_eq_1": len(reinforce_zones) == 1,
        "xuhui_reinforce": "ZN-XH02" in reinforce_zones,
        "mh05_closed": "ZN-MH05" in closed_zones,
        "pd01_closed": "ZN-PD01" in closed_zones,
        "bs06_not_closed": "ZN-BS06" not in closed_zones,
        "closure_all_zero": all(
            abs(float(ws_k2.cell(row=i, column=7).value or 0)) <= 0.005
            for i in range(4, CLS_LAST + 1)),
        "list_counts_match": (
            ws_c2.cell(row=ex_tr, column=2).value == len(EX_LIST)
            and ws_c2.cell(row=cm_tr, column=2).value == len(CM_LIST)),
        "summary_all_closed": ws_v2.cell(row=31, column=2).value == "是",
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
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")



