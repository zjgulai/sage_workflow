#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467600785188 承运商管理工作流 > 制定承运商整改计划（P2，meta_hit=false，wave_84 T3）
场景：棉朵BloomBaby 双12大促履约保障整改专项——针对大促峰值预测下华东/华南重点线路运力不足、
      夜间分拣积压、冷链辅食温控断链和逆向退货积压风险，制定承运商节前整改与保障计划；
      事件驱动、峰值保障、日粒度跟踪，与同 s3 常规月度整改（T2）区隔。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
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

TID = "7709037467600785188"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL, HERE):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"

# ============================================================
# 一、大促时间轴与判定口径
# ============================================================
AS_OF = date(2026, 11, 24)          # 计划基准日
RECT_START = date(2026, 11, 25)     # 整改窗口起
RECT_END = date(2026, 11, 30)       # 整改窗口止（节前全部到位）
SVC_START = date(2026, 11, 28)      # 增配服务期起
ACT_START = date(2026, 12, 1)       # 大促活动期起
ACT_END = date(2026, 12, 13)        # 大促活动期止
PEAK_DATE = date(2026, 12, 12)      # 峰值日
RETRO_DATE = date(2026, 12, 16)     # 大促复盘日
ACT_DAYS = (ACT_END - ACT_START).days + 1    # 13
SVC_DAYS = (ACT_END - SVC_START).days + 1    # 16（11-28~12-13 含首尾）

COVER_GREEN = Decimal("1.00")    # 增配后覆盖率>=100% 判绿
COVER_YELLOW = Decimal("0.90")   # >=90% 判黄，<90% 判红
VEH_RATE = 3800                  # 增配车辆 单价 元/车·天
LABOR_RATE = 280                 # 增配分拣人手 单价 元/人·天
HUB_RATE = 9600                  # 临时分拨点 单价 元/点·天
HUB_CAPACITY = 12000             # 临时分拨点单点日均分拨能力（件）
RISK_LEVELS = ("高", "中", "低")

# ============================================================
# 二、样式、公式缓存与通用写表工具（与既有答案包同构）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
TIME_FMT = "hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO6_FMT = "0.000000"
PCT0_FMT = "0%"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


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
# 三、主数据：发货仓、承运商、线路、配送产品
# ============================================================
# 发货仓：华北仓本期作为华北大区到仓中转与同城仓配节点，不设独立干线始发
WAREHOUSES = [
    ("WH-E", "棉朵BloomBaby华东仓（上海嘉定）", "上海", "华东"),
    ("WH-S", "棉朵BloomBaby华南仓（广州增城）", "广州", "华南"),
    ("WH-W", "棉朵BloomBaby西南仓（成都双流）", "成都", "西南"),
    ("WH-N", "棉朵BloomBaby华北仓（廊坊）", "廊坊", "华北"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}

# 承运商：code, 名称, 承运类型, 主营区域, 合作起始
CARRIERS = [
    ("CAR-01", "华东联运物流", "干线零担+仓配一体", "华东/华北", "2024-03"),
    ("CAR-02", "南粤速达物流", "华南干线主承运", "华南/华东", "2023-06"),
    ("CAR-03", "云帆智慧物流", "跨区干线+智慧调度", "全国干线", "2024-01"),
    ("CAR-04", "恒信快运", "跨区快运", "华南→华东", "2024-09"),
    ("CAR-05", "中原速递", "华北方向干线", "华东→华北", "2025-02"),
    ("CAR-06", "海纳配送", "区域配送+备选运力", "华南区域", "2025-05"),
]
CAR_BY_CODE = {c[0]: c for c in CARRIERS}

# 配送产品：code, 名称, 件单比（件/单）
PRODUCTS = [
    ("HEAVY", "重货（奶粉纸尿裤套装）", 4),
    ("AMBIENT", "常温标品", 2),
    ("COLD", "冷链辅食", 3),
]
PROD_BY_CODE = {p[0]: p for p in PRODUCTS}

# 线路：code, 名称, 始发仓, 目的大区, 是否重点线路, 峰值日预测单量, 品类权重(H/A/C), 常态日均单量
ROUTES = [
    ("RT01", "华东仓→华东大区干线", "WH-E", "华东", "是", 96000,
     (0.34, 0.46, 0.20), 52000),
    ("RT02", "华东仓→华北大区干线", "WH-E", "华北", "否", 38000,
     (0.30, 0.52, 0.18), 21000),
    ("RT03", "华南仓→华南大区干线", "WH-S", "华南", "是", 84000,
     (0.36, 0.44, 0.20), 47000),
    ("RT04", "华南仓→华东大区干线", "WH-S", "华东", "是", 72000,
     (0.38, 0.42, 0.20), 40000),
    ("RT05", "西南仓→西南大区干线", "WH-W", "西南", "否", 28000,
     (0.28, 0.55, 0.17), 16000),
]
RT_BY_CODE = {r[0]: r for r in ROUTES}
RT_CODES = [r[0] for r in ROUTES]
for r in ROUTES:
    assert abs(sum(r[6]) - 1.0) < 0.000001, r[0]

# 活动阶段（日粒度）
def stage_of(idx):
    if idx <= 5:
        return "预热爬坡期"
    if idx <= 10:
        return "爆发冲刺期"
    if idx == 11:
        return "峰值日"
    return "返场回落期"


CURVE = [0.38, 0.44, 0.51, 0.58, 0.66, 0.73, 0.80, 0.87, 0.92, 0.96, 0.98, 1.00, 0.55]
assert len(CURVE) == ACT_DAYS

# ============================================================
# 四、峰值订单预测生成（线路×日期×品类，195 单元，确定性）
# ============================================================
def split_orders(total, weights):
    """最大余数法把 total 按权重拆成3个整数，合计精确等于 total。"""
    raw = [total * w for w in weights]
    fl = [int(x) for x in raw]
    rem = total - sum(fl)
    order = sorted(range(3), key=lambda i: raw[i] - fl[i], reverse=True)
    for i in order[:rem]:
        fl[i] += 1
    assert sum(fl) == total
    return fl


FORECAST = []   # 每行: dict(date, rt, prod_idx, orders, pieces, stage)
for didx in range(ACT_DAYS):
    dt = ACT_START + timedelta(days=didx)
    for rt in ROUTES:
        day_total = int(round(rt[5] * CURVE[didx]))
        prods = split_orders(day_total, rt[6])
        for pidx, p in enumerate(PRODUCTS):
            orders = prods[pidx]
            FORECAST.append(dict(
                date=dt, rt=rt[0], rt_name=rt[1], wh=rt[2], region=rt[3],
                prod=p[0], prod_name=p[1], orders=orders,
                ratio=p[2], pieces=orders * p[2], stage=stage_of(didx), didx=didx))
N_FORECAST = len(FORECAST)
assert N_FORECAST == len(ROUTES) * ACT_DAYS * len(PRODUCTS) == 195

# 线路日粒度聚合（日×线路）
RT_DAY = {}   # (rt, didx) -> orders
for f in FORECAST:
    RT_DAY[(f["rt"], f["didx"])] = RT_DAY.get((f["rt"], f["didx"]), 0) + f["orders"]

# 每线路峰值日必须是 2026-12-12（didx=11）
for rt in ROUTES:
    daily = [RT_DAY[(rt[0], d)] for d in range(ACT_DAYS)]
    am = max(range(ACT_DAYS), key=lambda d: daily[d])
    assert am == 11, (rt[0], am, daily)
    assert daily[11] == rt[5], (rt[0], daily[11], rt[5])

# 峰值日件数/活动期总量
RT_PEAK_PIECES = {}
RT_PEAK_ORDERS = {}
RT_PERIOD_ORDERS = {}
RT_PERIOD_PIECES = {}
for rt in ROUTES:
    peak_rows = [f for f in FORECAST if f["rt"] == rt[0] and f["didx"] == 11]
    RT_PEAK_PIECES[rt[0]] = sum(f["pieces"] for f in peak_rows)
    RT_PEAK_ORDERS[rt[0]] = sum(f["orders"] for f in peak_rows)
    RT_PERIOD_ORDERS[rt[0]] = sum(f["orders"] for f in FORECAST if f["rt"] == rt[0])
    RT_PERIOD_PIECES[rt[0]] = sum(f["pieces"] for f in FORECAST if f["rt"] == rt[0])

TOTAL_PEAK_ORDERS = sum(RT_PEAK_ORDERS.values())
TOTAL_PEAK_PIECES = sum(RT_PEAK_PIECES.values())
TOTAL_PERIOD_ORDERS = sum(RT_PERIOD_ORDERS.values())
TOTAL_PERIOD_PIECES = sum(RT_PERIOD_PIECES.values())
print("forecast:", N_FORECAST, "rows | peak orders", TOTAL_PEAK_ORDERS,
      "| peak pieces", TOTAL_PEAK_PIECES, "| period orders", TOTAL_PERIOD_ORDERS)

# ============================================================
# 五、承运商×线路运力测算（8 个承运单元）
# ============================================================
# aid, 线路, 承运商, 分担比例, 合同日均运力(件), 增配车辆, 单车日产能(件), 增配人手,
# 临时分拨点, 申报截单, 夜间风险, 冷链风险, 逆向风险, 申报备注
ASSIGNMENTS = [
    ("A01", "RT01", "CAR-01", 0.60, 140000, 12, 3000, 30, 2, "20:00", "高", "中", "高",
     "主承运加密班次，增开夜间干线"),
    ("A02", "RT01", "CAR-03", 0.40, 100000, 5, 2800, 14, 1, "21:00", "中", "低", "中",
     "智慧调度动态派单，承接溢出"),
    ("A03", "RT02", "CAR-05", 1.00, 92000, 5, 2600, 12, 0, "21:30", "低", "低", "低",
     "华北方向专线，增配周转车辆"),
    ("A04", "RT03", "CAR-02", 0.70, 140000, 14, 3200, 36, 2, "20:30", "高", "高", "高",
     "华南主承运，增配车辆+夜间分拣人手"),
    ("A05", "RT03", "CAR-06", 0.30, 62000, 4, 2500, 10, 1, "21:30", "中", "中", "中",
     "区域配送备选，承接峰值溢出"),
    ("A06", "RT04", "CAR-04", 0.55, 98000, 8, 3000, 20, 1, "20:30", "高", "高", "中",
     "跨区快运主力，冷链辅食专车"),
    ("A07", "RT04", "CAR-01", 0.45, 80000, 5, 2600, 14, 1, "20:00", "中", "中", "高",
     "华东联运跨区承接，退货逆向通道"),
    ("A08", "RT05", "CAR-03", 1.00, 58000, 3, 2400, 9, 2, "21:30", "高", "高", "中",
     "西南偏远线路运力池有限，增配到顶"),
]
N_ASSIGN = len(ASSIGNMENTS)

# 需求件数 = 线路峰值件数 × 分担比例（Decimal 精确）
ASSIGN_DEMAND = {}
for a in ASSIGNMENTS:
    demand = D(RT_PEAK_PIECES[a[1]]) * D(str(a[3]))
    # 峰值件数均为偶数且分担比例为两位小数，乘积必为整数；
    # 断言兜底，防止 Excel 端 float 乘法与 Decimal 在 .5 边界产生 1 件差
    assert demand == demand.to_integral_value(), (a[0], demand)
    ASSIGN_DEMAND[a[0]] = int(demand)
assert sum(ASSIGN_DEMAND.values()) == TOTAL_PEAK_PIECES, \
    (sum(ASSIGN_DEMAND.values()), TOTAL_PEAK_PIECES)
ASSIGN_DEMAND_SUM = {rt: sum(ASSIGN_DEMAND[a[0]] for a in ASSIGNMENTS if a[1] == rt)
                     for rt in RT_CODES}

# 覆盖率与状态
ASSIGN_CALC = {}
for a in ASSIGNMENTS:
    aid, rt, car, share = a[0], a[1], a[2], a[3]
    contract, veh, vcap, head, hubs = a[4], a[5], a[6], a[7], a[8]
    demand = ASSIGN_DEMAND[aid]
    add_cap = veh * vcap
    post_cap = contract + add_cap
    pre_cov = pct6_ratio(contract, demand)
    post_cov = pct6_ratio(post_cap, demand)
    gap = demand - post_cap
    status = "绿" if D(post_cov) >= COVER_GREEN else ("黄" if D(post_cov) >= COVER_YELLOW else "红")
    ASSIGN_CALC[aid] = dict(demand=demand, contract=contract, veh=veh, vcap=vcap,
                            head=head, hubs=hubs, add_cap=add_cap, post_cap=post_cap,
                            pre_cov=pre_cov, post_cov=post_cov, gap=gap, status=status)

# 分线路分担比例闭合
for rt in RT_CODES:
    s = sum(D(str(a[3])) for a in ASSIGNMENTS if a[1] == rt)
    assert abs(s - Decimal("1")) < Decimal("0.000001"), (rt, s)

print("assignments:")
for a in ASSIGNMENTS:
    c = ASSIGN_CALC[a[0]]
    print(f"  {a[0]} {a[1]}/{a[2]} demand={c['demand']} pre={c['pre_cov']:.6f} "
          f"post={c['post_cov']:.6f} status={c['status']}")
STATUS_COUNT = {s: sum(1 for c in ASSIGN_CALC.values() if c["status"] == s) for s in ("绿", "黄", "红")}
assert STATUS_COUNT == {"绿": 4, "黄": 3, "红": 1}, STATUS_COUNT

# ============================================================
# 六、整改投入预算（车辆/人手/分拨点，16 天服务期）
# ============================================================
for a in ASSIGNMENTS:
    c = ASSIGN_CALC[a[0]]
    veh_fee = c["veh"] * VEH_RATE * SVC_DAYS
    lab_fee = c["head"] * LABOR_RATE * SVC_DAYS
    hub_fee = c["hubs"] * HUB_RATE * SVC_DAYS
    c.update(veh_fee=veh_fee, lab_fee=lab_fee, hub_fee=hub_fee,
             total_fee=veh_fee + lab_fee + hub_fee)
TOTAL_VEH = sum(c["veh"] for c in ASSIGN_CALC.values())
TOTAL_HEAD = sum(c["head"] for c in ASSIGN_CALC.values())
TOTAL_HUBS = sum(c["hubs"] for c in ASSIGN_CALC.values())
TOTAL_ADD_CAP = sum(c["add_cap"] for c in ASSIGN_CALC.values())
TOTAL_POST_CAP = sum(c["post_cap"] for c in ASSIGN_CALC.values())
TOTAL_CONTRACT = sum(c["contract"] for c in ASSIGN_CALC.values())
TOTAL_FEE = sum(c["total_fee"] for c in ASSIGN_CALC.values())
TOTAL_VEH_FEE = sum(c["veh_fee"] for c in ASSIGN_CALC.values())
TOTAL_LAB_FEE = sum(c["lab_fee"] for c in ASSIGN_CALC.values())
TOTAL_HUB_FEE = sum(c["hub_fee"] for c in ASSIGN_CALC.values())
OVERALL_COV = pct6_ratio(TOTAL_POST_CAP, TOTAL_PEAK_PIECES)
print("budget: vehicles", TOTAL_VEH, "headcount", TOTAL_HEAD, "hubs", TOTAL_HUBS,
      "| total fee", TOTAL_FEE, "| overall cov", OVERALL_COV)

# ============================================================
# 七、整改事项、日监控指标与应急预案（计划侧产物数据）
# ============================================================
DL_BY_STATUS = {"红": date(2026, 11, 26), "黄": date(2026, 11, 28), "绿": date(2026, 11, 30)}
HUB_SITE = {"RT01": "上海/杭州临时分拨点", "RT02": "石家庄临时分拨点", "RT03": "广州/深圳临时分拨点",
            "RT04": "上海临时分拨点", "RT05": "成都临时分拨点"}


def rt_label(rt):
    r = RT_BY_CODE[rt]
    return f"{r[1]}（{r[2]}→{r[3]}）"


def car_label(car):
    return CAR_BY_CODE[car][1]


MEASURES = []   # (编号, 类别, 关联线路, 关联承运商, 内容, 责任方, 目标值, 完成期限, 验证方式, 状态)
_mn = [0]


def add_measure(cat, rt, car, content, owner, target, deadline, verify):
    _mn[0] += 1
    MEASURES.append((f"Z{_mn[0]:02d}", cat, rt_label(rt) if rt else "全部线路",
                     car_label(car) if car else "相关承运商", content, owner,
                     target, deadline, verify, "计划内"))


# Z01-Z08 运力增配（每个承运单元一项）
for a in ASSIGNMENTS:
    aid, rt, car = a[0], a[1], a[2]
    c = ASSIGN_CALC[aid]
    st = c["status"]
    tgt = {"绿": "增配后覆盖率≥100%（绿档）",
           "黄": "增配后覆盖率≥90%并纳入日监控（黄档）",
           "红": "增配至运力上限，残余缺口由应急预案兜底"}[st]
    veh_type = "重型厢式货车" if rt in ("RT01", "RT03", "RT04") else "中型厢式货车"
    add_measure("运力增配", rt, car,
                f"{rt_label(rt)}{car_label(car)}分担{int(a[3] * 100)}%峰值需求{c['demand']:,}件/日；"
                f"增配{a[5]}台{veh_type}（单车日产能{a[6]:,}件）+{a[7]}名分拣人手，"
                f"增配运力{c['add_cap']:,}件/日，增配后运力{c['post_cap']:,}件/日",
                f"{car_label(car)}（执行）+仓储中心（验收）", tgt,
                DL_BY_STATUS[st].isoformat() + "前到位",
                "增配运力验收单+2026-12-01试运行单量对账")

# Z09-Z15 临时分拨点（hubs>0 的承运单元）
for a in ASSIGNMENTS:
    if a[8] <= 0:
        continue
    aid, rt, car = a[0], a[1], a[2]
    c = ASSIGN_CALC[aid]
    cap = a[8] * HUB_CAPACITY
    add_measure("临时分拨点", rt, car,
                f"{rt_label(rt)}{car_label(car)}增设临时分拨点{a[8]}个（{HUB_SITE[rt]}），"
                f"单点日均分拨能力{HUB_CAPACITY:,}件，合计分拨能力≥{cap:,}件/日，"
                f"缓解干线运力与夜间分拣压力",
                f"{car_label(car)}+仓储中心", f"分拨点2026-12-01前投用，分拨能力≥{cap:,}件/日",
                DL_BY_STATUS[c["status"]].isoformat() + "前投用",
                "分拨点入场验收+首日分拨量对账")

# Z16-Z20 截单时间优化（每条线路一项，核定=承运商申报最早值）
for rt in RT_CODES:
    props = [a[9] for a in ASSIGNMENTS if a[1] == rt]
    cut = min(props)
    ch, cm = cut.split(":")
    reserve_h = Decimal(22) - (Decimal(ch) + Decimal(cm) / Decimal(60))
    reserve_txt = f"{reserve_h}小时" if reserve_h != reserve_h.to_integral_value() else f"{int(reserve_h)}小时"
    add_measure("截单时间优化", rt, None,
                f"{rt_label(rt)}大促期间截单时间由常态22:00提前至{cut}，"
                f"为峰值日分拣与干线发运预留{reserve_txt}以上作业窗口",
                "仓储中心+客服中心", "截单后订单100%纳入当日分拣计划，截单配置12-01生效",
                "2026-11-27前系统配置完成", "客服系统截单配置核验+首日截单数据抽查")

# Z21-Z24 夜间分拣保障（夜间风险=高）
for a in ASSIGNMENTS:
    if a[10] != "高":
        continue
    aid, rt, car = a[0], a[1], a[2]
    add_measure("夜间分拣保障", rt, car,
                f"{rt_label(rt)}{car_label(car)}夜间分拣高峰保障：启用临时分拨点夜间作业、"
                f"增派夜班分拣人手、分拣窗口延长至次日02:00，压降23:00积压",
                "仓储中心值班经理+承运商", "夜间分拣积压≤8,000件/日（黄色阈值以下）",
                "2026-11-29前方案落地", "夜间分拣排班表+首周积压数据复核")

# Z25-Z27 冷链温控保障（冷链风险=高）
for a in ASSIGNMENTS:
    if a[11] != "高":
        continue
    aid, rt, car = a[0], a[1], a[2]
    add_measure("冷链温控保障", rt, car,
                f"{rt_label(rt)}{car_label(car)}冷链辅食温控断链防控：冷链车辆加装温控记录仪、"
                f"配备备用冷源与冷链应急包装，冷链件优先妥投",
                "冷链管理专员+承运商", "冷链温控达标率≥99.50%，断链事件0起",
                "2026-11-29前方案落地", "温控记录仪抽检+冷链件全程温度回放")

# Z28-Z30 逆向退货保障（逆向风险=高）
for a in ASSIGNMENTS:
    if a[12] != "高":
        continue
    aid, rt, car = a[0], a[1], a[2]
    add_measure("逆向退货保障", rt, car,
                f"{rt_label(rt)}{car_label(car)}逆向退货积压防控：开设退货专仓分拣通道、"
                f"退货件次日出库时效保障、高值退货商品优先复核",
                "客服中心退货组+仓储中心", "逆向退货当日出库率≥85%（黄色阈值以上）",
                "2026-11-29前方案落地", "退货出库时效日报+积压件数复核")

# Z31-Z34 应急预案启用（非绿单元）
for a in ASSIGNMENTS:
    aid, rt, car = a[0], a[1], a[2]
    c = ASSIGN_CALC[aid]
    if c["status"] == "绿":
        continue
    if c["status"] == "红":
        content = (f"{rt_label(rt)}{car_label(car)}增配运力到顶后仍存缺口{abs(c['gap']):,}件/日；"
                   f"启用一级应急预案：备用承运商承接溢出件量+临时分拨点外包分拣+跨仓调拨")
        tgt = "应急预案12-01前演练完成，实际覆盖率（含备用运力）≥95%"
        dl = "2026-11-30前演练完成"
    else:
        content = (f"{rt_label(rt)}{car_label(car)}覆盖处于紧平衡（{c['post_cov'] * 100:.4f}%）；"
                   f"启用二级应急预案：备用运力待命+日监控加密至每4小时一报")
        tgt = "备用运力12-01前完成对接，日监控指标全绿或可控"
        dl = "2026-11-30前演练完成"
    add_measure("应急预案启用", rt, car, content, "物流中心应急小组", tgt, dl,
                "应急预案桌面演练记录+备用资源确认函")

N_MEASURES = len(MEASURES)
assert N_MEASURES == 34, N_MEASURES

# ============================================================
# 八、日监控指标与应急预案库
# ============================================================
MONITOR_METRICS = [
    ("当日妥投及时率", "当日妥投及时单量÷当日应妥投单量", "承运商TMS回传", "每日20:00",
     "<95.00%", "<90.00%", "承运商管理专员"),
    ("夜间分拣积压件数", "当日23:00尚未完成分拣的件数", "分拨中心WMS", "每日23:30",
     ">8,000件", ">15,000件", "仓储中心值班经理"),
    ("冷链温控达标率", "当日冷链件温控达标数÷冷链件总数", "冷链IoT+承运商温控记录仪", "每2小时",
     "<99.50%", "<98.00%", "冷链管理专员"),
    ("冷链断链事件数", "当日温控超标/断链事件发生次数", "冷链IoT告警", "每2小时",
     "≥1次", "≥3次", "冷链管理专员"),
    ("逆向退货当日出库率", "当日退货出库件数÷当日退货签收件数", "退货管理系统", "每日18:00",
     "<85.00%", "<75.00%", "客服中心退货组"),
    ("当日运力覆盖率", "当日实际可用运力÷当日预测需求件数", "运力调度系统", "每日08:00",
     "<95.00%", "<90.00%", "物流中心调度"),
    ("截单后漏发错发率", "截单后漏发+错发件数÷截单订单件数", "WMS+客服工单", "每日20:00",
     ">0.50%", ">1.00%", "仓储中心质检"),
    ("物流异常投诉件数", "当日妥投延误+破损+丢件投诉合计", "客服工单系统", "每日18:00",
     ">50件", ">100件", "客服中心"),
]

EMERGENCY_PLANS = [
    ("E1", "运力缺口持续超阈应急",
     "增配后覆盖率<90%且运力缺口>5,000件/日持续2日",
     "启用备用承运商（预案库CAR-SP1/CAR-SP2）承接溢出件量+临时分拨点外包分拣",
     "物流中心应急小组", "2小时内启动", "备用承运商预案库、外包分拨商"),
    ("E2", "夜间分拣积压超红线应急",
     "23:00分拣积压>15,000件",
     "启用全部临时分拨点夜间作业+跨仓调拨分拣人手+分拣窗口延长至次日02:00",
     "仓储中心值班经理", "1小时内启动", "临时分拨点、夜班人力库"),
    ("E3", "冷链温控断链应急",
     "单线路冷链断链≥3次/日或冷链温控达标率<98.00%",
     "启用备用冷源车辆+冷链应急包装+冷链件优先妥投+暂停非冷链占用冷链车辆",
     "冷链管理专员", "30分钟内启动", "备用冷链车辆、保温箱应急包"),
    ("E4", "逆向退货积压超红线应急",
     "逆向退货当日出库率<75.00%",
     "开设退货专仓分拣通道+临时增派退货分拣人手+高值退货商品优先复核",
     "客服中心退货组", "4小时内启动", "退货专仓、临时分拣人手"),
    ("E5", "承运商运力骤降应急",
     "合同承运商当日可用运力环比下降>20%",
     "切换备用线路/备用承运商，重新核定分担比例并上报物流中心",
     "物流中心调度", "2小时内启动", "备用承运商预案库"),
    ("E6", "极端天气预警应急",
     "台风/暴雨红色预警覆盖华东/华南始发或目的区域",
     "暂停受影响线路揽收，启动异地发货调拨，受灾线路截单豁免",
     "物流中心应急小组", "预警发布即启动", "异地仓调拨预案"),
    ("E7", "系统故障降级应急",
     "TMS/WMS系统宕机>30分钟",
     "切换手工登记+纸质运单降级流程，恢复后24小时内补录核对",
     "信息中心+仓储中心", "30分钟内启动", "手工降级流程、应急通讯组"),
]
N_PLANS = len(EMERGENCY_PLANS)

ESCALATION_LINES = [
    "日监控指标触发黄色阈值：当日18:00专项通报，责任人4小时内反馈处置措施并纳入次日跟踪。",
    "触发红色阈值：2小时内召开专项会，立即启动对应应急预案，当日21:00完成复盘并上报物流中心。",
    "同一指标连续2日触发红色：升级至物流中心总监，调整增配资源与分担比例。",
    "承运商整改逾期未完成验收：暂停当期大促费用结算，纳入下期合同准入评审。",
    "大促复盘（2026-12-16）：全量指标复盘+承运商考核输入下期合同谈判。",
]

# ============================================================
# 九、附件01 双12履约保障任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["计划基准日", "2026-11-24", "整改窗口", "2026-11-25至2026-11-30（10天，节前全部到位）"],
    ["大促活动期", "2026-12-01至2026-12-13（13天）", "峰值日", "2026-12-12"],
    ["增配服务期", "2026-11-28至2026-12-13（16天）", "复盘日", "2026-12-16"],
    ["覆盖范围", "6家承运商×5条核心线路×3类配送产品", "预测单元", "线路×日期×品类=195个日粒度单元"],
    ["重点线路", "RT01华东→华东、RT03华南→华南、RT04华南→华东", "责任部门", "物流中心承运商管理组牵头"],
    ["协同部门", "仓储中心/客服中心/冷链管理组/信息中心", "计划性质", "事件驱动·峰值保障·日粒度跟踪专项"],
    ["与常规整改区隔", "本计划为双12大促专项保障，不替代月度常规承运商整改闭环", "整改依据", "2026-10月度考核+大促峰值预测风险评估"],
    ["计划输出", "大促专项整改计划（运力缺口/整改事项/红黄绿状态/日监控/应急预案）", "验收口径", "见附件05判定规范"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[16, 62, 16, 62],
            title=f"{ENTITY} · 附件01 双12大促履约保障整改任务总账",
            notes=["口径：本计划为事件驱动专项，针对大促峰值预测下的运力、分拣、温控与逆向积压风险；"
                   "所有测算以附件02峰值预测、附件03承运商申报、附件04保障规范、附件05判定规范为唯一输入。"])
ws2 = wb.create_sheet("承运商清单")
car_rows = [[c[0], c[1], c[2], c[3], c[4], "纳入本期大促保障"] for c in CARRIERS]
write_table(ws2, 1, ["承运商编码", "承运商名称", "承运类型", "主营区域", "合作起始", "本期角色"], car_rows,
            widths=[12, 22, 20, 14, 12, 16],
            title=f"{ENTITY} · 附件01 参与大促保障承运商清单（{len(CARRIERS)}家）",
            notes=["口径：承运商清单为合同在履承运商；备用承运商预案库见附件04应急资源目录。"])
ws3 = wb.create_sheet("发货仓与线路清单")
wh_rows = [[w[0], w[1], w[2], w[3], "华北大区到仓中转+同城仓配" if w[0] == "WH-N" else "大促干线始发仓"]
           for w in WAREHOUSES]
write_table(ws3, 1, ["仓编码", "仓名称", "所在城市", "所属大区", "本期角色"], wh_rows,
            widths=[10, 40, 8, 8, 30],
            title=f"{ENTITY} · 附件01 发货仓清单（{len(WAREHOUSES)}个）",
            notes=["口径：华北仓本期作为华北大区到仓中转与同城仓配节点，不设独立干线始发；"
                   "华北大区干线需求由RT02承接。"])
r = ws3.max_row + 2
rt_rows = [[x[0], x[1], x[2], x[3], x[4], "华东/华南重点保障" if x[4] == "是" else "常规保障", x[5], x[7]]
           for x in ROUTES]
write_table(ws3, r, ["线路编码", "线路名称", "始发仓", "目的大区", "重点线路", "保障等级", "峰值日预测单量", "常态日均单量"],
            rt_rows, fmts={7: INT_FMT, 8: INT_FMT}, widths=[10, 26, 8, 8, 10, 18, 14, 14],
            title=f"{ENTITY} · 附件01 双12核心干线清单（{len(ROUTES)}条）",
            notes=["口径：峰值日预测单量为线路全品类合计订单量（件数按附件02件单比折算）；"
                   "线路×承运商分担比例见附件03。"])
wb.save(os.path.join(ATT, "附件01_双12履约保障任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十、附件02 峰值订单预测台账（195 行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "峰值预测明细"
rows = []
for f in FORECAST:
    rows.append([f["date"], f["rt"], f["rt_name"], f["wh"], f["region"],
                 f["prod"], f["prod_name"], f["orders"], f["ratio"], f["pieces"], f["stage"]])
write_table(ws, 1,
            ["日期", "线路编码", "线路名称", "始发仓", "目的大区", "品类编码", "品类名称",
             "预测单量", "件单比", "预测件数", "活动阶段"], rows,
            fmts={1: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[12, 10, 24, 8, 8, 10, 20, 10, 8, 10, 12],
            title=f"{ENTITY} · 附件02 双12峰值订单预测明细（{N_FORECAST}行=5线×13天×3品类）",
            notes=["口径：预测单量为订单量（单）；预测件数=预测单量×件单比；"
                   "件单比见「折算口径」表；峰值日=2026-12-12，各线路峰值日均为当日。"])
ws2 = wb.create_sheet("折算口径")
conv_rows = [
    ["件单比", "重货（奶粉纸尿裤套装）HEAVY", 4, "件/单", "大促套装囤货，件单比最高"],
    ["件单比", "常温标品 AMBIENT", 2, "件/单", "标品标件/组合装"],
    ["件单比", "冷链辅食 COLD", 3, "件/单", "冷链辅食礼盒装"],
    ["活动阶段", "预热爬坡期 2026-12-01~12-06", "5天", "—", "大促预热与尖货发酵"],
    ["活动阶段", "爆发冲刺期 2026-12-07~12-11", "5天", "—", "库存集中释放"],
    ["活动阶段", "峰值日 2026-12-12", "1天", "—", "全渠道峰值，运力最紧"],
    ["活动阶段", "返场回落期 2026-12-13", "1天", "—", "退货与售后高峰前段"],
    ["峰值日口径", "峰值日=各线路预测单量最高的自然日", "2026-12-12", "—", "经明细逐日复核确认"],
]
write_table(ws2, 1, ["口径项", "内容", "数值", "单位", "说明"], conv_rows,
            fmts={3: INT_FMT}, widths=[12, 44, 14, 8, 40],
            title=f"{ENTITY} · 附件02 峰值预测折算口径",
            notes=["口径：运力测算统一按件数（预测件数）口径；分担比例按线路峰值件数分摊。"])
wb.save(os.path.join(ATT, "附件02_峰值订单预测台账.xlsx"))
print("att02 done")

# ============================================================
# 十一、附件03 承运商运力与增配申报底表（8 行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "增配申报明细"
rows = []
for a in ASSIGNMENTS:
    aid, rt, car, share = a[0], a[1], a[2], a[3]
    rows.append([rt, RT_BY_CODE[rt][1], car, CAR_BY_CODE[car][1], share,
                 a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11], a[12], a[13], "已申报"])
write_table(ws, 1,
            ["线路编码", "线路名称", "承运商编码", "承运商名称", "分担比例", "合同日均运力件数",
             "增配车辆数", "单车日产能件数", "增配分拣人手数", "临时分拨点数", "申报截单时间",
             "夜间分拣风险自评", "冷链温控风险自评", "逆向退货风险自评", "应急预案摘要", "申报状态"],
            rows,
            fmts={5: PCT0_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[10, 22, 11, 18, 9, 14, 10, 12, 12, 12, 11, 14, 14, 14, 40, 10],
            title=f"{ENTITY} · 附件03 承运商运力与增配申报底表（{N_ASSIGN}个承运单元）",
            notes=["口径：分担比例为该承运商在本线路峰值件数中的承担比例，同一线路合计=100%；"
                   "合同日均运力为平日均值件数/日；增配运力=增配车辆数×单车日产能；"
                   "风险自评为承运商申报口径，供计划组核定。"])
ws2 = wb.create_sheet("计费与服务标准")
fee_rows = [
    ["增配车辆单价", "3,800", "元/车·天", "重型/中型厢式货车大促租赁均价"],
    ["增配分拣人手单价", "280", "元/人·天", "临时分拣人力含社保杂费"],
    ["临时分拨点单价", "9,600", "元/点·天", "短租分拨场地+基础水电"],
    ["增配计费天数", "16", "天", "2026-11-28至2026-12-13含首尾"],
    ["临时分拨点单点能力", "12,000", "件/日", "单点日均分拨处理能力上限参考"],
    ["申报截单规则", "承运商按线路申报截单时间，计划组按最保守（最早）值核定", "—", "—"],
]
write_table(ws2, 1, ["项目", "数值", "单位", "说明"], fee_rows,
            widths=[20, 12, 12, 50],
            title=f"{ENTITY} · 附件03 增配计费与服务标准",
            notes=["口径：整改投入预算=车辆费+人手费+分拨点费，均按16天服务期计；"
                   "分拨点按实际设置数量计费。"])
ws3 = wb.create_sheet("合同运力与分担口径")
cap_rows = [
    ["合同日均运力", "承运商在本线路的平日均值日处理能力（件/日），大促不含增配部分", "件/日"],
    ["增配运力", "增配车辆数×单车日产能件数，按日均口径", "件/日"],
    ["增配后运力", "合同日均运力+增配运力", "件/日"],
    ["覆盖率（增配前）", "合同日均运力÷线路峰值日需求件数×分担比例", "比例，6位小数"],
    ["覆盖率（增配后）", "增配后运力÷线路峰值日需求件数×分担比例", "比例，6位小数"],
    ["分担比例规则", "按线路峰值件数在承运商间分摊，同一线路合计=100%", "—"],
    ["需求件数口径", "线路峰值日预测件数×该承运商分担比例", "件/日"],
]
write_table(ws3, 1, ["口径项", "定义", "单位/精度"], cap_rows, widths=[18, 90, 16],
            title=f"{ENTITY} · 附件03 合同运力与分担口径",
            notes=["口径：覆盖率=运力÷需求；≥100%为充分覆盖，90%~100%为紧平衡，<90%为缺口（判定见附件05）。"])
wb.save(os.path.join(ATT, "附件03_承运商运力与增配申报底表.xlsx"))
print("att03 done")

# ============================================================
# 十二、附件04 冷链辅食温控与逆向退货保障规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "冷链温控规范"
cold_rows = [
    ["温控区间", "冷链辅食全程2~8℃", "℃", "超出即判温控异常"],
    ["监控频次", "冷链车辆与分拨点每2小时记录温度", "次/2小时", "全程可追溯"],
    ["断链判定", "连续2次超标或单次超标>4小时", "—", "判定为断链事件"],
    ["备用冷源", "冷链车辆须配备备用冷源/保温箱应急包", "每车1套", "断链时立即启用"],
    ["冷链件优先级", "温控异常时冷链件优先妥投与临时存储", "—", "暂停非冷链占用冷链资源"],
    ["应急冷链车辆", "预案库保留冷链备用车辆，30分钟内可调用", "—", "见应急资源目录"],
]
write_table(ws, 1, ["规范项", "要求", "量化口径", "说明"], cold_rows,
            widths=[16, 44, 16, 40],
            title=f"{ENTITY} · 附件04 冷链辅食温控保障规范",
            notes=["口径：冷链辅食（COLD）为温控敏感品类，双12期间冷链件量随峰值同步上升，"
                   "温控断链直接导致辅食报废与客诉。"])
ws2 = wb.create_sheet("逆向退货规范")
ret_rows = [
    ["退货率假设", "双12大促退货率按8%测算", "%", "高于常态5%"],
    ["退货签收→出库", "当日签收退货件次日完成出库", "时效", "积压时优先高值商品"],
    ["积压预警", "退货积压>当日签收量20%触发黄色预警", "%", "连续2日触发红色"],
    ["专仓通道", "大促期间设退货专仓分拣通道，不与正向混流", "—", "退货件独立动线"],
    ["逆向时效考核", "退货当日出库率纳入承运商日监控指标", "—", "阈值见附件05"],
]
write_table(ws2, 1, ["规范项", "要求", "量化口径", "说明"], ret_rows,
            widths=[18, 44, 16, 40],
            title=f"{ENTITY} · 附件04 逆向退货保障规范",
            notes=["口径：双12退货高峰滞后于发货高峰约1~2日，返场期（12-13）退货量达峰。"])
ws3 = wb.create_sheet("应急资源目录")
res_rows = [
    ["备用承运商CAR-SP1", "华东急送物流", "华东/华北溢出件承接", "4小时内响应", "T+0可用"],
    ["备用承运商CAR-SP2", "南方应急快运", "华南/华东溢出件承接", "4小时内响应", "T+0可用"],
    ["外包分拨商", "第三方分拨外包（2家框选）", "临时分拨点分拣外包", "12小时内进场", "按需启用"],
    ["应急车辆池", "社会车辆应急调用", "干线运力补充", "6小时内到位", "按需启用"],
    ["备用冷链车辆", "冷链车应急调用", "冷链断链时补位", "30分钟内调用", "T+0可用"],
    ["夜班人力库", "临时分拣人力储备", "夜间分拣/退货分拣补充", "4小时内到岗", "按需启用"],
]
write_table(ws3, 1, ["资源", "提供方", "用途", "响应时限", "可用状态"], res_rows,
            widths=[18, 26, 30, 14, 12],
            title=f"{ENTITY} · 附件04 大促应急资源目录",
            notes=["口径：应急资源仅在触发对应预案时启用，启用前不计入承诺运力。"])
wb.save(os.path.join(ATT, "附件04_冷链辅食温控与逆向退货保障规范.xlsx"))
print("att04 done")

# ============================================================
# 十三、附件05 大促日监控指标与红黄绿判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "日监控指标"
mon_rows = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6]] for m in MONITOR_METRICS]
write_table(ws, 1, ["监控指标", "监控口径", "数据源", "监控频次", "黄色阈值", "红色阈值", "责任岗位"],
            mon_rows, widths=[18, 40, 26, 10, 12, 12, 16],
            title=f"{ENTITY} · 附件05 双12日监控指标（{len(MONITOR_METRICS)}项）",
            notes=["口径：日监控期为2026-12-01至12-13共13天；黄色阈值触发当日通报，"
                   "红色阈值触发2小时内专项会+应急预案。"])
ws2 = wb.create_sheet("红黄绿判定规范")
rg_rows = [
    ["覆盖率（增配后）", "≥100%", "100%>覆盖率≥90%", "覆盖率<90%", "绿=保障充分；黄=紧平衡需日监控；红=缺口须应急兜底"],
    ["夜间分拣积压", "≤8,000件/日", "8,000~15,000件/日", ">15,000件/日", "23:00口径"],
    ["冷链温控达标率", "≥99.50%", "98.00%~99.50%", "<98.00%", "断链事件≥3次/日按红色"],
    ["逆向退货出库率", "≥85.00%", "75.00%~85.00%", "<75.00%", "当日签收次日出库口径"],
    ["整改完成判定", "增配资源到位+措施落地+试运行达标", "部分到位", "未到位", "逾期未验收暂停费用结算"],
    ["风险等级定义", "高=峰值保障关键环节断链/积压风险", "中=影响时效需关注", "低=常规保障", "承运商自评+计划组核定"],
]
write_table(ws2, 1, ["判定维度", "绿色", "黄色", "红色", "说明"], rg_rows,
            widths=[18, 34, 34, 20, 40],
            title=f"{ENTITY} · 附件05 红黄绿判定规范",
            notes=["口径：覆盖率=（合同日均运力+增配运力）÷（线路峰值件数×分担比例），保留6位小数；"
                   "恰=100%判绿，恰=90%判黄。"])
ws3 = wb.create_sheet("整改验收与考核")
acc_rows = [
    ["增配到位验收", "增配车辆/人手/分拨点按期到位并完成试运行", "2026-12-01前", "逾期1天黄牌，逾期2天红牌"],
    ["覆盖率达标验收", "绿档≥100%、黄档≥90%且日监控可控、红档须应急兜底至≥95%", "峰值日复测", "红档未兜底判整改失败"],
    ["措施落地验收", "截单/夜间分拣/冷链/逆向四类措施100%落地", "2026-11-30前", "缺项即未验收"],
    ["费用结算挂钩", "验收合格后按16天服务期结算增配费用", "大促复盘后", "未验收不结算"],
    ["大促复盘", "2026-12-16全量指标复盘，承运商考核输入下期合同", "2026-12-16", "必做"],
]
write_table(ws3, 1, ["验收项", "验收标准", "时间要求", "逾期处理"], acc_rows,
            widths=[18, 60, 14, 26],
            title=f"{ENTITY} · 附件05 整改验收与考核口径",
            notes=["口径：本规范为大促专项验收口径，与月度常规考核并行不悖。"])
wb.save(os.path.join(ATT, "附件05_大促日监控指标与红黄绿判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十四、交付物：双12大促承运商履约保障整改计划（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_ov = wb.active
ws_ov.title = "整改计划总览"
ws_pred = wb.create_sheet("峰值预测明细")
ws_cap = wb.create_sheet("运力缺口与覆盖测算")
ws_rt = wb.create_sheet("峰值单量测算")
ws_meas = wb.create_sheet("整改事项与资源增配")
ws_mon = wb.create_sheet("红黄绿状态与日监控指标")
ws_emg = wb.create_sheet("应急预案与升级机制")
ws_cls = wb.create_sheet("整改计划闭合校验")

PRED = "'峰值预测明细'"
CAP = "'运力缺口与覆盖测算'"
RTS = "'峰值单量测算'"
MEAS = "'整改事项与资源增配'"
MON = "'红黄绿状态与日监控指标'"
EMG = "'应急预案与升级机制'"
CLS = "'整改计划闭合校验'"
OV = "'整改计划总览'"

# ---- Sheet2 峰值预测明细（195 行公式源） ----
pred_head = ["日期", "线路编码", "线路名称", "始发仓", "目的大区", "品类编码", "品类名称",
             "预测单量", "件单比", "预测件数", "活动阶段"]
for ccol, h in enumerate(pred_head, 1):
    put(ws_pred, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pred.cell(row=1, column=1,
             value=f"{ENTITY} · 双12峰值订单预测明细（{N_FORECAST}行=5线×{ACT_DAYS}天×3品类）").font = TITLE_FONT
ws_pred.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pred_head))
P_FIRST, P_LAST = 4, 4 + N_FORECAST - 1          # 4..198
for i, f in enumerate(FORECAST, P_FIRST):
    vals = [f["date"], f["rt"], f["rt_name"], f["wh"], f["region"], f["prod"], f["prod_name"],
            f["orders"], f["ratio"], (f"=H{i}*I{i}", f["pieces"]), f["stage"]]
    fmts = {1: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pred, i, col, val, fmt=fmts.get(col))
autowidth(ws_pred, [12, 10, 24, 8, 8, 10, 20, 10, 8, 10, 12])
wrap_all(ws_pred)
print("pred sheet done")

# ---- Sheet4 峰值单量测算 ----
ws = ws_rt
ws.cell(row=1, column=1, value=f"{ENTITY} · 峰值单量测算（日粒度）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
# 锚点行
put(ws, 2, 1, "峰值日", bold=True)
put(ws, 2, 2, PEAK_DATE, fmt=DATE_FMT)
put(ws, 2, 4, "活动期", bold=True)
put(ws, 2, 5, "2026-12-01至2026-12-13", bold=True)
put(ws, 2, 6, "活动期天数", bold=True)
put(ws, 2, 7, (f"=DATE({ACT_END.year},{ACT_END.month},{ACT_END.day})"
               f"-DATE({ACT_START.year},{ACT_START.month},{ACT_START.day})+1", ACT_DAYS),
    fmt=INT_FMT)
# Block1 线路汇总
rt_head = ["线路编码", "线路名称", "发货仓", "目的大区", "重点线路", "峰值日单量", "峰值日件数",
           "活动期总单量", "活动期日均单量", "峰值倍数", "核定截单时间"]
for ccol, h in enumerate(rt_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[4].height = 30
# 线路→矩阵列 C..G
MAT_COLS = ["C", "D", "E", "F", "G"]
RT_ROW = {rt[0]: 5 + i for i, rt in enumerate(ROUTES)}     # sheet4 数据行 5..9
for i, rt in enumerate(ROUTES):
    ri = RT_ROW[rt[0]]
    mc = MAT_COLS[i]
    # 核定截单 = 承运商申报最早值（Python 计算）
    props = [a[9] for a in ASSIGNMENTS if a[1] == rt[0]]
    cut_rat = min(props)
    vals = [
        rt[0], rt[1], rt[2], rt[3], rt[4],
        (f"=MAX({mc}$13:${mc}$25)", RT_DAY[(rt[0], 11)]),
        (f"=SUMIFS({PRED}!$J$4:$J$198,{PRED}!$B$4:$B$198,$A{ri},{PRED}!$A$4:$A$198,$B$2)",
         RT_PEAK_PIECES[rt[0]]),
        (f"=SUM({mc}$13:${mc}$25)", RT_PERIOD_ORDERS[rt[0]]),
        (f"=ROUND(H{ri}/$G$2,1)", fnum(q1(D(RT_PERIOD_ORDERS[rt[0]]) / ACT_DAYS))),
        (f"=ROUND(F{ri}/I{ri},4)",
         fnum(q4(D(RT_DAY[(rt[0], 11)]) / q1(D(RT_PERIOD_ORDERS[rt[0]]) / ACT_DAYS)))),
        cut_rat,
    ]
    fmts = {6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: "0.0", 10: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# 合计行 10
put(ws, 10, 1, "合计", bold=True)
for col, f, cache, fmt in [
    (6, f"=SUM(F5:F9)", TOTAL_PEAK_ORDERS, INT_FMT),
    (7, f"=SUM(G5:G9)", TOTAL_PEAK_PIECES, INT_FMT),
    (8, f"=SUM(H5:H9)", TOTAL_PERIOD_ORDERS, INT_FMT),
    (9, f"=ROUND(H10/$G$2,1)", fnum(q1(D(TOTAL_PERIOD_ORDERS) / ACT_DAYS)), "0.0"),
    (10, f"=ROUND(F10/I10,4)",
     fnum(q4(D(TOTAL_PEAK_ORDERS) / q1(D(TOTAL_PERIOD_ORDERS) / ACT_DAYS))), RATIO6_FMT),
]:
    put(ws, 10, col, (f, cache), fmt=fmt, bold=True)
autowidth(ws, [10, 24, 8, 8, 9, 12, 12, 12, 12, 10, 11])
wrap_all(ws)
print("route summary done")

# Block2 日粒度矩阵（13 天 × 5 线路）
mat_head = ["日期", "活动阶段"] + [r[1] for r in ROUTES] + ["全网合计"]
for ccol, h in enumerate(mat_head, 1):
    put(ws, 12, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[12].height = 30
M_FIRST, M_LAST = 13, 25
for didx in range(ACT_DAYS):
    ri = M_FIRST + didx
    dt = ACT_START + timedelta(days=didx)
    put(ws, ri, 1, dt, fmt=DATE_FMT)
    put(ws, ri, 2, stage_of(didx))
    for i, rt in enumerate(ROUTES):
        col = 3 + i
        cl = get_column_letter(col)
        put(ws, ri, col,
            (f"=SUMIFS({PRED}!$H$4:$H$198,{PRED}!$A$4:$A$198,$A{ri},{PRED}!$B$4:$B$198,"
             f"\"{rt[0]}\")", RT_DAY[(rt[0], didx)]), fmt=INT_FMT)
    put(ws, ri, 8, (f"=SUM(C{ri}:G{ri})",
                    sum(RT_DAY[(rt[0], didx)] for rt in ROUTES)), fmt=INT_FMT, bold=True)
# 矩阵合计行 26
put(ws, 26, 1, "合计", bold=True)
for i in range(5):
    col = 3 + i
    cl = get_column_letter(col)
    put(ws, 26, col, (f"=SUM({cl}{M_FIRST}:{cl}{M_LAST})",
                      sum(RT_DAY[(rt[0], d)] for rt in ROUTES for d in range(ACT_DAYS))),
        fmt=INT_FMT, bold=True)
put(ws, 26, 8, (f"=SUM(H{M_FIRST}:H{M_LAST})", TOTAL_PERIOD_ORDERS), fmt=INT_FMT, bold=True)
wrap_all(ws)
print("daily matrix done")

# ---- Sheet3 运力缺口与覆盖测算 ----
cap_head = ["线路编码", "线路名称", "发货仓", "目的大区", "重点线路", "承运商编码", "承运商名称",
            "分担比例", "峰值日需求件数", "合同日均运力件数", "增配车辆数", "单车日产能件数",
            "增配运力件数", "增配分拣人手数", "临时分拨点数", "增配后运力件数",
            "覆盖率（增配前）", "覆盖率（增配后）", "运力差额件数", "红黄绿状态",
            "申报截单时间", "增配车辆费元", "增配人手费元", "临时分拨点费元", "整改投入小计元"]
for ccol, h in enumerate(cap_head, 1):
    put(ws_cap, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cap.cell(row=1, column=1,
            value=f"{ENTITY} · 运力缺口与覆盖测算（{N_ASSIGN}个承运商×线路单元）").font = TITLE_FONT
ws_cap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cap_head))
C_FIRST, C_LAST = 4, 4 + N_ASSIGN - 1                     # 4..11
for i, a in enumerate(ASSIGNMENTS, C_FIRST):
    aid, rt, car, share = a[0], a[1], a[2], a[3]
    c = ASSIGN_CALC[aid]
    rt_row = RT_ROW[rt]                                    # 峰值单量测算行 5..9
    vals = [
        rt, RT_BY_CODE[rt][1], RT_BY_CODE[rt][2], RT_BY_CODE[rt][3], RT_BY_CODE[rt][4],
        car, CAR_BY_CODE[car][1], share,
        (f"=ROUND({RTS}!$G${rt_row}*$H{i},0)", c["demand"]),
        c["contract"], a[5], a[6],
        (f"=K{i}*L{i}", c["add_cap"]),
        a[7], a[8],
        (f"=J{i}+M{i}", c["post_cap"]),
        (f"=IF(I{i}>0,ROUND(J{i}/I{i},6),0)", c["pre_cov"]),
        (f"=IF(I{i}>0,ROUND(P{i}/I{i},6),0)", c["post_cov"]),
        (f"=I{i}-P{i}", c["gap"]),
        (f"=IF(R{i}>={COVER_GREEN},\"绿\",IF(R{i}>={COVER_YELLOW},\"黄\",\"红\"))", c["status"]),
        a[9],
        (f"=K{i}*$B$15*$B$18", c["veh_fee"]),
        (f"=N{i}*$B$16*$B$18", c["lab_fee"]),
        (f"=O{i}*$B$17*$B$18", c["hub_fee"]),
        (f"=V{i}+W{i}+X{i}", c["total_fee"]),
    ]
    fmts = {8: PCT0_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: PCT6_FMT, 18: PCT6_FMT,
            19: INT_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cap, i, col, val, fmt=fmts.get(col))
# 合计行 12
put(ws_cap, 12, 1, "合计", bold=True)
tot_vals = [
    None, None, None, None, None, None, None,
    "—",
    (f"=SUM(I{C_FIRST}:I{C_LAST})", TOTAL_PEAK_PIECES),
    (f"=SUM(J{C_FIRST}:J{C_LAST})", TOTAL_CONTRACT),
    (f"=SUM(K{C_FIRST}:K{C_LAST})", TOTAL_VEH),
    "—",
    (f"=SUM(M{C_FIRST}:M{C_LAST})", TOTAL_ADD_CAP),
    (f"=SUM(N{C_FIRST}:N{C_LAST})", TOTAL_HEAD),
    (f"=SUM(O{C_FIRST}:O{C_LAST})", TOTAL_HUBS),
    (f"=SUM(P{C_FIRST}:P{C_LAST})", TOTAL_POST_CAP),
    (f"=IF(SUM(I{C_FIRST}:I{C_LAST})>0,ROUND(SUM(J{C_FIRST}:J{C_LAST})/SUM(I{C_FIRST}:I{C_LAST}),6),0)",
     pct6_ratio(TOTAL_CONTRACT, TOTAL_PEAK_PIECES)),
    (f"=IF(SUM(I{C_FIRST}:I{C_LAST})>0,ROUND(SUM(P{C_FIRST}:P{C_LAST})/SUM(I{C_FIRST}:I{C_LAST}),6),0)",
     OVERALL_COV),
    (f"=SUM(S{C_FIRST}:S{C_LAST})", TOTAL_PEAK_PIECES - TOTAL_POST_CAP),
    "—",
    "—",
    (f"=SUM(V{C_FIRST}:V{C_LAST})", TOTAL_VEH_FEE),
    (f"=SUM(W{C_FIRST}:W{C_LAST})", TOTAL_LAB_FEE),
    (f"=SUM(X{C_FIRST}:X{C_LAST})", TOTAL_HUB_FEE),
    (f"=SUM(Y{C_FIRST}:Y{C_LAST})", TOTAL_FEE),
]
tot_fmts = {8: PCT0_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: PCT6_FMT, 18: PCT6_FMT,
            19: INT_FMT, 22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT}
for col, val in enumerate(tot_vals, 1):
    if col == 1:
        continue                                    # 保留第12行A列“合计”标签
    if val is None:
        put(ws_cap, 12, col, "", bold=True)
    elif isinstance(val, tuple):
        put(ws_cap, 12, col, val, fmt=tot_fmts.get(col), bold=True)
    else:
        put(ws_cap, 12, col, val, bold=True)
# 计费参数块
ws_cap.cell(row=14, column=1,
            value="整改投入计费参数（单价与天数，来源附件03）").font = Font(bold=True, size=11, color="1F4E78")
for rr, (label, val, unit) in enumerate([
        ("增配车辆单价", VEH_RATE, "元/车·天"),
        ("增配分拣人手单价", LABOR_RATE, "元/人·天"),
        ("临时分拨点单价", HUB_RATE, "元/点·天"),
        ("增配计费天数", SVC_DAYS, "天（2026-11-28至2026-12-13）")], 15):
    put(ws_cap, rr, 1, label)
    put(ws_cap, rr, 2, val, fmt=INT_FMT, bold=True)
    put(ws_cap, rr, 3, unit)
autowidth(ws_cap, [10, 22, 8, 8, 9, 11, 16, 9, 13, 14, 10, 12, 12, 12, 11, 13,
                   11, 11, 12, 10, 11, 13, 13, 14, 14])
wrap_all(ws_cap)
print("cap sheet done")

# ---- Sheet5 整改事项与资源增配 ----
meas_head = ["编号", "整改类别", "关联线路", "关联承运商", "整改内容", "责任方",
             "目标值", "完成期限", "验证方式", "计划状态"]
for ccol, h in enumerate(meas_head, 1):
    put(ws_meas, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_meas.cell(row=1, column=1,
             value=f"{ENTITY} · 双12大促承运商整改事项与资源增配（{N_MEASURES}项）").font = TITLE_FONT
ws_meas.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(meas_head))
M_FIRST_M, M_LAST_M = 4, 4 + N_MEASURES - 1                 # 4..37
for i, m in enumerate(MEASURES, M_FIRST_M):
    for col, val in enumerate(m, 1):
        put(ws_meas, i, col, val)
autowidth(ws_meas, [7, 13, 30, 18, 80, 26, 40, 20, 34, 9])
wrap_all(ws_meas)
print("measures sheet done")

# ---- Sheet6 红黄绿状态与日监控指标 ----
mon_head = ["线路编码", "承运商编码", "峰值日需求件数", "增配后运力件数", "增配后覆盖率",
            "红黄绿状态", "夜间分拣风险", "冷链温控风险", "逆向退货风险", "主要关注与升级措施"]
for ccol, h in enumerate(mon_head, 1):
    put(ws_mon, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mon.cell(row=1, column=1,
            value=f"{ENTITY} · 红黄绿状态判定（{N_ASSIGN}个承运单元）").font = TITLE_FONT
ws_mon.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mon_head))
MON_FIRST, MON_LAST = 4, 4 + N_ASSIGN - 1                   # 4..11
ATTN_TXT = {
    "红": "缺口未闭合：启动应急预案E1，备用运力承接溢出，日监控加密至每4小时一报",
    "黄": "紧平衡：日监控常态跟踪，触发黄线即启动二级预案",
    "绿": "保障充分：常规日监控，指标异常即上报",
}
for i, a in enumerate(ASSIGNMENTS, MON_FIRST):
    aid, rt, car = a[0], a[1], a[2]
    c = ASSIGN_CALC[aid]
    st = c["status"]
    attn = ATTN_TXT[st]
    if a[10] == "高" and "夜间" not in attn:
        attn += "；夜间分拣高风险已配夜间保障措施"
    vals = [
        rt, car,
        (f"={CAP}!I{i}", c["demand"]),
        (f"={CAP}!P{i}", c["post_cap"]),
        (f"={CAP}!R{i}", c["post_cov"]),
        (f"={CAP}!T{i}", st),
        a[10], a[11], a[12], attn,
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_mon, i, col, val, fmt=fmts.get(col))
# 日监控指标块
put(ws_mon, 13, 1, "日监控指标（2026-12-01至12-13共13天，阈值见附件05）", bold=True)
mon2_head = ["监控指标", "监控口径", "数据源", "监控频次", "黄色阈值", "红色阈值", "责任岗位"]
for ccol, h in enumerate(mon2_head, 1):
    put(ws_mon, 14, ccol, h, bold=True, fill=HDR_FILL)
for i, m in enumerate(MONITOR_METRICS, 15):
    for col, val in enumerate(m, 1):
        put(ws_mon, i, col, val)
# 监控日历块
put(ws_mon, 24, 1, "大促监控日历（日粒度跟踪）", bold=True)
cal_head = ["日期", "活动阶段", "全网预测单量", "监控级别", "值班与关注"]
for ccol, h in enumerate(cal_head, 1):
    put(ws_mon, 25, ccol, h, bold=True, fill=HDR_FILL)
LVL = {"预热爬坡期": "三级响应·常规监控", "爆发冲刺期": "二级响应·重点盯防",
       "峰值日": "一级响应·全员值守", "返场回落期": "三级响应·常规监控"}
FOCUS = {"预热爬坡期": "增配资源到位核验+截单配置确认",
         "爆发冲刺期": "运力覆盖率+夜间积压+冷链温控三线盯防",
         "峰值日": "全指标每4小时一报，红黄绿状态实时刷新",
         "返场回落期": "逆向退货积压+售后异常件专项"}
for didx in range(ACT_DAYS):
    ri = 26 + didx
    dt = ACT_START + timedelta(days=didx)
    stg = stage_of(didx)
    put(ws_mon, ri, 1, dt, fmt=DATE_FMT)
    put(ws_mon, ri, 2, stg)
    put(ws_mon, ri, 3, (f"={RTS}!H{M_FIRST + didx}",
                        sum(RT_DAY[(rt[0], didx)] for rt in ROUTES)), fmt=INT_FMT)
    put(ws_mon, ri, 4, LVL[stg])
    put(ws_mon, ri, 5, FOCUS[stg])
autowidth(ws_mon, [10, 11, 13, 13, 11, 10, 12, 12, 12, 60])
wrap_all(ws_mon)
print("monitor sheet done")

# ---- Sheet7 应急预案与升级机制 ----
emg_head = ["编号", "预案名称", "触发条件", "立即措施", "责任人", "启动时限", "备用资源"]
for ccol, h in enumerate(emg_head, 1):
    put(ws_emg, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_emg.cell(row=1, column=1,
            value=f"{ENTITY} · 双12大促应急预案与升级机制（{N_PLANS}项预案）").font = TITLE_FONT
ws_emg.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(emg_head))
for i, p in enumerate(EMERGENCY_PLANS, 4):
    for col, val in enumerate(p, 1):
        put(ws_emg, i, col, val)
put(ws_emg, 12, 1, "升级机制", bold=True)
for i, line in enumerate(ESCALATION_LINES, 13):
    c = ws_emg.cell(row=i, column=1, value=line)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws_emg.merge_cells(start_row=i, start_column=1, end_row=i, end_column=7)
    ws_emg.row_dimensions[i].height = 30
autowidth(ws_emg, [7, 20, 44, 60, 18, 12, 30])
wrap_all(ws_emg)
print("emergency sheet done")

# ---- Sheet8 整改计划闭合校验 ----
cls_head = ["校验项目", "校验口径", "校验值A", "校验值B", "绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 双12大促整改计划闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
CLS_LAST_M = 4 + N_MEASURES - 1                        # 37
CLS_LAST_E = 3 + N_PLANS                               # 10
# (项目, 校验口径, 值A公式, 值A缓存, 值B公式或None, 值B静态值)
CLS_CHECKS = [
    ("活动期总单量（单）", "预测明细合计=日粒度矩阵合计",
     f"=SUM({PRED}!$H$4:$H$198)", TOTAL_PERIOD_ORDERS,
     f"=SUM({RTS}!$H$13:$H$25)", TOTAL_PERIOD_ORDERS),
    ("峰值日总单量（单）", "2026-12-12预测合计=矩阵峰值行合计",
     f"=SUMIFS({PRED}!$H$4:$H$198,{PRED}!$A$4:$A$198,{RTS}!$B$2)", TOTAL_PEAK_ORDERS,
     f"={RTS}!$H$24", TOTAL_PEAK_ORDERS),
    ("峰值日总件数（件）", "峰值日预测件数合计=线路峰值件数合计",
     f"=SUMIFS({PRED}!$J$4:$J$198,{PRED}!$A$4:$A$198,{RTS}!$B$2)", TOTAL_PEAK_PIECES,
     f"=SUM({RTS}!$G$5:$G$9)", TOTAL_PEAK_PIECES),
    ("线路峰值件数合计=运力测算需求合计", "分线路峰值件数=承运单元需求加总",
     f"=SUM({RTS}!$G$5:$G$9)", TOTAL_PEAK_PIECES,
     f"=SUM({CAP}!$I$4:$I$11)", TOTAL_PEAK_PIECES),
    ("分担比例合计=线路数", "各承运单元分担比例加总=5（每线合计100%）",
     f"=SUM({CAP}!$H$4:$H$11)", 5.0, None, 5),
    ("增配运力勾稽", "Σ(车辆×单车产能)=Σ增配运力",
     f"=SUMPRODUCT({CAP}!$K$4:$K$11,{CAP}!$L$4:$L$11)", TOTAL_ADD_CAP,
     f"=SUM({CAP}!$M$4:$M$11)", TOTAL_ADD_CAP),
    ("增配后运力=合同+增配", "Σ合同运力+Σ增配运力=Σ增配后运力",
     f"=SUM({CAP}!$J$4:$J$11)+SUM({CAP}!$M$4:$M$11)", TOTAL_CONTRACT + TOTAL_ADD_CAP,
     f"=SUM({CAP}!$P$4:$P$11)", TOTAL_POST_CAP),
    ("红黄绿状态计数合计=测算单元数", "绿+黄+红=8",
     f"=COUNTIF({CAP}!$T$4:$T$11,\"绿\")+COUNTIF({CAP}!$T$4:$T$11,\"黄\")"
     f"+COUNTIF({CAP}!$T$4:$T$11,\"红\")", N_ASSIGN, None, N_ASSIGN),
    ("整改投入=三项费用分项合计", "Σ车辆费+Σ人手费+Σ分拨点费=Σ小计",
     f"=SUM({CAP}!$V$4:$V$11)+SUM({CAP}!$W$4:$W$11)+SUM({CAP}!$X$4:$X$11)",
     TOTAL_VEH_FEE + TOTAL_LAB_FEE + TOTAL_HUB_FEE,
     f"=SUM({CAP}!$Y$4:$Y$11)", TOTAL_FEE),
    ("整改事项数", "措施台账行数",
     f"=COUNTA({MEAS}!$A$4:$A${CLS_LAST_M})", N_MEASURES, None, N_MEASURES),
    ("应急预案数", "预案清单行数",
     f"=COUNTA({EMG}!$A$4:$A${CLS_LAST_E})", N_PLANS, None, N_PLANS),
]
for i, (name, rule, fa, ca, fb, cb) in enumerate(CLS_CHECKS, 4):
    put(ws_cls, i, 1, name)
    put(ws_cls, i, 2, rule)
    put(ws_cls, i, 3, (fa, ca), fmt=INT_FMT)
    if fb is None:
        put(ws_cls, i, 4, cb, fmt=INT_FMT)
    else:
        put(ws_cls, i, 4, (fb, cb), fmt=INT_FMT)
    put(ws_cls, i, 5, (f"=ROUND(ABS(C{i}-D{i}),2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws_cls, i, 6, (f'=IF(E{i}=0,"闭合","不闭合")', "闭合"))
CLS_B2_HEAD = 16
put(ws_cls, CLS_B2_HEAD, 1, "分线路需求闭合（运力测算需求合计=线路峰值件数）", bold=True)
rt2_head = ["线路编码", "校验口径", "值A", "值B", "绝对差", "判定"]
for ccol, h in enumerate(rt2_head, 1):
    put(ws_cls, CLS_B2_HEAD + 1, ccol, h, bold=True, fill=HDR_FILL)
for i, rt in enumerate(ROUTES):
    ri = CLS_B2_HEAD + 2 + i                     # 18..22
    rout_row = RT_ROW[rt[0]]
    put(ws_cls, ri, 1, rt[0])
    put(ws_cls, ri, 2, "运力测算需求合计=线路峰值件数")
    put(ws_cls, ri, 3, (f"={RTS}!$G${rout_row}", RT_PEAK_PIECES[rt[0]]), fmt=INT_FMT)
    put(ws_cls, ri, 4, (f"=SUMIFS({CAP}!$I$4:$I$11,{CAP}!$A$4:$A$11,$A{ri})",
                        ASSIGN_DEMAND_SUM[rt[0]]), fmt=INT_FMT)
    put(ws_cls, ri, 5, (f"=ROUND(ABS(C{ri}-D{ri}),2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws_cls, ri, 6, (f'=IF(E{ri}=0,"闭合","不闭合")', "闭合"))
CLS_B2_LAST = CLS_B2_HEAD + 1 + len(ROUTES)     # 22
CLS_B3_HEAD = CLS_B2_LAST + 2                   # 24
put(ws_cls, CLS_B3_HEAD, 1, "峰值日一致性（各线路活动期峰值日=2026-12-12）", bold=True)
rt3_head = ["线路编码", "校验口径", "值A", "值B", "绝对差", "判定"]
for ccol, h in enumerate(rt3_head, 1):
    put(ws_cls, CLS_B3_HEAD + 1, ccol, h, bold=True, fill=HDR_FILL)
for i, rt in enumerate(ROUTES):
    ri = CLS_B3_HEAD + 2 + i                     # 26..30
    mc = MAT_COLS[i]
    put(ws_cls, ri, 1, rt[0])
    put(ws_cls, ri, 2, "活动期峰值日单量=2026-12-12单量")
    put(ws_cls, ri, 3, (f"={RTS}!$F${RT_ROW[rt[0]]}", RT_DAY[(rt[0], 11)]), fmt=INT_FMT)
    put(ws_cls, ri, 4, (f"={RTS}!{mc}$24", RT_DAY[(rt[0], 11)]), fmt=INT_FMT)
    put(ws_cls, ri, 5, (f"=ROUND(ABS(C{ri}-D{ri}),2)", Decimal("0")), fmt=NUM2_FMT)
    put(ws_cls, ri, 6, (f'=IF(E{ri}=0,"一致","不一致")', "一致"))
CLS_LAST = CLS_B3_HEAD + 1 + len(ROUTES)        # 30
autowidth(ws_cls, [34, 52, 16, 16, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 整改计划总览 ----
ws = ws_ov
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 双12大促承运商履约保障整改计划·结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("计划基准日", "2026-11-24", "日期", "节前编制，整改窗口2026-11-25~11-30"),
    ("大促活动期", "2026-12-01至2026-12-13", "日期", "共13天，峰值日2026-12-12"),
    ("活动期天数", (f"={RTS}!$G$2", ACT_DAYS), "天", "峰值预测覆盖区间"),
    ("峰值日", (f"={RTS}!$B$2", excel_serial(PEAK_DATE)), "日期", "各线路峰值日均为当日"),
    ("覆盖线路数", (f"=COUNTA({RTS}!$A$5:$A$9)", len(ROUTES)), "条", "5条核心干线"),
    ("承运商数", (f"=SUMPRODUCT(({CAP}!$F$4:$F$11<>\"\")/COUNTIF({CAP}!$F$4:$F$11,{CAP}!$F$4:$F$11&\"\"))",
                 len(CARRIERS)), "家", "承运商×线路去重计数"),
    ("预测明细单元数", (f"=COUNTA({PRED}!$A$4:$A$198)", N_FORECAST), "个", "线路×日期×品类"),
    ("运力测算单元数", (f"=COUNTA({CAP}!$A$4:$A$11)", N_ASSIGN), "个", "承运商×线路"),
    ("整改事项数", (f"=COUNTA({MEAS}!$A$4:$A${CLS_LAST_M})", N_MEASURES), "项", "7类措施合计"),
    ("应急预案数", (f"=COUNTA({EMG}!$A$4:$A${CLS_LAST_E})", N_PLANS), "项", "触发式启用"),
    ("峰值日全网预测单量", (f"={RTS}!$H$24", TOTAL_PEAK_ORDERS), "单", "2026-12-12"),
    ("峰值日全网预测件数", (f"={RTS}!$G$10", TOTAL_PEAK_PIECES), "件", "峰值日合计"),
    ("活动期总单量", (f"={RTS}!$H$26", TOTAL_PERIOD_ORDERS), "单", "13天合计"),
    ("活动期总件数", (f"=SUM({PRED}!$J$4:$J$198)", TOTAL_PERIOD_PIECES), "件", "13天合计"),
    ("峰值日运力需求件数", (f"=SUM({CAP}!$I$4:$I$11)", TOTAL_PEAK_PIECES), "件/日", "线路峰值件数×分担比例"),
    ("合同运力合计", (f"=SUM({CAP}!$J$4:$J$11)", TOTAL_CONTRACT), "件/日", "平日均值口径"),
    ("增配运力合计", (f"=SUM({CAP}!$M$4:$M$11)", TOTAL_ADD_CAP), "件/日", "车辆×单车产能"),
    ("增配后运力合计", (f"=SUM({CAP}!$P$4:$P$11)", TOTAL_POST_CAP), "件/日", "合同+增配"),
    ("总体覆盖率（增配后）", ("=IF(B18>0,ROUND(B21/B18,6),0)", OVERALL_COV), "比例", "增配后运力÷需求，6位小数"),
    ("绿色单元数", (f"=COUNTIF({CAP}!$T$4:$T$11,\"绿\")", STATUS_COUNT["绿"]), "个", "覆盖率≥100%"),
    ("黄色单元数", (f"=COUNTIF({CAP}!$T$4:$T$11,\"黄\")", STATUS_COUNT["黄"]), "个", "覆盖率90%~100%"),
    ("红色单元数", (f"=COUNTIF({CAP}!$T$4:$T$11,\"红\")", STATUS_COUNT["红"]), "个", "覆盖率<90%须应急"),
    ("增配车辆合计", (f"=SUM({CAP}!$K$4:$K$11)", TOTAL_VEH), "台", "16天服务期"),
    ("增配分拣人手合计", (f"=SUM({CAP}!$N$4:$N$11)", TOTAL_HEAD), "人", "16天服务期"),
    ("临时分拨点合计", (f"=SUM({CAP}!$O$4:$O$11)", TOTAL_HUBS), "个", "单点能力12,000件/日"),
    ("整改投入合计", (f"=SUM({CAP}!$Y$4:$Y$11)", TOTAL_FEE), "元", "车辆+人手+分拨点，16天"),
    ("其中车辆费", (f"=SUM({CAP}!$V$4:$V$11)", TOTAL_VEH_FEE), "元", "3,800元/车·天×16天"),
    ("其中人手费", (f"=SUM({CAP}!$W$4:$W$11)", TOTAL_LAB_FEE), "元", "280元/人·天×16天"),
    ("其中分拨点费", (f"=SUM({CAP}!$X$4:$X$11)", TOTAL_HUB_FEE), "元", "9,600元/点·天×16天"),
    ("最大闭合差", (f"=MAX({CLS}!$E$4:$E${CLS_LAST})", Decimal("0")), "元", "全部校验项绝对差最大值"),
    ("闭合校验通过数", (f"=COUNTIF({CLS}!$F$4:$F${CLS_LAST},\"闭合\")+COUNTIF({CLS}!$F$4:$F${CLS_LAST},\"一致\")",
                   len(CLS_CHECKS) + 2 * len(ROUTES)), "项", "闭合+一致判定计数"),
    ("全部闭合", (f"=IF(B33=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri == 22:
                fmt = PCT6_FMT
            elif ri == 7:
                fmt = DATE_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000000:
                    fmt = NUM2_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 22, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 十五、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_双12大促承运商履约保障整改计划.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键汇总做 Python 复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_p2 = wbv["峰值预测明细"]
ws_r2 = wbv["峰值单量测算"]
ws_c2 = wbv["运力缺口与覆盖测算"]
ws_o2 = wbv["整改计划总览"]
ws_k2 = wbv["整改计划闭合校验"]

errors = []
# 1) 预测明细行数与合计
n_rows = sum(1 for i in range(P_FIRST, P_LAST + 1) if ws_p2.cell(row=i, column=1).value)
if n_rows != N_FORECAST:
    errors.append(f"预测明细行数 {n_rows} != {N_FORECAST}")
sum_h = sum(D(ws_p2.cell(row=i, column=8).value or 0) for i in range(P_FIRST, P_LAST + 1))
sum_j = sum(D(ws_p2.cell(row=i, column=10).value or 0) for i in range(P_FIRST, P_LAST + 1))
if abs(sum_h - TOTAL_PERIOD_ORDERS) > Decimal("0.005"):
    errors.append(f"明细单量合计 {sum_h} != {TOTAL_PERIOD_ORDERS}")
if abs(sum_j - TOTAL_PERIOD_PIECES) > Decimal("0.005"):
    errors.append(f"明细件数合计 {sum_j} != {TOTAL_PERIOD_PIECES}")
# 2) 路线层合计=明细合计
if abs(D(ws_r2.cell(row=26, column=8).value) - TOTAL_PERIOD_ORDERS) > Decimal("0.005"):
    errors.append("矩阵合计行与明细不符")
# 3) 运力测算需求合计=线路峰值件数合计
if abs(D(ws_c2.cell(row=12, column=9).value) - TOTAL_PEAK_PIECES) > Decimal("0.005"):
    errors.append("运力测算需求合计与线路峰值件数不符")
# 4) 覆盖率与状态抽查
for i, a in enumerate(ASSIGNMENTS, C_FIRST):
    c = ASSIGN_CALC[a[0]]
    if abs(D(ws_c2.cell(row=i, column=18).value) - D(str(c["post_cov"]))) > Decimal("0.000002"):
        errors.append(f"{a[0]} 覆盖率缓存不符: {ws_c2.cell(row=i, column=18).value}")
    if ws_c2.cell(row=i, column=20).value != c["status"]:
        errors.append(f"{a[0]} 状态缓存不符: {ws_c2.cell(row=i, column=20).value}")
# 5) 闭合校验全 0/判定一致（统一六列版式：E=绝对差，F=判定）
cls_rows = (list(range(4, 4 + len(CLS_CHECKS)))
            + list(range(CLS_B2_HEAD + 2, CLS_B2_HEAD + 2 + len(ROUTES)))
            + list(range(CLS_B3_HEAD + 2, CLS_B3_HEAD + 2 + len(ROUTES))))
for i in cls_rows:
    v = ws_k2.cell(row=i, column=5).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
    verdict = ws_k2.cell(row=i, column=6).value
    if verdict not in ("闭合", "一致"):
        errors.append(f"闭合校验行{i}判定异常: {verdict}")
        break
# 6) 总览关键值
ov_checks = [
    (14, 2, TOTAL_PEAK_ORDERS), (15, 2, TOTAL_PEAK_PIECES),
    (16, 2, TOTAL_PERIOD_ORDERS), (18, 2, TOTAL_PEAK_PIECES),
    (29, 2, TOTAL_FEE),
]
for rr, cc, exp in ov_checks:
    v = ws_o2.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十六、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "scenario": "双12大促履约保障整改专项（事件驱动·峰值保障·日粒度跟踪）",
    "wave": "wave_84",
    "priority": "P2",
    "as_of": AS_OF.isoformat(),
    "rect_window": f"{RECT_START.isoformat()}~{RECT_END.isoformat()}",
    "svc_window": f"{SVC_START.isoformat()}~{ACT_END.isoformat()}({SVC_DAYS}天)",
    "act_window": f"{ACT_START.isoformat()}~{ACT_END.isoformat()}({ACT_DAYS}天)",
    "peak_date": PEAK_DATE.isoformat(),
    "retro_date": RETRO_DATE.isoformat(),
    "counts": {
        "warehouses": len(WAREHOUSES),
        "carriers": len(CARRIERS),
        "products": len(PRODUCTS),
        "routes": len(ROUTES),
        "forecast_rows": N_FORECAST,
        "assignments": N_ASSIGN,
        "measures": N_MEASURES,
        "emergency_plans": N_PLANS,
        "monitor_metrics": len(MONITOR_METRICS),
    },
    "peak": {
        "peak_day_orders": TOTAL_PEAK_ORDERS,
        "peak_day_pieces": TOTAL_PEAK_PIECES,
        "period_orders": TOTAL_PERIOD_ORDERS,
        "period_pieces": TOTAL_PERIOD_PIECES,
        "route_peak_pieces": RT_PEAK_PIECES,
        "route_peak_orders": RT_PEAK_ORDERS,
    },
    "capacity": {
        "contract_total": TOTAL_CONTRACT,
        "added_total": TOTAL_ADD_CAP,
        "post_total": TOTAL_POST_CAP,
        "overall_coverage": OVERALL_COV,
        "pre_coverage_overall": pct6_ratio(TOTAL_CONTRACT, TOTAL_PEAK_PIECES),
        "vehicles_added": TOTAL_VEH,
        "headcount_added": TOTAL_HEAD,
        "temp_hubs": TOTAL_HUBS,
        "demand_total": TOTAL_PEAK_PIECES,
        "gap_total": TOTAL_PEAK_PIECES - TOTAL_POST_CAP,
    },
    "status": {
        "counts": STATUS_COUNT,
        "per_assignment": {a[0]: ASSIGN_CALC[a[0]]["status"] for a in ASSIGNMENTS},
        "coverage": {a[0]: ASSIGN_CALC[a[0]]["post_cov"] for a in ASSIGNMENTS},
        "pre_coverage": {a[0]: ASSIGN_CALC[a[0]]["pre_cov"] for a in ASSIGNMENTS},
    },
    "budget": {
        "vehicle_fee": TOTAL_VEH_FEE,
        "labor_fee": TOTAL_LAB_FEE,
        "hub_fee": TOTAL_HUB_FEE,
        "total_fee": TOTAL_FEE,
        "svc_days": SVC_DAYS,
        "rates": {"vehicle": VEH_RATE, "labor": LABOR_RATE, "hub": HUB_RATE},
    },
    "attachments": [
        "附件01_双12履约保障任务总账.xlsx",
        "附件02_峰值订单预测台账.xlsx",
        "附件03_承运商运力与增配申报底表.xlsx",
        "附件04_冷链辅食温控与逆向退货保障规范.xlsx",
        "附件05_大促日监控指标与红黄绿判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_双12大促承运商履约保障整改计划.xlsx",
    "assertions": {
        "forecast_rows_eq_195": N_FORECAST == 195,
        "routes_eq_5": len(ROUTES) == 5,
        "carriers_eq_6": len(CARRIERS) == 6,
        "products_eq_3": len(PRODUCTS) == 3,
        "assignments_eq_8": N_ASSIGN == 8,
        "measures_eq_34": N_MEASURES == 34,
        "plans_eq_7": N_PLANS == 7,
        "act_days_eq_13": ACT_DAYS == 13,
        "svc_days_eq_16": SVC_DAYS == 16,
        "peak_date_is_1212": PEAK_DATE == date(2026, 12, 12),
        "demand_sum_eq_peak_pieces": sum(ASSIGN_DEMAND.values()) == TOTAL_PEAK_PIECES,
        "share_closure_per_route": all(
            abs(sum(D(str(a[3])) for a in ASSIGNMENTS if a[1] == rt) - Decimal("1")) < Decimal("0.000001")
            for rt in RT_CODES),
        "status_distribution": STATUS_COUNT == {"绿": 4, "黄": 3, "红": 1},
        "all_pre_coverage_below_1": all(D(ASSIGN_CALC[a[0]]["pre_cov"]) < Decimal("1") for a in ASSIGNMENTS),
        "red_assignment_exists": any(c["status"] == "红" for c in ASSIGN_CALC.values()),
        "green_exists": any(c["status"] == "绿" for c in ASSIGN_CALC.values()),
        "overall_cov_above_1": D(OVERALL_COV) >= Decimal("1"),
        "budget_reconcile_zero": (TOTAL_VEH_FEE + TOTAL_LAB_FEE + TOTAL_HUB_FEE) == TOTAL_FEE,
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
BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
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
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")

