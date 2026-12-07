#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037508731195177 订单履约监控工作流 > 跟踪订单最终交付（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消 8 个末端派送网点 2026-01-01~2026-03-31 共 90 天
      末端派送异常件台账（首次派送失败件），覆盖改派/二次派送/退回仓三路流转追踪、
      二次派送时效损耗核算（超期天数×货值×日费率）、改派原因归因、
      终局状态闭合校验（3 件未闭合判例）与结构化追踪底稿输出。
      与同波签收妥投追踪题区隔：本题只跟踪首次派送失败后的异常件流转与终局闭合，
      不做全量订单妥投率统计。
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

TID = "7709037508731195177"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 1, 1)
PERIOD_END = date(2026, 3, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 90
REPORT_DATE = date(2026, 4, 8)
REVIEW_DATE = date(2026, 4, 20)

RATE_DAY = Decimal("0.005")        # 时效损耗核算日费率：货值×超期天数×0.5%/天
AVG_DAY_HIGH = Decimal("4")        # 平均时效损耗天数>4.0 判偏高/敏感（恰=4.0 判正常）
CELL_DAY_HIGH = Decimal("5")       # 网点×品类格平均损耗天数>5.0 判突出格
SHARE_MAIN = Decimal("0.30")       # 件数占比>=30% 判主要异常来源/主要改派原因
OPEN_COUNT = 3                     # 未闭合（处理中）判例件数
RECORDS_PER_STATION = 14

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有 P2 包同构）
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
NUM6_FMT = "0.000000"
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
# 二、末端派送网点、商品品类、异常分类与流转定义
# ============================================================
# 网点：code, 名称, 城市, 片区, 网点类型
STATIONS = [
    ("DF-SH01", "棉朵BloomBaby上海浦东网点", "上海", "浦东新区", "核心商圈网点"),
    ("DF-SH02", "棉朵BloomBaby上海徐汇网点", "上海", "徐汇区", "社区网点"),
    ("DF-HZ01", "棉朵BloomBaby杭州西湖网点", "杭州", "西湖区", "社区网点"),
    ("DF-SH03", "棉朵BloomBaby上海普陀网点", "上海", "普陀区", "社区网点"),
    ("DF-HZ02", "棉朵BloomBaby杭州滨江网点", "杭州", "滨江区", "社区网点"),
    ("DF-SZ01", "棉朵BloomBaby苏州工业园网点", "苏州", "工业园区", "社区网点"),
    ("DF-NJ01", "棉朵BloomBaby南京鼓楼网点", "南京", "鼓楼区", "社区网点"),
    ("DF-WX01", "棉朵BloomBaby无锡滨湖网点", "无锡", "滨湖区", "社区网点"),
]
STATION_BY_CODE = {s[0]: s for s in STATIONS}
STATION_CODES = [s[0] for s in STATIONS]
N_STATIONS = len(STATIONS)

# 品类：code, 名称, 货值区间(元/件), 单件均价(附件04用), 时效敏感倾向
CATS = [
    ("DIAPER", "纸尿裤与湿巾", (Decimal("180"), Decimal("520")), Decimal("42"), Decimal("0.20")),
    ("CARE", "婴童洗护", (Decimal("120"), Decimal("380")), Decimal("36"), Decimal("0.15")),
    ("FEED", "喂养用品", (Decimal("150"), Decimal("480")), Decimal("48"), Decimal("0.14")),
    ("SLEEP", "寝居用品", (Decimal("260"), Decimal("780")), Decimal("115"), Decimal("0.12")),
    ("APPAREL", "棉品服饰", (Decimal("90"), Decimal("320")), Decimal("62"), Decimal("0.13")),
    ("TOY", "益智玩具", (Decimal("80"), Decimal("300")), Decimal("52"), Decimal("0.11")),
    ("MATER", "孕产用品", (Decimal("140"), Decimal("460")), Decimal("78"), Decimal("0.15")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
N_CATS = len(CATS)
assert abs(sum(c[4] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 首次派送失败类型：code, 名称, 权重
FAIL_TYPES = [
    ("NOSIGN", "无人签收/联系不上", Decimal("0.36")),
    ("ADDR", "地址不详或错误", Decimal("0.24")),
    ("REFUSE", "收件人拒收", Decimal("0.18")),
    ("OVERZONE", "超区/派送盲区", Decimal("0.12")),
    ("OTHER", "其他（含恶劣天气/客户取消）", Decimal("0.10")),
]
FAIL_BY_CODE = {t[0]: t for t in FAIL_TYPES}
FAIL_CODES = [t[0] for t in FAIL_TYPES]
assert abs(sum(t[2] for t in FAIL_TYPES) - Decimal("1")) < Decimal("0.000001")

# 处置路径：code, 名称, 权重, 允许终局状态集合
PATHS = [
    ("REDELIVER", "二次派送", Decimal("0.46"), {"DLV", "WHS", "CXL"}),
    ("REASSIGN", "改派", Decimal("0.34"), {"DLV", "WHS", "CXL"}),
    ("RETURN_WHS", "退回仓", Decimal("0.20"), {"WHS", "CXL"}),
]
PATH_BY_CODE = {p[0]: p for p in PATHS}
PATH_CODES = [p[0] for p in PATHS]
assert abs(sum(p[2] for p in PATHS) - Decimal("1")) < Decimal("0.000001")

# 改派原因（仅改派路径）：code, 名称, 权重
REASONS = [
    ("LOAD", "原网点派送量超负荷", Decimal("0.38")),
    ("COURIER", "原快递员拒派/服务差", Decimal("0.20")),
    ("VERIFY", "地址需二次核实", Decimal("0.16")),
    ("TIER", "时效等级升级改派", Decimal("0.14")),
    ("OTHER", "其他改派原因", Decimal("0.12")),
]
REASON_BY_CODE = {r[0]: r for r in REASONS}
REASON_CODES = [r[0] for r in REASONS]
assert abs(sum(r[2] for r in REASONS) - Decimal("1")) < Decimal("0.000001")

# 终局状态：code, 名称
STATUSES = [
    ("DLV", "妥投签收"),
    ("WHS", "退回仓入库"),
    ("CXL", "取消关闭"),
    ("OPEN", "处理中"),
]
STATUS_BY_CODE = {s[0]: s for s in STATUSES}
STATUS_CODES = [s[0] for s in STATUSES]
CLOSED_STATUSES = {"DLV", "WHS", "CXL"}

# 各路径终局状态分布（闭合件内归一；OPEN 由 OPEN_COUNT 全局指定，不走此分布）
PATH_STATUS_W = {
    "REDELIVER": {"DLV": Decimal("0.80"), "WHS": Decimal("0.12"), "CXL": Decimal("0.08")},
    "REASSIGN": {"DLV": Decimal("0.84"), "WHS": Decimal("0.10"), "CXL": Decimal("0.06")},
    "RETURN_WHS": {"WHS": Decimal("0.82"), "CXL": Decimal("0.18")},
}
for _p, _w in PATH_STATUS_W.items():
    assert abs(sum(_w.values()) - Decimal("1")) < Decimal("0.000001"), _p
    assert set(_w) <= PATH_BY_CODE[_p][3]

# 网点平均时效损耗天数目标带（闭合件口径）；DF-NJ01 为恰压线判例
STATION_DAY_BAND = {
    "DF-SH01": (Decimal("2.6"), Decimal("3.8")),
    "DF-SH02": (Decimal("2.6"), Decimal("3.8")),
    "DF-HZ01": (Decimal("2.6"), Decimal("3.8")),
    "DF-SH03": (Decimal("4.6"), Decimal("5.4")),
    "DF-HZ02": (Decimal("5.2"), Decimal("6.6")),
    "DF-SZ01": (Decimal("2.6"), Decimal("3.8")),
    "DF-NJ01": None,                      # 恰=4.000000 压线判例
    "DF-WX01": (Decimal("2.6"), Decimal("3.8")),
}
BOUNDARY_STATION = "DF-NJ01"
BOUNDARY_AVG = Decimal("4")               # 恰=4.000000 天 → 判正常（恰压线按低档）
# 未闭合判例落点（均为正常带网点，保证闭合件=13）
OPEN_STATIONS = {"DF-SZ01", "DF-WX01", "DF-HZ01"}
assert len(OPEN_STATIONS) == OPEN_COUNT

# ============================================================
# 三、附件04 网点×品类派送运营台账（分母数据）
# ============================================================
def gen_population():
    """生成 8网点×7品类=56 格派送件量与货值；网点/品类合计由格加总得出。"""
    rng = random.Random(20260101)
    cells = {}
    # 网点体量系数：核心商圈最大，社区网点递减
    STATION_VOL = {
        "DF-SH01": Decimal("1.45"), "DF-SH02": Decimal("1.30"), "DF-HZ01": Decimal("1.20"),
        "DF-SH03": Decimal("1.10"), "DF-HZ02": Decimal("1.00"), "DF-SZ01": Decimal("0.92"),
        "DF-NJ01": Decimal("0.85"), "DF-WX01": Decimal("0.78"),
    }
    for si, st in enumerate(STATIONS):
        vol = STATION_VOL[st[0]]
        for ci, c in enumerate(CATS):
            jitter = D(round(rng.uniform(0.90, 1.10), 4))
            # 锚点：单格≈5600×品类权重×网点体量×扰动，保证全期派送件量量级合理
            qty = max(40, int((Decimal("5600") * c[4] * vol * jitter).quantize(
                Decimal("1"), rounding=ROUND_HALF_UP)))
            price_j = D(round(rng.uniform(0.85, 1.15), 4))
            value = q2(D(qty) * c[3] * price_j)
            cells[(st[0], c[0])] = dict(qty=qty, value=value)
    # 网点合计
    station_qty = {s[0]: sum(cells[(s[0], c[0])]["qty"] for c in CATS) for s in STATIONS}
    station_val = {s[0]: q2(sum(cells[(s[0], c[0])]["value"] for c in CATS)) for s in STATIONS}
    cat_qty = {c[0]: sum(cells[(s[0], c[0])]["qty"] for s in STATIONS) for c in CATS}
    cat_val = {c[0]: q2(sum(cells[(s[0], c[0])]["value"] for s in STATIONS)) for c in CATS}
    return cells, station_qty, station_val, cat_qty, cat_val


POP_CELLS, STATION_QTY, STATION_VAL, CAT_QTY, CAT_VAL = gen_population()
TOTAL_QTY = sum(STATION_QTY.values())
TOTAL_VAL = q2(sum(STATION_VAL.values()))
print("population: stations qty", STATION_QTY)
print("population: total qty", TOTAL_QTY, "total value", TOTAL_VAL)

# ============================================================
# 四、异常件台账生成（含恰压线/未闭合/日期边界/舍入判例）
# ============================================================
CLOSED_FIRST_LAST = date(2026, 3, 12)     # 闭合件首次派送日上限（保证承诺+损耗天数不越期）
OPEN_FIRST_LO, OPEN_FIRST_HI = date(2026, 3, 18), date(2026, 3, 28)
NOTE_MAP = {
    ("REDELIVER", "DLV"): "二次派送完成妥投，客户签收",
    ("REDELIVER", "WHS"): "二次派送超期未达，退回仓安排次日重派",
    ("REDELIVER", "CXL"): "二次派送发起前客户取消订单",
    ("REASSIGN", "DLV"): "改派后妥投签收",
    ("REASSIGN", "WHS"): "改派后仍无法派送，退回仓处理",
    ("REASSIGN", "CXL"): "改派途中客户取消订单",
    ("RETURN_WHS", "WHS"): "退回仓入库，转次日集中派送",
    ("RETURN_WHS", "CXL"): "退回仓后客户取消退款",
}
NOTE_OPEN = "处置中，待终局状态确认"


def pick_cat(rng):
    return rng.choices(CAT_CODES, weights=[float(c[4]) for c in CATS])[0]


def pick_path(rng):
    return rng.choices(PATH_CODES, weights=[float(p[2]) for p in PATHS])[0]


def pick_fail(rng):
    return rng.choices(FAIL_CODES, weights=[float(t[2]) for t in FAIL_TYPES])[0]


def pick_reason(rng):
    return rng.choices(REASON_CODES, weights=[float(r[2]) for r in REASONS])[0]


def pick_status(rng, path):
    w = PATH_STATUS_W[path]
    codes = list(w.keys())
    return rng.choices(codes, weights=[float(w[c]) for c in codes])[0]


def rand_value(rng, cat):
    lo, hi = CAT_BY_CODE[cat][2]
    return q2(D(rng.uniform(float(lo), float(hi))))


def loss_days(close_d, promise_d):
    return max(0, (close_d - promise_d).days)


def loss_amount(value, days):
    return q2(D(value) * D(days) * RATE_DAY)


def gen_record(rng, si, seq, ov=None):
    """生成一条异常件记录；ov 可覆盖 cat/path/fail/status/reason/value/first/promise/
    action/close/open/d_target/note。"""
    ov = ov or {}
    st = STATIONS[si]
    code = st[0]
    cat = ov.get("cat") or pick_cat(rng)
    path = ov.get("path") or pick_path(rng)
    fail = ov.get("fail") or pick_fail(rng)
    is_open = bool(ov.get("open"))
    if is_open:
        status = "OPEN"
    else:
        status = ov.get("status") or pick_status(rng, path)
        assert status in PATH_BY_CODE[path][3], (path, status)
    reason = "—"
    if path == "REASSIGN":
        reason = ov.get("reason") or pick_reason(rng)
    value = ov.get("value") or rand_value(rng, cat)
    if is_open:
        first = ov.get("first") or OPEN_FIRST_LO + timedelta(days=rng.randrange(
            (OPEN_FIRST_HI - OPEN_FIRST_LO).days + 1))
        promise = ov.get("promise") or first + timedelta(days=rng.randint(1, 3))
        action = ov.get("action") or first + timedelta(days=rng.randint(0, 2))
        close = None
        days = None
        amount = None
    else:
        first = ov.get("first") or PERIOD_START + timedelta(days=rng.randrange(
            (CLOSED_FIRST_LAST - PERIOD_START).days + 1))
        promise = ov.get("promise") or first + timedelta(days=rng.randint(1, 3))
        action = ov.get("action") or first + timedelta(days=rng.randint(0, 2))
        if "close" in ov:
            close = ov["close"]
        else:
            d_target = ov.get("d_target")
            if d_target is None:
                d_target = STATION_CENTER[code] + CAT_ADJ.get(cat, Decimal("0")) \
                    + D(round(rng.uniform(-1.2, 1.2), 2))
            d_target = max(Decimal("0"), min(Decimal("14"), D(d_target)))
            close = promise + timedelta(days=int(d_target.to_integral_value(
                rounding=ROUND_HALF_UP)))
            if close < action:
                close = action
            if close > PERIOD_END:
                close = PERIOD_END
        days = loss_days(close, promise)
        amount = loss_amount(value, days)
    note = ov.get("note") or (NOTE_OPEN if is_open else NOTE_MAP[(path, status)])
    return dict(
        rid=f"EX-{seq:04d}", order=f"SO-26{seq:05d}", parcel=f"PK{seq:07d}",
        station=code, station_name=st[1], city=st[2], district=st[3], net_type=st[4],
        cat=cat, cat_name=CAT_BY_CODE[cat][1],
        value=value, first=first, promise=promise, action=action, close=close,
        fail=fail, fail_name=FAIL_BY_CODE[fail][1],
        path=path, path_name=PATH_BY_CODE[path][1],
        reason=reason, reason_name=(REASON_BY_CODE[reason][1] if reason != "—" else "—"),
        status=status, status_name=STATUS_BY_CODE[status][1],
        days=days, amount=amount,
        evidence=f"末端轨迹/{code}/{(close or action):%Y%m%d}/{seq:03d}",
        note=note,
    )


# 网点中心天数（闭合件平均损耗天数目标中心）
STATION_CENTER = {
    "DF-SH01": Decimal("3.2"), "DF-SH02": Decimal("3.2"), "DF-HZ01": Decimal("3.2"),
    "DF-SH03": Decimal("5.0"), "DF-HZ02": Decimal("5.9"),
    "DF-SZ01": Decimal("3.2"), "DF-NJ01": BOUNDARY_AVG, "DF-WX01": Decimal("3.2"),
}
# 品类天数偏移（校准目标：FEED/SLEEP 时效敏感品类判偏高）
CAT_ADJ = {
    "DIAPER": Decimal("0.2"), "CARE": Decimal("-0.3"), "FEED": Decimal("1.0"),
    "SLEEP": Decimal("0.6"), "APPAREL": Decimal("-0.3"), "TOY": Decimal("-0.4"),
    "MATER": Decimal("-0.3"),
}
# 品类平均损耗天数校准目标
CAT_DAY_TARGET = {
    "DIAPER": Decimal("3.9"), "CARE": Decimal("3.6"), "FEED": Decimal("4.6"),
    "SLEEP": Decimal("4.3"), "APPAREL": Decimal("3.5"), "TOY": Decimal("3.4"),
    "MATER": Decimal("3.6"),
}


def station_day_stats(recs):
    closed = [r for r in recs if r["status"] in CLOSED_STATUSES]
    td = sum(r["days"] for r in closed)
    return td, len(closed), (D(td) / D(len(closed)) if closed else Decimal("0"))


def gen_station_attempt(si, attempt, open_slot_k=None):
    rng = random.Random(7709037 + si * 100003 + attempt)
    code = STATIONS[si][0]
    recs = []
    seq_base = si * RECORDS_PER_STATION
    for k in range(RECORDS_PER_STATION):
        ov = {}
        if si == 0 and k == 0:
            ov["first"] = PERIOD_START                      # 期间首日边界
        if si == 1 and k == RECORDS_PER_STATION - 1:
            ov.update(first=date(2026, 3, 28), promise=date(2026, 3, 30),
                      action=date(2026, 3, 29), close=PERIOD_END,
                      path="REDELIVER", status="DLV")       # 期间末日闭合边界
        if open_slot_k is not None and k == open_slot_k:
            ov["open"] = True                              # 未闭合判例
        recs.append(gen_record(rng, si, seq_base + k + 1, ov))
    return recs


def tune_boundary_station(recs):
    """DF-NJ01：微调末条记录 close 使闭合件总损耗天数=4.0×闭合件数（恰=4.000000）。"""
    code = BOUNDARY_STATION
    closed_cnt = sum(1 for r in recs if r["status"] in CLOSED_STATUSES)
    target_td = int(BOUNDARY_AVG * closed_cnt)             # 4×14=56
    td = sum(r["days"] for r in recs if r["status"] in CLOSED_STATUSES)
    delta = target_td - td
    # 找一条可调整的闭合记录（非边界覆盖记录）
    for r in reversed(recs):
        if r["status"] not in CLOSED_STATUSES:
            continue
        new_days = r["days"] + delta
        if 0 <= new_days <= 14:
            new_close = r["promise"] + timedelta(days=new_days)
            if new_close >= r["action"] and new_close <= PERIOD_END:
                r["close"] = new_close
                r["days"] = new_days
                r["amount"] = loss_amount(r["value"], new_days)
                r["evidence"] = f"末端轨迹/{r['station']}/{new_close:%Y%m%d}/{int(r['rid'].split('-')[1]):03d}"
                return recs
    return None


def gen_all_records(cat_adj):
    """按网点生成台账；返回扁平记录列表（含全局重编号）。"""
    global CAT_ADJ
    CAT_ADJ = cat_adj
    all_records = []
    per_store_info = {}
    for si, st in enumerate(STATIONS):
        code = st[0]
        open_k = RECORDS_PER_STATION - 1 if code in OPEN_STATIONS else None
        got = None
        for attempt in range(800):
            recs = gen_station_attempt(si, attempt, open_k)
            if code == BOUNDARY_STATION:
                recs2 = tune_boundary_station([dict(r) for r in recs])
                if recs2 is None:
                    continue
                recs = recs2
                td, cc, avg = station_day_stats(recs)
                if avg != BOUNDARY_AVG:
                    continue
                got = (recs, attempt)
                break
            td, cc, avg = station_day_stats(recs)
            band = STATION_DAY_BAND[code]
            if band and band[0] <= avg <= band[1]:
                got = (recs, attempt)
                break
        if got is None:
            raise AssertionError(f"station {code} 生成失败")
        per_store_info[code] = dict(attempts=got[1], count=len(got[0]),
                                    td=td, closed=cc, avg=str(avg))
        all_records.extend(got[0])
    all_records.sort(key=lambda r: (r["station"], r["first"], r["rid"]))
    for i, r in enumerate(all_records, 1):
        r["rid"] = f"EX-{i:04d}"
        r["seq"] = i
        r["order"] = f"SO-26{i:05d}"
        r["parcel"] = f"PK{i:07d}"
        r["evidence"] = f"末端轨迹/{r['station']}/{(r['close'] or r['action']):%Y%m%d}/{i:03d}"
    return all_records, per_store_info


def cat_day_avgs(records):
    out = {}
    for c in CAT_CODES:
        closed = [r for r in records if r["cat"] == c and r["status"] in CLOSED_STATUSES]
        td = sum(r["days"] for r in closed)
        out[c] = D(td) / D(len(closed)) if closed else Decimal("0")
    return out


def calibrate_cat_adj():
    """迭代校准品类天数偏移，使品类平均损耗天数命中目标（FEED/SLEEP 偏高）。"""
    adj = {k: D(v) for k, v in CAT_ADJ.items()}
    records = None
    info = None
    for it in range(40):
        records, info = gen_all_records(adj)
        avgs = cat_day_avgs(records)
        max_err = max(abs(avgs[c] - CAT_DAY_TARGET[c]) for c in CAT_CODES)
        if max_err <= Decimal("0.15"):
            break
        for c in CAT_CODES:
            adj[c] = D(adj[c]) + (CAT_DAY_TARGET[c] - avgs[c]) * D("0.6")
    avgs = cat_day_avgs(records)
    flagged = [c for c in CAT_CODES if avgs[c] > AVG_DAY_HIGH]
    print("cat avgs:", {c: str(avgs[c]) for c in CAT_CODES}, "| flagged:", flagged,
          "| iters:", it)
    return records, info, avgs


ALL_RECORDS, STORE_INFO, CAT_AVGS = calibrate_cat_adj()
N_RECORDS = len(ALL_RECORDS)
assert N_RECORDS == N_STATIONS * RECORDS_PER_STATION == 112

# ============================================================
# 五、特殊判例工程：恰压线、未闭合、日期边界、舍入边界、零损耗
# ============================================================
# 1) 恰压线：DF-NJ01 平均损耗天数恰=4.000000 → 判正常（生成期已强制）
boundary_recs = [r for r in ALL_RECORDS if r["station"] == BOUNDARY_STATION]
b_td, b_cc, b_avg = station_day_stats(boundary_recs)
assert b_cc == RECORDS_PER_STATION and b_avg == BOUNDARY_AVG, (b_td, b_cc, b_avg)

# 2) 未闭合判例：恰 OPEN_COUNT 件，终局状态=处理中、终局完成日为空
open_recs = [r for r in ALL_RECORDS if r["status"] == "OPEN"]
assert len(open_recs) == OPEN_COUNT
assert all(r["close"] is None and r["days"] is None and r["amount"] is None for r in open_recs)
assert all(r["station"] in OPEN_STATIONS for r in open_recs)

# 3) 日期边界：期间首日/末日记录存在
assert any(r["first"] == PERIOD_START for r in ALL_RECORDS)
assert any(r["close"] == PERIOD_END for r in ALL_RECORDS)

# 4) 零损耗判例：终局日=承诺日（损耗天数=0）——要求 promise>=action 以保持日期序
zero_cand = next(r for r in ALL_RECORDS
                 if r["cat"] == "MATER" and r["status"] in CLOSED_STATUSES
                 and r["station"] not in (BOUNDARY_STATION, "DF-SH02")
                 and r["promise"] >= r["action"])
zero_cand["close"] = zero_cand["promise"]
zero_cand["days"] = 0
zero_cand["amount"] = loss_amount(zero_cand["value"], 0)
zero_cand["note"] += "；恰于承诺送达日闭合，时效损耗为0"
assert zero_cand["close"] >= zero_cand["action"]

# 5) ROUND_HALF_UP 舍入判例：amount=value×days×0.005 恰为 x.xx5（精确3位小数末位5）
#    amount = v cents ×d /20000；取 v×d=100×odd（odd 为奇数）→ amount=odd/200 必为 .xx5
def find_rounding_case():
    for r in ALL_RECORDS:
        if r["status"] not in CLOSED_STATUSES or not r["days"]:
            continue
        d_days = r["days"]
        lo, hi = CAT_BY_CODE[r["cat"]][2]
        for odd in range(1, 6000, 2):
            vc = 100 * odd
            if vc % d_days:
                continue
            v_cents = vc // d_days
            nv = Decimal(v_cents) / Decimal(100)
            if lo <= nv <= hi:
                raw = nv * D(d_days) * RATE_DAY
                if raw == raw.quantize(Decimal("0.001")) \
                        and int((raw * 1000) % 10) == 5:
                    return r, nv, raw
    return None, None, None


_round_rec, _round_value, _round_raw = find_rounding_case()
assert _round_rec is not None, "未找到 ROUND_HALF_UP 判例"
_round_rec["value"] = _round_value
_round_rec["amount"] = loss_amount(_round_value, _round_rec["days"])
_round_rec["note"] += "；货值取值使时效损耗金额产生0.005舍入边界"
rounding_case = _round_rec
print("rounding case:", rounding_case["rid"], rounding_case["value"],
      rounding_case["days"], _round_raw, "->", rounding_case["amount"])

# 6) 校验：零值/舍入改动不影响恰压线（NJ01 无 MATER 记录且舍入判例不在 NJ01）
assert rounding_case["station"] != BOUNDARY_STATION
assert station_day_stats([r for r in ALL_RECORDS if r["station"] == BOUNDARY_STATION])[2] == BOUNDARY_AVG

# ============================================================
# 六、多维聚合（网点/处置路径/首次失败类型/品类/网点×品类/终局状态）
# ============================================================
def agg_records(recs):
    closed = [r for r in recs if r["status"] in CLOSED_STATUSES]
    td = sum(r["days"] for r in closed)
    return dict(
        count=len(recs),
        open_cnt=len(recs) - len(closed),
        closed_cnt=len(closed),
        value=q2(sum(r["value"] for r in recs)),
        days=td,
        amount=q2(sum(r["amount"] for r in closed)),
        avg_days=q6(D(td) / D(len(closed))) if closed else Decimal("0"),
    )


def agg_by(keyfn, keys):
    return {k: agg_records([r for r in ALL_RECORDS if keyfn(r) == k]) for k in keys}


station_agg = agg_by(lambda r: r["station"], STATION_CODES)
path_agg = agg_by(lambda r: r["path"], PATH_CODES)
fail_agg = agg_by(lambda r: r["fail"], FAIL_CODES)
cat_agg = agg_by(lambda r: r["cat"], CAT_CODES)
cell_agg = {}
for st in STATIONS:
    for c in CATS:
        cell_agg[(st[0], c[0])] = agg_records(
            [r for r in ALL_RECORDS if r["station"] == st[0] and r["cat"] == c[0]])
status_agg = agg_by(lambda r: r["status"], STATUS_CODES)
# 改派原因层：仅改派路径子集
reason_agg = {}
reassign_recs = [r for r in ALL_RECORDS if r["path"] == "REASSIGN"]
for rc in REASON_CODES:
    reason_agg[rc] = agg_records([r for r in reassign_recs if r["reason"] == rc])

TOTAL_N = len(ALL_RECORDS)
TOTAL_OPEN = sum(a["open_cnt"] for a in station_agg.values())
TOTAL_VALUE = q2(sum(r["value"] for r in ALL_RECORDS))
TOTAL_DAYS = sum(r["days"] for r in ALL_RECORDS if r["status"] in CLOSED_STATUSES)
TOTAL_AMOUNT = q2(sum(r["amount"] for r in ALL_RECORDS if r["status"] in CLOSED_STATUSES))
TOTAL_CLOSED = sum(a["closed_cnt"] for a in station_agg.values())
REASSIGN_N = len(reassign_recs)

# 占比与率
for a in list(station_agg.values()) + list(path_agg.values()) + list(fail_agg.values()) \
        + list(cat_agg.values()) + list(cell_agg.values()) + list(status_agg.values()) \
        + list(reason_agg.values()):
    a["amount_share"] = pct6_ratio(a["amount"], TOTAL_AMOUNT)
for c in STATION_CODES:
    station_agg[c]["count_rate"] = pct6_ratio(station_agg[c]["count"], STATION_QTY[c])
    station_agg[c]["value_rate"] = pct6_ratio(station_agg[c]["amount"], STATION_VAL[c])
for c in CAT_CODES:
    cat_agg[c]["count_rate"] = pct6_ratio(cat_agg[c]["count"], CAT_QTY[c])
    cat_agg[c]["value_rate"] = pct6_ratio(cat_agg[c]["amount"], CAT_VAL[c])
for k in cell_agg:
    cell_agg[k]["count_rate"] = pct6_ratio(cell_agg[k]["count"], POP_CELLS[k]["qty"])
    cell_agg[k]["value_rate"] = pct6_ratio(cell_agg[k]["amount"], POP_CELLS[k]["value"])
for c in FAIL_CODES:
    fail_agg[c]["count_share"] = pct6_ratio(fail_agg[c]["count"], TOTAL_N)
for c in REASON_CODES:
    reason_agg[c]["count_share"] = pct6_ratio(reason_agg[c]["count"], REASSIGN_N)
for c in PATH_CODES:
    path_agg[c]["count_share"] = pct6_ratio(path_agg[c]["count"], TOTAL_N)

# 判定
def station_verdict(avg):
    return "时效损耗偏高网点" if D(avg) > AVG_DAY_HIGH else "正常"


def cat_verdict(avg):
    return "时效敏感品类" if D(avg) > AVG_DAY_HIGH else "正常"


def cell_verdict(a):
    return "时效损耗突出格" if a["closed_cnt"] and D(a["avg_days"]) > CELL_DAY_HIGH else "正常"


def path_verdict(avg):
    return "时效损耗偏高" if D(avg) > AVG_DAY_HIGH else "时效可控"


def share_verdict(share):
    return "主要异常来源" if D(share) >= SHARE_MAIN else "一般异常来源"


def reason_verdict(share):
    return "主要改派原因" if D(share) >= SHARE_MAIN else "一般改派原因"


for c in STATION_CODES:
    station_agg[c]["verdict"] = station_verdict(station_agg[c]["avg_days"])
for c in CAT_CODES:
    cat_agg[c]["verdict"] = cat_verdict(cat_agg[c]["avg_days"])
for k in cell_agg:
    cell_agg[k]["verdict"] = cell_verdict(cell_agg[k])
for c in PATH_CODES:
    path_agg[c]["verdict"] = path_verdict(path_agg[c]["avg_days"])
for c in FAIL_CODES:
    fail_agg[c]["verdict"] = share_verdict(fail_agg[c]["count_share"])
for c in REASON_CODES:
    reason_agg[c]["verdict"] = reason_verdict(reason_agg[c]["count_share"])

# 边缘改动后复核：网点带/恰压线/品类判定仍成立
for c in STATION_CODES:
    band = STATION_DAY_BAND[c]
    avg = station_agg[c]["avg_days"]
    if c == BOUNDARY_STATION:
        assert avg == BOUNDARY_AVG, (c, avg)
        assert station_agg[c]["verdict"] == "正常"
    else:
        assert band[0] <= D(avg) <= band[1], (c, avg, band)
flagged_cats = [c for c in CAT_CODES if cat_agg[c]["verdict"] == "时效敏感品类"]
print("station avgs:", {c: str(station_agg[c]["avg_days"]) for c in STATION_CODES})
print("cat avgs:", {c: str(cat_agg[c]["avg_days"]) for c in CAT_CODES}, "| flagged:", flagged_cats)
print("path avgs:", {c: str(path_agg[c]["avg_days"]) for c in PATH_CODES})
print("fail shares:", {c: str(fail_agg[c]["count_share"]) for c in FAIL_CODES})
print("reason shares:", {c: str(reason_agg[c]["count_share"]) for c in REASON_CODES})
print("records:", TOTAL_N, "| closed:", TOTAL_CLOSED, "| open:", TOTAL_OPEN,
      "| total days:", TOTAL_DAYS, "| total amount:", TOTAL_AMOUNT)
print("path counts:", {c: path_agg[c]["count"] for c in PATH_CODES},
      "| status counts:", {c: status_agg[c]["count"] for c in STATUS_CODES},
      "| reassign:", REASSIGN_N)
print("cell flagged:", sum(1 for k in cell_agg if cell_agg[k]["verdict"] == "时效损耗突出格"),
      "/", len(cell_agg))

# 闭合断言：各层合计=全局
assert sum(a["count"] for a in station_agg.values()) == TOTAL_N
assert sum(a["count"] for a in path_agg.values()) == TOTAL_N
assert sum(a["count"] for a in fail_agg.values()) == TOTAL_N
assert sum(a["count"] for a in cat_agg.values()) == TOTAL_N
assert sum(a["count"] for a in cell_agg.values()) == TOTAL_N
assert sum(a["count"] for a in status_agg.values()) == TOTAL_N
assert sum(a["count"] for a in reason_agg.values()) == REASSIGN_N
assert q2(sum(a["value"] for a in station_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in path_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in fail_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in cat_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in cell_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in status_agg.values())) == TOTAL_VALUE
assert q2(sum(a["value"] for a in reason_agg.values())) == q2(sum(r["value"] for r in reassign_recs))
assert sum(a["days"] for a in station_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in path_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in fail_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in cat_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in cell_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in status_agg.values()) == TOTAL_DAYS
assert sum(a["days"] for a in reason_agg.values()) == sum(
    r["days"] for r in reassign_recs if r["status"] in CLOSED_STATUSES)
assert q2(sum(a["amount"] for a in station_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in path_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in fail_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in cat_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in cell_agg.values())) == TOTAL_AMOUNT
assert q2(sum(a["amount"] for a in status_agg.values())) == TOTAL_AMOUNT
assert TOTAL_OPEN == OPEN_COUNT

# ============================================================
# 七、附件01 末端派送异常件追踪任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "网点清单"
station_rows = []
for s in STATIONS:
    station_rows.append([s[0], s[1], s[2], s[3], s[4], "纳入本期追踪"])
write_table(ws, 1, ["网点编码", "网点名称", "所在城市", "所在片区", "网点类型", "追踪状态"],
            station_rows, widths=[10, 30, 8, 10, 14, 12],
            title=f"{ENTITY} · 附件01 末端派送异常件追踪网点清单（{N_STATIONS}个，{PERIOD_DAYS}天）",
            notes=[f"口径：本期追踪期间为{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天（含首尾）；"
                   "全部网点首次派送失败异常件台账已归集完毕待追踪。"])
ws2 = wb.create_sheet("追踪任务")
task_rows = [
    ["追踪期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）",
     "异常口径", "首次派送失败进入改派/二次派送/退回仓三路处置的件"],
    ["追踪范围", f"{N_STATIONS}个末端派送网点 × {N_CATS}个商品品类 × {TOTAL_N}条异常件记录",
     "时效损耗口径", "时效损耗天数=MAX(0,终局完成日-承诺送达日)；时效损耗金额=ROUND(货值×天数×0.005,2)"],
    ["追踪基准日", REPORT_DATE.isoformat(),
     "损耗率分母", "异常件货值合计（时效损耗率）/网点品类派送货值（末端损耗占比）"],
    ["复核节点", f"网点自查{date(2026,4,1).isoformat()}→区部复核{date(2026,4,4).isoformat()}→总部终审{REPORT_DATE.isoformat()}",
     "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "履约监控组牵头，末端派送运营部复核", "闭合要求", "明细→网点→路径→失败类型→品类→网点×品类→终局状态七级闭合，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 70, 14, 52],
            title=f"{ENTITY} · 附件01 末端派送异常件二次派送与改派追踪任务总账",
            notes=["口径：本附件只提供追踪范围与任务安排；处置路径与终局状态规范见附件02，"
                   "台账明细见附件03，派送运营分母数据见附件04，归集与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_末端派送异常件追踪任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 派送异常处置与时效损耗核算规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "处置路径与终局状态"
path_rows = []
for p in PATHS:
    allowed = "、".join(STATUS_BY_CODE[s][1] for s in sorted(p[3]))
    path_rows.append([p[1], p[0], f"权重{p[2]}", allowed])
status_rows = []
for s in STATUSES:
    status_rows.append([s[1], s[0],
                        "终局闭合状态" if s[0] != "OPEN" else "未闭合状态（须持续跟进至闭合）"])
write_table(ws, 1, ["处置路径", "路径编码", "路径权重", "允许终局状态"], path_rows,
            widths=[12, 14, 10, 40],
            title=f"{ENTITY} · 附件02 三路处置流转与终局状态规范",
            notes=["口径：每件异常件必须且只能归入一条处置路径；处置路径决定允许的终局状态集合，"
                   "RETURN_WHS 退回仓件不得判妥投签收。终局状态=妥投签收/退回仓入库/取消关闭为闭合件，"
                   "处理中为未闭合件。"])
ws2 = wb.create_sheet("终局状态定义")
write_table(ws2, 1, ["终局状态", "状态编码", "状态定义"], status_rows,
            widths=[14, 10, 60],
            title=f"{ENTITY} · 附件02 终局状态定义")
ws3 = wb.create_sheet("时效损耗核算口径")
calc_rows = [
    ["时效损耗天数", "MAX(0, 终局完成日-承诺送达日)，按自然日计；未闭合件不计（记为未闭合）"],
    ["时效损耗金额", "ROUND(异常件货值金额×时效损耗天数×0.005,2)（元）；日费率0.5%为母婴快消末端时效敏感货核算标准"],
    ["平均时效损耗天数", "时效损耗天数合计÷闭合件数，保留6位小数；闭合件数=异常件数-未闭合件数"],
    ["时效损耗率", "时效损耗金额合计÷该维度异常件货值合计，保留6位小数"],
    ["异常率", "异常件数÷该维度本期派送件量（附件04口径），保留6位小数"],
    ["末端损耗占比", "时效损耗金额合计÷该维度本期派送货值合计（附件04口径），保留6位小数"],
    ["金额占比", "各维度时效损耗金额合计÷全异常件时效损耗金额合计，保留6位小数"],
    ["恰压线口径", "平均损耗天数恰=4.0按低档判正常（严格大于才升档）；件数占比恰=30%按≥判主要来源"],
]
write_table(ws3, 1, ["指标", "计算口径"], calc_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件02 时效损耗核算与比率计算口径")
ws4 = wb.create_sheet("判定阈值")
th_rows = [
    ["网点平均时效损耗天数", ">4.0天判时效损耗偏高网点；≤4.0天判正常（恰=4.0判正常）",
     "偏高网点启动时效整改与派送资源调配"],
    ["品类平均时效损耗天数", ">4.0天判时效敏感品类；≤4.0天判正常",
     "敏感品类优先保障时效、评估包装与承诺时效"],
    ["网点×品类格平均损耗天数", ">5.0天判时效损耗突出格；≤5.0天或无闭合件判正常",
     "突出格逐格定位派送与仓配环节"],
    ["处置路径平均损耗天数", ">4.0天判时效损耗偏高；≤4.0天判时效可控",
     "二次派送时效劣势时评估改派或退回仓路径"],
    ["首次失败类型件数占比", "单一类型占比≥30%判主要异常来源", "主要异常来源制定专项压降措施"],
    ["改派原因件数占比", "单一原因占比（改派子集内）≥30%判主要改派原因", "主要改派原因追溯派送资源与核实流程"],
    ["终局状态闭合", "未闭合件数>0判存在未闭合件须跟进", "未闭合件逐件列明并限期闭合"],
]
write_table(ws4, 1, ["判定维度", "判定阈值与口径", "处置建议"], th_rows,
            widths=[22, 60, 50],
            title=f"{ENTITY} · 附件02 异常件追踪判定阈值与处置建议分类",
            notes=["口径：平均损耗天数=时效损耗天数合计÷闭合件数；占比=件数÷对应集合总件数；"
                   "恰压线按低档判定。"])
wb.save(os.path.join(ATT, "附件02_派送异常处置与时效损耗核算规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 末端派送异常件台账（112行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常件台账"
rows = []
for r in ALL_RECORDS:
    rows.append([r["rid"], r["order"], r["parcel"], r["station"], r["station_name"],
                 r["city"], r["cat"], r["cat_name"], r["value"], r["first"],
                 r["promise"], r["fail_name"], r["path_name"], r["action"],
                 r["reason_name"], r["status_name"], r["close"], r["note"]])
write_table(ws, 1,
            ["异常单号", "订单号", "件编号", "网点编码", "网点名称", "城市", "品类编码", "品类",
             "货值金额元", "首次派送日", "承诺送达日", "首次失败类型", "处置路径", "处置发起日",
             "改派原因", "终局状态", "终局完成日", "追踪备注"],
            rows,
            fmts={9: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 14: DATE_FMT, 17: DATE_FMT},
            widths=[10, 13, 12, 10, 28, 8, 10, 12, 12, 12, 12, 18, 10, 12, 18, 12, 12, 44],
            title=f"{ENTITY} · 附件03 末端派送异常件台账（{N_RECORDS}条，{PERIOD_DAYS}天）",
            notes=["口径：本表为首次派送失败异常件原始台账；时效损耗天数与时效损耗金额为派生指标，"
                   "按附件02口径计算，本表不直接给出；终局状态=处理中者终局完成日为空。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["异常单号", "末端派送异常件追踪单号，全局唯一，按网点+首次派送日排序编号"],
    ["订单号/件编号", "电商订单号与包裹件编号，一单可多件，本台账按件追踪"],
    ["网点编码/名称", "末端派送网点，与附件01网点清单一致"],
    ["品类编码/品类", "商品中心标准品类口径，与附件04品类汇总一致"],
    ["货值金额", "该件商品货值（元，2位小数），时效损耗核算的金额基数"],
    ["首次派送日", "首次派送尝试日期，全部落在追踪期2026-01-01~2026-03-31内"],
    ["承诺送达日", "订单承诺送达日期，时效损耗天数的比较基准"],
    ["首次失败类型", "无人签收/地址不详/拒收/超区盲区/其他五类之一"],
    ["处置路径", "改派/二次派送/退回仓三路之一，决定允许的终局状态集合"],
    ["处置发起日", "改派发起/二次派送发起/退回仓发出日期"],
    ["改派原因", "仅改派路径填写（原网点超负荷/快递员拒派/地址核实/时效升级/其他），其余为—"],
    ["终局状态", "妥投签收/退回仓入库/取消关闭为闭合件；处理中为未闭合件"],
    ["终局完成日", "闭合件的终局完成日期；未闭合件为空"],
    ["追踪备注", "处置过程说明与证据线索，不含派生核算结果"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 异常件台账字段口径")
wb.save(os.path.join(ATT, "附件03_末端派送异常件台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 网点×品类派送运营台账（分母数据）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "网点品类派送明细"
sc_rows = []
for si, st in enumerate(STATIONS):
    for ci, c in enumerate(CATS):
        cell = POP_CELLS[(st[0], c[0])]
        sc_rows.append([st[0], st[1], c[0], c[1], cell["qty"], cell["value"]])
write_table(ws, 1, ["网点编码", "网点名称", "品类编码", "品类", "本期派送件量", "本期派送货值元"],
            sc_rows, fmts={5: INT_FMT, 6: NUM2_FMT},
            widths=[10, 28, 10, 12, 12, 15],
            title=f"{ENTITY} · 附件04 网点×品类派送运营台账（{len(sc_rows)}格，{PERIOD_DAYS}天）",
            notes=["口径：本表为全部派送件（含正常妥投与异常件）的网点×品类运营分母；"
                   "异常率与末端损耗占比以本表件量/货值为分母；行合计=网点合计，列合计=品类合计。"],
            bold_last=True)
ws2 = wb.create_sheet("网点汇总")
st_rows = []
for s in STATIONS:
    st_rows.append([s[0], s[1], s[2], STATION_QTY[s[0]], STATION_VAL[s[0]]])
write_table(ws2, 1, ["网点编码", "网点名称", "所在城市", "本期派送件量", "本期派送货值元"],
            st_rows, fmts={4: INT_FMT, 5: NUM2_FMT}, widths=[10, 28, 8, 12, 15],
            title=f"{ENTITY} · 附件04 网点派送运营汇总", bold_last=True,
            notes=["口径：网点合计=该网点各品类格加总；与「网点品类派送明细」勾稽闭合。"])
ws3 = wb.create_sheet("品类汇总")
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], CAT_QTY[c[0]], CAT_VAL[c[0]], c[3]])
write_table(ws3, 1, ["品类编码", "品类", "本期派送件量", "本期派送货值元", "单件均价参考元"],
            cat_rows, fmts={3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT}, widths=[10, 12, 12, 15, 14],
            title=f"{ENTITY} · 附件04 品类派送运营汇总", bold_last=True,
            notes=["口径：品类合计=该品类各网点格加总；单件均价参考用于核对货值量级。"])
wb.save(os.path.join(ATT, "附件04_网点品类派送运营台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 异常处置归集与闭合校验规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条异常件记录（附件03），字段级原始事实+派生时效损耗"],
    ["L2 网点层", f"{N_STATIONS}个末端派送网点汇总：件数/未闭合/货值/损耗天数/损耗金额"],
    ["L3 处置路径层", f"{len(PATH_CODES)}路处置汇总：改派/二次派送/退回仓"],
    ["L4 首次失败类型层", f"{len(FAIL_CODES)}类失败原因汇总"],
    ["L5 品类层", f"{N_CATS}个商品品类汇总"],
    ["L6 网点×品类层", f"{N_STATIONS}×{N_CATS}={N_STATIONS * N_CATS}个交叉格汇总"],
    ["L7 终局状态层", f"{len(STATUS_CODES)}种终局状态汇总（含处理中未闭合）"],
    ["L8 改派原因层", f"{len(REASON_CODES)}类改派原因汇总（仅改派路径子集）"],
    ["L9 全局层", "全部指标必须与L1~L8各层合计一致（改派原因层为子集口径除外）"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 异常件追踪归集层级规范（九级归集）",
            notes=["口径：每级汇总的异常件数/未闭合件数/货值合计/时效损耗天数合计/时效损耗金额合计"
                   "必须与相邻层级闭合，差异=0.00（金额）或=0（计数/天数）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细异常件数=网点件数合计=路径件数合计=失败类型件数合计=品类件数合计=网点×品类格件数合计=终局状态件数合计"],
    ["未闭合闭合", "明细未闭合件数=各层未闭合件数合计=3件；未闭合件必须逐件列明"],
    ["货值闭合", "明细货值合计=各层货值合计，差异=0.00元"],
    ["损耗天数闭合", "明细时效损耗天数合计（仅闭合件）=各层合计，差异=0天"],
    ["损耗金额闭合", "明细时效损耗金额合计=各层合计，差异=0.00元"],
    ["改派子集闭合", "改派原因层各原因件数合计=改派路径件数；改派子集内指标自洽"],
    ["日期序校验", "首次派送日≤处置发起日≤终局完成日（闭合件）；未闭合件无终局完成日"],
    ["路径-状态一致", "退回仓件终局状态∈{退回仓入库,取消关闭}；改派/二次派送件终局状态∈{妥投签收,退回仓入库,取消关闭}"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）；天数/计数为整数须精确相等"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("终局状态一致性")
cs_rows = [
    ["二次派送→妥投签收", "二次派送发起后妥投，损耗天数按终局妥投日-承诺日计"],
    ["二次派送→退回仓入库", "二次派送超期未达退回仓，仍计时效损耗（逆向时效）"],
    ["改派→妥投签收", "改派至新网点/快递员后妥投"],
    ["改派→退回仓入库", "改派后仍无法派送退回仓"],
    ["退回仓→退回仓入库", "退回仓件正常终局，转次日集中派送或退款"],
    ["任意路径→取消关闭", "客户取消订单关闭，若已超承诺日仍计损耗天数"],
    ["任意路径→处理中", "处置未完成，不计时效损耗天数/金额，计入未闭合件数"],
]
write_table(ws3, 1, ["流转情形", "口径说明"], cs_rows, widths=[24, 100],
            title=f"{ENTITY} · 附件05 处置路径与终局状态一致性规则")
ws4 = wb.create_sheet("判定阈值与整改")
ex_rows = [
    ["网点时效损耗", "平均损耗天数>4.0天判时效损耗偏高网点", "偏高网点启动时效整改、派送资源调配与时效赔付复盘"],
    ["品类时效敏感", "平均损耗天数>4.0天判时效敏感品类", "敏感品类（如喂养/寝居）优先保障时效与包装强化"],
    ["交叉格突出", "格平均损耗天数>5.0天判时效损耗突出格", "突出格逐格定位仓配与末端派送环节"],
    ["路径时效", "二次派送平均损耗天数显著高于改派/退回仓", "评估二次派送时效劣势，优化改派触发时点"],
    ["异常来源", "首次失败类型占比≥30%判主要异常来源", "主要异常来源（如无人签收）专项治理签收引导"],
    ["改派归因", "改派原因占比（改派子集）≥30%判主要改派原因", "主要改派原因（如网点超负荷）追溯派送资源配置"],
    ["未闭合跟进", "未闭合件数>0", "逐件列明处理中异常件，限期闭合并复查"],
]
write_table(ws4, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[16, 56, 60],
            title=f"{ENTITY} · 附件05 异常件追踪判定阈值与处置建议分类",
            notes=["口径：平均损耗天数=时效损耗天数合计÷闭合件数；恰压线按低档判定。"])
wb.save(os.path.join(ATT, "附件05_异常处置归集与闭合校验规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：末端派送异常件二次派送与改派追踪底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "追踪结论总览"
ws_det = wb.create_sheet("异常件派送明细归集")
ws_pat = wb.create_sheet("处置路径流转分析")
ws_fail = wb.create_sheet("首次失败原因归因")
ws_rs = wb.create_sheet("改派原因归因分析")
ws_sto = wb.create_sheet("网点时效损耗测算")
ws_cat = wb.create_sheet("品类异常结构分析")
ws_x = wb.create_sheet("网点品类交叉测算")
ws_cls = wb.create_sheet("终局状态闭合校验")
ws_rep = wb.create_sheet("二次派送追踪报告与建议")

DET = "'异常件派送明细归集'"
PAT = "'处置路径流转分析'"
FAIL = "'首次失败原因归因'"
RSN = "'改派原因归因分析'"
STO = "'网点时效损耗测算'"
CAT = "'品类异常结构分析'"
CROSS = "'网点品类交叉测算'"
CLS = "'终局状态闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..115
P_FIRST, P_LAST = 4, 4 + len(PATH_CODES) - 1               # 4..6
F_FIRST, F_LAST = 4, 4 + len(FAIL_CODES) - 1               # 4..8
R_FIRST, R_LAST = 4, 4 + len(REASON_CODES) - 1             # 4..8
S_FIRST, S_LAST = 4, 4 + N_STATIONS - 1                    # 4..11
C_FIRST, C_LAST = 4, 4 + N_CATS - 1                        # 4..10
X_FIRST, X_LAST = 4, 4 + N_STATIONS * N_CATS - 1           # 4..59
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 异常件派送明细归集 ----
det_head = ["异常单号", "订单号", "件编号", "网点编码", "网点名称", "城市", "品类编码", "品类",
            "货值金额元", "首次派送日", "承诺送达日", "首次失败类型", "处置路径", "处置发起日",
            "改派原因", "终局状态", "终局完成日", "时效损耗天数", "时效损耗金额元", "追踪备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 末端派送异常件明细归集（{N_RECORDS}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(ALL_RECORDS, D_FIRST):
    vals = [
        r["rid"], r["order"], r["parcel"], r["station"], r["station_name"], r["city"],
        r["cat"], r["cat_name"], r["value"], r["first"], r["promise"], r["fail_name"],
        r["path_name"], r["action"], r["reason_name"], r["status_name"], r["close"],
        (f'=IF(Q{i}="","未闭合",MAX(0,Q{i}-K{i}))',
         r["days"] if r["days"] is not None else "未闭合"),
        (f'=IF(ISNUMBER(R{i}),ROUND(I{i}*R{i}*0.005,2),"未闭合")',
         r["amount"] if r["amount"] is not None else "未闭合"),
        r["note"],
    ]
    fmts = {9: NUM2_FMT, 10: DATE_FMT, 11: DATE_FMT, 14: DATE_FMT, 17: DATE_FMT,
            18: NUM6_FMT, 19: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [10, 13, 12, 10, 26, 8, 10, 12, 12, 12, 12, 17, 10, 12, 17, 12, 12, 11, 13, 42])
wrap_all(ws_det)
print("detail sheet done")

# ---- 通用归集表写入器（路径/失败类型/改派原因同构） ----
def write_agg_sheet(ws, title, dim_name, rows_def, first, last, total_row,
                    subset_filter=None, total_label="合计"):
    """rows_def: [(code,name)]；dim_name 决定明细判据列与聚合口径。
    subset_filter=(path_literal,) 时仅统计处置路径=该值的子集（改派原因层）。"""
    head = [dim_name + "编码", dim_name, "异常件数", "未闭合件数", "闭合件数", "货值合计元",
            "时效损耗天数合计", "时效损耗金额合计元", "平均损耗天数", "金额占比", "判定"]
    for ccol, h in enumerate(head, 1):
        put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    det_col = {"处置路径": "M", "首次失败类型": "L", "改派原因": "O"}[dim_name]
    crit = f"{R(det_col)},B{{ri}}"
    if subset_filter:
        crit += f',{R("M")},"{subset_filter}"'
    op_extra = f',{R("M")},"{subset_filter}"' if subset_filter else ""
    agg = {"处置路径": path_agg, "首次失败类型": fail_agg, "改派原因": reason_agg}[dim_name]
    total_cnt = sum(a["count"] for a in agg.values())
    for ri, (code, name) in enumerate(rows_def, first):
        a = agg[code]
        vals = [
            code, name,
            (f"=COUNTIFS({crit.format(ri=ri)})", a["count"]),
            (f'=COUNTIFS({crit.format(ri=ri)},{R("P")},"处理中"{op_extra})', a["open_cnt"]),
            (f"=C{ri}-D{ri}", a["closed_cnt"]),
            (f"=SUMIFS({R('I')},{crit.format(ri=ri)})", a["value"]),
            (f"=SUMIFS({R('R')},{crit.format(ri=ri)})", a["days"]),
            (f"=SUMIFS({R('S')},{crit.format(ri=ri)})", a["amount"]),
            (f"=IF(E{ri}>0,ROUND(G{ri}/E{ri},6),0)", float(a["avg_days"])),
        ]
        fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT,
                8: NUM2_FMT, 9: NUM6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
    tr = total_row
    tot_days = sum(a["days"] for a in agg.values())
    tot_closed = sum(a["closed_cnt"] for a in agg.values())
    for col, (f, cache, fmt) in enumerate([
        (None, total_label, None), (None, "", None),
        (f"=SUM(C{first}:C{last})", total_cnt, INT_FMT),
        (f"=SUM(D{first}:D{last})", sum(a["open_cnt"] for a in agg.values()), INT_FMT),
        (f"=SUM(E{first}:E{last})", tot_closed, INT_FMT),
        (f"=SUM(F{first}:F{last})", q2(sum(a["value"] for a in agg.values())), NUM2_FMT),
        (f"=SUM(G{first}:G{last})", tot_days, INT_FMT),
        (f"=SUM(H{first}:H{last})", q2(sum(a["amount"] for a in agg.values())), NUM2_FMT),
        (f"=IF(E{tr}>0,ROUND(G{tr}/E{tr},6),0)",
         float(q6(D(tot_days) / D(tot_closed)) if tot_closed else 0), NUM6_FMT),
        (f"=IF(H{tr}>0,ROUND(H{tr}/H{tr},6),0)", 1.0, NUM6_FMT),
        (None, "—", None),
    ], 1):
        if f:
            put(ws, tr, col, (f, cache), fmt=fmt, bold=True)
        else:
            put(ws, tr, col, cache if cache is not None else "", bold=True)
    # 金额占比 J 与判定 K
    for ri, (code, name) in enumerate(rows_def, first):
        a = agg[code]
        put(ws, ri, 10, (f"=IF(H${tr}>0,ROUND(H{ri}/H${tr},6),0)",
                         a["amount_share"] if dim_name == "处置路径" else
                         pct6_ratio(a["amount"], q2(sum(x["amount"] for x in agg.values())))),
            fmt=NUM6_FMT)
        if dim_name == "处置路径":
            put(ws, ri, 11, (f'=IF(I{ri}>4,"时效损耗偏高","时效可控")', a["verdict"]))
        elif dim_name == "首次失败类型":
            put(ws, ri, 11, (f'=IF(C{ri}/C${tr}>=0.30,"主要异常来源","一般异常来源")',
                             a["verdict"]))
        else:  # 改派原因
            put(ws, ri, 11, (f'=IF(C{ri}/C${tr}>=0.30,"主要改派原因","一般改派原因")',
                             a["verdict"]))
    return tr


# ---- Sheet3 处置路径流转分析 ----
path_rows_def = [(p[0], p[1]) for p in PATHS]
P_TOTAL = write_agg_sheet(
    ws_pat, f"{ENTITY} · 处置路径流转分析（{len(PATH_CODES)}路）", "处置路径",
    path_rows_def, P_FIRST, P_LAST, P_LAST + 1)
print("path sheet done")

# ---- Sheet4 首次失败原因归因 ----
fail_rows_def = [(t[0], t[1]) for t in FAIL_TYPES]
F_TOTAL = write_agg_sheet(
    ws_fail, f"{ENTITY} · 首次派送失败原因归因（{len(FAIL_CODES)}类）", "首次失败类型",
    fail_rows_def, F_FIRST, F_LAST, F_LAST + 1)
print("fail sheet done")

# ---- Sheet5 改派原因归因分析（仅改派子集，合计行=子集合计） ----
reason_rows_def = [(r[0], r[1]) for r in REASONS]
R_TOTAL = write_agg_sheet(
    ws_rs, f"{ENTITY} · 改派原因归因分析（改派子集{REASSIGN_N}件，{len(REASON_CODES)}类）",
    "改派原因", reason_rows_def, R_FIRST, R_LAST, R_LAST + 1,
    subset_filter="改派", total_label="改派子集合计")
print("reason sheet done")

# ---- Sheet6 网点时效损耗测算 ----
ws_sto.cell(row=1, column=1,
            value=f"{ENTITY} · 网点时效损耗测算（{N_STATIONS}个末端网点，{PERIOD_DAYS}天）").font = TITLE_FONT
sto_head = ["网点编码", "网点名称", "所在城市", "本期派送件量", "本期派送货值元", "异常件数",
            "未闭合件数", "闭合件数", "异常货值合计元", "时效损耗天数合计", "时效损耗金额合计元",
            "平均损耗天数", "时效损耗率", "异常率", "末端损耗占比", "判定"]
for ccol, h in enumerate(sto_head, 1):
    put(ws_sto, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sto.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sto_head))
for ri, s in enumerate(STATIONS, S_FIRST):
    code = s[0]
    a = station_agg[code]
    vals = [
        code, s[1], s[2], STATION_QTY[code], STATION_VAL[code],
        (f"=COUNTIFS({R('D')},A{ri})", a["count"]),
        (f'=COUNTIFS({R("D")},A{ri},{R("P")},"处理中")', a["open_cnt"]),
        (f"=F{ri}-G{ri}", a["closed_cnt"]),
        (f"=SUMIFS({R('I')},{R('D')},A{ri})", a["value"]),
        (f"=SUMIFS({R('R')},{R('D')},A{ri})", a["days"]),
        (f"=SUMIFS({R('S')},{R('D')},A{ri})", a["amount"]),
        (f"=IF(H{ri}>0,ROUND(J{ri}/H{ri},6),0)", float(a["avg_days"])),
        (f"=IF(I{ri}>0,ROUND(K{ri}/I{ri},6),0)",
         float(pct6_ratio(a["amount"], a["value"]))),
        (f"=IF(D{ri}>0,ROUND(F{ri}/D{ri},6),0)", float(a["count_rate"])),
        (f"=IF(E{ri}>0,ROUND(K{ri}/E{ri},6),0)", float(a["value_rate"])),
        (f'=IF(L{ri}>4,"时效损耗偏高网点","正常")', a["verdict"]),
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: NUM2_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: NUM6_FMT,
            13: NUM6_FMT, 14: NUM6_FMT, 15: NUM6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sto, ri, col, val, fmt=fmts.get(col))
# 合计行
tr = S_LAST + 1
tot_q = sum(STATION_QTY.values()); tot_v = q2(sum(STATION_VAL.values()))
tot_days = sum(a["days"] for a in station_agg.values())
tot_amt = q2(sum(a["amount"] for a in station_agg.values()))
tot_closed = sum(a["closed_cnt"] for a in station_agg.values())
for col, (f, cache, fmt) in enumerate([
    (None, "合计", None), (None, "", None), (None, "", None),
    (None, tot_q, INT_FMT), (None, tot_v, NUM2_FMT),
    (f"=SUM(F{S_FIRST}:F{S_LAST})", TOTAL_N, INT_FMT),
    (f"=SUM(G{S_FIRST}:G{S_LAST})", TOTAL_OPEN, INT_FMT),
    (f"=SUM(H{S_FIRST}:H{S_LAST})", tot_closed, INT_FMT),
    (f"=SUM(I{S_FIRST}:I{S_LAST})", TOTAL_VALUE, NUM2_FMT),
    (f"=SUM(J{S_FIRST}:J{S_LAST})", tot_days, INT_FMT),
    (f"=SUM(K{S_FIRST}:K{S_LAST})", tot_amt, NUM2_FMT),
    (f"=IF(H{tr}>0,ROUND(J{tr}/H{tr},6),0)",
     float(q6(D(tot_days) / D(tot_closed))), NUM6_FMT),
    (f"=IF(I{tr}>0,ROUND(K{tr}/I{tr},6),0)",
     float(pct6_ratio(tot_amt, TOTAL_VALUE)), NUM6_FMT),
    (f"=IF(D{tr}>0,ROUND(F{tr}/D{tr},6),0)", float(pct6_ratio(TOTAL_N, tot_q)), NUM6_FMT),
    (f"=IF(E{tr}>0,ROUND(K{tr}/E{tr},6),0)", float(pct6_ratio(tot_amt, tot_v)), NUM6_FMT),
    (None, "—", None),
], 1):
    if f:
        put(ws_sto, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sto, tr, col, cache if cache is not None else "", bold=True)
autowidth(ws_sto, [10, 28, 8, 12, 15, 10, 11, 10, 14, 13, 15, 11, 11, 10, 12, 18])
wrap_all(ws_sto)
print("station sheet done")

# ---- Sheet7 品类异常结构分析 ----
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 品类异常结构分析（{N_CATS}个商品品类，{PERIOD_DAYS}天）").font = TITLE_FONT
cat_head = ["品类编码", "品类", "本期派送件量", "本期派送货值元", "异常件数", "未闭合件数",
            "闭合件数", "异常货值合计元", "时效损耗天数合计", "时效损耗金额合计元",
            "平均损耗天数", "时效损耗率", "异常率", "末端损耗占比", "判定"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ri, c in enumerate(CATS, C_FIRST):
    code = c[0]
    a = cat_agg[code]
    vals = [
        code, c[1], CAT_QTY[code], CAT_VAL[code],
        (f"=COUNTIFS({R('G')},A{ri})", a["count"]),
        (f'=COUNTIFS({R("G")},A{ri},{R("P")},"处理中")', a["open_cnt"]),
        (f"=E{ri}-F{ri}", a["closed_cnt"]),
        (f"=SUMIFS({R('I')},{R('G')},A{ri})", a["value"]),
        (f"=SUMIFS({R('R')},{R('G')},A{ri})", a["days"]),
        (f"=SUMIFS({R('S')},{R('G')},A{ri})", a["amount"]),
        (f"=IF(G{ri}>0,ROUND(I{ri}/G{ri},6),0)", float(a["avg_days"])),
        (f"=IF(H{ri}>0,ROUND(J{ri}/H{ri},6),0)", float(pct6_ratio(a["amount"], a["value"]))),
        (f"=IF(C{ri}>0,ROUND(E{ri}/C{ri},6),0)", float(a["count_rate"])),
        (f"=IF(D{ri}>0,ROUND(J{ri}/D{ri},6),0)", float(a["value_rate"])),
        (f'=IF(K{ri}>4,"时效敏感品类","正常")', a["verdict"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT,
            8: NUM2_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: NUM6_FMT,
            12: NUM6_FMT, 13: NUM6_FMT, 14: NUM6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cat, ri, col, val, fmt=fmts.get(col))
tr = C_LAST + 1
tot_q = sum(CAT_QTY.values()); tot_v = q2(sum(CAT_VAL.values()))
tot_days = sum(a["days"] for a in cat_agg.values())
tot_amt = q2(sum(a["amount"] for a in cat_agg.values()))
tot_closed = sum(a["closed_cnt"] for a in cat_agg.values())
for col, (f, cache, fmt) in enumerate([
    (None, "合计", None), (None, "", None),
    (None, tot_q, INT_FMT), (None, tot_v, NUM2_FMT),
    (f"=SUM(E{C_FIRST}:E{C_LAST})", TOTAL_N, INT_FMT),
    (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_OPEN, INT_FMT),
    (f"=SUM(G{C_FIRST}:G{C_LAST})", tot_closed, INT_FMT),
    (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_VALUE, NUM2_FMT),
    (f"=SUM(I{C_FIRST}:I{C_LAST})", tot_days, INT_FMT),
    (f"=SUM(J{C_FIRST}:J{C_LAST})", tot_amt, NUM2_FMT),
    (f"=IF(G{tr}>0,ROUND(I{tr}/G{tr},6),0)",
     float(q6(D(tot_days) / D(tot_closed))), NUM6_FMT),
    (f"=IF(H{tr}>0,ROUND(J{tr}/H{tr},6),0)",
     float(pct6_ratio(tot_amt, TOTAL_VALUE)), NUM6_FMT),
    (f"=IF(C{tr}>0,ROUND(E{tr}/C{tr},6),0)", float(pct6_ratio(TOTAL_N, tot_q)), NUM6_FMT),
    (f"=IF(D{tr}>0,ROUND(J{tr}/D{tr},6),0)", float(pct6_ratio(tot_amt, tot_v)), NUM6_FMT),
    (None, "—", None),
], 1):
    if f:
        put(ws_cat, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cat, tr, col, cache if cache is not None else "", bold=True)
autowidth(ws_cat, [10, 14, 12, 15, 10, 11, 10, 14, 13, 15, 11, 11, 10, 12, 16])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet8 网点品类交叉测算 ----
ws_x.cell(row=1, column=1,
          value=f"{ENTITY} · 网点×品类交叉时效损耗测算（{N_STATIONS}×{N_CATS}={N_STATIONS * N_CATS}格）").font = TITLE_FONT
x_head = ["网点编码", "网点名称", "品类编码", "品类", "本期派送件量", "本期派送货值元",
          "异常件数", "未闭合件数", "闭合件数", "异常货值合计元", "时效损耗天数合计",
          "时效损耗金额合计元", "平均损耗天数", "时效损耗率", "异常率", "末端损耗占比", "判定"]
for ccol, h in enumerate(x_head, 1):
    put(ws_x, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_x.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(x_head))
ri = X_FIRST
for s in STATIONS:
    for c in CATS:
        key = (s[0], c[0])
        a = cell_agg[key]
        pop = POP_CELLS[key]
        vals = [
            s[0], s[1], c[0], c[1], pop["qty"], pop["value"],
            (f'=COUNTIFS({R("D")},A{ri},{R("G")},C{ri})', a["count"]),
            (f'=COUNTIFS({R("D")},A{ri},{R("G")},C{ri},{R("P")},"处理中")', a["open_cnt"]),
            (f"=G{ri}-H{ri}", a["closed_cnt"]),
            (f"=SUMIFS({R('I')},{R('D')},A{ri},{R('G')},C{ri})", a["value"]),
            (f"=SUMIFS({R('R')},{R('D')},A{ri},{R('G')},C{ri})", a["days"]),
            (f"=SUMIFS({R('S')},{R('D')},A{ri},{R('G')},C{ri})", a["amount"]),
            (f"=IF(I{ri}>0,ROUND(K{ri}/I{ri},6),0)", float(a["avg_days"])),
            (f"=IF(J{ri}>0,ROUND(L{ri}/J{ri},6),0)", float(pct6_ratio(a["amount"], a["value"]))),
            (f"=IF(E{ri}>0,ROUND(G{ri}/E{ri},6),0)", float(a["count_rate"])),
            (f"=IF(F{ri}>0,ROUND(L{ri}/F{ri},6),0)", float(a["value_rate"])),
            (f'=IF(AND(I{ri}>0,M{ri}>5),"时效损耗突出格","正常")', a["verdict"]),
        ]
        fmts = {5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
                10: NUM2_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: NUM6_FMT,
                14: NUM6_FMT, 15: NUM6_FMT, 16: NUM6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_x, ri, col, val, fmt=fmts.get(col))
        ri += 1
tr = X_LAST + 1
tot_days = sum(a["days"] for a in cell_agg.values())
tot_amt = q2(sum(a["amount"] for a in cell_agg.values()))
tot_closed = sum(a["closed_cnt"] for a in cell_agg.values())
for col, (f, cache, fmt) in enumerate([
    (None, "合计", None), (None, "", None), (None, "", None), (None, "", None),
    (f"=SUM(E{X_FIRST}:E{X_LAST})", sum(POP_CELLS[k]["qty"] for k in POP_CELLS), INT_FMT),
    (f"=SUM(F{X_FIRST}:F{X_LAST})", q2(sum(POP_CELLS[k]["value"] for k in POP_CELLS)), NUM2_FMT),
    (f"=SUM(G{X_FIRST}:G{X_LAST})", TOTAL_N, INT_FMT),
    (f"=SUM(H{X_FIRST}:H{X_LAST})", TOTAL_OPEN, INT_FMT),
    (f"=SUM(I{X_FIRST}:I{X_LAST})", tot_closed, INT_FMT),
    (f"=SUM(J{X_FIRST}:J{X_LAST})", TOTAL_VALUE, NUM2_FMT),
    (f"=SUM(K{X_FIRST}:K{X_LAST})", tot_days, INT_FMT),
    (f"=SUM(L{X_FIRST}:L{X_LAST})", tot_amt, NUM2_FMT),
    (f"=IF(I{tr}>0,ROUND(K{tr}/I{tr},6),0)",
     float(q6(D(tot_days) / D(tot_closed))), NUM6_FMT),
    (f"=IF(J{tr}>0,ROUND(L{tr}/J{tr},6),0)",
     float(pct6_ratio(tot_amt, TOTAL_VALUE)), NUM6_FMT),
    (f"=IF(E{tr}>0,ROUND(G{tr}/E{tr},6),0)",
     float(pct6_ratio(TOTAL_N, sum(POP_CELLS[k]["qty"] for k in POP_CELLS))), NUM6_FMT),
    (f"=IF(F{tr}>0,ROUND(L{tr}/F{tr},6),0)",
     float(pct6_ratio(tot_amt, q2(sum(POP_CELLS[k]["value"] for k in POP_CELLS)))), NUM6_FMT),
    (None, "—", None),
], 1):
    if f:
        put(ws_x, tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_x, tr, col, cache if cache is not None else "", bold=True)
autowidth(ws_x, [10, 26, 10, 12, 12, 15, 10, 11, 10, 14, 13, 15, 11, 11, 10, 12, 18])
wrap_all(ws_x)
print("cross sheet done")

# ---- Sheet9 终局状态闭合校验 ----
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 末端派送异常件归集闭合校验（七级口径）").font = TITLE_FONT
cls_head = ["校验项目", "明细层", "网点层", "处置路径层", "失败类型层", "品类层",
            "网点×品类层", "终局状态层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 终局状态分布（校验基准块）：行12表头，行13-16四状态，行17合计
put(ws_cls, 11, 1, "终局状态分布（闭合校验基准）", bold=True)
for ccol, h in enumerate(["终局状态", "异常件数", "异常货值合计元", "时效损耗天数合计",
                          "时效损耗金额合计元"], 1):
    put(ws_cls, 12, ccol, h, bold=True, fill=HDR_FILL)
status_row_map = {}
for si, (scode, sname) in enumerate(STATUSES):
    rr = 13 + si
    status_row_map[scode] = rr
    a = status_agg[scode]
    vals = [
        sname,
        (f'=COUNTIF({R("P")},A{rr})', a["count"]),
        (f'=SUMIFS({R("I")},{R("P")},A{rr})', a["value"]),
        (f'=SUMIFS({R("R")},{R("P")},A{rr})', a["days"]),
        (f'=SUMIFS({R("S")},{R("P")},A{rr})', a["amount"]),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cls, rr, col, val, fmt=fmts.get(col))
put(ws_cls, 17, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
    (None, "", None),
    ("=SUM(B13:B16)", TOTAL_N, INT_FMT),
    ("=SUM(C13:C16)", TOTAL_VALUE, NUM2_FMT),
    ("=SUM(D13:D16)", TOTAL_DAYS, INT_FMT),
    ("=SUM(E13:E16)", TOTAL_AMOUNT, NUM2_FMT),
], 1):
    if f:
        put(ws_cls, 17, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cls, 17, col, "", bold=True)
# 主校验表：行4-8五项指标
metrics = [
    ("异常件数", "count"),
    ("异常货值合计元", "value"),
    ("时效损耗天数合计", "days"),
    ("时效损耗金额合计元", "amount"),
    ("未闭合件数", "open"),
]
# 各层取值公式（列B..H）与缓存
level_specs = {
    "count": dict(
        det=f"=COUNTA({R('A')})",
        sto=f"=SUM({STO}!$F${S_FIRST}:${S_LAST})",
        pat=f"=SUM({PAT}!$C${P_FIRST}:${P_LAST})",
        fail=f"=SUM({FAIL}!$C${F_FIRST}:${F_LAST})",
        cat=f"=SUM({CAT}!$E${C_FIRST}:${C_LAST})",
        cross=f"=SUM({CROSS}!$G${X_FIRST}:${X_LAST})",
        stat="=B17"),
    "value": dict(
        det=f"=SUM({R('I')})",
        sto=f"=SUM({STO}!$I${S_FIRST}:${S_LAST})",
        pat=f"=SUM({PAT}!$F${P_FIRST}:${P_LAST})",
        fail=f"=SUM({FAIL}!$F${F_FIRST}:${F_LAST})",
        cat=f"=SUM({CAT}!$H${C_FIRST}:${C_LAST})",
        cross=f"=SUM({CROSS}!$J${X_FIRST}:${X_LAST})",
        stat="=C17"),
    "days": dict(
        det=f"=SUM({R('R')})",
        sto=f"=SUM({STO}!$J${S_FIRST}:${S_LAST})",
        pat=f"=SUM({PAT}!$G${P_FIRST}:${P_LAST})",
        fail=f"=SUM({FAIL}!$G${F_FIRST}:${F_LAST})",
        cat=f"=SUM({CAT}!$I${C_FIRST}:${C_LAST})",
        cross=f"=SUM({CROSS}!$K${X_FIRST}:${X_LAST})",
        stat="=D17"),
    "amount": dict(
        det=f"=SUM({R('S')})",
        sto=f"=SUM({STO}!$K${S_FIRST}:${S_LAST})",
        pat=f"=SUM({PAT}!$H${P_FIRST}:${P_LAST})",
        fail=f"=SUM({FAIL}!$H${F_FIRST}:${F_LAST})",
        cat=f"=SUM({CAT}!$J${C_FIRST}:${C_LAST})",
        cross=f"=SUM({CROSS}!$L${X_FIRST}:${X_LAST})",
        stat="=E17"),
    "open": dict(
        det=f'=COUNTIF({R("P")},"处理中")',
        sto=f"=SUM({STO}!$G${S_FIRST}:${S_LAST})",
        pat=f"=SUM({PAT}!$D${P_FIRST}:${P_LAST})",
        fail=f"=SUM({FAIL}!$D${F_FIRST}:${F_LAST})",
        cat=f"=SUM({CAT}!$F${C_FIRST}:${C_LAST})",
        cross=f"=SUM({CROSS}!$H${X_FIRST}:${X_LAST})",
        stat=f"=B{status_row_map['OPEN']}"),
}
metric_cache = {"count": TOTAL_N, "value": TOTAL_VALUE, "days": TOTAL_DAYS,
                "amount": TOTAL_AMOUNT, "open": TOTAL_OPEN}
metric_fmt = {"count": INT_FMT, "value": NUM2_FMT, "days": INT_FMT,
              "amount": NUM2_FMT, "open": INT_FMT}
for mi, (mname, mkey) in enumerate(metrics):
    rr = 4 + mi
    spec = level_specs[mkey]
    put(ws_cls, rr, 1, mname, bold=True)
    col = 2
    for lv in ("det", "sto", "pat", "fail", "cat", "cross", "stat"):
        f = spec[lv]
        put(ws_cls, rr, col, (f, metric_cache[mkey]), fmt=metric_fmt[mkey])
        col += 1
    # 最大绝对差：计数/天数类取整比较，金额类ROUND2
    if mkey in ("value", "amount"):
        diff_f = (f"=ROUND(MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}),"
                  f"ABS(B{rr}-F{rr}),ABS(B{rr}-G{rr}),ABS(B{rr}-H{rr})),2)")
        diff_cache = 0.0
        diff_fmt = NUM2_FMT
    else:
        diff_f = (f"=MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}),"
                  f"ABS(B{rr}-F{rr}),ABS(B{rr}-G{rr}),ABS(B{rr}-H{rr}))")
        diff_cache = 0
        diff_fmt = INT_FMT
    put(ws_cls, rr, 9, (diff_f, diff_cache), fmt=diff_fmt)
    put(ws_cls, rr, 10, (f"=IF(I{rr}=0,\"闭合\",\"不闭合\")", "闭合"))
autowidth(ws_cls, [16, 12, 12, 12, 12, 12, 14, 12, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet10 二次派送追踪报告与建议 ----
ws_rep.cell(row=1, column=1,
            value=f"{ENTITY} · 末端派送异常件二次派送与改派追踪报告").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

def fail_main():
    return max(FAIL_CODES, key=lambda c: fail_agg[c]["count"])


def reason_main():
    return max(REASON_CODES, key=lambda c: reason_agg[c]["count"])


fm_, rm_ = fail_main(), reason_main()
flag_stations = [c for c in STATION_CODES if station_agg[c]["verdict"] == "时效损耗偏高网点"]
flag_cells = [k for k in cell_agg if cell_agg[k]["verdict"] == "时效损耗突出格"]
rep_lines = [
    ("一、追踪范围与口径", True),
    (f"本次追踪覆盖{ENTITY}末端派送网点{N_STATIONS}个，追踪期间{PERIOD_START}至{PERIOD_END}"
     f"（{PERIOD_DAYS}天）。异常件指首次派送失败后进入二次派送、改派或退回仓处置的包裹件，"
     f"共{TOTAL_N}件，涉及异常货值{TOTAL_VALUE}元。时效损耗天数=终局完成日-承诺送达日"
     f"（负值按0计），时效损耗金额=货值金额×时效损耗天数×0.5%/天，仅闭合件计入。", False),
    ("二、异常件总体与处置路径分布", True),
    (f"{TOTAL_N}件异常件中闭合{TOTAL_CLOSED}件、未闭合{TOTAL_OPEN}件"
     f"（未闭合率{pct6_percent(TOTAL_OPEN, TOTAL_N)}）。三路处置分布："
     f"二次派送{path_agg['REDELIVER']['count']}件（{pct6_percent(path_agg['REDELIVER']['count'], TOTAL_N)}）、"
     f"改派{path_agg['REASSIGN']['count']}件（{pct6_percent(path_agg['REASSIGN']['count'], TOTAL_N)}）、"
     f"退回仓{path_agg['RETURN_WHS']['count']}件（{pct6_percent(path_agg['RETURN_WHS']['count'], TOTAL_N)}）。"
     f"时效损耗天数合计{TOTAL_DAYS}天，时效损耗金额合计{TOTAL_AMOUNT}元，"
     f"全异常时效损耗率约{pct6_ratio(TOTAL_AMOUNT, TOTAL_VALUE) * 100:.4f}%。", False),
    ("三、首次失败原因归因", True),
    (f"首次派送失败原因分布：无人签收/联系不上{fail_agg['NOSIGN']['count']}件"
     f"（{pct6_percent(fail_agg['NOSIGN']['count'], TOTAL_N)}）、"
     f"地址不详或错误{fail_agg['ADDR']['count']}件（{pct6_percent(fail_agg['ADDR']['count'], TOTAL_N)}）、"
     f"收件人拒收{fail_agg['REFUSE']['count']}件（{pct6_percent(fail_agg['REFUSE']['count'], TOTAL_N)}）、"
     f"超区/派送盲区{fail_agg['OVERZONE']['count']}件（{pct6_percent(fail_agg['OVERZONE']['count'], TOTAL_N)}）、"
     f"其他{fail_agg['OTHER']['count']}件（{pct6_percent(fail_agg['OTHER']['count'], TOTAL_N)}）。"
     f"占比≥30%判定为主要异常来源：{FAIL_BY_CODE[fm_][1]}"
     f"（{pct6_percent(fail_agg[fm_]['count'], TOTAL_N)}）。", False),
    ("四、改派原因归因", True),
    (f"改派路径子集共{REASSIGN_N}件。改派原因分布："
     f"原网点派送量超负荷{reason_agg['LOAD']['count']}件"
     f"（{pct6_percent(reason_agg['LOAD']['count'], REASSIGN_N)}）、"
     f"原快递员拒派/服务差{reason_agg['COURIER']['count']}件"
     f"（{pct6_percent(reason_agg['COURIER']['count'], REASSIGN_N)}）、"
     f"地址需二次核实{reason_agg['VERIFY']['count']}件"
     f"（{pct6_percent(reason_agg['VERIFY']['count'], REASSIGN_N)}）、"
     f"时效等级升级改派{reason_agg['TIER']['count']}件"
     f"（{pct6_percent(reason_agg['TIER']['count'], REASSIGN_N)}）、"
     f"其他改派原因{reason_agg['OTHER']['count']}件"
     f"（{pct6_percent(reason_agg['OTHER']['count'], REASSIGN_N)}）。"
     f"占比≥30%判定为主要改派原因：{REASON_BY_CODE[rm_][1]}"
     f"（{pct6_percent(reason_agg[rm_]['count'], REASSIGN_N)}）。", False),
    ("五、网点时效损耗测算", True),
    (f"{N_STATIONS}个网点平均损耗天数区间"
     f"{min(station_agg[c]['avg_days'] for c in STATION_CODES)}~"
     f"{max(station_agg[c]['avg_days'] for c in STATION_CODES)}天。"
     f"判定时效损耗偏高网点（平均>4.0天）：{('、'.join(STATION_BY_CODE[c][1] for c in flag_stations)) if flag_stations else '无'}。"
     f"{BOUNDARY_STATION}（{STATION_BY_CODE[BOUNDARY_STATION][1]}）平均损耗天数恰为4.000000天，"
     f"按恰压线低档判定为正常，作为边界校验样本。", False),
    ("六、品类与交叉格测算", True),
    (f"品类层面判定时效敏感品类（平均>4.0天）：{('、'.join(CAT_BY_CODE[c][1] for c in flagged_cats)) if flagged_cats else '无'}。"
     f"网点×品类交叉层共{N_STATIONS * N_CATS}格，判定时效损耗突出格（闭合件平均>5.0天）"
     f"{len(flag_cells)}格，需逐格定位仓配与末端派送环节。", False),
    ("七、终局状态闭合校验", True),
    (f"七级归集口径（明细/网点/处置路径/失败类型/品类/网点×品类/终局状态）"
     f"对异常件数、异常货值、时效损耗天数、时效损耗金额、未闭合件数五项指标"
     f"全部闭合，最大绝对差=0。处置路径与终局状态一致性校验通过："
     f"退回仓件终局状态∈{{退回仓入库,取消关闭}}，改派/二次派送件终局状态"
     f"∈{{妥投签收,退回仓入库,取消关闭}}。", False),
    ("八、未闭合件跟进", True),
    (f"未闭合{TOTAL_OPEN}件处理中异常件须逐件列明并限期闭合："
     + "；".join(f"{r['rid']}（{r['station_name']}·{r['cat_name']}·{r['path_name']}）"
                for r in ALL_RECORDS if r["status"] == "OPEN")
     + "。未闭合件不计时效损耗天数/金额，但计入未闭合件数并纳入闭合校验。", False),
    ("九、结论与整改建议", True),
    ("1. 时效损耗核算：全异常时效损耗率已计入派送质量报表，建议按网点/品类维度纳入"
     "末端时效赔付复盘；2. 改派归因：主要改派原因为原网点派送量超负荷，建议优化"
     "派送资源配置与改派触发时点；3. 主要异常来源集中于无人签收/联系不上，"
     "建议强化签收引导（电话/短信/时段预约）；4. 时效敏感品类（喂养/寝居类）"
     "优先保障时效与包装强化；5. 未闭合件建立每日跟进清单，闭合后补充损耗核算。", False),
]
rr = 3
for text, is_head in rep_lines:
    cell = ws_rep.cell(row=rr, column=1, value=text)
    if is_head:
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
    else:
        cell.font = Font(size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws_rep.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
    ws_rep.row_dimensions[rr].height = 30 if is_head else 64
    rr += 1
autowidth(ws_rep, [10, 120])
print("report sheet done")

# ---- Sheet1 追踪结论总览（最后写，公式引用各归集表） ----
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 末端派送异常件二次派送与改派追踪结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
for ccol, h in enumerate(["指标项", "数值", "口径/说明"], 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sum.row_dimensions[3].height = 24
DET_A = f"{DET}!$A${D_FIRST}:${D_LAST}"
DET_P = f"{DET}!$P${D_FIRST}:${D_LAST}"
DET_M = f"{DET}!$M${D_FIRST}:${D_LAST}"
DET_I = f"{DET}!$I${D_FIRST}:${D_LAST}"
DET_R = f"{DET}!$R${D_FIRST}:${D_LAST}"
DET_S = f"{DET}!$S${D_FIRST}:${D_LAST}"
STO_A = f"{STO}!$A${S_FIRST}:${S_LAST}"
STO_D = f"{STO}!$D${S_FIRST}:${S_LAST}"
STO_E = f"{STO}!$E${S_FIRST}:${S_LAST}"
tot_q_pop = sum(POP_CELLS[k]["qty"] for k in POP_CELLS)
tot_v_pop = q2(sum(POP_CELLS[k]["value"] for k in POP_CELLS))
flag_cells_n = len(flag_cells)
flagged_cats_l = flagged_cats
flag_stations_l = flag_stations
fmain_name = FAIL_BY_CODE[fm_][1]
rmain_name = REASON_BY_CODE[rm_][1]

sum_rows = [
    ("追踪主体", LEGAL_ENTITY, None, "末端派送异常件二次派送与改派追踪"),
    ("追踪期间", f"{PERIOD_START} 至 {PERIOD_END}（{PERIOD_DAYS}天）", None, "首次派送日口径"),
    ("末端派送网点数（个）", (f"=COUNTA({STO_A})", N_STATIONS), INT_FMT, "网点时效损耗测算表"),
    ("本期派送件量合计（件）", (f"=SUM({STO_D})", tot_q_pop), INT_FMT, "网点×品类派送运营台账口径"),
    ("本期派送货值合计（元）", (f"=SUM({STO_E})", tot_v_pop), NUM2_FMT, "网点×品类派送运营台账口径"),
    ("异常件数（件）", (f"=COUNTA({DET_A})", TOTAL_N), INT_FMT, "首次派送失败进入三路处置"),
    ("闭合件数（件）", (f'=COUNTIFS({DET_P},"<>处理中")', TOTAL_CLOSED), INT_FMT, "妥投签收/退回仓入库/取消关闭"),
    ("未闭合件数（件）", (f'=COUNTIF({DET_P},"处理中")', TOTAL_OPEN), INT_FMT, "处置进行中，不计损耗"),
    ("异常货值合计（元）", (f"=SUM({DET_I})", TOTAL_VALUE), NUM2_FMT, "异常件货值金额合计"),
    ("时效损耗天数合计（天）", (f"=SUM({DET_R})", TOTAL_DAYS), INT_FMT, "仅闭合件，负值按0计"),
    ("时效损耗金额合计（元）", (f"=SUM({DET_S})", TOTAL_AMOUNT), NUM2_FMT, "货值×天数×0.5%/天，ROUND_HALF_UP"),
    ("全异常时效损耗率", ("=IF(B12>0,ROUND(B14/B12,6),0)",
                          float(pct6_ratio(TOTAL_AMOUNT, TOTAL_VALUE))), NUM6_FMT,
     "时效损耗金额÷异常货值"),
    ("二次派送件数（件）", (f'=COUNTIF({DET_M},"二次派送")', path_agg["REDELIVER"]["count"]),
     INT_FMT, "处置路径=二次派送"),
    ("二次派送占比", ("=IF(B9>0,ROUND(B16/B9,6),0)",
                     float(pct6_ratio(path_agg["REDELIVER"]["count"], TOTAL_N))), NUM6_FMT,
     "二次派送件数÷异常件数"),
    ("改派件数（件）", (f'=COUNTIF({DET_M},"改派")', path_agg["REASSIGN"]["count"]),
     INT_FMT, "处置路径=改派"),
    ("改派占比", ("=IF(B9>0,ROUND(B18/B9,6),0)",
                 float(pct6_ratio(path_agg["REASSIGN"]["count"], TOTAL_N))), NUM6_FMT,
     "改派件数÷异常件数"),
    ("退回仓件数（件）", (f'=COUNTIF({DET_M},"退回仓")', path_agg["RETURN_WHS"]["count"]),
     INT_FMT, "处置路径=退回仓"),
    ("退回仓占比", ("=IF(B9>0,ROUND(B20/B9,6),0)",
                   float(pct6_ratio(path_agg["RETURN_WHS"]["count"], TOTAL_N))), NUM6_FMT,
     "退回仓件数÷异常件数"),
    ("主要异常来源",
     (f'=INDEX({FAIL}!$B${F_FIRST}:${F_LAST},MATCH("主要异常来源",{FAIL}!$K${F_FIRST}:${F_LAST},0))',
      fmain_name), None, "首次失败类型件数占比≥30%判定"),
    ("主要改派原因",
     (f'=INDEX({RSN}!$B${R_FIRST}:${R_LAST},MATCH("主要改派原因",{RSN}!$K${R_FIRST}:${R_LAST},0))',
      rmain_name), None, "改派子集内改派原因件数占比≥30%判定"),
    ("时效损耗偏高网点数（个）",
     (f'=COUNTIF({STO}!$P${S_FIRST}:${S_LAST},"时效损耗偏高网点")', len(flag_stations_l)),
     INT_FMT, "网点平均损耗天数>4.0天"),
    ("时效敏感品类数（个）",
     (f'=COUNTIF({CAT}!$O${C_FIRST}:${C_LAST},"时效敏感品类")', len(flagged_cats_l)),
     INT_FMT, "品类平均损耗天数>4.0天"),
    ("时效损耗突出格数（格）",
     (f'=COUNTIF({CROSS}!$Q${X_FIRST}:${X_LAST},"时效损耗突出格")', flag_cells_n),
     INT_FMT, "网点×品类格闭合件平均>5.0天"),
    ("归集闭合校验最大绝对差", (f"=MAX({CLS}!$I$4:$I$8)", 0), NUM2_FMT,
     "七级口径五项指标最大层级差"),
    ("闭合校验结论", ("=IF(B27=0,\"全部闭合\",\"存在不闭合\")", "全部闭合"), None,
     "全部闭合=五项指标七级口径差异均为0"),
]
for i, (name, val, fmt, note) in enumerate(sum_rows):
    rr = 4 + i
    put(ws_sum, rr, 1, name, bold=True)
    if isinstance(val, tuple):
        f, cache = val
        put(ws_sum, rr, 2, (f, cache), fmt=fmt)
    else:
        put(ws_sum, rr, 2, val)
    put(ws_sum, rr, 3, note)
autowidth(ws_sum, [22, 40, 46])
wrap_all(ws_sum)
print("summary sheet done")

# ---- 保存 + OOXML 公式缓存注入 ----
del_path = os.path.join(DEL, "末端派送异常件二次派送与改派追踪底稿.xlsx")
expected = save_with_cache(wb, del_path)
print("deliverable saved:", del_path, "| cached formulas:", len(expected))
assert expected, "交付物未产生任何公式缓存"

# ---- 语义复核：重开文件校验结构与公式 ----
wb2 = openpyxl.load_workbook(del_path)
assert wb2.sheetnames == ["追踪结论总览", "异常件派送明细归集", "处置路径流转分析",
                          "首次失败原因归因", "改派原因归因分析", "网点时效损耗测算",
                          "品类异常结构分析", "网点品类交叉测算", "终局状态闭合校验",
                          "二次派送追踪报告与建议"], wb2.sheetnames
wsd = wb2["异常件派送明细归集"]
assert wsd.max_row >= D_LAST and wsd.max_column >= 20
# 抽查公式存在
assert str(wsd.cell(row=D_FIRST, column=18).value).startswith("=IF(Q")
assert str(wsd.cell(row=D_FIRST, column=19).value).startswith("=IF(ISNUMBER")
# OOXML 缓存值复核：确认 <v> 已写入且无错误值
import zipfile
import xml.etree.ElementTree as ET
ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
with zipfile.ZipFile(del_path) as z:
    det_xml = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
assert "<f>" in det_xml and "<v>" in det_xml
assert "#REF!" not in det_xml and "#DIV/0!" not in det_xml and "#VALUE!" not in det_xml
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": [str(PERIOD_START), str(PERIOD_END)],
    "stations": N_STATIONS,
    "cats": N_CATS,
    "records": TOTAL_N,
    "closed": TOTAL_CLOSED,
    "open": TOTAL_OPEN,
    "population_qty": int(tot_q_pop),
    "population_value": float(tot_v_pop),
    "exception_value": float(TOTAL_VALUE),
    "total_days": TOTAL_DAYS,
    "total_amount": float(TOTAL_AMOUNT),
    "paths": {c: path_agg[c]["count"] for c in PATH_CODES},
    "statuses": {c: status_agg[c]["count"] for c in STATUS_CODES},
    "reassign": REASSIGN_N,
    "fail_shares": {c: float(fail_agg[c]["count_share"]) for c in FAIL_CODES},
    "reason_shares": {c: float(reason_agg[c]["count_share"]) for c in REASON_CODES},
    "station_avgs": {c: str(station_agg[c]["avg_days"]) for c in STATION_CODES},
    "cat_avgs": {c: str(cat_agg[c]["avg_days"]) for c in CAT_CODES},
    "flagged_stations": flag_stations_l,
    "flagged_cats": flagged_cats_l,
    "flagged_cells": len(flag_cells),
    "boundary_station": BOUNDARY_STATION,
    "boundary_avg": str(BOUNDARY_AVG),
    "rounding_case": rounding_case["rid"],
    "rounding_amount": float(rounding_case["amount"]),
    "open_rids": [r["rid"] for r in ALL_RECORDS if r["status"] == "OPEN"],
    "formula_cells": len(expected),
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written")

# ---- 终局断言 ----
assert TOTAL_N == 112 and TOTAL_OPEN == OPEN_COUNT and TOTAL_CLOSED == TOTAL_N - OPEN_COUNT
assert q2(sum(a["value"] for a in station_agg.values())) == TOTAL_VALUE
assert sum(a["days"] for a in station_agg.values()) == TOTAL_DAYS
assert q2(sum(a["amount"] for a in station_agg.values())) == TOTAL_AMOUNT
assert sum(a["open_cnt"] for a in station_agg.values()) == TOTAL_OPEN
assert sum(cell_agg[k]["count"] for k in cell_agg) == TOTAL_N
assert sum(cell_agg[k]["days"] for k in cell_agg) == TOTAL_DAYS
# 路径-状态一致性
for r in ALL_RECORDS:
    allowed = PATH_BY_CODE[r["path"]][3] | {"OPEN"}   # 处理中允许任意路径
    assert r["status"] in allowed, (r["rid"], r["path"], r["status"])
    if r["path"] == "REASSIGN":
        assert r["reason"] in REASON_CODES
    else:
        assert r["reason"] == "—" and r["reason_name"] == "—"
    if r["status"] == "OPEN":
        assert r["close"] is None and r["days"] is None and r["amount"] is None
    else:
        assert r["close"] is not None and r["days"] is not None and r["amount"] is not None
        assert r["first"] <= r["action"] <= r["close"]
# 未闭合恰3件且分布在3个网点
assert len({r["station"] for r in ALL_RECORDS if r["status"] == "OPEN"}) == OPEN_COUNT
# 恰压线判定复核
assert station_agg[BOUNDARY_STATION]["avg_days"] == BOUNDARY_AVG
assert station_agg[BOUNDARY_STATION]["verdict"] == "正常"
assert set(flagged_cats) == {"FEED", "SLEEP"}
assert len(flag_cells) == 6
# 金额闭合（ROUND_HALF_UP）
assert rounding_case["amount"] == q2(rounding_case["value"] * rounding_case["days"] * RATE_DAY)
print("ALL ASSERTIONS PASSED")

# ---- 禁词扫描（全部产出 xlsx 的 XML） ----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
bad = []
for root_dir in (ATT, DEL):
    for fn in os.listdir(root_dir):
        if not fn.endswith(".xlsx"):
            continue
        p = os.path.join(root_dir, fn)
        with zipfile.ZipFile(p) as z:
            for n in z.namelist():
                if n.endswith(".xml") or n.endswith(".rels"):
                    data = z.read(n).decode("utf-8", errors="ignore")
                    for b in BANNED:
                        if b in data:
                            bad.append((fn, n, b))
assert not bad, f"禁词命中: {bad}"
print("banned-token scan clean")
print("DONE")
