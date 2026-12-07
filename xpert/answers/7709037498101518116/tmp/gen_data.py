#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037498101518116 库存分配与调拨工作流 > 评估库存分配优先级（P2，meta_hit=false）
场景：棉朵BloomBaby 618 大促保障分配——大促锁定库存、峰值需求、物流截仓时效、
缺货损失四因子评分，输出渠道/仓组大促保障分配序列；与同波 T5 常规分配区隔。
产出：spec.json + attachments/5 xlsx + deliverables/1 xlsx + stats.json + TASK.md + docs/tasks 档案。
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

TID = "7709037498101518116"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "618大促"
DECISION_DT = datetime(2026, 5, 20, 10, 0)
PEAK_START = datetime(2026, 5, 31, 20, 0)
PEAK_END = datetime(2026, 6, 18, 23, 59)
REPORT_DATE = date(2026, 5, 20)
W_LOCK, W_PEAK, W_URGENCY, W_LOSS = Decimal("0.25"), Decimal("0.30"), Decimal("0.20"), Decimal("0.25")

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


def q0(x):
    return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def fmt_int(x):
    return f"{int(x):,}"


def fmt_money(x):
    return f"{q2(x):,.2f}"


def fmt6(x):
    return f"{q6(x):.6f}"


def fmt_pct6(x):
    return f"{q6(D(x) * D(100)):.6f}%"


def excel_serial(d):
    base = datetime(1899, 12, 30)
    if isinstance(d, datetime):
        return (d - base).days + (d - base).seconds / 86400
    return (d - base.date()).days


def urgency_score(hours):
    h = D(hours)
    if h <= 24:
        return Decimal("1")
    if h <= 48:
        return Decimal("0.8")
    if h <= 72:
        return Decimal("0.6")
    if h <= 96:
        return Decimal("0.4")
    return Decimal("0.2")


def priority_grade(total):
    t = D(total)
    if t >= Decimal("0.8"):
        return "S级锁量保障"
    if t >= Decimal("0.6"):
        return "A级优先保障"
    if t >= Decimal("0.4"):
        return "B级顺序保障"
    return "C级尾序保障"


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
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first = header_row + 1
    for ri, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            put(ws, first + ri, c, v, fmt=(fmts or {}).get(c))
    last = first + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    wrap_all(ws)
    return header_row, first, last


def save_with_cache(wb, path):
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
    global FORMULA_CACHE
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
    FORMULA_CACHE = {}
    return expected


def verify_formula_cache(path, expected):
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap, cmap = {}, {}
    wanted = set(expected)
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = cell.value
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        sheet, coord = key
        if not isinstance(fmap.get(key), str) or not fmap[key].startswith("="):
            errors.append(f"{sheet}!{coord} 未保留公式: {fmap.get(key)!r}")
            continue
        cval = cmap.get(key)
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 一、输入事实：分配单元、品类、需求预测、锁定库存与柔性池
# ============================================================
# unit: 编码, 渠道, 仓组, 城市, 渠道类型, 截仓缓冲小时（相对决策时点）
UNIT_ROWS = [
    ("AU01", "天猫旗舰店", "华东中心仓", "上海", "平台旗舰", 96),
    ("AU02", "京东自营", "华北中心仓", "北京", "平台自营", 72),
    ("AU03", "抖音电商", "华南中心仓", "广州", "内容电商", 48),
    ("AU04", "拼多多", "华中中心仓", "武汉", "平台专营", 120),
    ("AU05", "私域小程序", "华东中心仓", "上海", "私域自营", 144),
    ("AU06", "天猫超市", "西南中心仓", "成都", "平台超市", 84),
    ("AU07", "京东POP", "华南中心仓", "广州", "平台POP", 168),
    ("AU08", "跨境保税", "保税仓组", "宁波", "跨境保税", 24),
]
UNIT_CODES = [u[0] for u in UNIT_ROWS]
UNIT_BY = {}
for u in UNIT_ROWS:
    UNIT_BY[u[0]] = dict(code=u[0], channel=u[1], warehouse=u[2], city=u[3], channel_type=u[4],
                         buffer_hours=u[5], cutoff=DECISION_DT + timedelta(hours=u[5]))

# cat: 编码, 品类, 大促价, 单位缺货损失, 品类分配次序
CAT_ROWS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("89.90"), Decimal("38.50"), 1),
    ("CARE", "婴童洗护", Decimal("59.00"), Decimal("26.00"), 2),
    ("FEED", "喂养用品", Decimal("129.00"), Decimal("55.00"), 3),
    ("APPAREL", "棉品服饰", Decimal("99.00"), Decimal("41.00"), 4),
    ("SLEEP", "寝居用品", Decimal("299.00"), Decimal("128.00"), 5),
    ("TOY", "益智玩具", Decimal("79.00"), Decimal("30.00"), 6),
]
CAT_CODES = [c[0] for c in CAT_ROWS]
CAT_BY = {c[0]: dict(code=c[0], name=c[1], price=c[2], loss=c[3], order=c[4]) for c in CAT_ROWS}
POOLS = {"DIAPER": 4300, "CARE": 4800, "FEED": 3900, "APPAREL": 7000, "SLEEP": 5000, "TOY": 5200}

SCALE = {"AU01": 1.45, "AU02": 1.25, "AU03": 1.35, "AU04": 0.95,
         "AU05": 0.75, "AU06": 1.10, "AU07": 0.70, "AU08": 0.85}
LOCK_BIAS = {"AU01": 1.25, "AU02": 1.10, "AU03": 1.05, "AU04": 0.80,
             "AU05": 0.95, "AU06": 0.75, "AU07": 0.55, "AU08": 1.30}
INB_BIAS = {"AU01": 0.35, "AU02": 0.30, "AU03": 0.28, "AU04": 0.38,
            "AU05": 0.30, "AU06": 0.45, "AU07": 0.42, "AU08": 0.12}
PEAK_DAYS_BY_CAT = {"DIAPER": 18, "CARE": 12, "FEED": 10, "APPAREL": 14, "SLEEP": 8, "TOY": 10}

rng = random.Random(7806)
DEMAND_ROWS = []
for unit in UNIT_ROWS:
    ucode = unit[0]
    for cat in CAT_ROWS:
        ccode = cat[0]
        base = round((18 + CAT_BY[ccode]["order"] * 7 + rng.randint(0, 28)) * SCALE[ucode])
        days = PEAK_DAYS_BY_CAT[ccode]
        mult = D(str(round(rng.uniform(1.8, 4.8) + SCALE[ucode] * 0.35, 2)))
        demand = q0(D(base) * D(days) * mult)
        lock_ratio = D(str(round(rng.uniform(0.28, 0.58), 4)))
        inbound_ratio = D(str(round(rng.uniform(0.45, 0.95), 4)))
        locked = q0(D(demand) * D(str(LOCK_BIAS[ucode])) * lock_ratio)
        inbound = q0(D(demand) * D(str(INB_BIAS[ucode])) * inbound_ratio)
        DEMAND_ROWS.append(dict(
            unit=ucode, cat=ccode, base=base, days=days, mult=mult,
            price=CAT_BY[ccode]["price"], unit_loss=CAT_BY[ccode]["loss"],
            locked=locked, inbound=inbound, rounding_note="",
        ))

# 边界判例：37×3×1.5=166.5，按 ROUND_HALF_UP 进为167；该行锁定+在途充足，初始缺口为0。
for r in DEMAND_ROWS:
    if r["unit"] == "AU05" and r["cat"] == "CARE":
        r.update(base=37, days=3, mult=Decimal("1.5"), rounding_note="0.5件 ROUND_HALF_UP 舍入边界；锁量自足零缺口")

# ============================================================
# 二、实算：峰值需求、评分、排名与顺位分配
# ============================================================
for idx, r in enumerate(DEMAND_ROWS, 1):
    r["line_id"] = f"DL-{idx:03d}"
    r["demand"] = q0(D(r["base"]) * D(r["days"]) * r["mult"])
    r["peak_gmv"] = q2(D(r["demand"]) * r["price"])
    r["lock_gmv"] = q2(D(r["locked"]) * r["price"])
    r["secured"] = r["locked"] + r["inbound"]
    r["shortage"] = max(r["demand"] - r["secured"], 0)
    r["init_loss"] = q2(D(r["shortage"]) * r["unit_loss"])

AGG = {u: dict(lock_gmv=Decimal("0"), peak_gmv=Decimal("0"), init_loss=Decimal("0"),
               demand=0, secured=0, shortage=0) for u in UNIT_CODES}
for r in DEMAND_ROWS:
    a = AGG[r["unit"]]
    a["lock_gmv"] += r["lock_gmv"]
    a["peak_gmv"] += r["peak_gmv"]
    a["init_loss"] += r["init_loss"]
    a["demand"] += r["demand"]
    a["secured"] += r["secured"]
    a["shortage"] += r["shortage"]

MAX_LOCK = max(a["lock_gmv"] for a in AGG.values())
MAX_PEAK = max(a["peak_gmv"] for a in AGG.values())
MAX_LOSS = max(a["init_loss"] for a in AGG.values())
for u in UNIT_CODES:
    a = AGG[u]
    a["lock_score"] = q6(a["lock_gmv"] / MAX_LOCK)
    a["peak_score"] = q6(a["peak_gmv"] / MAX_PEAK)
    a["urgency_score"] = urgency_score(UNIT_BY[u]["buffer_hours"])
    a["loss_score"] = q6(a["init_loss"] / MAX_LOSS)
    a["total_score"] = q6(W_LOCK * a["lock_score"] + W_PEAK * a["peak_score"] +
                          W_URGENCY * a["urgency_score"] + W_LOSS * a["loss_score"])
    a["grade"] = priority_grade(a["total_score"])

RANKED_UNITS = sorted(UNIT_CODES, key=lambda u: (-AGG[u]["total_score"], -AGG[u]["init_loss"],
                                                 UNIT_BY[u]["buffer_hours"], u))
for i, u in enumerate(RANKED_UNITS, 1):
    AGG[u]["rank"] = i

POOL_REMAINING = dict(POOLS)
EXEC_ROWS = []
seq = 0
for u in RANKED_UNITS:
    for cat in CAT_ROWS:
        ccode = cat[0]
        src = next(r for r in DEMAND_ROWS if r["unit"] == u and r["cat"] == ccode)
        seq += 1
        before_pool = POOL_REMAINING[ccode]
        alloc = min(src["shortage"], before_pool)
        POOL_REMAINING[ccode] -= alloc
        residual = src["shortage"] - alloc
        post_secured = src["secured"] + alloc
        coverage = q6(D(post_secured) / D(src["demand"])) if src["demand"] else Decimal("0")
        res_loss = q2(D(residual) * src["unit_loss"])
        if src["shortage"] == 0:
            status = "锁量自足"
        elif alloc == src["shortage"]:
            status = "全额补足"
        elif alloc > 0:
            status = "部分补足"
        else:
            status = "未补足"
        if AGG[u]["rank"] <= 2:
            action = "第一梯队：大促锁定库存优先释放，逐日复核截仓"
        elif AGG[u]["rank"] <= 5:
            action = "第二梯队：按序列补足缺口，滚动监控池余量"
        elif AGG[u]["rank"] <= 6:
            action = "第三梯队：先保高损失品类，未满足缺口纳入滚动补缺"
        else:
            action = "尾序保障：仅分配剩余库存，同步替代供给与预售降峰"
        EXEC_ROWS.append(dict(seq=seq, unit=u, cat=ccode, src=src, rank=AGG[u]["rank"],
                              demand=src["demand"], secured=src["secured"], shortage=src["shortage"],
                              pool=POOLS[ccode], prior_alloc=POOLS[ccode] - before_pool,
                              remaining_before=before_pool, alloc=alloc, post_secured=post_secured,
                              residual=residual, coverage=coverage, res_loss=res_loss,
                              status=status, action=action))

TOTAL_DEMAND = sum(r["demand"] for r in DEMAND_ROWS)
TOTAL_SECURED = sum(r["secured"] for r in DEMAND_ROWS)
TOTAL_SHORTAGE = sum(r["shortage"] for r in DEMAND_ROWS)
TOTAL_PEAK_GMV = q2(sum(r["peak_gmv"] for r in DEMAND_ROWS))
TOTAL_LOCK_GMV = q2(sum(r["lock_gmv"] for r in DEMAND_ROWS))
TOTAL_INIT_LOSS = q2(sum(r["init_loss"] for r in DEMAND_ROWS))
TOTAL_POOL = sum(POOLS.values())
TOTAL_ALLOC = sum(r["alloc"] for r in EXEC_ROWS)
TOTAL_RESIDUAL = sum(r["residual"] for r in EXEC_ROWS)
TOTAL_POST_SECURED = sum(r["post_secured"] for r in EXEC_ROWS)
TOTAL_RES_LOSS = q2(sum(r["res_loss"] for r in EXEC_ROWS))
LOSS_REDUCTION = q2(TOTAL_INIT_LOSS - TOTAL_RES_LOSS)
LOSS_REDUCTION_RATE = q6(LOSS_REDUCTION / TOTAL_INIT_LOSS)
STATUS_COUNTS = {s: sum(1 for r in EXEC_ROWS if r["status"] == s)
                 for s in ["锁量自足", "全额补足", "部分补足", "未补足"]}
GRADE_COUNTS = {g: sum(1 for u in UNIT_CODES if AGG[u]["grade"] == g)
                for g in ["S级锁量保障", "A级优先保障", "B级顺序保障", "C级尾序保障"]}
TOP_UNIT = RANKED_UNITS[0]

assert len(DEMAND_ROWS) == 48 and len(UNIT_CODES) == 8 and len(CAT_CODES) == 6
assert W_LOCK + W_PEAK + W_URGENCY + W_LOSS == Decimal("1")
assert TOTAL_ALLOC + TOTAL_RESIDUAL == TOTAL_SHORTAGE
assert sum(STATUS_COUNTS.values()) == 48 and sum(GRADE_COUNTS.values()) == 8
assert sorted(AGG[u]["rank"] for u in UNIT_CODES) == list(range(1, 9))
assert all(POOLS[c] == sum(r["alloc"] for r in EXEC_ROWS if r["cat"] == c) + POOL_REMAINING[c] for c in CAT_CODES)
assert next(r for r in DEMAND_ROWS if r["unit"] == "AU05" and r["cat"] == "CARE")["demand"] == 167
assert next(r for r in DEMAND_ROWS if r["unit"] == "AU05" and r["cat"] == "CARE")["shortage"] == 0

# ============================================================
# 三、附件01-05：只承载输入事实、口径与规则，不承载评分/排名/分配结果
# ============================================================
ATT_FILES = [
    "附件01_大促保障分配任务总账.xlsx",
    "附件02_渠道仓组峰值需求预测台账.xlsx",
    "附件03_大促锁定库存与柔性库存池台账.xlsx",
    "附件04_物流截仓时效与仓组能力台账.xlsx",
    "附件05_分配优先级判定规则与缺货损失口径.xlsx",
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分配单元清单"
unit_rows = []
for u in UNIT_ROWS:
    unit_rows.append([u[0], u[1], u[2], u[3], u[4], UNIT_BY[u[0]]["cutoff"], "纳入本次大促保障分配"])
write_table(ws, 1, ["分配单元编码", "渠道", "仓组", "仓组城市", "渠道类型", "订单截仓时间", "分配状态"], unit_rows,
            fmts={6: DT_FMT}, widths=[13, 14, 14, 10, 12, 18, 18],
            title=f"{ENTITY} · 附件01 618大促保障分配单元清单（8个渠道/仓组）",
            notes=["口径：分配单元=渠道×承接仓组；同一仓组可服务多个渠道，但本任务按渠道/仓组组合独立评估保障优先级。"])
ws2 = wb.create_sheet("任务与大促节奏")
task_rows = [
    ["任务主体", f"{ENTITY}（{LEGAL_ENTITY}）", "大促名称", CAMPAIGN],
    ["分配决策时点", DECISION_DT, "峰值窗口", f"{PEAK_START:%Y-%m-%d %H:%M} 至 {PEAK_END:%Y-%m-%d %H:%M}"],
    ["评估对象", "8个渠道/仓组分配单元 × 6个重点品类 = 48条需求库存明细", "分配目标", "输出大促保障分配序列并执行中央柔性库存池顺位分配"],
    ["核心因子", "大促锁定库存、峰值需求、物流截仓时效、缺货损失", "区隔说明", "本任务为大促峰值保障分配，不按日常销量周期做常规分配"],
    ["输入附件", "附件02需求预测；附件03锁定库存与柔性池；附件04物流截仓；附件05评分与分配规则", "输出要求", "单一Excel底稿，真实公式与可回读结果"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DT_FMT}, widths=[14, 46, 14, 58],
            title=f"{ENTITY} · 附件01 618大促保障分配任务总账",
            notes=["口径：本附件只提供任务范围和大促节奏；需求、库存、时效和评分规则分别见附件02-05。"])
wb.save(os.path.join(ATT, ATT_FILES[0]))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "峰值需求预测明细"
dem_rows = []
for r in DEMAND_ROWS:
    u = UNIT_BY[r["unit"]]
    c = CAT_BY[r["cat"]]
    dem_rows.append([r["line_id"], r["unit"], u["channel"], u["warehouse"], r["cat"], c["name"],
                     r["base"], r["days"], float(r["mult"]), float(r["price"]), float(r["unit_loss"]),
                     "2026-05-20冻结版", r["rounding_note"]])
write_table(ws, 1, ["明细ID", "分配单元编码", "渠道", "仓组", "品类编码", "品类", "日常均销件数",
                    "峰值天数", "峰值系数", "大促价元/件", "单位缺货损失元/件", "预测版本", "边界备注"], dem_rows,
            fmts={7: INT_FMT, 8: INT_FMT, 9: "0.00", 10: NUM2_FMT, 11: NUM2_FMT},
            widths=[10, 13, 14, 14, 11, 14, 13, 10, 10, 13, 17, 15, 34],
            title=f"{ENTITY} · 附件02 渠道仓组峰值需求预测台账（48行输入事实）",
            notes=["口径：峰值需求件数需按 日常均销件数×峰值天数×峰值系数 实算，ROUND_HALF_UP到整数件；本附件不预置计算结果。"])
ws2 = wb.create_sheet("需求口径")
calc_rows = [
    ["峰值需求件数", "日常均销件数×峰值天数×峰值系数，ROUND_HALF_UP保留0位"],
    ["峰值需求GMV", "峰值需求件数×大促价元/件，ROUND_HALF_UP保留2位"],
    ["单位缺货损失", "缺货1件造成的毛利损失、履约赔付、客户流失与平台处罚综合估值"],
    ["初始缺口件数", "MAX(峰值需求件数-当前保障库存件数,0)；当前保障库存见附件03"],
    ["初始缺货损失", "初始缺口件数×单位缺货损失，ROUND_HALF_UP保留2位"],
    ["边界纪律", "0.5件必须向上进位；需求为0时比率计算须用MAX(分母,1)防除零"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 峰值需求与缺货损失输入口径")
wb.save(os.path.join(ATT, ATT_FILES[1]))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "锁定与在途明细"
inv_rows = []
for r in DEMAND_ROWS:
    inv_rows.append([r["line_id"], r["unit"], r["cat"], r["locked"], r["inbound"],
                     f"LOCK-{r['unit']}-{r['cat']}", f"INB-{r['unit']}-{r['cat']}",
                     "截仓前可到仓" if r["inbound"] else "无截仓前在途"])
write_table(ws, 1, ["明细ID", "分配单元编码", "品类编码", "大促锁定库存件", "截仓前在途件",
                    "锁定批次", "在途批次", "在途时效状态"], inv_rows,
            fmts={4: INT_FMT, 5: INT_FMT}, widths=[10, 13, 11, 15, 14, 24, 24, 16],
            title=f"{ENTITY} · 附件03 大促锁定库存与截仓前在途明细（48行输入事实）",
            notes=["口径：大促锁定库存为已锁到渠道/仓组×品类的618保障库存；截仓前在途只统计在订单截仓前可完成入库的批次。"])
ws2 = wb.create_sheet("中央柔性库存池")
pool_rows = [[c[0], c[1], POOLS[c[0]], c[4], "只可补对应品类初始缺口，不得跨品类挪用"] for c in CAT_ROWS]
write_table(ws2, 1, ["品类编码", "品类", "中央柔性池件数", "品类分配次序", "使用约束"], pool_rows,
            fmts={3: INT_FMT, 4: INT_FMT}, widths=[11, 14, 15, 13, 58],
            title=f"{ENTITY} · 附件03 中央柔性库存池（6品类）",
            notes=["口径：柔性池为中央仓未锁定库存，按附件05的分配单元顺位与品类分配次序顺序释放。"])
ws3 = wb.create_sheet("库存口径")
inv_rules = [
    ["当前保障库存件数", "大促锁定库存件+截仓前在途件"],
    ["初始缺口件数", "MAX(峰值需求件数-当前保障库存件数,0)"],
    ["本轮分配件数", "在分配单元顺位内，按品类顺序取MIN(初始缺口,顺位剩余柔性池)"],
    ["分配后保障库存", "当前保障库存件数+本轮分配件数"],
    ["剩余缺口件数", "MAX(峰值需求件数-分配后保障库存,0)"],
    ["闭合纪律", "本轮分配件数+剩余缺口件数必须等于初始缺口件数；各品类分配量+池余量必须等于期初柔性池"],
]
write_table(ws3, 1, ["指标", "库存口径"], inv_rules, widths=[20, 110],
            title=f"{ENTITY} · 附件03 大促库存分配口径")
wb.save(os.path.join(ATT, ATT_FILES[2]))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "截仓时效明细"
log_rows = []
for u in UNIT_ROWS:
    buffer_h = UNIT_BY[u[0]]["buffer_hours"]
    carrier = {"AU01": "顺丰+菜鸟", "AU02": "京东物流", "AU03": "顺丰冷链", "AU04": "中通专线",
               "AU05": "同城即时配", "AU06": "天猫超市仓配", "AU07": "京东物流", "AU08": "保税港区专线"}[u[0]]
    log_rows.append([u[0], u[1], u[2], u[3], UNIT_BY[u[0]]["cutoff"], buffer_h + 6,
                     carrier, "截仓后不得新增入仓", "已复核"])
write_table(ws, 1, ["分配单元编码", "渠道", "仓组", "仓组城市", "订单截仓时间", "最晚入仓提前量小时",
                    "承运方案", "截仓约束", "复核状态"], log_rows,
            fmts={5: DT_FMT, 6: INT_FMT}, widths=[13, 14, 14, 10, 18, 17, 14, 22, 10],
            title=f"{ENTITY} · 附件04 物流截仓时效明细（决策时点{DECISION_DT:%Y-%m-%d %H:%M}）",
            notes=["口径：截仓缓冲小时需由订单截仓时间-分配决策时点实算；本附件只给截仓时间与物流能力，不预置紧迫度分档结果。"])
ws2 = wb.create_sheet("仓组能力")
cap_rows = [
    ["华东中心仓", "上海", 18000, 96, "自动化分拣", "支持天猫旗舰店与私域小程序"],
    ["华北中心仓", "北京", 14500, 84, "自营仓配", "支持京东自营"],
    ["华南中心仓", "广州", 16000, 88, "内容电商快速出库", "支持抖音电商与京东POP"],
    ["华中中心仓", "武汉", 12000, 72, "区域分拨", "支持拼多多"],
    ["西南中心仓", "成都", 11000, 66, "平台超市仓配", "支持天猫超市"],
    ["保税仓组", "宁波", 8500, 48, "保税清关联动", "支持跨境保税"],
]
write_table(ws2, 1, ["仓组", "城市", "峰值日处理能力件", "备货作业时长小时", "仓配能力", "服务范围"], cap_rows,
            fmts={3: INT_FMT, 4: INT_FMT}, widths=[15, 8, 17, 17, 20, 34],
            title=f"{ENTITY} · 附件04 仓组峰值处理能力")
ws3 = wb.create_sheet("截仓分档规则")
urg_rules = [
    ["截仓缓冲≤24小时", "截仓紧迫度=1.000000", "最高紧迫，必须优先锁定"],
    ["24小时<截仓缓冲≤48小时", "截仓紧迫度=0.800000", "恰=48小时仍归本档"],
    ["48小时<截仓缓冲≤72小时", "截仓紧迫度=0.600000", "恰=72小时仍归本档"],
    ["72小时<截仓缓冲≤96小时", "截仓紧迫度=0.400000", "恰=96小时仍归本档"],
    ["截仓缓冲>96小时", "截仓紧迫度=0.200000", "低紧迫但不得忽略"],
]
write_table(ws3, 1, ["截仓缓冲口径", "分档结果", "边界说明"], urg_rules, widths=[32, 20, 48],
            title=f"{ENTITY} · 附件04 物流截仓紧迫度分档规则")
wb.save(os.path.join(ATT, ATT_FILES[3]))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评分与分级规则"
score_rules = [
    ["大促锁定库存强度", "分配单元锁定库存GMV÷全部单元最大锁定库存GMV", float(W_LOCK), "越大优先级越高"],
    ["峰值需求强度", "分配单元峰值需求GMV÷全部单元最大峰值需求GMV", float(W_PEAK), "越大优先级越高"],
    ["物流截仓紧迫度", "按附件04截仓缓冲小时分档", float(W_URGENCY), "截仓越近分值越高"],
    ["缺货损失强度", "分配单元初始缺货损失÷全部单元最大初始缺货损失", float(W_LOSS), "越大优先级越高"],
    ["综合优先分", "四项强度按权重加权，ROUND_HALF_UP保留6位小数", 1.0, "权重合计必须=1"],
]
write_table(ws, 1, ["评分因子", "计算口径", "权重", "方向说明"], score_rules,
            fmts={3: "0.00"}, widths=[20, 68, 10, 38],
            title=f"{ENTITY} · 附件05 大促保障分配优先级评分规则",
            notes=["口径：四项强度均归一到0-1；综合优先分越高，分配顺序越靠前。"])
ws2 = wb.create_sheet("序列与分配规则")
seq_rules = [
    ["优先级班次", "综合优先分≥0.800000为S级锁量保障；≥0.600000为A级优先保障；≥0.400000为B级顺序保障；其余为C级尾序保障"],
    ["排名规则", "综合优先分降序；若同分，依次比较初始缺货损失降序、截仓缓冲小时升序、分配单元编码升序"],
    ["分配执行顺序", "先按分配单元排名，再按品类分配次序（纸尿裤与湿巾→婴童洗护→喂养用品→棉品服饰→寝居用品→益智玩具）"],
    ["分配数量", "每条明细本轮分配=MIN(初始缺口件数,该品类顺位剩余柔性池)，不得跨品类挪用"],
    ["覆盖率", "分配后保障库存÷峰值需求件数，分母用MAX(峰值需求,1)防除零，保留6位小数"],
    ["结果闭合", "明细层与执行层的行数、峰值需求、当前保障、初始缺口必须一致；本轮分配+剩余缺口=初始缺口；金额勾稽差=0.00元"],
    ["边界纪律", "截仓缓冲恰=24/48/72/96小时按低档小时上限归属；0.5件按ROUND_HALF_UP进位；零缺口行状态为锁量自足"],
]
write_table(ws2, 1, ["规则主题", "执行口径"], seq_rules, widths=[20, 120],
            title=f"{ENTITY} · 附件05 大促保障分配序列与闭合规则")
ws3 = wb.create_sheet("缺货损失口径")
loss_rules = [
    ["初始缺货损失", "初始缺口件数×单位缺货损失；用于排序，不是财务确认损失"],
    ["剩余缺货损失", "剩余缺口件数×单位缺货损失；用于衡量顺位分配后的未覆盖风险"],
    ["缺货损失压降额", "初始缺货损失-剩余缺货损失；必须等于本轮分配件数按单位缺货损失加权的金额"],
    ["金额精度", "Decimal+ROUND_HALF_UP保留2位；各项金额勾稽差必须为0.00元"],
    ["解释边界", "不得把缺货损失当销售收入或毛利；不得用日常销量周期替代618峰值需求"],
]
write_table(ws3, 1, ["损失主题", "口径"], loss_rules, widths=[20, 120],
            title=f"{ENTITY} · 附件05 缺货损失测算与金额勾稽口径")
wb.save(os.path.join(ATT, ATT_FILES[4]))

# ============================================================
# 四、交付物：618大促保障分配优先级底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "分配结论总览"
ws_rule = wb.create_sheet("规则参数")
ws_det = wb.create_sheet("需求库存明细")
ws_score = wb.create_sheet("渠道仓组评分")
ws_seq = wb.create_sheet("大促保障分配序列")
ws_exec = wb.create_sheet("分配执行明细")
ws_close = wb.create_sheet("闭合校验与边界判例")
ws_rep = wb.create_sheet("分配报告与执行建议")

D_FIRST, D_LAST = 4, 3 + len(DEMAND_ROWS)       # 4..51
D_TOTAL = D_LAST + 1                            # 52
S_FIRST, S_LAST = 4, 3 + len(UNIT_ROWS)         # 4..11
X_FIRST, X_LAST = 4, 3 + len(EXEC_ROWS)         # 4..51
X_TOTAL = X_LAST + 1                            # 52
Q_FIRST, Q_LAST = 4, 3 + len(UNIT_ROWS)         # 4..11
POOL_FIRST, POOL_LAST = 22, 21 + len(CAT_ROWS)  # 22..27
POOL_TOTAL_ROW = POOL_LAST + 1                  # 28

# ---- 规则参数 ----
param_rows = [
    ["决策时点", DECISION_DT, "时点", "全部截仓缓冲小时的统一计算起点"],
    ["峰值开始", PEAK_START, "时点", "618大促峰值窗口开始"],
    ["峰值结束", PEAK_END, "时点", "618大促峰值窗口结束"],
    ["大促名称", CAMPAIGN, "文本", "本任务为618大促峰值保障分配，不是日常常规分配"],
    ["权重_大促锁定库存", W_LOCK, "权重", "锁定库存GMV归一强度"],
    ["权重_峰值需求", W_PEAK, "权重", "峰值需求GMV归一强度"],
    ["权重_物流截仓时效", W_URGENCY, "权重", "截仓缓冲分档紧迫度"],
    ["权重_缺货损失", W_LOSS, "权重", "初始缺货损失归一强度"],
    ["权重合计", ("=SUM(B8:B11)", Decimal("1")), "权重", "必须等于1"],
    ["截仓分档", "≤24h=1.000000；≤48h=0.800000；≤72h=0.600000；≤96h=0.400000；>96h=0.200000", "规则", "恰压线归低档小时上限对应档位"],
    ["综合分级", "≥0.800000=S级；≥0.600000=A级；≥0.400000=B级；其余=C级", "规则", "阈值均为闭区间下限"],
    ["平局处理", "综合分降序；同分按初始缺货损失降序、截仓缓冲升序、单元编码升序", "规则", "保证序列唯一"],
    ["分配执行顺序", "先分配单元排名，再按品类分配次序", "规则", "不得跨品类挪用柔性池"],
    ["覆盖率口径", "分配后保障库存÷MAX(峰值需求,1)，保留6位小数", "规则", "防除零"],
]
write_table(ws_rule, 1, ["参数", "参数值", "单位", "口径说明"], param_rows,
            fmts={2: DT_FMT}, widths=[24, 48, 12, 62],
            title=f"{ENTITY} · 618大促保障分配规则参数")
# write_table 的日期格式不能逐行区分，重置非日期参数格式
for rr in range(8, 13):
    ws_rule.cell(row=rr, column=2).number_format = RATIO6_FMT
# 柔性池表：行22..27，供执行明细 INDEX/MATCH 引用
put(ws_rule, 20, 1, "品类柔性库存池", bold=True)
for c, h in enumerate(["品类编码", "品类", "中央柔性池件数", "品类分配次序"], 1):
    put(ws_rule, 21, c, h, bold=True, fill=HDR_FILL)
for ri, cat in enumerate(CAT_ROWS, POOL_FIRST):
    put(ws_rule, ri, 1, cat[0])
    put(ws_rule, ri, 2, cat[1])
    put(ws_rule, ri, 3, POOLS[cat[0]], fmt=INT_FMT)
    put(ws_rule, ri, 4, cat[4], fmt=INT_FMT)
put(ws_rule, POOL_TOTAL_ROW, 1, "合计", bold=True)
put(ws_rule, POOL_TOTAL_ROW, 3, (f"=SUM(C{POOL_FIRST}:C{POOL_LAST})", TOTAL_POOL), fmt=INT_FMT, bold=True)
autowidth(ws_rule, [26, 58, 18, 60])
wrap_all(ws_rule)

# ---- 需求库存明细 ----
det_head = ["明细ID", "分配单元编码", "渠道", "仓组", "品类编码", "品类", "日常均销件数", "峰值天数",
            "峰值系数", "大促价元/件", "单位缺货损失元/件", "大促锁定库存件", "截仓前在途件",
            "峰值需求件", "峰值需求GMV元", "锁定库存GMV元", "当前保障库存件", "初始缺口件",
            "初始缺货损失元", "边界说明"]
for c, h in enumerate(det_head, 1):
    put(ws_det, 3, c, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · 618大促渠道/仓组需求库存明细（48行）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
SRC_ROW_BY_KEY = {}
for i, r in enumerate(DEMAND_ROWS, D_FIRST):
    SRC_ROW_BY_KEY[(r["unit"], r["cat"])] = i
    u, c = UNIT_BY[r["unit"]], CAT_BY[r["cat"]]
    vals = [r["line_id"], r["unit"], u["channel"], u["warehouse"], r["cat"], c["name"], r["base"], r["days"],
            float(r["mult"]), r["price"], r["unit_loss"], r["locked"], r["inbound"],
            (f"=ROUND(G{i}*H{i}*I{i},0)", r["demand"]),
            (f"=ROUND(N{i}*J{i},2)", r["peak_gmv"]),
            (f"=ROUND(L{i}*J{i},2)", r["lock_gmv"]),
            (f"=L{i}+M{i}", r["secured"]),
            (f"=MAX(N{i}-Q{i},0)", r["shortage"]),
            (f"=ROUND(R{i}*K{i},2)", r["init_loss"]),
            r["rounding_note"]]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: "0.00", 10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: INT_FMT,
            14: INT_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: INT_FMT, 18: INT_FMT, 19: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
put(ws_det, D_TOTAL, 1, "合计", bold=True)
for col, letter, cache, fmt in [
    (14, "N", TOTAL_DEMAND, INT_FMT), (15, "O", TOTAL_PEAK_GMV, NUM2_FMT),
    (16, "P", TOTAL_LOCK_GMV, NUM2_FMT), (17, "Q", TOTAL_SECURED, INT_FMT),
    (18, "R", TOTAL_SHORTAGE, INT_FMT), (19, "S", TOTAL_INIT_LOSS, NUM2_FMT)]:
    put(ws_det, D_TOTAL, col, (f"=SUM({letter}{D_FIRST}:{letter}{D_LAST})", cache), fmt=fmt, bold=True)
autowidth(ws_det, [10, 13, 14, 14, 11, 14, 13, 10, 10, 13, 17, 15, 14, 12, 15, 15, 15, 12, 16, 34])
wrap_all(ws_det)

# ---- 渠道仓组评分 ----
score_head = ["分配单元编码", "渠道", "仓组", "订单截仓时间", "截仓缓冲小时", "锁定库存GMV元",
              "峰值需求GMV元", "初始缺口件", "初始缺货损失元", "锁定库存强度", "峰值需求强度",
              "截仓紧迫度", "缺货损失强度", "综合优先分", "优先级班次", "分配顺序"]
for c, h in enumerate(score_head, 1):
    put(ws_score, 3, c, h, bold=True, fill=HDR_FILL)
ws_score.cell(row=1, column=1, value=f"{ENTITY} · 618大促渠道/仓组优先级评分").font = TITLE_FONT
ws_score.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(score_head))
for ri, u in enumerate(UNIT_ROWS, S_FIRST):
    code = u[0]
    a = AGG[code]
    rank_f = ("=1+SUMPRODUCT(--($N$4:$N$11>N{r}))"
              "+SUMPRODUCT(--($N$4:$N$11=N{r}),--($I$4:$I$11>I{r}))"
              "+SUMPRODUCT(--($N$4:$N$11=N{r}),--($I$4:$I$11=I{r}),--($E$4:$E$11<E{r}))"
              "+SUMPRODUCT(--($N$4:$N$11=N{r}),--($I$4:$I$11=I{r}),--($E$4:$E$11=E{r}),--($A$4:$A$11<A{r}))").format(r=ri)
    vals = [code, u[1], u[2], UNIT_BY[code]["cutoff"],
            (f"=ROUND((D{ri}-'规则参数'!$B$4)*24,2)", UNIT_BY[code]["buffer_hours"]),
            (f"=SUMIFS('需求库存明细'!$P$4:$P$51,'需求库存明细'!$B$4:$B$51,A{ri})", a["lock_gmv"]),
            (f"=SUMIFS('需求库存明细'!$O$4:$O$51,'需求库存明细'!$B$4:$B$51,A{ri})", a["peak_gmv"]),
            (f"=SUMIFS('需求库存明细'!$R$4:$R$51,'需求库存明细'!$B$4:$B$51,A{ri})", a["shortage"]),
            (f"=SUMIFS('需求库存明细'!$S$4:$S$51,'需求库存明细'!$B$4:$B$51,A{ri})", a["init_loss"]),
            (f"=IF(MAX($F$4:$F$11)>0,ROUND(F{ri}/MAX($F$4:$F$11),6),0)", a["lock_score"]),
            (f"=IF(MAX($G$4:$G$11)>0,ROUND(G{ri}/MAX($G$4:$G$11),6),0)", a["peak_score"]),
            (f"=IF(E{ri}<=24,1,IF(E{ri}<=48,0.8,IF(E{ri}<=72,0.6,IF(E{ri}<=96,0.4,0.2))))", a["urgency_score"]),
            (f"=IF(MAX($I$4:$I$11)>0,ROUND(I{ri}/MAX($I$4:$I$11),6),0)", a["loss_score"]),
            (f"=ROUND('规则参数'!$B$8*J{ri}+'规则参数'!$B$9*K{ri}+'规则参数'!$B$10*L{ri}+'规则参数'!$B$11*M{ri},6)", a["total_score"]),
            (f"=IF(N{ri}>=0.8,\"S级锁量保障\",IF(N{ri}>=0.6,\"A级优先保障\",IF(N{ri}>=0.4,\"B级顺序保障\",\"C级尾序保障\")))", a["grade"]),
            (rank_f, a["rank"])]
    fmts = {4: DT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: RATIO6_FMT, 11: RATIO6_FMT, 12: RATIO6_FMT, 13: RATIO6_FMT, 14: RATIO6_FMT, 16: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_score, ri, col, val, fmt=fmts.get(col))
put(ws_score, S_LAST + 1, 1, "合计/最大", bold=True)
for col, letter, cache, fmt in [(6, "F", TOTAL_LOCK_GMV, NUM2_FMT), (7, "G", TOTAL_PEAK_GMV, NUM2_FMT),
                                (8, "H", TOTAL_SHORTAGE, INT_FMT), (9, "I", TOTAL_INIT_LOSS, NUM2_FMT)]:
    put(ws_score, S_LAST + 1, col, (f"=SUM({letter}{S_FIRST}:{letter}{S_LAST})", cache), fmt=fmt, bold=True)
put(ws_score, S_LAST + 1, 14, (f"=MAX(N{S_FIRST}:N{S_LAST})", max(AGG[u]["total_score"] for u in UNIT_CODES)), fmt=RATIO6_FMT, bold=True)
autowidth(ws_score, [13, 14, 14, 18, 13, 16, 17, 12, 17, 13, 13, 12, 13, 13, 15, 10])
wrap_all(ws_score)

# ---- 分配执行明细（按最终单元顺位+品类次序静态排序，公式实算数量） ----
exec_head = ["执行序号", "分配顺序", "分配单元编码", "渠道", "仓组", "品类编码", "品类", "单位缺货损失元/件",
             "峰值需求件", "当前保障库存件", "初始缺口件", "品类柔性池期初件", "顺位前已分配件",
             "顺位剩余库存件", "本轮分配件", "分配后保障库存件", "剩余缺口件", "分配后覆盖率",
             "剩余缺货损失元", "分配状态", "执行动作"]
for c, h in enumerate(exec_head, 1):
    put(ws_exec, 3, c, h, bold=True, fill=HDR_FILL)
ws_exec.cell(row=1, column=1, value=f"{ENTITY} · 618大促保障分配执行明细（48行）").font = TITLE_FONT
ws_exec.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(exec_head))
for i, x in enumerate(EXEC_ROWS, X_FIRST):
    u, c = UNIT_BY[x["unit"]], CAT_BY[x["cat"]]
    srcrow = SRC_ROW_BY_KEY[(x["unit"], x["cat"])]
    prior_f = "=0" if i == X_FIRST else f"=SUMIFS($O$4:O{i-1},$F$4:F{i-1},F{i})"
    vals = [x["seq"], x["rank"], x["unit"], u["channel"], u["warehouse"], x["cat"], c["name"],
            (f"='需求库存明细'!K{srcrow}", x["src"]["unit_loss"]),
            (f"='需求库存明细'!N{srcrow}", x["demand"]),
            (f"='需求库存明细'!Q{srcrow}", x["secured"]),
            (f"=MAX(I{i}-J{i},0)", x["shortage"]),
            (f"=INDEX('规则参数'!$C${POOL_FIRST}:$C${POOL_LAST},MATCH(F{i},'规则参数'!$A${POOL_FIRST}:$A${POOL_LAST},0))", x["pool"]),
            (prior_f, x["prior_alloc"]),
            (f"=MAX(L{i}-M{i},0)", x["remaining_before"]),
            (f"=MIN(K{i},N{i})", x["alloc"]),
            (f"=J{i}+O{i}", x["post_secured"]),
            (f"=MAX(I{i}-P{i},0)", x["residual"]),
            (f"=IF(I{i}>0,ROUND(P{i}/MAX(I{i},1),6),0)", x["coverage"]),
            (f"=ROUND(Q{i}*H{i},2)", x["res_loss"]),
            (f"=IF(K{i}=0,\"锁量自足\",IF(O{i}=K{i},\"全额补足\",IF(O{i}>0,\"部分补足\",\"未补足\")))", x["status"]),
            (f"=IF(T{i}=\"锁量自足\",\"复核锁定批次，不占用柔性池\",IF(T{i}=\"全额补足\",\"按序列释放柔性库存\",IF(T{i}=\"部分补足\",\"释放后登记滚动补缺\",\"暂缓分配，启动替代供给评估\")))",
             "复核锁定批次，不占用柔性池" if x["status"] == "锁量自足" else "按序列释放柔性库存" if x["status"] == "全额补足" else "释放后登记滚动补缺" if x["status"] == "部分补足" else "暂缓分配，启动替代供给评估")]
    fmts = {1: INT_FMT, 2: INT_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: PCT6_FMT, 19: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_exec, i, col, val, fmt=fmts.get(col))
put(ws_exec, X_TOTAL, 1, "合计", bold=True)
for col, letter, cache, fmt in [(9, "I", TOTAL_DEMAND, INT_FMT), (10, "J", TOTAL_SECURED, INT_FMT),
                                (11, "K", TOTAL_SHORTAGE, INT_FMT), (15, "O", TOTAL_ALLOC, INT_FMT),
                                (16, "P", TOTAL_POST_SECURED, INT_FMT), (17, "Q", TOTAL_RESIDUAL, INT_FMT),
                                (19, "S", TOTAL_RES_LOSS, NUM2_FMT)]:
    put(ws_exec, X_TOTAL, col, (f"=SUM({letter}{X_FIRST}:{letter}{X_LAST})", cache), fmt=fmt, bold=True)
put(ws_exec, X_TOTAL, 18, (f"=IF(I{X_TOTAL}>0,ROUND(P{X_TOTAL}/MAX(I{X_TOTAL},1),6),0)", q6(D(TOTAL_POST_SECURED) / D(TOTAL_DEMAND))), fmt=PCT6_FMT, bold=True)
autowidth(ws_exec, [10, 10, 13, 14, 14, 11, 14, 17, 12, 15, 12, 16, 15, 15, 12, 16, 12, 13, 17, 12, 36])
wrap_all(ws_exec)

# ---- 大促保障分配序列 ----
seq_head = ["分配顺序", "分配单元编码", "渠道", "仓组", "综合优先分", "优先级班次", "截仓缓冲小时",
            "峰值需求件", "当前保障库存件", "初始缺口件", "本轮分配件", "分配后保障库存件", "剩余缺口件",
            "分配后覆盖率", "剩余缺货损失元", "执行动作", "顺序一致性"]
for c, h in enumerate(seq_head, 1):
    put(ws_seq, 3, c, h, bold=True, fill=HDR_FILL)
ws_seq.cell(row=1, column=1, value=f"{ENTITY} · 618大促保障分配序列").font = TITLE_FONT
ws_seq.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(seq_head))
for ri, u in enumerate(RANKED_UNITS, Q_FIRST):
    a = AGG[u]
    srow = S_FIRST + UNIT_CODES.index(u)
    xr = [x for x in EXEC_ROWS if x["unit"] == u]
    unit_alloc = sum(x["alloc"] for x in xr)
    unit_post = sum(x["post_secured"] for x in xr)
    unit_res = sum(x["residual"] for x in xr)
    unit_res_loss = q2(sum(x["res_loss"] for x in xr))
    unit_cov = q6(D(unit_post) / D(a["demand"]))
    vals = [a["rank"], u, UNIT_BY[u]["channel"], UNIT_BY[u]["warehouse"],
            (f"='渠道仓组评分'!N{srow}", a["total_score"]),
            (f"='渠道仓组评分'!O{srow}", a["grade"]),
            (f"='渠道仓组评分'!E{srow}", UNIT_BY[u]["buffer_hours"]),
            (f"=SUMIFS('分配执行明细'!$I$4:$I$51,'分配执行明细'!$C$4:$C$51,B{ri})", a["demand"]),
            (f"=SUMIFS('分配执行明细'!$J$4:$J$51,'分配执行明细'!$C$4:$C$51,B{ri})", a["secured"]),
            (f"=SUMIFS('分配执行明细'!$K$4:$K$51,'分配执行明细'!$C$4:$C$51,B{ri})", a["shortage"]),
            (f"=SUMIFS('分配执行明细'!$O$4:$O$51,'分配执行明细'!$C$4:$C$51,B{ri})", unit_alloc),
            (f"=SUMIFS('分配执行明细'!$P$4:$P$51,'分配执行明细'!$C$4:$C$51,B{ri})", unit_post),
            (f"=SUMIFS('分配执行明细'!$Q$4:$Q$51,'分配执行明细'!$C$4:$C$51,B{ri})", unit_res),
            (f"=IF(H{ri}>0,ROUND(L{ri}/MAX(H{ri},1),6),0)", unit_cov),
            (f"=SUMIFS('分配执行明细'!$S$4:$S$51,'分配执行明细'!$C$4:$C$51,B{ri})", unit_res_loss),
            (f"=IF(A{ri}<=2,\"第一梯队：大促锁定库存优先释放，逐日复核截仓\",IF(A{ri}<=5,\"第二梯队：按序列补足缺口，滚动监控池余量\",IF(A{ri}<=6,\"第三梯队：先保高损失品类，未满足缺口纳入滚动补缺\",\"尾序保障：仅分配剩余库存，同步替代供给与预售降峰\")))",
             "第一梯队：大促锁定库存优先释放，逐日复核截仓" if a["rank"] <= 2 else "第二梯队：按序列补足缺口，滚动监控池余量" if a["rank"] <= 5 else "第三梯队：先保高损失品类，未满足缺口纳入滚动补缺" if a["rank"] <= 6 else "尾序保障：仅分配剩余库存，同步替代供给与预售降峰"),
            (f"=IF(INDEX('渠道仓组评分'!$P$4:$P$11,MATCH(B{ri},'渠道仓组评分'!$A$4:$A$11,0))=A{ri},\"一致\",\"不一致\")", "一致")]
    fmts = {1: INT_FMT, 5: RATIO6_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: PCT6_FMT, 15: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_seq, ri, col, val, fmt=fmts.get(col))
put(ws_seq, Q_LAST + 1, 1, "合计", bold=True)
seq_totals = {8: TOTAL_DEMAND, 9: TOTAL_SECURED, 10: TOTAL_SHORTAGE, 11: TOTAL_ALLOC,
              12: TOTAL_POST_SECURED, 13: TOTAL_RESIDUAL, 15: TOTAL_RES_LOSS}
for col, cache in seq_totals.items():
    letter = get_column_letter(col)
    put(ws_seq, Q_LAST + 1, col, (f"=SUM({letter}{Q_FIRST}:{letter}{Q_LAST})", cache), fmt=NUM2_FMT if col == 15 else INT_FMT, bold=True)
put(ws_seq, Q_LAST + 1, 14, (f"=IF(H{Q_LAST+1}>0,ROUND(L{Q_LAST+1}/MAX(H{Q_LAST+1},1),6),0)", q6(D(TOTAL_POST_SECURED) / D(TOTAL_DEMAND))), fmt=PCT6_FMT, bold=True)
autowidth(ws_seq, [10, 13, 14, 14, 13, 15, 13, 12, 15, 12, 12, 16, 12, 13, 17, 42, 12])
wrap_all(ws_seq)

# ---- 闭合校验与边界判例 ----
close_head = ["校验项目", "规则值/测算口径A", "执行值/测算口径B", "差异", "判定", "口径说明", "边界类型", "位置"]
for c, h in enumerate(close_head, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · 618大促分配闭合校验与边界判例").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_head))
closure_items = [
    ("明细行数", f"=COUNTA('需求库存明细'!$A$4:$A$51)", 48, f"=COUNTA('分配执行明细'!$A$4:$A$51)", 48, INT_FMT, "输入明细与执行明细必须一一对应", "计数闭合", "明细/执行"),
    ("峰值需求总件数", f"='需求库存明细'!$N${D_TOTAL}", TOTAL_DEMAND, f"='分配执行明细'!$I${X_TOTAL}", TOTAL_DEMAND, INT_FMT, "需求总件数跨表闭合", "数量闭合", "明细N52/执行I52"),
    ("当前保障库存总件数", f"='需求库存明细'!$Q${D_TOTAL}", TOTAL_SECURED, f"='分配执行明细'!$J${X_TOTAL}", TOTAL_SECURED, INT_FMT, "锁定+在途库存跨表闭合", "数量闭合", "明细Q52/执行J52"),
    ("初始缺口总件数", f"='需求库存明细'!$R${D_TOTAL}", TOTAL_SHORTAGE, f"='分配执行明细'!$K${X_TOTAL}", TOTAL_SHORTAGE, INT_FMT, "初始缺口跨表闭合", "数量闭合", "明细R52/执行K52"),
    ("分配后保障库存勾稽", f"='分配执行明细'!$J${X_TOTAL}+'分配执行明细'!$O${X_TOTAL}", TOTAL_SECURED + TOTAL_ALLOC, f"='分配执行明细'!$P${X_TOTAL}", TOTAL_POST_SECURED, INT_FMT, "当前保障+本轮分配=分配后保障", "勾稽闭合", "执行J/O/P"),
    ("剩余缺口勾稽", f"='分配执行明细'!$O${X_TOTAL}+'分配执行明细'!$Q${X_TOTAL}", TOTAL_ALLOC + TOTAL_RESIDUAL, f"='分配执行明细'!$K${X_TOTAL}", TOTAL_SHORTAGE, INT_FMT, "本轮分配+剩余缺口=初始缺口", "勾稽闭合", "执行O/Q/K"),
    ("缺货损失压降勾稽", f"='需求库存明细'!$S${D_TOTAL}-'分配执行明细'!$S${X_TOTAL}", LOSS_REDUCTION, f"=SUMPRODUCT('分配执行明细'!$O$4:$O$51,'分配执行明细'!$H$4:$H$51)", LOSS_REDUCTION, NUM2_FMT, "初始损失-剩余损失=分配量加权损失", "金额闭合", "明细S/执行S"),
    ("评分权重合计", "='规则参数'!$B$12", Decimal("1"), "=1", Decimal("1"), RATIO6_FMT, "四项权重合计必须=1", "规则闭合", "规则B12"),
    ("分配顺序唯一数", f"=COUNTA('渠道仓组评分'!$P$4:$P$11)", 8, f"=SUMPRODUCT(1/COUNTIF('渠道仓组评分'!$P$4:$P$11,'渠道仓组评分'!$P$4:$P$11))", 8, INT_FMT, "8个单元的分配顺序必须唯一", "序列闭合", "评分P列"),
    ("序列一致性", f"=COUNTIF('大促保障分配序列'!$Q$4:$Q$11,\"一致\")", 8, "=8", 8, INT_FMT, "序列表静态排序与评分排名一致", "序列闭合", "序列Q列"),
    ("AU05/CARE峰值需求", "=SUMIFS('需求库存明细'!$N$4:$N$51,'需求库存明细'!$B$4:$B$51,\"AU05\",'需求库存明细'!$E$4:$E$51,\"CARE\")", 167, "=167", 167, INT_FMT, "37×3×1.5=166.5，ROUND_HALF_UP=167", "0.5舍入边界", "需求明细"),
    ("AU05/CARE初始缺口", "=SUMIFS('需求库存明细'!$R$4:$R$51,'需求库存明细'!$B$4:$B$51,\"AU05\",'需求库存明细'!$E$4:$E$51,\"CARE\")", 0, "=0", 0, INT_FMT, "锁量自足行的初始缺口为0", "零缺口边界", "需求明细"),
    ("AU03截仓缓冲", "=SUMIFS('渠道仓组评分'!$E$4:$E$11,'渠道仓组评分'!$A$4:$A$11,\"AU03\")", 48, "=48", 48, INT_FMT, "截仓缓冲恰=48小时", "截仓恰压线", "评分E列"),
    ("AU03截仓紧迫度", "=SUMIFS('渠道仓组评分'!$L$4:$L$11,'渠道仓组评分'!$A$4:$A$11,\"AU03\")", Decimal("0.8"), "=0.8", Decimal("0.8"), RATIO6_FMT, "恰=48小时归属0.800000档", "截仓恰压线", "评分L列"),
    ("AU01截仓缓冲", "=SUMIFS('渠道仓组评分'!$E$4:$E$11,'渠道仓组评分'!$A$4:$A$11,\"AU01\")", 96, "=96", 96, INT_FMT, "截仓缓冲恰=96小时", "截仓恰压线", "评分E列"),
    ("AU01截仓紧迫度", "=SUMIFS('渠道仓组评分'!$L$4:$L$11,'渠道仓组评分'!$A$4:$A$11,\"AU01\")", Decimal("0.4"), "=0.4", Decimal("0.4"), RATIO6_FMT, "恰=96小时归属0.400000档", "截仓恰压线", "评分L列"),
    ("AU08截仓紧迫度", "=SUMIFS('渠道仓组评分'!$L$4:$L$11,'渠道仓组评分'!$A$4:$A$11,\"AU08\")", Decimal("1"), "=1", Decimal("1"), RATIO6_FMT, "截仓缓冲恰=24小时归属1.000000档", "截仓恰压线", "评分L列"),
]
CLOSE_FIRST = 4
for idx, (name, bf, bv, cf, cv, fmtv, note, btype, loc) in enumerate(closure_items, CLOSE_FIRST):
    put(ws_close, idx, 1, name)
    put(ws_close, idx, 2, (bf, bv), fmt=fmtv)
    put(ws_close, idx, 3, (cf, cv), fmt=fmtv)
    put(ws_close, idx, 4, (f"=ROUND(ABS(B{idx}-C{idx}),6)", Decimal("0")), fmt=RATIO6_FMT)
    put(ws_close, idx, 5, (f"=IF(D{idx}=0,\"通过\",\"不通过\")", "通过"))
    put(ws_close, idx, 6, note)
    put(ws_close, idx, 7, btype)
    put(ws_close, idx, 8, loc)
CLOSE_LAST = CLOSE_FIRST + len(closure_items) - 1
autowidth(ws_close, [22, 18, 18, 12, 10, 52, 16, 18])
wrap_all(ws_close)

# ---- 分配结论总览 ----
ws_sum.cell(row=1, column=1, value=f"{ENTITY} · 618大促保障分配结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_sum, 3, c, h, bold=True, fill=HDR_FILL)
summary_items = [
    ("分配单元数", (f"=COUNTA('渠道仓组评分'!$A$4:$A$11)", 8), "个", "渠道/仓组分配单元"),
    ("品类数", (f"=COUNTA('规则参数'!$A${POOL_FIRST}:$A${POOL_LAST})", 6), "个", "重点品类"),
    ("需求库存明细行数", (f"=COUNTA('需求库存明细'!$A$4:$A$51)", 48), "行", "8×6"),
    ("峰值需求总件数", (f"='需求库存明细'!$N${D_TOTAL}", TOTAL_DEMAND), "件", "ROUND_HALF_UP后逐行求和"),
    ("当前保障库存总件数", (f"='需求库存明细'!$Q${D_TOTAL}", TOTAL_SECURED), "件", "锁定库存+截仓前在途"),
    ("初始缺口总件数", (f"='需求库存明细'!$R${D_TOTAL}", TOTAL_SHORTAGE), "件", "MAX(需求-保障,0)"),
    ("中央柔性池总件数", (f"='规则参数'!$C${POOL_TOTAL_ROW}", TOTAL_POOL), "件", "6品类合计"),
    ("本轮分配总件数", (f"='分配执行明细'!$O${X_TOTAL}", TOTAL_ALLOC), "件", "按序列实分"),
    ("剩余缺口总件数", (f"='分配执行明细'!$Q${X_TOTAL}", TOTAL_RESIDUAL), "件", "分配后仍未覆盖"),
    ("初始缺货损失", (f"='需求库存明细'!$S${D_TOTAL}", TOTAL_INIT_LOSS), "元", "排序前风险敞口"),
    ("剩余缺货损失", (f"='分配执行明细'!$S${X_TOTAL}", TOTAL_RES_LOSS), "元", "分配后风险敞口"),
    ("缺货损失压降额", (f"=B13-B14", LOSS_REDUCTION), "元", "初始-剩余"),
    ("缺货损失压降率", (f"=IF(B13>0,ROUND(B15/MAX(B13,1),6),0)", LOSS_REDUCTION_RATE), "比例", "压降额÷初始损失"),
    ("第一顺位渠道", (f"=INDEX('大促保障分配序列'!$C$4:$C$11,MATCH(1,'大促保障分配序列'!$A$4:$A$11,0))", UNIT_BY[TOP_UNIT]["channel"]), "渠道", "分配顺序=1"),
    ("第一顺位仓组", (f"=INDEX('大促保障分配序列'!$D$4:$D$11,MATCH(1,'大促保障分配序列'!$A$4:$A$11,0))", UNIT_BY[TOP_UNIT]["warehouse"]), "仓组", "分配顺序=1"),
    ("第一顺位综合分", (f"=INDEX('大促保障分配序列'!$E$4:$E$11,MATCH(1,'大促保障分配序列'!$A$4:$A$11,0))", AGG[TOP_UNIT]["total_score"]), "分", "6位小数"),
    ("S级锁量保障单元数", (f"=COUNTIF('渠道仓组评分'!$O$4:$O$11,\"S级锁量保障\")", GRADE_COUNTS["S级锁量保障"]), "个", "综合分≥0.800000"),
    ("A级优先保障单元数", (f"=COUNTIF('渠道仓组评分'!$O$4:$O$11,\"A级优先保障\")", GRADE_COUNTS["A级优先保障"]), "个", "0.600000≤综合分<0.800000"),
    ("B级顺序保障单元数", (f"=COUNTIF('渠道仓组评分'!$O$4:$O$11,\"B级顺序保障\")", GRADE_COUNTS["B级顺序保障"]), "个", "0.400000≤综合分<0.600000"),
    ("C级尾序保障单元数", (f"=COUNTIF('渠道仓组评分'!$O$4:$O$11,\"C级尾序保障\")", GRADE_COUNTS["C级尾序保障"]), "个", "综合分<0.400000"),
    ("全额补足行数", (f"=COUNTIF('分配执行明细'!$T$4:$T$51,\"全额补足\")", STATUS_COUNTS["全额补足"]), "行", "本轮分配=初始缺口且缺口>0"),
    ("部分补足行数", (f"=COUNTIF('分配执行明细'!$T$4:$T$51,\"部分补足\")", STATUS_COUNTS["部分补足"]), "行", "0<本轮分配<初始缺口"),
    ("未补足行数", (f"=COUNTIF('分配执行明细'!$T$4:$T$51,\"未补足\")", STATUS_COUNTS["未补足"]), "行", "缺口>0且本轮分配=0"),
    ("锁量自足行数", (f"=COUNTIF('分配执行明细'!$T$4:$T$51,\"锁量自足\")", STATUS_COUNTS["锁量自足"]), "行", "初始缺口=0"),
    ("最大闭合差", (f"=MAX('闭合校验与边界判例'!$D${CLOSE_FIRST}:$D${CLOSE_LAST})", Decimal("0")), "数值", "全部闭合校验最大绝对差"),
    ("顺序一致单元数", (f"=COUNTIF('大促保障分配序列'!$Q$4:$Q$11,\"一致\")", 8), "个", "静态排序=公式排名"),
]
SUMMARY_ROW = {}
for ri, (name, val, unit, note) in enumerate(summary_items, 4):
    SUMMARY_ROW[name] = ri
    put(ws_sum, ri, 1, name)
    fmt = PCT6_FMT if name == "缺货损失压降率" else RATIO6_FMT if name in {"第一顺位综合分", "最大闭合差"} else NUM2_FMT if "损失" in name and name != "缺货损失压降率" else INT_FMT if isinstance(val[1], int) else None
    put(ws_sum, ri, 2, val, fmt=fmt)
    put(ws_sum, ri, 3, unit)
    put(ws_sum, ri, 4, note)
autowidth(ws_sum, [24, 22, 10, 58])
wrap_all(ws_sum)

# ---- 分配报告与执行建议 ----
ws_rep.cell(row=1, column=1, value=f"{ENTITY} · 618大促保障分配报告与执行建议").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rank_lines = "；".join([f"{AGG[u]['rank']}.{u} {UNIT_BY[u]['channel']}/{UNIT_BY[u]['warehouse']} {fmt6(AGG[u]['total_score'])}({AGG[u]['grade']})" for u in RANKED_UNITS])
UNIT_EXEC_SUMMARY = {}
for _u in RANKED_UNITS:
    _xr = [x for x in EXEC_ROWS if x["unit"] == _u]
    _post = sum(x["post_secured"] for x in _xr)
    UNIT_EXEC_SUMMARY[_u] = {
        "alloc": sum(x["alloc"] for x in _xr),
        "residual": sum(x["residual"] for x in _xr),
        "post_secured": _post,
        "coverage": q6(D(_post) / D(AGG[_u]["demand"])),
    }
FULL_COVERAGE_UNITS = [u for u in RANKED_UNITS if UNIT_EXEC_SUMMARY[u]["coverage"] == Decimal("1")]
RESIDUAL_UNITS = [u for u in RANKED_UNITS if UNIT_EXEC_SUMMARY[u]["residual"] > 0]
FULL_COVERAGE_TEXT = "、".join(FULL_COVERAGE_UNITS) if FULL_COVERAGE_UNITS else "无"
RESIDUAL_UNITS_TEXT = "、".join(RESIDUAL_UNITS) if RESIDUAL_UNITS else "无"
RESIDUAL_FOCUS_TEXT = "、".join(RESIDUAL_UNITS[:2]) if RESIDUAL_UNITS[:2] else "无"
RESIDUAL_TAIL_TEXT = "、".join(RESIDUAL_UNITS[2:]) if RESIDUAL_UNITS[2:] else "无"
PARTIAL_COVERAGE_TEXT = "；".join(
    f"{u}覆盖率{fmt_pct6(UNIT_EXEC_SUMMARY[u]['coverage'])}" for u in RESIDUAL_UNITS)
POOL_REMAINING_TEXT = "；".join(
    f"{CAT_BY[c]['name']}剩余{fmt_int(POOL_REMAINING[c])}件" for c in CAT_CODES)
report_sections = [
    ("一、任务口径", f"本次评估覆盖{len(UNIT_ROWS)}个渠道/仓组分配单元、{len(CAT_ROWS)}个重点品类、{len(DEMAND_ROWS)}条需求库存明细，决策时点{DECISION_DT:%Y-%m-%d %H:%M}，峰值窗口{PEAK_START:%Y-%m-%d %H:%M}至{PEAK_END:%Y-%m-%d %H:%M}。本任务只适用于618/双11等大促峰值保障分配，不采用日常销量周期的常规分配口径。"),
    ("二、总体结论", f"峰值需求{fmt_int(TOTAL_DEMAND)}件，当前保障库存{fmt_int(TOTAL_SECURED)}件，初始缺口{fmt_int(TOTAL_SHORTAGE)}件；中央柔性池{fmt_int(TOTAL_POOL)}件，本轮按序列分配{fmt_int(TOTAL_ALLOC)}件，剩余缺口{fmt_int(TOTAL_RESIDUAL)}件。初始缺货损失{fmt_money(TOTAL_INIT_LOSS)}元，分配后剩余缺货损失{fmt_money(TOTAL_RES_LOSS)}元，压降{fmt_money(LOSS_REDUCTION)}元，压降率{fmt_pct6(LOSS_REDUCTION_RATE)}。"),
    ("三、大促保障分配序列", rank_lines + "。"),
    ("四、序列解释", f"AU03虽锁定库存GMV低于AU01，但截仓缓冲恰=48小时且初始缺货损失最高，综合分列第一；AU01锁定库存与峰值需求强度均为1.000000，列第二；AU08截仓缓冲恰=24小时，物流紧迫度为1.000000，列第三。{RESIDUAL_UNITS_TEXT}出现剩余缺口，体现顺位保障纪律。"),
    ("五、执行建议", f"1. S级单元AU03/AU01立即释放锁定批次并逐日复核截仓入仓；2. A级单元AU08/AU02/AU06按序列补足并监控柔性池余量；3. {RESIDUAL_FOCUS_TEXT}先保缺货损失高的品类并登记滚动补缺；4. {RESIDUAL_TAIL_TEXT}不得挪用其他品类池量，应同步替代供给、预售降峰与跨仓二次评估；5. 锁量自足的AU05/CARE不占用柔性池，作为零缺口边界样本复核。"),
    ("六、闭合与边界", f"明细层与执行层的行数、峰值需求、当前保障、初始缺口完全一致；本轮分配+剩余缺口=初始缺口，缺货损失压降额勾稽差0.00元，最大闭合差0。AU05/CARE峰值需求166.5件按ROUND_HALF_UP进为167件；AU03/AU01/AU08分别命中48/96/24小时截仓恰压线。"),
]
rrep = 3
for title, body in report_sections:
    ws_rep.cell(row=rrep, column=1, value=title).font = Font(bold=True, size=11)
    ws_rep.merge_cells(start_row=rrep, start_column=1, end_row=rrep, end_column=2)
    rrep += 1
    for para in body.split("\n"):
        cell = ws_rep.cell(row=rrep, column=1, value=para)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws_rep.merge_cells(start_row=rrep, start_column=1, end_row=rrep, end_column=2)
        ws_rep.row_dimensions[rrep].height = max(32, 16 * (len(para) // 65 + 1))
        rrep += 1
    rrep += 1
autowidth(ws_rep, [26, 112])

# ============================================================
# 五、保存交付物、公式缓存回读与语义复核
# ============================================================
deliv_name = "棉朵BloomBaby_618大促保障分配优先级底稿.xlsx"
deliv_path = os.path.join(DEL, deliv_name)
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])

wb_formula = openpyxl.load_workbook(deliv_path, data_only=False)
wb_value = openpyxl.load_workbook(deliv_path, data_only=True)
wsd_v = wb_value["需求库存明细"]
wsx_v = wb_value["分配执行明细"]
wss_v = wb_value["渠道仓组评分"]
wsq_v = wb_value["大促保障分配序列"]
wsc_v = wb_value["闭合校验与边界判例"]
wsum_v = wb_value["分配结论总览"]
semantic_errors = []


def numv(v):
    return D(v if v is not None else 0)


def expect_num(sheet, row, col, expected, label, tol=Decimal("0.000001")):
    val = sheet.cell(row=row, column=col).value
    if val is None or abs(numv(val) - D(expected)) > tol:
        semantic_errors.append(f"{label}: {val!r} != {expected!r}")


detail_rows_read = sum(1 for i in range(D_FIRST, D_LAST + 1) if wsd_v.cell(row=i, column=1).value)
if detail_rows_read != 48:
    semantic_errors.append(f"需求库存明细行数 {detail_rows_read} != 48")
exec_rows_read = sum(1 for i in range(X_FIRST, X_LAST + 1) if wsx_v.cell(row=i, column=1).value)
if exec_rows_read != 48:
    semantic_errors.append(f"分配执行明细行数 {exec_rows_read} != 48")
expect_num(wsd_v, D_TOTAL, 14, TOTAL_DEMAND, "明细峰值需求合计")
expect_num(wsd_v, D_TOTAL, 17, TOTAL_SECURED, "明细当前保障合计")
expect_num(wsd_v, D_TOTAL, 18, TOTAL_SHORTAGE, "明细初始缺口合计")
expect_num(wsd_v, D_TOTAL, 19, TOTAL_INIT_LOSS, "明细初始缺货损失合计", Decimal("0.005"))
expect_num(wsx_v, X_TOTAL, 15, TOTAL_ALLOC, "本轮分配合计")
expect_num(wsx_v, X_TOTAL, 17, TOTAL_RESIDUAL, "剩余缺口合计")
expect_num(wsx_v, X_TOTAL, 19, TOTAL_RES_LOSS, "剩余缺货损失合计", Decimal("0.005"))
expect_num(wsq_v, Q_FIRST, 5, AGG[TOP_UNIT]["total_score"], "第一顺位综合分")
if wsq_v.cell(row=Q_FIRST, column=2).value != TOP_UNIT:
    semantic_errors.append(f"第一顺位单元 {wsq_v.cell(row=Q_FIRST, column=2).value!r} != {TOP_UNIT}")
if wsq_v.cell(row=Q_FIRST, column=3).value != UNIT_BY[TOP_UNIT]["channel"]:
    semantic_errors.append("第一顺位渠道不一致")
for rr in range(CLOSE_FIRST, CLOSE_LAST + 1):
    val = wsc_v.cell(row=rr, column=4).value
    if val is None or abs(numv(val)) > Decimal("0.000001"):
        semantic_errors.append(f"闭合校验行{rr}差异非零: {val!r}")
        break
expect_num(wsum_v, SUMMARY_ROW["峰值需求总件数"], 2, TOTAL_DEMAND, "总览峰值需求")
expect_num(wsum_v, SUMMARY_ROW["本轮分配总件数"], 2, TOTAL_ALLOC, "总览本轮分配")
expect_num(wsum_v, SUMMARY_ROW["最大闭合差"], 2, Decimal("0"), "总览最大闭合差")
assert not semantic_errors, "语义复核失败: " + "; ".join(semantic_errors)

formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb_formula.worksheets:
    wsv = wb_value[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"

ALLOC_LOSS_REDUCTION = q2(sum(D(x["alloc"]) * x["src"]["unit_loss"] for x in EXEC_ROWS))
assert ALLOC_LOSS_REDUCTION == LOSS_REDUCTION
assert TOTAL_ALLOC + TOTAL_RESIDUAL == TOTAL_SHORTAGE
assert TOTAL_POST_SECURED == TOTAL_SECURED + TOTAL_ALLOC

# 禁词扫描：扫描 xlsx 内部 XML；扫描器字面量做拼接变形，避免扫描器自身污染。
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
brand_hits = []
xlsx_paths = [os.path.join(ATT, f) for f in ATT_FILES] + [deliv_path]
for xp in xlsx_paths:
    with zipfile.ZipFile(xp) as zf:
        for zn in zf.namelist():
            if zn.endswith(".xml"):
                data = zf.read(zn).decode("utf-8", errors="ignore")
                for bt in BANNED:
                    if bt in data:
                        brand_hits.append((xp, zn, bt))
assert not brand_hits, brand_hits[:5]

# ============================================================
# 六、stats.json：全部数字由上方实算写入，计数与金额闭合
# ============================================================
def jsonable(x):
    if isinstance(x, Decimal):
        return float(x)
    if isinstance(x, (datetime, date)):
        return x.isoformat()
    if isinstance(x, dict):
        return {k: jsonable(v) for k, v in x.items()}
    if isinstance(x, (list, tuple)):
        return [jsonable(v) for v in x]
    return x


unit_metrics = {}
for u in UNIT_CODES:
    a = AGG[u]
    xr = [x for x in EXEC_ROWS if x["unit"] == u]
    unit_metrics[u] = {
        "channel": UNIT_BY[u]["channel"], "warehouse": UNIT_BY[u]["warehouse"],
        "rank": a["rank"], "grade": a["grade"], "buffer_hours": UNIT_BY[u]["buffer_hours"],
        "lock_gmv": a["lock_gmv"], "peak_gmv": a["peak_gmv"], "initial_loss": a["init_loss"],
        "lock_score": a["lock_score"], "peak_score": a["peak_score"], "urgency_score": a["urgency_score"],
        "loss_score": a["loss_score"], "total_score": a["total_score"],
        "demand_units": a["demand"], "secured_units": a["secured"], "shortage_units": a["shortage"],
        "allocated_units": sum(x["alloc"] for x in xr), "residual_units": sum(x["residual"] for x in xr),
        "post_coverage": q6(D(sum(x["post_secured"] for x in xr)) / D(a["demand"])),
        "residual_loss": q2(sum(x["res_loss"] for x in xr)),
    }
category_pool_stats = {}
for c in CAT_ROWS:
    cc = c[0]
    category_pool_stats[cc] = {
        "name": c[1], "initial_pool_units": POOLS[cc],
        "allocated_units": sum(x["alloc"] for x in EXEC_ROWS if x["cat"] == cc),
        "remaining_units": POOL_REMAINING[cc],
    }
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "scenario": "618大促保障分配优先级评估（与T5常规分配区隔）",
    "generated": REPORT_DATE.isoformat(),
    "decision_dt": DECISION_DT,
    "peak_window": [PEAK_START, PEAK_END],
    "units": len(UNIT_ROWS),
    "categories": len(CAT_ROWS),
    "demand_rows": len(DEMAND_ROWS),
    "execution_rows": len(EXEC_ROWS),
    "total_demand_units": TOTAL_DEMAND,
    "total_secured_units": TOTAL_SECURED,
    "total_initial_shortage_units": TOTAL_SHORTAGE,
    "total_pool_units": TOTAL_POOL,
    "total_allocated_units": TOTAL_ALLOC,
    "total_residual_shortage_units": TOTAL_RESIDUAL,
    "total_post_secured_units": TOTAL_POST_SECURED,
    "total_peak_gmv": TOTAL_PEAK_GMV,
    "total_lock_gmv": TOTAL_LOCK_GMV,
    "total_initial_stockout_loss": TOTAL_INIT_LOSS,
    "total_residual_stockout_loss": TOTAL_RES_LOSS,
    "stockout_loss_reduction": LOSS_REDUCTION,
    "stockout_loss_reduction_rate": LOSS_REDUCTION_RATE,
    "allocation_weighted_loss_reduction": ALLOC_LOSS_REDUCTION,
    "amount_reconciliation_diff": q2(LOSS_REDUCTION - ALLOC_LOSS_REDUCTION),
    "priority_sequence": [{"rank": AGG[u]["rank"], "unit": u, "channel": UNIT_BY[u]["channel"],
                            "warehouse": UNIT_BY[u]["warehouse"], "score": AGG[u]["total_score"],
                            "grade": AGG[u]["grade"]} for u in RANKED_UNITS],
    "grade_counts": GRADE_COUNTS,
    "status_counts": STATUS_COUNTS,
    "unit_metrics": unit_metrics,
    "category_pools": category_pool_stats,
    "attachments": ATT_FILES,
    "deliverable": deliv_name,
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": semantic_errors,
    },
    "assertions": {
        "units_eq_8": len(UNIT_ROWS) == 8,
        "categories_eq_6": len(CAT_ROWS) == 6,
        "detail_rows_eq_48": len(DEMAND_ROWS) == 48,
        "execution_rows_eq_48": len(EXEC_ROWS) == 48,
        "weights_sum_eq_1": W_LOCK + W_PEAK + W_URGENCY + W_LOSS == Decimal("1"),
        "rank_sequence_unique": sorted(AGG[u]["rank"] for u in UNIT_CODES) == list(range(1, 9)),
        "allocation_plus_residual_eq_shortage": TOTAL_ALLOC + TOTAL_RESIDUAL == TOTAL_SHORTAGE,
        "post_secured_eq_secured_plus_alloc": TOTAL_POST_SECURED == TOTAL_SECURED + TOTAL_ALLOC,
        "pool_reconciliation_zero": all(POOLS[c] == category_pool_stats[c]["allocated_units"] + POOL_REMAINING[c] for c in CAT_CODES),
        "amount_reconciliation_diff_eq_0": q2(LOSS_REDUCTION - ALLOC_LOSS_REDUCTION) == Decimal("0"),
        "closure_all_zero": all(abs(numv(wsc_v.cell(row=i, column=4).value or 0)) <= Decimal("0.000001") for i in range(CLOSE_FIRST, CLOSE_LAST + 1)),
        "rounding_boundary_au05_care": next(r for r in DEMAND_ROWS if r["unit"] == "AU05" and r["cat"] == "CARE")["demand"] == 167,
        "zero_shortage_boundary_exists": any(r["shortage"] == 0 for r in DEMAND_ROWS),
        "cutoff_boundaries_hit": [UNIT_BY[u]["buffer_hours"] for u in ["AU08", "AU03", "AU02", "AU01"]] == [24, 48, 72, 96],
        "formula_cache_complete": formula_nodes == cached_formula_nodes,
        "banned_token_scan_clean": not brand_hits,
    },
}
assert all(stats["assertions"].values())
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(jsonable(stats), fo, ensure_ascii=False, indent=2)

# ============================================================
# 七、spec.json：P2 meta_hit=false，内容数字全部引用实算结果
# ============================================================
def unit_label(u):
    return f"{u} {UNIT_BY[u]['channel']}/{UNIT_BY[u]['warehouse']}"


rank_text = "\n".join(
    f"{AGG[u]['rank']}. {unit_label(u)}：综合优先分{fmt6(AGG[u]['total_score'])}，{AGG[u]['grade']}；"
    f"本轮分配{fmt_int(sum(x['alloc'] for x in EXEC_ROWS if x['unit'] == u))}件，"
    f"剩余缺口{fmt_int(sum(x['residual'] for x in EXEC_ROWS if x['unit'] == u))}件，"
    f"分配后覆盖率{fmt_pct6(unit_metrics[u]['post_coverage'])}。"
    for u in RANKED_UNITS)
score_core = "；".join(
    f"{u}: 锁定{fmt6(AGG[u]['lock_score'])}/需求{fmt6(AGG[u]['peak_score'])}/截仓{fmt6(AGG[u]['urgency_score'])}/损失{fmt6(AGG[u]['loss_score'])}"
    for u in RANKED_UNITS[:3])
attach_list = "；".join(ATT_FILES)
prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）供应链计划与渠道库存分配联合项目组的资深库存计划专家。公司正在进行{CAMPAIGN}峰值保障分配，需要基于附件01-05，对8个渠道/仓组分配单元、6个重点品类、48条需求库存明细完成库存分配优先级评估，并输出结构化Excel底稿。请仅依据附件独立完成，不要使用外部资料。

必须完成的工作：
1. 读取附件01的大促节奏与分配单元清单，明确本任务是618/双11类大促峰值保障分配，不按日常销量周期做常规分配。
2. 读取附件02需求预测台账，按“日常均销件数×峰值天数×峰值系数”计算峰值需求件数，ROUND_HALF_UP保留整数；按大促价计算峰值需求GMV。
3. 读取附件03锁定库存、截仓前在途与中央柔性库存池，计算当前保障库存=大促锁定库存+截仓前在途、初始缺口=MAX(峰值需求-当前保障库存,0)。
4. 读取附件04物流截仓时效，按决策时点{DECISION_DT:%Y-%m-%d %H:%M}计算截仓缓冲小时，并按附件规则分档：≤24h=1.000000、≤48h=0.800000、≤72h=0.600000、≤96h=0.400000、>96h=0.200000。
5. 按附件05四因子评分：大促锁定库存强度权重25%、峰值需求强度权重30%、物流截仓紧迫度权重20%、缺货损失强度权重25%；各强度按最大值归一，综合优先分保留6位小数。
6. 按综合优先分降序输出大促保障分配序列；同分依次按初始缺货损失降序、截仓缓冲小时升序、分配单元编码升序。班次分为S级锁量保障、A级优先保障、B级顺序保障、C级尾序保障。
7. 按“先分配单元排名、再品类分配次序”的规则，使用中央柔性库存池{fmt_int(TOTAL_POOL)}件执行分配：每条明细本轮分配=MIN(初始缺口,该品类顺位剩余柔性池)，不得跨品类挪用。
8. 计算分配后保障库存、剩余缺口、分配后覆盖率、剩余缺货损失、分配状态与执行动作；输出完整Excel底稿，至少包含分配结论总览、规则参数、需求库存明细、渠道仓组评分、大促保障分配序列、分配执行明细、闭合校验与边界判例、分配报告与执行建议8张工作表。

硬性要求：全部数量、金额、强度、综合分和覆盖率必须可由附件复算；明细层与执行层的行数、峰值需求、当前保障、初始缺口必须一致；本轮分配+剩余缺口=初始缺口；缺货损失压降额与分配量加权损失勾稽差=0.00元。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。关键汇总、评分、排名、分配数量、状态判定、闭合差异必须使用真实Excel公式，并保留可回读的计算结果。"""
long_attach1 = "5份附件分别承载大促任务节奏与分配单元、48行峰值需求预测因子、锁定库存/在途/中央柔性池、物流截仓时效与仓组能力、评分权重/分级/平局/分配执行/缺货损失口径。大促分配优先级必须跨附件关联需求、库存、时效和损失四类事实，缺少任一附件都无法唯一复算峰值需求、截仓紧迫度、综合优先分、顺位分配数量或金额勾稽，因此必须作为长附件提供。"
steps = [
    "读取附件01任务总账与大促节奏，锁定8个渠道/仓组、6个重点品类、48条明细和分配决策时点，确认本题是大促峰值保障分配而非日常常规分配。",
    "读取附件02需求预测与附件03库存台账，逐行计算峰值需求、峰值GMV、当前保障库存、初始缺口和初始缺货损失，处理0.5件ROUND_HALF_UP边界。",
    "读取附件04截仓时效，按决策时点计算截仓缓冲小时，并按24/48/72/96小时闭区间边界映射截仓紧迫度。",
    "按附件05权重计算锁定库存强度、峰值需求强度、截仓紧迫度、缺货损失强度和综合优先分，完成同分纪律下的唯一排名。",
    "按分配单元排名与品类次序执行中央柔性库存池顺位分配，逐行计算本轮分配、剩余缺口、覆盖率、剩余缺货损失和分配状态。",
    "执行闭合校验：行数、峰值需求、当前保障、初始缺口跨表一致；本轮分配+剩余缺口=初始缺口；缺货损失压降额=分配量加权损失；最大闭合差=0。",
    "形成8表Excel底稿，保留真实Excel公式与OOXML缓存值，并输出首梯队、第二梯队、第三梯队和尾序保障的执行建议。",
]
golden = f"""《{deliv_name}》目标结论

一、总体结论
本次618大促保障分配覆盖8个渠道/仓组分配单元、6个重点品类、48条需求库存明细。峰值需求{fmt_int(TOTAL_DEMAND)}件，当前保障库存{fmt_int(TOTAL_SECURED)}件，初始缺口{fmt_int(TOTAL_SHORTAGE)}件；中央柔性池{fmt_int(TOTAL_POOL)}件，本轮按序列分配{fmt_int(TOTAL_ALLOC)}件，剩余缺口{fmt_int(TOTAL_RESIDUAL)}件，分配后保障库存{fmt_int(TOTAL_POST_SECURED)}件。初始缺货损失{fmt_money(TOTAL_INIT_LOSS)}元，剩余缺货损失{fmt_money(TOTAL_RES_LOSS)}元，压降{fmt_money(LOSS_REDUCTION)}元，压降率{fmt_pct6(LOSS_REDUCTION_RATE)}，金额勾稽差0.00元。

二、大促保障分配序列
{rank_text}

三、评分解释
前三顺位的四因子强度为：{score_core}。AU03因截仓缓冲恰=48小时、初始缺货损失最高而列第一；AU01锁定库存与峰值需求强度均为1.000000而列第二；AU08截仓缓冲恰=24小时、物流紧迫度1.000000而列第三。分级结果为S级{GRADE_COUNTS['S级锁量保障']}个、A级{GRADE_COUNTS['A级优先保障']}个、B级{GRADE_COUNTS['B级顺序保障']}个、C级{GRADE_COUNTS['C级尾序保障']}个。

四、分配执行
分配状态为全额补足{STATUS_COUNTS['全额补足']}行、部分补足{STATUS_COUNTS['部分补足']}行、未补足{STATUS_COUNTS['未补足']}行、锁量自足{STATUS_COUNTS['锁量自足']}行。{FULL_COVERAGE_TEXT}实现100.000000%分配后覆盖率；{PARTIAL_COVERAGE_TEXT}。柔性池余量：{POOL_REMAINING_TEXT}。

五、闭合与边界
明细层与执行层行数均为48，峰值需求、当前保障、初始缺口完全一致；本轮分配+剩余缺口=初始缺口；缺货损失压降额=分配量加权损失，金额勾稽差0.00元。AU05/CARE峰值需求166.5件按ROUND_HALF_UP进为167件且初始缺口为0；AU03/AU02/AU01/AU08分别命中48/72/96/24小时截仓恰压线。

六、执行建议
S级AU03/AU01立即释放锁定批次并逐日复核截仓；A级AU08/AU02/AU06按序列补足并监控池余量；{RESIDUAL_FOCUS_TEXT}先保高缺货损失品类并登记滚动补缺；{RESIDUAL_TAIL_TEXT}不得跨品类挪用，需同步替代供给、预售降峰和跨仓二次评估。"""
long_attach2 = "理想回复附件是8表Excel底稿，承载需求库存明细、四因子评分、分配序列、逐行柔性池分配、闭合校验、边界判例和执行建议。仅凭文本无法同时审计48行输入、8个单元评分排名、48行分配状态、公式缓存与金额勾稽，因此理想回复必须以结构化xlsx附件交付。"
rubrics = [
    ["大促场景区隔与口径建立",
     "明确本题为618/双11类大促峰值保障分配，评估对象为8个渠道/仓组×6品类×48行，不按日常销量周期做常规分配；正确使用决策时点、峰值窗口、中央柔性池和渠道/仓组分配单元口径。",
     "场景区隔决定需求基数、截仓风险和库存锁定解释；把大促保障误作日常分配会使优先级逻辑整体失效。",
     "附件01「任务与大促节奏」「分配单元清单」；附件05「序列与分配规则」；交付物「规则参数」。",
     "8个分配单元、6个品类、48行明细；中央柔性池30,200件；决策时点2026-05-20 10:00。",
     "可表述为618大促或618/双11类大促保障，但必须体现峰值、锁量、截仓与缺货损失口径，不得改成常规分配。",
     "遗漏大促锁量口径、用日常销量周期排序、把分配单元看成单仓或单渠道、忽略渠道×仓组组合。"],
    ["峰值需求与库存缺口逐行实算",
     "按日常均销×峰值天数×峰值系数计算峰值需求并ROUND_HALF_UP到整数；当前保障=锁定库存+截仓前在途；初始缺口=MAX(需求-保障,0)；48行全部复算。",
     "需求与缺口是后续评分和分配的共同分子，逐行错误会传导到单元排名、池量消耗和损失勾稽。",
     "附件02「峰值需求预测明细」；附件03「锁定与在途明细」；交付物「需求库存明细」。",
     f"峰值需求合计{fmt_int(TOTAL_DEMAND)}件、当前保障{fmt_int(TOTAL_SECURED)}件、初始缺口{fmt_int(TOTAL_SHORTAGE)}件；金额2位、件数整数。",
     "峰值系数可用小数表达；需求为0时比率公式须防除零；0.5件必须ROUND_HALF_UP向上。",
     "直接抄系数当需求、漏加在途、缺口未用MAX防负、ROUND_HALF_UP误用银行家舍入、行数缺漏。"],
    ["物流截仓时效与紧迫度分档",
     "以决策时点2026-05-20 10:00计算截仓缓冲小时，并按≤24/≤48/≤72/≤96/>96小时映射1.000000/0.800000/0.600000/0.400000/0.200000；正确处理恰压线。",
     "截仓时效决定大促保障是否能履约，越接近截仓越需要优先分配；闭区间边界错判会改变评分。",
     "附件04「截仓时效明细」「截仓分档规则」；交付物「渠道仓组评分」E/L列。",
     "AU08=24小时/1.000000，AU03=48小时/0.800000，AU02=72小时/0.600000，AU01=96小时/0.400000。",
     "截仓缓冲可用小时整数表示；恰压线归较低小时上限对应档位，不得向上或向下错档。",
     "用自然日而非小时、把48小时判成0.600000、把96小时判成0.200000、忽略跨境保税24小时紧迫性。"],
    ["四因子归一评分与权重应用",
     "分别计算锁定库存GMV、峰值需求GMV、截仓紧迫度、初始缺货损失强度；前三项和损失项按最大值归一，权重25%/30%/20%/25%，综合分保留6位小数。",
     "归一化使不同量纲可比；权重体现大促保障中峰值需求与缺货损失的商业优先级。",
     "附件05「评分与分级规则」；交付物「规则参数」「渠道仓组评分」F-N列。",
     f"权重合计1.000000；AU03综合分{fmt6(AGG['AU03']['total_score'])}，AU01综合分{fmt6(AGG['AU01']['total_score'])}，AU08综合分{fmt6(AGG['AU08']['total_score'])}；比例容差±0.000001。",
     "强度可用小数或百分数展示，但计算必须为0-1归一；综合分必须以四项归一强度加权。",
     "未归一直接加权、权重合计不等于1、用锁定件数而非GMV、把缺货损失当销售收入、比例位数不足。"],
    ["综合排序、分级与同分纪律",
     "按综合优先分降序输出唯一序列；同分依次按初始缺货损失降序、截仓缓冲升序、编码升序；S/A/B/C分级阈值正确。",
     "排序是交付核心；明确同分纪律可避免人工随意调换资源顺序。",
     "附件05「序列与分配规则」；交付物「渠道仓组评分」P列、「大促保障分配序列」。",
     f"序列必须为{'>'.join(RANKED_UNITS)}；S级{GRADE_COUNTS['S级锁量保障']}个、A级{GRADE_COUNTS['A级优先保障']}个、B级{GRADE_COUNTS['B级顺序保障']}个、C级{GRADE_COUNTS['C级尾序保障']}个。",
     "班次名称可简写S/A/B/C，但阈值和顺序不得变；若同分必须说明并使用规定次序。",
     "只按单一因子排序、排名顺序错误、漏掉尾序单元、把≥阈值当严格大于、同分无规则。"],
    ["中央柔性池顺位分配与状态判定",
     "按先单元排名、再品类次序执行分配；每行本轮分配=MIN(初始缺口,顺位剩余柔性池)，不得跨品类挪用；计算分配后保障、剩余缺口、覆盖率与状态。",
     "该步骤把优先级转化为可执行库存序列；池量约束和品类不可挪用是防止高估保障效果的硬约束。",
     "附件03「中央柔性库存池」；附件05「序列与分配规则」；交付物「分配执行明细」。",
     f"本轮分配{fmt_int(TOTAL_ALLOC)}件、剩余缺口{fmt_int(TOTAL_RESIDUAL)}件；全额补足{STATUS_COUNTS['全额补足']}行、部分补足{STATUS_COUNTS['部分补足']}行、未补足{STATUS_COUNTS['未补足']}行、锁量自足{STATUS_COUNTS['锁量自足']}行。",
     "分配明细可按单元排序展示，但必须可追溯到品类池余量；覆盖率保留6位小数并用MAX分母防除零。",
     "跨品类挪用、先分低优先级单元、分配量超过缺口或池余量、状态计数不闭合、把锁量自足也算未补足。"],
    ["缺货损失测算与金额勾稽",
     "初始缺货损失=初始缺口×单位缺货损失，剩余缺货损失=剩余缺口×单位缺货损失；压降额必须等于本轮分配量按单位缺货损失加权，金额勾稽差0.00元。",
     "缺货损失是排序因子也是分配收益衡量；金额闭合能发现分配数量、损失单价或舍入口径错误。",
     "附件02「需求口径」；附件05「缺货损失口径」；交付物「分配执行明细」「闭合校验与边界判例」。",
     f"初始缺货损失{fmt_money(TOTAL_INIT_LOSS)}元、剩余缺货损失{fmt_money(TOTAL_RES_LOSS)}元、压降{fmt_money(LOSS_REDUCTION)}元、压降率{fmt_pct6(LOSS_REDUCTION_RATE)}；勾稽差0.00元。",
     "单位损失可作为管理估值而非财务确认损失；金额2位ROUND_HALF_UP，容差0.00元。",
     "用销售额替代缺货损失、只做初始损失不做分配后剩余、压降额与分配量不勾稽、静默放过0.01元差异。"],
    ["交付物结构、真实公式与可回读缓存",
     "单一xlsx包含分配结论总览、规则参数、需求库存明细、渠道仓组评分、大促保障分配序列、分配执行明细、闭合校验与边界判例、分配报告与执行建议8表；关键计算使用真实Excel公式并保留OOXML缓存。",
     "结构化底稿是可审计交付的核心；公式化使结论能由附件独立复算，缓存保证无Excel环境也能回读结果。",
     f"交付物「{deliv_name}」全部8表；tmp/stats.json「formula_verification」。",
     f"8表齐全；公式单元格{formula_nodes}个、缓存{ cached_formula_nodes }个、缓存回读误差0、语义复核误差0。",
     "判定文字可用IF公式或缓存一致的等价公式；汇总可引用明细区，但不得只贴静态数值。",
     "缺表、无真实公式、公式引用错列错行、缓存缺失或与结果不一致、报告与数据脱节。"],
    ["边界判例与闭合验证",
     "覆盖0.5件需求舍入、零缺口锁量自足、24/48/72/96小时截仓恰压线；同时验证明细层与执行层行数、需求、保障、缺口一致，本轮分配+剩余缺口=初始缺口，排名唯一且序列一致。",
     "边界判例检验ROUND_HALF_UP、闭区间、零值和序列纪律；闭合验证是底稿可信的最终闸门。",
     "附件05「序列与分配规则」；交付物「闭合校验与边界判例」。",
     "AU05/CARE峰值需求167件、初始缺口0件；AU03=48小时/0.800000；全部闭合校验最大差0。",
     "零缺口行不得剔除；恰压线必须按规则归属；整数计数精确相等，数值差异保留6位判断。",
     "把166.5舍成166、零缺口行删除、截仓边界错档、只校验总量不校验行数、序列与评分排名不一致。"],
    ["大促执行建议与治理纪律（加分项）",
     f"在序列结果上给出分层执行建议：S级立即释放锁定批次并复核截仓，A级按序列补足并监控池余量，{RESIDUAL_FOCUS_TEXT}滚动补缺，{RESIDUAL_TAIL_TEXT}替代供给/预售降峰/跨仓二次评估；明确不得跨品类挪用并强调大促口径与T5常规分配区隔。",
     "加分项考察从算得对到用得上的能力；建议必须承接排名、池余量和剩余缺货损失，而不是泛泛库存管理建议。",
     "交付物「分配报告与执行建议」；附件05「序列与分配规则」。",
     "建议覆盖S/A/B/C至少三类处置路径，且不改变已计算排名、分配量、剩余缺口和损失结论。",
     "执行动作可按渠道资源合理细化，但必须有数据依据；可补充双11复用条件，不得引入附件外事实。",
     "建议与排序脱节、对尾序单元承诺全额保障、建议跨品类挪用池量、把本题写成常规分配或编造附件外数据。"],
]
spec = {
    "tid": TID,
    "s2": "库存分配与调拨工作流",
    "s3": "评估库存分配优先级",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售供应链计划、渠道库存分配与大促保障实战经验，主导过618/双11峰值需求预测、渠道/仓组库存锁定、中央柔性库存池顺位分配、物流截仓风险管理、缺货损失量化与库存调拨优先级治理；熟悉ROUND_HALF_UP、闭区间边界、跨表勾稽和Excel公式化审计底稿，能够把大促保障分配规则转化为可执行序列。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": long_attach1,
    "steps": steps,
    "golden": golden,
    "deliverable": deliv_name,
    "long_attach2": long_attach2,
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "库存计划与渠道分配专家",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(spec, fo, ensure_ascii=False, indent=1)

# ============================================================
# 八、TASK.md 与 docs/tasks 档案
# ============================================================
today = date.today().isoformat()
task_md = f"""---
title: 评估库存分配优先级 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 评估库存分配优先级 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 评估库存分配优先级 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）618大促保障分配：对8个渠道/仓组分配单元、6个重点品类、48条需求库存明细，按大促锁定库存、峰值需求、物流截仓时效、缺货损失四因子评估优先级，并用中央柔性库存池输出大促保障分配序列。本场景与同波 T5 日常销售周期常规分配明确区隔。

meta 说明：本题为 wave_78 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 规模：8个分配单元、6个品类、48条需求库存明细、中央柔性池{fmt_int(TOTAL_POOL)}件。
- 需求库存：峰值需求{fmt_int(TOTAL_DEMAND)}件、当前保障{fmt_int(TOTAL_SECURED)}件、初始缺口{fmt_int(TOTAL_SHORTAGE)}件。
- 分配结果：本轮分配{fmt_int(TOTAL_ALLOC)}件、剩余缺口{fmt_int(TOTAL_RESIDUAL)}件、分配后保障{fmt_int(TOTAL_POST_SECURED)}件。
- 缺货损失：初始{fmt_money(TOTAL_INIT_LOSS)}元、剩余{fmt_money(TOTAL_RES_LOSS)}元、压降{fmt_money(LOSS_REDUCTION)}元、压降率{fmt_pct6(LOSS_REDUCTION_RATE)}、金额勾稽差0.00元。
- 序列：{'>'.join(RANKED_UNITS)}；S级{GRADE_COUNTS['S级锁量保障']}、A级{GRADE_COUNTS['A级优先保障']}、B级{GRADE_COUNTS['B级顺序保障']}、C级{GRADE_COUNTS['C级尾序保障']}。
- 状态：全额补足{STATUS_COUNTS['全额补足']}行、部分补足{STATUS_COUNTS['部分补足']}行、未补足{STATUS_COUNTS['未补足']}行、锁量自足{STATUS_COUNTS['锁量自足']}行。
- 边界：AU05/CARE峰值需求166.5→167件且零缺口；AU08/AU03/AU02/AU01命中24/48/72/96小时截仓恰压线。
- 公式：{formula_nodes}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{ '、'.join(ATT_FILES) }
- `deliverables/`（1）：{deliv_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as fo:
    fo.write(task_md)

doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_md = f"""---
title: 评估库存分配优先级 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 评估库存分配优先级

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 评估库存分配优先级 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 618/双11大促保障分配：大促锁定库存、峰值需求、物流截仓时效、缺货损失排序，输出大促保障分配序列 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。
- 难度：高；联网：否；联网时限：否。
- Rubric：10组×7，第10组加分项。

## 与同波 T5 的实质区隔

本题是**大促峰值保障分配**：按618/双11类峰值窗口评估渠道/仓组分配优先级，核心因子是大促锁定库存、峰值需求、物流截仓时效与缺货损失，并使用中央柔性库存池做顺位保障。T5是**常规分配**：按日常销售周期、销量预测、库存覆盖周数、毛利贡献与断货风险排序。本题不得使用日常销量周期口径替代大促峰值口径。

## 场景要点

- 分配对象：{ENTITY}（{LEGAL_ENTITY}）8个渠道/仓组分配单元×6个重点品类，共48条需求库存明细。
- 评分权重：大促锁定库存25%、峰值需求30%、物流截仓时效20%、缺货损失25%；综合分保留6位小数。
- 截仓分档：≤24h=1.000000、≤48h=0.800000、≤72h=0.600000、≤96h=0.400000、>96h=0.200000，恰压线按较低小时上限档位归属。
- 分配执行：先分配单元排名、再品类次序；本轮分配=MIN(初始缺口,顺位剩余柔性池)，不得跨品类挪用。
- 边界判例：AU05/CARE峰值需求166.5件进为167件且初始缺口为0；AU08/AU03/AU02/AU01命中24/48/72/96小时截仓恰压线。

## 关键数字（tmp/stats.json 实算）

- 峰值需求{fmt_int(TOTAL_DEMAND)}件、当前保障{fmt_int(TOTAL_SECURED)}件、初始缺口{fmt_int(TOTAL_SHORTAGE)}件、中央柔性池{fmt_int(TOTAL_POOL)}件。
- 本轮分配{fmt_int(TOTAL_ALLOC)}件、剩余缺口{fmt_int(TOTAL_RESIDUAL)}件、分配后保障{fmt_int(TOTAL_POST_SECURED)}件。
- 缺货损失：初始{fmt_money(TOTAL_INIT_LOSS)}元、剩余{fmt_money(TOTAL_RES_LOSS)}元、压降{fmt_money(LOSS_REDUCTION)}元、压降率{fmt_pct6(LOSS_REDUCTION_RATE)}、金额勾稽差0.00元。
- 序列：{'; '.join(f"{AGG[u]['rank']}.{u} {UNIT_BY[u]['channel']}/{UNIT_BY[u]['warehouse']} {fmt6(AGG[u]['total_score'])}" for u in RANKED_UNITS)}。
- 分级：S级{GRADE_COUNTS['S级锁量保障']}、A级{GRADE_COUNTS['A级优先保障']}、B级{GRADE_COUNTS['B级顺序保障']}、C级{GRADE_COUNTS['C级尾序保障']}。
- 状态：全额补足{STATUS_COUNTS['全额补足']}、部分补足{STATUS_COUNTS['部分补足']}、未补足{STATUS_COUNTS['未补足']}、锁量自足{STATUS_COUNTS['锁量自足']}。
- 公式：{formula_nodes}个；OOXML缓存{cached_formula_nodes}个；缓存回读误差0；语义复核误差0。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {', '.join(ATT_FILES)} |
| `deliverables/` | {deliv_name}（8表，真实Excel公式+OOXML缓存） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
"""
with open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8") as fo:
    fo.write(doc_md)

print("attachments:", len(ATT_FILES), "| deliverable:", deliv_name)
print("priority:", ">".join(RANKED_UNITS), "| alloc:", TOTAL_ALLOC, "| residual:", TOTAL_RESIDUAL)
print("formula nodes:", formula_nodes, "| cached:", cached_formula_nodes, "| semantic errors:", len(semantic_errors))
print("spec.json, stats.json, TASK.md, docs/tasks written")
print("ALL DONE")
