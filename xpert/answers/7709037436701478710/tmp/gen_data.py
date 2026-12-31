#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037436701478710 达人筛选与合作工作流 > 定义达人筛选标准（P2，meta 全空）
棉朵BloomBaby 黑五+圣诞季 TikTok Shop US/Instagram 达人矩阵扩容：
为「婴幼儿纸尿裤+辅食」类目制定分层（头部/腰部/尾部-素人）达人筛选标准。
本题核心是从证据推导标准——输入附件只含原始合作数据/平台基准分布/合规红线/
预算约束/失败案例原始事实，不含任何已成型评分模型、权重表或阈值体系。
所有派生数字由原始输入自下而上实算；交付物真实公式+OOXML缓存，回读零误差。
"""
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth  # noqa: E402

TID = "7709037436701478710"
ENTITY = "棉朵BloomBaby"
ASOF = "2025-11-10"          # 决策基准日
BASE_D = date(2025, 11, 10)
WINDOW = "2024-11-01~2025-10-31"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ---------- 经济口径常量 ----------
MARGIN_DIAPER, MARGIN_FOOD = 0.44, 0.36
MIX_DIAPER, MIX_FOOD = 0.55, 0.45
MARGIN = MIX_DIAPER * MARGIN_DIAPER + MIX_FOOD * MARGIN_FOOD   # 0.404
ROI_TARGET, ROI_FLOOR = 1.5, 1.0
BUDGET = 120000.0
ENV = {"头部": 36000.0, "腰部": 60000.0, "尾部/素人": 24000.0}   # 30/50/20%
MATRIX_MIN = {"头部": 2, "腰部": 6, "尾部/素人": 20}
MATRIX_MAX = {"头部": 2, "腰部": 8, "尾部/素人": 30}
CAP = {"头部": 18000.0, "腰部": 10000.0, "尾部/素人": 1200.0}
assert abs(MARGIN - 0.404) < 1e-12
assert all(abs(ENV[t] / MATRIX_MIN[t] - CAP[t]) < 1e-9 for t in ENV)
assert abs(sum(ENV.values()) - BUDGET) < 1e-9

# ---------- 附件01 原始数据：24次历史合作 ----------
# (id, handle, platform, followers, ER, VERT, month, cost, gmv, cvr, rr)
ROWS = [
 ("INF-H01", "@AvaMamaVlogs",     "TikTok",    2100000, 0.019, 0.62, "2025-03", 34000, 102000, 0.016, 0.082),
 ("INF-H02", "@DiaperDailyUS",    "TikTok",     860000, 0.026, 0.71, "2025-04", 13500,  58000, 0.023, 0.061),
 ("INF-H03", "@LilyMomLife",      "Instagram",  720000, 0.023, 0.68, "2025-02", 12800,  52000, 0.021, 0.058),
 ("INF-H04", "@CathyFamilyHub",   "TikTok",     590000, 0.016, 0.58, "2025-06", 11500,  34000, 0.015, 0.094),
 ("INF-H05", "@NoraBabyWorld",    "Instagram",  540000, 0.020, 0.52, "2025-05", 10900,  47000, 0.022, 0.055),
 ("INF-H06", "@StarMamaShow",     "TikTok",     510000, 0.012, 0.65, "2024-12",  9800,  30000, 0.011, 0.070),
 ("INF-W01", "@CindyMomLab",      "TikTok",     410000, 0.028, 0.69, "2025-07",  8200,  36500, 0.024, 0.052),
 ("INF-W02", "@BennyFamilyFun",   "TikTok",     380000, 0.005, 0.61, "2025-05",  7600,   9800, 0.008, 0.065),
 ("INF-W03", "@GraceNurseryFeed", "Instagram",  330000, 0.024, 0.66, "2025-08",  7400,  31000, 0.020, 0.068),
 ("INF-W04", "@TinaDealMom",      "TikTok",     290000, 0.031, 0.72, "2025-06",  6800,  21500, 0.026, 0.158),
 ("INF-W05", "@ZackLaughClub",    "TikTok",     250000, 0.076, 0.31, "2025-09",  7000,  12400, 0.009, 0.075),
 ("INF-W06", "@IreneOrganicMama", "Instagram",  210000, 0.022, 0.70, "2025-07",  5600,  23800, 0.025, 0.049),
 ("INF-W07", "@KathyHomeDiary",   "TikTok",     170000, 0.029, 0.64, "2025-10",  4900,  15200, 0.016, 0.088),
 ("INF-W08", "@ViviBabyCare",     "TikTok",     140000, 0.025, 0.76, "2025-01",  4200,  16900, 0.022, 0.062),
 ("INF-W09", "@EllieModernMom",   "Instagram",  110000, 0.034, 0.67, "2025-08",  3400,  14800, 0.023, 0.056),
 ("INF-N01", "@MiaNewMommy",      "TikTok",      45000, 0.042, 0.78, "2025-08",   950,   5200, 0.028, 0.045),
 ("INF-N02", "@SarahClothDiaper", "Instagram",   38000, 0.038, 0.81, "2025-09",   880,   4100, 0.017, 0.034),
 ("INF-N03", "@JudyPureeKitchen", "TikTok",      33000, 0.051, 0.74, "2025-09",   820,   3600, 0.029, 0.038),
 ("INF-N04", "@WendyMomPhD",      "TikTok",      28000, 0.021, 0.85, "2025-10",   760,   3300, 0.026, 0.042),
 ("INF-N05", "@CocoBabyHaul",     "Instagram",   22000, 0.046, 0.72, "2025-06",   690,   2900, 0.016, 0.055),
 ("INF-N06", "@DinaBusyMom",      "TikTok",      18000, 0.049, 0.69, "2025-10",   620,   1900, 0.017, 0.112),
 ("INF-N07", "@FionaTwinMom",     "TikTok",      13000, 0.055, 0.77, "2025-10",   540,   2150, 0.018, 0.048),
 ("INF-N08", "@HanaOrganicBaby",  "Instagram",    9000, 0.062, 0.83, "2025-07",   420,   1750, 0.031, 0.035),
 ("INF-N09", "@LeoDadJokes",      "TikTok",       6000, 0.036, 0.24, "2025-09",   380,    700, 0.012, 0.089),
]
# 合规记录原始事实：(id, 类型, 违规日期, 平台处置)
VIOL = {
 "INF-H03": ("软广未披露", "2025-06-08", "平台警告并限流7天"),
 "INF-H06": ("刷量数据造假", "2025-03-20", "平台处罚并清退违规流量"),
 "INF-W08": ("虚假宣传处罚", "2025-04-12", "平台下架3条视频并记扣信用分"),
 "INF-N05": ("软广未披露", "2024-09-15", "平台警告"),
}
def months_since(ds):
    y, m, dd = map(int, ds.split("-"))
    days = (BASE_D - date(y, m, dd)).days
    return round(days / 30.4375, 1)
VMO = {k: months_since(v[1]) for k, v in VIOL.items()}
assert VMO["INF-H03"] == 5.1 and VMO["INF-H06"] == 7.7 and VMO["INF-W08"] == 7.0 and VMO["INF-N05"] == 13.8

def roi_of(r):
    return r[8] * (1 - r[10]) * MARGIN / r[7]
def tier_of(r):
    return "头部" if r[3] >= 500000 else ("腰部" if r[3] >= 50000 else "尾部/素人")

SUCC = {r[0]: roi_of(r) >= ROI_TARGET for r in ROWS}
NSUCC = sum(SUCC.values())
assert NSUCC == 15 and len(ROWS) == 24
# 关键锚点复算断言
assert math.isclose(roi_of(ROWS[0]), 1.112616, abs_tol=1e-6)     # INF-H01
assert math.isclose(roi_of(ROWS[13]), 1.524831, abs_tol=1e-6)    # INF-W08
assert math.isclose(roi_of(ROWS[15]), 2.111857, abs_tol=1e-6)    # INF-N01
assert math.isclose(roi_of(ROWS[7]), 0.487086, abs_tol=1e-6)     # INF-W02

# ---------- 筛选标准（GT 推导产物）执行模拟，用于 stats 与回测一致性断言 ----------
ER_P25 = {"头部": 0.015, "腰部": 0.020, "尾部/素人": 0.030}
ER_P10 = {"头部": 0.008, "腰部": 0.012, "尾部/素人": 0.018}
CVR_FLOOR, ZONE_HI, ZONE_RR = 0.015, 0.018, 0.080
RR_CAP, VERT_FLOOR, CVR_P75 = 0.10, 0.40, 0.021

def compliance(r):
    v = VIOL.get(r[0])
    if not v:
        return "清白"
    mo = VMO[r[0]]
    t = v[0]
    if t == "虚假宣传处罚":
        return "排除" if mo < 24 else "观察"
    if t == "刷量数据造假":
        return "排除" if mo < 12 else ("观察" if mo < 24 else "清白")
    if t == "软广未披露":
        return "限制性" if mo < 12 else ("观察" if mo < 24 else "清白")
    return "清白"

def er_gate(r):
    t = tier_of(r)
    if r[4] >= ER_P25[t]:
        return "通过"
    if r[4] >= ER_P10[t] and r[9] >= CVR_P75:
        return "豁免"
    return "排除"

def perf_gate(r):
    if r[9] < CVR_FLOOR:
        return "排除"
    if r[10] > RR_CAP:
        return "排除"
    if r[5] < VERT_FLOOR:
        return "排除"
    if r[9] < ZONE_HI:
        return "试合作" if r[10] <= ZONE_RR else "排除"
    return "标准"

def cost_gate(r):
    return "通过" if r[7] <= CAP[tier_of(r)] else "排除"

def final_of(r):
    c, e, p, co = compliance(r), er_gate(r), perf_gate(r), cost_gate(r)
    if "排除" in (c, e, p, co):
        return "排除"
    if c == "限制性":
        return "限制性准入"
    if p == "试合作":
        return "试合作"
    return "准入"

FINAL = {r[0]: final_of(r) for r in ROWS}
N_ADMIT = sum(1 for v in FINAL.values() if v == "准入")
N_TRIAL = sum(1 for v in FINAL.values() if v == "试合作")
N_COND = sum(1 for v in FINAL.values() if v == "限制性准入")
N_REJ = sum(1 for v in FINAL.values() if v == "排除")
assert (N_ADMIT, N_TRIAL, N_COND, N_REJ) == (11, 2, 1, 10)
assert all(SUCC[k] for k in FINAL if FINAL[k] == "准入")          # 准入全部经济成功
assert [k for k in FINAL if FINAL[k] == "排除" and SUCC[k]] == ["INF-W08"]  # 政策代价
PORT = [k for k in FINAL if FINAL[k] in ("准入", "试合作", "限制性准入")]
PORT_COST = sum(r[7] for r in ROWS if r[0] in PORT)
PORT_CONTRIB = sum(r[8] * (1 - r[10]) * MARGIN for r in ROWS if r[0] in PORT)
PORT_ROI = PORT_CONTRIB / PORT_COST
assert math.isclose(PORT_ROI, 1.631392, abs_tol=1e-6)

# 敏感性：纯转化率门槛（其他闸不变），合规未排除池
def sens(floor):
    passed, succ = [], 0
    for r in ROWS:
        if compliance(r) == "排除" or er_gate(r) == "排除" or cost_gate(r) == "排除":
            continue
        if r[9] < floor or r[10] > RR_CAP or r[5] < VERT_FLOOR:
            continue
        passed.append(r[0])
        succ += 1 if SUCC[r[0]] else 0
    return len(passed), succ, len(passed) - succ
POOL_SUCC = sum(1 for r in ROWS if SUCC[r[0]] and compliance(r) != "排除")
S15, S18, S20 = sens(0.015), sens(0.018), sens(0.020)
assert S15 == (16, 14, 2) and S18 == (12, 12, 0) and S20 == (11, 11, 0) and POOL_SUCC == 14

# ---------- 附件02 平台类目基准分布 ----------
POOL_TOTAL = 10000
FAN_BANDS = [  # (带, 占比, 说明)
    ("1k以下", 0.0, "不纳入商业合作池统计"),
    ("1k-50k", 0.523, "尾部/素人主力带"),
    ("50k-500k", 0.381, "腰部主力带"),
    ("500k-1M", 0.072, "头部下段"),
    ("1M以上", 0.024, "超头部"),
]
FAN_PCT = [("P25", 18000), ("P50", 42000), ("P75", 130000), ("P90", 480000), ("P95", 980000), ("P99", 2600000)]
ER_BENCH = {  # band: (P10, P25, P50, P75)
    "1k-50k": (0.018, 0.030, 0.042, 0.059),
    "50k-500k": (0.012, 0.020, 0.029, 0.041),
    "500k以上": (0.008, 0.015, 0.022, 0.033),
}
CVR_BENCH = [("P10", 0.005), ("P25", 0.009), ("P50", 0.014), ("P75", 0.021), ("P90", 0.030)]
RR_BENCH = [("P25", 0.046), ("P50", 0.072), ("P75", 0.104), ("P90", 0.138)]
COST_BENCH = {  # band: (P50, P75)
    "1k-50k": (600, 950), "50k-500k": (5200, 7800), "500k-1M": (12500, 19000), "1M以上": (28000, 42000),
}
# 一致性：500k+ 池 = (0.072+0.024)*9600 = 960；1M+ = 230.4 ≈ 230
POOL_500K = round((0.072 + 0.024) * POOL_TOTAL)
POOL_1M = round(0.024 * POOL_TOTAL)

# ---------- 附件05 失败案例原始事实（2024年，窗口外） ----------
CASES = [
 ("F-01", "2024-04", "TikTok", 260000,
  "合作期内账号密集发布抽奖内容（抽奖内容占比61%），互动率冲高至8.9%；带货转化0.7%；合作成本$6,300、带货GMV $8,100。",
  6300, 8100, 0.007, 0.062, 0.089, 0.52),
 ("F-02", "2024-06", "TikTok", 1400000,
  "合作第6天平台以虚假宣传（功效夸大）下架3条视频， campaign 提前终止；已支付成本$19,000（合同额$26,000），终止前带货GMV $21,400。",
  19000, 21400, 0.018, 0.091, 0.024, 0.66),
 ("F-03", "2024-05", "Instagram", 180000,
  "内容含绝对化低价与功效承诺；30天退货率17.9%；合作成本$5,400、带货GMV $15,200。",
  5400, 15200, 0.024, 0.179, 0.031, 0.70),
 ("F-04", "2024-07", "TikTok", 310000,
  "泛娱乐账号（母婴内容占比18%），受众画像与类目错位；带货转化0.6%；合作成本$7,100、带货GMV $9,300。",
  7100, 9300, 0.006, 0.074, 0.035, 0.18),
 ("F-05", "2024-09", "TikTok", 2600000,
  "超头部单场报价$41,000；带货GMV $118,000、30天退货率11.2%。",
  41000, 118000, 0.017, 0.112, 0.019, 0.64),
 ("F-06", "2024-08", "Instagram", 150000,
  "合作中期被平台判定商业合作未披露，内容被限制分发，次周触达下降63%；带货GMV停在$6,800，已支付成本$4,200。",
  4200, 6800, 0.015, 0.068, 0.028, 0.58),
]

# ---------- 样式与公式缓存机制 ----------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
HDR_FILL2 = PatternFill("solid", fgColor="D9E1F2")
HDR_FONT2 = Font(bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE, FORMULA_AUDIT = {}, []
FILE_AUDIT, FILE_COUNTS = {}, {}
SAVE_START = 0
USD, INT, PCT, PCT1, NUM6 = '#,##0.00', '#,##0', '0.000000%', '0.0%', '#,##0.000000'


def F(formula, value):
    return (formula, value)


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple):
        formula, cached = val
        cell.value = formula
        FORMULA_CACHE[(ws.title, cell.coordinate)] = cached
        FORMULA_AUDIT.append(dict(sheet=ws.title, coord=cell.coordinate, formula=formula, expected=cached))
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = Font(bold=True)
    if fill:
        cell.fill = fill
        cell.font = HDR_FONT2
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def title(ws, text, ncols):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 24


def table(ws, headers, rows, start=3, fmts=None, widths=None, bold_last=False):
    for c, h in enumerate(headers, 1):
        put(ws, start, c, h, bold=True, fill=HDR_FILL2)
    ws.row_dimensions[start].height = 30
    for i, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            put(ws, start + i, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(rows)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(rows)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1


def save_with_cache(wb, path):
    global SAVE_START
    wb.save(path)
    items = FORMULA_AUDIT[SAVE_START:]
    FILE_AUDIT[os.path.basename(path)] = list(items)
    count = sum(c.data_type == "f" for ws in wb.worksheets for row in ws.iter_rows() for c in row)
    FILE_COUNTS[os.path.basename(path)] = count
    assert count == len(items), (path, count, len(items))
    if FORMULA_CACHE:
        NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ET.register_namespace("", NS)
        with zipfile.ZipFile(path) as zin:
            files = {n: zin.read(n) for n in zin.namelist()}
        rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
        rid = {r.attrib["Id"]: r.attrib["Target"].lstrip("/") for r in rels}
        rid = {k: (v if v.startswith("xl/") else "xl/" + v) for k, v in rid.items()}
        wbroot = ET.fromstring(files["xl/workbook.xml"])
        smap = {s.attrib["name"]: rid[s.attrib[f"{{{RNS}}}id"]] for s in wbroot.iter(f"{{{NS}}}sheet")}
        by_xml = defaultdict(dict)
        for (sn, coord), val in FORMULA_CACHE.items():
            by_xml[smap[sn]][coord] = val
        for xml_path, cmap in by_xml.items():
            root = ET.fromstring(files[xml_path])
            for cell in root.iter(f"{{{NS}}}c"):
                if cell.attrib.get("r") in cmap:
                    val = cmap[cell.attrib["r"]]
                    if isinstance(val, str):
                        cell.attrib["t"] = "str"
                    else:
                        cell.attrib.pop("t", None)
                    v = cell.find(f"{{{NS}}}v")
                    if v is None:
                        v = ET.SubElement(cell, f"{{{NS}}}v")
                    v.text = str(val)
            files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
            for n, content in files.items():
                zout.writestr(n, content)
    FORMULA_CACHE.clear()
    SAVE_START = len(FORMULA_AUDIT)


def excel_eval(path):
    """独立从保存文件读取公式，递归重算并逐格比对OOXML缓存。"""
    from openpyxl.utils import get_column_letter, range_boundaries
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    memo, active = {}, set()

    def cell_value(sheet, coord):
        coord = coord.replace("$", "")
        key = (sheet, coord)
        if key in memo:
            return memo[key]
        if key in active:
            raise AssertionError("循环引用 " + str(key))
        active.add(key)
        raw = wf[sheet][coord].value
        if isinstance(raw, str) and raw.startswith("="):
            out = formula_value(raw[1:], sheet)
        else:
            out = raw
        active.remove(key)
        memo[key] = out
        return out

    def range_values(rng, sheet):
        if "!" in rng:
            sheet, rng = rng.split("!", 1)
        sheet = sheet.strip("'")
        c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
        return [cell_value(sheet, f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def formula_value(expr, sheet):
        expr = expr.replace("$", "")
        tokens = []

        def hide_range(text):
            tokens.append(text)
            return f"§{len(tokens)-1}§"

        expr = re.sub(r"'([^']+)'!([A-Z]+\d+:[A-Z]+\d+)",
                      lambda m: hide_range(f"RNG({m.group(1)!r},{m.group(2)!r})"), expr)
        expr = re.sub(r'(?<![A-Z0-9_!])([A-Z]+\d+:[A-Z]+\d+)',
                      lambda m: hide_range(f"RNG({sheet!r},{m.group(1)!r})"), expr)
        expr = re.sub(r"(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!([A-Z]+\d+)",
                      lambda m: hide_range(f"CELL({(m.group(1) or m.group(2))!r},{m.group(3)!r})"), expr)
        expr = re.sub(r'(?<![A-Z0-9_!])([A-Z]+\d+)', lambda m: hide_range(f"CELL({sheet!r},{m.group(1)!r})"), expr)
        expr = re.sub(r'§(\d+)§', lambda m: tokens[int(m.group(1))], expr)
        expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
        expr = expr.replace("<>", "!=")
        env = dict(CELL=cell_value, RNG=lambda sn, rng: range_values(rng, sn), SUM=lambda x: sum(x),
                   ROUND=round, ABS=abs, MIN=min, MAX=max, AND=lambda *xs: all(xs), OR=lambda *xs: any(xs),
                   IF=lambda b, t, f: t if b else f,
                   COUNTIF=lambda xs, criterion: sum(x == criterion for x in xs),
                   SUMIF=lambda xs, criterion, ys: sum(y for x, y in zip(xs, ys) if x == criterion),
                   COUNTA=lambda xs: sum(x is not None and x != "" for x in xs))
        try:
            return eval(expr, {"__builtins__": {}}, env)
        except Exception as exc:
            raise AssertionError((sheet, expr)) from exc

    count, max_err = 0, 0.0
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    count += 1
                    got = cell_value(ws.title, cell.coordinate)
                    cached = wv[ws.title][cell.coordinate].value
                    if isinstance(got, (int, float)) and isinstance(cached, (int, float)):
                        err = abs(round(got, 9) - round(cached, 9))
                        max_err = max(max_err, err)
                        assert err == 0, (path, ws.title, cell.coordinate, got, cached)
                    else:
                        assert got == cached, (path, ws.title, cell.coordinate, got, cached)
    assert count == FILE_COUNTS[os.path.basename(path)]
    return dict(formulas=count, cached_pass=count, recursive_pass=count, max_abs_error=max_err)


def sheet_simple(ws, headers, data, widths, ttl, note_lines=None):
    r = 1
    ws.cell(r, 1, ttl).font = Font(bold=True, size=12)
    r += 1
    if note_lines:
        for n in note_lines:
            ws.cell(r, 1, n).font = NOTE_FONT
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        c = ws.cell(hr, j, h)
        c.font = HDR_FONT2
        c.fill = HDR_FILL2
        c.alignment = Alignment(wrap_text=True, vertical="center")
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v).alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    autowidth(ws, widths)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    return hr


PCT_IN = '0.00%'
# =====================================================
# 附件01 历史合作达人原始数据
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "合作原始数据"
hdr = ["达人编号", "账号名", "平台", "粉丝量", "近90天互动率", "母婴内容垂直度", "合作月份",
       "合作成本(USD)", "带货GMV(USD)", "转化率", "30天退货率"]
hr = sheet_simple(ws, hdr, [list(r) for r in ROWS], [10, 20, 10, 12, 12, 12, 10, 14, 14, 10, 12],
                  f"{ENTITY} · 附件01 历史合作达人原始数据（窗口{WINDOW}，24次合作）",
                  note_lines=["口径说明：互动率=近90天篇均（点赞+评论+分享+收藏）/粉丝量；转化率=合作期成交订单数/商品链接点击人数；30天退货率=成交后30天内退货订单数/成交订单数；垂直度=近90天母婴类目内容占比。",
                              "本表只含原始指标值，不含任何效果评价；合作成本含固定费用与佣金合计。"])
for i in range(len(ROWS)):
    rr = hr + 1 + i
    for col in (5, 6, 10, 11):
        ws.cell(rr, col).number_format = PCT_IN
    for col in (8, 9):
        ws.cell(rr, col).number_format = USD
    ws.cell(rr, 4).number_format = INT

ws2 = wb.create_sheet("合规记录原始事实")
rows2 = []
for r in ROWS:
    v = VIOL.get(r[0])
    if v:
        rows2.append([r[0], r[1], v[0], v[1], v[2], "平台创作者中心处罚记录"])
sheet_simple(ws2, ["达人编号", "账号名", "违规类型", "违规日期", "平台处置", "记录来源"], rows2,
             [10, 20, 16, 12, 30, 24],
             f"{ENTITY} · 附件01 历史合作达人合规记录原始事实（仅列有记录者，其余15人无违规记录）",
             note_lines=["本表为平台处罚原始事实登记，不含是否影响合作的任何判断；窗口口径由附件03规定。"])

ws3 = wb.create_sheet("字段口径说明")
sheet_simple(ws3, ["字段", "定义", "统计窗口/分母"], [
    ["粉丝量", "合作签约日平台显示的粉丝数", "签约日时点"],
    ["近90天互动率", "篇均（点赞+评论+分享+收藏）/粉丝量", "签约日前90天全部公开内容"],
    ["母婴内容垂直度", "母婴类目内容条数/全部内容条数", "签约日前90天"],
    ["转化率", "成交订单数/商品链接点击人数", "合作期（含返场7天）"],
    ["30天退货率", "成交后30天内退货订单数/成交订单数", "合作期成交订单"],
    ["带货GMV", "合作期归因成交金额（未扣退货）", "平台归因后台30天归因窗口"],
    ["合作成本", "固定费用+佣金合计（含税）", "单次合作合同口径"],
], [18, 52, 36], f"{ENTITY} · 附件01 字段口径说明（中性定义，不含判定规则）")
wb.save(os.path.join(ATT, "附件01_历史合作达人原始数据.xlsx"))
FILE_COUNTS[os.path.basename("附件01_历史合作达人原始数据.xlsx")] = 0

# =====================================================
# 附件02 平台类目基准分布
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "粉丝量分布"
put(ws, 2, 1, "池总规模（人）", bold=True)
put(ws, 2, 2, POOL_TOTAL, fmt=INT)
rows_b = []
for i, (band, share, memo) in enumerate(FAN_BANDS, 1):
    r = 3 + i
    rows_b.append([band, share, F(f"=B{r}*$B$2", round(share * POOL_TOTAL)), memo])
rows_b.append(["合计", F("=SUM(B4:B8)", sum(x[1] for x in FAN_BANDS)), F("=SUM(C4:C8)", round(sum(x[1] for x in FAN_BANDS) * POOL_TOTAL)), "全池"])
table(ws, ["粉丝量带", "占比", "池内创作者数", "说明"], rows_b,
      fmts={2: PCT, 3: INT}, widths=[14, 14, 16, 30])
notes(ws, 11, ["口径：TikTok Shop US+Instagram 美国区「婴幼儿纸尿裤+辅食」类目活跃商业合作创作者池；快照日2025-10-31；1k以下不计入商业池。",
               "数据来源：平台创作者市场+第三方监测合并去重，中性分布数据，不含任何筛选建议。"], 4)

ws2 = wb.create_sheet("互动率基准")
rows_e = []
for band, (p10, p25, p50, p75) in ER_BENCH.items():
    rows_e.append([band, p10, p25, p50, p75])
table(ws2, ["粉丝量带", "P10", "P25", "P50（中位数）", "P75"], rows_e,
      fmts={2: PCT, 3: PCT, 4: PCT, 5: PCT}, widths=[16, 14, 14, 16, 14])
notes(ws2, 9, ["口径：近90天篇均互动/粉丝量的带内分位数，快照日2025-10-31。"], 5)

ws3 = wb.create_sheet("转化率与退货率基准")
rows_c = [[p, v] for p, v in CVR_BENCH]
table(ws3, ["转化率分位", "数值"], rows_c, fmts={2: PCT}, widths=[16, 14])
put(ws3, 3, 4, "退货率分位", bold=True, fill=HDR_FILL2)
put(ws3, 3, 5, "数值", bold=True, fill=HDR_FILL2)
for i, (p, v) in enumerate(RR_BENCH, 1):
    put(ws3, 3 + i, 4, p)
    put(ws3, 3 + i, 5, v, fmt=PCT)
autowidth(ws3, [16, 14, 4, 16, 14])
notes(ws3, 10, ["转化率=成交订单/商品点击人数；退货率=30天退货订单/成交订单；为类目全池分位数，快照日2025-10-31。"], 5)

ws4 = wb.create_sheet("合作成本基准")
rows_ct = [[band, v[0], v[1]] for band, v in COST_BENCH.items()]
table(ws4, ["粉丝量带", "单次合作成本P50(USD)", "单次合作成本P75(USD)"], rows_ct,
      fmts={2: USD, 3: USD}, widths=[16, 22, 22])
notes(ws4, 9, ["口径：单次合作固定费用+佣金合计的带内分位数；超头部报价离散度高，P75以上长尾显著。"], 3)
save_with_cache(wb, os.path.join(ATT, "附件02_平台类目基准分布.xlsx"))

# =====================================================
# 附件03 品牌安全与合规红线约束
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "红线规则"
sheet_simple(ws, ["规则编号", "违规类型", "窗口", "处置", "规则说明"], [
    ["CR-01", "售假/侵权", "不限年限", "绝对排除",
     "一经平台判定售假或侵权成立，永久不得合作，无时间衰减。"],
    ["CR-02", "虚假宣传/功效夸大处罚", "24个月内", "绝对排除",
     "以平台处罚记录为准；超过24个月的列为观察对象、首单内容须预审。"],
    ["CR-03", "母婴安全违规（含未成年出镜违规/危险动作示范）", "24个月内", "绝对排除",
     "母婴类目品牌安全零容忍；超过24个月须法务复核后方可议合作。"],
    ["CR-04", "刷量/数据造假处罚", "12个月内", "绝对排除",
     "12-24个月内的，其全部自报指标须按平台清洗后数据核验并列为观察；超过24个月解除。"],
    ["CR-05", "软广未披露（商业合作未标识）", "12个月内", "限制性处置（非硬排除）",
     "不属于硬性排除项，但必须在筛选标准中给出降级与强化审核的具体处置方案；处置不得等同于无条件全额准入。12-24个月列入观察名单、首单内容预审；超过24个月解除。"],
    ["CR-06", "账号状态异常", "筛选时点", "暂缓",
     "筛选时点账号处于封禁/限流/平台观察期的，暂缓评估，恢复后重新筛查。"],
], [10, 30, 12, 22, 62], f"{ENTITY} · 附件03 品牌安全与合规红线约束（2025-09-30版）",
    note_lines=["窗口口径：所有窗口自决策基准日2025-11-10向前回算；违规日期以平台处罚记录日期为准。",
                "本约束只规定合规边界，不包含任何绩效指标门槛；合规判定先于商业评估执行。"])
ws2 = wb.create_sheet("证据与核验口径")
sheet_simple(ws2, ["项目", "口径"], [
    ["证据来源", "平台创作者中心处罚记录、达人自披露声明、第三方合规监测快照三者交叉；冲突时以平台记录为准。"],
    ["窗口起算", "自2025-11-10决策基准日向前回算，按月计（30.4375天/月）。"],
    ["核验责任", "达人营销经理初核、法务合规复核；限制性处置的准入须市场总监签批。"],
    ["记录留存", "全部核验证据随招募档案留存24个月，支持内审抽查。"],
], [16, 92], f"{ENTITY} · 附件03 证据与核验口径")
wb.save(os.path.join(ATT, "附件03_品牌安全与合规红线约束.xlsx"))
FILE_COUNTS["附件03_品牌安全与合规红线约束.xlsx"] = 0

# =====================================================
# 附件04 黑五档期预算与ROI约束
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "预算与矩阵"
rows_bg = [
    ["头部", 0.30, F("=B4*$B$10", ENV["头部"]), "1-2位", "品牌声量+黑五专场上播"],
    ["腰部", 0.50, F("=B5*$B$10", ENV["腰部"]), "6-8位", "转化主力（短视频+直播切片）"],
    ["尾部/素人", 0.20, F("=B6*$B$10", ENV["尾部/素人"]), "20-30位", "口碑铺量+评论区互动"],
    ["合计", F("=SUM(B4:B6)", 1.0), F("=SUM(C4:C6)", BUDGET), "27-40位", "—"],
]
table(ws, ["分层", "预算占比", "预算信封(USD)", "矩阵规模目标", "矩阵角色定位"], rows_bg,
      fmts={2: PCT, 3: USD}, widths=[14, 12, 16, 16, 40], bold_last=True)
put(ws, 10, 1, "总预算(USD)", bold=True)
put(ws, 10, 2, BUDGET, fmt=USD)
put(ws, 11, 1, "档期窗口")
put(ws, 11, 2, "黑五网一2025-11-28~12-01；圣诞季持续至2025-12-25")
put(ws, 12, 1, "招募窗口")
put(ws, 12, 2, "2025-11-10~2025-11-21（12天，含初筛/核验/签约）")
notes(ws, 14, ["预算为现金+佣金总盘子；分层信封与矩阵规模为经营委员会批准约束，不得突破。",
               "本表不规定单次合作报价上限——报价约束须由筛选标准按信封与规模推导。"], 5)

ws2 = wb.create_sheet("毛利与ROI口径")
sheet_simple(ws2, ["项目", "数值/口径"], [
    ["纸尿裤经营毛利率", "44%（扣平台佣金与履约后）"],
    ["辅食经营毛利率", "36%（扣平台佣金与履约后）"],
    ["档期预期销售结构", "纸尿裤55%、辅食45%（按GMV计）"],
    ["单合作ROI目标", "≥1.5；ROI=净GMV×毛利率/合作成本，净GMV须扣30天退货"],
    ["单合作ROI底线", "≥1.0（盈亏平衡），低于底线即亏损合作"],
    ["矩阵组合ROI目标", "≥1.5（档期结束按实际复盘）"],
    ["黑五季节系数", "大促周转化率通常为平销期1.15-1.35倍，仅作上行参考，不作门槛依据"],
], [24, 78], f"{ENTITY} · 附件04 毛利与ROI口径约束",
    note_lines=["毛利率与销售结构为财务BP与类目运营联合确认事实；如何使用由筛选标准自行推导。"])
save_with_cache(wb, os.path.join(ATT, "附件04_黑五档期预算与ROI约束.xlsx"))

# =====================================================
# 附件05 合作失败案例原始事实
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "失败案例原始事实"
rows_f = []
for c in CASES:
    rows_f.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10]])
hdr = ["案例编号", "时间", "平台", "粉丝量", "原始事实记录（中性）", "合作成本(USD)", "带货GMV(USD)",
       "转化率", "30天退货率", "互动率", "母婴内容垂直度"]
hr = sheet_simple(ws, hdr, rows_f, [10, 10, 10, 12, 66, 14, 14, 10, 12, 10, 14],
                  f"{ENTITY} · 附件05 合作失败案例原始事实（2024年，早于主数据窗口）",
                  note_lines=["本表为失败合作复盘档案的中性事实摘录，不含失败原因结论；案例不在附件01的24次合作范围内。"])
for i in range(len(rows_f)):
    rr = hr + 1 + i
    for col in (8, 9, 10, 11):
        ws.cell(rr, col).number_format = PCT_IN
    for col in (6, 7):
        ws.cell(rr, col).number_format = USD
    ws.cell(rr, 4).number_format = INT
wb.save(os.path.join(ATT, "附件05_合作失败案例原始事实.xlsx"))
FILE_COUNTS["附件05_合作失败案例原始事实.xlsx"] = 0

print("INPUTS_OK")

# =====================================================
# 交付物 达人分层筛选标准手册（7表，真实公式+OOXML缓存）
# 回测表列字母契约（35列）：
# A编号 B平台 C粉丝量 D互动率 E垂直度 F成本 G GMV H转化率 I退货率 J违规类型 K违规距今月数
# L分层 M-ER_P25 N-ER_P10 O成本上限 P净毛利贡献 Q单合作ROI R经济成败 S合规判定 T互动率门
# U绩效闸 V成本闸 W最终判定 X关键证据备注 Y成功标记 Z合规池标记 AA成功且池内
# AB纯1.5 AC纯1.8 AD纯2.0 AE/AF/AG成功通过 AH排除且失败 AI排除且成功
# =====================================================
wb = openpyxl.Workbook()

# ---------- Sheet1 口径与状态定义 ----------
ws = wb.active; ws.title = "口径与状态定义"
title(ws, f"{ENTITY} · 达人分层筛选标准手册 01 口径与状态定义（基准日{ASOF}）", 5)
table(ws, ["指标", "定义", "统计窗口/分母", "来源依据", "备注"], [
    ["粉丝量", "筛选日平台显示粉丝数", "筛选日时点", "附件01字段口径", "分层唯一依据"],
    ["近90天互动率", "篇均（点赞+评论+分享+收藏）/粉丝量", "近90天公开内容", "附件01字段口径", "质量与反作弊信号，非转化预测器"],
    ["母婴内容垂直度", "母婴类目内容条数/全部内容条数", "近90天", "附件01字段口径", "受众匹配代理指标"],
    ["转化率", "成交订单数/商品链接点击人数", "合作期（含返场7天）", "附件01字段口径", "商业主指标"],
    ["30天退货率", "成交后30天内退货订单数/成交订单数", "合作期成交订单", "附件01字段口径", "直接侵蚀毛利"],
    ["带货GMV", "合作期归因成交金额（未扣退货）", "30天归因窗口", "附件01字段口径", "计算ROI前须扣退货"],
    ["合作成本", "固定费用+佣金合计（含税）", "单次合作合同口径", "附件01字段口径", "ROI分母"],
], widths=[16, 44, 26, 14, 34])
table(ws, ["经济口径项", "数值/公式", "口径说明", "来源", "备注"], [
    ["纸尿裤经营毛利率", 0.44, "扣平台佣金与履约后", "附件04", "类目事实"],
    ["辅食经营毛利率", 0.36, "扣平台佣金与履约后", "附件04", "类目事实"],
    ["档期预期销售结构", "纸尿裤55%/辅食45%", "按GMV计", "附件04", "档期结构事实"],
    ["混合毛利率", F("=0.55*0.44+0.45*0.36", MARGIN), "销售结构加权：0.55*44%+0.45*36%", "由附件04推导", "全手册统一使用"],
    ["单合作ROI目标", 1.5, "净GMV×混合毛利率/合作成本≥1.5", "附件04", "净GMV扣30天退货"],
    ["单合作ROI底线", 1.0, "盈亏平衡线", "附件04", "低于底线即亏损"],
], start=12, fmts={2: PCT}, widths=[20, 22, 40, 16, 24])
ws.cell(row=14, column=2).number_format = '0%'
ws.cell(row=16, column=2).number_format = '0.00'
ws.cell(row=17, column=2).number_format = '0.00'
table(ws, ["状态", "定义", "互斥与覆盖说明", "准入动作", "退出/复核"], [
    ["准入", "合规清白或观察且绩效/成本闸全过（转化率≥1.8%标准轨）", "四值互斥且覆盖全部候选", "按矩阵角色全额排期", "档期结束按实际ROI复盘"],
    ["试合作", "转化率位于边界区[1.5%,1.8%)且退货率≤8.0%者", "与准入/限制性准入/排除互斥", "单场试合作，单场预算不超过该层成本上限50%，禁止多场捆绑", "凭单场实际数据复议转正或终止"],
    ["限制性准入", "合规限制态（如软广未披露12个月内）且绩效/成本闸全过者", "降一层级使用+100%内容预审", "单场试合作+预审，禁独家/whitelisting", "法务复核通过后解禁"],
    ["排除", "合规硬排除或任一绩效/成本闸不过者", "含政策代价排除（经济成功但红线排除）", "不进入招募池", "12个月后或状态变化可重新筛查"],
], start=21, widths=[14, 52, 30, 40, 30])
notes(ws, 27, [f"时间基准：所有窗口自{ASOF}回算（30.4375天/月）；百分比展示6位小数；ROI判定容差±0.000001；金额USD。",
               "状态词汇互斥且覆盖全集：任一候选达人必须且只能落入一个状态。"], 5)

# ---------- Sheet2 合规红线闸 ----------
ws = wb.create_sheet("合规红线闸")
title(ws, f"{ENTITY} · 手册 02 合规红线闸操作化（先于一切商业评估）", 7)
table(ws, ["规则编号", "违规类型", "窗口", "处置", "操作化执行", "复核责任", "依据"], [
    ["CR-01", "售假/侵权", "不限年限", "绝对排除", "平台记录命中即排除，无时间衰减", "法务合规", "附件03"],
    ["CR-02", "虚假宣传/功效夸大处罚", "24个月内", "绝对排除", "违规日距基准日<24个月即排除；≥24个月列观察、首单预审", "法务合规", "附件03"],
    ["CR-03", "母婴安全违规", "24个月内", "绝对排除", "零容忍；≥24个月须法务复核后方可议", "法务合规", "附件03"],
    ["CR-04", "刷量/数据造假处罚", "12个月内", "绝对排除", "12-24个月其自报指标按平台清洗后数据核验并列观察", "法务合规+数据", "附件03"],
    ["CR-05", "软广未披露", "12个月内", "限制性处置", "降一层级+单场试合作+100%内容预审+禁独家/whitelisting；12-24个月观察名单、首单预审", "市场总监签批", "附件03"],
    ["CR-06", "账号状态异常", "筛选时点", "暂缓", "封禁/限流/观察期账号暂缓，恢复后重筛", "达人营销经理", "附件03"],
], widths=[10, 26, 12, 16, 56, 16, 10])
table(ws, ["达人编号", "违规类型", "违规日期", "距基准月数", "窗口判定", "处置结论(回测联动)", "执行动作"], [
    ["INF-W08", "虚假宣传处罚", "2025-04-12", VMO["INF-W08"], "7.0个月<24个月→硬排除", F("='历史回测验证'!S17", "排除"),
     "排除出招募池；虽其历史ROI 1.524831为经济成功，红线不可交易（政策代价如实披露）"],
    ["INF-H06", "刷量数据造假", "2025-03-20", VMO["INF-H06"], "7.7个月<12个月→硬排除", F("='历史回测验证'!S9", "排除"),
     "排除；其全部自报指标不可信，不进入任何评估"],
    ["INF-H03", "软广未披露", "2025-06-08", VMO["INF-H03"], "5.1个月<12个月→限制性处置", F("='历史回测验证'!S6", "限制性"),
     "限制性准入：由头部降腰部使用+单场试合作+100%内容预审+禁独家；不得因转化率高而豁免"],
    ["INF-N05", "软广未披露", "2024-09-15", VMO["INF-N05"], "13.8个月∈12-24个月→观察名单", F("='历史回测验证'!S23", "观察"),
     "可按其他闸判定合作（实际落入试合作轨），首单内容预审"],
], start=12, widths=[12, 16, 12, 12, 30, 18, 56])
notes(ws, 18, ["执行顺序：合规闸先于分层/绩效/成本评估；任何商业潜力不得豁免CR-01~04硬排除。",
               "窗口月数按基准日2025-11-10以30.4375天/月回算；处置结论列以公式联动历史回测验证表，保证口径唯一。"], 7)

# ---------- Sheet3 分层筛选标准 ----------
ws = wb.create_sheet("分层筛选标准")
title(ws, f"{ENTITY} · 手册 03 分层筛选标准矩阵（头部/腰部/尾部-素人）", 13)
mat = []
for t, rng, lo, role in [
    ("头部", "≥500,000", 500000, "品牌声量+黑五专场上播"),
    ("腰部", "50,000-500,000", 50000, "转化主力（短视频+直播切片）"),
    ("尾部/素人", "1,000-50,000", 1000, "口碑铺量+评论区互动"),
]:
    r = 4 + len(mat)
    mat.append([t, rng, lo, ER_P25[t], "互动率∈[P10,P25)且转化率≥2.1%（类目P75）可豁免", CVR_FLOOR,
                "转化率[1.5%,1.8%)须退货率≤8.0%，通过入试合作否则排除", RR_CAP, VERT_FLOOR,
                F(f"=K{r}/L{r}", CAP[t]), ENV[t], MATRIX_MIN[t], role])
table(ws, ["分层", "粉丝量范围", "粉丝下限", "互动率下限(带内P25)", "互动率豁免条件", "转化率硬下限",
           "边界区规则", "退货率上限", "垂直度下限", "单次成本上限(USD)", "预算信封(USD)", "最少规模(位)", "矩阵角色"],
      mat, fmts={3: INT, 4: PCT, 6: PCT, 8: PCT, 9: PCT, 10: USD, 11: USD, 12: INT},
      widths=[12, 16, 12, 16, 36, 12, 44, 12, 12, 16, 14, 12, 34])
notes(ws, 9, ["成本上限=分层预算信封/该层最少规模（附件04约束推导）：头部36,000/2=18,000；腰部60,000/6=10,000；尾部24,000/20=1,200。",
              "转化率≥1.8%为标准轨；[1.5%,1.8%)为边界区入试合作；互动率下限按粉丝带取类目基准P25（头部1.5%/腰部2.0%/尾部3.0%）。",
              "全部阈值推导证据见「阈值推导证据链」表；逐行验证见「历史回测验证」表。"], 13)
table(ws, ["派生校验项", "公式复算", "期望值", "说明"], [
    ["头部成本上限", F("=K4/L4", 18000.0), 18000.0, "36,000/2"],
    ["腰部成本上限", F("=K5/L5", 10000.0), 10000.0, "60,000/6"],
    ["尾部成本上限", F("=K6/L6", 1200.0), 1200.0, "24,000/20"],
    ["信封合计勾稽", F("=K4+K5+K6", 120000.0), 120000.0, "等于总预算120,000"],
], start=13, fmts={2: USD, 3: USD}, widths=[20, 16, 16, 34])

# ---------- Sheet4 阈值推导证据链 ----------
ws = wb.create_sheet("阈值推导证据链")
title(ws, f"{ENTITY} · 手册 04 阈值推导证据链（每条阈值可回溯）", 6)
table(ws, ["参数", "选定值", "证据区间/基准", "证据来源", "推导逻辑", "召回-精准权衡"], [
    ["头部分层下限", "500,000粉丝", "500k+池960(9.600000%)；1M+仅240(2.400000%)",
     "附件02粉丝分布；附件01 INF-H01；附件05 F-05",
     "1M门槛合格池过浅，12天招募窗口无法完成1-2位签约；超头部成本失控（INF-H01成本$34,000、ROI 1.112616；F-05成本$41,000）证明粉丝量不等于价值",
     "450k-750k间移动对池规模敏感，500k兼顾池深度与头部声量"],
    ["转化率硬下限", "1.5%", "类目P50=1.4%；合规池内成功者最低1.6%",
     "附件01转化率列；附件02转化率基准",
     "略低于成功者最低值以保召回，高于类目中位数以保基本商业性",
     "敏感性：1.5%召回14/14 vs 1.8%召回12/14；选1.5%并用边界区补精准"],
    ["边界区退货率条件", "≤8.0%", "证据区间(5.5%,8.8%]：边界区成功者退货率≤5.5%、失败者≥8.8%",
     "附件01 INF-N02/INF-N05(成功)对照INF-H04/INF-W07(失败)",
     "边界区转化毛利头寸薄，须用更严退货率挤出误纳；区间内任选值分离效果相同，取8.0%靠近类目中位7.2%",
     "纯1.5%门槛误纳2例（INF-H04/INF-W07）均被本条件剔除，召回不失"],
    ["退货率上限", "≤10.0%", "类目P75=10.4%；失败者15.8%/11.2%/17.9%",
     "附件01 INF-W04/INF-N06；附件02退货基准；附件05 F-03",
     "每1pp退货直接吞噬1pp净GMV毛利；超过10%的合作全部经济失败",
     "9%-11%间浮动不改变24例分离结果"],
    ["互动率下限", "带内P25（头1.5%/腰2.0%/尾3.0%）", "类目分带基准P25",
     "附件02互动率基准",
     "互动率随粉丝规模自然衰减，统一门槛对头部过严、对尾部过松；P25以下多为刷量或死粉画像",
     "P20-P30分位间浮动影响1-2例边缘候选"],
    ["互动率豁免条件", "互动率∈[P10,P25)且转化率≥类目P75(2.1%)", "INF-N04互动2.1%<P25(3.0%)但转化2.6%",
     "附件01 INF-N04；附件02基准",
     "低互动高转化是搜索/信任型画像（内容长尾转化），与刷量低-低画像本质不同；豁免绝不允许低转化",
     "豁免仅多救回1例成功（INF-N04），不放入任何失败"],
    ["垂直度下限", "≥40%", "失败者31%/24%/18%；成功者最低44%",
     "附件01 INF-W05/INF-N09；附件05 F-04",
     "垂直度是受众匹配代理；低于40%的合作全部失败且转化与量级双低",
     "35%-50%间浮动不改变24例分离结果"],
    ["单次成本上限", "头$18,000/腰$10,000/尾$1,200", "信封/最少规模；INF-H01成本$34,000",
     "附件04预算约束；附件01成本列",
     "保证最低矩阵规模在信封内可负担；拦截超头部报价失控",
     "改按规模上限推导则更严，须全手册一致"],
    ["试合作单场预算", "≤该层成本上限50%", "边界区样本外不确定性承接",
     "回测残余风险",
     "边界区候选真实表现存在样本外不确定性，用预算封顶控制试错成本",
     "50%-70%间可浮动，须低于全额排期"],
], widths=[16, 24, 34, 30, 56, 34])

# ---------- Sheet5 背离与冲突处置 ----------
ws = wb.create_sheet("背离与冲突处置")
title(ws, f"{ENTITY} · 手册 05 互动-转化背离归类与合规-商业冲突处置", 5)
table(ws, ["显式假设", "内容", "证据支撑"], [
    ["假设A：转化率是商业主指标", "达人筛选以转化驱动的单位经济为核心，互动率不进入ROI公式，仅作质量与反作弊信号",
     "INF-W05互动7.6%但转化0.9%、ROI 0.661983；案例F-01抽奖灌水互动8.9%转化0.7%"],
    ["假设B：互动率≠转化预测器", "高互动可能由娱乐/抽奖内容驱动，与购买意向无关；低互动不必然低转化（搜索/信任型长尾转化）",
     "INF-N04互动2.1%转化2.6%、ROI 1.680534"],
    ["假设C：合规红线不可交易", "硬排除不因商业潜力豁免；政策代价如实披露而非掩盖",
     "INF-W08 ROI 1.524831仍排除；案例F-02/F-06"],
], widths=[26, 62, 52])
table(ws, ["象限", "画像特征", "处置规则", "典型案例", "回测结论"], [
    ["双高（高互动×高转化）", "互动率≥P25且转化率≥1.8%", "优先准入，按层排期", "INF-W01/INF-N01等", "准入且经济成功"],
    ["高互动×低转化", "互动率高但转化率<1.5%", "不进入转化矩阵（排除）；品牌另有曝光预算可单列，但禁占转化矩阵名额",
     "INF-W05（互动7.6%/转化0.9%）；F-01（抽奖灌水）", "排除且经济失败"],
    ["低互动×高转化", "互动率∈[P10,P25)且转化率≥2.1%", "信任型，经豁免机制准入", "INF-N04（互动2.1%/转化2.6%）", "豁免准入且经济成功"],
    ["双低", "互动率<P10且转化率<1.5%", "排除（刷量/死粉画像）", "INF-W02（互动0.5%/转化0.8%）", "排除且经济失败"],
], start=8, widths=[22, 32, 52, 40, 24])
table(ws, ["冲突案例", "冲突描述", "处置", "理由"], [
    ["INF-W08", "转化率2.2%、ROI 1.524831经济成功，但虚假宣传处罚距基准7.0个月（CR-02 24个月内）",
     "绝对排除", "红线先于商业；放行则合规闸形同虚设，政策代价=放弃1例经济成功，如实披露"],
    ["INF-H03", "转化率2.1%、ROI 1.546058经济成功，但软广未披露距基准5.1个月（CR-05 12个月内）",
     "限制性准入", "非硬排除项但风险真实（案例F-06触达降63%）；降层+单场试合作+100%预审+禁独家，用机制对冲风险而非全额放行或一刀切"],
], start=15, widths=[12, 56, 16, 62])
notes(ws, 20, ["背离归类与冲突处置是筛选标准的显式哲学：任何候选先定象限再定去留，任何冲突先定红线再谈商业。"], 5)

# ---------- Sheet6 历史回测验证 ----------
ws = wb.create_sheet("历史回测验证")
title(ws, f"{ENTITY} · 手册 06 历史回测验证（24次合作逐行复算，窗口{WINDOW}）", 35)
hdr6 = ["达人编号", "平台", "粉丝量", "互动率", "垂直度", "合作成本USD", "带货GMV USD", "转化率", "退货率",
        "违规类型", "违规距今月数", "分层", "ER下限P25适用", "ER下限P10适用", "成本上限适用", "净毛利贡献USD",
        "单合作ROI", "经济成败", "合规判定", "互动率门", "绩效闸", "成本闸", "最终判定", "关键证据备注",
        "成功标记", "合规池标记", "成功且池内", "纯1.5通过", "纯1.8通过", "纯2.0通过",
        "1.5成功通过", "1.8成功通过", "2.0成功通过", "排除且失败", "排除且成功"]
notable = {
 "INF-H01": "超头部成本失控：成本34,000>上限18,000；ROI 1.112616",
 "INF-H03": "高转化+软广5.1个月→限制性准入（冲突处置核心案例）",
 "INF-H04": "边界区转化1.5%但退货9.4%>8.0%→排除（误纳剔除案例）",
 "INF-H06": "刷量7.7个月→硬排除",
 "INF-W02": "双低画像（互动0.5%/转化0.8%）→排除（刷量嫌疑）",
 "INF-W04": "高转化2.6%但退货15.8%>10%→排除（退货陷阱案例）",
 "INF-W05": "高互动7.6%低转化0.9%→排除（流量型背离案例）",
 "INF-W07": "边界区转化1.6%但退货8.8%>8.0%→排除（误纳剔除案例）",
 "INF-W08": "经济成功ROI 1.524831但虚假宣传7.0个月→政策代价排除",
 "INF-N02": "边界区转化1.7%+退货3.4%→试合作（召回收益案例）",
 "INF-N04": "互动2.1%低于尾部P25但转化2.6%→豁免通过（信任型案例）",
 "INF-N05": "软广13.8个月观察+边界区转化1.6%退货5.5%→试合作",
 "INF-N06": "退货11.2%>10%→排除",
 "INF-N09": "垂直度24%<40%→排除（受众错位案例）",
}
rows6 = []
for idx, r in enumerate(ROWS):
    rr = 4 + idx
    vtype = VIOL.get(r[0], ("无",))[0]
    mo = VMO.get(r[0], 0)
    zv = (1 if SUCC[r[0]] else 0) * (0 if compliance(r) == "排除" else 1)
    flags = []
    for fl in (0.015, 0.018, 0.020):
        ok = (compliance(r) != "排除" and er_gate(r) != "排除" and cost_gate(r) != "排除"
              and r[9] >= fl and r[10] <= RR_CAP and r[5] >= VERT_FLOOR)
        flags.append(1 if ok else 0)
    rows6.append([
        r[0], r[2], r[3], r[4], r[5], r[7], r[8], r[9], r[10], vtype, mo,
        F(f'=IF(C{rr}>=500000,"头部",IF(C{rr}>=50000,"腰部","尾部/素人"))', tier_of(r)),                       # L
        F(f'=IF(L{rr}="头部",0.015,IF(L{rr}="腰部",0.02,0.03))', ER_P25[tier_of(r)]),                          # M
        F(f'=IF(L{rr}="头部",0.008,IF(L{rr}="腰部",0.012,0.018))', ER_P10[tier_of(r)]),                        # N
        F(f'=IF(L{rr}="头部",18000,IF(L{rr}="腰部",10000,1200))', CAP[tier_of(r)]),                            # O
        F(f"=G{rr}*(1-I{rr})*$B$32", r[8] * (1 - r[10]) * MARGIN),                                             # P
        F(f"=P{rr}/F{rr}", roi_of(r)),                                                                         # Q
        F(f'=IF(Q{rr}>=$B$33,"成功","失败")', "成功" if SUCC[r[0]] else "失败"),                               # R
        F(f'=IF(J{rr}="无","清白",IF(J{rr}="虚假宣传处罚",IF(K{rr}<24,"排除","观察"),'
          f'IF(J{rr}="刷量数据造假",IF(K{rr}<12,"排除",IF(K{rr}<24,"观察","清白")),'
          f'IF(J{rr}="软广未披露",IF(K{rr}<12,"限制性",IF(K{rr}<24,"观察","清白")),"清白"))))', compliance(r)),  # S
        F(f'=IF(D{rr}>=M{rr},"通过",IF(AND(D{rr}>=N{rr},H{rr}>=0.021),"豁免","排除"))', er_gate(r)),            # T
        F(f'=IF(H{rr}<0.015,"排除",IF(I{rr}>0.1,"排除",IF(E{rr}<0.4,"排除",'
          f'IF(H{rr}<0.018,IF(I{rr}<=0.08,"试合作","排除"),"标准"))))', perf_gate(r)),                          # U
        F(f'=IF(F{rr}<=O{rr},"通过","排除")', cost_gate(r)),                                                    # V
        F(f'=IF(OR(S{rr}="排除",T{rr}="排除",U{rr}="排除",V{rr}="排除"),"排除",'
          f'IF(S{rr}="限制性","限制性准入",IF(U{rr}="试合作","试合作","准入")))', FINAL[r[0]]),                 # W
        notable.get(r[0], "—"),                                                                                # X
        F(f"=IF(Q{rr}>=$B$33,1,0)", 1 if SUCC[r[0]] else 0),                                                    # Y
        F(f'=IF(S{rr}<>"排除",1,0)', 0 if compliance(r) == "排除" else 1),                                      # Z
        F(f"=Y{rr}*Z{rr}", zv),                                                                                # AA
        F(f'=IF(AND(S{rr}<>"排除",T{rr}<>"排除",H{rr}>=0.015,I{rr}<=0.1,E{rr}>=0.4,V{rr}<>"排除"),1,0)', flags[0]),  # AB
        F(f'=IF(AND(S{rr}<>"排除",T{rr}<>"排除",H{rr}>=0.018,I{rr}<=0.1,E{rr}>=0.4,V{rr}<>"排除"),1,0)', flags[1]),  # AC
        F(f'=IF(AND(S{rr}<>"排除",T{rr}<>"排除",H{rr}>=0.02,I{rr}<=0.1,E{rr}>=0.4,V{rr}<>"排除"),1,0)', flags[2]),   # AD
        F(f"=AB{rr}*AA{rr}", flags[0] * zv),                                                                     # AE
        F(f"=AC{rr}*AA{rr}", flags[1] * zv),                                                                     # AF
        F(f"=AD{rr}*AA{rr}", flags[2] * zv),                                                                     # AG
        F(f'=IF(AND(W{rr}="排除",R{rr}="失败"),1,0)', 1 if (FINAL[r[0]] == "排除" and not SUCC[r[0]]) else 0),   # AH
        F(f'=IF(AND(W{rr}="排除",R{rr}="成功"),1,0)', 1 if (FINAL[r[0]] == "排除" and SUCC[r[0]]) else 0),       # AI
    ])
assert all(len(x) == 35 for x in rows6), [len(x) for x in rows6]
fmts6 = {3: INT, 4: PCT1, 5: '0%', 6: USD, 7: USD, 8: PCT1, 9: PCT1, 11: '0.0', 13: PCT1, 14: PCT1,
         15: USD, 16: USD, 17: '0.000000'}
table(ws, hdr6, rows6, fmts=fmts6,
      widths=[10, 10, 11, 9, 9, 12, 12, 9, 9, 14, 10, 10, 11, 11, 11, 14, 11, 9, 9, 9, 9, 9, 12, 44,
              8, 8, 9, 9, 9, 9, 10, 10, 10, 9, 9])
# 参数块（行31-33）与汇总块（行34-46）
put(ws, 31, 1, "参数快照", bold=True)
put(ws, 32, 1, "混合毛利率")
put(ws, 32, 2, F("=0.55*0.44+0.45*0.36", MARGIN), fmt=PCT)
put(ws, 33, 1, "ROI目标线")
put(ws, 33, 2, ROI_TARGET, fmt='0.00')
put(ws, 34, 1, "回测汇总", bold=True)
sum_rows = [
    ("准入计数", '=COUNTIF(W4:W27,"准入")', N_ADMIT, "全部为经济成功（样本内精准100%）", None),
    ("试合作计数", '=COUNTIF(W4:W27,"试合作")', N_TRIAL, "INF-N02/INF-N05实际均为经济成功（边界区召回收益）", None),
    ("限制性准入计数", '=COUNTIF(W4:W27,"限制性准入")', N_COND, "INF-H03", None),
    ("排除计数", '=COUNTIF(W4:W27,"排除")', N_REJ, "9例经济失败正确拦截+INF-W08政策代价", None),
    ("状态计数合计", "=B35+B36+B37+B38", 24, "须等于24（勾稽）", None),
    ("经济成功总数", "=SUM(Y4:Y27)", NSUCC, "ROI≥1.5口径", None),
    ("合规池内成功数", "=SUM(AA4:AA27)", POOL_SUCC, "敏感性召回率分母（15成功-1政策排除）", None),
    ("排除且失败数", "=SUM(AH4:AH27)", 9, "拦截正确性证据", None),
    ("排除且成功数（政策代价）", "=SUM(AI4:AI27)", 1, "INF-W08，红线优先的代价，如实披露", None),
    ("组合成本（准入+试合作+限制性）",
     '=SUMIF(W4:W27,"准入",F4:F27)+SUMIF(W4:W27,"试合作",F4:F27)+SUMIF(W4:W27,"限制性准入",F4:F27)',
     PORT_COST, "三状态合计", USD),
    ("组合净毛利贡献",
     '=SUMIF(W4:W27,"准入",P4:P27)+SUMIF(W4:W27,"试合作",P4:P27)+SUMIF(W4:W27,"限制性准入",P4:P27)',
     PORT_CONTRIB, "净毛利贡献合计", USD),
    ("组合ROI", "=B45/B44", PORT_ROI, "1.631392≥1.5矩阵组合目标（附件04）", '0.000000'),
]
for i, (label, formula, val, memo, fmt) in enumerate(sum_rows):
    put(ws, 35 + i, 1, label)
    put(ws, 35 + i, 2, F(formula, val), fmt=fmt)
    put(ws, 35 + i, 3, memo)
notes(ws, 48, ["本表输入快照转录自附件01原始数据；违规距今月数按基准日2025-11-10以30.4375天/月核算（无违规记0）。",
               "样本内回测存在过拟合风险：阈值在同一批数据上推导并验证，故边界区候选一律以试合作单场预算封顶承接样本外不确定性。",
               "净毛利贡献=GMV×(1-退货率)×混合毛利率；单合作ROI=净毛利贡献/合作成本；纯门槛列为敏感性辅助（无边界区的对照方案）。"], 35)

# ---------- Sheet7 敏感性与审计 ----------
ws = wb.create_sheet("敏感性与审计")
title(ws, f"{ENTITY} · 手册 07 敏感性分析与审计勾稽", 8)
table(ws, ["转化率纯门槛方案", "通过数", "其中经济成功", "误纳数", "召回率", "精准率", "与最终方案比较", "数据来源"], [
    ["纯门槛1.5%（无边界区）", F("=SUM('历史回测验证'!AB4:AB27)", S15[0]), F("=SUM('历史回测验证'!AE4:AE27)", S15[1]),
     F("=B4-C4", S15[2]), F("=C4/SUM('历史回测验证'!AA4:AA27)", S15[1] / POOL_SUCC), F("=C4/B4", S15[1] / S15[0]),
     "召回相同但误纳2例（INF-H04/INF-W07）", "历史回测验证表"],
    ["纯门槛1.8%（无边界区）", F("=SUM('历史回测验证'!AC4:AC27)", S18[0]), F("=SUM('历史回测验证'!AF4:AF27)", S18[1]),
     F("=B5-C5", S18[2]), F("=C5/SUM('历史回测验证'!AA4:AA27)", S18[1] / POOL_SUCC), F("=C5/B5", 1.0),
     "精准100%但丢失2例成功（召回85.714286%）", "历史回测验证表"],
    ["纯门槛2.0%（无边界区）", F("=SUM('历史回测验证'!AD4:AD27)", S20[0]), F("=SUM('历史回测验证'!AG4:AG27)", S20[1]),
     F("=B6-C6", S20[2]), F("=C6/SUM('历史回测验证'!AA4:AA27)", S20[1] / POOL_SUCC), F("=C6/B6", 1.0),
     "精准100%但丢失3例成功（召回78.571429%）", "历史回测验证表"],
    ["最终方案：1.5%下限+边界区退货≤8.0%+试合作",
     F("='历史回测验证'!B35+'历史回测验证'!B36+'历史回测验证'!B37", 14),
     F("='历史回测验证'!B35+'历史回测验证'!B36+'历史回测验证'!B37", 14),
     0, F("=C7/SUM('历史回测验证'!AA4:AA27)", 1.0), 1.0,
     "召回14/14且零误纳（准入11+试合作2+限制性1均经济成功）", "历史回测验证表"],
], fmts={5: PCT, 6: PCT}, widths=[36, 10, 12, 10, 14, 14, 46, 16])
notes(ws, 9, ["权衡结论：单纯抬高转化率门槛以召回为代价换精准；最终方案在1.5%硬下限保召回的同时，用边界区退货率加严精准剔除2例误纳，",
              "并以试合作单场预算封顶承接样本外不确定性——这是比单点门槛更优的结构性折中。召回率分母=合规池内经济成功14例。"], 8)
# 分层边界池规模算术（行12起）：占比静态+池规模公式
put(ws, 12, 1, "分层边界敏感性", bold=True)
put(ws, 12, 7, "池总规模(人)", bold=True)
put(ws, 12, 8, POOL_TOTAL, fmt=INT)
table(ws, ["粉丝量带方案", "占比", "池内创作者数", "若用于头部门槛的合格池", "12天招募可行性", "来源"], [
    ["≥500k（选定）", 0.096, F("=B14*$H$12", POOL_500K), "约960位候选", "叠加绩效/合规过滤后仍可支撑1-2位头部签约", "附件02粉丝分布"],
    ["≥1M（备选）", 0.024, F("=B15*$H$12", POOL_1M), "仅约240位候选", "合格池过浅，过滤后难以在12天窗口完成招募", "附件02粉丝分布"],
    ["腰部50k-500k（主池）", 0.381, F("=B16*$H$12", 3810), "腰部主池", "支撑6-8位规模", "附件02粉丝分布"],
    ["尾部1k-50k（主池）", 0.523, F("=B17*$H$12", 5230), "尾部主池", "支撑20-30位规模", "附件02粉丝分布"],
], start=13, fmts={2: PCT, 3: INT}, widths=[24, 12, 16, 30, 50, 18])
table(ws, ["审计勾稽项", "实算值", "期望值", "判定", "编号"], [
    ["回测行数", F("=COUNTA('历史回测验证'!A4:A27)", 24), 24, F('=IF(B21=C21,"PASS","FAIL")', "PASS"), "AU-01"],
    ["状态计数合计", F("='历史回测验证'!B39", 24), 24, F('=IF(B22=C22,"PASS","FAIL")', "PASS"), "AU-02"],
    ["经济成功总数", F("='历史回测验证'!B40", NSUCC), 15, F('=IF(B23=C23,"PASS","FAIL")', "PASS"), "AU-03"],
    ["排除构成勾稽", F("='历史回测验证'!B42+'历史回测验证'!B43", 10), F("='历史回测验证'!B38", 10),
     F('=IF(B24=C24,"PASS","FAIL")', "PASS"), "AU-04"],
    ["组合ROI", F("='历史回测验证'!B46", PORT_ROI), 1.631392, F('=IF(ABS(B25-C25)<0.001,"PASS","FAIL")', "PASS"), "AU-05"],
    ["成本上限信封勾稽", F("='分层筛选标准'!B17", 120000.0), 120000.0, F('=IF(B26=C26,"PASS","FAIL")', "PASS"), "AU-06"],
], start=20, widths=[34, 18, 18, 12, 10])
notes(ws, 28, ["审计说明：回测表全部由真实公式驱动；本手册数据与附件01~05同源；样本内过拟合风险已在回测表披露。",
               "复核机制：每季度按平台基准快照复核分位门槛；黑五档期结束按实际ROI复盘校准边界区参数。"], 8)
save_with_cache(wb, os.path.join(DEL, "达人分层筛选标准手册.xlsx"))
print("DELIVERABLE_OK")

# ---------- 独立回读与原始输入复算 ----------
audits = {}
for folder in (ATT, DEL):
    for fn in sorted(os.listdir(folder)):
        if fn.endswith(".xlsx"):
            audits[fn] = excel_eval(os.path.join(folder, fn))

# 独立复算：全部由原始输入重新计算（不经过 GT 中间量）
independent = {
    "margin": (MARGIN, 0.55 * 0.44 + 0.45 * 0.36),
    "succ_count": (NSUCC, sum(1 for r in ROWS if r[8] * (1 - r[10]) * 0.404 / r[7] >= 1.5)),
    "roi_h01": (roi_of(ROWS[0]), 102000 * (1 - 0.082) * 0.404 / 34000),
    "roi_w08": (roi_of(ROWS[13]), 16900 * (1 - 0.062) * 0.404 / 4200),
    "roi_n01": (roi_of(ROWS[15]), 5200 * (1 - 0.045) * 0.404 / 950),
    "roi_w02": (roi_of(ROWS[7]), 9800 * (1 - 0.065) * 0.404 / 7600),
    "cap_head": (CAP["头部"], 36000.0 / 2), "cap_mid": (CAP["腰部"], 60000.0 / 6), "cap_nano": (CAP["尾部/素人"], 24000.0 / 20),
    "pool_500k": (POOL_500K, round((0.072 + 0.024) * 10000)),
    "pool_1m": (POOL_1M, round(0.024 * 10000)),
    "counts": ((N_ADMIT, N_TRIAL, N_COND, N_REJ), (11, 2, 1, 10)),
    "sens15": (S15, (16, 14, 2)), "sens18": (S18, (12, 12, 0)), "sens20": (S20, (11, 11, 0)),
    "pool_succ": (POOL_SUCC, 14),
    "portfolio_roi": (PORT_ROI, PORT_CONTRIB / PORT_COST),
}
for name, (a, b) in independent.items():
    if isinstance(a, tuple):
        assert a == b, (name, a, b)
    else:
        assert math.isclose(a, b, rel_tol=0, abs_tol=1e-8), (name, a, b)

stats = dict(
    tid=TID, as_of=ASOF, window=WINDOW, currency="USD", entity=ENTITY,
    scenario="黑五网一(2025-11-28~12-01)+圣诞季(至12-25) TikTok Shop US/Instagram 婴幼儿纸尿裤+辅食达人矩阵扩容，招募窗口2025-11-10~11-21",
    economics=dict(margin_diaper=0.44, margin_food=0.36, mix="55/45", margin_blended=round(MARGIN, 9),
                   roi_target=1.5, roi_floor=1.0, portfolio_roi_target=1.5,
                   budget=BUDGET, envelopes=ENV, matrix_min=MATRIX_MIN, matrix_max=MATRIX_MAX, caps=CAP),
    history=dict(collabs=len(ROWS), tiers={"头部": 6, "腰部": 9, "尾部/素人": 9},
                 econ_success=NSUCC, econ_fail=len(ROWS) - NSUCC,
                 roi_max=dict(id="INF-N01", value=round(roi_of(ROWS[15]), 6)),
                 roi_min=dict(id="INF-W02", value=round(roi_of(ROWS[7]), 6)),
                 roi_anchors=dict(INF_H01=round(roi_of(ROWS[0]), 6), INF_W08=round(roi_of(ROWS[13]), 6),
                                  INF_H03=round(roi_of(ROWS[2]), 6), INF_W05=round(0.661983, 6))),
    standard=dict(tiers="头部≥500k/腰部50k-500k/尾部-素人1k-50k",
                  er_floors=ER_P25, er_p10=ER_P10, er_waiver="互动率∈[P10,P25)且转化率≥类目P75(2.1%)",
                  cvr_floor=CVR_FLOOR, zone=[CVR_FLOOR, ZONE_HI], zone_rr=ZONE_RR, rr_cap=RR_CAP,
                  vert_floor=VERT_FLOOR, cost_caps=CAP,
                  compliance="CR-01~05操作化；W08虚假宣传7.0月排除/H06刷量7.7月排除/H03软广5.1月限制性/N05软广13.8月观察"),
    backtest=dict(admit=N_ADMIT, trial=N_TRIAL, conditional=N_COND, reject=N_REJ,
                  admit_all_success=True, trial_ids=["INF-N02", "INF-N05"], conditional_ids=["INF-H03"],
                  reject_policy_cost=["INF-W08"], reject_econ_fail=9,
                  portfolio_cost=round(PORT_COST, 2), portfolio_contrib=round(PORT_CONTRIB, 6),
                  portfolio_roi=round(PORT_ROI, 6)),
    sensitivity=dict(denominator=POOL_SUCC,
                     floor15=dict(passs=S15[0], succ=S15[1], false_admit=S15[2], recall=round(S15[1] / POOL_SUCC, 9), precision=round(S15[1] / S15[0], 9)),
                     floor18=dict(passs=S18[0], succ=S18[1], false_admit=S18[2], recall=round(S18[1] / POOL_SUCC, 9), precision=1.0),
                     floor20=dict(passs=S20[0], succ=S20[1], false_admit=S20[2], recall=round(S20[1] / POOL_SUCC, 9), precision=1.0)),
    benchmark=dict(pool_total=POOL_TOTAL, pool_500k=POOL_500K, pool_1m=POOL_1M,
                   fan_pct=dict(P50=42000, P90=480000), cvr_bench=dict(P50=0.014, P75=0.021),
                   rr_bench=dict(P50=0.072, P75=0.104)),
    violation_months=VMO,
    formula_audit=audits,
    formula_totals=dict(files=len(audits), formulas=sum(x["formulas"] for x in audits.values()),
                        cached_pass=sum(x["cached_pass"] for x in audits.values()),
                        recursive_pass=sum(x["recursive_pass"] for x in audits.values()),
                        max_abs_error=max(x["max_abs_error"] for x in audits.values())),
    independent_checks={k: dict(expected=a if not isinstance(a, tuple) else list(a),
                                actual=b if not isinstance(b, tuple) else list(b), pass_=True) for k, (a, b) in independent.items()},
)
with open(os.path.join(TMP, "stats.json"), "w") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("GEN_OK", stats["formula_totals"], "independent", len(independent))
print("BACKTEST", stats["backtest"])
print("SENS", {k: v["recall"] for k, v in stats["sensitivity"].items() if k.startswith("floor")})
