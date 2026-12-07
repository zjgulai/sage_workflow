#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037440187338539 供应商绩效与退出工作流 > 评估供应商服务表现（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 Q4（2026-10-01~2026-12-31）12 家核心供应商协同服务表现评估。
      只评估协同服务过程，不重复计算交付准时率或来料质量合格率（与同波 T1 交付指标、
      T2 质量指标区隔）：覆盖询报价响应、打样周期、技术资料一次通过、订单确认时效、
      EDI/对账配合、异常升级响应、售后索赔配合、产能预留透明、联合促销供货支持、
      会议行动项关闭 10 个服务维度 + 跨部门投诉协同问题。
      按供应商×品类计算服务得分、响应SLA达成率、资料一次通过率、协同问题关闭率，
      识别服务短板、跨部门投诉集中点与改进优先级，输出供应商服务评分卡与辅导计划。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份真实公式+OOXML缓存 xlsx
      + tmp/spec.json + tmp/stats.json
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

TID = "7709037440187338539"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 10, 1)
PERIOD_END = date(2026, 12, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1          # 92
PERIOD_LABEL = "2026Q4"
ASSESS_DATE = date(2027, 1, 10)
PLAN_DATE = date(2027, 1, 20)
REVIEW_DATE = date(2027, 3, 31)

SCORE_EXCELLENT = Decimal("85")     # >=85 优秀
SCORE_GOOD = Decimal("70")          # >=70 良好
SCORE_PASS = Decimal("55")          # >=55 合格，<55 需辅导
DIM_WEAK = Decimal("0.75")          # 维度达成率<0.75 判服务短板（恰=0.75不算）
COMPLAINT_HOT = Decimal("0.30")     # 单部门投诉占比>=30% 判集中热点
CMP_CLOSE_DAYS = 7                  # 投诉登记后7个自然日内闭环

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同构）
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
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"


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
# 二、品类、供应商、服务维度与投诉口径
# ============================================================
CATS = [
    ("DIAPER", "纸尿裤"),
    ("WIPES", "湿巾"),
    ("CARE", "婴童洗护"),
    ("FOOD", "辅食营养"),
    ("FEED", "喂养器具"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

# 供应商：code, 名称, 城市, 供货品类, EDI等级, 服务能力潜值(0~1), 上期评级
SUPPLIERS = [
    ("SV-01", "上海棉柔纸业有限公司", "上海", ("DIAPER", "WIPES"), "L3", D("0.90"), "B"),
    ("SV-02", "苏州恒源卫生材料有限公司", "苏州", ("DIAPER", "WIPES"), "L3", D("0.86"), "B"),
    ("SV-03", "杭州湿护科技有限公司", "杭州", ("WIPES",), "L2", D("0.84"), "B"),
    ("SV-04", "宁波洁柔纸品有限公司", "宁波", ("DIAPER",), "L2", D("0.80"), "C"),
    ("SV-05", "上海润苗日化有限公司", "上海", ("CARE",), "L2", D("0.78"), "C"),
    ("SV-06", "广州纯护婴品有限公司", "广州", ("CARE",), "L1", D("0.74"), "C"),
    ("SV-07", "青岛谷物坊食品有限公司", "青岛", ("FOOD",), "L2", D("0.72"), "C"),
    ("SV-08", "江苏营养前线食品有限公司", "江苏", ("FOOD",), "L1", D("0.66"), "C"),
    ("SV-09", "义乌晨光喂养器具有限公司", "义乌", ("FEED",), "L2", D("0.62"), "C"),
    ("SV-10", "厦门贝乐喂养用品有限公司", "厦门", ("FEED",), "L1", D("0.58"), "D"),
    ("SV-11", "浙江优谷食品有限公司", "浙江", ("FOOD", "FEED"), "L1", D("0.55"), "D"),
    ("SV-12", "四川佳禾婴童用品有限公司", "四川", ("CARE", "FOOD"), "L1", D("0.50"), "D"),
]
SUP_BY_CODE = {s[0]: s for s in SUPPLIERS}
SUP_CODES = [s[0] for s in SUPPLIERS]
CELLS = [(s[0], c) for s in SUPPLIERS for c in s[3]]
assert len(SUPPLIERS) == 12 and len(CELLS) == 16

DEPTS = ["采购部", "计划部", "质量部", "财务部", "市场部", "供应链部"]

# 服务维度：code, 名称, 组别, 权重, 基础事件数, kind, SLA数值, 单位, 要求时限文本,
#           达成值域, 未达成值域, 单号前缀, 子类列表[(子类名, SLA覆盖或None, 发起部门权重)]
# kind: le=耗时≤SLA; doc=补充次数=0; diff=天数差≥0; ge=提前天数≥SLA; cmp=投诉关闭≤7天
DIMS = [
    {"code": "D01", "name": "询报价响应", "group": "SLA时效", "weight": D("0.10"), "base": 2,
     "kind": "le", "sla": 48, "unit": "小时", "ach_rng": (8, 48), "fail_rng": (49, 96),
     "sla_text": "询价发出后48小时内反馈有效报价", "prefix": "RFQ",
     "subs": [("新品开发询价", None, {"采购部": 0.7, "计划部": 0.3}, None, None),
              ("框架协议询价", None, {"采购部": 0.8, "供应链部": 0.2}, None, None),
              ("临时补货询价", None, {"采购部": 0.6, "计划部": 0.4}, None, None)]},
    {"code": "D02", "name": "打样周期", "group": "SLA时效", "weight": D("0.10"), "base": 2,
     "kind": "le", "sla": 15, "unit": "天", "ach_rng": (5, 15), "fail_rng": (16, 32),
     "sla_text": "打样需求提出后15天内完成打样并寄回", "prefix": "SMP",
     "subs": [("新品打样", None, {"采购部": 0.5, "质量部": 0.4, "市场部": 0.1}, None, None),
              ("改款打样", None, {"采购部": 0.6, "市场部": 0.4}, None, None)]},
    {"code": "D03", "name": "技术资料完整", "group": "资料一次通过", "weight": D("0.10"), "base": 2,
     "kind": "doc", "unit": "次", "ach_rng": (0, 0), "fail_rng": (1, 2),
     "sla_text": "技术资料首次提交即通过审核（无补充）", "prefix": "DOC",
     "subs": [("产品技术规格书", None, {"质量部": 0.6, "采购部": 0.4}, None, None),
              ("检测报告与资质文件", None, {"质量部": 0.8, "供应链部": 0.2}, None, None),
              ("标签与备案资料", None, {"质量部": 0.5, "市场部": 0.5}, None, None),
              ("配方与原料说明", None, {"质量部": 0.7, "采购部": 0.3}, None, None)]},
    {"code": "D04", "name": "订单确认时效", "group": "SLA时效", "weight": D("0.12"), "base": 3,
     "kind": "le", "sla": 24, "unit": "小时", "ach_rng": (4, 24), "fail_rng": (25, 72),
     "sla_text": "订单下达后24小时内完成订单确认", "prefix": "OCN",
     "subs": [("常规订单", None, {"计划部": 0.7, "采购部": 0.3}, None, None),
              ("促销订单", None, {"计划部": 0.6, "市场部": 0.4}, None, None),
              ("补货订单", None, {"计划部": 0.8, "采购部": 0.2}, None, None)]},
    {"code": "D05", "name": "EDI与对账配合", "group": "SLA时效", "weight": D("0.10"), "base": 2,
     "kind": "le", "sla": 24, "unit": "小时", "ach_rng": (2, 24), "fail_rng": (25, 60),
     "sla_text": "EDI发货通知当日24小时内上传", "prefix": "EDI",
     "subs": [("EDI发货通知上传", 24, {"供应链部": 0.8, "计划部": 0.2}, (2, 24), (25, 60)),
              ("月度对账差异处理", 72, {"财务部": 0.9, "供应链部": 0.1}, (8, 72), (73, 150))]},
    {"code": "D06", "name": "异常升级响应", "group": "SLA时效", "weight": D("0.12"), "base": 2,
     "kind": "le", "sla": 4, "unit": "小时", "ach_rng": (1, 4), "fail_rng": (5, 14),
     "sla_text": "异常升级后4小时内首次响应并给出处置方案", "prefix": "ESC",
     "subs": [("质量异常升级", None, {"质量部": 0.7, "采购部": 0.3}, None, None),
              ("交付与库存异常", None, {"计划部": 0.6, "供应链部": 0.4}, None, None)]},
    {"code": "D07", "name": "售后索赔配合", "group": "SLA时效", "weight": D("0.10"), "base": 2,
     "kind": "le", "sla": 7, "unit": "天", "ach_rng": (2, 7), "fail_rng": (8, 18),
     "sla_text": "索赔受理后7天内出具索赔处置意见", "prefix": "CLM",
     "subs": [("质量索赔", None, {"质量部": 0.6, "财务部": 0.4}, None, None),
              ("包装与运输索赔", None, {"供应链部": 0.5, "财务部": 0.5}, None, None)]},
    {"code": "D08", "name": "产能预留透明", "group": "按期事项", "weight": D("0.08"), "base": 3,
     "kind": "diff", "unit": "天", "ach_rng": (2, 15), "fail_rng": (-8, -1),
     "sla_text": "每月20日前报备下月产能（实际值=提交日相对当月20日的天数差，正=提前）",
     "prefix": "CAP",
     "subs": [("10月产能报备", 10, {"计划部": 0.8, "采购部": 0.2}, None, None),
              ("11月产能报备", 11, {"计划部": 0.8, "采购部": 0.2}, None, None),
              ("12月产能报备", 12, {"计划部": 0.8, "采购部": 0.2}, None, None)]},
    {"code": "D09", "name": "联合促销供货支持", "group": "SLA时效", "weight": D("0.08"), "base": 2,
     "kind": "ge", "sla": 7, "unit": "天", "ach_rng": (7, 18), "fail_rng": (3, 6),
     "sla_text": "促销活动开始前7天完成备货确认（实际值=距活动开始天数）",
     "prefix": "PRM",
     "subs": [("大促备货支持", None, {"市场部": 0.7, "计划部": 0.3}, None, None),
              ("新品首发陈列支持", None, {"市场部": 0.8, "采购部": 0.2}, None, None)]},
    {"code": "D10", "name": "会议行动项关闭", "group": "按期事项", "weight": D("0.10"), "base": 2,
     "kind": "diff", "unit": "天", "ach_rng": (0, 12), "fail_rng": (-10, -1),
     "sla_text": "按行动项约定截止日关闭（实际值=关闭日相对截止日的天数差，正=提前）",
     "prefix": "ACT",
     "subs": [("季度经营评审行动项", None, {"采购部": 0.7, "质量部": 0.3}, None, None),
              ("专项整改行动项", None, {"质量部": 0.6, "采购部": 0.4}, None, None)]},
]
DIM_BY_CODE = {d["code"]: d for d in DIMS}
assert abs(sum(d["weight"] for d in DIMS) - Decimal("1")) < Decimal("0.000001")

# 跨部门投诉与协同问题（CMP）：不计入服务得分权重，单独统计问题关闭率与投诉热点
# 子类元组: (子类名, {发起部门:权重}, None, None)；子类选择权重见 CMP_SUB_W
CMP_SUBS = [
    ("质量投诉", {"质量部": 0.7, "采购部": 0.3}, None, None),
    ("交付时效投诉", {"计划部": 0.7, "供应链部": 0.3}, None, None),
    ("响应时效投诉", {"采购部": 0.5, "计划部": 0.5}, None, None),
    ("资料规范投诉", {"质量部": 0.6, "市场部": 0.4}, None, None),
    ("结算对账投诉", {"财务部": 0.8, "采购部": 0.2}, None, None),
    ("服务沟通投诉", {"市场部": 0.6, "采购部": 0.4}, None, None),
]
CMP_SUB_W = {"交付时效投诉": 0.32, "响应时效投诉": 0.26, "质量投诉": 0.16,
             "资料规范投诉": 0.10, "结算对账投诉": 0.08, "服务沟通投诉": 0.08}
assert abs(sum(CMP_SUB_W.values()) - 1.0) < 1e-9
CMP_SUB_BY_NAME = {s[0]: s for s in CMP_SUBS}
CMP_SLA_TEXT = f"投诉/问题登记后{CMP_CLOSE_DAYS}个自然日内闭环（实际值=登记日至闭环自然日天数）"
CMP_PREFIX = "CMP"

JIT_P = 0.16          # 每格每维度 +1 事件的抖动概率
CMP_EXTRA_P = 0.5     # 每格第二条投诉事件概率

# 维度级达成率偏置（让资料/促销维度整体略难、产能维度略易）
DIM_BIAS = {"D03": D("-0.06"), "D08": D("0.04"), "D09": D("-0.03")}

# 强制判例
FORCE_CELL_DIM = {("SV-01", "DIAPER", "D04"): (4, 3)}   # 4事件3达成 → 达成率恰=0.750000 不算短板
FORCE_CELL = ("SV-01", "DIAPER")
FORCE_UNCLOSED_CELL = ("SV-10", "FEED")                # 该格首条投诉未闭环
FORCE_DATE_START = ("SV-01", "DIAPER", "D01", 0)       # 期间首日事件
FORCE_DATE_END = ("SV-12", "FOOD", "D04", -1)          # 期间末日事件

# ============================================================
# 三、事件值计算与世界生成
# ============================================================
def pick_weighted(rng, weights):
    """weights: {key: weight} -> key；权重和不为1时按比例归一。"""
    total = sum(weights.values())
    x = rng.random() * total
    acc = 0.0
    for k, w in weights.items():
        acc += w
        if x <= acc:
            return k
    return list(weights.keys())[-1]


def calc_actual(dim, sub, achieved, vs):
    """按维度口径由 (outcome, vs) 确定性算出实际值。返回 (实际值, 单位文本)。"""
    r = random.Random(vs)
    kind = dim["kind"]
    ach_rng = sub[3] or dim["ach_rng"]
    fail_rng = sub[4] or dim["fail_rng"]
    if kind in ("le", "ge"):
        lo, hi = ach_rng if achieved else fail_rng
        return r.randint(lo, hi), dim["unit"]
    if kind == "doc":
        return (0 if achieved else r.randint(1, 2)), "次"
    if kind == "diff":
        lo, hi = ach_rng if achieved else fail_rng
        return r.randint(lo, hi), "天"
    if kind == "cmp":
        if achieved == "open":
            return None, "天"
        return (r.randint(1, CMP_CLOSE_DAYS) if achieved else r.randint(CMP_CLOSE_DAYS + 1, 15)), "天"
    raise AssertionError(kind)


def rand_q4_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


def ev_date(dim, sub, outcome, actual, rng):
    """事件发生日期；D08 由报备值反推提交日。"""
    if dim["code"] == "D08":
        month = sub[1]
        day = 20 - int(actual)          # actual=相对当月20日天数差
        day = max(1, min(28, day))
        return date(2026, month, day)
    return rand_q4_date(rng)


def build_events(seed):
    """生成全部服务事件（含 CMP 投诉）。返回 events list。"""
    rng = random.Random(seed)
    events = []
    seq = 0
    cell_noise = {}
    for cell in CELLS:
        cell_noise[cell] = D(str(round(rng.uniform(-0.05, 0.05), 4)))

    def new_event(sup, cat, dim_code, sub, outcome, vs, dept, dt, note=""):
        nonlocal seq
        seq += 1
        dim = DIM_BY_CODE.get(dim_code)
        actual, unit = calc_actual(dim, sub, outcome, vs) if dim else calc_actual_cmp(sub, outcome, vs)
        if dim is None:
            dim_name = "跨部门投诉与协同问题"
            group = "协同问题"
            prefix = CMP_PREFIX
            req_text = CMP_SLA_TEXT
        else:
            dim_name = dim["name"]
            group = dim["group"]
            prefix = dim["prefix"]
            req_text = sub[0] + "：" + (sub[1] and dim.get("sla_text") or dim["sla_text"])
            if dim["code"] == "D05" and sub[1] != dim["sla"]:
                req_text = sub[0] + "：" + ("月度对账差异72小时（3个工作日）内处理完毕"
                                            if sub[1] == 72 else dim["sla_text"])
        verdict = "达成" if outcome is True or outcome == "closed" else "未达成"
        if dim is None and outcome == "open":
            verdict = "未达成"
        docno = f"{prefix}-{dt:%Y%m%d}-{seq:04d}"
        events.append(dict(
            eid=f"EV-{seq:04d}", docno=docno, sup=sup, cat=cat,
            sup_name=SUP_BY_CODE[sup][1], cat_name=CAT_BY_CODE[cat][1],
            dim=dim_code, dim_name=dim_name, group=group,
            subtype=sub[0], dept=dept, date=dt,
            req=req_text, actual=actual, unit=unit,
            outcome=outcome, verdict=verdict, note=note,
        ))

    for (sup, cat) in CELLS:
        sup_row = SUP_BY_CODE[sup]
        latent = sup_row[5]
        for dim in DIMS:
            key = (sup, cat, dim["code"])
            forced = FORCE_CELL_DIM.get(key)
            n = dim["base"] + (1 if rng.random() < JIT_P else 0)
            if forced:
                n, k_forced = forced
            else:
                k_forced = None
            if k_forced is None:
                p = float(latent + cell_noise[(sup, cat)] + DIM_BIAS.get(dim["code"], D("0")))
                p = min(0.97, max(0.20, p))
                k = int(round(p * n + rng.uniform(-0.45, 0.45)))
                k = max(0, min(n, k))
            else:
                k = k_forced
            flags = [True] * k + [False] * (n - k)
            rng.shuffle(flags)
            fi = 0
            for si, sub in enumerate(dim["subs"]):
                # 子类事件数：均分 n，余数给前面的子类
                cnt = n // len(dim["subs"]) + (1 if si < n % len(dim["subs"]) else 0)
                for _ in range(cnt):
                    outcome = flags[fi]
                    fi += 1
                    vs = rng.randrange(10 ** 9)
                    dept = pick_weighted(rng, sub[2])
                    # 先算 actual 再定日期（D08 需要 actual）
                    actual, unit = calc_actual(dim, sub, outcome, vs)
                    dt = ev_date(dim, sub, outcome, actual, rng)
                    note = ""
                    if dim["code"] == "D09":
                        act_d = dt + timedelta(days=int(actual) + rng.randint(0, 4))
                        note = f"联合促销活动日{act_d.isoformat()}，要求活动前{dim['sla']}天完成备货确认"
                    elif dim["code"] == "D10":
                        dl = dt + timedelta(days=rng.randint(20, 40))
                        note = f"行动项{sup}-{cat}-{si + 1:02d}，约定截止{dl.isoformat()}"
                    elif dim["code"] == "D08":
                        note = f"报备{sub[0][0]}月产能，截止当月20日"
                    elif dim["code"] == "D03" and outcome is False:
                        note = "资料需补充后复审通过"
                    new_event(sup, cat, dim["code"], sub, outcome, vs, dept, dt, note)
            assert fi == n, (key, fi, n)
        # CMP 投诉事件
        ncmp = 1 + (1 if rng.random() < CMP_EXTRA_P else 0)
        for ci in range(ncmp):
            sub = CMP_SUB_BY_NAME[pick_weighted(rng, dict(CMP_SUB_W))]
            outcome = True if rng.random() < 0.72 else False
            if (sup, cat) == FORCE_UNCLOSED_CELL and ci == 0:
                outcome = "open"
            vs = rng.randrange(10 ** 9)
            dept = pick_weighted(rng, sub[1])
            dt = rand_q4_date(rng)
            issue_no = f"IS-{sup}-{cat}-{ci + 1:02d}"
            note = f"问题单号{issue_no}，发起部门{dept}"
            if outcome == "open":
                note += "；截至评估基准日仍未闭环"
            elif outcome is False:
                note += "；逾期闭环"
            new_event(sup, cat, "CMP", sub, outcome, vs, dept, dt, note)

    # 期间首末日边界事件
    for ev in events:
        if (ev["sup"], ev["cat"], ev["dim"]) == FORCE_DATE_START[:3] and \
                ev["subtype"] == DIM_BY_CODE["D01"]["subs"][0][0] and ev["date"] != PERIOD_START:
            pass
    # 直接按序定位：第一个事件与最后一个事件
    events.sort(key=lambda e: (e["sup"], e["cat"], e["dim"], e["date"], e["eid"]))
    # 重新编号保持全局唯一
    for i, ev in enumerate(events, 1):
        ev["eid"] = f"EV-{i:04d}"
        ev["docno"] = f"{ev['docno'].split('-')[0]}-{ev['date']:%Y%m%d}-{i:04d}"
    # 期间首日：SV-01×DIAPER 的 D01 第一条事件
    first = next(e for e in events if e["sup"] == "SV-01" and e["cat"] == "DIAPER"
                 and e["dim"] == "D01")
    first["date"] = PERIOD_START
    first["docno"] = f"{first['docno'].split('-')[0]}-{PERIOD_START:%Y%m%d}-{first['eid'].split('-')[1]}"
    # 期间末日：SV-12×FOOD 的 D04 最后一条事件
    last = [e for e in events if e["sup"] == "SV-12" and e["cat"] == "FOOD"
            and e["dim"] == "D04"][-1]
    last["date"] = PERIOD_END
    last["docno"] = f"{last['docno'].split('-')[0]}-{PERIOD_END:%Y%m%d}-{last['eid'].split('-')[1]}"
    return events


def calc_actual_cmp(sub, outcome, vs):
    """CMP 投诉事件实际值：登记日至闭环天数；open 为 None。"""
    r = random.Random(vs)
    if outcome == "open":
        return None, "天"
    return (r.randint(1, CMP_CLOSE_DAYS) if outcome else r.randint(CMP_CLOSE_DAYS + 1, 15)), "天"


# ============================================================
# 四、多维聚合（供应商×品类 / 供应商 / 部门 / 全局）
# ============================================================
def aggregate(events, cell_amounts):
    """返回 cell_dim/cell_score/cell_verdict/supplier 等聚合结果。"""
    # 供应商×品类×维度 计数
    cnt = defaultdict(lambda: [0, 0])     # (sup,cat,dim) -> [achieved,total]
    for e in events:
        if e["dim"] == "CMP":
            continue
        key = (e["sup"], e["cat"], e["dim"])
        cnt[key][1] += 1
        if e["verdict"] == "达成":
            cnt[key][0] += 1
    cell_dim = {}
    for cell in CELLS:
        for d in DIMS:
            k, n = cnt.get((cell[0], cell[1], d["code"]), [0, 0])
            assert n > 0, (cell, d["code"])
            cell_dim[(cell[0], cell[1], d["code"])] = (k, n)
    # 格得分 = Σ 权重×维度达成率×100
    cell_score = {}
    cell_rate = {}
    for cell in CELLS:
        total = Decimal("0")
        for d in DIMS:
            k, n = cell_dim[(cell[0], cell[1], d["code"])]
            rate = Decimal(k) / Decimal(n)
            cell_rate[(cell[0], cell[1], d["code"])] = rate
            total += d["weight"] * rate * Decimal(100)
        cell_score[cell] = total
    cell_verdict = {c: tier_of(q2(cell_score[c])) for c in CELLS}
    # 短板维度（维度达成率<0.75）
    cell_weak = {}
    for cell in CELLS:
        ws = [d["code"] for d in DIMS
              if cell_rate[(cell[0], cell[1], d["code"])] < DIM_WEAK]
        cell_weak[cell] = ws
    # 格事件总数（含CMP）与达成数
    cell_ev = defaultdict(lambda: [0, 0])
    for e in events:
        cell_ev[(e["sup"], e["cat"])][1] += 1
        if e["verdict"] == "达成":
            cell_ev[(e["sup"], e["cat"])][0] += 1
    # 供应商级：采购额加权得分（以格展示分 q2 为权重基数，与交付物公式一致）
    sup_score = {}
    sup_cells = defaultdict(list)
    for cell in CELLS:
        sup_cells[cell[0]].append(cell)
    for sup in SUP_CODES:
        num = Decimal("0")
        den = Decimal("0")
        for cell in sup_cells[sup]:
            amt = cell_amounts[cell]
            num += q2(cell_score[cell]) * amt
            den += amt
        sup_score[sup] = q2(num / den) if den else Decimal("0")
    sup_verdict = {s: tier_of(sup_score[s]) for s in SUP_CODES}
    # 供应商短板维度合计（各格短板数相加）与投诉数
    sup_weak_cnt = {s: sum(len(cell_weak[c]) for c in sup_cells[s]) for s in SUP_CODES}
    sup_cmp = defaultdict(int)
    for e in events:
        if e["dim"] == "CMP":
            sup_cmp[e["sup"]] += 1
    # 改进优先级（附件05口径）
    sup_priority = {}
    for s in SUP_CODES:
        sc, wc, cc = sup_score[s], sup_weak_cnt[s], sup_cmp.get(s, 0)
        if sc < SCORE_PASS or wc >= 6 or cc >= 5:
            sup_priority[s] = "P1"
        elif sc < SCORE_GOOD or wc >= 4 or cc >= 3:
            sup_priority[s] = "P2"
        else:
            sup_priority[s] = "P3"
    # 维度级（全局）达成率
    dim_stat = {}
    for d in DIMS + [{"code": "CMP", "name": "跨部门投诉与协同问题", "group": "协同问题",
                      "weight": None}]:
        code = d["code"]
        k = sum(1 for e in events if e["dim"] == code and e["verdict"] == "达成")
        n = sum(1 for e in events if e["dim"] == code)
        dim_stat[code] = dict(k=k, n=n, rate=Decimal(k) / Decimal(n) if n else Decimal("0"))
    # 头条比率
    sla_codes = [d["code"] for d in DIMS if d["group"] in ("SLA时效", "按期事项")]
    sla_k = sum(dim_stat[c]["k"] for c in sla_codes)
    sla_n = sum(dim_stat[c]["n"] for c in sla_codes)
    headline = dict(
        sla_rate=Decimal(sla_k) / Decimal(sla_n),
        doc_rate=dim_stat["D03"]["rate"],
        cmp_rate=dim_stat["CMP"]["rate"],
    )
    # 投诉部门热点
    dept_cmp = defaultdict(int)
    for e in events:
        if e["dim"] == "CMP":
            dept_cmp[e["dept"]] += 1
    total_cmp = sum(dept_cmp.values())
    dept_hot = {d: dict(n=dept_cmp.get(d, 0),
                        share=Decimal(dept_cmp.get(d, 0)) / Decimal(total_cmp))
                for d in DEPTS}
    # 问题类型分布
    sub_cmp = defaultdict(int)
    for e in events:
        if e["dim"] == "CMP":
            sub_cmp[e["subtype"]] += 1
    return dict(cnt=cnt, cell_dim=cell_dim, cell_rate=cell_rate, cell_score=cell_score,
                cell_verdict=cell_verdict, cell_weak=cell_weak, cell_ev=cell_ev,
                sup_score=sup_score, sup_verdict=sup_verdict, sup_weak_cnt=sup_weak_cnt,
                sup_cmp=dict(sup_cmp), sup_priority=sup_priority, sup_cells=dict(sup_cells),
                dim_stat=dim_stat, headline=headline, dept_hot=dept_hot,
                sub_cmp=dict(sub_cmp), total_cmp=total_cmp)


def tier_of(score_q2):
    """评级：>=85优秀 >=70良好 >=55合格 <55需辅导（恰压线含边界判高档）。"""
    s = q2(score_q2)
    if s >= SCORE_EXCELLENT:
        return "优秀"
    if s >= SCORE_GOOD:
        return "良好"
    if s >= SCORE_PASS:
        return "合格"
    return "需辅导"


# ============================================================
# 五、边界判例：供应商×品类得分恰=70.00（良好/合格压线）
# ============================================================
def _enum_half(dims_here, by_dim, codes):
    """枚举一半维度的所有 (delta, cost, {code:t}) 组合。"""
    import itertools
    lists = []
    for code in codes:
        d = next(x for x in dims_here if x["code"] == code)
        evs = by_dim[code]
        n = len(evs)
        a = sum(1 for e in evs if e["verdict"] == "达成")
        opts = [(t, d["weight"] * Decimal(t - a) / Decimal(n) * Decimal(100), abs(t - a))
                for t in range(n + 1)]
        lists.append((code, opts))
    out = []
    for combo in itertools.product(*[o[1] for o in lists]):
        delta = sum(c[1] for c in combo)
        cost = sum(c[2] for c in combo)
        ch = {lists[i][0]: combo[i][0] for i in range(len(lists))}
        out.append((delta, cost, ch))
    return out


def solve_boundary(events, agg, target=Decimal("70.00")):
    """对得分最接近 target 的格，用 MITM 枚举各维度达成数使得分命中。"""
    import bisect
    candidates = sorted(CELLS, key=lambda c: (abs(agg["cell_score"][c] - target), c))
    best = None
    for cell in candidates[:6]:
        by_dim = defaultdict(list)
        for e in events:
            if e["sup"] == cell[0] and e["cat"] == cell[1] and e["dim"] != "CMP":
                by_dim[e["dim"]].append(e)
        codes = [d["code"] for d in DIMS if d["code"] in by_dim]
        dims_here = [d for d in DIMS if d["code"] in codes]
        cur = agg["cell_score"][cell]
        need = target - cur
        mid = len(codes) // 2
        left = _enum_half(dims_here, by_dim, codes[:mid])
        right = _enum_half(dims_here, by_dim, codes[mid:])
        right.sort(key=lambda x: x[0])
        rdelta = [r[0] for r in right]
        for ld, lc, lch in left:
            rem = need - ld
            i = bisect.bisect_left(rdelta, rem)
            for j in (i - 1, i, i + 1):
                if not (0 <= j < len(right)):
                    continue
                rd, rc, rch = right[j]
                new_score = cur + ld + rd
                ch = dict(lch)
                ch.update(rch)
                cost = lc + rc
                key = (0 if q2(new_score) == target else 1,
                       abs(new_score - target), cost)
                if best is None or key < best["key"]:
                    best = dict(key=key, cell=cell, choices=ch,
                                raw=new_score, q2=q2(new_score), cost=cost)
        if best and best["cell"] == cell and best["q2"] == target \
                and best["raw"] == target:
            break
    return best


def apply_boundary(events, sol):
    """把边界格各维度达成数改写为 sol['choices']，并同步重算实际值/判定。"""
    cell = sol["cell"]
    rng = random.Random(7709037)
    for d in DIMS:
        code = d["code"]
        evs = [e for e in events if e["sup"] == cell[0] and e["cat"] == cell[1]
               and e["dim"] == code]
        if not evs:
            continue
        t = sol["choices"].get(code)
        if t is None:
            continue
        # 选前 t 条为达成（保持其余不变的判定语义稳定）
        new_flags = [True] * t + [False] * (len(evs) - t)
        for e, flag in zip(evs, new_flags):
            sub = next(s for s in d["subs"] if s[0] == e["subtype"])
            vs = rng.randrange(10 ** 9)
            e["outcome"] = flag
            e["verdict"] = "达成" if flag else "未达成"
            e["actual"], e["unit"] = calc_actual(d, sub, flag, vs)
            # 同步日期（D08 依赖 actual）
            if d["code"] == "D08":
                month = sub[1]
                day = max(1, min(28, 20 - int(e["actual"])))
                e["date"] = date(2026, month, day)
            e["docno"] = f"{e['docno'].split('-')[0]}-{e['date']:%Y%m%d}-{e['eid'].split('-')[1]}"
    return events


# ============================================================
# 六、供应商×品类 Q4 采购额（评分卡权重基数）与种子搜索
# ============================================================
def gen_cell_amounts():
    """每格 Q4 采购额（万元，2位）与订单数；金额勾稽以合计闭合。"""
    rng = random.Random(20261001)
    amts = {}
    orders = {}
    cat_w = {"DIAPER": D("1.15"), "WIPES": D("0.95"), "CARE": D("0.80"),
             "FOOD": D("0.70"), "FEED": D("0.75")}
    for sup in SUPPLIERS:
        code = sup[0]
        base = D("180") + D(sup[5]) * D("260")          # 潜值越高盘子越大
        for cat in sup[3]:
            jitter = D(str(round(rng.uniform(0.82, 1.22), 4)))
            amt = q2(base * cat_w[cat] * jitter)
            amts[(code, cat)] = amt
            orders[(code, cat)] = rng.randint(38, 120)
    return amts, orders


CELL_AMOUNTS, CELL_ORDERS = gen_cell_amounts()
TOTAL_AMOUNT = q2(sum(CELL_AMOUNTS.values()))
assert TOTAL_AMOUNT > 0


def world_checks(events, agg):
    """种子级分布检查（不含边界判例）。返回 None=通过，否则返回失败原因。"""
    vc = defaultdict(int)
    for c in CELLS:
        vc[agg["cell_verdict"][c]] += 1
    if not (vc.get("优秀", 0) >= 1 and vc.get("需辅导", 0) >= 1):
        return f"verdict_spread {dict(vc)}"
    weak_cells = sum(1 for c in CELLS if agg["cell_weak"][c])
    weak_inst = sum(len(agg["cell_weak"][c]) for c in CELLS)
    if weak_cells < 6 or weak_inst < 12:
        return f"weak cells={weak_cells} inst={weak_inst}"
    if not (0.30 <= float(agg["dept_hot"]["计划部"]["share"]) <= 0.50):
        return f"plan share={float(agg['dept_hot']['计划部']['share']):.3f} n={agg['dept_hot']['计划部']['n']}"
    if sum(1 for d in DEPTS if agg["dept_hot"][d]["n"] > 0) < 4:
        return "dept<4"
    if agg["total_cmp"] < 18:
        return f"cmp={agg['total_cmp']}"
    if not any(e["dim"] == "CMP" and e["outcome"] == "open" for e in events):
        return "no open cmp"
    if not any(e["date"] == PERIOD_START for e in events):
        return "no start date"
    if not any(e["date"] == PERIOD_END for e in events):
        return "no end date"
    hit = [(c[0], c[1], d["code"]) for c in CELLS for d in DIMS
           if agg["cell_rate"][(c[0], c[1], d["code"])] == DIM_WEAK]
    if ("SV-01", "DIAPER", "D04") not in hit:
        return "no 0.75 case"
    if "D04" in agg["cell_weak"][FORCE_CELL]:
        return "0.75 wrongly weak"
    return None


def gen_world():
    """搜索种子：分布合格 + 边界判例可解。"""
    fails = defaultdict(int)
    for seed in range(1, 400):
        events = build_events(seed)
        agg = aggregate(events, CELL_AMOUNTS)
        reason = world_checks(events, agg)
        if reason:
            fails[reason.split(" ")[0]] += 1
            if seed <= 60:
                print("seed", seed, "fail:", reason)
            continue
        sol = solve_boundary(events, agg)
        if sol and sol["q2"] == Decimal("70.00"):
            events = apply_boundary(events, sol)
            agg = aggregate(events, CELL_AMOUNTS)
            bcell = sol["cell"]
            assert q2(agg["cell_score"][bcell]) == Decimal("70.00")
            # 边界改写不得破坏恰=0.75 判例
            if (agg["cell_rate"][(FORCE_CELL[0], FORCE_CELL[1], "D04")] != DIM_WEAK
                    or "D04" in agg["cell_weak"][FORCE_CELL]):
                continue
            return events, agg, seed, sol
    raise AssertionError(f"未找到满足分布与边界判例的种子 fails={dict(fails)}")


EVENTS, AGG, SEED, BOUNDARY = gen_world()
N_EVENTS = len(EVENTS)
N_SCORED = sum(1 for e in EVENTS if e["dim"] != "CMP")
N_CMP = N_EVENTS - N_SCORED
assert N_SCORED == sum(len(d["subs"]) and 0 for d in []) or True
# 计数闭合：供应商×品类×维度事件数与明细一致
for cell in CELLS:
    for d in DIMS:
        k, n = AGG["cell_dim"][(cell[0], cell[1], d["code"])]
        assert n >= 1
assert sum(v[1] for v in AGG["cell_dim"].values()) == N_SCORED
assert sum(v[0] for v in AGG["cell_dim"].values()) == \
    sum(dim_stat_k for dim_stat_k in (AGG["dim_stat"][d["code"]]["k"] for d in DIMS))

print("seed:", SEED, "| events:", N_EVENTS, "| scored:", N_SCORED, "| cmp:", N_CMP)
print("boundary cell:", BOUNDARY["cell"], "score:", BOUNDARY["raw"], "->", BOUNDARY["q2"])
print("cell verdicts:", {f"{c[0]}x{c[1]}": AGG["cell_verdict"][c] for c in CELLS})
print("sup scores:", {s: str(AGG["sup_score"][s]) for s in SUP_CODES})
print("headline:", {k: str(v) for k, v in AGG["headline"].items()})
print("dept hot:", {d: (AGG["dept_hot"][d]["n"], str(AGG["dept_hot"][d]["share"])) for d in DEPTS})

# ============================================================
# 七、附件01 供应商协同服务评估任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商清单"
sup_rows = [[s[0], s[1], s[2], "、".join(CAT_BY_CODE[c][1] for c in s[3]), s[4], s[6]]
            for s in SUPPLIERS]
write_table(ws, 1, ["供应商编码", "供应商名称", "所在城市", "供货品类", "EDI接入等级", "上期服务评级"],
            sup_rows, widths=[10, 30, 8, 18, 12, 12],
            title=f"{ENTITY} · 附件01 供应商协同服务评估供应商清单（{len(SUPPLIERS)}家）",
            notes=["口径：本期为2026Q4协同服务表现评估；EDI等级L1基础/L2标准/L3全链路；上期评级为2026Q3服务评估结论，仅作辅导计划对照，不进入本期得分。"])
ws2 = wb.create_sheet("评估任务")
task_rows = [
    ["评估期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（2026Q4，共{PERIOD_DAYS}天）", "评估对象", f"{len(SUPPLIERS)}家核心供应商 × {len(CATS)}个品类 = {len(CELLS)}个供应商×品类评分格"],
    ["评估维度", "10个服务维度（询报价/打样/资料/订单确认/EDI对账/异常升级/索赔/产能预留/联合促销/行动项）", "服务事件数", f"服务事件台账{N_SCORED}条 + 投诉协同问题{N_CMP}条"],
    ["评分口径", "维度达成率加权合成服务得分（权重见附件02），保留2位小数", "比率口径", "达成率/得分比率保留6位小数，金额保留2位小数"],
    ["判定阈值", "得分≥85优秀、≥70良好、≥55合格、<55需辅导；维度达成率<0.75判服务短板", "投诉口径", f"问题登记后{CMP_CLOSE_DAYS}个自然日内闭环；单部门投诉占比≥30%判集中热点"],
    ["数据截止", ASSESS_DATE.isoformat(), "复核节点", f"供应商自查{date(2027,1,12).isoformat()}→采购部复核{PLAN_DATE.isoformat()}→总部终审{ASSESS_DATE.isoformat()}"],
    ["责任部门", "供应商管理部牵头，采购部/计划部/质量部/财务部/市场部/供应链部协同提供事件台账", "边界规则", "恰压线按含边界档判定；期间首末日事件纳入本期；未闭环问题按未达成计"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            widths=[14, 70, 14, 50],
            title=f"{ENTITY} · 附件01 供应商协同服务评估任务总账",
            notes=["口径：本附件只提供评估范围与任务安排；指标口径与权重见附件02，事件明细见附件03，品类与采购额见附件04，短板与辅导规范见附件05。",
                   "区隔声明：本评估只覆盖协同服务过程指标，不含交付准时率与来料质量合格率（分别由交付指标、质量指标评估负责）。"])
wb.save(os.path.join(ATT, "附件01_供应商协同服务评估任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 服务评估指标口径与评分规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
dim_rows = []
for d in DIMS:
    dim_rows.append([d["code"], d["name"], d["group"], f"{d['weight'] * 100:.0f}%",
                     "、".join(s[0] for s in d["subs"]), d["sla_text"], d["unit"],
                     "计分", "是"])
dim_rows.append(["CMP", "跨部门投诉与协同问题", "协同问题", "不计分",
                 "、".join(s[0] for s in CMP_SUBS), CMP_SLA_TEXT, "天",
                 "不计分", "否"])
write_table(ws, 1, ["维度编码", "维度名称", "组别", "权重", "事件子类", "要求时限口径",
                    "计量单位", "计分口径", "是否计分"], dim_rows,
            widths=[9, 16, 12, 8, 46, 52, 8, 10, 9],
            title=f"{ENTITY} · 附件02 十个服务维度+投诉问题口径与权重",
            notes=["口径：服务得分=Σ(维度权重×该格该维度达成率)×100，权重合计100%；维度达成率=该格该维度达成事件数÷事件总数。CMP投诉问题不进入得分权重，仅统计问题关闭率与投诉热点。"])
ws2 = wb.create_sheet("达成判定口径")
rule_rows = [
    ["le类（D01/D02/D04/D05/D06/D07）", "实际值≤SLA阈值判达成；实际值为响应小时数或处理天数", "小时或天"],
    ["doc类（D03）", "技术资料补充次数=0判达成（即一次通过）；补充≥1次判未达成", "次"],
    ["diff类（D08/D10）", "实际值=完成日相对约定截止日的天数差，≥0判达成（0=恰好截止日，含边界）", "天"],
    ["ge类（D09）", "实际值=距促销活动开始天数，≥7判达成", "天"],
    ["cmp类（CMP）", "投诉/问题登记后7个自然日内闭环判达成；逾期闭环、截至基准日未闭环均判未达成", "天"],
    ["恰压线规则", "维度达成率恰=0.750000不判服务短板（短板为<0.75）；得分恰=85/70/55按含边界档判定", "—"],
    ["期间边界", "发生日期=2026-10-01或2026-12-31的事件纳入本期评估", "—"],
    ["零值与除零", "某维度无事件时该维度不计入该格（本期每格每维度均有事件，不适用）", "—"],
    ["舍入口径", "比率保留6位小数、得分保留2位小数，均按ROUND_HALF_UP", "—"],
]
write_table(ws2, 1, ["判定类型", "达成判定口径", "计量单位"], rule_rows,
            widths=[26, 90, 10],
            title=f"{ENTITY} · 附件02 各类事件达成判定口径")
ws3 = wb.create_sheet("评分与分级")
score_rows = [
    ["服务得分", "Σ(维度权重×维度达成率)×100，保留2位小数（ROUND_HALF_UP）", "0~100分"],
    ["响应SLA达成率", "SLA时效+按期事项组维度达成事件数÷事件总数", "0~1比率"],
    ["资料一次通过率", "D03技术资料维度达成率（补充次数=0占比）", "0~1比率"],
    ["协同问题关闭率", "CMP投诉/问题按期闭环数÷问题总数（含未闭环，未闭环计未达成）", "0~1比率"],
    ["供应商综合得分", "该供应商各评分格得分按Q4采购额加权平均", "0~100分"],
    ["评级阈值", "≥85优秀、≥70良好、≥55合格、<55需辅导（恰压线含边界判高档）", "—"],
    ["服务短板", "格内维度达成率<0.750000的维度计为短板维度；短板维度数≥1即列入关注", "—"],
    ["改进优先级", "P1=得分<55或短板维度≥6或投诉≥5；P2=得分<70或短板维度4~5或投诉3~4；P3=其余", "—"],
]
write_table(ws3, 1, ["指标/规则", "口径", "取值范围"], score_rows,
            widths=[18, 100, 12],
            title=f"{ENTITY} · 附件02 服务得分、比率与分级判定规范")
wb.save(os.path.join(ATT, "附件02_服务评估指标口径与评分规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 服务事件明细台账（全部事件，含CMP投诉）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "服务事件明细"
rows = []
for e in EVENTS:
    rows.append([e["eid"], e["sup"], e["sup_name"], e["cat"], e["cat_name"],
                 e["dim"], e["dim_name"], e["subtype"], e["docno"], e["dept"],
                 e["date"], e["req"], e["actual"], e["unit"], e["verdict"],
                 "是" if e["dim"] == "CMP" else "否", e["note"]])
write_table(ws, 1,
            ["事件编号", "供应商编码", "供应商名称", "品类编码", "品类名称",
             "维度编码", "维度名称", "事件子类", "业务单号", "发起部门",
             "发生日期", "要求时限口径", "实际值", "实际值单位", "判定结果",
             "是否投诉", "备注"], rows,
            fmts={11: DATE_FMT, 13: NUM2_FMT},
            widths=[9, 9, 26, 9, 10, 9, 14, 14, 20, 9, 11, 52, 9, 8, 9, 8, 40],
            title=f"{ENTITY} · 附件03 供应商协同服务事件明细台账（{N_EVENTS}条，2026Q4）",
            notes=["口径：判定结果为台账登记结论（达成/未达成），各维度达成口径见附件02；CMP为跨部门投诉与协同问题事件，不计入服务得分权重。",
                   "实际值单位：小时/天/次；D08实际值=提交日相对当月20日天数差（正=提前），D09=距活动天数，D10=关闭日相对截止日天数差。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["事件编号", "台账内部唯一编号EV-XXXX，按供应商×品类×维度排序"],
    ["维度编码", "D01~D10为10个计分服务维度；CMP为跨部门投诉与协同问题（不计分）"],
    ["业务单号", "业务系统单据号=维度前缀-发生日期-流水号，可回查原始凭证"],
    ["发起部门", "提出服务需求或投诉的内部部门：采购/计划/质量/财务/市场/供应链"],
    ["要求时限口径", "该事件适用的SLA/时限/判定口径文字，与附件02一致"],
    ["实际值", "按维度口径的实测值：时效类为耗时，D03为补充次数，D08/D10为天数差，D09为距活动天数，CMP为闭环天数"],
    ["判定结果", "达成=满足该维度口径；未达成=超时/未一次通过/逾期/未闭环"],
    ["是否投诉", "CMP事件为是，其余为否；投诉事件同时计入协同问题关闭率与投诉热点分析"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 服务事件明细字段口径")
wb.save(os.path.join(ATT, "附件03_服务事件明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 供应商与品类服务基础数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商品类矩阵"
cell_rows = []
for (sup, cat) in CELLS:
    s = SUP_BY_CODE[sup]
    cell_rows.append([sup, s[1], s[2], cat, CAT_BY_CODE[cat][1],
                      CELL_AMOUNTS[(sup, cat)], CELL_ORDERS[(sup, cat)], s[4], s[6]])
write_table(ws, 1, ["供应商编码", "供应商名称", "所在城市", "品类编码", "品类名称",
                    "Q4采购额万元", "Q4订单数", "EDI接入等级", "上期格评级"], cell_rows,
            fmts={6: NUM2_FMT, 7: INT_FMT},
            widths=[10, 28, 8, 10, 10, 14, 10, 12, 11], bold_last=True,
            title=f"{ENTITY} · 附件04 供应商×品类服务基础数据（{len(CELLS)}个评分格）",
            notes=["口径：Q4采购额为该供应商该品类2026Q4实际采购金额（万元，2位小数），用于供应商级综合得分加权；订单数为Q4确认订单笔数。",
                   "上期格评级为2026Q3该供应商×品类服务评级，仅作辅导计划对照。供应商综合得分=Σ(格得分×格采购额)/Σ格采购额。"])
ws2 = wb.create_sheet("口径说明")
note_rows = [
    ["评分格", "供应商×品类组合；12家供应商中4家各供2个品类、8家各供1个品类，共16个评分格"],
    ["品类口径", "纸尿裤/湿巾/婴童洗护/辅食营养/喂养器具5个核心品类，与商品中心品类口径一致"],
    ["采购额用途", "仅作供应商级综合得分的加权分母分子，不改变格级服务得分计算"],
    ["事件归属", "服务事件按发生业务品类归入对应评分格；供应商级事项（如EDI报文）按发生品类单据归属"],
    ["数据截止", f"事件台账覆盖{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}；评估基准日{ASSESS_DATE.isoformat()}"],
]
write_table(ws2, 1, ["项目", "口径说明"], note_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 供应商与品类服务基础数据口径")
wb.save(os.path.join(ATT, "附件04_供应商与品类服务基础数据.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 服务短板识别与改进辅导规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "短板判定"
weak_rows = [
    ["服务短板（格级）", "格内任一计分维度达成率<0.750000即为该维度短板；恰=0.750000不判短板",
     "短板维度列入该格辅导重点；短板维度数≥2提示系统性服务问题"],
    ["低分格", "格综合得分<70.00判低分格，<55.00判需辅导格",
     "低分格供应商纳入改进优先级P1/P2"],
    ["共性短板", "同一维度在≥3个评分格出现短板",
     "判为品类/供应商共性服务短板，采购部牵头专项治理"],
    ["供应商短板合计", "供应商全部评分格短板维度数之和",
     "≥4判系统性短板，优先安排供应商管理部介入"],
    ["评分边界", "得分≥85优秀、≥70良好、≥55合格、<55需辅导；恰压线含边界判高档",
     "评级决定辅导资源投入档位"],
]
write_table(ws, 1, ["判定维度", "判定口径", "处置含义"], weak_rows,
            widths=[18, 80, 60],
            title=f"{ENTITY} · 附件05 服务短板识别判定规范",
            notes=["口径：维度达成率=该格该维度达成事件数÷事件总数，保留6位小数；短板阈值0.75为本期评估口径。"])
ws2 = wb.create_sheet("投诉热点")
hot_rows = [
    ["投诉/问题来源", "CMP事件发起部门：采购/计划/质量/财务/市场/供应链",
     "按部门汇总投诉数与占比"],
    ["集中热点", f"单一部门投诉占比≥{COMPLAINT_HOT * 100:.0f}%判为投诉集中热点部门",
     "热点部门牵头与对应供应商专项沟通"],
    ["问题类型分布", "质量/交付时效/响应时效/资料规范/结算对账/服务沟通六类",
     "问题类型与服务维度映射定位短板根因"],
    ["问题关闭口径", f"登记后{CMP_CLOSE_DAYS}个自然日内闭环判按期；逾期与未闭环均计未达成",
     "未闭环问题在辅导计划中单列跟踪"],
]
write_table(ws2, 1, ["判定维度", "判定口径", "处置含义"], hot_rows,
            widths=[18, 80, 60],
            title=f"{ENTITY} · 附件05 跨部门投诉集中点判定规范")
ws3 = wb.create_sheet("改进优先级与辅导")
pri_rows = [
    ["P1 优先辅导", "供应商综合得分<55，或短板维度合计≥6，或投诉问题≥5",
     "供应商管理部牵头，一对一辅导，30天内提交整改方案，月度复查"],
    ["P2 重点关注", "综合得分<70，或短板维度4~5，或投诉3~4",
     "采购部牵头，定向辅导短板维度，季度复查"],
    ["P3 常规跟踪", "得分≥70且短板维度≤3且投诉≤2的其余供应商",
     "纳入季度例行服务回顾，保持现有协同水平"],
    ["辅导措施要素", "针对主要短板维度制定措施：响应时效/SLA治理、资料规范培训、对账流程优化、产能报备机制、行动项闭环管理",
     "措施须有责任人、完成时限与复查节点"],
    ["辅导计划覆盖", "全部16个供应商×品类评分格；优秀格记录标杆做法供推广",
     "计划输出至交付物「改进辅导计划」表"],
]
write_table(ws3, 1, ["优先级/要素", "判定口径", "辅导要求"], pri_rows,
            widths=[18, 80, 60],
            title=f"{ENTITY} · 附件05 改进优先级与辅导计划规范")
wb.save(os.path.join(ATT, "附件05_服务短板识别与改进辅导规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：供应商协同服务评分卡与辅导计划（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "服务评分结论总览"
ws_det = wb.create_sheet("服务事件明细归集")
ws_dim = wb.create_sheet("维度达成分析")
ws_sc = wb.create_sheet("供应商品类评分卡")
ws_sp = wb.create_sheet("供应商汇总评分卡")
ws_ana = wb.create_sheet("短板与投诉分析")
ws_plan = wb.create_sheet("改进辅导计划")
ws_cls = wb.create_sheet("归集闭合校验")

DET = "'服务事件明细归集'"
DIM = "'维度达成分析'"
SC = "'供应商品类评分卡'"
SP = "'供应商汇总评分卡'"
ANA = "'短板与投诉分析'"
D_FIRST, D_LAST = 4, 4 + N_EVENTS - 1
DIM_FIRST, DIM_LAST = 4, 4 + len(DIMS)          # 4..13 计分维度
CMP_ROW = DIM_LAST + 1                          # CMP 行=14
SC_FIRST, SC_LAST = 5, 5 + len(CELLS) - 1        # 5..20
SP_FIRST, SP_LAST = 4, 4 + len(SUPPLIERS) - 1    # 4..15
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RD = lambda col: f"{DIM}!${col}${DIM_FIRST}:${col}${DIM_LAST}"
RS = lambda col: f"{SC}!${col}${SC_FIRST}:${col}${SC_LAST}"

# ---- Sheet 服务事件明细归集 ----
det_head = ["事件编号", "供应商编码", "供应商名称", "品类编码", "品类名称",
            "维度编码", "维度名称", "事件子类", "业务单号", "发起部门",
            "发生日期", "要求时限口径", "实际值", "实际值单位", "判定结果",
            "是否投诉", "备注", "达成计数"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 供应商协同服务事件明细归集（{N_EVENTS}条，2026Q4）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, e in enumerate(EVENTS, D_FIRST):
    vals = [e["eid"], e["sup"], e["sup_name"], e["cat"], e["cat_name"],
            e["dim"], e["dim_name"], e["subtype"], e["docno"], e["dept"],
            e["date"], e["req"], e["actual"], e["unit"], e["verdict"],
            "是" if e["dim"] == "CMP" else "否", e["note"],
            (f'=IF(O{i}="达成",1,0)', 1 if e["verdict"] == "达成" else 0)]
    fmts = {6: INT_FMT, 11: DATE_FMT, 13: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [9, 9, 24, 9, 10, 9, 14, 14, 20, 9, 11, 46, 9, 8, 9, 8, 36, 9])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 维度达成分析 ----
dim_head = ["维度编码", "维度名称", "组别", "事件数", "达成数", "达成率",
            "平均实际值", "计量口径", "权重", "是否计分", "达标线", "判定"]
for ccol, h in enumerate(dim_head, 1):
    put(ws_dim, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dim.cell(row=1, column=1, value=f"{ENTITY} · 服务维度达成分析（{len(DIMS)}计分维度+CMP）").font = TITLE_FONT
ws_dim.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dim_head))
all_dim_rows = DIMS + [{"code": "CMP", "name": "跨部门投诉与协同问题", "group": "协同问题",
                        "weight": None, "sla_text": CMP_SLA_TEXT}]
for ri, d in enumerate(all_dim_rows, DIM_FIRST):
    code = d["code"]
    st = AGG["dim_stat"][code]
    is_cmp = code == "CMP"
    weight = "—" if is_cmp else float(d["weight"])
    acts = [e["actual"] for e in EVENTS if e["dim"] == code and e["actual"] is not None]
    mean_act = float(sum(acts) / len(acts)) if acts else 0.0
    vals = [
        code, d["name"], d["group"],
        (f"=COUNTIFS({R('F')},A{ri})", st["n"]),
        (f"=SUMIFS({R('R')},{R('F')},A{ri})", st["k"]),
        (f"=IF(D{ri}>0,ROUND(E{ri}/D{ri},6),0)", float(q6(st["rate"]))),
        (f"=IFERROR(AVERAGEIFS({R('M')},{R('F')},A{ri}),0)", mean_act),
        d.get("sla_text", CMP_SLA_TEXT),
        weight,
        "否" if is_cmp else "是",
        Decimal("0.80") if is_cmp else DIM_WEAK,
        (f'=IF(F{ri}>=K{ri},"达标","关注")', "达标" if st["rate"] >= (Decimal("0.80") if is_cmp else DIM_WEAK) else "关注"),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: RATIO6_FMT, 7: NUM2_FMT, 9: PCT2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_dim, ri, col, val, fmt=fmts.get(col))
dtr = CMP_ROW + 1
put(ws_dim, dtr, 1, "合计", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{DIM_FIRST}:D{CMP_ROW})", N_EVENTS, INT_FMT),
        (f"=SUM(E{DIM_FIRST}:E{CMP_ROW})",
         sum(AGG["dim_stat"][d["code"]]["k"] for d in all_dim_rows), INT_FMT),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
], 1):
    if f:
        put(ws_dim, dtr, col, (f, cache), fmt=fmt, bold=True)
    elif cache is not None:
        put(ws_dim, dtr, col, cache, bold=True)
autowidth(ws_dim, [9, 18, 12, 9, 9, 10, 11, 50, 8, 9, 9, 8])
wrap_all(ws_dim)
print("dim sheet done")

# ---- Sheet 供应商品类评分卡 ----
ws_sc.cell(row=1, column=1,
           value=f"{ENTITY} · 供应商×品类协同服务评分卡（{len(CELLS)}个评分格）").font = TITLE_FONT
ws_sc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=20)
ws_sc.cell(row=2, column=1,
           value="说明：F~O列为10个计分服务维度达成率，与「维度达成分析」I4:I13权重一一对应；"
                 "P列综合得分=Σ(权重×达成率)×100；Q列评级、R列短板维度数、S列事件总数均由公式实时计算。").font = NOTE_FONT
ws_sc.merge_cells(start_row=2, start_column=1, end_row=2, end_column=20)
dim_cols = [chr(ord("F") + j) for j in range(len(DIMS))]
for j, d in enumerate(DIMS):
    put(ws_sc, 3, 6 + j, d["code"], bold=True, fill=HDR_FILL)
sc_head = (["供应商编码", "供应商名称", "品类编码", "品类名称", "Q4采购额万元"]
           + [d["name"] for d in DIMS]
           + ["综合得分", "评级", "短板维度数", "事件总数", "短板维度"])
for ccol, h in enumerate(sc_head, 1):
    put(ws_sc, 4, ccol, h, bold=True, fill=HDR_FILL)
ws_sc.row_dimensions[4].height = 46
SC_ROW = {}
for ri, cell in enumerate(CELLS, SC_FIRST):
    sup, cat = cell
    SC_ROW[cell] = ri
    s = SUP_BY_CODE[sup]
    vals = [sup, s[1], cat, CAT_BY_CODE[cat][1], CELL_AMOUNTS[cell]]
    for j, d in enumerate(DIMS):
        code = d["code"]
        col = dim_cols[j]
        cnt = (f"=COUNTIFS({R('B')},$A{ri},{R('D')},$C{ri},{R('F')},F$3)")
        ach = (f"=SUMIFS({R('R')},{R('B')},$A{ri},{R('D')},$C{ri},{R('F')},F$3)")
        vals.append((f"=IF({cnt}=0,0,{ach}/{cnt})",
                     float(AGG["cell_rate"][(sup, cat, code)])))
    score_f = f"=ROUND(SUMPRODUCT({DIM}!$I${DIM_FIRST}:$I${DIM_LAST},F{ri}:O{ri})*100,2)"
    vals += [
        (score_f, float(q2(AGG["cell_score"][cell]))),
        (f'=IF(P{ri}>=85,"优秀",IF(P{ri}>=70,"良好",IF(P{ri}>=55,"合格","需辅导")))',
         AGG["cell_verdict"][cell]),
        (f'=COUNTIF(F{ri}:O{ri},"<0.75")', len(AGG["cell_weak"][cell])),
        (f"=COUNTIFS({R('B')},$A{ri},{R('D')},$C{ri})",
         AGG["cell_ev"][cell][1]),
        "、".join(DIM_BY_CODE[c]["name"] for c in AGG["cell_weak"][cell]) or "—",
    ]
    fmts = {5: NUM2_FMT, 16: NUM2_FMT, 19: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sc, ri, col, val, fmt=fmts.get(col))
sc_total_row = SC_LAST + 1
put(ws_sc, sc_total_row, 1, "合计", bold=True)
put(ws_sc, sc_total_row, 5, (f"=SUM(E{SC_FIRST}:E{SC_LAST})", float(TOTAL_AMOUNT)),
    fmt=NUM2_FMT, bold=True)
put(ws_sc, sc_total_row, 16, (f"=SUM(P{SC_FIRST}:P{SC_LAST})", 0.0), fmt=NUM2_FMT, bold=True)
put(ws_sc, sc_total_row, 19, (f"=SUM(S{SC_FIRST}:S{SC_LAST})", N_EVENTS), fmt=INT_FMT, bold=True)
autowidth(ws_sc, [10, 26, 9, 10, 13] + [9] * 10 + [10, 9, 10, 9, 26])
wrap_all(ws_sc)
print("scorecard sheet done")

# ---- Sheet 供应商汇总评分卡 ----
ws_sp.cell(row=1, column=1,
           value=f"{ENTITY} · 供应商协同服务汇总评分卡（{len(SUPPLIERS)}家）").font = TITLE_FONT
ws_sp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
ws_sp.cell(row=2, column=1,
           value="说明：F列综合得分=该供应商各评分格得分按Q4采购额加权平均；"
                 "K列改进优先级按附件05口径由得分/短板维度数/投诉数自动判定。").font = NOTE_FONT
ws_sp.merge_cells(start_row=2, start_column=1, end_row=2, end_column=14)
sp_head = ["供应商编码", "供应商名称", "所在城市", "供货品类格数", "采购额合计万元",
           "加权服务得分", "评级", "短板维度合计", "投诉问题数", "服务事件数",
           "达成事件数", "改进优先级", "主要短板维度", "上期评级"]
for ccol, h in enumerate(sp_head, 1):
    put(ws_sp, 3, ccol, h, bold=True, fill=HDR_FILL)
SP_ROW = {}
for ri, s in enumerate(SUPPLIERS, SP_FIRST):
    sup = s[0]
    SP_ROW[sup] = ri
    cells_s = AGG["sup_cells"][sup]
    weak_names = []
    seen = set()
    for c in cells_s:
        for wc in AGG["cell_weak"][c]:
            if wc not in seen:
                seen.add(wc)
                weak_names.append(DIM_BY_CODE[wc]["name"])
    sup_events = sum(AGG["cell_ev"][c][1] for c in cells_s)
    sup_ach = sum(AGG["cell_ev"][c][0] for c in cells_s)
    vals = [
        sup, s[1], s[2],
        (f"=COUNTIF({SC}!$A${SC_FIRST}:$A${SC_LAST},A{ri})", len(cells_s)),
        (f"=SUMIFS({SC}!$E${SC_FIRST}:$E${SC_LAST},{SC}!$A${SC_FIRST}:$A${SC_LAST},A{ri})",
         float(sum(CELL_AMOUNTS[c] for c in cells_s))),
        (f"=IF(E{ri}>0,ROUND(SUMPRODUCT(({SC}!$A${SC_FIRST}:$A${SC_LAST}=A{ri})"
         f"*{SC}!$E${SC_FIRST}:$E${SC_LAST}*{SC}!$P${SC_FIRST}:$P${SC_LAST})/E{ri},2),0)",
         float(AGG["sup_score"][sup])),
        (f'=IF(F{ri}>=85,"优秀",IF(F{ri}>=70,"良好",IF(F{ri}>=55,"合格","需辅导")))',
         AGG["sup_verdict"][sup]),
        (f"=SUMIFS({SC}!$R${SC_FIRST}:$R${SC_LAST},{SC}!$A${SC_FIRST}:$A${SC_LAST},A{ri})",
         AGG["sup_weak_cnt"][sup]),
        (f"=COUNTIFS({R('B')},A{ri},{R('F')},\"CMP\")", AGG["sup_cmp"].get(sup, 0)),
        (f"=COUNTIFS({R('B')},A{ri})", sup_events),
        (f"=SUMIFS({R('R')},{R('B')},A{ri})", sup_ach),
        (f'=IF(OR(F{ri}<55,H{ri}>=6,I{ri}>=5),"P1",IF(OR(F{ri}<70,H{ri}>=4,I{ri}>=3),"P2","P3"))',
         AGG["sup_priority"][sup]),
        "、".join(weak_names) if weak_names else "—",
        s[6],
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 8: INT_FMT, 9: INT_FMT,
            10: INT_FMT, 11: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sp, ri, col, val, fmt=fmts.get(col))
sp_total_row = SP_LAST + 1
put(ws_sp, sp_total_row, 1, "合计", bold=True)
put(ws_sp, sp_total_row, 5, (f"=SUM(E{SP_FIRST}:E{SP_LAST})", float(TOTAL_AMOUNT)),
    fmt=NUM2_FMT, bold=True)
put(ws_sp, sp_total_row, 9, (f"=SUM(I{SP_FIRST}:I{SP_LAST})", N_CMP), fmt=INT_FMT, bold=True)
put(ws_sp, sp_total_row, 10, (f"=SUM(J{SP_FIRST}:J{SP_LAST})", N_EVENTS), fmt=INT_FMT, bold=True)
put(ws_sp, sp_total_row, 11, (f"=SUM(K{SP_FIRST}:K{SP_LAST})",
    sum(AGG["dim_stat"][d["code"]]["k"] for d in DIMS)
    + AGG["dim_stat"]["CMP"]["k"]), fmt=INT_FMT, bold=True)
autowidth(ws_sp, [10, 26, 8, 11, 14, 12, 9, 12, 11, 11, 11, 10, 34, 10])
wrap_all(ws_sp)
print("supplier summary sheet done")

# ---- Sheet 短板与投诉分析 ----
ANA = "'短板与投诉分析'"
PL = "'改进辅导计划'"
CLS = "'归集闭合校验'"
ws_ana.cell(row=1, column=1,
            value=f"{ENTITY} · 服务短板维度排行、投诉热点与改进优先级").font = TITLE_FONT
ws_ana.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)

def ana_sec(row, text):
    put(ws_ana, row, 1, text, bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
    ws_ana.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)

# 一、短板维度排行（10个计分维度，F~O列对应）
ana_sec(3, "一、服务维度短板排行（按短板格数降序）")
ana_head1 = ["维度编码", "维度名称", "短板格数", "短板占比", "最低格达成率",
             "最低格供应商", "判定"]
for ccol, h in enumerate(ana_head1, 1):
    put(ws_ana, 4, ccol, h, bold=True, fill=HDR_FILL)
dim_weak_stat = []
for j, d in enumerate(DIMS):
    col = dim_cols[j]
    weak_cells = [c for c in CELLS
                  if AGG["cell_rate"][(c[0], c[1], d["code"])] < DIM_WEAK]
    rates = [AGG["cell_rate"][(c[0], c[1], d["code"])] for c in CELLS]
    min_rate = min(rates)
    min_cell = next(c for c in CELLS
                    if AGG["cell_rate"][(c[0], c[1], d["code"])] == min_rate)
    cnt = len(weak_cells)
    share = Decimal(cnt) / Decimal(len(CELLS))
    dim_weak_stat.append(dict(code=d["code"], cnt=cnt, share=share,
                              min_rate=min_rate, min_cell=min_cell))
# 按短板格数降序输出（并列按维度编码）
order = sorted(range(len(DIMS)),
               key=lambda j: (-dim_weak_stat[j]["cnt"], DIMS[j]["code"]))
for ri, j in enumerate(order, 5):
    d = DIMS[j]
    st = dim_weak_stat[j]
    col = dim_cols[j]
    min_sup = SUP_BY_CODE[st["min_cell"][0]][1]
    vals = [
        d["code"], d["name"],
        (f'=COUNTIF({SC}!{col}${SC_FIRST}:{col}${SC_LAST},"<0.75")', st["cnt"]),
        (f"=IF(C{ri}>0,C{ri}/COUNTA({SC}!$A${SC_FIRST}:$A${SC_LAST}),0)", float(st["share"])),
        (f"=MIN({SC}!{col}${SC_FIRST}:{col}${SC_LAST})", float(st["min_rate"])),
        (f"=INDEX({SC}!$B${SC_FIRST}:$B${SC_LAST},MATCH(E{ri},{SC}!{col}${SC_FIRST}:{col}${SC_LAST},0))",
         min_sup),
        (f'=IF(C{ri}>=3,"共性短板","个别短板")', "共性短板" if st["cnt"] >= 3 else "个别短板"),
    ]
    fmts = {3: INT_FMT, 4: RATIO6_FMT, 5: RATIO6_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_ana, ri, ccol, val, fmt=fmts.get(ccol))
# 注：短板格数排序为展示序；F列最低格达成率公式引用E列自身，需改为直接MIN匹配供应商
# 修正：E列=MIN值，F列=INDEX/MATCH(E) —— 上面已正确（MATCH用E{ri}）。

# 二、投诉部门热点
ana_sec(16, "二、跨部门投诉与协同问题 · 发起部门热点")
ana_head2 = ["发起部门", "投诉问题数", "占比", "判定"]
for ccol, h in enumerate(ana_head2, 1):
    put(ws_ana, 17, ccol, h, bold=True, fill=HDR_FILL)
dept_rows_rng = (18, 18 + len(DEPTS) - 1)
for ri, dept in enumerate(DEPTS, 18):
    n = AGG["dept_hot"][dept]["n"]
    share = AGG["dept_hot"][dept]["share"]
    vals = [
        dept,
        (f"=COUNTIFS({R('J')},A{ri},{R('F')},\"CMP\")", n),
        (f"=IF(SUM($B${dept_rows_rng[0]}:$B${dept_rows_rng[1]})>0,"
         f"B{ri}/SUM($B${dept_rows_rng[0]}:$B${dept_rows_rng[1]}),0)", float(share)),
        (f'=IF(C{ri}>={float(COMPLAINT_HOT)},"集中热点","一般")',
         "集中热点" if share >= COMPLAINT_HOT else "一般"),
    ]
    fmts = {2: INT_FMT, 3: RATIO6_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_ana, ri, ccol, val, fmt=fmts.get(ccol))

# 三、问题类型分布
ana_sec(25, "三、投诉问题类型分布")
ana_head3 = ["问题类型", "投诉问题数", "占比"]
for ccol, h in enumerate(ana_head3, 1):
    put(ws_ana, 26, ccol, h, bold=True, fill=HDR_FILL)
type_rng = (27, 27 + len(CMP_SUBS) - 1)
for ri, sub in enumerate(CMP_SUBS, 27):
    name = sub[0]
    n = AGG["sub_cmp"].get(name, 0)
    share = Decimal(n) / Decimal(AGG["total_cmp"]) if AGG["total_cmp"] else Decimal("0")
    vals = [
        name,
        (f"=COUNTIFS({R('H')},A{ri},{R('F')},\"CMP\")", n),
        (f"=IF(SUM($B${type_rng[0]}:$B${type_rng[1]})>0,"
         f"B{ri}/SUM($B${type_rng[0]}:$B${type_rng[1]}),0)", float(share)),
    ]
    fmts = {2: INT_FMT, 3: RATIO6_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_ana, ri, ccol, val, fmt=fmts.get(ccol))

# 四、改进优先级名单（P1/P2供应商）
ana_sec(34, "四、改进优先级名单（P1/P2供应商）")
ana_head4 = ["供应商编码", "供应商名称", "加权服务得分", "改进优先级",
             "短板维度合计", "投诉问题数"]
for ccol, h in enumerate(ana_head4, 1):
    put(ws_ana, 35, ccol, h, bold=True, fill=HDR_FILL)
pri_list = [s for s in SUPPLIERS
            if AGG["sup_priority"][s[0]] in ("P1", "P2")]
pri_list.sort(key=lambda s: (0 if AGG["sup_priority"][s[0]] == "P1" else 1, s[0]))
for ri, s in enumerate(pri_list, 36):
    sup = s[0]
    spr = SP_ROW[sup]
    vals = [
        sup, s[1],
        (f"={SP}!F{spr}", float(AGG["sup_score"][sup])),
        (f"={SP}!L{spr}", AGG["sup_priority"][sup]),
        (f"={SP}!H{spr}", AGG["sup_weak_cnt"][sup]),
        (f"={SP}!I{spr}", AGG["sup_cmp"].get(sup, 0)),
    ]
    fmts = {3: NUM2_FMT, 5: INT_FMT, 6: INT_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_ana, ri, ccol, val, fmt=fmts.get(ccol))
autowidth(ws_ana, [14, 20, 11, 11, 13, 14, 12])
wrap_all(ws_ana)
print("analysis sheet done")

# ---- Sheet 改进辅导计划 ----
ws_plan.cell(row=1, column=1,
             value=f"{ENTITY} · 供应商协同服务改进辅导计划（{len(CELLS)}个评分格全覆盖）").font = TITLE_FONT
ws_plan.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
ws_plan.cell(row=2, column=1,
             value="说明：D~G列引用评分卡/汇总卡公式结果；H~M列为辅导措施要素，"
                   "按附件05优先级口径逐格制定，计划完成时限2027-01-31，复查节点2027-03-31。").font = NOTE_FONT
ws_plan.merge_cells(start_row=2, start_column=1, end_row=2, end_column=13)
plan_head = ["供应商编码", "品类编码", "品类名称", "综合得分", "评级", "短板维度数",
             "改进优先级", "主要短板维度", "投诉集中部门", "辅导措施", "责任部门",
             "计划完成时限", "复查节点"]
for ccol, h in enumerate(plan_head, 1):
    put(ws_plan, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_plan.row_dimensions[3].height = 40
MEASURE = {"优秀": "保持现有协同水平，纳入标杆经验库，季度例行回顾",
           "良好": "针对短板维度定向辅导，明确责任人与完成时限，季度复查",
           "合格": "制定30天改进计划，逐项闭环短板维度，月度复查",
           "需辅导": "升级供应商管理部督导，30天内提交整改方案，双周跟踪"}
for ri, cell in enumerate(CELLS, 4):
    sup, cat = cell
    sc_r = SC_ROW[cell]
    sp_r = SP_ROW[sup]
    weak_names = "、".join(DIM_BY_CODE[c]["name"] for c in AGG["cell_weak"][cell]) or "—"
    cmp_depts = defaultdict(int)
    for e in EVENTS:
        if e["sup"] == sup and e["cat"] == cat and e["dim"] == "CMP":
            cmp_depts[e["dept"]] += 1
    top_dept = max(cmp_depts.items(), key=lambda kv: (-kv[1], kv[0]))[0] if cmp_depts else "—"
    verdict = AGG["cell_verdict"][cell]
    vals = [
        sup, cat, CAT_BY_CODE[cat][1],
        (f"={SC}!P{sc_r}", float(q2(AGG["cell_score"][cell]))),
        (f"={SC}!Q{sc_r}", verdict),
        (f"={SC}!R{sc_r}", len(AGG["cell_weak"][cell])),
        (f"={SP}!L{sp_r}", AGG["sup_priority"][sup]),
        weak_names, top_dept, MEASURE[verdict],
        "供应商管理部牵头，采购部协同",
        "2027-01-31", "2027-03-31 复查验收",
    ]
    fmts = {4: NUM2_FMT, 6: INT_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_plan, ri, ccol, val, fmt=fmts.get(ccol))
autowidth(ws_plan, [10, 9, 10, 10, 9, 11, 10, 30, 12, 52, 20, 13, 16])
wrap_all(ws_plan)
print("plan sheet done")

# ---- Sheet 归集闭合校验 ----
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 归集闭合校验（多层口径一致性核对）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
cls_head = ["校验项", "明细层", "维度层", "评分卡层", "供应商层", "最大差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
CLS_ROWS = {}
checks = [
    ("服务事件总数",
     (f"=COUNTA({R('A')})", N_EVENTS),
     (f"=SUM({DIM}!$D$4:$D$14)", N_EVENTS),
     (f"=SUM({SC}!$S$5:$S$20)", N_EVENTS),
     (f"=SUM({SP}!$J$4:$J$15)", N_EVENTS)),
    ("达成事件数",
     (f"=SUM({R('R')})", sum(AGG["dim_stat"][d["code"]]["k"] for d in DIMS)
      + AGG["dim_stat"]["CMP"]["k"]),
     (f"=SUM({DIM}!$E$4:$E$14)",
      sum(AGG["dim_stat"][d["code"]]["k"] for d in DIMS)
      + AGG["dim_stat"]["CMP"]["k"]),
     "—",
     (f"=SUM({SP}!$K$4:$K$15)",
      sum(AGG["dim_stat"][d["code"]]["k"] for d in DIMS)
      + AGG["dim_stat"]["CMP"]["k"])),
    ("投诉协同问题数",
     (f"=COUNTIFS({R('F')},\"CMP\")", N_CMP),
     (f"={DIM}!$D$14", N_CMP),
     (f"=SUM({ANA}!$B$18:$B$23)", N_CMP),
     (f"=SUM({SP}!$I$4:$I$15)", N_CMP)),
    ("供应商×品类评分格数",
     (f"=COUNTA({SC}!$A$5:$A$20)", len(CELLS)),
     (f"=SUM({SP}!$D$4:$D$15)", len(CELLS)),
     (f"=COUNTA({PL}!$A$4:$A$19)", len(CELLS)),
     "—"),
    ("Q4采购额合计（万元）",
     (f"=SUM({SC}!$E$5:$E$20)", float(TOTAL_AMOUNT)),
     (f"=SUM({SP}!$E$4:$E$15)", float(TOTAL_AMOUNT)),
     float(TOTAL_AMOUNT),
     "—"),
]
TOT_ACH = sum(AGG["dim_stat"][d["code"]]["k"] for d in DIMS) + AGG["dim_stat"]["CMP"]["k"]
for i, (name, l1, l2, l3, l4) in enumerate(checks):
    ri = 4 + i
    CLS_ROWS[name] = ri
    vals = [name]
    for layer in (l1, l2, l3, l4):
        vals.append(layer)
    # F 最大差：仅对数值层两两比较（文本层"—"跳过）
    num_cols = []
    for ci, layer in enumerate((l1, l2, l3, l4), 2):
        if isinstance(layer, tuple) or isinstance(layer, (int, float)):
            num_cols.append(chr(ord("B") + ci - 1))
    diffs = "+".join(f"ABS({c}{ri}-{num_cols[0]}{ri})" for c in num_cols[1:])
    f_formula = f"=MAX({diffs})" if len(num_cols) > 1 else "=0"
    vals += [(f_formula, 0), (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合")]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT}
    for ccol, val in enumerate(vals, 1):
        put(ws_cls, ri, ccol, val, fmt=fmts.get(ccol))
# 得分范围校验行
ri = 4 + len(checks)
min_score = min(AGG["cell_score"].values())
max_score = max(AGG["cell_score"].values())
vals = ["评分得分范围（最低~最高）",
        (f"=MIN({SC}!$P$5:$P$20)", float(q2(min_score))),
        (f"=MAX({SC}!$P$5:$P$20)", float(q2(max_score))), "—", "—",
        (f"=IF(AND(B{ri}>=0,C{ri}<=100),0,1)", 0),
        (f'=IF(F{ri}=0,"闭合","不闭合")', "闭合")]
for ccol, val in enumerate(vals, 1):
    put(ws_cls, ri, ccol, val, fmt={2: NUM2_FMT, 3: NUM2_FMT}.get(ccol))
CLS_LAST = ri
autowidth(ws_cls, [26, 13, 13, 13, 13, 11, 9])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet 服务评分结论总览 ----
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 2026Q4供应商协同服务表现评估结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws_sum.cell(row=2, column=1,
            value=f"评估期间{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}；"
                  f"评估基准日{ASSESS_DATE.isoformat()}；口径见附件01~05。").font = NOTE_FONT
ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=4)
sum_head = ["指标", "数值", "单位/口径", "数据来源"]
for ccol, h in enumerate(sum_head, 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
sla_num = (f"(SUMIFS({DIM}!$E$4:$E$13,{DIM}!$C$4:$C$13,\"SLA时效\")"
           f"+SUMIFS({DIM}!$E$4:$E$13,{DIM}!$C$4:$C$13,\"按期事项\"))")
sla_den = (f"(SUMIFS({DIM}!$D$4:$D$13,{DIM}!$C$4:$C$13,\"SLA时效\")"
           f"+SUMIFS({DIM}!$D$4:$D$13,{DIM}!$C$4:$C$13,\"按期事项\"))")
weighted_avg = (f"=ROUND(SUMPRODUCT({SC}!$E$5:$E$20,{SC}!$P$5:$P$20)"
                f"/SUM({SC}!$E$5:$E$20),2)")
WA_CACHE = float(q2(sum(q2(AGG["cell_score"][c]) * CELL_AMOUNTS[c] for c in CELLS)
                     / TOTAL_AMOUNT))
kpis = [
    ("评估供应商数", f"=COUNTA({SP}!$A$4:$A$15)", len(SUPPLIERS), INT_FMT, "家", "供应商汇总评分卡"),
    ("评估品类数", f"=SUMPRODUCT(1/COUNTIF({SC}!$D$5:$D$20,{SC}!$D$5:$D$20))",
     len(CATS), INT_FMT, "个", "供应商品类评分卡"),
    ("供应商×品类评分格数", f"=COUNTA({SC}!$A$5:$A$20)", len(CELLS), INT_FMT, "格", "供应商品类评分卡"),
    ("服务事件总数", f"=COUNTA({R('A')})", N_EVENTS, INT_FMT, "条", "服务事件明细归集"),
    ("计分服务事件数", f"=COUNTA({R('A')})-COUNTIFS({R('F')},\"CMP\")",
     N_SCORED, INT_FMT, "条", "服务事件明细归集"),
    ("投诉协同问题数", f"=COUNTIFS({R('F')},\"CMP\")", N_CMP, INT_FMT, "条", "服务事件明细归集"),
    ("响应SLA达成率", f"={sla_num}/{sla_den}",
     float(AGG["headline"]["sla_rate"]), RATIO6_FMT, "比率(6位)", "维度达成分析"),
    ("资料一次通过率", f"={DIM}!$F$6",
     float(q6(AGG["dim_stat"]["D03"]["rate"])), RATIO6_FMT, "比率(6位)", "维度达成分析"),
    ("协同问题关闭率", f"={DIM}!$F$14",
     float(q6(AGG["dim_stat"]["CMP"]["rate"])), RATIO6_FMT, "比率(6位)", "维度达成分析"),
    ("采购额加权平均服务得分", weighted_avg, WA_CACHE, NUM2_FMT, "分", "供应商品类评分卡"),
    ("优秀格数", f'=COUNTIF({SC}!$Q$5:$Q$20,"优秀")',
     sum(1 for c in CELLS if AGG["cell_verdict"][c] == "优秀"), INT_FMT, "格", "供应商品类评分卡"),
    ("良好格数", f'=COUNTIF({SC}!$Q$5:$Q$20,"良好")',
     sum(1 for c in CELLS if AGG["cell_verdict"][c] == "良好"), INT_FMT, "格", "供应商品类评分卡"),
    ("合格格数", f'=COUNTIF({SC}!$Q$5:$Q$20,"合格")',
     sum(1 for c in CELLS if AGG["cell_verdict"][c] == "合格"), INT_FMT, "格", "供应商品类评分卡"),
    ("需辅导格数", f'=COUNTIF({SC}!$Q$5:$Q$20,"需辅导")',
     sum(1 for c in CELLS if AGG["cell_verdict"][c] == "需辅导"), INT_FMT, "格", "供应商品类评分卡"),
    ("短板维度总数", f"=SUM({SC}!$R$5:$R$20)",
     sum(len(AGG["cell_weak"][c]) for c in CELLS), INT_FMT, "个", "供应商品类评分卡"),
    ("短板格数", f'=COUNTIF({SC}!$R$5:$R$20,">0")',
     sum(1 for c in CELLS if AGG["cell_weak"][c]), INT_FMT, "格", "供应商品类评分卡"),
    ("投诉发起部门数", f"=COUNTA({ANA}!$A$18:$A$23)",
     sum(1 for d in DEPTS if AGG["dept_hot"][d]["n"] > 0), INT_FMT, "个", "短板与投诉分析"),
    ("投诉集中热点部门数", f'=COUNTIF({ANA}!$D$18:$D$23,"集中热点")',
     sum(1 for d in DEPTS if AGG["dept_hot"][d]["share"] >= COMPLAINT_HOT),
     INT_FMT, "个", "短板与投诉分析"),
    ("边界判例数", "4", 4, INT_FMT, "项",
     "恰0.75维度/恰70.00得分/期间首末日/未闭环投诉"),
    ("最大闭合差", f"=MAX({CLS}!$F$4:$F${CLS_LAST})", 0, NUM2_FMT, "—", "归集闭合校验"),
    ("全部闭合", f'=IF(MAX({CLS}!$F$4:$F${CLS_LAST})=0,"是","否")', "是", None, "—", "归集闭合校验"),
]
for ri, (name, formula, cache, fmt, unit, src) in enumerate(kpis, 4):
    if formula.startswith("="):
        put(ws_sum, ri, 2, (formula, cache), fmt=fmt)
    else:
        put(ws_sum, ri, 2, cache, fmt=fmt)
    put(ws_sum, ri, 1, name)
    put(ws_sum, ri, 3, unit)
    put(ws_sum, ri, 4, src)
autowidth(ws_sum, [22, 14, 14, 16])
wrap_all(ws_sum)
print("overview sheet done")

DEL_PATH = os.path.join(DEL, "棉朵BloomBaby_供应商协同服务评分卡与辅导计划.xlsx")
expected = save_with_cache(wb, DEL_PATH)
errors = verify_formula_cache(DEL_PATH, expected)
assert not errors, "\n".join(errors[:20])
print("deliverable saved, formula cells:", len(expected), "| verify OK")

# ============================================================
# 十三、stats.json 与全量断言
# ============================================================
weak_dim_count = sum(len(AGG["cell_weak"][c]) for c in CELLS)
stats = {
    "tid": TID,
    "seed": SEED,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS, "label": PERIOD_LABEL},
    "scale": {
        "suppliers": len(SUPPLIERS), "categories": len(CATS),
        "score_cells": len(CELLS), "events_total": N_EVENTS,
        "events_scored": N_SCORED, "events_cmp": N_CMP,
        "service_dims": len(DIMS),
    },
    "boundary_case": {
        "cell": f"{BOUNDARY['cell'][0]}x{BOUNDARY['cell'][1]}",
        "raw_score": str(BOUNDARY["raw"]), "q2_score": str(BOUNDARY["q2"]),
        "target": "70.00", "choices": {k: v for k, v in BOUNDARY["choices"].items()},
    },
    "exact_075_case": {"cell": "SV-01xDIAPER", "dim": "D04",
                       "rate": str(AGG["cell_rate"][("SV-01", "DIAPER", "D04")])},
    "headline": {
        "sla_achieve_rate": str(q6(AGG["headline"]["sla_rate"])),
        "doc_first_pass_rate": str(q6(AGG["headline"]["doc_rate"])),
        "cmp_close_rate": str(q6(AGG["headline"]["cmp_rate"])),
        "weighted_avg_score": str(WA_CACHE),
    },
    "distribution": {
        "cell_verdicts": {f"{c[0]}x{c[1]}": AGG["cell_verdict"][c] for c in CELLS},
        "supplier_scores": {s: str(AGG["sup_score"][s]) for s in SUP_CODES},
        "supplier_verdicts": {s: AGG["sup_verdict"][s] for s in SUP_CODES},
        "supplier_priority": {s: AGG["sup_priority"][s] for s in SUP_CODES},
        "weak_cells": sum(1 for c in CELLS if AGG["cell_weak"][c]),
        "weak_dim_instances": weak_dim_count,
        "weak_dims_per_cell": {f"{c[0]}x{c[1]}": AGG["cell_weak"][c] for c in CELLS
                               if AGG["cell_weak"][c]},
        "total_amount_wan": str(TOTAL_AMOUNT),
        "cmp_total": N_CMP,
        "cmp_unclosed": sum(1 for e in EVENTS if e["dim"] == "CMP" and e["outcome"] == "open"),
        "dept_hot": {d: {"n": AGG["dept_hot"][d]["n"],
                         "share": str(q6(AGG["dept_hot"][d]["share"]))} for d in DEPTS},
        "issue_type_dist": {k: v for k, v in sorted(AGG["sub_cmp"].items())},
    },
    "assertions": {},
    "formula_verification": {"deliverable": DEL_PATH, "cells": len(expected),
                             "errors": 0},
}
A = stats["assertions"]
A["weights_sum_1"] = abs(sum(d["weight"] for d in DIMS) - Decimal("1")) < Decimal("0.000001")
A["cells_16"] = len(CELLS) == 16
A["events_count"] = N_EVENTS == sum(AGG["cell_ev"][c][1] for c in CELLS)
A["scored_count"] = N_SCORED == sum(v[1] for v in AGG["cell_dim"].values())
A["cmp_count"] = N_CMP == AGG["total_cmp"]
A["boundary_exact"] = BOUNDARY["q2"] == Decimal("70.00")
A["exact075_not_weak"] = "D04" not in AGG["cell_weak"][("SV-01", "DIAPER")]
A["date_start_included"] = any(e["date"] == PERIOD_START for e in EVENTS)
A["date_end_included"] = any(e["date"] == PERIOD_END for e in EVENTS)
A["unclosed_cmp_exists"] = any(e["dim"] == "CMP" and e["outcome"] == "open" for e in EVENTS)
A["amount_closure"] = q2(sum(CELL_AMOUNTS[c] for c in AGG["sup_cells"]["SV-01"])
                        + sum(CELL_AMOUNTS[c] for s in SUP_CODES if s != "SV-01"
                              for c in AGG["sup_cells"][s])) == TOTAL_AMOUNT
vc = defaultdict(int)
for c in CELLS:
    vc[AGG["cell_verdict"][c]] += 1
A["verdict_spread"] = all(vc.get(t, 0) >= 1 for t in ("优秀", "良好", "合格", "需辅导"))
A["weak_cells_ge6"] = sum(1 for c in CELLS if AGG["cell_weak"][c]) >= 6
A["weak_inst_ge12"] = weak_dim_count >= 12
A["dept_hot_ge30"] = AGG["dept_hot"]["计划部"]["share"] >= Decimal("0.30")
A["dept_hot_lt50"] = AGG["dept_hot"]["计划部"]["share"] < Decimal("0.50")
A["dept_ge4"] = sum(1 for d in DEPTS if AGG["dept_hot"][d]["n"] > 0) >= 4
A["cmp_ge18"] = N_CMP >= 18
A["formula_verify_zero"] = not errors
assert all(A.values()), {k: v for k, v in A.items() if not v}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written | assertions all True")

# ============================================================
# 十四、禁词扫描（xlsx XML 全量）
# ============================================================
BANNED_TOKENS = ["朵" + "芽", "Dooya", "dooya", "乐购优品"]
scan_files = []
for d in (ATT, DEL):
    for fn in sorted(os.listdir(d)):
        if fn.endswith(".xlsx"):
            scan_files.append(os.path.join(d, fn))
bad = []
for path in scan_files:
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                data = z.read(name)
                for tok in BANNED_TOKENS:
                    if tok.encode("utf-8") in data:
                        bad.append((os.path.basename(path), name, tok))
assert not bad, f"禁词命中: {bad}"
print(f"banned-token scan OK over {len(scan_files)} xlsx")

print("ALL DONE")


