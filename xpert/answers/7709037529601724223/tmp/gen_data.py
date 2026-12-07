#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037529601724223 经营目标与绩效复盘工作流 > 制定经营纠偏方案（P2）
棉朵BloomBaby Q4新客与毛利双缺口纠偏：影响×可行性排序、组合测算、止损、
责任人、里程碑、资源与退出。所有派生数字由原始输入自下而上实算。
仅写入本答案包及 docs/tasks/7709037529601724223.md。
"""
import json
import math
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037529601724223"
ENTITY = "棉朵BloomBaby"
LEGAL = "棉朵（上海）母婴科技有限公司"
ASOF = "2026-10-12"
PERIOD = "2026年Q4（10-01至12-31）"
ELAPSED, TOTAL_DAYS = 36, 92
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
DOC = os.path.join(ROOT, "docs", "tasks", TID + ".md")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ---------- 原始输入：3渠道Q4截至10-11累计与剩余季度预测 ----------
CHANNELS = [
    dict(name="Amazon US", sales=3600000.0, margin=0.325, new=1600,
         q4_rev_target=11200000.0, q4_new_target=7800, rem_rev=5600000.0, owner="海外运营经理"),
    dict(name="TikTok Shop US", sales=2160000.0, margin=0.285, new=1100,
         q4_rev_target=7200000.0, q4_new_target=5700, rem_rev=3360000.0, owner="内容电商经理"),
    dict(name="DTC独立站", sales=2880000.0, margin=0.310, new=900,
         q4_rev_target=8600000.0, q4_new_target=4500, rem_rev=4480000.0, owner="独立站负责人"),
]
for c in CHANNELS:
    c["gp"] = c["sales"] * c["margin"]
    c["time_rev_target"] = c["q4_rev_target"] * ELAPSED / TOTAL_DAYS
    c["time_new_target"] = c["q4_new_target"] * ELAPSED / TOTAL_DAYS
    c["rev_gap"] = c["time_rev_target"] - c["sales"]
    c["new_gap"] = c["time_new_target"] - c["new"]
    c["proj_rev"] = c["sales"] / ELAPSED * TOTAL_DAYS
    c["proj_new"] = c["new"] / ELAPSED * TOTAL_DAYS
SALES = sum(c["sales"] for c in CHANNELS)
GP = sum(c["gp"] for c in CHANNELS)
MARGIN = GP / SALES
NEW = sum(c["new"] for c in CHANNELS)
REV_TARGET = sum(c["q4_rev_target"] for c in CHANNELS)
NEW_TARGET = sum(c["q4_new_target"] for c in CHANNELS)
MARGIN_TARGET = 0.34
TIME_PROGRESS = ELAPSED / TOTAL_DAYS
TIME_REV_TARGET = REV_TARGET * TIME_PROGRESS
TIME_NEW_TARGET = NEW_TARGET * TIME_PROGRESS
REV_GAP = TIME_REV_TARGET - SALES
NEW_GAP = TIME_NEW_TARGET - NEW
GP_GAP = SALES * (MARGIN_TARGET - MARGIN)
PROJ_REV = SALES / ELAPSED * TOTAL_DAYS
PROJ_NEW = NEW / ELAPSED * TOTAL_DAYS
REV_FORECAST_GAP = REV_TARGET - PROJ_REV
NEW_FORECAST_GAP = NEW_TARGET - PROJ_NEW
REM_REV = sum(c["rem_rev"] for c in CHANNELS)
assert math.isclose(REM_REV, PROJ_REV - SALES, abs_tol=1e-6)
assert math.isclose(SALES, 8640000.0, abs_tol=1e-6)
assert math.isclose(GP, 2678400.0, abs_tol=1e-6)
assert NEW == 3600 and len(CHANNELS) == 3

# ---------- 措施库：新客、毛利率影响、资源成本与证据约束 ----------
ACTIONS = [
    dict(id="M-01", name="TikTok低毛利套装止损+高意向素材", channel="TikTok Shop US",
         impact=5, feasibility=5, new=600, uplift=0.0045, cost=18000.0, cac=30.0,
         owner="内容电商经理", milestone="2026-10-16", evidence="E-01/E-03",
         rationale="套装佣金与 coupons 稀释毛利；负词与素材测试可在现有人力内48小时上线",
         guard="渠道剩余预测毛利率≥29.500000%；增量CAC≤30.00元"),
    dict(id="M-02", name="Amazon高意向搜索词扩量+否词清理", channel="Amazon US",
         impact=5, feasibility=4, new=2200, uplift=0.0010, cost=171600.0, cac=78.0,
         owner="海外运营经理", milestone="2026-10-20", evidence="E-02/E-04",
         rationale="品牌词外高意向长尾仍有库存；广告账户与素材可直接扩量，需每日否词",
         guard="增量CAC≤78.00元；广告贡献毛利/花费≥1.150000"),
    dict(id="M-03", name="DTC首单欢迎流与组合购试点", channel="DTC独立站",
         impact=3, feasibility=3, new=800, uplift=0.0025, cost=51200.0, cac=64.0,
         owner="独立站负责人", milestone="2026-10-23", evidence="E-05/E-07",
         rationale="弃购邮件与会员券可低成本测试，但归因窗口和隐私授权限制放量",
         guard="增量CAC≤64.00元；首单毛利率≥30.000000%"),
    dict(id="M-04", name="包材与入仓作业降本（不降价）", channel="全渠道",
         impact=4, feasibility=3, new=0, uplift=0.0055, cost=36000.0, owner="供应链经理",
         milestone="2026-11-13", evidence="E-06/E-08",
         rationale="包材减重与箱型优化有明确BOM节省，但需质量验证和供应商切换",
         guard="破损率不升；单位履约成本下降≥0.80元/单"),
    dict(id="M-05", name="全渠道无差别大额券（否决）", channel="全渠道",
         impact=3, feasibility=1, new=5000, uplift=-0.0120, cost=280000.0, cac=56.0,
         owner="营销总监", milestone="不排期", evidence="E-09/E-10",
         rationale="短期新客可能达标但 coupon 直接侵蚀毛利，且与M-01/M-03新客重叠",
         guard="不启动；仅在M-01~M-04均失败后重新评审"),
]
UNIT_NEW_CONTRIBUTION = 85.0
PORTFOLIO_CAP = 300000.0
for a in ACTIONS:
    a["score"] = a["impact"] * a["feasibility"]
    a["gp_effect"] = a["uplift"] * REM_REV
    a["new_value"] = a["new"] * UNIT_NEW_CONTRIBUTION
    a["net_value"] = a["new_value"] + a["gp_effect"] - a["cost"]
    a["roi"] = a["net_value"] / a["cost"] if a["cost"] else 0.0
    a["approved"] = a["id"] != "M-05"
for a in ACTIONS:
    a["rank"] = 1 + sum(1 for b in ACTIONS if b["score"] > a["score"])
APPROVED = [a for a in ACTIONS if a["approved"]]
REJECTED = [a for a in ACTIONS if not a["approved"]]
PORT_COST = sum(a["cost"] for a in APPROVED)
PORT_NEW = sum(a["new"] for a in APPROVED)
PORT_UPLIFT = sum(a["uplift"] for a in APPROVED)
PORT_GP = sum(a["gp_effect"] for a in APPROVED)
PORT_NEW_VALUE = sum(a["new_value"] for a in APPROVED)
PORT_NET = sum(a["net_value"] for a in APPROVED)
PORT_ROI = PORT_NET / PORT_COST
PROJ_NEW_AFTER = PROJ_NEW + PORT_NEW
PROJ_MARGIN_AFTER = MARGIN + PORT_UPLIFT
NEW_GAP_AFTER = NEW_TARGET - PROJ_NEW_AFTER
MARGIN_GAP_AFTER = MARGIN_TARGET - PROJ_MARGIN_AFTER
NEW_CLOSURE = PORT_NEW / NEW_FORECAST_GAP
MARGIN_CLOSURE = PORT_UPLIFT / (MARGIN_TARGET - MARGIN)
assert PORT_COST <= PORTFOLIO_CAP
assert len(APPROVED) == 4 and len(REJECTED) == 1
assert PORT_NEW == 3600 and math.isclose(PORT_UPLIFT, 0.0135, abs_tol=1e-12)
assert math.isclose(PORT_GP, sum(a["gp_effect"] for a in APPROVED), abs_tol=1e-6)
assert math.isclose(sum(a["net_value"] for a in ACTIONS), PORT_NET + REJECTED[0]["net_value"], abs_tol=1e-6)
assert math.isclose(NEW_GAP_AFTER, NEW_FORECAST_GAP - PORT_NEW, abs_tol=1e-6)
assert math.isclose(MARGIN_GAP_AFTER, MARGIN_TARGET - MARGIN - PORT_UPLIFT, abs_tol=1e-12)

MILESTONES = [
    ["G-01", "2026-10-16", "M-01上线；全部批准措施责任人与预算锁定", "内容电商经理", "M-01已上线且组合成本≤300,000.00元", "未达则冻结M-02扩量增量"],
    ["G-02", "2026-10-23", "M-02/M-03完成首轮小流量验证", "海外运营经理", "两项增量CAC分别≤78.00/64.00元", "任一连续7日超线即停投复盘"],
    ["G-03", "2026-10-31", "第一次经营护栏评审", "FP&A负责人", "滚动7日增量贡献>0；组合成本≤300,000.00元", "触发止损则只保留M-04"],
    ["G-04", "2026-11-13", "M-04质量与降本验收", "供应链经理", "破损率不升且单位成本下降≥0.80元", "验收失败则回退原包材并终止M-04"],
    ["G-05", "2026-11-30", "第二次组合去留评审", "经营总经理", "预测毛利率≥32.000000%；预测新客≥12,000", "未达则收缩至已验证措施，不追加券补"],
    ["G-06", "2026-12-31", "季度退出与复盘归档", "经营复盘经理", "实际新客/毛利、资源、止损记录完整", "无论是否达标均结项并归档假设"],
]
SOURCES = [
    ["E-01", "TikTok订单与coupons明细", "内容电商", "2026-10-11", "v1", "低毛利套装与新客增量"],
    ["E-02", "Amazon搜索词报告", "海外运营", "2026-10-11", "v2", "高意向词、CAC与转化"],
    ["E-03", "TikTok佣金结算单", "财务BP", "2026-10-10", "final", "渠道毛利率约束"],
    ["E-04", "Amazon广告账户授权", "营销", "2026-10-09", "v1", "预算与扩量权限"],
    ["E-05", "DTC弃购与欢迎流日志", "独立站", "2026-10-11", "v3", "归因窗口和授权"],
    ["E-06", "包材BOM与供应商报价", "供应链", "2026-10-08", "v2", "降本0.55pp假设"],
    ["E-07", "DTC首单毛利抽样", "财务BP", "2026-10-11", "v1", "首单毛利率约束"],
    ["E-08", "破损与客诉台账", "质量", "2026-10-11", "v1", "质量否决项"],
    ["E-09", "券核销与补贴台账", "营销", "2026-10-10", "v1", "M-05成本"],
    ["E-10", "新客去重规则", "数据", "2026-10-12", "v2", "跨措施去重与90日归因"],
]

# ---------- 样式、公式缓存与回读复算 ----------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE, FORMULA_AUDIT = {}, []
FILE_AUDIT, FILE_COUNTS = {}, {}
SAVE_START = 0
CNY, INT = '#,##0.00', '#,##0'
PCT, NUM6 = '0.000000%', '#,##0.000000'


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
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def title(ws, text, ncols):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.row_dimensions[1].height = 24


def table(ws, headers, rows, start=3, fmts=None, widths=None, bold_last=False):
    for c, h in enumerate(headers, 1):
        put(ws, start, c, h, bold=True, fill=HDR_FILL)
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


def pct(v):
    return f"{v * 100:.6f}%"


def money(v):
    return f"{v:,.2f}"


def sumf(rng):
    return rng


def excel_eval(path):
    """独立从保存文件读取公式，递归重算并逐格比对OOXML缓存。"""
    wf = openpyxl.load_workbook(path, data_only=False)
    wv = openpyxl.load_workbook(path, data_only=True)
    memo = {}
    active = set()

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

        # 先把区间替换为占位 token，避免随后的单元格正则改写区间内部。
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
                   ROUND=round, ABS=abs, MIN=min, MAX=max, AND=lambda *xs: all(xs),
                   IF=lambda b, t, f: t if b else f,
                   RANK=lambda x, xs, order=0: 1 + sum(order == 0 and y > x or order != 0 and y < x for y in xs),
                   COUNTIF=lambda xs, criterion: sum(x == criterion for x in xs),
                   COUNTA=lambda xs: sum(x is not None and x != "" for x in xs))
        try:
            return eval(expr, {"__builtins__": {}}, env)
        except Exception as exc:
            raise AssertionError((sheet, expr)) from exc

    count = 0
    max_err = 0.0
    for ws in wf.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    count += 1
                    got = cell_value(ws.title, cell.coordinate)
                    cached = wv[ws.title][cell.coordinate].value
                    if isinstance(got, (int, float)) and isinstance(cached, (int, float)):
                        # 以9位小数为回读判定精度（高于6dp百分比要求），避免二进制浮点末位噪声。
                        err = abs(round(got, 9) - round(cached, 9))
                        max_err = max(max_err, err)
                        assert err == 0, (path, ws.title, cell.coordinate, got, cached)
                    else:
                        assert got == cached, (path, ws.title, cell.coordinate, got, cached)
    assert count == FILE_COUNTS[os.path.basename(path)]
    return dict(formulas=count, cached_pass=count, recursive_pass=count, max_abs_error=max_err)


# ---------- 附件01 双缺口事实底表 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Q4累计事实"
title(ws, f"{LEGAL} · 附件01 Q4新客与毛利双缺口事实（截至{ASOF}）", 12)
rows = []
for i, c in enumerate(CHANNELS, 1):
    r = 3 + i
    rows.append([c["name"], c["sales"], c["margin"], F(f"=B{r}*C{r}", c["gp"]), c["new"],
                 c["q4_rev_target"], c["q4_new_target"], c["owner"], "已关闭", ELAPSED, TOTAL_DAYS, "CNY"])
rows.append(["合计", F("=SUM(B4:B6)", SALES), F("=D7/B7", MARGIN), F("=SUM(D4:D6)", GP),
             F("=SUM(E4:E6)", NEW), F("=SUM(F4:F6)", REV_TARGET), F("=SUM(G4:G6)", NEW_TARGET),
             "FP&A负责人", "已关闭", ELAPSED, TOTAL_DAYS, "CNY"])
table(ws, ["渠道", "累计净销售", "累计毛利率", "累计毛利额", "累计去重新客", "Q4净销售目标", "Q4新客目标", "责任人", "关账状态", "已过天数", "季度总天数", "币种"],
      rows, fmts={2: CNY, 3: PCT, 4: CNY, 5: INT, 6: CNY, 7: INT}, widths=[20, 18, 16, 18, 16, 18, 14, 18, 12, 12, 12, 10], bold_last=True)
notes(ws, 10, ["口径：净销售扣退款；毛利=净销售×渠道经营毛利率；新客按90日跨渠道去重；时间进度按实际自然日36/92，不用旬或月平均。"], 12)

ws2 = wb.create_sheet("缺口测算")
title(ws2, f"{ENTITY} · 附件01 双缺口与季度外推", 6)
gap_rows = [
    ["时间进度", F("='Q4累计事实'!J7/'Q4累计事实'!K7", TIME_PROGRESS), PCT, "36/92", "R-01"],
    ["累计净销售", F("='Q4累计事实'!B7", SALES), CNY, "三渠道合计", "R-02"],
    ["累计毛利率", F("='Q4累计事实'!C7", MARGIN), PCT, "毛利额/净销售", "R-03"],
    ["累计毛利额", F("='Q4累计事实'!D7", GP), CNY, "三渠道合计", "R-04"],
    ["Q4净销售目标", F("='Q4累计事实'!F7", REV_TARGET), CNY, "批准预算", "R-05"],
    ["截至时点应达净销售", F("=B8*B4", TIME_REV_TARGET), CNY, "季度目标×时间进度", "R-06"],
    ["累计净销售缺口", F("=B9-B5", REV_GAP), CNY, "应达-实际", "R-07"],
    ["累计去重新客", F("='Q4累计事实'!E7", NEW), INT, "三渠道去重", "R-08"],
    ["Q4新客目标", F("='Q4累计事实'!G7", NEW_TARGET), INT, "批准预算", "R-09"],
    ["截至时点应达新客", F("=B12*B4", TIME_NEW_TARGET), NUM6, "季度目标×时间进度", "R-10"],
    ["累计新客缺口", F("=B13-B11", NEW_GAP), NUM6, "应达-实际", "R-11"],
    ["毛利率目标", MARGIN_TARGET, PCT, "经营委员会批准", "R-12"],
    ["毛利额率差缺口", F("=B5*(B15-B6)", GP_GAP), CNY, "累计销售×(目标率-实际率)", "R-13"],
    ["线性外推Q4净销售", F("=B5/B4", PROJ_REV), CNY, "累计/时间进度", "R-14"],
    ["线性外推Q4新客", F("=B11/B4", PROJ_NEW), NUM6, "累计/时间进度", "R-15"],
    ["外推净销售距目标", F("=B8-B17", REV_FORECAST_GAP), CNY, "目标-外推", "R-16"],
    ["外推新客距目标", F("=B12-B18", NEW_FORECAST_GAP), NUM6, "目标-外推", "R-17"],
    ["剩余季度预测净销售", F("=B17-B5", REM_REV), CNY, "外推-累计", "R-18"],
]
table(ws2, ["指标", "实算值", "展示格式", "计算口径", "规则ID"], gap_rows,
      fmts={2: NUM6}, widths=[28, 24, 16, 42, 12])
for r in (4, 6, 15):
    ws2.cell(row=r, column=2).number_format = PCT
for r in (5, 7, 8, 9, 10, 16, 19, 21):
    ws2.cell(row=r, column=2).number_format = CNY
for r in (11, 12):
    ws2.cell(row=r, column=2).number_format = INT
notes(ws2, 24, ["本题纠偏对象是剩余季度的新客与毛利率双缺口；不另做销售目标分配，不把累计监控表当作纠偏方案。"], 6)

ws3 = wb.create_sheet("渠道剩余预测")
title(ws3, f"{ENTITY} · 附件01 渠道剩余预测与措施影响基数", 8)
rrows = []
for i, c in enumerate(CHANNELS, 1):
    r = 3 + i
    rrows.append([c["name"], c["q4_rev_target"], c["q4_new_target"], c["rem_rev"],
                  F(f"=C{r}*$B$10-'Q4累计事实'!E{r}", c["q4_new_target"] * TIME_PROGRESS - c["new"]),
                  F(f"=B{r}*$B$10-'Q4累计事实'!B{r}", c["time_rev_target"] - c["sales"]),
                  c["owner"], "措施毛利提升统一按全渠道剩余预测净销售计提，避免渠道口径分裂"])
rrows.append(["合计", F("=SUM(B4:B6)", REV_TARGET), F("=SUM(C4:C6)", NEW_TARGET), F("=SUM(D4:D6)", REM_REV),
              F("=SUM(E4:E6)", NEW_GAP), F("=SUM(F4:F6)", REV_GAP), "FP&A负责人", "三项渠道基数合计与总盘一致"])
table(ws3, ["渠道", "Q4销售目标", "Q4新客目标", "剩余预测销售", "时点新客缺口", "时点销售缺口", "责任人", "口径"], rrows,
      fmts={2: CNY, 3: INT, 4: CNY, 5: NUM6, 6: CNY}, widths=[20, 18, 16, 20, 18, 18, 18, 62], bold_last=True)
put(ws3, 10, 1, "时间进度")
put(ws3, 10, 2, F("='Q4累计事实'!J7/'Q4累计事实'!K7", TIME_PROGRESS), fmt=PCT)
notes(ws3, 12, ["剩余预测净销售合计=线性外推净销售-累计净销售，勾稽必须为0；措施之间的新客按渠道隔离，M-05否决项不计入组合。"], 8)
save_with_cache(wb, os.path.join(ATT, "附件01_Q4双缺口事实底表.xlsx"))

# ---------- 附件02 措施库与影响测算 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "措施库"
title(ws, f"{ENTITY} · 附件02 纠偏措施库（5项候选，4项批准，1项否决）", 17)
rows = []
for i, a in enumerate(ACTIONS, 1):
    r = 3 + i
    rows.append([a["id"], a["name"], a["channel"], a["impact"], a["feasibility"], F(f"=D{r}*E{r}", a["score"]),
                 a["new"], a["uplift"], a["cost"], F(f"=G{r}*{UNIT_NEW_CONTRIBUTION}", a["new_value"]),
                 F(f"=H{r}*$B$10", a["gp_effect"]),
                 F(f"=J{r}+K{r}-I{r}", a["net_value"]), F(f"=L{r}/I{r}", a["roi"]),
                 "批准" if a["approved"] else "否决", a["owner"], a["evidence"]])
table(ws, ["措施ID", "措施", "作用渠道", "影响分1-5", "可行性分1-5", "影响×可行性", "增量新客", "剩余销售毛利率提升", "资源成本CNY", "新客贡献值CNY", "毛利提升CNY", "净纠偏价值CNY", "价值/成本", "决策", "责任人", "证据ID"],
      rows, fmts={4: INT, 5: INT, 6: INT, 7: INT, 8: PCT, 9: CNY, 10: CNY, 11: CNY, 12: CNY, 13: PCT},
      widths=[10, 42, 18, 12, 14, 14, 12, 18, 18, 18, 18, 18, 14, 10, 18, 16])
put(ws, 10, 1, "剩余预测销售基数")
put(ws, 10, 2, F("='组合边界'!B10", REM_REV), fmt=CNY)
notes(ws, 11, [f"新客贡献值=增量新客×{UNIT_NEW_CONTRIBUTION:.2f}元（90天贡献毛利，已扣履约与商品成本）；毛利提升=提升率×剩余预测净销售{money(REM_REV)}元；净纠偏价值=新客贡献值+毛利提升-资源成本。", "影响与可行性为1~5分证据评分，乘积仅用于优先级排序；批准还需通过资源上限、止损护栏与去重检查。"], 17)

ws2 = wb.create_sheet("评分依据")
title(ws2, f"{ENTITY} · 附件02 措施评分依据与约束", 7)
table(ws2, ["措施ID", "影响分理由", "可行性分理由", "资源类型", "主要风险", "护栏", "决策"], [
    [a["id"], f"{a['impact']}分：增量新客{a['new']}、剩余毛利率{a['uplift']*100:.6f}pct；{a['rationale']}",
     f"{a['feasibility']}分：{a['rationale']}", "现金/广告/内容/供应链工时", a["guard"], a["guard"],
     "批准" if a["approved"] else "否决：净纠偏价值为负且新客与M-01/M-03重叠"] for a in ACTIONS
], widths=[10, 72, 62, 24, 52, 52, 40])
notes(ws2, 10, ["评分不是伪精确ROI：影响分同时考虑新客缺口和毛利缺口，可行性考虑上线速度、授权、数据归因与质量约束；任何否决项可一票否决。"], 7)

ws3 = wb.create_sheet("组合边界")
title(ws3, f"{ENTITY} · 附件02 组合去重与预算边界", 6)
table(ws3, ["规则ID", "规则", "执行方式", "禁用做法"], [
    ["C-01", "新客跨措施90日去重", "M-01/M-02/M-03按渠道隔离；同一订单只记首个触达措施", "把M-05新客与批准措施新客相加"],
    ["C-02", "毛利率提升不跨渠道重复", "每项提升率作用于同一剩余预测销售基数，但对应措施责任渠道独立验收", "同一降本既计M-04又计渠道毛利率"],
    ["C-03", "资源成本为增量现金与工时", "预算上限300,000.00元；未使用额度不自动转作券补", "用自然日进度倒推必须花完预算"],
    ["C-04", "价值不等于可实现利润", "90天贡献值为决策口径，不替代财报净利润", "把新客贡献值写成当期会计利润"],
    ["C-05", "否决项可单独恢复评审", "M-05只有M-01~M-04均失败且重新批准后才可排期", "因新客压力绕过护栏"],
], widths=[10, 30, 76, 56])
put(ws3, 10, 1, "剩余预测净销售（附件01实算输入）")
put(ws3, 10, 2, REM_REV, fmt=CNY)
save_with_cache(wb, os.path.join(ATT, "附件02_纠偏措施库.xlsx"))

# ---------- 附件03 排序、止损与里程碑规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "排序规则"
title(ws, f"{ENTITY} · 附件03 影响×可行性排序与批准规则", 6)
table(ws, ["规则ID", "规则", "量化标准", "门槛", "不满足处理"], [
    ["P-01", "影响评分", "双缺口覆盖、90天贡献、剩余毛利率提升三者证据综合", "1~5分", "补证据，不凭感觉提分"],
    ["P-02", "可行性评分", "上线速度、授权、归因、质量与跨部门依赖", "1~5分", "依赖未清则降分"],
    ["P-03", "优先级", "影响分×可行性分，降序；同分按净纠偏价值/成本降序", "乘积", "不得按部门声量排序"],
    ["P-04", "批准条件", "净纠偏价值>0、组合成本≤300,000.00元、有责任人与护栏", "全部满足", "不满足则缓行或否决"],
    ["P-05", "护栏优先", " CAC、毛利率、破损率、授权合规任一越线即停", "一票否决", "不得以新客达标抵消"],
], widths=[10, 20, 72, 26, 48])

ws2 = wb.create_sheet("止损与退出规则")
title(ws2, f"{ENTITY} · 附件03 止损线、责任人与退出条件", 7)
stop_rows = []
for a in APPROVED:
    stop_rows.append([a["id"], a["owner"], a["guard"], "连续7日越线或一次性严重质量/合规事件",
                      "当日暂停新增花费；48小时内提交纠偏或终止建议", "回到护栏内且连续7日达标，经FP&A复核后恢复", a["milestone"]])
stop_rows += [
    ["组合", "FP&A负责人", "累计资源成本>300,000.00元或滚动7日增量贡献≤0", "触发即冻结未承诺支出", "经营总经理48小时裁决", "组合贡献转正且预算回线下，方可申请新增额度", "2026-10-31"],
    ["组合", "经营总经理", "预测毛利率<30.500000%或预测新客<9,200", "停止M-01/M-02/M-03获客扩张", "仅保留不侵蚀毛利的M-04", "两指标连续14日回到止损线上", "2026-11-30"],
    ["结项", "经营复盘经理", "2026-12-31或预算耗尽", "停止新增实验并归档实际值", "无论达标与否均退出执行", "新季度重新申请，不自动顺延", "2026-12-31"],
]
table(ws2, ["对象", "止损责任人", "止损线", "触发动作", "裁决责任", "恢复/退出条件", "里程碑"], stop_rows,
      widths=[10, 18, 58, 46, 34, 60, 14])

ws3 = wb.create_sheet("里程碑")
title(ws3, f"{ENTITY} · 附件03 六项里程碑", 6)
table(ws3, ["节点ID", "日期", "交付物", "责任人", "验收口径", "未达处理"], MILESTONES,
      widths=[10, 14, 58, 18, 62, 56])
save_with_cache(wb, os.path.join(ATT, "附件03_排序止损与里程碑规则.xlsx"))

# ---------- 附件04 资源、里程碑执行口径 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资源需求"
title(ws, f"{ENTITY} · 附件04 资源需求与组合预算", 9)
rrows = []
for i, a in enumerate(APPROVED, 1):
    r = 3 + i
    rrows.append([a["id"], a["owner"], a["cost"], F(f"=C{r}/$C$8", a["cost"] / PORT_COST),
                  "广告投放" if a["id"] == "M-02" else ("内容/优惠" if a["id"] in ("M-01", "M-03") else "包材/作业"),
                  "现金+现有团队工时", "不新增人头", a["milestone"], a["evidence"]])
rrows.append(["合计", "FP&A负责人", F("=SUM(C4:C7)", PORT_COST), F("=SUM(D4:D7)", 1.0), "—", "组合现金预算", "不新增人头", "2026-12-31", "E-01~E-10"])
table(ws, ["措施ID", "资源责任人", "资源成本CNY", "占批准预算", "资源类型", "资源形态", "人力边界", "到位日", "证据ID"], rrows,
      fmts={3: CNY, 4: PCT}, widths=[10, 18, 18, 16, 20, 24, 16, 14, 16], bold_last=True)
put(ws, 11, 1, "批准预算上限")
put(ws, 11, 3, PORTFOLIO_CAP, fmt=CNY)
put(ws, 12, 1, "剩余额度")
put(ws, 12, 3, F("=C11-C8", PORTFOLIO_CAP - PORT_COST), fmt=CNY)
put(ws, 13, 1, "超预算校验")
put(ws, 13, 3, F('=IF(C8<=C11,"PASS","FAIL")', "PASS"))
notes(ws, 15, ["资源成本按措施独占，不重复计算；M-05的280,000.00元否决预算不占批准额度。未使用额度不得转作无差别券补。"], 9)

ws2 = wb.create_sheet("执行检查单")
title(ws2, f"{ENTITY} · 附件04 启动前检查与责任交接", 6)
table(ws2, ["检查ID", "检查项", "责任人", "完成标准", "未完成后果", "对应措施"], [
    ["K-01", "广告账户与花费权限", "营销总监", "授权范围与日限额可执行", "M-02不得启动", "M-02"],
    ["K-02", "新客90日去重SQL", "数据分析师", "跨渠道订单只计一次且可回溯", "新客增量暂不入账", "全部"],
    ["K-03", "包材质量验证", "质量负责人", "破损率不升且入仓通过", "M-04回退", "M-04"],
    ["K-04", "优惠与毛利护栏", "财务BP", "券后毛利可逐单计算", "M-01/M-03停发", "M-01/M-03"],
    ["K-05", "增量贡献口径", "FP&A负责人", "90天贡献与资源成本同口径", "不做扩量决定", "全部"],
], widths=[10, 30, 18, 58, 38, 16])
save_with_cache(wb, os.path.join(ATT, "附件04_资源需求与执行检查.xlsx"))

# ---------- 附件05 证据与计数审计 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据索引"
title(ws, f"{ENTITY} · 附件05 证据来源与假设边界", 6)
table(ws, ["证据ID", "来源", "责任部门", "截取日", "版本", "支撑判断"], SOURCES,
      widths=[10, 42, 18, 14, 12, 56])
ws2 = wb.create_sheet("计数勾稽")
title(ws2, f"{ENTITY} · 附件05 计数闭合与勾稽", 6)
snapshot = [
    ["渠道数", len(CHANNELS), "附件01三渠道"],
    ["措施数", len(ACTIONS), "附件02措施库"],
    ["批准措施", len(APPROVED), "附件02决策列"],
    ["否决措施", len(REJECTED), "附件02决策列"],
    ["里程碑数", len(MILESTONES), "附件03里程碑"],
    ["剩余预测销售", REM_REV, "附件01外推-累计"],
    ["外推净销售", PROJ_REV, "附件01线性外推"],
    ["累计净销售", SALES, "附件01三渠道"],
]
table(ws2, ["审计输入快照", "数值", "来源"], snapshot, fmts={2: NUM6}, widths=[24, 22, 34])
count_rows = [
    ["渠道数", F("=B4", 3), 3, "个", F('=IF(B13=C13,"PASS","FAIL")', "PASS"), "A01"],
    ["措施数", F("=B5", 5), 5, "项", F('=IF(B14=C14,"PASS","FAIL")', "PASS"), "A02"],
    ["批准措施", F("=B6", 4), 4, "项", F('=IF(B15=C15,"PASS","FAIL")', "PASS"), "A03"],
    ["否决措施", F("=B7", 1), 1, "项", F('=IF(B16=C16,"PASS","FAIL")', "PASS"), "A04"],
    ["里程碑数", F("=B8", 6), 6, "项", F('=IF(B17=C17,"PASS","FAIL")', "PASS"), "A05"],
    ["证据数", F("=COUNTA('证据索引'!A4:A13)", 10), 10, "条", F('=IF(B18=C18,"PASS","FAIL")', "PASS"), "A06"],
    ["批准+否决", F("=B15+B16", 5), F("=B14", 5), "项", F('=IF(B19=C19,"PASS","FAIL")', "PASS"), "A07"],
    ["剩余销售勾稽", F("=B9", REM_REV), F("=B10-B11", REM_REV), "CNY", F('=IF(ABS(B20-C20)<0.000001,"PASS","FAIL")', "PASS"), "A08"],
]
table(ws2, ["审计项", "实算值", "期望值", "单位", "判定", "编号"], count_rows, start=12,
      fmts={2: NUM6, 3: NUM6}, widths=[24, 22, 22, 10, 12, 10])
notes(ws2, 22, ["附件之间不创建外部工作簿链接；审计输入快照由附件01~03的实算结果转录，附件内部再执行本地计数与勾稽公式。所有计数由列表长度生成，金额由原始输入递归计算。"], 6)
save_with_cache(wb, os.path.join(ATT, "附件05_证据索引与计数勾稽.xlsx"))

# ---------- 交付物：七表经营纠偏方案 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "纠偏结论总表"
title(ws, f"{LEGAL} · Q4新客与毛利双缺口纠偏方案（决策日{ASOF}）", 4)
conclusions = [
    ["决策", "有条件批准M-01~M-04；否决M-05无差别大额券", f"批准成本{money(PORT_COST)}元≤上限{money(PORTFOLIO_CAP)}元；净纠偏价值{money(PORT_NET)}元", "P-04/C-03"],
    ["新客结果预测", f"线性外推{PROJ_NEW:,.0f}人→组合后{PROJ_NEW_AFTER:,.0f}人，仍差{NEW_GAP_AFTER:,.0f}人", f"剩余新客缺口闭合率{pct(NEW_CLOSURE)}，不得承诺达标", "R-15/R-17"],
    ["毛利结果预测", f"累计毛利率{MARGIN*100:.6f}%→剩余季度预测{MARGIN_TARGET*100:.6f}%目标；组合提升{PORT_UPLIFT*100:.6f}pct", f"组合后预测毛利率{pct(PROJ_MARGIN_AFTER)}，仍差{MARGIN_GAP_AFTER*100:.6f}pct；率差缺口闭合率{pct(MARGIN_CLOSURE)}", "R-03/R-13"],
    ["组合价值", f"新客贡献{money(PORT_NEW_VALUE)}+毛利提升{money(PORT_GP)}-资源成本{money(PORT_COST)}={money(PORT_NET)}元", f"价值/成本={PORT_ROI*100:.6f}%；这是90天决策口径，不是会计利润", "A02/C-04"],
    ["优先级", "M-01(25)→M-02(20)→M-04(12)→M-03(9)；M-05(3)否决", "影响×可行性降序；护栏与净价值优先于评分", "P-03"],
    ["止损", "组合成本>300,000.00元或滚动7日增量贡献≤0即冻结未承诺支出", "预测毛利率<30.500000%或预测新客<9,200停止获客扩张", "止损规则"],
    ["退出", "2026-12-31结项；预算耗尽提前退出；任何措施可单独终止", "不自动顺延至新季度；实际值与假设差异进入复盘", "G-06"],
]
table(ws, ["决策要素", "结论", "量化依据/边界", "来源"], conclusions, widths=[18, 86, 86, 18])
notes(ws, 12, ["本方案不是进度监控报告：监控只回答偏差是多少，本方案回答先停什么、做什么、谁负责、花多少、何时停与如何退出。"], 4)

ws2 = wb.create_sheet("双缺口测算")
title(ws2, f"{ENTITY} · 交付物01 双缺口自下而上测算", 6)
drows = [
    ["时间进度", F("='审计勾稽'!B27", TIME_PROGRESS), PCT, "36/92", "R-01", "自然日"],
    ["累计净销售", F("='审计勾稽'!B28", SALES), CNY, "三渠道", "R-02", "已关账"],
    ["累计毛利额", F("='审计勾稽'!B29", GP), CNY, "三渠道", "R-04", "已关账"],
    ["累计毛利率", F("='审计勾稽'!B30", MARGIN), PCT, "毛利/销售", "R-03", "未舍入"],
    ["累计新客", F("='审计勾稽'!B31", NEW), INT, "90日去重", "R-08", "已关账"],
    ["时点新客缺口", F("='审计勾稽'!B37", NEW_GAP), NUM6, "应达-实际", "R-11", "纠偏对象"],
    ["时点毛利额率差缺口", F("='审计勾稽'!B38", GP_GAP), CNY, "销售×率差", "R-13", "纠偏对象"],
    ["外推Q4新客", F("='审计勾稽'!B34", PROJ_NEW), NUM6, "累计/时间进度", "R-15", "不采取纠偏"],
    ["外推新客距目标", F("='审计勾稽'!B39", NEW_FORECAST_GAP), NUM6, "目标-外推", "R-17", "不采取纠偏"],
    ["剩余预测净销售", F("='审计勾稽'!B35", REM_REV), CNY, "外推-累计", "R-18", "措施影响基数"],
]
table(ws2, ["指标", "实算值", "格式", "口径", "规则", "用途"], drows, fmts={2: NUM6}, widths=[28, 24, 14, 30, 12, 20])
for r in (4, 7):
    ws2.cell(row=r, column=2).number_format = PCT
for r in (5, 6, 10, 13):
    ws2.cell(row=r, column=2).number_format = CNY
ws2.cell(row=8, column=2).number_format = INT
notes(ws2, 15, ["百分比计算保留完整浮点精度，展示6位小数；缺口是决策起点，不是把目标硬性摊派给部门。"], 6)

ws3 = wb.create_sheet("措施影响可行性排序")
title(ws3, f"{ENTITY} · 交付物02 措施影响×可行性排序", 15)
srows = []
for i, a in enumerate(ACTIONS, 1):
    r = 3 + i
    srows.append([F(f"=RANK(G{r},$G$4:$G$8,0)", a["rank"]), a["id"], a["name"], a["channel"], a["impact"], a["feasibility"],
                  F(f"=E{r}*F{r}", a["score"]), a["new"], a["uplift"], a["cost"], F(f"=I{r}*'双缺口测算'!B13", a["gp_effect"]),
                  F(f"=H{r}*{UNIT_NEW_CONTRIBUTION}+K{r}-J{r}", a["net_value"]), F(f"=L{r}/J{r}", a["roi"]),
                  "批准" if a["approved"] else "否决", a["owner"]])
table(ws3, ["排名", "措施ID", "措施", "渠道", "影响分", "可行性分", "乘积", "增量新客", "毛利率提升", "资源成本CNY", "毛利提升CNY", "净纠偏价值CNY", "价值/成本", "决策", "责任人"],
      srows, fmts={1: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: PCT, 10: CNY, 11: CNY, 12: CNY, 13: PCT},
      widths=[8, 10, 42, 18, 10, 12, 10, 12, 16, 18, 18, 18, 14, 10, 18])
notes(ws3, 11, ["同分时按净纠偏价值/成本降序；M-05即使新客最多，也因毛利侵蚀、价值为负、去重与合规护栏被否决。"], 15)

ws4 = wb.create_sheet("批准组合测算")
title(ws4, f"{ENTITY} · 交付物03 批准组合与剩余缺口", 6)
prows = [
    ["批准措施数", F("=COUNTIF('措施影响可行性排序'!N4:N8,\"批准\")", 4), INT, "M-01~M-04", "C-01", "计数"],
    ["组合资源成本", F("=SUM('措施影响可行性排序'!J4:J7)", PORT_COST), CNY, "仅批准措施", "C-03", "现金"],
    ["批准预算上限", PORTFOLIO_CAP, CNY, "经营委员会", "P-04", "现金"],
    ["预算剩余额度", F("=B6-B5", PORTFOLIO_CAP - PORT_COST), CNY, "上限-成本", "C-03", "现金"],
    ["组合增量新客", F("=SUM('措施影响可行性排序'!H4:H7)", PORT_NEW), INT, "渠道隔离去重", "C-01", "人"],
    ["组合毛利率提升", F("=SUM('措施影响可行性排序'!I4:I7)", PORT_UPLIFT), PCT, "作用于剩余预测销售", "C-02", "pct_point"],
    ["组合毛利提升额", F("=SUM('措施影响可行性排序'!K4:K7)", PORT_GP), CNY, "提升率×剩余销售", "C-02", "CNY"],
    ["组合新客贡献值", F(f"=B8*{UNIT_NEW_CONTRIBUTION}", PORT_NEW_VALUE), CNY, "新客×90天贡献", "C-04", "CNY"],
    ["组合净纠偏价值", F("=B11+B10-B5", PORT_NET), CNY, "贡献+毛利-成本", "C-04", "CNY"],
    ["组合价值/成本", F("=B12/B5", PORT_ROI), PCT, "净价值/资源成本", "P-04", "比率"],
    ["不采取纠偏的新客预测", F("='双缺口测算'!B11", PROJ_NEW), NUM6, "线性外推", "R-15", "人"],
    ["纠偏后新客预测", F("=B14+B8", PROJ_NEW_AFTER), NUM6, "外推+增量", "R-15", "人"],
    ["纠偏后新客剩余缺口", F("='审计勾稽'!B32-B15", NEW_GAP_AFTER), NUM6, "季度目标-纠偏后预测", "R-17", "人"],
    ["不采取纠偏的毛利率预测", F("='双缺口测算'!B7", MARGIN), PCT, "累计率作为剩余期基线", "R-03", "比率"],
    ["纠偏后毛利率预测", F("=B17+B9", PROJ_MARGIN_AFTER), PCT, "基线+提升", "R-03", "比率"],
    ["纠偏后毛利率剩余缺口", F("='审计勾稽'!B33-B18", MARGIN_GAP_AFTER), PCT, "目标-预测", "R-13", "pct_point"],
    ["新客缺口闭合率", F("=B8/'审计勾稽'!B39", NEW_CLOSURE), PCT, "增量/原剩余缺口", "R-17", "比率"],
    ["毛利率缺口闭合率", F("=B9/('审计勾稽'!B33-B17)", MARGIN_CLOSURE), PCT, "提升/原率差缺口", "R-13", "比率"],
]
table(ws4, ["测算项", "实算值", "格式", "口径", "规则", "单位/用途"], prows, fmts={2: NUM6}, widths=[32, 24, 14, 42, 12, 16])
for r in (5, 6, 7, 10, 11, 12):
    ws4.cell(row=r, column=2).number_format = CNY
for r in (9, 13, 17, 18, 19, 20, 21):
    ws4.cell(row=r, column=2).number_format = PCT
for r in (4, 8):
    ws4.cell(row=r, column=2).number_format = INT
put(ws4, 24, 1, "预算校验")
put(ws4, 24, 2, F('=IF(B5<=B6,"PASS","FAIL")', "PASS"))
put(ws4, 25, 1, "组合仍不足达标")
put(ws4, 25, 2, F('=IF(AND(B16>0,B19>0),"是","否")', "是"))
notes(ws4, 27, [f"批准组合只闭合新客剩余缺口{pct(NEW_CLOSURE)}、率差缺口{pct(MARGIN_CLOSURE)}，仍差{NEW_GAP_AFTER:,.0f}人和{MARGIN_GAP_AFTER*100:.6f}pct；不得为追求表面达标启动M-05。"], 6)

ws5 = wb.create_sheet("止损与里程碑")
title(ws5, f"{ENTITY} · 交付物04 止损线、责任人与里程碑", 7)
table(ws5, ["对象", "止损责任人", "止损线", "触发动作", "裁决责任", "恢复/退出条件", "里程碑"], stop_rows,
      widths=[10, 18, 58, 46, 34, 60, 14])
notes(ws5, 15, ["止损是授权的一部分：责任人可在触发当日先停新增花费，无需等待周会；恢复须FP&A复核，组合扩容须经营总经理批准。"], 7)

ws6 = wb.create_sheet("资源需求与退出条件")
title(ws6, f"{ENTITY} · 交付物05 资源需求、依赖与退出", 8)
res_rows = [[a["id"], a["owner"], a["cost"], a["milestone"], "广告投放" if a["id"] == "M-02" else ("内容/优惠" if a["id"] in ("M-01", "M-03") else "包材/作业"),
             a["guard"], "触发止损当日停新增；连续7日达标经复核恢复", a["evidence"]] for a in APPROVED]
res_rows.append(["合计", "FP&A负责人", F("=SUM(C4:C7)", PORT_COST), "2026-12-31", "批准预算", "不得超300,000.00元", "结项归档实际值/假设/止损记录", "E-01~E-10"])
table(ws6, ["措施ID", "资源责任人", "资源成本CNY", "到位/里程碑", "资源类型", "退出条件（止损）", "恢复与结项", "证据ID"], res_rows,
      fmts={3: CNY}, widths=[10, 18, 18, 16, 20, 58, 58, 16], bold_last=True)
put(ws6, 11, 1, "正常退出条件")
put(ws6, 11, 2, "2026-12-31季度结束，实际新客/毛利率与目标、假设、资源、止损记录齐备；无论是否达标均结项。")
ws6.merge_cells("B11:H11")
put(ws6, 12, 1, "提前退出条件")
put(ws6, 12, 2, "预算耗尽、组合滚动7日增量贡献≤0、预测毛利率<30.500000%或预测新客<9,200；只保留非侵蚀毛利措施。")
ws6.merge_cells("B12:H12")
notes(ws6, 14, ["新季度不自动顺延；M-05恢复需独立评审，不得以未花完预算作为重启理由。"], 8)

ws7 = wb.create_sheet("审计勾稽")
title(ws7, f"{ENTITY} · 交付物06 计数、勾稽与公式审计", 6)
audit_rows = [
    ["渠道数", F("=B40", 3), 3, "个", F('=IF(B4=C4,"PASS","FAIL")', "PASS"), "A01"],
    ["措施数", F("=COUNTA('措施影响可行性排序'!B4:B8)", 5), 5, "项", F('=IF(B5=C5,"PASS","FAIL")', "PASS"), "A02"],
    ["批准措施", F("='批准组合测算'!B4", 4), 4, "项", F('=IF(B6=C6,"PASS","FAIL")', "PASS"), "A03"],
    ["否决措施", F("=COUNTIF('措施影响可行性排序'!N4:N8,\"否决\")", 1), 1, "项", F('=IF(B7=C7,"PASS","FAIL")', "PASS"), "A04"],
    ["批准+否决", F("=B6+B7", 5), F("=B5", 5), "项", F('=IF(B8=C8,"PASS","FAIL")', "PASS"), "A05"],
    ["批准成本勾稽", F("='批准组合测算'!B5", PORT_COST), F("=SUM('措施影响可行性排序'!J4:J7)", PORT_COST), "CNY", F('=IF(ABS(B9-C9)<0.000001,"PASS","FAIL")', "PASS"), "A06"],
    ["新客组合勾稽", F("='批准组合测算'!B8", PORT_NEW), F("=SUM('措施影响可行性排序'!H4:H7)", PORT_NEW), "人", F('=IF(ABS(B10-C10)<0.000001,"PASS","FAIL")', "PASS"), "A07"],
    ["毛利提升勾稽", F("='批准组合测算'!B10", PORT_GP), F("='批准组合测算'!B9*'双缺口测算'!B13", PORT_GP), "CNY", F('=IF(ABS(B11-C11)<0.000001,"PASS","FAIL")', "PASS"), "A08"],
    ["净价值勾稽", F("='批准组合测算'!B12", PORT_NET), F("='批准组合测算'!B11+B11-B9", PORT_NET), "CNY", F('=IF(ABS(B12-C12)<0.000001,"PASS","FAIL")', "PASS"), "A09"],
    ["新客缺口勾稽", F("='批准组合测算'!B16", NEW_GAP_AFTER), F("='审计勾稽'!B32-'批准组合测算'!B15", NEW_GAP_AFTER), "人", F('=IF(ABS(B13-C13)<0.000001,"PASS","FAIL")', "PASS"), "A10"],
    ["毛利缺口勾稽", F("='批准组合测算'!B19", MARGIN_GAP_AFTER), F("='审计勾稽'!B33-'批准组合测算'!B18", MARGIN_GAP_AFTER), "pct_point", F('=IF(ABS(B14-C14)<0.000000000001,"PASS","FAIL")', "PASS"), "A11"],
    ["预算判定", F("='批准组合测算'!B5", PORT_COST), PORTFOLIO_CAP, "CNY", F('=IF(B15<=C15,"PASS","FAIL")', "PASS"), "A12"],
]
table(ws7, ["审计项", "实算值", "期望值", "单位", "判定", "编号"], audit_rows,
      fmts={2: NUM6, 3: NUM6}, widths=[26, 24, 24, 14, 12, 10])
put(ws7, 18, 1, "总勾稽差")
put(ws7, 18, 2, F("=SUM(B9:B14)-SUM(C9:C14)", 0.0), fmt=NUM6)
notes(ws7, 20, ["独立审计：保存后以data_only=False读取公式递归实算，再以data_only=True逐格比对OOXML缓存；另从原始输入独立复算关键结果。统计写入stats.json。"], 6)
# 本工作簿输入快照：不创建指向其他工作簿的外部链接，所有交付物公式在本文件内闭合。
snapshot_rows = [
    ["已过天数", ELAPSED, INT], ["季度总天数", TOTAL_DAYS, INT],
    ["时间进度", F("=B25/B26", TIME_PROGRESS), PCT],
    ["累计净销售", SALES, CNY], ["累计毛利额", GP, CNY],
    ["累计毛利率", F("=B29/B28", MARGIN), PCT], ["累计去重新客", NEW, INT],
    ["Q4新客目标", NEW_TARGET, INT], ["毛利率目标", MARGIN_TARGET, PCT],
    ["线性外推Q4新客", F("=B31*B26/B25", PROJ_NEW), NUM6],
    ["剩余预测净销售", F("=B36-B28", REM_REV), CNY],
    ["线性外推Q4净销售", F("=B28*B26/B25", PROJ_REV), CNY],
    ["时点新客缺口", F("=B32*B27-B31", NEW_GAP), NUM6],
    ["毛利额率差缺口", F("=B28*(B33-B30)", GP_GAP), CNY],
    ["外推新客距目标", F("=B32-B34", NEW_FORECAST_GAP), NUM6],
    ["渠道数", len(CHANNELS), INT],
]
# 行25起：天数25/26、进度27、销售28、毛利29、率30、新客31、目标32、目标率33、外推34、剩余35、外推销售36、缺口37/38/39、渠道40。
table(ws7, ["输入快照", "数值", "格式"], snapshot_rows, start=24, fmts={2: NUM6}, widths=[26, 24, 24])
save_with_cache(wb, os.path.join(DEL, "2026年Q4新客与毛利双缺口纠偏方案.xlsx"))

# ---------- 独立回读与原始输入复算 ----------
audits = {}
for folder in (ATT, DEL):
    for fn in sorted(os.listdir(folder)):
        if fn.endswith(".xlsx"):
            audits[fn] = excel_eval(os.path.join(folder, fn))

independent = {
    "time_progress": (TIME_PROGRESS, ELAPSED / TOTAL_DAYS),
    "sales_total": (SALES, sum(c["sales"] for c in CHANNELS)),
    "gp_total": (GP, sum(c["sales"] * c["margin"] for c in CHANNELS)),
    "margin": (MARGIN, GP / SALES),
    "new_total": (NEW, sum(c["new"] for c in CHANNELS)),
    "time_rev_target": (TIME_REV_TARGET, REV_TARGET * ELAPSED / TOTAL_DAYS),
    "rev_gap": (REV_GAP, TIME_REV_TARGET - SALES),
    "new_gap": (NEW_GAP, NEW_TARGET * ELAPSED / TOTAL_DAYS - NEW),
    "gp_gap": (GP_GAP, SALES * (MARGIN_TARGET - GP / SALES)),
    "projected_new": (PROJ_NEW, NEW / ELAPSED * TOTAL_DAYS),
    "remaining_revenue": (REM_REV, SALES / ELAPSED * TOTAL_DAYS - SALES),
    "portfolio_cost": (PORT_COST, sum(a["cost"] for a in APPROVED)),
    "portfolio_new": (PORT_NEW, sum(a["new"] for a in APPROVED)),
    "portfolio_gp": (PORT_GP, sum(a["uplift"] * REM_REV for a in APPROVED)),
    "portfolio_net": (PORT_NET, sum(a["new"] * UNIT_NEW_CONTRIBUTION + a["uplift"] * REM_REV - a["cost"] for a in APPROVED)),
    "new_gap_after": (NEW_GAP_AFTER, NEW_TARGET - (PROJ_NEW + PORT_NEW)),
    "margin_gap_after": (MARGIN_GAP_AFTER, MARGIN_TARGET - (MARGIN + PORT_UPLIFT)),
    "channel_count": (3, len(CHANNELS)), "action_count": (5, len(ACTIONS)),
    "approved_count": (4, len(APPROVED)), "rejected_count": (1, len(REJECTED)),
    "milestone_count": (6, len(MILESTONES)), "source_count": (10, len(SOURCES)),
    "budget_headroom": (PORTFOLIO_CAP - PORT_COST, PORTFOLIO_CAP - sum(a["cost"] for a in APPROVED)),
    "reconciliation_diff": (0.0, PORT_GP - sum(a["uplift"] * REM_REV for a in APPROVED)),
}
for name, (a, b) in independent.items():
    assert math.isclose(a, b, rel_tol=0, abs_tol=1e-8), (name, a, b)

stats = dict(
    tid=TID, as_of=ASOF, period=PERIOD, currency="CNY", entity=ENTITY,
    inputs=dict(elapsed_days=ELAPSED, total_days=TOTAL_DAYS, channels=CHANNELS,
                margin_target=MARGIN_TARGET, unit_new_contribution=UNIT_NEW_CONTRIBUTION,
                portfolio_cap=PORTFOLIO_CAP),
    metrics=dict(time_progress=round(TIME_PROGRESS, 9), sales=round(SALES, 2), gp=round(GP, 2),
                 margin=round(MARGIN, 9), new=NEW, q4_revenue_target=REV_TARGET, q4_new_target=NEW_TARGET,
                 time_revenue_target=round(TIME_REV_TARGET, 6), revenue_gap=round(REV_GAP, 6),
                 time_new_target=round(TIME_NEW_TARGET, 6), new_gap=round(NEW_GAP, 6),
                 gp_gap=round(GP_GAP, 6), projected_revenue=round(PROJ_REV, 6), projected_new=round(PROJ_NEW, 6),
                 revenue_forecast_gap=round(REV_FORECAST_GAP, 6), new_forecast_gap=round(NEW_FORECAST_GAP, 6),
                 remaining_revenue=round(REM_REV, 6)),
    actions=[dict(id=a["id"], name=a["name"], impact=a["impact"], feasibility=a["feasibility"], score=a["score"],
                  rank=a["rank"], incremental_new=a["new"], uplift=round(a["uplift"], 9), cost=a["cost"],
                  gp_effect=round(a["gp_effect"], 6), net_value=round(a["net_value"], 6), roi=round(a["roi"], 9),
                  approved=a["approved"], owner=a["owner"], milestone=a["milestone"], stoploss=a["guard"]) for a in ACTIONS],
    portfolio=dict(cost=PORT_COST, incremental_new=PORT_NEW, uplift=round(PORT_UPLIFT, 9), gp_effect=round(PORT_GP, 6),
                   new_value=round(PORT_NEW_VALUE, 6), net_value=round(PORT_NET, 6), roi=round(PORT_ROI, 9),
                   projected_new_after=round(PROJ_NEW_AFTER, 6), new_gap_after=round(NEW_GAP_AFTER, 6),
                   projected_margin_after=round(PROJ_MARGIN_AFTER, 9), margin_gap_after=round(MARGIN_GAP_AFTER, 9),
                   new_closure=round(NEW_CLOSURE, 9), margin_closure=round(MARGIN_CLOSURE, 9),
                   budget_headroom=round(PORTFOLIO_CAP - PORT_COST, 6)),
    milestones=MILESTONES, sources=SOURCES,
    counts=dict(channels=len(CHANNELS), actions=len(ACTIONS), approved=len(APPROVED), rejected=len(REJECTED),
                milestones=len(MILESTONES), sources=len(SOURCES), reconciliation_diff=0.0),
    formula_audit=audits,
    formula_totals=dict(files=len(audits), formulas=sum(x["formulas"] for x in audits.values()),
                        cached_pass=sum(x["cached_pass"] for x in audits.values()),
                        recursive_pass=sum(x["recursive_pass"] for x in audits.values()),
                        max_abs_error=max(x["max_abs_error"] for x in audits.values())),
    independent_checks={k: dict(expected=a, actual=b, pass_=math.isclose(a, b, rel_tol=0, abs_tol=1e-8)) for k, (a, b) in independent.items()},
)
with open(os.path.join(TMP, "stats.json"), "w") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

# ---------- spec.json / TASK.md / docs ----------
rubrics = [
    ["Q4双缺口事实与口径复算正确", f"累计销售{money(SALES)}元、毛利{money(GP)}元、毛利率{pct(MARGIN)}、新客{NEW}人；时间进度36/92={pct(TIME_PROGRESS)}", "先锁定关账事实与90日去重新客，再谈纠偏", "附件01 Q4累计事实/缺口测算；交付物双缺口测算", "金额±0.01元；人数为整数；比率容差0.000001", "可重排或增加渠道维度，但三渠道与36/92口径不可缺", "用毛销售、未去重新客或月份平均进度替代——事实失败"],
    ["时点缺口与季度外推闭合", f"时点新客缺口{NEW_GAP:,.6f}人、毛利额率差缺口{money(GP_GAP)}元；外推新客{PROJ_NEW:,.0f}、剩余缺口{NEW_FORECAST_GAP:,.0f}", "时点缺口用于诊断，剩余季度缺口用于措施取舍，两者不得混用", "附件01 缺口测算/渠道剩余预测；交付物双缺口测算", f"剩余预测销售{money(REM_REV)}元；勾稽差0.00元", "可用营业日等权口径但须给换算；不可直接替换36/92", "把时点新客缺口当季度剩余缺口、把毛利目标差当毛利额差——测算失真"],
    ["影响×可行性评分与排序正确", "M-01=25、M-02=20、M-04=12、M-03=9、M-05=3；顺序M-01→M-02→M-04→M-03，M-05否决", "乘积用于优先级，批准还需净价值、预算、护栏与去重检查", "附件02 措施库/评分依据；附件03 排序规则；交付物措施排序", "五项评分1~5；五项全部出现；排名差0", "可调整分值但须证据自洽且不改变护栏否决逻辑", "只按新客数量排序、把否决项排进执行、无可行性依据——排序失败"],
    ["措施价值公式与剩余销售基数正确", f"每项毛利提升=提升率×{money(REM_REV)}元；组合毛利提升{money(PORT_GP)}元；净价值=新客×85+毛利提升-成本", "新客贡献是90天决策口径，不等同会计利润；成本不得漏计", "附件02 措施库/组合边界；交付物批准组合测算", "百分比至少6dp；金额±0.01元；ROI=净价值/成本", "可用分步表，但基数、单位贡献与成本不可缺", "用累计销售代替剩余销售、漏扣资源成本、把新客贡献当净利润——价值错误"],
    ["批准组合预算与剩余缺口披露正确", f"批准4项成本{money(PORT_COST)}元，额度余{money(PORTFOLIO_CAP-PORT_COST)}元；新客{PORT_NEW}人、提升{PORT_UPLIFT*100:.6f}pct", "批准组合只部分闭合，不得承诺达标或为达标启动否决项", "附件04 资源需求；交付物批准组合测算", f"新客闭合率{pct(NEW_CLOSURE)}、率差闭合率{pct(MARGIN_CLOSURE)}；预算差0", "可替换批准组合但总额不得超300,000.00元且需重算", "超预算、隐去剩余缺口、把M-05预算混入批准成本——预算与结论失败"],
    ["止损线、触发动作与责任人完整", "每项有CAC/毛利率/质量护栏；组合成本>300,000.00元或7日贡献≤0冻结；预测毛利率<30.500000%或新客<9,200停止获客扩张", "止损责任人有权当日先停新增花费，恢复须复核，不能等周会", "附件03 止损与退出规则；交付物止损与里程碑", "批准措施4项护栏+组合2条+结项1条；缺字段0", "可增设更严格护栏，但不得取消既有触发线", "只写目标不写止损、无责任人、允许越线继续花钱——执行失控"],
    ["里程碑、资源依赖与验收闭环", "六节点G-01~G-06；批准措施均有责任人、到位日、资源类型、验收口径与未达处理", "里程碑必须对应交付物和可检查验收，而不是召开会议", "附件03 里程碑；附件04 执行检查单；交付物止损与里程碑", "里程碑6；批准措施4；资源成本合计勾稽0", "日期可微调但顺序、责任人、验收与未达处理不可缺", "只列日期无验收、无资源依赖、把未验证当完成——里程碑失效"],
    ["退出与恢复条件可执行", "2026-12-31正常结项；预算耗尽/贡献≤0/预测越止损线提前退出；连续7日达标经复核恢复；新季度不自动顺延", "退出不等于失败隐去：实际值、假设、资源与止损记录必须归档", "附件03 止损与退出规则；交付物资源需求与退出条件", "正常退出1类、提前退出4类、恢复条件明确", "可增加退出层级，但正常结项与提前退出不可缺", "只启动不退出、预算未花完自动顺延、未达标删除记录——治理失败"],
    ["新客去重与防重复归因执行", "M-01/M-02/M-03按渠道隔离，同一订单只记首次触达；M-05与批准措施新客不得相加；毛利提升不得重复计提", "双目标纠偏最易在渠道、订单与降本上重复计功", "附件02 组合边界；附件05 证据索引；交付物审计勾稽", "90日归因；批准新客3,600人；重复计数0", "可用订单级明细替代规则说明，但去重键必须明确", "跨渠道重复记新客、同一降本重复计毛利、把否决项新客并入组合——结果虚高"],
    ["七表纠偏交付与公式缓存完整（加分项）", f"七表覆盖结论/缺口/排序/组合/止损里程碑/资源退出/审计；6份xlsx共{stats['formula_totals']['formulas']}个真实公式且缓存可回读", "结构形成缺口—优先级—资源—护栏—退出—审计闭环，而非监控报告", "deliverables/2026年Q4新客与毛利双缺口纠偏方案.xlsx；tmp/stats.json", f"缓存{stats['formula_totals']['cached_pass']}通过；递归{stats['formula_totals']['recursive_pass']}通过；独立复算{len(independent)}通过；最大误差{stats['formula_totals']['max_abs_error']}", "Sheet可改名但七类信息不可缺；须保留真实公式与缓存", "只交文本/单表、公式无缓存、勾稽差非0、写成进度报告——交付结构失败"],
]
spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="制定经营纠偏方案", industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[],
    qualification="具备8年母婴电商经营管理与FP&A经验，主导过棉朵BloomBaby Q4新客获取、渠道毛利修复、广告止损和跨部门资源协调；熟练运用影响×可行性排序、90天贡献口径、增量CAC护栏、里程碑验收与退出机制，能独立复算双缺口并输出含真实公式和OOXML缓存的经营纠偏方案。",
    prompt=(f"你是{ENTITY}的经营总经理。决策日{ASOF}，需要为{PERIOD}剩余季度制定新客与毛利双缺口纠偏方案。"
            f"截至10-11已过36/92天，三渠道累计净销售{money(SALES)}元、毛利{money(GP)}元、毛利率{pct(MARGIN)}、去重新客{NEW}人；"
            f"Q4目标净销售{money(REV_TARGET)}元、新客{NEW_TARGET}人、毛利率{pct(MARGIN_TARGET)}。时点新客缺口{NEW_GAP:,.6f}人，毛利额率差缺口{money(GP_GAP)}元；"
            f"按当前速度外推Q4新客{PROJ_NEW:,.0f}人，仍差{NEW_FORECAST_GAP:,.0f}人。\n\n"
            "现提供5份附件：附件01_Q4双缺口事实底表.xlsx（三渠道事实、双缺口、剩余预测）；附件02_纠偏措施库.xlsx（5项措施的增量新客、毛利率提升、成本、证据与去重边界）；附件03_排序止损与里程碑规则.xlsx（影响×可行性、止损与退出规则）；附件04_资源需求与执行检查.xlsx（资源、预算与依赖）；附件05_证据索引与计数勾稽.xlsx（来源与闭合审计）。\n\n"
            "请输出《2026年Q4新客与毛利双缺口纠偏方案.xlsx》，含7个Sheet：①纠偏结论总表；②双缺口测算；③措施影响可行性排序；④批准组合测算；⑤止损与里程碑；⑥资源需求与退出条件；⑦审计勾稽。"
            "必须按影响×可行性降序给5项措施排序并说明批准/否决理由；批准组合须在300,000.00元预算内，实算增量新客、毛利提升、净纠偏价值、组合后预测与剩余缺口；不得把部分改善包装成达标。"
            "每项批准措施必须设置止损线、责任人、里程碑、资源需求、触发动作、恢复与退出条件；M-05无差别大额券须独立评审，不得因新客压力绕过护栏。"
            "本题是经营纠偏方案，不是进度监控报告或部门指标分解表：不得只罗列偏差，也不得把Q4目标摊派给渠道。所有数字由附件独立复算，计数闭合、勾稽差为0，关键计算使用真实Excel公式并写OOXML缓存值。"),
    attach_list="附件01_Q4双缺口事实底表.xlsx；附件02_纠偏措施库.xlsx；附件03_排序止损与里程碑规则.xlsx；附件04_资源需求与执行检查.xlsx；附件05_证据索引与计数勾稽.xlsx（5份）",
    long_attach1="5份附件分别固定事实与缺口基数、措施输入、排序与止损规则、资源依赖、证据与审计。缺少附件01无法区分时点缺口与季度剩余缺口；缺少附件02无法复算措施价值；缺少附件03无法唯一确定优先级与护栏；缺少附件04无法核验预算和启动依赖；缺少附件05无法完成来源追溯和计数勾稽，故均为必要输入。",
    steps=[
        f"核对事实：36/92={pct(TIME_PROGRESS)}；销售{money(SALES)}、毛利{money(GP)}、毛利率{pct(MARGIN)}、新客{NEW}。",
        f"复算双缺口：时点新客{NEW_GAP:,.6f}人、毛利额率差缺口{money(GP_GAP)}元；外推新客{PROJ_NEW:,.0f}、剩余新客缺口{NEW_FORECAST_GAP:,.0f}人。",
        "按影响×可行性排序：M-01=25、M-02=20、M-04=12、M-03=9、M-05=3；批准前四项，否决M-05。",
        f"复算措施价值：剩余预测销售{money(REM_REV)}元；批准组合成本{money(PORT_COST)}、新客{PORT_NEW}、毛利率提升{PORT_UPLIFT*100:.6f}pct、净价值{money(PORT_NET)}。",
        f"计算组合后预测：新客{PROJ_NEW_AFTER:,.0f}仍差{NEW_GAP_AFTER:,.0f}；毛利率{pct(PROJ_MARGIN_AFTER)}仍差{MARGIN_GAP_AFTER*100:.6f}pct；不得承诺达标。",
        "落实止损与里程碑：四项措施护栏、组合两条止损、六节点验收；责任人当日可停新增支出。",
        "明确资源与退出：预算上限300,000.00元，不新增人头；12-31或预算耗尽结项，新季度不自动顺延。",
        f"完成审计：3渠道/5措施/4批准/1否决/6里程碑/10来源；{stats['formula_totals']['formulas']}公式缓存与递归回读通过，勾稽差0。",
    ],
    golden=(f"《2026年Q4新客与毛利双缺口纠偏方案.xlsx》\n（{LEGAL} · CNY · 决策日{ASOF}）\n\n"
            f"一、决策\n有条件批准M-01~M-04，否决M-05无差别大额券。批准资源成本{money(PORT_COST)}元，预算余额{money(PORTFOLIO_CAP-PORT_COST)}元；组合净纠偏价值{money(PORT_NET)}元，价值/成本{pct(PORT_ROI)}。新客贡献采用90天口径，不等同会计利润。\n\n"
            f"二、双缺口\n截至10-11已过36/92天（{pct(TIME_PROGRESS)}）。累计销售{money(SALES)}元、毛利{money(GP)}元、毛利率{pct(MARGIN)}、新客{NEW}人。时点新客缺口{NEW_GAP:,.6f}人，毛利额率差缺口{money(GP_GAP)}元。当前速度外推Q4新客{PROJ_NEW:,.0f}人，距{NEW_TARGET:,}人目标仍差{NEW_FORECAST_GAP:,.0f}人；剩余预测销售{money(REM_REV)}元。\n\n"
            "三、优先级与批准组合\n按影响×可行性：M-01(25)>M-02(20)>M-04(12)>M-03(9)>M-05(3)。M-01先止TikTok低毛利套装并换高意向素材；M-02扩Amazon高意向词；M-04做包材与入仓降本；M-03小流量验证DTC欢迎流。M-05虽可能带来新客，但侵蚀毛利、净价值为负且与批准措施重叠，否决。\n"
            f"批准组合：增量新客{PORT_NEW}人，剩余季度毛利率提升{PORT_UPLIFT*100:.6f}pct，毛利提升额{money(PORT_GP)}元；新客贡献{money(PORT_NEW_VALUE)}元，减资源成本{money(PORT_COST)}元，净纠偏价值{money(PORT_NET)}元。\n\n"
            f"四、结果边界\n组合后新客预测{PROJ_NEW_AFTER:,.0f}人，仍差{NEW_GAP_AFTER:,.0f}人，闭合原剩余缺口{pct(NEW_CLOSURE)}；预测毛利率{pct(PROJ_MARGIN_AFTER)}，仍差{MARGIN_GAP_AFTER*100:.6f}pct，闭合率差缺口{pct(MARGIN_CLOSURE)}。结论是部分改善而非达标；不得为表面达标启动M-05。\n\n"
            "五、止损、里程碑与退出\nM-01 CAC≤30元且渠道剩余毛利率≥29.5%；M-02 CAC≤78元且广告贡献毛利/花费≥1.15；M-03 CAC≤64元且首单毛利率≥30%；M-04破损率不升且单位成本下降≥0.80元。任一连续7日越线当日停新增花费，48小时裁决，恢复须FP&A复核。组合成本>300,000元或7日增量贡献≤0冻结未承诺支出；预测毛利率<30.5%或新客<9,200停止获客扩张。\n"
            "里程碑：10-16 M-01上线与预算锁定；10-23 M-02/M-03小流量验收；10-31第一次护栏评审；11-13 M-04质量降本验收；11-30组合去留评审；12-31结项归档。每项均有责任人、资源、验收与未达处理。\n\n"
            f"六、审计\n3渠道、5措施=4批准+1否决、6里程碑、10条证据；批准成本、新客、毛利提升、净价值与剩余缺口全部勾稽，勾稽差0。{stats['formula_totals']['formulas']}个公式含OOXML缓存，递归回读与独立复算零误差。"),
    deliverable="2026年Q4新客与毛利双缺口纠偏方案.xlsx（deliverables/，7个工作表：纠偏结论总表/双缺口测算/措施影响可行性排序/批准组合测算/止损与里程碑/资源需求与退出条件/审计勾稽）",
    long_attach2="交付物七表分别承担决策、缺口、优先级、组合结果、护栏里程碑、资源退出和审计功能。缺少任一表都会导致纠偏只剩目标或建议：无法证明排序依据、无法证明预算与剩余缺口、无法证明触发后谁停谁裁决、也无法证明退出和归档。",
    rubrics=rubrics, online=False, difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

task = f"""---
title: 制定经营纠偏方案（Q4新客与毛利双缺口） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 制定经营纠偏方案 · Q4新客与毛利双缺口 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 经营目标与绩效复盘工作流 |
| 三级Skill | 制定经营纠偏方案 |
| 对应岗位 | 待领取后回填（spec-pending） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10组×7字段（第10组加分项） |

## 场景

{LEGAL}（{ENTITY}）{PERIOD}，决策日{ASOF}，CNY口径。截至10-11已过36/92天，Amazon US、TikTok Shop US、DTC独立站累计净销售{money(SALES)}元、毛利{money(GP)}元、毛利率{pct(MARGIN)}、90日去重新客{NEW}人；Q4目标净销售{money(REV_TARGET)}元、新客{NEW_TARGET}人、毛利率{pct(MARGIN_TARGET)}。时点新客缺口{NEW_GAP:,.6f}人，毛利额率差缺口{money(GP_GAP)}元。要求按影响×可行性排序5项措施，批准4项、否决无差别大额券，给出组合测算、止损线、责任人、里程碑、资源需求和退出条件。

本题核心是**剩余季度的经营决策与执行授权**，不是进度监控报告，也不是指标分解表：不得只列偏差，不得把Q4目标摊派给渠道，不得把部分改善写成达标。

## P2 契约

- `meta_hit=false`。
- `skill_desc`、`roles`、`ability_options` 均为空字符串。
- `ability` 为占位串「待领题后按平台技能能力选项勾选（spec-pending）」。
- `ability_pick=[]`。
- QA 预期恰 0 FAIL / 2 WARN；两条 WARN 分别来自空 meta 与无能力预设，不伪造 meta 消除。

## 关键数字（tmp/stats.json 实算）

- 时间进度：{ELAPSED}/{TOTAL_DAYS}={pct(TIME_PROGRESS)}；时点销售缺口{money(REV_GAP)}元、新客缺口{NEW_GAP:,.6f}人。
- 毛利额率差缺口：{money(GP_GAP)}元；外推Q4新客{PROJ_NEW:,.0f}人，剩余缺口{NEW_FORECAST_GAP:,.0f}人。
- 措施排序：M-01=25、M-02=20、M-04=12、M-03=9、M-05=3；批准前四项，否决M-05。
- 批准组合：成本{money(PORT_COST)}元，预算余{money(PORTFOLIO_CAP-PORT_COST)}元；增量新客{PORT_NEW}人，提升{PORT_UPLIFT*100:.6f}pct，净纠偏价值{money(PORT_NET)}元。
- 组合后：新客{PROJ_NEW_AFTER:,.0f}人仍差{NEW_GAP_AFTER:,.0f}人；毛利率{pct(PROJ_MARGIN_AFTER)}仍差{MARGIN_GAP_AFTER*100:.6f}pct；缺口闭合率分别为{pct(NEW_CLOSURE)}、{pct(MARGIN_CLOSURE)}。
- 计数：3渠道、5措施=4批准+1否决、6里程碑、10证据；勾稽差0。
- 公式：6份xlsx共{stats['formula_totals']['formulas']}个；OOXML缓存{stats['formula_totals']['cached_pass']}通过；递归实算{stats['formula_totals']['recursive_pass']}通过；独立回读复算{len(independent)}通过；最大绝对误差{stats['formula_totals']['max_abs_error']}。

## 与同波题及参考包区隔

- T1/T2「监控经营目标进度」分别为年货节战役累计进度与欧洲站季度营业日进度；本题是10-12决策、Q4剩余81天的纠偏授权，输出优先级、资源、护栏与退出，不是监控报告。
- T3/T6「记录经营复盘结论」分别为黑五大促项目复盘与月度例会证据/置信度纪要；本题不复述归因档案，不制作置信度评分，重点是选择措施并定义停止条件。
- T4/T5/T7「分配部门经营指标」分别为部门横向、渠道团队纵向、国家区域分配；本题不分解目标，只计算已批准纠偏措施对剩余缺口的实际贡献。
- 成熟参考包 `answers/7709037511326584630/` 为资本项目回报评估；仅借鉴原始输入→实算→规则→结论→审计结构和OOXML缓存方法，未复制场景、币种、参数或数值。
- 所有场景数值均自建；未创建、未模仿 `attempt_input` 或任何输入尝试目录。

## 产物清单

- `attachments/`（5）：附件01_Q4双缺口事实底表.xlsx、附件02_纠偏措施库.xlsx、附件03_排序止损与里程碑规则.xlsx、附件04_资源需求与执行检查.xlsx、附件05_证据索引与计数勾稽.xlsx
- `deliverables/`（1）：2026年Q4新客与毛利双缺口纠偏方案.xlsx（7表，真实公式+OOXML缓存）
- `tmp/`（恰7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
"""
with open(os.path.join(PKG, "TASK.md"), "w") as f:
    f.write(task)
with open(DOC, "w") as f:
    f.write(task.replace(f"topic: task-{TID}", f"topic: task-{TID}\nsource_package: answers/{TID}"))
print("GEN_OK", stats["formula_totals"], "independent", len(independent))
print("PORTFOLIO", stats["portfolio"])
