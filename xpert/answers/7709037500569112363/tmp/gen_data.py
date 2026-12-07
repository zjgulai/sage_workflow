#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037500569112363 经营目标与绩效复盘工作流 > 监控经营目标进度（P1）。
2026 年货节全渠道战役，以 2026-01-31 累计实际监控 2026-01-10~02-17 档期目标。
非单月自然日线性：销售按战役日权重、新客按阶段获客里程碑、复购按 12 天履约复购滞后；
另含预算红线、渠道结构偏离与边界判例。所有结果自下而上实算。
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037500569112363"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
SKILL_DESC = "经营目标与绩效复盘工作流是「经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖经营目标分解、进度监控、差距预警、复盘归因与改进跟踪的全周期管理。"
ROLES = "经营分析专员、FP&A专员、经营复盘经理、目标管理专员、电商运营经理、数据分析师"
ABILITY = "目标进度口径计算 ||| 时间进度类/比率类指标判定 ||| 渠道目标进度拆解 ||| 预警阈值触发判定 ||| 经营目标进度监控报告输出"
START = date(2026, 1, 10)
END = date(2026, 2, 17)
CUTOFF = date(2026, 1, 31)
ELAPSED = (CUTOFF - START).days + 1
TOTAL_DAYS = (END - START).days + 1
REMAINING = TOTAL_DAYS - ELAPSED
NEW_CUSTOMER_TARGET = 7000
REPEAT_ORDER_TARGET = 9200
NEW_CUSTOMER_ACTUAL = 6000
REPEAT_ORDER_ACTUAL = 2050
REPEAT_BUYERS = 1680
DELIVERED_BUYERS = 22400
REPEAT_RATE_TARGET = 0.10
REPEAT_RATE_YELLOW = 0.09
REPEAT_RATE_RED = 0.08
MARKETING_RATE_TARGET = 0.12
MARKETING_RATE_YELLOW = 0.13
MARKETING_RATE_RED = 0.14
BUDGET_TOTAL = 1400000.0
REPEAT_LAG_DAYS = 12
MIX_WATCH = 0.03
MIX_RED = 0.05

PHASES = [
    # 名称, 起, 止, 销售日权重, 新客阶段权重, 预算阶段权重
    ("预热期", "2026-01-10", "2026-01-16", 1.0, 0.20, 0.10),
    ("爆发期", "2026-01-17", "2026-01-25", 2.0, 0.50, 0.55),
    ("返场期", "2026-01-26", "2026-02-08", 1.0, 0.20, 0.25),
    ("长尾期", "2026-02-09", "2026-02-17", 0.6, 0.10, 0.10),
]


def days_of(p):
    return (date.fromisoformat(p[2]) - date.fromisoformat(p[1])).days + 1


for p in PHASES:
    assert days_of(p) > 0
assert sum(days_of(p) for p in PHASES) == TOTAL_DAYS
assert sum(p[4] for p in PHASES) == 1.0
assert sum(p[5] for p in PHASES) == 1.0


def overlap_days(p, left=START, right=CUTOFF):
    a = max(date.fromisoformat(p[1]), left)
    b = min(date.fromisoformat(p[2]), right)
    return max(0, (b - a).days + 1)


# 渠道：目标GMV、实际GMV、预算、实际营销费。数值全部为自建 CNY 口径。
CHANNELS = [
    dict(code="TMJD", name="天猫国际+京东国际", target=3200000.0, actual=1840000.0, budget=399000.0, spend=290000.0),
    dict(code="DY", name="抖音商城", target=2500000.0, actual=2070000.0, budget=490000.0, spend=430000.0),
    dict(code="AMZ", name="Amazon US", target=1800000.0, actual=1300000.0, budget=210000.0, spend=210000.0),
    dict(code="TTS", name="TikTok Shop US", target=1500000.0, actual=680000.0, budget=182000.0, spend=98000.0),
    dict(code="DTC", name="Shopify 独立站", target=1000000.0, actual=660000.0, budget=119000.0, spend=60000.0),
]
SALES_TARGET = sum(c["target"] for c in CHANNELS)
SALES_ACTUAL = sum(c["actual"] for c in CHANNELS)
BUDGET_ACTUAL = sum(c["spend"] for c in CHANNELS)
assert abs(sum(c["budget"] for c in CHANNELS) - BUDGET_TOTAL) < 1e-9
assert SALES_TARGET == 10000000.0
assert SALES_ACTUAL == 6550000.0
assert BUDGET_ACTUAL == 1088000.0


def progress_status(x):
    if x >= 1.10:
        return "超前"
    if x >= 0.95:
        return "正常"
    if x >= 0.80:
        return "预警"
    return "严重滞后"


def ratio_status(value, target, yellow, red, lower_better=False):
    # 避免二进制浮点在恰好 14% 等数学边界产生 1e-17 的假越界；比较前统一至12dp。
    value = round(value, 12)
    if lower_better:
        if value > red:
            return "红色"
        if value > yellow:
            return "黄色"
        return "正常"
    if value <= red:
        return "红色"
    if value <= yellow:
        return "黄色"
    return "正常"


def mix_status(delta):
    delta = round(delta, 12)
    if abs(delta) >= MIX_RED - 1e-12:
        return "红色"
    if abs(delta) >= MIX_WATCH - 1e-12:
        return "黄色"
    return "正常"


SALES_WEIGHT_TOTAL = sum(days_of(p) * p[3] for p in PHASES)
SALES_MILESTONE = sum(overlap_days(p) * p[3] for p in PHASES) / SALES_WEIGHT_TOTAL
NEW_MILESTONE = 0.0
for p in PHASES:
    frac = overlap_days(p) / days_of(p)
    # 新客里程碑按阶段目标权重，截止日在返场期第 6 天。
    NEW_MILESTONE += p[4] * frac
# 复购订单为销售日权重曲线整体滞后 12 个自然日；不把未履约订单算作可复购。
shifted_start = date.fromisoformat("2026-01-22")  # 1/10 + 12 天
REPEAT_MILESTONE = 0.0
for p in PHASES:
    a = max(date.fromisoformat(p[1]), shifted_start)
    b = min(date.fromisoformat(p[2]), CUTOFF)
    REPEAT_MILESTONE += max(0, (b - a).days + 1) * p[3]
REPEAT_MILESTONE /= SALES_WEIGHT_TOTAL
SPEND_MILESTONE = sum(p[5] * overlap_days(p) / days_of(p) for p in PHASES)

kpis = [
    dict(code="KPI-01", name="档期净GMV", kind="时间进度类", target=SALES_TARGET, actual=SALES_ACTUAL,
         milestone=SALES_MILESTONE, unit="CNY"),
    dict(code="KPI-02", name="新客数", kind="时间进度类", target=NEW_CUSTOMER_TARGET, actual=NEW_CUSTOMER_ACTUAL,
         milestone=NEW_MILESTONE, unit="人"),
    dict(code="KPI-03", name="复购订单数", kind="时间进度类", target=REPEAT_ORDER_TARGET, actual=REPEAT_ORDER_ACTUAL,
         milestone=REPEAT_MILESTONE, unit="单"),
]
for k in kpis:
    k["expected"] = k["target"] * k["milestone"]
    k["rate"] = k["actual"] / k["expected"]
    k["status"] = progress_status(k["rate"])
    k["remaining"] = k["target"] - k["actual"]
    k["required_rate"] = k["remaining"] / (k["target"] * (1 - k["milestone"]))

REPEAT_RATE = REPEAT_BUYERS / DELIVERED_BUYERS
MARKETING_RATE = BUDGET_ACTUAL / SALES_ACTUAL
ratios = [
    dict(code="KPI-04", name="复购率", numerator=REPEAT_BUYERS, denominator=DELIVERED_BUYERS,
         target=REPEAT_RATE_TARGET, yellow=REPEAT_RATE_YELLOW, red=REPEAT_RATE_RED,
         lower_better=False, formula="复购买家 / 已妥投买家"),
    dict(code="KPI-05", name="营销费率", numerator=BUDGET_ACTUAL, denominator=SALES_ACTUAL,
         target=MARKETING_RATE_TARGET, yellow=MARKETING_RATE_YELLOW, red=MARKETING_RATE_RED,
         lower_better=True, formula="营销实耗 / 净GMV"),
]
for r in ratios:
    r["actual"] = r["numerator"] / r["denominator"]
    r["status"] = ratio_status(r["actual"], r["target"], r["yellow"], r["red"], r["lower_better"])
    r["gap"] = r["actual"] - r["target"]

PLANNED_SPEND = round(BUDGET_TOTAL * SPEND_MILESTONE, 2)
FORECAST_SPEND = round(BUDGET_ACTUAL + (BUDGET_TOTAL - PLANNED_SPEND), 2)
SPEND_PROGRESS = BUDGET_ACTUAL / PLANNED_SPEND
SPEND_GAP = round(BUDGET_ACTUAL - PLANNED_SPEND, 2)
FORECAST_OVER = round(FORECAST_SPEND - BUDGET_TOTAL, 2)
for c in CHANNELS:
    c["milestone"] = SALES_MILESTONE
    c["expected"] = c["target"] * SALES_MILESTONE
    c["rate"] = c["actual"] / c["expected"]
    c["status"] = progress_status(c["rate"])
    c["target_mix"] = c["target"] / SALES_TARGET
    c["actual_mix"] = c["actual"] / SALES_ACTUAL
    c["mix_delta"] = c["actual_mix"] - c["target_mix"]
    c["mix_status"] = mix_status(c["mix_delta"])
    c["planned_spend"] = round(c["budget"] * SPEND_MILESTONE, 2)
    c["spend_progress"] = c["spend"] / c["planned_spend"]
    c["forecast"] = round(c["spend"] + c["budget"] - c["planned_spend"], 2)
    c["forecast_over"] = round(c["forecast"] - c["budget"], 2)
    c["spend_status"] = "红线" if c["forecast_over"] > 1e-9 else "正常"
    c["required_run_rate"] = (c["target"] - c["actual"]) / (c["target"] * (1 - SALES_MILESTONE))

assert abs(sum(c["actual"] for c in CHANNELS) - kpis[0]["actual"]) < 1e-9
assert abs(sum(c["target"] for c in CHANNELS) - kpis[0]["target"]) < 1e-9
assert abs(sum(c["actual_mix"] for c in CHANNELS) - 1.0) < 1e-12
assert abs(sum(c["target_mix"] for c in CHANNELS) - 1.0) < 1e-12
assert abs(sum(c["forecast"] for c in CHANNELS) - FORECAST_SPEND) < 1e-8
assert abs(REPEAT_RATE - 0.075) < 1e-12

# 判例：恰好落在黄色边界/红色边界不得用展示四舍五入值误判。
CASES = [
    dict(code="CASE-01", name="复购率恰好 9%", observed=1800, denominator=20000,
         rule="复购率 <8% 红色；8%≤实际<9% 黄色；≥9% 正常", result="黄色",
         rationale="恰好触及黄色上界 9%，不进入红色；用全精度比较"),
    dict(code="CASE-02", name="营销费率恰好 14%", observed=140000, denominator=1000000,
         rule="营销费率 >14% 红色；13%<实际≤14% 黄色；≤13% 正常", result="黄色",
         rationale="14% 是黄色闭上界，只有严格大于 14% 才触红线"),
    dict(code="CASE-03", name="渠道结构恰好偏离 +5pct", observed=0.15, target_mix=0.10,
         rule="|偏离|≥5pct 红色；3pct≤|偏离|<5pct 黄色；<3pct 正常", result="红色",
         rationale="+5.000000pct 已进入红色；pct 与百分点不得混写"),
    dict(code="CASE-04", name="渠道预算预测恰好等于预算", forecast=180000.0, budget=180000.0,
         rule="预测归集成本 >渠道预算 才触红线；等于不触红线", result="正常",
         rationale="红线是严格大于；恰好用完预算仍需控制后续承诺"),
]
for c in CASES:
    if "denominator" in c:
        value = c["observed"] / c["denominator"]
        if c["code"] == "CASE-01":
            c["value"] = value
            c["status"] = ratio_status(value, REPEAT_RATE_TARGET, REPEAT_RATE_YELLOW, REPEAT_RATE_RED)
        else:
            c["value"] = value
            c["status"] = ratio_status(value, MARKETING_RATE_TARGET, MARKETING_RATE_YELLOW, MARKETING_RATE_RED, True)
    elif "target_mix" in c:
        c["value"] = c["observed"] - c["target_mix"]
        c["status"] = mix_status(c["value"])
    else:
        c["value"] = c["forecast"] - c["budget"]
        c["status"] = "红线" if c["value"] > 1e-9 else "正常"
    assert c["status"] == c["result"], c

# ---------- Excel utilities ----------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_EXPECTED = {}
CNY = '#,##0.00'
INT = '#,##0'
PCT6 = '0.000000%'
PCT2 = '0.00%'
NUM6 = '0.000000'


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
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


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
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
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{r_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), value in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = value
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
                v_el.text = repr(float(val)) if isinstance(val, float) else str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)
    FORMULA_CACHE.clear()


# ---------- 附件01 战役目标与进度基准 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "战役任务书"
table(ws, 1, ["项目", "内容"], [
    ["战役", "2026 年货节全渠道战役（年货礼盒+母婴囤货组合）"],
    ["发布主体", f"{COMPANY}（品牌：{ENTITY}）"],
    ["档期", "2026-01-10 至 2026-02-17（含首尾，共39天）"],
    ["监控截止", "2026-01-31 累计实际；已过22天、剩余17天"],
    ["币种与单位", "CNY；GMV/预算为元，人数为人、订单为单；不做汇率折算"],
    ["档期净GMV目标", SALES_TARGET],
    ["新客目标", NEW_CUSTOMER_TARGET],
    ["复购订单目标", REPEAT_ORDER_TARGET],
    ["营销预算", BUDGET_TOTAL],
    ["进度基准", "非自然日线性：销售按日权重；新客按阶段里程碑；复购订单整体滞后12天"],
    ["交付", "《2026年货节全渠道战役目标监控报告》"],
], fmts={2: CNY}, widths=[20, 112],
      title=f"{ENTITY} · 附件01 2026年货节战役任务书",
      notes=["说明：目标均为 2026-01-10 至 2026-02-17 整档期目标；监控值均为截至 2026-01-31 的累计值。"])
ws2 = wb.create_sheet("阶段与进度基准")
rows = []
for p in PHASES:
    rows.append([p[0], p[1], p[2], days_of(p), p[3], p[4], p[5],
                 overlap_days(p), overlap_days(p) / days_of(p),
                 overlap_days(p) * p[3] / SALES_WEIGHT_TOTAL,
                 p[4] * overlap_days(p) / days_of(p),
                 p[5] * overlap_days(p) / days_of(p)])
rows.append(["合计", START.isoformat(), END.isoformat(), TOTAL_DAYS, "—", 1.0, 1.0,
             ELAPSED, ELAPSED / TOTAL_DAYS, SALES_MILESTONE, NEW_MILESTONE, SPEND_MILESTONE])
table(ws2, 1, ["阶段", "开始", "结束", "档期天数", "销售日权重", "新客阶段权重", "预算阶段权重",
              "已过天数", "自然日进度(仅参照)", "销售累计里程碑", "新客累计里程碑", "预算累计里程碑"],
      rows, fmts={6: PCT2, 7: PCT2, 9: PCT6, 10: PCT6, 11: PCT6, 12: PCT6},
      widths=[12, 13, 13, 12, 13, 15, 15, 12, 18, 18, 18, 18],
      title=f"{ENTITY} · 附件01 战役节奏与截止日累计里程碑",
      notes=["口径：自然日进度 22/39 仅作参照，不用于三 KPI 应达；销售权重合计 44.4 权重日。",
             "复购订单不直接套新客曲线：销售曲线起点后移 12 天（2026-01-22），用于体现履约与二次购买滞后。"],
      bold_last=True)
wb.save(os.path.join(ATT, "附件01_战役目标与进度基准.xlsx"))

# ---------- 附件02 经营实际与KPI口径 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道销售实际"
rows = [[c["code"], c["name"], c["target"], c["actual"], c["actual"] / c["target"]] for c in CHANNELS]
rows.append(["合计", "五渠道", SALES_TARGET, SALES_ACTUAL, SALES_ACTUAL / SALES_TARGET])
table(ws, 1, ["渠道编码", "渠道", "档期目标GMV CNY", "截至01-31累计实际GMV CNY", "目标达成率(整档期)"],
      rows, fmts={3: CNY, 4: CNY, 5: PCT6}, widths=[12, 28, 22, 28, 22],
      title=f"{ENTITY} · 附件02 2026年货节渠道销售实际（2026-01-10~01-31）",
      notes=["口径：净GMV为扣取消退款后的支付金额；五渠道加总=公司KPI-01。"], bold_last=True)
ws2 = wb.create_sheet("新客与复购实际")
table(ws2, 1, ["指标", "累计实际", "单位", "统计口径"], [
    ["新客数", NEW_CUSTOMER_ACTUAL, "人", "档期内首单且近365天无购买的去重买家"],
    ["复购订单数", REPEAT_ORDER_ACTUAL, "单", "档期内发生的第二次及以后支付订单，含已取消前订单状态快照"],
    ["复购买家", REPEAT_BUYERS, "人", "至少发生一单复购的去重买家"],
    ["已妥投买家", DELIVERED_BUYERS, "人", "截至01-31已妥投且过的观察期的去重买家"],
    ["营销实耗", BUDGET_ACTUAL, "CNY", "五渠道实际消耗，含平台佣金外付费推广与达人佣金"],
], fmts={2: CNY}, widths=[18, 18, 12, 92],
      title=f"{ENTITY} · 附件02 新客/复购/营销实耗（截至2026-01-31）",
      notes=["说明：复购率分母为已妥投买家，不是新客数；营销费率分母为净GMV。"])
ws3 = wb.create_sheet("漏斗与历史对照")
table(ws3, 1, ["指标", "2025年货节同窗口", "2026年货节", "变化", "解释"], [
    ["净GMV", 6120000, SALES_ACTUAL, SALES_ACTUAL / 6120000 - 1, "同窗口22天累计；仅作经营背景，不替代战役里程碑"],
    ["新客数", 4550, NEW_CUSTOMER_ACTUAL, NEW_CUSTOMER_ACTUAL / 4550 - 1, "同窗口累计首购去重人数"],
    ["复购订单", 2480, REPEAT_ORDER_ACTUAL, REPEAT_ORDER_ACTUAL / 2480 - 1, "复购观察期同口径"],
    ["复购率", 0.078, REPEAT_RATE, REPEAT_RATE - 0.078, "变化单位为比例，展示时换算为百分点"],
], fmts={2: CNY, 3: CNY, 4: PCT6}, widths=[16, 22, 22, 18, 86],
      title=f"{ENTITY} · 附件02 同窗口历史对照",
      notes=["说明：历史对照仅用于归因线索；预警状态只能按附件04规则与本档期目标计算。"])
wb.save(os.path.join(ATT, "附件02_经营实际与KPI口径.xlsx"))

# ---------- 附件03 预算执行与归集 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道预算执行"
rows = [[c["code"], c["name"], c["budget"], c["spend"], c["planned_spend"], c["forecast"], c["forecast_over"]] for c in CHANNELS]
rows.append(["合计", "五渠道", BUDGET_TOTAL, BUDGET_ACTUAL, PLANNED_SPEND, FORECAST_SPEND, FORECAST_OVER])
table(ws, 1, ["渠道编码", "渠道", "档期预算CNY", "实际承诺/实耗CNY", "截止日计划消耗CNY", "全档期预测归集CNY", "预测超预算CNY"],
      rows, fmts={c: CNY for c in range(3, 8)}, widths=[12, 28, 20, 22, 24, 24, 22],
      title=f"{ENTITY} · 附件03 渠道预算执行（截至2026-01-31）",
      notes=["口径：实际承诺/实耗含已下单未核销；全档期预测=已承诺/实耗+（渠道预算-截止日计划消耗）。",
             "仅预测严格大于渠道预算才触红线；合计预测必须与分渠道预测加总一致。"], bold_last=True)
ws2 = wb.create_sheet("预算口径")
table(ws2, 1, ["规则要素", "值", "说明"], [
    ["总预算", BUDGET_TOTAL, "整档期封顶，不允许自动追加"],
    ["截止日预算里程碑", SPEND_MILESTONE, "预热10%+爆发55%+返场25%×6/14"],
    ["截止日计划消耗", PLANNED_SPEND, "总预算×预算里程碑"],
    ["实际承诺/实耗", BUDGET_ACTUAL, "分渠道加总"],
    ["消耗进度", SPEND_PROGRESS, "实际承诺/实耗÷截止日计划消耗"],
    ["全档期预测", FORECAST_SPEND, "实际承诺/实耗+未消耗预算"],
    ["预测超总预算", FORECAST_OVER, "正值才触总预算红线"],
], fmts={2: CNY}, widths=[24, 24, 100],
      title=f"{ENTITY} · 附件03 预算红线口径",
      notes=["说明：预算消耗进度与销售进度不可互替；本附件负责成本承诺风险。"])
wb.save(os.path.join(ATT, "附件03_预算执行与归集.xlsx"))

# ---------- 附件04 监控规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标监控规则"
table(ws, 1, ["规则编号", "规则项", "口径", "判定/说明"], [
    ["NY-01", "净GMV里程碑", f"Σ已过天数×阶段销售日权重 / Σ档期天数×销售日权重 = {SALES_MILESTONE:.12f}", "预热1.0/爆发2.0/返场1.0/长尾0.6；不得用22/39替代"],
    ["NY-02", "新客里程碑", f"Σ阶段新客权重×阶段已过比例 = {NEW_MILESTONE:.12f}", "预热20%/爆发50%/返场20%/长尾10%；截止日在返场第6天"],
    ["NY-03", "复购订单里程碑", f"销售权重曲线起点后移{REPEAT_LAG_DAYS}天 = {REPEAT_MILESTONE:.12f}", "起点2026-01-22；体现履约与二次购买滞后"],
    ["NY-04", "进度率", "实际累计 ÷ 档期目标×累计里程碑", "进度率不得用实际÷整档期目标冒充"],
    ["NY-05", "进度分级", "≥110%超前；95%~<110%正常；80%~<95%预警；<80%严重滞后", "所有边界均含低端；110%含在超前"],
    ["NY-06", "剩余达成压力", "（目标-实际）÷[目标×(1-累计里程碑)]", ">100%表示剩余时段需高于战役基准节奏"],
    ["NY-07", "复购率", "复购买家÷已妥投买家；目标≥10%", "<8%红色；8%~<9%黄色；≥9%正常"],
    ["NY-08", "营销费率", "营销实耗÷净GMV；目标≤12%", ">14%红色；>13%~≤14%黄色；≤13%正常"],
    ["NY-09", "预算红线", "全档期预测归集=已承诺/实耗+预算-截止日计划消耗", "总预算或任一渠道预测严格大于预算→红线"],
    ["NY-10", "渠道结构偏离", "实际GMV占比-目标GMV占比", "绝对偏离≥5pct红色；3~<5pct黄色；<3pct正常；pct为百分点"],
    ["NY-11", "精度与闭合", "计算至少保留6位小数；金额展示2位、比率展示6位小数百分比", "渠道销售、预算、结构占比分别闭合；勾稽差必须为0"],
], widths=[12, 20, 78, 78],
      title=f"{ENTITY} · 附件04 年货节目标监控规则 NY-01~11",
      notes=["说明：所有判定使用未舍入全精度值；恰好触及边界按规则闭区间处理。"] )
wb.save(os.path.join(ATT, "附件04_目标监控规则.xlsx"))

# ---------- 附件05 判例 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "边界判例"
rows = []
for c in CASES:
    rows.append([c["code"], c["name"], c.get("observed", c.get("forecast", c.get("value"))),
                 c.get("denominator", c.get("budget", c.get("target_mix"))), c["value"], c["rule"], c["result"], c["rationale"]])
table(ws, 1, ["判例", "场景", "输入值", "分母/基准", "计算值", "适用规则", "判定", "理由"],
      rows, widths=[12, 28, 18, 18, 18, 68, 12, 64],
      title=f"{ENTITY} · 附件05 阈值与预算红线边界判例",
      notes=["说明：判例用于核对闭区间与严格大于；不得复制判例输入替代本题真实经营值。"])
wb.save(os.path.join(ATT, "附件05_阈值边界判例.xlsx"))

# ---------- deliverable：6 sheets，真实公式+缓存 ----------
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控结论总表"
summary_rows = [
    ["档期/截止", "2026-01-10~02-17 / 2026-01-31", f"已过{ELAPSED}天，剩余{REMAINING}天"],
    ["净GMV", (f"='KPI进度测算'!E4", SALES_ACTUAL), f"档期目标{SALES_TARGET:,.2f}；里程碑{SALES_MILESTONE:.6%}"],
    ["新客数", (f"='KPI进度测算'!E5", NEW_CUSTOMER_ACTUAL), f"档期目标{NEW_CUSTOMER_TARGET:,}；里程碑{NEW_MILESTONE:.6%}"],
    ["复购订单", (f"='KPI进度测算'!E6", REPEAT_ORDER_ACTUAL), f"档期目标{REPEAT_ORDER_TARGET:,}；里程碑{REPEAT_MILESTONE:.6%}"],
    ["复购率", (f"='KPI进度测算'!E11", REPEAT_RATE), "红色；低于8%红线"],
    ["营销费率", (f"='KPI进度测算'!E12", MARKETING_RATE), "红色；高于14%红线"],
    ["全档期预算预测", (f"='预算红线'!F9", FORECAST_SPEND), f"超总预算{FORECAST_OVER:,.2f}元"],
    ["红色结构偏离渠道数", (f'=COUNTIF(\'渠道进度与结构\'!K4:K8,"红色")', sum(c["mix_status"] == "红色" for c in CHANNELS)), f"抖音商城实际占比高于目标{CHANNELS[1]['mix_delta']*100:.6f}pct"],
]
table(ws, 1, ["监控项", "结果", "解释"], summary_rows, widths=[26, 42, 90],
      title=f"{ENTITY} · 2026年货节全渠道战役目标监控报告（截至2026-01-31）",
      notes=["总结：销售进度处于预警下沿，复购订单严重滞后；复购率与营销费率双红；抖音结构偏离与渠道预算超支需专项处置。"])
# 修正非金额行格式
for rr in (6, 7):
    ws.cell(row=rr, column=2).number_format = INT
for rr in (8, 9):
    ws.cell(row=rr, column=2).number_format = PCT6
ws.cell(row=10, column=2).number_format = CNY

ws = wb.create_sheet("KPI进度测算")
headers = ["KPI", "指标", "档期目标", "累计里程碑", "累计实际", "应达值", "进度率", "状态", "剩余量", "剩余达成压力", "口径"]
for ci, h in enumerate(headers, 1):
    put(ws, 3, ci, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · KPI累计进度（非自然日线性）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for i, k in enumerate(kpis, 4):
    vals = [k["code"], k["name"], k["target"], k["milestone"], k["actual"],
            (f"=C{i}*D{i}", k["expected"]), (f"=E{i}/F{i}", k["rate"]),
            (f'=IF(G{i}>=1.1,"超前",IF(G{i}>=0.95,"正常",IF(G{i}>=0.8,"预警","严重滞后")))', k["status"]),
            (f"=C{i}-E{i}", k["remaining"]), (f"=I{i}/(C{i}*(1-D{i}))", k["required_rate"]), k["kind"]]
    fmts = {3: CNY, 4: PCT6, 5: CNY, 6: CNY, 7: PCT6, 9: CNY, 10: PCT6}
    for ci, v in enumerate(vals, 1):
        put(ws, i, ci, v, fmt=fmts.get(ci))
# 合计仅针对不同单位KPI，不做跨单位求和；保留勾稽行
put(ws, 7, 1, "口径校验")
put(ws, 7, 2, "自然日进度（仅参照）")
put(ws, 7, 3, TOTAL_DAYS, fmt=INT)
put(ws, 7, 4, ELAPSED / TOTAL_DAYS, fmt=PCT6)
put(ws, 7, 5, "不得替代三类里程碑")
# 比率表从第10行表头起，数据11-12
for ci, h in enumerate(["KPI", "指标", "分子", "分母", "实际比率", "目标", "差异", "状态", "公式"], 1):
    put(ws, 10, ci, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(ratios, 11):
    vals = [r["code"], r["name"], r["numerator"], r["denominator"], (f"=C{i}/D{i}", r["actual"]),
            r["target"], (f"=E{i}-F{i}", r["gap"]),
            ((f'=IF(E{i}<0.08,"红色",IF(E{i}<0.09,"黄色","正常"))' if not r["lower_better"]
              else f'=IF(E{i}>0.14,"红色",IF(E{i}>0.13,"黄色","正常"))'), r["status"]), r["formula"]]
    fmts = {3: CNY, 4: CNY, 5: PCT6, 6: PCT6, 7: PCT6}
    for ci, v in enumerate(vals, 1):
        put(ws, i, ci, v, fmt=fmts.get(ci))
autowidth(ws, [12, 18, 18, 18, 18, 18, 16, 14, 18, 20, 22])
wrap_all(ws, 3)

ws = wb.create_sheet("渠道进度与结构")
headers = ["渠道", "档期目标", "累计实际", "应达值", "进度率", "进度状态", "目标占比", "实际占比", "结构偏离", "偏离pct", "结构状态", "剩余达成压力"]
for ci, h in enumerate(headers, 1):
    put(ws, 3, ci, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 渠道GMV进度与结构偏离（结构偏离单位为百分点）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for i, c in enumerate(CHANNELS, 4):
    vals = [c["name"], c["target"], c["actual"], (f"=B{i}*'KPI进度测算'!$D$4", c["expected"]),
            (f"=C{i}/D{i}", c["rate"]),
            (f'=IF(E{i}>=1.1,"超前",IF(E{i}>=0.95,"正常",IF(E{i}>=0.8,"预警","严重滞后")))', c["status"]),
            (f"=B{i}/SUM($B$4:$B$8)", c["target_mix"]), (f"=C{i}/SUM($C$4:$C$8)", c["actual_mix"]),
            (f"=H{i}-G{i}", c["mix_delta"]), (f"=I{i}*100", c["mix_delta"] * 100),
            (f'=IF(ABS(I{i})>=0.05,"红色",IF(ABS(I{i})>=0.03,"黄色","正常"))', c["mix_status"]),
            (f"=(B{i}-C{i})/(B{i}*(1-'KPI进度测算'!$D$4))", c["required_run_rate"])]
    fmts = {2: CNY, 3: CNY, 4: CNY, 5: PCT6, 7: PCT6, 8: PCT6, 9: PCT6, 10: NUM6, 12: PCT6}
    for ci, v in enumerate(vals, 1):
        put(ws, i, ci, v, fmt=fmts.get(ci))
put(ws, 9, 1, "合计/勾稽", bold=True)
for ci, val in {2: ("=SUM(B4:B8)", SALES_TARGET), 3: ("=SUM(C4:C8)", SALES_ACTUAL),
                4: ("=SUM(D4:D8)", SALES_TARGET * SALES_MILESTONE), 7: ("=SUM(G4:G8)", 1.0),
                8: ("=SUM(H4:H8)", 1.0), 9: ("=SUM(I4:I8)", 0.0)}.items():
    put(ws, 9, ci, val, fmt=PCT6 if ci >= 7 else CNY, bold=True)
put(ws, 11, 1, "目标勾稽差")
put(ws, 11, 2, ("=B9-'KPI进度测算'!C4", 0.0), fmt=CNY)
put(ws, 12, 1, "实际勾稽差")
put(ws, 12, 2, ("=C9-'KPI进度测算'!E4", 0.0), fmt=CNY)
autowidth(ws, [28, 18, 18, 18, 16, 14, 16, 16, 16, 16, 14, 20])
wrap_all(ws, 3)

ws = wb.create_sheet("预算红线")
headers = ["渠道", "档期预算", "实际承诺/实耗", "截止日计划消耗", "消耗进度", "全档期预测", "预测超预算", "预算状态"]
for ci, h in enumerate(headers, 1):
    put(ws, 3, ci, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 预算红线监控（预测归集严格大于预算才触发）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for i, c in enumerate(CHANNELS, 4):
    vals = [c["name"], c["budget"], c["spend"], (f"=ROUND(B{i}*53/70,2)", c["planned_spend"]),
            (f"=C{i}/D{i}", c["spend_progress"]), (f"=C{i}+B{i}-D{i}", c["forecast"]),
            (f"=F{i}-B{i}", c["forecast_over"]), (f'=IF(G{i}>0,"红线","正常")', c["spend_status"])]
    fmts = {2: CNY, 3: CNY, 4: CNY, 5: PCT6, 6: CNY, 7: CNY}
    for ci, v in enumerate(vals, 1):
        put(ws, i, ci, v, fmt=fmts.get(ci))
put(ws, 9, 1, "合计", bold=True)
for ci, val in {2: ("=SUM(B4:B8)", BUDGET_TOTAL), 3: ("=SUM(C4:C8)", BUDGET_ACTUAL),
                4: ("=SUM(D4:D8)", PLANNED_SPEND), 5: ("=C9/D9", SPEND_PROGRESS),
                6: ("=SUM(F4:F8)", FORECAST_SPEND), 7: ("=F9-B9", FORECAST_OVER),
                8: ('=IF(G9>0,"红线","正常")', "红线")}.items():
    put(ws, 9, ci, val, fmt=PCT6 if ci == 5 else (CNY if ci < 8 else None), bold=True)
put(ws, 11, 1, "预算勾稽差")
put(ws, 11, 2, ("=B9-1400000", 0.0), fmt=CNY)
put(ws, 12, 1, "预测勾稽差")
put(ws, 12, 2, ("=F9-SUM(F4:F8)", 0.0), fmt=CNY)
autowidth(ws, [28, 20, 22, 22, 18, 22, 22, 14])
wrap_all(ws, 3)

ws = wb.create_sheet("预警与行动")
alerts = [
    ["A0", "KPI-01 净GMV", kpis[0]["status"], f"进度率{kpis[0]['rate']:.6%}；剩余压力{kpis[0]['required_rate']:.6%}", "NY-01/05/06", "经营分析专员", "按日跟踪五渠道差额；02-02前形成追量分解"],
    ["A1", "KPI-03 复购订单", kpis[2]["status"], f"进度率{kpis[2]['rate']:.6%}；剩余压力{kpis[2]['required_rate']:.6%}", "NY-03/05/06", "复购运营经理", "02-03前上线老客券+周期补货提醒；02-08复核"],
    ["A2", "KPI-04 复购率", ratios[0]["status"], f"实际{REPEAT_RATE:.6%}，低于8%红线{(REPEAT_RATE_RED-REPEAT_RATE)*100:.6f}pct", "NY-07", "用户运营负责人", "按首购 cohort 排查妥投与第二单链路，02-05提交整改"],
    ["A3", "KPI-05 营销费率", ratios[1]["status"], f"实际{MARKETING_RATE:.6%}，高于14%红线{(MARKETING_RATE-MARKETING_RATE_RED)*100:.6f}pct", "NY-08", "投放负责人+FP&A", "冻结低效计划追加；02-02完成ROI重分配"],
    ["A4", "全档期预算预测", "红线", f"预测{FORECAST_SPEND:,.2f}，超预算{FORECAST_OVER:,.2f}", "NY-09", "FP&A专员", "02-02前压降抖音/Amazon承诺，释放预算≥超预算额"],
    ["A5", "抖音商城结构", CHANNELS[1]["mix_status"], f"实际占比{CHANNELS[1]['actual_mix']:.6%}，偏离{CHANNELS[1]['mix_delta']*100:.6f}pct", "NY-10", "渠道运营经理", "评估增量质量与退货；不因GMV超前自动追加"],
    ["A6", "TikTok Shop US", CHANNELS[3]["status"], f"进度率{CHANNELS[3]['rate']:.6%}；剩余压力{CHANNELS[3]['required_run_rate']:.6%}", "NY-05/06", "海外投放负责人", "02-04前排查素材疲劳与达人排期，提交追量方案"],
    ["A7", "天猫国际+京东国际", CHANNELS[0]["status"], f"进度率{CHANNELS[0]['rate']:.6%}；结构偏离{CHANNELS[0]['mix_delta']*100:.6f}pct", "NY-05/10", "国内渠道经理", "补齐礼盒组合与会员召回；02-06复测"],
    ["A8", "Shopify 独立站", CHANNELS[4]["status"], f"进度率{CHANNELS[4]['rate']:.6%}，接近95%正常线；剩余压力{CHANNELS[4]['required_run_rate']:.6%}", "NY-05/06", "独立站运营经理", "02-04前排查结账流失与邮件召回；未回正常线则追加资源评审"],
]
table(ws, 1, ["编号", "对象", "级别", "证据", "规则", "责任角色", "动作/截止"], alerts,
      widths=[10, 24, 14, 66, 16, 24, 76],
      title=f"{ENTITY} · 预警清单与行动跟踪",
      notes=["说明：正常项不进入预警清单；所有级别使用附件04全精度判定，责任人须在经营复盘会上确认到人。"])

ws = wb.create_sheet("判例与勾稽")
case_rows = []
for c in CASES:
    case_rows.append([c["code"], c["name"], c["value"], c["rule"], c["result"], c["rationale"]])
table(ws, 1, ["判例", "场景", "计算值", "规则", "判定", "理由"], case_rows,
      widths=[12, 30, 20, 76, 14, 70],
      title=f"{ENTITY} · 阈值边界判例复核",
      notes=["说明：CASE-02 营销费率恰好14%为黄色而非红色；CASE-03 +5pct为红色；CASE-04 预测等于预算不触红线。"])
# 勾稽小表，表头第12行，数据13-17
for ci, h in enumerate(["勾稽项", "左侧", "右侧", "差额", "结论"], 1):
    put(ws, 12, ci, h, bold=True, fill=HDR_FILL)
checks = [
    ("渠道目标=KPI目标", "='渠道进度与结构'!B9", SALES_TARGET, "='KPI进度测算'!C4", SALES_TARGET),
    ("渠道实际=KPI实际", "='渠道进度与结构'!C9", SALES_ACTUAL, "='KPI进度测算'!E4", SALES_ACTUAL),
    ("渠道预算=总预算", "='预算红线'!B9", BUDGET_TOTAL, "=1400000", BUDGET_TOTAL),
    ("渠道预测=总预测", "='预算红线'!F9", FORECAST_SPEND, "='预算红线'!C9+'预算红线'!B9-'预算红线'!D9", FORECAST_SPEND),
]
for i, (name, lf, lv, rf, rv) in enumerate(checks, 13):
    put(ws, i, 1, name)
    put(ws, i, 2, (lf, lv), fmt=CNY)
    put(ws, i, 3, (rf, rv), fmt=CNY)
    put(ws, i, 4, (f"=B{i}-C{i}", 0.0), fmt=CNY)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.000001,"通过","失败")', "通过"))
# 无外部链接，不创建附件基准sheet
autowidth(ws, [24, 30, 20, 76, 14, 70])
wrap_all(ws, 1)

deliverable_name = "2026年货节全渠道战役目标监控报告.xlsx"
formula_cell_count = len(FORMULA_CACHE)
save_with_cache(wb, os.path.join(DEL, deliverable_name))

# ---------- stats.json：所有 rubric/golden 数字来源 ----------
stats = dict(
    tid=TID, entity=ENTITY, company=COMPANY, currency="CNY",
    window=dict(start=START.isoformat(), end=END.isoformat(), cutoff=CUTOFF.isoformat(),
                total_days=TOTAL_DAYS, elapsed_days=ELAPSED, remaining_days=REMAINING,
                natural_day_progress=ELAPSED / TOTAL_DAYS),
    phases=[dict(name=p[0], start=p[1], end=p[2], days=days_of(p), sales_weight=p[3],
                 new_weight=p[4], budget_weight=p[5], elapsed_days=overlap_days(p),
                 elapsed_fraction=overlap_days(p) / days_of(p)) for p in PHASES],
    milestones=dict(sales_weight_total=SALES_WEIGHT_TOTAL, sales=SALES_MILESTONE,
                    new_customer=NEW_MILESTONE, repeat_order=REPEAT_MILESTONE,
                    repeat_lag_days=REPEAT_LAG_DAYS, repeat_shifted_start=shifted_start.isoformat(),
                    spend=SPEND_MILESTONE),
    kpis=kpis, ratios=ratios,
    channels=CHANNELS,
    budget=dict(total=BUDGET_TOTAL, actual=BUDGET_ACTUAL, planned=PLANNED_SPEND,
                progress=SPEND_PROGRESS, forecast=FORECAST_SPEND, over=FORECAST_OVER,
                redline_channels=[c["name"] for c in CHANNELS if c["spend_status"] == "红线"]),
    rules=dict(repeat_rate_target=REPEAT_RATE_TARGET, repeat_rate_yellow=REPEAT_RATE_YELLOW,
               repeat_rate_red=REPEAT_RATE_RED, marketing_rate_target=MARKETING_RATE_TARGET,
               marketing_rate_yellow=MARKETING_RATE_YELLOW, marketing_rate_red=MARKETING_RATE_RED,
               mix_watch=MIX_WATCH, mix_red=MIX_RED),
    cases=CASES,
    validation=dict(
        channel_target_sum=sum(c["target"] for c in CHANNELS), channel_actual_sum=sum(c["actual"] for c in CHANNELS),
        channel_budget_sum=sum(c["budget"] for c in CHANNELS), channel_spend_sum=sum(c["spend"] for c in CHANNELS),
        channel_forecast_sum=sum(c["forecast"] for c in CHANNELS),
        target_mix_sum=sum(c["target_mix"] for c in CHANNELS), actual_mix_sum=sum(c["actual_mix"] for c in CHANNELS),
        sales_target_recon=sum(c["target"] for c in CHANNELS) - SALES_TARGET,
        sales_actual_recon=sum(c["actual"] for c in CHANNELS) - SALES_ACTUAL,
        budget_recon=sum(c["budget"] for c in CHANNELS) - BUDGET_TOTAL,
        spend_recon=sum(c["spend"] for c in CHANNELS) - BUDGET_ACTUAL,
        forecast_recon=sum(c["forecast"] for c in CHANNELS) - FORECAST_SPEND,
        target_mix_recon=sum(c["target_mix"] for c in CHANNELS) - 1.0,
        actual_mix_recon=sum(c["actual_mix"] for c in CHANNELS) - 1.0,
    ),
    deliverable=dict(file=deliverable_name, formula_cells=formula_cell_count,
                     cached_formula_cells=formula_cell_count, sheets=6),
)
# 缓存在写盘时清空，计数已在清空前保存
for key in ("sales_target_recon", "sales_actual_recon", "budget_recon", "spend_recon", "forecast_recon", "target_mix_recon", "actual_mix_recon"):
    assert abs(stats["validation"][key]) < 1e-8, key
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

# ---------- spec.json（rubrics 全部引用 stats 实算） ----------
def pct(x):
    return f"{x:.6%}"


def money(x):
    return f"{x:,.2f}"


k0, k1, k2 = kpis
r0, r1 = ratios
b = stats["budget"]
rubrics = [
    ["战役累计进度口径正确",
     f"净GMV按销售日权重里程碑{pct(k0['milestone'])}、新客按阶段里程碑{pct(k1['milestone'])}、复购订单按后移{REPEAT_LAG_DAYS}天的销售权重里程碑{pct(k2['milestone'])}；不得使用自然日22/39={pct(ELAPSED/TOTAL_DAYS)}",
     "三类KPI的进度分母不同，战役大促节奏与复购滞后决定各自应达值",
     "附件01阶段与进度基准、附件04 NY-01~03",
     f"三里程碑分别为{pct(k0['milestone'])}/{pct(k1['milestone'])}/{pct(k2['milestone'])}（容差±0.000001）",
     "允许展示权重明细或直接引用里程碑，但不得用自然日线性替代",
     "把22/39同时套到销售/新客/复购——忽略战役节奏与复购滞后"],
    ["时间进度类KPI计算与分级正确",
     f"净GMV实际{money(k0['actual'])}、应达{money(k0['expected'])}、进度{pct(k0['rate'])}→{k0['status']}；新客{k1['actual']}、应达{money(k1['expected'])}、进度{pct(k1['rate'])}→{k1['status']}；复购订单{k2['actual']}、应达{money(k2['expected'])}、进度{pct(k2['rate'])}→{k2['status']}",
     "进度率=累计实际÷应达；95%/80%/110%边界决定四档状态",
     "附件02经营实际、附件04 NY-04/05、deliverables KPI进度测算",
     "三项进度率与状态全部正确（容差±0.000001）；复购订单必须判严重滞后",
     "允许目标达成率另列，但不得冒充里程碑进度率",
     "复购订单用2050/9200=22.28%作为进度率——分母错误"],
    ["比率类指标方向与阈值正确",
     f"复购率={REPEAT_BUYERS}/{DELIVERED_BUYERS}={pct(r0['actual'])}，目标≥10%，<8%→{r0['status']}；营销费率={BUDGET_ACTUAL:,.0f}/{SALES_ACTUAL:,.0f}={pct(r1['actual'])}，目标≤12%，>14%→{r1['status']}",
     "复购率越低越差、营销费率越高越差；比率类不按时间进度折算",
     "附件02新客与复购实际、附件04 NY-07/08",
     f"复购率差异{r0['gap']*100:.6f}pct；营销费率差异{r1['gap']*100:.6f}pct；两项均红色",
     "允许用未达标/超标描述，但须对应红色级别",
     "把营销费率14%恰好值判红——严格大于边界误用"],
    ["渠道进度与合计勾稽正确",
     "五渠道进度率为：" + "；".join(f"{c['name']}{pct(c['rate'])}→{c['status']}" for c in CHANNELS) +
     f"；目标合计{money(SALES_TARGET)}、实际合计{money(SALES_ACTUAL)}，与KPI-01差额均为0",
     "渠道进度与公司同口径；先闭合再解释偏差",
     "附件02渠道销售实际、附件04 NY-04/05/11",
     "五渠道进度/状态正确（容差±0.000001）；目标与实际勾稽差均为0.00",
     "允许渠道顺序不同，但五渠道不可缺失",
     "TikTok严重滞后漏判，或渠道合计与公司GMV不核对"],
    ["剩余达成压力与补量要求",
     "；".join(f"{k['name']}{pct(k['required_rate'])}" for k in kpis) +
     f"；TikTok剩余压力{pct(CHANNELS[3]['required_run_rate'])}",
     "剩余压力=(目标-实际)÷[目标×(1-里程碑)]，>100%表示需高于基准节奏",
     "附件04 NY-06、deliverables KPI进度测算/渠道进度与结构",
     "三项与TikTok压力值正确（容差±0.000001），并指出复购订单与TikTok为优先补量对象",
     "允许只对异常渠道详述压力，但三项公司KPI压力须齐全",
     "用剩余量÷整档期目标作为压力——漏乘剩余时间基准"],
    ["渠道结构偏离判例正确",
     "；".join(f"{c['name']}目标占比{pct(c['target_mix'])}/实际占比{pct(c['actual_mix'])}/偏离{c['mix_delta']*100:.6f}pct→{c['mix_status']}" for c in CHANNELS),
     "结构偏离是实际占比减目标占比，阈值3pct/5pct；占比合计须为100%",
     "附件04 NY-10/11、deliverables 渠道进度与结构",
     f"抖音商城偏离{CHANNELS[1]['mix_delta']*100:.6f}pct为唯一红色；目标/实际占比合计均为100.000000%",
     "允许用pp标注百分点，但不得把5pct写成5%相对变化",
     "把抖音6.9pct偏离说成6.9%相对增幅——单位混淆"],
    ["预算红线与预测归集正确",
     f"截止日计划消耗{money(PLANNED_SPEND)}，实际{BUDGET_ACTUAL:,.2f}，消耗进度{pct(SPEND_PROGRESS)}；全档期预测{money(FORECAST_SPEND)}，超总预算{money(FORECAST_OVER)}；超支渠道：" + "、".join(b["redline_channels"]),
     "预算红线按全档期预测而非截止日实际消耗；预测严格大于预算才触发",
     "附件03预算执行与归集、附件04 NY-09、deliverables 预算红线",
     f"总预测{money(FORECAST_SPEND)}、超支{money(FORECAST_OVER)}；抖音预测超{CHANNELS[1]['forecast_over']:,.2f}、Amazon超{CHANNELS[2]['forecast_over']:,.2f}",
     "允许把未消耗预算定义为剩余承诺空间，但必须说明预测公式",
     f"用实际{BUDGET_ACTUAL:,.0f}<预算{BUDGET_TOTAL:,.0f}判定预算安全——忽略全档期预测超支"],
    ["预警清单与行动闭环完整",
     f"至少覆盖净GMV{k0['status']}、复购订单{k2['status']}、复购率{r0['status']}、营销费率{r1['status']}、总预算红线、抖音结构红色、TikTok{CHANNELS[3]['status']}、天猫{CHANNELS[0]['status']}、独立站{CHANNELS[4]['status']}；每条含规则编号、责任角色与截止日",
     "预警清单是监控报告的行动入口，不可只罗列正常指标",
     "附件04 NY-05~10、deliverables 预警与行动",
     "9项非正常/风险对象全部入清单；预算压降额至少覆盖预测超预算额",
     "允许合并同源预警，但对象、级别、规则、责任与时限不可缺",
     "只给结论不给责任和截止日——无法闭环"],
    ["数据闭合与边界判例复核",
     f"渠道目标/实际/预算/实耗/预测勾稽差均为0；目标与实际占比合计均为100%；CASE-01恰好9%为黄色、CASE-02恰好14%为黄色、CASE-03恰好+5pct为红色、CASE-04预测等于预算为正常",
     "边界判定必须使用未舍入值；百分点、百分比与严格大于/闭区间不可混用",
     "附件05阈值边界判例、deliverables 判例与勾稽",
     "四项判例与七项勾稽差全部正确（金额差容差0.000001）",
     "允许换用等价边界表达式，但判定方向须一致",
     "把恰好14%判红或恰好+5pct判黄——边界错误"],
    ["交付物结构与洞察（加分项）",
     f"报告含监控结论/KPI进度/渠道进度与结构/预算红线/预警行动/判例勾稽六表，含真实公式；除罗列数字外，指出复购订单进度{pct(k2['rate'])}与复购率{pct(r0['actual'])}双低、营销费率{pct(r1['actual'])}超红线、抖音GMV超前但结构红色，避免以规模替代质量",
     "完整审计链与质量洞察体现经营监控价值，而非单纯描述",
     "deliverables/2026年货节全渠道战役目标监控报告.xlsx",
     "六类信息齐全；公式缓存可回读；至少两项跨指标质量洞察",
     "允许sheet命名或顺序不同，但六类信息不可缺",
     "只有数字没有规则引用、勾稽和行动——不可审计"],
]

spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="监控经营目标进度", industry="零售电商",
    meta_hit=True, skill_desc=SKILL_DESC, roles=ROLES,
    ability_options=ABILITY, ability_pick=[0, 1, 2, 3, 4],
    qualification="8年母婴电商全渠道经营管理与FP&A经验，主导过年货节、黑五等多波段战役的目标分解、累计进度监控、预算承诺管控与经营复盘；熟悉销售日权重里程碑、阶段获客曲线、履约复购滞后、比率类指标双向阈值、渠道结构偏离和预算预测归集；能够基于分渠道数据自下而上闭合GMV/新客/复购/预算，识别规模与质量背离并输出带规则编号、责任角色和截止日的监控报告",
    prompt=f"你是{ENTITY}经营目标与绩效复盘团队的经营分析专员。请以2026-01-31累计实际，监控2026-01-10至2026-02-17年货节全渠道战役目标，输出《2026年货节全渠道战役目标监控报告》，供经营复盘会使用。\n\n现提供战役目标与进度基准（附件01）、经营实际与KPI口径（附件02）、预算执行与归集（附件03）、目标监控规则NY-01~11（附件04）、阈值边界判例（附件05）。\n\n请完成：①按NY-01~03分别建立销售/新客/复购订单累计里程碑，计算应达、进度率、状态与剩余达成压力；②按NY-07/08判定复购率与营销费率；③拆解五渠道GMV进度、目标/实际结构占比与偏离等级；④按NY-09计算全档期预算预测并识别总预算与渠道预算红线；⑤输出含规则编号、责任角色、截止日的预警与行动清单；⑥复核渠道加总、预算加总、占比合计与附件05边界判例。不得用自然日22/39替代三类里程碑，不得虚构数据。",
    attach_list="附件01_战役目标与进度基准.xlsx；附件02_经营实际与KPI口径.xlsx；附件03_预算执行与归集.xlsx；附件04_目标监控规则.xlsx；附件05_阈值边界判例.xlsx（5份）",
    long_attach1="本题需要5份附件：附件01给出39天战役档期、三KPI目标与销售/新客/复购各自不同的累计里程碑；附件02给出截至01-31的五渠道GMV、新客、复购订单、复购率分子分母和营销实耗；附件03给出渠道预算、截止日计划消耗与全档期预测归集；附件04固化NY-01~11的进度、比率、预算红线和结构偏离规则；附件05提供恰好9%、恰好14%、恰好+5pct、预算预测等于预算四类边界判例。缺任一附件，进度基准、预警方向或红线判定均不可唯一复算。",
    steps=[
        f"建立战役基线：档期{TOTAL_DAYS}天、已过{ELAPSED}天、剩余{REMAINING}天；自然日进度{pct(ELAPSED/TOTAL_DAYS)}仅作参照。销售里程碑{pct(k0['milestone'])}、新客里程碑{pct(k1['milestone'])}、复购订单后移{REPEAT_LAG_DAYS}天后的里程碑{pct(k2['milestone'])}。",
        f"时间进度类：净GMV应达{money(k0['expected'])}、进度{pct(k0['rate'])}→{k0['status']}；新客应达{money(k1['expected'])}、进度{pct(k1['rate'])}→{k1['status']}；复购订单应达{money(k2['expected'])}、进度{pct(k2['rate'])}→{k2['status']}。",
        f"比率类：复购率{pct(r0['actual'])}→{r0['status']}；营销费率{pct(r1['actual'])}→{r1['status']}；差异分别为{r0['gap']*100:.6f}pct与{r1['gap']*100:.6f}pct。",
        "渠道进度与结构：" + "；".join(f"{c['name']}{pct(c['rate'])}/{c['status']}，结构偏离{c['mix_delta']*100:.6f}pct/{c['mix_status']}" for c in CHANNELS) + "。",
        f"预算红线：计划消耗{money(PLANNED_SPEND)}、实际{BUDGET_ACTUAL:,.2f}、消耗进度{pct(SPEND_PROGRESS)}；预测{money(FORECAST_SPEND)}、超总预算{money(FORECAST_OVER)}；抖音与Amazon渠道预测超支。",
        "输出9项预警行动：净GMV预警、复购订单严重滞后、复购率红、营销费率红、总预算红线、抖音结构红、TikTok严重滞后、天猫预警、独立站预警；逐项引用NY规则并落责任角色与截止日。",
        "复核渠道目标/实际/预算/实耗/预测差额均为0、目标与实际占比各为100%，并按附件05判定四个边界判例；形成六表监控报告。",
    ],
    golden=(f"《2026年货节全渠道战役目标监控报告》（截止2026-01-31；档期2026-01-10~02-17；CNY；规则NY-01~11）\n\n"
            f"一、进度基准\n档期{TOTAL_DAYS}天，已过{ELAPSED}天、剩余{REMAINING}天；自然日进度{pct(ELAPSED/TOTAL_DAYS)}仅参照。销售日权重里程碑{pct(k0['milestone'])}，新客阶段里程碑{pct(k1['milestone'])}，复购订单曲线后移{REPEAT_LAG_DAYS}天后的里程碑{pct(k2['milestone'])}。\n\n"
            f"二、公司KPI\n净GMV：目标{money(k0['target'])}，应达{money(k0['expected'])}，实际{money(k0['actual'])}，进度{pct(k0['rate'])}→{k0['status']}，剩余压力{pct(k0['required_rate'])}。\n"
            f"新客：目标{k1['target']:,}，应达{money(k1['expected'])}，实际{k1['actual']:,}，进度{pct(k1['rate'])}→{k1['status']}，剩余压力{pct(k1['required_rate'])}。\n"
            f"复购订单：目标{k2['target']:,}，应达{money(k2['expected'])}，实际{k2['actual']:,}，进度{pct(k2['rate'])}→{k2['status']}，剩余压力{pct(k2['required_rate'])}。\n"
            f"复购率={REPEAT_BUYERS}/{DELIVERED_BUYERS}={pct(r0['actual'])}，低于8%红线→红色；营销费率={BUDGET_ACTUAL:,.0f}/{SALES_ACTUAL:,.0f}={pct(r1['actual'])}，高于14%红线→红色。\n\n"
            "三、渠道进度与结构\n" + "\n".join(
                f"{c['name']}：目标{money(c['target'])}，实际{money(c['actual'])}，进度{pct(c['rate'])}→{c['status']}；目标占比{pct(c['target_mix'])}，实际占比{pct(c['actual_mix'])}，偏离{c['mix_delta']*100:.6f}pct→{c['mix_status']}；剩余压力{pct(c['required_run_rate'])}。" for c in CHANNELS) +
            f"\n渠道目标合计{money(SALES_TARGET)}、实际合计{money(SALES_ACTUAL)}，与KPI-01勾稽差均为0。\n\n"
            f"四、预算红线\n截止日计划消耗{money(PLANNED_SPEND)}，实际承诺/实耗{BUDGET_ACTUAL:,.2f}，消耗进度{pct(SPEND_PROGRESS)}。全档期预测={BUDGET_ACTUAL:,.2f}+({BUDGET_TOTAL:,.2f}-{PLANNED_SPEND:,.2f})={money(FORECAST_SPEND)}，超总预算{money(FORECAST_OVER)}→红线。\n" +
            "\n".join(f"{c['name']}：预测{money(c['forecast'])}，超渠道预算{money(c['forecast_over'])}→{c['spend_status']}。" for c in CHANNELS) +
            "\n\n五、预警与行动\nA0净GMV预警：经营分析专员按日跟踪五渠道差额，02-02前形成追量分解；A1复购订单严重滞后：复购运营经理02-03前上线老客券与周期补货提醒；A2复购率红色：用户运营负责人02-05前按首购cohort排查妥投与第二单链路；A3营销费率红色：投放负责人+FP&A 02-02前冻结低效计划；A4预算红线：FP&A 02-02前压降抖音/Amazon承诺，释放预算不少于预测超支额；A5抖音结构红色：渠道运营经理评估增量质量与退货，不因GMV超前自动追加；A6 TikTok严重滞后：海外投放负责人02-04前排查素材疲劳与达人排期；A7天猫预警：国内渠道经理02-06前补齐礼盒组合与会员召回；A8独立站预警：独立站运营经理02-04前排查结账流失与邮件召回，未回正常线则追加资源评审。\n\n"
            "六、边界与勾稽\nCASE-01复购率恰好9%为黄色；CASE-02营销费率恰好14%为黄色（严格大于才红）；CASE-03结构偏离恰好+5pct为红色；CASE-04预测等于预算为正常。渠道目标/实际/预算/实耗/预测勾稽差均为0，目标/实际占比合计均为100.000000%。\n\n"
            "七、经营判断\n复购订单与复购率双低说明规模增长尚未沉淀为留存；营销费率与预算预测双红说明放量质量承压；抖音GMV进度超前但结构红色，应优先整改增量质量而非继续追加；TikTok进度严重滞后需单独追量，天猫处于预警下沿需跟踪礼盒与会员召回。"),
    deliverable=f"{deliverable_name}（deliverables/，含监控结论总表/KPI进度测算/渠道进度与结构/预算红线/预警与行动/判例与勾稽六表，真实公式含OOXML缓存）",
    long_attach2="交付物《2026年货节全渠道战役目标监控报告》含监控结论、KPI进度、渠道进度与结构、预算红线、预警行动、判例勾稽六表；三类KPI里程碑、比率方向、预算预测与结构偏离均有附件证据和规则编号，公式可回读复算，是经营复盘会直接使用的监控底稿。",
    rubrics=rubrics, online=False, difficulty="high",
)
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w"), ensure_ascii=False, indent=1)

# ---------- TASK.md 与 docs 档案 ----------
task = f"""---
title: 监控经营目标进度 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 监控经营目标进度 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {spec['s2']} |
| 三级Skill | {spec['s3']} |
| 对应岗位 | {ROLES} |
| 状态 | 待领取 |
| 能力选择 | {ABILITY} [5/5] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 提示词 | 约480字 |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 2026年货节全渠道战役：以2026-01-31累计实际监控2026-01-10至2026-02-17档期目标。销售按日权重、新客按阶段里程碑、复购订单按12天滞后曲线，加入复购率/营销费率、预算预测红线、渠道结构偏离与边界判例。全部CNY口径。

## 与参考包及姊妹题区隔

- 参考包 `answers/7705056979547459328/`：2025 Q4首个完整自然月，USD，公司6指标+6渠道，自然日31/92线性进度与Q3对照。本题为2026年货节39天跨月战役、CNY、五渠道，三KPI各自非线性累计里程碑，增加预算预测红线与结构偏离，不复制其任何场景数值。
- 姊妹题 T2 `7709037538740588329`：欧洲季度目标，EUR本位币、Amazon DE/UK与独立站、营业日加权时间进度与汇率折算。本题为CNY年货节战役累计进度，无营业日/汇率折算，核心判例为预算红线与渠道结构偏离。
- 参考包仅用于meta与规则设计；未创建或模仿 `attempt_input/`。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字复制自 `tmp/wave52_brief.md`；旧格式后缀已剥离，`ability_pick=[0,1,2,3,4]`，构建后能力串为 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 档期39天、已过22天、剩余17天；自然日进度{pct(ELAPSED/TOTAL_DAYS)}仅参照。
- 销售/新客/复购订单里程碑：{pct(k0['milestone'])} / {pct(k1['milestone'])} / {pct(k2['milestone'])}。
- KPI进度：净GMV {pct(k0['rate'])}→{k0['status']}；新客{pct(k1['rate'])}→{k1['status']}；复购订单{pct(k2['rate'])}→{k2['status']}。
- 复购率{pct(r0['actual'])}→{r0['status']}；营销费率{pct(r1['actual'])}→{r1['status']}。
- 预算预测{money(FORECAST_SPEND)}，超总预算{money(FORECAST_OVER)}；抖音/Amazon渠道预测超支。
- 渠道目标/实际/预算/实耗/预测勾稽差均为0；目标/实际占比合计均为100%。

## 产物清单

- `attachments/`（5）：附件01_战役目标与进度基准.xlsx、附件02_经营实际与KPI口径.xlsx、附件03_预算执行与归集.xlsx、附件04_目标监控规则.xlsx、附件05_阈值边界判例.xlsx
- `deliverables/`（1）：{deliverable_name}（6表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
"""
open(os.path.join(PKG, "TASK.md"), "w").write(task)

channel_summary = "；".join(f"{c['name']}进度{pct(c['rate'])}/{c['status']}、结构偏离{c['mix_delta']*100:.6f}pct/{c['mix_status']}" for c in CHANNELS)
doc = f"""---
title: 监控经营目标进度 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 监控经营目标进度

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | {spec['s2']} |
| 三级Skill | {spec['s3']} |
| 对应岗位 | {ROLES} |
| 场景 | {ENTITY} 2026年货节全渠道战役；2026-01-31累计监控2026-01-10~02-17档期；CNY；销售/新客/复购订单三KPI、复购率/营销费率、五渠道进度与结构、预算预测红线、四类边界判例 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 完成验证） |

## 作答配置

- 能力选择：{ABILITY}（ability_pick=[0,1,2,3,4]；构建后 [5/5]）
- meta_hit=true：skill_desc/roles/ability_options逐字复制自brief；ability旧格式 `[5/6]` 后缀已剥离。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 索引核对。
- 难度：高；联网：否；联网时限：否
- Rubric：10组×7字段，第10组加分项；全部数值由 `tmp/gen_data.py` 实算并写入 `tmp/stats.json` 后生成。

## 关键数字（tmp/stats.json 自洽）

- 进度基准：档期{TOTAL_DAYS}天、已过{ELAPSED}天、剩余{REMAINING}天；销售里程碑{pct(k0['milestone'])}、新客{pct(k1['milestone'])}、复购订单{pct(k2['milestone'])}；自然日{pct(ELAPSED/TOTAL_DAYS)}仅参照。
- 净GMV：目标{money(k0['target'])}、应达{money(k0['expected'])}、实际{money(k0['actual'])}、进度{pct(k0['rate'])}→{k0['status']}、剩余压力{pct(k0['required_rate'])}。
- 新客：目标{k1['target']:,}、应达{money(k1['expected'])}、实际{k1['actual']:,}、进度{pct(k1['rate'])}→{k1['status']}、剩余压力{pct(k1['required_rate'])}。
- 复购订单：目标{k2['target']:,}、应达{money(k2['expected'])}、实际{k2['actual']:,}、进度{pct(k2['rate'])}→{k2['status']}、剩余压力{pct(k2['required_rate'])}。
- 比率：复购率{pct(r0['actual'])}→{r0['status']}；营销费率{pct(r1['actual'])}→{r1['status']}。
- 渠道：{channel_summary}。
- 预算：截止日计划{money(PLANNED_SPEND)}、实际{BUDGET_ACTUAL:,.2f}、消耗进度{pct(SPEND_PROGRESS)}；全档期预测{money(FORECAST_SPEND)}、超总预算{money(FORECAST_OVER)}；超支渠道：抖音商城{CHANNELS[1]['forecast_over']:,.2f}、Amazon US{CHANNELS[2]['forecast_over']:,.2f}。
- 勾稽：渠道目标/实际/预算/实耗/预测差额均为0；目标/实际占比合计均为100.000000%；四个边界判例均按全精度闭区间/严格大于判定。

## 与参考包及姊妹题差异（防换皮）

- 参考包 `answers/7705056979547459328/`：2025 Q4首个完整自然月（2025-10）、USD、92天季度线性31/92、公司6指标+6渠道GMV、Q3历史对照。本题：2026年货节39天跨月战役、CNY、五渠道，销售日权重+新客阶段+复购滞后三套累计里程碑，预算预测红线与渠道结构偏离为核心判例。期间、对象、渠道、币种、进度口径、判例类型、数值均不同。
- 姊妹题 T2 `7709037538740588329`：欧洲季度目标中期监控、EUR本位币、Amazon DE/UK+独立站、营业日加权进度+汇率折算+两次阈值跨界。本题：中国年货节全渠道战役累计监控、CNY、不做营业日或汇率折算，以预算红线+渠道结构偏离为核心。
- 参考包仅用于meta与规则设计，未复制场景数值；未创建 `attempt_input/`。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_战役目标与进度基准.xlsx；附件02_经营实际与KPI口径.xlsx；附件03_预算执行与归集.xlsx；附件04_目标监控规则.xlsx；附件05_阈值边界判例.xlsx |
| `deliverables/` | 2026年货节全渠道战役目标监控报告.xlsx（监控结论总表/KPI进度测算/渠道进度与结构/预算红线/预警与行动/判例与勾稽六表，真实公式+OOXML缓存） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js（恰7文件） |

## 豆包实验记录

- 状态：未实测（答案包已生成，待领取后按提交流程实测回填）。
"""
open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w").write(doc)

print("milestones", SALES_MILESTONE, NEW_MILESTONE, REPEAT_MILESTONE)
print("KPI rates", [(k["name"], k["rate"], k["status"]) for k in kpis])
print("ratios", [(r["name"], r["actual"], r["status"]) for r in ratios])
print("budget forecast", FORECAST_SPEND, "over", FORECAST_OVER)
print("files", sorted(os.listdir(ATT)), sorted(os.listdir(DEL)))
print("formula cells", stats["deliverable"]["formula_cells"])
