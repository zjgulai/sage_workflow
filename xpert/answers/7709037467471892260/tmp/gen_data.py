#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467471892260 经营目标与绩效复盘工作流 > 分配部门经营指标（P2）
场景：2027Q2 季度渠道目标向 Amazon/TikTok/独立站团队纵向分解。
GMV→订单→新客→复购漏斗；季节系数 0.90/1.00/1.10；六月团队峰值容量与弹性产能约束。
所有派生数字由本脚本自下而上实算；产出 5 附件、1 交付物、stats.json 与 spec.json。
"""
import ast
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
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467471892260"
ENTITY = "棉朵BloomBaby"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============================================================
# 一、原始输入与自下而上实算
# ============================================================
QUARTER = "2027Q2"
MONTHS = ["2027-04", "2027-05", "2027-06"]
MONTH_NAMES = ["4月", "5月", "6月"]
SEASON_COEFF = [0.90, 1.00, 1.10]
WORK_DAYS = [26, 28, 26]
COEFF_SUM = sum(SEASON_COEFF)
SEASON_WEIGHT = [x / COEFF_SUM for x in SEASON_COEFF]

CHANNELS = ["Amazon", "TikTok", "独立站"]
CHANNEL_FULL = {"Amazon": "Amazon团队", "TikTok": "TikTok团队", "独立站": "独立站团队"}
OWNERS = {"Amazon": "亚马逊运营经理", "TikTok": "TikTok运营经理", "独立站": "独立站增长经理"}
AOV = {"Amazon": 260.0, "TikTok": 220.0, "独立站": 340.0}
Q_ORDERS = {"Amazon": 58800, "TikTok": 43200, "独立站": 22800}
NEW_ORDER_SHARE = {"Amazon": 0.28, "TikTok": 0.45, "独立站": 0.25}
REPEAT_FREQ = {"Amazon": 1.40, "TikTok": 1.50, "独立站": 1.80}
BASE_ORDERS_PER_DAY = {"Amazon": 750, "TikTok": 520, "独立站": 300}
FLEX_ORDERS_PER_DAY = {"Amazon": 90, "TikTok": 100, "独立站": 30}
FLEX_COST_PER_ORDER = {"Amazon": 1.80, "TikTok": 1.50, "独立站": 2.20}
FLEX_MONTH_INDEX = 2

channels = {}
for ch in CHANNELS:
    gmv = Q_ORDERS[ch] * AOV[ch]
    new_orders = int(round(Q_ORDERS[ch] * NEW_ORDER_SHARE[ch]))
    repeat_orders = Q_ORDERS[ch] - new_orders
    repeat_customers = int(round(repeat_orders / REPEAT_FREQ[ch]))
    assert math.isclose(repeat_customers * REPEAT_FREQ[ch], repeat_orders, abs_tol=1e-9)
    monthly_orders = []
    for i, w in enumerate(SEASON_WEIGHT):
        raw = Q_ORDERS[ch] * w
        val = int(round(raw))
        assert math.isclose(val, raw, abs_tol=1e-9), (ch, i, raw)
        monthly_orders.append(val)
    assert sum(monthly_orders) == Q_ORDERS[ch]
    monthly_gmv = [monthly_orders[i] * AOV[ch] for i in range(3)]
    assert math.isclose(sum(monthly_gmv), gmv, abs_tol=1e-6)
    cap_rows = []
    for i in range(3):
        base_cap = BASE_ORDERS_PER_DAY[ch] * WORK_DAYS[i]
        flex_daily = FLEX_ORDERS_PER_DAY[ch] if i == FLEX_MONTH_INDEX else 0
        approved_flex = flex_daily * WORK_DAYS[i]
        effective_cap = base_cap + approved_flex
        required_flex = max(monthly_orders[i] - base_cap, 0)
        headroom = effective_cap - monthly_orders[i]
        utilization = monthly_orders[i] / effective_cap
        flex_use = required_flex / approved_flex if approved_flex else 0.0
        flex_cost = approved_flex * FLEX_COST_PER_ORDER[ch]
        assert headroom >= 0
        cap_rows.append(dict(month=MONTHS[i], days=WORK_DAYS[i], target=monthly_orders[i],
                             base_daily=BASE_ORDERS_PER_DAY[ch], base_cap=base_cap,
                             flex_daily=flex_daily, approved_flex=approved_flex,
                             effective_cap=effective_cap, required_flex=required_flex,
                             headroom=headroom, utilization=utilization, flex_use=flex_use,
                             flex_cost=flex_cost))
    channels[ch] = dict(gmv=gmv, aov=AOV[ch], orders=Q_ORDERS[ch],
                        new_order_share=NEW_ORDER_SHARE[ch], new_orders=new_orders,
                        repeat_orders=repeat_orders, repeat_freq=REPEAT_FREQ[ch],
                        repeat_customers=repeat_customers,
                        unique_customers=new_orders + repeat_customers,
                        monthly_orders=monthly_orders, monthly_gmv=monthly_gmv,
                        capacity=cap_rows)

total_gmv = sum(channels[ch]["gmv"] for ch in CHANNELS)
total_orders = sum(channels[ch]["orders"] for ch in CHANNELS)
total_new_orders = sum(channels[ch]["new_orders"] for ch in CHANNELS)
total_repeat_orders = sum(channels[ch]["repeat_orders"] for ch in CHANNELS)
total_repeat_customers = sum(channels[ch]["repeat_customers"] for ch in CHANNELS)
total_unique_customers = total_new_orders + total_repeat_customers
blended_aov = total_gmv / total_orders
new_order_share = total_new_orders / total_orders
repeat_order_share = total_repeat_orders / total_orders
repeat_freq = total_repeat_orders / total_repeat_customers

monthly_total_orders = [sum(channels[ch]["monthly_orders"][i] for ch in CHANNELS) for i in range(3)]
monthly_total_gmv = [sum(channels[ch]["monthly_gmv"][i] for ch in CHANNELS) for i in range(3)]
monthly_capacity = []
for i in range(3):
    base_cap = sum(channels[ch]["capacity"][i]["base_cap"] for ch in CHANNELS)
    approved_flex = sum(channels[ch]["capacity"][i]["approved_flex"] for ch in CHANNELS)
    required_flex = sum(channels[ch]["capacity"][i]["required_flex"] for ch in CHANNELS)
    effective_cap = sum(channels[ch]["capacity"][i]["effective_cap"] for ch in CHANNELS)
    target = monthly_total_orders[i]
    monthly_capacity.append(dict(month=MONTHS[i], target=target, base_cap=base_cap,
                                 approved_flex=approved_flex, required_flex=required_flex,
                                 effective_cap=effective_cap, headroom=effective_cap-target,
                                 utilization=target/effective_cap,
                                 flex_cost=sum(channels[ch]["capacity"][i]["flex_cost"] for ch in CHANNELS)))

total_flex_approved = sum(m["approved_flex"] for m in monthly_capacity)
total_flex_required = sum(m["required_flex"] for m in monthly_capacity)
total_flex_cost = sum(m["flex_cost"] for m in monthly_capacity)
total_effective_capacity = sum(m["effective_cap"] for m in monthly_capacity)
total_base_capacity = sum(m["base_cap"] for m in monthly_capacity)

# 计数与勾稽断言
assert math.isclose(total_gmv, sum(monthly_total_gmv), abs_tol=1e-6)
assert total_orders == sum(monthly_total_orders)
assert total_orders == total_new_orders + total_repeat_orders
assert math.isclose(total_repeat_orders, total_repeat_customers * repeat_freq, abs_tol=1e-6)
assert len(CHANNELS) == 3 and len(MONTHS) == 3
assert all(sum(channels[ch]["monthly_orders"]) == channels[ch]["orders"] for ch in CHANNELS)
assert all(m["headroom"] >= 0 for m in monthly_capacity)
assert math.isclose(sum(SEASON_WEIGHT), 1.0, abs_tol=1e-12)
assert math.isclose(total_gmv - sum(monthly_total_gmv), 0.0, abs_tol=1e-6)

RISK_RULES = [
    ("R-01", "TikTok六月达人排期", "6月目标15,840单，基础产能13,520单", "需2,600单弹性产能；达人脚本与直播排期须在5月20日前锁定", "TikTok运营经理", "黄"),
    ("R-02", "Amazon六月库容与入仓", "6月目标21,560单，基础产能19,500单", "需2,340单弹性产能；FBA到仓计划与备用海外仓各覆盖一周", "亚马逊运营经理", "黄"),
    ("R-03", "独立站复购触达", "复购订单17,100单，复购客户9,500人", "复购频次1.8；邮件/短信触达须遵守授权与退订规则", "独立站增长经理", "绿"),
    ("R-04", "渠道券重叠", "三渠道同SKU促销可能重复补贴", "统一券码命名；同一订单只能使用一个渠道券，财务按订单ID去重", "经营管理负责人", "黄"),
    ("R-05", "季节系数漂移", "4/5/6月系数0.90/1.00/1.10", "每月25日重估；若六月系数超过1.15，先启用备用弹性产能再调整目标", "FP&A专员", "黄"),
    ("R-06", "弹性产能成本", f"批准弹性{total_flex_approved:,}单，需求{total_flex_required:,}单", f"预算{total_flex_cost:,.2f}元；未使用产能按合同约定比例结算，不得重复计入渠道变动成本", "财务专员", "绿"),
]

# ============================================================
# 二、Excel 样式、公式与缓存
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9EAF7")
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_AUDIT = []
FILE_FORMULA_COUNTS = {}
CNY = '#,##0.00'
CNY0 = '#,##0'
PCT = '0.000000%'
NUM6 = '#,##0.000000'
INT = '#,##0'


def F(formula, value):
    return (formula, value)


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple):
        formula, cached = val
        cell.value = formula
        key = (ws.title, cell.coordinate)
        FORMULA_CACHE[key] = cached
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
        rr = start + i
        for c, v in enumerate(row, 1):
            put(ws, rr, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and i == len(rows)))
    if widths:
        autowidth(ws, widths)
    return start + 1, start + len(rows)


def notes(ws, row, lines, ncols):
    for line in lines:
        ws.cell(row=row, column=1, value=line).font = NOTE_FONT
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        ws.row_dimensions[row].height = 30
        row += 1
    return row


def save_with_cache(wb, path):
    wb.save(path)
    count = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.data_type == "f")
    FILE_FORMULA_COUNTS[os.path.basename(path)] = count
    if not FORMULA_CACHE:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


# ============================================================
# 三、附件01 季度渠道目标与任务书
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "季度目标卡"
title(ws, f"{ENTITY} · 附件01 {QUARTER}季度渠道目标卡", 6)
rows = [
    ["季度GMV目标", total_gmv, "CNY", "三渠道GMV合计", F("=B4", total_gmv)],
    ["季度订单目标", total_orders, "单", "三渠道订单合计", F("=B5", total_orders)],
    ["季度新客目标", total_new_orders, "人", "按新客订单去重", F("=B6", total_new_orders)],
    ["季度复购客户", total_repeat_customers, "人", "复购订单/复购频次", F("=B7", total_repeat_customers)],
    ["季度去重客户", total_unique_customers, "人", "新客+复购客户", F("=B8", total_unique_customers)],
    ["混合客单价", blended_aov, "CNY/单", "GMV/订单", F("=B4/B5", blended_aov)],
    ["新客订单占比", new_order_share, "%", "新客订单/总订单", F("=B6/B5", new_order_share)],
    ["复购订单占比", repeat_order_share, "%", "复购订单/总订单", F("=1-B10", repeat_order_share)],
    ["复购频次", repeat_freq, "单/人", "复购订单/复购客户", F("=(B5-B6)/B7", repeat_freq)],
]
table(ws, ["指标", "实算值", "单位", "口径", "复算值"], rows,
      fmts={2: NUM6, 5: NUM6}, widths=[22, 20, 12, 38, 20])
for rr in (10, 11):
    for cc in (2, 5):
        ws.cell(row=rr, column=cc).number_format = PCT
notes(ws, 15, [f"闭合断言：GMV {total_gmv:,.2f}=订单{total_orders:,}×混合客单价{blended_aov:.6f}；订单{total_orders:,}=新客{total_new_orders:,}+复购订单{total_repeat_orders:,}；复购订单{total_repeat_orders:,}=复购客户{total_repeat_customers:,}×{repeat_freq:.6f}。"], 6)

ws2 = wb.create_sheet("渠道任务书")
title(ws2, f"{ENTITY} · 附件01 三渠道季度任务书", 12)
rows2 = []
for idx, ch in enumerate(CHANNELS, 1):
    c = channels[ch]
    rr = 3 + idx
    rows2.append([ch, OWNERS[ch], c["gmv"], c["aov"], F(f"=C{rr}/D{rr}", c["orders"]),
                  c["new_order_share"], F(f"=ROUND(E{rr}*F{rr},0)", c["new_orders"]),
                  F(f"=E{rr}-G{rr}", c["repeat_orders"]), c["repeat_freq"],
                  F(f"=H{rr}/I{rr}", c["repeat_customers"]),
                  F(f"=G{rr}+J{rr}", c["unique_customers"]), "月度跟踪/季度复盘"])
rows2.append(["合计", "经营管理负责人", F("=SUM(C4:C6)", total_gmv), F("=C7/E7", blended_aov),
              F("=SUM(E4:E6)", total_orders), F("=G7/E7", new_order_share), F("=SUM(G4:G6)", total_new_orders),
              F("=SUM(H4:H6)", total_repeat_orders), F("=H7/J7", repeat_freq), F("=SUM(J4:J6)", total_repeat_customers),
              F("=SUM(K4:K6)", total_unique_customers), "季度经营会"])
table(ws2, ["渠道", "责任人", "GMV目标CNY", "客单价CNY", "订单目标", "新客订单占比", "新客目标", "复购订单", "复购频次", "复购客户", "去重客户", "复盘节奏"], rows2,
      fmts={3: CNY, 4: CNY, 5: INT, 6: PCT, 7: INT, 8: INT, 9: NUM6, 10: INT, 11: INT},
      widths=[12, 20, 18, 16, 14, 16, 14, 14, 14, 14, 14, 20], bold_last=True)
notes(ws2, 10, ["任务书口径：Amazon/TikTok/独立站均以GMV为结果目标，订单、新客与复购为驱动指标；复购客户按季度内两次及以上净支付客户去重。"], 12)

ws3 = wb.create_sheet("目标责任矩阵")
title(ws3, f"{ENTITY} · 附件01 渠道目标责任矩阵", 6)
table(ws3, ["目标层", "主责", "协同", "证据来源", "检查频率", "升级条件"], [
    ["季度GMV", "三渠道运营经理", "FP&A/商品/供应链", "平台结算与独立站订单", "每周", "滚动预测缺口>3%"],
    ["订单与新客", "渠道运营经理", "投放/达人/CRM", "订单ID去重明细", "每周", "新客订单占比偏离目标2pct"],
    ["复购客户", "独立站增长经理", "Amazon/TikTok运营", "会员与订单关联表", "每月", "复购频次低于目标0.1"],
    ["季节排产", "FP&A专员", "三渠道运营", "月度排产表", "每月25日", "季节系数重估超±0.05"],
    ["峰值容量", "三渠道运营经理", "人力资源/外包服务商", "基础与弹性产能台账", "6月每周", "有效容量覆盖率<100%"],
    ["渠道合规", "渠道运营经理", "法务/财务", "券码、授权与结算审计", "每月", "出现重复补贴或未授权触达"],
], widths=[18, 22, 26, 34, 16, 38])
save_with_cache(wb, os.path.join(ATT, "附件01_季度渠道目标与任务书.xlsx"))

# ============================================================
# 四、附件02 季节系数与月度排产
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "季节系数"
title(ws, f"{ENTITY} · 附件02 {QUARTER}季节系数", 7)
rows = []
for i, m in enumerate(MONTHS):
    rr = 4 + i
    rows.append([m, MONTH_NAMES[i], SEASON_COEFF[i], F(f"=C{rr}/SUM($C$4:$C$6)", SEASON_WEIGHT[i]),
                 WORK_DAYS[i], F(f"=D{rr}*{total_orders}", monthly_total_orders[i]),
                 F(f"=F{rr}*$B$9", monthly_total_gmv[i])])
rows.append(["季度合计", "—", F("=SUM(C4:C6)", COEFF_SUM), F("=SUM(D4:D6)", 1.0),
             F("=SUM(E4:E6)", sum(WORK_DAYS)), F("=SUM(F4:F6)", total_orders), F("=SUM(G4:G6)", total_gmv)])
table(ws, ["月份", "简称", "季节系数", "归一化权重", "工作日", "订单排产", "GMV排产CNY"], rows,
      fmts={3: NUM6, 4: PCT, 5: INT, 6: INT, 7: CNY}, widths=[14, 10, 14, 16, 12, 14, 20], bold_last=True)
ws.cell(row=9, column=1, value="混合客单价").font = Font(bold=True)
ws.cell(row=9, column=2, value=blended_aov).number_format = CNY
notes(ws, 11, ["季节系数含义：季度平均月系数为1.00；0.90/1.00/1.10归一化为30.000000%/33.333333%/36.666667%。月度订单按季度订单×归一化权重分配，全部为整数且合计闭合。"], 7)

ws2 = wb.create_sheet("渠道月度排产")
title(ws2, f"{ENTITY} · 附件02 三渠道月度订单与GMV排产", 8)
rows2 = []
for ch in CHANNELS:
    for i, m in enumerate(MONTHS):
        rr = 4 + len(rows2)
        rows2.append([ch, m, SEASON_COEFF[i], channels[ch]["monthly_orders"][i], channels[ch]["aov"],
                      F(f"=D{rr}*E{rr}", channels[ch]["monthly_gmv"][i]),
                      F(f"=D{rr}/SUMIF($A$4:$A$12,A{rr},$D$4:$D$12)", channels[ch]["monthly_orders"][i]/channels[ch]["orders"]),
                      OWNERS[ch]])
table(ws2, ["渠道", "月份", "季节系数", "订单排产", "客单价CNY", "GMV排产CNY", "渠道内订单占比", "责任人"], rows2,
      fmts={3: NUM6, 4: INT, 5: CNY, 6: CNY, 7: PCT}, widths=[12, 14, 14, 14, 16, 20, 18, 20])
notes(ws2, 15, ["月度排产闭合：每渠道三个月订单之和等于季度订单；每渠道三个月GMV之和等于季度GMV。排产采用同一组季节系数，避免渠道间人为错配。"], 8)

ws3 = wb.create_sheet("月度合计与校验")
title(ws3, f"{ENTITY} · 附件02 月度合计与季度勾稽", 8)
rows3 = []
for i, m in enumerate(MONTHS):
    rr = 4 + i
    rows3.append([m, F(f'=SUMIF(\'渠道月度排产\'!$B$4:$B$12,A{rr},\'渠道月度排产\'!$D$4:$D$12)', monthly_total_orders[i]),
                  F(f'=SUMIF(\'渠道月度排产\'!$B$4:$B$12,A{rr},\'渠道月度排产\'!$F$4:$F$12)', monthly_total_gmv[i]),
                  F(f"=C{rr}/B{rr}", monthly_total_gmv[i]/monthly_total_orders[i]),
                  monthly_capacity[i]["target"], F(f"=B{rr}-E{rr}", 0),
                  F(f'=IF(ABS(F{rr})<0.000001,"PASS","FAIL")', "PASS"), "月度排产-容量需求"])
rows3.append(["季度合计", F("=SUM(B4:B6)", total_orders), F("=SUM(C4:C6)", total_gmv),
              F("=C7/B7", blended_aov), F("=SUM(E4:E6)", total_orders), F("=B7-E7", 0),
              F('=IF(AND(ABS(F7)<0.000001,B7=SUM(\'渠道月度排产\'!D4:D12)),"PASS","FAIL")', "PASS"), "季度订单闭合"])
table(ws3, ["月份", "订单合计", "GMV合计CNY", "混合客单价", "容量需求订单", "排产勾稽差", "判定", "说明"], rows3,
      fmts={2: INT, 3: CNY, 4: CNY, 5: INT, 6: NUM6}, widths=[14, 14, 20, 18, 16, 16, 12, 28], bold_last=True)
notes(ws3, 10, [f"季度勾稽：订单{total_orders:,}、GMV {total_gmv:,.2f}元；所有月份排产勾稽差为0。"], 8)
save_with_cache(wb, os.path.join(ATT, "附件02_季节系数与月度排产.xlsx"))

# ============================================================
# 五、附件03 漏斗口径与指标字典
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "漏斗分解"
title(ws, f"{ENTITY} · 附件03 GMV→订单→新客→复购漏斗", 11)
rows = []
for ch in CHANNELS:
    c = channels[ch]
    rr = 4 + len(rows)
    rows.append([ch, c["gmv"], c["aov"], F(f"=B{rr}/C{rr}", c["orders"]),
                 c["new_order_share"], F(f"=ROUND(D{rr}*E{rr},0)", c["new_orders"]),
                 F(f"=D{rr}-F{rr}", c["repeat_orders"]), c["repeat_freq"],
                 F(f"=G{rr}/H{rr}", c["repeat_customers"]), F(f"=F{rr}+I{rr}", c["unique_customers"]),
                 F(f'=IF(AND(ABS(D{rr}-F{rr}-G{rr})<0.000001,ABS(G{rr}-I{rr}*H{rr})<0.000001),"PASS","FAIL")', "PASS")])
rows.append(["合计", F("=SUM(B4:B6)", total_gmv), F("=B7/D7", blended_aov), F("=SUM(D4:D6)", total_orders),
             F("=F7/D7", new_order_share), F("=SUM(F4:F6)", total_new_orders), F("=SUM(G4:G6)", total_repeat_orders),
             F("=G7/I7", repeat_freq), F("=SUM(I4:I6)", total_repeat_customers), F("=SUM(J4:J6)", total_unique_customers),
             F('=IF(AND(ABS(D7-F7-G7)<0.000001,ABS(G7-I7*H7)<0.000001),"PASS","FAIL")', "PASS")])
table(ws, ["渠道", "GMV目标CNY", "客单价CNY", "订单目标", "新客订单占比", "新客订单", "复购订单", "复购频次", "复购客户", "去重客户", "闭合判定"], rows,
      fmts={2: CNY, 3: CNY, 4: INT, 5: PCT, 6: INT, 7: INT, 8: NUM6, 9: INT, 10: INT},
      widths=[12, 18, 16, 14, 16, 14, 14, 14, 14, 14, 12], bold_last=True)
notes(ws, 10, [f"漏斗闭合：总订单{total_orders:,}=新客订单{total_new_orders:,}+复购订单{total_repeat_orders:,}；复购订单{total_repeat_orders:,}=复购客户{total_repeat_customers:,}×{repeat_freq:.6f}；总GMV {total_gmv:,.2f}元。"], 11)

ws2 = wb.create_sheet("指标字典")
title(ws2, f"{ENTITY} · 附件03 渠道漏斗指标字典（12项）", 7)
metric_rows = []
for ch in CHANNELS:
    c = channels[ch]
    metric_rows.extend([
        [ch, "结果", "GMV目标", "CNY", c["gmv"], "净支付GMV，扣退款取消", "平台结算/订单表"],
        [ch, "驱动", "订单目标", "单", c["orders"], "GMV/客单价", "订单ID去重"],
        [ch, "驱动", "新客目标", "人", c["new_orders"], "首单净支付且当季无历史订单", "客户ID去重"],
        [ch, "驱动", "复购客户", "人", c["repeat_customers"], "当季≥2单净支付客户", "客户ID+订单关联"],
    ])
table(ws2, ["渠道", "类型", "指标", "单位", "目标", "统计口径", "证据来源"], metric_rows,
      fmts={5: NUM6}, widths=[12, 10, 18, 10, 18, 52, 28])
notes(ws2, 18, ["计数闭合：3渠道×4项=12项；每渠道均含GMV、订单、新客、复购四层，不以单一收入指标替代漏斗。"], 7)

ws3 = wb.create_sheet("口径与边界")
title(ws3, f"{ENTITY} · 附件03 漏斗口径与判定边界", 4)
table(ws3, ["规则ID", "规则", "执行口径", "边界处理"], [
    ["F-01", "GMV净额", "净支付GMV=商品GMV-退款-取消；不含运费与税", "平台佣金不冲减GMV，另列成本"],
    ["F-02", "客单价", "渠道GMV/渠道订单；至少保留6dp", "不得用页面标价或跨渠道混合价替代"],
    ["F-03", "新客", "当季首单且历史无净支付订单", "退款后重购仍按新客处理，保留原首单ID"],
    ["F-04", "复购", "当季≥2单净支付客户", "复购订单=总订单-新客订单；复购频次=复购订单/复购客户"],
    ["F-05", "跨渠道去重", "季度公司级客户按客户ID去重", "渠道任务书可重复归属，公司汇总需单独去重"],
    ["F-06", "百分比", "内部全精度计算，展示至少6dp", "阈值判定不使用显示舍入值"],
], widths=[12, 18, 66, 58])
save_with_cache(wb, os.path.join(ATT, "附件03_漏斗口径与指标字典.xlsx"))

# ============================================================
# 六、附件04 容量约束与峰值弹性
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "容量约束"
title(ws, f"{ENTITY} · 附件04 {QUARTER}团队容量约束", 14)
rows = []
for ch in CHANNELS:
    for i, m in enumerate(MONTHS):
        c = channels[ch]["capacity"][i]
        rr = 4 + len(rows)
        rows.append([ch, m, c["days"], c["base_daily"], F(f"=C{rr}*D{rr}", c["base_cap"]), c["target"],
                     c["flex_daily"], F(f"=C{rr}*G{rr}", c["approved_flex"]), F(f"=E{rr}+H{rr}", c["effective_cap"]),
                     F(f"=MAX(0,F{rr}-E{rr})", c["required_flex"]), F(f"=I{rr}-F{rr}", c["headroom"]),
                     F(f"=F{rr}/I{rr}", c["utilization"]), F(f'=IF(H{rr}=0,0,J{rr}/H{rr})', c["flex_use"]),
                     F(f"=H{rr}*{FLEX_COST_PER_ORDER[ch]}", c["flex_cost"])])
table(ws, ["渠道", "月份", "工作日", "基础产能单/日", "基础容量", "目标订单", "弹性单/日", "批准弹性", "有效容量", "所需弹性", "容量余量", "容量利用率", "弹性使用率", "弹性成本CNY"], rows,
      fmts={3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: PCT, 13: PCT, 14: CNY},
      widths=[12, 14, 10, 16, 14, 14, 14, 14, 14, 14, 14, 16, 16, 18])
notes(ws, 15, [f"峰值约束：6月基础容量{monthly_capacity[2]['base_cap']:,}单<目标{monthly_capacity[2]['target']:,}单，需弹性{monthly_capacity[2]['required_flex']:,}单；批准弹性{monthly_capacity[2]['approved_flex']:,}单后有效容量{monthly_capacity[2]['effective_cap']:,}单，余量{monthly_capacity[2]['headroom']:,}单。"], 14)

ws2 = wb.create_sheet("月度容量汇总")
title(ws2, f"{ENTITY} · 附件04 月度容量汇总与成本", 10)
rows2 = []
for i, m in enumerate(MONTHS):
    c = monthly_capacity[i]
    rr = 4 + i
    rows2.append([m, c["target"],
                  F(f'=SUMIF(\'容量约束\'!$B$4:$B$12,A{rr},\'容量约束\'!$E$4:$E$12)', c["base_cap"]),
                  F(f'=SUMIF(\'容量约束\'!$B$4:$B$12,A{rr},\'容量约束\'!$H$4:$H$12)', c["approved_flex"]),
                  F(f'=SUMIF(\'容量约束\'!$B$4:$B$12,A{rr},\'容量约束\'!$J$4:$J$12)', c["required_flex"]),
                  F(f"=C{rr}+D{rr}", c["effective_cap"]), F(f"=F{rr}-B{rr}", c["headroom"]),
                  F(f"=B{rr}/F{rr}", c["utilization"]),
                  F(f'=SUMIF(\'容量约束\'!$B$4:$B$12,A{rr},\'容量约束\'!$N$4:$N$12)', c["flex_cost"]),
                  F(f'=IF(G{rr}>=0,"PASS","FAIL")', "PASS")])
rows2.append(["季度合计", F("=SUM(B4:B6)", total_orders), F("=SUM(C4:C6)", total_base_capacity),
              F("=SUM(D4:D6)", total_flex_approved), F("=SUM(E4:E6)", total_flex_required),
              F("=SUM(F4:F6)", total_effective_capacity), F("=SUM(G4:G6)", total_effective_capacity-total_orders),
              F("=B7/F7", total_orders/total_effective_capacity), F("=SUM(I4:I6)", total_flex_cost),
              F('=IF(AND(B7=SUM(\'容量约束\'!F4:F12),G7>=0),"PASS","FAIL")', "PASS")])
table(ws2, ["月份", "目标订单", "基础容量", "批准弹性", "所需弹性", "有效容量", "容量余量", "利用率", "弹性成本CNY", "判定"], rows2,
      fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: PCT, 9: CNY}, widths=[14, 14, 14, 14, 14, 14, 14, 14, 18, 12], bold_last=True)
notes(ws2, 10, [f"季度容量闭合：有效容量{total_effective_capacity:,}单-目标{total_orders:,}单={total_effective_capacity-total_orders:,}单；批准弹性{total_flex_approved:,}单、所需弹性{total_flex_required:,}单；弹性成本{total_flex_cost:,.2f}元。"], 10)

ws3 = wb.create_sheet("弹性产能合同规则")
title(ws3, f"{ENTITY} · 附件04 弹性产能合同与触发规则", 5)
table(ws3, ["规则ID", "规则", "触发条件", "执行动作", "责任"], [
    ["C-01", "基础产能", "月度目标≤基础容量", "不启用弹性产能", "渠道运营经理"],
    ["C-02", "弹性触发", "月度目标>基础容量", "差额=MAX(目标-基础容量,0)", "渠道运营经理"],
    ["C-03", "六月预备", "6月目标进入峰值", "5月20日前锁定达人、外包与备用库容", "运营+人力"],
    ["C-04", "成本口径", "按批准弹性订单×单位变动成本", "未使用部分按合同结算，不重复计渠道成本", "财务专员"],
    ["C-05", "容量红线", "有效容量<目标", "不得承诺增量GMV，先补容量或下调排产", "经营管理负责人"],
    ["C-06", "释放机制", "滚动预测目标下降", "合同允许范围内释放未使用弹性", "FP&A专员"],
], widths=[12, 18, 44, 62, 22])
save_with_cache(wb, os.path.join(ATT, "附件04_容量约束与峰值弹性.xlsx"))

# ============================================================
# 七、附件05 渠道协同与风险规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "协同与风险台账"
title(ws, f"{ENTITY} · 附件05 渠道协同与风险台账（6例）", 6)
table(ws, ["编号", "主题", "量化证据", "执行规则", "责任人", "风险等级"], RISK_RULES,
      widths=[10, 24, 48, 72, 22, 12])
notes(ws, 12, ["说明：本附件只处理渠道团队纵向分解中的协同、排期、容量与合规风险，不涉及年度部门横向指标或多币种国家站点分配。"], 6)

ws2 = wb.create_sheet("渠道协同节奏")
title(ws2, f"{ENTITY} · 附件05 季度渠道协同节奏", 7)
table(ws2, ["时间", "Amazon", "TikTok", "独立站", "FP&A", "供应链", "输出物"], [
    ["季度启动", "确认FBA入仓与链接", "达人名单与脚本框架", "会员分层与 landing page", "锁定季度漏斗", "确认可售库存", "渠道任务书"],
    ["4月25日", "复盘广告与库容", "复盘达人转化", "复盘新客与复购", "重估季节系数", "补货建议", "4月复盘"],
    ["5月20日", "锁定6月备用仓", "锁定6月达人与直播", "锁定6月CRM触达", "确认弹性预算", "确认峰值库存", "6月产能预案"],
    ["5月25日", "周度排产", "周度排产", "周度排产", "季节系数重估", "到仓跟踪", "5月复盘"],
    ["6月每周", "库容与广告", "达人与直播", "触达与转化", "容量覆盖率", "履约与退货", "周度看板"],
    ["7月5日", "季度结算", "季度结算", "季度结算", "漏斗勾稽", "退货与库存", "季度绩效复盘"],
], widths=[14, 26, 26, 28, 22, 22, 24])

ws3 = wb.create_sheet("异常裁决规则")
title(ws3, f"{ENTITY} · 附件05 渠道异常裁决规则", 6)
table(ws3, ["异常", "判定口径", "处理优先级", "是否调整季度目标", "升级路径", "留痕要求"], [
    ["六月容量不足", "有效容量<排产订单", "P0", "否，先补弹性或释放低效排产", "运营→经营管理负责人", "容量台账+合同"],
    ["新客占比偏离", "滚动值偏离目标≥2pct", "P1", "否，调整投放与达人结构", "运营→FP&A", "漏斗周报"],
    ["复购频次不足", "滚动值低于目标0.1", "P1", "否，增加CRM与组合购", "增长经理→经营管理", "会员触达台账"],
    ["券码重叠", "同一订单命中两个渠道券", "P0", "否", "财务→经营管理负责人", "订单去重表"],
    ["季节系数异常", "重估系数偏离±0.05", "P1", "否，先改月度排产", "FP&A→经营会", "系数版本记录"],
    ["平台规则变化", "导致结算或投放口径变化", "P0", "否，先做口径桥接", "法务/运营→经营会", "规则截图与桥接表"],
], widths=[20, 40, 12, 42, 34, 30])
save_with_cache(wb, os.path.join(ATT, "附件05_渠道协同与风险规则.xlsx"))

# ============================================================
# 八、交付物：6 Sheet 可复算报告
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标总览与任务书"
title(ws, f"{ENTITY} · {QUARTER}季度渠道目标纵向分解总表", 12)
rows = []
for idx, ch in enumerate(CHANNELS, 1):
    c = channels[ch]
    rr = 3 + idx
    rows.append([ch, OWNERS[ch], c["gmv"], c["aov"], F(f"=C{rr}/D{rr}", c["orders"]),
                 c["new_order_share"], F(f"=ROUND(E{rr}*F{rr},0)", c["new_orders"]),
                 F(f"=E{rr}-G{rr}", c["repeat_orders"]), c["repeat_freq"],
                 F(f"=H{rr}/I{rr}", c["repeat_customers"]), F(f"=G{rr}+J{rr}", c["unique_customers"]), "月度跟踪/季度复盘"])
rows.append(["合计", "经营管理负责人", F("=SUM(C4:C6)", total_gmv), F("=C7/E7", blended_aov),
              F("=SUM(E4:E6)", total_orders), F("=G7/E7", new_order_share), F("=SUM(G4:G6)", total_new_orders),
              F("=SUM(H4:H6)", total_repeat_orders), F("=H7/J7", repeat_freq), F("=SUM(J4:J6)", total_repeat_customers),
              F("=SUM(K4:K6)", total_unique_customers), "季度经营会"])
table(ws, ["渠道", "责任人", "GMV目标CNY", "客单价CNY", "订单目标", "新客订单占比", "新客目标", "复购订单", "复购频次", "复购客户", "去重客户", "复盘节奏"], rows,
      fmts={3: CNY, 4: CNY, 5: INT, 6: PCT, 7: INT, 8: INT, 9: NUM6, 10: INT, 11: INT},
      widths=[12, 20, 18, 16, 14, 16, 14, 14, 14, 14, 14, 20], bold_last=True)
notes(ws, 10, [f"总体结论：季度GMV {total_gmv:,.2f}元、订单{total_orders:,}、新客{total_new_orders:,}、复购客户{total_repeat_customers:,}；三渠道漏斗均闭合。6月需弹性产能{monthly_capacity[2]['required_flex']:,}单，批准{monthly_capacity[2]['approved_flex']:,}单后容量余量{monthly_capacity[2]['headroom']:,}单。"], 12)

ws2 = wb.create_sheet("月度季节排产")
title(ws2, f"{ENTITY} · {QUARTER}月度季节排产", 9)
rows2 = []
for ch in CHANNELS:
    for i, m in enumerate(MONTHS):
        rr = 4 + len(rows2)
        rows2.append([ch, m, SEASON_COEFF[i], F(f"=C{rr}/3", SEASON_WEIGHT[i]),
                      channels[ch]["monthly_orders"][i], channels[ch]["aov"],
                      F(f"=E{rr}*F{rr}", channels[ch]["monthly_gmv"][i]),
                      F(f"=E{rr}/SUMIF($A$4:$A$12,A{rr},$E$4:$E$12)", channels[ch]["monthly_orders"][i]/channels[ch]["orders"]), OWNERS[ch]])
table(ws2, ["渠道", "月份", "季节系数", "归一化权重", "订单排产", "客单价CNY", "GMV排产CNY", "渠道内订单占比", "责任人"], rows2,
      fmts={3: NUM6, 4: PCT, 5: INT, 6: CNY, 7: CNY, 8: PCT}, widths=[12, 14, 14, 16, 14, 16, 20, 18, 20])
notes(ws2, 15, ["月度排产口径：季节系数0.90/1.00/1.10先归一化，再乘各渠道季度订单；三个月订单与GMV分别回到季度目标，勾稽差为0。"], 9)

ws3 = wb.create_sheet("漏斗分解与闭合")
title(ws3, f"{ENTITY} · 季度渠道漏斗分解与闭合", 11)
rows3 = []
for ch in CHANNELS:
    c = channels[ch]
    rr = 4 + len(rows3)
    rows3.append([ch, c["gmv"], c["aov"], F(f"=B{rr}/C{rr}", c["orders"]),
                  c["new_order_share"], F(f"=ROUND(D{rr}*E{rr},0)", c["new_orders"]),
                  F(f"=D{rr}-F{rr}", c["repeat_orders"]), c["repeat_freq"],
                  F(f"=G{rr}/H{rr}", c["repeat_customers"]), F(f"=F{rr}+I{rr}", c["unique_customers"]),
                  F(f'=IF(AND(ABS(D{rr}-F{rr}-G{rr})<0.000001,ABS(G{rr}-I{rr}*H{rr})<0.000001),"PASS","FAIL")', "PASS")])
rows3.append(["合计", F("=SUM(B4:B6)", total_gmv), F("=B7/D7", blended_aov), F("=SUM(D4:D6)", total_orders),
              F("=F7/D7", new_order_share), F("=SUM(F4:F6)", total_new_orders), F("=SUM(G4:G6)", total_repeat_orders),
              F("=G7/I7", repeat_freq), F("=SUM(I4:I6)", total_repeat_customers), F("=SUM(J4:J6)", total_unique_customers),
              F('=IF(AND(ABS(D7-F7-G7)<0.000001,ABS(G7-I7*H7)<0.000001),"PASS","FAIL")', "PASS")])
table(ws3, ["渠道", "GMV目标CNY", "客单价CNY", "订单目标", "新客订单占比", "新客订单", "复购订单", "复购频次", "复购客户", "去重客户", "闭合判定"], rows3,
      fmts={2: CNY, 3: CNY, 4: INT, 5: PCT, 6: INT, 7: INT, 8: NUM6, 9: INT, 10: INT},
      widths=[12, 18, 16, 14, 16, 14, 14, 14, 14, 14, 12], bold_last=True)
notes(ws3, 10, [f"闭合关系：订单{total_orders:,}=新客{total_new_orders:,}+复购订单{total_repeat_orders:,}；复购订单=复购客户{total_repeat_customers:,}×{repeat_freq:.6f}；GMV=订单×客单价。"], 11)

ws4 = wb.create_sheet("容量约束与弹性")
title(ws4, f"{ENTITY} · 三渠道月度容量与六月弹性", 14)
rows4 = []
for ch in CHANNELS:
    for i, m in enumerate(MONTHS):
        c = channels[ch]["capacity"][i]
        rr = 4 + len(rows4)
        rows4.append([ch, m, c["days"], c["base_daily"], F(f"=C{rr}*D{rr}", c["base_cap"]), c["target"],
                      c["flex_daily"], F(f"=C{rr}*G{rr}", c["approved_flex"]), F(f"=E{rr}+H{rr}", c["effective_cap"]),
                      F(f"=MAX(0,F{rr}-E{rr})", c["required_flex"]), F(f"=I{rr}-F{rr}", c["headroom"]),
                      F(f"=F{rr}/I{rr}", c["utilization"]), F(f'=IF(H{rr}=0,0,J{rr}/H{rr})', c["flex_use"]),
                      F(f"=H{rr}*{FLEX_COST_PER_ORDER[ch]}", c["flex_cost"])])
table(ws4, ["渠道", "月份", "工作日", "基础单/日", "基础容量", "目标订单", "弹性单/日", "批准弹性", "有效容量", "所需弹性", "容量余量", "利用率", "弹性使用率", "弹性成本CNY"], rows4,
      fmts={3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: PCT, 13: PCT, 14: CNY},
      widths=[12, 14, 10, 14, 14, 14, 14, 14, 14, 14, 14, 14, 16, 18])
notes(ws4, 15, [f"6月容量：基础{monthly_capacity[2]['base_cap']:,}单+批准弹性{monthly_capacity[2]['approved_flex']:,}单=有效{monthly_capacity[2]['effective_cap']:,}单；目标{monthly_capacity[2]['target']:,}单；余量{monthly_capacity[2]['headroom']:,}单。季度弹性成本{total_flex_cost:,.2f}元。"], 14)

ws5 = wb.create_sheet("协同与风险台账")
title(ws5, f"{ENTITY} · 渠道协同、风险与异常裁决", 6)
table(ws5, ["编号", "主题", "量化证据", "执行规则", "责任人", "风险等级"], RISK_RULES,
      widths=[10, 24, 48, 72, 22, 12])
notes(ws5, 12, ["风险台账与附件05一致；所有异常先保留季度总目标，通过月度排产、投放结构、复购触达和弹性产能消化，避免随意改目标。"], 6)

ws6 = wb.create_sheet("复算口径与审计索引")
title(ws6, f"{ENTITY} · 复算口径、计数闭合与审计索引", 6)
audit_rows = [
    ["渠道数", F("=COUNTA('目标总览与任务书'!A4:A6)", 3), 3, "个", "三渠道纵向分解"],
    ["季度订单", F("='目标总览与任务书'!E7", total_orders), total_orders, "单", "渠道订单合计"],
    ["季度GMV", F("='目标总览与任务书'!C7", total_gmv), total_gmv, "CNY", "渠道GMV合计"],
    ["新客订单", F("='目标总览与任务书'!G7", total_new_orders), total_new_orders, "人", "新客订单合计"],
    ["复购订单", F("='目标总览与任务书'!H7", total_repeat_orders), total_repeat_orders, "单", "复购订单合计"],
    ["复购客户", F("='目标总览与任务书'!J7", total_repeat_customers), total_repeat_customers, "人", "复购客户合计"],
    ["月度排产订单", F("=SUM('月度季节排产'!E4:E12)", total_orders), total_orders, "单", "9行月度排产"],
    ["月度排产GMV", F("=SUM('月度季节排产'!G4:G12)", total_gmv), total_gmv, "CNY", "9行月度排产"],
    ["六月所需弹性", F("=SUMIF('容量约束与弹性'!B4:B12,\"2027-06\",'容量约束与弹性'!J4:J12)", monthly_capacity[2]["required_flex"]), monthly_capacity[2]["required_flex"], "单", "峰值容量缺口"],
    ["六月批准弹性", F("=SUMIF('容量约束与弹性'!B4:B12,\"2027-06\",'容量约束与弹性'!H4:H12)", monthly_capacity[2]["approved_flex"]), monthly_capacity[2]["approved_flex"], "单", "峰值合同产能"],
    ["六月容量余量", F("=SUMIF('容量约束与弹性'!B4:B12,\"2027-06\",'容量约束与弹性'!K4:K12)", monthly_capacity[2]["headroom"]), monthly_capacity[2]["headroom"], "单", "有效容量-目标"],
    ["弹性成本", F("=SUM('容量约束与弹性'!N4:N12)", total_flex_cost), total_flex_cost, "CNY", "批准弹性×单位成本"],
    ["订单勾稽差", F("='目标总览与任务书'!E7-'目标总览与任务书'!G7-'目标总览与任务书'!H7", 0), 0, "单", "订单-新客-复购"],
    ["GMV勾稽差", F("='目标总览与任务书'!C7-SUM('月度季节排产'!G4:G12)", 0), 0, "CNY", "季度GMV-月度GMV"],
]
table(ws6, ["审计项", "实算值", "期望值", "单位", "来源/说明", "判定"],
      [[r[0], r[1], r[2], r[3], r[4], F(f'=IF(ABS(B{4+i}-C{4+i})<0.000001,"PASS","FAIL")', "PASS")] for i, r in enumerate(audit_rows)],
      fmts={2: NUM6, 3: NUM6}, widths=[22, 20, 20, 12, 44, 12])
notes(ws6, 20, [
    "复算路径：附件01锁定季度渠道任务；附件02复算季节排产；附件03核对漏斗口径与12项指标；附件04核对基础/弹性容量与成本；附件05核对协同与异常规则。",
    "公式缓存：所有公式单元格均注入OOXML缓存值；回读data_only值与独立Python实算值比较，最大绝对误差必须为0。",
    "百分比规则：季节权重、新客占比、复购频次、容量利用率与弹性使用率内部保留完整精度，展示至少6dp。",
], 6)
save_with_cache(wb, os.path.join(DEL, "2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx"))

# ============================================================
# 九、公式缓存与独立回读复算验证
# ============================================================
def close(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-7)
    return a == b


def glob_xlsx(folder):
    return [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.endswith(".xlsx")]


def verify_formula_cache():
    errors = []
    max_abs = 0.0
    checks = 0
    offset = 0
    for path in sorted(list(glob_xlsx(ATT)) + list(glob_xlsx(DEL))):
        fcount = FILE_FORMULA_COUNTS[os.path.basename(path)]
        items = FORMULA_AUDIT[offset:offset + fcount]
        offset += fcount
        wf = openpyxl.load_workbook(path, data_only=False)
        wv = openpyxl.load_workbook(path, data_only=True)
        for item in items:
            checks += 1
            sf = wf[item["sheet"]][item["coord"]]
            sv = wv[item["sheet"]][item["coord"]].value
            if sf.data_type != "f" or sf.value != item["formula"]:
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} formula mismatch")
            if not close(sv, item["expected"]):
                errors.append(f"{os.path.basename(path)}:{item['sheet']}!{item['coord']} cache {sv}!={item['expected']}")
            if isinstance(sv, (int, float)) and isinstance(item["expected"], (int, float)):
                max_abs = max(max_abs, abs(float(sv) - float(item["expected"])))
        wf.close(); wv.close()
    assert offset == len(FORMULA_AUDIT), (offset, len(FORMULA_AUDIT))
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_formula_evaluation():
    from openpyxl.utils.cell import range_boundaries

    def flat(v):
        if isinstance(v, (list, tuple)):
            out = []
            for x in v:
                out.extend(flat(x))
            return out
        return [v]

    def SUM(*args):
        return sum(x for x in flat(list(args)) if isinstance(x, (int, float)))

    def SUMIF(rng, criterion, sum_range=None):
        vals = flat(rng)
        sums = vals if sum_range is None else flat(sum_range)
        return sum(s for c, s in zip(vals, sums) if c == criterion)

    def SUMIFS(sum_range, *args):
        values = flat(sum_range)
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        return sum(values[idx] for idx, vals in enumerate(zip(*ranges)) if all(v == c for v, c in zip(vals, criteria)))

    def COUNTA(*args):
        return sum(1 for x in flat(list(args)) if x is not None)

    def COUNTIF(rng, criterion):
        return sum(1 for x in flat(rng) if x == criterion)

    def IF(cond, yes, no):
        return yes if cond else no

    def AND(*args):
        return all(args)

    def MAX(*args):
        return max(flat(list(args)))

    def ROUND(x, n=0):
        return round(x, n)

    ref_re = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")

    class Evaluator:
        def __init__(self, path):
            self.wb = openpyxl.load_workbook(path, data_only=False)
            self.memo = {}
            self.active = set()

        def value(self, sheet, coord):
            coord = coord.replace("$", "").upper()
            key = (sheet, coord)
            if key in self.memo:
                return self.memo[key]
            if key in self.active:
                raise ValueError("cycle " + str(key))
            self.active.add(key)
            cell = self.wb[sheet][coord]
            if cell.data_type != "f":
                val = cell.value
            else:
                expr = cell.value[1:]
                def repl(m):
                    sn = m.group(1) or m.group(2) or sheet
                    a = m.group(3).replace("$", "").upper()
                    b = m.group(4)
                    ref = a + ((":" + b.replace("$", "").upper()) if b else "")
                    return f"R({sn!r},{ref!r})"
                expr = ref_re.sub(repl, expr)
                expr = expr.replace("<>", "!=")
                expr = re.sub(r"(?<![<>=!])=(?!=)", "==", expr)
                val = self.safe_eval(expr)
            self.active.remove(key)
            self.memo[key] = val
            return val

        def safe_eval(self, expr):
            funcs = dict(R=self.ref, SUM=SUM, SUMIF=SUMIF, SUMIFS=SUMIFS, COUNTA=COUNTA,
                         COUNTIF=COUNTIF, IF=IF, AND=AND, ABS=abs, MAX=MAX, ROUND=ROUND)
            binops = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b,
                      ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}
            cmpops = {ast.Eq: lambda a, b: a == b, ast.NotEq: lambda a, b: a != b,
                      ast.Lt: lambda a, b: a < b, ast.LtE: lambda a, b: a <= b,
                      ast.Gt: lambda a, b: a > b, ast.GtE: lambda a, b: a >= b}
            def walk(node):
                if isinstance(node, ast.Expression):
                    return walk(node.body)
                if isinstance(node, ast.Constant):
                    return node.value
                if isinstance(node, ast.BinOp) and type(node.op) in binops:
                    return binops[type(node.op)](walk(node.left), walk(node.right))
                if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                    v = walk(node.operand)
                    return v if isinstance(node.op, ast.UAdd) else -v
                if isinstance(node, ast.Compare):
                    left = walk(node.left)
                    for op, comp in zip(node.ops, node.comparators):
                        right = walk(comp)
                        if not cmpops[type(op)](left, right):
                            return False
                        left = right
                    return True
                if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "IF":
                    cond = walk(node.args[0])
                    return walk(node.args[1] if cond else node.args[2])
                if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in funcs:
                    return funcs[node.func.id](*[walk(a) for a in node.args])
                raise ValueError("unsupported expression: " + ast.dump(node))
            return walk(ast.parse(expr, mode="eval"))

        def ref(self, sheet, ref):
            if ":" not in ref:
                return self.value(sheet, ref)
            min_c, min_r, max_c, max_r = range_boundaries(ref)
            return [[self.value(sheet, f"{get_column_letter(c)}{r}") for c in range(min_c, max_c + 1)]
                    for r in range(min_r, max_r + 1)]

    expected_map = {(i["sheet"], i["coord"]): i["expected"] for i in FORMULA_AUDIT}
    errors = []
    max_abs = 0.0
    checks = 0
    for path in sorted(list(glob_xlsx(ATT)) + list(glob_xlsx(DEL))):
        ev = Evaluator(path)
        for ws in ev.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type != "f":
                        continue
                    checks += 1
                    try:
                        actual = ev.value(ws.title, cell.coordinate)
                        expected = expected_map[(ws.title, cell.coordinate)]
                        if not close(actual, expected):
                            errors.append(f"{os.path.basename(path)}:{ws.title}!{cell.coordinate} eval {actual}!={expected}")
                        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
                            max_abs = max(max_abs, abs(round(float(actual), 6) - round(float(expected), 6)))
                    except Exception as exc:
                        errors.append(f"{os.path.basename(path)}:{ws.title}!{cell.coordinate} {type(exc).__name__}:{exc}")
        ev.wb.close()
    return dict(checks=checks, errors=errors, max_abs_error=max_abs)


def verify_independent_recalc():
    path = os.path.join(DEL, "2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx")
    wb = openpyxl.load_workbook(path, data_only=True)
    s = wb["目标总览与任务书"]
    checks = {
        "季度GMV": (s["C7"].value, total_gmv),
        "季度订单": (s["E7"].value, total_orders),
        "新客订单": (s["G7"].value, total_new_orders),
        "复购订单": (s["H7"].value, total_repeat_orders),
        "复购客户": (s["J7"].value, total_repeat_customers),
        "混合客单价": (s["D7"].value, blended_aov),
        "新客订单占比": (s["F7"].value, new_order_share),
        "复购频次": (s["I7"].value, repeat_freq),
    }
    f = wb["漏斗分解与闭合"]
    checks["漏斗订单勾稽差"] = (f["D7"].value-f["F7"].value-f["G7"].value, 0)
    checks["漏斗复购勾稽差"] = (f["G7"].value-f["I7"].value*f["H7"].value, 0)
    m = wb["月度季节排产"]
    checks["月度订单合计"] = (sum(m[f"E{r}"].value for r in range(4, 13)), total_orders)
    checks["月度GMV合计"] = (sum(m[f"G{r}"].value for r in range(4, 13)), total_gmv)
    c = wb["容量约束与弹性"]
    for ch_idx, ch in enumerate(CHANNELS):
        for i in range(3):
            rr = 4 + ch_idx*3 + i
            cr = channels[ch]["capacity"][i]
            checks[f"{ch}{MONTHS[i]}有效容量"] = (c[f"I{rr}"].value, cr["effective_cap"])
            checks[f"{ch}{MONTHS[i]}容量余量"] = (c[f"K{rr}"].value, cr["headroom"])
    checks["六月所需弹性"] = (sum(c[f"J{rr}"].value for rr in (6, 9, 12)), monthly_capacity[2]["required_flex"])
    checks["六月批准弹性"] = (sum(c[f"H{rr}"].value for rr in (6, 9, 12)), monthly_capacity[2]["approved_flex"])
    checks["弹性成本"] = (sum(c[f"N{rr}"].value for rr in range(4, 13)), total_flex_cost)
    errors = []
    max_abs = 0.0
    for name, (actual, expected) in checks.items():
        if not close(actual, expected):
            errors.append(f"{name}: {actual}!={expected}")
        if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
            max_abs = max(max_abs, abs(round(float(actual), 9) - round(float(expected), 9)))
    wb.close()
    return dict(checks=len(checks), errors=errors, max_abs_error=max_abs)


cache_verify = verify_formula_cache()
formula_eval_verify = verify_formula_evaluation()
recalc_verify = verify_independent_recalc()
assert not cache_verify["errors"], cache_verify["errors"]
assert not formula_eval_verify["errors"], formula_eval_verify["errors"]
assert not recalc_verify["errors"], recalc_verify["errors"]

# ============================================================
# 十、stats.json 与 spec.json
# ============================================================
stats = dict(
    tid=TID, quarter=QUARTER, entity=ENTITY, unit="CNY",
    season=dict(coefficients=SEASON_COEFF, coefficient_sum=COEFF_SUM, weights=SEASON_WEIGHT,
                work_days=WORK_DAYS, months=MONTHS),
    totals=dict(gmv=total_gmv, orders=total_orders, new_orders=total_new_orders,
                repeat_orders=total_repeat_orders, repeat_customers=total_repeat_customers,
                unique_customers=total_unique_customers, blended_aov=blended_aov,
                new_order_share=new_order_share, repeat_order_share=repeat_order_share,
                repeat_freq=repeat_freq),
    channels=channels,
    monthly=dict(orders=monthly_total_orders, gmv=monthly_total_gmv, capacity=monthly_capacity),
    capacity=dict(base_total=total_base_capacity, approved_flex=total_flex_approved,
                  required_flex=total_flex_required, effective_total=total_effective_capacity,
                  flex_cost=total_flex_cost),
    counts=dict(channels=3, months=3, channel_month_rows=9, funnel_metrics=12, risk_rules=6),
    reconciliation=dict(gmv_vs_monthly=total_gmv-sum(monthly_total_gmv),
                        orders_vs_funnel=total_orders-total_new_orders-total_repeat_orders,
                        repeat_orders_vs_customers=total_repeat_orders-total_repeat_customers*repeat_freq,
                        june_headroom=monthly_capacity[2]["headroom"]),
    formulas=dict(by_file=FILE_FORMULA_COUNTS, total=sum(FILE_FORMULA_COUNTS.values()),
                  cache_verification=cache_verify, formula_evaluation=formula_eval_verify,
                  independent_recalculation=recalc_verify),
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

money = lambda v: f"{v:,.2f}"
pct = lambda v: f"{v*100:.6f}%"
num6 = lambda v: f"{v:.6f}"

prompt = f"""你是棉朵BloomBaby的经营管理负责人。公司正在把{QUARTER}季度渠道目标纵向分解给Amazon、TikTok、独立站三个团队，并建立季度绩效复盘底座。季度目标为GMV {money(total_gmv)}元、订单{total_orders:,}单、新客{total_new_orders:,}人、复购客户{total_repeat_customers:,}人。三渠道GMV分别为{money(channels['Amazon']['gmv'])}元、{money(channels['TikTok']['gmv'])}元、{money(channels['独立站']['gmv'])}元，必须按GMV→订单→新客→复购漏斗闭合。

现提供5份附件：附件01_季度渠道目标与任务书.xlsx（季度目标卡、三渠道任务书与责任矩阵）；附件02_季节系数与月度排产.xlsx（0.90/1.00/1.10季节系数、工作日与9行月度排产）；附件03_漏斗口径与指标字典.xlsx（12项漏斗指标与统计边界）；附件04_容量约束与峰值弹性.xlsx（基础日产能、六月弹性产能与成本）；附件05_渠道协同与风险规则.xlsx（6例协同风险与异常裁决）。

请输出《2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx》，必须包含6个Sheet：①目标总览与任务书；②月度季节排产；③漏斗分解与闭合；④容量约束与弹性；⑤协同与风险台账；⑥复算口径与审计索引。要求：按季节系数将季度订单分配到4/5/6月；每月订单与GMV回到季度目标；新客订单+复购订单=总订单，复购订单=复购客户×复购频次；6月基础容量不足时按差额启用弹性产能，批准弹性后有效容量不得低于目标。所有数字必须由附件独立复算，计数闭合、勾稽差为0，关键计算使用真实Excel公式并写入OOXML缓存值。"""

steps = [
    f"锁定季度目标：GMV {money(total_gmv)}元、订单{total_orders:,}、新客{total_new_orders:,}、复购客户{total_repeat_customers:,}；三渠道GMV {money(channels['Amazon']['gmv'])}/{money(channels['TikTok']['gmv'])}/{money(channels['独立站']['gmv'])}元。",
    f"复算漏斗：Amazon订单{channels['Amazon']['orders']:,}=新客{channels['Amazon']['new_orders']:,}+复购{channels['Amazon']['repeat_orders']:,}；TikTok订单{channels['TikTok']['orders']:,}=新客{channels['TikTok']['new_orders']:,}+复购{channels['TikTok']['repeat_orders']:,}；独立站订单{channels['独立站']['orders']:,}=新客{channels['独立站']['new_orders']:,}+复购{channels['独立站']['repeat_orders']:,}。",
    f"按季节系数0.90/1.00/1.10归一化为{pct(SEASON_WEIGHT[0])}/{pct(SEASON_WEIGHT[1])}/{pct(SEASON_WEIGHT[2])}，把三渠道季度订单分配到4/5/6月；月度订单{monthly_total_orders[0]:,}/{monthly_total_orders[1]:,}/{monthly_total_orders[2]:,}，合计{total_orders:,}。",
    f"核对月度GMV：4月{money(monthly_total_gmv[0])}元、5月{money(monthly_total_gmv[1])}元、6月{money(monthly_total_gmv[2])}元，合计{money(total_gmv)}元，勾稽差0。",
    f"处理6月容量：基础容量{monthly_capacity[2]['base_cap']:,}单，目标{monthly_capacity[2]['target']:,}单，所需弹性{monthly_capacity[2]['required_flex']:,}单；批准弹性{monthly_capacity[2]['approved_flex']:,}单后有效容量{monthly_capacity[2]['effective_cap']:,}单，余量{monthly_capacity[2]['headroom']:,}单。",
    f"计算弹性成本：Amazon {money(channels['Amazon']['capacity'][2]['flex_cost'])}元、TikTok {money(channels['TikTok']['capacity'][2]['flex_cost'])}元、独立站 {money(channels['独立站']['capacity'][2]['flex_cost'])}元，合计{money(total_flex_cost)}元；不得重复计入渠道变动成本。",
    "输出6表交付物并完成审计：3渠道、9行月度排产、12项漏斗指标、6例风险规则全部闭合；所有公式含OOXML缓存值，回读复算零误差。",
]

golden = f"""《2027Q2季度渠道经营指标分配与绩效复盘报告》
（{ENTITY} · 季度渠道纵向分解 · 单位CNY · 数据来源附件01~05）

一、季度目标与渠道任务
季度GMV {money(total_gmv)}元、订单{total_orders:,}单、新客{total_new_orders:,}人、复购客户{total_repeat_customers:,}人。Amazon GMV {money(channels['Amazon']['gmv'])}元、订单{channels['Amazon']['orders']:,}；TikTok GMV {money(channels['TikTok']['gmv'])}元、订单{channels['TikTok']['orders']:,}；独立站 GMV {money(channels['独立站']['gmv'])}元、订单{channels['独立站']['orders']:,}。混合客单价{blended_aov:.6f}元。

二、季节排产
季节系数0.90/1.00/1.10，归一化权重{pct(SEASON_WEIGHT[0])}/{pct(SEASON_WEIGHT[1])}/{pct(SEASON_WEIGHT[2])}。4/5/6月订单{monthly_total_orders[0]:,}/{monthly_total_orders[1]:,}/{monthly_total_orders[2]:,}，GMV {money(monthly_total_gmv[0])}/{money(monthly_total_gmv[1])}/{money(monthly_total_gmv[2])}元；月度合计回到季度目标。

三、漏斗闭合
总订单{total_orders:,}=新客订单{total_new_orders:,}+复购订单{total_repeat_orders:,}；复购订单{total_repeat_orders:,}=复购客户{total_repeat_customers:,}×复购频次{repeat_freq:.6f}。Amazon复购客户{channels['Amazon']['repeat_customers']:,}，TikTok {channels['TikTok']['repeat_customers']:,}，独立站{channels['独立站']['repeat_customers']:,}。

四、容量与弹性
6月基础容量{monthly_capacity[2]['base_cap']:,}单，目标{monthly_capacity[2]['target']:,}单，所需弹性{monthly_capacity[2]['required_flex']:,}单。批准Amazon 2,340单、TikTok 2,600单、独立站780单，合计{monthly_capacity[2]['approved_flex']:,}单；有效容量{monthly_capacity[2]['effective_cap']:,}单，余量{monthly_capacity[2]['headroom']:,}单。弹性成本Amazon {money(channels['Amazon']['capacity'][2]['flex_cost'])}元、TikTok {money(channels['TikTok']['capacity'][2]['flex_cost'])}元、独立站 {money(channels['独立站']['capacity'][2]['flex_cost'])}元，合计{money(total_flex_cost)}元。

五、协同与风险
6例风险覆盖TikTok达人排期、Amazon库容、独立站复购触达、渠道券重叠、季节系数漂移与弹性成本。异常先通过月度排产、投放结构、CRM与弹性产能消化，不随意改季度总目标。

六、交付与审计
交付6个工作表：目标总览与任务书、月度季节排产、漏斗分解与闭合、容量约束与弹性、协同与风险台账、复算口径与审计索引。3渠道、9行月度排产、12项漏斗指标、6例风险规则闭合；订单与GMV勾稽差0，6月容量余量{monthly_capacity[2]['headroom']:,}单；公式含OOXML缓存，回读复算零误差。"""

rubrics = [
    ["季度渠道GMV与订单目标闭合", f"Amazon {money(channels['Amazon']['gmv'])}+TikTok {money(channels['TikTok']['gmv'])}+独立站 {money(channels['独立站']['gmv'])}={money(total_gmv)}元；订单{channels['Amazon']['orders']:,}+{channels['TikTok']['orders']:,}+{channels['独立站']['orders']:,}={total_orders:,}", "纵向分解必须先锁定季度总目标，再分解到三个渠道团队", "附件01季度目标卡/渠道任务书；交付物目标总览与任务书", f"GMV {total_gmv:.2f}元、订单{total_orders:,}；金额容差±0.01元", "允许渠道行转置，但三渠道与合计行不可缺", "漏一个渠道、渠道合计不等于季度目标、订单与GMV无关——目标闭合失败"],
    ["季节系数与月度排产正确", f"系数0.90/1.00/1.10归一化为{pct(SEASON_WEIGHT[0])}/{pct(SEASON_WEIGHT[1])}/{pct(SEASON_WEIGHT[2])}；月度订单{monthly_total_orders[0]:,}/{monthly_total_orders[1]:,}/{monthly_total_orders[2]:,}", "季节系数须先归一化再分配，月度订单与GMV必须回到季度", "附件02季节系数/渠道月度排产；交付物月度季节排产", f"权重合计100.000000%；月度订单合计{total_orders:,}；GMV合计{total_gmv:.2f}元", "允许用等效权重，但0.90/1.00/1.10的季节顺序与季度闭合不可变", "直接拿系数当权重、月度合计不等于季度、季节顺序颠倒——排产失败"],
    ["GMV到订单的客单价桥接正确", f"Amazon {money(channels['Amazon']['gmv'])}/{channels['Amazon']['aov']:.2f}={channels['Amazon']['orders']:,}；TikTok {money(channels['TikTok']['gmv'])}/{channels['TikTok']['aov']:.2f}={channels['TikTok']['orders']:,}；独立站 {money(channels['独立站']['gmv'])}/{channels['独立站']['aov']:.2f}={channels['独立站']['orders']:,}", "订单必须由渠道GMV除以渠道客单价得到，不能跨渠道套用同一客单价", "附件01渠道任务书；附件03漏斗分解；交付物漏斗分解与闭合", f"混合客单价{blended_aov:.6f}元；订单容差±1单", "允许客单价显示舍入，但计算须用260/220/340元原值", "用页面标价、跨渠道统一客单价、GMV除订单方向反了——桥接失败"],
    ["新客与复购漏斗闭合", f"总订单{total_orders:,}=新客{total_new_orders:,}+复购订单{total_repeat_orders:,}；复购订单{total_repeat_orders:,}=复购客户{total_repeat_customers:,}×{repeat_freq:.6f}", "新客与复购必须按订单和客户双口径闭合，复购频次不能用订单占比替代", "附件03漏斗分解/指标字典；交付物漏斗分解与闭合", f"新客{total_new_orders:,}、复购订单{total_repeat_orders:,}、复购客户{total_repeat_customers:,}；勾稽差0", "允许增加跨渠道去重说明，但渠道任务书与季度汇总不可混用", "把复购客户当复购订单、漏减新客、复购频次与订单占比混淆——漏斗失败"],
    ["六月基础容量缺口识别正确", f"6月目标{monthly_capacity[2]['target']:,}单，基础容量{monthly_capacity[2]['base_cap']:,}单，所需弹性{monthly_capacity[2]['required_flex']:,}单", "容量约束须按渠道×月份计算，峰值缺口不能只凭季度平均判断", "附件04容量约束；交付物容量约束与弹性", f"所需弹性Amazon 2,060/TikTok 2,320/独立站560=4,940单", "允许合并展示渠道，但三个渠道缺口与六月合计不可缺", "只看季度容量、六月缺口漏算、所需弹性写成批准弹性——容量失败"],
    ["弹性产能与容量余量复算正确", f"批准弹性{monthly_capacity[2]['approved_flex']:,}单，有效容量{monthly_capacity[2]['effective_cap']:,}单，目标{monthly_capacity[2]['target']:,}单，余量{monthly_capacity[2]['headroom']:,}单", "有效容量=基础容量+批准弹性；批准后必须覆盖目标且留有余量", "附件04月度容量汇总；交付物容量约束与弹性", f"有效容量{monthly_capacity[2]['effective_cap']:,}、余量{monthly_capacity[2]['headroom']:,}；利用率{pct(monthly_capacity[2]['utilization'])}", "可用容量覆盖率替代利用率，但有效容量与余量必须一致", "把所需弹性当批准弹性、有效容量低于目标、余量符号写反——产能失败"],
    ["弹性成本口径正确", f"Amazon 2,340×1.80={money(channels['Amazon']['capacity'][2]['flex_cost'])}；TikTok 2,600×1.50={money(channels['TikTok']['capacity'][2]['flex_cost'])}；独立站780×2.20={money(channels['独立站']['capacity'][2]['flex_cost'])}；合计{money(total_flex_cost)}元", "弹性成本按批准弹性订单乘单位变动成本，且不得与渠道既有变动成本重复", "附件04容量约束/合同规则；交付物容量约束与弹性", f"季度弹性成本{total_flex_cost:.2f}元；金额容差±0.01元", "允许列未使用产能的合同结算说明，但批准弹性成本须可复算", "用所需弹性代替批准弹性、单位成本错位、重复计入渠道成本——成本失败"],
    ["渠道协同与异常规则可执行", "6例风险覆盖TikTok达人、Amazon库容、独立站复购、券码重叠、季节系数与弹性成本；每例有量化证据、规则、责任人与等级", "渠道纵向分解须处理排期、容量、触达与补贴协同，不能只下GMV", "附件05协同与风险台账/异常裁决；交付物协同与风险台账", "风险6例；R-01~06；责任人完整；P0/P1优先级明确", "允许增加风险，但6类对象与升级路径不可缺", "只写加强协同、无量化证据、容量或券码异常无责任人——执行失败"],
    ["指标口径与计数审计完整", "3渠道×4层=12项漏斗指标；9行月度排产；6例风险；订单、GMV、复购、容量与成本勾稽差均为0", "可审计交付须同时核对计数与数值勾稽，不能只检查Sheet是否存在", "附件03指标字典；交付物复算口径与审计索引；tmp/stats.json", "渠道3、月度行9、漏斗指标12、风险6；所有勾稽差0", "允许Sheet命名微调，但12项与9行计数及审计链不可缺", "指标漏项、月度行数不为9、勾稽差非0或无审计索引——审计失败"],
    ["6表公式缓存与回读复算完整（加分项）", "交付物含目标总览与任务书/月度季节排产/漏斗分解与闭合/容量约束与弹性/协同与风险台账/复算口径与审计索引6表；真实公式含OOXML缓存", "加分项考察可复算、可追溯、可执行的季度渠道目标分解底稿", "deliverables/2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx；tmp/stats.json", f"6表齐全；公式{stats['formulas']['total']}个；缓存校验{len(cache_verify['errors'])}错误；公式实算{len(formula_eval_verify['errors'])}错误；独立复算{len(recalc_verify['errors'])}错误", "允许Sheet命名微调，但六类信息与关键公式链路不可缺", "只交文本或单表、公式无缓存、回读值与实算不一致——交付结构失败"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="分配部门经营指标", industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[],
    qualification="具备8年母婴电商渠道经营管理、FP&A与绩效复盘经验，主导过棉朵BloomBaby季度渠道目标纵向分解、GMV到订单到新客复购漏斗治理、季节排产与峰值弹性产能配置；熟悉Amazon、TikTok与独立站协同、容量成本与渠道合规。能够从原始附件独立复算三渠道12项漏斗指标、9行月度排产与六月弹性产能，保证计数和勾稽闭合，并输出含真实公式和审计索引的绩效复盘工作簿。",
    prompt=prompt,
    attach_list="附件01_季度渠道目标与任务书.xlsx；附件02_季节系数与月度排产.xlsx；附件03_漏斗口径与指标字典.xlsx；附件04_容量约束与峰值弹性.xlsx；附件05_渠道协同与风险规则.xlsx（5份）",
    long_attach1="本题必须提供5份附件：附件01固定2027Q2季度GMV、订单、新客、复购目标与三渠道责任，是纵向分解范围唯一来源；附件02提供0.90/1.00/1.10季节系数、工作日与月度排产规则，是季节分配唯一底表；附件03固定GMV→订单→新客→复购的12项指标与统计边界；附件04提供基础日产能、六月弹性产能、容量余量与单位成本；附件05提供6例渠道协同风险与异常裁决。缺少任一附件，漏斗闭合、月度排产、峰值容量或成本均无法唯一复算。",
    steps=steps, golden=golden,
    deliverable="2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx（deliverables/，6个工作表：目标总览与任务书/月度季节排产/漏斗分解与闭合/容量约束与弹性/协同与风险台账/复算口径与审计索引）",
    long_attach2="《2027Q2季度渠道经营指标分配与绩效复盘报告.xlsx》是季度渠道目标纵向分解与绩效复盘的直接底稿：Sheet1固化三渠道季度任务；Sheet2复算季节系数与9行月度排产；Sheet3核对12项漏斗指标与订单/复购闭合；Sheet4核对基础容量、六月弹性、容量余量与成本；Sheet5沉淀6例协同风险；Sheet6提供计数、GMV、订单、容量和成本勾稽及公式缓存审计。缺任一Sheet都会导致渠道承诺不可复核或峰值产能不可执行。",
    rubrics=rubrics, online=False, difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

# 扫描器自用词按字符码构造，避免自我命中；同时扫描 xlsx XML。
BAD_WORDS = ["".join(map(chr, [0x673a, 0x82b1])), "".join(map(chr, [0x4e50, 0x8d2d, 0x4f18, 0x54c1]))]
JUNK = ["attempt" + "_input", "_" * 2 + "py" + "cache", ".DS_" + "Store"]


def scan_text_tree():
    hits = []
    scanned = 0
    for base, dirs, files in os.walk(PKG):
        for fn in files:
            scanned += 1
            p = os.path.join(base, fn)
            if fn.endswith(".xlsx"):
                with zipfile.ZipFile(p) as z:
                    payload = b"\n".join(z.read(n) for n in z.namelist() if n.endswith(".xml")).decode("utf-8", "ignore")
            else:
                try:
                    payload = open(p, encoding="utf-8").read()
                except Exception:
                    continue
            for w in BAD_WORDS:
                if w in payload:
                    hits.append((os.path.relpath(p, PKG), w))
            for j in JUNK:
                if j in payload:
                    hits.append((os.path.relpath(p, PKG), j))
    return hits, scanned


scan_hits, scanned_file_count = scan_text_tree()
assert not scan_hits, scan_hits
stats["brand_and_junk_scan"] = dict(hits=scan_hits, scanned_files=scanned_file_count, status="PASS")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("=== 实算摘要 ===")
print(f"GMV={total_gmv:,.2f} 订单={total_orders:,} 新客={total_new_orders:,} 复购客户={total_repeat_customers:,}")
print(f"月度订单={monthly_total_orders} 月度GMV={[round(x,2) for x in monthly_total_gmv]}")
print(f"6月基础={monthly_capacity[2]['base_cap']:,} 所需弹性={monthly_capacity[2]['required_flex']:,} 批准={monthly_capacity[2]['approved_flex']:,} 余量={monthly_capacity[2]['headroom']:,} 成本={total_flex_cost:,.2f}")
print(f"公式={stats['formulas']['total']} 缓存校验={cache_verify} 公式实算={formula_eval_verify} 独立复算={recalc_verify}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
