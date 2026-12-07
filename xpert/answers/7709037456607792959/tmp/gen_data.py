#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037456607792959 经营目标与绩效复盘工作流 > 分配部门经营指标（P2）
场景：FY2027 年度公司目标向商品/供应链/营销/海外运营/财务五部门横向分解。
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

TID = "7709037456607792959"
ENTITY = "棉朵BloomBaby"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

# ============================================================
# 一、原始输入与自下而上实算
# ============================================================
FY = 2027
NEW_CUSTOMERS = 45000
NEW_ASP = 2000.0
REPEAT_CUSTOMERS = 48000
REPEAT_ASP = 2000.0
MKT_GROSS = 94500000.0
MKT_REFUND = 3150000.0
MKT_CANCEL = 1350000.0
OPS_GROSS = 100800000.0
OPS_REFUND = 3360000.0
OPS_CANCEL = 1440000.0
NEW_PRODUCT_GROSS = 42000000.0
NEW_PRODUCT_NONREV = 2000000.0
PAID_MEDIA = 1890000.0
PAID_ATTRIBUTED_CUSTOMERS = 36000
STOCKOUT_GMV = 2800000.0
OTIF_ORDERS = 120000
OTIF_BASELINE = 0.962
DSO = 38.0
DIO_BASE = 59.0
DPO = 27.0
SAFETY_STOCK_BASE = 7200000.0
SAFETY_STOCK_REQUEST = 8600000.0
SAFETY_STOCK_APPROVED = 7800000.0
SHARED_INSIGHT_REQUEST = 360000.0
SHARED_MKT_SHARE = 0.60
SHARED_OPS_SHARE = 0.40
LABOR_POOL = 18000000.0

new_sales_net = MKT_GROSS - MKT_REFUND - MKT_CANCEL
repeat_sales_net = OPS_GROSS - OPS_REFUND - OPS_CANCEL
sales_target = new_sales_net + repeat_sales_net
sales_baseline = 168000000.0
gross_sales = MKT_GROSS + OPS_GROSS
refund_total = MKT_REFUND + OPS_REFUND
cancel_total = MKT_CANCEL + OPS_CANCEL
sales_deductions = refund_total + cancel_total
cogs = 117420000.0
gp_target = sales_target - cogs
gp_margin = gp_target / sales_target
gp_baseline = 56280000.0
new_product_target = NEW_PRODUCT_GROSS - NEW_PRODUCT_NONREV
new_product_share = new_product_target / sales_target
new_product_baseline = 34000000.0
stockout_lost_gp = STOCKOUT_GMV * gp_margin
cac = PAID_MEDIA / NEW_CUSTOMERS
cac_draft = PAID_MEDIA / PAID_ATTRIBUTED_CUSTOMERS
otif_target = 0.975
otif_orders_target = OTIF_ORDERS * otif_target
otif_orders_baseline = OTIF_ORDERS * OTIF_BASELINE
ccc_baseline = 78.0
ccc_base = DSO + DIO_BASE - DPO
inventory_base = cogs * DIO_BASE / 365.0
stock_increment = SAFETY_STOCK_APPROVED - SAFETY_STOCK_BASE
dio_approved = (inventory_base + stock_increment) / cogs * 365.0
ccc_approved = DSO + dio_approved - DPO
stock_request_increment = SAFETY_STOCK_REQUEST - SAFETY_STOCK_BASE
dio_request = (inventory_base + stock_request_increment) / cogs * 365.0
ccc_request = DSO + dio_request - DPO
shared_mkt = SHARED_INSIGHT_REQUEST * SHARED_MKT_SHARE
shared_ops = SHARED_INSIGHT_REQUEST * SHARED_OPS_SHARE

DEPTS = ["商品", "供应链", "营销", "海外运营", "财务"]
DEPT_FULL = {
    "商品": "商品中心",
    "供应链": "供应链中心",
    "营销": "品牌营销中心",
    "海外运营": "海外运营中心",
    "财务": "财务中心",
}
OWNERS = {
    "商品": "商品总监",
    "供应链": "供应链总监",
    "营销": "营销总监",
    "海外运营": "海外运营总监",
    "财务": "财务总监",
}

# 指标元组：部门、类型、名称、单位、2026基线、FY2027目标、权重、方向、口径
METRICS = [
    ("商品", "结果", "新品净销售额", "CNY", new_product_baseline, new_product_target, 0.40, "≥", "剔除代收物流费等非收入项"),
    ("商品", "结果", "新品毛利率", "%", 0.405, 0.42, 0.20, "≥", "新品净销售额扣新品销售成本"),
    ("商品", "结果", "新品90天动销率", "%", 0.68, 0.75, 0.10, "≥", "上市90天内有销售SKU/应动销SKU"),
    ("商品", "过程", "年度新品上市数", "个", 10, 12, 0.15, "≥", "通过商品委员会评审并完成首单上架"),
    ("商品", "过程", "样品首检合格率", "%", 0.918, 0.95, 0.15, "≥", "首次检测合格批次数/送检总批次"),
    ("商品", "否决", "严重质量安全事故", "起", 1, 0, 0.00, "=", "监管通报、召回或重大媒体事件"),
    ("商品", "否决", "未批准物料替换", "起", 2, 0, 0.00, "=", "BOM/材质变更未走评审"),
    ("供应链", "结果", "订单按时足量交付率OTIF", "%", OTIF_BASELINE, otif_target, 0.30, "≥", "按时足量订单数/应交付订单数"),
    ("供应链", "结果", "缺货损失GMV上限", "CNY", 3400000.0, STOCKOUT_GMV, 0.25, "≤", "仅作风险敞口，不计入净销售目标"),
    ("供应链", "结果", "采购降本金额", "CNY", 4100000.0, 5200000.0, 0.15, "≥", "经财务确认的同规格同质量降本"),
    ("供应链", "过程", "供应商准时交付率", "%", 0.941, 0.96, 0.15, "≥", "按采购订单行加权"),
    ("供应链", "过程", "库存账实准确率", "%", 0.991, 0.995, 0.15, "≥", "循环盘点一致SKU/盘点SKU"),
    ("供应链", "否决", "过期物料投入使用", "起", 1, 0, 0.00, "=", "FEFO与批次追溯审计"),
    ("供应链", "否决", "未批准供应商切换", "起", 1, 0, 0.00, "=", "合格供应商清单外采购"),
    ("营销", "结果", "新客首单净销售额", "CNY", 76000000.0, new_sales_net, 0.40, "≥", "毛销售额减退款与取消"),
    ("营销", "结果", "新客CAC上限", "CNY/人", 45.6, cac, 0.20, "≤", "付费媒体支出/全部新客首单人数"),
    ("营销", "结果", "新客60天复购率", "%", 0.155, 0.18, 0.10, "≥", "首单后60天内二次购买新客/同期新客"),
    ("营销", "过程", "合格创意产出数", "个", 64, 80, 0.15, "≥", "过审且可投放素材"),
    ("营销", "过程", "落地页合规通过率", "%", 0.96, 1.00, 0.15, "≥", "法务/隐私/广告审查一次通过"),
    ("营销", "否决", "虚假或误导宣传", "起", 1, 0, 0.00, "=", "监管、平台或司法认定"),
    ("营销", "否决", "未授权使用客户数据", "起", 0, 0, 0.00, "=", "隐私与授权链路审计"),
    ("海外运营", "结果", "老客复购净销售额", "CNY", 82000000.0, repeat_sales_net, 0.40, "≥", "毛销售额减退款与取消"),
    ("海外运营", "结果", "复购客户数", "人", 41000, REPEAT_CUSTOMERS, 0.20, "≥", "年度内≥2单且净支付客户"),
    ("海外运营", "结果", "复购业务毛利率", "%", 0.368, 0.375, 0.10, "≥", "复购净销售额扣复购销售成本"),
    ("海外运营", "过程", "会员年活跃率", "%", 0.66, 0.72, 0.15, "≥", "年内有互动或购买的会员/可触达会员"),
    ("海外运营", "过程", "投诉48小时闭环率", "%", 0.88, 0.95, 0.15, "≥", "48小时内完成处理并回访"),
    ("海外运营", "否决", "重大客户数据泄露", "起", 0, 0, 0.00, "=", "安全事件定级"),
    ("海外运营", "否决", "未授权折扣审批", "起", 3, 0, 0.00, "=", "价格系统与审批流审计"),
    ("财务", "结果", "公司毛利额", "CNY", gp_baseline, gp_target, 0.40, "≥", "净销售额减销售成本"),
    ("财务", "结果", "现金转换周期上限", "天", ccc_baseline, 72.0, 0.20, "≤", "DSO+DIO-DPO"),
    ("财务", "结果", "期间费用率上限", "%", 0.258, 0.24, 0.10, "≤", "销售/管理/研发费用/净销售额"),
    ("财务", "过程", "滚动预测绝对误差", "%", 0.046, 0.03, 0.15, "≤", "12个月滚动预测平均绝对百分比误差"),
    ("财务", "过程", "月结完成天数上限", "工作日", 7, 5, 0.15, "≤", "关账日至管理报表签发日"),
    ("财务", "否决", "虚假收入确认", "起", 0, 0, 0.00, "=", "审计、税务或内控认定"),
    ("财务", "否决", "未授权资金支付", "起", 1, 0, 0.00, "=", "支付审批与银行流水审计"),
]

COMPANY_GOALS = [
    ("G-01", "净销售额", sales_baseline, sales_target, "CNY", "营销+海外运营", "新客首单净销售+老客复购净销售"),
    ("G-02", "毛利额", gp_baseline, gp_target, "CNY", "财务+五部门", "净销售额-销售成本"),
    ("G-03", "新品净销售额", new_product_baseline, new_product_target, "CNY", "商品", "新品毛销售额-非收入项"),
    ("G-04", "OTIF", OTIF_BASELINE, otif_target, "%", "供应链", "按时足量订单/应交付订单"),
    ("G-05", "现金转换周期", ccc_baseline, 72.0, "天", "财务+供应链", "DSO+DIO-DPO"),
    ("G-06", "严重质量/合规事件", 1, 0, "起", "五部门", "任一否决项命中即升级"),
]

CONFLICTS = [
    ("C-01", "净销售分母", "营销用毛销售额94,500,000元", "财务/海外用扣退款取消后的净销售额", f"新客{MKT_GROSS:,.0f}-{MKT_REFUND:,.0f}-{MKT_CANCEL:,.0f}={new_sales_net:,.0f}；老客{OPS_GROSS:,.0f}-{OPS_REFUND:,.0f}-{OPS_CANCEL:,.0f}={repeat_sales_net:,.0f}", "统一采用净销售；毛额仅作流程检查", new_sales_net + repeat_sales_net, "CNY", "财务"),
    ("C-02", "新品范围", "商品草案新品销售42,000,000元", "财务认为含2,000,000元代收物流费", f"{NEW_PRODUCT_GROSS:,.0f}-{NEW_PRODUCT_NONREV:,.0f}={new_product_target:,.0f}", "代收物流费不属于收入，予以剔除", new_product_target, "CNY", "商品+财务"),
    ("C-03", "缺货损失口径", "供应链按损失GMV 2,800,000元", "营销建议按损失毛利1,032,387元", f"GMV×毛利率{STOCKOUT_GMV:,.0f}×{gp_margin:.9f}={stockout_lost_gp:,.2f}", "否决门槛用GMV；损益影响另列毛利，不重复冲减销售", stockout_lost_gp, "CNY", "供应链+财务"),
    ("C-04", "CAC人数分母", "营销草案仅用付费归因36,000人，CAC 52.50元", "财务要求覆盖全部45,000名新客", f"{PAID_MEDIA:,.0f}/{NEW_CUSTOMERS:,}={cac:,.2f}", "CAC=付费媒体支出/全部新客首单人数", cac, "CNY/人", "营销+财务"),
    ("C-05", "安全库存与现金", "供应链申请8,600,000元安全库存", "财务初始上限7,200,000元", f"批准7,800,000元后DIO={dio_approved:.6f}天、CCC={ccc_approved:.6f}天；申请值CCC={ccc_request:.6f}天", "非核心营销工具预算转拨600,000元；安全库存批准7,800,000元", SAFETY_STOCK_APPROVED, "CNY", "供应链+财务"),
    ("C-06", "共享客户洞察费用", "营销与海外各申请180,000元", "存在同一平台重复报销风险", f"共享池{SHARED_INSIGHT_REQUEST:,.0f}只计一次，营销{shared_mkt:,.0f}、海外{shared_ops:,.0f}", "按60%/40%分摊，总成本仅计一次", SHARED_INSIGHT_REQUEST, "CNY", "营销+海外+财务"),
    ("C-07", "人力总量", "五部门需求合计100 FTE", "现有人力94 FTE，外部招聘名额6", "财务转出4 FTE，其中2到营销分析、2到海外客户洞察；外部招聘6 FTE", "内部转岗优先于外部招聘，最终100 FTE与需求闭合", 100, "FTE", "人力+五部门"),
]

# 部门资源：现有人力、调入、调出、外招、年化全成本/FTE、年工作量、人效
RESOURCES = {
    "商品": dict(current=15, transfer_in=0, transfer_out=0, hire=3, cost=180000.0, workload=3780.0, productivity=210.0),
    "供应链": dict(current=24, transfer_in=0, transfer_out=0, hire=2, cost=156000.0, workload=5460.0, productivity=210.0),
    "营销": dict(current=17, transfer_in=2, transfer_out=0, hire=1, cost=216000.0, workload=4400.0, productivity=220.0),
    "海外运营": dict(current=20, transfer_in=2, transfer_out=0, hire=0, cost=168000.0, workload=5280.0, productivity=240.0),
    "财务": dict(current=18, transfer_in=0, transfer_out=4, hire=0, cost=192000.0, workload=2940.0, productivity=210.0),
}
for dept, r in RESOURCES.items():
    r["demand"] = r["workload"] / r["productivity"]
    r["final"] = r["current"] + r["transfer_in"] - r["transfer_out"] + r["hire"]
    r["capacity_ratio"] = r["final"] / r["demand"]
    r["current_cost"] = r["current"] * r["cost"]
    r["final_cost"] = r["final"] * r["cost"]
    r["cost_delta"] = r["final_cost"] - r["current_cost"]

resource_total = {
    k: sum(r[k] for r in RESOURCES.values())
    for k in ["current", "transfer_in", "transfer_out", "hire", "demand", "final", "workload", "current_cost", "final_cost", "cost_delta"]
}
resource_total["budget_headroom"] = LABOR_POOL - resource_total["final_cost"]

# 统计闭合断言
assert math.isclose(new_sales_net, NEW_CUSTOMERS * NEW_ASP, abs_tol=1e-6)
assert math.isclose(repeat_sales_net, REPEAT_CUSTOMERS * REPEAT_ASP, abs_tol=1e-6)
assert math.isclose(sales_target, gross_sales - sales_deductions, abs_tol=1e-6)
assert math.isclose(gp_target + cogs, sales_target, abs_tol=1e-6)
assert math.isclose(resource_total["current"] + resource_total["transfer_in"] - resource_total["transfer_out"] + resource_total["hire"], resource_total["final"], abs_tol=1e-9)
assert math.isclose(resource_total["demand"], resource_total["final"], abs_tol=1e-9)
assert math.isclose(resource_total["transfer_in"], resource_total["transfer_out"], abs_tol=1e-9)
assert math.isclose(resource_total["final_cost"], LABOR_POOL, abs_tol=1e-6)
for dept in DEPTS:
    ms = [m for m in METRICS if m[0] == dept]
    assert math.isclose(sum(m[6] for m in ms if m[1] in ("结果", "过程")), 1.0, abs_tol=1e-12)
    assert math.isclose(sum(m[6] for m in ms if m[1] == "结果"), 0.70, abs_tol=1e-12)
    assert math.isclose(sum(m[6] for m in ms if m[1] == "过程"), 0.30, abs_tol=1e-12)
    assert len([m for m in ms if m[1] == "否决"]) == 2
assert len(METRICS) == 35
assert len([m for m in METRICS if m[1] == "结果"]) == 15
assert len([m for m in METRICS if m[1] == "过程"]) == 10
assert len([m for m in METRICS if m[1] == "否决"]) == 10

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


def metric_fmt(unit):
    if unit == "%":
        return PCT
    if unit in ("CNY", "CNY/人"):
        return CNY
    if unit in ("天", "工作日"):
        return NUM6
    return INT


# ============================================================
# 三、附件01 公司目标与部门任务书
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "公司目标卡"
title(ws, f"{ENTITY} · 附件01 FY{FY}公司目标卡", 7)
goal_rows = []
for i, (gid, name, base, target, unit, owner, definition) in enumerate(COMPANY_GOALS, 1):
    rr = 3 + i
    goal_rows.append([gid, name, base, target, F(f"=D{rr}-C{rr}", target - base), unit, f"{owner}；{definition}"])
table(ws, ["目标ID", "公司目标", "FY2026基线", f"FY{FY}目标", "目标变化", "单位", "责任与口径"], goal_rows,
      fmts={3: NUM6, 4: NUM6, 5: NUM6}, widths=[10, 24, 16, 16, 16, 10, 66])
notes(ws, 12, ["说明：G-01净销售必须由新客首单与老客复购两条桥接相加；G-06为否决型目标，不计权重，任一部门否决项命中即升级。"], 7)

ws2 = wb.create_sheet("部门任务书")
title(ws2, f"{ENTITY} · 附件01 五部门FY{FY}指标任务书", 10)
metric_rows = [[m[0], m[1], m[2], m[4], m[5], m[6], m[7], m[8], OWNERS[m[0]], "月度跟踪/季度复核"] for m in METRICS]
first, last = table(ws2, ["部门", "指标类型", "指标", "FY2026基线", f"FY{FY}目标", "得分权重", "方向", "统计口径", "责任人", "复盘节奏"], metric_rows,
      fmts={4: NUM6, 5: NUM6, 6: PCT}, widths=[12, 10, 30, 16, 16, 12, 8, 52, 16, 20])
notes(ws2, last + 2, ["权重规则：每部门结果指标70%、过程指标30%；否决项不参与加权，但触发即一票否决并启动根因复盘。"], 10)

ws3 = wb.create_sheet("目标责任矩阵")
title(ws3, f"{ENTITY} · 附件01 公司目标—部门责任矩阵", 5)
table(ws3, ["公司目标", "主责", "协同", "证据来源", "升级条件"], [
    ["G-01净销售额", "营销+海外运营", "商品/供应链/财务", "净销售桥接、退款取消明细", "季度预测缺口>5%"],
    ["G-02毛利额", "财务", "五部门", "毛利桥、成本中心", "毛利率低于目标1pct"],
    ["G-03新品净销售额", "商品", "营销/海外运营", "新品净销售剔除非收入项", "90天动销率<70%"],
    ["G-04 OTIF", "供应链", "商品/海外运营", "订单履约明细", "OTIF<96.5%"],
    ["G-05现金周期", "财务+供应链", "营销/海外运营", "DSO/DIO/DPO底表", "CCC>72天"],
    ["G-06否决事件", "五部门", "财务/法务/人力", "风险台账与审计证据", "任一否决项>0"],
], widths=[20, 20, 24, 40, 32])
save_with_cache(wb, os.path.join(ATT, "附件01_公司目标与部门任务书.xlsx"))

# ============================================================
# 四、附件02 经营基线与归因口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "销售桥接"
title(ws, f"{ENTITY} · 附件02 净销售桥接与口径基线", 7)
rows = [
    ["新客首单", MKT_GROSS, MKT_REFUND, MKT_CANCEL, F("=B4-C4-D4", new_sales_net), "CNY", "营销负责"],
    ["老客复购", OPS_GROSS, OPS_REFUND, OPS_CANCEL, F("=B5-C5-D5", repeat_sales_net), "CNY", "海外运营负责"],
    ["公司合计", F("=SUM(B4:B5)", gross_sales), F("=SUM(C4:C5)", refund_total), F("=SUM(D4:D5)", cancel_total), F("=B6-C6-D6", sales_target), "CNY", "财务复核"],
]
table(ws, ["桥接项", "毛销售额", "退款", "取消", "净销售额", "单位", "责任"], rows,
      fmts={2: CNY, 3: CNY, 4: CNY, 5: CNY}, widths=[18, 18, 16, 16, 18, 10, 20], bold_last=True)
notes(ws, 9, [f"闭合断言：新客{new_sales_net:,.2f}+老客{repeat_sales_net:,.2f}=公司{sales_target:,.2f}；勾稽差=0.00元。"], 7)

ws2 = wb.create_sheet("毛利与新品")
title(ws2, f"{ENTITY} · 附件02 毛利、新品与缺货风险口径", 6)
rows2 = [
    ["净销售额", sales_target, 0.0, F("=B4-C4", sales_target), "CNY", "公司目标"],
    ["销售成本", cogs, 0.0, F("=B5-C5", cogs), "CNY", "财务成本账"],
    ["毛利额", F("=D4-D5", gp_target), 0.0, F("=B6-C6", gp_target), "CNY", "净销售-销售成本"],
    ["毛利率", F("=D6/D4", gp_margin), 0.0, F("=B7-C7", gp_margin), "%", "毛利额/净销售"],
    ["新品毛销售额", NEW_PRODUCT_GROSS, NEW_PRODUCT_NONREV, F("=B8-C8", new_product_target), "CNY", "剔除非收入代收物流费"],
    ["新品销售占比", F("=D8/D4", new_product_share), 0.0, F("=B9-C9", new_product_share), "%", "新品净销售/公司净销售"],
    ["缺货损失GMV", STOCKOUT_GMV, 0.0, F("=B10-C10", STOCKOUT_GMV), "CNY", "否决门槛口径"],
    ["缺货损失毛利", F("=D10*D7", stockout_lost_gp), 0.0, F("=B11-C11", stockout_lost_gp), "CNY", "仅供损益敏感性，不重复扣销售"],
]
table(ws2, ["项目", "输入/公式值", "扣减", "采用值", "单位", "说明"], rows2,
      fmts={2: NUM6, 3: NUM6, 4: NUM6}, widths=[24, 20, 18, 20, 10, 54])
for rr in (7, 9):
    for cc in (2, 3, 4):
        ws2.cell(row=rr, column=cc).number_format = PCT

ws3 = wb.create_sheet("获客与现金")
title(ws3, f"{ENTITY} · 附件02 CAC与现金周期底表", 7)
rows3 = [
    ["付费媒体支出", PAID_MEDIA, "CNY", "营销效果账"],
    ["全部新客首单人数", NEW_CUSTOMERS, "人", "首单去重客户"],
    ["付费归因人数", PAID_ATTRIBUTED_CUSTOMERS, "人", "仅作渠道诊断"],
    ["CAC（采用）", F("=B4/B5", cac), "CNY/人", "全部新客分母"],
    ["CAC（草案）", F("=B4/B6", cac_draft), "CNY/人", "不得作为考核口径"],
    ["DSO", DSO, "天", "应收周转"],
    ["DIO（安全库存基线）", DIO_BASE, "天", "含全部库存"],
    ["DPO", DPO, "天", "应付周转"],
    ["CCC（基线）", F("=B9+B10-B11", ccc_base), "天", "DSO+DIO-DPO"],
]
table(ws3, ["项目", "数值", "单位", "口径"], rows3, fmts={2: NUM6}, widths=[30, 20, 12, 50])
notes(ws3, 15, [f"安全库存申请{SAFETY_STOCK_REQUEST:,.0f}元会使CCC升至{ccc_request:.6f}天；批准{SAFETY_STOCK_APPROVED:,.0f}元后CCC={ccc_approved:.6f}天，仍满足≤72天。"], 4)
save_with_cache(wb, os.path.join(ATT, "附件02_经营基线与归因口径.xlsx"))

# ============================================================
# 五、附件03 部门指标字典与权重闭合
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标字典"
title(ws, f"{ENTITY} · 附件03 部门指标字典（35项）", 9)
rows = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8]] for m in METRICS]
first, last = table(ws, ["部门", "类型", "指标", "单位", "基线", "目标", "权重", "方向", "口径"], rows,
      fmts={5: NUM6, 6: NUM6, 7: PCT}, widths=[12, 10, 30, 12, 16, 16, 12, 8, 54])
notes(ws, last + 2, ["计数闭合：结果15项+过程10项+否决10项=35项；每部门7项，其中结果3、过程2、否决2。"], 9)

ws2 = wb.create_sheet("权重与计数闭合")
title(ws2, f"{ENTITY} · 附件03 五部门权重与计数闭合", 7)
summary_rows = []
for idx, dept in enumerate(DEPTS, 1):
    rr = 3 + idx
    ms = [m for m in METRICS if m[0] == dept]
    rw = sum(m[6] for m in ms if m[1] == "结果")
    pw = sum(m[6] for m in ms if m[1] == "过程")
    summary_rows.append([
        dept,
        F(f'=SUMIFS(\'指标字典\'!$G$4:$G$38,\'指标字典\'!$A$4:$A$38,A{rr},\'指标字典\'!$B$4:$B$38,"结果")', rw),
        F(f'=SUMIFS(\'指标字典\'!$G$4:$G$38,\'指标字典\'!$A$4:$A$38,A{rr},\'指标字典\'!$B$4:$B$38,"过程")', pw),
        F(f"=B{rr}+C{rr}", rw + pw),
        F(f'=COUNTIF(\'指标字典\'!$A$4:$A$38,A{rr})', len(ms)),
        F(f'=COUNTIFS(\'指标字典\'!$A$4:$A$38,A{rr},\'指标字典\'!$B$4:$B$38,"否决")', 2),
        F(f'=IF(AND(ABS(D{rr}-1)<0.000000001,E{rr}=7,F{rr}=2),"PASS","FAIL")', "PASS"),
    ])
summary_rows.append(["合计", F("=SUM(B4:B8)", 3.5), F("=SUM(C4:C8)", 1.5), F("=SUM(D4:D8)", 5.0), F("=SUM(E4:E8)", 35), F("=SUM(F4:F8)", 10), F('=IF(AND(E9=35,F9=10),"PASS","FAIL")', "PASS")])
table(ws2, ["部门", "结果权重", "过程权重", "权重合计", "指标数", "否决项数", "闭合判定"], summary_rows,
      fmts={2: PCT, 3: PCT, 4: PCT, 5: INT, 6: INT}, widths=[14, 14, 14, 14, 12, 12, 14], bold_last=True)

ws3 = wb.create_sheet("口径与评分规则")
title(ws3, f"{ENTITY} · 附件03 指标评分与否决规则", 4)
table(ws3, ["规则ID", "规则", "执行口径", "复盘动作"], [
    ["KPI-01", "结果70%+过程30%", "每部门先按权重计算得分，满分100", "月度预判、季度考评"],
    ["KPI-02", "比率全精度判定", "百分比计算至少保留6dp，阈值用未舍入值", "避免边界假命中"],
    ["KPI-03", "否决项一票否决", "任一否决项>0，部门绩效不得评为A且启动专项复盘", "24小时内上报，5个工作日出根因报告"],
    ["KPI-04", "共享成本只计一次", "跨部门共用系统/服务按批准分摊比例入账", "财务抽查重复报销"],
    ["KPI-05", "风险敞口不重复冲减", "缺货损失GMV用于否决门槛，损失毛利用于损益敏感性", "不得同时冲减净销售"],
], widths=[12, 26, 66, 42])
save_with_cache(wb, os.path.join(ATT, "附件03_部门指标字典与权重闭合.xlsx"))

# ============================================================
# 六、附件04 跨部门冲突与裁决
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "冲突裁决台账"
title(ws, f"{ENTITY} · 附件04 跨部门口径冲突与资源裁决（7例）", 9)
rows = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]] for c in CONFLICTS]
table(ws, ["编号", "冲突主题", "甲方口径", "乙方口径", "量化证据", "裁决规则", "采用值", "单位", "裁决责任"], rows,
      fmts={7: NUM6}, widths=[10, 20, 36, 36, 64, 56, 18, 12, 20])
notes(ws, 13, ["说明：所有冲突必须先固定定义、再固定数据源、最后固定责任；采用值写入部门任务书，后续月度复盘不得临时换口径。"], 9)

ws2 = wb.create_sheet("冲突量化底表")
title(ws2, f"{ENTITY} · 附件04 冲突量化底表", 6)
rows2 = [
    ["净销售", gross_sales, sales_deductions, F("=B4-C4", sales_target), "CNY", "C-01"],
    ["新品净销售", NEW_PRODUCT_GROSS, NEW_PRODUCT_NONREV, F("=B5-C5", new_product_target), "CNY", "C-02"],
    ["缺货损失毛利", STOCKOUT_GMV, gp_margin, F("=B6*C6", stockout_lost_gp), "CNY", "C-03"],
    ["CAC", PAID_MEDIA, NEW_CUSTOMERS, F("=B7/C7", cac), "CNY/人", "C-04"],
    ["共享客户洞察", 180000.0, 180000.0, F("=B8+C8", SHARED_INSIGHT_REQUEST), "CNY", "C-06；重复申请只计一次"],
    ["内部转岗调入", resource_total["transfer_in"], resource_total["transfer_out"], F("=B9-C9", 0), "FTE", "C-07；净转移为0"],
]
table(ws2, ["项目", "输入A", "输入B", "采用值", "单位", "冲突编号"], rows2,
      fmts={2: NUM6, 3: NUM6, 4: NUM6}, widths=[24, 20, 20, 20, 12, 36])
ws2.cell(row=6, column=3).number_format = PCT
save_with_cache(wb, os.path.join(ATT, "附件04_跨部门冲突与裁决.xlsx"))

# ============================================================
# 七、附件05 资源编制与否决规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "资源匹配"
title(ws, f"{ENTITY} · 附件05 五部门人力与预算匹配", 13)
rows = []
for idx, dept in enumerate(DEPTS, 1):
    r = RESOURCES[dept]
    rr = 3 + idx
    rows.append([
        dept, r["current"], r["transfer_in"], r["transfer_out"], r["hire"],
        F(f"=B{rr}+C{rr}-D{rr}+E{rr}", r["final"]),
        r["workload"], r["productivity"], F(f"=G{rr}/H{rr}", r["demand"]),
        F(f"=F{rr}/I{rr}", r["capacity_ratio"]), r["cost"],
        F(f"=F{rr}*K{rr}", r["final_cost"]), OWNERS[dept],
    ])
rows.append([
    "合计", F("=SUM(B4:B8)", resource_total["current"]), F("=SUM(C4:C8)", resource_total["transfer_in"]),
    F("=SUM(D4:D8)", resource_total["transfer_out"]), F("=SUM(E4:E8)", resource_total["hire"]),
    F("=SUM(F4:F8)", resource_total["final"]), F("=SUM(G4:G8)", resource_total["workload"]), "—",
    F("=SUM(I4:I8)", resource_total["demand"]), F("=F9/I9", resource_total["final"] / resource_total["demand"]), "—",
    F("=SUM(L4:L8)", resource_total["final_cost"]), "人力+财务",
])
table(ws, ["部门", "现有FTE", "调入", "调出", "外招", "最终FTE", "年工作量", "人效/FTE", "需求FTE", "容量率", "全成本/FTE", "最终人力成本", "责任"], rows,
      fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: INT, 7: NUM6, 8: NUM6, 9: NUM6, 10: PCT, 11: CNY, 12: CNY},
      widths=[12, 11, 9, 9, 9, 11, 14, 12, 12, 12, 16, 18, 16], bold_last=True)
notes(ws, 12, [f"资源闭合：现有{resource_total['current']} FTE+调入{resource_total['transfer_in']}-调出{resource_total['transfer_out']}+外招{resource_total['hire']}={resource_total['final']} FTE=需求{resource_total['demand']:.0f} FTE；最终成本{resource_total['final_cost']:,.2f}元=预算池{LABOR_POOL:,.2f}元。"], 13)

ws2 = wb.create_sheet("否决项规则")
title(ws2, f"{ENTITY} · 附件05 否决项、证据与升级规则", 7)
veto_rows = []
for m in METRICS:
    if m[1] == "否决":
        veto_rows.append([m[0], m[2], m[5], m[8], OWNERS[m[0]], "24小时内上报；5个工作日内提交根因与纠正计划", "部门不得评A；公司目标G-06升级"])
table(ws2, ["部门", "否决项", "阈值", "证据口径", "责任人", "SLA", "后果"], veto_rows,
      widths=[12, 28, 10, 48, 16, 52, 40])

ws3 = wb.create_sheet("预算与现金约束")
title(ws3, f"{ENTITY} · 附件05 预算池与安全库存现金约束", 6)
rows3 = [
    ["现有人力成本", F("=SUMPRODUCT('资源匹配'!B4:B8,'资源匹配'!K4:K8)", resource_total["current_cost"]), "CNY", "按现有FTE×部门全成本"],
    ["最终人力成本", F("=SUM('资源匹配'!L4:L8)", resource_total["final_cost"]), "CNY", "按最终FTE×部门全成本"],
    ["增量人力成本", F("=B5-B4", resource_total["cost_delta"]), "CNY", "最终-现有"],
    ["批准预算池", LABOR_POOL, "CNY", "年度人力预算"],
    ["预算余额", F("=B7-B5", resource_total["budget_headroom"]), "CNY", "必须≥0"],
    ["安全库存基线", SAFETY_STOCK_BASE, "CNY", "总库存中的安全库存部分"],
    ["安全库存申请", SAFETY_STOCK_REQUEST, "CNY", "未批准"],
    ["安全库存批准", SAFETY_STOCK_APPROVED, "CNY", "转拨非核心营销工具预算600,000元"],
    ["批准后DIO", F(f"={DIO_BASE}+($B$11-$B$9)/({cogs}/365)", dio_approved), "天", "基线DIO+库存增量/日销售成本"],
    ["批准后CCC", F(f"={DSO}+B12-{DPO}", ccc_approved), "天", "DSO+DIO-DPO"],
    ["申请值CCC", F(f"={DSO}+({DIO_BASE}+($B$10-$B$9)/({cogs}/365))-{DPO}", ccc_request), "天", "用于证明申请值越线"],
]
table(ws3, ["项目", "数值", "单位", "说明"], rows3, fmts={2: NUM6}, widths=[26, 22, 12, 62])
save_with_cache(wb, os.path.join(ATT, "附件05_资源编制与否决规则.xlsx"))

# ============================================================
# 八、交付物：7 Sheet 可复算报告
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "目标总览与记分卡"
title(ws, f"{ENTITY} · FY{FY}年度部门经营指标分配与绩效复盘总表", 8)
rows = []
for i, (gid, name, base, target, unit, owner, definition) in enumerate(COMPANY_GOALS, 1):
    rr = 3 + i
    rows.append([gid, name, base, target, F(f"=D{rr}-C{rr}", target - base), unit, owner, definition])
table(ws, ["目标ID", "公司目标", "FY2026基线", f"FY{FY}目标", "变化", "单位", "责任", "口径"], rows,
      fmts={3: NUM6, 4: NUM6, 5: NUM6}, widths=[10, 24, 16, 16, 16, 10, 22, 54])
start = 12
ws.cell(row=start, column=1, value="五部门记分卡摘要").font = Font(bold=True, size=12, color="1F4E78")
summary_rows = []
for idx, dept in enumerate(DEPTS, 1):
    ms = [m for m in METRICS if m[0] == dept]
    rw = sum(m[6] for m in ms if m[1] == "结果")
    pw = sum(m[6] for m in ms if m[1] == "过程")
    summary_rows.append([dept, len(ms), rw, pw, F(f"=C{start+idx+1}+D{start+idx+1}", rw + pw), 2, "待年度实际", OWNERS[dept]])
table(ws, ["部门", "指标数", "结果权重", "过程权重", "权重合计", "否决项", "绩效状态", "责任人"], summary_rows, start=start + 1,
      fmts={3: PCT, 4: PCT, 5: PCT}, widths=[14, 12, 14, 14, 14, 12, 18, 18])
notes(ws, 21, ["结论：五部门共35项指标=结果15+过程10+否决10；每部门权重70%+30%=100%；否决项不加权但一票否决。"], 8)

ws2 = wb.create_sheet("公司目标桥接")
title(ws2, f"{ENTITY} · 公司目标桥接（净销售/毛利/新品/CAC/现金）", 6)
rows2 = [
    ["新客首单净销售", MKT_GROSS, MKT_REFUND + MKT_CANCEL, F("=B4-C4", new_sales_net), "CNY", "营销"],
    ["老客复购净销售", OPS_GROSS, OPS_REFUND + OPS_CANCEL, F("=B5-C5", repeat_sales_net), "CNY", "海外运营"],
    ["公司净销售", F("=SUM(B4:B5)", gross_sales), F("=SUM(C4:C5)", sales_deductions), F("=B6-C6", sales_target), "CNY", "财务"],
    ["毛利额", F("=D6", sales_target), cogs, F("=B7-C7", gp_target), "CNY", "财务"],
    ["毛利率", F("=D7/D6", gp_margin), 0.0, F("=B8-C8", gp_margin), "%", "财务"],
    ["新品净销售", NEW_PRODUCT_GROSS, NEW_PRODUCT_NONREV, F("=B9-C9", new_product_target), "CNY", "商品"],
    ["新品销售占比", F("=D9/D6", new_product_share), 0.0, F("=B10-C10", new_product_share), "%", "商品"],
    ["缺货损失毛利", STOCKOUT_GMV, F("=D8", gp_margin), F("=B11*C11", stockout_lost_gp), "CNY", "供应链+财务"],
    ["新客CAC", PAID_MEDIA, NEW_CUSTOMERS, F("=B12/C12", cac), "CNY/人", "营销+财务"],
]
table(ws2, ["桥接项目", "输入/公式值", "扣减/分母", "采用值", "单位", "责任"], rows2,
      fmts={2: NUM6, 3: NUM6, 4: NUM6}, widths=[24, 22, 20, 22, 12, 22])
for rr in (8, 10):
    for cc in (2, 3, 4):
        ws2.cell(row=rr, column=cc).number_format = PCT
# 现金周期子表
cash_start = 16
ws2.cell(row=cash_start, column=1, value="现金周期与安全库存约束").font = Font(bold=True, size=12, color="1F4E78")
cash_rows = [
    ["DSO", DSO, "天", "应收"],
    ["DIO基线", DIO_BASE, "天", "全部库存"],
    ["DPO", DPO, "天", "应付"],
    ["CCC基线", F("=B18+B19-B20", ccc_base), "天", "必须≤72"],
    ["安全库存增量", F(f"={SAFETY_STOCK_APPROVED}-{SAFETY_STOCK_BASE}", stock_increment), "CNY", "非核心营销工具预算转拨"],
    ["批准后DIO", F(f"=B19+B22/({cogs}/365)", dio_approved), "天", "基线DIO+库存增量/日销售成本"],
    ["批准后CCC", F("=B18+B23-B20", ccc_approved), "天", "满足≤72"],
    ["申请值CCC", F(f"=B18+(B19+({SAFETY_STOCK_REQUEST}-{SAFETY_STOCK_BASE})/({cogs}/365))-B20", ccc_request), "天", "超过72，不批准"],
]
table(ws2, ["现金项目", "数值", "单位", "说明"], cash_rows, start=cash_start + 1, fmts={2: NUM6}, widths=[24, 22, 12, 48])
notes(ws2, 27, [f"桥接勾稽：净销售{sales_target:,.2f}；毛利{gp_target:,.2f}；新品{new_product_target:,.2f}；CAC {cac:.2f}元；批准后CCC {ccc_approved:.6f}天。"], 6)

ws3 = wb.create_sheet("部门指标分解")
title(ws3, f"{ENTITY} · 五部门指标分解（结果/过程/否决）", 9)
rows3 = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8]] for m in METRICS]
table(ws3, ["部门", "类型", "指标", "单位", "基线", "目标", "权重", "方向", "口径"], rows3,
      fmts={5: NUM6, 6: NUM6, 7: PCT}, widths=[12, 10, 30, 12, 16, 16, 12, 8, 54])
notes(ws3, 41, ["评分：结果权重70%+过程权重30%；否决项触发即一票否决。百分比阈值按未舍入值判定。"], 9)

ws4 = wb.create_sheet("口径冲突与裁决")
title(ws4, f"{ENTITY} · 部门间口径冲突与资源裁决台账", 9)
rows4 = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]] for c in CONFLICTS]
table(ws4, ["编号", "主题", "甲方口径", "乙方口径", "量化证据", "裁决", "采用值", "单位", "责任"], rows4,
      fmts={7: NUM6}, widths=[10, 20, 36, 36, 64, 56, 18, 12, 20])
notes(ws4, 13, ["7例冲突均已形成唯一采用口径；C-05同时解决安全库存服务与现金周期约束，C-07解决100 FTE需求与94 FTE现状。"], 9)

ws5 = wb.create_sheet("资源匹配与调配")
title(ws5, f"{ENTITY} · 人力、预算与共享成本匹配", 13)
rows5 = []
for idx, dept in enumerate(DEPTS, 1):
    r = RESOURCES[dept]
    rr = 3 + idx
    rows5.append([dept, r["current"], r["transfer_in"], r["transfer_out"], r["hire"],
                  F(f"=B{rr}+C{rr}-D{rr}+E{rr}", r["final"]), r["workload"], r["productivity"],
                  F(f"=G{rr}/H{rr}", r["demand"]), F(f"=F{rr}/I{rr}", r["capacity_ratio"]),
                  r["cost"], F(f"=F{rr}*K{rr}", r["final_cost"]), OWNERS[dept]])
rows5.append(["合计", F("=SUM(B4:B8)", resource_total["current"]), F("=SUM(C4:C8)", resource_total["transfer_in"]),
              F("=SUM(D4:D8)", resource_total["transfer_out"]), F("=SUM(E4:E8)", resource_total["hire"]),
              F("=SUM(F4:F8)", resource_total["final"]), F("=SUM(G4:G8)", resource_total["workload"]), "—",
              F("=SUM(I4:I8)", resource_total["demand"]), F("=F9/I9", 1.0), "—", F("=SUM(L4:L8)", resource_total["final_cost"]), "人力+财务"])
table(ws5, ["部门", "现有", "调入", "调出", "外招", "最终FTE", "工作量", "人效", "需求FTE", "容量率", "全成本/FTE", "最终成本", "责任"], rows5,
      fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: INT, 7: NUM6, 8: NUM6, 9: NUM6, 10: PCT, 11: CNY, 12: CNY},
      widths=[12, 10, 9, 9, 9, 11, 14, 12, 12, 12, 16, 18, 16], bold_last=True)
ws5.cell(row=12, column=1, value="预算与共享成本闭合").font = Font(bold=True, size=12, color="1F4E78")
budget_rows = [
    ["现有人力成本", F("=SUMPRODUCT(B4:B8,K4:K8)", resource_total["current_cost"]), "CNY"],
    ["最终人力成本", F("=SUM(L4:L8)", resource_total["final_cost"]), "CNY"],
    ["增量人力成本", F("=B15-B14", resource_total["cost_delta"]), "CNY"],
    ["批准预算池", LABOR_POOL, "CNY"],
    ["预算余额", F("=B17-B15", resource_total["budget_headroom"]), "CNY"],
    ["共享客户洞察总成本", F("=180000+180000", SHARED_INSIGHT_REQUEST), "CNY"],
    ["营销分摊60%", F("=B19*0.6", shared_mkt), "CNY"],
    ["海外运营分摊40%", F("=B19*0.4", shared_ops), "CNY"],
    ["共享成本勾稽差", F("=B19-B20-B21", 0.0), "CNY"],
]
table(ws5, ["预算项目", "数值", "单位"], budget_rows, start=13, fmts={2: CNY}, widths=[28, 22, 12])
notes(ws5, 25, [f"最终FTE {resource_total['final']:.0f}=需求{resource_total['demand']:.0f}；最终人力成本{resource_total['final_cost']:,.2f}元=预算池；共享成本勾稽差=0.00元。"], 13)

ws6 = wb.create_sheet("否决项与风险台账")
title(ws6, f"{ENTITY} · 否决项与风险升级台账", 8)
rows6 = []
for m in METRICS:
    if m[1] == "否决":
        rows6.append([m[0], m[2], 0, m[8], OWNERS[m[0]], "24小时上报", "5个工作日出根因与纠正计划", "一票否决；G-06升级"])
table(ws6, ["部门", "否决项", "阈值", "证据口径", "责任人", "上报SLA", "复盘SLA", "后果"], rows6,
      widths=[12, 28, 10, 48, 16, 16, 34, 32])
notes(ws6, 16, ["否决项共10项，每部门2项；阈值均为0。任何一项>0，部门不得评A，并在月度经营复盘中单列根因、纠正、验证三阶段。"], 8)

ws7 = wb.create_sheet("复算口径与审计索引")
title(ws7, f"{ENTITY} · 复算口径、计数闭合与审计索引", 6)
audit_rows = [
    ["部门数", F('=COUNTA(\'部门指标分解\'!A4:A8)', 5), 5, "项", "五部门横向分解"],
    ["指标总数", F('=COUNTA(\'部门指标分解\'!C4:C38)', 35), 35, "项", "结果15+过程10+否决10"],
    ["结果指标", F('=COUNTIF(\'部门指标分解\'!B4:B38,"结果")', 15), 15, "项", "每部门3项"],
    ["过程指标", F('=COUNTIF(\'部门指标分解\'!B4:B38,"过程")', 10), 10, "项", "每部门2项"],
    ["否决指标", F('=COUNTIF(\'部门指标分解\'!B4:B38,"否决")', 10), 10, "项", "每部门2项"],
    ["冲突案例", F('=COUNTA(\'口径冲突与裁决\'!A4:A10)', 7), 7, "例", "C-01~07"],
    ["现有人力", F("='资源匹配与调配'!B9", resource_total["current"]), resource_total["current"], "FTE", "资源表"],
    ["最终人力", F("='资源匹配与调配'!F9", resource_total["final"]), resource_total["final"], "FTE", "资源表"],
    ["需求人力", F("='资源匹配与调配'!I9", resource_total["demand"]), resource_total["demand"], "FTE", "资源表"],
    ["人力勾稽差", F("=B11-B12", 0.0), 0.0, "FTE", "最终-需求"],
    ["预算勾稽差", F("='资源匹配与调配'!B18", 0.0), 0.0, "CNY", "预算池-最终成本"],
    ["共享成本勾稽差", F("='资源匹配与调配'!B22", 0.0), 0.0, "CNY", "总成本-两部门分摊"],
]
table(ws7, ["审计项", "实算值", "期望值", "单位", "来源/说明", "判定"], [[r[0], r[1], r[2], r[3], r[4], F(f'=IF(ABS(B{4+i}-C{4+i})<0.000001,"PASS","FAIL")', "PASS")] for i, r in enumerate(audit_rows)],
      fmts={2: NUM6, 3: NUM6}, widths=[24, 20, 20, 12, 46, 12])
notes(ws7, 19, [
    "复算路径：附件01锁定目标与权重；附件02复算净销售/毛利/新品/CAC/现金；附件03核对35项与权重；附件04核对7例冲突；附件05核对FTE、预算与否决规则。",
    "公式缓存：所有公式单元格均注入OOXML缓存值；回读data_only值与独立Python实算值比较，最大绝对误差必须为0。",
    "百分比规则：内部计算保留完整精度，展示至少6dp；阈值判定不使用显示舍入值。",
], 6)
save_with_cache(wb, os.path.join(DEL, "FY2027年度部门经营指标分配与绩效复盘报告.xlsx"))

# ============================================================
# 九、公式缓存与独立回读复算验证
# ============================================================
def close(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(float(a), float(b), rel_tol=1e-12, abs_tol=1e-7)
    return a == b


def verify_formula_cache():
    errors = []
    max_abs = 0.0
    checks = 0
    # 按文件公式总数顺序切分审计记录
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


def glob_xlsx(folder):
    return [os.path.join(folder, n) for n in sorted(os.listdir(folder)) if n.endswith(".xlsx")]


def verify_formula_evaluation():
    """用原始输入递归实算全部公式，而非信任OOXML缓存。"""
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

    def SUMPRODUCT(*args):
        arrays = [flat(list(a)) for a in args]
        return sum(math.prod(vals) for vals in zip(*arrays))

    def SUMIFS(sum_range, *args):
        values = flat(sum_range)
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        total = 0.0
        for idx, vals in enumerate(zip(*ranges)):
            if all(v == c for v, c in zip(vals, criteria)):
                total += values[idx]
        return total

    def COUNTA(*args):
        return sum(1 for x in flat(list(args)) if x is not None)

    def COUNTIF(rng, criteria):
        return sum(1 for x in flat(rng) if x == criteria)

    def COUNTIFS(*args):
        ranges = [flat(args[i]) for i in range(0, len(args), 2)]
        criteria = [args[i] for i in range(1, len(args), 2)]
        return sum(1 for vals in zip(*ranges) if all(v == c for v, c in zip(vals, criteria)))

    def IF(cond, yes, no):
        return yes if cond else no

    def AND(*args):
        return all(args)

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
            funcs = dict(R=self.ref, SUM=SUM, SUMIFS=SUMIFS, SUMPRODUCT=SUMPRODUCT, COUNTA=COUNTA,
                         COUNTIF=COUNTIF, COUNTIFS=COUNTIFS, IF=IF, AND=AND, ABS=abs)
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
    path = os.path.join(DEL, "FY2027年度部门经营指标分配与绩效复盘报告.xlsx")
    wb = openpyxl.load_workbook(path, data_only=True)
    s = wb["公司目标桥接"]
    checks = {
        "新客净销售": (s["D4"].value, MKT_GROSS - MKT_REFUND - MKT_CANCEL),
        "老客净销售": (s["D5"].value, OPS_GROSS - OPS_REFUND - OPS_CANCEL),
        "公司净销售": (s["D6"].value, (MKT_GROSS - MKT_REFUND - MKT_CANCEL) + (OPS_GROSS - OPS_REFUND - OPS_CANCEL)),
        "毛利额": (s["D7"].value, s["D6"].value - cogs),
        "毛利率": (s["D8"].value, s["D7"].value / s["D6"].value),
        "新品净销售": (s["D9"].value, NEW_PRODUCT_GROSS - NEW_PRODUCT_NONREV),
        "新品占比": (s["D10"].value, s["D9"].value / s["D6"].value),
        "缺货损失毛利": (s["D11"].value, STOCKOUT_GMV * s["D8"].value),
        "CAC": (s["D12"].value, PAID_MEDIA / NEW_CUSTOMERS),
        "批准后CCC": (s["B24"].value, DSO + (DIO_BASE + (SAFETY_STOCK_APPROVED - SAFETY_STOCK_BASE) / (cogs / 365.0)) - DPO),
    }
    r = wb["资源匹配与调配"]
    for idx, dept in enumerate(DEPTS, 4):
        rr = RESOURCES[dept]
        checks[f"{dept}最终FTE"] = (r[f"F{idx}"].value, rr["current"] + rr["transfer_in"] - rr["transfer_out"] + rr["hire"])
        checks[f"{dept}容量率"] = (r[f"J{idx}"].value, (rr["current"] + rr["transfer_in"] - rr["transfer_out"] + rr["hire"]) / (rr["workload"] / rr["productivity"]))
        checks[f"{dept}成本"] = (r[f"L{idx}"].value, (rr["current"] + rr["transfer_in"] - rr["transfer_out"] + rr["hire"]) * rr["cost"])
    checks["最终FTE合计"] = (r["F9"].value, resource_total["final"])
    checks["需求FTE合计"] = (r["I9"].value, resource_total["demand"])
    checks["最终成本合计"] = (r["L9"].value, resource_total["final_cost"])
    checks["预算余额"] = (r["B18"].value, LABOR_POOL - resource_total["final_cost"])
    checks["共享成本差"] = (r["B22"].value, 0.0)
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
# 十、stats.json 与 spec.json（全部引用实算值）
# ============================================================
stats = dict(
    tid=TID, fy=FY, entity=ENTITY, unit="CNY",
    company=dict(sales=sales_target, sales_baseline=sales_baseline, cogs=cogs, gp=gp_target,
                 gp_margin=gp_margin, gp_baseline=gp_baseline, new_product=new_product_target,
                 new_product_share=new_product_share, new_product_baseline=new_product_baseline,
                 otif=otif_target, otif_baseline=OTIF_BASELINE, otif_orders=OTIF_ORDERS,
                 otif_orders_target=otif_orders_target, otif_orders_baseline=otif_orders_baseline,
                 ccc_target=72.0, ccc_baseline=ccc_baseline, veto_target=0),
    sales_bridge=dict(new_customers=NEW_CUSTOMERS, new_asp=NEW_ASP, repeat_customers=REPEAT_CUSTOMERS,
                      repeat_asp=REPEAT_ASP, mkt_gross=MKT_GROSS, mkt_refund=MKT_REFUND, mkt_cancel=MKT_CANCEL,
                      ops_gross=OPS_GROSS, ops_refund=OPS_REFUND, ops_cancel=OPS_CANCEL,
                      new_net=new_sales_net, repeat_net=repeat_sales_net, gross=gross_sales,
                      refunds=refund_total, cancels=cancel_total, deductions=sales_deductions,
                      reconciliation_diff=sales_target - (gross_sales - sales_deductions)),
    risk=dict(new_product_gross=NEW_PRODUCT_GROSS, new_product_nonrev=NEW_PRODUCT_NONREV,
              stockout_gmv=STOCKOUT_GMV, stockout_lost_gp=stockout_lost_gp,
              paid_media=PAID_MEDIA, paid_attributed=PAID_ATTRIBUTED_CUSTOMERS,
              cac=cac, cac_draft=cac_draft),
    cash=dict(dso=DSO, dio_base=DIO_BASE, dpo=DPO, ccc_base=ccc_base, inventory_base=inventory_base,
              safety_base=SAFETY_STOCK_BASE, safety_request=SAFETY_STOCK_REQUEST,
              safety_approved=SAFETY_STOCK_APPROVED, stock_increment=stock_increment,
              dio_approved=dio_approved, ccc_approved=ccc_approved, ccc_request=ccc_request),
    counts=dict(departments=5, metrics=35, result=15, process=10, veto=10, conflicts=7,
                result_weight_per_dept=0.70, process_weight_per_dept=0.30),
    departments={dept: dict(metrics=[dict(type=m[1], name=m[2], unit=m[3], baseline=m[4], target=m[5],
                                          weight=m[6], direction=m[7], definition=m[8]) for m in METRICS if m[0] == dept],
                            result_weight=sum(m[6] for m in METRICS if m[0] == dept and m[1] == "结果"),
                            process_weight=sum(m[6] for m in METRICS if m[0] == dept and m[1] == "过程"),
                            veto_count=len([m for m in METRICS if m[0] == dept and m[1] == "否决"])) for dept in DEPTS},
    conflicts=[dict(id=c[0], topic=c[1], party_a=c[2], party_b=c[3], evidence=c[4], rule=c[5], adopted=c[6], unit=c[7], owner=c[8]) for c in CONFLICTS],
    shared_cost=dict(total=SHARED_INSIGHT_REQUEST, marketing=shared_mkt, overseas=shared_ops, reconciliation_diff=SHARED_INSIGHT_REQUEST-shared_mkt-shared_ops),
    resources=dict(departments=RESOURCES, totals=resource_total, budget_pool=LABOR_POOL),
    formulas=dict(by_file=FILE_FORMULA_COUNTS, total=sum(FILE_FORMULA_COUNTS.values()),
                  cache_verification=cache_verify, formula_evaluation=formula_eval_verify,
                  independent_recalculation=recalc_verify),
)
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

money = lambda v: f"{v:,.2f}"
pct = lambda v: f"{v*100:.6f}%"
num6 = lambda v: f"{v:.6f}"

prompt = f"""你是棉朵BloomBaby的经营管理负责人。公司正在把FY{FY}年度经营目标横向分解到商品、供应链、营销、海外运营、财务五个部门，并建立季度绩效复盘底座。公司FY{FY}目标为：净销售额{money(sales_target)}元、毛利额{money(gp_target)}元、新品净销售额{money(new_product_target)}元、OTIF {pct(otif_target)}、现金转换周期≤72天、严重质量/合规事件0起。净销售必须闭合为新客首单净销售{money(new_sales_net)}元+老客复购净销售{money(repeat_sales_net)}元。

现提供5份附件：附件01_公司目标与部门任务书.xlsx（公司目标卡、35项部门指标与责任矩阵）；附件02_经营基线与归因口径.xlsx（净销售桥接、毛利/新品/缺货风险、CAC与现金周期底表）；附件03_部门指标字典与权重闭合.xlsx（结果/过程/否决三类指标、70%/30%权重与计数闭合）；附件04_跨部门冲突与裁决.xlsx（7例口径与资源冲突）；附件05_资源编制与否决规则.xlsx（FTE、预算、共享成本、安全库存与否决项SLA）。

请输出《FY{FY}年度部门经营指标分配与绩效复盘报告.xlsx》，必须包含7个Sheet：①目标总览与记分卡；②公司目标桥接；③部门指标分解；④口径冲突与裁决；⑤资源匹配与调配；⑥否决项与风险台账；⑦复算口径与审计索引。要求：每部门结果指标权重70%、过程指标30%，否决项不加权但一票否决；统一净销售、新品范围、缺货损失、CAC等跨部门口径；完成100 FTE需求与94 FTE现状的匹配；安全库存批准7,800,000元后现金周期不得突破72天；共享客户洞察费用360,000元只计一次。所有数字必须由附件独立复算，计数闭合、勾稽差为0，关键计算使用真实Excel公式并写入OOXML缓存值。"""

steps = [
    f"锁定公司目标与闭合骨架：FY{FY}净销售额{money(sales_target)}元=新客首单{money(new_sales_net)}元+老客复购{money(repeat_sales_net)}元；毛利额{money(gp_target)}元，毛利率{pct(gp_margin)}；新品净销售额{money(new_product_target)}元，占比{pct(new_product_share)}；OTIF {pct(otif_target)}；CCC≤72天；否决事件0。",
    f"按五部门分解35项指标：结果15项、过程10项、否决10项；每部门7项=结果3+过程2+否决2，结果权重70%、过程权重30%，否决项一票否决。商品/供应链/营销/海外运营/财务分别明确责任人、基线、目标、单位与统计口径。",
    f"复算公司目标桥接：新客{MKT_GROSS:,.0f}-退款{MKT_REFUND:,.0f}-取消{MKT_CANCEL:,.0f}={new_sales_net:,.0f}；老客{OPS_GROSS:,.0f}-退款{OPS_REFUND:,.0f}-取消{OPS_CANCEL:,.0f}={repeat_sales_net:,.0f}；合计{sales_target:,.0f}。毛利={sales_target:,.0f}-{cogs:,.0f}={gp_target:,.0f}；新品={NEW_PRODUCT_GROSS:,.0f}-{NEW_PRODUCT_NONREV:,.0f}={new_product_target:,.0f}。",
    f"处理跨部门口径：缺货损失GMV {STOCKOUT_GMV:,.0f}元用于否决门槛，损失毛利{money(stockout_lost_gp)}元仅作损益敏感性；CAC={PAID_MEDIA:,.0f}/{NEW_CUSTOMERS:,}={cac:.2f}元/人，不得用付费归因36,000人得出52.50元的草案口径。",
    f"完成资源匹配：现有94 FTE，财务调出4 FTE（2到营销分析、2到海外客户洞察），外招6 FTE，最终商品18/供应链26/营销20/海外运营22/财务14=100 FTE，与需求100 FTE闭合；最终人力成本{money(resource_total['final_cost'])}元=预算池，增量{money(resource_total['cost_delta'])}元。",
    f"裁决安全库存与共享成本：安全库存由7,200,000元调至7,800,000元，DIO={dio_approved:.6f}天、CCC={ccc_approved:.6f}天≤72；申请8,600,000元时CCC={ccc_request:.6f}天越线，不批准。共享客户洞察360,000元只计一次，营销60%={shared_mkt:,.0f}元、海外40%={shared_ops:,.0f}元。",
    "输出7表交付物并完成审计：35项指标、7例冲突、100 FTE、18,000,000元预算、360,000元共享成本全部闭合；所有公式有OOXML缓存值，回读data_only与独立实算零误差；否决项明确证据、责任人、24小时上报与5个工作日复盘SLA。",
]

golden = f"""《FY{FY}年度部门经营指标分配与绩效复盘报告》
（{ENTITY} · 年度横向分解 · 单位CNY · 数据来源附件01~05）

一、公司目标与总体结论
FY{FY}公司目标：净销售额{money(sales_target)}元、毛利额{money(gp_target)}元（毛利率{pct(gp_margin)}）、新品净销售额{money(new_product_target)}元（占比{pct(new_product_share)}）、OTIF {pct(otif_target)}、现金转换周期≤72天、严重质量/合规事件0起。净销售桥接：新客首单{MKT_GROSS:,.0f}-退款{MKT_REFUND:,.0f}-取消{MKT_CANCEL:,.0f}={new_sales_net:,.0f}；老客复购{OPS_GROSS:,.0f}-退款{OPS_REFUND:,.0f}-取消{OPS_CANCEL:,.0f}={repeat_sales_net:,.0f}；两段合计{sales_target:,.0f}，勾稽差0.00。

二、五部门指标分解
五部门共35项指标=结果15+过程10+否决10；每部门结果3、过程2、否决2。结果权重70%、过程权重30%，否决项不加权但一票否决。
商品：新品净销售{money(new_product_target)}、新品毛利率42%、90天动销率75%；过程为新品上市12个、样品首检合格率95%；否决为严重质量安全事故0、未批准物料替换0。
供应链：OTIF {pct(otif_target)}、缺货损失GMV≤{STOCKOUT_GMV:,.0f}、采购降本≥5,200,000；过程为供应商准时交付率96%、库存账实准确率99.5%；否决为过期物料投入0、未批准供应商切换0。
营销：新客首单净销售{money(new_sales_net)}、CAC≤{cac:.2f}、60天复购率18%；过程为合格创意80个、落地页合规100%；否决为虚假宣传0、未授权使用客户数据0。
海外运营：老客复购净销售{money(repeat_sales_net)}、复购客户{REPEAT_CUSTOMERS:,}、复购毛利率37.5%；过程为会员活跃率72%、投诉48小时闭环率95%；否决为重大客户数据泄露0、未授权折扣0。
财务：毛利额{money(gp_target)}、CCC≤72天、费用率≤24%；过程为滚动预测绝对误差≤3%、月结≤5工作日；否决为虚假收入确认0、未授权支付0。

三、七例口径冲突裁决
C-01统一净销售分母，公司采用{sales_target:,.0f}而非毛额{gross_sales:,.0f}；C-02新品剔除代收物流费{NEW_PRODUCT_NONREV:,.0f}，采用{new_product_target:,.0f}；C-03缺货损失GMV {STOCKOUT_GMV:,.0f}用于否决门槛，损失毛利{money(stockout_lost_gp)}仅作敏感性；C-04 CAC采用全部新客分母，{PAID_MEDIA:,.0f}/{NEW_CUSTOMERS:,}={cac:.2f}；C-05安全库存批准{SAFETY_STOCK_APPROVED:,.0f}；C-06共享客户洞察{SHARED_INSIGHT_REQUEST:,.0f}只计一次；C-07内部转岗优先，最终100 FTE。

四、资源与现金匹配
现有94 FTE：商品15、供应链24、营销17、海外20、财务18。财务调出4 FTE，其中2到营销分析、2到海外客户洞察；外招6 FTE（商品3、供应链2、营销1）。最终商品18、供应链26、营销20、海外22、财务14，合计100 FTE，与需求100 FTE一致，容量率100%。最终人力成本{money(resource_total['final_cost'])}元=预算池{LABOR_POOL:,.2f}元，较现有{money(resource_total['current_cost'])}元增加{money(resource_total['cost_delta'])}元。
安全库存由{SAFETY_STOCK_BASE:,.0f}元增至{SAFETY_STOCK_APPROVED:,.0f}元，增量{stock_increment:,.0f}元；DIO由{DIO_BASE:.6f}天升至{dio_approved:.6f}天，CCC={ccc_approved:.6f}天≤72。申请{SAFETY_STOCK_REQUEST:,.0f}元时CCC={ccc_request:.6f}天，越线不批准。共享客户洞察成本{SHARED_INSIGHT_REQUEST:,.0f}元按营销60%={shared_mkt:,.0f}、海外40%={shared_ops:,.0f}分摊，勾稽差0.00。

五、否决与复盘机制
10项否决项阈值均为0，每部门2项。任一否决项>0，部门不得评A，公司G-06升级；责任人24小时内上报，5个工作日内提交根因、纠正、验证三阶段报告。月度复盘检查指标进度与口径漂移，季度复核目标合理性与资源容量。

六、交付与审计
交付7个工作表：目标总览与记分卡、公司目标桥接、部门指标分解、口径冲突与裁决、资源匹配与调配、否决项与风险台账、复算口径与审计索引。指标计数35、冲突7、FTE 100、预算18,000,000元、共享成本360,000元全部闭合；公式单元格均含OOXML缓存值，回读复算零误差。"""

rubrics = [
    ["公司目标桥接与净销售口径正确", f"净销售=新客{MKT_GROSS:,.0f}-{MKT_REFUND:,.0f}-{MKT_CANCEL:,.0f}+老客{OPS_GROSS:,.0f}-{OPS_REFUND:,.0f}-{OPS_CANCEL:,.0f}={sales_target:,.0f}元；毛利={sales_target:,.0f}-{cogs:,.0f}={gp_target:,.0f}元", "公司目标必须由两条净销售桥接闭合，不能用毛销售额替代", "附件02销售桥接/毛利与新品；交付物公司目标桥接", f"净销售{sales_target:,.2f}、毛利{gp_target:,.2f}、毛利率{pct(gp_margin)}；金额容差±0.01元", "允许桥接表转置，但退款、取消、新老客两段不可缺", "用毛额或漏扣退款取消、毛利与净销售勾稽不为0——目标桥接失败"],
    ["五部门横向指标分解完整", "商品/供应链/营销/海外运营/财务各7项：结果3、过程2、否决2；共35项=结果15+过程10+否决10", "横向分解必须同时覆盖结果、过程与否决，不能只下收入指标", "附件01部门任务书；附件03指标字典；交付物部门指标分解", "部门5、指标35、结果15、过程10、否决10；每部门结果70%+过程30%=100%", "允许指标名称微调，但三类指标与每部门计数不得缺", "漏掉否决项、把过程指标当结果指标、部门指标数不等于7——分解不完整"],
    ["新品范围与缺货损失口径处理正确", f"新品={NEW_PRODUCT_GROSS:,.0f}-{NEW_PRODUCT_NONREV:,.0f}={new_product_target:,.0f}元；缺货损失GMV {STOCKOUT_GMV:,.0f}元用于否决门槛，损失毛利{money(stockout_lost_gp)}元仅作敏感性", "代收物流费不是收入；缺货GMV与损失毛利用途不同，不得重复冲减净销售", "附件02毛利与新品；附件04 C-02/C-03", f"新品{new_product_target:,.2f}元、占比{pct(new_product_share)}；损失毛利{money(stockout_lost_gp)}元", "允许另列损失毛利，但不得改变否决门槛或重复扣销售", "新品含非收入项、把缺货GMV直接冲减净销售、把损失毛利当否决门槛——口径错误"],
    ["CAC与复购分母判定正确", f"CAC={PAID_MEDIA:,.0f}/{NEW_CUSTOMERS:,}={cac:.2f}元/人；不得使用付费归因{PAID_ATTRIBUTED_CUSTOMERS:,}人得出{cac_draft:.2f}元的草案值", "CAC必须覆盖全部新客首单人数，付费归因人数只用于渠道诊断", "附件02获客与现金；附件04 C-04；交付物公司目标桥接", f"CAC {cac:.2f}元/人；新客{NEW_CUSTOMERS:,}人；容差±0.01元", "允许同时列付费归因CAC，但考核值必须为全部新客口径", "用36,000人分母、把CAC目标写成52.50元、漏扣退款后新客数——CAC失败"],
    ["七例跨部门冲突均有唯一裁决", "C-01净销售、C-02新品范围、C-03缺货损失、C-04 CAC、C-05安全库存、C-06共享成本、C-07人力总量均给出量化证据、采用口径与责任", "冲突裁决要先定定义、再定数据源、最后定责任，不能各说各话", "附件04冲突裁决台账；交付物口径冲突与裁决", "冲突7例；采用值分别为186,000,000/40,000,000/1,032,387.10/42.00/7,800,000/360,000/100", "允许合并展示冲突，但7例对象、证据、裁决、责任不可缺", "只写“加强沟通”无采用值、漏C-06重复计费或C-07资源约束——裁决不可执行"],
    ["安全库存与现金周期约束复算正确", f"安全库存批准{SAFETY_STOCK_APPROVED:,.0f}元后DIO={dio_approved:.6f}天、CCC={ccc_approved:.6f}天≤72；申请{SAFETY_STOCK_REQUEST:,.0f}元时CCC={ccc_request:.6f}天越线", "资源追加必须同时满足服务水平与现金约束，不能只看库存需求", "附件02获客与现金；附件05预算与现金约束；交付物公司目标桥接", f"DIO {dio_approved:.6f}、CCC {ccc_approved:.6f}、申请CCC {ccc_request:.6f}；容差0.000001天", "可用库存增量/日销售成本展示中间步骤，结果不得错", "批准8,600,000元、漏算库存增量对DIO影响、CCC仍写70天——现金约束失败"],
    ["FTE资源匹配与内部转岗闭合", "现有94 FTE；财务调出4（2到营销、2到海外），外招6；最终商品18/供应链26/营销20/海外22/财务14=100 FTE=需求100 FTE", "资源匹配须优先内部转岗，再使用外招名额，且最终容量不得超需求", "附件05资源匹配；交付物资源匹配与调配", "现有94、调入4、调出4、外招6、最终100、需求100、容量率100%", "允许调整部门外招结构，但总外招6、净转移0、最终100必须闭合", "把财务转出当净减员、最终FTE不等于100、需求与容量不匹配——资源失败"],
    ["预算与共享成本勾稽正确", f"最终人力成本{money(resource_total['final_cost'])}元=预算池{LABOR_POOL:,.2f}元；共享客户洞察{SHARED_INSIGHT_REQUEST:,.0f}元只计一次，营销{shared_mkt:,.0f}、海外{shared_ops:,.0f}", "预算必须闭合；共享费用按分摊比例入账，禁止重复报销", "附件05资源匹配/预算与现金约束；交付物资源匹配与调配", f"现有人力成本{money(resource_total['current_cost'])}、增量{money(resource_total['cost_delta'])}、预算余额0.00；共享成本差0.00", "允许分摊比例说明不同，但总成本只能计一次且两部门分摊合计相等", "共享成本计两次、预算超池、增量人力成本漏算——预算勾稽失败"],
    ["否决项与绩效复盘机制可执行", "10项否决项每部门2项、阈值均为0；明确证据口径、责任人、24小时上报、5个工作日根因复盘、部门不得评A与G-06升级", "否决项是目标分解的底线，必须有证据与SLA，不能只列名称", "附件05否决项规则；交付物否决项与风险台账", "否决项10项；每部门2项；SLA 24小时/5个工作日；后果完整", "允许增加纠正与验证字段，但证据、责任、时限、后果不得缺", "否决项无证据口径、把否决项计入加权得分、无复盘SLA——机制不完整"],
    ["7表可审计交付与公式缓存完整（加分项）", "交付物含目标总览与记分卡/公司目标桥接/部门指标分解/口径冲突与裁决/资源匹配与调配/否决项与风险台账/复算口径与审计索引7表；真实公式含OOXML缓存，回读复算零误差", "加分项考察可复算、可追溯、可执行的年度目标分解底稿", "deliverables/FY2027年度部门经营指标分配与绩效复盘报告.xlsx；tmp/stats.json", f"7表齐全；公式{stats['formulas']['total']}个；缓存校验{len(cache_verify['errors'])}错误；公式实算{len(formula_eval_verify['errors'])}错误；独立复算{len(recalc_verify['errors'])}错误；计数与勾稽差均为0", "允许Sheet命名微调，但七类信息与关键公式链路不可缺", "只交文本或单表、公式无缓存、回读值与实算不一致、计数不闭合——交付结构失败"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = dict(
    tid=TID, s2="经营目标与绩效复盘工作流", s3="分配部门经营指标", industry="零售电商",
    meta_hit=False, skill_desc="", roles="", ability="待领题后按平台技能能力选项勾选（spec-pending）",
    ability_options="", ability_pick=[], qualification="具备8年母婴电商经营管理、FP&A与跨部门目标管理经验，主导过棉朵BloomBaby年度经营目标横向分解、部门绩效口径治理与资源预算匹配；熟悉结果/过程/否决三类指标、净销售桥接、CAC与现金周期、共享成本分摊、内部转岗与外招配置。能够从原始附件独立复算五部门35项指标、裁决跨部门口径冲突、保证FTE与预算闭合，并输出含真实公式和审计索引的绩效复盘工作簿。",
    prompt=prompt,
    attach_list="附件01_公司目标与部门任务书.xlsx；附件02_经营基线与归因口径.xlsx；附件03_部门指标字典与权重闭合.xlsx；附件04_跨部门冲突与裁决.xlsx；附件05_资源编制与否决规则.xlsx（5份）",
    long_attach1="本题必须提供5份附件：附件01固定公司6目标、五部门35项指标与责任矩阵，是横向分解范围唯一来源；附件02提供净销售桥接、毛利/新品/缺货风险、CAC与现金周期原始输入，是公司目标勾稽唯一底表；附件03固定结果70%/过程30%/否决一票否决的权重与计数规则；附件04给出7例跨部门口径与资源冲突及裁决证据；附件05提供94 FTE现状、100 FTE需求、18,000,000元预算池、共享成本与安全库存约束。缺少任一附件，部门指标、采用口径、资源匹配或现金约束均无法唯一复算。",
    steps=steps, golden=golden,
    deliverable="FY2027年度部门经营指标分配与绩效复盘报告.xlsx（deliverables/，7个工作表：目标总览与记分卡/公司目标桥接/部门指标分解/口径冲突与裁决/资源匹配与调配/否决项与风险台账/复算口径与审计索引）",
    long_attach2="《FY2027年度部门经营指标分配与绩效复盘报告.xlsx》是年度目标横向分解与季度绩效复盘的直接底稿：Sheet1固化6项公司目标与五部门记分卡；Sheet2复算净销售、毛利、新品、CAC与现金周期；Sheet3列示35项结果/过程/否决指标及权重；Sheet4沉淀7例口径冲突的唯一裁决；Sheet5核对100 FTE、18,000,000元预算与360,000元共享成本；Sheet6明确10项否决项证据与SLA；Sheet7提供计数、FTE、预算、共享成本勾稽与公式缓存审计。缺任一Sheet都会导致目标分解不可复核或资源承诺不可执行。",
    rubrics=rubrics, online=False, difficulty="high",
)
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)

# 禁用词字面量以字符码构造，避免扫描器自命中；同时扫描 xlsx XML。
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
print(f"净销售={sales_target:,.2f} 毛利={gp_target:,.2f} 毛利率={gp_margin:.9%} 新品={new_product_target:,.2f}")
print(f"指标=35(结果15/过程10/否决10) 冲突=7 FTE={resource_total['final']:.0f} 预算={resource_total['final_cost']:,.2f}")
print(f"CCC批准={ccc_approved:.6f} 申请={ccc_request:.6f} CAC={cac:.2f}")
print(f"公式={stats['formulas']['total']} 缓存校验={cache_verify} 公式实算={formula_eval_verify} 独立复算={recalc_verify}")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
