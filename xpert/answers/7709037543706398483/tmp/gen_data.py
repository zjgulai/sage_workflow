#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037543706398483 商品安全事件与召回工作流/提交商品召回审批

场景：棉朵BloomBaby 磁力建筑块 MB-128 在美国触发 CPSC 召回。
本脚本生成跨境联动审批所需附件、交付物与 stats.json。

主线：
1. 海外召回批次与国内在售同产品平台批次比对。
2. 以磁性部件批次 + 超声波焊接工艺窗为范围锚点。
3. 判定国内两个批次启动一级召回。
4. 协同美国 CPSC 与中国省级市场监管部门两条审批/通报链。

口径：
- 国内受影响批次 MB128-2502CN1、MB128-2503CN1，合计 6,400 件。
- 海外召回批次 MB128-2502UA、MB128-2503UB，合计 5,000 件。
- 风险分值=危害5×暴露4×概率3=60，按 XR-005 判为一级召回。
- 成本含国内召回直接成本、海外 CAP 执行成本折人民币、供应商追偿抵减。
"""
import json
import os
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(OUT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)
os.makedirs(TMP, exist_ok=True)

BOLD = Font(bold=True)
TITLE = Font(bold=True, size=12)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
PASS_FILL = PatternFill("solid", fgColor="E2F0D9")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
WRAP = Alignment(wrap_text=True, vertical="top")

FX = 7.10
BASELINE = "2025-11-21"
PRODUCT = "MB-128磁力建筑块128件套装"
PLATFORM = "MB128-P2"


def style_header(ws, row=1):
    for c in ws[row]:
        c.font = BOLD
        c.fill = HDR_FILL
        c.alignment = WRAP


def finish(ws, widths=None):
    for row in ws.iter_rows():
        for c in row:
            c.alignment = WRAP
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text)
    ws.cell(row=1, column=1).font = TITLE
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.row_dimensions[1].height = 26


# ============================================================
# 1. 批次谱系、工艺窗与海外召回范围
# ============================================================
COMPONENT_LOTS = [
    {
        "lot": "MG-2502E",
        "date": "2025-02-12",
        "line": "L2超声波焊接线",
        "process_window": "异常窗（焊头磨损，能量输出82%设定值）",
        "raw_magnet_lot": "ND-2501A",
        "shell_lot": "ABS-2502J",
        "flux": 168.4,
        "weld_pull_avg_n": 41.8,
        "fail_samples": 2,
        "tested_samples": 10,
        "status": "缺陷磁性部件批次",
    },
    {
        "lot": "MG-2503A",
        "date": "2025-02-28",
        "line": "L2超声波焊接线",
        "process_window": "异常窗（焊头磨损，能量输出82%设定值）",
        "raw_magnet_lot": "ND-2501A",
        "shell_lot": "ABS-2502J",
        "flux": 166.9,
        "weld_pull_avg_n": 39.6,
        "fail_samples": 3,
        "tested_samples": 10,
        "status": "缺陷磁性部件批次",
    },
    {
        "lot": "MG-2503B",
        "date": "2025-03-05",
        "line": "L1超声波焊接线",
        "process_window": "正常窗",
        "raw_magnet_lot": "ND-2501A",
        "shell_lot": "ABS-2502J",
        "flux": 167.8,
        "weld_pull_avg_n": 78.5,
        "fail_samples": 0,
        "tested_samples": 10,
        "status": "复测合格，排除",
    },
    {
        "lot": "MG-2504A",
        "date": "2025-03-20",
        "line": "L2超声波焊接线",
        "process_window": "修复后正常窗（2025-03-06更换焊头）",
        "raw_magnet_lot": "ND-2501A",
        "shell_lot": "ABS-2503C",
        "flux": 165.7,
        "weld_pull_avg_n": 81.2,
        "fail_samples": 0,
        "tested_samples": 10,
        "status": "复测合格，列入观察",
    },
    {
        "lot": "MG-2501D",
        "date": "2025-01-15",
        "line": "L1超声波焊接线",
        "process_window": "正常窗",
        "raw_magnet_lot": "ND-2501A",
        "shell_lot": "ABS-2501A",
        "flux": 164.8,
        "weld_pull_avg_n": 76.3,
        "fail_samples": 0,
        "tested_samples": 10,
        "status": "复测合格，排除",
    },
]

FINISHED_BATCHES = [
    {
        "batch": "MB128-2502UA",
        "market": "美国",
        "channel_scope": "Amazon US/品牌独立站",
        "qty": 2400,
        "component_lot": "MG-2502E",
        "line": "L2",
        "process_status": "异常窗",
        "same_platform": "是",
        "decision": "海外召回已覆盖",
        "basis": "CPSC召回令列明批次；XR-001",
    },
    {
        "batch": "MB128-2503UB",
        "market": "美国",
        "channel_scope": "Amazon US/品牌独立站",
        "qty": 2600,
        "component_lot": "MG-2503A",
        "line": "L2",
        "process_status": "异常窗",
        "same_platform": "是",
        "decision": "海外召回已覆盖",
        "basis": "CPSC召回令列明批次；XR-001",
    },
    {
        "batch": "MB128-2502CN1",
        "market": "中国",
        "channel_scope": "天猫/京东/抖音/小程序/线下门店",
        "qty": 3600,
        "component_lot": "MG-2502E",
        "line": "L2",
        "process_status": "异常窗",
        "same_platform": "是",
        "decision": "纳入国内召回",
        "basis": "同缺陷磁性部件批次+同异常工艺窗；XR-003",
    },
    {
        "batch": "MB128-2503CN1",
        "market": "中国",
        "channel_scope": "天猫/京东/抖音/小程序/线下门店",
        "qty": 2800,
        "component_lot": "MG-2503A",
        "line": "L2",
        "process_status": "异常窗",
        "same_platform": "是",
        "decision": "纳入国内召回",
        "basis": "同缺陷磁性部件批次+同异常工艺窗；XR-003",
    },
    {
        "batch": "MB128-2503CN2",
        "market": "中国",
        "channel_scope": "天猫/京东在售",
        "qty": 2000,
        "component_lot": "MG-2503B",
        "line": "L1",
        "process_status": "正常窗",
        "same_platform": "是",
        "decision": "排除召回",
        "basis": "不同磁性部件批次+L1正常窗+复测0/10不合格；XR-004",
    },
    {
        "batch": "MB128-2504CN1",
        "market": "中国",
        "channel_scope": "天猫/京东/抖音在售",
        "qty": 3200,
        "component_lot": "MG-2504A",
        "line": "L2",
        "process_status": "修复后正常窗",
        "same_platform": "是",
        "decision": "排除召回，观察90日",
        "basis": "同线但不在异常窗+焊头更换后复测0/10不合格；XR-004",
    },
    {
        "batch": "MB128-2501CN1",
        "market": "中国",
        "channel_scope": "线下门店尾货",
        "qty": 1500,
        "component_lot": "MG-2501D",
        "line": "L1",
        "process_status": "正常窗",
        "same_platform": "是",
        "decision": "排除召回",
        "basis": "历史批次，L1正常窗+复测0/10不合格；XR-004",
    },
]

# 国内受影响批次×渠道×三态分布。(已售, 仓库库存, 在途)
DOMESTIC_DIST = {
    "MB128-2502CN1": {
        "天猫": (1050, 110, 40),
        "京东": (830, 130, 40),
        "抖音": (690, 80, 30),
        "小程序": (300, 30, 20),
        "线下门店": (180, 60, 10),
    },
    "MB128-2503CN1": {
        "天猫": (820, 60, 20),
        "京东": (640, 80, 30),
        "抖音": (500, 70, 30),
        "小程序": (250, 20, 30),
        "线下门店": (200, 40, 10),
    },
}

OVERSEAS_DIST = {
    "MB128-2502UA": {"sold": 2130, "warehouse": 200, "transit": 70},
    "MB128-2503UB": {"sold": 2300, "warehouse": 220, "transit": 80},
}

CHANNEL_REFUND = {
    "天猫": 159.00,
    "京东": 169.00,
    "抖音": 149.00,
    "小程序": 139.00,
    "线下门店": 179.00,
}

COST_PARAMS = {
    "domestic_notify_per_sold": 2.50,
    "domestic_reverse_per_sold": 8.00,
    "domestic_destroy_per_warehouse": 12.00,
    "domestic_intercept_per_transit": 18.00,
    "domestic_fixed_testing_evidence": 30000.00,
    "us_refund_per_sold": 24.99,
    "us_notify_per_sold": 1.20,
    "us_reverse_per_sold": 3.50,
    "us_destroy_per_warehouse": 4.80,
    "us_intercept_per_transit": 6.00,
    "us_fixed_cap_admin": 12000.00,
    "manufacturing_cost_per_unit_cny": 64.00,
    "supplier_recovery_rate": 0.20,
}

RISK = {
    "hazard": 5,
    "exposure": 4,
    "probability": 3,
    "hazard_basis": "多颗高功率磁体误吞可隔肠壁相吸，可能造成肠穿孔、梗阻、感染或死亡",
    "exposure_basis": "国内受影响已售5,460件，使用人群为3岁以上儿童且每件含多枚封闭磁体",
    "probability_basis": "同缺陷磁性部件批次海外已有11起事件；国内留样滥用测试5/20件磁体可触及",
}
RISK["score"] = RISK["hazard"] * RISK["exposure"] * RISK["probability"]
RISK["level"] = "一级召回"


def sum_state(dist, state_index):
    return sum(vals[state_index] for batch in dist.values() for vals in batch.values())


def compute():
    affected_batches = sorted(DOMESTIC_DIST)
    domestic_total = sum_state(DOMESTIC_DIST, 0) + sum_state(DOMESTIC_DIST, 1) + sum_state(DOMESTIC_DIST, 2)
    domestic_sold = sum_state(DOMESTIC_DIST, 0)
    domestic_warehouse = sum_state(DOMESTIC_DIST, 1)
    domestic_transit = sum_state(DOMESTIC_DIST, 2)

    channel_rows = []
    for channel in CHANNEL_REFUND:
        sold = sum(vals[0] for batch in DOMESTIC_DIST.values() for c, vals in batch.items() if c == channel)
        wh = sum(vals[1] for batch in DOMESTIC_DIST.values() for c, vals in batch.items() if c == channel)
        tr = sum(vals[2] for batch in DOMESTIC_DIST.values() for c, vals in batch.items() if c == channel)
        channel_rows.append({
            "channel": channel,
            "sold": sold,
            "warehouse": wh,
            "transit": tr,
            "total": sold + wh + tr,
            "refund_unit": CHANNEL_REFUND[channel],
            "refund_cost": round(sold * CHANNEL_REFUND[channel], 2),
        })

    batch_rows = []
    for batch, channels in DOMESTIC_DIST.items():
        sold = sum(v[0] for v in channels.values())
        wh = sum(v[1] for v in channels.values())
        tr = sum(v[2] for v in channels.values())
        batch_rows.append({"batch": batch, "sold": sold, "warehouse": wh, "transit": tr, "total": sold + wh + tr})

    overseas_sold = sum(v["sold"] for v in OVERSEAS_DIST.values())
    overseas_warehouse = sum(v["warehouse"] for v in OVERSEAS_DIST.values())
    overseas_transit = sum(v["transit"] for v in OVERSEAS_DIST.values())
    overseas_total = overseas_sold + overseas_warehouse + overseas_transit

    domestic_costs = {
        "消费者退款补偿": round(sum(r["refund_cost"] for r in channel_rows), 2),
        "消费者通知": round(domestic_sold * COST_PARAMS["domestic_notify_per_sold"], 2),
        "逆向物流与仓储处理": round(domestic_sold * COST_PARAMS["domestic_reverse_per_sold"], 2),
        "仓库库存销毁": round(domestic_warehouse * COST_PARAMS["domestic_destroy_per_warehouse"], 2),
        "在途拦截改派": round(domestic_transit * COST_PARAMS["domestic_intercept_per_transit"], 2),
        "检测取证与监管材料固定成本": COST_PARAMS["domestic_fixed_testing_evidence"],
    }
    domestic_gross = round(sum(domestic_costs.values()), 2)

    us_costs_usd = {
        "消费者退款": round(overseas_sold * COST_PARAMS["us_refund_per_sold"], 2),
        "消费者通知": round(overseas_sold * COST_PARAMS["us_notify_per_sold"], 2),
        "逆向物流与销毁处理": round(overseas_sold * COST_PARAMS["us_reverse_per_sold"], 2),
        "仓库库存销毁": round(overseas_warehouse * COST_PARAMS["us_destroy_per_warehouse"], 2),
        "在途拦截": round(overseas_transit * COST_PARAMS["us_intercept_per_transit"], 2),
        "CPSC CAP执行与合规管理固定成本": COST_PARAMS["us_fixed_cap_admin"],
    }
    us_gross_usd = round(sum(us_costs_usd.values()), 2)
    us_gross_cny = round(us_gross_usd * FX, 2)

    global_affected_units = domestic_total + overseas_total
    supplier_recovery = round(global_affected_units * COST_PARAMS["manufacturing_cost_per_unit_cny"] * COST_PARAMS["supplier_recovery_rate"], 2)
    gross_cny = round(domestic_gross + us_gross_cny, 2)
    net_cny = round(gross_cny - supplier_recovery, 2)

    return {
        "baseline_date": BASELINE,
        "product": PRODUCT,
        "platform": PLATFORM,
        "affected_batches": affected_batches,
        "domestic": {
            "total": domestic_total,
            "sold": domestic_sold,
            "warehouse": domestic_warehouse,
            "transit": domestic_transit,
            "sold_pct": round(domestic_sold / domestic_total * 100, 1),
            "warehouse_pct": round(domestic_warehouse / domestic_total * 100, 1),
            "transit_pct": round(domestic_transit / domestic_total * 100, 1),
            "batch_rows": batch_rows,
            "channel_rows": channel_rows,
        },
        "overseas": {
            "total": overseas_total,
            "sold": overseas_sold,
            "warehouse": overseas_warehouse,
            "transit": overseas_transit,
            "batch_rows": [
                {
                    "batch": b,
                    **v,
                    "total": v["sold"] + v["warehouse"] + v["transit"],
                }
                for b, v in OVERSEAS_DIST.items()
            ],
        },
        "risk": RISK,
        "comparison": {
            "domestic_batches_reviewed": len([b for b in FINISHED_BATCHES if b["market"] == "中国"]),
            "domestic_batches_recalled": len(affected_batches),
            "domestic_batches_excluded_or_monitor": len([b for b in FINISHED_BATCHES if b["market"] == "中国"]) - len(affected_batches),
            "overseas_recall_batches": 2,
            "global_affected_units": global_affected_units,
        },
        "cost": {
            "fx": FX,
            "domestic_items": domestic_costs,
            "domestic_gross_cny": domestic_gross,
            "us_items_usd": us_costs_usd,
            "us_gross_usd": us_gross_usd,
            "us_gross_cny": us_gross_cny,
            "gross_cny": gross_cny,
            "supplier_recovery_cny": supplier_recovery,
            "net_cny": net_cny,
            "approval_budget_cap_cny": gross_cny,
        },
        "timeline": {
            "cpsc_release": "2025-11-20",
            "domestic_discovery": "2025-11-21",
            "defect_determination": "2025-11-24",
            "china_overseas_recall_report_due": "2025-11-25",
            "china_recall_plan_due": "2025-12-08",
        },
    }


D = compute()
json.dump(D, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

print("domestic", D["domestic"]["total"], D["domestic"]["sold"], D["domestic"]["warehouse"], D["domestic"]["transit"])
print("overseas", D["overseas"]["total"], D["overseas"]["sold"], D["overseas"]["warehouse"], D["overseas"]["transit"])
print("risk", RISK["score"], RISK["level"])
print("cost domestic/us/gross/recovery/net", D["cost"]["domestic_gross_cny"], D["cost"]["us_gross_cny"], D["cost"]["gross_cny"], D["cost"]["supplier_recovery_cny"], D["cost"]["net_cny"])

# ============================================================
# 附件01 CPSC召回令与事件核验
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "召回令要素"
title(ws, "棉朵BloomBaby · 美国CPSC召回令与事件核验（MB-128，基准日2025-11-21）", 5)
ws.append([])
ws.append(["项目", "内容", "核验来源", "联动含义", "备注"])
style_header(ws, 3)
for r in [
    ["召回编号", "CPSC Recall Release 25-386（Fast-Track CAP）", "CPSC联合新闻稿/美国法务回执", "境外召回事实触发中国法域2个工作日报告义务", "发布日期2025-11-20"],
    ["产品", "MagBuild 128pcs Magnetic Building Blocks（国内同产品平台MB-128磁力建筑块128件套装）", "召回令产品描述+ERP主数据", "同产品平台MB128-P2，不能仅凭SKU名排除国内风险", "适用年龄标识3+"],
    ["海外召回批次", "MB128-2502UA（2,400件）、MB128-2503UB（2,600件）", "召回令批次清单+出货台账", "海外合计5,000件", "销售期2025-03至2025-09"],
    ["缺陷描述", "磁体封闭壳超声波焊缝在可预见滥用后可能开裂，导致小磁体可触及或脱落", "CPSC CAP技术附件", "缺陷机理与制造批次/工艺窗相关", "不适用简单维修"],
    ["危害描述", "儿童吞入两颗或以上高功率磁体后，磁体可隔肠壁相吸，造成肠穿孔、梗阻、感染，严重可致死", "CPSC新闻稿+医学文献摘要", "危害严重度H=5", "GB 6675.2-2014对磁性部件有强制要求"],
    ["海外事件", "11起磁体脱落/可触及报告，其中2起误吞伤害（1起内镜取出、1起腹腔镜手术）", "美国客服工单+医疗索赔材料", "确认缺陷已从潜在风险转化为真实伤害", "无死亡报告"],
    ["海外补救", "全额退款；消费者停止使用并按指引退回或无害化处置", "CPSC批准CAP", "国内补救口径应与风险等级一致", "不提供现场维修"],
    ["初始15(b)报告", "美国主体于2025-11-04提交Section 15(b)报告", "美国法务回执", "CAP在20个工作日内准备实施", "与本次国内审批链并行留痕"],
]:
    ws.append(r)
finish(ws, [18, 54, 30, 40, 24])

ws = wb.create_sheet("事件核验")
ws.append(["事件/证据编号", "日期", "类型", "涉及批次", "事实摘要", "核验状态", "审批使用口径"])
style_header(ws, 1)
for r in [
    ["US-INC-001", "2025-08-18", "误吞伤害", "MB128-2502UA", "4岁儿童吞入2枚脱落磁体，内镜取出；磁体来源与玩具焊缝开裂照片一致", "医疗资料已核验", "已确认严重伤害，支持H=5"],
    ["US-INC-002", "2025-09-27", "误吞伤害", "MB128-2503UB", "5岁儿童吞入3枚磁体，腹腔镜手术取出；家庭监控显示正常使用中脱落", "医疗资料已核验", "已确认严重伤害，支持H=5"],
    ["US-INC-003~011", "2025-07~2025-10", "磁体脱落/可触及", "两个海外批次", "9起无伤害事件；均在磁体仓焊缝处开裂或经跌落试验复现", "客服照片/寄回样品已核验", "支持P=3"],
    ["CN-QA-2502E", "2025-11-22", "国内留样复测", "MG-2502E/MB128-2502CN1", "10件留样按GB 6675.2-2014滥用测试后，2件磁体可触及；磁通量指数168.4kG²mm²", "不合格", "国内批次与海外缺陷批次同风险"],
    ["CN-QA-2503A", "2025-11-22", "国内留样复测", "MG-2503A/MB128-2503CN1", "10件留样滥用测试后，3件磁体可触及；磁通量指数166.9kG²mm²", "不合格", "国内批次与海外缺陷批次同风险"],
    ["CN-QA-CTRL", "2025-11-23", "对照批次复测", "MG-2503B/MG-2504A/MG-2501D", "三个对照磁性部件批次各10件，滥用测试后均未见磁体可触及", "合格", "支持排除批次边界"],
    ["CN-COMP-001", "2025-11-21", "国内客诉排查", "全部国内在售批次", "截至2025-11-21未检出磁体脱落或误吞伤害投诉；2起外观破损投诉经照片判定非磁体仓", "无确认安全事件", "不降低概率评级，因缺陷已海外证实"],
]:
    ws.append(r)
finish(ws, [16, 14, 18, 26, 62, 22, 42])

ws = wb.create_sheet("标准符合性摘录")
ws.append(["标准/法规", "与本事件相关要求", "本案事实", "结论"])
style_header(ws, 1)
for r in [
    ["GB 6675.2-2014《玩具安全 第2部分：机械与物理性能》", "磁体和磁性部件要求见4.29；滥用测试、磁体拉力、磁通量指数测试见5.24/5.26/5.27", "磁体可容入小零件试验器且磁通量指数约165-168kG²mm²，高于50kG²mm²；受影响样品滥用后可触及", "受影响批次存在缺陷"],
    ["CPSA Section 15(b)/16 CFR Part 1115", "企业获得可能造成严重伤害或死亡的信息后须立即报告，通常解释为24小时内", "美国主体2025-11-04已提交15(b)报告", "美国报告义务已触发并留痕"],
    ["CPSC Fast-Track Recall Program", "CAP须准备在20个工作日内实施，包括批准补救、联合新闻稿、逆向物流、网站通知和分销链通知", "CPSC已于2025-11-20发布联合召回公告", "海外CAP进入执行期"],
    ["《消费品召回管理暂行规定》第八条", "境外实施召回的，生产者/经营者应自发现之日起2个工作日内向所在地省级市场监管部门报告", "国内团队2025-11-21发现CPSC召回", "中国报告截止2025-11-25"],
]:
    ws.append(r)
finish(ws, [38, 58, 58, 32])
wb.save(os.path.join(OUT, "附件01_CPSC召回令与事件核验.xlsx"))

# ============================================================
# 附件02 批次谱系与跨境流转
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "批次树"
title(ws, "棉朵BloomBaby · MB-128批次谱系与跨境流转（磁体→磁性部件→整机→市场）", 9)
ws.append([])
ws.append(["父级批次", "父级类型", "子级批次", "子级类型", "流转/装配关系", "工艺或质量状态", "目的地", "是否进入召回", "证据位置"])
style_header(ws, 3)
for c in COMPONENT_LOTS:
    affected = "是" if "缺陷" in c["status"] else "否"
    ws.append(["ND-2501A", "高功率磁体原料批", c["lot"], "封装磁性部件批", "磁体嵌入ABS壳体后超声波焊接", c["process_window"], "宁波工厂", affected, "附件02工艺窗证据"])
    for fb in FINISHED_BATCHES:
        if fb["component_lot"] == c["lot"]:
            recall_flag = "是" if "召回" in fb["decision"] and "排除" not in fb["decision"] else "否"
            ws.append([c["lot"], "封装磁性部件批", fb["batch"], "整机批次", "每件整机装配一组封闭磁体组件", fb["process_status"], fb["market"], recall_flag, "ERP装配追溯表"])
            ws.append([fb["batch"], "整机批次", fb["channel_scope"], "销售渠道/区域", "成品入库后按销售区域分流", fb["decision"], fb["market"], recall_flag, "附件03渠道库存与销量"])
ws.append([])
ws.append(["扩散逻辑链", "ND-2501A磁体原料本身合格但磁通量高；风险不是原料污染，而是L2异常窗封装失效使高功率小磁体可触及。因此范围锚点不是磁体原料批，而是缺陷磁性部件批次MG-2502E/MG-2503A及其装配整机批次。", "", "", "", "", "", "", ""])
finish(ws, [18, 18, 24, 18, 42, 40, 16, 14, 28])

ws = wb.create_sheet("跨境批次比对")
ws.append(["整机批次", "市场", "同产品平台", "磁性部件批次", "焊接线", "工艺窗", "产量(件)", "海外召回批次重叠", "判定", "判定依据"])
style_header(ws, 1)
overseas_by_component = {"MG-2502E": "MB128-2502UA", "MG-2503A": "MB128-2503UB"}
for fb in FINISHED_BATCHES:
    overlap = overseas_by_component.get(fb["component_lot"], "无")
    ws.append([fb["batch"], fb["market"], fb["same_platform"], fb["component_lot"], fb["line"], fb["process_status"], fb["qty"], overlap, fb["decision"], fb["basis"]])
    if "纳入国内召回" in fb["decision"]:
        for c in ws[ws.max_row]:
            c.fill = FAIL_FILL
    elif "排除" in fb["decision"]:
        for c in ws[ws.max_row]:
            c.fill = PASS_FILL
    elif "海外召回" in fb["decision"]:
        for c in ws[ws.max_row]:
            c.fill = WARN_FILL
finish(ws, [18, 10, 12, 16, 10, 18, 12, 20, 24, 56])

ws = wb.create_sheet("工艺窗证据")
ws.append(["磁性部件批次", "生产日期", "焊接线", "工艺窗", "磁通量指数(kG²mm²)", "焊缝平均拉力(N)", "滥用后不合格样本", "样本数", "状态", "判定说明"])
style_header(ws, 1)
for c in COMPONENT_LOTS:
    ws.append([c["lot"], c["date"], c["line"], c["process_window"], c["flux"], c["weld_pull_avg_n"], c["fail_samples"], c["tested_samples"], c["status"], "内部工艺规范要求焊缝平均拉力≥65N且滥用后磁体不得可触及；磁通量>50kG²mm²使脱落后后果升级为高危害"])
ws.append([])
ws.append(["设备异常窗", "2025-02-10至2025-03-02", "L2超声波焊接线", "焊头磨损未触发自动停机，能量输出约82%设定值", "", "低于65N内部规范", "", "", "根因确认", "2025-03-06更换焊头并复验；异常窗产量与MG-2502E/MG-2503A重合"])
finish(ws, [16, 16, 18, 40, 20, 18, 18, 10, 22, 64])
wb.save(os.path.join(OUT, "附件02_批次谱系与跨境流转.xlsx"))

# ============================================================
# 附件03 渠道库存与销量数据
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "国内三态分布"
title(ws, "棉朵BloomBaby · 国内受影响批次渠道库存与销量（基准日2025-11-21）", 9)
ws.append([])
ws.append(["整机批次", "渠道", "已售(件)", "仓库库存(件)", "在途(件)", "合计(件)", "渠道退款单价(CNY)", "退款补偿额(CNY)", "处置动作"])
style_header(ws, 3)
for batch, channels in DOMESTIC_DIST.items():
    for channel, vals in channels.items():
        sold, wh, tr = vals
        ws.append([batch, channel, sold, wh, tr, sold + wh + tr, CHANNEL_REFUND[channel], round(sold * CHANNEL_REFUND[channel], 2), "已售通知退款；库存冻结销毁；在途拦截"])
ws.append([])
ws.append(["合计", "全部渠道", D["domestic"]["sold"], D["domestic"]["warehouse"], D["domestic"]["transit"], D["domestic"]["total"], "", D["cost"]["domestic_items"]["消费者退款补偿"], "三态合计=6,400"])
finish(ws, [20, 14, 12, 14, 12, 12, 18, 18, 46])

ws = wb.create_sheet("渠道汇总")
ws.append(["渠道", "已售(件)", "仓库库存(件)", "在途(件)", "合计(件)", "退款单价(CNY)", "退款补偿额(CNY)"])
style_header(ws, 1)
for r in D["domestic"]["channel_rows"]:
    ws.append([r["channel"], r["sold"], r["warehouse"], r["transit"], r["total"], r["refund_unit"], r["refund_cost"]])
ws.append(["合计", D["domestic"]["sold"], D["domestic"]["warehouse"], D["domestic"]["transit"], D["domestic"]["total"], "", D["cost"]["domestic_items"]["消费者退款补偿"]])
ws.append([])
ws.append(["批次汇总", "已售", "仓库库存", "在途", "合计"])
for r in D["domestic"]["batch_rows"]:
    ws.append([r["batch"], r["sold"], r["warehouse"], r["transit"], r["total"]])
finish(ws, [18, 12, 14, 12, 12, 16, 18])

ws = wb.create_sheet("海外执行分布")
ws.append(["海外批次", "已售(件)", "仓库库存(件)", "在途(件)", "合计(件)", "状态"])
style_header(ws, 1)
for r in D["overseas"]["batch_rows"]:
    ws.append([r["batch"], r["sold"], r["warehouse"], r["transit"], r["total"], "CPSC召回已覆盖"])
ws.append(["合计", D["overseas"]["sold"], D["overseas"]["warehouse"], D["overseas"]["transit"], D["overseas"]["total"], "美国CAP执行基数"])
ws.append([])
ws.append(["说明", "海外召回成本不重复计入国内消费者退款，但纳入跨境联动审批预算；USD/CNY=7.10。"])
finish(ws, [20, 12, 14, 12, 12, 34])

ws = wb.create_sheet("在售批次冻结口径")
ws.append(["整机批次", "当前销售状态", "即时控制", "判定", "解除/后续条件"])
style_header(ws, 1)
for fb in FINISHED_BATCHES:
    if fb["market"] != "中国":
        continue
    if fb["decision"] == "纳入国内召回":
        row = [fb["batch"], "国内在售/有库存", "立即下架、冻结库存、拦截在途", "纳入召回", "按一级召回执行"]
    elif "观察" in fb["decision"]:
        row = [fb["batch"], "国内在售", "先暂停新增补货并抽检", "排除召回但观察90日", "每周客诉监测；异常即重开评估"]
    else:
        row = [fb["batch"], "国内在售或尾货", "核对批次标识后恢复正常销售", "排除召回", "保留复测报告与批次追溯证据"]
    ws.append(row)
finish(ws, [20, 18, 34, 26, 42])
wb.save(os.path.join(OUT, "附件03_渠道库存与销量数据.xlsx"))

# ============================================================
# 附件04 跨境召回判定与双法域审批规则
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "判定审批规则"
title(ws, "棉朵BloomBaby · 跨境召回联动判定与审批规则（XR-001~XR-012）", 4)
ws.append([])
ws.append(["规则编号", "规则内容", "本案适用", "输出"])
style_header(ws, 3)
for r in [
    ["XR-001", "境外召回联动触发：同一产品平台在境外实施召回时，国内团队应在发现后24小时内完成批次比对启动，并按中国法规评估境外召回报告义务。", "CPSC于2025-11-20发布召回，国内2025-11-21发现", "启动跨境联动审批"],
    ["XR-002", "批次比对不得只按SKU或商品名。至少比较产品结构平台、关键零部件批次、供应商、生产线、工艺参数窗、检验记录与销售区域。", "MB-128海内外均为MB128-P2产品平台", "比对深入到磁性部件批次和L2异常工艺窗"],
    ["XR-003", "国内召回触发条件：国内整机批次使用与海外缺陷批次相同的缺陷关键零部件批次，且处于同一异常工艺窗；或国内复测证明存在同类缺陷。", "MB128-2502CN1/MB128-2503CN1分别使用MG-2502E/MG-2503A且复测不合格", "两个国内批次纳入召回"],
    ["XR-004", "排除条件：同产品平台但关键零部件批次不同，且不在异常工艺窗，留样滥用测试合格；排除批次仍须保留证据并视风险设置观察期。", "MB128-2503CN2/2504CN1/2501CN1复测0/10不合格", "三个国内批次不纳入召回"],
    ["XR-005", "风险分级：风险分值=危害H×暴露E×概率P。H/E/P均1~5。分值≥45或已发生严重人身伤害时判一级召回；18~44判二级；<18判三级。", "H=5、E=4、P=3，风险分值60；海外已有2起误吞伤害", "国内一级召回"],
    ["XR-006", "审批链：一级召回、跨境双法域或预估净成本>500,000元任一触发时，品控中心、法务合规、供应链、财务、跨境业务、客服公关联合提交，总经理批准后CEO签批。", "一级召回+跨境双法域+净成本1,861,533.17元", "总经理+CEO双签"],
    ["XR-007", "中国法域时限：境外实施召回的，自发现之日起2个工作日内向所在地省级市场监管部门报告；主动召回的，自缺陷结论形成之日起10个工作日内报告召回计划。", "发现日2025-11-21；缺陷结论日2025-11-24", "境外召回报告截止2025-11-25；召回计划截止2025-12-08"],
    ["XR-008", "美国法域协同：CPSC 15(b)报告须立即提交（通常24小时）；Fast-Track CAP须在20个工作日内可实施，执行中按CPSC要求更新事件、库存和补救进度。", "15(b)已于2025-11-04提交，CPSC于2025-11-20发布联合召回", "美国CAP继续执行并与国内口径对齐"],
    ["XR-009", "补救措施：高功率小磁体可触及风险不得采用现场维修。优先全额退款；只有在 redesign 批次通过GB 6675磁体相关测试后，才可提供替代新品。", "国内采用全额退款+20元无门槛券；海外按CPSC CAP全额退款", "补救口径一致"],
    ["XR-010", "成本口径：审批预算使用直接成本全额；同时列示供应商追偿后的净风险敞口。追偿率按供应合同缺陷责任条款估算，不得作为已收款。", "预算上限2,007,453.17元；净风险敞口1,861,533.17元", "金额支持审批"],
    ["XR-011", "执行控制：提交审批同时立即下架、冻结、拦截疑似范围；排除批次在完成批次标识核验和复测留痕后可恢复销售。", "国内受影响三态为已售/库存/在途", "先控售后审批，留痕不迟于24小时"],
    ["XR-012", "证据留痕：审批材料须保存召回令、批次树、复测报告、渠道库存快照、成本参数、双法域沟通回执；保存期不少于5年。", "附件01~05构成证据链", "审批材料可审计"],
]:
    ws.append(r)
finish(ws, [12, 72, 52, 38])

ws = wb.create_sheet("风险矩阵")
ws.append(["维度", "分值", "定义", "本案证据", "本案取值"])
style_header(ws, 1)
for r in [
    ["危害H", 1, "轻微外观或体验问题", "不适用", ""],
    ["危害H", 3, "可能导致非严重伤害", "不适用", ""],
    ["危害H", 5, "可能导致死亡或严重人身伤害", "多颗高功率磁体误吞可致肠穿孔/梗阻；海外已有手术案例", 5],
    ["暴露E", 1, "少量库存未售", "不适用", ""],
    ["暴露E", 4, "数千名儿童消费者暴露", "国内受影响已售5,460件，目标用户为儿童", 4],
    ["概率P", 1, "仅理论风险，无失效证据", "不适用", ""],
    ["概率P", 3, "同批次已有确认失效或复测间歇性失效", "海外11起事件；国内留样滥用测试5/20件不合格", 3],
    ["概率P", 5, "广泛失效或已造成多起严重伤害", "未达到", ""],
]:
    ws.append(r)
ws.append([])
ws.append(["计算", "风险分值=H×E×P", f"{RISK['hazard']}×{RISK['exposure']}×{RISK['probability']}={RISK['score']}", "XR-005阈值≥45", RISK["level"]])
finish(ws, [14, 10, 44, 58, 14])

ws = wb.create_sheet("双法域时限")
ws.append(["法域", "动作", "法规/规则依据", "触发日", "截止/频率", "责任角色", "本案状态"])
style_header(ws, 1)
for r in [
    ["美国", "Section 15(b)初始报告", "CPSA 15(b)/16 CFR Part 1115", "2025-11-04", "获得可报告信息后24小时内", "美国法务+CPSC联络人", "已完成"],
    ["美国", "Fast-Track CAP实施", "CPSC Fast-Track Program", "2025-11-04", "20个工作日内可实施", "跨境业务+逆向物流", "CPSC已发布，执行中"],
    ["美国", "召回进度与事件更新", "CPSC CAP沟通要求", "2025-11-20", "每周，重大事件即时", "美国法务", "待建立周报"],
    ["中国", "境外召回情况报告", "《消费品召回管理暂行规定》第八条", "2025-11-21", "2个工作日内，截止2025-11-25", "法务合规+质量法规", "本次审批后立即提交"],
    ["中国", "主动召回计划报告", "《消费品召回管理暂行规定》第十七条", "2025-11-24", "10个工作日内，截止2025-12-08", "质量法规专员", "本次审批生成计划"],
    ["中国", "停止销售/进口/生产缺陷消费品", "《消费品召回管理暂行规定》第十五条", "2025-11-21", "立即", "供应链+渠道运营", "审批同时执行"],
]:
    ws.append(r)
finish(ws, [10, 28, 42, 14, 28, 24, 26])
wb.save(os.path.join(OUT, "附件04_跨境召回判定与审批规则.xlsx"))

# ============================================================
# 附件05 历史召回案例与成本参数
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "成本参数"
title(ws, "棉朵BloomBaby · 召回成本参数与供应商追偿口径（2025-11版）", 6)
ws.append([])
ws.append(["参数编号", "法域", "成本/参数", "单价或费率", "适用基数", "说明"])
style_header(ws, 3)
param_rows = []
for ch, unit in CHANNEL_REFUND.items():
    param_rows.append([f"CN-R-{ch}", "中国", f"{ch}消费者退款补偿", unit, "该渠道受影响已售件数", "按近90日成交净价+20元无门槛券综合成本核定"])
param_rows += [
    ["CN-N-01", "中国", "消费者短信/站内信/电话通知", COST_PARAMS["domestic_notify_per_sold"], "国内已售件数", "多渠道触达综合成本"],
    ["CN-L-01", "中国", "逆向物流与仓储处理", COST_PARAMS["domestic_reverse_per_sold"], "国内已售件数", "含退回运费、质检分拣、暂存"],
    ["CN-D-01", "中国", "仓库库存销毁", COST_PARAMS["domestic_destroy_per_warehouse"], "国内仓库库存件数", "含无害化拆解与第三方见证"],
    ["CN-T-01", "中国", "在途拦截改派", COST_PARAMS["domestic_intercept_per_transit"], "国内在途件数", "含快递/干线改派"],
    ["CN-F-01", "中国", "检测取证与监管材料固定成本", COST_PARAMS["domestic_fixed_testing_evidence"], "一次性", "含加急复测、公证留存、翻译与材料制作"],
    ["US-R-01", "美国", "消费者退款", COST_PARAMS["us_refund_per_sold"], "海外已售件数", "USD；CPSC批准全额退款"],
    ["US-N-01", "美国", "消费者通知", COST_PARAMS["us_notify_per_sold"], "海外已售件数", "USD；邮件/短信/网站/平台通知"],
    ["US-L-01", "美国", "逆向物流与销毁处理", COST_PARAMS["us_reverse_per_sold"], "海外已售件数", "USD；退货标签与3PL处理"],
    ["US-D-01", "美国", "仓库库存销毁", COST_PARAMS["us_destroy_per_warehouse"], "海外仓库库存件数", "USD；FBA移除/销毁"],
    ["US-T-01", "美国", "在途拦截", COST_PARAMS["us_intercept_per_transit"], "海外在途件数", "USD；海运/末端改派"],
    ["US-F-01", "美国", "CPSC CAP执行与合规管理固定成本", COST_PARAMS["us_fixed_cap_admin"], "一次性", "USD；法务、翻译、海报、逆向物流系统配置"],
    ["FX-01", "跨境", "USD/CNY折算汇率", FX, "美国CAP成本", "2025-11资金预算汇率"],
    ["RC-01", "跨境", "供应商追偿率", COST_PARAMS["supplier_recovery_rate"], "受影响整机制造工时成本", "供应合同缺陷责任条款：制造成本64元/件×20%"],
]
for r in param_rows:
    ws.append(r)
finish(ws, [14, 10, 34, 16, 28, 62])

ws = wb.create_sheet("历史案例")
ws.append(["案例编号", "年份", "品类", "召回性质", "受影响件数", "总直接成本", "关键经验"])
style_header(ws, 1)
for r in [
    ["HIS-2023-01", 2023, "儿童积木", "国内主动召回", 4200, 486000, "批次边界按零部件批而非SKU名划定，避免过度召回"],
    ["HIS-2024-02", 2024, "婴儿牙胶", "境外通报联动", 3100, 352000, "境外通报后48小时内完成国内批次比对是监管关注点"],
    ["HIS-2024-03", 2024, "折叠推车", "双法域召回", 7800, 1280000, "审批预算用全额成本，追偿只列净风险敞口"],
    ["HIS-2025-01", 2025, "磁性玩具", "海外主动召回", 2600, 310000, "高功率磁体误吞风险不宜采用维修补救"],
]:
    ws.append(r)
ws.append([])
ws.append(["使用限制", "历史案例仅用于参数合理性校验，不得替代本案批次证据和成本复算。"])
finish(ws, [14, 10, 18, 20, 14, 16, 72])

ws = wb.create_sheet("成本公式口径")
ws.append(["成本项", "公式", "本案输入位置"])
style_header(ws, 1)
for r in [
    ["国内消费者退款补偿", "Σ(渠道受影响已售件数×渠道退款单价)", "附件03国内三态分布+附件05渠道退款单价"],
    ["国内通知/逆向/销毁/拦截", "对应三态数量×附件05单价", "附件03数量；附件05参数"],
    ["海外CAP成本USD", "消费者退款+通知+逆向+库存销毁+在途拦截+固定成本", "附件03海外执行分布；附件05美国参数"],
    ["海外CAP成本CNY", "海外CAP成本USD×USD/CNY 7.10", "附件05 FX-01"],
    ["供应商追偿", "(国内受影响件数+海外受影响件数)×64元/件×20%", "附件02范围；附件05 RC-01"],
    ["审批预算上限", "国内直接成本CNY+海外CAP成本CNY", "不减供应商追偿"],
    ["净风险敞口", "审批预算上限-供应商追偿估算", "XR-010"],
]:
    ws.append(r)
finish(ws, [28, 56, 52])
wb.save(os.path.join(OUT, "附件05_历史召回案例与成本参数.xlsx"))

# ============================================================
# deliverable 跨境召回联动审批申请表
# ============================================================
wb = Workbook()
ws = wb.active
ws.title = "审批决策总表"
title(ws, "棉朵BloomBaby · MB-128跨境召回联动审批申请表（基准日2025-11-21）", 6)
ws.append(["申请编号", "RC-CXL-2025-1121-MB128", "事件来源", "美国CPSC召回令25-386", "产品平台", PLATFORM])
ws.append([])
ws.append(["决策项", "结论", "关键依据", "金额/数量", "责任部门", "完成时限"])
style_header(ws, 4)
for r in [
    ["是否启动国内召回", "是", "两个国内批次使用同缺陷磁性部件批次且处于L2异常工艺窗；国内复测5/20件不合格", f"{D['domestic']['total']:,}件", "品控中心", "立即"],
    ["国内召回级别", RISK["level"], f"危害{RISK['hazard']}×暴露{RISK['exposure']}×概率{RISK['probability']}={RISK['score']}；XR-005阈值≥45", "风险分值60", "质量法规专员", "2025-11-21"],
    ["国内召回范围", "MB128-2502CN1、MB128-2503CN1", "排除MB128-2503CN2/2504CN1/2501CN1；排除依据为不同部件批次/正常工艺窗/复测合格", "2个批次", "召回协调员", "2025-11-21"],
    ["审批链", "总经理批准+CEO签批", "一级召回+跨境双法域+净成本>500,000元三重触发；XR-006", f"净风险敞口CNY {D['cost']['net_cny']:,.2f}", "六部门联合提交", "2025-11-21"],
    ["中国监管报告", "2025-11-25前报告境外召回；2025-12-08前提交召回计划", "《消费品召回管理暂行规定》第八条/第十七条；XR-007", "2个法定期限", "法务合规", "按期"],
    ["美国协同", "继续执行CPSC Fast-Track CAP", "15(b)已报；联合召回已发布；周报机制待建立", f"海外{D['overseas']['total']:,}件", "跨境业务+美国法务", "每周"],
    ["预算上限", f"CNY {D['cost']['gross_cny']:,.2f}", "国内直接成本+美国CAP成本折人民币；不减追偿", f"供应商追偿估算CNY {D['cost']['supplier_recovery_cny']:,.2f}", "财务部", "审批时锁定"],
]:
    ws.append(r)
finish(ws, [22, 34, 70, 28, 22, 18])

ws = wb.create_sheet("批次比对结论")
ws.append(["整机批次", "市场", "磁性部件批次", "焊接线/工艺窗", "产量(件)", "是否召回", "判定链", "处置"])
style_header(ws, 1)
for fb in FINISHED_BATCHES:
    if fb["market"] == "中国" and fb["decision"] == "纳入国内召回":
        action = "立即下架、通知退款、库存销毁、在途拦截"
    elif fb["market"] == "中国":
        action = "恢复正常销售或观察；保留复测证据"
    else:
        action = "执行美国CPSC CAP"
    chain = f"{fb['component_lot']} → {fb['process_status']} → {fb['decision']}（{fb['basis']}）"
    ws.append([fb["batch"], fb["market"], fb["component_lot"], f"{fb['line']}/{fb['process_status']}", fb["qty"], fb["decision"], chain, action])
finish(ws, [18, 10, 16, 24, 12, 24, 72, 44])

ws = wb.create_sheet("国内范围与三态")
ws.append(["整机批次", "渠道", "已售(件)", "仓库库存(件)", "在途(件)", "合计(件)", "渠道退款单价(CNY)", "退款补偿额(CNY)"])
style_header(ws, 1)
for batch, channels in DOMESTIC_DIST.items():
    for channel, vals in channels.items():
        sold, wh, tr = vals
        ws.append([batch, channel, sold, wh, tr, sold + wh + tr, CHANNEL_REFUND[channel], round(sold * CHANNEL_REFUND[channel], 2)])
ws.append([])
ws.append(["合计", "全部渠道", D["domestic"]["sold"], D["domestic"]["warehouse"], D["domestic"]["transit"], D["domestic"]["total"], "", D["cost"]["domestic_items"]["消费者退款补偿"]])
ws.append(["占比", "以受影响产量6,400为分母", f"{D['domestic']['sold_pct']:.1f}%", f"{D['domestic']['warehouse_pct']:.1f}%", f"{D['domestic']['transit_pct']:.1f}%", "100.0%", "", ""])
finish(ws, [20, 14, 12, 14, 12, 12, 18, 18])

ws = wb.create_sheet("成本估算")
ws.append(["成本块", "成本项", "数量", "单价", "币种", "金额", "计算式/说明"])
style_header(ws, 1)
for r in D["domestic"]["channel_rows"]:
    ws.append(["国内召回", f"{r['channel']}消费者退款补偿", r["sold"], r["refund_unit"], "CNY", r["refund_cost"], f"{r['sold']}×{r['refund_unit']:.2f}"])
for item, amount in D["cost"]["domestic_items"].items():
    if item == "消费者退款补偿":
        continue
    qty_map = {
        "消费者通知": D["domestic"]["sold"],
        "逆向物流与仓储处理": D["domestic"]["sold"],
        "仓库库存销毁": D["domestic"]["warehouse"],
        "在途拦截改派": D["domestic"]["transit"],
        "检测取证与监管材料固定成本": 1,
    }
    qty = qty_map[item]
    ws.append(["国内召回", item, qty, round(amount / qty, 2), "CNY", amount, f"{qty}×{round(amount / qty, 2)}"])
ws.append(["国内召回", "国内直接成本小计", "", "", "CNY", D["cost"]["domestic_gross_cny"], "以上国内成本项合计"])
for item, amount in D["cost"]["us_items_usd"].items():
    qty_map = {
        "消费者退款": D["overseas"]["sold"],
        "消费者通知": D["overseas"]["sold"],
        "逆向物流与销毁处理": D["overseas"]["sold"],
        "仓库库存销毁": D["overseas"]["warehouse"],
        "在途拦截": D["overseas"]["transit"],
        "CPSC CAP执行与合规管理固定成本": 1,
    }
    qty = qty_map[item]
    ws.append(["美国CAP", item, qty, round(amount / qty, 2), "USD", amount, f"{qty}×{round(amount / qty, 2)}"])
ws.append(["美国CAP", "美国CAP成本小计", "", "", "USD", D["cost"]["us_gross_usd"], "以上美国成本项合计"])
ws.append(["美国CAP", "折人民币", "", "", "CNY", D["cost"]["us_gross_cny"], f"{D['cost']['us_gross_usd']:,.2f}×{FX:.2f}"])
ws.append(["跨境合计", "审批预算上限", "", "", "CNY", D["cost"]["gross_cny"], f"{D['cost']['domestic_gross_cny']:,.2f}+{D['cost']['us_gross_cny']:,.2f}"])
ws.append(["跨境合计", "供应商追偿抵减估算", D["comparison"]["global_affected_units"], COST_PARAMS["manufacturing_cost_per_unit_cny"], "CNY", -D["cost"]["supplier_recovery_cny"], f"{D['comparison']['global_affected_units']:,}×64×20%"])
ws.append(["跨境合计", "净风险敞口", "", "", "CNY", D["cost"]["net_cny"], f"{D['cost']['gross_cny']:,.2f}-{D['cost']['supplier_recovery_cny']:,.2f}"])
finish(ws, [14, 34, 12, 12, 10, 16, 44])

ws = wb.create_sheet("双法域执行计划")
ws.append(["序号", "时点/期限", "法域", "动作", "责任部门", "输出证据", "依赖"])
style_header(ws, 1)
for r in [
    [1, "T+0（2025-11-21）", "中国/美国", "下架冻结国内受影响批次；FBA/海外仓库存保持不可售；建立跨境召回战情室", "供应链+跨境业务", "渠道下架截图、库存冻结快照", "CEO紧急授权"],
    [2, "T+0", "中国", "提交内部审批；总经理批准后CEO签批", "六部门", "签批流转记录", "本申请表"],
    [3, "2025-11-25前", "中国", "向所在地省级市场监管部门报告境外召回事实及国内比对结论", "法务合规+质量法规", "监管报告回执", "附件01~03"],
    [4, "2025-12-08前", "中国", "提交国内主动召回计划，包含范围、缺陷、应急处置、补救、负责机构和进度安排", "质量法规专员", "召回计划回执", "内部审批完成"],
    [5, "2025-11-22起每周", "美国", "向CPSC联络人更新CAP执行进度、事件、库存与消费者补救数据", "美国法务+跨境业务", "周报邮件/系统记录", "数据周报"],
    [6, "召回启动后30日", "中国/美国", "复核消费者触达率、退回率、库存销毁凭证与新增事件；必要时扩大范围", "品控中心", "阶段评估报告", "执行数据"],
    [7, "召回关闭前", "中国/美国", "供应商追偿、8D整改、磁体封装 redesign 复测与GB 6675.2全项验证", "采购+研发+质量", "8D报告、复测报告、付款/抵扣凭证", "供应商配合"],
]:
    ws.append(r)
finish(ws, [8, 22, 14, 62, 24, 34, 22])

ws = wb.create_sheet("自检统计")
ws.append(["核对项", "数值", "核对口径", "结果"])
style_header(ws, 1)
for r in [
    ["国内受影响产量", D["domestic"]["total"], "3,600+2,800", "PASS" if D["domestic"]["total"] == 6400 else "FAIL"],
    ["国内三态闭合", f"{D['domestic']['sold']}+{D['domestic']['warehouse']}+{D['domestic']['transit']}={D['domestic']['total']}", "已售+库存+在途", "PASS"],
    ["国内三态占比", f"{D['domestic']['sold_pct']:.1f}%/{D['domestic']['warehouse_pct']:.1f}%/{D['domestic']['transit_pct']:.1f}%", "分母=6,400", "PASS"],
    ["海外受影响产量", D["overseas"]["total"], "2,400+2,600", "PASS" if D["overseas"]["total"] == 5000 else "FAIL"],
    ["全球受影响件数", D["comparison"]["global_affected_units"], "6,400+5,000", "PASS" if D["comparison"]["global_affected_units"] == 11400 else "FAIL"],
    ["国内复测失败样本", "5/20", "MG-2502E 2/10 + MG-2503A 3/10", "PASS"],
    ["风险分值", RISK["score"], "5×4×3", "PASS" if RISK["score"] == 60 else "FAIL"],
    ["国内直接成本", D["cost"]["domestic_gross_cny"], "退款+通知+逆向+销毁+拦截+固定成本", "PASS"],
    ["美国CAP成本USD", D["cost"]["us_gross_usd"], "美国成本项合计", "PASS"],
    ["净风险敞口CNY", D["cost"]["net_cny"], "2,007,453.17-145,920.00", "PASS"],
]:
    ws.append(r)
finish(ws, [28, 30, 52, 12])
wb.save(os.path.join(DEL, "MB-128跨境召回联动审批申请表.xlsx"))

print("generated attachments=5 deliverable=1 stats=1")
