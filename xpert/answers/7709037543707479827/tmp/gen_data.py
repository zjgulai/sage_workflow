#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037543707479827 商品安全事件与召回工作流 > 识别受影响商品批次（P1，meta_hit=true）
场景：棉朵BloomBaby奶粉F2包装线金属探测仪 MD-F2-03 校准失效。
主线为设备异常时间窗反查：由最近有效校准与复校合格反推保守异常窗，
再结合工艺参数越界记录圈定窗内全部产出批次；同时核验原料批多线共用拆分，防止漏判/错扩。
与同 s3 姊妹题差异：本题不做原料污染正向追溯；原料链仅作设备事件的排除性核验。

输入：无外部输入；产出 attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字均由本脚本中的明细记录重算，保证可复算。
"""
import json
import os
import sys
from datetime import datetime

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037543707479827"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

EVENT_ID = "MF-2025-1019-002"
PRODUCT = "棉朵BloomBaby BF-1段婴儿配方奶粉 800g"
SKU = "MF-1D800"
LINE = "F2奶粉包装线"
EQUIPMENT = "MD-F2-03金属探测仪"
BASE_LOT = "BP-251015-07"
BASE_KG_PER_CAN = 0.52
LACTOSE_KG_PER_CAN = 0.18
PREMIX_KG_PER_CAN = 0.04
RETENTION_PER_BATCH = 12


def dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")


WINDOW_START = dt("2025-10-17 22:00")
WINDOW_END = dt("2025-10-19 10:30")
WINDOW_HOURS = (WINDOW_END - WINDOW_START).total_seconds() / 3600


def overlap_minutes(a0, a1, b0, b1):
    return max(0, int((min(a1, b1) - max(a0, b0)).total_seconds() // 60))


# 候选生产批次。数量单位为“罐”。
BATCHES = [
    {"batch": "MF-F2-251017-P", "line": "F2", "start": "2025-10-17 12:00", "end": "2025-10-17 17:30", "qty": 1500, "note": "窗口前边界批"},
    {"batch": "MF-F2-251017-C", "line": "F2", "start": "2025-10-17 18:00", "end": "2025-10-17 22:30", "qty": 1800, "note": "跨异常窗起点"},
    {"batch": "MF-F2-251018-A", "line": "F2", "start": "2025-10-18 00:00", "end": "2025-10-18 06:00", "qty": 2400, "note": "完全落入异常窗"},
    {"batch": "MF-F2-251018-B", "line": "F2", "start": "2025-10-18 08:00", "end": "2025-10-18 14:00", "qty": 2700, "note": "完全落入异常窗"},
    {"batch": "MF-F2-251018-C", "line": "F2", "start": "2025-10-18 16:00", "end": "2025-10-18 22:00", "qty": 2700, "note": "完全落入异常窗"},
    {"batch": "MF-F2-251019-A", "line": "F2", "start": "2025-10-19 00:00", "end": "2025-10-19 06:00", "qty": 2400, "note": "完全落入异常窗"},
    {"batch": "MF-F2-251019-B", "line": "F2", "start": "2025-10-19 08:00", "end": "2025-10-19 11:30", "qty": 1500, "note": "跨复校合格点"},
    {"batch": "MF-F2-251019-C", "line": "F2", "start": "2025-10-19 12:30", "end": "2025-10-19 18:00", "qty": 1800, "note": "窗口后边界批"},
    {"batch": "MF-F1-251018-A", "line": "F1", "start": "2025-10-18 08:00", "end": "2025-10-18 14:00", "qty": 4500, "note": "共用原料批·F1产线"},
    {"batch": "MF-F3-251018-A", "line": "F3", "start": "2025-10-18 09:00", "end": "2025-10-18 15:00", "qty": 4500, "note": "共用原料批·F3产线"},
]

for b in BATCHES:
    b["start_dt"] = dt(b["start"])
    b["end_dt"] = dt(b["end"])
    b["overlap_min"] = overlap_minutes(b["start_dt"], b["end_dt"], WINDOW_START, WINDOW_END)
    b["overlap_h"] = round(b["overlap_min"] / 60, 2)
    if b["line"] != "F2":
        b["decision"] = "排除-其他产线"
        b["reason"] = "未经过失效设备MD-F2-03；本线金属探测仪校准有效"
    elif b["overlap_min"] > 0:
        b["decision"] = "受影响"
        b["reason"] = "产出时段与设备保守异常窗有交集，按BR-03整批圈定"
    elif b["end_dt"] <= WINDOW_START:
        b["decision"] = "排除-窗口前"
        b["reason"] = "生产结束早于最近有效校准后的保守起点"
    else:
        b["decision"] = "排除-窗口后"
        b["reason"] = "生产开始晚于复校合格时间"

AFFECTED = [b for b in BATCHES if b["decision"] == "受影响"]
EXCLUDED = [b for b in BATCHES if b["decision"] != "受影响"]
AFFECTED_IDS = [b["batch"] for b in AFFECTED]

# 工艺参数越界记录。limit_text 为附件05口径，value_text 为实测。
DEVIATIONS = [
    {"id": "PDR-01", "start": "2025-10-17 22:12", "end": "2025-10-17 22:24", "param": "输送带速度", "value": "46.5 m/min", "limit": "≤42.0 m/min", "severity": "关键", "evidence": "高速降低单位产品探测驻留时间"},
    {"id": "PDR-02", "start": "2025-10-18 02:40", "end": "2025-10-18 03:05", "param": "剔除气缸压力", "value": "0.38 MPa", "limit": "≥0.45 MPa", "severity": "关键", "evidence": "压力不足可导致剔除动作不完整"},
    {"id": "PDR-03", "start": "2025-10-18 08:10", "end": "2025-10-18 08:20", "param": "Fe 1.5mm测试片挑战", "value": "3次仅剔除1次", "limit": "3/3剔除", "severity": "关键", "evidence": "探测功能失效的直接证据"},
    {"id": "PDR-04", "start": "2025-10-18 13:15", "end": "2025-10-18 13:35", "param": "Fe最小可检粒径", "value": "2.8 mm", "limit": "≤1.5 mm", "severity": "关键", "evidence": "灵敏度漂移，微小金属异物漏检风险升高"},
    {"id": "PDR-05", "start": "2025-10-19 04:30", "end": "2025-10-19 04:48", "param": "输送带速度", "value": "44.8 m/min", "limit": "≤42.0 m/min", "severity": "关键", "evidence": "高速降低单位产品探测驻留时间"},
    {"id": "PDR-06", "start": "2025-10-19 09:40", "end": "2025-10-19 09:50", "param": "剔除确认延迟", "value": "1.8 s", "limit": "≤0.8 s", "severity": "关键", "evidence": "剔除反馈闭环延迟"},
]
for d in DEVIATIONS:
    d["start_dt"] = dt(d["start"])
    d["end_dt"] = dt(d["end"])

for b in BATCHES:
    if b["line"] == "F2":
        hits = [d["id"] for d in DEVIATIONS if overlap_minutes(b["start_dt"], b["end_dt"], d["start_dt"], d["end_dt"]) > 0]
    else:
        hits = []
    b["deviation_hits"] = hits
    b["deviation_text"] = "、".join(hits) if hits else "无直接越界交叉"

# 受影响批次数量平衡。库存/在途/已售均为消费者暴露口径；留样不作为暴露。
WAREHOUSE_MATRIX = {
    "MF-F2-251017-C": {"华东嘉兴仓": 180, "华南东莞仓": 100, "西南成都仓": 70, "华中武汉仓": 70},
    "MF-F2-251018-A": {"华东嘉兴仓": 250, "华南东莞仓": 150, "西南成都仓": 120, "华中武汉仓": 100},
    "MF-F2-251018-B": {"华东嘉兴仓": 260, "华南东莞仓": 170, "西南成都仓": 140, "华中武汉仓": 130},
    "MF-F2-251018-C": {"华东嘉兴仓": 300, "华南东莞仓": 180, "西南成都仓": 150, "华中武汉仓": 130},
    "MF-F2-251019-A": {"华东嘉兴仓": 250, "华南东莞仓": 150, "西南成都仓": 150, "华中武汉仓": 130},
    "MF-F2-251019-B": {"华东嘉兴仓": 160, "华南东莞仓": 100, "西南成都仓": 100, "华中武汉仓": 140},
}
TRANSIT_MATRIX = {
    "MF-F2-251017-C": {"华东门店仓": 40, "华南门店仓": 30, "西南门店仓": 20, "华中门店仓": 30},
    "MF-F2-251018-A": {"华东门店仓": 50, "华南门店仓": 40, "西南门店仓": 30, "华中门店仓": 40},
    "MF-F2-251018-B": {"华东门店仓": 60, "华南门店仓": 50, "西南门店仓": 50, "华中门店仓": 60},
    "MF-F2-251018-C": {"华东门店仓": 40, "华南门店仓": 40, "西南门店仓": 50, "华中门店仓": 50},
    "MF-F2-251019-A": {"华东门店仓": 30, "华南门店仓": 30, "西南门店仓": 40, "华中门店仓": 40},
    "MF-F2-251019-B": {"华东门店仓": 20, "华南门店仓": 10, "西南门店仓": 20, "华中门店仓": 30},
}
CHANNEL_MATRIX = {
    "MF-F2-251017-C": {"天猫旗舰店": 350, "京东自营": 300, "抖音商城": 220, "线下母婴连锁": 230, "拼多多": 148},
    "MF-F2-251018-A": {"天猫旗舰店": 480, "京东自营": 420, "抖音商城": 270, "线下母婴连锁": 260, "拼多多": 178},
    "MF-F2-251018-B": {"天猫旗舰店": 520, "京东自营": 460, "抖音商城": 300, "线下母婴连锁": 288, "拼多多": 200},
    "MF-F2-251018-C": {"天猫旗舰店": 500, "京东自营": 450, "抖音商城": 290, "线下母婴连锁": 300, "拼多多": 208},
    "MF-F2-251019-A": {"天猫旗舰店": 450, "京东自营": 400, "抖音商城": 260, "线下母婴连锁": 270, "拼多多": 188},
    "MF-F2-251019-B": {"天猫旗舰店": 300, "京东自营": 270, "抖音商城": 160, "线下母婴连锁": 100, "拼多多": 78},
}

# 排除批次的汇总行，仅用于附件04完整平衡，不进入受影响暴露。
EXCLUDED_BALANCE = {
    "MF-F2-251017-P": {"stock": 600, "transit": 0, "sold": 888, "retention": RETENTION_PER_BATCH},
    "MF-F2-251019-C": {"stock": 1200, "transit": 100, "sold": 488, "retention": RETENTION_PER_BATCH},
    "MF-F1-251018-A": {"stock": 1500, "transit": 300, "sold": 2688, "retention": RETENTION_PER_BATCH},
    "MF-F3-251018-A": {"stock": 1700, "transit": 200, "sold": 2588, "retention": RETENTION_PER_BATCH},
}

for b in BATCHES:
    bid = b["batch"]
    if bid in WAREHOUSE_MATRIX:
        b["stock"] = sum(WAREHOUSE_MATRIX[bid].values())
        b["transit"] = sum(TRANSIT_MATRIX[bid].values())
        b["sold"] = sum(CHANNEL_MATRIX[bid].values())
        b["retention"] = RETENTION_PER_BATCH
    else:
        bal = EXCLUDED_BALANCE[bid]
        b["stock"] = bal["stock"]
        b["transit"] = bal["transit"]
        b["sold"] = bal["sold"]
        b["retention"] = bal["retention"]
    b["exposure"] = b["stock"] + b["transit"] + b["sold"]
    b["balance"] = b["stock"] + b["transit"] + b["sold"] + b["retention"]
    assert b["balance"] == b["qty"], f"{bid} 数量不平衡: {b['balance']} != {b['qty']}"
    if b["decision"] == "受影响":
        b["base_kg"] = round(b["qty"] * BASE_KG_PER_CAN, 2)
        b["lactose_kg"] = round(b["qty"] * LACTOSE_KG_PER_CAN, 2)
        b["premix_kg"] = round(b["qty"] * PREMIX_KG_PER_CAN, 2)
    else:
        b["base_kg"] = round(b["qty"] * BASE_KG_PER_CAN, 2) if bid in ("MF-F1-251018-A", "MF-F3-251018-A") else 0

# 汇总。
def sum_key(rows, key):
    return sum(r[key] for r in rows)

TOTAL_AFFECTED_QTY = sum_key(AFFECTED, "qty")
TOTAL_STOCK = sum_key(AFFECTED, "stock")
TOTAL_TRANSIT = sum_key(AFFECTED, "transit")
TOTAL_SOLD = sum_key(AFFECTED, "sold")
TOTAL_RETENTION = sum_key(AFFECTED, "retention")
TOTAL_EXPOSURE = sum_key(AFFECTED, "exposure")
TOTAL_BASE_KG_F2 = sum_key(AFFECTED, "base_kg")
TOTAL_LACTOSE_KG_F2 = sum_key(AFFECTED, "lactose_kg")
TOTAL_PREMIX_KG_F2 = sum_key(AFFECTED, "premix_kg")
DIRECT_DEV_BATCHES = sorted([b["batch"] for b in AFFECTED if b["deviation_hits"]])

WAREHOUSE_TOTALS = {w: sum(WAREHOUSE_MATRIX[bid][w] for bid in WAREHOUSE_MATRIX) for w in ["华东嘉兴仓", "华南东莞仓", "西南成都仓", "华中武汉仓"]}
TRANSIT_TOTALS = {w: sum(TRANSIT_MATRIX[bid][w] for bid in TRANSIT_MATRIX) for w in ["华东门店仓", "华南门店仓", "西南门店仓", "华中门店仓"]}
CHANNEL_TOTALS = {c: sum(CHANNEL_MATRIX[bid][c] for bid in CHANNEL_MATRIX) for c in ["天猫旗舰店", "京东自营", "抖音商城", "线下母婴连锁", "拼多多"]}
assert sum(WAREHOUSE_TOTALS.values()) == TOTAL_STOCK
assert sum(TRANSIT_TOTALS.values()) == TOTAL_TRANSIT
assert sum(CHANNEL_TOTALS.values()) == TOTAL_SOLD
assert TOTAL_EXPOSURE == TOTAL_STOCK + TOTAL_TRANSIT + TOTAL_SOLD
assert TOTAL_AFFECTED_QTY == TOTAL_EXPOSURE + TOTAL_RETENTION

# 原料共用拆分：BP-251015-07 总投入12,000kg，其中300kg留存未投。
F1_BASE_KG = int(4500 * BASE_KG_PER_CAN)
F3_BASE_KG = int(4500 * BASE_KG_PER_CAN)
RAW_SPLIT_ROWS = [
    ["SP-F1", "F1", "MF-F1-251018-A", F1_BASE_KG, 4500, "排除", "F1金属探测仪校准有效，无共用时段交叉转运"],
    ["SP-F2", "F2", "；".join(AFFECTED_IDS), int(TOTAL_BASE_KG_F2), TOTAL_AFFECTED_QTY, "纳入核验", "设备异常发生在F2末端探测控制点，按设备窗圈定"],
    ["SP-F3", "F3", "MF-F3-251018-A", F3_BASE_KG, 4500, "排除", "F3金属探测仪校准有效，无共用时段交叉转运"],
    ["RETAIN", "仓库", "未投料留存", 300, 0, "不涉及", "原料留存未进入生产"],
]
RAW_SPLIT_TOTAL = sum(r[3] for r in RAW_SPLIT_ROWS)
assert RAW_SPLIT_TOTAL == 12000

# xlsx 写表助手。
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def save_wb(wb, path):
    wb.save(path)


# =====================================================
# 附件01 设备校准与事件证据
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "校准记录"
write_sheet(ws, "棉朵BloomBaby · MD-F2-03金属探测仪校准与挑战测试记录", 
    ["记录ID", "时间", "设备", "测试/校准项目", "标准", "实测", "判定", "证据说明"],
    [
        ["CAL-251017-2200", "2025-10-17 22:00", EQUIPMENT, "Fe1.5/NonFe2.0/SS2.5测试片", "各3/3剔除", "各3/3剔除", "合格", "最近有效校准；保守异常窗自本时刻起算"],
        ["CHK-251018-0810", "2025-10-18 08:10", EQUIPMENT, "Fe1.5mm挑战测试", "3/3剔除", "3次仅剔除1次", "不合格", "夜班复核记录；当班误按测试片污染处理"],
        ["CHK-251018-1320", "2025-10-18 13:20", EQUIPMENT, "灵敏度趋势复核", "Fe≤1.5mm", "最小可检Fe2.8mm", "不合格", "灵敏度漂移趋势确认"],
        ["CAL-251019-0950", "2025-10-19 09:50", EQUIPMENT, "维修后初校", "各3/3剔除", "Fe通道1次漏剔", "不合格", "更换放大器模块后重新调整"],
        ["CAL-251019-1030", "2025-10-19 10:30", EQUIPMENT, "Fe1.5/NonFe2.0/SS2.5测试片", "各3/3剔除", "各3/3剔除", "合格", "复校合格；保守异常窗止于本时刻"],
    ],
    [18, 18, 20, 28, 18, 22, 10, 54])

ws = wb.create_sheet("事件时间线")
write_sheet(ws, "事件 MF-2025-1019-002 反向时间窗证据链", 
    ["序号", "时间", "事件", "证据位置", "对时间窗的作用"],
    [
        ["EVT-01", "2025-10-17 22:00", "最近有效校准完成", "附件01/校准记录 CAL-251017-2200", "校准有效性最后可证时点；之后状态不可证明"],
        ["EVT-02", "2025-10-18 08:10", "Fe1.5mm挑战测试失败", "附件01/校准记录 CHK-251018-0810", "直接证明设备功能异常"],
        ["EVT-03", "2025-10-18 13:20", "灵敏度漂移复核不合格", "附件01/校准记录 CHK-251018-1320", "异常持续存在的 corroborating evidence"],
        ["EVT-04", "2025-10-19 09:50", "维修后初校仍不合格", "附件01/校准记录 CAL-251019-0950", "设备尚未恢复"],
        ["EVT-05", "2025-10-19 10:30", "复校合格", "附件01/校准记录 CAL-251019-1030", "异常窗终点"],
    ],
    [10, 18, 34, 36, 52],
    notes=["反向圈定原则：不能证明设备有效的时间均按不可信处理；本题以最近有效校准至复校合格为保守窗。"])

ws = wb.create_sheet("设备与控制链")
write_sheet(ws, "F2奶粉包装线金属异物控制链", 
    ["控制点", "位置", "状态", "对本事件的影响"],
    [
        ["原料筛分", "投料段", "运行有效", "降低原料端金属引入概率，但不能替代末端探测"],
        ["永磁棒", "混合后输送段", "点检有效", "降低铁质金属引入概率"],
        ["金属探测仪MD-F2-03", "充填封口后、装箱前", "2025-10-17 22:00至2025-10-19 10:30保守失效", "本事件的失效控制点"],
        ["剔除机构", "金属探测仪下游", "同期存在气压/确认延迟越界", "放大漏剔风险"],
    ],
    [22, 24, 34, 58])
save_wb(wb, os.path.join(ATT, "附件01_设备校准与事件证据.xlsx"))

# =====================================================
# 附件02 工艺参数越界记录
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "参数限值"
write_sheet(ws, "F2奶粉包装线关键工艺参数限值", 
    ["参数", "限值", "监控频率", "数据来源", "安全含义"],
    [
        ["输送带速度", "≤42.0 m/min", "连续", "MES过程 historian", "速度过高会降低探测驻留时间与剔除定位准确性"],
        ["剔除气缸压力", "≥0.45 MPa", "连续", "压缩空气压力变送器", "压力不足会使剔除动作不完整"],
        ["Fe测试片挑战", "3/3剔除", "班前/班中/班后", "QA挑战测试记录", "验证探测与剔除闭环功能"],
        ["Fe最小可检粒径", "≤1.5 mm", "每日点检", "灵敏度趋势记录", "粒径变大说明灵敏度漂移"],
        ["剔除确认延迟", "≤0.8 s", "连续", "PLC剔除反馈", "闭环延迟会造成漏剔或错位剔除"],
    ],
    [22, 18, 18, 24, 56])

ws = wb.create_sheet("越界明细")
dev_rows = []
for d in DEVIATIONS:
    hits = [b["batch"] for b in BATCHES if b["line"] == "F2" and overlap_minutes(b["start_dt"], b["end_dt"], d["start_dt"], d["end_dt"]) > 0]
    dev_rows.append([d["id"], d["start"], d["end"], d["param"], d["value"], d["limit"], d["severity"], "、".join(hits), d["evidence"]])
write_sheet(ws, "异常窗内工艺参数越界明细（共6条）", 
    ["记录ID", "开始", "结束", "参数", "实测", "限值", "严重度", "交叉批次", "风险含义"], dev_rows,
    [10, 18, 18, 24, 18, 18, 10, 26, 52],
    notes=["越界记录用于 corroborate 设备异常；批次是否圈定首先由设备异常时间窗决定。"])

ws = wb.create_sheet("批次交叉矩阵")
matrix_rows = []
for b in BATCHES:
    matrix_rows.append([b["batch"], b["line"], b["start"], b["end"], b["overlap_h"], b["deviation_text"], b["decision"]])
write_sheet(ws, "候选批次×异常窗/越界记录交叉矩阵", 
    ["批次", "产线", "生产开始", "生产结束", "与异常窗重叠h", "直接越界记录", "初步判定"], matrix_rows,
    [20, 8, 18, 18, 16, 28, 18])
save_wb(wb, os.path.join(ATT, "附件02_工艺参数越界记录.xlsx"))

# =====================================================
# 附件03 批次生产与原料拆分映射
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选生产批次"
prod_rows = []
for b in BATCHES:
    prod_rows.append([b["batch"], b["line"], b["start"], b["end"], b["qty"], b["overlap_min"], b["decision"], b["reason"], b["note"]])
write_sheet(ws, "MF-1D800候选生产批次清单（10批）", 
    ["内部批次", "产线", "生产开始", "生产结束", "生产量(罐)", "异常窗重叠min", "判定", "判定依据", "备注"], prod_rows,
    [20, 8, 18, 18, 14, 16, 16, 52, 24])

ws = wb.create_sheet("原料批拆分")
raw_detail_rows = [
    ["BP-251014-19", "SP-F2-PREV", "MF-F2-251017-P", "F2", 1500, 780, 270, 60, "窗口前批次，非共用原料批"],
]
for b in AFFECTED:
    raw_detail_rows.append([BASE_LOT, "SP-F2", b["batch"], "F2", b["qty"], b["base_kg"], b["lactose_kg"], b["premix_kg"], "设备路径纳入"])
raw_detail_rows.append(["BP-251016-03", "SP-F2-NEXT", "MF-F2-251019-C", "F2", 1800, 936, 324, 72, "窗口后批次，非共用原料批"])
raw_detail_rows += [
    [BASE_LOT, "SP-F1", "MF-F1-251018-A", "F1", 4500, F1_BASE_KG, 810, 180, "共用原料但设备路径排除"],
    [BASE_LOT, "SP-F3", "MF-F3-251018-A", "F3", 4500, F3_BASE_KG, 810, 180, "共用原料但设备路径排除"],
]
write_sheet(ws, "原料/半成品批次拆分映射", 
    ["原料批", "拆分ID", "成品批次", "产线", "产量(罐)", "基粉投入kg", "乳糖投入kg", "预混料投入kg", "追踪结论"], raw_detail_rows,
    [18, 12, 22, 8, 12, 14, 14, 16, 40],
    notes=["基粉按0.52kg/罐、乳糖按0.18kg/罐、预混料按0.04kg/罐折算；本表用于拆分防漏判，不作原料污染正向扩散。"])

ws = wb.create_sheet("共用拆分核验")
write_sheet(ws, "BP-251015-07多线共用拆分核验", 
    ["拆分ID", "去向产线/地点", "对应批次", "基粉kg", "折合产量罐", "结论", "核验说明"], RAW_SPLIT_ROWS,
    [12, 18, 70, 12, 14, 12, 56])
ws = wb.create_sheet("交叉转运核验")
write_sheet(ws, "异常窗内跨线转运/返工核验", 
    ["核验项", "结果", "证据", "对圈定的影响"],
    [
        ["F2→F1半成品/返工粉转运", "0kg", "MES转运单、返工台账2025-10-17~10-19", "F1不因共用原料批被错扩"],
        ["F2→F3半成品/返工粉转运", "0kg", "MES转运单、返工台账2025-10-17~10-19", "F3不因共用原料批被错扩"],
        ["F1/F3→F2补充投料", "0kg", "称量配料记录", "无额外反向污染路径"],
        ["共用托盘/周转箱", "已按产线专用", "仓储容器台账", "无跨线物理混批证据"],
    ],
    [28, 14, 38, 44])
save_wb(wb, os.path.join(ATT, "附件03_批次生产与原料拆分映射.xlsx"))

# =====================================================
# 附件04 库存销售与渠道分布
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次数量平衡"
bal_rows = []
for b in BATCHES:
    bal_rows.append([b["batch"], b["decision"], b["qty"], b["stock"], b["transit"], b["sold"], b["retention"], b["exposure"], b["balance"], "平" if b["balance"] == b["qty"] else "不平"])
write_sheet(ws, "候选批次数量平衡表（库存+在途+已售+留样=生产量）", 
    ["批次", "判定", "生产量", "在库", "在途", "已售", "留样", "暴露合计", "平衡量", "校验"], bal_rows,
    [20, 16, 10, 10, 10, 10, 10, 12, 12, 8])

ws = wb.create_sheet("受影响分仓库存")
wh_rows = []
for bid in AFFECTED_IDS:
    for wh, qty in WAREHOUSE_MATRIX[bid].items():
        wh_rows.append([bid, wh, qty])
write_sheet(ws, "受影响批次分仓库存明细", ["批次", "仓库", "在库罐数"], wh_rows, [20, 18, 12])

ws = wb.create_sheet("受影响渠道销售")
ch_rows = []
for bid in AFFECTED_IDS:
    for ch, qty in CHANNEL_MATRIX[bid].items():
        ch_rows.append([bid, ch, qty])
write_sheet(ws, "受影响批次分渠道已售明细", ["批次", "渠道", "已售罐数"], ch_rows, [20, 18, 12])

ws = wb.create_sheet("在途明细")
tr_rows = []
for bid in AFFECTED_IDS:
    for lane, qty in TRANSIT_MATRIX[bid].items():
        tr_rows.append([bid, lane, qty, "2025-10-20 08:00", "在途冻结待回仓"])
write_sheet(ws, "受影响批次在途明细", ["批次", "目的仓", "在途罐数", "快照时间", "处置状态"], tr_rows, [20, 18, 12, 20, 18])
save_wb(wb, os.path.join(ATT, "附件04_库存销售与渠道分布.xlsx"))

# =====================================================
# 附件05 批次圈定规则与风险分级
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "圈定规则"
write_sheet(ws, "批次圈定规则BR-01~08", 
    ["规则", "内容", "适用口径"],
    [
        ["BR-01", "保守异常窗=最近有效校准时刻至复校合格时刻；本题=2025-10-17 22:00至2025-10-19 10:30", "设备有效性不能证明的时段全部视为不可信"],
        ["BR-02", "仅物理经过失效设备MD-F2-03的F2产线批次进入设备事件候选范围", "设备事件具有产线/设备路径特异性"],
        ["BR-03", "批次生产时段与异常窗任意交集即整批圈定；无罐级序列可拆分时不按时间切分批次", "防止边界批漏判"],
        ["BR-04", "工艺参数越界用于佐证风险高/低，不作为圈定的必要条件；无直接越界交叉的窗内批次仍须圈定", "防止把 corroborating evidence 误作筛选条件"],
        ["BR-05", "原料批跨多线共用时必须按拆分ID核验去向、产线控制状态和交叉转运；不得按原料批一键扩散或一键排除", "漏判防护"],
        ["BR-06", "暴露量=在库+在途+已售；留样不纳入消费者暴露；库存冻结、在途召回、已售通知分口径输出", "执行口径"],
        ["BR-07", "风险评分=危害严重度H×暴露规模E×发生概率P；H/E/P均1~5，≥30为高，15~29为中，<15为低", "风险分级"],
        ["BR-08", "结论须保留批次、窗口、规则、数量四类专业留痕，报告与附件可交叉复算", "审计留痕"],
    ],
    [10, 82, 48])

ws = wb.create_sheet("风险矩阵")
write_sheet(ws, "金属异物风险推导矩阵", 
    ["维度", "分值", "判定依据"],
    [
        ["危害严重度H", 5, "金属异物可能造成口腔、食道或胃肠道损伤；食用对象为0~6月龄婴儿，脆弱人群后果严重"],
        ["暴露规模E", 4, f"受影响暴露{TOTAL_EXPOSURE:,}罐，覆盖5个销售渠道与多区域仓配"],
        ["发生概率P", 2, "尚无消费者金属异物投诉或实物 confirm；上游筛分/磁棒有效，但末端探测失效且6条关键越界存在"],
        ["风险评分", 40, "H5×E4×P2=40，按BR-07为高风险"],
        ["召回级别建议", "一级召回建议", "高风险且危害可能对婴儿造成严重健康损害；建议24h内启动并按监管要求报告"],
    ],
    [18, 14, 92])

ws = wb.create_sheet("法规与标准")
write_sheet(ws, "法规与标准依据", 
    ["依据", "本题使用方式"],
    [
        ["GB 10765-2021《食品安全国家标准 婴儿配方食品》", "确认BF-1段产品属于婴儿配方食品，安全判断采用脆弱人群保守原则"],
        ["GB 14881-2013《食品安全国家标准 食品生产通用卫生规范》", "设备维护、异物控制与生产过程卫生控制的通用要求"],
        ["《食品召回管理办法》召回分级口径", "按可能导致健康损害的严重程度与紧急程度提出一级召回建议"],
        ["棉朵BloomBaby金属异物控制SOP-QA-017", "测试片挑战、剔除确认、停线隔离与批次留痕的内部执行依据"],
    ],
    [46, 76])
save_wb(wb, os.path.join(ATT, "附件05_批次圈定规则与风险分级.xlsx"))

# =====================================================
# 交付物：受影响批次识别报告
# =====================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
write_sheet(ws, "奶粉产线金属探测仪异常受影响批次识别报告——结论摘要", 
    ["项目", "结论/数量", "依据"],
    [
        ["事件", f"{EVENT_ID}：{EQUIPMENT}校准失效", "附件01"],
        ["保守异常时间窗", "2025-10-17 22:00~2025-10-19 10:30（36.5h）", "最近有效校准至复校合格"],
        ["候选批次", "10批", "附件03"],
        ["受影响批次", f"6批/{TOTAL_AFFECTED_QTY:,}罐", "BR-01~03"],
        ["排除批次", "4批（窗口前1、窗口后1、其他产线2）", "BR-02"],
        ["暴露合计", f"{TOTAL_EXPOSURE:,}罐=在库{TOTAL_STOCK:,}+在途{TOTAL_TRANSIT:,}+已售{TOTAL_SOLD:,}", "附件04"],
        ["留样", f"{TOTAL_RETENTION}罐，不计消费者暴露", "BR-06"],
        ["风险结论", "H5×E4×P2=40，高风险；一级召回建议", "BR-07"],
    ],
    [22, 62, 34])

ws = wb.create_sheet("时间窗反查")
write_sheet(ws, "设备异常时间窗反查", 
    ["节点", "时间", "证据", "反向圈定含义"],
    [
        ["最近有效校准", "2025-10-17 22:00", "CAL-251017-2200", "此后设备有效性不可证明，作为保守起点"],
        ["首次挑战失败", "2025-10-18 08:10", "CHK-251018-0810", "直接证明失效，但不作为起点，避免漏掉夜间产出"],
        ["灵敏度漂移", "2025-10-18 13:20", "CHK-251018-1320", "证明异常持续"],
        ["维修后初校失败", "2025-10-19 09:50", "CAL-251019-0950", "尚未恢复"],
        ["复校合格", "2025-10-19 10:30", "CAL-251019-1030", "设备有效性恢复，作为终点"],
    ],
    [20, 18, 24, 64])

ws = wb.create_sheet("批次圈定明细")
rows = []
for b in BATCHES:
    rows.append([b["batch"], b["line"], b["start"], b["end"], b["qty"], b["overlap_min"], b["deviation_text"], b["decision"], b["reason"]])
write_sheet(ws, "候选批次逐批圈定明细", 
    ["批次", "产线", "开始", "结束", "产量罐", "窗重叠min", "直接越界", "结论", "依据"], rows,
    [20, 8, 18, 18, 12, 12, 26, 16, 56])

ws = wb.create_sheet("原料拆分核验")
write_sheet(ws, "原料批多线共用拆分核验", 
    ["拆分ID", "去向", "批次", "基粉kg", "折合产量罐", "结论", "说明"], RAW_SPLIT_ROWS,
    [12, 18, 70, 12, 14, 12, 56])

ws = wb.create_sheet("暴露数量汇总")
exp_rows = []
for b in AFFECTED:
    exp_rows.append([b["batch"], b["qty"], b["stock"], b["transit"], b["sold"], b["retention"], b["exposure"]])
exp_rows.append(["合计", TOTAL_AFFECTED_QTY, TOTAL_STOCK, TOTAL_TRANSIT, TOTAL_SOLD, TOTAL_RETENTION, TOTAL_EXPOSURE])
write_sheet(ws, "受影响批次暴露数量汇总", 
    ["批次", "生产量", "在库", "在途", "已售", "留样", "暴露合计"], exp_rows,
    [20, 12, 10, 10, 10, 10, 12])

ws = wb.create_sheet("仓渠分布")
dist_rows = []
for wh, qty in WAREHOUSE_TOTALS.items():
    dist_rows.append(["在库", wh, qty])
for lane, qty in TRANSIT_TOTALS.items():
    dist_rows.append(["在途", lane, qty])
for ch, qty in CHANNEL_TOTALS.items():
    dist_rows.append(["已售", ch, qty])
write_sheet(ws, "受影响暴露的仓库/在途/渠道分布", ["口径", "节点/渠道", "数量罐"], dist_rows, [10, 22, 12])

ws = wb.create_sheet("风险与召回")
write_sheet(ws, "风险评估与召回级别建议", 
    ["项目", "结论", "推导链"],
    [
        ["危害", "H5", "金属异物→口腔/食道/胃肠道损伤；0~6月龄婴儿为高脆弱人群"],
        ["暴露", "E4", f"{TOTAL_EXPOSURE:,}罐已进入在库、在途与已售链路，覆盖5个渠道"],
        ["概率", "P2", "无实物金属确认和伤害投诉，但末端探测失效且关键工艺越界6条"],
        ["综合风险", "40=高风险", "H5×E4×P2=40，按BR-07≥30为高"],
        ["召回级别", "一级召回建议", "可能对婴儿造成严重健康损害；建议24h内启动，按监管要求报告"],
        ["处置边界", "其他产线共用原料批不扩散", "F1/F3金属探测仪校准有效且跨线转运0kg"],
    ],
    [18, 22, 84])

ws = wb.create_sheet("复算索引")
write_sheet(ws, "关键数字复算索引", 
    ["数字", "公式/来源", "结果"],
    [
        ["异常窗时长", "2025-10-19 10:30 - 2025-10-17 22:00", "36.5h"],
        ["受影响生产量", "+".join(str(b["qty"]) for b in AFFECTED), TOTAL_AFFECTED_QTY],
        ["在库", "+".join(str(b["stock"]) for b in AFFECTED), TOTAL_STOCK],
        ["在途", "+".join(str(b["transit"]) for b in AFFECTED), TOTAL_TRANSIT],
        ["已售", "+".join(str(b["sold"]) for b in AFFECTED), TOTAL_SOLD],
        ["暴露", f"{TOTAL_STOCK}+{TOTAL_TRANSIT}+{TOTAL_SOLD}", TOTAL_EXPOSURE],
        ["数量平衡", f"暴露{TOTAL_EXPOSURE}+留样{TOTAL_RETENTION}", TOTAL_AFFECTED_QTY],
        ["F2基粉拆分", "+".join(str(b["base_kg"]).rstrip("0").rstrip(".") for b in AFFECTED), int(TOTAL_BASE_KG_F2)],
    ],
    [24, 82, 18])
save_wb(wb, os.path.join(DEL, "奶粉产线金属探测仪异常受影响批次识别报告.xlsx"))

# stats.json：全部由明细重算。
stats = {
    "tid": TID,
    "scene": "奶粉产线金属探测仪校准失效：设备异常时间窗反查+工艺参数越界佐证+原料多线拆分漏判防护",
    "event_id": EVENT_ID,
    "product": PRODUCT,
    "sku": SKU,
    "equipment": EQUIPMENT,
    "window": {
        "start": "2025-10-17 22:00",
        "end": "2025-10-19 10:30",
        "hours": WINDOW_HOURS,
        "definition": "最近有效校准至复校合格的保守异常窗",
    },
    "counts": {
        "candidate_batches": len(BATCHES),
        "affected_batches": len(AFFECTED),
        "excluded_batches": len(EXCLUDED),
        "excluded_before": sum(1 for b in EXCLUDED if b["decision"] == "排除-窗口前"),
        "excluded_after": sum(1 for b in EXCLUDED if b["decision"] == "排除-窗口后"),
        "excluded_other_line": sum(1 for b in EXCLUDED if b["decision"] == "排除-其他产线"),
        "process_deviation_rows": len(DEVIATIONS),
        "direct_deviation_batches": len(DIRECT_DEV_BATCHES),
        "rules": 8,
    },
    "affected": {
        "batch_ids": AFFECTED_IDS,
        "overlap_minutes": {b["batch"]: b["overlap_min"] for b in AFFECTED},
        "production_qty": TOTAL_AFFECTED_QTY,
        "stock": TOTAL_STOCK,
        "transit": TOTAL_TRANSIT,
        "sold": TOTAL_SOLD,
        "retention": TOTAL_RETENTION,
        "exposure": TOTAL_EXPOSURE,
        "balance_check": "暴露13,428+留样72=生产量13,500",
        "stock_by_warehouse": WAREHOUSE_TOTALS,
        "transit_by_destination": TRANSIT_TOTALS,
        "sold_by_channel": CHANNEL_TOTALS,
    },
    "raw_material_split": {
        "base_lot": BASE_LOT,
        "total_lot_kg": 12000,
        "f1_kg": F1_BASE_KG,
        "f2_kg": int(TOTAL_BASE_KG_F2),
        "f3_kg": F3_BASE_KG,
        "retained_kg": 300,
        "split_total_kg": RAW_SPLIT_TOTAL,
        "same_raw_other_line_output_cans": 9000,
        "cross_line_transfer_kg": 0,
        "base_kg_per_can": BASE_KG_PER_CAN,
    },
    "risk": {
        "hazard": 5,
        "exposure": 4,
        "probability": 2,
        "score": 40,
        "grade": "高风险",
        "recall_recommendation": "一级召回建议",
        "logic": "金属异物危害严重(H5)×暴露13,428罐(E4)×无实物确认但控制失效(P2)=40",
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: attachments=5 deliverable=1 affected={len(AFFECTED)}/{len(BATCHES)} qty={TOTAL_AFFECTED_QTY} exposure={TOTAL_EXPOSURE} window={WINDOW_HOURS}h")
