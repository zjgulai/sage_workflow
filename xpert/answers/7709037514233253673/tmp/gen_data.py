#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514233253673 商品安全事件与召回工作流 > 识别受影响商品批次
场景：棉朵BloomBaby 纸尿裤吸水树脂（SAP）原料批次污染，按原料批次→领用记录→
半成品芯体批次→成品批次做正向追溯，输出在库/在途/已售三段存量定位。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
from fractions import Fraction

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037514233253673")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = "2025-12-08"
EVENT_ID = "AQ-2025-1205-SAP01"
BAD_RAW = "RM-SAP-2510-07"
CLEAN_RAW = "RM-SAP-2510-09"
SAP_DOSE_G = 12
FIN_RETENTION = 100
RISK = {"危害": 3, "暴露": 4, "概率": 2}
RISK_SCORE = RISK["危害"] * RISK["暴露"] * RISK["概率"]
RECALL_LEVEL = "二级召回"
CHANNELS = ["天猫旗舰", "京东自营", "抖音电商", "自营小程序", "Amazon US"]
CH2WH = {"天猫旗舰": "杭州中心仓", "京东自营": "杭州中心仓", "抖音电商": "杭州中心仓",
         "自营小程序": "义乌云仓", "Amazon US": "FBA美西仓"}

RAW_LOTS = [
    dict(batch=BAD_RAW, supplier="苏州泉芯高分子", material="纸尿裤吸水树脂SAP", arrival="2025-10-20",
         qty_kg=3600, iqc="初检合格", retest="2025-12-05复检不合格：残留丙烯酸单体1,420mg/kg（内控限值800mg/kg）", status="已冻结"),
    dict(batch=CLEAN_RAW, supplier="苏州泉芯高分子", material="纸尿裤吸水树脂SAP", arrival="2025-10-24",
         qty_kg=4800, iqc="初检合格", retest="2025-12-05平行复检合格", status="正常"),
    dict(batch="RM-SAP-2511-02", supplier="广州穗聚合材料", material="纸尿裤吸水树脂SAP", arrival="2025-11-08",
         qty_kg=3600, iqc="初检合格", retest="未涉及本次复检范围", status="正常"),
]

ISSUES = [
    ("IS-251021-01", "2025-10-21", BAD_RAW, 480, "CORE-251021-A"),
    ("IS-251022-01", "2025-10-22", BAD_RAW, 480, "CORE-251022-A"),
    ("IS-251024-01", "2025-10-24", BAD_RAW, 480, "CORE-251024-B"),
    ("IS-251027-01", "2025-10-27", BAD_RAW, 480, "CORE-251027-A"),
    ("IS-251029-01", "2025-10-29", BAD_RAW, 480, "CORE-251029-C"),
    ("IS-251103-01", "2025-11-03", BAD_RAW, 480, "CORE-251103-A"),
    ("IS-251103-02", "2025-11-03", CLEAN_RAW, 480, "CORE-251103-B"),
    ("IS-251106-01", "2025-11-06", CLEAN_RAW, 360, "CORE-251106-B"),
    ("IS-251107-01", "2025-11-07", CLEAN_RAW, 288, "CORE-251107-B"),
]
ISSUE_BY_SEMI = {x[4]: x for x in ISSUES}

# 半成品芯体批次：480kg / 12g = 40,000片投料芯体；500片为过程损耗与留样。
SEMI = []
for semi, date, line in [
    ("CORE-251021-A", "2025-10-21", "芯体线C1"), ("CORE-251022-A", "2025-10-22", "芯体线C1"),
    ("CORE-251024-B", "2025-10-24", "芯体线C2"), ("CORE-251027-A", "2025-10-27", "芯体线C1"),
    ("CORE-251029-C", "2025-10-29", "芯体线C2"), ("CORE-251103-A", "2025-11-03", "芯体线C1"),
    ("CORE-251103-B", "2025-11-03", "芯体线C2"), ("CORE-251106-B", "2025-11-06", "芯体线C2"),
    ("CORE-251107-B", "2025-11-07", "芯体线C1"),
]:
    iss = ISSUE_BY_SEMI[semi]
    kg = iss[3]
    starts = kg * 1000 // SAP_DOSE_G
    good = starts - 500
    SEMI.append(dict(batch=semi, date=date, line=line, raw=iss[2], issue=iss[0], kg=kg,
                     starts=starts, good=good, loss=500, contaminated=(iss[2] == BAD_RAW)))
SEMI_BY = {x["batch"]: x for x in SEMI}

# 批次树边：半成品芯体 -> 成品批次（单位：片/件）。CORE-251103-A 余8,000片半成品未投产。
EDGES = [
    ("CORE-251021-A", "FG-251022-S01", 24000), ("CORE-251021-A", "FG-251023-S02", 15500),
    ("CORE-251022-A", "FG-251023-S02", 14500), ("CORE-251022-A", "FG-251024-M01", 25000),
    ("CORE-251024-B", "FG-251024-M01", 15000), ("CORE-251024-B", "FG-251025-M02", 24500),
    ("CORE-251027-A", "FG-251025-M02", 15500), ("CORE-251027-A", "FG-251028-L01", 24000),
    ("CORE-251029-C", "FG-251028-L01", 16000), ("CORE-251029-C", "FG-251030-XL01", 23500),
    ("CORE-251103-A", "FG-251030-XL01", 16500), ("CORE-251103-A", "FG-251104-XL02", 15000),
    ("CORE-251103-B", "FG-251104-XL02", 10000), ("CORE-251103-B", "FG-251105-NB01", 29500),
    ("CORE-251106-B", "FG-251106-L02", 29500), ("CORE-251107-B", "FG-251107-S03", 23500),
]
SEMI_STOCK = {"CORE-251103-A": 8000}

FIN_META = {
    "FG-251022-S01": ("BB-DP-S02", "云柔纸尿裤S码", "包装线P1", "2025-10-22", "S"),
    "FG-251023-S02": ("BB-DP-S02", "云柔纸尿裤S码", "包装线P1", "2025-10-23", "S"),
    "FG-251024-M01": ("BB-DP-M03", "云柔纸尿裤M码", "包装线P1", "2025-10-24", "M"),
    "FG-251025-M02": ("BB-DP-M03", "云柔纸尿裤M码", "包装线P2", "2025-10-25", "M"),
    "FG-251028-L01": ("BB-DP-L04", "云柔纸尿裤L码", "包装线P2", "2025-10-28", "L"),
    "FG-251030-XL01": ("BB-DP-XL05", "云柔纸尿裤XL码", "包装线P1", "2025-10-30", "XL"),
    "FG-251104-XL02": ("BB-DP-XL05", "云柔纸尿裤XL码", "包装线P2", "2025-11-04", "XL"),
    "FG-251105-NB01": ("BB-DP-NB01", "云柔纸尿裤NB码", "包装线P2", "2025-11-05", "NB"),
    "FG-251106-L02": ("BB-DP-L04", "云柔纸尿裤L码", "包装线P1", "2025-11-06", "L"),
    "FG-251107-S03": ("BB-DP-S02", "云柔纸尿裤S码", "包装线P1", "2025-11-07", "S"),
}

FIN = []
for batch, meta in FIN_META.items():
    edges = [(s, q) for s, f, q in EDGES if f == batch]
    qty = sum(q for _, q in edges)
    bad_units = sum(q for s, q in edges if SEMI_BY[s]["contaminated"])
    clean_units = qty - bad_units
    sku, name, line, date, size = meta
    FIN.append(dict(batch=batch, sku=sku, name=name, line=line, date=date, size=size, qty=qty,
                    edges=edges, bad_units=bad_units, clean_units=clean_units,
                    bad_share=Fraction(bad_units, qty), affected=bad_units > 0))
FIN_BY = {x["batch"]: x for x in FIN}

# 半成品投入/库存闭环校验。
for s in SEMI:
    used = sum(q for ss, _, q in EDGES if ss == s["batch"])
    stock = SEMI_STOCK.get(s["batch"], 0)
    assert used + stock == s["good"], (s["batch"], used, stock, s["good"])

# 渠道快照。先按批次得出三段总量，再按渠道权重分配，保证逐批闭环。
CHANNEL_W = {
    "S": [.35, .23, .18, .10, .14], "M": [.32, .26, .18, .09, .15],
    "L": [.30, .25, .20, .10, .15], "XL": [.28, .24, .20, .10, .18],
    "NB": [.36, .25, .15, .12, .12],
}
SEG_RATIO = {
    "FG-251022-S01": (.76, .05), "FG-251023-S02": (.72, .06), "FG-251024-M01": (.68, .07),
    "FG-251025-M02": (.64, .08), "FG-251028-L01": (.58, .10), "FG-251030-XL01": (.50, .12),
    "FG-251104-XL02": (.36, .15), "FG-251105-NB01": (.32, .18), "FG-251106-L02": (.28, .18),
    "FG-251107-S03": (.25, .20),
}

def allocate(total, weights):
    vals = [total * w for w in weights]
    out = [int(v) for v in vals]
    rem = total - sum(out)
    order = sorted(range(len(weights)), key=lambda i: (vals[i] - out[i], weights[i]), reverse=True)
    for i in order[:rem]:
        out[i] += 1
    return out

INV = {}
SEGMENTS = {}
for b in FIN:
    n = b["qty"] - FIN_RETENTION
    sr, tr = SEG_RATIO[b["batch"]]
    sold = int(n * sr)
    transit = int(n * tr)
    stock = n - sold - transit
    SEGMENTS[b["batch"]] = dict(stock=stock, transit=transit, sold=sold, total=n)
    INV[b["batch"]] = {}
    for seg_name, seg_total in [("stock", stock), ("transit", transit), ("sold", sold)]:
        vals = allocate(seg_total, CHANNEL_W[b["size"]])
        for c, v in zip(CHANNELS, vals):
            INV[b["batch"]].setdefault(c, {})[seg_name] = v

for b in FIN:
    ss = [sum(INV[b["batch"]][c][k] for c in CHANNELS) for k in ("stock", "transit", "sold")]
    assert ss == [SEGMENTS[b["batch"]]["stock"], SEGMENTS[b["batch"]]["transit"], SEGMENTS[b["batch"]]["sold"]]
    assert sum(ss) + FIN_RETENTION == b["qty"]

AFFECTED = [b for b in FIN if b["affected"]]
EXEMPT = [b for b in FIN if not b["affected"]]
BAD_SEMIS = [s for s in SEMI if s["contaminated"]]
CLEAN_SEMIS = [s for s in SEMI if not s["contaminated"]]

def seg_agg(rows):
    return tuple(sum(SEGMENTS[b["batch"]][k] for b in rows) for k in ("stock", "transit", "sold"))

AFF_STOCK, AFF_TRANSIT, AFF_SOLD = seg_agg(AFFECTED)
AFF_TOTAL = AFF_STOCK + AFF_TRANSIT + AFF_SOLD
AFF_QTY = sum(b["qty"] for b in AFFECTED)
AFF_RET = FIN_RETENTION * len(AFFECTED)
CH_TOT = {c: tuple(sum(INV[b["batch"]][c][k] for b in AFFECTED) for k in ("stock", "transit", "sold")) for c in CHANNELS}
HZ_STOCK = sum(CH_TOT[c][0] for c in ["天猫旗舰", "京东自营", "抖音电商"])

RAW_ISSUED_BAD = sum(x[3] for x in ISSUES if x[2] == BAD_RAW)
RAW_BAD = next(x for x in RAW_LOTS if x["batch"] == BAD_RAW)
RAW_UNISSUED = RAW_BAD["qty_kg"] - RAW_ISSUED_BAD - 60
BAD_SEMI_STARTS = sum(s["starts"] for s in BAD_SEMIS)
BAD_SEMI_GOOD = sum(s["good"] for s in BAD_SEMIS)
BAD_SEMI_LOSS = sum(s["loss"] for s in BAD_SEMIS)
BAD_SEMI_USED = sum(q for s, _, q in EDGES if SEMI_BY[s]["contaminated"])
BAD_SEMI_STOCK = sum(SEMI_STOCK.get(s["batch"], 0) for s in BAD_SEMIS)
MIXED = [b for b in AFFECTED if b["clean_units"] > 0]
FULL = [b for b in AFFECTED if b["clean_units"] == 0]

# ============ 附件01 原料污染事件与检测通报 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "事件与检测"
hdr = ["项目", "内容"]
write_title(ws, f"{BRAND} · SAP原料污染事件与检测通报（{EVENT_ID}）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for row in [
    ("事件编号", EVENT_ID),
    ("触发来源", "供应商2025-12-05质量预警+棉朵第三方留样复检，双向证据一致"),
    ("污染原料批次", f"{BAD_RAW}（苏州泉芯高分子，2025-10-20入库3,600kg）"),
    ("检测结果", "残留丙烯酸单体1,420mg/kg，内控放行限值800mg/kg，超标1.775倍；平行样1,390mg/kg"),
    ("标准与口径", "GB/T 28004.1-2021《纸尿裤 第1部分：婴儿纸尿裤》、GB 15979《一次性使用卫生用品卫生要求》及企业内控SAP验收标准；数值限值为企业内控口径"),
    ("风险机理", "残留丙烯酸单体具皮肤刺激性；婴幼儿纸尿裤为长时间贴肤使用，暴露面大；本事件无确认伤害案例"),
    ("事件定级", f"{RECALL_LEVEL}：危害{RISK['危害']}×暴露{RISK['暴露']}×概率{RISK['概率']}={RISK_SCORE}，落入二级区间16~35"),
    ("追溯主线", "只按原料批次→领用记录→半成品芯体批次→成品批次正向追踪；不得按设备异常时间窗反推替代"),
    ("数据基准", f"{BASE_DATE} 24:00渠道库存批次快照"),
]:
    ws.append(list(row))
autowidth(ws, [16, 110]); wrap_all(ws)

ws = wb.create_sheet("原料批次台账")
hdr = ["原料批次", "供应商", "物料", "入库日期", "入库量kg", "IQC初检", "事件后复检", "状态"]
write_title(ws, f"{BRAND} · SAP原料批次台账", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for r in RAW_LOTS:
    ws.append([r["batch"], r["supplier"], r["material"], r["arrival"], r["qty_kg"], r["iqc"], r["retest"], r["status"]])
autowidth(ws, [16, 17, 18, 12, 10, 10, 55, 10]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", f"{BAD_RAW}入库3,600kg：领用{RAW_ISSUED_BAD}kg、未领用封存{RAW_UNISSUED}kg、IQC/留样60kg；未领用与留样不折算为成品暴露，但须封存。"])

ws = wb.create_sheet("风险分级依据")
hdr = ["维度", "分值", "判定依据"]
write_title(ws, f"{BRAND} · 召回级别判定依据（内控矩阵）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for row in [
    ("危害H", RISK["危害"], "残留丙烯酸单体可致皮肤刺激/接触性皮炎；未见严重不可逆伤害证据，取3/5"),
    ("暴露E", RISK["暴露"], "婴幼儿贴肤长时间使用，受影响成品批已跨国内电商与Amazon US销售，取4/5"),
    ("概率P", RISK["概率"], "污染为批次性原料问题但当前无聚集性客诉，取2/5"),
    ("综合评分", RISK_SCORE, "H×E×P=3×4×2=24；矩阵规则：<16三级、16~35二级、≥36一级"),
    ("结论", RECALL_LEVEL, "二级召回：24h冻结与拦截、48h启动消费者通知，按批次全量控制"),
]:
    ws.append(list(row))
autowidth(ws, [12, 8, 100]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件01_原料污染事件与检测通报.xlsx"))

# ============ 附件02 原料领用与半成品批次树 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "原料领用记录"
hdr = ["领用单号", "领用日期", "原料批次", "领用量kg", "半成品芯体批次", "车间", "追溯状态"]
write_title(ws, f"{BRAND} · SAP原料领用记录（ERP/WMS）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for x in ISSUES:
    ws.append([x[0], x[1], x[2], x[3], x[4], "芯体车间", "污染批次链路" if x[2] == BAD_RAW else "合格对照链路"])
autowidth(ws, [14, 12, 16, 10, 16, 10, 16]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", f"{BAD_RAW}共6笔领用，每笔480kg，合计{RAW_ISSUED_BAD}kg；领用单是原料到半成品的唯一合法连接，不允许用生产日期邻近替代。"])

ws = wb.create_sheet("半成品批次台账")
hdr = ["半成品芯体批次", "生产日期", "芯体线", "原料批次", "SAP投料kg", "投料芯体片数", "合格芯体片数", "损耗/留样", "污染链路"]
write_title(ws, f"{BRAND} · 半成品芯体批次台账", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for s in SEMI:
    ws.append([s["batch"], s["date"], s["line"], s["raw"], s["kg"], s["starts"], s["good"], s["loss"], "是" if s["contaminated"] else "否"])
autowidth(ws, [16, 12, 10, 16, 10, 13, 13, 10, 10]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", f"SAP剂量{SAP_DOSE_G}g/片；480kg投料=40,000片投料芯体。污染链6批投料{BAD_SEMI_STARTS:,}片，合格{BAD_SEMI_GOOD:,}片，损耗/留样{BAD_SEMI_LOSS:,}片。"])

ws = wb.create_sheet("批次树边表")
hdr = ["上级节点", "下级节点", "边类型", "数量", "单位", "说明"]
write_title(ws, f"{BRAND} · 原料→半成品→成品批次树边表", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for x in ISSUES:
    ws.append([x[2], x[4], "原料领用", x[3], "kg", f"领用单{x[0]}"])
for s, f, q in EDGES:
    ws.append([s, f, "芯体投料", q, "片/件", "污染链路" if SEMI_BY[s]["contaminated"] else "合格链路"])
for s, q in SEMI_STOCK.items():
    ws.append([s, "半成品库存", "未投产结余", q, "片", "需冻结，不进入成品暴露"])
autowidth(ws, [16, 16, 12, 10, 8, 32]); wrap_all(ws)

ws = wb.create_sheet("半成品存量")
hdr = ["半成品批次", "合格芯体片数", "已投产片数", "未投产库存", "损耗/留样", "闭环校验"]
write_title(ws, f"{BRAND} · 半成品芯体存量闭环", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for s in SEMI:
    used = sum(q for ss, _, q in EDGES if ss == s["batch"])
    stock = SEMI_STOCK.get(s["batch"], 0)
    ws.append([s["batch"], s["good"], used, stock, s["loss"], "OK" if used + stock == s["good"] else "ERROR"])
autowidth(ws, [16, 13, 12, 12, 10, 10]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件02_原料领用与半成品批次树.xlsx"))

# ============ 附件03 成品生产批次台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "成品批次台账"
hdr = ["成品批次", "SKU", "品名", "包装线", "生产日期", "成品数量", "污染芯体投入", "合格芯体投入", "污染投入占比", "追溯结论"]
write_title(ws, f"{BRAND} · 成品生产批次台账（批次树成品层）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in FIN:
    share = float(b["bad_share"]) * 100
    ws.append([b["batch"], b["sku"], b["name"], b["line"], b["date"], b["qty"], b["bad_units"], b["clean_units"],
               f"{share:.1f}%", "受影响·整批控制" if b["affected"] else "排除"])
autowidth(ws, [16, 11, 16, 10, 12, 10, 13, 13, 12, 16]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "凡成品批次存在任意数量的污染芯体投入，即按整批控制；占比只用于排序与解释，不按占比折算暴露量。"])

ws = wb.create_sheet("成品组成明细")
hdr = ["成品批次", "半成品批次", "投入片数", "半成品原料批次", "污染链路", "成品内投入占比"]
write_title(ws, f"{BRAND} · 成品批次组成明细", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for s, f, q in EDGES:
    b = FIN_BY[f]; sm = SEMI_BY[s]
    ws.append([f, s, q, sm["raw"], "是" if sm["contaminated"] else "否", f"{q/b['qty']*100:.1f}%"])
autowidth(ws, [16, 16, 10, 16, 10, 13]); wrap_all(ws)

ws = wb.create_sheet("排除边界")
hdr = ["成品批次", "排除类型", "排除理由"]
write_title(ws, f"{BRAND} · 非受影响批次与边界说明", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
boundary_rows = [
    ("FG-251105-NB01", "无污染边", "仅使用CORE-251103-B合格芯体；虽与受影响FG-251104-XL02共用该合格芯体批次，但不含污染芯体投入"),
    ("FG-251106-L02", "无污染边", "使用CORE-251106-B，对应合格原料RM-SAP-2510-09；包装线相近不构成追溯边"),
    ("FG-251107-S03", "无污染边", "使用CORE-251107-B，对应合格原料RM-SAP-2510-09；生产日期接近不纳入"),
]
for r in boundary_rows:
    ws.append(list(r))
autowidth(ws, [16, 12, 96]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_成品生产批次台账.xlsx"))

# ============ 附件04 渠道库存销售批次快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "批次渠道快照"
hdr = ["成品批次", "SKU", "品名", "渠道", "对应仓", "在库件数", "在途件数", "已售件数", "追溯状态"]
write_title(ws, f"{BRAND} · 渠道库存销售批次快照（基准{BASE_DATE} 24:00）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in FIN:
    for c in CHANNELS:
        v = INV[b["batch"]][c]
        ws.append([b["batch"], b["sku"], b["name"], c, CH2WH[c], v["stock"], v["transit"], v["sold"],
                   "受影响" if b["affected"] else "排除"])
autowidth(ws, [16, 11, 16, 11, 11, 10, 10, 10, 10]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", f"在途=仓间调拨/FBA头程已发未到仓；已售=已成交订单量；每批成品数量=在库+在途+已售+质量留存{FIN_RETENTION}件。"])

ws = wb.create_sheet("受影响汇总")
hdr = ["渠道", "对应仓", "在库冻结", "在途拦截", "已售通知", "三段合计"]
write_title(ws, f"{BRAND} · 受影响批次渠道汇总", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for c in CHANNELS:
    v = CH_TOT[c]
    ws.append([c, CH2WH[c], v[0], v[1], v[2], sum(v)])
ws.append(["合计", "—", AFF_STOCK, AFF_TRANSIT, AFF_SOLD, AFF_TOTAL])
autowidth(ws, [12, 11, 11, 11, 11, 11]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件04_渠道库存销售批次快照.xlsx"))

# ============ 附件05 追溯圈定规则与处置口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "追溯规则"
hdr = ["规则编号", "规则名称", "规则内容", "备注"]
write_title(ws, f"{BRAND} · 原料污染批次正向追溯规则 TR-01~10", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
rules = [
    ("TR-01", "触发与证据", "原料批次经供应商预警与第三方留样复检双重确认不合格后，启动正向追溯；仅凭客诉或时间邻近不得圈定。", "本题检测值1,420mg/kg vs 内控800mg/kg"),
    ("TR-02", "原料正向链路", "唯一链路=原料批次→ERP领用记录→半成品芯体批次→成品批次；禁止使用设备异常时间窗反查替代原料链。", "与产线设备题差异化"),
    ("TR-03", "任意投入即整批控制", "成品批次只要存在任意数量污染芯体投入，即整批列为受影响批次；不按污染投入占比折算暴露量。", "混合批同样整批控制"),
    ("TR-04", "批次树扩散", "同一半成品拆入多个成品时沿全部边扩散；多个半成品汇入同一成品时取并集；成品内占比如实标注。", "不得漏算跨SKU扩散"),
    ("TR-05", "排除规则", "无污染原料领用边、仅共用合格半成品、仅生产线或生产日期相近的成品批次均排除，并须明示理由。", "防止过度召回"),
    ("TR-06", "三段存量定位", "受影响成品按在库、在途、已售三段定位：在库冻结、在途到仓拦截、已售通知召回；质量留存单独封存。", "基准日以快照为准"),
    ("TR-07", "原料与半成品控制", "污染原料未领用部分与留样立即封存；未投产污染芯体库存冻结，不进入成品三段暴露量。", "原料/半成品另行隔离"),
    ("TR-08", "召回级别", "内控矩阵H×E×P：<16三级、16~35二级、≥36一级。本事件3×4×2=24，判二级召回。", "二级=24h冻结、48h通知"),
    ("TR-09", "数据闭环", "每批成品数量=在库+在途+已售+质量留存；半成品合格数=投产+未投产库存；原料入库量=领用+未领用+检验留样。", "所有数量须可复算"),
    ("TR-10", "渠道-仓执行", "天猫/京东/抖音对应杭州中心仓，自营小程序对应义乌云仓，Amazon US对应FBA美西仓；按仓冻结、按渠道通知。", "FBA按仓内批次库存冻结"),
]
for r in rules:
    ws.append(list(r))
autowidth(ws, [9, 16, 92, 26]); wrap_all(ws)

ws = wb.create_sheet("渠道执行要求")
hdr = ["渠道", "对应仓", "在库动作", "在途动作", "已售动作", "时限"]
write_title(ws, f"{BRAND} · 二级召回渠道执行要求", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for c in CHANNELS:
    ws.append([c, CH2WH[c], "冻结在售并隔离批次库存", "到仓拦截，不得上架", "站内信/短信/邮件通知退款或换货", "24h冻结拦截；48h启动通知"])
autowidth(ws, [12, 11, 24, 20, 30, 25]); wrap_all(ws)

ws = wb.create_sheet("召回分级矩阵")
hdr = ["级别", "评分区间", "典型含义", "执行要求"]
write_title(ws, f"{BRAND} · 召回级别内控矩阵", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for r in [
    ("一级召回", "H×E×P≥36", "可能造成严重伤害或已发生严重伤害", "立即停止销售并启动最高级应急"),
    ("二级召回", "16≤H×E×P<36", "可能造成可逆健康影响，暴露面较大", "24h冻结/拦截，48h通知消费者"),
    ("三级召回", "H×E×P<16", "轻微质量缺陷或低概率低暴露", "限期下架整改与风险监测"),
]:
    ws.append(list(r))
autowidth(ws, [10, 16, 45, 38]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_追溯圈定规则与处置口径.xlsx"))

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "追溯结论总览"
hdr = ["结论项", "数量/结论", "复算口径"]
write_title(ws, f"{BRAND} · SAP原料污染批次正向追溯与受影响商品识别报告（{EVENT_ID}）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
summary_rows = [
    ("污染原料批次", BAD_RAW, f"入库3,600kg=领用{RAW_ISSUED_BAD}kg+未领用{RAW_UNISSUED}kg+检验留样60kg"),
    ("污染半成品", f"{len(BAD_SEMIS)}批", f"投料{BAD_SEMI_STARTS:,}片=合格{BAD_SEMI_GOOD:,}片+损耗/留样{BAD_SEMI_LOSS:,}片"),
    ("半成品去向", f"投产{BAD_SEMI_USED:,}片；库存{BAD_SEMI_STOCK:,}片", f"{BAD_SEMI_USED:,}+{BAD_SEMI_STOCK:,}={BAD_SEMI_GOOD:,}"),
    ("受影响成品", f"{len(AFFECTED)}批/{AFF_QTY:,}件", "任意污染芯体投入即整批控制；含1个混合批"),
    ("三段存量", f"在库{AFF_STOCK:,}+在途{AFF_TRANSIT:,}+已售{AFF_SOLD:,}={AFF_TOTAL:,}件", f"成品数量{AFF_QTY:,}=三段{AFF_TOTAL:,}+质量留存{AFF_RET:,}"),
    ("召回级别", RECALL_LEVEL, f"危害3×暴露4×概率2={RISK_SCORE}，二级区间16~35"),
]
for r in summary_rows:
    ws.append(list(r))
autowidth(ws, [16, 32, 78]); wrap_all(ws)

ws = wb.create_sheet("批次树扩散明细")
hdr = ["污染半成品", "原料领用单", "合格芯体", "已投产", "未投产库存", "下游成品批次", "扩散说明"]
write_title(ws, f"{BRAND} · 批次树扩散明细（原料{BAD_RAW}）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for s in BAD_SEMIS:
    edges = [(f, q) for ss, f, q in EDGES if ss == s["batch"]]
    txt = "；".join(f"{f}({q:,}片)" for f, q in edges) if edges else "未投产"
    ws.append([s["batch"], s["issue"], s["good"], sum(q for _, q in edges), SEMI_STOCK.get(s["batch"], 0), txt,
               "一枝多叉扩散" if len(edges) > 1 else "单一下游/库存"])
autowidth(ws, [16, 14, 11, 11, 12, 75, 16]); wrap_all(ws)

ws = wb.create_sheet("成品批次圈定")
hdr = ["成品批次", "SKU", "成品数量", "污染芯体投入", "合格芯体投入", "污染占比", "圈定结论", "优先级说明"]
write_title(ws, f"{BRAND} · 受影响成品批次圈定（{len(AFFECTED)}批）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in AFFECTED:
    pri = "A：全污染芯体链" if b["clean_units"] == 0 else "B：混合批，仍整批控制"
    ws.append([b["batch"], b["sku"], b["qty"], b["bad_units"], b["clean_units"], f"{float(b['bad_share'])*100:.1f}%",
               "受影响·二级召回整批控制", pri])
autowidth(ws, [16, 11, 10, 13, 13, 10, 24, 28]); wrap_all(ws)

ws = wb.create_sheet("三段存量定位")
hdr = ["成品批次", "渠道", "对应仓", "在库冻结", "在途拦截", "已售通知", "三段合计"]
write_title(ws, f"{BRAND} · 在库/在途/已售三段存量定位（受影响批次×渠道）", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in AFFECTED:
    for c in CHANNELS:
        v = INV[b["batch"]][c]
        ws.append([b["batch"], c, CH2WH[c], v["stock"], v["transit"], v["sold"], v["stock"] + v["transit"] + v["sold"]])
ws.append(["合计", "全部渠道", "—", AFF_STOCK, AFF_TRANSIT, AFF_SOLD, AFF_TOTAL])
autowidth(ws, [16, 11, 11, 10, 10, 10, 10]); wrap_all(ws)

ws = wb.create_sheet("排除与边界")
hdr = ["对象", "结论", "依据"]
write_title(ws, f"{BRAND} · 排除批次与边界事项", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for row in [
    ("FG-251105-NB01", "排除", "仅使用合格芯体CORE-251103-B；与混合批共用合格半成品不构成污染边"),
    ("FG-251106-L02", "排除", "全部投入来自RM-SAP-2510-09合格链；包装线相近不是追溯边"),
    ("FG-251107-S03", "排除", "全部投入来自RM-SAP-2510-09合格链；生产日期接近不纳入"),
    (f"{BAD_RAW}未领用部分", "封存", f"未领用{RAW_UNISSUED}kg+检验留样60kg，按原料隔离，不进入成品三段暴露量"),
    ("CORE-251103-A库存", "冻结", f"未投产污染芯体{BAD_SEMI_STOCK:,}片，按半成品冻结，不进入成品三段暴露量"),
    ("FG-251104-XL02", "边界保留", "混合批：污染芯体15,000片+合格芯体10,000片；按TR-03整批控制，不按60%折算"),
]:
    ws.append(list(row))
autowidth(ws, [20, 12, 100]); wrap_all(ws)

ws = wb.create_sheet("口径说明")
hdr = ["口径项", "说明"]
write_title(ws, f"{BRAND} · 追溯口径说明", len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for row in [
    ("基准", f"事件{EVENT_ID}；渠道快照基准{BASE_DATE} 24:00；规则TR-01~10"),
    ("原料闭环", f"3,600kg={RAW_ISSUED_BAD}kg领用+{RAW_UNISSUED}kg未领用+60kg检验留样"),
    ("半成品闭环", f"{BAD_SEMI_STARTS:,}片投料={BAD_SEMI_GOOD:,}片合格+{BAD_SEMI_LOSS:,}片损耗/留样；{BAD_SEMI_GOOD:,}片={BAD_SEMI_USED:,}片投产+{BAD_SEMI_STOCK:,}片库存"),
    ("成品闭环", f"{AFF_QTY:,}件受影响成品={AFF_STOCK:,}在库+{AFF_TRANSIT:,}在途+{AFF_SOLD:,}已售+{AFF_RET:,}质量留存"),
    ("渠道分布", f"在库冻结{AFF_STOCK:,}件：杭州中心仓{HZ_STOCK:,}+义乌云仓{CH_TOT['自营小程序'][0]:,}+FBA美西仓{CH_TOT['Amazon US'][0]:,}"),
    ("差异边界", "本报告只做原料正向追溯；不得用设备异常时间窗反查替代领用记录链"),
]:
    ws.append(list(row))
autowidth(ws, [14, 112]); wrap_all(ws)
wb.save(os.path.join(DEL, "SAP原料污染批次正向追溯与受影响商品识别报告.xlsx"))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE, brand=BRAND, event=EVENT_ID, recall_level=RECALL_LEVEL,
    risk=dict(hazard=3, exposure=4, probability=2, score=RISK_SCORE, band="16~35二级"),
    raw=dict(batch=BAD_RAW, receipt_kg=3600, issued_kg=RAW_ISSUED_BAD, unissued_kg=RAW_UNISSUED,
             sample_kg=60, closure_ok=(RAW_ISSUED_BAD + RAW_UNISSUED + 60 == 3600)),
    semi=dict(batches=[s["batch"] for s in BAD_SEMIS], starts=BAD_SEMI_STARTS, good=BAD_SEMI_GOOD,
              loss=BAD_SEMI_LOSS, used_in_finished=BAD_SEMI_USED, stock=BAD_SEMI_STOCK,
              closure_ok=(BAD_SEMI_USED + BAD_SEMI_STOCK == BAD_SEMI_GOOD)),
    finished=dict(total_batches=len(FIN), affected=len(AFFECTED), exempt=len(EXEMPT),
                  affected_qty=AFF_QTY, retention=AFF_RET,
                  stock=AFF_STOCK, transit=AFF_TRANSIT, sold=AFF_SOLD, exposure=AFF_TOTAL,
                  closure_ok=(AFF_STOCK + AFF_TRANSIT + AFF_SOLD + AFF_RET == AFF_QTY)),
    affected_batches=[dict(batch=b["batch"], sku=b["sku"], qty=b["qty"], bad_units=b["bad_units"],
                           clean_units=b["clean_units"], bad_share=float(b["bad_share"]),
                           stock=SEGMENTS[b["batch"]]["stock"], transit=SEGMENTS[b["batch"]]["transit"],
                           sold=SEGMENTS[b["batch"]]["sold"]) for b in AFFECTED],
    exempt_batches=[b["batch"] for b in EXEMPT],
    mixed_batches=[b["batch"] for b in MIXED], full_chain_batches=[b["batch"] for b in FULL],
    channels={c: dict(stock=CH_TOT[c][0], transit=CH_TOT[c][1], sold=CH_TOT[c][2], total=sum(CH_TOT[c])) for c in CHANNELS},
    warehouses=dict(hangzhou=HZ_STOCK, yiwu=CH_TOT["自营小程序"][0], fba_west=CH_TOT["Amazon US"][0]),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
print("raw kg:", stats["raw"])
print("semi:", BAD_SEMI_GOOD, "=", BAD_SEMI_USED, "+", BAD_SEMI_STOCK)
print("affected:", len(AFFECTED), "batches", AFF_QTY, "=", AFF_STOCK, "+", AFF_TRANSIT, "+", AFF_SOLD, "+", AFF_RET)
