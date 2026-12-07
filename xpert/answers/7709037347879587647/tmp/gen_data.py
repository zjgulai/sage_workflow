#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037347879587647 商品下架与召回协同工作流 > 识别商品下架范围
场景：棉朵BloomBaby 批次质量事故——纸尿裤 NB-DB02 金属异物投诉，
  三层圈定：层1同批次（投诉锁定）、层2同产线污染窗口、层3同原料供应商关联。
  基准日 2025-11-22（事件E-2025-1122-01，二级质量事件）。
与同 s3 参考题 7705057634844118847（安全座椅织带召回+资质合规下架双线）差异：
  - 单质量事故三层圈定（同批次/同产线/同供应商卷料），非召回线+合规线下架双线；
  - 异物来源双假设并行：L2导流槽切刀磨损（窗口11-10~11-16）+ NW-TOP无纺布卷
    NW-2510/NW-2512 金属丝网残留；
  - 处置分级：层1/层3→召回级（在库+在途+已售），仅层2→预防性下架级
    （在库+在途冻结，已售观察），多层命中DL-08取最高级去重；
  - 豁免须明示：窗口前/切刀更换后批次、合格卷料批次、SUP-B不同供应商物料。
输入：附件01投诉与检测通报、附件02排产台账(15批)、附件03卷料IQC+领料映射、
  附件04渠道库存批次快照、附件05规则DL-01~10与渠道执行要求。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037347879587647")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = "2025-11-22"                      # 库存快照基准（24:00）
EVENT_ID = "E-2025-1122-01"                   # 二级质量事件
WIN_LO, WIN_HI = dt.date(2025, 11, 10), dt.date(2025, 11, 16)   # L2切刀污染窗口
RETENTION = 50                                # 每批质检留存/损耗
CHANNELS = ["天猫旗舰", "京东自营", "拼多多旗舰", "自营独立站", "Amazon US"]
CH2WH = {"天猫旗舰": "杭州中心仓", "京东自营": "杭州中心仓", "拼多多旗舰": "杭州中心仓",
         "自营独立站": "义乌仓", "Amazon US": "FBA美西仓"}

# ============ 排产台账（附件02主表，15批） ============
# batch/sku/品名/产线/生产日期/班次/领用卷料批次/生产量
PROD = [
 dict(batch="PD-251108-L2", sku="NB-DB02", name="云柔纸尿裤S码",  line="L2", date="2025-11-08", shift="白班", roll="NW-2508", qty=12000),
 dict(batch="PD-251110-L2", sku="NB-DB02", name="云柔纸尿裤S码",  line="L2", date="2025-11-10", shift="白班", roll="NW-2510", qty=12000),
 dict(batch="PD-251111-L2", sku="NB-DB03", name="云柔纸尿裤M码",  line="L2", date="2025-11-11", shift="晚班", roll="NW-2510", qty=10000),
 dict(batch="PD-251112-L2", sku="NB-DB02", name="云柔纸尿裤S码",  line="L2", date="2025-11-12", shift="白班", roll="NW-2511", qty=12000),
 dict(batch="PD-251113-L2", sku="NB-DB03", name="云柔纸尿裤M码",  line="L2", date="2025-11-13", shift="晚班", roll="NW-2511", qty=10000),
 dict(batch="PD-251114-L2", sku="NB-DB02", name="云柔纸尿裤S码",  line="L2", date="2025-11-14", shift="白班", roll="NW-2512", qty=12000),
 dict(batch="PD-251115-L2", sku="NB-DB06", name="云柔纸尿裤XL码", line="L2", date="2025-11-15", shift="晚班", roll="NW-2513", qty=9000),
 dict(batch="PD-251116-L2", sku="NB-DB06", name="云柔纸尿裤XL码", line="L2", date="2025-11-16", shift="白班", roll="NW-2512", qty=9000),
 dict(batch="PD-251117-L2", sku="NB-DB02", name="云柔纸尿裤S码",  line="L2", date="2025-11-17", shift="白班", roll="NW-2513", qty=12000),
 dict(batch="PD-251109-L1", sku="NB-DB01", name="云柔纸尿裤NB码", line="L1", date="2025-11-09", shift="晚班", roll="NW-2510", qty=11000),
 dict(batch="PD-251112-L1", sku="NB-DB01", name="云柔纸尿裤NB码", line="L1", date="2025-11-12", shift="白班", roll="NW-2511", qty=11000),
 dict(batch="PD-251113-L1", sku="NB-DB04", name="云柔纸尿裤L码",  line="L1", date="2025-11-13", shift="晚班", roll="NW-2512", qty=11000),
 dict(batch="PD-251110-L3", sku="NB-DB05", name="云柔纸尿裤XXL码", line="L3", date="2025-11-10", shift="白班", roll="NW-2509", qty=8000),
 dict(batch="PD-251115-L3", sku="NB-DB05", name="云柔纸尿裤XXL码", line="L3", date="2025-11-15", shift="晚班", roll="NW-2512", qty=8000),
 dict(batch="PD-251118-L3", sku="NB-LL01", name="云感拉拉裤L码",  line="L3", date="2025-11-18", shift="白班", roll="SB-2211", qty=7000),
]
PROD_BY = {b["batch"]: b for b in PROD}

# ============ 渠道库存快照（附件04）：batch -> {channel: (在库,在途,已售)} ============
INV = {
 "PD-251110-L2": {"天猫旗舰": (900, 300, 4200), "京东自营": (600, 200, 2600), "拼多多旗舰": (300, 100, 1100), "自营独立站": (200, 50, 450), "Amazon US": (300, 150, 500)},
 "PD-251112-L2": {"天猫旗舰": (1000, 250, 4000), "京东自营": (500, 150, 2300), "拼多多旗舰": (350, 100, 900), "自营独立站": (150, 50, 500), "Amazon US": (350, 150, 1200)},
 "PD-251114-L2": {"天猫旗舰": (1100, 400, 3800), "京东自营": (550, 200, 2100), "拼多多旗舰": (400, 100, 800), "自营独立站": (250, 50, 400), "Amazon US": (300, 150, 1350)},
 "PD-251111-L2": {"天猫旗舰": (700, 200, 3000), "京东自营": (400, 150, 1600), "拼多多旗舰": (250, 100, 700), "自营独立站": (150, 50, 300), "Amazon US": (500, 200, 1650)},
 "PD-251113-L2": {"天猫旗舰": (800, 300, 2800), "京东自营": (450, 150, 1500), "拼多多旗舰": (300, 100, 650), "自营独立站": (200, 50, 350), "Amazon US": (550, 200, 1550)},
 "PD-251115-L2": {"天猫旗舰": (600, 200, 2400), "京东自营": (350, 100, 1300), "拼多多旗舰": (200, 50, 550), "自营独立站": (150, 50, 250), "Amazon US": (450, 150, 2150)},
 "PD-251116-L2": {"天猫旗舰": (700, 250, 2200), "京东自营": (400, 100, 1200), "拼多多旗舰": (200, 50, 500), "自营独立站": (150, 50, 300), "Amazon US": (500, 200, 2150)},
 "PD-251109-L1": {"天猫旗舰": (800, 300, 3500), "京东自营": (500, 200, 1900), "拼多多旗舰": (300, 100, 800), "自营独立站": (200, 50, 350), "Amazon US": (450, 150, 1350)},
 "PD-251113-L1": {"天猫旗舰": (800, 350, 3300), "京东自营": (550, 150, 1700), "拼多多旗舰": (300, 100, 750), "自营独立站": (200, 50, 400), "Amazon US": (500, 150, 1650)},
 "PD-251115-L3": {"天猫旗舰": (500, 150, 1900), "京东自营": (300, 100, 1000), "拼多多旗舰": (200, 50, 400), "自营独立站": (150, 50, 200), "Amazon US": (550, 200, 2200)},
 # 豁免/不涉及批次（快照全量覆盖）
 "PD-251108-L2": {"天猫旗舰": (700, 200, 4600), "京东自营": (400, 100, 2900), "拼多多旗舰": (200, 50, 1250), "自营独立站": (100, 0, 550), "Amazon US": (250, 100, 550)},
 "PD-251117-L2": {"天猫旗舰": (2000, 500, 800), "京东自营": (1200, 300, 400), "拼多多旗舰": (800, 200, 300), "自营独立站": (400, 100, 150), "Amazon US": (2000, 600, 2200)},
 "PD-251112-L1": {"天猫旗舰": (600, 200, 3600), "京东自营": (400, 100, 2000), "拼多多旗舰": (250, 50, 900), "自营独立站": (150, 50, 400), "Amazon US": (400, 150, 1700)},
 "PD-251110-L3": {"天猫旗舰": (500, 150, 2400), "京东自营": (300, 100, 1200), "拼多多旗舰": (200, 50, 500), "自营独立站": (150, 50, 300), "Amazon US": (400, 150, 1500)},
 "PD-251118-L3": {"天猫旗舰": (1200, 300, 300), "京东自营": (800, 200, 200), "拼多多旗舰": (500, 100, 100), "自营独立站": (350, 50, 50), "Amazon US": (1400, 400, 1000)},
}

def inv_sum(batch):
    v = INV[batch]
    return (sum(v[c][0] for c in CHANNELS), sum(v[c][1] for c in CHANNELS), sum(v[c][2] for c in CHANNELS))

# 自检：生产量 = 在库+在途+已售+质检留存
for b in PROD:
    ins, tr, so = inv_sum(b["batch"])
    assert ins + tr + so + RETENTION == b["qty"], (b["batch"], ins + tr + so, b["qty"])

# ============ 三层圈定（DL-02/03/04） ============
COMPLAINT_BATCHES = {"PD-251110-L2", "PD-251112-L2", "PD-251114-L2"}   # 层1：投诉锁定
BAD_ROLLS = {"NW-2510", "NW-2512"}                                   # 层3：复检不合格卷料

def layers(b):
    hits = []
    if b["batch"] in COMPLAINT_BATCHES:
        hits.append("层1")
    if b["line"] == "L2" and WIN_LO <= dt.date.fromisoformat(b["date"]) <= WIN_HI:
        hits.append("层2")
    if b["roll"] in BAD_ROLLS:
        hits.append("层3")
    return hits

for b in PROD:
    b["hits"] = layers(b)
    b["ins"], b["tr"], b["so"] = inv_sum(b["batch"])
    b["total"] = b["ins"] + b["tr"] + b["so"]
    if "层1" in b["hits"] or "层3" in b["hits"]:
        b["grade"] = "召回级"
    elif "层2" in b["hits"]:
        b["grade"] = "预防性下架级"
    else:
        b["grade"] = "豁免/不涉及"

AFFECTED = [b for b in PROD if b["grade"] != "豁免/不涉及"]
RECALL = [b for b in AFFECTED if b["grade"] == "召回级"]
PREV = [b for b in AFFECTED if b["grade"] == "预防性下架级"]
EXEMPT = [b for b in PROD if b["grade"] == "豁免/不涉及"]
L1_HIT = [b for b in PROD if "层1" in b["hits"]]
L2_HIT = [b for b in PROD if "层2" in b["hits"]]
L2_INC = [b for b in L2_HIT if "层1" not in b["hits"]]                # 层2增量
L3_HIT = [b for b in PROD if "层3" in b["hits"]]
L3_INC = [b for b in L3_HIT if not (set(b["hits"]) & {"层1", "层2"})]  # 层3增量

def agg(bs):
    return (sum(b["ins"] for b in bs), sum(b["tr"] for b in bs), sum(b["so"] for b in bs))

L1_AGG, L2I_AGG, L3I_AGG = agg(L1_HIT), agg(L2_INC), agg(L3_INC)
REC_AGG, PREV_AGG, ALL_AGG = agg(RECALL), agg(PREV), agg(AFFECTED)
CH_TOT = {c: (sum(INV[b["batch"]][c][0] for b in AFFECTED),
              sum(INV[b["batch"]][c][1] for b in AFFECTED),
              sum(INV[b["batch"]][c][2] for b in AFFECTED)) for c in CHANNELS}
UPGRADED = [b for b in RECALL if "层1" not in b["hits"] and "层2" in b["hits"]]  # 层2命中但层3升级

# ============ 附件01 质量投诉与异物检测通报 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "投诉记录"
hdr = ["投诉编号", "受理日期", "渠道", "订单号", "SKU", "批次号", "异物描述", "伤害情况", "诉求"]
write_title(ws, "%s · 纸尿裤金属异物投诉记录（2025-11-18~11-21，共4起）" % BRAND, len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
complaints = [
 ("C-2025-1118-01", "2025-11-18", "天猫旗舰", "TM20251108819", "NB-DB02", "PD-251110-L2", "芯体夹层4mm金属薄片", "未致伤", "退款+书面说明"),
 ("C-2025-1119-02", "2025-11-19", "京东自营", "JD20251125523", "NB-DB02", "PD-251112-L2", "表层3mm金属丝", "未致伤", "退款+下架同批"),
 ("C-2025-1120-03", "2025-11-20", "天猫旗舰", "TM20251128847", "NB-DB02", "PD-251114-L2", "芯体5mm金属薄片", "轻微划伤未就医", "退款+医药费保留"),
 ("C-2025-1121-04", "2025-11-21", "Amazon US", "AMZ-113-7741092", "NB-DB02", "PD-251110-L2", "metal fragment 4mm in core", "unharmed", "refund + review removal"),
]
for r in complaints:
    ws.append(list(r))
autowidth(ws, [16, 11, 10, 16, 9, 14, 22, 14, 18]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "4起投诉均指向NB-DB02（云柔纸尿裤S码）；批次号以实物包装喷码核验，锁定批次=层1圈定基准（DL-02）。"])

ws2 = wb.create_sheet("异物检测报告")
hdr2 = ["项目", "内容"]
write_title(ws2, "%s · 品质实验室异物检测报告 LR-2025-1121" % BRAND, 2)
ws2.append(hdr2); style_header(ws2, 2, 2)
for row in [
    ("异物材质", "304不锈钢（薄片3~5mm/细丝约3mm，光谱检测一致）"),
    ("来源假设A", "L2产线导流槽切刀磨损——维修记录：11-09晚班磨损报警未处置，11-16 20:00停机更换；污染窗口=2025-11-10~11-16（11-16白班批在窗口内）"),
    ("来源假设B", "无纺布供应商NW-TOP卷料金属丝网残留——NW-2510/NW-2512两批进料初检合格、11-19复检不合格（见附件03），已冻结"),
    ("处置原则", "双假设并行圈定不提前定论：层1投诉锁定批次一律召回级；层2窗口批次默认预防性下架级；层3关联批次一律召回级（DL-04）"),
    ("样本", "投诉退回实物4件+同批库存抽检30片，异物检出率以投诉批次最高"),
]:
    ws2.append(list(row))
autowidth(ws2, [12, 100]); wrap_all(ws2)

ws3 = wb.create_sheet("事件判定")
hdr3 = ["项", "内容"]
write_title(ws3, "%s · 质量事件判定单" % BRAND, 2)
ws3.append(hdr3); style_header(ws3, 2, 2)
for row in [
    ("事件编号", EVENT_ID),
    ("事件定性", "二级质量事件（金属异物风险，1起轻微划伤未就医，其余未致伤）"),
    ("触发流程", "商品下架与召回协同工作流·识别商品下架范围（三层圈定DL-02/03/04）"),
    ("数据基准", "%s 24:00 渠道库存批次快照（附件04）" % BASE_DATE),
    ("时限要求", "召回级24h冻结+48h消费者通知；预防性下架级72h内冻结（DL-07）"),
]:
    ws3.append(list(row))
autowidth(ws3, [12, 90]); wrap_all(ws3)
wb.save(os.path.join(ATT, "附件01_质量投诉与异物检测通报.xlsx"))

# ============ 附件02 生产批次与产线排产台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "生产批次台账"
hdr = ["生产批次", "SKU", "品名", "产线", "生产日期", "班次", "领用卷料批次", "生产量(件)", "质检留存/损耗"]
write_title(ws, "%s · 纸尿裤产线排产台账（L1/L2/L3，2025-11-08~11-18，15批）" % BRAND, len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in sorted(PROD, key=lambda x: (x["date"], x["batch"])):
    ws.append([b["batch"], b["sku"], b["name"], b["line"], b["date"], b["shift"], b["roll"], b["qty"], RETENTION])
autowidth(ws, [14, 9, 16, 7, 12, 7, 13, 11, 13]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "①生产量=在库+在途+已售+质检留存%d件/批；②领用卷料批次与附件03领料映射一致；③11-16 20:00 L2切刀更换，PD-251116-L2为更换前白班批。" % RETENTION])
ws2 = wb.create_sheet("设备维修记录")
hdr2 = ["记录编号", "产线", "设备部位", "日期时间", "事件", "处置"]
write_title(ws2, "%s · L2产线设备维修记录（污染窗口判定依据）" % BRAND, 6)
ws2.append(hdr2); style_header(ws2, 2, 6)
for r in [
    ("MX-L2-1109", "L2", "导流槽切刀", "2025-11-09 22:40", "切刀磨损报警", "夜班未及时处置，继续生产"),
    ("MX-L2-1116", "L2", "导流槽切刀", "2025-11-16 20:00", "停机更换切刀", "更换后首件检验合格复产"),
    ("MX-L2-1117", "L2", "导流槽切刀", "2025-11-17 08:30", "更换后复检", "连续3批抽检无异常"),
]:
    ws2.append(list(r))
autowidth(ws2, [12, 7, 12, 16, 16, 40]); wrap_all(ws2)
ws2.append([]); ws2.append(["口径说明", "污染窗口=2025-11-10~11-16（含11-16白班批）；11-08及更早、11-17起批次属窗口外。"])
wb.save(os.path.join(ATT, "附件02_生产批次与产线排产台账.xlsx"))

# ============ 附件03 无纺布卷料批次与领料映射 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "卷料批次台账"
hdr = ["卷料批次", "供应商", "物料", "入库日期", "IQC初检", "事件后复检", "状态"]
write_title(ws, "%s · 无纺布卷料批次台账（NW-TOP×7 + SUP-B×1）" % BRAND, len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for r in [
    ("NW-2508", "NW-TOP", "热风无纺布面层", "2025-11-05", "合格", "复检合格", "正常"),
    ("NW-2509", "NW-TOP", "热风无纺布面层", "2025-11-06", "合格", "复检合格", "正常"),
    ("NW-2510", "NW-TOP", "热风无纺布面层", "2025-11-08", "合格", "11-19复检不合格：金属丝网残留", "已冻结"),
    ("NW-2511", "NW-TOP", "热风无纺布面层", "2025-11-10", "合格", "复检合格", "正常"),
    ("NW-2512", "NW-TOP", "热风无纺布面层", "2025-11-11", "合格", "11-19复检不合格：金属丝网残留", "已冻结"),
    ("NW-2513", "NW-TOP", "热风无纺布面层", "2025-11-13", "合格", "复检合格", "正常"),
    ("NW-2514", "NW-TOP", "热风无纺布面层", "2025-11-16", "合格", "复检合格（未到复检时点在库）", "在库未领用·先行隔离至复检完成"),
    ("SB-2211", "SUP-B", "纺粘无纺布", "2025-11-14", "合格", "—", "正常（不同供应商物料，层3不适用）"),
]:
    ws.append(list(r))
autowidth(ws, [10, 9, 16, 12, 9, 30, 34]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "层3圈定范围=领用复检不合格卷料NW-2510/NW-2512的全部生产批次；NW-2514在库未领用按来料管控隔离，不构成下架批次。"])
ws2 = wb.create_sheet("领料映射")
hdr2 = ["生产批次", "SKU", "产线", "领用卷料批次", "供应商"]
write_title(ws2, "%s · 生产批次→卷料批次领料映射（ERP记录）" % BRAND, 5)
ws2.append(hdr2); style_header(ws2, 2, 5)
for b in sorted(PROD, key=lambda x: x["batch"]):
    sup = "SUP-B" if b["roll"].startswith("SB") else "NW-TOP"
    ws2.append([b["batch"], b["sku"], b["line"], b["roll"], sup])
autowidth(ws2, [14, 9, 7, 13, 9]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件03_无纺布卷料批次与领料映射.xlsx"))

# ============ 附件04 渠道库存批次分布快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "批次渠道分布"
hdr = ["生产批次", "SKU", "品名", "渠道", "对应仓", "在库(件)", "在途(件)", "已售(件)"]
write_title(ws, "%s · 渠道库存批次分布快照（基准 %s 24:00，批次×渠道）" % (BRAND, BASE_DATE), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in sorted(PROD, key=lambda x: x["batch"]):
    for c in CHANNELS:
        i, t, s = INV[b["batch"]][c]
        ws.append([b["batch"], b["sku"], b["name"], c, CH2WH[c], i, t, s])
autowidth(ws, [14, 9, 16, 10, 11, 9, 9, 9]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "①在途=已发货未到仓（FBA头程+国内调拨）；②已售=已成交订单量；③渠道-仓对应见DL-06；④快照覆盖排产台账全部15批，含未受影响批次。"])
wb.save(os.path.join(ATT, "附件04_渠道库存批次分布快照.xlsx"))

# ============ 附件05 圈定规则与渠道执行要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "圈定规则"
hdr = ["规则编号", "规则名称", "规则内容", "备注"]
write_title(ws, "%s · 批次质量事故下架范围圈定规则 DL-01~10" % BRAND, 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in [
    ("DL-01", "事件定级与双线处置", "二级质量事件触发三层圈定：确认源批次（投诉锁定）→召回级；关联风险批次→预防性下架级；异物来源双假设并行，不提前定论。", "投诉批次与关联批次分口径处理"),
    ("DL-02", "层1同批次圈定", "投诉实物喷码锁定批次一律召回级；范围=在库+在途+已售（通知退款）。", "以批次号为准，不按生产日期推断"),
    ("DL-03", "层2同产线窗口圈定", "同一产线在污染窗口期内生产的其他批次默认预防性下架级：在库冻结+在途拦截，已售列观察名单（客服预警+抽检复核，不主动退款）。", "窗口以设备维修记录为准"),
    ("DL-04", "层3供应商关联圈定", "领用复检不合格卷料批次的全部生产批次（跨产线）一律召回级，范围同层1。", "以ERP领料映射为准"),
    ("DL-05", "窗口边界与豁免", "①切刀更换后复产批次豁免层2；②领用复检合格卷料批次豁免层3；③不同供应商物料SKU不纳入层3；④同供应商合格卷料批次不纳入层3。", "豁免批次须在交付物明示与理由"),
    ("DL-06", "渠道-仓对应", "天猫旗舰/京东自营/拼多多旗舰→杭州中心仓；自营独立站→义乌仓；Amazon US→FBA美西仓。", "冻结按仓执行"),
    ("DL-07", "处置时限", "召回级24h内冻结在售+48h内启动消费者通知退款；预防性下架级72h内完成冻结与在途拦截。", "基准日2025-11-22起算"),
    ("DL-08", "去重与最高级", "同一批次命中多层按最高级处置（召回级>预防性下架级），数量只计一次；层级归因按增量口径列示，另列并集。", "避免重复冻结/重复通知"),
    ("DL-09", "数据口径", "数量以附件04快照（%s 24:00）为准；生产量=在库+在途+已售+质检留存%d件/批。" % (BASE_DATE, RETENTION), "全部数字须可复算"),
    ("DL-10", "排除项明示", "豁免/不涉及批次须在交付物列明批次号与排除理由；卷料在库管控措施不视为下架批次。", "防止过度召回"),
]:
    ws.append(list(r))
autowidth(ws, [9, 16, 84, 24]); wrap_all(ws)
ws2 = wb.create_sheet("渠道执行要求")
hdr2 = ["渠道", "对应仓", "在库处置", "在途处置", "已售处置（召回级）", "已售处置（预防级）"]
write_title(ws2, "%s · 渠道执行要求（DL-06/07）" % BRAND, 6)
ws2.append(hdr2); style_header(ws2, 2, 6)
for c in CHANNELS:
    ws2.append([c, CH2WH[c], "24h内冻结在售并隔离批次库存", "到仓拦截隔离不上架",
                "48h内站内信/邮件通知+退款", "列观察名单，客服预警+抽检复核"])
autowidth(ws2, [10, 11, 26, 18, 24, 26]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件05_圈定规则与渠道执行要求.xlsx"))

# ============ 交付物：商品下架与召回范围界定表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "三层圈定汇总"
hdr = ["圈定层级", "圈定逻辑", "批次量(含重叠)", "增量批次", "增量在库", "增量在途", "增量已售", "增量合计"]
write_title(ws, "%s · 商品下架与召回范围界定表 · 三层圈定汇总（事件%s，基准%s）" % (BRAND, EVENT_ID, BASE_DATE), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
ws.append(["层1·同批次", "投诉锁定NB-DB02批次（DL-02）", len(L1_HIT), len(L1_HIT),
           L1_AGG[0], L1_AGG[1], L1_AGG[2], sum(L1_AGG)])
ws.append(["层2·同产线", "L2产线污染窗口%s~%s批次（DL-03）" % (WIN_LO, WIN_HI), len(L2_HIT), len(L2_INC),
           L2I_AGG[0], L2I_AGG[1], L2I_AGG[2], sum(L2I_AGG)])
ws.append(["层3·同供应商", "领用NW-2510/NW-2512不合格卷料批次（DL-04）", len(L3_HIT), len(L3_INC),
           L3I_AGG[0], L3I_AGG[1], L3I_AGG[2], sum(L3I_AGG)])
ws.append(["并集·去重", "受影响批次并集（DL-08取最高级）", len(AFFECTED), len(AFFECTED),
           ALL_AGG[0], ALL_AGG[1], ALL_AGG[2], sum(ALL_AGG)])
autowidth(ws, [12, 52, 15, 10, 10, 10, 10, 10]); wrap_all(ws)
ws.append([]); ws.append(["口径说明", "层2批次量含层1三批（同产线重叠）；层3批次量含层1/层2已命中4批；增量口径与并集均按DL-08去重。"])
ws.append(["处置分级", "召回级%d批：暴露%d件=在库%d+在途%d+已售%d；预防性下架级%d批：冻结%d件=在库%d+在途%d，已售观察%d件。"
            % (len(RECALL), sum(REC_AGG), REC_AGG[0], REC_AGG[1], REC_AGG[2],
               len(PREV), PREV_AGG[0] + PREV_AGG[1], PREV_AGG[0], PREV_AGG[1], PREV_AGG[2])])

ws = wb.create_sheet("受影响批次明细")
hdr = ["生产批次", "SKU", "品名", "产线", "生产日期", "领用卷料", "命中层级", "处置级别",
       "在库", "在途", "已售", "暴露/处置合计", "升级说明"]
write_title(ws, "%s · 受影响批次明细（%d批：召回%d+预防下架%d，DL-08）" % (BRAND, len(AFFECTED), len(RECALL), len(PREV)), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in AFFECTED:
    upg = "层2命中因层3升级为召回级" if b in UPGRADED else ""
    ws.append([b["batch"], b["sku"], b["name"], b["line"], b["date"], b["roll"], "+".join(b["hits"]),
               b["grade"], b["ins"], b["tr"], b["so"], b["total"], upg])
autowidth(ws, [14, 9, 16, 7, 12, 10, 12, 12, 8, 8, 8, 13, 24]); wrap_all(ws)

ws = wb.create_sheet("渠道分布明细")
hdr = ["生产批次", "处置级别", "渠道", "对应仓", "在库冻结", "在途拦截", "已售处置量", "已售口径"]
write_title(ws, "%s · 受影响批次渠道分布（%d批×%d渠道，DL-06）" % (BRAND, len(AFFECTED), len(CHANNELS)), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
for b in AFFECTED:
    sold_note = "通知退款(48h)" if b["grade"] == "召回级" else "观察名单"
    for c in CHANNELS:
        i, t, s = INV[b["batch"]][c]
        ws.append([b["batch"], b["grade"], c, CH2WH[c], i, t, s, sold_note])
autowidth(ws, [14, 12, 10, 11, 9, 9, 11, 13]); wrap_all(ws)

ws = wb.create_sheet("豁免与排除")
hdr = ["生产批次", "SKU", "产线", "生产日期", "领用卷料", "排除类型", "排除理由(DL-05/DL-10)"]
write_title(ws, "%s · 豁免与排除清单（%d批+1项卷料管控）" % (BRAND, len(EXEMPT)), len(hdr))
ws.append(hdr); style_header(ws, 2, len(hdr))
reason = {
 "PD-251108-L2": ("层2窗口外", "L2污染窗口前（11-08）生产，且卷料NW-2508合格"),
 "PD-251117-L2": ("层2窗口外", "11-16 20:00切刀更换后复产批次，卷料NW-2513合格"),
 "PD-251112-L1": ("层3未命中", "领用卷料NW-2511复检合格；L1产线不受L2切刀磨损影响"),
 "PD-251110-L3": ("层3未命中", "领用卷料NW-2509复检合格；L3产线不受L2切刀磨损影响"),
 "PD-251118-L3": ("层3不适用", "NB-LL01使用SUP-B纺粘无纺布（SB-2211），非NW-TOP物料"),
}
for b in EXEMPT:
    t, why = reason[b["batch"]]
    ws.append([b["batch"], b["sku"], b["line"], b["date"], b["roll"], t, why])
autowidth(ws, [14, 9, 7, 12, 10, 12, 66]); wrap_all(ws)
ws.append([]); ws.append(["NW-2514", "—", "—", "2025-11-16入库", "NW-2514", "卷料管控",
                          "同供应商合格卷料不纳入层3；在库未领用余卷按来料管控先行隔离至复检完成，不构成下架批次"])

ws = wb.create_sheet("口径说明")
write_title(ws, "%s · 圈定口径说明" % BRAND, 2)
ws.append(["口径项", "说明"]); style_header(ws, 2, 2)
for row in [
    ("基准", "数据基准%s 24:00（附件04）；规则依据DL-01~10；事件%s二级质量事件" % (BASE_DATE, EVENT_ID)),
    ("三层圈定", "层1投诉锁定%d批+层2增量%d批+层3增量%d批=并集%d批（DL-08去重）" % (len(L1_HIT), len(L2_INC), len(L3_INC), len(AFFECTED))),
    ("召回级", "%d批暴露%d件=在库%d+在途%d+已售%d；24h冻结、48h消费者通知退款" % (len(RECALL), sum(REC_AGG), REC_AGG[0], REC_AGG[1], REC_AGG[2])),
    ("预防性下架级", "%d批冻结%d件=在库%d+在途%d；已售%d件观察名单（客服预警+抽检复核，不主动退款）；72h内冻结" % (len(PREV), PREV_AGG[0] + PREV_AGG[1], PREV_AGG[0], PREV_AGG[1], PREV_AGG[2])),
    ("升级", "%d批仅层2命中因层3升级为召回级：%s" % (len(UPGRADED), "、".join(b["batch"] for b in UPGRADED))),
    ("渠道-仓", "杭州中心仓（天猫/京东/拼多多）在库冻结%d件；义乌仓%d件；FBA美西仓%d件；在途%d件到仓拦截" % (
        sum(CH_TOT[c][0] for c in ["天猫旗舰", "京东自营", "拼多多旗舰"]),
        CH_TOT["自营独立站"][0], CH_TOT["Amazon US"][0], ALL_AGG[1])),
    ("闭环校验", "受影响%d批产量%d=召回暴露%d+预防处置%d+质检留存%d；在库%d+在途%d+已售%d=%d+留存%d" % (
        len(AFFECTED), sum(b["qty"] for b in AFFECTED), sum(REC_AGG), PREV_AGG[0] + PREV_AGG[1] + PREV_AGG[2],
        RETENTION * len(AFFECTED), ALL_AGG[0], ALL_AGG[1], ALL_AGG[2], sum(ALL_AGG), RETENTION * len(AFFECTED))),
    ("豁免", "%d批豁免/不涉及：窗口外2、合格卷料2、不同供应商物料1；NW-2514在库隔离不视为下架批次" % len(EXEMPT)),
]:
    ws.append(list(row))
autowidth(ws, [14, 100]); wrap_all(ws)
wb.save(os.path.join(DEL, "商品下架与召回范围界定表.xlsx"))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE, brand=BRAND, event=EVENT_ID, level="二级质量事件",
    scenario="批次质量事故：NB-DB02金属异物投诉→层1同批次+层2同产线窗口+层3同供应商卷料三层圈定",
    complaint_batches=sorted(COMPLAINT_BATCHES), bad_rolls=sorted(BAD_ROLLS),
    window=[str(WIN_LO), str(WIN_HI)], retention_per_batch=RETENTION,
    channels=CHANNELS, ch2wh=CH2WH,
    prod_total=len(PROD), affected=len(AFFECTED), exempt=len(EXEMPT),
    layer1=dict(batches=[b["batch"] for b in L1_HIT], qty=sum(b["qty"] for b in L1_HIT),
                ins=L1_AGG[0], tr=L1_AGG[1], so=L1_AGG[2], total=sum(L1_AGG)),
    layer2_hit=[b["batch"] for b in L2_HIT],
    layer2_incr=dict(batches=[b["batch"] for b in L2_INC], ins=L2I_AGG[0], tr=L2I_AGG[1],
                     so=L2I_AGG[2], total=sum(L2I_AGG)),
    layer3_hit=[b["batch"] for b in L3_HIT],
    layer3_incr=dict(batches=[b["batch"] for b in L3_INC], ins=L3I_AGG[0], tr=L3I_AGG[1],
                     so=L3I_AGG[2], total=sum(L3I_AGG)),
    union_incr_ok=len(L1_HIT) + len(L2_INC) + len(L3_INC) == len(AFFECTED),
    recall=dict(batches=[b["batch"] for b in RECALL], qty=sum(b["qty"] for b in RECALL),
                ins=REC_AGG[0], tr=REC_AGG[1], so=REC_AGG[2], exposure=sum(REC_AGG)),
    preventive=dict(batches=[b["batch"] for b in PREV], qty=sum(b["qty"] for b in PREV),
                    freeze=PREV_AGG[0] + PREV_AGG[1], ins=PREV_AGG[0], tr=PREV_AGG[1],
                    sold_watch=PREV_AGG[2]),
    upgraded=[b["batch"] for b in UPGRADED],
    union=dict(prod=sum(b["qty"] for b in AFFECTED), ins=ALL_AGG[0], tr=ALL_AGG[1],
               so=ALL_AGG[2], total=sum(ALL_AGG)),
    channel_totals=CH_TOT,
    exempt_list=[dict(batch=b["batch"], sku=b["sku"], type=reason[b["batch"]][0],
                      reason=reason[b["batch"]][1]) for b in EXEMPT],
    closure=dict(prod=sum(b["qty"] for b in AFFECTED),
                 parts=sum(ALL_AGG) + RETENTION * len(AFFECTED),
                 ok=sum(b["qty"] for b in AFFECTED) == sum(ALL_AGG) + RETENTION * len(AFFECTED)),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
print("affected:", stats["affected"], "= recall", len(RECALL), "+ prev", len(PREV),
      "| incr", len(L1_HIT), "+", len(L2_INC), "+", len(L3_INC))
print("recall exposure:", sum(REC_AGG), "= ins", REC_AGG[0], "+ tr", REC_AGG[1], "+ sold", REC_AGG[2])
print("prev freeze:", PREV_AGG[0] + PREV_AGG[1], "| watch sold:", PREV_AGG[2],
      "| union total:", sum(ALL_AGG), "| closure:", stats["closure"]["ok"])
