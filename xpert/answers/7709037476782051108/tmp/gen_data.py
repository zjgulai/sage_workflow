#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037476782051108 商品安全事件与召回工作流 > 核验商品安全事件
场景：棉朵BloomBaby同SKU纸尿裤DB-M02聚集性客诉核验——68条客诉线索
  （红疹/过敏/漏尿/干扰）甄别、聚集率与趋势分析、批次相关性判定、真伪事件
  判定、一般/较大/重大分级与处置分流。基准日2025-11-24。
与同s3姊妹题差异：本题主线为 consumer-facing 同SKU聚集性客诉判定；
  不是工厂自检荧光剂异常内部事件。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键统计均由本脚本从客诉明细、批次台账与检测明细复算。
"""
import json, os, sys, datetime as dt
from collections import Counter, defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

TID = "7709037476782051108"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BRAND = "棉朵BloomBaby"
SKU = "DB-M02"
PRODUCT = "云柔纸尿裤M码"
TARGET = "DM-2509B"
EVENT_ID = "SAE-2025-1124-DM02"
BASE_DATE = dt.date(2025, 11, 24)
WIN_START = dt.date(2025, 8, 26)
LAST14_START = BASE_DATE - dt.timedelta(days=13)
PRIOR14_START = LAST14_START - dt.timedelta(days=14)
RETENTION = 50
CHANNELS = ["天猫旗舰", "京东自营", "抖音电商", "自营App", "线下门店"]

# 批次台账：生产量=累计已售+仓库库存+在途+质检留存/损耗。
# window_sold 为统计窗销量，用作发生率分母；累计已售用于处置暴露量。
BATCHES = [
 dict(batch="DM-2508A", period="2025-08-05~08-09", qty=60000, sold=52500, window_sold=18000, inv=4200, transit=3250, lot="NW-2508A", supplier="柔净新材", line="L1"),
 dict(batch="DM-2509A", period="2025-09-02~09-08", qty=34700, sold=23000, window_sold=23000, inv=6700, transit=4950, lot="NW-2509A", supplier="柔净新材", line="L1"),
 dict(batch=TARGET, period="2025-09-20~09-26", qty=48000, sold=36000, window_sold=36000, inv=7950, transit=4000, lot="NW-2509C", supplier="柔净新材", line="L2"),
 dict(batch="DM-2510A", period="2025-10-01~10-05", qty=62000, sold=41900, window_sold=41900, inv=13050, transit=7000, lot="NW-2510A", supplier="柔净新材", line="L2"),
 dict(batch="DM-2510B", period="2025-10-20~10-26", qty=64000, sold=43950, window_sold=43950, inv=12000, transit=8000, lot="NW-2510B", supplier="柔净新材", line="L1"),
 dict(batch="DM-2511A", period="2025-11-01~11-04", qty=50000, sold=18000, window_sold=18000, inv=22950, transit=9000, lot="NW-2511A", supplier="柔净新材", line="L2"),
]
B_BY = {b["batch"]: b for b in BATCHES}
for b in BATCHES:
    assert b["sold"] + b["inv"] + b["transit"] + RETENTION == b["qty"], b["batch"]
    if dt.date.fromisoformat(b["period"][:10]) >= WIN_START:
        assert b["sold"] == b["window_sold"], (b["batch"], "统计窗内生产批次累计销量必须等于统计窗销量")
TOTAL_WINDOW_SOLD = sum(b["window_sold"] for b in BATCHES)
TARGET_CH = {
    "天猫旗舰": (3000, 1500, 15000), "京东自营": (2000, 1000, 9000),
    "抖音电商": (1200, 600, 6000), "自营App": (800, 400, 3000), "线下门店": (950, 500, 3000),
}
assert tuple(sum(x[i] for x in TARGET_CH.values()) for i in range(3)) == (7950, 4000, 36000)

# ---------- 客诉线索（附件01唯一明细源） ----------
rows = []
seq = 0
def add(date, symptom, batch, status, confirmed=False, medical=False, reason="", evidence="", channel="天猫旗舰", summary=""):
    global seq
    seq += 1
    d = dt.date.fromisoformat(date)
    health = symptom in ("红疹", "过敏") and status == "属实"
    leakage = symptom == "漏尿" and status == "属实"
    rows.append(dict(date=d, symptom=symptom, batch=batch, status=status, confirmed=confirmed,
        medical=medical, reason=reason, evidence=evidence, channel=channel, summary=summary,
        health=health, leakage=leakage, seq=seq))

# 目标批次24条有效健康线索：红疹17（确认12/疑似5，就医4）+过敏7（确认5/疑似2）。
target_cases = [
 ("2025-10-08","红疹",1,0), ("2025-10-14","红疹",0,0), ("2025-10-20","红疹",1,0),
 ("2025-10-23","红疹",0,0), ("2025-10-25","过敏",1,0), ("2025-10-28","红疹",1,0),
 ("2025-10-30","过敏",0,0), ("2025-11-04","红疹",1,0), ("2025-11-06","红疹",0,0),
 ("2025-11-08","过敏",1,0), ("2025-11-11","红疹",1,1), ("2025-11-11","红疹",1,0),
 ("2025-11-12","红疹",1,1), ("2025-11-13","过敏",1,0), ("2025-11-14","红疹",0,0),
 ("2025-11-15","过敏",1,0), ("2025-11-23","红疹",0,0), ("2025-11-17","红疹",1,0),
 ("2025-11-18","红疹",1,1), ("2025-11-19","红疹",1,0), ("2025-11-20","过敏",1,0),
 ("2025-11-21","红疹",1,0), ("2025-11-22","过敏",0,0), ("2025-11-23","红疹",1,1),
]
for i, (date, symptom, confirmed, medical) in enumerate(target_cases):
    ch = CHANNELS[i % len(CHANNELS)]
    ev = ("就医记录+照片+订单+批次喷码" if medical else "照片+订单+批次喷码") if confirmed else "照片或文字描述，待补批次/就诊凭证"
    summ = "臀部/腰腹部红斑丘疹，停用后缓解" if symptom == "红疹" else "接触部位瘙痒泛红，家长描述过敏反应"
    add(date, symptom, TARGET, "属实", bool(confirmed), bool(medical), "", ev, ch, summ)

# 其他批次5条与批次未核实4条有效健康线索（保留在总量/趋势，不进入批次占比分子或分母中的目标指向）。
other_health = [
 ("2025-09-03","红疹","DM-2508A",1), ("2025-09-25","红疹","DM-2509A",1),
 ("2025-10-10","红疹","DM-2510A",1), ("2025-11-01","红疹","DM-2510B",0),
 ("2025-11-09","过敏","DM-2511A",1), ("2025-09-18","红疹","批次未核实",0),
 ("2025-10-02","过敏","批次未核实",0), ("2025-10-17","红疹","批次未核实",1),
 ("2025-11-16","红疹","批次未核实",0),
]
for i, (date, symptom, batch, confirmed) in enumerate(other_health):
    ch = CHANNELS[(i + 2) % len(CHANNELS)]
    ev = "照片+订单" + ("+批次喷码" if batch != "批次未核实" else "，外包装缺失批次待补")
    add(date, symptom, batch, "属实", bool(confirmed), False, "", ev, ch, "散发性刺激/摩擦/个体敏感待鉴别，未见聚集指向")

# 有效漏尿线索9条：质量/使用问题，批次分散，不纳入健康安全案例。
leak_cases = [
 ("2025-09-05","DM-2508A"), ("2025-09-19","DM-2508A"), ("2025-10-03","DM-2509A"),
 ("2025-10-09",TARGET), ("2025-10-24","DM-2510A"), ("2025-11-01","DM-2510A"),
 ("2025-11-07","DM-2510B"), ("2025-11-14",TARGET), ("2025-11-21","批次未核实"),
]
for i, (date, batch) in enumerate(leak_cases):
    add(date, "漏尿", batch, "属实", False, False, "", "视频+订单" + ("+批次喷码" if batch != "批次未核实" else ""),
        CHANNELS[(i + 1) % len(CHANNELS)], "夜间或侧卧漏尿，未伴皮肤损伤")

# 无效16条：红疹5/过敏2/漏尿4/其他干扰5。无效线索不进入聚集统计。
invalid_defs = [
 ("2025-10-21","红疹",TARGET,"三甲医院诊断特应性皮炎，正使用新药膏"), ("2025-11-02","红疹","批次未核实","重复工单合并"),
 ("2025-11-05","红疹","DM-2510A","订单为DB-L03非本SKU"), ("2025-11-12","红疹",TARGET,"无下单记录，疑似刷评"),
 ("2025-11-19","红疹","批次未核实","照片显示便后清洁刺激，非产品接触部位"),
 ("2025-10-27","过敏","DM-2509A","同日新增辅食，医生判断食物诱发荨麻疹"), ("2025-11-15","过敏","批次未核实","跨境代购链路与订单无法核验"),
 ("2025-09-12","漏尿","DM-2508A","尺码偏小且穿戴未贴合"), ("2025-10-16","漏尿","DM-2510A","防漏隔边未拉出"),
 ("2025-11-06","漏尿","DM-2510B","夜间超过10小时未更换"), ("2025-11-20","漏尿","批次未核实","重复工单合并"),
 ("2025-09-28","其他/干扰","批次未核实","恶意差评且无订单"), ("2025-10-11","其他/干扰","DM-2509A","物流破包已转售后，非产品安全"),
 ("2025-10-30","其他/干扰",TARGET,"气味主观描述，留样复测无异常"), ("2025-11-10","其他/干扰","批次未核实","非本品包装"),
 ("2025-11-18","其他/干扰","DM-2511A","评论搬运重复"),
]
for i, (date, symptom, batch, reason) in enumerate(invalid_defs):
    add(date, symptom, batch, "无效", False, False, reason, "客服核验记录", CHANNELS[(i + 3) % len(CHANNELS)], reason)

# 待核实10条：红疹3/过敏3/漏尿2/其他2，均不计入有效线索。
pending_defs = [
 ("2025-11-13","红疹",TARGET,"已索要清晰批次喷码"), ("2025-11-17","红疹","批次未核实","等待皮疹照片"), ("2025-11-22","红疹",TARGET,"等待订单售后节点核验"),
 ("2025-11-12","过敏","DM-2510B","等待就医记录"), ("2025-11-18","过敏",TARGET,"等待过敏原排查反馈"), ("2025-11-23","过敏","批次未核实","等待批次喷码"),
 ("2025-11-09","漏尿","DM-2510A","等待穿戴视频"), ("2025-11-19","漏尿",TARGET,"等待尺码与更换时长确认"),
 ("2025-11-16","其他/干扰","批次未核实","等待订单号"), ("2025-11-21","其他/干扰","DM-2511A","等待实物照片"),
]
for i, (date, symptom, batch, reason) in enumerate(pending_defs):
    add(date, symptom, batch, "待核实", False, False, reason, "待补凭证", CHANNELS[(i + 4) % len(CHANNELS)], reason)

rows.sort(key=lambda r: (r["date"], r["seq"]))
for i, r in enumerate(rows, 1):
    r["id"] = f"CL-2025-{i:03d}"
    r["order"] = f"BB{r['date'].strftime('%y%m%d')}{i:03d}"
    r["week"] = f"W{r['date'].isocalendar().week}"
    r["batch_verified"] = "是" if r["batch"] != "批次未核实" else "否"

# ---------- 统计复算 ----------
health_rows = [r for r in rows if r["health"]]
confirmed_rows = [r for r in health_rows if r["confirmed"]]
medical_rows = [r for r in health_rows if r["medical"]]
hv_batch = [r for r in health_rows if r["batch"] != "批次未核实"]
target_health = [r for r in hv_batch if r["batch"] == TARGET]
target_confirmed = [r for r in confirmed_rows if r["batch"] == TARGET]
target_confirmed_channels = Counter(r["channel"] for r in target_confirmed)
leak_rows = [r for r in rows if r["leakage"]]
leak_verified = [r for r in leak_rows if r["batch"] != "批次未核实"]
target_leak = [r for r in leak_verified if r["batch"] == TARGET]
last14 = [r for r in health_rows if LAST14_START <= r["date"] <= BASE_DATE]
prior14 = [r for r in health_rows if PRIOR14_START <= r["date"] < LAST14_START]
weekly_health = Counter(r["week"] for r in health_rows)
status_counts = Counter(r["status"] for r in rows)
sym_status = defaultdict(Counter)
for r in rows:
    sym_status[r["symptom"]][r["status"]] += 1
batch_health = Counter(r["batch"] for r in health_rows)
batch_confirmed = Counter(r["batch"] for r in confirmed_rows)
batch_leak = Counter(r["batch"] for r in leak_rows)

def per10k(n, denom):
    return n / denom * 10000

BASELINE_HEALTH = 0.78
BASELINE_LEAK = 0.52
target_rate = per10k(len(target_health), B_BY[TARGET]["window_sold"])
other_window = TOTAL_WINDOW_SOLD - B_BY[TARGET]["window_sold"]
other_rate = per10k(len(hv_batch) - len(target_health), other_window)
overall_health_rate = per10k(len(health_rows), TOTAL_WINDOW_SOLD)
leak_rate = per10k(len(leak_rows), TOTAL_WINDOW_SOLD)
trend_ratio = len(last14) / len(prior14) * 100
t = B_BY[TARGET]
target_share_pct = len(target_health) / len(hv_batch) * 100
target_confirmed_share_pct = len(target_confirmed) / len(confirmed_rows) * 100
trend_seq_text = "/".join(str(weekly_health.get(f"W{wk}", 0)) for wk in range(44, 48))

assert len(rows) == 68 and status_counts == Counter({"属实": 42, "无效": 16, "待核实": 10})
assert len(health_rows) == 33 and len(confirmed_rows) == 22 and len(medical_rows) == 4
assert len(hv_batch) == 29 and len(target_health) == 24 and len(target_confirmed) == 17
assert len(target_confirmed_channels) == 5
assert len(last14) == 15 and len(prior14) == 7 and len(leak_rows) == 9

# ---------- xlsx helpers ----------
def init_sheet(ws, title, hdr, widths):
    write_title(ws, title, len(hdr)); ws.append(hdr); style_header(ws, 2, len(hdr)); autowidth(ws, widths)

def finish(ws):
    wrap_all(ws)

# ============ 附件01 聚集性客诉线索明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "客诉线索明细"
hdr = ["线索编号", "受理日期", "周序号", "渠道", "订单号", "SKU", "生产批次", "症状类型", "主诉摘要", "凭证类型", "是否就医", "核实结果", "无效/待核实原因", "批次已核实", "有效健康线索", "确认健康案例", "有效漏尿线索"]
init_sheet(ws, f"{BRAND} · {SKU}{PRODUCT}聚集性客诉线索明细（2025-08-26~2025-11-24，{len(rows)}条）", hdr, [12,11,7,10,14,8,12,9,34,22,8,9,32,9,10,10,10])
for r in rows:
    ws.append([r["id"], r["date"].isoformat(), r["week"], r["channel"], r["order"], SKU, r["batch"], r["symptom"], r["summary"], r["evidence"], "是" if r["medical"] else "否", r["status"], r["reason"], r["batch_verified"], "是" if r["health"] else "否", "是" if r["confirmed"] else "否", "是" if r["leakage"] else "否"])
finish(ws)
ws2 = wb.create_sheet("汇总口径")
init_sheet(ws2, f"{BRAND} · 客诉线索汇总口径", ["维度", "口径", "数量/说明"], [18,62,24])
for row in [
 ("总量", "进入核验的同SKU客诉线索", len(rows)),
 ("核实结果", "属实/无效/待核实", f"{status_counts['属实']}/{status_counts['无效']}/{status_counts['待核实']}"),
 ("有效健康线索", "属实且症状=红疹或过敏；批次未核实仍计入总量与趋势", len(health_rows)),
 ("确认健康案例", "有效健康线索中凭证充分（照片/就医记录+订单，批次可追或订单可追）", len(confirmed_rows)),
 ("就医案例", "确认健康案例中有就医记录", len(medical_rows)),
 ("批次占比分母", f"有效健康线索中批次已核实者；批次未核实{len(health_rows) - len(hv_batch)}条不进入该分母", len(hv_batch)),
 ("漏尿口径", "属实漏尿为质量/使用线索，不视为健康安全案例", len(leak_rows)),
]:
    ws2.append(list(row))
finish(ws2)
wb.save(os.path.join(ATT, "附件01_聚集性客诉线索明细.xlsx"))

# ============ 附件02 事件核验与分级规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验规则"
hdr = ["规则号", "规则名称", "判定规则/阈值", "本场景应用"]
init_sheet(ws, f"{BRAND} · 同SKU聚集性客诉安全事件核验规则EV-101~110", hdr, [9,18,72,54])
rule_rows = [
 ("EV-101", "统计窗与去重", "统计窗=基准日前90天（2025-08-26~2025-11-24）；同一订单同一症状只计一次；非同SKU、无法核验订单、恶意/重复线索剔除。", f"{len(rows)}条线索逐条甄别；重复/非本品/不可核验进无效。"),
 ("EV-102", "线索三态", "属实=订单与产品使用关系成立；待核实=关键凭证未齐；无效=误用/非本品/重复/恶意/非产品原因。只有属实线索进入聚集统计。", f"属实{status_counts['属实']}、无效{status_counts['无效']}、待核实{status_counts['待核实']}。"),
 ("EV-103", "聚集率阳性", "有效健康线索≥8，且统计窗健康线索发生率≥历史基线2倍；或满足趋势阳性。发生率=有效健康线索/统计窗销量×10,000。", f"{len(health_rows)}条，{overall_health_rate:.2f}/万 vs 基线{BASELINE_HEALTH:.2f}/万，{overall_health_rate/BASELINE_HEALTH:.1f}倍。"),
 ("EV-104", "趋势阳性", "末14天有效健康线索计数/前14天计数≥150%，或末三周连续上升且期末/期初≥200%。", f"末14天{len(last14)}条 vs 前14天{len(prior14)}条，计数比{trend_ratio:.0f}%，且W44→W47为{trend_seq_text}。"),
 ("EV-105", "批次相关性阳性", "批次已核实有效健康线索中，单一批次占比≥60%；该批次发生率≥基线5倍；其他批次合计发生率不高于基线1.5倍。批次未核实线索不进入占比分母。", f"{TARGET}占比{len(target_health)}/{len(hv_batch)}={target_share_pct:.1f}%；发生率{target_rate:.2f}/万=基线{target_rate/BASELINE_HEALTH:.1f}倍；其他批次{other_rate:.2f}/万。"),
 ("EV-106", "真伪事件判定", "真安全事件=聚集率或趋势阳性+批次相关性阳性+客观检测不合格/可信危害机制；仅客诉多但无批次/检测证据判疑似；由误用、尺码、季节性或流量放大解释判非安全事件。", "本案三项证据链闭合，判真安全事件；漏尿信号单独判非安全事件。"),
 ("EV-107", "事件分级", "分级前须写清危害×暴露×概率推导链：危害=可能伤害机制与严重度，暴露=已售/库存/在途数量，概率=销量归一化发生率与趋势。一般=确认健康案例8~14或就医1~2；较大=确认健康案例15~29或就医3~9或批次发生率≥基线5倍，且无重伤/住院/死亡；重大=确认≥30或就医≥10或出现重伤/住院/死亡或跨批次不可控。", f"确认{len(confirmed_rows)}、就医{len(medical_rows)}、批次发生率{target_rate/BASELINE_HEALTH:.1f}倍，无重伤/住院/死亡→较大。"),
 ("EV-108", "证据链八要素", "原始线索量、三态甄别、确认案例、聚集率、趋势、批次相关性、客观检测、处置与复核时限缺一不可。", "交付物逐表对应八要素。"),
 ("EV-109", "处置分流", "较大事件：受影响批次4h停售冻结库存/在途，5个工作日内完成召回评估，48h消费者安全提示；其他批次检测合格列观察；漏尿转质量改善；待核实48h闭环。", f"目标批次库存{t['inv']:,}+在途{t['transit']:,}冻结，已售{t['sold']:,}进入召回评估。"),
 ("EV-110", "复核与降级/升级", "复核每7天一次；若复测合格且新增健康线索连续2周≤基线1.5倍可降级；若就医≥10或跨批次扩散即升级重大。", "首次复核2025-12-01。"),
]
for row in rule_rows:
    ws.append(list(row))
finish(ws)
ws2 = wb.create_sheet("分级矩阵")
init_sheet(ws2, f"{BRAND} · 一般/较大/重大分级矩阵", ["级别", "确认案例", "就医/伤害", "扩散特征", "处置基调"], [10,20,28,32,50])
for row in [
 ("一般", "8~14起", "就医1~2起；均为轻微可逆", "单批次或单渠道可控", "冻结风险批次+复检+加密监测"),
 ("较大", "15~29起", "就医3~9起；无重伤/住院/死亡", "单批次聚集且发生率高倍于基线", "停售冻结+召回评估+消费者提示"),
 ("重大", "≥30起", "就医≥10起，或任一重伤/住院/死亡", "跨批次/跨区域不可控或舆情失控", "全渠道紧急停售+召回预案+监管沟通"),
]:
    ws2.append(list(row))
finish(ws2)
wb.save(os.path.join(ATT, "附件02_事件核验与分级规则.xlsx"))

# ============ 附件03 批次产销存与客诉分布 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "批次产销存"
hdr = ["生产批次", "生产周期", "产线", "面层无纺布批次", "供应商", "生产量(片)", "累计已售(片)", "统计窗销量(片)", "仓库库存(片)", "在途(片)", "质检留存/损耗", "闭环校验"]
init_sheet(ws, f"{BRAND} · {SKU}批次产销存台账（基准2025-11-24）", hdr, [12,18,7,15,11,11,12,13,12,10,13,18])
for b in BATCHES:
    ws.append([b["batch"], b["period"], b["line"], b["lot"], b["supplier"], b["qty"], b["sold"], b["window_sold"], b["inv"], b["transit"], RETENTION, "已售+库存+在途+留存=生产量"])
finish(ws)
ws2 = wb.create_sheet("批次客诉分布")
hdr2 = ["生产批次", "统计窗销量(片)", "有效健康线索", "确认健康案例", "就医案例", "有效漏尿线索", "健康线索发生率(/万片)", "批次判定"]
init_sheet(ws2, f"{BRAND} · 批次×客诉分布（由附件01明细汇总）", hdr2, [12,13,12,12,10,12,16,32])
for b in BATCHES:
    bh = batch_health[b["batch"]]
    rate = per10k(bh, b["window_sold"])
    judge = "目标聚集批次" if b["batch"] == TARGET else "散发/观察"
    med = sum(1 for r in medical_rows if r["batch"] == b["batch"])
    ws2.append([b["batch"], b["window_sold"], bh, batch_confirmed[b["batch"]], med, batch_leak[b["batch"]], round(rate, 2), judge])
ws2.append(["批次未核实", "—", batch_health["批次未核实"], batch_confirmed["批次未核实"], 0, batch_leak["批次未核实"], "—", "计入总量与趋势；不进批次占比分母"])
finish(ws2)
ws3 = wb.create_sheet("目标批次渠道分布")
hdr3 = ["渠道", "仓库库存(片)", "在途(片)", "已售(片)", "已售占比", "处置要求"]
init_sheet(ws3, f"{BRAND} · {TARGET}渠道分布（库存/在途/已售）", hdr3, [12,12,10,10,10,44])
for c in CHANNELS:
    inv, tr, so = TARGET_CH[c]
    ws3.append([c, inv, tr, so, f"{so/t['sold']*100:.1f}%", "4h停售冻结库存/拦截在途；已售进入召回评估"])
finish(ws3)
ws4 = wb.create_sheet("批次树")
init_sheet(ws4, f"{BRAND} · 批次树与扩散逻辑链", ["层级", "节点", "上游", "下游/用途", "核验含义"], [8,18,18,26,58])
for row in [
 ("L0原料", "整理剂RJ-FJ-0916", "柔净新材化工厂", "面层无纺布NW-2509C", "事件后复测甲醛残留偏高，为可疑输入"),
 ("L1材料", "NW-2509C", "RJ-FJ-0916", TARGET, "同供应商同工艺窗口；IQC初检合格、事件后复测不合格"),
 ("L2成品", TARGET, "NW-2509C+L2产线", f"五渠道{t['qty']:,}片", "客诉/检测双指向的唯一成品批次"),
 ("L3渠道", "天猫/京东/抖音/自营/线下", TARGET, "消费者+库存+在途", f"已售{t['sold']:,}、库存{t['inv']:,}、在途{t['transit']:,}"),
 ("对照", "NW-2508A/2509A/2510A/2510B/2511A", "其他整理剂批次", "其余5个成品批次", "检测合格，健康线索散发，不纳入受影响范围"),
]:
    ws4.append(list(row))
finish(ws4)
wb.save(os.path.join(ATT, "附件03_批次产销存与客诉分布.xlsx"))

# ============ 附件04 检测与溯源记录 ============
readings = {
 "DM-2508A": dict(ph=[5.8, 6.1, 6.0], formal=[1.5, 1.8, 1.2]),
 "DM-2509A": dict(ph=[6.3, 6.5, 6.2], formal=[2.1, 2.5, 2.3]),
 TARGET: dict(ph=[7.7, 7.9, 8.0, 8.1, 7.8], formal=[8.1, 8.6, 9.3, 8.8, 8.2]),
 "DM-2510A": dict(ph=[5.9, 6.2, 6.0], formal=[1.6, 1.9, 1.7]),
 "DM-2510B": dict(ph=[6.5, 6.7, 6.4], formal=[2.6, 2.9, 2.4]),
 "DM-2511A": dict(ph=[6.1, 6.3, 6.2], formal=[1.8, 2.0, 1.9]),
}
target_lab_vals = readings[TARGET]
target_lab_stats = {
    "ph_mean": round(sum(target_lab_vals["ph"]) / len(target_lab_vals["ph"]), 1),
    "ph_max": max(target_lab_vals["ph"]),
    "formaldehyde_mean_mgkg": round(sum(target_lab_vals["formal"]) / len(target_lab_vals["formal"]), 1),
    "formaldehyde_max_mgkg": max(target_lab_vals["formal"]),
}
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "样品检测明细"
hdr = ["生产批次", "样本号", "pH", "甲醛(mg/kg)", "pH判定(4.0~7.5)", "甲醛判定(≤6)", "综合判定"]
init_sheet(ws, f"{BRAND} · 成品安全指标检测明细（GB/T 28004.1-2021）", hdr, [12,9,8,13,15,14,12])
for b in BATCHES:
    vals = readings[b["batch"]]
    for i, (ph, fm) in enumerate(zip(vals["ph"], vals["formal"]), 1):
        ph_ok = 4.0 <= ph <= 7.5; fm_ok = fm <= 6
        ws.append([b["batch"], f"S{i}", ph, fm, "合格" if ph_ok else "不合格", "合格" if fm_ok else "不合格", "合格" if ph_ok and fm_ok else "不合格"])
finish(ws)
ws2 = wb.create_sheet("批次检测汇总")
init_sheet(ws2, f"{BRAND} · 批次检测汇总与判定", ["生产批次", "pH范围/均值", "甲醛范围/均值", "微生物", "渗透性能", "判定"], [12,22,24,20,24,14])
for b in BATCHES:
    vals = readings[b["batch"]]
    ph_mean = sum(vals["ph"]) / len(vals["ph"]); fm_mean = sum(vals["formal"]) / len(vals["formal"])
    ok = max(vals["ph"]) <= 7.5 and min(vals["ph"]) >= 4.0 and max(vals["formal"]) <= 6
    ws2.append([b["batch"], f"{min(vals['ph']):.1f}~{max(vals['ph']):.1f}/{ph_mean:.1f}", f"{min(vals['formal']):.1f}~{max(vals['formal']):.1f}/{fm_mean:.1f}", "菌落/真菌/致病菌均合格", "吸收速度/回渗/渗漏均合格", "合格" if ok else "不合格"])
finish(ws2)
ws3 = wb.create_sheet("原料溯源复检")
init_sheet(ws3, f"{BRAND} · 面层无纺布原料溯源与事件后复检", ["材料批次", "供应商", "整理剂批次", "用于成品批次", "IQC初检", "事件后复检", "结论"], [13,11,15,24,14,34,30])
for row in [
 ("NW-2508A", "柔净新材", "RJ-FJ-0802", "DM-2508A", "合格", "甲醛1.7mg/kg，pH6.0", "排除"),
 ("NW-2509A", "柔净新材", "RJ-FJ-0903", "DM-2509A", "合格", "甲醛2.4mg/kg，pH6.4", "排除"),
 ("NW-2509C", "柔净新材", "RJ-FJ-0916", TARGET, "合格", "甲醛10.4mg/kg，pH8.2；整理剂残留偏高", "可疑输入，已冻结"),
 ("NW-2510A", "柔净新材", "RJ-FJ-1006", "DM-2510A", "合格", "甲醛1.8mg/kg，pH6.1", "排除"),
 ("NW-2510B", "柔净新材", "RJ-FJ-1011", "DM-2510B", "合格", "甲醛2.7mg/kg，pH6.5", "排除"),
 ("NW-2511A", "柔净新材", "RJ-FJ-1102", "DM-2511A", "合格", "甲醛1.9mg/kg，pH6.2", "排除"),
]:
    ws3.append(list(row))
finish(ws3)
ws4 = wb.create_sheet("检测依据")
init_sheet(ws4, f"{BRAND} · 检测依据与限制", ["项目", "依据/限值", "说明"], [18,42,58])
for row in [
 ("产品安全指标", "GB/T 28004.1-2021《纸尿裤 第1部分：婴儿纸尿裤》；pH 4.0~7.5，甲醛≤6mg/kg", "本报告只使用附件内检测结果，不外推未检测项目"),
 ("卫生指标", "GB 15979-2024《一次性使用卫生用品卫生要求》", "微生物项目全部合格，不支持微生物污染机制"),
 ("漏尿性能", "GB/T 28004.1-2021吸收速度/回渗量/渗漏量/防侧漏性能", "目标批次物理性能合格，漏尿线索与批次安全缺陷无因果闭合"),
 ("采样限制", "每批成品留样+渠道退回样；未覆盖消费者已使用全部单品", "结论为批次级风险判定，不等于个体医学诊断"),
]:
    ws4.append(list(row))
finish(ws4)
wb.save(os.path.join(ATT, "附件04_检测与溯源记录.xlsx"))

# ============ 附件05 历史基线与分流案例 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "历史基线"
hdr = ["月份", "同SKU有效健康线索发生率(/万片)", "漏尿线索发生率(/万片)", "促销/季节扰动说明"]
init_sheet(ws, f"{BRAND} · DB-M02历史客诉基线（2025-02~2025-07，统计窗前）", hdr, [12,24,20,54])
base_rows = [
 ("2025-02", 0.74, 0.49, "春节后常规月份"), ("2025-03", 0.79, 0.53, "38促销，已按销量归一"),
 ("2025-04", 0.81, 0.50, "春季敏感高发，轻微上浮"), ("2025-05", 0.76, 0.55, "常规月份"),
 ("2025-06", 0.83, 0.51, "618促销，已按销量归一"), ("2025-07", 0.75, 0.54, "夏季高温，已按销量归一"),
]
assert round(sum(r[1] for r in base_rows) / 6, 2) == BASELINE_HEALTH
assert round(sum(r[2] for r in base_rows) / 6, 2) == BASELINE_LEAK
for row in base_rows:
    ws.append(list(row))
ws.append(["6个月均值", round(sum(r[1] for r in base_rows) / 6, 2), round(sum(r[2] for r in base_rows) / 6, 2), "作为EV-103/105/漏尿排除基线"])
finish(ws)
ws2 = wb.create_sheet("历史分流案例")
init_sheet(ws2, f"{BRAND} · 聚集性客诉历史核验分流案例", ["案例", "表面信号", "核验发现", "分流结论"], [16,24,56,38])
for row in [
 ("HIS-2025-031", "红疹评论短期增加", "批次分散且甲醛/pH合格，确诊为季节性湿疹与洗护更换叠加", "非安全事件；客服科普+观察"),
 ("HIS-2025-052", "漏尿差评在直播后放大", "尺码选购错误占68%，发生率未超基线", "非安全事件；尺码指引与质量改进"),
 ("HIS-2025-066", "红屁屁聚集", "单批次pH超限且批次占比71%", "一般安全事件；停售复检"),
 ("HIS-2024-118", "多平台过敏投诉", "确认18起、就医3起、原料批次检测不合格", "较大安全事件；停售并召回评估"),
]:
    ws2.append(list(row))
finish(ws2)
ws3 = wb.create_sheet("分流口径")
init_sheet(ws3, f"{BRAND} · 客诉处置分流口径", ["分流队列", "纳入条件", "动作", "时限"], [18,44,54,16])
for row in [
 ("安全事件队列", "有效健康线索满足EV-106真事件", "停售冻结、召回评估、消费者提示、供应商纠正", "4h/48h/5工作日"),
 ("观察队列", "检测合格批次但存在零星确认案例", "周监测+复检；不扩大停售", "每周"),
 ("质量改善队列", "漏尿属实但无安全危害机制", "尺码指引、穿戴教育、产品质量改进", "14天"),
 ("待核实队列", "凭证未齐", "客服补凭证；逾期自动关闭不进聚集统计", "48h"),
 ("无效关闭队列", "误用/非本品/重复/恶意/非产品原因", "记录关闭原因，不进入聚集统计", "24h"),
]:
    ws3.append(list(row))
finish(ws3)
wb.save(os.path.join(ATT, "附件05_历史基线与处置分流案例.xlsx"))

# ============ deliverable 核验报告 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验结论"
init_sheet(ws, f"{BRAND} · {SKU}聚集性客诉安全事件核验报告（{EVENT_ID}）", ["项目", "结论/数值", "依据"], [20,64,50])
conclusion_rows = [
 ("核验基准", f"基准日2025-11-24；统计窗2025-08-26~2025-11-24；SKU={SKU}{PRODUCT}", "附件01/02"),
 ("三态甄别", f"{len(rows)}条=属实{status_counts['属实']}/无效{status_counts['无效']}/待核实{status_counts['待核实']}；有效健康线索{len(health_rows)}，确认健康案例{len(confirmed_rows)}，就医{len(medical_rows)}", "附件01明细"),
 ("聚集率", f"健康线索{overall_health_rate:.2f}/万片，为历史基线{BASELINE_HEALTH:.2f}/万片的{overall_health_rate/BASELINE_HEALTH:.1f}倍；聚集阳性", "附件01/03/05"),
 ("趋势", f"末14天{len(last14)}条 vs 前14天{len(prior14)}条（计数比{trend_ratio:.0f}%）；W44→W47为{trend_seq_text}，趋势阳性", "附件01周序号"),
 ("批次相关性", f"{TARGET}占批次已核实健康线索{len(target_health)}/{len(hv_batch)}={target_share_pct:.1f}%；确认{len(target_confirmed)}起覆盖{len(target_confirmed_channels)}个渠道；发生率{target_rate:.2f}/万片=基线{target_rate/BASELINE_HEALTH:.1f}倍；其他批次{other_rate:.2f}/万片", "附件01/03"),
 ("真伪判定", "构成真实商品安全事件：聚集/趋势阳性+批次相关+检测不合格证据链闭合；漏尿不构成安全事件", "EV-106"),
 ("事件分级", f"较大商品安全事件：确认{len(confirmed_rows)}起、就医{len(medical_rows)}起、无重伤/住院/死亡、单批次可控", "EV-107"),
 ("风险推导", f"危害=甲醛/pH超标引发接触性皮肤刺激或过敏；暴露=目标批已售{t['sold']:,}片且库存/在途{t['inv'] + t['transit']:,}片可冻结；概率={target_rate:.2f}/万片、为基线{target_rate / BASELINE_HEALTH:.1f}倍；后果=轻微可逆为主且就医{len(medical_rows)}起→较大", "EV-107风险链"),
 ("受影响批次", f"{TARGET}：生产{t['qty']:,}片=累计已售{t['sold']:,}+库存{t['inv']:,}+在途{t['transit']:,}+留存{RETENTION}", "附件03闭环"),
 ("处置分流", "目标批次4h停售冻结+48h消费者提示+5个工作日召回评估；其他批次观察；漏尿转质量改善；待核实48h闭环", "EV-109"),
]
for row in conclusion_rows:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet("客诉甄别汇总")
init_sheet(ws, "客诉三态与症状交叉汇总", ["症状类型", "属实", "无效", "待核实", "合计", "核验说明"], [12,8,8,8,8,58])
for symptom in ["红疹", "过敏", "漏尿", "其他/干扰"]:
    c = sym_status[symptom]
    note = "健康安全信号" if symptom in ("红疹", "过敏") else ("质量/使用信号，不计入健康安全案例" if symptom == "漏尿" else "干扰队列，不进聚集统计")
    ws.append([symptom, c["属实"], c["无效"], c["待核实"], sum(c.values()), note])
ws.append(["合计", status_counts["属实"], status_counts["无效"], status_counts["待核实"], len(rows), f"有效健康{len(health_rows)}/确认{len(confirmed_rows)}/就医{len(medical_rows)}"])
finish(ws)

ws = wb.create_sheet("聚集度趋势")
init_sheet(ws, "聚集率与周趋势复算", ["指标", "分子", "分母/对照", "结果", "判定"], [24,16,20,18,42])
for row in [
 ("统计窗健康线索发生率", len(health_rows), f"{TOTAL_WINDOW_SOLD:,}片", f"{overall_health_rate:.2f}/万片", f"≥2倍基线：{overall_health_rate/BASELINE_HEALTH:.1f}倍"),
 ("末14天/前14天计数比", len(last14), len(prior14), f"{trend_ratio:.0f}%", "≥150%，趋势阳性"),
 ("漏尿线索发生率", len(leak_rows), f"{TOTAL_WINDOW_SOLD:,}片", f"{leak_rate:.2f}/万片", f"低于基线{BASELINE_LEAK:.2f}/万片，排除安全聚集"),
]:
    ws.append(list(row))
ws.append([])
ws.append(["周序号", "有效健康线索数", "说明", "", ""])
for wk in sorted(weekly_health, key=lambda x: int(x[1:])):
    ws.append([wk, weekly_health[wk], "由附件01受理日期汇总", "", ""])
finish(ws)

ws = wb.create_sheet("批次相关性")
init_sheet(ws, "批次相关性与受影响范围", ["生产批次", "统计窗销量", "有效健康线索", "确认案例", "发生率(/万片)", "判定"], [12,13,13,11,14,44])
for b in BATCHES:
    bh = batch_health[b["batch"]]; rate = per10k(bh, b["window_sold"])
    judge = "目标批次：占比/发生率/检测三项阳性" if b["batch"] == TARGET else "检测合格，散发个案列观察"
    ws.append([b["batch"], b["window_sold"], bh, batch_confirmed[b["batch"]], round(rate, 2), judge])
ws.append(["批次未核实", "—", batch_health["批次未核实"], batch_confirmed["批次未核实"], "—", "不进批次占比分母"])
finish(ws)

ws = wb.create_sheet("分级与处置分流")
init_sheet(ws, "事件分级与处置分流", ["对象/队列", "数量", "判定", "动作", "时限"], [20,14,28,62,18])
for row in [
 (TARGET, f"{t['qty']:,}片", "受影响批次", f"停售并冻结库存{t['inv']:,}片、拦截在途{t['transit']:,}片；已售{t['sold']:,}片启动召回评估", "4h/5工作日"),
 ("消费者触达", f"{t['sold']:,}片已售", "较大事件配套", "订单页/短信/客服外呼提示停用目标批次并指导退换", "48h"),
 ("其余5批次", "检测合格", "观察队列", "不扩大停售；每周复核健康线索与复检结果", "每周"),
 ("漏尿线索", len(leak_rows), "非安全事件", "转质量改善与尺码/穿戴指引；不纳入召回评估", "14天"),
 ("待核实线索", status_counts["待核实"], "证据未齐", "48h补齐凭证；逾期关闭，不进入本次聚集统计", "48h"),
 ("无效线索", status_counts["无效"], "剔除", "保留关闭原因，防重复计入", "24h"),
]:
    ws.append(list(row))
finish(ws)

ws = wb.create_sheet("证据链复核")
init_sheet(ws, "EV-108证据链八要素复核", ["要素", "证据", "位置", "复核结论"], [18,56,34,16])
for row in [
 ("原始线索量", f"{len(rows)}条同SKU客诉线索", "附件01明细", "齐备"),
 ("三态甄别", f"属实{status_counts['属实']}/无效{status_counts['无效']}/待核实{status_counts['待核实']}", "附件01+交付物汇总", "齐备"),
 ("确认案例", f"确认健康案例{len(confirmed_rows)}，其中目标批次{len(target_confirmed)}且覆盖{len(target_confirmed_channels)}个渠道；就医{len(medical_rows)}均在目标批次", "附件01凭证列", "齐备"),
 ("聚集率", f"{overall_health_rate:.2f}/万片，基线{overall_health_rate/BASELINE_HEALTH:.1f}倍", "附件03/05", "齐备"),
 ("趋势", f"末14天{len(last14)} vs 前14天{len(prior14)}；W44→W47连续上升（{trend_seq_text}）", "附件01周序号", "齐备"),
 ("批次相关性", f"{TARGET} {len(target_health)}/{len(hv_batch)}={target_share_pct:.1f}%，{target_rate:.2f}/万片", "附件01/03", "齐备"),
 ("客观检测", f"目标批次pH最高{target_lab_stats['ph_max']:.1f}、甲醛最高{target_lab_stats['formaldehyde_max_mgkg']:.1f}mg/kg，超GB/T 28004.1-2021限值；NW-2509C复测异常", "附件04", "齐备"),
 ("处置与复核", "较大事件分流+2025-12-01首次周复核", "附件02 EV-109/110", "齐备"),
]:
    ws.append(list(row))
finish(ws)
wb.save(os.path.join(DEL, "DB-M02聚集性客诉安全事件核验报告.xlsx"))

# ============ stats.json ----------
stats = {
    "event_id": EVENT_ID, "base_date": BASE_DATE.isoformat(), "window": [WIN_START.isoformat(), BASE_DATE.isoformat()],
    "total_clues": len(rows), "status_counts": dict(status_counts),
    "symptom_status": {k: dict(v) for k, v in sym_status.items()},
    "valid_health": len(health_rows), "confirmed_cases": len(confirmed_rows), "medical_cases": len(medical_rows),
    "batch_verified_health": len(hv_batch), "target_health": len(target_health), "target_confirmed": len(target_confirmed),
    "target_confirmed_channel_count": len(target_confirmed_channels), "target_confirmed_channels": dict(target_confirmed_channels),
    "target_health_share_pct": round(target_share_pct, 1),
    "target_confirmed_share_pct": round(target_confirmed_share_pct, 1),
    "total_window_sold": TOTAL_WINDOW_SOLD, "overall_health_rate_per10k": round(overall_health_rate, 2),
    "baseline_health_rate_per10k": BASELINE_HEALTH, "overall_health_rate_ratio": round(overall_health_rate / BASELINE_HEALTH, 1),
    "target_rate_per10k": round(target_rate, 2), "target_rate_ratio": round(target_rate / BASELINE_HEALTH, 1),
    "other_batches_health_rate_per10k": round(other_rate, 2),
    "last14_health": len(last14), "prior14_health": len(prior14), "trend_ratio_pct": round(trend_ratio, 1),
    "weekly_valid_health": dict(sorted(weekly_health.items(), key=lambda kv: int(kv[0][1:]))),
    "valid_leakage": len(leak_rows), "leakage_rate_per10k": round(leak_rate, 2), "baseline_leakage_rate_per10k": BASELINE_LEAK,
    "target_leakage_share_of_verified_pct": round(len(target_leak) / len(leak_verified) * 100, 1),
    "target_batch": {"batch": TARGET, "qty": t["qty"], "sold": t["sold"], "inventory": t["inv"], "transit": t["transit"], "inventory_plus_transit": t["inv"] + t["transit"], "retention": RETENTION, "window_sold": t["window_sold"]},
    "target_channel_distribution": TARGET_CH,
    "target_lab": target_lab_stats,
    "event_truth": "真实商品安全事件", "event_grade": "较大商品安全事件",
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps({"tid": TID, "stats": stats}, ensure_ascii=False, indent=1))
