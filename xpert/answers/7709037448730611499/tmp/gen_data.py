#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037448730611499 监控品牌舆情信号（Wave 45 · T3 · P2 meta_hit=false）
场景：棉朵BloomBaby 2026 618大促前30天（2026-05-19 ~ 2026-06-17）国内全平台
（小红书/抖音/微博/天猫问大家/京东评价/黑猫投诉）品牌日常与负面舆情信号监控、
突变异常识别（Z-Score / 环比阈值 / KOC联动）与 24h 分级预警派单（CNY人民币口径；
聚焦物流发错、皮肤红疹误会、大促赠品争议与价格对比讨论，与T4跨境多语种跨时区监控区隔）。
产出：attachments 5份 + deliverables 1份（含真实Excel公式） + tmp/stats.json。
"""
import datetime
import json
import math
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = "7709037448730611499"
START_DATE = datetime.date(2026, 5, 19)
DATES = [(START_DATE + datetime.timedelta(days=i)).isoformat() for i in range(30)]
BASELINE_DAYS = 23  # D01~D23: 2026-05-19 ~ 2026-06-10
BASE_DATES = set(DATES[:BASELINE_DAYS])

PLATFORMS = [
    ("小红书", "内容社媒", 15, "种草/避雷笔记与育儿社群传播"),
    ("抖音", "内容直播", 15, "短视频与直播间实时弹幕评论"),
    ("微博", "公共广场", 15, "热搜词条与转发舆情扩散"),
    ("天猫问大家", "货架站内", 15, "旗舰店购前高频问答与赠品疑惑"),
    ("京东评价", "货架站内", 15, "自营/POP评价追评与履约反馈"),
    ("黑猫投诉", "维权投诉", 5, "消费维权投诉工单与监管前哨"),
]
PLAT_NAMES = [p[0] for p in PLATFORMS]
PLAT_FLOOR = {p[0]: p[2] for p in PLATFORMS}
PLAT_CHAN = {p[0]: p[1] for p in PLATFORMS}

TOPICS = ["物流发错", "皮肤红疹误会", "大促赠品争议", "价格对比讨论"]

SKUS = [
    ("NB-Pull", "拉拉裤NB", "天猫旗舰店", 92.0, 41000.0, 28, 720.0, 140.0, 18),
    ("NB-DB01", "纸尿裤日用NB", "京东自营", 70.0, 36000.0, 24, 620.0, 120.0, 15),
    ("CS-200", "提篮式安全座椅", "天猫旗舰店", 988.0, 52000.0, 42, 1380.0, 260.0, 22),
    ("FW-80", "婴儿湿巾80抽", "抖音电商", 35.0, 28000.0, 18, 410.0, 85.0, 14),
    ("BF-150", "防胀气奶瓶150ml", "抖音电商", 63.0, 31000.0, 22, 520.0, 95.0, 16),
    ("BS-300", "二类婴儿洗发沐浴", "天猫旗舰店", 63.0, 29000.0, 19, 480.0, 90.0, 13),
]
SKU_INFO = {s[0]: s for s in SKUS}

# ============================================================
# 1. 构造 6 平台 × 30 天原始日度监测流水（全周期确定性生成）
# ============================================================
# 基线模板：确保 D01~D23 均值与标准差自然真实，且绝不误触 >=15(或>=5) 门槛
BASE_PROFILE = {
    "小红书": {"pos": 74, "neu": 33, "neg_seq": [6,13,7,14,6,12,14,7,6,13,14,8,9,14,9,6,13,11,7,8,13,11,10], "inter_mult": 48},
    "抖音": {"pos": 90, "neu": 37, "neg_seq": [6,13,7,14,6,12,14,8,6,13,14,7,8,13,10,6,14,11,7,8,13,11,10], "inter_mult": 62},
    "微博": {"pos": 61, "neu": 35, "neg_seq": [5,12,6,13,5,11,13,7,5,12,13,6,7,12,9,5,13,10,6,7,12,10,9], "inter_mult": 36},
    "天猫问大家": {"pos": 43, "neu": 46, "neg_seq": [5,12,6,13,5,11,13,7,6,12,13,6,7,12,9,5,12,10,6,7,12,10,9], "inter_mult": 19},
    "京东评价": {"pos": 54, "neu": 29, "neg_seq": [5,12,6,13,5,11,13,7,5,12,13,6,7,12,9,6,12,10,6,7,12,10,9], "inter_mult": 14},
    "黑猫投诉": {"pos": 1, "neu": 1, "neg_seq": [1,3,2,4,1,2,3,2,1,3,2,1,3,2,4,2,3,2,4,2,3,2,2], "inter_mult": 11},
}

# 冲刺期 D24~D30 (indices 23..29) 设定：精确设计 7 个单平台突变 + 1 个跨平台共振 + 平稳日
PEAK_OVERRIDES = {
    # D24 = 2026-06-11: Alert-05 天猫问大家 大促赠品争议 (FW-80) -> 黄 (Z_Neg≈2.34, DoD=+77.8%)
    ("2026-06-11", "天猫问大家"): dict(pos=38, neu=48, neg=16, dup=6, bot=8, topic="大促赠品争议", sku="FW-80", inter=2240),
    # D25 = 2026-06-12: Alert-03 抖音 价格对比讨论 (BF-150) -> 橙 (Z_Neg≈2.91)
    ("2026-06-12", "抖音"): dict(pos=88, neu=44, neg=19, dup=9, bot=16, topic="价格对比讨论", sku="BF-150", inter=10850),
    # D26 = 2026-06-13: Alert-01 小红书 皮肤红疹误会 (NB-Pull) -> 初判橙 (Z_Neg≈2.92) -> KOC升红
    ("2026-06-13", "小红书"): dict(pos=72, neu=45, neg=19, dup=8, bot=14, topic="皮肤红疹误会", sku="NB-Pull", inter=18420),
    # D27 = 2026-06-14: Alert-02 黑猫投诉 皮肤红疹误会 (NB-Pull) -> 直红 (Neg=14>=12 & Z_Neg>=2.8)
    ("2026-06-14", "黑猫投诉"): dict(pos=0, neu=2, neg=14, dup=1, bot=0, topic="皮肤红疹误会", sku="NB-Pull", inter=480),
    # D27 = 2026-06-14: Alert-06 京东评价 物流发错 (NB-DB01) -> 黄 (Z_Neg≈2.34, DoD=+77.8%)
    ("2026-06-14", "京东评价"): dict(pos=48, neu=31, neg=16, dup=5, bot=4, topic="物流发错", sku="NB-DB01", inter=1690),
    # D27 小红书回落但仍在正常值内 (Z_Neg<1.6, DoD<0)
    ("2026-06-14", "小红书"): dict(pos=76, neu=38, neg=13, dup=7, bot=11, topic="日常口碑", sku="NB-Pull", inter=6950),
    # D28 = 2026-06-15: Alert-04 微博 物流发错 (CS-200) -> 初判黄 (Z_Neg≈2.26) -> KOC升橙
    ("2026-06-15", "微博"): dict(pos=58, neu=39, neg=16, dup=7, bot=15, topic="物流发错", sku="CS-200", inter=7680),
    # D28 抖音维持基线附近 10 条负面，为 D29 做环比跳变基础
    ("2026-06-15", "抖音"): dict(pos=92, neu=38, neg=10, dup=7, bot=11, topic="日常口碑", sku="FW-80", inter=8120),
    # D29 = 2026-06-16: Alert-07 抖音 大促赠品争议 (FW-80) -> 黄 (Neg=16, DoD=+60%, Z_Neg≈1.93)
    ("2026-06-16", "抖音"): dict(pos=86, neu=42, neg=16, dup=8, bot=14, topic="大促赠品争议", sku="FW-80", inter=9640),
    # D29 天猫问大家 & 京东评价铺垫，为 D30 保持平滑环比
    ("2026-06-16", "天猫问大家"): dict(pos=44, neu=46, neg=9, dup=4, bot=5, topic="日常口碑", sku="BS-300", inter=1880),
    ("2026-06-16", "京东评价"): dict(pos=55, neu=30, neg=8, dup=3, bot=3, topic="日常口碑", sku="BS-300", inter=1320),
    # D30 = 2026-06-17: Alert-08 天猫问大家 + 京东评价 跨平台共振 (价格对比讨论, 12+11=23>=20, 均<15且Z<2) -> 蓝
    ("2026-06-17", "天猫问大家"): dict(pos=41, neu=48, neg=12, dup=5, bot=6, topic="价格对比讨论", sku="BS-300", inter=2150),
    ("2026-06-17", "京东评价"): dict(pos=48, neu=31, neg=11, dup=4, bot=4, topic="价格对比讨论", sku="BS-300", inter=1560),
}

# 基线期单平台偶发小波动议题标签（全部单平台且不触发任何阈值）
BASE_TOPIC_HINTS = {
    ("2026-05-22", "京东评价"): ("物流发错", "NB-DB01"),
    ("2026-05-25", "天猫问大家"): ("大促赠品争议", "FW-80"),
    ("2026-05-28", "小红书"): ("皮肤红疹误会", "CM-50" if False else "NB-Pull"),
    ("2026-06-01", "抖音"): ("价格对比讨论", "BF-150"),
    ("2026-06-02", "微博"): ("大促赠品争议", "FW-80"),  # D15 水军清洗边界案例!
    ("2026-06-06", "黑猫投诉"): ("物流发错", "CS-200"),  # D19 低基数环比+100%拦截边界案例!
    ("2026-06-09", "天猫问大家"): ("大促赠品争议", "FW-80"),
}

DAILY_ROWS = []
for p_idx, plat in enumerate(PLAT_NAMES):
    prof = BASE_PROFILE[plat]
    for d_idx, dt in enumerate(DATES):
        period = "基线期" if d_idx < BASELINE_DAYS else "冲刺期"
        if (dt, plat) in PEAK_OVERRIDES:
            ov = PEAK_OVERRIDES[(dt, plat)]
            pos, neu, neg = ov["pos"], ov["neu"], ov["neg"]
            dup, bot = ov["dup"], ov["bot"]
            topic, sku, inter = ov["topic"], ov["sku"], ov["inter"]
        else:
            wave = ((d_idx * 7 + p_idx * 5) % 7) - 3
            if d_idx < BASELINE_DAYS:
                neg = prof["neg_seq"][d_idx]
            else:
                # 冲刺期非异常日常：稳定围绕基线均值波动，绝不触发 >=15(或>=5)
                if plat == "黑猫投诉":
                    neg = 2 if (d_idx + p_idx) % 3 else 3
                else:
                    neg = 9 + ((d_idx + p_idx) % 4)  # 9..12，绝不超14
            if plat == "黑猫投诉":
                pos = 1 if (d_idx % 4 == 0) else 0
                neu = 1 + (d_idx % 2)
                dup = 1 if (d_idx % 5 == 0) else 0
                bot = 0
            else:
                wave_pos = ((d_idx * 11 + p_idx * 7) % 13) - 6
                pos = prof["pos"] + wave_pos + (2 if period == "冲刺期" else 0)
                neu = prof["neu"] + ((d_idx * 5 + p_idx * 3) % 9) - 4
                dup = 4 + ((d_idx + p_idx) % 4)
                bot = 5 + ((d_idx * 2 + p_idx) % 6)
            # D15 (2026-06-02) 微博水军灌水与重复抓取暴增（清洗后仍正常）
            if dt == "2026-06-02" and plat == "微博":
                dup = 26
                bot = 268
            net = pos + neu + neg
            inter = net * prof["inter_mult"] + ((d_idx * 37 + p_idx * 19) % 120)
            topic, sku = BASE_TOPIC_HINTS.get((dt, plat), ("日常口碑", SKUS[(d_idx + p_idx) % len(SKUS)][0]))
        net = pos + neu + neg
        raw = net + dup + bot
        DAILY_ROWS.append(dict(
            date=dt, d_idx=d_idx + 1, period=period, platform=plat,
            raw=raw, dup=dup, bot=bot, pos=pos, neu=neu, neg=neg, net=net,
            inter=inter, topic=topic, sku=sku
        ))

# ============================================================
# 2. 构造 KOC 联动监测明细（28 条，含有效达人≥1000粉与无效素人/水军对比）
# ============================================================
KOC_RECORDS = [
    # Alert-01: 2026-06-13 小红书 皮肤红疹误会 (4篇有效负面/质疑KOC + 1篇互动6840>=5000 -> 触发SIG-05!)
    ("KOC-001", "2026-06-13", "18:25", "小红书", "糖果麻麻育儿记", "腰部KOC", 46800, "NB-Pull", "皮肤红疹误会", "负面吐槽", 3120, 1480, 1360, 880),
    ("KOC-002", "2026-06-13", "19:50", "小红书", "小橙子妈咪测评", "腰部KOC", 28500, "NB-Pull", "皮肤红疹误会", "质疑对比", 1420, 640, 590, 310),
    ("KOC-003", "2026-06-13", "21:15", "小红书", "杭州二胎妈妈圈", "尾部KOC", 6400, "NB-Pull", "皮肤红疹误会", "负面吐槽", 610, 295, 240, 165),
    ("KOC-004", "2026-06-13", "21:40", "小红书", "七月辅食与日常", "尾部KOC", 3900, "NB-Pull", "皮肤红疹误会", "质疑对比", 420, 185, 175, 90),
    # Alert-04: 2026-06-15 微博 物流发错 (3篇有效负面KOC，单篇最高2450<5000但篇数=3>=3 -> 触发SIG-05!)
    ("KOC-005", "2026-06-15", "16:40", "微博", "萌娃出行观察员", "腰部KOC", 34200, "CS-200", "物流发错", "负面吐槽", 1120, 530, 310, 490),
    ("KOC-006", "2026-06-15", "19:12", "微博", "母婴踩雷避坑君", "尾部KOC", 8700, "CS-200", "物流发错", "负面吐槽", 540, 260, 180, 290),
    ("KOC-007", "2026-06-15", "20:35", "微博", "江南小豆包妈", "尾部KOC", 4100, "CS-200", "物流发错", "质疑对比", 310, 145, 95, 160),
    # Alert-03: 2026-06-12 抖音 价格对比讨论 (仅1篇素人<1000粉 + 2篇正面测评 -> 不触发SIG-05!)
    ("KOC-008", "2026-06-12", "14:20", "抖音", "素人用户_9527", "素人(<1千粉)", 680, "BF-150", "价格对比讨论", "负面吐槽", 190, 88, 32, 24),
    ("KOC-009", "2026-06-12", "15:10", "抖音", "育儿好物分享官", "腰部KOC", 24500, "BF-150", "价格对比讨论", "正面测评", 620, 140, 180, 75),
    ("KOC-010", "2026-06-12", "17:05", "抖音", "奶瓶测评小分队", "尾部KOC", 5200, "BF-150", "价格对比讨论", "正面测评", 280, 64, 92, 31),
    # Alert-07: 2026-06-16 抖音 大促赠品争议 (仅1篇有效KOC且互动1850<5000 -> 不触发SIG-05!)
    ("KOC-011", "2026-06-16", "22:10", "抖音", "敏敏妈妈省钱记", "尾部KOC", 7800, "FW-80", "大促赠品争议", "质疑对比", 890, 420, 310, 230),
    ("KOC-012", "2026-06-16", "22:45", "抖音", "普通买家_4412", "素人(<1千粉)", 430, "FW-80", "大促赠品争议", "负面吐槽", 120, 65, 21, 18),
    # Alert-06: 2026-06-11 天猫问大家 (无KOC发帖；仅日常抖音/小红书KOC正面种草)
    # Alert-05: 2026-06-14 京东评价 物流发错 (无KOC发帖)
    # Alert-02: 2026-06-14 黑猫投诉 皮肤红疹误会 (无KOC发帖；小红书当日另有2篇正面辟谣测评)
    ("KOC-013", "2026-06-14", "11:30", "小红书", "儿科护理小林妈", "腰部KOC", 51200, "NB-Pull", "皮肤红疹误会", "正面测评", 1840, 410, 920, 310),
    ("KOC-014", "2026-06-14", "15:20", "小红书", "科学育儿研究所", "腰部KOC", 39000, "NB-Pull", "皮肤红疹误会", "正面测评", 1260, 280, 640, 210),
    # 基线期 & 其他冲刺期日常 KOC 记录（14条，使总计28条完整覆盖全周期）
    ("KOC-015", "2026-05-20", "10:15", "小红书", "米粒妈咪日常", "腰部KOC", 31000, "NB-DB01", "日常口碑", "正面测评", 840, 120, 430, 95),
    ("KOC-016", "2026-05-22", "14:30", "抖音", "萌宝好物雷达", "腰部KOC", 42000, "CS-200", "日常口碑", "正面测评", 1150, 185, 390, 140),
    ("KOC-017", "2026-05-24", "19:00", "小红书", "棉朵自用日记", "尾部KOC", 4800, "FW-80", "日常口碑", "正面测评", 320, 48, 165, 29),
    ("KOC-018", "2026-05-26", "16:20", "微博", "宝妈生活手账", "尾部KOC", 6200, "BF-150", "日常口碑", "正面测评", 210, 39, 85, 42),
    ("KOC-019", "2026-05-28", "20:10", "小红书", "夏日光光妈", "尾部KOC", 5600, "NB-Pull", "皮肤红疹误会", "质疑对比", 380, 92, 145, 48),
    ("KOC-020", "2026-05-30", "11:45", "抖音", "精打细算妈妈团", "腰部KOC", 27400, "FW-80", "日常口碑", "正面测评", 980, 160, 410, 115),
    ("KOC-021", "2026-06-01", "13:50", "抖音", "奶粉辅食测测看", "尾部KOC", 7100, "BF-150", "价格对比讨论", "质疑对比", 410, 115, 130, 62),
    ("KOC-022", "2026-06-02", "15:10", "微博", "水军抽奖号_081", "素人(<1千粉)", 120, "FW-80", "大促赠品争议", "负面吐槽", 18, 4, 2, 12),
    ("KOC-023", "2026-06-04", "10:40", "小红书", "二宝出行好物志", "腰部KOC", 44600, "CS-200", "日常口碑", "正面测评", 1320, 210, 740, 185),
    ("KOC-024", "2026-06-06", "17:30", "小红书", "温州宝妈小筑", "尾部KOC", 3500, "BS-300", "日常口碑", "正面测评", 260, 44, 128, 22),
    ("KOC-025", "2026-06-08", "14:15", "抖音", "618母婴抄作业", "腰部KOC", 62000, "NB-DB01", "日常口碑", "正面测评", 1960, 340, 890, 260),
    ("KOC-026", "2026-06-10", "18:00", "微博", "育儿清单整理君", "尾部KOC", 9100, "BS-300", "日常口碑", "正面测评", 340, 52, 140, 58),
    ("KOC-027", "2026-06-11", "20:05", "小红书", "囤货达人小安", "腰部KOC", 33500, "FW-80", "日常口碑", "正面测评", 1180, 195, 560, 145),
    ("KOC-028", "2026-06-17", "16:30", "抖音", "全网比价小助手", "尾部KOC", 5400, "BS-300", "价格对比讨论", "质疑对比", 520, 175, 190, 88),
]

# ============================================================
# 3. 构造高热与负面重点信号逐条明细（48 条，含基线期噪声样本 + 冲刺期重点触发时刻）
# ============================================================
# 注：重点触发信号事件在 24h 值守判定中直接决定白班/夜班路由
PEAK_TRIGGER_EVENTS = [
    ("SIG-031", "Alert-01", "2026-06-13", 21, "21:40", "小红书", "NB-Pull", "皮肤红疹误会", "有效", 6840, "负向", "《穿棉朵拉拉裤大腿根发红？宝妈群都在问》引发高温闷热捂疹误读，单帖互动6840"),
    ("SIG-035", "Alert-02", "2026-06-14", 10, "10:15", "黑猫投诉", "NB-Pull", "皮肤红疹误会", "有效", 68, "负向", "黑猫平台集中新增14条涉红疹维权工单，要求质检报告及退货赔付"),
    ("SIG-027", "Alert-03", "2026-06-12", 14, "14:20", "抖音", "BF-150", "价格对比讨论", "有效", 1940, "负向", "直播间券后价与达人专享机制价差9元引发弹幕刷屏比价吐槽"),
    ("SIG-039", "Alert-04", "2026-06-15", 20, "20:35", "微博", "CS-200", "物流发错", "有效", 2450, "负向", "大促首批安全座椅遮阳篷配件与MB-300混装错发晒单集中转发"),
    ("SIG-024", "Alert-05", "2026-06-11", 16, "16:05", "天猫问大家", "FW-80", "大促赠品争议", "有效", 580, "负向", "满299赠FW-80湿巾3包规则未写明限前5000名，问大家集中追问投诉"),
    ("SIG-037", "Alert-06", "2026-06-14", 11, "11:10", "京东评价", "NB-DB01", "物流发错", "有效", 412, "负向", "京东自营部分订单NB码错发为M码并伴外箱挤压追评15条"),
    ("SIG-043", "Alert-07", "2026-06-16", 22, "22:10", "抖音", "FW-80", "大促赠品争议", "有效", 1850, "负向", "夜场直播间实付门槛与赠品页展示口径不一致引发晚间弹幕吐槽"),
    ("SIG-046", "Alert-08", "2026-06-17", 17, "17:30", "天猫问大家", "BS-300", "价格对比讨论", "有效", 390, "中性质疑", "天猫问大家与京东评价同日出现BS-300跨平台叠加券比价讨论（共振23条）"),
]

# 扩充为48条完整事件明细（涵盖基线期水军/重复样本、低基数案例与冲刺期样本）
EVENT_SIGNALS = [
    ("SIG-001", "-", "2026-05-19", 10, "10:22", "小红书", "NB-DB01", "日常口碑", "有效", 410, "正向澄清", "新手妈妈分享NB纸尿裤透气度测评"),
    ("SIG-002", "-", "2026-05-20", 14, "14:05", "抖音", "FW-80", "日常口碑", "有效", 520, "正向澄清", "80抽湿巾不连抽日常使用好评"),
    ("SIG-003", "-", "2026-05-21", 16, "16:30", "微博", "CS-200", "日常口碑", "有效", 260, "中性质疑", "询问安全座椅ISOFIX接口车型适配"),
    ("SIG-004", "-", "2026-05-22", 11, "11:45", "京东评价", "NB-DB01", "物流发错", "有效", 145, "负向", "单笔订单少发一提湿巾，客服已补发"),
    ("SIG-005", "-", "2026-05-23", 15, "15:18", "天猫问大家", "BF-150", "日常口碑", "有效", 190, "中性质疑", "防胀气奶瓶刻度耐高温温度咨询"),
    ("SIG-006", "-", "2026-05-24", 19, "19:40", "黑猫投诉", "NB-DB01", "日常口碑", "有效", 22, "负向", "单笔快递破损签收退货进度催促"),
    ("SIG-007", "-", "2026-05-25", 13, "13:12", "天猫问大家", "FW-80", "大促赠品争议", "有效", 230, "中性质疑", "预热期询问618买二送一是否叠加跨店满减"),
    ("SIG-008", "-", "2026-05-26", 17, "17:55", "小红书", "BS-300", "日常口碑", "有效", 615, "正向澄清", "二类婴儿洗发沐浴无泪配方推荐"),
    ("SIG-009", "-", "2026-05-27", 12, "12:08", "抖音", "NB-Pull", "日常口碑", "有效", 480, "正向澄清", "夏日薄款拉拉裤夜用吸水量实测"),
    ("SIG-010", "-", "2026-05-28", 20, "20:10", "小红书", "NB-Pull", "皮肤红疹误会", "有效", 665, "中性质疑", "偶发宝妈询问夏季穿纸尿裤闷热起红点护理"),
    ("SIG-011", "-", "2026-05-29", 10, "10:50", "京东评价", "CS-200", "日常口碑", "有效", 175, "正向澄清", "安全座椅安装简便物流次日达"),
    ("SIG-012", "-", "2026-05-30", 15, "15:35", "微博", "BS-300", "日常口碑", "有效", 280, "中性质疑", "询问洗护产品生产批号与保质期"),
    ("SIG-013", "-", "2026-06-01", 13, "13:50", "抖音", "BF-150", "价格对比讨论", "有效", 717, "中性质疑", "对比日常券后价与618预售期价格差"),
    ("SIG-014", "-", "2026-06-02", 14, "14:10", "微博", "FW-80", "水军灌水", "剔除-水军", 1280, "负向", "同IP模板号批量转发「虚假赠品避坑」抽奖引流帖（268条水军已剔除）"),
    ("SIG-015", "-", "2026-06-02", 14, "14:15", "微博", "FW-80", "重复抓取", "剔除-重复", 340, "负向", "爬虫镜像节点重复采集同一转发链路（26条已去重）"),
    ("SIG-016", "-", "2026-06-03", 11, "11:20", "小红书", "CS-200", "日常口碑", "有效", 790, "正向澄清", "自驾出游安全座椅固定体验分享"),
    ("KOC-SIG-017", "-", "2026-06-04", 10, "10:40", "小红书", "CS-200", "日常口碑", "有效", 2455, "正向澄清", "KOC-023二宝出行好物志安全座椅实测"),
    ("SIG-018", "-", "2026-06-05", 16, "16:40", "黑猫投诉", "CS-200", "日常口碑", "有效", 18, "负向", "6月5日黑猫日常物流延误单2条之一"),
    ("SIG-019", "-", "2026-06-06", 17, "17:20", "黑猫投诉", "CS-200", "物流发错", "有效", 31, "负向", "6月6日黑猫4条投诉环比+100%但<5条绝对门槛，未触发误报"),
    ("SIG-020", "-", "2026-06-07", 15, "15:05", "天猫问大家", "NB-DB01", "日常口碑", "有效", 210, "中性质疑", "大促前常规囤货尺码建议咨询"),
    ("SIG-021", "-", "2026-06-08", 14, "14:15", "抖音", "NB-DB01", "日常口碑", "有效", 3450, "正向澄清", "618母婴抄作业纸尿裤回购榜推荐"),
    ("SIG-022", "-", "2026-06-09", 18, "18:30", "天猫问大家", "FW-80", "大促赠品争议", "有效", 265, "中性质疑", "提前咨询88VIP消费券是否参与赠湿巾活动"),
    ("SIG-023", "-", "2026-06-10", 11, "11:12", "京东评价", "BS-300", "日常口碑", "有效", 185, "正向澄清", "洗发沐浴二合一压泵好用无残留"),
    PEAK_TRIGGER_EVENTS[4],  # SIG-024 Alert-05 (06-11)
    ("SIG-025", "Alert-05", "2026-06-11", 17, "17:42", "天猫问大家", "FW-80", "大促赠品争议", "有效", 310, "负向", "问大家追评反映拍下后订单页未显示加赠湿巾"),
    ("SIG-026", "-", "2026-06-11", 20, "20:05", "小红书", "FW-80", "日常口碑", "有效", 2080, "正向澄清", "618囤货清单科普赠品叠加机制"),
    PEAK_TRIGGER_EVENTS[2],  # SIG-027 Alert-03 (06-12)
    ("SIG-028", "Alert-03", "2026-06-12", 15, "15:35", "抖音", "BF-150", "价格对比讨论", "有效", 1420, "负向", "短视频评论区贴出不同时段下单截图对比差价"),
    ("SIG-029", "Alert-03", "2026-06-12", 16, "16:18", "抖音", "BF-150", "重复抓取", "剔除-重复", 220, "负向", "切片号重复搬运直播比价片段（9条重复已剔除）"),
    ("SIG-030", "-", "2026-06-13", 14, "14:10", "小红书", "NB-Pull", "水军灌水", "剔除-水军", 640, "负向", "同话术水军刷屏竞品拉踩贴（14条水军已剔除）"),
    PEAK_TRIGGER_EVENTS[0],  # SIG-031 Alert-01 (06-13 21:40 夜班)
    ("SIG-032", "Alert-01", "2026-06-13", 18, "18:25", "小红书", "NB-Pull", "皮肤红疹误会", "有效", 2960, "质疑对比", "KOC-002测评提及夏季透气与局部泛红讨论"),
    ("SIG-033", "Alert-01", "2026-06-13", 21, "21:15", "小红书", "NB-Pull", "皮肤红疹误会", "有效", 1310, "负向", "KOC-003发文晒宝宝红屁股截图求核实是否批次问题"),
    ("SIG-034", "-", "2026-06-14", 11, "11:30", "小红书", "NB-Pull", "皮肤红疹误会", "有效", 3480, "正向澄清", "儿科护理KOC科普夏季尿布疹与高温湿热诱因澄清误会"),
    PEAK_TRIGGER_EVENTS[1],  # SIG-035 Alert-02 (06-14 10:15 黑猫)
    ("SIG-036", "Alert-02", "2026-06-14", 13, "13:50", "黑猫投诉", "NB-Pull", "皮肤红疹误会", "有效", 45, "负向", "消费者附图申请皮肤不适就医凭证赔付及官方批次检测"),
    PEAK_TRIGGER_EVENTS[5],  # SIG-037 Alert-06 (06-14 11:10 京东)
    ("SIG-038", "Alert-06", "2026-06-14", 16, "16:25", "京东评价", "NB-DB01", "物流发错", "有效", 275, "负向", "买家反馈拍NB日用收到夜用NB+，影响宝宝白天穿戴"),
    PEAK_TRIGGER_EVENTS[3],  # SIG-039 Alert-04 (06-15 20:35 微博夜班)
    ("SIG-040", "Alert-04", "2026-06-15", 16, "16:40", "微博", "CS-200", "物流发错", "有效", 1270, "负向", "KOC晒出安全座椅遮阳篷卡扣不匹配图片质疑仓库分拣错误"),
    ("SIG-041", "Alert-04", "2026-06-15", 19, "19:12", "微博", "CS-200", "物流发错", "有效", 710, "质疑对比", "微博母婴号汇总618前置仓配件错发个案"),
    ("SIG-042", "-", "2026-06-15", 21, "21:05", "微博", "CS-200", "水军灌水", "剔除-水军", 310, "负向", "营销矩阵号蹭话题引流（15条水军已剔除）"),
    PEAK_TRIGGER_EVENTS[6],  # SIG-043 Alert-07 (06-16 22:10 抖音夜班)
    ("SIG-044", "Alert-07", "2026-06-16", 22, "22:45", "抖音", "FW-80", "大促赠品争议", "有效", 224, "负向", "消费者反映付款页面弹出赠品已领完但商品主图仍标注买赠"),
    ("SIG-045", "-", "2026-06-16", 15, "15:10", "天猫问大家", "BS-300", "日常口碑", "有效", 180, "正向澄清", "洗护套装礼盒防漏包装好评"),
    PEAK_TRIGGER_EVENTS[7],  # SIG-046 Alert-08 (06-17 17:30 天猫)
    ("SIG-047", "Alert-08", "2026-06-17", 17, "17:45", "京东评价", "BS-300", "价格对比讨论", "有效", 340, "中性质疑", "京东买家追评对比天猫百亿补贴凑单价差8元"),
    ("SIG-048", "Alert-08", "2026-06-17", 18, "18:20", "抖音", "BS-300", "价格对比讨论", "有效", 973, "中性质疑", "比价达人整理三平台洗护叠加券实付对比表"),
]

# ============================================================
# 4. 构造 6 核心 SKU × 30 天国内大促销售与售后损耗台账（CNY）
# ============================================================
SKU_ANOMALY_DELTAS = {
    ("2026-06-13", "NB-Pull"): dict(gmv_mult=1.08, ref_add=18640.0, ship_add=1620.0, cs_add=145),
    ("2026-06-14", "NB-Pull"): dict(gmv_mult=0.94, ref_add=24380.0, ship_add=2450.0, cs_add=198),
    ("2026-06-12", "BF-150"): dict(gmv_mult=1.12, ref_add=7420.0, ship_add=380.0, cs_add=84),
    ("2026-06-15", "CS-200"): dict(gmv_mult=1.05, ref_add=9860.0, ship_add=6480.0, cs_add=112),
    ("2026-06-14", "NB-DB01"): dict(gmv_mult=1.04, ref_add=5640.0, ship_add=3240.0, cs_add=76),
    ("2026-06-11", "FW-80"): dict(gmv_mult=1.18, ref_add=4120.0, ship_add=1480.0, cs_add=92),
    ("2026-06-16", "FW-80"): dict(gmv_mult=1.15, ref_add=4850.0, ship_add=1720.0, cs_add=88),
    ("2026-06-17", "BS-300"): dict(gmv_mult=1.10, ref_add=3290.0, ship_add=260.0, cs_add=54),
}

SKU_DAILY_ROWS = []
for s_idx, (sku, sname, ch, price, base_gmv, base_ord_note, base_ref, base_ship, base_cs) in enumerate(SKUS):
    for d_idx, dt in enumerate(DATES):
        period = "基线期" if d_idx < BASELINE_DAYS else "冲刺期"
        wave = ((d_idx * 5 + s_idx * 3) % 7) - 3
        if (dt, sku) in SKU_ANOMALY_DELTAS:
            dl = SKU_ANOMALY_DELTAS[(dt, sku)]
            gmv = round(base_gmv * dl["gmv_mult"], 2)
            orders = max(10, round(gmv / price))
            refund = round(base_ref + dl["ref_add"], 2)
            ship_cost = round(base_ship + dl["ship_add"], 2)
            cs_cnt = base_cs + dl["cs_add"]
        else:
            gmv_factor = 1.0 + wave * 0.02 + (0.14 if period == "冲刺期" else 0.0)
            gmv = round(base_gmv * gmv_factor, 2)
            orders = max(10, round(gmv / price))
            ref_wave = ((d_idx * 3 + s_idx * 2) % 5) - 2
            refund = round(base_ref * (1.0 + ref_wave * 0.04 + (0.05 if period == "冲刺期" else 0.0)), 2)
            ship_cost = round(base_ship * (1.0 + ref_wave * 0.03), 2)
            cs_cnt = max(4, base_cs + (ref_wave if period == "基线期" else ref_wave + 2))
        SKU_DAILY_ROWS.append(dict(
            date=dt, period=period, sku=sku, name=sname, channel=ch,
            gmv=gmv, orders=orders, refund=refund, cs=cs_cnt, ship_cost=ship_cost
        ))

# ============================================================
# 5. 程序化自下而上重算：基线参数、Z-Score、DoD、KOC联动、预警分级、CNY敞口
# ============================================================
def mean(xs):
    return sum(xs) / len(xs)


def stdev_s(xs):
    m = mean(xs)
    return math.sqrt(sum((x - m) ** 2 for x in xs) / (len(xs) - 1))


PLAT_STATS = {}
for plat in PLAT_NAMES:
    base = [r for r in DAILY_ROWS if r["platform"] == plat and r["period"] == "基线期"]
    assert len(base) == BASELINE_DAYS
    mu_tot = mean([r["net"] for r in base])
    sd_tot = stdev_s([r["net"] for r in base])
    mu_neg = mean([r["neg"] for r in base])
    sd_neg = stdev_s([r["neg"] for r in base])
    mu_ratio = mean([r["neg"] / r["net"] for r in base])
    mu_inter = mean([r["inter"] for r in base])
    PLAT_STATS[plat] = dict(
        floor=PLAT_FLOOR[plat], days=len(base),
        mu_tot=mu_tot, sd_tot=sd_tot,
        mu_neg=mu_neg, sd_neg=sd_neg,
        mu_ratio=mu_ratio, mu_inter=mu_inter,
    )

# 计算逐日指标（180行）
prev_neg = {}
for r in DAILY_ROWS:
    st = PLAT_STATS[r["platform"]]
    r["ratio"] = r["neg"] / r["net"]
    r["z_tot"] = (r["net"] - st["mu_tot"]) / st["sd_tot"]
    r["z_neg"] = (r["neg"] - st["mu_neg"]) / st["sd_neg"]
    if r["date"] == DATES[0]:
        r["dod"] = 0.0
    else:
        pn = prev_neg[r["platform"]]
        r["dod"] = (r["neg"] - pn) / pn if pn > 0 else 0.0
    prev_neg[r["platform"]] = r["neg"]
    r["ratio_diff"] = r["ratio"] - st["mu_ratio"]
    r["floor"] = st["floor"]

    hits = []
    if r["neg"] >= r["floor"]:
        if r["z_neg"] >= 2.0:
            hits.append("Z_Neg≥2")
        if r["z_tot"] >= 2.0:
            hits.append("Z_Total≥2")
        if r["dod"] >= 0.50:
            hits.append("环比≥50%")
        if r["ratio_diff"] >= 0.08:
            hits.append("负面率+8pp")
    r["triggered"] = len(hits) > 0
    r["hit_rules"] = " ".join(hits) if hits else "未触发"

    if not r["triggered"]:
        r["init_tier"] = "正常"
    elif r["z_neg"] >= 3.5 or (r["platform"] == "黑猫投诉" and r["neg"] >= 12 and r["z_neg"] >= 2.8):
        r["init_tier"] = "红"
    elif r["z_neg"] >= 2.8 or (r["z_tot"] >= 2.8 and r["ratio_diff"] >= 0.10):
        r["init_tier"] = "橙"
    else:
        r["init_tier"] = "黄"

# 跨平台蓝色共振扫描（30天 × 4议题）
RESONANCE_ROWS = []
for dt in DATES:
    for tp in TOPICS:
        matched = [r for r in DAILY_ROWS if r["date"] == dt and r["topic"] == tp]
        normal_matched = [r for r in matched if r["init_tier"] == "正常"]
        neg_sum = sum(r["neg"] for r in matched)
        is_blue = len(normal_matched) >= 2 and len(normal_matched) == len(matched) and neg_sum >= 20
        RESONANCE_ROWS.append(dict(
            date=dt, topic=tp,
            plat_cnt=len(matched), neg_sum=neg_sum, normal_cnt=len(normal_matched),
            is_blue=is_blue,
            plats="、".join(r["platform"] for r in matched) if matched else "无"
        ))

# 校验单平台异常精确=7，基线期=0，跨平台共振精确=1
single_anoms = [r for r in DAILY_ROWS if r["triggered"]]
base_anoms = [r for r in single_anoms if r["period"] == "基线期"]
blue_res = [x for x in RESONANCE_ROWS if x["is_blue"]]
assert len(base_anoms) == 0, f"基线期不应有异常: {base_anoms}"
assert len(single_anoms) == 7, f"单平台异常应为7个，实际{len(single_anoms)}: {[(r['date'], r['platform']) for r in single_anoms]}"
assert len(blue_res) == 1 and blue_res[0]["date"] == "2026-06-17" and blue_res[0]["topic"] == "价格对比讨论", f"共振异常校验失败: {blue_res}"

# 验证 D15 水军拦截 & D19 低基数拦截
d15_wb = next(r for r in DAILY_ROWS if r["date"] == "2026-06-02" and r["platform"] == "微博")
wb_st = PLAT_STATS["微博"]
d15_raw_z = (d15_wb["raw"] - wb_st["mu_tot"]) / wb_st["sd_tot"]
assert d15_raw_z >= 20.0 and not d15_wb["triggered"], "D15 微博噪声拦截校验失败"

d19_hm = next(r for r in DAILY_ROWS if r["date"] == "2026-06-06" and r["platform"] == "黑猫投诉")
assert d19_hm["dod"] >= 0.99 and d19_hm["neg"] == 4 and not d19_hm["triggered"], "D19 黑猫低基数拦截校验失败"

# KOC 有效判定 & 联动映射
KOC_PROCESSED = []
for kr in KOC_RECORDS:
    rid, dt, tm, plat, acc, lvl, fans, sku, tp, sent, lk, cm, fav, sh = kr
    inter = lk + cm + fav + sh
    valid = (fans >= 1000) and (sent in ("负面吐槽", "质疑对比"))
    KOC_PROCESSED.append(dict(
        id=rid, date=dt, time=tm, platform=plat, acc=acc, level=lvl, fans=fans,
        sku=sku, topic=tp, sentiment=sent, likes=lk, comments=cm, favs=fav, shares=sh,
        inter=inter, valid="是" if valid else "否"
    ))

# SKU 基线基准（D01~D23）
SKU_BASE_STATS = {}
for sku, sname, ch, price, *_ in SKUS:
    bs = [x for x in SKU_DAILY_ROWS if x["sku"] == sku and x["period"] == "基线期"]
    SKU_BASE_STATS[sku] = dict(
        name=sname, price=price,
        mu_gmv=mean([x["gmv"] for x in bs]),
        mu_ref=mean([x["refund"] for x in bs]),
        mu_ship=mean([x["ship_cost"] for x in bs]),
        mu_cs=mean([x["cs"] for x in bs]),
    )

# 8 个最终预警对象组装与升档/派单/CNY敞口计算
ALERT_META = [
    ("Alert-01", "2026-06-13", "小红书", "皮肤红疹误会", "NB-Pull", "品控质检组+医学客服专员+品牌公关总监", "高热红疹KOC群发误读，夜间15min电话叫醒+次日08:30复盘+附医学检测辟谣包"),
    ("Alert-02", "2026-06-14", "黑猫投诉", "皮肤红疹误会", "NB-Pull", "品牌公关总监+品控质检组+客服主管", "维权工单外溢14单，1h内逐单建档对接并同步出示第三方质检合格报告"),
    ("Alert-03", "2026-06-12", "抖音", "价格对比讨论", "BF-150", "客服运营主管+价格管控与渠道运营组+直播场控", "4h内排查达人专享机制价差并统一直播间保价答疑口径"),
    ("Alert-04", "2026-06-15", "微博", "物流发错", "CS-200", "夜间值班主管+供应链仓储组+客服专项组", "夜间建单冻结同批次出库，次日09:00前发布遮阳篷错发补寄与运费补贴方案"),
    ("Alert-05", "2026-06-11", "天猫问大家", "大促赠品争议", "FW-80", "电商运营活动专员+天猫客服组长", "12h内修正详情页加赠条件措辞并置顶「问大家」官方答疑"),
    ("Alert-06", "2026-06-14", "京东评价", "物流发错", "NB-DB01", "供应链仓储专员+京东客服组长", "12h内完成京东仓扫码复核与错发尺码无损换货短信触达"),
    ("Alert-07", "2026-06-16", "抖音", "大促赠品争议", "FW-80", "电商运营活动专员+抖音客服组长", "22:10夜班触发黄色预警，顺延至06-17 08:00-09:00早班首小时派单修订赠品库存弹窗"),
    ("Alert-08", "2026-06-17", "天猫问大家+京东评价", "价格对比讨论", "BS-300", "日常舆情分析师+价格管控专员", "24h内纳入618前夜早报观测，核对两平台叠加券机制暂不额外加急"),
]

TIER_UP = {"蓝": "黄", "黄": "橙", "橙": "红", "红": "红"}
SLA_MAP = {"红": "1小时内", "橙": "4小时内", "黄": "12小时内", "蓝": "24小时内闭环"}
TIER_ORDER = {"红": 0, "橙": 1, "黄": 2, "蓝": 3}

ALERTS = []
for aid, dt, plat, tp, sku, owner, action in ALERT_META:
    peak_ev = next(e for e in PEAK_TRIGGER_EVENTS if e[1] == aid)
    hour_val = peak_ev[3]
    time_str = peak_ev[4]
    shift = "夜班(20:00-08:00)" if (hour_val >= 20 or hour_val < 8) else "白班(08:00-20:00)"

    if "+" in plat:
        sub_plats = plat.split("+")
        rows_p = [r for r in DAILY_ROWS if r["date"] == dt and r["platform"] in sub_plats]
        net_tot = sum(r["net"] for r in rows_p)
        net_neg = sum(r["neg"] for r in rows_p)
        z_neg_val = max(r["z_neg"] for r in rows_p)
        dod_val = max(r["dod"] for r in rows_p)
        init_tier = "蓝"
        kocs = [k for k in KOC_PROCESSED if k["date"] == dt and k["platform"] in sub_plats and k["topic"] == tp and k["valid"] == "是"]
    else:
        row_p = next(r for r in DAILY_ROWS if r["date"] == dt and r["platform"] == plat)
        net_tot = row_p["net"]
        net_neg = row_p["neg"]
        z_neg_val = row_p["z_neg"]
        dod_val = row_p["dod"]
        init_tier = row_p["init_tier"]
        kocs = [k for k in KOC_PROCESSED if k["date"] == dt and k["platform"] == plat and k["topic"] == tp and k["valid"] == "是"]

    koc_cnt = len(kocs)
    koc_high = sum(1 for k in kocs if k["inter"] >= 5000)
    koc_max = max((k["inter"] for k in kocs), default=0)
    koc_upgrade = (koc_cnt >= 3) or (koc_high >= 1)
    final_tier = TIER_UP[init_tier] if koc_upgrade else init_tier

    # CNY 敞口计算
    s_row = next(x for x in SKU_DAILY_ROWS if x["date"] == dt and x["sku"] == sku)
    sb = SKU_BASE_STATS[sku]
    ref_inc = round(max(0.0, s_row["refund"] - sb["mu_ref"]), 2)
    ship_inc = round(max(0.0, s_row["ship_cost"] - sb["mu_ship"]), 2)
    cs_inc = round(max(0.0, s_row["cs"] - sb["mu_cs"]), 2)
    cs_cost = round(cs_inc * 8.0, 2)
    cny_total = round(ref_inc + ship_inc + cs_cost, 2)

    ALERTS.append(dict(
        aid=aid, date=dt, hour=hour_val, time_str=time_str, shift=shift,
        platform=plat, topic=tp, sku=sku,
        net_tot=net_tot, net_neg=net_neg, z_neg=round(z_neg_val, 2), dod=dod_val,
        init_tier=init_tier, koc_cnt=koc_cnt, koc_high=koc_high, koc_max=koc_max,
        koc_upgrade=koc_upgrade, final_tier=final_tier, sla=SLA_MAP[final_tier],
        owner=owner, action=action,
        sku_gmv=s_row["gmv"], sku_ref=s_row["refund"], ref_inc=ref_inc,
        sku_ship=s_row["ship_cost"], ship_inc=ship_inc, cs_inc=round(cs_inc, 2),
        cs_cost=cs_cost, cny_exposure=cny_total
    ))

# ============================================================
# 6. 样式与写表工具
# ============================================================
ALT_FILL = PatternFill("solid", fgColor="F5F7FA")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")
RED_FILL = PatternFill("solid", fgColor="FCE4D6")


def add_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, total_last=False):
    for c_idx, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=c_idx, value=h)
    style_header(ws, start_row, len(headers))
    for r_off, row in enumerate(rows, 1):
        rr = start_row + r_off
        is_last = total_last and (r_off == len(rows))
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=rr, column=c_idx, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            if is_last:
                cell.font = Font(bold=True)
                cell.fill = TOT_FILL
            elif r_off % 2 == 0:
                cell.fill = ALT_FILL
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


def write_simple_sheet(wb, name, title, headers, rows, widths, fmts=None, total_last=False):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    add_sheet_table(ws, 2, headers, rows, widths=widths, fmts=fmts, total_last=total_last)
    ws.freeze_panes = "A3"
    return ws


# ============================================================
# 7. 生成 5 份输入附件（attachments/）
# ============================================================
def generate_attachments():
    # --- 附件01_全平台舆情日度监测明细.xlsx ---
    wb1 = openpyxl.Workbook()
    wb1.remove(wb1.active)
    rows1 = [
        [r["date"], r["period"], r["platform"], r["raw"], r["dup"], r["bot"],
         r["pos"], r["neu"], r["neg"], r["inter"], r["sku"], r["topic"]]
        for r in DAILY_ROWS
    ]
    write_simple_sheet(
        wb1, "原始监测日度流水",
        "棉朵BloomBaby 2026 618大促前30天全平台舆情日度监测流水（2026-05-19 ~ 2026-06-17）",
        ["日期", "时段标记", "平台", "原始采集总声量", "重复抓取剔除数", "水军灌水剔除数",
         "有效正面声量", "有效中性声量", "有效负面声量", "互动总量(赞评藏转)", "主力关联SKU", "当日主导议题"],
        rows1, [12, 10, 12, 16, 15, 15, 13, 13, 13, 18, 12, 16],
        fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0", 10: "#,##0"}
    )
    rows1_2 = [[p[0], p[1], p[2], p[3], "每15分钟巡检" if p[0] in ("小红书","抖音","微博","黑猫投诉") else "每30分钟巡检", "24h自动抓取+昼夜分级值守"] for p in PLATFORMS]
    write_simple_sheet(
        wb1, "平台与采集口径",
        "国内6大监测平台属性与最低绝对负面门槛（SIG-01~03）",
        ["平台名称", "渠道属性", "最低负面绝对门槛(条)", "监控重点内容", "采集频次", "值守模式"],
        rows1_2, [14, 12, 20, 32, 16, 26]
    )
    wb1.save(os.path.join(ATT, "附件01_全平台舆情日度监测明细.xlsx"))

    # --- 附件02_高热与负面信号逐条明细.xlsx ---
    wb2 = openpyxl.Workbook()
    wb2.remove(wb2.active)
    rows2 = [
        [e[0], e[2], e[4], e[5], e[6], e[7], e[8], e[9], e[10], e[11]]
        for e in EVENT_SIGNALS
    ]
    write_simple_sheet(
        wb2, "重点监测事件信号明细",
        "30天高热负向、噪声拦截样本与24h触发时刻明细（共48条）",
        ["事件ID", "发布日期", "触发时间(24h)", "平台", "关联SKU", "议题分类",
         "清洗判定", "单条互动量", "情感极性", "事件内容与信号摘要"],
        rows2, [12, 12, 14, 12, 12, 16, 12, 12, 12, 58],
        fmts={8: "#,##0"}
    )
    write_simple_sheet(
        wb2, "时刻与清洗口径",
        "事件信号清洗标签与24h值守时段划分口径",
        ["口径项", "标准定义", "对应规则"],
        [
            ["清洗判定=有效", "经去重与反水军模型核验通过的真实消费声音，纳入日度净声量计算", "SIG-02"],
            ["清洗判定=剔除-水军", "同IP/话术模板号批量抽奖或拉踩刷屏（如06-02微博268条），严禁计入Z-Score", "SIG-02"],
            ["清洗判定=剔除-重复", "爬虫镜像重复抓取或转发搬运重复帖，净声量须先减除", "SIG-02"],
            ["白班/夜班判定", "白班=08:00~19:59，夜班=20:00~次日07:59；决定红/橙/黄预警夜间叫醒与顺延动作", "SIG-07"],
        ], [22, 74, 14]
    )
    wb2.save(os.path.join(ATT, "附件02_高热与负面信号逐条明细.xlsx"))

    # --- 附件03_KOC联动与达人监测明细.xlsx ---
    wb3 = openpyxl.Workbook()
    wb3.remove(wb3.active)
    rows3 = [
        [k["id"], k["date"], k["time"], k["platform"], k["acc"], k["level"], k["fans"],
         k["sku"], k["topic"], k["sentiment"], k["likes"], k["comments"], k["favs"], k["shares"]]
        for k in KOC_PROCESSED
    ]
    write_simple_sheet(
        wb3, "KOC监测内容明细",
        "618大促前30天KOC/KOL与素人发帖监测台账（共28条）",
        ["记录ID", "发布日期", "发布时间", "平台", "账号名称", "达人层级", "粉丝数",
         "关联SKU", "议题分类", "内容倾向", "点赞", "评论", "收藏", "转发"],
        rows3, [10, 12, 10, 12, 18, 14, 12, 12, 16, 12, 10, 10, 10, 10],
        fmts={7: "#,##0", 11: "#,##0", 12: "#,##0", 13: "#,##0", 14: "#,##0"}
    )
    write_simple_sheet(
        wb3, "KOC联动口径说明",
        "KOC有效联动认定与SIG-05升级条件",
        ["判定项", "定量门槛", "口径说明"],
        [
            ["有效KOC门槛", "粉丝数 ≥ 1,000（剔除<1,000粉素人与水军号）", "仅腰部KOC(1万-10万)与尾部KOC(1千-1万)计入联动计数"],
            ["有效内容倾向", "内容倾向 ∈ {负面吐槽, 质疑对比}", "正面测评与官方科普辟谣帖不计入升级触发"],
            ["联动升级条件", "同日同平台同议题有效KOC ≥ 3篇，或单篇总互动量 ≥ 5,000", "总互动量=点赞+评论+收藏+转发；满足任一条件触发SIG-05上调一档"],
        ], [20, 48, 56]
    )
    wb3.save(os.path.join(ATT, "附件03_KOC联动与达人监测明细.xlsx"))

    # --- 附件04_618大促销售与客诉损失台账.xlsx ---
    wb4 = openpyxl.Workbook()
    wb4.remove(wb4.active)
    rows4 = [
        [x["date"], x["period"], x["sku"], x["name"], x["channel"],
         x["gmv"], x["orders"], x["refund"], x["cs"], x["ship_cost"]]
        for x in SKU_DAILY_ROWS
    ]
    write_simple_sheet(
        wb4, "分SKU日度GMV与售后损耗",
        "618大促前30天国内核心SKU日度销售与售后成本流水（CNY人民币口径 · 180行）",
        ["日期", "时段标记", "SKU编码", "商品名称", "主销渠道", "日GMV(CNY)",
         "日订单数", "当日退款金额(CNY)", "当日客服进线数", "物流补发及赔付成本(CNY)"],
        rows4, [12, 10, 12, 20, 14, 14, 12, 18, 16, 22],
        fmts={6: "#,##0.00", 7: "#,##0", 8: "#,##0.00", 9: "#,##0", 10: "#,##0.00"}
    )
    rows4_2 = [
        [s[0], s[1], s[2], s[3], round(SKU_BASE_STATS[s[0]]["mu_gmv"], 2),
         round(SKU_BASE_STATS[s[0]]["mu_ref"], 2), round(SKU_BASE_STATS[s[0]]["mu_ship"], 2),
         round(SKU_BASE_STATS[s[0]]["mu_cs"], 2), 8.00]
        for s in SKUS
    ]
    write_simple_sheet(
        wb4, "SKU损益基准参数",
        "6个核心监控SKU客单价、基线日均损耗与客服单均人工口径（CNY）",
        ["SKU编码", "商品名称", "主销渠道", "客单价(CNY)", "基线日均GMV(CNY)",
         "基线日均退款(CNY)", "基线日均补发赔付(CNY)", "基线日均进线数", "超基线客服单均人工(CNY)"],
        rows4_2, [12, 20, 14, 14, 18, 18, 22, 16, 22],
        fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00", 9: "0.00"}
    )
    wb4.save(os.path.join(ATT, "附件04_618大促销售与客诉损失台账.xlsx"))

    # --- 附件05_舆情信号监控规则与预警派单标准.xlsx ---
    wb5 = openpyxl.Workbook()
    wb5.remove(wb5.active)
    rules5 = [
        ["SIG-01", "监测范围与基线窗口", "覆盖国内6大平台（小红书/抖音/微博/天猫问大家/京东评价/黑猫投诉）2026-05-19~2026-06-17共30天，全部采用CNY人民币单一口径。D01~D23（05-19~06-10）为静默基线期，用于计算各平台净总声量与有效负面的均值μ0及样本标准差σ0（Excel STDEV）；D24~D30为618冲刺重点监控期，全周期30天统一扫描。", "严禁混入跨境平台或外币口径"],
        ["SIG-02", "信号清洗与去重口径", "有效净总声量 = 原始采集总声量 - 重复抓取剔除数 - 水军灌水剔除数 = 有效正面 + 有效中性 + 有效负面。Z-Score、负面率与环比均严格基于清洗后净声量核算，不得直接使用含水军/重复抓取的原始总声量。", "防止营销刷屏或爬虫故障引发误报"],
        ["SIG-03", "突变异常识别双轨阈值", "满足以下任一条件且达到平台最低绝对负面门槛（小红书/抖音/微博/天猫问大家/京东评价 ≥ 15条；黑猫投诉 ≥ 5条）即判定为单平台突变异常：① Z_Neg ≥ 2.0；② Z_Total ≥ 2.0；③ 负面环比DoD ≥ +50.0%；④ 负面率较基线日均增幅 ≥ +8.0个百分点(pp)。", "未达绝对负面门槛时（如黑猫仅4条），即使环比+100%亦不报警"],
        ["SIG-04", "四级预警初始定档与共振", "单平台突变按从严顺序定档：① 红(一级)：Z_Neg≥3.5，或黑猫投诉有效负面≥12且Z_Neg≥2.8；② 橙(二级)：Z_Neg∈[2.8,3.5)，或Z_Total≥2.8且负面率增幅≥+10pp；③ 黄(三级)：满足SIG-03其余单平台异常。④ 蓝(四级/跨平台共振)：同一自然日同一风险议题（非日常口碑）在≥2个均未触发单平台预警的平台作为主导议题且同日该议题有效负面合计≥20条。", "红/橙/黄为单平台突变，蓝为跨平台弱信号共振"],
        ["SIG-05", "KOC联动加权升级规则", "同一自然日、同一平台、同一议题下，若有效负面/质疑KOC（粉丝≥1,000，非素人/水军）发帖 ≥ 3篇，或单篇有效KOC总互动量（赞+评+藏+转）≥ 5,000，则触发KOC联动升级：最终预警等级在初判基础上上调一档（蓝→黄、黄→橙、橙→红，红不再上调）。", "素人(<1000粉)与正面科普辟谣帖不计入联动"],
        ["SIG-06", "四大高频核心议题归口", "聚焦大促前四大核心议题：① 物流发错→供应链仓储组+客服专项组；② 皮肤红疹误会→品控质检组+医学客服专员+公关组（必附第三方检测辟谣包）；③ 大促赠品争议→电商运营活动组+平台客服组；④ 价格对比讨论→价格管控与渠道运营组+直播间场控组。", "精准直派对应业务处置口"],
        ["SIG-07", "24h分级预警派单与昼夜路由", "白班(08:00-19:59) / 夜班(20:00-次日07:59)按最晚/峰值触发时刻判定。红：1h响应（夜班触发15min电话叫醒机制+次晨08:30复盘）；橙：4h响应（夜班由值班主管即时建单冻结隐患，次日09:00前出方案）；黄：12h响应（夜班信号可顺延至次日早班08:00-09:00首小时派单核查）；蓝：24h内纳入早报闭环，不夜间叫醒。", "区分紧迫度，避免黄色信号无效夜呼"],
        ["SIG-08", "CNY风险敞口核算口径", "针对8个预警窗口对应的唯一(异常日期, 主关联SKU)，当日综合风险敞口(CNY) = 异常退款增量 MAX(0, 当日退款-基线日均退款) + 物流补发赔付增量 MAX(0, 当日赔付-基线日均赔付) + 超基线客服增效人工成本 MAX(0, 当日进线-基线日均进线)×8元/单。", "100%人民币口径，8个窗口日期×SKU零重叠"],
    ]
    write_simple_sheet(
        wb5, "监控规则总表SIG01_08",
        "品牌舆情信号监控规则、突变阈值与24h预警派单标准（SIG-01~08）",
        ["规则编号", "规则名称", "权威规则正文与公式口径", "边界与风控说明"],
        rules5, [12, 24, 78, 36]
    )
    plat_rows5 = [
        [p[0], p[1], p[2], "2.0 / 2.8 / 3.5", "+50.0%", "+8.0pp", "≥12条且Z_Neg≥2.8直红" if p[0] == "黑猫投诉" else "按标准Z_Neg/Z_Total分档"]
        for p in PLATFORMS
    ]
    write_simple_sheet(
        wb5, "平台阈值参数表",
        "6大国内监测平台最低绝对负面门槛与异常阈值速查",
        ["平台名称", "渠道属性", "最低负面绝对门槛(条)", "Z-Score黄/橙/红门槛", "负面环比DoD门槛", "负面率增幅门槛", "特殊升级条款"],
        plat_rows5, [14, 12, 20, 20, 16, 16, 30]
    )
    sla_rows5 = [
        ["红（一级）", "1小时内", "品牌公关总监 + 涉事核心业务负责人 + 客服主管", "24h危机值守组长15min电话叫醒 + 次晨08:30复盘", "立即隔离/下架隐患并出具官方声明与检测报告"],
        ["橙（二级）", "4小时内", "客服运营主管 + 对应议题业务组长", "夜间值班主管即时建单，次日09:00前出整改方案", "排查机制价差/错发批次并启动定向安抚"],
        ["黄（三级）", "12小时内", "对应议题业务专员 + 平台客服组长", "顺延至次日早班首小时(08:00-09:00)派发核查", "修正页面活动规则/换货话术并跟踪48h回落"],
        ["蓝（四级）", "24小时内闭环", "日常舆情分析师 + 对应渠道专员", "不触发夜间叫醒，纳入次日早报持续监测", "登记跨平台弱信号台账，关注是否持续扩大"],
    ]
    write_simple_sheet(
        wb5, "24h分级预警派单矩阵",
        "红/橙/黄/蓝四级预警 SLA 与昼夜值守派单路由矩阵（SIG-07）",
        ["预警等级", "响应SLA", "白班路由(08:00-19:59)", "夜班路由(20:00-07:59)", "标准闭环动作"],
        sla_rows5, [14, 14, 38, 42, 42]
    )
    ac_rows5 = [
        ["AC-01", "清洗净声量一致性", "180行净总声量=原始-重复-水军=正+中+负；D15微博268水军+26重复剔除后不误报", "交付物Sheet2"],
        ["AC-02", "基线参数与Z-Score可复算", "D01~D23(23天)采用AVERAGE/STDEV计算各平台均值与样本标准差，无数组公式断链", "交付物Sheet2"],
        ["AC-03", "突变识别与边界拦截", "精准识别7次单平台突变+1次跨平台蓝色共振；拦截D15水军与D19黑猫低基数误报", "交付物Sheet2/3"],
        ["AC-04", "KOC联动升级准确", "Alert-01(4篇/6840互动)橙升红、Alert-04(3篇)黄升橙；素人<1000粉不计入", "交付物Sheet4"],
        ["AC-05", "24h昼夜派单与CNY敞口", "3夜班(Alert-01/04/07)精准识别并差异化路由；8窗口CNY风险敞口零重叠公式直算", "交付物Sheet1/5"],
    ]
    write_simple_sheet(
        wb5, "交付验收标准AC",
        "交付台账审计验收标准 AC-01~AC-05",
        ["验收编号", "核验维度", "客观合格标准", "核验落点"],
        ac_rows5, [12, 24, 68, 18]
    )
    wb5.save(os.path.join(ATT, "附件05_舆情信号监控规则与预警派单标准.xlsx"))


# ============================================================
# 8. 生成含真实 Excel 公式的交付工作簿（deliverables/）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    S1 = "预警总览与派单台账"
    S2 = "全平台日度监控与突变核算"
    S3 = "跨平台共振与边界核验"
    S4 = "KOC联动与重点信号明细"
    S5 = "关联SKU销售与CNY敞口"
    S6 = "口径说明与规则索引"

    ws1 = wb.active
    ws1.title = S1
    ws2 = wb.create_sheet(S2)
    ws3 = wb.create_sheet(S3)
    ws4 = wb.create_sheet(S4)
    ws5 = wb.create_sheet(S5)
    ws6 = wb.create_sheet(S6)

    # --------------------------------------------------------
    # Sheet 2: 全平台日度监控与突变核算
    # --------------------------------------------------------
    write_title(ws2, "国内6大平台30天日度信号清洗、基线统计与突变异常检测（180行）", 22)
    ws2.cell(row=2, column=1, value="口径：基线参数表实时引用下方各平台D01~D23(前23天)连续区间，避免数组公式兼容风险；所有Z-Score/环比/异常判定均由Excel公式自动演算。")
    ws2.cell(row=3, column=1, value="一、分平台基线期（D01~D23：2026-05-19 ~ 2026-06-10）统计基准参数").font = Font(bold=True, size=11)

    s2_base_hdr = [
        "平台", "渠道属性", "最低负面门槛", "基线天数",
        "基线净总均值μ0", "基线净总标准差σ0", "基线负面均值μ_Neg", "基线负面标准差σ_Neg",
        "基线日均负面率", "基线日均互动量"
    ]
    # Data rows for each platform start at row 14 (each has 30 rows; baseline is first 23 rows)
    s2_base_rows = []
    for p_idx, (plat, ch, floor, _) in enumerate(PLATFORMS):
        ds = 14 + p_idx * 30
        db_end = ds + BASELINE_DAYS - 1  # ds+22
        de = ds + 29
        s2_base_rows.append([
            plat, ch, floor,
            f'=COUNTIFS($C${ds}:$C${de},A{5+p_idx},$B${ds}:$B${de},"基线期")',
            f"=AVERAGE(J{ds}:J{db_end})",
            f"=STDEV(J{ds}:J{db_end})",
            f"=AVERAGE(I{ds}:I{db_end})",
            f"=STDEV(I{ds}:I{db_end})",
            f"=AVERAGE(K{ds}:K{db_end})",
            f"=AVERAGE(L{ds}:L{db_end})",
        ])
    add_sheet_table(
        ws2, 4, s2_base_hdr, s2_base_rows,
        fmts={3: "#,##0", 4: "#,##0", 5: "0.00", 6: "0.00", 7: "0.00", 8: "0.00", 9: "0.0%", 10: "#,##0.0"}
    )

    ws2.cell(row=12, column=1, value="二、全平台30天日度信号清洗与突变检测明细（180行：按平台×日期连续排列）").font = Font(bold=True, size=11)
    s2_hdr = [
        "日期", "时段标记", "平台", "原始采集总声量", "重复抓取剔除", "水军灌水剔除",
        "有效正面", "有效中性", "有效负面", "有效净总声量", "净负面率", "互动总量",
        "当日主导议题", "主力SKU", "全量Z_Total", "负面Z_Neg", "负面环比DoD",
        "负面率变化pp", "最低负面门槛", "突变触发判定", "命中规则标签", "单平台初判等级"
    ]
    s2_rows = []
    for idx, r in enumerate(DAILY_ROWS):
        rw = 14 + idx
        s2_rows.append([
            r["date"], r["period"], r["platform"], r["raw"], r["dup"], r["bot"],
            r["pos"], r["neu"], r["neg"],
            f"=D{rw}-E{rw}-F{rw}",
            f"=IF(J{rw}>0,I{rw}/J{rw},0)",
            r["inter"], r["topic"], r["sku"],
            f"=(J{rw}-VLOOKUP(C{rw},$A$5:$J$10,5,FALSE))/VLOOKUP(C{rw},$A$5:$J$10,6,FALSE)",
            f"=(I{rw}-VLOOKUP(C{rw},$A$5:$J$10,7,FALSE))/VLOOKUP(C{rw},$A$5:$J$10,8,FALSE)",
            f'=IF(A{rw}="2026-05-19",0,IF(I{rw-1}>0,(I{rw}-I{rw-1})/I{rw-1},0))',
            f"=K{rw}-VLOOKUP(C{rw},$A$5:$J$10,9,FALSE)",
            f"=VLOOKUP(C{rw},$A$5:$J$10,3,FALSE)",
            f'=IF(AND(I{rw}>=S{rw},OR(P{rw}>=2,O{rw}>=2,Q{rw}>=0.5,R{rw}>=0.08)),"异常触发","正常")',
            f'=IF(T{rw}="正常","未触发",TRIM(IF(P{rw}>=2,"Z_Neg≥2 ","")&IF(O{rw}>=2,"Z_Total≥2 ","")&IF(Q{rw}>=0.5,"环比≥50% ","")&IF(R{rw}>=0.08,"负面率+8pp","")))',
            f'=IF(T{rw}="正常","正常",IF(OR(P{rw}>=3.5,AND(C{rw}="黑猫投诉",I{rw}>=12,P{rw}>=2.8)),"红",IF(OR(P{rw}>=2.8,AND(O{rw}>=2.8,R{rw}>=0.1)),"橙","黄")))',
        ])
    s2_rows.append([
        "合计", "30天×6平台", "全平台汇总",
        "=SUM(D14:D193)", "=SUM(E14:E193)", "=SUM(F14:F193)",
        "=SUM(G14:G193)", "=SUM(H14:H193)", "=SUM(I14:I193)",
        "=SUM(J14:J193)", "=I194/J194", "=SUM(L14:L193)",
        "4核心议题+口碑", "6核心SKU", "—", "—", "—", "—", "—",
        '=COUNTIF(T14:T193,"异常触发")&"次异常"', "—",
        '=COUNTIF(V14:V193,"红")&"红/"&COUNTIF(V14:V193,"橙")&"橙/"&COUNTIF(V14:V193,"黄")&"黄"'
    ])
    add_sheet_table(
        ws2, 13, s2_hdr, s2_rows,
        widths=[12, 10, 12, 15, 13, 13, 10, 10, 10, 13, 10, 12, 15, 11, 11, 11, 12, 12, 12, 12, 22, 14],
        fmts={4:"#,##0",5:"#,##0",6:"#,##0",7:"#,##0",8:"#,##0",9:"#,##0",10:"#,##0",11:"0.0%",12:"#,##0",15:"0.00",16:"0.00",17:"+0.0%;-0.0%;0.0%",18:"+0.0%;-0.0%;0.0%",19:"#,##0"},
        total_last=True
    )
    ws2.freeze_panes = "D14"

    # --------------------------------------------------------
    # Sheet 3: 跨平台共振与边界核验
    # --------------------------------------------------------
    write_title(ws3, "跨平台同议题蓝色共振扫描（120行）与噪声/低基数边界拦截审计", 8)
    ws3.cell(row=2, column=1, value="口径：同一自然日同一风险议题在 ≥2个均未触发高阶预警(正常)的平台上共振且合计有效负面 ≥20条，即触发蓝色预警（SIG-04）。")
    ws3.cell(row=3, column=1, value="一、30天 × 4核心议题 跨平台共振自动扫描表（120行 · rows 5..124）").font = Font(bold=True, size=11)
    s3_hdr = ["日期", "核心风险议题", "命中该议题平台数", "该议题有效负面合计", "未触发单平台预警数", "跨平台蓝色共振判定", "涉及平台明细", "业务说明"]
    s3_rows = []
    for idx, rr_data in enumerate(RESONANCE_ROWS):
        rw = 5 + idx
        note = "2026-06-17 天猫问大家(12)+京东评价(11)=23≥20，触发Alert-08蓝色共振" if rr_data["is_blue"] else ("单平台或不足共振条件" if rr_data["plat_cnt"] > 0 else "当日未见集中异常议题")
        s3_rows.append([
            rr_data["date"], rr_data["topic"],
            f"=COUNTIFS('{S2}'!$A$14:$A$193,A{rw},'{S2}'!$M$14:$M$193,B{rw})",
            f"=SUMIFS('{S2}'!$I$14:$I$193,'{S2}'!$A$14:$A$193,A{rw},'{S2}'!$M$14:$M$193,B{rw})",
            f"=COUNTIFS('{S2}'!$A$14:$A$193,A{rw},'{S2}'!$M$14:$M$193,B{rw},'{S2}'!$V$14:$V$193,\"正常\")",
            f'=IF(AND(E{rw}>=2,D{rw}>=20,C{rw}=E{rw}),"蓝(跨平台共振)","否")',
            rr_data["plats"], note
        ])
    add_sheet_table(ws3, 4, s3_hdr, s3_rows, fmts={3:"#,##0",4:"#,##0",5:"#,##0"})

    # 边界拦截表 rows 126..131
    ws3.cell(row=126, column=1, value="二、噪声清洗与低基数/夜班边界拦截核验清单（4项典型边界实算对照）").font = Font(bold=True, size=11)
    d15_idx = 14 + DAILY_ROWS.index(d15_wb)
    d19_idx = 14 + DAILY_ROWS.index(d19_hm)
    b_hdr = ["边界编号", "日期与平台", "边界场景", "未清洗/表面风险指标", "清洗/规则公式实算结果", "最终核验判定", "依据规则", "风控业务价值"]
    b_rows = [
        ["BND-01", "2026-06-02 · 微博(D15)", "水军灌水与重复抓取噪声陷阱",
         f"='{S2}'!D{d15_idx}&\"条(含水军\"&'{S2}'!F{d15_idx}&\"+重复\"&'{S2}'!E{d15_idx}&\")\"",
         f"=\"净总=\"&'{S2}'!J{d15_idx}&\" / Z_Total=\"&TEXT('{S2}'!O{d15_idx},\"0.00\")&\" / 负面=\"&'{S2}'!I{d15_idx}",
         f"='{S2}'!T{d15_idx}&\"（成功拦截虚假暴涨）\"", "SIG-02", "避免营销抽奖矩阵号灌水触发错误红色/橙色派单"],
        ["BND-02", "2026-06-06 · 黑猫投诉(D19)", "低基数小样本环比+100%陷阱",
         f"=\"环比DoD=\"&TEXT('{S2}'!Q{d19_idx},\"+0.0%\")&\" (2→4条)\"",
         f"=\"有效负面=\"&'{S2}'!I{d19_idx}&\" < 门槛\"&'{S2}'!S{d19_idx}&\" / Z_Neg=\"&TEXT('{S2}'!P{d19_idx},\"0.00\")",
         f"='{S2}'!T{d19_idx}&\"（受最低绝对门槛保护）\"", "SIG-03", "防止低基数日常波动（2增至4）浪费主管应急资源"],
        ["BND-03", "2026-06-12 · 抖音(D25)", "素人低粉发帖与正面KOC过滤",
         "同日3条相关达人/用户视频含1条负面吐槽",
         f"=\"有效负面KOC=\"&'{S4}'!E7&\"篇（680粉素人剔除）\"",
         f"='{S4}'!G7&\"（维持橙色不误升红）\"", "SIG-05", "仅粉丝≥1000且负向/质疑KOC计入联动，保证升级严肃性"],
        ["BND-04", "2026-06-16 · 抖音(D29)", "黄色预警夜班触发顺延路由",
         "22:10夜班时段触发黄色预警(Alert-07)",
         f"=\"班次=\"&'{S4}'!H54&\" · 等级=黄\"",
         "不触发夜间电话叫醒，顺延次日08:00-09:00早班首小时派单", "SIG-07", "仅红/橙触发夜间应急叫醒或建单，保障值守团队续航"],
    ]
    add_sheet_table(ws3, 127, b_hdr, b_rows, widths=[12, 22, 26, 26, 34, 24, 12, 40])
    ws3.freeze_panes = "A5"

    # --------------------------------------------------------
    # Sheet 4: KOC联动与重点信号明细
    # --------------------------------------------------------
    write_title(ws4, "KOC联动升级演算（SIG-05）与24h夜班/白班触发时刻定位", 16)
    ws4.cell(row=2, column=1, value="口径：有效KOC需满足粉丝数≥1,000且内容倾向为负面吐槽/质疑对比；同日同平台同议题有效KOC≥3篇或单篇总互动≥5,000则触发上调一档。")
    ws4.cell(row=3, column=1, value="一、8个预警窗口 KOC 联动自动检测汇总（rows 5..12）").font = Font(bold=True, size=11)

    s4_sum_hdr = ["预警编号", "触发日期", "监测平台", "核心议题", "有效负面KOC篇数", "高互动(≥5000)篇数", "是否KOC联动升级", "KOC联动判定说明"]
    s4_sum_rows = []
    for idx, al in enumerate(ALERTS):
        rw = 5 + idx
        if "+" in al["platform"]:
            p1, p2 = al["platform"].split("+")
            cnt_f = f'=COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,"{p1}",$I$17:$I$44,D{rw},$P$17:$P$44,"是")+COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,"{p2}",$I$17:$I$44,D{rw},$P$17:$P$44,"是")'
            hi_f = f'=COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,"{p1}",$I$17:$I$44,D{rw},$P$17:$P$44,"是",$O$17:$O$44,">=5000")+COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,"{p2}",$I$17:$I$44,D{rw},$P$17:$P$44,"是",$O$17:$O$44,">=5000")'
        else:
            cnt_f = f'=COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,C{rw},$I$17:$I$44,D{rw},$P$17:$P$44,"是")'
            hi_f = f'=COUNTIFS($B$17:$B$44,B{rw},$D$17:$D$44,C{rw},$I$17:$I$44,D{rw},$P$17:$P$44,"是",$O$17:$O$44,">=5000")'
        koc_note = "4篇有效KOC且KOC-001互动6840≥5000，初判橙→升红" if al["aid"] == "Alert-01" else (
            "3篇有效KOC集中吐槽错发配件，初判黄→升橙" if al["aid"] == "Alert-04" else (
            "仅1篇素人<1000粉+2篇正面测评，不升级" if al["aid"] == "Alert-03" else (
            "仅1篇有效KOC(1850<5000)+1篇素人，不升级" if al["aid"] == "Alert-07" else "无有效负面KOC聚集")))
        s4_sum_rows.append([
            al["aid"], al["date"], al["platform"], al["topic"],
            cnt_f, hi_f, f'=IF(OR(E{rw}>=3,F{rw}>=1),"是-上调一档","否")', koc_note
        ])
    add_sheet_table(ws4, 4, s4_sum_hdr, s4_sum_rows, fmts={5: "#,##0", 6: "#,##0"})

    ws4.cell(row=15, column=1, value="二、全周期30天 KOC/KOL 与素人发帖监测明细（28条 · rows 17..44）").font = Font(bold=True, size=11)
    s4_koc_hdr = [
        "记录ID", "发布日期", "发布时间", "平台", "账号名称", "达人层级", "粉丝数",
        "关联SKU", "议题分类", "内容倾向", "点赞", "评论", "收藏", "转发", "总互动量", "是否纳入有效联动"
    ]
    s4_koc_rows = []
    for idx, k in enumerate(KOC_PROCESSED):
        rw = 17 + idx
        s4_koc_rows.append([
            k["id"], k["date"], k["time"], k["platform"], k["acc"], k["level"], k["fans"],
            k["sku"], k["topic"], k["sentiment"], k["likes"], k["comments"], k["favs"], k["shares"],
            f"=SUM(K{rw}:N{rw})",
            f'=IF(AND(G{rw}>=1000,OR(J{rw}="负面吐槽",J{rw}="质疑对比")),"是","否")'
        ])
    add_sheet_table(
        ws4, 16, s4_koc_hdr, s4_koc_rows,
        fmts={7:"#,##0",11:"#,##0",12:"#,##0",13:"#,##0",14:"#,##0",15:"#,##0"}
    )

    ws4.cell(row=46, column=1, value="三、8个预警窗口峰值触发信号与24h值守班次判定（rows 48..55）").font = Font(bold=True, size=11)
    s4_pk_hdr = ["事件ID", "关联预警", "触发日期", "触发小时(24h)", "精确时刻", "平台", "议题分类", "值守班次判定", "峰值触发信号摘要"]
    s4_pk_rows = []
    for idx, al in enumerate(ALERTS):
        rw = 48 + idx
        ev = next(e for e in PEAK_TRIGGER_EVENTS if e[1] == al["aid"])
        s4_pk_rows.append([
            ev[0], ev[1], ev[2], ev[3], ev[4], ev[5], ev[7],
            f'=IF(OR(D{rw}>=20,D{rw}<8),"夜班(20:00-08:00)","白班(08:00-20:00)")',
            ev[11]
        ])
    add_sheet_table(
        ws4, 47, s4_pk_hdr, s4_pk_rows,
        widths=[11, 12, 12, 14, 12, 14, 15, 18, 46, 12, 10, 10, 10, 10, 12, 16],
        fmts={4: "0"}
    )
    ws4.freeze_panes = "A5"

    # --------------------------------------------------------
    # Sheet 5: 关联SKU销售与CNY敞口
    # --------------------------------------------------------
    write_title(ws5, "618大促前30天关联SKU销售（CNY）与8个预警窗口增量风险敞口核算", 11)
    ws5.cell(row=2, column=1, value="口径：风险敞口(CNY) = 异常退款增量 + 补发赔付增量 + 超基线客服进线增效人工(8元/单)；8个预警窗口对应8个唯一(日期,SKU)组合，零重叠。").font = Font(size=10)
    ws5.cell(row=3, column=1, value="一、6个核心SKU静默基线期（D01~D23）日均售后基准（公式引自下方180行明细）").font = Font(bold=True, size=11)

    s5_base_hdr = ["SKU编码", "商品名称", "客单价(CNY)", "基线日均GMV(CNY)", "基线日均退款(CNY)", "基线日均补发赔付(CNY)", "基线日均客服进线(单)"]
    s5_base_rows = []
    for s in SKUS:
        sku, sname, _, price, *_ = s
        s5_base_rows.append([
            sku, sname, price,
            f'=AVERAGEIFS($F$26:$F$205,$C$26:$C$205,A{5+SKUS.index(s)},$B$26:$B$205,"基线期")',
            f'=AVERAGEIFS($H$26:$H$205,$C$26:$C$205,A{5+SKUS.index(s)},$B$26:$B$205,"基线期")',
            f'=AVERAGEIFS($J$26:$J$205,$C$26:$C$205,A{5+SKUS.index(s)},$B$26:$B$205,"基线期")',
            f'=AVERAGEIFS($I$26:$I$205,$C$26:$C$205,A{5+SKUS.index(s)},$B$26:$B$205,"基线期")',
        ])
    add_sheet_table(ws5, 4, s5_base_hdr, s5_base_rows, fmts={3:"#,##0.00",4:"#,##0.00",5:"#,##0.00",6:"#,##0.00",7:"0.00"})

    ws5.cell(row=12, column=1, value="二、8个预警窗口当日关联SKU业务风险敞口测算（CNY人民币口径 · rows 14..21）").font = Font(bold=True, size=11)
    s5_exp_hdr = [
        "预警编号", "异常日期", "主关联SKU", "当日GMV(CNY)", "当日退款(CNY)", "异常退款增量(CNY)",
        "当日补发赔付(CNY)", "补发赔付增量(CNY)", "超基线进线增量(单)", "客服增效人工(CNY)", "综合风险敞口(CNY)"
    ]
    s5_exp_rows = []
    for idx, al in enumerate(ALERTS):
        rw = 14 + idx
        s5_exp_rows.append([
            al["aid"], al["date"], al["sku"],
            f"=SUMIFS($F$26:$F$205,$A$26:$A$205,B{rw},$C$26:$C$205,C{rw})",
            f"=SUMIFS($H$26:$H$205,$A$26:$A$205,B{rw},$C$26:$C$205,C{rw})",
            f"=ROUND(MAX(0,E{rw}-VLOOKUP(C{rw},$A$5:$G$10,5,FALSE)),2)",
            f"=SUMIFS($J$26:$J$205,$A$26:$A$205,B{rw},$C$26:$C$205,C{rw})",
            f"=ROUND(MAX(0,G{rw}-VLOOKUP(C{rw},$A$5:$G$10,6,FALSE)),2)",
            f"=ROUND(MAX(0,SUMIFS($I$26:$I$205,$A$26:$A$205,B{rw},$C$26:$C$205,C{rw})-VLOOKUP(C{rw},$A$5:$G$10,7,FALSE)),2)",
            f"=ROUND(I{rw}*8,2)",
            f"=ROUND(F{rw}+H{rw}+J{rw},2)",
        ])
    s5_exp_rows.append([
        "合计", "8窗口零重叠", "6核心SKU",
        "=SUM(D14:D21)", "=SUM(E14:E21)", "=SUM(F14:F21)",
        "=SUM(G14:G21)", "=SUM(H14:H21)", "=SUM(I14:I21)",
        "=SUM(J14:J21)", "=SUM(K14:K21)"
    ])
    add_sheet_table(
        ws5, 13, s5_exp_hdr, s5_exp_rows,
        fmts={4:"#,##0.00",5:"#,##0.00",6:"#,##0.00",7:"#,##0.00",8:"#,##0.00",9:"#,##0.00",10:"#,##0.00",11:"#,##0.00"},
        total_last=True
    )

    ws5.cell(row=24, column=1, value="三、618大促前30天分SKU日度销售与售后损耗流水（180行 · rows 26..205）").font = Font(bold=True, size=11)
    s5_det_hdr = ["日期", "时段标记", "SKU编码", "商品名称", "主销渠道", "日GMV(CNY)", "日订单数", "当日退款金额(CNY)", "当日客服进线数", "物流补发及赔付成本(CNY)"]
    s5_det_rows = [
        [x["date"], x["period"], x["sku"], x["name"], x["channel"], x["gmv"], x["orders"], x["refund"], x["cs"], x["ship_cost"]]
        for x in SKU_DAILY_ROWS
    ]
    add_sheet_table(
        ws5, 25, s5_det_hdr, s5_det_rows,
        widths=[12, 12, 14, 20, 14, 16, 16, 18, 18, 18, 20],
        fmts={6:"#,##0.00",7:"#,##0",8:"#,##0.00",9:"#,##0",10:"#,##0.00"}
    )
    ws5.freeze_panes = "A14"

    # --------------------------------------------------------
    # Sheet 1: 预警总览与派单台账
    # --------------------------------------------------------
    write_title(ws1, "棉朵BloomBaby 2026 618大促前30天品牌舆情信号监控与24h分级预警派单台账（CNY）", 18)
    ws1.cell(row=2, column=1, value="基准窗口：2026-05-19 ~ 2026-06-17（D01~D23基线 / D24~D30冲刺）｜全数字由Sheet2~Sheet5公式实时汇总，零硬编码。")
    ws1.cell(row=3, column=1, value="一、全周期舆情信号监测核心KPI汇总看板").font = Font(bold=True, size=11)

    kpi_hdr = ["指标模块", "核心指标", "实算数值/结论", "口径与数据血缘说明"]
    kpi_rows = [
        ["监测覆盖范围", "国内全平台与周期", "6平台 × 30天 (180行) · CNY", "小红书/抖音/微博/天猫问大家/京东评价/黑猫投诉；严格与跨境T4区隔"],
        ["信号清洗去重", "原始采集总声量", f"='{S2}'!D194", "包含去重前全部抓取声量"],
        ["信号清洗去重", "剔除重复与水军无效数", f"='{S2}'!E194+'{S2}'!F194", "含D15微博268条水军+26条重复抓取等全周期噪声"],
        ["信号清洗去重", "有效净总声量", f"='{S2}'!J194", "有效正面+中性+负面合计，用于Z-Score计算"],
        ["信号清洗去重", "有效净负面声量", f"='{S2}'!I194", "全周期清洗后有效负面累计"],
        ["信号清洗去重", "全周期综合净负面率", f"='{S2}'!K194", "有效净负面 ÷ 有效净总声量"],
        ["突变异常识别", "预警总次数（红/橙/黄/蓝）", '=COUNTA(A20:A27)&"次（"&COUNTIF(N20:N27,"红")&"红/"&COUNTIF(N20:N27,"橙")&"橙/"&COUNTIF(N20:N27,"黄")&"黄/"&COUNTIF(N20:N27,"蓝")&"蓝）"', "7次单平台Z-Score/环比突变 + 1次跨平台蓝色共振"],
        ["KOC联动与边界", "KOC联动升级数 / 边界拦截数", '=COUNTIF(M20:M27,"是-上调一档")&"次升档 / "&COUNTA(\''+S3+'\'!A128:A131)&"项边界核验"', "Alert-01橙→红、Alert-04黄→橙；拦截D15水军与D19低基数误报"],
        ["24h值守派单", "夜班时段(20:00-08:00)触发预警", '=COUNTIF(D20:D27,"夜班(20:00-08:00)")&"次（1红叫醒/1橙建单/1黄顺延）"', "Alert-01(21:40)、Alert-04(20:35)、Alert-07(22:10)"],
        ["CNY业务风险", "8个预警窗口综合风险敞口(CNY)", f"='{S5}'!K22", "异常退款增量+补发赔付增量+客服增效人工成本(CNY)"],
    ]
    add_sheet_table(ws1, 4, kpi_hdr, kpi_rows, fmts={3: "#,##0.00"})
    # Override non-float KPI number formats
    for rr_k in (6, 7, 8, 9):
        ws1.cell(row=rr_k, column=3).number_format = "#,##0"
    ws1.cell(row=10, column=3).number_format = "0.0%"
    ws1.cell(row=14, column=3).number_format = "#,##0.00"

    ws1.cell(row=18, column=1, value="二、8个分级预警与24h值守派单全队列（按 红→橙→黄→蓝 及触发时间排序 · rows 20..27）").font = Font(bold=True, size=11)
    q_hdr = [
        "预警编号", "触发日期", "峰值时刻", "值守班次", "监测平台", "核心议题", "关联SKU",
        "当日净总声量", "当日有效负面", "负面Z-Score", "负面环比DoD", "初判等级",
        "是否KOC联动升级", "最终预警等级", "响应SLA", "派单归口与负责人", "关联CNY风险敞口", "24h分派与闭环动作"
    ]
    q_rows = []
    for idx, al in enumerate(ALERTS):
        rw = 20 + idx
        pk_rw = 48 + idx
        if "+" in al["platform"]:
            p1, p2 = al["platform"].split("+")
            net_f = f"=SUMIFS('{S2}'!$J$14:$J$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p1}\")+SUMIFS('{S2}'!$J$14:$J$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p2}\")"
            neg_f = f"=SUMIFS('{S2}'!$I$14:$I$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p1}\")+SUMIFS('{S2}'!$I$14:$I$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p2}\")"
            z_f = f"=MAX(SUMIFS('{S2}'!$P$14:$P$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p1}\"),SUMIFS('{S2}'!$P$14:$P$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p2}\"))"
            dod_f = f"=MAX(SUMIFS('{S2}'!$Q$14:$Q$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p1}\"),SUMIFS('{S2}'!$Q$14:$Q$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,\"{p2}\"))"
            init_f = f'=IF(COUNTIFS(\'{S3}\'!$A$5:$A$124,B{rw},\'{S3}\'!$B$5:$B$124,F{rw},\'{S3}\'!$F$5:$F$124,"蓝(跨平台共振)")>=1,"蓝","正常")'
        else:
            net_f = f"=SUMIFS('{S2}'!$J$14:$J$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,E{rw})"
            neg_f = f"=SUMIFS('{S2}'!$I$14:$I$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,E{rw})"
            z_f = f"=SUMIFS('{S2}'!$P$14:$P$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,E{rw})"
            dod_f = f"=SUMIFS('{S2}'!$Q$14:$Q$193,'{S2}'!$A$14:$A$193,B{rw},'{S2}'!$C$14:$C$193,E{rw})"
            s2_row = 14 + next(i for i, r in enumerate(DAILY_ROWS) if r["date"] == al["date"] and r["platform"] == al["platform"])
            init_f = f"='{S2}'!V{s2_row}"

        koc_f = f"=INDEX('{S4}'!$G$5:$G$12,MATCH(A{rw},'{S4}'!$A$5:$A$12,0))"
        fin_f = f'=IF(M{rw}="是-上调一档",IF(L{rw}="橙","红",IF(L{rw}="黄","橙",IF(L{rw}="蓝","黄",L{rw}))),L{rw})'
        sla_f = f'=IF(N{rw}="红","1小时内",IF(N{rw}="橙","4小时内",IF(N{rw}="黄","12小时内","24小时内闭环")))'
        cny_f = f"=INDEX('{S5}'!$K$14:$K$21,MATCH(A{rw},'{S5}'!$A$14:$A$21,0))"
        q_rows.append([
            al["aid"], al["date"], f"='{S4}'!E{pk_rw}", f"='{S4}'!H{pk_rw}",
            al["platform"], al["topic"], al["sku"],
            net_f, neg_f, z_f, dod_f, init_f, koc_f, fin_f, sla_f,
            al["owner"], cny_f, al["action"]
        ])
    add_sheet_table(
        ws1, 19, q_hdr, q_rows,
        widths=[11, 12, 10, 18, 18, 15, 11, 12, 12, 11, 12, 10, 16, 12, 12, 32, 16, 46],
        fmts={8:"#,##0",9:"#,##0",10:"0.00",11:"+0.0%;-0.0%;0.0%",17:"#,##0.00"}
    )
    # Highlight Red alerts lightly
    for rr in (20, 21):
        ws1.cell(row=rr, column=14).fill = RED_FILL
        ws1.cell(row=rr, column=14).font = Font(bold=True, color="9C0006")
    ws1.freeze_panes = "B20"

    # --------------------------------------------------------
    # Sheet 6: 口径说明与规则索引
    # --------------------------------------------------------
    write_title(ws6, "监控口径、规则索引（SIG-01~08）与数据血缘审计说明", 4)
    s6_rows = [
        ["SIG-01 监测与基线", "2026-05-19 ~ 2026-06-17 共30天国内6大平台；前23天(D01~D23)为基线期，采用STDEV计算样本标准差σ0；CNY人民币单一口径", "附件01 / 附件05", "交付物Sheet2"],
        ["SIG-02 信号清洗", "有效净总声量 = 原始采集 - 重复抓取 - 水军灌水 = 正+中+负；拦截D15微博268水军+26重复误报", "附件01 / 附件02", "交付物Sheet2 / Sheet3"],
        ["SIG-03 突变双轨阈值", "有效负面 ≥ 平台门槛(15或5条) 且满足 Z_Neg≥2.0 / Z_Total≥2.0 / DoD≥+50% / 负面率+8pp 任一", "附件05", "交付物Sheet2 / Sheet3"],
        ["SIG-04 初判与蓝色共振", "单平台红(Z_Neg≥3.5或黑猫≥12&Z≥2.8)/橙(Z_Neg≥2.8)/黄；同日同议题≥2个正常平台共振且合计负面≥20→蓝", "附件05", "交付物Sheet2 / Sheet3"],
        ["SIG-05 KOC联动升级", "有效负面/质疑KOC(≥1000粉)同日同平台同议题≥3篇或单篇互动≥5000→预警上调一档(Alert-01橙升红、Alert-04黄升橙)", "附件03 / 附件05", "交付物Sheet4 / Sheet1"],
        ["SIG-06 四大核心议题", "物流发错 / 皮肤红疹误会(必附检测辟谣包) / 大促赠品争议 / 价格对比讨论，各自直派业务归口", "附件01 / 附件05", "交付物Sheet1"],
        ["SIG-07 24h昼夜路由", "白班08:00-19:59 / 夜班20:00-07:59；红1h(夜班15min叫醒) / 橙4h(夜间建单) / 黄12h(夜间顺延早班首小时) / 蓝24h", "附件02 / 附件05", "交付物Sheet4 / Sheet1"],
        ["SIG-08 CNY敞口核算", "风险敞口(CNY) = 异常退款增量 + 补发赔付增量 + 超基线客服进线×8元/单；8窗口对应唯一(日期,SKU)零重叠", "附件04 / 附件05", "交付物Sheet5 / Sheet1"],
    ]
    add_sheet_table(ws6, 2, ["规则模块", "权威公式与计算口径", "输入来源", "输出落点"], s6_rows, widths=[22, 76, 18, 22])
    ws6.freeze_panes = "A3"

    wb.save(os.path.join(DEL, "618大促前品牌舆情信号监控与分级预警台账.xlsx"))


# ============================================================
# 9. 输出 stats.json（严格由原始数据自下而上计算）
# ============================================================
def build_stats():
    total_raw = sum(r["raw"] for r in DAILY_ROWS)
    total_dup = sum(r["dup"] for r in DAILY_ROWS)
    total_bot = sum(r["bot"] for r in DAILY_ROWS)
    total_net = sum(r["net"] for r in DAILY_ROWS)
    total_neg = sum(r["neg"] for r in DAILY_ROWS)
    total_pos = sum(r["pos"] for r in DAILY_ROWS)
    total_neu = sum(r["neu"] for r in DAILY_ROWS)
    total_inter = sum(r["inter"] for r in DAILY_ROWS)

    tier_counts = {t: sum(1 for a in ALERTS if a["final_tier"] == t) for t in ["红", "橙", "黄", "蓝"]}
    assert tier_counts == {"红": 2, "橙": 2, "黄": 3, "蓝": 1}, f"预警分档分布不符合预期: {tier_counts}"
    total_cny = round(sum(a["cny_exposure"] for a in ALERTS), 2)
    total_ref_inc = round(sum(a["ref_inc"] for a in ALERTS), 2)
    total_ship_inc = round(sum(a["ship_inc"] for a in ALERTS), 2)
    total_cs_cost = round(sum(a["cs_cost"] for a in ALERTS), 2)

    stats = dict(
        tid=TID,
        scenario="棉朵BloomBaby 2026 618大促前30天国内全平台舆情信号监控、突变异常识别与24h分级预警派单",
        currency="CNY",
        window=f"{DATES[0]} ~ {DATES[-1]} (30天)",
        baseline_window=f"{DATES[0]} ~ {DATES[BASELINE_DAYS-1]} ({BASELINE_DAYS}天)",
        peak_window=f"{DATES[BASELINE_DAYS]} ~ {DATES[-1]} ({30-BASELINE_DAYS}天)",
        platforms=PLAT_NAMES,
        totals=dict(
            raw=total_raw,
            dup=total_dup,
            bot=total_bot,
            filtered_invalid=total_dup + total_bot,
            net=total_net,
            pos=total_pos,
            neu=total_neu,
            neg=total_neg,
            neg_ratio_pct=round(total_neg / total_net * 100, 2),
            inter=total_inter,
        ),
        platform_baselines={
            plat: dict(
                floor=st["floor"],
                mu_tot=round(st["mu_tot"], 2),
                sd_tot=round(st["sd_tot"], 2),
                mu_neg=round(st["mu_neg"], 2),
                sd_neg=round(st["sd_neg"], 2),
                mu_ratio_pct=round(st["mu_ratio"] * 100, 2),
            )
            for plat, st in PLAT_STATS.items()
        },
        boundary_checks=dict(
            d15_weibo=dict(
                date="2026-06-02",
                raw=d15_wb["raw"], dup=d15_wb["dup"], bot=d15_wb["bot"],
                net=d15_wb["net"], neg=d15_wb["neg"],
                raw_z_if_uncleaned=round(d15_raw_z, 2),
                net_z_total=round(d15_wb["z_tot"], 2),
                net_z_neg=round(d15_wb["z_neg"], 2),
                triggered=d15_wb["triggered"],
            ),
            d19_heimao=dict(
                date="2026-06-06",
                neg=d19_hm["neg"], floor=d19_hm["floor"],
                dod_pct=round(d19_hm["dod"] * 100, 1),
                z_neg=round(d19_hm["z_neg"], 2),
                triggered=d19_hm["triggered"],
            ),
        ),
        koc_summary=dict(
            total_koc_rows=len(KOC_PROCESSED),
            valid_neg_koc_rows=sum(1 for k in KOC_PROCESSED if k["valid"] == "是"),
            upgraded_alerts=[a["aid"] for a in ALERTS if a["koc_upgrade"]],
        ),
        alerts_summary=dict(
            total_alerts=len(ALERTS),
            single_platform_alerts=len(single_anoms),
            cross_platform_resonance=len(blue_res),
            tier_counts=tier_counts,
            night_shift_alerts=[a["aid"] for a in ALERTS if "夜班" in a["shift"]],
            day_shift_alerts=[a["aid"] for a in ALERTS if "白班" in a["shift"]],
        ),
        cny_exposure_summary=dict(
            total_exposure_cny=total_cny,
            total_refund_inc_cny=total_ref_inc,
            total_ship_inc_cny=total_ship_inc,
            total_cs_cost_cny=total_cs_cost,
        ),
        alerts=ALERTS,
        sku_baselines={
            sku: dict(
                name=v["name"], price=v["price"],
                mu_gmv=round(v["mu_gmv"], 2),
                mu_ref=round(v["mu_ref"], 2),
                mu_ship=round(v["mu_ship"], 2),
                mu_cs=round(v["mu_cs"], 2),
            )
            for sku, v in SKU_BASE_STATS.items()
        },
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, "stats.json")
    with open(sp, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write("\n")
    print("generated attachments=5 deliverables=1 stats=", sp)
    print("totals:", json.dumps(stats["totals"], ensure_ascii=False))
    print("baselines:", json.dumps(stats["platform_baselines"], ensure_ascii=False))
    print("boundary:", json.dumps(stats["boundary_checks"], ensure_ascii=False))
    print("alerts_summary:", json.dumps(stats["alerts_summary"], ensure_ascii=False))
    print("cny_exposure_summary:", json.dumps(stats["cny_exposure_summary"], ensure_ascii=False))
    for a in ALERTS:
        print(
            a["aid"], a["date"], a["time_str"], a["shift"][:2], a["platform"],
            a["topic"], a["sku"], f"net={a['net_tot']}", f"neg={a['net_neg']}",
            f"Z={a['z_neg']}", f"DoD={a['dod']*100:.1f}%",
            f"init={a['init_tier']}", f"KOC={a['koc_cnt']}/up={a['koc_upgrade']}",
            f"final={a['final_tier']}", f"CNY={a['cny_exposure']}"
        )


if __name__ == "__main__":
    main()
