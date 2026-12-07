#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037531723976502 婴童出行系列新品上市整合传播方案。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, getcontext
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel, from_excel

getcontext().prec = 28
HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037531723976502"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PLAN_DATE = date(2026, 3, 20)
LAUNCH_DATE = date(2026, 5, 6)
PREHEAT_START, PREHEAT_END = date(2026, 4, 20), date(2026, 5, 5)
BURST_START, BURST_END = date(2026, 5, 6), date(2026, 5, 19)
TAIL_START, TAIL_END = date(2026, 5, 20), date(2026, 6, 8)
MEDIA_BUDGET = Decimal("4800000.00")
RISK_RESERVE_TOTAL = Decimal("600000.00")
TOTAL_SCHEME_BUDGET = MEDIA_BUDGET + RISK_RESERVE_TOTAL
REACH_TARGET = 24000000
GMV_TARGET = Decimal("8800000.00")
NEW_ORDER_TARGET = Decimal("15000")
ENGAGEMENT_TARGET = Decimal("800000")
ADAPT_THRESHOLD = Decimal("70.00")
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q0(x): return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q4(x): return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

PHASES = {
    "预热": (PREHEAT_START, PREHEAT_END),
    "上市爆发": (BURST_START, BURST_END),
    "延续转化": (TAIL_START, TAIL_END),
}
SEGMENTS = [
    ("S1", "0-1岁新手父母", 15800000, Decimal("42")),
    ("S2", "1-3岁学步家庭", 18600000, Decimal("32")),
    ("S3", "3-6岁亲子家庭", 12400000, Decimal("16")),
    ("S4", "祖辈协同照护者", 9200000, Decimal("10")),
]

# 渠道输入。coverage 为四个人群层覆盖率；初始提案预算是返工前输入，不是最终方案。
CHANNEL_INPUT = [
    dict(id="C01", name="小红书内容种草", coverage=[86, 78, 55, 28], brand=88, content=90, conversion=74, penalty=0, redline="否", cap=Decimal("1150000.00"), role="心智种草阵地", tier="达标主投", owner="内容运营", cpm=Decimal("85"), inventory=12000000, unique_factor=Decimal("0.72"), conv_rate=Decimal("0.0005"), aov=Decimal("289"), new_share=Decimal("0.78"), engagement_rate=Decimal("0.035"), min_reach=600000, roi_floor=Decimal("1.20"), initial_budget=Decimal("700000.00")),
    dict(id="C02", name="抖音短视频直播", coverage=[78, 86, 70, 48], brand=84, content=82, conversion=88, penalty=0, redline="否", cap=Decimal("1200000.00"), role="爆发转化阵地", tier="达标主投", owner="媒体投放", cpm=Decimal("72"), inventory=15000000, unique_factor=Decimal("0.78"), conv_rate=Decimal("0.0006"), aov=Decimal("319"), new_share=Decimal("0.72"), engagement_rate=Decimal("0.028"), min_reach=1200000, roi_floor=Decimal("1.60"), initial_budget=Decimal("780000.00")),
    dict(id="C03", name="天猫品牌旗舰场", coverage=[80, 76, 64, 30], brand=80, content=74, conversion=90, penalty=0, redline="否", cap=Decimal("800000.00"), role="货架承接阵地", tier="达标主投", owner="电商运营", cpm=Decimal("110"), inventory=8000000, unique_factor=Decimal("0.86"), conv_rate=Decimal("0.0011"), aov=Decimal("339"), new_share=Decimal("0.58"), engagement_rate=Decimal("0.012"), min_reach=500000, roi_floor=Decimal("1.90"), initial_budget=Decimal("600000.00")),
    dict(id="C04", name="京东母婴频道", coverage=[72, 78, 62, 34], brand=78, content=72, conversion=86, penalty=0, redline="否", cap=Decimal("650000.00"), role="货架补量阵地", tier="达标辅投", owner="电商运营", cpm=Decimal("105"), inventory=7000000, unique_factor=Decimal("0.84"), conv_rate=Decimal("0.0010"), aov=Decimal("329"), new_share=Decimal("0.55"), engagement_rate=Decimal("0.010"), min_reach=400000, roi_floor=Decimal("1.80"), initial_budget=Decimal("650000.00")),
    dict(id="C05", name="微信私域社群", coverage=[76, 72, 60, 52], brand=82, content=78, conversion=90, penalty=0, redline="否", cap=Decimal("450000.00"), role="私域沉淀阵地", tier="达标主投", owner="CRM经理", cpm=Decimal("300"), inventory=1600000, unique_factor=Decimal("0.95"), conv_rate=Decimal("0.0040"), aov=Decimal("359"), new_share=Decimal("0.25"), engagement_rate=Decimal("0.060"), min_reach=100000, roi_floor=Decimal("1.70"), initial_budget=Decimal("350000.00")),
    dict(id="C06", name="线下母婴连锁快闪", coverage=[68, 76, 70, 60], brand=82, content=78, conversion=76, penalty=2, redline="否", cap=Decimal("550000.00"), role="线下体验阵地", tier="达标辅投", owner="整合营销总监", cpm=Decimal("160"), inventory=4000000, unique_factor=Decimal("0.88"), conv_rate=Decimal("0.0010"), aov=Decimal("379"), new_share=Decimal("0.60"), engagement_rate=Decimal("0.040"), min_reach=250000, roi_floor=Decimal("1.10"), initial_budget=Decimal("800000.00")),
    dict(id="C07", name="电梯媒体社区框架", coverage=[62, 68, 66, 58], brand=82, content=76, conversion=62, penalty=3, redline="否", cap=Decimal("450000.00"), role="社区心智阵地", tier="达标辅投", owner="媒体投放", cpm=Decimal("62"), inventory=8000000, unique_factor=Decimal("0.70"), conv_rate=Decimal("0.0002"), aov=Decimal("299"), new_share=Decimal("0.65"), engagement_rate=Decimal("0.005"), min_reach=1000000, roi_floor=Decimal("0.60"), initial_budget=Decimal("700000.00")),
    dict(id="C08", name="亲子垂媒内容合作", coverage=[74, 72, 50, 42], brand=72, content=64, conversion=66, penalty=0, redline="是", cap=Decimal("250000.00"), role="垂媒测试阵地", tier="达标辅投", owner="品牌传播策略经理", cpm=Decimal("120"), inventory=1500000, unique_factor=Decimal("0.75"), conv_rate=Decimal("0.0004"), aov=Decimal("289"), new_share=Decimal("0.70"), engagement_rate=Decimal("0.020"), min_reach=150000, roi_floor=Decimal("1.00"), initial_budget=Decimal("250000.00")),
]

# ---------- deterministic computation: audience, adaptation and budget ----------
for ch in CHANNEL_INPUT:
    weighted = sum(weight * D(cov) for (_, _, _, weight), cov in zip(SEGMENTS, ch["coverage"]))
    ch["audience_match"] = q2(weighted / D(100))
    ch["adaptation_score"] = q2(D(ch["brand"]) * D("0.35") + D(ch["content"]) * D("0.30") + D(ch["conversion"]) * D("0.35") - D(ch["penalty"]))
    ch["eligible"] = 1 if ch["adaptation_score"] >= ADAPT_THRESHOLD and ch["redline"] == "否" else 0
    ch["allocation_score"] = q6(ch["adaptation_score"] * ch["audience_match"] / D(100)) if ch["eligible"] else Decimal("0")

ELIGIBLE = [c for c in CHANNEL_INPUT if c["eligible"] == 1]
EXCLUDED = [c for c in CHANNEL_INPUT if c["eligible"] == 0]
SCORE_SUM = sum((c["allocation_score"] for c in ELIGIBLE), Decimal("0"))
assert len(CHANNEL_INPUT) == 8 and len(ELIGIBLE) == 7 and len(EXCLUDED) == 1
assert EXCLUDED[0]["id"] == "C08"
assert sum((s[3] for s in SEGMENTS), Decimal("0")) == Decimal("100")

for ch in CHANNEL_INPUT:
    ch["weighted_initial"] = (MEDIA_BUDGET * ch["allocation_score"] / SCORE_SUM) if ch["eligible"] else Decimal("0")
    ch["overflow0"] = max(ch["weighted_initial"] - ch["cap"], Decimal("0")) if ch["eligible"] else Decimal("0")
    if not ch["eligible"]:
        ch["cap_status0"] = "剔除"
    elif ch["weighted_initial"] > ch["cap"]:
        ch["cap_status0"] = "触顶"
    elif ch["weighted_initial"] == ch["cap"]:
        ch["cap_status0"] = "恰压线"
    else:
        ch["cap_status0"] = "未触顶"
    ch["base_after_cap"] = min(ch["weighted_initial"], ch["cap"]) if ch["eligible"] else Decimal("0")

EXCESS0 = sum((c["overflow0"] for c in CHANNEL_INPUT), Decimal("0"))
UNCAPPED_SCORE0 = sum((c["allocation_score"] for c in CHANNEL_INPUT if c["cap_status0"] == "未触顶"), Decimal("0"))
for ch in CHANNEL_INPUT:
    ch["redist1"] = (EXCESS0 * ch["allocation_score"] / UNCAPPED_SCORE0) if ch["cap_status0"] == "未触顶" else Decimal("0")
    ch["round1_budget"] = ch["base_after_cap"] + ch["redist1"]
    ch["overflow1"] = max(ch["round1_budget"] - ch["cap"], Decimal("0")) if ch["cap_status0"] == "未触顶" else Decimal("0")
    if not ch["eligible"]:
        ch["cap_status1"] = "剔除"
    elif ch["overflow1"] > 0:
        ch["cap_status1"] = "二次触顶"
    else:
        ch["cap_status1"] = "可容纳"
    ch["base_after_cap2"] = ch["cap"] if ch["cap_status1"] == "二次触顶" else ch["round1_budget"]

EXCESS1 = sum((c["overflow1"] for c in CHANNEL_INPUT), Decimal("0"))
REMAIN_SCORE1 = sum((c["allocation_score"] for c in CHANNEL_INPUT if c["cap_status0"] == "未触顶" and c["cap_status1"] == "可容纳"), Decimal("0"))
for ch in CHANNEL_INPUT:
    ch["redist2"] = (EXCESS1 * ch["allocation_score"] / REMAIN_SCORE1) if EXCESS1 and ch["cap_status0"] == "未触顶" and ch["cap_status1"] == "可容纳" else Decimal("0")
    ch["pre_final_budget"] = ch["base_after_cap2"] + ch["redist2"]
    ch["final_budget"] = money(ch["pre_final_budget"])
    ch["budget_share"] = ch["final_budget"] / MEDIA_BUDGET
    ch["cap_utilization"] = ch["final_budget"] / ch["cap"] if ch["cap"] else Decimal("0")
    ch["cap_check"] = "通过" if ch["final_budget"] <= ch["cap"] else "超限"

ALLOCATED_TOTAL = sum((c["final_budget"] for c in CHANNEL_INPUT), Decimal("0.00"))
BUDGET_DIFF = money(ALLOCATED_TOTAL - MEDIA_BUDGET)
INITIAL_SUBMITTED_TOTAL = sum((c["initial_budget"] for c in CHANNEL_INPUT), Decimal("0.00"))
INITIAL_ELIGIBLE_TOTAL = sum((c["initial_budget"] for c in CHANNEL_INPUT if c["eligible"]), Decimal("0.00"))
INITIAL_INELIGIBLE_TOTAL = INITIAL_SUBMITTED_TOTAL - INITIAL_ELIGIBLE_TOTAL
INITIAL_TOTAL_GAP = money(INITIAL_SUBMITTED_TOTAL - MEDIA_BUDGET)
INITIAL_ELIGIBLE_GAP = money(INITIAL_ELIGIBLE_TOTAL - MEDIA_BUDGET)
CAP_HIT0_COUNT = sum(1 for c in CHANNEL_INPUT if c["cap_status0"] == "触顶")
CAP_HIT1_COUNT = sum(1 for c in CHANNEL_INPUT if c["cap_status1"] == "二次触顶")
AT_CAP_FINAL_COUNT = sum(1 for c in CHANNEL_INPUT if c["eligible"] and c["final_budget"] == c["cap"])
assert BUDGET_DIFF == Decimal("0.00")
assert CAP_HIT0_COUNT == 4 and CAP_HIT1_COUNT == 1 and AT_CAP_FINAL_COUNT == 5

# KPI computation. inventory is a hard capacity constraint, not a silent cap: over-inventory plans are invalid.
def calc_kpi(ch, budget):
    if budget <= 0 or not ch["eligible"]:
        return dict(gross_reach=Decimal(0), target_reach=Decimal(0), unique_reach=Decimal(0), orders=Decimal("0.00"), gmv=Decimal("0.00"), roi=Decimal("0"), new_orders=Decimal("0.00"), engagements=Decimal("0.00"), capacity_utilization=Decimal("0"), inventory_violation=0)
    gross = q0(budget / ch["cpm"] * D(1000))
    target = q0(gross * ch["audience_match"] / D(100))
    unique = q0(target * ch["unique_factor"])
    orders = q2(target * ch["conv_rate"])
    gmv = money(orders * ch["aov"])
    roi = q4(gmv / budget)
    new_orders = q2(orders * ch["new_share"])
    engagements = q2(target * ch["engagement_rate"])
    caputil = gross / D(ch["inventory"])
    return dict(gross_reach=gross, target_reach=target, unique_reach=unique, orders=orders, gmv=gmv, roi=roi, new_orders=new_orders, engagements=engagements, capacity_utilization=caputil, inventory_violation=1 if gross > D(ch["inventory"]) else 0)

for ch in CHANNEL_INPUT:
    ch["final_kpi"] = calc_kpi(ch, ch["final_budget"])
    ch["initial_kpi"] = calc_kpi(ch, ch["initial_budget"])
    ch["reach_pass"] = 1 if ch["eligible"] and ch["final_kpi"]["target_reach"] >= D(ch["min_reach"]) else 0
    ch["roi_pass"] = 1 if ch["eligible"] and ch["final_kpi"]["roi"] >= ch["roi_floor"] else 0
    if not ch["eligible"]:
        ch["kpi_status"] = "适配剔除"
    elif ch["reach_pass"] and ch["roi_pass"]:
        ch["kpi_status"] = ch["tier"]
    else:
        ch["kpi_status"] = "降级观察"
    ch["initial_cap_violation"] = 1 if ch["initial_budget"] > ch["cap"] else 0
    ch["initial_inventory_violation"] = ch["initial_kpi"]["inventory_violation"]

KPI_KEYS = ["gross_reach", "target_reach", "unique_reach", "orders", "gmv", "new_orders", "engagements"]
FINAL_TOTALS = {k: sum((c["final_kpi"][k] for c in CHANNEL_INPUT), Decimal(0)) for k in KPI_KEYS}
INITIAL_TOTALS = {k: sum((c["initial_kpi"][k] for c in CHANNEL_INPUT), Decimal(0)) for k in KPI_KEYS}
FINAL_ROI = q4(FINAL_TOTALS["gmv"] / MEDIA_BUDGET)
INITIAL_CAP_VIOLATIONS = sum(c["initial_cap_violation"] for c in CHANNEL_INPUT)
INITIAL_INVENTORY_VIOLATIONS = sum(c["initial_inventory_violation"] for c in CHANNEL_INPUT)
FINAL_INVENTORY_VIOLATIONS = sum(c["final_kpi"]["inventory_violation"] for c in CHANNEL_INPUT)
KPI_STATUS_CNT = Counter(c["kpi_status"] for c in CHANNEL_INPUT)
assert FINAL_INVENTORY_VIOLATIONS == 0
assert INITIAL_CAP_VIOLATIONS == 2 and INITIAL_INVENTORY_VIOLATIONS == 2
assert KPI_STATUS_CNT == Counter({"达标主投": 4, "达标辅投": 3, "适配剔除": 1})

OBJECTIVES = [
    dict(id="K1", level="L0业务结果", name="唯一目标受众触达", target=D(REACH_TARGET), unit="人", initial=INITIAL_TOTALS["unique_reach"], final=FINAL_TOTALS["unique_reach"], action="保留社区心智与内容种草组合，校验跨渠道唯一系数"),
    dict(id="K2", level="L0业务结果", name="归因GMV", target=GMV_TARGET, unit="元", initial=INITIAL_TOTALS["gmv"], final=FINAL_TOTALS["gmv"], action="削减低效溢出提案并向高ROI货架与直播阵地再分配"),
    dict(id="K3", level="L1转化结果", name="新客订单", target=NEW_ORDER_TARGET, unit="单", initial=INITIAL_TOTALS["new_orders"], final=FINAL_TOTALS["new_orders"], action="提高抖音、天猫和新客占比高的人群包权重"),
    dict(id="K4", level="L1互动资产", name="有效互动量", target=ENGAGEMENT_TARGET, unit="次", initial=INITIAL_TOTALS["engagements"], final=FINAL_TOTALS["engagements"], action="补排测评、直播切片和私域回访互动内容"),
]
for o in OBJECTIVES:
    o["initial_gap"] = o["initial"] - o["target"]
    o["final_gap"] = o["final"] - o["target"]
    o["initial_attain"] = o["initial"] / o["target"]
    o["final_attain"] = o["final"] / o["target"]
    o["initial_status"] = "闭合" if o["initial"] >= o["target"] else "未闭合返工"
    o["final_status"] = "闭合" if o["final"] >= o["target"] else "未闭合返工"
INITIAL_KPI_FAIL = sum(1 for o in OBJECTIVES if o["initial_status"] != "闭合")
FINAL_KPI_PASS = sum(1 for o in OBJECTIVES if o["final_status"] == "闭合")
assert INITIAL_KPI_FAIL == 3 and FINAL_KPI_PASS == 4
assert [o["id"] for o in OBJECTIVES if o["initial_status"] != "闭合"] == ["K2", "K3", "K4"]

# ---------- content calendar ----------
# item, phase, channel, planned date, type, theme, segment, priority, owner, disposition, final date, merge target, note
CONTENT_ROWS = [
    ("I01", "预热", "小红书内容种草", "2026-04-20", "常规内容", "出行打包清单", "S2", 1, "内容运营", "原排期保留", None, "", "无冲突"),
    ("I02", "预热", "抖音短视频直播", "2026-04-22", "常规内容", "安全材质短视频", "S1", 1, "媒体投放", "原排期保留", None, "", "无冲突"),
    ("I03", "预热", "小红书内容种草", "2026-04-22", "常规内容", "亲子轻装攻略", "S2", 2, "内容运营", "原排期保留", None, "", "无冲突"),
    ("I04", "预热", "线下母婴连锁快闪", "2026-04-24", "线下活动", "商场体验日", "S4", 1, "整合营销总监", "改期", "2026-04-25", "", "周五线下活动改到周六"),
    ("I05", "预热", "电梯媒体社区框架", "2026-04-27", "常规内容", "社区框架上刊", "S4", 2, "媒体投放", "原排期保留", None, "", "无冲突"),
    ("I06", "预热", "天猫品牌旗舰场", "2026-04-29", "常规内容", "新品预约页", "S1", 1, "电商运营", "原排期保留", None, "", "无冲突"),
    ("I07", "预热", "抖音短视频直播", "2026-05-01", "主视觉", "五一出行场景大片", "S2", 1, "品牌传播策略经理", "原排期保留", None, "", "主视觉优先级更高"),
    ("I08", "预热", "小红书内容种草", "2026-05-01", "主视觉", "亲子出行大片笔记", "S2", 2, "内容运营", "改期", "2026-05-02", "", "主视觉同日撞期，顺延一天"),
    ("I09", "上市爆发", "京东母婴频道", "2026-05-05", "常规内容", "京东新品首发预约", "S1", 1, "电商运营", "改期", "2026-05-06", "", "原日期落在预热期，移到上市首日"),
    ("I10", "上市爆发", "抖音短视频直播", "2026-05-06", "主视觉", "上市首播", "S1", 1, "媒体投放", "原排期保留", None, "", "上市首日核心直播"),
    ("I11", "上市爆发", "天猫品牌旗舰场", "2026-05-06", "常规内容", "首发货架承接", "S1", 1, "电商运营", "原排期保留", None, "", "无冲突"),
    ("I12", "上市爆发", "微信私域社群", "2026-05-06", "私域内容", "会员首发权益", "S1", 2, "CRM经理", "原排期保留", None, "", "无冲突"),
    ("I13", "上市爆发", "小红书内容种草", "2026-05-08", "常规内容", "真实出行测评", "S2", 1, "内容运营", "原排期保留", None, "", "吸收I20配件组合卖点"),
    ("I14", "上市爆发", "抖音短视频直播", "2026-05-08", "常规内容", "达人挑战短视频", "S2", 2, "媒体投放", "原排期保留", None, "", "同日期优先级更高"),
    ("I15", "上市爆发", "抖音短视频直播", "2026-05-08", "直播切片", "直播间高光切片第一波", "S2", 3, "媒体投放", "改期", "2026-05-09", "", "同渠道同日撞期，顺延一天"),
    ("I16", "上市爆发", "线下母婴连锁快闪", "2026-05-09", "线下活动", "上市周末快闪", "S3", 1, "整合营销总监", "原排期保留", None, "", "周六执行"),
    ("I17", "上市爆发", "京东母婴频道", "2026-05-11", "常规内容", "京东秒杀承接", "S1", 2, "电商运营", "原排期保留", None, "", "无冲突"),
    ("I18", "上市爆发", "电梯媒体社区框架", "2026-05-12", "常规内容", "社区二波框架", "S4", 2, "媒体投放", "原排期保留", None, "", "无冲突"),
    ("I19", "上市爆发", "微信私域社群", "2026-05-14", "私域内容", "使用回访征集", "S2", 2, "CRM经理", "原排期保留", None, "", "无冲突"),
    ("I20", "上市爆发", "小红书内容种草", "2026-05-08", "常规内容", "出行配件组合种草", "S2", 4, "内容运营", "合并", None, "I13", "与I13同渠道同日且主题相邻，合并"),
    ("I21", "延续转化", "小红书内容种草", "2026-05-20", "常规内容", "错峰出行场景复盘", "S2", 1, "内容运营", "原排期保留", None, "", "无冲突"),
    ("I22", "延续转化", "抖音短视频直播", "2026-05-21", "直播切片", "直播切片第二波", "S2", 2, "媒体投放", "原排期保留", None, "", "无冲突"),
    ("I23", "延续转化", "天猫品牌旗舰场", "2026-05-22", "常规内容", "货架转化加推", "S1", 1, "电商运营", "原排期保留", None, "", "无冲突"),
    ("I24", "延续转化", "线下母婴连锁快闪", "2026-05-23", "线下活动", "亲子快闪周末二场", "S3", 1, "整合营销总监", "原排期保留", None, "", "周六执行"),
]
CONTENT = []
for (iid, phase, channel, pdate, ctype, theme, seg, pri, owner, disposition, final_s, merge, note) in CONTENT_ROWS:
    planned = dt(pdate)
    final_date = dt(final_s) if final_s else (planned if disposition in ("原排期保留", "合并") else None)
    start, end = PHASES[phase]
    same_channel_date = sum(1 for r in CONTENT_ROWS if r[2] == channel and r[3] == pdate)
    same_hero_date = sum(1 for r in CONTENT_ROWS if r[3] == pdate and r[4] == "主视觉") if ctype == "主视觉" else 0
    lower_priority_channel = sum(1 for r in CONTENT_ROWS if r[2] == channel and r[3] == pdate and r[7] < pri)
    lower_priority_hero = sum(1 for r in CONTENT_ROWS if r[3] == pdate and r[4] == "主视觉" and r[7] < pri) if ctype == "主视觉" else 0
    phase_valid = start <= planned <= end
    offline_valid = planned.weekday() >= 5 if channel == "线下母婴连锁快闪" else True
    initial_violation = int(lower_priority_channel > 0 or lower_priority_hero > 0 or not phase_valid or not offline_valid)
    CONTENT.append(dict(id=iid, phase=phase, channel=channel, planned_date=planned, type=ctype, theme=theme, segment=seg, priority=pri, owner=owner, phase_start=start, phase_end=end, planned_channel_date_count=same_channel_date, planned_hero_count=same_hero_date, planned_channel_lower_count=lower_priority_channel, planned_hero_lower_count=lower_priority_hero, planned_phase_valid=int(phase_valid), planned_offline_valid=int(offline_valid), initial_violation=initial_violation, disposition=disposition, final_date=final_date, merge_target=merge, note=note))

for item in CONTENT:
    if item["disposition"] == "合并":
        item["final_channel_date_count"] = 0
        item["final_hero_count"] = 0
        item["final_phase_valid"] = 1
        item["final_offline_valid"] = 1
        item["final_conflict"] = 0
    else:
        fd = item["final_date"]
        item["final_channel_date_count"] = sum(1 for x in CONTENT if x["disposition"] != "合并" and x["channel"] == item["channel"] and x["final_date"] == fd)
        item["final_hero_count"] = sum(1 for x in CONTENT if x["disposition"] != "合并" and x["type"] == "主视觉" and x["final_date"] == fd) if item["type"] == "主视觉" else 0
        item["final_phase_valid"] = int(item["phase_start"] <= fd <= item["phase_end"])
        item["final_offline_valid"] = int(fd.weekday() >= 5) if item["channel"] == "线下母婴连锁快闪" else 1
        item["final_conflict"] = int(item["final_channel_date_count"] > 1 or item["final_hero_count"] > 1 or not item["final_phase_valid"] or not item["final_offline_valid"])

CONTENT_TOTAL = len(CONTENT)
CONTENT_AFFECTED = sum(c["initial_violation"] for c in CONTENT)
CONTENT_RETAINED = sum(1 for c in CONTENT if c["disposition"] == "原排期保留")
CONTENT_MOVED = sum(1 for c in CONTENT if c["disposition"] == "改期")
CONTENT_MERGED = sum(1 for c in CONTENT if c["disposition"] == "合并")
CONTENT_SCHEDULED = CONTENT_RETAINED + CONTENT_MOVED
CONTENT_FINAL_CONFLICTS = sum(c["final_conflict"] for c in CONTENT)
CHANNEL_DATE_COLLISION_ITEMS = sum(1 for c in CONTENT if c["planned_channel_date_count"] > 1)
HERO_COLLISION_ITEMS = sum(1 for c in CONTENT if c["planned_hero_count"] > 1)
PHASE_MISMATCH_ITEMS = sum(1 for c in CONTENT if not c["planned_phase_valid"])
OFFLINE_WEEKDAY_ITEMS = sum(1 for c in CONTENT if not c["planned_offline_valid"])
assert (CONTENT_TOTAL, CONTENT_AFFECTED, CONTENT_RETAINED, CONTENT_MOVED, CONTENT_MERGED, CONTENT_SCHEDULED, CONTENT_FINAL_CONFLICTS) == (24, 5, 19, 4, 1, 23, 0)
assert (CHANNEL_DATE_COLLISION_ITEMS, HERO_COLLISION_ITEMS, PHASE_MISMATCH_ITEMS, OFFLINE_WEEKDAY_ITEMS) == (4, 2, 1, 1)

# ---------- risk contingency and unified messaging ----------
# id, event, metric, comparator, threshold, unit, drill value, reserve, SLA h, owner, action, response, boundary note
RISK_ROWS = [
    ("R01", "核心SKU现货不足", "现货可覆盖天数", "<", Decimal("10"), "天", Decimal("12"), Decimal("150000.00"), 4, "电商运营", "启动跨仓调拨，线下快闪改为预约体验", "库存变动属于供应调度，不改写产品功效口径", "严格小于10天触发；等于10天不触发，12天进入预警"),
    ("R02", "核心素材合规未过审", "未过审核心素材数", ">", Decimal("0"), "条", Decimal("1"), Decimal("60000.00"), 24, "内容运营", "替换为已审素材并重提交合规审核", "仅使用已备案的轻量折叠、亲肤测试和分区收纳证据", "大于0即触发；上市前不允许带未过审素材上线"),
    ("R03", "负面舆情扩散", "负面声量占比", ">=", Decimal("0.03"), "百分比", Decimal("0.03"), Decimal("90000.00"), 2, "品牌传播策略经理", "2小时内核验事实，统一FAQ并暂停争议素材", "先说明事实、检测报告和售后入口，不做情绪化辩解", "采用含边界>=3.000000%；当前恰为3.000000%故触发"),
    ("R04", "核心达人素材延期", "T-3仍未交付核心素材数", ">", Decimal("0"), "条", Decimal("0"), Decimal("70000.00"), 24, "媒体投放", "启用备选达人素材或替换为品牌自检内容", "延期替换不改变核心主张和证据点顺序", "大于0即触发；T-3前只列监测，不提前启动预案"),
    ("R05", "媒介成本异常上涨", "CPM较基准上涨幅度", ">", Decimal("0.20"), "百分比", Decimal("0.196"), Decimal("100000.00"), 12, "媒体投放", "暂停加量，按ROI优先级在C01/C02/C03间重排", "成本波动只调整投放节奏，不夸大稀缺或价格承诺", "严格大于20.000000%触发；等于20.000000%不触发，19.600000%为预警"),
    ("R06", "线下活动天气或客流风险", "气象/客流预警等级", ">=", Decimal("3"), "级", Decimal("1"), Decimal("80000.00"), 6, "整合营销总监", "改期或转室内，保留线上直播承接", "线下改期只说明安全和体验安排，不归因于产品问题", "橙色预警编码为3；达到3即触发，黄色2为预警"),
    ("R07", "跨渠道口径不一致", "核心利益点或价格不一致项数", ">", Decimal("0"), "项", Decimal("2"), Decimal("50000.00"), 4, "品牌传播策略经理", "冻结不一致素材，按统一口径表逐项替换", "统一为轻装出行、安心贴护；价格以旗舰店页面实时口径为准", "大于0即触发；不一致项必须先清零再恢复投放"),
]
RISKS = []
for row in RISK_ROWS:
    rid, event, metric, comp, threshold, unit, drill, reserve, sla, owner, action, response, boundary = row
    if comp == "<": triggered = drill < threshold
    elif comp == "<=": triggered = drill <= threshold
    elif comp == ">": triggered = drill > threshold
    elif comp == ">=": triggered = drill >= threshold
    else: raise ValueError(comp)
    if rid == "R01": status = "已触发" if triggered else ("预警" if drill <= Decimal("12") else "未触发")
    elif rid == "R03": status = "已触发" if triggered else ("预警" if drill >= Decimal("0.02") else "未触发")
    elif rid == "R05": status = "已触发" if triggered else ("预警" if drill >= Decimal("0.19") else "未触发")
    elif rid == "R06": status = "已触发" if triggered else ("预警" if drill == Decimal("2") else "未触发")
    else: status = "已触发" if triggered else "未触发"
    RISKS.append(dict(id=rid, event=event, metric=metric, comparator=comp, threshold=threshold, unit=unit, drill_value=drill, reserve=reserve, sla=sla, owner=owner, action=action, response=response, boundary=boundary, triggered=int(triggered), status=status))
RISK_TOTAL = len(RISKS)
RISK_TRIGGERED = sum(1 for r in RISKS if r["status"] == "已触发")
RISK_WATCH = sum(1 for r in RISKS if r["status"] == "预警")
RISK_UNTRIGGERED = sum(1 for r in RISKS if r["status"] == "未触发")
RISK_RESERVE_SUM = sum((r["reserve"] for r in RISKS), Decimal("0.00"))
assert (RISK_TOTAL, RISK_TRIGGERED, RISK_WATCH, RISK_UNTRIGGERED) == (7, 3, 2, 2)
assert RISK_RESERVE_SUM == RISK_RESERVE_TOTAL

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, NUM4, NUM6 = '0.00', '0.000000%', '#,##0', '0.0000', '0.000000'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    if not wb.sheetnames:
        ws = wb.create_sheet(name)
    else:
        ws = wb.active if wb.active is not None and wb.active.title == "Sheet" else wb.create_sheet(name)
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def xcriterion(value, criteria):
    if isinstance(criteria, str) and len(criteria) > 1 and criteria[:2] in (">=", "<=", "<>"):
        op, raw = criteria[:2], criteria[2:]
        try: comp = float(raw)
        except ValueError: comp = raw
        if op == ">=": return float(value) >= float(comp)
        if op == "<=": return float(value) <= float(comp)
        return value != comp
    if isinstance(criteria, str) and criteria[:1] in (">", "<"):
        try: comp = float(criteria[1:])
        except ValueError: return False
        return float(value) > comp if criteria[0] == ">" else float(value) < comp
    return value == criteria
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if xcriterion(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xcriterion(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if xcriterion(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xcriterion(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def xsumproduct(*args):
    arrays = [flatten(x) for x in args]
    total = 0
    for values in zip(*arrays):
        product = 1
        for value in values: product *= float(value)
        total += product
    return total
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def excel_weekday(value, type_=2):
    d = from_excel(value).date() if isinstance(from_excel(value), datetime) else from_excel(value)
    if int(type_) == 2: return d.weekday() + 1
    return d.isoweekday()
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0), 'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs, 'SUMPRODUCT': xsumproduct,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)), 'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value)), 'WEEKDAY': excel_weekday}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        try:
            got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        except Exception as exc:
            raise ValueError(f"formula evaluation failed at {sheet}!{coord}: {formula}") from exc
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "上市传播任务书", f"{ENTITY} · 婴童出行系列新品上市整合传播任务书", ["项目", "内容"], [
    ["方案主体", f"{COMPANY}（品牌：{ENTITY}）"], ["新品范围", "婴童出行系列：便携折叠、亲肤接触、分区收纳与推车/车载/短途出行场景"],
    ["规划基准日", PLAN_DATE], ["上市日", LAUNCH_DATE], ["预热期", f"{PREHEAT_START.isoformat()}至{PREHEAT_END.isoformat()}"],
    ["上市爆发期", f"{BURST_START.isoformat()}至{BURST_END.isoformat()}"], ["延续转化期", f"{TAIL_START.isoformat()}至{TAIL_END.isoformat()}"],
    ["媒体分配预算", float(MEDIA_BUDGET)], ["风险预案资源池", float(RISK_RESERVE_TOTAL)], ["输出", "婴童出行系列新品上市整合传播方案.xlsx"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"],
], [28, 112], {3: "yyyy-mm-dd", 4: "yyyy-mm-dd", 8: NUM2, 9: NUM2})
sheet_table(wb, "目标与级联规则", f"{ENTITY} · 传播目标分解与KPI级联规则", ["规则", "口径", "返工/闭合要求"], [
    ["目标分解", "L0为唯一目标受众触达与归因GMV，L1为新客订单与有效互动量；目标值是本题输入约束", "渠道底部汇总必须逐项覆盖目标"],
    ["级联闭合", "最终底部汇总=各适配通过渠道按统一公式计算的合计；初始提案只用于返工前诊断", "任一KPI缺口<0即退回渠道策略返工"],
    ["返工边界", "适配剔除、超渠道上限、超媒体库存或KPI未闭合均触发返工；返工后仍要全量复核", "禁止只修正单项KPI后不重算其他指标"],
    ["预算闭合", "媒体分配预算与风险预案资源池分列；媒体预算分配合计必须等于4800000.00元", "媒体勾稽差=0.00，方案总预算勾稽差=0.00"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位，百分比保留6位小数", "不得用尾差掩盖超分或未分"],
], [20, 104, 54])
sheet_table(wb, "方案边界", f"{ENTITY} · 方案设计边界判例", ["边界类型", "触发条件", "正确处理", "禁止处理"], [
    ["KPI级联不闭合", "初始底部汇总低于任一目标", "退回渠道组合与预算分配重算，保留返工前后对照", "禁止直接把目标下调到初始提案水平"],
    ["内容日历撞期", "同渠道同日多于1条、主视觉同日多于1条、日期跨阶段或线下活动非周末", "按优先级保留、改期或合并，并复核最终零冲突", "禁止双主视觉同日抢量或让错阶段内容进入排期"],
    ["风险触发边界", "指标满足预案比较符条件", "按含边界/严格边界文本触发，统一口径并记录SLA", "禁止把等于阈值一概视为触发或不触发"],
], [22, 54, 68, 56])
wb.save(os.path.join(ATT, "附件01_新品上市传播任务书与编制规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "目标受众分层", f"{ENTITY} · 婴童出行系列目标受众分层", ["受众层ID", "受众层", "可触达规模", "战略权重"],
    [[sid, name, pop, float(weight)] for sid, name, pop, weight in SEGMENTS],
    [12, 28, 18, 14], {3: INT, 4: NUM2}, ["战略权重为百分比数值，合计100；规模用于判断市场容量，不直接作为预算权重。"])
coverage_rows = [[c["id"], c["name"]] + c["coverage"] for c in CHANNEL_INPUT]
sheet_table(wb, "渠道覆盖矩阵", f"{ENTITY} · 渠道×受众层覆盖率输入矩阵", ["渠道ID", "渠道名称", "S1覆盖率", "S2覆盖率", "S3覆盖率", "S4覆盖率"],
    coverage_rows, [12, 26, 12, 12, 12, 12], {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2},
    ["覆盖率表示渠道在该受众层内可形成的有效触达比例；受众匹配分须在交付物中复算。"])
sheet_table(wb, "渠道适配输入", f"{ENTITY} · 渠道适配评分与合规输入", ["渠道ID", "渠道名称", "品牌适配", "内容适配", "转化适配", "风险扣分", "合规红线", "渠道角色", "主责岗位"],
    [[c["id"], c["name"], c["brand"], c["content"], c["conversion"], c["penalty"], c["redline"], c["role"], c["owner"]] for c in CHANNEL_INPUT],
    [12, 26, 12, 12, 12, 12, 12, 18, 20], {3: INT, 4: INT, 5: INT, 6: INT},
    ["本表只给原始评分、合规标记与角色，不预置适配分、分配权重或最终预算。"])
sheet_table(wb, "受众口径", f"{ENTITY} · 婴童出行受众口径", ["受众层", "需求与内容含义"], [
    ["0-1岁新手父母", "首次带娃出行，关注安全、轻量、收纳与快速安装，是新客转化核心"],
    ["1-3岁学步家庭", "高频户外和短途出行，关注便携、耐磨、分区收纳和场景演示"],
    ["3-6岁亲子家庭", "周末亲子与家庭出游，关注多件组合、容纳能力和线下体验"],
    ["祖辈协同照护者", "参与照护与购买决策，关注易理解的安全证据、线下触点和简明口径"],
], [26, 112])
wb.save(os.path.join(ATT, "附件02_受众分层与渠道评估输入.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "渠道预算输入", f"{ENTITY} · 渠道预算约束与返工前提案", ["渠道ID", "渠道名称", "单渠道上限", "初始提案预算", "提案状态说明"],
    [[c["id"], c["name"], float(c["cap"]), float(c["initial_budget"]), "合规红线候选，需先核验" if c["redline"] == "是" else "初始提案输入"] for c in CHANNEL_INPUT],
    [12, 26, 16, 16, 42], {3: NUM2, 4: NUM2},
    ["初始提案预算为渠道返工前输入，不是最终预算；附件不汇总提案总额。"])
sheet_table(wb, "媒介成本转化基准", f"{ENTITY} · 渠道成本、库存、转化与KPI门槛", ["渠道ID", "渠道名称", "千人触达成本", "可用媒体库存", "增量唯一系数", "归因转化率", "客单价", "新客订单占比", "有效互动率", "最低目标受众触达", "ROI门槛"],
    [[c["id"], c["name"], float(c["cpm"]), c["inventory"], float(c["unique_factor"]), float(c["conv_rate"]), float(c["aov"]), float(c["new_share"]), float(c["engagement_rate"]), c["min_reach"], float(c["roi_floor"])] for c in CHANNEL_INPUT],
    [12, 26, 16, 16, 16, 14, 12, 14, 14, 18, 12], {3: NUM2, 4: INT, 5: '0.00', 6: '0.0000', 7: NUM2, 8: '0.0000', 9: '0.0000', 10: INT, 11: NUM2},
    ["可用媒体库存是硬约束：方案理论毛触达不得超过库存；不得把超库存触达计入KPI。"])
sheet_table(wb, "KPI目标输入", f"{ENTITY} · 新品上市传播KPI目标输入", ["指标", "目标值", "口径"], [
    ["唯一目标受众触达", REACH_TARGET, "各适配通过渠道唯一目标受众触达合计"],
    ["归因GMV", float(GMV_TARGET), "按渠道目标受众触达×归因转化率×客单价计算"],
    ["新客订单", float(NEW_ORDER_TARGET), "按订单×新客订单占比计算"],
    ["有效互动量", float(ENGAGEMENT_TARGET), "按目标受众触达×有效互动率计算"],
], [26, 18, 100], {2: NUM2})
sheet_table(wb, "测算口径", f"{ENTITY} · KPI测算口径", ["字段", "说明"], [
    ["理论毛触达", "预算/千人触达成本×1000，按整数保留；若超过媒体库存则该方案库存校验失败"],
    ["目标受众触达", "理论毛触达×受众匹配分/100，按整数保留"],
    ["唯一目标受众触达", "目标受众触达×增量唯一系数，按整数保留"],
    ["归因GMV", "目标受众触达×归因转化率×客单价，金额保留2位"],
    ["渠道ROI", "归因GMV/最终媒体预算，保留4位；低于门槛须降级或返工"],
], [24, 112])
wb.save(os.path.join(ATT, "附件03_预算与KPI测算基准.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "候选内容日历", f"{ENTITY} · 婴童出行新品候选内容日历", ["内容ID", "阶段", "渠道", "计划日期", "内容类型", "主题", "受众层", "优先级", "负责人"],
    [[c["id"], c["phase"], c["channel"], c["planned_date"], c["type"], c["theme"], c["segment"], c["priority"], c["owner"]] for c in CONTENT],
    [12, 14, 24, 14, 14, 34, 10, 10, 18], {4: "yyyy-mm-dd", 8: INT},
    ["本表为候选输入，不预置保留、改期或合并结论；数字越小优先级越高。"])
sheet_table(wb, "排期约束", f"{ENTITY} · 内容日历排期约束", ["规则", "口径", "处理方式"], [
    ["阶段窗口", f"预热{PREHEAT_START.isoformat()}至{PREHEAT_END.isoformat()}；上市爆发{BURST_START.isoformat()}至{BURST_END.isoformat()}；延续转化{TAIL_START.isoformat()}至{TAIL_END.isoformat()}", "跨阶段内容须改期"],
    ["同渠道同日", "同一渠道同一日期只允许1条内容", "优先级低者改期；主题相邻且同受众可合并"],
    ["主视觉撞期", "全渠道同一日期只允许1条主视觉", "优先级低者改期，避免同日抢量"],
    ["线下活动", "线下母婴连锁快闪仅周六或周日执行", "工作日排期改到最近周末"],
    ["上市首日", "2026-05-06必须同时有直播主视觉、货架承接和私域权益", "缺项即视为方案不完整"],
], [20, 104, 54])
sheet_table(wb, "阶段说明", f"{ENTITY} · 三阶段内容任务", ["阶段", "传播任务", "典型内容"], [
    ["预热", "建立婴童出行场景认知，预约核心人群", "清单、材质证据、社区框架、预约页、五一场景大片"],
    ["上市爆发", "集中首发、直播转化、货架承接和线下体验", "上市首播、货架承接、测评、秒杀、周末快闪"],
    ["延续转化", "复用测评证据、召回私域、承接复购", "复盘、直播切片、货架加推、周末二场"],
], [18, 68, 86])
wb.save(os.path.join(ATT, "附件04_候选内容日历与排期约束.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "风险监测输入", f"{ENTITY} · 新品上市风险触发条件与预案演练输入", ["风险ID", "风险事件", "监测指标", "比较符", "阈值", "单位", "预案演练值", "响应SLA小时", "主责岗位", "预案资源上限"],
    [[r["id"], r["event"], r["metric"], r["comparator"], float(r["threshold"]), r["unit"], float(r["drill_value"]), r["sla"], r["owner"], float(r["reserve"])] for r in RISKS],
    [10, 26, 26, 10, 14, 12, 14, 14, 20, 16], {5: NUM6, 7: NUM6, 8: INT, 10: NUM2},
    ["预案演练值用于检验触发逻辑，不代表实际经营事实；附件不汇总触发状态。"])
sheet_table(wb, "触发边界", f"{ENTITY} · 风险预案触发边界", ["风险ID", "边界说明"], [[r["id"], r["boundary"]] for r in RISKS], [10, 118])
sheet_table(wb, "统一口径输入", f"{ENTITY} · 新品上市统一口径输入", ["口径类型", "允许表达", "证据/约束", "禁用或替代"], [
    ["核心主张", "轻装出行，安心贴护", "只表达场景与照护感受，不承诺绝对安全", "禁用零风险、绝对安全"],
    ["轻量折叠", "单手折叠，便携收纳", "以产品结构和实测视频为证据", "禁用行业最轻"],
    ["亲肤材质", "亲肤接触面通过皮肤刺激测试", "引用检测报告编号和适用部位", "禁用治疗红屁屁、修复皮肤问题"],
    ["分区收纳", "分区收纳，适配推车、车载和短途出行", "以容量实测和场景演示为证据", "禁用一箱解决所有出行问题"],
    ["价格口径", "上市期价格与权益以旗舰店页面实时展示为准", "跨渠道同日复核，不一致即冻结素材", "禁用全网最低、错过再无"],
], [18, 54, 66, 54])
sheet_table(wb, "响应动作输入", f"{ENTITY} · 风险响应动作与统一回应", ["风险ID", "响应动作", "统一回应口径"], [[r["id"], r["action"], r["response"]] for r in RISKS], [10, 82, 82])
wb.save(os.path.join(ATT, "附件05_风险监测与统一口径输入.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "方案总览"
ws.cell(1, 1, f"{ENTITY} · 婴童出行系列新品上市整合传播方案").font = TF; ws.merge_cells("A1:F1")
for row, label, val, fmt in [
    (3, "规划基准日", PLAN_DATE, "yyyy-mm-dd"), (4, "上市日", LAUNCH_DATE, "yyyy-mm-dd"),
    (5, "媒体分配预算", float(MEDIA_BUDGET), NUM2), (6, "风险预案资源池", float(RISK_RESERVE_TOTAL), NUM2),
    (7, "方案总预算", ("=B5+B6", float(TOTAL_SCHEME_BUDGET)), NUM2),
    (8, "唯一目标受众触达目标", REACH_TARGET, INT), (9, "归因GMV目标", float(GMV_TARGET), NUM2),
    (10, "新客订单目标", float(NEW_ORDER_TARGET), NUM2), (11, "有效互动量目标", float(ENGAGEMENT_TARGET), NUM2)]:
    if isinstance(val, tuple): put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
    else: put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["模块", "结果", "依据"], 1): put(ws, 14, j, h, bold=True, fill=HDR)
overview = [
    ["候选渠道数", ("=COUNTA('受众与渠道组合'!A12:A19)", len(CHANNEL_INPUT)), "8个候选渠道"],
    ["适配通过渠道数", ("=SUM('受众与渠道组合'!O12:O19)", len(ELIGIBLE)), "适配分与合规双门槛"],
    ["适配剔除渠道数", ("=B15-B16", len(EXCLUDED)), "C08合规红线剔除"],
    ["媒体预算分配合计", ("=SUM('预算分配'!R6:R13)", float(ALLOCATED_TOTAL)), "七条合格渠道"],
    ["媒体预算勾稽差", ("=ROUND(B18-B5,2)", 0.0), "必须等于0.00"],
    ["方案总预算勾稽差", ("=ROUND(B5+B6-B7,2)", 0.0), "媒体预算+风险资源池"],
    ["初始KPI未闭合数", ("='目标分解与KPI级联'!B14", INITIAL_KPI_FAIL), "返工前诊断"],
    ["最终KPI闭合数", ("='目标分解与KPI级联'!B15", FINAL_KPI_PASS), "四项全部闭合"],
    ["首轮触顶渠道数", ("=COUNTIF('预算分配'!I6:I13,\"触顶\")", CAP_HIT0_COUNT), "上限再分配边界"],
    ["二次触顶渠道数", ("=COUNTIF('预算分配'!N6:N13,\"二次触顶\")", CAP_HIT1_COUNT), "C03二次触顶"],
    ["最终超上限渠道数", ("=COUNTIF('预算分配'!U6:U13,\"超限\")", 0), "最终零超限"],
    ["最终库存超限渠道数", ("=COUNTIF('KPI测算与返工'!H9:H16,\"超限\")", FINAL_INVENTORY_VIOLATIONS), "库存硬约束"],
    ["候选内容条数", ("=COUNTA('内容日历编排'!A6:A29)", CONTENT_TOTAL), "24条候选内容"],
    ["初始撞期/违规条数", ("=SUM('内容日历编排'!P6:P29)", CONTENT_AFFECTED), "唯一受影响内容数"],
    ["最终排期条数", ("=COUNTIF('内容日历编排'!Q6:Q29,\"原排期保留\")+COUNTIF('内容日历编排'!Q6:Q29,\"改期\")", CONTENT_SCHEDULED), "19条保留+4条改期"],
    ["最终日历冲突数", ("=SUM('内容日历编排'!X6:X29)", CONTENT_FINAL_CONFLICTS), "最终零冲突"],
    ["风险预案数", ("=COUNTA('风险预案与口径'!A6:A12)", RISK_TOTAL), "7类风险"],
    ["预案演练已触发", ("=COUNTIF('风险预案与口径'!J6:J12,\"已触发\")", RISK_TRIGGERED), "R02/R03/R07"],
    ["预案演练预警", ("=COUNTIF('风险预案与口径'!J6:J12,\"预警\")", RISK_WATCH), "R01/R05"],
    ["交付闭合状态", ("=IF(AND(B19=0,B22=4,B25=0,B30=0),\"通过\",\"返工\")", "通过"), "硬校验汇总"],
]
for i, row in enumerate(overview, 15):
    for j, v in enumerate(row, 1):
        fmt = None
        if j == 2:
            if i in (18, 19, 20): fmt = NUM2
            elif i not in (34,): fmt = INT
        put(ws, i, j, v, fmt=fmt)
put(ws, 37, 1, "渠道结果摘要", bold=True); ws.merge_cells("A37:F37")
for j, h in enumerate(["渠道ID", "渠道名称", "最终预算", "预算占比", "上限利用率", "KPI状态"], 1): put(ws, 38, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 39 + idx; br = 6 + idx; kr = 9 + idx
    vals = [
        (f"='预算分配'!A{br}", ch["id"]), (f"='预算分配'!B{br}", ch["name"]),
        (f"='预算分配'!R{br}", float(ch["final_budget"])), (f"='预算分配'!S{br}", float(ch["budget_share"])),
        (f"='预算分配'!T{br}", float(ch["cap_utilization"])), (f"='KPI测算与返工'!Z{kr}", ch["kpi_status"]),
    ]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j == 3 else PCT6 if j in (4, 5) else None)
autowidth(ws, [26, 26, 18, 16, 16, 18]); wrap_all(ws, 1)

# KPI cascade sheet
ws = wb.create_sheet("目标分解与KPI级联")
ws.cell(1, 1, f"{ENTITY} · 传播目标分解、返工诊断与KPI级联闭合").font = TF; ws.merge_cells("A1:N1")
headers = ["KPI ID", "层级", "指标", "目标值", "单位", "初始底部汇总", "初始缺口", "初始达成率", "初始状态", "最终底部汇总", "最终缺口", "最终达成率", "最终状态", "返工动作"]
for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
initial_refs = {"K1": "'KPI测算与返工'!H30", "K2": "'KPI测算与返工'!J30", "K3": "'KPI测算与返工'!K30", "K4": "'KPI测算与返工'!L30"}
final_refs = {"K1": "'KPI测算与返工'!L17", "K2": "'KPI测算与返工'!P17", "K3": "'KPI测算与返工'!S17", "K4": "'KPI测算与返工'!U17"}
for row, o in enumerate(OBJECTIVES, 4):
    vals = [o["id"], o["level"], o["name"], float(o["target"]), o["unit"],
            (f"={initial_refs[o['id']]}", float(o["initial"])), (f"=ROUND(F{row}-D{row},2)", float(o["initial_gap"])), (f"=F{row}/D{row}", float(o["initial_attain"])),
            (f"=IF(F{row}>=D{row},\"闭合\",\"未闭合返工\")", o["initial_status"]),
            (f"={final_refs[o['id']]}", float(o["final"])), (f"=ROUND(J{row}-D{row},2)", float(o["final_gap"])), (f"=J{row}/D{row}", float(o["final_attain"])),
            (f"=IF(J{row}>=D{row},\"闭合\",\"未闭合返工\")", o["final_status"]), o["action"]]
    fmts = {4: NUM2 if o["unit"] == "元" else INT, 6: NUM2 if o["unit"] == "元" else INT, 7: NUM2, 8: PCT6, 10: NUM2 if o["unit"] == "元" else INT, 11: NUM2, 12: PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
for j, h in enumerate(["级联校验", "结果", "说明"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
put(ws, 13, 1, "初始未闭合KPI数"); put(ws, 13, 2, ("=COUNTIF(I4:I7,\"未闭合返工\")", INITIAL_KPI_FAIL), fmt=INT); put(ws, 13, 3, "K2/K3/K4未闭合，必须返工")
put(ws, 14, 1, "初始未闭合KPI数（汇总镜像）"); put(ws, 14, 2, ("=B13", INITIAL_KPI_FAIL), fmt=INT); put(ws, 14, 3, "供方案总览引用")
put(ws, 15, 1, "最终闭合KPI数"); put(ws, 15, 2, ("=COUNTIF(M4:M7,\"闭合\")", FINAL_KPI_PASS), fmt=INT); put(ws, 15, 3, "四项全部闭合")
put(ws, 16, 1, "返工闭环状态"); put(ws, 16, 2, ("=IF(AND(B14=3,B15=4),\"一次返工后闭合\",\"仍需返工\")", "一次返工后闭合")); put(ws, 16, 3, "不允许只修单项")
put(ws, 18, 1, "返工动作闭环", bold=True); ws.merge_cells("A18:N18")
for j, h in enumerate(["返工步骤", "触发证据", "处理动作", "闭合校验"], 1): put(ws, 19, j, h, bold=True, fill=HDR)
rework_rows = [
    ["RWK-1", "C08合规红线且初始提案占有预算", "剔除C08，预算权重归零", "适配通过7+剔除1=8"],
    ["RWK-2", "C06/C07初始提案超单渠道上限且理论触达超库存", "按上限封存并进入再分配池", "最终上限超限0、库存超限0"],
    ["RWK-3", "K2/K3/K4初始底部汇总低于目标", "按受众匹配×渠道适配权重向C01/C02/C03等渠道再分配", "最终四项KPI全部闭合"],
    ["RWK-4", "预算总额与合格渠道口径不一致", "媒体预算独立勾稽，风险资源池另列", "媒体差0.00，总预算差0.00"],
]
for row, vals in enumerate(rework_rows, 20):
    for j, v in enumerate(vals, 1): put(ws, row, j, v)
autowidth(ws, [12, 16, 24, 16, 10, 18, 16, 16, 16, 18, 16, 16, 16, 66]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# Audience/channel sheet
ws = wb.create_sheet("受众与渠道组合")
ws.cell(1, 1, f"{ENTITY} · 受众分层、渠道覆盖与组合准入").font = TF; ws.merge_cells("A1:P1")
for j, h in enumerate(["受众层ID", "受众层", "可触达规模", "战略权重"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for row, (sid, name, pop, weight) in enumerate(SEGMENTS, 4):
    put(ws, row, 1, sid); put(ws, row, 2, name); put(ws, row, 3, pop, fmt=INT); put(ws, row, 4, float(weight), fmt=NUM2)
put(ws, 9, 1, "权重合计", bold=True); put(ws, 9, 4, ("=SUM(D4:D7)", 100.0), fmt=NUM2, bold=True)
put(ws, 10, 1, "人群规模合计", bold=True); put(ws, 10, 3, ("=SUM(C4:C7)", sum(s[2] for s in SEGMENTS)), fmt=INT, bold=True)
headers = ["渠道ID", "渠道名称", "S1覆盖率", "S2覆盖率", "S3覆盖率", "S4覆盖率", "受众匹配分", "品牌适配", "内容适配", "转化适配", "风险扣分", "合规红线", "渠道角色", "渠道适配分", "适配通过", "分配权重分"]
for j, h in enumerate(headers, 1): put(ws, 11, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 12 + idx
    vals = [ch["id"], ch["name"]] + ch["coverage"] + [
        (f"=ROUND(SUMPRODUCT($D$4:$D$7,C{row}:F{row})/100,2)", float(ch["audience_match"])),
        ch["brand"], ch["content"], ch["conversion"], ch["penalty"], ch["redline"], ch["role"],
        (f"=ROUND(H{row}*0.35+I{row}*0.3+J{row}*0.35-K{row},2)", float(ch["adaptation_score"])),
        (f"=IF(AND(N{row}>=70,L{row}=\"否\"),1,0)", ch["eligible"]),
        (f"=IF(O{row}=1,ROUND(N{row}*G{row}/100,6),0)", float(ch["allocation_score"])),
    ]
    fmts = {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: INT, 9: INT, 10: INT, 11: INT, 14: NUM2, 15: INT, 16: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 21, 1, "合格渠道权重合计", bold=True); put(ws, 21, 16, ("=SUM(P12:P19)", float(SCORE_SUM)), fmt=NUM6, bold=True)
put(ws, 22, 1, "渠道计数闭合", bold=True); put(ws, 22, 15, ("=SUM(O12:O19)", len(ELIGIBLE)), fmt=INT); put(ws, 22, 16, ("=COUNTA(A12:A19)-O22", len(EXCLUDED)), fmt=INT)
autowidth(ws, [12, 26, 12, 12, 12, 12, 14, 12, 12, 12, 12, 12, 18, 14, 12, 16]); wrap_all(ws, 1); ws.freeze_panes = "A12"

# Budget allocation sheet
ws = wb.create_sheet("预算分配")
ws.cell(1, 1, f"{ENTITY} · 媒体预算加权分配与上限再分配").font = TF; ws.merge_cells("A1:V1")
put(ws, 3, 1, "适配权重合计", bold=True); put(ws, 3, 2, ("=SUM(D6:D13)", float(SCORE_SUM)), fmt=NUM6)
put(ws, 3, 3, "首轮溢出预算", bold=True); put(ws, 3, 4, ("=SUM(H6:H13)", float(EXCESS0)), fmt=NUM2)
put(ws, 3, 5, "首轮可容纳权重", bold=True); put(ws, 3, 6, ("=SUMIFS(D6:D13,I6:I13,\"未触顶\",C6:C13,1)", float(UNCAPPED_SCORE0)), fmt=NUM6)
put(ws, 4, 1, "二次溢出预算", bold=True); put(ws, 4, 2, ("=SUM(M6:M13)", float(EXCESS1)), fmt=NUM2)
put(ws, 4, 3, "二次可容纳权重", bold=True); put(ws, 4, 4, ("=SUMIFS(D6:D13,I6:I13,\"未触顶\",N6:N13,\"可容纳\")", float(REMAIN_SCORE1)), fmt=NUM6)
put(ws, 4, 5, "媒体预算勾稽差", bold=True); put(ws, 4, 6, ("=ROUND(SUM(R6:R13)-'方案总览'!$B$5,2)", 0.0), fmt=NUM2)
headers = ["渠道ID", "渠道名称", "适配通过", "分配权重分", "单渠道上限", "初始提案预算", "加权初始分配", "首轮溢出额", "首轮状态", "上限后基数", "首轮再分配", "再分配后预算", "二次溢出额", "二次状态", "二次封顶基数", "二次再分配", "最终未圆整预算", "最终预算", "预算占比", "上限利用率", "上限校验", "边界说明"]
for j, h in enumerate(headers, 1): put(ws, 5, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 6 + idx; ar = 12 + idx
    edge = "C08合规红线剔除，预算权重为0" if ch["id"] == "C08" else "C03首轮承接后二次触顶，按上限封存" if ch["id"] == "C03" else "首轮触顶，按上限封存" if ch["cap_status0"] == "触顶" else "未触顶，承接再分配"
    vals = [
        ch["id"], ch["name"],
        (f"='受众与渠道组合'!O{ar}", ch["eligible"]), (f"='受众与渠道组合'!P{ar}", float(ch["allocation_score"])), float(ch["cap"]), float(ch["initial_budget"]),
        (f"=IF(C{row}=1,'方案总览'!$B$5*D{row}/$B$3,0)", float(ch["weighted_initial"])),
        (f"=IF(C{row}=1,MAX(G{row}-E{row},0),0)", float(ch["overflow0"])),
        (f"=IF(C{row}=0,\"剔除\",IF(G{row}>E{row},\"触顶\",IF(G{row}=E{row},\"恰压线\",\"未触顶\")))", ch["cap_status0"]),
        (f"=IF(C{row}=0,0,MIN(G{row},E{row}))", float(ch["base_after_cap"])),
        (f"=IF(AND(C{row}=1,I{row}=\"未触顶\"),$D$3*D{row}/MAX($F$3,1),0)", float(ch["redist1"])),
        (f"=J{row}+K{row}", float(ch["round1_budget"])),
        (f"=IF(AND(C{row}=1,I{row}=\"未触顶\"),MAX(L{row}-E{row},0),0)", float(ch["overflow1"])),
        (f"=IF(C{row}=0,\"剔除\",IF(M{row}>0,\"二次触顶\",\"可容纳\"))", ch["cap_status1"]),
        (f"=IF(N{row}=\"二次触顶\",E{row},L{row})", float(ch["base_after_cap2"])),
        (f"=IF(AND(C{row}=1,I{row}=\"未触顶\",N{row}=\"可容纳\"),$B$4*D{row}/MAX($D$4,1),0)", float(ch["redist2"])),
        (f"=O{row}+P{row}", float(ch["pre_final_budget"])),
        (f"=ROUND(Q{row},2)", float(ch["final_budget"])),
        (f"=R{row}/'方案总览'!$B$5", float(ch["budget_share"])),
        (f"=R{row}/E{row}", float(ch["cap_utilization"])),
        (f"=IF(R{row}<=E{row},\"通过\",\"超限\")", ch["cap_check"]), edge]
    fmts = {3: INT, 4: NUM6, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 13: NUM2, 15: NUM2, 16: NUM2, 17: NUM2, 18: NUM2, 19: PCT6, 20: PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 15, 1, "合计", bold=True)
for col, val in [(6, float(INITIAL_SUBMITTED_TOTAL)), (7, float(sum((c['weighted_initial'] for c in CHANNEL_INPUT), Decimal(0)))), (8, float(EXCESS0)), (10, float(sum((c['base_after_cap'] for c in CHANNEL_INPUT), Decimal(0)))), (11, float(EXCESS0)), (12, float(sum((c['round1_budget'] for c in CHANNEL_INPUT), Decimal(0)))), (13, float(EXCESS1)), (15, float(sum((c['base_after_cap2'] for c in CHANNEL_INPUT), Decimal(0)))), (16, float(EXCESS1)), (17, float(sum((c['pre_final_budget'] for c in CHANNEL_INPUT), Decimal(0)))), (18, float(ALLOCATED_TOTAL))]:
    L = get_column_letter(col); put(ws, 15, col, (f"=SUM({L}6:{L}13)", val), fmt=NUM2, bold=True)
put(ws, 17, 1, "初始提案口径", bold=True)
put(ws, 17, 2, ("=SUM(F6:F13)", float(INITIAL_SUBMITTED_TOTAL)), fmt=NUM2)
put(ws, 17, 3, "初始合格提案", bold=True)
put(ws, 17, 4, ("=SUMIF(C6:C13,1,F6:F13)", float(INITIAL_ELIGIBLE_TOTAL)), fmt=NUM2)
put(ws, 17, 5, "初始提案总差", bold=True)
put(ws, 17, 6, ("=ROUND(B17-'方案总览'!$B$5,2)", float(INITIAL_TOTAL_GAP)), fmt=NUM2)
put(ws, 17, 7, "合格提案缺口", bold=True)
put(ws, 17, 8, ("=ROUND(D17-'方案总览'!$B$5,2)", float(INITIAL_ELIGIBLE_GAP)), fmt=NUM2)
autowidth(ws, [12, 26, 12, 14, 16, 16, 16, 16, 12, 16, 16, 16, 16, 12, 16, 16, 16, 16, 14, 14, 12, 48]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# KPI measurement and initial-rework comparison
ws = wb.create_sheet("KPI测算与返工")
ws.cell(1, 1, f"{ENTITY} · 渠道KPI测算、初始提案诊断与返工后复核").font = TF; ws.merge_cells("A1:AA1")
put(ws, 3, 1, "唯一触达目标", bold=True); put(ws, 3, 2, ("='方案总览'!B8", REACH_TARGET), fmt=INT)
put(ws, 3, 3, "GMV目标", bold=True); put(ws, 3, 4, ("='方案总览'!B9", float(GMV_TARGET)), fmt=NUM2)
put(ws, 4, 1, "新客订单目标", bold=True); put(ws, 4, 2, ("='方案总览'!B10", float(NEW_ORDER_TARGET)), fmt=NUM2)
put(ws, 4, 3, "有效互动目标", bold=True); put(ws, 4, 4, ("='方案总览'!B11", float(ENGAGEMENT_TARGET)), fmt=NUM2)
headers = ["渠道ID", "渠道名称", "最终预算", "千人触达成本", "媒体库存", "理论毛触达", "库存利用率", "库存校验", "受众匹配分", "目标受众触达", "唯一系数", "唯一目标受众触达", "归因转化率", "预期订单", "客单价", "归因GMV", "渠道ROI", "新客占比", "新客订单", "有效互动率", "有效互动量", "最低触达", "ROI门槛", "触达达标", "ROI达标", "KPI状态", "通过时应达层级"]
for j, h in enumerate(headers, 1): put(ws, 8, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 9 + idx; br = 6 + idx; ar = 12 + idx; k = ch["final_kpi"]
    vals = [ch["id"], ch["name"], (f"='预算分配'!R{br}", float(ch["final_budget"])), float(ch["cpm"]), ch["inventory"],
        (f"=IF(C{row}>0,ROUND(C{row}/D{row}*1000,0),0)", float(k["gross_reach"])),
        (f"=IF(E{row}>0,F{row}/E{row},0)", float(k["capacity_utilization"])),
        (f"=IF(F{row}<=E{row},\"通过\",\"超限\")", "通过" if not k["inventory_violation"] else "超限"),
        (f"='受众与渠道组合'!G{ar}", float(ch["audience_match"])),
        (f"=ROUND(F{row}*I{row}/100,0)", float(k["target_reach"])), float(ch["unique_factor"]),
        (f"=ROUND(J{row}*K{row},0)", float(k["unique_reach"])), float(ch["conv_rate"]),
        (f"=ROUND(J{row}*M{row},2)", float(k["orders"])), float(ch["aov"]),
        (f"=ROUND(N{row}*O{row},2)", float(k["gmv"])),
        (f"=ROUND(P{row}/MAX(C{row},1),4)", float(k["roi"])), float(ch["new_share"]),
        (f"=ROUND(N{row}*R{row},2)", float(k["new_orders"])), float(ch["engagement_rate"]),
        (f"=ROUND(J{row}*T{row},2)", float(k["engagements"])), ch["min_reach"], float(ch["roi_floor"]),
        (f"=IF(AND(C{row}>0,J{row}>=V{row}),1,0)", ch["reach_pass"]),
        (f"=IF(AND(C{row}>0,Q{row}>=W{row}),1,0)", ch["roi_pass"]),
        (f"=IF(C{row}=0,\"适配剔除\",IF(AND(X{row}=1,Y{row}=1),AA{row},\"降级观察\"))", ch["kpi_status"]), ch["tier"]]
    fmts = {3: NUM2, 4: NUM2, 5: INT, 6: INT, 7: PCT6, 9: NUM2, 10: INT, 11: '0.00', 12: INT, 13: '0.0000', 14: NUM2, 15: NUM2, 16: NUM2, 17: NUM4, 18: '0.00', 19: NUM2, 20: '0.0000', 21: NUM2, 22: INT, 23: NUM2, 24: INT, 25: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 17, 1, "最终合计", bold=True)
for col, key in [(3, None), (6, "gross_reach"), (10, "target_reach"), (12, "unique_reach"), (14, "orders"), (16, "gmv"), (19, "new_orders"), (21, "engagements")]:
    L = get_column_letter(col)
    if key is None:
        put(ws, 17, col, (f"=SUM({L}9:{L}16)", float(ALLOCATED_TOTAL)), fmt=NUM2, bold=True)
    else:
        fmt = NUM2 if key in ("orders", "gmv", "new_orders", "engagements") else INT
        put(ws, 17, col, (f"=SUM({L}9:{L}16)", float(FINAL_TOTALS[key])), fmt=fmt, bold=True)
put(ws, 17, 17, ("=ROUND(P17/C17,4)", float(FINAL_ROI)), fmt=NUM4, bold=True)
put(ws, 20, 1, "初始提案返工前诊断", bold=True); ws.merge_cells("A20:O20")
headers_i = ["渠道ID", "初始提案预算", "适配通过", "单渠道上限", "媒体库存", "初始理论毛触达", "初始目标受众触达", "初始唯一触达", "初始订单", "初始归因GMV", "初始新客订单", "初始有效互动", "超渠道上限", "超媒体库存", "硬约束问题"]
for j, h in enumerate(headers_i, 1): put(ws, 21, j, h, bold=True, fill=HDR)
for idx, ch in enumerate(CHANNEL_INPUT):
    row = 22 + idx; fr = 9 + idx; ik = ch["initial_kpi"]
    if not ch["eligible"]: issue = "适配剔除"
    elif ch["initial_cap_violation"]: issue = "超渠道上限"
    elif ch["initial_inventory_violation"]: issue = "超媒体库存"
    else: issue = "无硬约束问题"
    vals = [ch["id"], float(ch["initial_budget"]), ch["eligible"], float(ch["cap"]), ch["inventory"],
        (f"=IF(C{row}=1,ROUND(B{row}/D{fr}*1000,0),0)", float(ik["gross_reach"])),
        (f"=ROUND(F{row}*I{fr}/100,0)", float(ik["target_reach"])),
        (f"=ROUND(G{row}*K{fr},0)", float(ik["unique_reach"])),
        (f"=ROUND(G{row}*M{fr},2)", float(ik["orders"])),
        (f"=ROUND(I{row}*O{fr},2)", float(ik["gmv"])),
        (f"=ROUND(I{row}*R{fr},2)", float(ik["new_orders"])),
        (f"=ROUND(G{row}*T{fr},2)", float(ik["engagements"])),
        (f"=IF(B{row}>D{row},1,0)", ch["initial_cap_violation"]),
        (f"=IF(F{row}>E{row},1,0)", ch["initial_inventory_violation"]),
        (f"=IF(C{row}=0,\"适配剔除\",IF(M{row}=1,\"超渠道上限\",IF(N{row}=1,\"超媒体库存\",\"无硬约束问题\")))", issue)]
    fmts = {2: NUM2, 3: INT, 4: NUM2, 5: INT, 6: INT, 7: INT, 8: INT, 9: NUM2, 10: NUM2, 11: NUM2, 12: NUM2, 13: INT, 14: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 30, 1, "初始合计", bold=True)
initial_sum_map = [(2, INITIAL_SUBMITTED_TOTAL, NUM2), (3, Decimal(len(ELIGIBLE)), INT), (6, INITIAL_TOTALS["gross_reach"], INT), (7, INITIAL_TOTALS["target_reach"], INT), (8, INITIAL_TOTALS["unique_reach"], INT), (9, INITIAL_TOTALS["orders"], NUM2), (10, INITIAL_TOTALS["gmv"], NUM2), (11, INITIAL_TOTALS["new_orders"], NUM2), (12, INITIAL_TOTALS["engagements"], NUM2), (13, Decimal(INITIAL_CAP_VIOLATIONS), INT), (14, Decimal(INITIAL_INVENTORY_VIOLATIONS), INT)]
for col, val, fmt in initial_sum_map:
    L = get_column_letter(col); put(ws, 30, col, (f"=SUM({L}22:{L}29)", float(val)), fmt=fmt, bold=True)
put(ws, 32, 1, "初始合格提案合计", bold=True); put(ws, 32, 2, ("=SUMIF(C22:C29,1,B22:B29)", float(INITIAL_ELIGIBLE_TOTAL)), fmt=NUM2)
put(ws, 32, 3, "初始提案总差", bold=True); put(ws, 32, 4, ("=ROUND(B30-'方案总览'!$B$5,2)", float(INITIAL_TOTAL_GAP)), fmt=NUM2)
put(ws, 32, 5, "合格提案缺口", bold=True); put(ws, 32, 6, ("=ROUND(B32-'方案总览'!$B$5,2)", float(INITIAL_ELIGIBLE_GAP)), fmt=NUM2)
autowidth(ws, [12, 26, 16, 14, 14, 16, 14, 12, 14, 18, 12, 18, 14, 14, 12, 16, 12, 12, 14, 14, 16, 14, 12, 12, 12, 16, 18]); wrap_all(ws, 1); ws.freeze_panes = "A9"

# Content calendar sheet
ws = wb.create_sheet("内容日历编排")
ws.cell(1, 1, f"{ENTITY} · 新品上市内容日历编排与撞期消解").font = TF; ws.merge_cells("A1:Y1")
put(ws, 3, 1, "排期规则", bold=True); put(ws, 3, 2, "同渠道同日≤1条；主视觉全渠道同日≤1条；阶段窗口不得错位；线下快闪仅周末；优先级低者改期或合并")
headers = ["内容ID", "阶段", "渠道", "计划日期", "内容类型", "主题", "受众层", "优先级", "负责人", "阶段开始", "阶段结束", "初始同渠道低优先计数", "初始主视觉低优先计数", "初始阶段合规", "初始线下合规", "初始冲突标记", "处置结论", "最终日期", "合并目标", "最终同渠道计数", "最终主视觉计数", "最终阶段合规", "最终线下合规", "最终冲突标记", "处置说明"]
for j, h in enumerate(headers, 1): put(ws, 5, j, h, bold=True, fill=HDR)
for idx, c in enumerate(CONTENT):
    row = 6 + idx
    vals = [c["id"], c["phase"], c["channel"], c["planned_date"], c["type"], c["theme"], c["segment"], c["priority"], c["owner"], c["phase_start"], c["phase_end"],
        (f"=COUNTIFS($C$6:$C$29,C{row},$D$6:$D$29,D{row},$H$6:$H$29,\"<{c['priority']}\")", c["planned_channel_lower_count"]),
        (f"=IF(E{row}=\"主视觉\",COUNTIFS($D$6:$D$29,D{row},$E$6:$E$29,\"主视觉\",$H$6:$H$29,\"<{c['priority']}\"),0)", c["planned_hero_lower_count"]),
        (f"=IF(AND(D{row}>=J{row},D{row}<=K{row}),1,0)", c["planned_phase_valid"]),
        (f"=IF(C{row}=\"线下母婴连锁快闪\",IF(WEEKDAY(D{row},2)>=6,1,0),1)", c["planned_offline_valid"]),
        (f"=IF(OR(L{row}>0,M{row}>0,N{row}=0,O{row}=0),1,0)", c["initial_violation"]),
        c["disposition"], c["final_date"], c["merge_target"],
        (f"=IF(Q{row}=\"合并\",0,COUNTIFS($C$6:$C$29,C{row},$R$6:$R$29,R{row},$Q$6:$Q$29,\"<>合并\"))", c["final_channel_date_count"]),
        (f"=IF(OR(Q{row}=\"合并\",E{row}<>\"主视觉\"),0,COUNTIFS($R$6:$R$29,R{row},$E$6:$E$29,\"主视觉\",$Q$6:$Q$29,\"<>合并\"))", c["final_hero_count"]),
        (f"=IF(Q{row}=\"合并\",1,IF(AND(R{row}>=J{row},R{row}<=K{row}),1,0))", c["final_phase_valid"]),
        (f"=IF(Q{row}=\"合并\",1,IF(C{row}=\"线下母婴连锁快闪\",IF(WEEKDAY(R{row},2)>=6,1,0),1))", c["final_offline_valid"]),
        (f"=IF(Q{row}=\"合并\",0,IF(OR(T{row}>1,U{row}>1,V{row}=0,W{row}=0),1,0))", c["final_conflict"]),
        c["note"]]
    fmts = {4: "yyyy-mm-dd", 8: INT, 10: "yyyy-mm-dd", 11: "yyyy-mm-dd", 12: INT, 13: INT, 14: INT, 15: INT, 16: INT, 18: "yyyy-mm-dd", 20: INT, 21: INT, 22: INT, 23: INT, 24: INT}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 31, 1, "内容日历闭合", bold=True); ws.merge_cells("A31:H31")
for j, h in enumerate(["统计项", "数量", "占比/校验", "说明"], 1): put(ws, 32, j, h, bold=True, fill=HDR)
content_stats_rows = [
    ("候选内容", "=COUNTA(A6:A29)", CONTENT_TOTAL, "24条候选"),
    ("初始受影响内容", "=SUM(P6:P29)", CONTENT_AFFECTED, "撞期/错阶段/非周末唯一计数"),
    ("原排期保留", "=COUNTIF(Q6:Q29,\"原排期保留\")", CONTENT_RETAINED, "无冲突保留"),
    ("改期", "=COUNTIF(Q6:Q29,\"改期\")", CONTENT_MOVED, "4条改期"),
    ("合并", "=COUNTIF(Q6:Q29,\"合并\")", CONTENT_MERGED, "I20并入I13"),
    ("最终排期", "=B35+B36", CONTENT_SCHEDULED, "保留+改期"),
    ("最终冲突", "=SUM(X6:X29)", CONTENT_FINAL_CONFLICTS, "必须为0"),
]
for row, (name, formula, val, note) in enumerate(content_stats_rows, 33):
    put(ws, row, 1, name); put(ws, row, 2, (formula, val), fmt=INT); put(ws, row, 3, (f"=B{row}/$B$33", val / CONTENT_TOTAL), fmt=PCT6); put(ws, row, 4, note)
put(ws, 41, 1, "候选闭合差", bold=True); put(ws, 41, 2, ("=B35+B36+B37-B33", 0), fmt=INT)
put(ws, 41, 3, "排期闭合差", bold=True); put(ws, 41, 4, ("=B38+B37-B33", 0), fmt=INT)
autowidth(ws, [10, 12, 24, 14, 12, 34, 10, 10, 18, 14, 14, 16, 16, 14, 14, 14, 12, 14, 12, 16, 16, 14, 14, 14, 46]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# Risk and unified messaging sheet
ws = wb.create_sheet("风险预案与口径")
ws.cell(1, 1, f"{ENTITY} · 风险预案触发、演练状态与统一口径").font = TF; ws.merge_cells("A1:P1")
put(ws, 3, 1, "预案资源池", bold=True); put(ws, 3, 2, ("=SUM(M6:M12)", float(RISK_RESERVE_SUM)), fmt=NUM2)
put(ws, 3, 3, "资源池勾稽差", bold=True); put(ws, 3, 4, ("=ROUND(B3-'方案总览'!B6,2)", 0.0), fmt=NUM2)
headers = ["风险ID", "风险事件", "监测指标", "比较符", "阈值", "单位", "预案演练值", "触发边界", "触发标记", "演练状态", "SLA小时", "主责岗位", "预案资源上限", "响应动作", "统一回应口径", "边界说明"]
for j, h in enumerate(headers, 1): put(ws, 5, j, h, bold=True, fill=HDR)
status_formulas = {
    "R01": lambda r: f"=IF(G{r}<10,\"已触发\",IF(G{r}<=12,\"预警\",\"未触发\"))",
    "R02": lambda r: f"=IF(G{r}>0,\"已触发\",\"未触发\")",
    "R03": lambda r: f"=IF(G{r}>=0.03,\"已触发\",IF(G{r}>=0.02,\"预警\",\"未触发\"))",
    "R04": lambda r: f"=IF(G{r}>0,\"已触发\",\"未触发\")",
    "R05": lambda r: f"=IF(G{r}>0.2,\"已触发\",IF(G{r}>=0.19,\"预警\",\"未触发\"))",
    "R06": lambda r: f"=IF(G{r}>=3,\"已触发\",IF(G{r}=2,\"预警\",\"未触发\"))",
    "R07": lambda r: f"=IF(G{r}>0,\"已触发\",\"未触发\")",
}
trigger_formulas = {
    "R01": lambda r: f"=IF(G{r}<10,1,0)", "R02": lambda r: f"=IF(G{r}>0,1,0)", "R03": lambda r: f"=IF(G{r}>=0.03,1,0)",
    "R04": lambda r: f"=IF(G{r}>0,1,0)", "R05": lambda r: f"=IF(G{r}>0.2,1,0)", "R06": lambda r: f"=IF(G{r}>=3,1,0)", "R07": lambda r: f"=IF(G{r}>0,1,0)",
}
for idx, r in enumerate(RISKS):
    row = 6 + idx
    vals = [r["id"], r["event"], r["metric"], r["comparator"], float(r["threshold"]), r["unit"], float(r["drill_value"]), r["boundary"],
            (trigger_formulas[r["id"]](row), r["triggered"]), (status_formulas[r["id"]](row), r["status"]),
            r["sla"], r["owner"], float(r["reserve"]), r["action"], r["response"], r["boundary"]]
    pctrow = r["unit"] == "百分比"
    fmts = {5: PCT6 if pctrow else NUM2, 7: PCT6 if pctrow else NUM2, 9: INT, 11: INT, 13: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 14, 1, "风险状态闭合", bold=True)
put(ws, 14, 2, ("=COUNTIF(J6:J12,\"已触发\")", RISK_TRIGGERED), fmt=INT)
put(ws, 14, 3, ("=COUNTIF(J6:J12,\"预警\")", RISK_WATCH), fmt=INT)
put(ws, 14, 4, ("=COUNTIF(J6:J12,\"未触发\")", RISK_UNTRIGGERED), fmt=INT)
put(ws, 14, 5, ("=B14+C14+D14-COUNTA(A6:A12)", 0), fmt=INT)
put(ws, 17, 1, "统一口径矩阵", bold=True); ws.merge_cells("A17:F17")
for j, h in enumerate(["口径类型", "允许表达", "证据/约束", "禁用或替代", "复核频率", "责任岗位"], 1): put(ws, 18, j, h, bold=True, fill=HDR)
claim_rows = [
    ["核心主张", "轻装出行，安心贴护", "只表达场景与照护感受，不承诺绝对安全", "禁用零风险、绝对安全", "每次上刊前", "品牌传播策略经理"],
    ["轻量折叠", "单手折叠，便携收纳", "产品结构和实测视频", "禁用行业最轻", "每次上刊前", "内容运营"],
    ["亲肤材质", "亲肤接触面通过皮肤刺激测试", "引用检测报告编号和适用部位", "禁用治疗红屁屁、修复皮肤问题", "每次上刊前", "内容运营"],
    ["分区收纳", "分区收纳，适配推车、车载和短途出行", "容量实测和场景演示", "禁用一箱解决所有出行问题", "每次上刊前", "内容运营"],
    ["价格权益", "上市期价格与权益以旗舰店页面实时展示为准", "跨渠道同日复核，不一致即冻结素材", "禁用全网最低、错过再无", "每日", "电商运营"],
]
for row, vals in enumerate(claim_rows, 19):
    for j, v in enumerate(vals, 1): put(ws, row, j, v)
autowidth(ws, [10, 26, 26, 10, 14, 12, 14, 54, 12, 12, 10, 20, 16, 64, 64, 54]); wrap_all(ws, 1); ws.freeze_panes = "A6"

# Closure validation sheet
ws = wb.create_sheet("交付闭合校验")
ws.cell(1, 1, f"{ENTITY} · 整合传播方案交付闭合校验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
closure_rows = [
    ("媒体预算分配", "=SUM('预算分配'!R6:R13)", float(ALLOCATED_TOTAL), "='方案总览'!B5", float(MEDIA_BUDGET), "最终媒体预算=4800000.00"),
    ("方案总预算", "='方案总览'!B5+'方案总览'!B6", float(TOTAL_SCHEME_BUDGET), "='方案总览'!B7", float(TOTAL_SCHEME_BUDGET), "媒体预算+风险资源池"),
    ("渠道计数", "=SUM('受众与渠道组合'!O12:O19)+COUNTIF('受众与渠道组合'!O12:O19,0)", len(CHANNEL_INPUT), "=COUNTA('受众与渠道组合'!A12:A19)", len(CHANNEL_INPUT), "适配通过+剔除=候选渠道"),
    ("受众权重", "=SUM('受众与渠道组合'!D4:D7)", 100.0, "=100", 100.0, "人群权重合计100"),
    ("首轮再分配", "=SUM('预算分配'!K6:K13)", float(EXCESS0), "=SUM('预算分配'!H6:H13)", float(EXCESS0), "首轮溢出=首轮再分配"),
    ("二次再分配", "=SUM('预算分配'!P6:P13)", float(EXCESS1), "=SUM('预算分配'!M6:M13)", float(EXCESS1), "二次溢出=二次再分配"),
    ("最终KPI闭合数", "='目标分解与KPI级联'!B15", FINAL_KPI_PASS, "=4", 4, "四项KPI全部闭合"),
    ("最终上限超限", "=COUNTIF('预算分配'!U6:U13,\"超限\")", 0, "=0", 0, "渠道上限硬约束"),
    ("最终库存超限", "=COUNTIF('KPI测算与返工'!H9:H16,\"超限\")", FINAL_INVENTORY_VIOLATIONS, "=0", 0, "媒体库存硬约束"),
    ("内容候选闭合", "=COUNTIF('内容日历编排'!Q6:Q29,\"原排期保留\")+COUNTIF('内容日历编排'!Q6:Q29,\"改期\")+COUNTIF('内容日历编排'!Q6:Q29,\"合并\")", CONTENT_TOTAL, "=COUNTA('内容日历编排'!A6:A29)", CONTENT_TOTAL, "保留+改期+合并=候选"),
    ("内容排期闭合", "=COUNTIF('内容日历编排'!Q6:Q29,\"原排期保留\")+COUNTIF('内容日历编排'!Q6:Q29,\"改期\")+COUNTIF('内容日历编排'!Q6:Q29,\"合并\")", CONTENT_TOTAL, "=COUNTA('内容日历编排'!A6:A29)", CONTENT_TOTAL, "排期23+合并1=候选24"),
    ("最终日历冲突", "=SUM('内容日历编排'!X6:X29)", CONTENT_FINAL_CONFLICTS, "=0", 0, "最终零冲突"),
    ("风险状态闭合", "=COUNTIF('风险预案与口径'!J6:J12,\"已触发\")+COUNTIF('风险预案与口径'!J6:J12,\"预警\")+COUNTIF('风险预案与口径'!J6:J12,\"未触发\")", RISK_TOTAL, "=COUNTA('风险预案与口径'!A6:A12)", RISK_TOTAL, "已触发+预警+未触发=风险总数"),
    ("风险资源池", "=SUM('风险预案与口径'!M6:M12)", float(RISK_RESERVE_SUM), "='方案总览'!B6", float(RISK_RESERVE_TOTAL), "预案资源上限合计=600000.00"),
]
for row, (name, lf, lv, rf, rv, note) in enumerate(closure_rows, 4):
    put(ws, row, 1, name); put(ws, row, 2, (lf, lv), fmt=NUM2); put(ws, row, 3, (rf, rv), fmt=NUM2)
    put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=NUM2); put(ws, row, 5, (f"=IF(ABS(D{row})<0.005,\"通过\",\"失败\")", "通过")); put(ws, row, 6, note)
put(ws, 20, 1, "边界判例复核", bold=True); ws.merge_cells("A20:F20")
for j, h in enumerate(["判例", "实际结果", "判定", "说明"], 1): put(ws, 21, j, h, bold=True, fill=HDR)
boundary_rows = [
    ["KPI级联不闭合返工", ("='目标分解与KPI级联'!B14", INITIAL_KPI_FAIL), "3项未闭合后返工", "K2/K3/K4从初始缺口转为最终闭合"],
    ["内容日历撞期", ("=SUM('内容日历编排'!P6:P29)", CONTENT_AFFECTED), "5条受影响", "4条改期、1条合并，最终冲突0"],
    ["风险严格/含边界", ("=COUNTIF('风险预案与口径'!J6:J12,\"已触发\")", RISK_TRIGGERED), "3项演练触发", "R03等号含边界触发；R05严格大于20%未触发仅预警"],
    ["渠道上限恰压线", ("=COUNTIF('预算分配'!T6:T13,1)", AT_CAP_FINAL_COUNT), "5条恰压上限", "等于上限不是超限，超过上限才违规"],
]
for row, vals in enumerate(boundary_rows, 22):
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=INT if j == 2 else None)
autowidth(ws, [28, 22, 22, 14, 12, 70]); wrap_all(ws, 1)

# Notes and snapshots sheet
ws = wb.create_sheet("口径说明与快照")
ws.cell(1, 1, f"{ENTITY} · 口径说明与源数据快照").font = TF; ws.merge_cells("A1:K1")
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
notes = [
    ("预算口径", "媒体分配预算4800000.00元与风险预案资源池600000.00元分列；方案总预算5400000.00元"),
    ("目标口径", "唯一触达、归因GMV、新客订单、有效互动四项KPI必须同时闭合；任一缺口<0即返工"),
    ("渠道准入", "渠道适配分=品牌35%+内容30%+转化35%-风险扣分；适配分≥70且合规红线=否"),
    ("预算分配", "受众匹配分×渠道适配分形成权重；单渠道上限触发后按比例再分配"),
    ("内容日历", "同渠道同日、主视觉同日、阶段错位、线下工作日均为初始冲突；改期后必须零冲突"),
    ("风险触发", "比较符含边界或严格边界逐条执行；R03当前恰为3.000000%触发，R05的20.000000%等值不触发"),
    ("平台能力选项数量/顺序以领取时为准", "按form_extra.json索引核对"),
]
for row, (a, b) in enumerate(notes, 4): put(ws, row, 1, a); put(ws, row, 2, b)
ws.cell(13, 1, "渠道输入快照（附件02/03合并只读镜像）").font = TF; ws.merge_cells("A13:K13")
snap_headers = ["渠道ID", "渠道名称", "受众匹配分", "适配分", "适配通过", "单渠道上限", "初始提案预算", "CPM", "媒体库存", "归因转化率", "ROI门槛"]
for j, h in enumerate(snap_headers, 1): put(ws, 14, j, h, bold=True, fill=HDR)
for row, ch in enumerate(CHANNEL_INPUT, 15):
    vals = [ch["id"], ch["name"], float(ch["audience_match"]), float(ch["adaptation_score"]), ch["eligible"], float(ch["cap"]), float(ch["initial_budget"]), float(ch["cpm"]), ch["inventory"], float(ch["conv_rate"]), float(ch["roi_floor"])]
    fmts = {3: NUM2, 4: NUM2, 5: INT, 6: NUM2, 7: NUM2, 8: NUM2, 9: INT, 10: '0.0000', 11: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
ws.cell(25, 1, "内容候选快照（附件04只读镜像）").font = TF; ws.merge_cells("A25:H25")
for j, h in enumerate(["内容ID", "阶段", "渠道", "计划日期", "类型", "主题", "优先级", "处置"], 1): put(ws, 26, j, h, bold=True, fill=HDR)
for row, c in enumerate(CONTENT, 27):
    vals = [c["id"], c["phase"], c["channel"], c["planned_date"], c["type"], c["theme"], c["priority"], c["disposition"]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt="yyyy-mm-dd" if j == 4 else INT if j == 7 else None)
ws.cell(53, 1, "风险输入快照（附件05只读镜像）").font = TF; ws.merge_cells("A53:H53")
for j, h in enumerate(["风险ID", "风险事件", "指标", "比较符", "阈值", "演练值", "SLA", "资源上限"], 1): put(ws, 54, j, h, bold=True, fill=HDR)
for row, r in enumerate(RISKS, 55):
    vals = [r["id"], r["event"], r["metric"], r["comparator"], float(r["threshold"]), float(r["drill_value"]), r["sla"], float(r["reserve"])]
    pctrow = r["unit"] == "百分比"
    fmts = {5: PCT6 if pctrow else NUM2, 6: PCT6 if pctrow else NUM2, 7: INT, 8: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [18, 28, 26, 12, 16, 16, 16, 14, 16, 16, 14]); wrap_all(ws, 1)

# Save and independent readback validation.
deliverable_name = "婴童出行系列新品上市整合传播方案.xlsx"
path = os.path.join(DEL, deliverable_name)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# Recompute core decisions from read-back evidence.
budget_ws = wv["预算分配"]
assert round(sum(budget_ws.cell(r, 18).value for r in range(6, 14)), 2) == float(MEDIA_BUDGET)
assert all(budget_ws.cell(r, 21).value == "通过" for r in range(6, 13))
kpi_ws = wv["KPI测算与返工"]
assert round(kpi_ws["P17"].value, 2) == float(FINAL_TOTALS["gmv"])
assert wv["目标分解与KPI级联"]["B15"].value == FINAL_KPI_PASS
assert wv["内容日历编排"]["B39"].value == CONTENT_FINAL_CONFLICTS
assert all(wv["交付闭合校验"].cell(r, 4).value == 0 for r in range(4, 18))
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
CHANNEL_ALLOC = {c["id"]: float(c["final_budget"]) for c in CHANNEL_INPUT}
CHANNEL_SHARE = {c["id"]: pct6(c["budget_share"]) for c in CHANNEL_INPUT}
CHANNEL_KPI = {c["id"]: dict(final_budget=float(c["final_budget"]), budget_share=float(c["budget_share"]), cap_utilization=float(c["cap_utilization"]), target_reach=float(c["final_kpi"]["target_reach"]), unique_reach=float(c["final_kpi"]["unique_reach"]), orders=float(c["final_kpi"]["orders"]), gmv=float(c["final_kpi"]["gmv"]), roi=float(c["final_kpi"]["roi"]), new_orders=float(c["final_kpi"]["new_orders"]), engagements=float(c["final_kpi"]["engagements"]), kpi_status=c["kpi_status"]) for c in CHANNEL_INPUT}
OBJECTIVE_STATS = {o["id"]: dict(name=o["name"], target=float(o["target"]), initial=float(o["initial"]), final=float(o["final"]), initial_gap=float(o["initial_gap"]), final_gap=float(o["final_gap"]), initial_attain_pct6=pct6(o["initial_attain"]), final_attain_pct6=pct6(o["final_attain"]), initial_status=o["initial_status"], final_status=o["final_status"]) for o in OBJECTIVES}
CLOSURE_DIFFS = {
    "media_budget": float(ALLOCATED_TOTAL - MEDIA_BUDGET),
    "scheme_budget": float(MEDIA_BUDGET + RISK_RESERVE_TOTAL - TOTAL_SCHEME_BUDGET),
    "channel_count": len(ELIGIBLE) + len(EXCLUDED) - len(CHANNEL_INPUT),
    "audience_weight": float(sum((s[3] for s in SEGMENTS), Decimal(0)) - D(100)),
    "first_redistribution": float(sum((c["redist1"] for c in CHANNEL_INPUT), Decimal(0)) - EXCESS0),
    "second_redistribution": float(sum((c["redist2"] for c in CHANNEL_INPUT), Decimal(0)) - EXCESS1),
    "content_candidates": CONTENT_RETAINED + CONTENT_MOVED + CONTENT_MERGED - CONTENT_TOTAL,
    "content_schedule": CONTENT_SCHEDULED + CONTENT_MERGED - CONTENT_TOTAL,
    "risk_status": RISK_TRIGGERED + RISK_WATCH + RISK_UNTRIGGERED - RISK_TOTAL,
    "risk_reserve": float(RISK_RESERVE_SUM - RISK_RESERVE_TOTAL),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

skill_desc = "整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。"
roles = "品牌传播策略经理、整合营销总监、CRM经理、电商运营、内容运营、媒体投放"
ability_options = "传播目标分解 ||| 受众分层与渠道组合 ||| 预算分配与KPI级联 ||| 内容日历编排 ||| 风险预案与统一口径 ||| 整合传播方案交付 [6/6]"

fmt_money = lambda x: f"{float(x):.2f}"
fmt_int = lambda x: f"{int(x)}"
initial_fail_names = "、".join(o["name"] for o in OBJECTIVES if o["initial_status"] != "闭合")
final_margin_text = f"唯一触达超出{fmt_int(FINAL_TOTALS['unique_reach'] - D(REACH_TARGET))}人，归因GMV超出{fmt_money(FINAL_TOTALS['gmv'] - GMV_TARGET)}元，新客订单超出{fmt_money(FINAL_TOTALS['new_orders'] - NEW_ORDER_TARGET)}单，有效互动超出{fmt_money(FINAL_TOTALS['engagements'] - ENGAGEMENT_TARGET)}次"

prompt = f"""你是{ENTITY}品牌传播策略经理。2026-03-20，公司启动婴童出行系列新品上市整合传播方案编制，上市日为2026-05-06，传播节奏为预热期2026-04-20至2026-05-05、上市爆发期2026-05-06至2026-05-19、延续转化期2026-05-20至2026-06-08。方案需在媒体分配预算4800000.00元与风险预案资源池600000.00元约束下，输出可执行、可复算、可交付的《婴童出行系列新品上市整合传播方案.xlsx》。

现提供：附件01新品上市传播任务书与编制规则；附件02受众分层与渠道评估输入；附件03预算与KPI测算基准；附件04候选内容日历与排期约束；附件05风险监测与统一口径输入。

请完成：①分解传播目标，建立唯一目标受众触达24000000人、归因GMV8800000.00元、新客订单15000单、有效互动量800000次的级联关系，复算渠道初始提案底部汇总；若任一KPI缺口小于0，必须标记“未闭合返工”，不得直接下调目标；②按4个人群层和8个候选渠道复算受众匹配分、渠道适配分与合规准入，合规红线或适配分不足不得进入组合；③按受众匹配×渠道适配权重分配媒体预算，执行单渠道上限、溢出再分配、恰压线含边界和预算勾稽，保留返工前后对照；④按统一公式测算理论毛触达、目标受众触达、唯一触达、订单、归因GMV、ROI、新客订单和有效互动，校验媒体库存和渠道ROI门槛，说明初始KPI级联不闭合如何经一次返工闭合；⑤编排24条候选内容日历，识别同渠道同日、主视觉同日、阶段错位和线下非周末排期，按优先级保留、改期或合并，最终不得有撞期；⑥建立7类风险预案，逐项写清触发指标、比较符、含边界或严格边界、SLA、主责、资源上限和统一回应口径；⑦输出方案交付闭合校验，所有计数与金额勾稽差为0。

注意：本题是制定整合传播方案，不是投放后复盘，也不是单纯预算分配。不得使用外部资料；所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；渠道、内容和风险计数必须闭合，平台能力选项数量/顺序以领取时为准。"""

golden = f"""《婴童出行系列新品上市整合传播方案》目标结论
（{ENTITY} · 规划基准日2026-03-20 · 上市日2026-05-06）

一、总体方案结论
方案采用“内容种草+直播爆发+货架承接+私域沉淀+线下体验+社区心智”组合。8个候选渠道中7个适配通过、1个因合规红线剔除；媒体分配预算4800000.00元全部闭合，风险预案资源池600000.00元单列，方案总预算5400000.00元，媒体与总预算勾稽差均为0.00元。最终KPI四项全部闭合：{final_margin_text}。

二、传播目标分解与KPI级联返工
初始渠道提案合计4830000.00元，其中适配合格提案4580000.00元、合规剔除渠道提案250000.00元；初始提案总差为超预算30000.00元，合格提案相对媒体预算缺口为-220000.00元。初始底部汇总唯一触达26583650人已达标，但归因GMV8219387.94元、新客订单14571.49单、有效互动755078.04次分别低于目标580612.06元、428.51单、44921.96次，3项KPI级联未闭合，必须返工。一次返工后最终底部汇总为唯一触达28148044人、归因GMV9142768.38元、新客订单16284.11单、有效互动852991.03次，四项全部闭合。

三、受众分层与渠道组合
受众层为0-1岁新手父母42%、1-3岁学步家庭32%、3-6岁亲子家庭16%、祖辈协同照护者10%，权重合计100。渠道适配分按品牌35%+内容30%+转化35%-风险扣分计算，受众匹配分按人群权重加权。C01小红书、C02抖音、C03天猫、C04京东、C05微信私域、C06线下快闪、C07电梯媒体进入组合；C08亲子垂媒因合规红线剔除。

四、预算分配与KPI结果
媒体预算最终分配为C01 920843.64元、C02 979156.36元、C03 800000.00元、C04 650000.00元、C05 450000.00元、C06 550000.00元、C07 450000.00元、C08 0.00元，合计4800000.00元。首轮C04/C05/C06/C07触顶，溢出467651.45元；C03二次触顶，溢出54704.29元再分配给C01/C02。最终C03至C07五渠道恰压上限但不超限。最终全渠道理论毛触达50091617、目标受众触达35776535、唯一触达28148044、预期订单27621.52单、归因GMV9142768.38元，整体ROI1.9047。C01 ROI1.2356和C07 ROI0.6188为压线判例，但均高于各自门槛1.20和0.60；最终库存超限0条、渠道上限超限0条。

五、内容日历编排
24条候选内容中，19条原排期保留、4条改期、1条合并，最终排期23条。初始唯一受影响内容5条：I04线下活动排在周五改到2026-04-25周六，I08与I07主视觉同日改到2026-05-02，I09阶段错位改到2026-05-06，I15与I14同渠道同日改到2026-05-09，I20与I13同渠道同日且主题相邻并入I13。最终同渠道同日冲突0、主视觉同日冲突0、阶段错位0、线下工作日排期0。

六、风险预案与统一口径
7类风险预案资源池合计600000.00元。预案演练状态为已触发3项、预警2项、未触发2项：R02未过审核心素材1条触发，R03负面声量占比恰为3.000000%按含边界触发，R07跨渠道口径不一致2项触发；R01库存覆盖12天预警，R05CPM上涨19.600000%预警但未达严格大于20.000000%的触发边界；R04/R06未触发。统一口径为“轻装出行，安心贴护”，只允许使用已备案的轻量折叠、亲肤测试、分区收纳和旗舰店实时价格证据，禁用绝对安全、治疗功效和最低价表达。

七、交付要求
交付物须保留目标级联、返工前后对照、受众渠道矩阵、两轮预算再分配、渠道KPI、内容日历冲突消解、风险触发边界、统一口径和交付闭合校验。所有金额、计数、百分比均可由附件01~05独立复算，勾稽差为0.00。"""

steps = [
    "锁定输入口径：确认上市节奏、媒体预算4800000.00元、风险资源池600000.00元、四项KPI目标和三阶段日期边界，禁止使用外部资料或下调目标。",
    "分解目标并诊断返工：按渠道初始提案自底向上复算唯一触达、归因GMV、新客订单和有效互动，标记K2/K3/K4未闭合，保留缺口和返工原因。",
    "复算受众与渠道准入：用4层受众权重计算渠道受众匹配分，用品牌/内容/转化/风险扣分计算适配分，剔除合规红线渠道C08。",
    "执行预算分配：按受众匹配×适配分权重分配媒体预算，处理首轮4渠道触顶、C03二次触顶和恰压上限，验证分配合计、溢出再分配和上限勾稽差均为0。",
    "测算渠道KPI：逐渠道计算理论毛触达、目标受众触达、唯一触达、订单、GMV、ROI、新客和互动，校验媒体库存、最低触达和ROI门槛，形成返工后闭合证据。",
    "编排内容日历：对24条候选内容检查同渠道同日、主视觉同日、阶段窗口和线下周末规则，按优先级执行保留、4条改期、1条合并，复核最终零冲突。",
    "建立风险与统一口径：逐项写明7类风险的指标、比较符、阈值、严格/含边界、SLA、主责和资源上限；把核心主张、证据点、禁用表达和价格口径同步到所有渠道。",
    "完成交付闭合：核对渠道计数、受众权重、预算、KPI、内容、风险和资源池所有勾稽差，输出含真实公式与OOXML缓存的方案工作簿。",
]

rubrics = [
    ["传播目标分解完整且级联关系正确","必须建立唯一触达24000000人、归因GMV8800000.00元、新客订单15000单、有效互动800000次四项目标，并区分L0/L1层级","目标分解决定渠道组合的验收方向，不能用曝光、GMV或互动单一指标替代完整传播目标","附件01目标与级联规则、交付物目标分解与KPI级联","四项目标值与最终状态全部正确；最终闭合4/4，容差±0","允许调整呈现顺序，但四项目标、单位、底部汇总和缺口必须齐全","只写品牌声量或销售目标、不给出四项量化目标——目标分解失败"],
    ["初始KPI不闭合识别与返工逻辑正确","初始底部汇总须识别归因GMV短580612.06元、新客订单短428.51单、有效互动短44921.96次，共3项未闭合返工；唯一触达初始已达标","KPI级联的核心判例是发现初始渠道提案不能支撑目标并返工，而不是直接接受提案或下调目标","附件03初始提案输入、交付物目标分解与KPI级联/KPI测算与返工","初始未闭合数=3；初始GMV8219387.94、新客14571.49、互动755078.04，容差金额±0.01、数量±0.01","允许用表格或桥接图展示，但必须保留初始与最终两套底部汇总","把初始提案当最终方案、漏算缺口或直接把目标调低——返工判例失败"],
    ["受众分层与渠道组合准入正确","4层受众权重须为42/32/16/10且合计100；8个候选渠道中7个通过、C08因合规红线剔除","受众权重和渠道准入决定预算权重，红线渠道进入组合会破坏方案可执行性","附件02受众分层与渠道评估输入、交付物受众与渠道组合","受众匹配分为72.68/76.28/71.16/68.52/69.76/70.08/64.16/66.32；适配通过7、剔除1，容差±0.01","允许增加人群洞察解释，但不得改变互斥权重或让红线渠道保留预算","人群权重不闭合、用简单平均替代加权、保留C08预算——组合准入失败"],
    ["预算分配、上限与再分配计算正确","最终预算须为C01 920843.64、C02 979156.36、C03 800000.00、C04 650000.00、C05 450000.00、C06 550000.00、C07 450000.00、C08 0.00，合计4800000.00","新品上市预算必须同时满足战略权重和渠道上限；溢出预算要按规则再分配，不能超分或未分","附件03渠道预算输入、交付物预算分配","首轮溢出467651.45元、二次溢出54704.29元；媒体勾稽差0.00，容差±0.01","允许增加预算情景说明，但不得突破单渠道上限或改变两轮再分配顺序","直接平均分配、漏掉二次触顶、把恰压上限误判超限或预算合计不等——预算分配失败"],
    ["渠道KPI测算与库存/ROI校验正确","最终须算出理论毛触达50091617、目标受众触达35776535、唯一触达28148044、订单27621.52单、归因GMV9142768.38元、整体ROI1.9047；库存超限0","KPI测算必须把预算转化为可验证结果，并受媒体库存、最低触达和ROI门槛约束","附件03媒介成本转化基准、交付物KPI测算与返工","分渠道C01 ROI1.2356、C07 ROI0.6188压线但达标；最终库存超限0，容差ROI±0.0001、金额±0.01","允许使用等价漏斗字段名，但公式链路必须是预算→毛触达→目标触达→唯一触达/订单/GMV","只抄目标值、把超库存触达计入或漏算ROI门槛——KPI测算失败"],
    ["内容日历撞期识别与消解正确","24条候选中须识别5条唯一受影响内容；最终19条保留、4条改期、1条合并、23条进入排期，最终冲突0","内容日历是跨渠道协同的执行层，撞期会导致主视觉抢量、渠道重复和阶段资源浪费","附件04候选内容日历与排期约束、交付物内容日历编排","I04/I08/I09/I15改期、I20并入I13；最终同渠道同日、主视觉同日、阶段错位、线下工作日均为0，容差±0","允许采用不同日历版式，但冲突规则、优先级和最终日期必须一致","只列漂亮日历不查冲突、双主视觉同日、线下活动仍在工作日——日历编排失败"],
    ["风险预案触发条件与边界正确","7类风险均须给出指标、比较符、阈值、SLA、主责和资源上限；演练状态为已触发3、预警2、未触发2，资源池600000.00元闭合","风险预案的价值在于可触发、可执行，不是泛泛写‘关注舆情’；严格边界和含边界必须区分","附件05风险监测与统一口径输入、交付物风险预案与口径","R03负面占比恰为3.000000%触发；R05为19.600000%预警，严格大于20.000000%才触发；容差±0","允许补充更多风险，但7类输入风险不得遗漏，状态分类必须互斥","所有风险都写‘密切关注’、无阈值、把等于阈值一概触发或不触发——预案失败"],
    ["统一口径与合规表达正确","核心主张须统一为轻装出行、安心贴护；轻量折叠、亲肤测试、分区收纳和价格权益必须有证据约束，禁用绝对安全、治疗功效和最低价表达","新品传播跨渠道一致性取决于统一口径，尤其是母婴品类的安全、功效和价格表达","附件05统一口径输入、交付物风险预案与口径","口径类型至少覆盖核心主张、轻量折叠、亲肤材质、分区收纳、价格权益5类，容差±0","允许改写措辞，但不得超出证据范围或引入医疗、绝对化、低价承诺","各渠道各写各的卖点、使用绝对安全/治疗/全网最低等表达——统一口径失败"],
    ["统计闭合、精度与交付完整性正确","渠道8=通过7+剔除1；内容24=保留19+改期4+合并1；风险7=触发3+预警2+未触发2；媒体和总预算勾稽差均为0.00，百分比保留6位","整合传播方案必须可审计，计数与金额闭合是方案能进入审批和执行的前提","交付物交付闭合校验、口径说明与快照","所有勾稽差=0.00；答案附件5份、交付物1份且公式回读一致，容差±0","允许增加更多校验项，但不得改变互斥分类、分母或金额精度","类别重叠、预算尾差非零、百分比只写整数或缺交付校验——统计闭合失败"],
    ["新品上市传播策略洞察与执行建议（加分项）","提出至少1条基于实算结果的策略建议，如优先监控C01/C07压线ROI、用C02/C03承接GMV增量、围绕上市首日直播+货架+私域三板斧复核素材，或对3项已触发风险设定日清机制","加分项考察把量化方案转化为上市执行决策的能力，而不是复述表格","交付物方案总览、KPI测算与返工、风险预案与口径","建议必须引用具体渠道、金额、KPI、日期或风险编号，不得为空泛表述","允许等价洞察，如按三阶段复盘预算消耗、对恰压上限渠道设冻结线","只复述结论、无数据支撑，或建议绕过合规红线投放——不构成加分"],
]

spec = {
    "tid": TID, "s2": "整合营销传播工作流", "s3": "制定整合传播方案", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4, 5],
    "qualification": "8年母婴品牌传播、整合营销与新品上市操盘经验，主导过多轮新品上市整合传播方案、跨渠道预算分配、内容日历编排、KPI级联返工、舆情与合规风险预案；熟悉母婴出行场景的人群分层、渠道组合、媒介库存约束、ROI门槛、统一口径和方案交付审计；能够把渠道输入、候选内容和风险触发条件转化为可执行、可复算、可闭合的新品上市传播方案。",
    "prompt": prompt,
    "attach_list": "附件01_新品上市传播任务书与编制规则.xlsx；附件02_受众分层与渠道评估输入.xlsx；附件03_预算与KPI测算基准.xlsx；附件04_候选内容日历与排期约束.xlsx；附件05_风险监测与统一口径输入.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为新品上市整合传播不是单表预算题。附件01固化目标级联、返工和边界规则；附件02提供4层受众、渠道覆盖、适配评分和合规红线；附件03提供预算上限、初始提案、CPM、媒体库存、转化和KPI门槛；附件04提供24条候选内容、阶段窗口与撞期约束；附件05提供7类风险触发值、严格/含边界、响应动作与统一口径。缺任一附件，目标返工、渠道组合、预算KPI、内容排期或风险预案均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "婴童出行系列新品上市整合传播方案.xlsx（deliverables/，9个工作表：方案总览/目标分解与KPI级联/受众与渠道组合/预算分配/KPI测算与返工/内容日历编排/风险预案与口径/交付闭合校验/口径说明与快照，真实公式含OOXML缓存）",
    "long_attach2": "交付物含9张工作表：总览给出预算、KPI、内容、风险和交付状态；目标级联表保留初始未闭合与最终闭合对照；受众渠道表复算权重、适配和准入；预算表保留两轮上限再分配；KPI表同时展示返工前诊断和返工后测算；内容日历表逐条保留冲突标记、处置和最终复核；风险表给出触发边界、演练状态与统一口径；闭合校验表集中证明计数、金额和边界判例；说明快照表保存源数据镜像。压缩会丢失返工证据链和执行审计性。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "品牌传播策略经理"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "传播目标分解 \\|\\|\\| 受众分层与渠道组合 \\|\\|\\| 预算分配与KPI级联 \\|\\|\\| 内容日历编排 \\|\\|\\| 风险预案与统一口径 \\|\\|\\| 整合传播方案交付 [6/6]"
task_md = f'''---
title: 制定整合传播方案 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定整合传播方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 制定整合传播方案 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 婴童出行系列新品上市。规划基准日2026-03-20，上市日2026-05-06，节奏为预热、上市爆发、延续转化三阶段。任务链路为传播目标分解→受众分层与渠道组合→预算分配与KPI级联→内容日历编排→风险预案与统一口径→方案交付闭合。

## 与同波其他题区隔

- 本题做**新品上市整合传播方案**，不是单纯预算分配，也不是投放后复盘。
- 核心判例是初始KPI级联不闭合后返工、内容日历撞期消解、风险触发严格/含边界。
- 预算分配只是方案的一环；还必须证明受众组合、内容排期、风险口径和执行闭合。
- 场景锚点为婴童出行系列新品上市，不是年度常规传播预算或618大促增量预算。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 媒体分配预算：4800000.00元；风险预案资源池：600000.00元；方案总预算：5400000.00元。
- 渠道：8个候选，适配通过{len(ELIGIBLE)}、剔除{len(EXCLUDED)}；最终媒体预算合计{ALLOCATED_TOTAL:.2f}元，勾稽差{BUDGET_DIFF:.2f}元。
- KPI：初始未闭合{INITIAL_KPI_FAIL}项，最终闭合{FINAL_KPI_PASS}项；最终唯一触达{fmt_int(FINAL_TOTALS['unique_reach'])}人、归因GMV{FINAL_TOTALS['gmv']:.2f}元、新客订单{FINAL_TOTALS['new_orders']:.2f}单、有效互动{FINAL_TOTALS['engagements']:.2f}次。
- 预算边界：首轮触顶{CAP_HIT0_COUNT}个、二次触顶{CAP_HIT1_COUNT}个、最终恰压上限{AT_CAP_FINAL_COUNT}个，最终超限0个。
- 内容：候选{CONTENT_TOTAL}条；保留{CONTENT_RETAINED}、改期{CONTENT_MOVED}、合并{CONTENT_MERGED}；最终排期{CONTENT_SCHEDULED}条，最终冲突{CONTENT_FINAL_CONFLICTS}。
- 风险：{RISK_TOTAL}类；演练已触发{RISK_TRIGGERED}、预警{RISK_WATCH}、未触发{RISK_UNTRIGGERED}；资源池{RISK_RESERVE_SUM:.2f}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_新品上市传播任务书与编制规则.xlsx、附件02_受众分层与渠道评估输入.xlsx、附件03_预算与KPI测算基准.xlsx、附件04_候选内容日历与排期约束.xlsx、附件05_风险监测与统一口径输入.xlsx
- `deliverables/`（1）：婴童出行系列新品上市整合传播方案.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 制定整合传播方案 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定整合传播方案

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 制定整合传播方案 |
| 场景 | 婴童出行系列新品上市：目标分解、受众渠道组合、预算KPI级联、内容日历、风险预案与统一口径 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：传播目标分解、受众分层与渠道组合、预算分配与KPI级联、内容日历编排、风险预案与统一口径、整合传播方案交付。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 规划基准日：2026-03-20；上市日：2026-05-06。
- 阶段：预热2026-04-20至2026-05-05；上市爆发2026-05-06至2026-05-19；延续转化2026-05-20至2026-06-08。
- 媒体分配预算4800000.00元，风险预案资源池600000.00元，方案总预算5400000.00元。
- 四项KPI：唯一目标受众触达24000000人、归因GMV8800000.00元、新客订单15000单、有效互动800000次。
- 初始提案的KPI级联不闭合必须返工；不得直接下调目标。
- 内容日历边界：同渠道同日、主视觉同日、阶段错位、线下非周末。
- 风险触发边界逐条按比较符执行；R03为含边界，R05为严格大于。

## 与同波题目的实质区隔

本题是“制定整合传播方案”P1题。与分配传播渠道预算题相比，本题不只完成预算分配，还要把目标级联、受众组合、内容排期、风险预案和统一口径整合为可交付方案；与核验传播内容一致性题相比，本题发生在上市方案编制阶段，重点是方案设计与前置预防，不是已上线内容的跨渠道一致性巡检。

## 关键数字（stats.json实算）

- 渠道：候选8、适配通过{len(ELIGIBLE)}、剔除{len(EXCLUDED)}；受众权重合计100，闭合差{CLOSURE_DIFFS['audience_weight']}。
- 预算：初始提案{INITIAL_SUBMITTED_TOTAL:.2f}元，其中合格提案{INITIAL_ELIGIBLE_TOTAL:.2f}元、剔除渠道提案{INITIAL_INELIGIBLE_TOTAL:.2f}元；最终分配{ALLOCATED_TOTAL:.2f}元，媒体勾稽差{BUDGET_DIFF:.2f}元。
- 再分配：首轮溢出{EXCESS0:.2f}元、二次溢出{EXCESS1:.2f}元；首轮触顶{CAP_HIT0_COUNT}个、二次触顶{CAP_HIT1_COUNT}个、恰压上限{AT_CAP_FINAL_COUNT}个。
- KPI：初始唯一触达{fmt_int(INITIAL_TOTALS['unique_reach'])}、GMV{INITIAL_TOTALS['gmv']:.2f}、新客{INITIAL_TOTALS['new_orders']:.2f}、互动{INITIAL_TOTALS['engagements']:.2f}；{initial_fail_names}未闭合。
- KPI：最终唯一触达{fmt_int(FINAL_TOTALS['unique_reach'])}、GMV{FINAL_TOTALS['gmv']:.2f}、新客{FINAL_TOTALS['new_orders']:.2f}、互动{FINAL_TOTALS['engagements']:.2f}；最终闭合{FINAL_KPI_PASS}/4。
- 内容：候选{CONTENT_TOTAL}、初始受影响{CONTENT_AFFECTED}、保留{CONTENT_RETAINED}、改期{CONTENT_MOVED}、合并{CONTENT_MERGED}、最终冲突{CONTENT_FINAL_CONFLICTS}。
- 风险：已触发{RISK_TRIGGERED}、预警{RISK_WATCH}、未触发{RISK_UNTRIGGERED}；资源池{RISK_RESERVE_SUM:.2f}元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_新品上市传播任务书与编制规则.xlsx、附件02_受众分层与渠道评估输入.xlsx、附件03_预算与KPI测算基准.xlsx、附件04_候选内容日历与排期约束.xlsx、附件05_风险监测与统一口径输入.xlsx
- deliverables/：婴童出行系列新品上市整合传播方案.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

stats = {
    "tid": TID, "generated_date": TODAY, "plan_date": PLAN_DATE.isoformat(), "launch_date": LAUNCH_DATE.isoformat(),
    "phases": {k: [v[0].isoformat(), v[1].isoformat()] for k, v in PHASES.items()},
    "media_budget": float(MEDIA_BUDGET), "risk_reserve_total": float(RISK_RESERVE_TOTAL), "total_scheme_budget": float(TOTAL_SCHEME_BUDGET),
    "targets": {"unique_reach": REACH_TARGET, "gmv": float(GMV_TARGET), "new_orders": float(NEW_ORDER_TARGET), "engagements": float(ENGAGEMENT_TARGET)},
    "segments": {sid: {"name": name, "population": pop, "weight": float(weight)} for sid, name, pop, weight in SEGMENTS},
    "channel_total": len(CHANNEL_INPUT), "channel_eligible_total": len(ELIGIBLE), "channel_excluded_total": len(EXCLUDED),
    "channel_allocation": CHANNEL_ALLOC, "channel_budget_share_pct6": CHANNEL_SHARE, "channel_kpi": CHANNEL_KPI,
    "allocation_score_sum": float(SCORE_SUM), "first_overflow": float(EXCESS0), "second_overflow": float(EXCESS1),
    "first_cap_hit_count": CAP_HIT0_COUNT, "second_cap_hit_count": CAP_HIT1_COUNT, "final_at_cap_count": AT_CAP_FINAL_COUNT,
    "initial_submitted_total": float(INITIAL_SUBMITTED_TOTAL), "initial_eligible_total": float(INITIAL_ELIGIBLE_TOTAL), "initial_ineligible_total": float(INITIAL_INELIGIBLE_TOTAL),
    "initial_total_gap": float(INITIAL_TOTAL_GAP), "initial_eligible_gap": float(INITIAL_ELIGIBLE_GAP),
    "initial_cap_violations": INITIAL_CAP_VIOLATIONS, "initial_inventory_violations": INITIAL_INVENTORY_VIOLATIONS, "final_inventory_violations": FINAL_INVENTORY_VIOLATIONS,
    "initial_kpi_totals": {k: float(v) for k, v in INITIAL_TOTALS.items()}, "final_kpi_totals": {k: float(v) for k, v in FINAL_TOTALS.items()},
    "final_overall_roi": float(FINAL_ROI), "objectives": OBJECTIVE_STATS, "initial_kpi_fail_count": INITIAL_KPI_FAIL, "final_kpi_pass_count": FINAL_KPI_PASS,
    "kpi_status_counts": dict(KPI_STATUS_CNT),
    "content_total": CONTENT_TOTAL, "content_initial_affected": CONTENT_AFFECTED, "content_retained": CONTENT_RETAINED,
    "content_moved": CONTENT_MOVED, "content_merged": CONTENT_MERGED, "content_scheduled": CONTENT_SCHEDULED,
    "content_final_conflicts": CONTENT_FINAL_CONFLICTS, "content_channel_date_collision_items": CHANNEL_DATE_COLLISION_ITEMS,
    "content_hero_collision_items": HERO_COLLISION_ITEMS, "content_phase_mismatch_items": PHASE_MISMATCH_ITEMS, "content_offline_weekday_items": OFFLINE_WEEKDAY_ITEMS,
    "risk_total": RISK_TOTAL, "risk_triggered": RISK_TRIGGERED, "risk_watch": RISK_WATCH, "risk_untriggered": RISK_UNTRIGGERED,
    "risk_reserve_sum": float(RISK_RESERVE_SUM),
    "closure_differences": CLOSURE_DIFFS,
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits,
}
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0, "formula_semantics_errors": 0, "stats": "tmp/stats.json", "media_budget": float(ALLOCATED_TOTAL), "final_gmv": float(FINAL_TOTALS["gmv"]), "initial_kpi_fail": INITIAL_KPI_FAIL, "final_kpi_pass": FINAL_KPI_PASS, "content_final_conflicts": CONTENT_FINAL_CONFLICTS, "risk_triggered": RISK_TRIGGERED}, ensure_ascii=False))
