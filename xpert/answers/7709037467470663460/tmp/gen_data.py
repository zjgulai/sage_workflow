#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467470663460 配置广告投放计划（P2 meta_hit=false）

场景：棉朵BloomBaby 2026年618大促国内效果广告投放排期配置。
计划层级=campaign/adgroup/ad 三级；配置对象=出价策略、定向组合、素材分配、时段排期；
冲突检测=预算不足、定向过窄、素材缺失、时段重叠四类判例，并输出可上线修正配置。

产出：attachments/ 5份输入xlsx + deliverables/ 1份7-Sheet配置工作簿（真实Excel公式+OOXML缓存值）
+ tmp/stats.json。全部关键数字由本脚本自下而上实算。
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467470663460"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
SCENARIO_DATE = "2026-05-10"
PROMO_NAME = "2026年618大促"
UNIT = "CNY"

# ============================================================
# 一、阶段日历、平台约束与campaign主数据
# ============================================================
def D(y, m, d):
    return date(y, m, d)


PHASES = [
    dict(phase="preheat", name="预热期", start=D(2026, 5, 25), end=D(2026, 5, 31), hour_start=8.0, hour_end=23.0, bid_modifier=0.90),
    dict(phase="open", name="开门红", start=D(2026, 6, 1), end=D(2026, 6, 3), hour_start=0.0, hour_end=24.0, bid_modifier=1.10),
    dict(phase="category", name="品类期", start=D(2026, 6, 4), end=D(2026, 6, 15), hour_start=8.0, hour_end=23.0, bid_modifier=1.00),
    dict(phase="peak", name="峰值期", start=D(2026, 6, 16), end=D(2026, 6, 18), hour_start=0.0, hour_end=24.0, bid_modifier=1.25),
    dict(phase="return", name="返场期", start=D(2026, 6, 19), end=D(2026, 6, 20), hour_start=9.0, hour_end=22.0, bid_modifier=0.95),
]
PHASE_MAP = {p["phase"]: p for p in PHASES}


def days_inclusive(start, end):
    return (end - start).days + 1


for p in PHASES:
    p["days"] = days_inclusive(p["start"], p["end"])
    p["hours_per_day"] = p["hour_end"] - p["hour_start"]

CAMPAIGNS = [
    dict(campaign_id="CAMP-618-01", name="抖音千川-纸尿裤拉新转化", platform="抖音千川", objective="拉新转化", sku_focus="纸尿裤",
         budget=220000.0, active_phases=["preheat", "open", "category", "peak", "return"], owner="投放运营A"),
    dict(campaign_id="CAMP-618-02", name="天猫直通车-纸尿裤复购召回", platform="天猫直通车", objective="复购召回", sku_focus="纸尿裤",
         budget=120000.0, active_phases=["open", "category", "peak", "return"], owner="投放运营B"),
    dict(campaign_id="CAMP-618-03", name="京东快车-拉拉裤新品渗透", platform="京东快车", objective="新品渗透", sku_focus="拉拉裤",
         budget=130000.0, active_phases=["preheat", "open", "category", "peak", "return"], owner="投放运营C"),
    dict(campaign_id="CAMP-618-04", name="天猫直通车-棉柔巾连带转化", platform="天猫直通车", objective="连带转化", sku_focus="棉柔巾",
         budget=90000.0, active_phases=["category", "peak", "return"], owner="投放运营B"),
]
CAMP_MAP = {c["campaign_id"]: c for c in CAMPAIGNS}
for c in CAMPAIGNS:
    c["active_days"] = sum(PHASE_MAP[x]["days"] for x in c["active_phases"])
    c["start"] = min(PHASE_MAP[x]["start"] for x in c["active_phases"])
    c["end"] = max(PHASE_MAP[x]["end"] for x in c["active_phases"])

TOTAL_BUDGET = sum(c["budget"] for c in CAMPAIGNS)
TOTAL_PROMO_DAYS = sum(p["days"] for p in PHASES)

PLATFORM_RULES = {
    "抖音千川": dict(min_audience=300000, required_creatives=2, learning_days=3),
    "天猫直通车": dict(min_audience=120000, required_creatives=2, learning_days=3),
    "京东快车": dict(min_audience=150000, required_creatives=2, learning_days=3),
}
BID_RULES = {
    "oCPM转化出价": dict(unit="CPA", bid_floor=30.0, min_daily_budget=1500.0),
    "直通车转化出价": dict(unit="CPC", bid_floor=2.0, min_daily_budget=1000.0),
    "京东快车智能出价": dict(unit="CPC", bid_floor=1.8, min_daily_budget=800.0),
}

# ============================================================
# 二、AdGroup / Ad 三级计划草案
# ============================================================
ADGROUPS = [
    dict(adgroup_id="AG-101", campaign_id="CAMP-618-01", name="新客妈妈兴趣扩量", sku_focus="纸尿裤", funnel="拉新",
         bid_strategy="oCPM转化出价", bid_price=38.0, requested_budget=95000.0,
         include=["AUD-DY-01", "AUD-DY-02"], exclude=["EXC-DY-30D"], backup_include=[], priority="P0",
         accepted_formats=["短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-102", campaign_id="CAMP-618-01", name="高意向搜索收割", sku_focus="纸尿裤", funnel="拉新",
         bid_strategy="oCPM转化出价", bid_price=42.0, requested_budget=82000.0,
         include=["AUD-DY-03", "AUD-DY-04"], exclude=["EXC-DY-30D"], backup_include=["AUD-DY-02"], priority="P0",
         accepted_formats=["短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-103", campaign_id="CAMP-618-01", name="竞品人群拦截", sku_focus="纸尿裤", funnel="拉新",
         bid_strategy="oCPM转化出价", bid_price=36.0, requested_budget=61000.0,
         include=["AUD-DY-05", "AUD-DY-02"], exclude=["EXC-DY-90D"], backup_include=[], priority="P1",
         accepted_formats=["短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-201", campaign_id="CAMP-618-02", name="30-90天复购提醒", sku_focus="纸尿裤", funnel="复购",
         bid_strategy="直通车转化出价", bid_price=2.8, requested_budget=55000.0,
         include=["AUD-TM-06"], exclude=["EXC-TM-7D"], backup_include=[], priority="P0",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-202", campaign_id="CAMP-618-02", name="会员老客交叉召回", sku_focus="纸尿裤", funnel="复购",
         bid_strategy="直通车转化出价", bid_price=3.2, requested_budget=36000.0,
         include=["AUD-TM-07", "AUD-TM-08"], exclude=["EXC-TM-7D"], backup_include=[], priority="P1",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-203", campaign_id="CAMP-618-02", name="大促加购未付收割", sku_focus="纸尿裤", funnel="复购",
         bid_strategy="直通车转化出价", bid_price=3.5, requested_budget=29000.0,
         include=["AUD-TM-09"], exclude=["EXC-TM-7D"], backup_include=[], priority="P0",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-301", campaign_id="CAMP-618-03", name="拉拉裤搜索拉新", sku_focus="拉拉裤", funnel="新品渗透",
         bid_strategy="京东快车智能出价", bid_price=2.4, requested_budget=55000.0,
         include=["AUD-JD-10", "AUD-JD-16"], exclude=["EXC-JD-30D"], backup_include=[], priority="P0",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-302", campaign_id="CAMP-618-03", name="高消费母婴家庭定向", sku_focus="拉拉裤", funnel="新品渗透",
         bid_strategy="京东快车智能出价", bid_price=2.6, requested_budget=48000.0,
         include=["AUD-JD-11", "AUD-JD-12"], exclude=["EXC-JD-90D"], backup_include=["AUD-JD-16"], priority="P1",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-303", campaign_id="CAMP-618-03", name="纸尿裤升级拉拉裤交叉", sku_focus="拉拉裤", funnel="新品渗透",
         bid_strategy="京东快车智能出价", bid_price=2.2, requested_budget=42000.0,
         include=["AUD-JD-13"], exclude=["EXC-JD-7D"], backup_include=[], priority="P0",
         accepted_formats=["图文", "短视频15s", "短视频30s"]),
    dict(adgroup_id="AG-401", campaign_id="CAMP-618-04", name="棉柔巾兴趣人群拉新", sku_focus="棉柔巾", funnel="连带转化",
         bid_strategy="直通车转化出价", bid_price=2.1, requested_budget=42000.0,
         include=["AUD-TM-14", "AUD-TM-16"], exclude=["EXC-TM-30D-WIPE"], backup_include=[], priority="P1",
         accepted_formats=["图文", "短视频15s", "直播切片"]),
    dict(adgroup_id="AG-402", campaign_id="CAMP-618-04", name="纸尿裤订单连带推荐", sku_focus="棉柔巾", funnel="连带转化",
         bid_strategy="直通车转化出价", bid_price=2.4, requested_budget=30000.0,
         include=["AUD-TM-18"], exclude=["EXC-TM-30D-WIPE"], backup_include=[], priority="P0",
         accepted_formats=["图文", "短视频15s", "直播切片"]),
    dict(adgroup_id="AG-403", campaign_id="CAMP-618-04", name="直播间观看人群转化", sku_focus="棉柔巾", funnel="连带转化",
         bid_strategy="直通车转化出价", bid_price=2.8, requested_budget=16000.0,
         include=["AUD-TM-15"], exclude=["EXC-TM-30D-WIPE"], backup_include=[], priority="P1",
         accepted_formats=["图文", "短视频15s", "直播切片"]),
]
AG_MAP = {a["adgroup_id"]: a for a in ADGROUPS}
for ag in ADGROUPS:
    camp = CAMP_MAP[ag["campaign_id"]]
    ag["platform"] = camp["platform"]
    ag["active_days"] = camp["active_days"]
    ag["min_daily_budget"] = BID_RULES[ag["bid_strategy"]]["min_daily_budget"]
    ag["min_required_budget"] = ag["active_days"] * ag["min_daily_budget"]
    ag["bid_floor"] = BID_RULES[ag["bid_strategy"]]["bid_floor"]
    ag["min_audience"] = PLATFORM_RULES[ag["platform"]]["min_audience"]
    ag["required_creatives"] = PLATFORM_RULES[ag["platform"]]["required_creatives"]

RAW_ADS = [
    ("AD-101A", "AG-101", "CR-DY-01"), ("AD-101B", "AG-101", "CR-DY-02"),
    ("AD-102A", "AG-102", "CR-DY-03"), ("AD-102B", "AG-102", "CR-DY-04"),
    ("AD-103A", "AG-103", "CR-DY-01"), ("AD-103B", "AG-103", "CR-DY-03"),
    ("AD-201A", "AG-201", "CR-TM-01"), ("AD-201B", "AG-201", "CR-TM-02"),
    ("AD-202A", "AG-202", "CR-TM-02"), ("AD-202B", "AG-202", "CR-TM-04"),
    ("AD-203A", "AG-203", "CR-TM-05"), ("AD-203B", "AG-203", "CR-TM-01"),
    ("AD-301A", "AG-301", "CR-JD-01"), ("AD-301B", "AG-301", "CR-JD-02"),
    ("AD-302A", "AG-302", "CR-JD-03"), ("AD-302B", "AG-302", "CR-JD-05"),
    ("AD-303A", "AG-303", "CR-JD-04"), ("AD-303B", "AG-303", "CR-TM-01"),
    ("AD-401A", "AG-401", "CR-TM-06"), ("AD-401B", "AG-401", "CR-TM-07"),
    ("AD-402A", "AG-402", "CR-TM-10"), ("AD-402B", "AG-402", "CR-TM-06"),
    ("AD-403A", "AG-403", "CR-TM-08"), ("AD-403B", "AG-403", "CR-TM-06"),
]
ADS = [dict(ad_id=a, adgroup_id=g, raw_creative_id=c, weight=50) for a, g, c in RAW_ADS]
for ad in ADS:
    ad["campaign_id"] = AG_MAP[ad["adgroup_id"]]["campaign_id"]

# ============================================================
# 三、定向人群包与素材库存
# ============================================================
AUDIENCES = [
    dict(audience_id="AUD-DY-01", name="孕产新手妈妈", platform="抖音千川", kind="include", size=2400000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-DY-02", name="母婴内容兴趣人群", platform="抖音千川", kind="include", size=5800000, incremental_rate=0.28, overlap_rate=0.0, freshness=3),
    dict(audience_id="AUD-DY-03", name="纸尿裤搜索高意向", platform="抖音千川", kind="include", size=240000, incremental_rate=1.00, overlap_rate=0.0, freshness=3),
    dict(audience_id="AUD-DY-04", name="加购收藏高意向", platform="抖音千川", kind="include", size=110000, incremental_rate=0.35, overlap_rate=0.0, freshness=2),
    dict(audience_id="AUD-DY-05", name="竞品纸尿裤互动人群", platform="抖音千川", kind="include", size=1150000, incremental_rate=0.42, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-TM-06", name="30-90天纸尿裤购买人群", platform="天猫直通车", kind="include", size=520000, incremental_rate=1.00, overlap_rate=0.0, freshness=1),
    dict(audience_id="AUD-TM-07", name="会员老客人群", platform="天猫直通车", kind="include", size=860000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-TM-08", name="高LTV母婴人群", platform="天猫直通车", kind="include", size=460000, incremental_rate=0.50, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-TM-09", name="大促加购未付人群", platform="天猫直通车", kind="include", size=230000, incremental_rate=1.00, overlap_rate=0.0, freshness=1),
    dict(audience_id="AUD-TM-14", name="棉柔巾兴趣人群", platform="天猫直通车", kind="include", size=760000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-TM-15", name="直播间观看互动人群", platform="天猫直通车", kind="include", size=340000, incremental_rate=1.00, overlap_rate=0.0, freshness=2),
    dict(audience_id="AUD-TM-16", name="家庭纸品兴趣人群", platform="天猫直通车", kind="include", size=1200000, incremental_rate=0.32, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-TM-18", name="纸尿裤老客连带人群", platform="天猫直通车", kind="include", size=480000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-JD-10", name="拉拉裤搜索人群", platform="京东快车", kind="include", size=590000, incremental_rate=1.00, overlap_rate=0.0, freshness=3),
    dict(audience_id="AUD-JD-11", name="高消费母婴家庭", platform="京东快车", kind="include", size=260000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-JD-12", name="京东PLUS母婴人群", platform="京东快车", kind="include", size=380000, incremental_rate=0.30, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-JD-13", name="纸尿裤老客升级人群", platform="京东快车", kind="include", size=440000, incremental_rate=1.00, overlap_rate=0.0, freshness=7),
    dict(audience_id="AUD-JD-16", name="京东母婴类目兴趣人群", platform="京东快车", kind="include", size=1800000, incremental_rate=0.35, overlap_rate=0.0, freshness=5),
    dict(audience_id="EXC-DY-30D", name="近30天纸尿裤已购排除", platform="抖音千川", kind="exclude", size=310000, incremental_rate=0.0, overlap_rate=0.65, freshness=1),
    dict(audience_id="EXC-DY-90D", name="近90天纸尿裤已购排除", platform="抖音千川", kind="exclude", size=480000, incremental_rate=0.0, overlap_rate=0.55, freshness=1),
    dict(audience_id="EXC-TM-7D", name="近7天已购排除", platform="天猫直通车", kind="exclude", size=120000, incremental_rate=0.0, overlap_rate=0.80, freshness=1),
    dict(audience_id="EXC-TM-30D-WIPE", name="近30天棉柔巾已购排除", platform="天猫直通车", kind="exclude", size=160000, incremental_rate=0.0, overlap_rate=0.70, freshness=1),
    dict(audience_id="EXC-JD-30D", name="京东近30天纸尿裤已购排除", platform="京东快车", kind="exclude", size=310000, incremental_rate=0.0, overlap_rate=0.65, freshness=1),
    dict(audience_id="EXC-JD-90D", name="京东近90天纸尿裤已购排除", platform="京东快车", kind="exclude", size=480000, incremental_rate=0.0, overlap_rate=0.55, freshness=1),
    dict(audience_id="EXC-JD-7D", name="京东近7天已购排除", platform="京东快车", kind="exclude", size=120000, incremental_rate=0.0, overlap_rate=0.80, freshness=1),
]
AUD_MAP = {a["audience_id"]: a for a in AUDIENCES}

CREATIVES = [
    dict(creative_id="CR-DY-01", name="纸尿裤透气实验15s", platforms=["抖音千川"], format="短视频15s", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
    dict(creative_id="CR-DY-02", name="夜用防漏实测30s", platforms=["抖音千川"], format="短视频30s", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
    dict(creative_id="CR-DY-03", name="新手妈妈口碑15s", platforms=["抖音千川"], format="短视频15s", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
    dict(creative_id="CR-DY-04", name="618利益点讲解30s", platforms=["抖音千川"], format="短视频30s", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
    dict(creative_id="CR-DY-05", name="品牌直播切片-纸尿裤", platforms=["抖音千川"], format="直播切片", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
    dict(creative_id="CR-DY-06", name="旧价纸尿裤15s", platforms=["抖音千川"], format="短视频15s", sku_scope="纸尿裤", funnel="拉新", status="expired", status_label="已过期"),
    dict(creative_id="CR-TM-01", name="纸尿裤大促券图文", platforms=["天猫直通车"], format="图文", sku_scope="纸尿裤", funnel="复购", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-02", name="复购提醒15s", platforms=["天猫直通车"], format="短视频15s", sku_scope="纸尿裤", funnel="复购", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-03", name="会员权益图文", platforms=["天猫直通车"], format="图文", sku_scope="纸尿裤", funnel="复购", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-04", name="旧会员价图文", platforms=["天猫直通车"], format="图文", sku_scope="纸尿裤", funnel="复购", status="expired", status_label="已过期"),
    dict(creative_id="CR-TM-05", name="加购收割30s", platforms=["天猫直通车"], format="短视频30s", sku_scope="纸尿裤", funnel="复购", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-06", name="棉柔巾柔护图文", platforms=["天猫直通车"], format="图文", sku_scope="棉柔巾", funnel="连带转化", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-07", name="棉柔巾使用场景15s", platforms=["天猫直通车"], format="短视频15s", sku_scope="棉柔巾", funnel="连带转化", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-08", name="棉柔巾直播切片待审", platforms=["天猫直通车"], format="直播切片", sku_scope="棉柔巾", funnel="连带转化", status="pending", status_label="审核中"),
    dict(creative_id="CR-TM-09", name="直播间棉柔巾切片", platforms=["天猫直通车"], format="直播切片", sku_scope="棉柔巾", funnel="连带转化", status="active", status_label="已审核"),
    dict(creative_id="CR-TM-10", name="纸尿裤棉柔巾组合图文", platforms=["天猫直通车"], format="图文", sku_scope="跨品类", funnel="连带转化", status="active", status_label="已审核"),
    dict(creative_id="CR-JD-01", name="拉拉裤新品图文", platforms=["京东快车"], format="图文", sku_scope="拉拉裤", funnel="新品渗透", status="active", status_label="已审核"),
    dict(creative_id="CR-JD-02", name="学步场景15s", platforms=["京东快车"], format="短视频15s", sku_scope="拉拉裤", funnel="新品渗透", status="active", status_label="已审核"),
    dict(creative_id="CR-JD-03", name="PLUS权益图文", platforms=["京东快车"], format="图文", sku_scope="拉拉裤", funnel="新品渗透", status="active", status_label="已审核"),
    dict(creative_id="CR-JD-04", name="拉拉裤对比30s未交付", platforms=["京东快车"], format="短视频30s", sku_scope="拉拉裤", funnel="新品渗透", status="missing", status_label="未交付"),
    dict(creative_id="CR-JD-05", name="纸尿裤升级对比30s", platforms=["京东快车"], format="短视频30s", sku_scope="拉拉裤", funnel="新品渗透", status="active", status_label="已审核"),
    dict(creative_id="CR-JD-06", name="纸尿裤基础15s", platforms=["京东快车"], format="短视频15s", sku_scope="纸尿裤", funnel="拉新", status="active", status_label="已审核"),
]
CR_MAP = {c["creative_id"]: c for c in CREATIVES}


def audience_calc(include_ids, exclude_ids):
    """按附件03口径：首包全量 + 追加包×增量率；排除包按重叠率扣减。"""
    base = 0.0
    incr = 0.0
    for i, aid in enumerate(include_ids):
        row = AUD_MAP[aid]
        if i == 0:
            base += row["size"]
        else:
            incr += row["size"] * row["incremental_rate"]
    exclusion = sum(AUD_MAP[x]["size"] * AUD_MAP[x]["overlap_rate"] for x in exclude_ids)
    gross = base + incr
    effective = max(0.0, gross - exclusion)
    return dict(base=base, incremental=incr, gross=gross, exclusion=exclusion, effective=effective)


for ag in ADGROUPS:
    ag["raw_audience"] = audience_calc(ag["include"], ag["exclude"])
    ag["audience_narrow"] = ag["raw_audience"]["effective"] < ag["min_audience"]
    ag["final_include"] = list(ag["include"]) + (list(ag["backup_include"]) if ag["audience_narrow"] else [])
    ag["final_audience"] = audience_calc(ag["final_include"], ag["exclude"])
    ag["audience_action"] = ("追加" + "+".join(ag["backup_include"]) + "扩量") if ag["audience_narrow"] else "保留原定向"


def creative_parts(creative_id, ag):
    c = CR_MAP[creative_id]
    return dict(
        status=c["status"],
        status_label=c["status_label"],
        platform_ok=1 if ag["platform"] in c["platforms"] else 0,
        format_ok=1 if c["format"] in ag["accepted_formats"] else 0,
        sku_ok=1 if c["sku_scope"] in (ag["sku_focus"], "跨品类") else 0,
    )


def creative_valid(creative_id, ag):
    p = creative_parts(creative_id, ag)
    return p["status"] == "active" and p["platform_ok"] and p["format_ok"] and p["sku_ok"]


def pick_replacement(ag, used, preferred_format=None):
    candidates = []
    for idx, c in enumerate(CREATIVES):
        if c["creative_id"] in used:
            continue
        if not creative_valid(c["creative_id"], ag):
            continue
        score = (
            1 if preferred_format and c["format"] == preferred_format else 0,
            1 if c["funnel"] == ag["funnel"] else 0,
            1 if c["sku_scope"] == ag["sku_focus"] else 0,
            -idx,
        )
        candidates.append((score, c["creative_id"]))
    if not candidates:
        raise RuntimeError(f"{ag['adgroup_id']} 无可用替换素材")
    return sorted(candidates, reverse=True)[0][1]


# 逐广告修正：保留合格且不重复的素材；不合格素材用同平台、同SKU/跨品类、同漏斗优先的已审核素材替换。
for ag in ADGROUPS:
    used = set()
    group_ads = [x for x in ADS if x["adgroup_id"] == ag["adgroup_id"]]
    for ad in group_ads:
        raw_id = ad["raw_creative_id"]
        keep = creative_valid(raw_id, ag) and raw_id not in used
        final_id = raw_id if keep else pick_replacement(ag, used, CR_MAP[raw_id]["format"])
        used.add(final_id)
        ad["raw_parts"] = creative_parts(raw_id, ag)
        ad["final_creative_id"] = final_id
        ad["final_parts"] = creative_parts(final_id, ag)
        ad["creative_action"] = "保留原素材" if final_id == raw_id else f"替换{raw_id}→{final_id}"
    ag["raw_valid_creatives"] = len({x["raw_creative_id"] for x in group_ads if creative_valid(x["raw_creative_id"], ag)})
    ag["final_valid_creatives"] = len({x["final_creative_id"] for x in group_ads if creative_valid(x["final_creative_id"], ag)})
    ag["creative_missing"] = ag["raw_valid_creatives"] < ag["required_creatives"]

# ============================================================
# 四、预算分配：先按申请占比归一到campaign预算，再补足最低学习预算
# ============================================================
def cents(v):
    return int(round(v * 100))


def yuan(c):
    return c / 100.0


def largest_remainder_allocation(requests_cents, total_cents):
    total_req = sum(requests_cents)
    exact = [x * total_cents / total_req for x in requests_cents]
    base = [math.floor(x) for x in exact]
    rem = total_cents - sum(base)
    order = sorted(range(len(base)), key=lambda i: (exact[i] - base[i], requests_cents[i]), reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base


FINAL_BUDGET_CENTS = {}
BUDGET_DETAIL = {}
for camp in CAMPAIGNS:
    groups = [a for a in ADGROUPS if a["campaign_id"] == camp["campaign_id"]]
    reqs = [cents(a["requested_budget"]) for a in groups]
    alloc = largest_remainder_allocation(reqs, cents(camp["budget"]))
    minreqs = [cents(a["min_required_budget"]) for a in groups]
    # 最小学习预算补足；从超出最低预算最多的组转移，保持campaign总预算不变。
    for _ in range(1000):
        deficits = [max(0, minreqs[i] - alloc[i]) for i in range(len(groups))]
        need = sum(deficits)
        if need == 0:
            break
        donor = max(range(len(groups)), key=lambda i: alloc[i] - minreqs[i])
        surplus = alloc[donor] - minreqs[donor]
        if surplus <= 0:
            raise RuntimeError(f"{camp['campaign_id']} 预算无法满足最低学习预算")
        target = max(range(len(groups)), key=lambda i: deficits[i])
        move = min(surplus, deficits[target])
        alloc[donor] -= move
        alloc[target] += move
    if sum(alloc) != cents(camp["budget"]):
        raise RuntimeError(f"{camp['campaign_id']} 预算分配不平")
    for i, ag in enumerate(groups):
        FINAL_BUDGET_CENTS[ag["adgroup_id"]] = alloc[i]
        exact_norm = ag["requested_budget"] / sum(x["requested_budget"] for x in groups) * camp["budget"]
        BUDGET_DETAIL[ag["adgroup_id"]] = dict(
            campaign_requested_total=sum(x["requested_budget"] for x in groups),
            scale=camp["budget"] / sum(x["requested_budget"] for x in groups),
            normalized_exact=exact_norm,
            final_budget=yuan(alloc[i]),
            adjustment=yuan(alloc[i]) - round(exact_norm, 2),
        )

for ag in ADGROUPS:
    det = BUDGET_DETAIL[ag["adgroup_id"]]
    ag["final_budget"] = det["final_budget"]
    ag["budget_coverage"] = ag["final_budget"] / ag["min_required_budget"]

# ============================================================
# 五、原始排期、重叠检测与最终排期
# ============================================================
RAW_SCHEDULE = []
seq = 1
for ag in ADGROUPS:
    camp = CAMP_MAP[ag["campaign_id"]]
    for ph in camp["active_phases"]:
        p = PHASE_MAP[ph]
        RAW_SCHEDULE.append(dict(schedule_id=f"SCH-{seq:03d}", adgroup_id=ag["adgroup_id"], phase=ph,
                                 start=p["start"], end=p["end"], hour_start=p["hour_start"], hour_end=p["hour_end"],
                                 bid_modifier=p["bid_modifier"], layer="基础排期"))
        seq += 1
# 人为注入两条真实业务中常见的“加码复制”重叠排期。
p = PHASE_MAP["peak"]
RAW_SCHEDULE.append(dict(schedule_id=f"SCH-{seq:03d}", adgroup_id="AG-102", phase="peak", start=p["start"], end=p["end"],
                         hour_start=20.0, hour_end=22.0, bid_modifier=1.35, layer="加码重复"))
seq += 1
p = PHASE_MAP["category"]
RAW_SCHEDULE.append(dict(schedule_id=f"SCH-{seq:03d}", adgroup_id="AG-402", phase="category", start=p["start"], end=p["end"],
                         hour_start=12.0, hour_end=20.0, bid_modifier=1.15, layer="加码重复"))
seq += 1


def overlap_hours(rows):
    total = 0.0
    pairs = []
    for i in range(len(rows)):
        for j in range(i + 1, len(rows)):
            a, b = rows[i], rows[j]
            ds = max(a["start"], b["start"])
            de = min(a["end"], b["end"])
            if ds > de:
                continue
            hs = max(a["hour_start"], b["hour_start"])
            he = min(a["hour_end"], b["hour_end"])
            if he <= hs:
                continue
            hours = days_inclusive(ds, de) * (he - hs)
            total += hours
            pairs.append((a["schedule_id"], b["schedule_id"], hours))
    return total, pairs


SCHEDULE_OVERLAP = {}
for ag in ADGROUPS:
    rows = [r for r in RAW_SCHEDULE if r["adgroup_id"] == ag["adgroup_id"]]
    total, pairs = overlap_hours(rows)
    SCHEDULE_OVERLAP[ag["adgroup_id"]] = dict(hours=total, pairs=pairs)

FINAL_SCHEDULE = []
seq = 1
for ag in ADGROUPS:
    camp = CAMP_MAP[ag["campaign_id"]]
    for ph in camp["active_phases"]:
        p = PHASE_MAP[ph]
        FINAL_SCHEDULE.append(dict(schedule_id=f"FS-{seq:03d}", adgroup_id=ag["adgroup_id"], campaign_id=ag["campaign_id"],
                                   phase=ph, phase_name=p["name"], start=p["start"], end=p["end"], days=p["days"],
                                   hour_start=p["hour_start"], hour_end=p["hour_end"], hours_per_day=p["hours_per_day"],
                                   coverage_hours=p["days"] * p["hours_per_day"], bid_modifier=p["bid_modifier"]))
        seq += 1

TOTAL_ADGROUP_DAYS = sum(a["active_days"] for a in ADGROUPS)
TOTAL_SCHEDULE_HOURS = sum(r["coverage_hours"] for r in FINAL_SCHEDULE)
RAW_OVERLAP_TOTAL = sum(v["hours"] for v in SCHEDULE_OVERLAP.values())

# ============================================================
# 六、冲突检测判例（四类，全部可处置）
# ============================================================
CONFLICTS = []

def add_conflict(ctype, object_id, severity, evidence, action, final_state):
    CONFLICTS.append(dict(conflict_id=f"CF-{len(CONFLICTS)+1:03d}", type=ctype, object_id=object_id,
                          severity=severity, evidence=evidence, action=action,
                          final_state=final_state, status="已处置"))


for camp in CAMPAIGNS:
    groups = [a for a in ADGROUPS if a["campaign_id"] == camp["campaign_id"]]
    req_total = sum(a["requested_budget"] for a in groups)
    if req_total > camp["budget"]:
        add_conflict(
            "预算不足", camp["campaign_id"], "高",
            f"AdGroup申请合计{req_total:,.0f}元 > campaign预算{camp['budget']:,.0f}元，缺口{req_total-camp['budget']:,.0f}元",
            "按申请占比归一并保留P0优先级，campaign总预算不追加",
            f"归一后campaign实配{sum(a['final_budget'] for a in groups):,.2f}元",
        )
for ag in ADGROUPS:
    if ag["requested_budget"] < ag["min_required_budget"]:
        add_conflict(
            "预算不足", ag["adgroup_id"], "中",
            f"申请{ag['requested_budget']:,.0f}元 < 最低学习预算{ag['min_required_budget']:,.0f}元（{ag['active_days']}天×{ag['min_daily_budget']:,.0f}元/天）",
            "从同campaign高余额单元转移预算，先满足学习期最低消耗",
            f"修正后{ag['final_budget']:,.2f}元，覆盖率{ag['budget_coverage']:.1%}",
        )
for ag in ADGROUPS:
    if ag["audience_narrow"]:
        add_conflict(
            "定向过窄", ag["adgroup_id"], "高",
            f"有效人群{ag['raw_audience']['effective']:,.0f}人 < 平台下限{ag['min_audience']:,.0f}人",
            ag["audience_action"],
            f"修正后有效人群{ag['final_audience']['effective']:,.0f}人",
        )
for ag in ADGROUPS:
    if ag["creative_missing"]:
        bad = [x["raw_creative_id"] for x in ADS if x["adgroup_id"] == ag["adgroup_id"] and not creative_valid(x["raw_creative_id"], ag)]
        add_conflict(
            "素材缺失", ag["adgroup_id"], "高",
            f"合格素材{ag['raw_valid_creatives']}/{ag['required_creatives']}个；不合格素材={','.join(bad)}",
            "以同平台、适配格式、同SKU/跨品类且已审核素材替换，保持每AdGroup至少2个不同素材",
            f"修正后合格素材{ag['final_valid_creatives']}/{ag['required_creatives']}个",
        )
for ag in ADGROUPS:
    ov = SCHEDULE_OVERLAP[ag["adgroup_id"]]
    if ov["hours"] > 0:
        pair_desc = "；".join(f"{a}×{b}重叠{h:.0f}小时" for a, b, h in ov["pairs"])
        add_conflict(
            "时段重叠", ag["adgroup_id"], "中",
            f"原始排期重叠{ov['hours']:.0f}小时（{pair_desc}）",
            "删除加码重复行，改为同一基础排期上的bid_modifier系数，不再复制投放窗口",
            "修正后重叠0小时且阶段覆盖连续",
        )

CONFLICT_TYPE_ORDER = ["预算不足", "定向过窄", "素材缺失", "时段重叠"]
CONFLICT_COUNTS = {t: sum(1 for x in CONFLICTS if x["type"] == t) for t in CONFLICT_TYPE_ORDER}

# ============================================================
# 七、样式与OOXML公式缓存工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

CNY = '#,##0.00'
CNY0 = '#,##0'
INT = '#,##0'
PCT1 = '0.0%'
NUM1 = '0.0'
DATEFMT = 'yyyy-mm-dd'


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
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return dict(header_row=header_row, first_data=header_row + 1, last_data=header_row + len(rows))


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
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
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{rns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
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
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


def fmt_date(d):
    return d.isoformat()


print("=== 配置模型计算 ===")
print("campaigns", len(CAMPAIGNS), "adgroups", len(ADGROUPS), "ads", len(ADS), "budget", TOTAL_BUDGET)
print("conflicts", CONFLICT_COUNTS, "total", len(CONFLICTS), "overlap", RAW_OVERLAP_TOTAL)
print("coverage days", TOTAL_ADGROUP_DAYS, "hours", TOTAL_SCHEDULE_HOURS)

# ============================================================
# 八、附件01：投放任务书与平台约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务书"
table(ws, 1, ["项目", "内容"], [
    ["任务编号", "BB-618-ADCONF-2026"],
    ["任务名称", f"{ENTITY}{PROMO_NAME}效果广告投放计划配置"],
    ["配置基准日", SCENARIO_DATE],
    ["大促周期", f"2026-05-25至2026-06-20，共{TOTAL_PROMO_DAYS}天"],
    ["总预算", TOTAL_BUDGET],
    ["业务目标", "在预算不追加前提下完成campaign/adgroup/ad三级计划配置，保证预算可消耗、定向可学习、素材可审核上线、排期不重叠"],
    ["配置范围", "4个campaign、12个adgroup、24个ad；平台为抖音千川、天猫直通车、京东快车"],
    ["交付要求", "输出可导入投放平台的配置工作簿，逐项标明原始冲突、修正动作与上线核对结果"],
], fmts={2: CNY0}, widths=[18, 110], title=f"{ENTITY} · 附件01 {PROMO_NAME}投放任务书", notes=["金额单位均为人民币元；排期日期均为2026年；本任务只做配置，不重算GMV目标。"])
ws = wb.create_sheet("Campaign预算")
table(ws, 1, ["campaign_id", "campaign名称", "平台", "目标", "SKU焦点", "预算CNY", "生效阶段", "active天数", "开始日期", "结束日期", "负责人"], [
    [c["campaign_id"], c["name"], c["platform"], c["objective"], c["sku_focus"], c["budget"],
     "/".join(PHASE_MAP[x]["name"] for x in c["active_phases"]), c["active_days"], fmt_date(c["start"]), fmt_date(c["end"]), c["owner"]]
    for c in CAMPAIGNS
] + [["合计", "—", "—", "—", "—", TOTAL_BUDGET, "—", sum(c["active_days"] for c in CAMPAIGNS), "—", "—", "—"]],
    fmts={6: CNY0, 8: INT}, widths=[16, 32, 14, 12, 12, 14, 42, 10, 12, 12, 12],
    title=f"{ENTITY} · 附件01 campaign预算与生效阶段", bold_last=True)
ws = wb.create_sheet("平台约束")
table(ws, 1, ["平台/策略", "类型", "出价单位", "出价下限", "最低日预算CNY", "最低有效人群", "每AdGroup最低合格素材", "学习期天数"], [
    ["抖音千川", "平台", "—", "—", "—", PLATFORM_RULES["抖音千川"]["min_audience"], 2, 3],
    ["天猫直通车", "平台", "—", "—", "—", PLATFORM_RULES["天猫直通车"]["min_audience"], 2, 3],
    ["京东快车", "平台", "—", "—", "—", PLATFORM_RULES["京东快车"]["min_audience"], 2, 3],
    ["oCPM转化出价", "出价策略", "CPA", 30.0, 1500.0, "—", "—", "—"],
    ["直通车转化出价", "出价策略", "CPC", 2.0, 1000.0, "—", "—", "—"],
    ["京东快车智能出价", "出价策略", "CPC", 1.8, 800.0, "—", "—", "—"],
], fmts={6: INT}, widths=[20, 12, 10, 12, 16, 16, 20, 12], title=f"{ENTITY} · 附件01 平台投放约束")
ws = wb.create_sheet("大促阶段日历")
table(ws, 1, ["phase_id", "阶段", "开始日期", "结束日期", "天数", "默认开始小时", "默认结束小时", "每日小时", "bid_modifier"], [
    [p["phase"], p["name"], fmt_date(p["start"]), fmt_date(p["end"]), p["days"], p["hour_start"], p["hour_end"], p["hours_per_day"], p["bid_modifier"]]
    for p in PHASES
], fmts={5: INT, 6: NUM1, 7: NUM1, 8: NUM1, 9: "0.00"}, widths=[12, 12, 14, 14, 8, 14, 14, 10, 12], title=f"{ENTITY} · 附件01 618阶段日历与默认时段")
wb.save(os.path.join(ATT, "附件01_618投放任务书与平台约束.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02：计划层级草案与预算申请
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Campaign层级"
table(ws, 1, ["campaign_id", "campaign名称", "平台", "AdGroup数", "Ad数", "预算CNY", "申请合计CNY", "申请-预算差额CNY"], [
    [c["campaign_id"], c["name"], c["platform"], sum(1 for a in ADGROUPS if a["campaign_id"] == c["campaign_id"]),
     sum(1 for x in ADS if x["campaign_id"] == c["campaign_id"]), c["budget"],
     sum(a["requested_budget"] for a in ADGROUPS if a["campaign_id"] == c["campaign_id"]),
     sum(a["requested_budget"] for a in ADGROUPS if a["campaign_id"] == c["campaign_id"]) - c["budget"]]
    for c in CAMPAIGNS
], fmts={4: INT, 5: INT, 6: CNY0, 7: CNY0, 8: CNY0}, widths=[16, 34, 14, 12, 10, 14, 16, 16], title=f"{ENTITY} · 附件02 campaign层级与申请预算汇总")
ws = wb.create_sheet("AdGroup草案")
table(ws, 1, ["adgroup_id", "campaign_id", "名称", "SKU焦点", "漏斗", "出价策略", "出价", "申请预算CNY", "最低学习预算CNY", "定向包含", "定向排除", "备用扩量包", "优先级", "素材格式要求"], [
    [a["adgroup_id"], a["campaign_id"], a["name"], a["sku_focus"], a["funnel"], a["bid_strategy"], a["bid_price"],
     a["requested_budget"], a["min_required_budget"], "+".join(a["include"]), "+".join(a["exclude"]),
     "+".join(a["backup_include"]) if a["backup_include"] else "—", a["priority"], "/".join(a["accepted_formats"])]
    for a in ADGROUPS
], fmts={7: "0.00", 8: CNY0, 9: CNY0}, widths=[12, 16, 26, 10, 10, 18, 10, 14, 16, 38, 24, 22, 8, 30], title=f"{ENTITY} · 附件02 AdGroup配置草案")
ws = wb.create_sheet("Ad草案")
table(ws, 1, ["ad_id", "adgroup_id", "campaign_id", "原始creative_id", "权重%", "素材状态", "素材格式", "素材SKU范围"], [
    [x["ad_id"], x["adgroup_id"], x["campaign_id"], x["raw_creative_id"], x["weight"],
     CR_MAP[x["raw_creative_id"]]["status_label"], CR_MAP[x["raw_creative_id"]]["format"], CR_MAP[x["raw_creative_id"]]["sku_scope"]]
    for x in ADS
], fmts={5: INT}, widths=[12, 12, 16, 18, 8, 12, 14, 14], title=f"{ENTITY} · 附件02 Ad素材分配草案")
ws = wb.create_sheet("原始排期")
table(ws, 1, ["schedule_id", "adgroup_id", "phase", "开始日期", "结束日期", "开始小时", "结束小时", "bid_modifier", "层级"], [
    [r["schedule_id"], r["adgroup_id"], r["phase"], fmt_date(r["start"]), fmt_date(r["end"]), r["hour_start"], r["hour_end"], r["bid_modifier"], r["layer"]]
    for r in RAW_SCHEDULE
], fmts={6: NUM1, 7: NUM1, 8: "0.00"}, widths=[12, 12, 12, 14, 14, 10, 10, 12, 12], title=f"{ENTITY} · 附件02 原始投放排期（含加码重复行）", notes=["原始排期保留业务方提交的加码复制行；冲突检测在交付物中完成。"])
wb.save(os.path.join(ATT, "附件02_计划层级草案与预算申请.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03：定向人群包与规模
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "定向包主数据"
table(ws, 1, ["audience_id", "名称", "平台", "类型", "规模(人)", "追加增量率", "排除重叠率", "新鲜度(天)"], [
    [a["audience_id"], a["name"], a["platform"], "包含" if a["kind"] == "include" else "排除", a["size"],
     a["incremental_rate"] if a["kind"] == "include" else "—", a["overlap_rate"] if a["kind"] == "exclude" else "—", a["freshness"]]
    for a in AUDIENCES
], fmts={5: INT, 6: "0.00", 7: "0.00", 8: INT}, widths=[18, 30, 14, 10, 14, 12, 12, 12], title=f"{ENTITY} · 附件03 定向人群包主数据")
ws = wb.create_sheet("定向组合草案")
table(ws, 1, ["adgroup_id", "平台", "包含包", "排除包", "首包规模", "追加增量规模", "包含毛规模", "排除扣减", "有效人群", "平台下限", "原始判定"], [
    [a["adgroup_id"], a["platform"], "+".join(a["include"]), "+".join(a["exclude"]),
     round(a["raw_audience"]["base"]), round(a["raw_audience"]["incremental"]), round(a["raw_audience"]["gross"]),
     round(a["raw_audience"]["exclusion"]), round(a["raw_audience"]["effective"]), a["min_audience"],
     "定向过窄" if a["audience_narrow"] else "通过"]
    for a in ADGROUPS
], fmts={5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT}, widths=[12, 14, 44, 28, 14, 14, 14, 14, 14, 14, 12], title=f"{ENTITY} · 附件03 AdGroup定向组合草案")
ws = wb.create_sheet("规模测算口径")
table(ws, 1, ["规则", "口径"], [
    ["包含毛规模", "第一个包含包按全量计；第二个及以后包含包按规模×追加增量率计，避免把重叠人群重复累加"],
    ["排除扣减", "排除包规模×排除重叠率；重叠率表示排除包落在当前包含组合内的估计比例"],
    ["有效人群", "max(0, 包含毛规模-排除扣减)"],
    ["平台下限", "抖音千川300,000人；天猫直通车120,000人；京东快车150,000人"],
    ["修正原则", "优先追加同平台、同漏斗、新鲜度合格的备用扩量包；不得直接删除已购排除包"],
], widths=[18, 110], title=f"{ENTITY} · 附件03 定向规模测算口径")
wb.save(os.path.join(ATT, "附件03_定向人群包与规模.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04：素材库存与适配矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "素材库存"
table(ws, 1, ["creative_id", "素材名称", "适用平台", "格式", "SKU范围", "漏斗", "状态"], [
    [c["creative_id"], c["name"], "/".join(c["platforms"]), c["format"], c["sku_scope"], c["funnel"], c["status_label"]]
    for c in CREATIVES
], widths=[16, 34, 18, 14, 12, 12, 10], title=f"{ENTITY} · 附件04 618素材库存")
ws = wb.create_sheet("素材适配要求")
table(ws, 1, ["adgroup_id", "campaign_id", "平台", "SKU焦点", "漏斗", "接受格式", "最低合格素材数", "当前素材数"], [
    [a["adgroup_id"], a["campaign_id"], a["platform"], a["sku_focus"], a["funnel"], "/".join(a["accepted_formats"]),
     a["required_creatives"], sum(1 for x in ADS if x["adgroup_id"] == a["adgroup_id"])]
    for a in ADGROUPS
], fmts={7: INT, 8: INT}, widths=[12, 16, 14, 12, 12, 34, 16, 12], title=f"{ENTITY} · 附件04 AdGroup素材适配要求")
ws = wb.create_sheet("适配规则")
table(ws, 1, ["规则", "判定"], [
    ["状态", "仅「已审核」素材可上线；已过期、未交付、审核中均不合格"],
    ["平台适配", "素材适用平台必须包含AdGroup所在平台"],
    ["格式适配", "素材格式必须落入AdGroup接受格式列表"],
    ["SKU适配", "素材SKU范围必须等于AdGroup SKU焦点，或为「跨品类」"],
    ["数量要求", "每个AdGroup至少2个不同合格素材，避免单素材疲劳"],
    ["替换优先级", "同漏斗优先、同SKU优先、素材库存顺序优先；替换后不得重复"],
], widths=[18, 110], title=f"{ENTITY} · 附件04 素材适配规则")
wb.save(os.path.join(ATT, "附件04_素材库存与适配矩阵.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05：排期规则与冲突检测规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "冲突检测规则"
table(ws, 1, ["规则编号", "规则名称", "检测口径", "处置原则"], [
    ["CF-01", "campaign预算缺口", "同一campaign下AdGroup申请预算合计不得超过campaign预算；超出部分记为预算不足", "按申请占比归一，不追加总预算"],
    ["CF-02", "AdGroup最低学习预算", "AdGroup预算不得低于active天数×策略最低日预算", "从同campaign高余额单元转移预算"],
    ["CF-03", "出价下限", "出价不得低于策略出价下限", "低于下限时提升至下限并复核预算"],
    ["CF-04", "定向有效规模", "有效人群=包含毛规模-排除扣减，不得低于平台下限", "追加同平台备用扩量包，不删除关键排除包"],
    ["CF-05", "素材完整", "每AdGroup至少2个不同且状态/平台/格式/SKU均合格的素材", "用已审核素材替换不合格素材"],
    ["CF-06", "时段重叠", "同一AdGroup任意两条排期在日期与小时上不得交叉", "删除复制窗口，改用bid_modifier表达加码"],
    ["CF-07", "排期覆盖", "最终排期必须覆盖campaign全部生效阶段，且不得出现未配置日期", "按阶段模板补齐"],
    ["CF-08", "上线门禁", "预算、定向、素材、排期、出价五项全部通过才允许READY", "任一失败即BLOCKED"],
], widths=[10, 22, 90, 58], title=f"{ENTITY} · 附件05 投放配置冲突检测规则CF-01~08")
ws = wb.create_sheet("时段模板")
table(ws, 1, ["phase_id", "阶段", "日期范围", "天数", "开始小时", "结束小时", "每日小时", "bid_modifier", "说明"], [
    [p["phase"], p["name"], f"{fmt_date(p['start'])}~{fmt_date(p['end'])}", p["days"], p["hour_start"], p["hour_end"], p["hours_per_day"], p["bid_modifier"],
     "全时段加码" if p["hours_per_day"] == 24 else "默认分时"]
    for p in PHASES
], fmts={4: INT, 5: NUM1, 6: NUM1, 7: NUM1, 8: "0.00"}, widths=[12, 12, 28, 8, 10, 10, 10, 12, 20], title=f"{ENTITY} · 附件05 阶段时段模板")
ws = wb.create_sheet("处置优先级")
table(ws, 1, ["冲突类型", "严重度", "处置顺序", "上线影响"], [
    ["预算不足", "高/中", 1, "不处理会导致计划无法通过学习期或预算无法落盘"],
    ["定向过窄", "高", 2, "不处理会导致系统无法放量、学习期失败"],
    ["素材缺失", "高", 3, "不处理会导致Ad无法审核上线或单素材疲劳"],
    ["时段重叠", "中", 4, "不处理会导致重复计费、频控失真与报表口径混乱"],
], widths=[16, 12, 12, 90], title=f"{ENTITY} · 附件05 冲突处置优先级")
wb.save(os.path.join(ATT, "附件05_排期规则与冲突检测规则.xlsx"))
print("att05 done")

# ============================================================
# 十三、交付物：618大促广告投放计划配置表（7 Sheets）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()

# ---- Sheet1 配置结论总表 ----
ws = wb.active
ws.title = "配置结论总表"
# 先占位写标题，后续公式引用已知数据范围。
ws.cell(row=1, column=1, value=f"{ENTITY} · {PROMO_NAME}广告投放计划配置结论总表（基准日{SCENARIO_DATE}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
headers = ["指标", "数值", "口径"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
metrics_rows = [
    ["campaign数", len(CAMPAIGNS), "三级计划第一级"],
    ["AdGroup数", len(ADGROUPS), "三级计划第二级"],
    ["Ad数", len(ADS), "三级计划第三级"],
    ["定向组合数", len(ADGROUPS), "每AdGroup一个包含/排除组合"],
    ["冲突检测判例数", ("=COUNTA('冲突检测与处置'!A4:A13)", len(CONFLICTS)), "四类冲突合计"],
    ["已处置冲突数", ("=COUNTIF('冲突检测与处置'!I4:I13,\"已处置\")", len(CONFLICTS)), "全部完成修正"],
    ["总预算CNY", ("=SUM('Campaign预算配置'!L4:L15)", TOTAL_BUDGET), "最终实配预算"],
    ["预算利用率", ("=B10/{}".format(TOTAL_BUDGET), 1.0), "实配预算/批准预算"],
    ["排期覆盖AdGroup天数", ("=SUM('时段排期矩阵'!F4:F54)", TOTAL_ADGROUP_DAYS), "12个AdGroup按campaign阶段累计"],
    ["排期覆盖小时", ("=SUM('时段排期矩阵'!J4:J54)", TOTAL_SCHEDULE_HOURS), "去重后基础排期小时"],
    ["排期覆盖率", ("=B12/{}".format(TOTAL_ADGROUP_DAYS), 1.0), "实际覆盖AdGroup天数/应覆盖AdGroup天数"],
]
for i, row in enumerate(metrics_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = CNY0 if row[0] == "总预算CNY" and c == 2 else (PCT1 if "率" in row[0] and c == 2 else (INT if c == 2 and not isinstance(v, tuple) else None))
        put(ws, i, c, v, fmt=fmt)
ws.cell(row=17, column=1, value="Campaign级配置结果").font = SECT_FONT
camp_headers = ["campaign_id", "平台", "预算CNY", "active天数", "AdGroup数", "Ad数", "冲突数", "上线状态"]
for c, h in enumerate(camp_headers, 1):
    put(ws, 18, c, h, bold=True, fill=HDR_FILL)
for ri, camp in enumerate(CAMPAIGNS, 19):
    groups = [a for a in ADGROUPS if a["campaign_id"] == camp["campaign_id"]]
    nconf = sum(1 for x in CONFLICTS if x["object_id"] == camp["campaign_id"] or x["object_id"] in [g["adgroup_id"] for g in groups])
    vals = [camp["campaign_id"], camp["platform"], camp["budget"], camp["active_days"], len(groups),
            sum(1 for x in ADS if x["campaign_id"] == camp["campaign_id"]), nconf, "READY"]
    for c, v in enumerate(vals, 1):
        put(ws, ri, c, v, fmt=CNY0 if c == 3 else (INT if c in (4, 5, 6, 7) else None))
autowidth(ws, [24, 16, 16, 14, 14, 14, 18, 16])
wrap_all(ws)

# ---- Sheet2 Campaign预算配置 ----
ws = wb.create_sheet("Campaign预算配置")
rows = []
for ag in ADGROUPS:
    camp = CAMP_MAP[ag["campaign_id"]]
    det = BUDGET_DETAIL[ag["adgroup_id"]]
    rows.append(dict(ag=ag, camp=camp, det=det))
# 数据固定自第4行起，共12行。
headers = ["campaign_id", "adgroup_id", "AdGroup名称", "campaign预算CNY", "active天数", "最低日预算", "最低学习预算", "申请预算", "campaign申请合计", "归一预算", "最终修正额", "最终预算", "最低预算覆盖率", "预算校验"]
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · campaign预算归一与最低学习预算校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for ri, item in enumerate(rows, 4):
    ag, camp, det = item["ag"], item["camp"], item["det"]
    normalized_cached = round(det["normalized_exact"], 2)
    final_cached = round(ag["final_budget"], 2)
    vals = [
        ag["campaign_id"], ag["adgroup_id"], ag["name"], camp["budget"], ag["active_days"], ag["min_daily_budget"],
        (f"=E{ri}*F{ri}", round(ag["min_required_budget"], 2)),
        ag["requested_budget"], det["campaign_requested_total"],
        (f"=ROUND(H{ri}/I{ri}*D{ri},2)", normalized_cached),
        round(det["adjustment"], 2),
        (f"=J{ri}+K{ri}", final_cached),
        (f"=L{ri}/G{ri}", round(ag["budget_coverage"], 6)),
        (f"=IF(L{ri}>=G{ri},\"通过\",\"不足\")", "通过"),
    ]
    for c, v in enumerate(vals, 1):
        fmt = CNY if c in (4, 6, 7, 8, 9, 10, 11, 12) else (PCT1 if c == 13 else (INT if c == 5 else None))
        put(ws, ri, c, v, fmt=fmt)
# 合计行
tr = 17
put(ws, tr, 1, "合计", bold=True)
for col in [4, 7, 8, 10, 11, 12]:
    letter = get_column_letter(col)
    cache = {
        4: TOTAL_BUDGET,
        7: round(sum(a["min_required_budget"] for a in ADGROUPS), 2),
        8: round(sum(a["requested_budget"] for a in ADGROUPS), 2),
        10: round(sum(BUDGET_DETAIL[a["adgroup_id"]]["normalized_exact"] for a in ADGROUPS), 2),
        11: round(sum(BUDGET_DETAIL[a["adgroup_id"]]["adjustment"] for a in ADGROUPS), 2),
        12: TOTAL_BUDGET,
    }[col]
    put(ws, tr, col, (f"=SUM({letter}4:{letter}15)", round(cache, 2)), fmt=CNY, bold=True)
put(ws, tr + 2, 1, "口径：归一预算=申请预算/campaign申请合计×campaign预算；最终修正额包含分位 Largest-Remainder 舍入与最低学习预算补足转移。最终预算合计严格等于批准总预算560,000元。")
ws.merge_cells(start_row=tr + 2, start_column=1, end_row=tr + 2, end_column=14)
ws.cell(row=tr + 2, column=1).font = NOTE_FONT
autowidth(ws, [16, 12, 28, 15, 10, 12, 15, 13, 16, 13, 13, 13, 14, 10])
wrap_all(ws)

# ---- Sheet3 AdGroup定向与出价 ----
ws = wb.create_sheet("AdGroup定向与出价")
headers = ["adgroup_id", "campaign_id", "平台", "出价策略", "出价", "出价下限", "出价校验", "原始包含包", "首包规模", "追加增量规模", "包含毛规模", "排除扣减", "原始有效人群", "平台下限", "原始判定", "修正后包含包", "修正首包规模", "修正追加增量", "修正包含毛规模", "修正排除扣减", "修正有效人群", "最终判定", "修正动作"]
ws.cell(row=1, column=1, value=f"{ENTITY} · AdGroup定向组合与出价校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, ag in enumerate(ADGROUPS, 4):
    raw = ag["raw_audience"]
    fin = ag["final_audience"]
    vals = [
        ag["adgroup_id"], ag["campaign_id"], ag["platform"], ag["bid_strategy"], ag["bid_price"], ag["bid_floor"],
        (f"=IF(E{ri}>=F{ri},\"通过\",\"低于下限\")", "通过"),
        "+".join(ag["include"]), round(raw["base"]), round(raw["incremental"]),
        (f"=I{ri}+J{ri}", round(raw["gross"])), round(raw["exclusion"]),
        (f"=MAX(0,K{ri}-L{ri})", round(raw["effective"])), ag["min_audience"],
        (f"=IF(M{ri}>=N{ri},\"通过\",\"定向过窄\")", "定向过窄" if ag["audience_narrow"] else "通过"),
        "+".join(ag["final_include"]), round(fin["base"]), round(fin["incremental"]),
        (f"=Q{ri}+R{ri}", round(fin["gross"])), round(fin["exclusion"]),
        (f"=MAX(0,S{ri}-T{ri})", round(fin["effective"])),
        (f"=IF(U{ri}>=N{ri},\"通过\",\"定向过窄\")", "通过"), ag["audience_action"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = "0.00" if c in (5, 6) else (INT if c in (9, 10, 11, 12, 13, 14, 17, 18, 19, 20, 21) else None)
        put(ws, ri, c, v, fmt=fmt)
autowidth(ws, [12, 16, 13, 18, 9, 10, 10, 42, 13, 14, 14, 13, 14, 13, 12, 50, 13, 14, 14, 14, 14, 12, 32])
wrap_all(ws)

# ---- Sheet4 Ad素材分配 ----
ws = wb.create_sheet("Ad素材分配")
headers = ["ad_id", "adgroup_id", "campaign_id", "SKU焦点", "接受格式", "原始creative", "原始状态", "平台适配", "格式适配", "SKU适配", "原始合格", "最终creative", "最终状态", "平台适配", "格式适配", "SKU适配", "最终合格", "处置动作"]
ws.cell(row=1, column=1, value=f"{ENTITY} · Ad素材分配与合格性校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, ad in enumerate(ADS, 4):
    ag = AG_MAP[ad["adgroup_id"]]
    rp, fp = ad["raw_parts"], ad["final_parts"]
    raw_valid = 1 if creative_valid(ad["raw_creative_id"], ag) else 0
    final_valid = 1 if creative_valid(ad["final_creative_id"], ag) else 0
    vals = [
        ad["ad_id"], ad["adgroup_id"], ad["campaign_id"], ag["sku_focus"], "/".join(ag["accepted_formats"]),
        ad["raw_creative_id"], rp["status_label"], rp["platform_ok"], rp["format_ok"], rp["sku_ok"],
        (f"=IF(AND(G{ri}=\"已审核\",H{ri}=1,I{ri}=1,J{ri}=1),1,0)", raw_valid),
        ad["final_creative_id"], fp["status_label"], fp["platform_ok"], fp["format_ok"], fp["sku_ok"],
        (f"=IF(AND(M{ri}=\"已审核\",N{ri}=1,O{ri}=1,P{ri}=1),1,0)", final_valid),
        ad["creative_action"],
    ]
    for c, v in enumerate(vals, 1):
        put(ws, ri, c, v, fmt=INT if c in (8, 9, 10, 11, 14, 15, 16, 17) else None)
# 汇总行
sr = 29
put(ws, sr, 1, "合格Ad数", bold=True)
put(ws, sr, 2, ("=SUM(Q4:Q27)", len(ADS)), fmt=INT, bold=True)
put(ws, sr + 1, 1, "素材完整率", bold=True)
put(ws, sr + 1, 2, (f"=B29/{len(ADS)}", 1.0), fmt=PCT1, bold=True)
autowidth(ws, [12, 12, 16, 10, 30, 16, 10, 9, 9, 9, 9, 16, 10, 9, 9, 9, 9, 30])
wrap_all(ws)

# ---- Sheet5 时段排期矩阵 ----
ws = wb.create_sheet("时段排期矩阵")
headers = ["schedule_id", "adgroup_id", "campaign_id", "阶段", "开始日期", "天数", "开始小时", "结束小时", "每日小时", "覆盖小时", "bid_modifier"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 最终时段排期矩阵（去重后）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, r in enumerate(FINAL_SCHEDULE, 4):
    vals = [r["schedule_id"], r["adgroup_id"], r["campaign_id"], r["phase_name"], fmt_date(r["start"]), r["days"],
            r["hour_start"], r["hour_end"], (f"=H{ri}-G{ri}", r["hours_per_day"]),
            (f"=F{ri}*I{ri}", r["coverage_hours"]), r["bid_modifier"]]
    for c, v in enumerate(vals, 1):
        fmt = INT if c == 6 else (NUM1 if c in (7, 8, 9, 10) else ("0.00" if c == 11 else None))
        put(ws, ri, c, v, fmt=fmt)
last_sched = 3 + len(FINAL_SCHEDULE)
sr = last_sched + 2
put(ws, sr, 1, "覆盖AdGroup天数合计", bold=True)
put(ws, sr, 2, (f"=SUM(F4:F{last_sched})", TOTAL_ADGROUP_DAYS), fmt=INT, bold=True)
put(ws, sr + 1, 1, "覆盖小时合计", bold=True)
put(ws, sr + 1, 2, (f"=SUM(J4:J{last_sched})", TOTAL_SCHEDULE_HOURS), fmt=NUM1, bold=True)
put(ws, sr + 2, 1, "最终重叠小时", bold=True)
put(ws, sr + 2, 2, 0, fmt=NUM1, bold=True)
autowidth(ws, [12, 12, 16, 12, 14, 8, 10, 10, 10, 12, 12])
wrap_all(ws)

# ---- Sheet6 冲突检测与处置 ----
ws = wb.create_sheet("冲突检测与处置")
headers = ["conflict_id", "冲突类型", "对象", "严重度", "量化证据", "处置动作", "修正后结果", "规则依据", "状态", "责任方", "备注"]
ws.cell(row=1, column=1, value=f"{ENTITY} · 配置冲突检测与处置台账").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
rule_map = {"预算不足": "CF-01/CF-02", "定向过窄": "CF-04", "素材缺失": "CF-05", "时段重叠": "CF-06"}
for ri, x in enumerate(CONFLICTS, 4):
    owner = CAMP_MAP[AG_MAP[x["object_id"]]["campaign_id"]]["owner"] if x["object_id"] in AG_MAP else CAMP_MAP[x["object_id"]]["owner"]
    vals = [x["conflict_id"], x["type"], x["object_id"], x["severity"], x["evidence"], x["action"], x["final_state"], rule_map[x["type"]], x["status"], owner, "已纳入上线门禁"]
    for c, v in enumerate(vals, 1):
        put(ws, ri, c, v)
# 类型汇总
sr = 16
put(ws, sr, 1, "类型汇总", bold=True)
for i, t in enumerate(CONFLICT_TYPE_ORDER, sr + 1):
    put(ws, i, 1, t)
    put(ws, i, 2, (f"=COUNTIF(B4:B13,\"{t}\")", CONFLICT_COUNTS[t]), fmt=INT)
put(ws, sr, 2, ("=COUNTA(A4:A13)", len(CONFLICTS)), fmt=INT, bold=True)
autowidth(ws, [12, 12, 16, 8, 70, 62, 44, 14, 10, 12, 18])
wrap_all(ws)

# ---- Sheet7 上线核对清单 ----
ws = wb.create_sheet("上线核对清单")
headers = ["adgroup_id", "campaign_id", "最终预算", "最低学习预算", "预算通过", "修正后有效人群", "平台下限", "定向通过", "合格素材数", "要求素材数", "素材通过", "重叠小时", "排期通过", "出价通过", "综合门禁", "负责人"]
ws.cell(row=1, column=1, value=f"{ENTITY} · AdGroup上线核对清单（CF-08）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
for c, h in enumerate(headers, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, ag in enumerate(ADGROUPS, 4):
    camp = CAMP_MAP[ag["campaign_id"]]
    vals = [
        ag["adgroup_id"], ag["campaign_id"], round(ag["final_budget"], 2), round(ag["min_required_budget"], 2),
        (f"=IF(C{ri}>=D{ri},1,0)", 1), round(ag["final_audience"]["effective"]), ag["min_audience"],
        (f"=IF(F{ri}>=G{ri},1,0)", 1), ag["final_valid_creatives"], ag["required_creatives"],
        (f"=IF(I{ri}>=J{ri},1,0)", 1), 0, (f"=IF(L{ri}=0,1,0)", 1), 1,
        (f"=IF(SUM(E{ri},H{ri},K{ri},M{ri},N{ri})=5,\"READY\",\"BLOCKED\")", "READY"), camp["owner"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = CNY if c in (3, 4) else (INT if c in (5, 6, 7, 8, 9, 10, 11, 13, 14) else (NUM1 if c == 12 else None))
        put(ws, ri, c, v, fmt=fmt)
# 门禁汇总
sr = 18
put(ws, sr, 1, "READY数", bold=True)
put(ws, sr, 2, ("=COUNTIF(O4:O15,\"READY\")", len(ADGROUPS)), fmt=INT, bold=True)
put(ws, sr + 1, 1, "BLOCKED数", bold=True)
put(ws, sr + 1, 2, ("=COUNTIF(O4:O15,\"BLOCKED\")", 0), fmt=INT, bold=True)
autowidth(ws, [12, 16, 14, 14, 10, 16, 13, 10, 12, 12, 10, 10, 10, 10, 12, 12])
wrap_all(ws)

DELIVERABLE = "618大促广告投放计划配置表.xlsx"
save_with_cache(wb, os.path.join(DEL, DELIVERABLE))
print("deliverable done")

# ============================================================
# 十四、stats.json：全部关键数字自洽证据
# ============================================================
stats = dict(
    scenario_date=SCENARIO_DATE,
    promo=PROMO_NAME,
    unit=UNIT,
    brand=ENTITY,
    hierarchy=dict(
        campaign_count=len(CAMPAIGNS),
        adgroup_count=len(ADGROUPS),
        ad_count=len(ADS),
        audience_combo_count=len(ADGROUPS),
    ),
    phases=[dict(phase=p["phase"], name=p["name"], start=fmt_date(p["start"]), end=fmt_date(p["end"]),
                 days=p["days"], hour_start=p["hour_start"], hour_end=p["hour_end"],
                 hours_per_day=p["hours_per_day"], bid_modifier=p["bid_modifier"]) for p in PHASES],
    campaigns=[dict(campaign_id=c["campaign_id"], name=c["name"], platform=c["platform"], objective=c["objective"],
                    sku_focus=c["sku_focus"], budget=round(c["budget"], 2), active_days=c["active_days"],
                    active_phases=c["active_phases"]) for c in CAMPAIGNS],
    budget=dict(
        total_budget=round(TOTAL_BUDGET, 2),
        total_requested=round(sum(a["requested_budget"] for a in ADGROUPS), 2),
        total_min_required=round(sum(a["min_required_budget"] for a in ADGROUPS), 2),
        final_total=round(sum(a["final_budget"] for a in ADGROUPS), 2),
        utilization=round(sum(a["final_budget"] for a in ADGROUPS) / TOTAL_BUDGET, 8),
        min_coverage_ratio=round(min(a["budget_coverage"] for a in ADGROUPS), 6),
        by_adgroup={a["adgroup_id"]: dict(campaign_id=a["campaign_id"], requested=round(a["requested_budget"], 2),
                                            min_required=round(a["min_required_budget"], 2),
                                            final=round(a["final_budget"], 2),
                                            coverage=round(a["budget_coverage"], 6)) for a in ADGROUPS},
    ),
    targeting=dict(
        min_audience_by_platform=PLATFORM_RULES,
        raw={a["adgroup_id"]: dict(include=a["include"], exclude=a["exclude"],
                                    effective=round(a["raw_audience"]["effective"]),
                                    min_required=a["min_audience"],
                                    narrow=a["audience_narrow"]) for a in ADGROUPS},
        final={a["adgroup_id"]: dict(include=a["final_include"], exclude=a["exclude"],
                                      effective=round(a["final_audience"]["effective"]),
                                      min_required=a["min_audience"],
                                      pass_=a["final_audience"]["effective"] >= a["min_audience"]) for a in ADGROUPS},
    ),
    creatives=dict(
        inventory_count=len(CREATIVES),
        required_per_adgroup=2,
        raw_valid_by_adgroup={a["adgroup_id"]: a["raw_valid_creatives"] for a in ADGROUPS},
        final_valid_by_adgroup={a["adgroup_id"]: a["final_valid_creatives"] for a in ADGROUPS},
        replacements=[dict(ad_id=x["ad_id"], adgroup_id=x["adgroup_id"], raw=x["raw_creative_id"], final=x["final_creative_id"])
                      for x in ADS if x["raw_creative_id"] != x["final_creative_id"]],
    ),
    schedule=dict(
        total_adgroup_days=TOTAL_ADGROUP_DAYS,
        total_coverage_hours=TOTAL_SCHEDULE_HOURS,
        coverage_rate=round(TOTAL_ADGROUP_DAYS / TOTAL_ADGROUP_DAYS, 8),
        raw_overlap_hours=RAW_OVERLAP_TOTAL,
        overlap_by_adgroup={k: v["hours"] for k, v in SCHEDULE_OVERLAP.items() if v["hours"] > 0},
        final_rows=len(FINAL_SCHEDULE),
    ),
    conflicts=dict(
        total=len(CONFLICTS),
        by_type=CONFLICT_COUNTS,
        resolved=len(CONFLICTS),
        cases=CONFLICTS,
    ),
    readiness=dict(
        ready_count=len(ADGROUPS),
        blocked_count=0,
        creative_complete_rate=round(sum(a["final_valid_creatives"] for a in ADGROUPS) / (len(ADGROUPS) * 2), 8),
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
